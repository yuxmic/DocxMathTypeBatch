// 按标题样式和有序列表还原章、节，重建隐藏章节符。
#include "instant_package.h"
#include "heading_recognition.h"
namespace package_edit {
bool instantChapterField(const InstantField& field) {
    const auto [command, name] = instantInstruction(field.code);
    return command == L"MACROBUTTON" && (name == L"MTEditEquationSection" || name == L"MTEditEquationSection2");
}
unsigned instantChapterCounters(const InstantStory& story,
                                const InstantField& outer,
                                InstantCounters& counters,
                                unsigned* resets) {
    unsigned seen{};
    for (const auto& child : story.fields) {
        if (child.begin <= outer.begin || child.end >= outer.end)
            continue;
        const auto [cmd, name] = instantInstruction(child.code);
        if (cmd != L"SEQ")
            continue;
        const unsigned bit = name == L"MTChap" ? 4 : name == L"MTSec" ? 2 : name == L"MTEqn" ? 1 : 0;
        if (!bit)
            continue;
        auto& value = bit == 4 ? counters.chapter : bit == 2 ? counters.section : counters.equation;
        const auto reset = child.code.find(L"\\r");
        if (reset != std::wstring::npos) {
            value = std::max(0L, wcstol(child.code.c_str() + reset + 2, nullptr, 10));
            if (resets)
                *resets |= bit;
        } else if (child.code.find(L"\\c") == std::wstring::npos)
            ++value;
        else
            continue;
        seen |= bit;
    }
    return seen;
}
void rebuildHeadingBreaks(IXMLDOMDocument2* document,
                          IXMLDOMDocument2* styles,
                          IXMLDOMDocument2* numbering,
                          const EquationNumbering& settings,
                          InstantResult& result) {
    struct Heading {
        ComPtr<IXMLDOMNode> paragraph;
        InstantCounters before, expected;
        bool chapter{}, forceReset{}, matched{};
    };
    const auto format = numberParts(settings, 1);
    auto rows = readHeadingParagraphs(document, styles, numbering);
    classifyHeadings(rows);
    std::vector<Heading> headings;
    std::vector<InstantField> obsolete;
    InstantCounters current;
    bool managed = false, atHeading = false, chapterSeed = false, sectionSeed = false;
    for (const auto& row : rows) {
        taskPulse();
        require(!taskCancelled(), "TASK_CANCELLED");
        const auto& para = row.paragraph;
        const bool chapter = row.role == HeadingRole::Chapter;
        const bool section = row.role == HeadingRole::Section;
        const bool heading = chapter || (section && (!format.hasChapter || current.chapter == row.chapter));
        if (heading) {
            // 两级标题都参与定位。未选的层级只用来清理旧断点，不应重置式号。
            managed = true;
            // 章符本身已经进入第一节。不要在 1.1 标题再次插入清零式号的节符。
            atHeading = chapter ? format.hasChapter
                                : format.hasSection && (!format.hasChapter || row.section != current.section);
            if (atHeading) {
                const InstantCounters expected{chapter ? row.chapter : current.chapter, chapter ? 1 : row.section,
                                               0};
                // 前言中旧公式的隐藏起点仍会被 Word 执行，首个标题要明确指定起始值。
                const bool forceReset =
                    chapter ? (current.chapter == 0 && chapterSeed) : (current.section == 0 && sectionSeed);
                headings.push_back({para, current, expected, chapter, forceReset});
                current = expected;
            }
        } else if (row.role == HeadingRole::Uncertain || section) {
            // 没有可靠上层章时，保留这一段范围内的手工断点和实际计数。
            managed = false;
            atHeading = false;
        } else if (row.role == HeadingRole::Lower)
            atHeading = false;

        if (row.fields) {
            InstantStory local;
            instantIndex(local, para.Get());
            size_t outerEnd{};
            for (const auto& field : local.fields) {
                if (field.begin <= outerEnd)
                    continue;
                outerEnd = field.end;
                if (!instantChapterField(field)) {
                    if (field.last && instantReset(field)) {
                        const auto name = instantInstruction(field.code).second;
                        chapterSeed |= name == L"MTChap";
                        sectionSeed |= name == L"MTSec";
                    }
                    continue;
                }
                if (!managed || !row.body) {
                    instantChapterCounters(local, field, current);
                    continue;
                }
                bool keep = false;
                if (atHeading && !headings.back().matched && field.last) {
                    auto& target = headings.back();
                    auto after = target.before;
                    unsigned resets{};
                    const auto bits = instantChapterCounters(local, field, after, &resets);
                    auto start = field.simple ? field.first : ultraParent(field.first.Get());
                    const bool placed =
                        heading ||
                        !select(
                            start.Get(),
                            L"preceding-sibling::*[.//w:t[normalize-space(.)!=''] or .//w:object or .//m:oMath]");
                    keep = placed && (!target.forceReset || (resets & (target.chapter ? 4u : 2u))) &&
                           bits == (target.chapter ? 7u : 3u) && after.chapter == target.expected.chapter &&
                           after.section == target.expected.section && after.equation == 0;
                    if (keep)
                        target.matched = true;
                }
                if (!keep)
                    obsolete.push_back(field);
            }
        }
        if (!heading && row.content)
            atHeading = false;
    }
    for (const auto& field : obsolete) {
        for (const auto& child : instantFieldNodes(field)) {
            if (instantMarker(child.Get()))
                continue;
            require(!select(child.Get(),
                            L".//w:object | .//w:drawing | .//m:oMath | .//w:bookmarkStart | .//w:bookmarkEnd"),
                    "Chapter field contains other document content");
            instantRemove(child.Get());
        }
        ++result.removedBreaks;
    }
    if (result.review)
        result.review->headings = headings.size();
    if (headings.empty())
        return;
    const auto sectionStyle =
        styles ? select(styles, L"/w:styles/w:style[@w:type='character' and (w:name/@w:val='MTEquationSection' or "
                                L"@w:styleId='MTEquationSection')]")
               : ComPtr<IXMLDOMNode>();
    const auto styleId = sectionStyle ? attribute(sectionStyle.Get(), L"w:styleId") : L"MTEquationSection";
    for (const auto& heading : headings)
        if (!heading.matched) {
            // 标题尾部挂接隐藏域，段落数、标题文字和 Word 分节符都不变。
            const std::wstring run =
                L"<w:r><w:rPr><w:rStyle w:val='" + fieldXmlText(styleId) + L"'/><w:vanish/></w:rPr>";
            const auto begin = run + L"<w:fldChar w:fldCharType='begin'/></w:r>",
                       end = run + L"<w:fldChar w:fldCharType='end'/></w:r>";
            auto instruction = [&](const std::wstring& code) {
                return run + L"<w:instrText xml:space='preserve'>" + code + L"</w:instrText></w:r>";
            };
            auto counter = [&](const std::wstring& name, long value, bool advance = false) {
                const auto reset = advance ? std::wstring() : L" \\r " + std::to_wstring(value);
                return begin + instruction(L" SEQ " + name + reset + L" \\h \\* MERGEFORMAT ") + end;
            };
            const bool next =
                !heading.forceReset && (heading.chapter ? heading.expected.chapter == heading.before.chapter + 1
                                                        : heading.expected.section == heading.before.section + 1);
            const auto label =
                heading.chapter
                    ? L"公式章 " + (next ? std::wstring(L"(下一章)") : std::to_wstring(heading.expected.chapter)) +
                          L" 节 1"
                    : L"公式节 " + (next ? std::wstring(L"(下一节)") : std::to_wstring(heading.expected.section));
            auto xml = begin + instruction(L" MACROBUTTON MTEditEquationSection2 ") + instruction(label) +
                       counter(L"MTEqn", 0) + counter(L"MTSec", heading.expected.section, !heading.chapter && next);
            if (heading.chapter)
                xml += counter(L"MTChap", heading.expected.chapter, next);
            appendXml(document, heading.paragraph.Get(), xml + end);
            ++result.chapterBreaks;
        }
}

bool ensureHidden(IXMLDOMDocument2* document, IXMLDOMNode* owner, bool style) {
    auto props = select(owner, L"w:rPr");
    if (!props) {
        props = importXml(document, L"<w:rPr/>");
        auto first = style ? ComPtr<IXMLDOMNode>() : select(owner, L"*[1]");
        if (first)
            check(owner->insertBefore(props.Get(), Value(first.Get()).v, nullptr), "Insert character properties");
        else
            append(owner, props.Get());
    }
    if (auto hidden = select(props.Get(), L"w:vanish")) {
        auto value = select(hidden.Get(), L"@w:val");
        if (!value || nodeText(value.Get()) == L"1" || nodeText(value.Get()) == L"true" ||
            nodeText(value.Get()) == L"on")
            return false;
        check(value->put_text(Value(L"1").v.bstrVal), "Hide equation section mark");
        return true;
    }
    auto before = select(
        props.Get(),
        L"*[not(self::w:rStyle or self::w:rFonts or self::w:b or self::w:bCs or self::w:i or self::w:iCs or "
        L"self::w:caps or self::w:smallCaps or self::w:strike or self::w:dstrike or self::w:outline or "
        L"self::w:shadow or self::w:emboss or self::w:imprint or self::w:noProof or self::w:snapToGrid)][1]");
    auto hidden = importXml(document, L"<w:vanish/>");
    if (before)
        check(props->insertBefore(hidden.Get(), Value(before.Get()).v, nullptr),
              "Insert hidden character property");
    else
        append(props.Get(), hidden.Get());
    return true;
}

} // namespace package_edit
using namespace package_edit;
#ifdef DOCX_MATH_AGENT
// 复用智能分章，段落数无法和 Word 主文档对应时不猜测章号。
std::vector<long> scanAgentChapters(const std::wstring& candidate, size_t count) {
    ComPtr<IOpcFactory> factory;
    ComPtr<IStream> input;
    ComPtr<IOpcPackage> package;
    ComPtr<IOpcPartSet> parts;
    check(CoCreateInstance(__uuidof(OpcFactory), nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&factory)),
          "Create immediate processing package factory");
    check(factory->CreateStreamOnFile(candidate.c_str(), OPC_STREAM_IO_READ, nullptr, 0, &input),
          "Read private immediate processing package");
    check(factory->ReadPackageFromStream(input.Get(), OPC_CACHE_ON_ACCESS, &package),
          "Load immediate processing package");
    check(package->GetPartSet(&parts), "Immediate processing package parts");
    auto load = [&](const wchar_t* name) {
        auto part = findPart(factory.Get(), parts.Get(), name);
        return part ? partXml(part.Get()) : ComPtr<IXMLDOMDocument2>();
    };
    auto document = load(L"/word/document.xml"), styles = load(L"/word/styles.xml"),
         lists = load(L"/word/numbering.xml");
    if (!document)
        return {};
    auto rows = readHeadingParagraphs(document.Get(), styles.Get(), lists.Get());
    if (rows.size() != count)
        return {};
    classifyHeadings(rows);
    long chapter{};
    std::vector<long> result;
    result.reserve(count);
    for (const auto& row : rows) {
        if (row.role == HeadingRole::Uncertain)
            chapter = 0;
        else if (row.role == HeadingRole::Chapter || row.role == HeadingRole::Section)
            chapter = row.chapter;
        result.push_back(chapter);
    }
    return result;
}
#endif
