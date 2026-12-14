// 标题识别只读正文及其样式、列表定义。先还原标题编号，再确定哪些位置可以调整公式章节符。
#pragma once
#include "conversion/package_xml.h"
#include <sstream>
namespace package_edit {

inline std::wstring headingValue(IXMLDOMNode* node, const wchar_t* path) {
    const auto found = node ? select(node, path) : ComPtr<IXMLDOMNode>();
    return found ? nodeText(found.Get()) : L"";
}
inline bool headingSpace(wchar_t c) {
    return iswspace(c) || c == 0x3000 || c == 0xa0;
}
inline std::wstring headingTrim(std::wstring text) {
    const auto begin = std::find_if_not(text.begin(), text.end(), headingSpace);
    const auto end = std::find_if_not(text.rbegin(), text.rend(), headingSpace).base();
    return begin < end ? std::wstring(begin, end) : L"";
}
enum class HeadingRole { Body, Chapter, Section, Lower, Uncertain };
struct HeadingLabel {
    std::vector<long> parts;
    HeadingRole named{HeadingRole::Body};
    size_t end{};
};

// 中文数词用于“第二章”等显式名称，普通小数或日期不能单凭数值成为标题。
inline long headingInteger(std::wstring_view text, size_t& pos, bool chinese) {
    const size_t first = pos;
    long value = 0;
    while (pos < text.size() && text[pos] >= L'0' && text[pos] <= L'9') {
        if (value > 99999)
            return -1;
        value = value * 10 + text[pos++] - L'0';
    }
    if (first != pos || !chinese)
        return first == pos ? -1 : value;
    constexpr std::wstring_view digits = L"零一二三四五六七八九";
    long part = 0, previousUnit = 10000;
    while (pos < text.size()) {
        const wchar_t c = text[pos];
        const auto digit = digits.find(c == L'〇' ? L'零' : c == L'两' ? L'二' : c);
        if (digit != digits.npos)
            part = part * 10 + static_cast<long>(digit);
        else {
            const long unit = c == L'十' ? 10 : c == L'百' ? 100 : c == L'千' ? 1000 : 0;
            if (!unit)
                break;
            if (unit >= previousUnit)
                return -1;
            value += (part ? part : 1) * unit;
            part = 0;
            previousUnit = unit;
        }
        if (part > 9999)
            return -1;
        ++pos;
    }
    return first == pos ? -1 : value + part;
}
inline HeadingLabel readHeadingLabel(std::wstring text) {
    text = headingTrim(std::move(text));
    for (auto& c : text) {
        if (c >= L'０' && c <= L'９')
            c = static_cast<wchar_t>(L'0' + c - L'０');
        else if (c == L'．')
            c = L'.';
    }
    if (text.empty())
        return {};
    const bool named = text.front() == L'第';
    size_t pos = named ? 1 : 0;
    while (pos < text.size() && headingSpace(text[pos]))
        ++pos;
    const auto first = headingInteger(text, pos, true);
    if (first <= 0 || first > 999999)
        return {};
    HeadingLabel label{{first}};
    if (named) {
        while (pos < text.size() && headingSpace(text[pos]))
            ++pos;
        if (pos == text.size())
            return {};
        if (text[pos] == L'章')
            label.named = HeadingRole::Chapter;
        else if (text[pos] == L'节')
            label.named = HeadingRole::Section;
        else
            return {};
        label.end = pos + 1;
        return label;
    }
    while (pos + 1 < text.size() && text[pos] == L'.' && text[pos + 1] >= L'0' && text[pos + 1] <= L'9') {
        ++pos;
        const auto next = headingInteger(text, pos, false);
        if (next <= 0 || label.parts.size() == 9)
            return {};
        label.parts.push_back(next);
    }
    if (pos < text.size() && !headingSpace(text[pos]) && wcschr(L".、)）:：", text[pos]) == nullptr) {
        // “2.1研究方法”可以省略空格；“5G技术”和“2.5%”不构成标题编号。
        if (label.parts.size() == 1 || text[pos] < 0x3400 || text[pos] > 0x9fff)
            return {};
    }
    if (pos < text.size() && wcschr(L".、)）:：", text[pos]))
        ++pos;
    label.end = pos;
    return label;
}

struct HeadingStyle {
    int rank{9};
    std::wstring numId, level, size;
    std::vector<std::wstring> ancestors;
    bool title{}, toc{}, emphasis{};
};
struct HeadingListLevel {
    std::wstring pattern, format, style;
    long start{1};
    int restart{-1};
};
struct HeadingList {
    std::array<HeadingListLevel, 9> levels;
    std::array<long, 9> counts{};
    std::array<bool, 9> used{};
};
class HeadingLists {
    std::map<std::wstring, ComPtr<IXMLDOMNode>> instances, abstracts;
    std::map<std::wstring, std::wstring> styleLists;
    std::map<std::wstring, HeadingList> lists;
    static void readLevel(HeadingListLevel& def, IXMLDOMNode* level) {
        if (!level)
            return;
        def.pattern = headingValue(level, L"w:lvlText/@w:val");
        def.format = headingValue(level, L"w:numFmt/@w:val");
        def.style = headingValue(level, L"w:pStyle/@w:val");
        const auto start = headingValue(level, L"w:start/@w:val"),
                   restart = headingValue(level, L"w:lvlRestart/@w:val");
        if (!start.empty())
            def.start = wcstol(start.c_str(), nullptr, 10);
        if (!restart.empty())
            def.restart = _wtoi(restart.c_str());
    }
    HeadingList definition(std::wstring id) const {
        HeadingList result;
        std::vector<std::pair<ComPtr<IXMLDOMNode>, ComPtr<IXMLDOMNode>>> chain;
        std::set<std::wstring> visited;
        while (visited.insert(id).second) {
            const auto instance = instances.find(id);
            if (instance == instances.end())
                break;
            const auto base = abstracts.find(headingValue(instance->second.Get(), L"w:abstractNumId/@w:val"));
            if (base == abstracts.end())
                break;
            chain.emplace_back(base->second, instance->second);
            const auto linked = styleLists.find(headingValue(base->second.Get(), L"w:numStyleLink/@w:val"));
            if (linked == styleLists.end())
                break;
            id = linked->second;
        }
        for (auto it = chain.rbegin(); it != chain.rend(); ++it) {
            for (const auto& level : nodes(it->first.Get(), L"w:lvl")) {
                int i = _wtoi(attribute(level.Get(), L"w:ilvl").c_str());
                if (i >= 0 && i < 9)
                    readLevel(result.levels[i], level.Get());
            }
            for (const auto& over : nodes(it->second.Get(), L"w:lvlOverride")) {
                int i = _wtoi(attribute(over.Get(), L"w:ilvl").c_str());
                if (i < 0 || i >= 9)
                    continue;
                readLevel(result.levels[i], select(over.Get(), L"w:lvl").Get());
                const auto start = headingValue(over.Get(), L"w:startOverride/@w:val");
                if (!start.empty())
                    result.levels[i].start = wcstol(start.c_str(), nullptr, 10);
            }
        }
        return result;
    }

public:
    HeadingLists(IXMLDOMNode* numbering, IXMLDOMNode* styles) {
        if (!numbering)
            return;
        for (const auto& n : nodes(numbering, L"/w:numbering/w:num"))
            instances.emplace(attribute(n.Get(), L"w:numId"), n);
        for (const auto& a : nodes(numbering, L"/w:numbering/w:abstractNum"))
            abstracts.emplace(attribute(a.Get(), L"w:abstractNumId"), a);
        if (styles)
            for (const auto& s : nodes(styles, L"/w:styles/w:style[@w:type='numbering']"))
                styleLists.emplace(attribute(s.Get(), L"w:styleId"),
                                   headingValue(s.Get(), L"w:pPr/w:numPr/w:numId/@w:val"));
    }
    HeadingLabel advance(const std::wstring& id, const std::wstring& level, const HeadingStyle& style) {
        if (id.empty() || id == L"0")
            return {};
        auto it = lists.find(id);
        if (it == lists.end())
            it = lists.emplace(id, definition(id)).first;
        auto& list = it->second;
        int i = 0;
        if (!level.empty())
            i = _wtoi(level.c_str());
        else {
            bool found = false;
            for (const auto& ancestor : style.ancestors) {
                for (int j = 0; j < 9; ++j)
                    if (list.levels[j].style == ancestor) {
                        i = j;
                        found = true;
                        break;
                    }
                if (found)
                    break;
            }
            if (!found && !style.level.empty())
                i = _wtoi(style.level.c_str());
        }
        if (i < 0 || i >= 9)
            return {};
        const auto& def = list.levels[i];
        list.counts[i] = list.used[i] ? std::min(list.counts[i], 999999L) + 1 : std::clamp(def.start, 0L, 1000000L);
        list.used[i] = true;
        for (int j = i + 1; j < 9; ++j) {
            const auto restart = list.levels[j].restart;
            if (i < (restart < 0 || restart > j ? j : restart))
                list.used[j] = false;
        }
        if (def.format == L"bullet" || def.format == L"none")
            return {};
        // 按实际显示的 %1、%2 等占位符取数；第三级列表也可能只显示“1.”。
        std::wstring label;
        for (size_t at = 0; at < def.pattern.size(); ++at) {
            if (def.pattern[at] != L'%' || at + 1 == def.pattern.size() || def.pattern[at + 1] < L'1' ||
                def.pattern[at + 1] > L'9') {
                label += def.pattern[at];
                continue;
            }
            const int j = def.pattern[++at] - L'1';
            if (j <= i)
                label += std::to_wstring(list.used[j] ? list.counts[j] : list.levels[j].start);
        }
        return readHeadingLabel(label);
    }
};

struct HeadingParagraph {
    ComPtr<IXMLDOMNode> paragraph;
    HeadingLabel label;
    int rank{9};
    bool body{}, content{}, fields{}, candidate{}, emphasis{}, listed{}, child{}, peer{}, separatedPeers{},
        hasBodyText{};
    const HeadingParagraph* parent{};
    HeadingRole role{HeadingRole::Body};
    long chapter{}, section{};
};
inline bool headingFrontMatter(std::wstring text) {
    text.erase(std::remove_if(text.begin(), text.end(), headingSpace), text.end());
    for (auto& c : text)
        c = static_cast<wchar_t>(towlower(c));
    return text == L"目录" || text == L"目次" || text == L"contents" || text == L"tableofcontents" ||
           text == L"封面" || text == L"摘要" || text == L"中文摘要" || text == L"英文摘要" ||
           text == L"abstract" || text == L"参考文献" || text == L"references" || text == L"致谢";
}

inline std::vector<HeadingParagraph>
readHeadingParagraphs(IXMLDOMDocument2* document, IXMLDOMDocument2* styles, IXMLDOMDocument2* numbering) {
    std::map<std::wstring, ComPtr<IXMLDOMNode>> definitions;
    if (styles)
        for (const auto& node : nodes(styles, L"/w:styles/w:style[@w:type='paragraph']"))
            definitions.emplace(attribute(node.Get(), L"w:styleId"), node);
    auto normalSize =
        headingValue(styles, L"/w:styles/w:style[@w:type='paragraph' and @w:default='1']/w:rPr/w:sz/@w:val");
    if (normalSize.empty())
        normalSize = headingValue(styles, L"/w:styles/w:docDefaults/w:rPrDefault/w:rPr/w:sz/@w:val");
    std::map<std::wstring, HeadingStyle> cache;
    auto styleFor = [&](const std::wstring& id) -> const HeadingStyle& {
        if (const auto it = cache.find(id); it != cache.end())
            return it->second;
        HeadingStyle style;
        std::wstring outline;
        int namedRank = 9;
        for (auto key = id; !key.empty() && style.ancestors.size() <= definitions.size();) {
            style.ancestors.push_back(key);
            const auto it = definitions.find(key);
            if (it == definitions.end())
                break;
            auto* s = it->second.Get();
            const auto name = headingValue(s, L"w:name/@w:val");
            if (namedRank == 9) {
                std::wstring suffix;
                if (!_wcsnicmp(name.c_str(), L"Heading", 7))
                    suffix = headingTrim(name.substr(7));
                else if (name.rfind(L"标题", 0) == 0)
                    suffix = headingTrim(name.substr(2));
                if (suffix.size() == 1 && suffix[0] >= L'1' && suffix[0] <= L'9')
                    namedRank = suffix[0] - L'1';
            }
            style.title |= (!_wcsicmp(name.c_str(), L"Title") || name == L"文档标题");
            style.toc |= (!_wcsnicmp(name.c_str(), L"TOC", 3) || name.rfind(L"目录", 0) == 0);
            if (outline.empty())
                outline = headingValue(s, L"w:pPr/w:outlineLvl/@w:val");
            if (style.numId.empty())
                style.numId = headingValue(s, L"w:pPr/w:numPr/w:numId/@w:val");
            if (style.level.empty())
                style.level = headingValue(s, L"w:pPr/w:numPr/w:ilvl/@w:val");
            if (style.size.empty())
                style.size = headingValue(s, L"w:rPr/w:sz/@w:val");
            style.emphasis |= bool(
                select(s, L"(w:rPr/w:b | w:pPr/w:keepNext)[not(@w:val='0' or @w:val='false' or @w:val='off')]"));
            key = headingValue(s, L"w:basedOn/@w:val");
        }
        style.rank = outline.empty() ? namedRank : _wtoi(outline.c_str());
        return cache.emplace(id, std::move(style)).first->second;
    };
    HeadingLists lists(numbering, styles);
    std::vector<HeadingParagraph> rows;
    bool listIntro = false, firstPage = true, cover = false, pageEnded = false;
    int fieldDepth = 0;
    auto finishFirstPage = [&](size_t end) {
        if (cover)
            for (size_t i = 0; i < end; ++i) {
                rows[i].candidate = false;
                rows[i].role = HeadingRole::Uncertain;
            }
        firstPage = false;
    };
    for (const auto& p : nodes(document, L"/w:document/w:body//w:p[not(ancestor::w:txbxContent)]")) {
        taskPulse();
        require(!taskCancelled(), "TASK_CANCELLED");
        auto& row = rows.emplace_back();
        row.paragraph = p;
        row.body = bool(select(p.Get(), L"parent::w:body"));
        if (firstPage && rows.size() > 1 &&
            (pageEnded ||
             select(p.Get(), L"w:pPr/w:pageBreakBefore[not(@w:val='0' or @w:val='off' or @w:val='false')]")))
            finishFirstPage(rows.size() - 1);
        pageEnded = firstPage && row.body && select(p.Get(), L"w:pPr/w:sectPr | w:r/w:br[@w:type='page']");
        const auto& style = styleFor(headingValue(p.Get(), L"w:pPr/w:pStyle/@w:val"));
        const auto directLevel = headingValue(p.Get(), L"w:pPr/w:outlineLvl/@w:val");
        row.rank = directLevel.empty() ? style.rank : _wtoi(directLevel.c_str());
        auto listId = headingValue(p.Get(), L"w:pPr/w:numPr/w:numId/@w:val");
        if (listId.empty())
            listId = style.numId;
        const auto automatic = lists.advance(listId, headingValue(p.Get(), L"w:pPr/w:numPr/w:ilvl/@w:val"), style);
        const bool inField = fieldDepth > 0;
        std::wstring text;
        // 忽略已有章节符、编号、目录和交叉引用的域内容，重跑时读到同一份标题文字。
        for (const auto& token :
             nodes(p.Get(), L"w:r/w:t/text() | w:r/w:tab | w:r/w:fldChar/@w:fldCharType | "
                            L"w:hyperlink/w:r/w:t/text() | w:hyperlink/w:r/w:fldChar/@w:fldCharType")) {
            DOMNodeType type{};
            check(token->get_nodeType(&type), "Read heading text");
            if (type == NODE_ATTRIBUTE) {
                const auto kind = nodeText(token.Get());
                row.fields = true;
                if (kind == L"begin")
                    ++fieldDepth;
                else if (kind == L"end" && fieldDepth)
                    --fieldDepth;
            } else if (!fieldDepth)
                text += type == NODE_TEXT ? nodeText(token.Get()) : L"\t";
        }
        row.fields |= bool(select(p.Get(), L"w:fldSimple"));
        text = headingTrim(std::move(text));
        row.content =
            !text.empty() || !row.body || select(p.Get(), L"w:r/w:object | w:r/w:drawing | m:oMath | m:oMathPara");
        if (!row.body)
            continue;
        const auto manual = readHeadingLabel(text);
        if (firstPage && (text == L"封面" || (style.title && manual.parts.empty() && automatic.parts.empty())))
            cover = true;
        const auto tab = text.find_last_of(L'\t');
        const bool pageEntry = tab != text.npos && text.find_first_not_of(L" 0123456789", tab + 1) == text.npos;
        if (inField || fieldDepth || style.toc || pageEntry || headingFrontMatter(text.substr(manual.end)) ||
            select(p.Get(), L"w:hyperlink[starts-with(@w:anchor,'_Toc')]")) {
            row.role = HeadingRole::Uncertain;
            listIntro = false;
            continue;
        }
        if (text.empty())
            continue;
        const bool listed = !listId.empty() && listId != L"0";
        row.listed = listed;
        row.label = listed ? automatic : manual;
        if (listed && !manual.parts.empty() &&
            (manual.parts != automatic.parts ||
             (manual.named != HeadingRole::Body && automatic.named != HeadingRole::Body &&
              manual.named != automatic.named))) {
            row.role = HeadingRole::Uncertain;
            continue;
        }
        if (listed && manual.named != HeadingRole::Body)
            row.label.named = manual.named;
        if (style.title && row.rank == 9)
            row.rank = -1;
        const bool outline = row.rank >= 0 && row.rank < 9;
        if (row.label.parts.empty()) {
            row.candidate = outline && !listed;
            if (style.title || (outline && listed))
                row.role = HeadingRole::Uncertain;
            listIntro = text.back() == L'：' || text.back() == L':' ||
                        (text.size() >= 2 && text.compare(text.size() - 2, 2, L"如下") == 0);
            continue;
        }
        if (!listed && manual.named == HeadingRole::Body && headingTrim(text.substr(manual.end)).empty())
            continue;
        row.emphasis =
            style.emphasis ||
            select(p.Get(),
                   L"(w:pPr/w:keepNext | w:r[w:t]/w:rPr/w:b)[not(@w:val='0' or @w:val='false' or @w:val='off')]");
        if (!row.emphasis && !normalSize.empty()) {
            auto size = headingValue(p.Get(), L"w:r[w:t][1]/w:rPr/w:sz/@w:val");
            if (size.empty())
                size = style.size;
            row.emphasis = _wtoi(size.c_str()) > _wtoi(normalSize.c_str());
        }
        const bool prose =
            text.find_first_of(L"。；！？!?;") != text.npos || text.back() == L'：' || text.back() == L':';
        row.candidate =
            outline || style.title || (!prose && (!listIntro || row.label.named == HeadingRole::Chapter));
        if (firstPage && row.candidate && (outline || style.title || row.label.named == HeadingRole::Chapter))
            finishFirstPage(rows.size() - 1);
        if (outline || style.title)
            listIntro = false;
    }
    return rows;
}

inline void classifyHeadings(std::vector<HeadingParagraph>& rows) {
    // 第一遍找紧邻的数值父子关系和同级序列，普通正文不会打断其所属标题。
    std::vector<HeadingParagraph*> path;
    std::set<int> ranks;
    for (auto& row : rows) {
        if (row.role == HeadingRole::Uncertain) {
            path.clear();
            continue;
        }
        if (!row.candidate) {
            if (row.body && row.content && row.label.parts.empty())
                for (auto* ancestor : path)
                    if (ancestor)
                        ancestor->hasBodyText = true;
            continue;
        }
        if (row.rank >= 0 && row.rank < 9)
            ranks.insert(row.rank);
        const auto& parts = row.label.parts;
        if (parts.empty()) {
            path.clear();
            continue;
        }
        const auto depth = parts.size();
        if (depth > 1 && path.size() >= depth - 1) {
            auto* parent = path[depth - 2];
            if (parent && std::equal(parts.begin(), parts.end() - 1, parent->label.parts.begin())) {
                parent->child = true;
                row.parent = parent;
            }
        }
        if (path.size() >= depth) {
            auto* peer = path[depth - 1];
            if (peer && peer->rank == row.rank &&
                std::equal(parts.begin(), parts.end() - 1, peer->label.parts.begin()) &&
                parts.back() == peer->label.parts.back() + 1) {
                peer->peer = row.peer = true;
                if (peer->hasBodyText || (peer->child && !peer->listed))
                    peer->separatedPeers = row.separatedPeers = true;
            }
        }
        path.resize(depth, nullptr);
        path.back() = &row;
    }

    long chapter = 0, section = 0;
    int rootRank = 9, sectionRank = 9;
    bool namedRoot = false, localSections = false, reliable = false;
    for (auto& row : rows) {
        if (row.role == HeadingRole::Uncertain) {
            reliable = false;
            continue;
        }
        if (!row.candidate)
            continue;
        const auto& parts = row.label.parts;
        const bool outline = row.rank >= 0 && row.rank < 9;
        const bool structure = (row.child || (row.parent && row.parent->role != HeadingRole::Uncertain)) &&
                               (!row.listed || row.hasBodyText || row.emphasis);
        const bool peers = row.separatedPeers || (row.peer && (row.emphasis || row.rank == -1));
        const bool trusted = outline || row.label.named != HeadingRole::Body || structure || peers;
        row.role = HeadingRole::Uncertain;
        if (!trusted) {
            reliable = false;
            continue;
        }
        HeadingRole role = row.label.named;
        // 显式章下“1. 数据来源”的子标题“1.1 …”属于该节，不能拿首位数字另起章。
        if (parts.size() > 1 && row.parent &&
            (row.parent->role == HeadingRole::Lower ||
             (row.parent->role == HeadingRole::Section && row.parent->label.parts.size() == 1))) {
            row.role = HeadingRole::Lower;
            continue;
        }
        if (role == HeadingRole::Body) {
            if (parts.size() > 2) {
                if (chapter == parts[0] && section == parts[1])
                    row.role = HeadingRole::Lower;
                else
                    reliable = false;
                continue;
            }
            if (parts.size() == 2) {
                if (chapter != parts[0]) {
                    reliable = false;
                    continue;
                }
                role = HeadingRole::Section;
            } else if (parts.size() == 1) {
                const bool localSequence = parts.front() == 1 || (localSections && parts.front() == section + 1);
                const bool belowRoot =
                    chapter && ((outline && row.rank > rootRank) || (namedRoot && row.rank >= rootRank));
                if (belowRoot && localSections && outline && row.rank > sectionRank) {
                    row.role = HeadingRole::Lower;
                    continue;
                }
                if (belowRoot && !namedRoot && !localSequence && parts.front() != chapter + 1 && !row.child) {
                    reliable = false;
                    continue;
                }
                role = belowRoot && (localSequence || (namedRoot && (!row.child || row.rank > rootRank)))
                           ? HeadingRole::Section
                           : HeadingRole::Chapter;
            } else if (!chapter) {
                if (ranks.empty() || row.rank != *ranks.begin())
                    continue;
                role = HeadingRole::Chapter;
            } else if (!reliable)
                continue;
            else if (row.rank <= rootRank)
                role = HeadingRole::Chapter;
            else {
                const auto next = ranks.upper_bound(rootRank);
                const int childRank = sectionRank < 9 ? sectionRank : (next == ranks.end() ? 9 : *next);
                role = row.rank <= childRank ? HeadingRole::Section : HeadingRole::Lower;
            }
        }
        if (role == HeadingRole::Chapter) {
            chapter = parts.empty() ? chapter + 1 : parts.front();
            section = 0;
            rootRank = outline ? row.rank : -1;
            sectionRank = 9;
            namedRoot = row.label.named == HeadingRole::Chapter;
            localSections = false;
        } else if (role == HeadingRole::Section) {
            if (!chapter || (!reliable && parts.size() != 2))
                continue;
            section = parts.empty() ? section + 1 : parts.back();
            sectionRank = row.rank;
            localSections = parts.size() == 1;
        }
        row.chapter = chapter;
        row.section = section;
        row.role = role;
        reliable = true;
    }
}
} // namespace package_edit
