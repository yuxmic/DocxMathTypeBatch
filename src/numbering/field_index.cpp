// 从域标记和书签读取单段的原生公式边界。
#include "instant_package.h"

namespace package_edit {
void instantIndex(InstantStory& story, IXMLDOMNode* paragraph) {
    std::vector<size_t> stack;
    std::map<std::wstring, size_t> bookmarks;
    size_t at{};
    for (const auto& node :
         nodes(paragraph ? paragraph : story.document.Get(),
               paragraph ? L"w:r/w:fldChar | w:fldSimple | w:r/w:instrText"
                         : L"//w:fldChar | //w:fldSimple | //w:instrText | //w:bookmarkStart | //w:bookmarkEnd")) {
        ++at;
        if (select(node.Get(), L"self::w:bookmarkStart")) {
            bookmarks[attribute(node.Get(), L"w:id")] = story.bookmarks.size();
            story.bookmarks.push_back({attribute(node.Get(), L"w:name"), at, at, node});
        } else if (select(node.Get(), L"self::w:bookmarkEnd")) {
            if (auto it = bookmarks.find(attribute(node.Get(), L"w:id")); it != bookmarks.end()) {
                auto& book = story.bookmarks[it->second];
                book.end = at;
                book.last = node;
                bookmarks.erase(it);
            }
        } else if (select(node.Get(), L"self::w:fldSimple")) {
            story.fields.push_back({node, node, {}, attribute(node.Get(), L"w:instr"), at, at, true});
        } else if (select(node.Get(), L"self::w:instrText")) {
            if (!stack.empty() && !story.fields[stack.back()].separator &&
                !select(node.Get(), L"ancestor::w:fldSimple"))
                story.fields[stack.back()].code += nodeText(node.Get());
        } else {
            const auto kind = attribute(node.Get(), L"w:fldCharType");
            if (kind == L"begin") {
                stack.push_back(story.fields.size());
                story.fields.push_back({node, {}, {}, {}, at});
            } else if (!stack.empty()) {
                auto& field = story.fields[stack.back()];
                if (kind == L"separate")
                    field.separator = node;
                else if (kind == L"end") {
                    field.last = node;
                    field.end = at;
                    stack.pop_back();
                    // 还原条件域选用的计数器名，用于识别并清理本工具写入的起点。
                    if (!stack.empty() && story.fields[stack.back()].code == L" SEQ " &&
                        field.code.find(L"DMTBIdle\"") != std::wstring::npos)
                        story.fields[stack.back()].code += nativeStartTarget(field.code);
                }
            }
        }
    }
}
std::pair<std::wstring, std::wstring> instantInstruction(const std::wstring& code) {
    const auto first = code.find_first_not_of(L" \r\n\t");
    if (first == std::wstring::npos)
        return {};
    const auto space = code.find_first_of(L" \r\n\t", first);
    auto command = code.substr(first, space == std::wstring::npos ? space : space - first);
    for (auto& letter : command)
        letter = static_cast<wchar_t>(towupper(letter));
    if (space == std::wstring::npos)
        return {command, {}};
    const auto start = code.find_first_not_of(L" \r\n\t", space);
    if (start == std::wstring::npos)
        return {command, {}};
    const bool quoted = code[start] == L'"';
    const auto end = quoted ? code.find(L'"', start + 1) : code.find_first_of(L" \r\n\t", start);
    return {command, code.substr(start + quoted, end == std::wstring::npos ? end : end - start - quoted)};
}
bool instantNumber(const InstantField& field) {
    const auto [command, name] = instantInstruction(field.code);
    return command == L"MACROBUTTON" && name == L"MTPlaceRef";
}
bool instantNumberingField(const InstantField& field) {
    const auto [command, name] = instantInstruction(field.code);
    return (command == L"MACROBUTTON" &&
            (name == L"MTPlaceRef" || name == L"MTEditEquationSection" || name == L"MTEditEquationSection2")) ||
           (command == L"SEQ" &&
            (name == L"MTEqn" || name == L"MTChap" || name == L"MTSec" || name == L"DMTBNumberOrigin"));
}
bool instantReset(const InstantField& field) {
    const auto [command, name] = instantInstruction(field.code);
    return command == L"SEQ" &&
           (name == L"MTEqn" || name == L"MTChap" || name == L"MTSec" || name == L"DMTBNumberOrigin") &&
           field.code.find(L"\\r") != std::wstring::npos && field.code.find(L"\\h") != std::wstring::npos;
}
bool instantEquationStep(const InstantField& field) {
    const auto [command, name] = instantInstruction(field.code);
    return command == L"SEQ" && name == L"MTEqn" && field.code.find(L"\\h") != std::wstring::npos &&
           field.code.find(L"\\c") == std::wstring::npos && field.code.find(L"\\r") == std::wstring::npos;
}
bool instantMarker(IXMLDOMNode* node) {
    return bool(select(node, L"self::w:bookmarkStart | self::w:bookmarkEnd | self::w:proofErr"));
}
void instantRemove(IXMLDOMNode* node) {
    check(ultraParent(node)->removeChild(node, nullptr), "Remove immediate processing XML");
}
ComPtr<IXMLDOMNode> instantBoundary(IXMLDOMNode* marker) {
    auto run = ultraParent(marker);
    require(select(run.Get(), L"self::w:r") && nodes(run.Get(), L"*[not(self::w:rPr)]").size() == 1,
            "Unsupported shared MathType field boundary");
    return run;
}
ComPtr<IXMLDOMNode> instantSibling(IXMLDOMNode* node, bool before) {
    // 只略过 XML 元素间的排版空白，不跨过正文、注释或其他未知节点。
    ComPtr<IXMLDOMNode> current(node);
    for (;;) {
        ComPtr<IXMLDOMNode> next;
        check(before ? current->get_previousSibling(&next) : current->get_nextSibling(&next),
              "Read adjacent MathType field node");
        if (!next)
            return {};
        DOMNodeType type{};
        check(next->get_nodeType(&type), "Read MathType field node type");
        if (type != NODE_TEXT || nodeText(next.Get()).find_first_not_of(L" \t\r\n") != std::wstring::npos)
            return next;
        current = std::move(next);
    }
}
std::vector<ComPtr<IXMLDOMNode>> instantFieldNodes(const InstantField& field) {
    if (field.simple)
        return {field.first};
    require(field.last != nullptr, "Unclosed MathType field");
    auto first = instantBoundary(field.first.Get()), last = instantBoundary(field.last.Get());
    auto parent = ultraParent(first.Get());
    require(ultraSame(parent.Get(), ultraParent(last.Get()).Get()),
            "MathType field spans unrelated XML containers");
    std::vector<ComPtr<IXMLDOMNode>> fieldNodes;
    for (auto current = first; current;) {
        fieldNodes.push_back(current);
        if (ultraSame(current.Get(), last.Get()))
            return fieldNodes;
        current = instantSibling(current.Get());
    }
    throw std::runtime_error("Could not locate complete MathType field");
}
void instantRemoveNumber(const InstantField& field, bool removeTab, bool exported) {
    const auto fieldNodes = instantFieldNodes(field);
    auto before = instantSibling(fieldNodes.front().Get(), true);
    while (before && instantMarker(before.Get()))
        before = instantSibling(before.Get(), true);
    if (removeTab && before && select(before.Get(), L"self::w:r[w:tab and count(*[not(self::w:rPr)])=1]") &&
        (exported ||
         select(ultraParent(before.Get()).Get(), L"self::w:p[.//w:object/o:OLEObject[@ProgID='Equation.DSMT4']]")))
        instantRemove(before.Get());
    // 只删编号域，保留其中的书签标记，其他书签用法仍有合法位置。
    for (const auto& node : fieldNodes) {
        if (instantMarker(node.Get()))
            continue;
        require(select(node.Get(), L"self::w:r | self::w:fldSimple") &&
                    !select(node.Get(),
                            L".//w:object | .//w:drawing | .//w:bookmarkStart | .//w:bookmarkEnd | .//m:oMath"),
                "MathType numbered field contains content that cannot be safely removed");
        instantRemove(node.Get());
    }
}
void instantFreezeReference(const InstantField& field) {
    const auto fieldNodes = instantFieldNodes(field);
    if (field.simple) {
        require(!ultraBlank(nodeText(field.first.Get())), "Equation reference has no saved result");
        auto parent = ultraParent(field.first.Get());
        for (const auto& child : nodes(field.first.Get(), L"*"))
            check(parent->insertBefore(child.Get(), Value(field.first.Get()).v, nullptr),
                  "Keep saved equation reference");
        instantRemove(field.first.Get());
        return;
    }
    require(field.separator != nullptr, "Equation reference has no saved result");
    const auto separator = instantBoundary(field.separator.Get());
    const auto finish = fieldNodes.back();
    bool result{}, visible{};
    for (const auto& node : fieldNodes) {
        if (instantMarker(node.Get()))
            continue;
        if (result && !ultraSame(node.Get(), finish.Get())) {
            if (auto value = select(node.Get(), L".//w:t[1]"); value && !ultraBlank(nodeText(value.Get())))
                visible = true;
            continue;
        }
        result = ultraSame(node.Get(), separator.Get());
        require(select(node.Get(), L"self::w:r") && !select(node.Get(), L".//w:object | .//w:drawing | .//m:oMath"),
                "Equation reference contains unsupported XML");
        instantRemove(node.Get());
    }
    require(visible, "Equation reference has no saved text");
}

bool isMathEmbed(const std::wstring& code) {
    const auto [command, name] = instantInstruction(code);
    return command == L"EMBED" && _wcsicmp(name.c_str(), L"Equation.DSMT4") == 0;
}
bool singleSimpleEmbed(IXMLDOMNode* field) {
    return isMathEmbed(attribute(field, L"w:instr")) && nodes(field, L"w:r/w:object").size() == 1 &&
           !select(field, L"*[not(self::w:r or self::w:bookmarkStart or self::w:bookmarkEnd or self::w:proofErr)] "
                          L"| w:r/*[not(self::w:rPr or self::w:object)]");
}
InstantEquation instantEquation(IXMLDOMNode* paragraph,
                                const InstantStory& story,
                                const std::vector<ComPtr<IXMLDOMNode>>& excluded) {
    const auto shapes = nodes(paragraph, instantObject);
    if (shapes.size() != 1)
        return {};
    const auto object = ultraParent(shapes.front().Get()), run = ultraParent(object.Get());
    auto simple = select(run.Get(), L"parent::w:fldSimple");
    if (simple && !singleSimpleEmbed(simple.Get()))
        return {};
    auto objectContainer = simple ? simple : run;
    InstantEquation item;
    item.first = objectContainer;
    const InstantField* embed{};
    if (select(run.Get(), L"preceding-sibling::w:r[w:fldChar/@w:fldCharType='separate']")) {
        for (const auto& field : story.fields) {
            const auto [command, name] = instantInstruction(field.code);
            if (command == L"EMBED" && name == L"Equation.DSMT4" && field.separator && field.last &&
                ultraSame(ultraParent(ultraParent(field.first.Get()).Get()).Get(), paragraph)) {
                if (embed)
                    return {};
                embed = &field;
            }
        }
    }
    std::vector<ComPtr<IXMLDOMNode>> objectNodes{objectContainer};
    if (embed) {
        // 手打尾号识别需要独占的域边界。边界与正文共用 run 时保留原文字。
        if (nodes(ultraParent(embed->first.Get()).Get(), L"*[not(self::w:rPr)]").size() != 1 ||
            nodes(ultraParent(embed->last.Get()).Get(), L"*[not(self::w:rPr)]").size() != 1 ||
            !ultraSame(ultraParent(ultraParent(embed->last.Get()).Get()).Get(), paragraph))
            return {};
        objectNodes = instantFieldNodes(*embed);
        if (std::none_of(objectNodes.begin(), objectNodes.end(),
                         [&](const auto& node) { return ultraSame(node.Get(), run.Get()); }))
            return {};
        item.first = objectNodes.front();
    }
    item.last = objectNodes.back();
    bool after{};
    for (const auto& child : nodes(paragraph, L"*")) {
        if (std::any_of(excluded.begin(), excluded.end(),
                        [&](const auto& node) { return ultraSame(node.Get(), child.Get()); }))
            continue;
        if (instantMarker(child.Get()) || select(child.Get(), L"self::w:pPr"))
            continue;
        if (std::any_of(objectNodes.begin(), objectNodes.end(),
                        [&](const auto& node) { return ultraSame(node.Get(), child.Get()); })) {
            if (ultraSame(child.Get(), objectContainer.Get())) {
                if (nodes(run.Get(), L"*[not(self::w:rPr or self::w:lastRenderedPageBreak)]").size() != 1)
                    return {};
                after = true;
            }
            continue;
        }
        if (!select(child.Get(), L"self::w:r"))
            return {};
        for (const auto& node : nodes(child.Get(), L"*[not(self::w:rPr)]")) {
            if (select(node.Get(), L"self::w:lastRenderedPageBreak"))
                continue;
            const bool tab = bool(select(node.Get(), L"self::w:tab"));
            if (!tab && !select(node.Get(), L"self::w:t"))
                return {};
            (after ? item.suffix : item.prefix).push_back(node);
            (after ? item.after : item.before) += tab ? L"\t" : nodeText(node.Get());
        }
    }
    return item;
}
void instantClearTail(IXMLDOMNode* paragraph, size_t offset) {
    // 从独立 LaTeX 或 OMML 后面删除手打尾号，允许公式和尾号共用同一个文本节点。
    for (const auto& node : nodes(paragraph, L"w:r/w:t | w:r/w:tab")) {
        const bool tab = bool(select(node.Get(), L"self::w:tab"));
        const auto value = tab ? std::wstring(L"\t") : nodeText(node.Get());
        if (offset >= value.size()) {
            offset -= value.size();
            continue;
        }
        if (offset)
            ultraText(node.Get(), value.substr(0, offset));
        else
            instantRemove(node.Get());
        offset = 0;
    }
}
void instantManuals(InstantStory& story, InstantResult& result) {
    auto* document = story.document.Get();
    UltraResult ignored;
    for (auto& item : candidates(document, ignored, L"/w:document/w:body/w:p"))
        if (item.manualNumber) {
            instantClearTail(item.paragraph.Get(), item.textStart + item.textLength);
            story.changed = true;
            ++result.changed;
        }
    for (const auto& para : nodes(document, L"/w:document/w:body/w:p[w:r/w:object or w:fldSimple/w:r/w:object]")) {
        InstantStory local;
        instantIndex(local, para.Get());
        const auto item = instantEquation(para.Get(), local);
        if (item.first && classifyFormula(item.before, item.after).manualNumber) {
            for (const auto& node : item.suffix)
                instantRemove(node.Get());
            story.changed = true;
            ++result.changed;
        }
    }
}
bool instantAdjacentMark(IXMLDOMNode* boundary, IXMLDOMNode* mark, bool before) {
    ComPtr<IXMLDOMNode> current(boundary);
    for (;;) {
        auto next = instantSibling(current.Get(), before);
        if (!next)
            return false;
        if (ultraSame(next.Get(), mark))
            return true;
        if (!instantMarker(next.Get()))
            return false;
        current = std::move(next);
    }
}
std::wstring bookmarkKey(std::wstring name) {
    for (auto& letter : name)
        letter = static_cast<wchar_t>(towupper(letter));
    return name;
}
} // namespace package_edit
