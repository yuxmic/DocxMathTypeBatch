// 在 DOCX 中定位普通段落和可写的文本片段，保留域、书签和对象边界。
#include "ultra_source.h"
namespace package_edit {
struct UltraTextPiece {
    ComPtr<IXMLDOMNode> node;
    size_t start{}, length{};
};
void ultraTexCandidates(IXMLDOMNode* paragraph,
                        size_t block,
                        const std::wstring& text,
                        const std::vector<UltraTextPiece>& pieces,
                        size_t paragraphOffset,
                        std::vector<Candidate>& selected,
                        UltraResult& result,
                        bool reverse,
                        bool wholeParagraph) {
    if (!hasTexMarkers(text))
        return;
    require(text.size() <= LONG_MAX, "DOCX paragraph exceeds supported character range");
    const auto end = static_cast<long>(text.size());
    size_t pieceIndex{};
    const auto read = [&](long start, long stop) { return text.substr(start, stop - start); };
    const auto emit = [&](TexMatch match) {
        const auto begin = static_cast<size_t>(match.span.start);
        const auto finish = static_cast<size_t>(match.span.end);
        if (match.kind == TokenKind::RepairedBracketOpen && match.reason.empty() &&
            !classifyFormula(std::wstring_view(text).substr(0, begin), std::wstring_view(text).substr(finish))
                 .standalone)
            match.reason = L"UNSAFE_MISSING_DELIMITER";
        if (!match.reason.empty()) {
            result.problems.push_back({block, text.substr(begin, finish - begin), std::move(match.reason), true});
            return;
        }
        Candidate item;
        item.paragraph = paragraph;
        item.bodyBlock = block;
        item.tex = true;
        // 反向只规范定界符。正向根据完整的段落上下文决定是否单独排版。
        item.display = reverse && delimiterDisplay(match.kind);
        item.source = std::move(match.source);
        item.textStart = paragraphOffset + begin;
        item.textLength = finish - begin;
        while (pieceIndex < pieces.size() && pieces[pieceIndex].start + pieces[pieceIndex].length <= begin)
            ++pieceIndex;
        for (size_t i = pieceIndex; i < pieces.size(); ++i) {
            const auto& piece = pieces[i];
            if (piece.start >= finish)
                break;
            const size_t start = std::max(begin, piece.start), stop = std::min(finish, piece.start + piece.length);
            if (start < stop)
                item.slices.push_back({piece.node, start - piece.start, stop - start});
        }
        selected.push_back(std::move(item));
    };
    const auto pending = matchDelimiters(textTokens(text, !reverse && wholeParagraph), end, read, emit);
    if (pending)
        emit(rejectedFormula(*pending, end,
                             unmatchedReason(pending->kind, std::wstring_view(text).substr(pending->span.end))));
}

std::vector<Candidate>
candidates(IXMLDOMDocument2* document, UltraResult& result, const wchar_t* paragraphs, bool reverse) {
    std::vector<Candidate> selected;
    size_t block{};
    long fieldDepth{};
    for (auto& paragraph : nodes(document, paragraphs)) {
        ++block;
        if (!select(paragraph.Get(), L"self::w:p"))
            continue;
        const auto first = selected.size();
        std::wstring text, paragraphText;
        std::vector<UltraTextPiece> pieces;
        bool ordinary = true, hasTabs = false;
        auto flush = [&](bool complete = false) {
            ultraTexCandidates(paragraph.Get(), block, text, pieces, paragraphText.size() - text.size(), selected,
                               result, reverse, complete && ordinary && paragraphText.size() == text.size());
            text.clear();
            pieces.clear();
        };
        auto addMath = [&](IXMLDOMNode* math, IXMLDOMNode* container, bool display) {
            Candidate item;
            item.paragraph = paragraph;
            item.math = math;
            item.container = container;
            item.bodyBlock = block;
            item.display = display;
            item.source = nodeText(math);
            item.textStart = paragraphText.size();
            auto alignment = select(container, L"m:oMathParaPr/m:jc/@m:val");
            if (alignment) {
                auto value = nodeText(alignment.Get());
                if (value == L"left" || value == L"right")
                    item.alignment = std::move(value);
            }
            selected.push_back(std::move(item));
            ++result.remaining;
        };
        for (auto& child : nodes(paragraph.Get(), L"*")) {
            if (select(child.Get(),
                       L"self::w:pPr | self::w:bookmarkStart | self::w:bookmarkEnd | self::w:proofErr"))
                continue;
            if (select(child.Get(), L"self::w:r")) {
                for (auto& entry : nodes(child.Get(), L"*")) {
                    if (select(entry.Get(), L"self::w:rPr"))
                        continue;
                    if (select(entry.Get(), L"self::w:t") && fieldDepth == 0) {
                        auto value = nodeText(entry.Get());
                        pieces.push_back({entry, text.size(), value.size()});
                        text += value;
                        paragraphText += value;
                        continue;
                    }
                    // Tab 仍是 LaTeX 拼接边界，但独立公式外侧可作为编号分隔空白。
                    if (select(entry.Get(), L"self::w:tab") && fieldDepth == 0) {
                        flush();
                        paragraphText += L'\t';
                        hasTabs = true;
                        continue;
                    }
                    flush();
                    ordinary = false;
                    if (select(entry.Get(), L"self::w:fldChar")) {
                        const auto kind = attribute(entry.Get(), L"w:fldCharType");
                        if (kind == L"begin")
                            ++fieldDepth;
                        else if (kind == L"end" && fieldDepth)
                            --fieldDepth;
                    }
                }
                continue;
            }
            flush();
            if (!reverse && !fieldDepth && select(child.Get(), L"self::m:oMath")) {
                addMath(child.Get(), child.Get(), false);
                continue;
            }
            if (!reverse && !fieldDepth && select(child.Get(), L"self::m:oMathPara")) {
                for (auto& math : nodes(child.Get(), L"m:oMath"))
                    addMath(math.Get(), child.Get(), true);
                continue;
            }
            // 域、内容控件、修订和额外容器是扫描边界，不读取其内部文本。
            ordinary = false;
        }
        flush(true);
        if (selected.size() == first + 1) {
            auto& item = selected.back();
            const std::wstring_view view = paragraphText;
            const auto placement =
                classifyFormula(view.substr(0, item.textStart), view.substr(item.textStart + item.textLength));
            item.manualNumber = ordinary && placement.manualNumber;
            item.standalone = placement.standalone && (!placement.manualNumber || ordinary);
            // Tab 仍阻断 XML 文本拼接，不能为升级显示样式而拆出空段。
            if (!reverse && ordinary && item.standalone && (item.manualNumber || !hasTabs))
                item.display = true;
        }
    }
    return selected;
}

bool ultraVisible(IXMLDOMNode* node) {
    if (select(node, L"self::w:pPr | self::w:bookmarkStart | self::w:bookmarkEnd | self::w:proofErr"))
        return false;
    if (select(node, L"self::w:r"))
        return !ultraBlank(nodeText(node)) || select(node, L"*[not(self::w:rPr or self::w:t)]") != nullptr;
    return true;
}
ComPtr<IXMLDOMNode> ultraNewParagraph(IXMLDOMNode* paragraph) {
    auto copy = ultraClone(paragraph, false);
    ComPtr<IXMLDOMElement> element;
    check(copy.As(&element), "Split paragraph element");
    for (auto& id : nodes(copy.Get(), L"@*[local-name()='paraId' or local-name()='textId']")) {
        Value name;
        name.v.vt = VT_BSTR;
        check(id->get_nodeName(&name.v.bstrVal), "Paragraph identity name");
        check(element->removeAttribute(name.v.bstrVal), "Do not clone unique paragraph identity");
    }
    auto props = select(paragraph, L"w:pPr");
    if (props) {
        props = ultraClone(props.Get());
        for (auto& extra : nodes(props.Get(), L"w:sectPr | w:pageBreakBefore | w:numPr"))
            check(props->removeChild(extra.Get(), nullptr), "Keep section, page break and list number once");
        append(copy.Get(), props.Get());
    }
    return copy;
}
ComPtr<IXMLDOMNode> ultraDisplayParagraph(IXMLDOMNode* paragraph, IXMLDOMNode* run) {
    auto children = nodes(paragraph, L"*");
    size_t at{};
    while (at < children.size() && !ultraSame(children[at].Get(), run))
        ++at;
    require(at < children.size(), "Ultra equation belongs to paragraph");
    bool prefix{}, suffix{};
    for (size_t i = 0; i < at; ++i)
        prefix = prefix || ultraVisible(children[i].Get());
    for (size_t i = at + 1; i < children.size(); ++i)
        suffix = suffix || ultraVisible(children[i].Get());
    ComPtr<IXMLDOMNode> formula = paragraph, tail;
    if (suffix) {
        tail = ultraNewParagraph(paragraph);
        for (size_t i = at + 1; i < children.size(); ++i)
            append(tail.Get(), children[i].Get());
        ultraAfter(paragraph, tail.Get());
    }
    if (prefix) {
        formula = ultraNewParagraph(paragraph);
        append(formula.Get(), run);
        ultraAfter(paragraph, formula.Get());
    }
    // 分段只保留一个节属性，并放在最后一段，避免意外产生新节。
    auto last = tail ? tail : formula;
    auto section = select(paragraph, L"w:pPr/w:sectPr");
    if (section && !ultraSame(last.Get(), paragraph)) {
        auto props = select(last.Get(), L"w:pPr");
        append(props.Get(), section.Get());
    }
    return formula;
}

// 必须按候选的逆序调用：先处理后面的文本，前面各片段的字符偏移才始终有效。
ComPtr<IXMLDOMNode>
replaceCandidate(IXMLDOMDocument2*, const Candidate& item, IXMLDOMNode* objectRun, bool preserveManualNumbers) {
    ComPtr<IXMLDOMNode> paragraph;
    if (item.tex) {
        const auto& first = item.slices.front();
        auto run = ultraParent(first.text.Get());
        paragraph = ultraParent(run.Get());
        for (const auto& slice : item.slices) {
            auto value = nodeText(slice.text.Get());
            value.erase(slice.offset, slice.length);
            ultraText(slice.text.Get(), value);
        }
        auto tail = ultraClone(run.Get(), false);
        auto props = select(run.Get(), L"w:rPr");
        if (props)
            append(tail.Get(), ultraClone(props.Get()).Get());
        auto value = nodeText(first.text.Get());
        auto remainder = ultraClone(first.text.Get());
        ultraText(remainder.Get(), value.substr(first.offset));
        ultraText(first.text.Get(), value.substr(0, first.offset));
        append(tail.Get(), remainder.Get());
        ComPtr<IXMLDOMNode> child;
        check(first.text->get_nextSibling(&child), "Following TeX run content");
        while (child) {
            ComPtr<IXMLDOMNode> next;
            check(child->get_nextSibling(&next), "Next TeX run content");
            append(tail.Get(), child.Get());
            child = std::move(next);
        }
        ultraAfter(run.Get(), objectRun);
        ultraAfter(objectRun, tail.Get());
    } else {
        auto parent = ultraParent(item.math.Get());
        if (select(parent.Get(), L"self::m:oMathPara")) {
            paragraph = ultraParent(parent.Get());
            auto tail = ultraClone(parent.Get(), false);
            auto props = select(parent.Get(), L"m:oMathParaPr");
            if (props)
                append(tail.Get(), ultraClone(props.Get()).Get());
            ComPtr<IXMLDOMNode> child;
            check(item.math->get_nextSibling(&child), "Following display OMML");
            while (child) {
                ComPtr<IXMLDOMNode> next;
                check(child->get_nextSibling(&next), "Next display OMML");
                append(tail.Get(), child.Get());
                child = std::move(next);
            }
            check(parent->removeChild(item.math.Get(), nullptr), "Remove converted display OMML");
            ultraAfter(parent.Get(), objectRun);
            if (select(tail.Get(), L"m:oMath"))
                ultraAfter(objectRun, tail.Get());
            if (!select(parent.Get(), L"m:oMath"))
                check(paragraph->removeChild(parent.Get(), nullptr), "Remove empty display wrapper");
        } else {
            paragraph = parent;
            check(paragraph->replaceChild(objectRun, item.math.Get(), nullptr), "Replace inline OMML");
        }
    }
    // 需要后续关联引用时，旧尾号和公式必须留在同一段内。
    if (item.manualNumber && preserveManualNumbers)
        return paragraph;
    // 仅成功替换、整段只有一式和手动尾号时清理；失败候选完全不改原节点。
    if (item.manualNumber)
        for (auto& node : nodes(paragraph.Get(), L"w:r/w:t | w:r/w:tab"))
            check(ultraParent(node.Get())->removeChild(node.Get(), nullptr),
                  "Remove manual equation number and whitespace");
    return item.display ? ultraDisplayParagraph(paragraph.Get(), objectRun) : paragraph;
}
} // namespace package_edit
