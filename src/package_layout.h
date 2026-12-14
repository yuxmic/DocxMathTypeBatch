// 段落缩进与可用版心由编号处理和极速正文排版共用。
#pragma once
#include "conversion/package_xml.h"
namespace package_edit {

struct EquationMargins {
    long left{}, right{};
    bool unknownLeft{}, unknownRight{};
    std::set<long> inheritedTabs;
    void inherit(IXMLDOMNode* ind) {
        if (!ind)
            return;
        auto read = [&](const wchar_t* modern, const wchar_t* legacy, long& value, bool& unknown) {
            auto amount = attribute(ind, modern, attribute(ind, legacy).c_str());
            auto chars = attribute(ind, (std::wstring(modern) + L"Chars").c_str(),
                                   attribute(ind, (std::wstring(legacy) + L"Chars").c_str()).c_str());
            if (!amount.empty()) {
                value = std::stol(amount);
                unknown = false;
            } else if (!chars.empty()) {
                // 仅有字符单位时无法脱离 Word 得知实际网格宽度。
                unknown = std::stol(chars) != 0;
                if (!unknown)
                    value = 0;
            }
        };
        read(L"w:start", L"w:left", left, unknownLeft);
        read(L"w:end", L"w:right", right, unknownRight);
    }
    void inheritStyle(IXMLDOMNode* props) {
        if (!props)
            return;
        inherit(select(props, L"w:ind").Get());
        for (const auto& stop : nodes(props, L"w:tabs/w:tab[@w:pos]")) {
            const auto pos = std::stol(attribute(stop.Get(), L"w:pos"));
            if (attribute(stop.Get(), L"w:val") == L"clear")
                inheritedTabs.erase(pos);
            else
                inheritedTabs.insert(pos);
        }
    }
    bool usable(long width) const { return !unknownLeft && !unknownRight && width > 0 && width - right > left; }
};

struct ParagraphIndents {
    EquationMargins defaults;
    std::wstring normal;
    std::map<std::wstring, ComPtr<IXMLDOMNode>> styles;

    explicit ParagraphIndents(IXMLDOMDocument2* document = nullptr) {
        if (!document)
            return;
        defaults.inheritStyle(select(document, L"/w:styles/w:docDefaults/w:pPrDefault/w:pPr").Get());
        for (const auto& style : nodes(document, L"/w:styles/w:style[@w:type='paragraph']")) {
            const auto id = attribute(style.Get(), L"w:styleId");
            styles.emplace(id, style);
            const auto value = attribute(style.Get(), L"w:default");
            if (value == L"1" || value == L"true" || value == L"on")
                normal = id;
        }
    }
    EquationMargins resolve(IXMLDOMNode* paragraph) const {
        auto margins = defaults;
        auto style = select(paragraph, L"w:pPr/w:pStyle");
        auto id = style ? attribute(style.Get(), L"w:val") : normal;
        std::vector<IXMLDOMNode*> chain;
        while (!id.empty()) {
            auto entry = styles.find(id);
            if (entry == styles.end())
                break;
            require(chain.size() < styles.size(), "Cyclic paragraph style");
            chain.push_back(entry->second.Get());
            auto base = select(chain.back(), L"w:basedOn");
            id = base ? attribute(base.Get(), L"w:val") : L"";
        }
        for (auto it = chain.rbegin(); it != chain.rend(); ++it)
            margins.inheritStyle(select(*it, L"w:pPr").Get());
        margins.inherit(select(paragraph, L"w:pPr/w:ind").Get());
        return margins;
    }
};

inline void layout(IXMLDOMDocument2* document,
                   IXMLDOMNode* p,
                   const std::wstring& alignment,
                   long width,
                   const EquationMargins& margins = {}) {
    auto props = select(p, L"w:pPr");
    if (!props) {
        props = importXml(document, L"<w:pPr/>");
        ComPtr<IXMLDOMNode> first;
        check(p->get_firstChild(&first), "First paragraph node");
        check(p->insertBefore(props.Get(), Value(first.Get()).v, nullptr), "Insert paragraph properties");
    }
    // Word 将样式制表位和段落制表位合并。显式取消旧位置，以免第二个 Tab 落在公式中央。
    std::map<long, const wchar_t*> stops;
    if (width) {
        for (long pos : margins.inheritedTabs)
            stops[pos] = L"clear";
        for (const auto& stop : nodes(props.Get(), L"w:tabs/w:tab[@w:val='clear' and @w:pos]"))
            stops[std::stol(attribute(stop.Get(), L"w:pos"))] = L"clear";
    }
    for (auto& child : nodes(props.Get(), width ? L"w:jc | w:tabs" : L"w:jc"))
        check(props->removeChild(child.Get(), nullptr), "Replace equation layout properties");
    auto insert = [&](const std::wstring& xml, const wchar_t* before) {
        auto element = importXml(document, xml);
        auto next = select(props.Get(), before);
        if (next)
            check(props->insertBefore(element.Get(), Value(next.Get()).v, nullptr), "Order paragraph properties");
        else
            append(props.Get(), element.Get());
    };
    if (width) {
        require(margins.usable(width), "EQUATION_INDENT_UNSUPPORTED");
        const long right = width - margins.right;
        const long center = (margins.left + right) / 2;
        stops[center] = L"center";
        stops[right] = L"right";
        std::wstring tabs = L"<w:tabs>";
        for (const auto& [pos, kind] : stops)
            tabs += std::wstring(L"<w:tab w:val='") + kind + L"' w:pos='" + std::to_wstring(pos) + L"'/>";
        insert(tabs + L"</w:tabs>", L"w:spacing | w:ind | w:contextualSpacing | w:rPr | w:sectPr | w:pPrChange");
    }
    auto ind = select(props.Get(), L"w:ind");
    if (ind) {
        ComPtr<IXMLDOMElement> element;
        check(ind.As(&element), "Read equation indentation");
        for (const auto* name : {L"w:firstLine", L"w:firstLineChars", L"w:hanging", L"w:hangingChars"})
            check(element->removeAttribute(Value(name).v.bstrVal), "Clear first line indentation");
        check(element->setAttribute(Value(L"w:firstLine").v.bstrVal, Value(L"0").v), "Reset equation first line");
    } else
        insert(L"<w:ind w:firstLine='0'/>", L"w:contextualSpacing | w:rPr | w:sectPr | w:pPrChange");
    insert(L"<w:jc w:val='" + (width ? std::wstring(L"left") : alignment) + L"'/>",
           L"w:textDirection | w:textAlignment | w:outlineLvl | w:rPr | w:sectPr | w:pPrChange");
}
} // namespace package_edit
