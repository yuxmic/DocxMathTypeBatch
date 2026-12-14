// 仅在明确要求时，将普通正文里形如“式(2.12)”的唯一旧编号绑定到新的原生编号。
// 按原有文本片段拆分，不整段回写，也不碰图表编号、已有域、书签范围或其他对象。
#pragma once
#include "instant_package.h"
namespace package_edit {
struct NumberReferenceTarget {
    ComPtr<IXMLDOMNode> first, last;
    std::wstring after, bookmark;
};

std::wstring trimNumberText(const std::wstring& text);
void linkTextReferences(IXMLDOMDocument2* document,
                        const std::vector<ComPtr<IXMLDOMNode>>& paragraphs,
                        std::map<std::wstring, NumberReferenceTarget>& targets,
                        InstantResult& result);
} // namespace package_edit
