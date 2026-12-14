// 普通段落候选保留原 XML 文本片段，供逆序替换和反向规范化复用。
#pragma once
#include "conversion/package_xml.h"

namespace package_edit {
struct UltraTextSlice {
    ComPtr<IXMLDOMNode> text;
    size_t offset{}, length{};
};
struct Candidate {
    ComPtr<IXMLDOMNode> paragraph, container, math;
    size_t bodyBlock{}, textStart{}, textLength{};
    std::wstring alignment{L"center"}, source;
    bool display{}, tex{}, manualNumber{}, standalone{};
    std::vector<UltraTextSlice> slices;
};
std::vector<Candidate> candidates(IXMLDOMDocument2* document,
                                  UltraResult& result,
                                  const wchar_t* paragraphs = L"/w:document/w:body/*",
                                  bool reverse = false);
ComPtr<IXMLDOMNode> replaceCandidate(IXMLDOMDocument2*,
                                     const Candidate& item,
                                     IXMLDOMNode* objectRun,
                                     bool preserveManualNumbers = false);
} // namespace package_edit
