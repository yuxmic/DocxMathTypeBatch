// DOCX 包读写和 XML 节点操作。共享代码不依赖 Word.Application 或界面。
#pragma once
#include "docx_package.h"
#include "conversion/tex_delimiters.h"
#include "ultra_conversion.h"

namespace package_edit {
inline constexpr const wchar_t* namespaces =
    L"xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' "
    L"xmlns:m='http://schemas.openxmlformats.org/officeDocument/2006/math' xmlns:v='urn:schemas-microsoft-com:vml' "
    L"xmlns:o='urn:schemas-microsoft-com:office:office' "
    L"xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' "
    L"xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'";
ComPtr<IXMLDOMNode> select(IXMLDOMNode* node, const wchar_t* query);
std::vector<ComPtr<IXMLDOMNode>> nodes(IXMLDOMNode* node, const wchar_t* query);
std::wstring nodeText(IXMLDOMNode* node);
std::wstring nodeXml(IXMLDOMNode* node);
std::wstring attribute(IXMLDOMNode* node, const wchar_t* name, const wchar_t* fallback = L"");
ComPtr<IXMLDOMNode> importXml(IXMLDOMDocument2* document, const std::wstring& fragment);
void append(IXMLDOMNode* parent, IXMLDOMNode* child);
void appendXml(IXMLDOMDocument2* document, IXMLDOMNode* parent, const std::wstring& fragment);
ComPtr<IXMLDOMDocument2> partXml(IOpcPart* part);
void writeXml(IOpcPart* part, IXMLDOMDocument2* document);
ComPtr<IOpcPartUri> partUri(IOpcFactory* factory, const std::wstring& path);
ComPtr<IOpcPart> findPart(IOpcFactory* factory, IOpcPartSet* parts, const wchar_t* path);
ComPtr<IOpcPart>
createPart(IOpcFactory* factory, IOpcPartSet* parts, const std::wstring& path, const wchar_t* type);
void relationship(IOpcFactory* factory,
                  IOpcRelationshipSet* relations,
                  const std::wstring& id,
                  const wchar_t* kind,
                  const std::wstring& path);
void assetPart(IOpcFactory* factory,
               IOpcPartSet* parts,
               const std::wstring& path,
               const wchar_t* type,
               const std::vector<unsigned char>& bytes);
void writePrivatePackage(IOpcFactory* factory,
                         ComPtr<IOpcPackage>& package,
                         ComPtr<IStream>& input,
                         const std::wstring& candidate);
void requireEditablePackage(IOpcFactory* factory, IOpcPartSet* parts);
bool ultraBlank(const std::wstring& value);
ComPtr<IXMLDOMNode> ultraClone(IXMLDOMNode* node, bool deep = true);
ComPtr<IXMLDOMNode> ultraParent(IXMLDOMNode* node);
bool ultraSame(IXMLDOMNode* left, IXMLDOMNode* right);
void ultraAfter(IXMLDOMNode* previous, IXMLDOMNode* node);
void ultraText(IXMLDOMNode* node, const std::wstring& value);
} // namespace package_edit
