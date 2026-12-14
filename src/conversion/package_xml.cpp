// 仅写入任务的私有副本。读写策略由标准转换、极速转换和编号操作共享。
#include "conversion/package_xml.h"
namespace package_edit {
ComPtr<IXMLDOMNode> select(IXMLDOMNode* node, const wchar_t* query) {
    ComPtr<IXMLDOMNode> found;
    check(node->selectSingleNode(Value(query).v.bstrVal, &found), "Select ultra XML node");
    return found;
}
std::vector<ComPtr<IXMLDOMNode>> nodes(IXMLDOMNode* node, const wchar_t* query) {
    ComPtr<IXMLDOMNodeList> list;
    check(node->selectNodes(Value(query).v.bstrVal, &list), "Select ultra XML nodes");
    long count{};
    check(list->get_length(&count), "Ultra XML count");
    std::vector<ComPtr<IXMLDOMNode>> found;
    for (long i = 0; i < count; ++i) {
        ComPtr<IXMLDOMNode> value;
        check(list->get_item(i, &value), "Ultra XML item");
        found.push_back(std::move(value));
    }
    return found;
}
std::wstring nodeText(IXMLDOMNode* node) {
    Value value;
    value.v.vt = VT_BSTR;
    check(node->get_text(&value.v.bstrVal), "Ultra XML text");
    return value.v.bstrVal ? value.v.bstrVal : L"";
}
std::wstring nodeXml(IXMLDOMNode* node) {
    Value value;
    value.v.vt = VT_BSTR;
    check(node->get_xml(&value.v.bstrVal), "Ultra XML serialization");
    return value.v.bstrVal;
}
std::wstring attribute(IXMLDOMNode* node, const wchar_t* name, const wchar_t* fallback) {
    auto value = select(node, (L"@" + std::wstring(name)).c_str());
    return value ? nodeText(value.Get()) : fallback;
}
ComPtr<IXMLDOMNode> importXml(IXMLDOMDocument2* document, const std::wstring& fragment) {
    auto parsed = xmlDocument(L"<root " + std::wstring(namespaces) + L">" + fragment + L"</root>");
    auto child = select(parsed.Get(), L"/root/*[1]");
    ComPtr<IXMLDOMDocument3> owner;
    check(document->QueryInterface(IID_PPV_ARGS(&owner)), "Ultra DOM owner");
    ComPtr<IXMLDOMNode> copied;
    check(owner->importNode(child.Get(), VARIANT_TRUE, &copied), "Import ultra XML");
    return copied;
}
void append(IXMLDOMNode* parent, IXMLDOMNode* child) {
    check(parent->appendChild(child, nullptr), "Append ultra XML");
}
void appendXml(IXMLDOMDocument2* document, IXMLDOMNode* parent, const std::wstring& fragment) {
    // 同一片段可包含多个相邻节点，编号整体只解析及导入一次。
    auto group = importXml(document, L"<root>" + fragment + L"</root>");
    for (auto& child : nodes(group.Get(), L"*"))
        append(parent, child.Get());
}
ComPtr<IXMLDOMDocument2> partXml(IOpcPart* part) {
    ComPtr<IStream> stream;
    check(part->GetContentStream(&stream), "Read ultra XML part");
    auto document = xmlDocument(L"<root/>");
    Value source;
    source.v.vt = VT_UNKNOWN;
    source.v.punkVal = stream.Get();
    stream->AddRef();
    VARIANT_BOOL loaded{};
    check(document->load(source.v, &loaded), "Load ultra XML part");
    require(loaded != VARIANT_FALSE, "Valid ultra XML part");
    check(document->setProperty(Value(L"SelectionNamespaces").v.bstrVal, Value(namespaces).v),
          "Ultra XML namespaces");
    return document;
}
void writeXml(IOpcPart* part, IXMLDOMDocument2* document) {
    ComPtr<IStream> stream;
    check(part->GetContentStream(&stream), "Ultra XML output stream");
    ULARGE_INTEGER zero{};
    check(stream->SetSize(zero), "Replace ultra XML bytes");
    LARGE_INTEGER start{};
    check(stream->Seek(start, STREAM_SEEK_SET, nullptr), "Rewind ultra XML output");
    Value target;
    target.v.vt = VT_UNKNOWN;
    target.v.punkVal = stream.Get();
    stream->AddRef();
    check(document->save(target.v), "Write ultra XML part");
}
ComPtr<IOpcPartUri> partUri(IOpcFactory* factory, const std::wstring& path) {
    ComPtr<IOpcPartUri> uri;
    check(factory->CreatePartUri(path.c_str(), &uri), "Ultra part URI");
    return uri;
}
ComPtr<IOpcPart> findPart(IOpcFactory* factory, IOpcPartSet* parts, const wchar_t* path) {
    auto uri = partUri(factory, path);
    BOOL exists{};
    check(parts->PartExists(uri.Get(), &exists), "Find ultra part");
    if (!exists)
        return {};
    ComPtr<IOpcPart> part;
    check(parts->GetPart(uri.Get(), &part), "Open ultra part");
    return part;
}
ComPtr<IOpcPart>
createPart(IOpcFactory* factory, IOpcPartSet* parts, const std::wstring& path, const wchar_t* type) {
    auto uri = partUri(factory, path);
    ComPtr<IOpcPart> part;
    check(parts->CreatePart(uri.Get(), type, OPC_COMPRESSION_NORMAL, &part), "Create ultra part");
    return part;
}
void relationship(IOpcFactory* factory,
                  IOpcRelationshipSet* relations,
                  const std::wstring& id,
                  const wchar_t* kind,
                  const std::wstring& path) {
    auto uri = partUri(factory, path);
    ComPtr<IOpcRelationship> relation;
    check(
        relations->CreateRelationship(
            id.c_str(),
            (L"http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + std::wstring(kind)).c_str(),
            uri.Get(), OPC_URI_TARGET_MODE_INTERNAL, &relation),
        "Create ultra relationship");
}
void assetPart(IOpcFactory* factory,
               IOpcPartSet* parts,
               const std::wstring& path,
               const wchar_t* type,
               const std::vector<unsigned char>& bytes) {
    auto part = createPart(factory, parts, path, type);
    ComPtr<IStream> stream;
    check(part->GetContentStream(&stream), "Ultra asset stream");
    ULONG written{};
    check(stream->Write(bytes.data(), static_cast<ULONG>(bytes.size()), &written), "Write ultra asset");
    require(written == bytes.size(), "Complete ultra asset");
}
void writePrivatePackage(IOpcFactory* factory,
                         ComPtr<IOpcPackage>& package,
                         ComPtr<IStream>& input,
                         const std::wstring& candidate) {
    ComPtr<IStream> output;
    check(CreateStreamOnHGlobal(nullptr, TRUE, &output), "Allocate edited document package");
    check(factory->WritePackageToStream(package.Get(), OPC_WRITE_DEFAULT, output.Get()),
          "Serialize edited document package");
    // 数据完全序列化并释放输入后才覆盖私有副本，原件和上一次结果均不参与写入。
    package.Reset();
    input.Reset();
    LARGE_INTEGER zero{};
    check(output->Seek(zero, STREAM_SEEK_SET, nullptr), "Rewind edited package");
    ComPtr<IStream> destination;
    check(factory->CreateStreamOnFile(candidate.c_str(), OPC_STREAM_IO_WRITE, nullptr, 0, &destination),
          "Write private edited package");
    ULARGE_INTEGER all{};
    all.QuadPart = ~0ULL;
    check(output->CopyTo(destination.Get(), all, nullptr, nullptr), "Complete edited package write");
}
void requireEditablePackage(IOpcFactory* factory, IOpcPartSet* parts) {
    auto settingsPart = findPart(factory, parts, L"/word/settings.xml");
    if (settingsPart) {
        auto settings = partXml(settingsPart.Get());
        require(!select(settings.Get(), L"//w:documentProtection"), "Protected document cannot be converted");
        require(!select(settings.Get(), L"//w:trackRevisions[not(@w:val='0' or @w:val='false' or @w:val='off')]"),
                "Disable revision tracking in source before batch conversion");
    }
}
bool ultraBlank(const std::wstring& value) {
    return whitespaceOnly(value);
}
ComPtr<IXMLDOMNode> ultraClone(IXMLDOMNode* node, bool deep) {
    ComPtr<IXMLDOMNode> copy;
    check(node->cloneNode(deep ? VARIANT_TRUE : VARIANT_FALSE, &copy), "Clone ultra source node");
    return copy;
}
ComPtr<IXMLDOMNode> ultraParent(IXMLDOMNode* node) {
    ComPtr<IXMLDOMNode> parent;
    check(node->get_parentNode(&parent), "Ultra source parent");
    return parent;
}
bool ultraSame(IXMLDOMNode* left, IXMLDOMNode* right) {
    ComPtr<IUnknown> a, b;
    check(left->QueryInterface(IID_PPV_ARGS(&a)), "Ultra node identity");
    check(right->QueryInterface(IID_PPV_ARGS(&b)), "Ultra node identity");
    return a.Get() == b.Get();
}
void ultraAfter(IXMLDOMNode* previous, IXMLDOMNode* node) {
    auto parent = ultraParent(previous);
    ComPtr<IXMLDOMNode> next;
    check(previous->get_nextSibling(&next), "Next ultra source node");
    if (next)
        check(parent->insertBefore(node, Value(next.Get()).v, nullptr), "Insert ultra source sibling");
    else
        append(parent.Get(), node);
}
void ultraText(IXMLDOMNode* node, const std::wstring& value) {
    check(node->put_text(Value(value.c_str()).v.bstrVal), "Replace ultra text fragment");
    ComPtr<IXMLDOMElement> element;
    check(node->QueryInterface(IID_PPV_ARGS(&element)), "Ultra text element");
    // 原来的段中空格在切开 run 后可能成为首尾空格，必须显式保留。
    check(element->setAttribute(Value(L"xml:space").v.bstrVal, Value(L"preserve").v),
          "Preserve surrounding spaces");
}

} // namespace package_edit
