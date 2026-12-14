// 编号统一入口。先读取可编辑的文档包，再根据动作决定是否写回。
#include "instant_package.h"
using namespace package_edit;
static bool processNumberPackage(const std::wstring& candidate,
                                 const InstantOptions& options,
                                 InstantResult& result,
                                 const ExportedFormulas* exported) {
    if (options.action != InstantAction::RemoveNumbers && options.action != InstantAction::AddRightNumbers &&
        options.action != InstantAction::RebuildNumbers)
        return false;
    check(OleInitialize(nullptr), "Initialize instant DOCX processing");
    struct Apartment {
        ~Apartment() { OleUninitialize(); }
    } apartment;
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
    requireEditablePackage(factory.Get(), parts.Get());
    std::vector<InstantStory> stories;
    auto main = findPart(factory.Get(), parts.Get(), L"/word/document.xml");
    require(main != nullptr, "Immediate processing main document exists");
    stories.push_back({main, partXml(main.Get())});
    main.Reset();
    if (options.action == InstantAction::RebuildNumbers) {
        std::puts("UI_PHASE REBUILD_NUMBERS");
        auto* document = stories.front().document.Get();
        auto stylesPart = findPart(factory.Get(), parts.Get(), L"/word/styles.xml");
        auto styles = stylesPart ? partXml(stylesPart.Get()) : ComPtr<IXMLDOMDocument2>();
        if (options.recognizeHeadings) {
            auto listsPart = findPart(factory.Get(), parts.Get(), L"/word/numbering.xml");
            auto lists = listsPart ? partXml(listsPart.Get()) : ComPtr<IXMLDOMDocument2>();
            rebuildHeadingBreaks(document, styles.Get(), lists.Get(), options.numbering, result);
        }
        const bool hasBreaks = rebuildRightNumbers(document, result, options.numbering, styles.Get());
        // 审查只在内存里模拟同一套重排，任何文档部件都不写回。
        if (result.review && result.review->audit)
            return true;
        if (hasBreaks) {
            if (styles) {
                auto sectionStyle =
                    select(styles.Get(), L"/w:styles/w:style[@w:type='character' and "
                                         L"(w:name/@w:val='MTEquationSection' or @w:styleId='MTEquationSection')]");
                if (!sectionStyle) {
                    sectionStyle = importXml(
                        styles.Get(),
                        L"<w:style w:type='character' w:customStyle='1' w:styleId='MTEquationSection'><w:name "
                        L"w:val='MTEquationSection'/><w:rPr><w:color w:val='FF0000'/></w:rPr></w:style>");
                    append(select(styles.Get(), L"/w:styles").Get(), sectionStyle.Get());
                }
                if (ensureHidden(styles.Get(), sectionStyle.Get(), true)) {
                    writeXml(stylesPart.Get(), styles.Get());
                    result.hiddenChanged = true;
                }
            }
        }
        if (options.numbering.custom || options.numbering.format != L"(#E1)")
            result.formatted = result.changed;
        stories.front().changed =
            result.changed || result.chapterBreaks || result.removedBreaks || result.hiddenChanged;
    } else if (options.action == InstantAction::AddRightNumbers) {
        instantIndex(stories.front());
        auto stylePart = findPart(factory.Get(), parts.Get(), L"/word/styles.xml");
        auto styles = stylePart ? partXml(stylePart.Get()) : ComPtr<IXMLDOMDocument2>();
        if (!instantAddNumbers(stories.front(), options.numbering, result, styles.Get()))
            return false;
    } else {
        erasePackageNumbers(parts.Get(), stories, result, exported);
    }
    taskPulse();
    require(!taskCancelled(), "TASK_CANCELLED");
    if (result.changed || result.chapterBreaks || result.removedBreaks || result.hiddenChanged) {
        if (options.action != InstantAction::RemoveNumbers &&
            (result.changed || result.chapterBreaks || result.removedBreaks))
            numberProperties(factory.Get(), package.Get(), parts.Get(),
                             L"instant" + std::to_wstring(GetTickCount64()), options.numbering);
        for (const auto& story : stories)
            if (story.changed)
                writeXml(story.part.Get(), story.document.Get());
        stories.clear();
        parts.Reset();
        writePrivatePackage(factory.Get(), package, input, candidate);
    }
    return true;
}
bool processInstantPackage(const std::wstring& candidate, const InstantOptions& options, InstantResult& result) {
    return processNumberPackage(candidate, options, result, nullptr);
}
InstantResult removeExportedNumbers(const std::wstring& candidate, const ExportedFormulas& exported) {
    InstantResult result;
    if (!exported.empty())
        processNumberPackage(candidate, {InstantAction::RemoveNumbers}, result, &exported);
    return result;
}
