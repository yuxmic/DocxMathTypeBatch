// 正文 LaTeX 与 OMML 的原生包路径；一次扫描、独立资产、逆序替换。
#include "ultra_conversion.h"
#include "equation_styles.h"
#include "equation_import.h"
#include "instant_options.h"
#include "numbering_rules.h"
#include "omml_adapter.h"
#include "omml_tex.h"
#include <set>
#include <sstream>
#include <array>
#include "instant_package.h"
using namespace package_edit;
namespace {
std::wstring stylesheetPath() {
    std::wstring path(32768, L'\0');
    DWORD length = static_cast<DWORD>(path.size() * sizeof(wchar_t));
    require(RegGetValueW(HKEY_LOCAL_MACHINE, L"SOFTWARE\\Microsoft\\Office\\ClickToRun\\Configuration",
                         L"InstallationPath", RRF_RT_REG_SZ, nullptr, path.data(), &length) == ERROR_SUCCESS,
            "OFFICE_OMML_TRANSFORM_MISSING");
    path.resize(wcslen(path.c_str()));
    return path + L"\\root\\Office16\\OMML2MML.XSL";
}
void checkCancelled(const UltraOptions& options) {
    taskPulse();
    require(!taskCancelled() && (options.stopFile.empty() ||
                                 GetFileAttributesW(options.stopFile.c_str()) == INVALID_FILE_ATTRIBUTES),
            "TASK_CANCELLED");
}
#include "ultra_reverse.h"

// 每个任务共享两个样式模板和一份缓存。每次导入都使用独立的 MathType 对象。
class UltraImports {
    MathTypeApi& api;
    ConversionTimings& timings;
    UltraResult& result;
    ComPtr<IXSLTemplate> stylesheet;
    ComPtr<IStorage> blanks[2];
    std::map<std::wstring, Asset> cache;
    // 复用已有计时差值，仅保留最慢八式的位置和输入长度，不逐式输出源码。
    struct ImportCost {
        size_t index{}, block{}, characters{};
        double milliseconds{};
        bool tex{};
    };
    std::array<ImportCost, 8> slowest{};

public:
    UltraImports(MathTypeApi& service,
                 ConversionTimings& clock,
                 UltraResult& counts,
                 const UltraOptions& options,
                 const std::wstring& candidate,
                 const std::vector<Candidate>& selected)
        : api(service), timings(clock), result(counts) {
        if (result.ommlTargets)
            stylesheet = compileOmmlStylesheet(stylesheetPath(), timings);
        if (!api.initialized) {
            require(api.init(0, 10) > 0, "Initialize ultra MathType API");
            api.initialized = true;
            taskMathTypeConnected();
        }
        const auto empty = [&]() {
            EquationHost host(timings);
            return readNative(api, host.object.Get());
        }();
        const auto preferencesPath = candidate + L".ultra.eqp";
        bool preferencesOwned{};
        std::string preferences;
        try {
            preferences = sizedPreferences(api, options.points, preferencesPath, preferencesOwned);
        } catch (...) {
            if (preferencesOwned)
                DeleteFileW(preferencesPath.c_str());
            throw;
        }
        if (preferencesOwned)
            require(DeleteFileW(preferencesPath.c_str()) != 0, "Remove ultra preference file");
        for (const auto& item : selected) {
            const size_t index = item.display ? 1 : 0;
            if (!blanks[index])
                blanks[index] = styledStorage(api, styledNative(api, empty, preferences, item.display), timings);
        }
    }
    const Asset& get(const Candidate& item, size_t index) {
        const auto source = item.tex ? normalizedTex(item.source) : nodeXml(item.math.Get());
        const auto cacheKey = std::wstring(item.tex ? L"T" : L"M") + (item.display ? L"D" : L"I") + source;
        auto found = cache.find(cacheKey);
        if (found != cache.end()) {
            ++result.cacheHits;
            return found->second;
        }
        bool useTex = item.tex;
        std::wstring equation = source;
        if (!item.tex) {
            {
                ScopedConversionTiming timing(timings, ConversionMetric::OmmlTexPrepare);
                useTex = tryOmmlTex(item.math.Get(), equation);
            }
            if (useTex)
                ++result.ommlTexImports;
            else {
                ++result.ommlMathmlImports;
                equation = ommlMathML(source, stylesheet.Get(), item.display, timings, true);
            }
        }
        CompatibleTexInput tex;
        if (useTex) {
            tex = compatibleTexInput(std::move(equation));
            equation = (item.display ? L"\\[" : L"$") + tex.tex + (item.display ? L"\\]" : L"$");
            if (!tex.fixes.empty()) {
                equation = mathmlFromTex(api, equation, item.display, tex.fixes, timings);
                useTex = false;
            }
        }
        EquationHost host(timings, blanks[item.display ? 1 : 0].Get());
        const auto metric = useTex ? ConversionMetric::TexImport : ConversionMetric::MathmlImport;
        auto& elapsed = timings.samples[static_cast<size_t>(metric)].elapsed;
        const auto before = elapsed;
        {
            ScopedConversionTiming timing(timings, metric);
            require(equation.size() <= LONG_MAX && api.write(host.object.Get(), useTex ? 1 : 2, equation.c_str(),
                                                             static_cast<long>(equation.size())) == 0,
                    "Import ultra equation");
        }
        const auto milliseconds = std::chrono::duration<double, std::milli>(elapsed - before).count();
        if (milliseconds > slowest.back().milliseconds) {
            slowest.back() = {index + 1, item.bodyBlock, equation.size(), milliseconds, useTex};
            std::sort(slowest.begin(), slowest.end(),
                      [](const ImportCost& a, const ImportCost& b) { return a.milliseconds > b.milliseconds; });
        }
        return cache.emplace(cacheKey, host.save(timings)).first->second;
    }
    void printTimings() const {
        for (const auto& cost : slowest)
            if (cost.index)
                std::printf("ULTRA_IMPORT_DETAIL INDEX=%zu BODY_BLOCK=%zu KIND=%s INPUT_CHARS=%zu MS=%.3f\n",
                            cost.index, cost.block, cost.tex ? "TEX" : "MATHML", cost.characters,
                            cost.milliseconds);
    }
};

// 部件写入失败须终止整份副本，不能计作单个公式导入失败后继续打包。
class UltraOutput {
    IOpcFactory* factory;
    IOpcPartSet* parts;
    IXMLDOMDocument2* document;
    std::wstring key;
    ComPtr<IOpcRelationshipSet> relations;
    ComPtr<IXMLDOMNode> skeleton;
    std::vector<ComPtr<IXMLDOMNode>> replacements;

public:
    UltraOutput(IOpcFactory* opc, IOpcPartSet* packageParts, IOpcPart* main, IXMLDOMDocument2* body, size_t count)
        : factory(opc), parts(packageParts), document(body), replacements(count) {
        GUID guid{};
        check(CoCreateGuid(&guid), "Ultra asset identity");
        wchar_t guidText[40]{};
        StringFromGUID2(guid, guidText, 40);
        key = L"ultra";
        for (wchar_t c : std::wstring(guidText))
            if (iswalnum(c))
                key += c;
        check(main->GetRelationshipSet(&relations), "Ultra body relationships");
        // 所有公式共用一份解析后的 XML 骨架；每个位置克隆后写入独立标识和尺寸。
        skeleton = importXml(
            document, L"<w:r><w:rPr><w:position w:val='0'/></w:rPr><w:object w:dxaOrig='0' w:dyaOrig='0'><v:shape "
                      L"id='' style='' coordsize='21600,21600' o:ole='' filled='f' stroked='f'><v:imagedata "
                      L"r:id='' o:title=''/></v:shape><o:OLEObject Type='Embed' ProgID='Equation.DSMT4' ShapeID='' "
                      L"DrawAspect='Content' ObjectID='' r:id=''/></w:object></w:r>");
    }

    void embed(size_t index, const Asset& asset) {
        auto set = [](IXMLDOMNode* node, const wchar_t* name, const std::wstring& value) {
            ComPtr<IXMLDOMElement> element;
            check(node->QueryInterface(IID_PPV_ARGS(&element)), "Ultra asset element");
            check(element->setAttribute(Value(name).v.bstrVal, Value(value.c_str()).v),
                  "Set ultra asset attribute");
        };
        const auto id = key + L"_" + std::to_wstring(index + 1), image = id + L"_image", ole = id + L"_ole",
                   shape = L"_x0000_" + id;
        wchar_t dimensions[160]{};
        swprintf_s(dimensions, L"width:%.4fpt;height:%.4fpt", asset.cx * 72.0 / 2540, asset.cy * 72.0 / 2540);
        auto run = ultraClone(skeleton.Get());
        auto object = select(run.Get(), L"w:object"), picture = select(object.Get(), L"v:shape"),
             embedding = select(object.Get(), L"o:OLEObject");
        set(select(run.Get(), L"w:rPr/w:position").Get(), L"w:val", std::to_wstring(asset.baselineHalfPoints));
        set(object.Get(), L"w:dxaOrig", std::to_wstring(MulDiv(asset.cx, 1440, 2540)));
        set(object.Get(), L"w:dyaOrig", std::to_wstring(MulDiv(asset.cy, 1440, 2540)));
        set(picture.Get(), L"id", shape);
        set(picture.Get(), L"style", dimensions);
        set(select(picture.Get(), L"v:imagedata").Get(), L"r:id", image);
        set(embedding.Get(), L"ShapeID", shape);
        set(embedding.Get(), L"ObjectID", L"_" + std::to_wstring(GetTickCount64() + index));
        set(embedding.Get(), L"r:id", ole);
        // 缓存只省生成过程；每个出现位置仍有独立 OLE 包部件，编辑互不影响。
        assetPart(factory, parts, L"/word/media/" + id + L".wmf", L"image/x-wmf", asset.preview);
        assetPart(factory, parts, L"/word/embeddings/" + id + L".bin",
                  L"application/vnd.openxmlformats-officedocument.oleObject", asset.ole);
        relationship(factory, relations.Get(), image, L"image", L"/word/media/" + id + L".wmf");
        relationship(factory, relations.Get(), ole, L"oleObject", L"/word/embeddings/" + id + L".bin");
        replacements[index] = std::move(run);
    }

    // 从后向前替换以保持偏移，再按正文顺序应用排版和编号。
    void apply(const std::vector<Candidate>& selected,
               long width,
               const UltraOptions& options,
               UltraResult& result,
               IOpcPackage* package) {
        std::vector<ComPtr<IXMLDOMNode>> displayParagraphs(selected.size());
        for (size_t i = selected.size(); i-- > 0;)
            if (replacements[i]) {
                checkCancelled(options);
                auto paragraph =
                    replaceCandidate(document, selected[i], replacements[i].Get(), options.preserveManualNumbers);
                if (selected[i].display && !(options.preserveManualNumbers && selected[i].manualNumber))
                    displayParagraphs[i] = std::move(paragraph);
            }
        auto numberTemplate = importXml(document, L"<root/>");
        if (width)
            number(document, numberTemplate.Get(), 1);
        const auto tabTemplate = importXml(document, L"<w:r><w:tab/></w:r>");
        auto stylesPart = width ? findPart(factory, parts, L"/word/styles.xml") : ComPtr<IOpcPart>();
        const ParagraphIndents indents(stylesPart ? partXml(stylesPart.Get()).Get() : nullptr);
        for (size_t i = 0; i < selected.size(); ++i)
            if (displayParagraphs[i]) {
                auto& paragraph = displayParagraphs[i];
                layout(document, paragraph.Get(), selected[i].alignment, width,
                       width ? indents.resolve(paragraph.Get()) : EquationMargins{});
                if (width) {
                    auto tab = ultraClone(tabTemplate.Get());
                    check(paragraph->insertBefore(tab.Get(), Value(replacements[i].Get()).v, nullptr),
                          "Center ultra equation");
                    append(paragraph.Get(), ultraClone(tabTemplate.Get()).Get());
                    auto group = ultraClone(numberTemplate.Get());
                    auto value = select(group.Get(), L"w:fldSimple/w:r/w:instrText");
                    const auto text = std::to_wstring(++result.numbersAdded);
                    check(value->put_text(Value(text.c_str()).v.bstrVal), "Set cached ultra number");
                    for (auto& child : nodes(group.Get(), L"*"))
                        append(paragraph.Get(), child.Get());
                }
            }
        if (result.numbersAdded)
            numberProperties(factory, package, parts, key);
    }
};
} // namespace

UltraResult convertUltra(MathTypeApi& api,
                         const std::wstring& candidate,
                         const UltraOptions& options,
                         ConversionTimings& timings) {
    check(OleInitialize(nullptr), "Initialize ultra OLE apartment");
    struct Apartment {
        ~Apartment() { OleUninitialize(); }
    } apartment;
    UltraResult result;
    ComPtr<IOpcFactory> factory;
    ComPtr<IStream> input;
    ComPtr<IOpcPackage> package;
    ComPtr<IOpcPartSet> parts;
    ComPtr<IOpcPart> main;
    ComPtr<IXMLDOMDocument2> document;
    std::vector<Candidate> selected;
    long width{};
    std::puts("UI_PHASE PACKAGE_READ");
    {
        ScopedConversionTiming timing(timings, ConversionMetric::PackageRead);
        check(CoCreateInstance(__uuidof(OpcFactory), nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&factory)),
              "Ultra package factory");
        check(factory->CreateStreamOnFile(candidate.c_str(), OPC_STREAM_IO_READ, nullptr, 0, &input),
              "Read private ultra package");
        check(factory->ReadPackageFromStream(input.Get(), OPC_CACHE_ON_ACCESS, &package),
              "Load private ultra package");
        check(package->GetPartSet(&parts), "Ultra package parts");
        main = findPart(factory.Get(), parts.Get(), L"/word/document.xml");
        require(main != nullptr, "Ultra main document exists");
        document = partXml(main.Get());
        requireEditablePackage(factory.Get(), parts.Get());
        if (!options.reverse) {
            selected = candidates(document.Get(), result);
            result.targets = selected.size();
            for (const auto& item : selected)
                if (item.tex)
                    ++result.texTargets;
                else
                    ++result.ommlTargets;
            if (options.numbers &&
                std::any_of(selected.begin(), selected.end(), [](const Candidate& item) { return item.display; }))
                width = numberWidth(document.Get());
        }
    }
    if (options.reverse) {
        if (exportUltraBody(api, package.Get(), parts.Get(), main.Get(), document.Get(), options, result)) {
            checkCancelled(options);
            std::puts("UI_PHASE PACKAGE_WRITE");
            ScopedConversionTiming timing(timings, ConversionMetric::PackageWrite);
            writeXml(main.Get(), document.Get());
            main.Reset();
            parts.Reset();
            writePrivatePackage(factory.Get(), package, input, candidate);
        }
        return result;
    }
    if (options.progress)
        std::printf("UI_SCAN_COUNTS 0 %zu %zu 0\n", result.targets,
                    static_cast<size_t>(std::count_if(selected.begin(), selected.end(),
                                                      [](const Candidate& item) { return !item.display; })));
    checkCancelled(options);
    if (selected.empty())
        return result;
    std::puts("UI_PHASE INITIALIZING");
    UltraImports imports(api, timings, result, options, candidate, selected);
    {
        UltraOutput output(factory.Get(), parts.Get(), main.Get(), document.Get(), selected.size());
        std::puts("UI_PHASE CONVERTING");
        StageProgress progress("PROCESS_FORMULAS", selected.size(), options.progress);
        for (size_t index = 0; index < selected.size(); ++index) {
            checkCancelled(options);
            const auto& item = selected[index];
            const Asset* asset{};
            try {
                asset = &imports.get(item, index);
            } catch (const UltraServiceError&) {
                throw;
            } catch (const std::exception& error) {
                checkCancelled(options);
                const std::string reason = error.what();
                UltraProblem problem{item.bodyBlock, item.source, std::wstring(reason.begin(), reason.end())};
                result.problems.push_back(problem);
                ++result.failed;
                std::printf("UI_PROCESSING_ISSUE %s %s %s %s %s\n", wireHex(utf8(L"正文")).c_str(),
                            wireHex("CONVERTING").c_str(), wireHex(reason).c_str(),
                            wireHex(utf8(L"正文块 " + std::to_wstring(item.bodyBlock))).c_str(),
                            wireHex(utf8(problem.source)).c_str());
            }
            if (asset) {
                ScopedConversionTiming timing(timings, ConversionMetric::PackageWrite);
                output.embed(index, *asset);
                ++result.succeeded;
                if (!item.tex)
                    --result.remaining;
            }
            progress.advance();
        }
        imports.printTimings();
        checkCancelled(options);
        std::puts("UI_PHASE PACKAGE_WRITE");
        ScopedConversionTiming timing(timings, ConversionMetric::PackageWrite);
        output.apply(selected, width, options, result, package.Get());
        writeXml(main.Get(), document.Get());
    }
    {
        ScopedConversionTiming timing(timings, ConversionMetric::PackageWrite);
        main.Reset();
        parts.Reset();
        writePrivatePackage(factory.Get(), package, input, candidate);
    }
    if (taskShared)
        InterlockedExchange(&taskShared->mathReady, 0);
    std::puts("UI_PHASE TERMINATING_MATHTYPE");
    require(api.term() == 0, "Terminate ultra MathType API");
    api.initialized = false;
    return result;
}
#ifdef DOCX_MATH_XML_TESTS
#include "test_package_xml.h"
#endif
