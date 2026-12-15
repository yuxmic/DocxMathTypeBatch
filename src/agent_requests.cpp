// 专用控制台协议。Windows 自带 JSON 解析器负责转义和编码，技术日志不写入结果流。
#define NOMINMAX
#include <windows.h>
#include <winrt/Windows.Foundation.Collections.h>
#include <winrt/Windows.Data.Json.h>
#include <algorithm>
#include <cmath>
#include <filesystem>
#include <fstream>
#include <iostream>
#include <map>
#include <set>
#include <string>
#include <vector>
#include "app_version.h"
#include "conversion/selection.h"
#include "layout_options.h"

#define DMTB_STR_RAW(x) #x
#define DMTB_STR(x) DMTB_STR_RAW(x)

void agentWriteLine(const std::string& json);
int agentRun(const std::vector<std::wstring>& arguments,const std::wstring& log,long timeout,std::string& failure);

namespace {
namespace fs=std::filesystem;
using namespace winrt::Windows::Data::Json;
using Obj=JsonObject;
using Arr=JsonArray;
using Text=std::wstring;
using Args=std::vector<Text>;
using winrt::to_string;
using winrt::to_hstring;
using Key=const wchar_t*;

void check(bool ok,const char* reason="INVALID_OPTIONS"){if(!ok)throw std::runtime_error(reason);}
void put(const Obj& o,Key key,const Text& value){o.Insert(key,JsonValue::CreateStringValue(value));}
void count(const Obj& o,Key key,double n){o.Insert(key,JsonValue::CreateNumberValue(n));}
void flag(const Obj& o,Key key,bool value){o.Insert(key,JsonValue::CreateBooleanValue(value));}
Text get(const Obj& o,Key key,const Text& fallback={}){
    if(!o.HasKey(key))return fallback;
    Text value(o.GetNamedString(key));
    check(value.find(L'\0')==Text::npos);
    return value;
}
bool on(const Obj& o,Key key){return o.HasKey(key)&&o.GetNamedBoolean(key);}
long integer(double n,long low,long high){
    check(n>=low&&n<=high&&n==std::floor(n));return static_cast<long>(n);
}
long number(const Obj& o,Key key,long fallback,long low=1,long high=999999){
    return o.HasKey(key)?integer(o.GetNamedNumber(key),low,high):fallback;
}
void only(const Obj& o,std::initializer_list<Key> allowed){
    for(const auto& pair:o){
        const auto name=pair.Key();
        if(std::none_of(allowed.begin(),allowed.end(),[&](Key key){return name==key;}))
            throw std::runtime_error("UNKNOWN_OPTION: "+to_string(name));
    }
}
void copyKeys(const Obj& from,const Obj& to,std::initializer_list<Key> keys){
    for(auto key:keys)if(from.HasKey(key))to.Insert(key,from.Lookup(key));
}
void send(const Obj& event){
    count(event,L"SchemaVersion",1);
    put(event,L"SkillVersion",Text(to_hstring(DMTB_STR(DMTB_SKILL_VERSION))));
    put(event,L"ApplicationVersion",Text(to_hstring(DMTB_VERSION)));
    agentWriteLine(to_string(event.Stringify()));
}
Text pathOf(const Obj& o,Key key){
    const auto name=get(o,key);
    check(!name.empty(),"MISSING_PATH");
    return fs::absolute(name).lexically_normal().wstring();
}
Obj readJson(const Text& name,bool allowStdin=false){
    std::ifstream file;
    const bool useStdin=allowStdin&&name==L"-";
    if(!useStdin){file.open(fs::path(name),std::ios::binary);check(file.good(),"JSON_FILE_UNAVAILABLE");}
    auto& stream=useStdin?std::cin:file;
    std::string bytes((std::istreambuf_iterator<char>(stream)),{});
    if(bytes.compare(0,3,"\xef\xbb\xbf")==0)bytes.erase(0,3);
    return Obj::Parse(to_hstring(bytes));
}
Text newTask(const Obj& request){
    Text dir;
    if(request.HasKey(L"task_dir"))dir=pathOf(request,L"task_dir");
    else{
        wchar_t base[32768]{};
        const auto n=GetEnvironmentVariableW(L"LOCALAPPDATA",base,32768);
        check(n&&n<32768,"TASK_DIRECTORY_UNAVAILABLE");
        GUID id{};wchar_t guid[40]{};winrt::check_hresult(CoCreateGuid(&id));StringFromGUID2(id,guid,40);
        dir=Text(base)+L"\\DocxMathTypeBatch\\agent-tasks\\"+guid;
    }
    check(fs::create_directories(dir),"TASK_DIRECTORY_EXISTS");
    return dir;
}
Text hex(const Text& value){
    constexpr char digits[]="0123456789ABCDEF";
    Text result;
    for(unsigned char c:to_string(value)){result+=digits[c>>4];result+=digits[c&15];}
    return result;
}
std::set<long> ids(const Obj& request){
    std::set<long> result;
    if(request.HasKey(L"ids")){
        const auto values=request.GetNamedArray(L"ids");
        for(const auto& item:values)check(result.insert(integer(item.GetNumber(),1,LONG_MAX)).second,"TARGET_SELECTION_INVALID");
        check(!result.empty(),"TARGET_SELECTION_INVALID");
    }
    return result;
}
// 保留原生转换器已有的文件指纹、位置和原文三重核对。正文内容不拼入命令行。
Text targetFile(const Obj& request,const Text& task){
    const auto scan=readJson(pathOf(request,L"scan_report"));
    auto selected=ids(request);
    check(number(scan,L"SchemaVersion",0)==1&&_wcsicmp(get(scan,L"Input").c_str(),pathOf(request,L"input").c_str())==0&&
          !selected.empty()&&on(scan,L"ReadOnly")&&on(scan,L"ExactTargets")&&get(scan,L"Status")==L"SCANNED"&&
          get(scan,L"Scope")==L"MAIN_STORY_BODY_ONLY"&&get(scan,L"Direction")!=L"REVERSE","TARGET_SELECTION_INVALID");
    const auto sha=get(scan,L"SourceSHA256");
    check(sha.size()==64&&sha.find_first_not_of(L"0123456789ABCDEFabcdef")==Text::npos,"TARGET_SELECTION_INVALID");
    const Text target=task+L"\\targets.txt";
    std::ofstream file(fs::path(target),std::ios::binary);
    auto hash=to_string(sha);
    for(char& c:hash)if(c>='a'&&c<='f')c-=32;
    file<<hash<<'\n';
    long previous{};
    const auto items=scan.GetNamedArray(L"Items");
    for(uint32_t i=0;i<items.Size();++i){
        const auto item=items.GetObjectAt(i);
        if(!selected.erase(number(item,L"Id",0,1,LONG_MAX)))continue;
        const auto start=number(item,L"FormulaStart",-1,0,LONG_MAX),end=number(item,L"FormulaEnd",-1,0,LONG_MAX);
        const auto source=get(item,L"Source"),delimiter=get(item,L"Delimiter"),kind=get(item,L"Kind");
        check(get(item,L"Status")==L"READY"&&get(item,L"Region")==L"BODY"&&(kind==L"LATEX"||kind==L"OMML")&&
              start>=previous&&end>start&&!source.empty()&&!delimiter.empty(),"TARGET_SELECTION_INVALID");
        file<<start<<'\t'<<end<<'\t'<<to_string(hex(delimiter))<<'\t'<<to_string(hex(source))<<'\n';
        previous=end;
    }
    file.close();check(file.good()&&selected.empty(),"TARGET_SELECTION_INVALID");
    return target;
}

// 在启动工作进程前使用处理端的解析规则，并保留可供调用者纠正的原因。
template <class Parse> auto layoutOption(Parse parse) {
    try {
        return parse();
    } catch (const std::runtime_error& error) {
        throw std::runtime_error(std::string("INVALID_OPTIONS: ") + error.what());
    }
}

// 编号与转换分别表达。只查或只修编号时没有隐式公式转换。
void addNumbering(
    const Obj& numbering, Args& args, bool standalone, bool ultra, EquationScope scope = EquationScope::All) {
    only(numbering, {L"mode", L"format", L"start", L"chapter", L"section", L"custom", L"smart_chapter", L"enabled",
                     L"link_text_references"});
    check(!numbering.HasKey(L"mode") || !numbering.HasKey(L"smart_chapter"));
    const auto mode = get(numbering, L"mode",
                          on(numbering, L"smart_chapter") ? L"smart"
                          : standalone                    ? L"rebuild"
                                                          : L"manual");
    const bool smart = mode == L"smart", manual = mode == L"manual";
    check(smart || manual || mode == L"rebuild");
    check(manual ? selectedEquation(true, scope) : scope == EquationScope::All,
          "INVALID_OPTIONS: manual numbering needs display equations, smart and rebuild need scope=all");
    const auto format = get(numbering, L"format", manual ? L"(#E1)" : L"(#C1-#E1)");
    const auto parts = layoutOption([&] { return numberParts(EquationNumbering{format}, 1); });
    args.push_back(L"--number-format=" + format);
    if (on(numbering, L"link_text_references")) {
        check(!manual && !ultra, "INVALID_OPTIONS: link_text_references requires smart or rebuild without ultra");
        args.push_back(L"--link-text-references");
    }
    if (manual) {
        check(!standalone);
        args.push_back(L"--numbers");
        if (on(numbering, L"custom"))
            args.push_back(L"--number-custom");
        const auto start = number(numbering, L"start", 1), chapter = number(numbering, L"chapter", 1),
                   section = number(numbering, L"section", 1);
        check(parts.hasChapter || chapter == 1,
              "INVALID_OPTIONS: chapter requires a #C placeholder in numbering.format");
        check(parts.hasSection || section == 1,
              "INVALID_OPTIONS: section requires a #S placeholder in numbering.format");
        check(!ultra || (format == L"(#E1)" && !on(numbering, L"custom") && start == 1),
              "INVALID_OPTIONS: ultra manual numbering must start at 1 with the default format");
        if (start != 1)
            args.push_back(L"--number-start=" + std::to_wstring(start));
        if (chapter != 1)
            args.push_back(L"--number-chapter=" + std::to_wstring(chapter));
        if (section != 1)
            args.push_back(L"--number-section=" + std::to_wstring(section));
    } else {
        check(!numbering.HasKey(L"start") && !numbering.HasKey(L"chapter") && !numbering.HasKey(L"section") &&
              !numbering.HasKey(L"custom"));
        if (standalone) {
            args.push_back(L"--instant=rebuild-numbers");
            if (smart)
                args.push_back(L"--recognize-headings");
        } else
            args.push_back(smart ? L"--after-smart" : L"--after-rebuild");
    }
}

Args arguments(const Obj& r,
               const Text& action,
               const Text& input,
               const Text& output,
               const Text& task,
               const Text& report,
               const Text& stop) {
    if (action == L"scan") {
        only(r, {L"action", L"input", L"task_dir", L"timeout"});
        return {L"--worker-scan", input, report, L"forward", stop, L"--exact-targets"};
    }
    const bool reverse = action == L"reverse";
    Args args{reverse ? L"--worker-reverse" : L"--worker-convert", input, output, report, L"paragraph", stop};
    const bool standalone = action == L"number" || action == L"audit";
    const auto numbering = r.HasKey(L"numbering") ? r.GetNamedObject(L"numbering") : Obj{};
    const bool disabled = numbering.HasKey(L"enabled") && !on(numbering, L"enabled");
    if (disabled)
        check(!standalone && numbering.Size() == 1,
              "INVALID_OPTIONS: disabled numbering cannot include other numbering options");
    const bool withNumbers = r.HasKey(L"numbering") && !disabled;
    if (standalone) {
        only(r, {L"action", L"input", L"output", L"numbering", L"task_dir", L"timeout"});
        addNumbering(numbering, args, true, false);
        if (action == L"audit")
            args.push_back(L"--audit-numbers");
        return args;
    }
    only(r, {L"action", L"input", L"output", L"mode", L"scope", L"font_size", L"numbering", L"inline_spacing",
             L"display_spacing", L"delimiter", L"keep_numbers", L"regions", L"skip_omml", L"task_dir", L"timeout",
             L"scan_report", L"ids"});
    const auto scope = get(r, L"scope", L"all"), mode = get(r, L"mode", L"standard");
    const bool ultra = mode == L"ultra", targeted = r.HasKey(L"ids") || r.HasKey(L"scan_report");
    check(mode == L"standard" || mode == L"fast" || ultra);
    const auto scopeValue = equationScope(scope);
    check(scopeValue.has_value());
    const auto regions = r.HasKey(L"regions") ? r.GetNamedArray(L"regions") : Arr{};
    const auto inlineSpacing = get(r, L"inline_spacing", L"follow"),
               displaySpacing = get(r, L"display_spacing", L"follow");
    const bool useInline = inlineSpacing != L"follow", useDisplay = displaySpacing != L"follow";
    const ConversionSelection selection{*scopeValue, regions.Size() != 0, on(r, L"skip_omml"),
                                        useInline || useDisplay};
    if (targeted) {
        check(r.HasKey(L"ids") && r.HasKey(L"scan_report"), "TARGET_SELECTION_INVALID");
        check(selection.supportsTargets(mode == L"standard", reverse, withNumbers), "TARGET_SELECTION_UNSUPPORTED");
        args.push_back(L"--target-list-file=" + targetFile(r, task));
    }
    args.push_back(L"--scope=" + scope);
    if (mode == L"fast")
        args.push_back(L"--experimental-fast");
    if (ultra) {
        check(selection.allBodyFormulas());
        args.push_back(L"--ultra");
    }
    for (const auto& value : regions) {
        const Text name(value.GetString());
        check(name == L"tables" || name == L"textboxes" || name == L"headers" || name == L"notes");
        args.push_back(L"--experimental-" + name);
    }
    if (reverse) {
        check(!r.HasKey(L"font_size") && !withNumbers && !selection.spacing && !selection.skipOmml);
        args[4] = get(r, L"delimiter", L"bracket");
        check(args[4] == L"bracket" || args[4] == L"dollar");
        if (on(r, L"keep_numbers"))
            args.push_back(L"--keep-right-numbers");
    } else {
        check(!r.HasKey(L"delimiter") && !on(r, L"keep_numbers"));
        if (r.HasKey(L"font_size")) {
            const auto size = r.GetNamedNumber(L"font_size");
            check(size >= 1 && size <= 256);
            args[4] = L"size=" + std::to_wstring(size);
        } else
            check(!ultra);
        if (on(r, L"skip_omml"))
            args.push_back(L"--skip-omml");
        check(!useInline || selectedEquation(false, *scopeValue),
              "INVALID_OPTIONS: inline_spacing conflicts with scope=display");
        check(!useDisplay || selectedEquation(true, *scopeValue),
              "INVALID_OPTIONS: display_spacing conflicts with scope=inline");
        if (useInline) {
            layoutOption([&] { return parseSpacing(inlineSpacing); });
            args.push_back(L"--inline-spacing=" + inlineSpacing);
        }
        if (useDisplay) {
            layoutOption([&] { return parseSpacing(displaySpacing); });
            args.push_back(L"--display-spacing=" + displaySpacing);
        }
        if (withNumbers)
            addNumbering(numbering, args, false, ultra, *scopeValue);
    }
    return args;
}

bool problem(const Text& status){
    return status==L"REJECTED"||status==L"FAILED_PRESERVED"||status==L"FAILED_UNVERIFIED"||
           status==L"REJECTED_PRESERVED"||status==L"NOT_ATTEMPTED";
}
// 查询只从指定报告取所需条目，不重新启动转换器、Word 或 MathType。
void query(const Obj& request,const Obj& result){
    only(request,{L"action",L"report",L"list",L"ids",L"contains",L"offset",L"limit",L"problems_only",L"paragraph_from",L"paragraph_to",L"chapter",L"duplicates"});
    const auto report=readJson(pathOf(request,L"report"));
    const auto list=get(request,L"list",report.HasKey(L"Items")?L"items":L"numbers");
    check(list==L"items"||list==L"numbers"||list==L"issues"||list==L"warnings");
    const auto container=list==L"numbers"?report.GetNamedObject(L"Numbering"):report;
    auto key=list==L"issues"?L"Issues":list==L"warnings"?L"Warnings":L"Items";
    const auto items=container.HasKey(key)?container.GetNamedArray(key):Arr{};
    const auto filter=ids(request);
    const auto needle=get(request,L"contains");
    const auto offset=number(request,L"offset",0,0,LONG_MAX),limit=number(request,L"limit",20,1,100);
    const auto start=number(request,L"paragraph_from",0,1,LONG_MAX),end=number(request,L"paragraph_to",LONG_MAX,1,LONG_MAX);
    check(end>=start);
    const auto chapter=number(request,L"chapter",0);
    check(!chapter||(list==L"items"&&on(report,L"ExactTargets")),"CHAPTER_REQUIRES_SCAN");
    const bool issues=on(request,L"problems_only"),duplicates=on(request,L"duplicates");
    long unassigned{};
    std::map<Text,size_t> repeats;
    if(duplicates){
        for(uint32_t i=0;i<items.Size();++i){
            const auto item=items.GetObjectAt(i);
            const auto text=get(item,list==L"numbers"?L"Before":L"Source");
            if(!text.empty())++repeats[text];
        }
    }
    Arr rows;long matches{};
    for(uint32_t i=0;i<items.Size();++i){
        const auto item=items.GetObjectAt(i);
        if(chapter){
            const auto assigned=number(item,L"Chapter",0);
            if(!assigned)++unassigned;
            if(assigned!=chapter)continue;
        }
        if(!filter.empty()&&!filter.count(number(item,L"Id",0,1,LONG_MAX)))continue;
        const auto text=get(item,list==L"numbers"?L"Before":L"Source");
        if(duplicates&&repeats[text]<2)continue;
        if(!needle.empty()&&text.find(needle)==Text::npos)continue;
        if(start||end!=LONG_MAX){
            if(!item.HasKey(L"Paragraph"))continue;
            const auto paragraph=item.GetNamedNumber(L"Paragraph");
            if(paragraph<start||paragraph>end)continue;
        }
        const auto status=get(item,L"Status");
        if(issues&&((list==L"items"&&!problem(status))||(list==L"numbers"&&status==L"UNCHANGED")))continue;
        if(matches++>=offset&&rows.Size()<static_cast<uint32_t>(limit))rows.Append(item);
    }
    put(result,L"Status",L"QUERIED");count(result,L"Matched",matches);count(result,L"Returned",rows.Size());
    if(chapter)count(result,L"Unassigned",unassigned);
    result.Insert(L"Items",rows);
}

// 只输出有限的问题片段。完整逐式报告按路径查询。
void summarize(const Obj& report,const Obj& result){
    copyKeys(report,result,{L"Status",L"ConversionMode",L"FastConversion",L"Validation",L"ReadOnly",L"SourceSHA256",L"Ready",L"Rejected",
        L"Targets",L"Succeeded",L"FailedPreserved",L"FailedUnverified",L"RejectedPreserved",L"NotAttempted",L"NumbersAdded",L"NumbersUpdated",
        L"NumberReferencesUpdated",L"ExistingDisplaysFormatted",L"ExistingMathType",L"LayoutWarningsChecked",L"LayoutWarningScope",
        L"OriginalFileBytesUnchanged",L"WordStarted",L"WordReopenVerified",L"MathematicalEquivalenceVerified",L"LegacyBodyAndMathTypeVerified",
        L"ConvertOmml",L"ExportedMathType",L"NormalizedLatex",L"KeepRightNumbers",L"DisplayDelimiter",L"NumbersRemoved",L"NumberReferencesFrozen",
        L"TargetedBodyConversion",L"UnselectedFormulas",L"VerificationScope",L"ConversionStatus"});
    if(report.HasKey(L"Numbering")){
        auto n=report.GetNamedObject(L"Numbering");n.Remove(L"Items");result.Insert(L"Numbering",n);
    }
    if(report.HasKey(L"ConversionMode")){
        const auto mode=get(report,L"ConversionMode");
        put(result,L"VerificationMode",mode==L"Standard"?L"STANDARD_VERIFIED":mode==L"Fast"?L"FAST_UNVERIFIED":L"ULTRA_UNVERIFIED");
        for(auto key:{L"Items",L"Issues",L"Warnings"}){
            const auto entries=report.HasKey(key)?report.GetNamedArray(key):Arr{};
            Arr preview;unsigned total{};
            const bool formulas=Text(key)==L"Items";
            for(uint32_t i=0;i<entries.Size();++i){
                const auto entry=entries.GetObjectAt(i);
                if(formulas&&!problem(get(entry,L"Status")))continue;
                if(total++>=5)continue;
                Obj brief;
                copyKeys(entry,brief,{L"Id",L"Kind",L"Region",L"BodyBlock",L"Status",L"Stage",L"Reason",L"Code",L"Message",L"Page",L"SourceLocation",L"SourceParagraph",L"SourceStart"});
                auto source=get(entry,L"Source");
                if(source.size()>160){source.resize(160);if(IS_HIGH_SURROGATE(source.back()))source.pop_back();}
                if(!source.empty())put(brief,L"SourceExcerpt",source);
                preview.Append(brief);
            }
            result.Insert(formulas?L"PreservedItems":key,preview);
            count(result,formulas?L"PreservedCount":Text(key)==L"Issues"?L"IssueCount":L"WarningCount",total);
        }
    }
}
Text failureCode(int code, const std::string& reason) {
    if (code == 124)
        return L"TIMEOUT";
    if (code == 125)
        return L"SERVICE_DISCONNECTED";
    if (code == 126)
        return L"RECOVERY_REQUIRED";
    if (code == 127)
        return L"CANCELLED";
    if (reason == "MATHTYPE_TASK_BUSY")
        return L"BUSY";
    if (reason == "Output already exists")
        return L"OUTPUT_EXISTS_OR_INVALID";
    if (reason.rfind("UNKNOWN_OPTION:", 0) == 0)
        return L"UNKNOWN_OPTION";
    if (reason.rfind("INVALID_OPTIONS:", 0) == 0)
        return L"INVALID_OPTIONS";
    if (!reason.empty() && reason.find_first_not_of("ABCDEFGHIJKLMNOPQRSTUVWXYZ_0123456789") == std::string::npos)
        return Text(to_hstring(reason));
    return L"ENGINE_ERROR";
}
int execute(const Obj& r,long index){
    Obj event;int code=0;std::string reason;
    put(event,L"Event",L"FINISHED");
    if(index)count(event,L"Job",index);
    try{
        const auto action=get(r,L"action");
        put(event,L"Action",action);
        if(action==L"query")query(r,event);
        else{
            const bool scan=action==L"scan",audit=action==L"audit";
            check(scan||audit||action==L"number"||action==L"convert"||action==L"reverse","UNKNOWN_ACTION");
            const auto input=pathOf(r,L"input"),ext=fs::path(input).extension().wstring();
            check((!_wcsicmp(ext.c_str(),L".docx")||!_wcsicmp(ext.c_str(),L".doc"))&&fs::is_regular_file(input),"INVALID_INPUT");
            Text output;
            if(scan||audit){check(!r.HasKey(L"output"));flag(event,L"ReadOnly",true);}
            else{
                output=pathOf(r,L"output");
                check(!fs::exists(output)&&!_wcsicmp(ext.c_str(),fs::path(output).extension().c_str()),"OUTPUT_EXISTS_OR_INVALID");
                check(fs::is_directory(fs::path(output).parent_path()),"OUTPUT_DIRECTORY_MISSING");
                put(event,L"Output",output);
            }
            const auto timeout=number(r,L"timeout",120,5,3600);
            const auto task=newTask(r),stop=task+L"\\stop.flag",log=task+L"\\worker.log";
            const auto report=task+(scan?L"\\scan.json":L"\\result.json");
            put(event,L"TaskDirectory",task);put(event,L"LogPath",log);put(event,L"StopFile",stop);
            // 精选清单包含原文，工作进程退出后随即清理，报告仍可按需查询。
            struct Selection {
                Text path;
                ~Selection(){if(!path.empty())DeleteFileW(path.c_str());}
            } selected;
            if(r.HasKey(L"ids")){
                selected.path=task+L"\\targets.txt";
                event.Insert(L"SelectedTargetIds",r.Lookup(L"ids"));
            }
            const auto args=arguments(r,action,input,audit?task+L"\\audit"+ext:output,task,report,stop);
            Obj started;copyKeys(event,started,{L"Job",L"Action",L"Output",L"ReadOnly",L"TaskDirectory",L"StopFile",L"LogPath"});
            put(started,L"Event",L"STARTED");put(started,L"Status",L"RUNNING");put(started,L"ReportPath",report);
            send(started);
            code=agentRun(args,log,timeout,reason);
            if(!code){
                check((output.empty()||fs::is_regular_file(output))&&fs::is_regular_file(report),"INVALID_RESULT");
                put(event,L"ReportPath",report);
                auto data=readJson(report);
                check(data.GetNamedNumber(L"SchemaVersion")==1,"INVALID_RESULT");
                if(data.HasKey(L"ConversionMode")&&get(data,L"ConversionMode")==L"Standard")
                    check(on(data,L"WordReopenVerified")&&on(data,L"OriginalFileBytesUnchanged"),"INVALID_RESULT");
                summarize(data,event);
            }
        }
    }catch(const winrt::hresult_error& e){code=2;reason="INVALID_JSON_OR_FIELD";put(event,L"Message",Text(e.message()));}
    catch(const std::exception& e){code=code?code:2;reason=e.what();}
    if(code){
        put(event,L"Status",code==127?L"CANCELLED":L"FAILED");put(event,L"ErrorCode",failureCode(code,reason));
        if(!reason.empty())put(event,L"Reason",Text(to_hstring(reason)));
        if(event.HasKey(L"Output"))flag(event,L"OutputExists",fs::exists(get(event,L"Output")));
        put(event,L"VerificationMode",L"NOT_COMPLETED");
    }
    count(event,L"ExitCode",code);
    send(event);
    if(!code&&get(event,L"Status")==L"PARTIAL")return -1;
    return code;
}
}

// 转换范围的核验在编号之前完成，排版后的对象与附件另做核对。
std::string addAgentNumberReport(const std::string& conversion,const std::string& numbers,
                                 const std::wstring& input,const std::wstring& output,bool audit,bool legacy){
    try{
        Obj report=conversion.empty()?Obj{}:Obj::Parse(to_hstring(conversion));
        const auto detail=Obj::Parse(to_hstring(numbers));
        if(conversion.empty()){
            count(report,L"SchemaVersion",1);count(report,L"CliContractVersion",1);flag(report,L"ReadOnly",audit);
            put(report,L"ApplicationVersion",Text(to_hstring(DMTB_VERSION)));put(report,L"Input",input);
            if(!audit)put(report,L"Output",output);
            flag(report,L"WordStarted",legacy);
            if(legacy&&!audit)flag(report,L"LegacyBodyAndMathTypeVerified",true);
            flag(report,L"OriginalFileBytesUnchanged",true);
            put(report,L"Status",get(detail,L"Status"));
        }else{
            put(report,L"ConversionStatus",get(report,L"Status"));
            flag(report,L"ConversionPositionsBeforeNumbering",true);
            if(get(detail,L"Status")==L"PARTIAL")put(report,L"Status",L"PARTIAL");
        }
        if(!audit){
            count(report,L"NumbersAdded",detail.GetNamedNumber(L"Missing")+detail.GetNamedNumber(L"Manual"));
            count(report,L"NumbersUpdated",detail.GetNamedNumber(L"Renumbered"));
            count(report,L"NumberReferencesUpdated",detail.GetNamedNumber(L"References"));
        }
        put(report,L"NumberFormat",get(detail,L"Format"));
        put(report,L"VerificationScope",audit?L"SIMULATION":conversion.empty()?L"NUMBERING_ASSETS":L"CONVERSION_THEN_NUMBERING_ASSETS");
        report.Insert(L"Numbering",detail);
        return to_string(report.Stringify())+"\n";
    }catch(const winrt::hresult_error&){throw std::runtime_error("NUMBER_REPORT_INVALID");}
}

int agentRequest(const wchar_t* path){
    try{
        winrt::init_apartment();
        const auto request=readJson(path,true);
        if(get(request,L"action")!=L"batch")return std::max(0,execute(request,0));
        only(request,{L"action",L"jobs"});
        const auto jobs=request.GetNamedArray(L"jobs");
        check(jobs.Size()>0);
        // 顺序隔离多份文件。单份错误继续，取消或偏好恢复异常时不再启动后续任务。
        unsigned done{},failed{},partial{};int code{};
        for(uint32_t i=0;i<jobs.Size();++i){
            const auto rc=execute(jobs.GetObjectAt(i),static_cast<long>(i+1));
            if(rc>0){++failed;code=rc;}else if(rc<0)++partial;else ++done;
            if(rc==127||rc==126)break;
        }
        Obj summary;put(summary,L"Event",L"BATCH_FINISHED");
        put(summary,L"Status",code==127?L"CANCELLED":failed||partial?L"PARTIAL":L"COMPLETE");
        count(summary,L"Completed",done);count(summary,L"Partial",partial);count(summary,L"Failed",failed);
        count(summary,L"NotStarted",jobs.Size()-done-partial-failed);count(summary,L"ExitCode",code);send(summary);return code;
    }catch(const winrt::hresult_error&){
        agentWriteLine(R"({"Event":"FINISHED","Status":"FAILED","ErrorCode":"INVALID_JSON_OR_FIELD","ExitCode":2})");
    }catch(const std::exception& e){
        Obj result;put(result,L"Event",L"FINISHED");put(result,L"Status",L"FAILED");put(result,L"ErrorCode",failureCode(2,e.what()));
        count(result,L"ExitCode",2);send(result);
    }
    return 2;
}
