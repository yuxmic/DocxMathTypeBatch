// 即时处理的 Word 路径只接触任务候选副本。
#pragma once
#include "instant_options.h"
#include "native_numbering.h"
#include "mathtype_api.h"
#include <sstream>

inline auto instantCollection(IDispatch* owner,const wchar_t* name) {
    auto collection=get(owner,name);
    return enumerateCollection(collection.Get(),integer(collection.Get(),L"Count"));
}

inline void instantLoadMathType(WordSession& word) {
    // 只在加载本机厂商模板时允许 VBA；用户文档始终以禁用宏的方式打开。
    std::wstring problem;
    const auto install=findMathTypeInstall(problem);
    require(problem.empty()&&!install.empty(),"INSTANT_MATHTYPE_TEMPLATE_MISSING");
    const auto path=install+L"\\Office Support\\64\\MathType Commands 2016.dotm";
    require(GetFileAttributesW(path.c_str())!=INVALID_FILE_ATTRIBUTES,"INSTANT_MATHTYPE_TEMPLATE_MISSING");
    auto app=word.application.Get();
    invoke(app,L"AutomationSecurity",DISPATCH_PROPERTYPUT,{1L});
    try { invoke(get(app,L"AddIns").Get(),L"Add",DISPATCH_METHOD,{path.c_str(),true}); }
    catch(...) { invoke(app,L"AutomationSecurity",DISPATCH_PROPERTYPUT,{3L});throw; }
    invoke(app,L"AutomationSecurity",DISPATCH_PROPERTYPUT,{3L});
    invoke(app,L"Run",DISPATCH_METHOD,{L"MathTypeCommands.MTLibCommon.SetDLLPath"});
    invoke(word.document.Get(),L"Activate",DISPATCH_METHOD);
}

inline void instantMacro(IDispatch* app,const wchar_t* name,Value first,Value second) {
    // Word.Run 的参数为 ByRef Variant，调用名使用模块名。
    auto reference=[](Value& source){Value value;value.v.vt=VT_VARIANT|VT_BYREF;value.v.pvarVal=&source.v;return value;};
    auto a=reference(first),b=reference(second);
    invoke(app,L"Run",DISPATCH_METHOD,{name,a,b,Value(),Value(),Value(),Value(),Value(),Value(),Value(),
        Value(),Value(),Value(),Value(),Value(),Value(),Value(),
        Value(),Value(),Value(),Value(),Value(),Value(),Value(),
        Value(),Value(),Value(),Value(),Value(),Value(),Value()});
}

inline size_t instantBodyNumbers(IDispatch* document) {
    size_t count{};
    for(const auto& field:instantCollection(get(document,L"Content").Get(),L"Fields"))
        if(integer(field.Get(),L"Type")==51&&nativeNumberField(51,text(get(field.Get(),L"Code").Get(),L"Text")))++count;
    return count;
}

struct InstantFieldLocks {
    std::vector<ComPtr<IDispatch>> fields;
    size_t references{};

    explicit InstantFieldLocks(IDispatch* document) {
        const auto documentFields=instantCollection(get(document,L"Content").Get(),L"Fields");
        std::vector<Span> numbers;
        for(const auto& field:documentFields)
            if(integer(field.Get(),L"Type")==51&&nativeNumberField(51,text(get(field.Get(),L"Code").Get(),L"Text")))
                numbers.push_back(nativeFieldSpan(field.Get()));
        const auto bookmarks=get(document,L"Bookmarks");
        auto numberReference=[&](const std::wstring& code){
            const auto start=code.find_first_not_of(L" \t\r\n");
            if(start==std::wstring::npos||code.compare(start,4,L"REF ")!=0)return false;
            const auto first=code.find_first_not_of(L" \t",start+4);
            if(first==std::wstring::npos)return false;
            const auto end=code.find_first_of(L" \t\r\n",first);
            auto name=code.substr(first,end==std::wstring::npos?end:end-first);
            if(name.size()>1&&name.front()==L'"'&&name.back()==L'"')name=name.substr(1,name.size()-2);
            const auto exists=invoke(bookmarks.Get(),L"Exists",DISPATCH_METHOD,{name.c_str()});
            if(exists.v.vt!=VT_BOOL||exists.v.boolVal==VARIANT_FALSE)return false;
            auto bookmark=asObject(invoke(bookmarks.Get(),L"Item",DISPATCH_METHOD,{name.c_str()}));
            auto range=get(bookmark.Get(),L"Range");
            if(integer(range.Get(),L"StoryType")!=1)return false;
            const auto span=bounds(range.Get());
            return std::any_of(numbers.begin(),numbers.end(),[&](const auto& number){
                return span.start>=number.start&&span.end<=number.end;
            });
        };
        for(const auto& first:instantCollection(document,L"StoryRanges")){
            for(auto story=first;story;){
                for(auto& field:instantCollection(story.Get(),L"Fields")){
                    const auto kind=integer(field.Get(),L"Type");
                    if(kind==58||boolProperty(field.Get(),L"Locked"))continue;
                    const auto code=text(get(field.Get(),L"Code").Get(),L"Text");
                    if(nativeNumberField(kind,code)||nativeSequenceField(kind,code)||
                       (kind==51&&code.find(L"MACROBUTTON MTEditEquationSection")!=std::wstring::npos))continue;
                    if(kind==3&&numberReference(code)){++references;continue;}
                    // 厂商章节宏会更新普通 SEQ 等域，任务结束前恢复原有锁定状态。
                    invoke(field.Get(),L"Locked",DISPATCH_PROPERTYPUT,{true});
                    fields.push_back(std::move(field));
                }
                auto next=invoke(story.Get(),L"NextStoryRange",DISPATCH_PROPERTYGET);
                story=next.v.vt==VT_DISPATCH&&next.v.pdispVal?asObject(next):ComPtr<IDispatch>();
            }
        }
    }
    void release() {
        for(const auto& field:fields)invoke(field.Get(),L"Locked",DISPATCH_PROPERTYPUT,{false});
    }
};

inline void instantUpdateNumbers(WordSession& word) {
    instantMacro(word.application.Get(),L"MTUpdateFields.UpdateFields",0L,true);
}

inline void upgradeLegacyNumberStarts(IDispatch* document) {
    // 旧版固定起点紧贴行外公式编号。只升级这一组域，保留章符内部的原生重置指令。
    const auto fields=instantCollection(get(document,L"Content").Get(),L"Fields");
    struct Seed {ComPtr<IDispatch> field;std::wstring name;long value;};
    for(size_t i=1;i<fields.size();++i){
        if(integer(fields[i].Get(),L"Type")!=51||!nativeNumberField(51,text(get(fields[i].Get(),L"Code").Get(),L"Text")))continue;
        long start=nativeFieldSpan(fields[i].Get()).start;
        std::vector<Seed> seeds;
        for(size_t j=i;j>0;--j){
            auto field=fields[j-1];if(integer(field.Get(),L"Type")!=12)break;
            const auto span=nativeFieldSpan(field.Get());if(span.end!=start)break;
            std::wistringstream tokens(text(get(field.Get(),L"Code").Get(),L"Text"));
            std::wstring seq,name,reset,hidden,extra;long value{};
            if(!(tokens>>seq>>name>>reset>>value>>hidden)||tokens>>extra||seq!=L"SEQ"||reset!=L"\\r"||hidden!=L"\\h"||
               (name!=L"MTEqn"&&name!=L"MTChap"&&name!=L"MTSec")||value<0||value>999999)break;
            seeds.push_back({field,name,value});start=span.start;
        }
        if(seeds.empty())continue;
        auto para=collectionItem(get(docRange(document,start,start).Get(),L"Paragraphs").Get(),1);
        if(!integer(get(get(para.Get(),L"Range").Get(),L"InlineShapes").Get(),L"Count"))continue;
        auto origin=nativeField(document,start,L"SEQ DMTBNumberOrigin");
        nativeStartContext(document,origin.Get());
        for(auto seed=seeds.rbegin();seed!=seeds.rend();++seed)nativeStartValue(document,seed->field.Get(),seed->name,seed->value);
    }
}

inline InstantResult instantFormatNumbers(WordSession& word,const EquationNumbering& settings) {
    auto doc=word.document.Get();
    const auto count=instantBodyNumbers(doc);
    if(!count)return {};
    instantLoadMathType(word);
    upgradeLegacyNumberStarts(doc);
    InstantFieldLocks protection(doc);
    nativeProperty(doc,L"MTEquationNumber2",settings.format);
    nativeProperty(doc,L"MTCustomEquationNumber",settings.custom?L"1":L"0");
    instantMacro(word.application.Get(),L"MTEqnNumFormat.UpdateEquationNumbers",0L,settings.format.c_str());
    instantUpdateNumbers(word);
    protection.release();
    require(instantBodyNumbers(doc)==count,"INSTANT_NUMBER_COUNT_CHANGED");
    return {count,0,protection.references};
}

inline std::wstring instantFormatProperty(IDispatch* document) {
    for(const auto& property:instantCollection(document,L"CustomDocumentProperties"))
        if(text(property.Get(),L"Name")==L"MTEquationNumber2")return text(property.Get(),L"Value");
    return {};
}

inline void instantRightTabs(IDispatch* document,IDispatch* shape) {
    auto page=get(collectionItem(get(document,L"Sections").Get(),information(shape,2)).Get(),L"PageSetup");
    auto columns=get(page.Get(),L"TextColumns");
    const auto width=number(collectionItem(columns.Get(),1).Get(),L"Width");
    auto format=get(shape,L"ParagraphFormat");
    const auto left=number(format.Get(),L"LeftIndent"),right=width-number(format.Get(),L"RightIndent");
    require(right>left,"INSTANT_DISPLAY_WIDTH_INVALID");
    invoke(format.Get(),L"Alignment",DISPATCH_PROPERTYPUT,{0L});
    invoke(format.Get(),L"CharacterUnitFirstLineIndent",DISPATCH_PROPERTYPUT,{0L});
    invoke(format.Get(),L"FirstLineIndent",DISPATCH_PROPERTYPUT,{0L});
    auto tabs=get(format.Get(),L"TabStops");
    invoke(tabs.Get(),L"ClearAll",DISPATCH_METHOD);
    invoke(tabs.Get(),L"Add",DISPATCH_METHOD,{(left+right)/2,1L,0L});
    invoke(tabs.Get(),L"Add",DISPATCH_METHOD,{right,2L,0L});
}

inline InstantResult instantAddRightNumbers(WordSession& word,EquationNumbering settings) {
    auto doc=word.document.Get();
    ScanOptions scanOptions;scanOptions.capturePoints=false;
    const auto scan=scanDocumentText(doc,false,true,true,false,scanOptions);
    std::vector<const ScanItem*> targets;
    for(const auto& item:scan.items)if(item.existingDisplay){
        const bool hasNumber=std::any_of(scan.fieldSnapshots.begin(),scan.fieldSnapshots.end(),[&](const auto& field){
            return field.span.start>=item.span.start&&field.span.end<=item.span.end&&nativeNumberField(field.kind,field.code);
        });
        if(!hasNumber)targets.push_back(&item);
    }
    InstantResult result;
    for(const auto& shape:scan.shapes)if(shape.type==1&&shape.classType==L"Equation.DSMT4"){
        auto range=docRange(doc,shape.span.start,shape.span.end);
        if(information(range.Get(),12))continue;
        auto para=get(collectionItem(get(range.Get(),L"Paragraphs").Get(),1).Get(),L"Range");
        const auto span=bounds(para.Get());
        if(span.end>shape.span.end&&whitespaceOnly(text(docRange(doc,span.start,shape.span.start).Get(),L"Text"))&&
           manualEquationNumber(text(docRange(doc,shape.span.end,span.end).Get(),L"Text")))++result.skipped;
    }
    if(targets.empty())return result;
    instantLoadMathType(word);
    InstantFieldLocks protection(doc);
    if(auto format=instantFormatProperty(doc);!format.empty())settings.format=std::move(format);
    else {
        nativeProperty(doc,L"MTEquationNumber2",settings.format);
        nativeProperty(doc,L"MTCustomEquationNumber",settings.custom?L"1":L"0");
    }
    const auto original=instantBodyNumbers(doc);
    for(auto it=targets.rbegin();it!=targets.rend();++it){
        const auto& item=**it;
        const long start=item.position.sourceStart;
        const auto shape=std::lower_bound(scan.shapes.begin(),scan.shapes.end(),start,[](const auto& value,long offset){
            return value.span.start<offset;
        });
        require(shape!=scan.shapes.end()&&shape->span.start==start,"INSTANT_DISPLAY_SHAPE_MISSING");
        // Word 的 EMBED 域使用完整域坐标，OLE 对象显示为一个字符时仍可能占多位。
        const long end=shape->span.end,objectLength=end-start;
        if(end>=item.span.end){++result.skipped;continue;}
        auto gap=docRange(doc,end,item.span.end-1);
        if(end<item.span.end-1&&integer(get(gap.Get(),L"Fields").Get(),L"Count")!=0){++result.skipped;continue;}
        // 末尾只留一个右对齐 Tab，前部已有的隐藏起始值域保持原位。
        invoke(gap.Get(),L"Text",DISPATCH_PROPERTYPUT,{L"\t"});
        auto prefix=docRange(doc,item.span.start,start);
        long after=end+1;
        if(integer(get(prefix.Get(),L"Fields").Get(),L"Count")==0){
            if(text(prefix.Get(),L"Text")!=L"\t"){
                invoke(prefix.Get(),L"Text",DISPATCH_PROPERTYPUT,{L"\t"});
                after=item.span.start+objectLength+2;
            }
        }else if(start==item.span.start||text(docRange(doc,start-1,start).Get(),L"Text")!=L"\t"){
            invoke(docRange(doc,start,start).Get(),L"InsertBefore",DISPATCH_METHOD,{L"\t"});
            ++after;
        }
        instantRightTabs(doc,docRange(doc,after-objectLength-1,after-1).Get());
        nativeNumber(doc,after,settings);
        ++result.changed;
    }
    if(result.changed){instantUpdateNumbers(word);result.references=protection.references;}
    protection.release();
    require(instantBodyNumbers(doc)==original+result.changed,"INSTANT_NUMBER_COUNT_CHANGED");
    return result;
}

inline InstantResult instantInsertChapterBreaks(WordSession& word,const EquationNumbering& settings) {
    auto doc=word.document.Get(),app=word.application.Get();
    auto body=get(doc,L"Content");
    const auto paragraphs=instantCollection(body.Get(),L"Paragraphs");
    std::vector<long> boundaries,numbers;
    struct Anchor {long start,end,level,value;bool ownParagraph;};
    struct Break {long start;bool chapter,section;};
    std::vector<Anchor> headings;
    std::vector<Break> breaks;
    long chapter=settings.chapter-1,section=settings.section-1;
    for(size_t i=0;i<paragraphs.size();++i){
        const auto level=integer(paragraphs[i].Get(),L"OutlineLevel");
        if(level>9)continue;
        auto range=get(paragraphs[i].Get(),L"Range");
        const auto span=bounds(range.Get());
        boundaries.push_back(span.start);
        if(level>2||information(range.Get(),12))continue;
        const auto list=get(range.Get(),L"ListFormat");
        const long value=integer(list.Get(),L"ListValue");
        long index{};
        if(level==1){chapter=value>0?value:chapter+1;section=0;index=chapter;}
        else{section=value>0?value:section+1;index=section;}
        bool separate=i+1==paragraphs.size();
        if(!separate){
            auto following=get(paragraphs[i+1].Get(),L"Range");
            separate=integer(paragraphs[i+1].Get(),L"OutlineLevel")<=9||information(following.Get(),12)||
                integer(get(following.Get(),L"InlineShapes").Get(),L"Count")!=0||integer(get(following.Get(),L"OMaths").Get(),L"Count")!=0;
        }
        headings.push_back({span.start,span.end,level,index,separate});
    }
    for(const auto& field:instantCollection(body.Get(),L"Fields")){
        if(integer(field.Get(),L"Type")!=51)continue;
        const auto code=text(get(field.Get(),L"Code").Get(),L"Text");
        if(nativeNumberField(51,code))numbers.push_back(nativeFieldSpan(field.Get()).start);
        else if(code.find(L"MACROBUTTON MTEditEquationSection")!=std::wstring::npos)
            breaks.push_back({nativeFieldSpan(field.Get()).start,code.find(L"SEQ MTChap ")!=std::wstring::npos,
                code.find(L"SEQ MTSec ")!=std::wstring::npos});
    }
    InstantResult result;
    std::unique_ptr<InstantFieldLocks> protection;
    for(auto it=headings.rbegin();it!=headings.rend();++it){
        const auto& heading=*it;
        const auto next=std::upper_bound(boundaries.begin(),boundaries.end(),heading.start);
        const auto firstNumber=std::lower_bound(numbers.begin(),numbers.end(),heading.end);
        const auto boundary=std::min(next==boundaries.end()?LONG_MAX:*next,firstNumber==numbers.end()?LONG_MAX:*firstNumber);
        const auto existing=std::find_if(breaks.begin(),breaks.end(),[&](const auto& marker){
            return marker.start>=heading.start&&marker.start<boundary&&(heading.level==1?marker.chapter:marker.section);
        });
        if(existing!=breaks.end())continue;
        if(!protection){instantLoadMathType(word);protection=std::make_unique<InstantFieldLocks>(doc);}
        const long position=heading.end;
        if(heading.ownParagraph){
            // 下一段是标题、表格或公式时，用独立隐藏段隔开，避免影响目录或公式排版。
            invoke(docRange(doc,position-1,position-1).Get(),L"InsertBefore",DISPATCH_METHOD,{L"\r"});
            auto paragraph=docRange(doc,position,position+1);
            invoke(get(paragraph.Get(),L"ParagraphFormat").Get(),L"Style",DISPATCH_PROPERTYPUT,{-1L});
            invoke(get(paragraph.Get(),L"Font").Get(),L"Hidden",DISPATCH_PROPERTYPUT,{true});
        }
        invoke(docRange(doc,position,position).Get(),L"Select",DISPATCH_METHOD);
        invoke(app,L"Run",DISPATCH_METHOD,{heading.level==1?L"MTCommand_InsertNextChapter":L"MTCommand_InsertNextSection"});
        auto para=get(collectionItem(get(docRange(doc,position,position).Get(),L"Paragraphs").Get(),1).Get(),L"Range");
        bool reset{};
        for(const auto& field:instantCollection(para.Get(),L"Fields")){
            if(integer(field.Get(),L"Type")!=51||nativeFieldSpan(field.Get()).start!=position)continue;
            auto code=get(field.Get(),L"Code");
            if(text(code.Get(),L"Text").find(L"MACROBUTTON MTEditEquationSection")==std::wstring::npos)continue;
            const wchar_t* sequence=heading.level==1?L"MTChap":L"MTSec";
            for(const auto& child:instantCollection(code.Get(),L"Fields")){
                auto instruction=get(child.Get(),L"Code");
                if(!nativeSequenceField(integer(child.Get(),L"Type"),text(instruction.Get(),L"Text"),sequence))continue;
                const auto replace=L"SEQ "+std::wstring(sequence)+L" \\r "+std::to_wstring(heading.value)+L" \\h \\* MERGEFORMAT";
                invoke(instruction.Get(),L"Text",DISPATCH_PROPERTYPUT,{replace.c_str()});
                reset=true;
                break;
            }
            break;
        }
        require(reset,"INSTANT_CHAPTER_BREAK_NOT_INSERTED");
        ++result.changed;
    }
    if(result.changed&&!numbers.empty()){upgradeLegacyNumberStarts(doc);instantUpdateNumbers(word);result.references=protection->references;}
    if(protection)protection->release();
    return result;
}

inline InstantResult instantNative(WordSession& word,const InstantOptions& options) {
    require(word.owned&&word.document,"INSTANT_OWN_WORD_REQUIRED");
    switch(options.action){
    case InstantAction::AddRightNumbers:return instantAddRightNumbers(word,options.numbering);
    case InstantAction::InsertChapterBreaks:return instantInsertChapterBreaks(word,options.numbering);
    case InstantAction::FormatNumbers:return instantFormatNumbers(word,options.numbering);
    default:throw std::runtime_error("INSTANT_NATIVE_ACTION_UNSUPPORTED");
    }
}
