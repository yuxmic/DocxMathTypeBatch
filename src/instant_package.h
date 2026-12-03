// 即时处理只改文档字段与排版。公式资产沿用原包并留在原有关系上。
#pragma once

struct InstantField {
    ComPtr<IXMLDOMNode> first,last,separator;
    std::wstring code;
    size_t begin{},end{};
    bool simple{};
};
struct InstantBookmark {std::wstring name;size_t begin{},end{};ComPtr<IXMLDOMNode> first,last;};
struct InstantStory {
    ComPtr<IOpcPart> part;
    ComPtr<IXMLDOMDocument2> document;
    std::vector<InstantField> fields;
    std::vector<InstantBookmark> bookmarks;
    bool changed{};
};

void instantIndex(InstantStory& story,IXMLDOMNode* paragraph=nullptr){
    std::vector<size_t> stack;
    std::map<std::wstring,size_t> bookmarks;
    size_t at{};
    for(const auto& node:nodes(paragraph?paragraph:story.document.Get(),paragraph?
            L"w:r/w:fldChar | w:fldSimple | w:r/w:instrText":
            L"//w:fldChar | //w:fldSimple | //w:instrText | //w:bookmarkStart | //w:bookmarkEnd")){
        ++at;
        if(select(node.Get(),L"self::w:bookmarkStart")){
            bookmarks[attribute(node.Get(),L"w:id")]=story.bookmarks.size();
            story.bookmarks.push_back({attribute(node.Get(),L"w:name"),at,at,node});
        }else if(select(node.Get(),L"self::w:bookmarkEnd")){
            if(auto it=bookmarks.find(attribute(node.Get(),L"w:id"));it!=bookmarks.end()){
                auto& book=story.bookmarks[it->second];book.end=at;book.last=node;bookmarks.erase(it);
            }
        }else if(select(node.Get(),L"self::w:fldSimple")){
            story.fields.push_back({node,node,{},attribute(node.Get(),L"w:instr"),at,at,true});
        }else if(select(node.Get(),L"self::w:instrText")){
            if(!stack.empty()&&!story.fields[stack.back()].separator&&!select(node.Get(),L"ancestor::w:fldSimple"))
                story.fields[stack.back()].code+=nodeText(node.Get());
        }else{
            const auto kind=attribute(node.Get(),L"w:fldCharType");
            if(kind==L"begin"){
                stack.push_back(story.fields.size());story.fields.push_back({node,{},{},{},at});
            }else if(!stack.empty()){
                auto& field=story.fields[stack.back()];
                if(kind==L"separate")field.separator=node;
                else if(kind==L"end"){
                    field.last=node;field.end=at;stack.pop_back();
                    // 还原条件域选用的计数器名，用于识别并清理本工具写入的起点。
                    if(!stack.empty()&&story.fields[stack.back()].code==L" SEQ "&&field.code.find(L"DMTBIdle\"")!=std::wstring::npos)
                        story.fields[stack.back()].code+=nativeStartTarget(field.code);
                }
            }
        }
    }
}
std::pair<std::wstring,std::wstring> instantInstruction(const std::wstring& code){
    const auto first=code.find_first_not_of(L" \r\n\t");
    if(first==std::wstring::npos)return {};
    const auto space=code.find_first_of(L" \r\n\t",first);
    auto command=code.substr(first,space==std::wstring::npos?space:space-first);
    for(auto& letter:command)letter=static_cast<wchar_t>(towupper(letter));
    if(space==std::wstring::npos)return {command,{}};
    const auto start=code.find_first_not_of(L" \r\n\t",space);
    if(start==std::wstring::npos)return {command,{}};
    const bool quoted=code[start]==L'"';
    const auto end=quoted?code.find(L'"',start+1):code.find_first_of(L" \r\n\t",start);
    return {command,code.substr(start+quoted,end==std::wstring::npos?end:end-start-quoted)};
}
bool instantNumber(const InstantField& field){
    const auto [command,name]=instantInstruction(field.code);
    return command==L"MACROBUTTON"&&name==L"MTPlaceRef";
}
bool instantNumberingField(const InstantField& field){
    const auto [command,name]=instantInstruction(field.code);
    return (command==L"MACROBUTTON"&&(name==L"MTPlaceRef"||name==L"MTEditEquationSection"||name==L"MTEditEquationSection2"))||
           (command==L"SEQ"&&(name==L"MTEqn"||name==L"MTChap"||name==L"MTSec"||name==L"DMTBNumberOrigin"));
}
bool instantReset(const InstantField& field){
    const auto [command,name]=instantInstruction(field.code);
    return command==L"SEQ"&&(name==L"MTEqn"||name==L"MTChap"||name==L"MTSec"||name==L"DMTBNumberOrigin")&&
           field.code.find(L"\\r")!=std::wstring::npos&&field.code.find(L"\\h")!=std::wstring::npos;
}
bool instantMarker(IXMLDOMNode* node){
    return bool(select(node,L"self::w:bookmarkStart | self::w:bookmarkEnd | self::w:proofErr"));
}
void instantRemove(IXMLDOMNode* node){
    check(ultraParent(node)->removeChild(node,nullptr),"Remove immediate processing XML");
}
ComPtr<IXMLDOMNode> instantBoundary(IXMLDOMNode* marker){
    auto run=ultraParent(marker);
    require(select(run.Get(),L"self::w:r")&&nodes(run.Get(),L"*[not(self::w:rPr)]").size()==1,
            "Unsupported shared MathType field boundary");
    return run;
}
ComPtr<IXMLDOMNode> instantSibling(IXMLDOMNode* node,bool before=false){
    // 只略过 XML 元素间的排版空白，不跨过正文、注释或其他未知节点。
    ComPtr<IXMLDOMNode> current(node);
    for(;;){
        ComPtr<IXMLDOMNode> next;
        check(before?current->get_previousSibling(&next):current->get_nextSibling(&next),"Read adjacent MathType field node");
        if(!next)return {};
        DOMNodeType type{};check(next->get_nodeType(&type),"Read MathType field node type");
        if(type!=NODE_TEXT||nodeText(next.Get()).find_first_not_of(L" \t\r\n")!=std::wstring::npos)return next;
        current=std::move(next);
    }
}
std::vector<ComPtr<IXMLDOMNode>> instantFieldNodes(const InstantField& field){
    if(field.simple)return {field.first};
    require(field.last!=nullptr,"Unclosed MathType field");
    auto first=instantBoundary(field.first.Get()),last=instantBoundary(field.last.Get());
    auto parent=ultraParent(first.Get());
    require(ultraSame(parent.Get(),ultraParent(last.Get()).Get()),"MathType field spans unrelated XML containers");
    std::vector<ComPtr<IXMLDOMNode>> fieldNodes;
    for(auto current=first;current;){
        fieldNodes.push_back(current);
        if(ultraSame(current.Get(),last.Get()))return fieldNodes;
        current=instantSibling(current.Get());
    }
    throw std::runtime_error("Could not locate complete MathType field");
}
void instantRemoveNumber(const InstantField& field,bool removeTab=true){
    const auto fieldNodes=instantFieldNodes(field);
    auto before=instantSibling(fieldNodes.front().Get(),true);
    while(before&&instantMarker(before.Get()))before=instantSibling(before.Get(),true);
    if(removeTab&&before&&select(before.Get(),L"self::w:r[w:tab and count(*[not(self::w:rPr)])=1]")&&
       select(ultraParent(before.Get()).Get(),L"self::w:p[w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4']]"))instantRemove(before.Get());
    // 只删编号域，保留其中的书签标记，其他书签用法仍有合法位置。
    for(const auto& node:fieldNodes){
        if(instantMarker(node.Get()))continue;
        require(select(node.Get(),L"self::w:r | self::w:fldSimple")&&
                !select(node.Get(),L".//w:object | .//w:drawing | .//w:bookmarkStart | .//w:bookmarkEnd | .//m:oMath"),
                "MathType numbered field contains content that cannot be safely removed");
        instantRemove(node.Get());
    }
}
void instantFreezeReference(const InstantField& field){
    const auto fieldNodes=instantFieldNodes(field);
    if(field.simple){
        require(!ultraBlank(nodeText(field.first.Get())),"Equation reference has no saved result");
        auto parent=ultraParent(field.first.Get());
        for(const auto& child:nodes(field.first.Get(),L"*"))
            check(parent->insertBefore(child.Get(),Value(field.first.Get()).v,nullptr),"Keep saved equation reference");
        instantRemove(field.first.Get());return;
    }
    require(field.separator!=nullptr,"Equation reference has no saved result");
    const auto separator=instantBoundary(field.separator.Get());
    const auto finish=fieldNodes.back();
    bool result{},visible{};
    for(const auto& node:fieldNodes){
        if(instantMarker(node.Get()))continue;
        if(result&&!ultraSame(node.Get(),finish.Get())){
            if(auto value=select(node.Get(),L".//w:t[1]");value&&!ultraBlank(nodeText(value.Get())))visible=true;
            continue;
        }
        result=ultraSame(node.Get(),separator.Get());
        require(select(node.Get(),L"self::w:r")&&!select(node.Get(),L".//w:object | .//w:drawing | .//m:oMath"),
                "Equation reference contains unsupported XML");
        instantRemove(node.Get());
    }
    require(visible,"Equation reference has no saved text");
}

constexpr const wchar_t* instantObject=L"w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4' and @Type='Embed']";
bool isMathEmbed(const std::wstring& code){
    const auto [command,name]=instantInstruction(code);
    return command==L"EMBED"&&_wcsicmp(name.c_str(),L"Equation.DSMT4")==0;
}
bool singleSimpleEmbed(IXMLDOMNode* field){
    return isMathEmbed(attribute(field,L"w:instr"))&&nodes(field,L"w:r/w:object").size()==1&&
        !select(field,L"*[not(self::w:r or self::w:bookmarkStart or self::w:bookmarkEnd or self::w:proofErr)] | w:r/*[not(self::w:rPr or self::w:object)]");
}
struct InstantEquation {
    ComPtr<IXMLDOMNode> first,last;
    std::vector<ComPtr<IXMLDOMNode>> prefix,suffix;
    std::wstring before,after;
};
InstantEquation instantEquation(IXMLDOMNode* paragraph,const InstantStory& story,
                               const std::vector<ComPtr<IXMLDOMNode>>& excluded={},bool forExport=false){
    const auto shapes=nodes(paragraph,forExport?L"w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4' and @Type='Embed'] | w:fldSimple/w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4' and @Type='Embed']":instantObject);
    if(shapes.size()!=1)return {};
    const auto object=ultraParent(shapes.front().Get()),run=ultraParent(object.Get());
    auto simple=select(run.Get(),L"parent::w:fldSimple");
    if(simple&&!singleSimpleEmbed(simple.Get()))return {};
    auto objectContainer=simple?simple:run;InstantEquation item;item.first=objectContainer;
    const InstantField* embed{};
    if(select(run.Get(),L"preceding-sibling::w:r[w:fldChar/@w:fldCharType='separate']")){
        for(const auto& field:story.fields){
            const auto [command,name]=instantInstruction(field.code);
            if(command==L"EMBED"&&name==L"Equation.DSMT4"&&field.separator&&field.last&&
               ultraSame(ultraParent(ultraParent(field.first.Get()).Get()).Get(),paragraph)){
                if(embed)return {};
                embed=&field;
            }
        }
    }
    std::vector<ComPtr<IXMLDOMNode>> objectNodes{objectContainer};
    if(embed){
        // 手打尾号识别需要独占的域边界。边界与正文共用 run 时保留原文字。
        if(nodes(ultraParent(embed->first.Get()).Get(),L"*[not(self::w:rPr)]").size()!=1||
           nodes(ultraParent(embed->last.Get()).Get(),L"*[not(self::w:rPr)]").size()!=1||
           !ultraSame(ultraParent(ultraParent(embed->last.Get()).Get()).Get(),paragraph))return {};
        objectNodes=instantFieldNodes(*embed);
        if(std::none_of(objectNodes.begin(),objectNodes.end(),[&](const auto& node){return ultraSame(node.Get(),run.Get());}))return {};
        item.first=objectNodes.front();
    }
    item.last=objectNodes.back();
    bool after{};
    for(const auto& child:nodes(paragraph,L"*")){
        if(std::any_of(excluded.begin(),excluded.end(),[&](const auto& node){return ultraSame(node.Get(),child.Get());}))continue;
        if(instantMarker(child.Get())||select(child.Get(),L"self::w:pPr"))continue;
        if(std::any_of(objectNodes.begin(),objectNodes.end(),[&](const auto& node){return ultraSame(node.Get(),child.Get());})){
            if(ultraSame(child.Get(),objectContainer.Get())){
                if(nodes(run.Get(),L"*[not(self::w:rPr or self::w:lastRenderedPageBreak)]").size()!=1)return {};
                after=true;
            }
            continue;
        }
        if(!select(child.Get(),L"self::w:r"))return {};
        for(const auto& node:nodes(child.Get(),L"*[not(self::w:rPr)]")){
            if(select(node.Get(),L"self::w:lastRenderedPageBreak"))continue;
            const bool tab=bool(select(node.Get(),L"self::w:tab"));
            if(!tab&&!select(node.Get(),L"self::w:t"))return {};
            (after?item.suffix:item.prefix).push_back(node);
            (after?item.after:item.before)+=tab?L"\t":nodeText(node.Get());
        }
    }
    return item;
}
void instantClearTail(IXMLDOMNode* paragraph,size_t offset){
    // 从独立 LaTeX 或 OMML 后面删除手打尾号，允许公式和尾号共用同一个文本节点。
    for(const auto& node:nodes(paragraph,L"w:r/w:t | w:r/w:tab")){
        const bool tab=bool(select(node.Get(),L"self::w:tab"));
        const auto value=tab?std::wstring(L"\t"):nodeText(node.Get());
        if(offset>=value.size()){offset-=value.size();continue;}
        if(offset)ultraText(node.Get(),value.substr(0,offset));
        else instantRemove(node.Get());
        offset=0;
    }
}
void instantManuals(InstantStory& story,InstantResult& result,bool allStories=false){
    auto* document=story.document.Get();
    UltraResult ignored;
    for(auto& item:candidates(document,ignored,allStories?L"//w:p[not(ancestor::w:del or ancestor::w:moveFrom)]":L"/w:document/w:body/w:p"))if(item.manualNumber){
        instantClearTail(item.paragraph.Get(),item.textStart+item.textLength);
        story.changed=true;++result.changed;
    }
    for(const auto& para:nodes(document,allStories?L"//w:p[(w:r/w:object or w:fldSimple/w:r/w:object) and not(ancestor::w:del or ancestor::w:moveFrom)]":L"/w:document/w:body/w:p[w:r/w:object]")){
        InstantStory local;instantIndex(local,para.Get());
        const auto item=instantEquation(para.Get(),local,{},allStories);
        if(item.first&&ultraBlank(item.before)&&manualEquationNumber(item.after)){
            for(const auto& node:item.suffix)instantRemove(node.Get());
            story.changed=true;++result.changed;
        }
    }
}
bool instantAdjacentMark(IXMLDOMNode* boundary,IXMLDOMNode* mark,bool before){
    ComPtr<IXMLDOMNode> current(boundary);
    for(;;){
        auto next=instantSibling(current.Get(),before);
        if(!next)return false;
        if(ultraSame(next.Get(),mark))return true;
        if(!instantMarker(next.Get()))return false;
        current=std::move(next);
    }
}
std::wstring bookmarkKey(std::wstring name){
    for(auto& letter:name)letter=static_cast<wchar_t>(towupper(letter));
    return name;
}
void instantEraseNumbers(std::vector<InstantStory>& stories,InstantResult& result,bool forExport=false){
    std::set<std::wstring> targets;
    for(const auto& story:stories)for(const auto& field:story.fields)if(instantNumber(field)){
        require(field.last!=nullptr,"Unclosed MathType numbered field");
        if(story.bookmarks.empty())continue;
        const auto first=field.simple?field.first:instantBoundary(field.first.Get());
        const auto last=field.simple?field.last:instantBoundary(field.last.Get());
        // 编号书签的两个边界都在编号域内或紧贴编号域。覆盖整段或整章的普通引用保留。
        for(const auto& mark:story.bookmarks)
            if(mark.last&&mark.begin<field.end&&mark.end>field.begin&&
               (mark.begin>field.begin||instantAdjacentMark(first.Get(),mark.first.Get(),true))&&
               (mark.end<field.end||instantAdjacentMark(last.Get(),mark.last.Get(),false)))targets.insert(bookmarkKey(mark.name));
    }
    if(!targets.empty())for(auto& story:stories)for(const auto& field:story.fields){
        const auto [command,name]=instantInstruction(field.code);
        if(command==L"REF"&&targets.count(bookmarkKey(name))){
            instantFreezeReference(field);story.changed=true;++result.references;
        }
    }
    for(auto& story:stories){
        if(forExport){
            // 外层编号或章节符已经包含内部的 SEQ，按文档顺序只删除一次。
            size_t removedThrough{};
            for(const auto& field:story.fields){
                if(field.begin<=removedThrough||!instantNumberingField(field))continue;
                // 正文可单独引用当前章号或式号。独立 SEQ 只清除隐藏的计数辅助域。
                if(instantInstruction(field.code).first==L"SEQ"&&field.code.find(L"\\h")==std::wstring::npos)continue;
                if(!select(field.first.Get(),L"ancestor::w:p"))continue;
                instantRemoveNumber(field,instantNumber(field));
                story.changed=true;++result.changed;removedThrough=field.end;
            }
            instantManuals(story,result,true);
            continue;
        }
        if(&story==&stories.front())instantManuals(story,result);
        std::vector<const InstantField*> resets;
        for(const auto& field:story.fields)if(field.last&&instantReset(field))resets.push_back(&field);
        for(const auto& field:story.fields)if(instantNumber(field)){
            auto first=field.simple?field.first:instantBoundary(field.first.Get());
            // 旧转换器把自定义起始序号写在编号前的相邻隐藏域。只移除属于本编号的序号种子。
            bool keepContext=false;
            for(;;){
                auto previous=instantSibling(first.Get(),true);
                if(!previous)break;
                if(instantMarker(previous.Get())){first=std::move(previous);continue;}
                auto seed=std::find_if(resets.begin(),resets.end(),[&](const InstantField* value){
                    return field.begin>value->end&&ultraSame(previous.Get(),value->simple?value->last.Get():ultraParent(value->last.Get()).Get());
                });
                if(seed==resets.end())break;
                const auto seedField=*seed;
                const auto name=instantInstruction(seedField->code).second;
                if(name==L"MTEqn"||(name==L"DMTBNumberOrigin"&&!keepContext))instantRemoveNumber(*seedField);
                else {keepContext=true;first=seedField->simple?seedField->first:instantBoundary(seedField->first.Get());}
                resets.erase(seed);
            }
            instantRemoveNumber(field);story.changed=true;++result.changed;
        }
    }
}
bool instantAddNumbers(InstantStory& main,const EquationNumbering& settings,InstantResult& result,IXMLDOMDocument2* styles=nullptr){
    // 快路径只处理与原极速编号相同的布局和计数；其他文档交由 Word 处理。
    if(settings.start!=1||settings.custom||settings.format!=L"(#E1)"||
       std::any_of(main.fields.begin(),main.fields.end(),instantNumberingField))return false;
    auto* document=main.document.Get();
    const auto sections=nodes(document,L"//w:sectPr");
    if(sections.size()!=1||!select(sections.front().Get(),L"w:pgSz")||!select(sections.front().Get(),L"w:pgMar")||
       select(sections.front().Get(),L"w:bidi | w:rtlGutter | w:cols/w:col | w:pgMar[@w:gutter != '0']"))return false;
    const auto cols=select(sections.front().Get(),L"w:cols");
    if(cols&&attribute(cols.Get(),L"w:num",L"1")!=L"1")return false;
    const auto width=numberWidth(document);
    require(width>0,"Positive immediate equation layout width");
    const auto center=std::to_wstring(width/2),right=std::to_wstring(width);
    const auto matchingTabs=[&](IXMLDOMNode* owner){
        const auto tabs=select(owner,L"w:pPr/w:tabs");
        if(!tabs)return true;
        const auto stops=nodes(tabs.Get(),L"*");
        if(stops.size()!=2)return false;
        bool hasCenter{},hasRight{};
        for(const auto& stop:stops){
            if(!select(stop.Get(),L"self::w:tab")||attribute(stop.Get(),L"w:leader",L"none")!=L"none")return false;
            const auto alignment=attribute(stop.Get(),L"w:val"),position=attribute(stop.Get(),L"w:pos");
            hasCenter|=alignment==L"center"&&position==center;hasRight|=alignment==L"right"&&position==right;
        }
        return hasCenter&&hasRight;
    };
    std::map<std::wstring,ComPtr<IXMLDOMNode>> paragraphStyles;
    std::wstring defaultStyle;
    constexpr auto unsupported=L"w:pPr/w:ind[@* != '0'] | w:pPr/w:numPr | w:pPr/w:bidi";
    if(styles){
        if(auto defaults=select(styles,L"w:styles/w:docDefaults/w:pPrDefault");defaults&&(select(defaults.Get(),unsupported)||!matchingTabs(defaults.Get())))return false;
        for(auto& style:nodes(styles,L"w:styles/w:style[@w:type='paragraph']")){
            const auto id=attribute(style.Get(),L"w:styleId");paragraphStyles.emplace(id,style);
            const auto applied=attribute(style.Get(),L"w:default");
            if(applied==L"1"||applied==L"true"||applied==L"on")defaultStyle=id;
        }
    }
    std::vector<std::pair<ComPtr<IXMLDOMNode>,InstantEquation>> edits;
    for(auto& para:nodes(document,L"/w:document/w:body/w:p[.//o:OLEObject[@ProgID='Equation.DSMT4']]")){
        // 同一段有正文及多式时是行内公式。独立但复杂的公式段落交给 Word 检查。
        if(nodes(para.Get(),instantObject).size()>1&&select(para.Get(),L"w:r/w:t[normalize-space(.) != '']"))continue;
        auto item=instantEquation(para.Get(),main);
        if(!item.first)return false;
        if(!ultraBlank(item.before)||(!ultraBlank(item.after)&&!manualEquationNumber(item.after)))continue;
        if(select(para.Get(),unsupported))return false;
        const auto applied=select(para.Get(),L"w:pPr/w:pStyle");
        auto id=applied?attribute(applied.Get(),L"w:val"):defaultStyle;
        for(size_t depth=0;!id.empty();++depth){
            const auto style=paragraphStyles.find(id);
            if(style==paragraphStyles.end()||depth>=paragraphStyles.size()||select(style->second.Get(),unsupported)||!matchingTabs(style->second.Get()))return false;
            auto parent=select(style->second.Get(),L"w:basedOn");id=parent?attribute(parent.Get(),L"w:val"):L"";
        }
        edits.emplace_back(para,std::move(item));
    }
    if(edits.empty())return true;
    for(const auto& [para,item]:edits){
        for(const auto& node:item.prefix)instantRemove(node.Get());
        for(const auto& node:item.suffix)instantRemove(node.Get());
        layout(document,para.Get(),L"left",width);
        auto tab=importXml(document,L"<w:r><w:tab/></w:r>");
        check(para->insertBefore(tab.Get(),Value(item.first.Get()).v,nullptr),"Center existing MathType formula");
        append(para.Get(),ultraClone(tab.Get()).Get());
        number(document,para.Get(),++result.changed);
    }
    main.changed=true;return true;
}

long instantSectionWidth(IXMLDOMNode* section){
    const auto page=select(section,L"w:pgSz"),margin=select(section,L"w:pgMar"),columns=select(section,L"w:cols");
    if(!page||!margin||select(section,L"w:bidi | w:cols/w:col"))return 0;
    const auto twips=[](IXMLDOMNode* node,const wchar_t* name,const wchar_t* fallback=L"0"){
        return std::stol(attribute(node,name,fallback));
    };
    long width=twips(page.Get(),L"w:w")-twips(margin.Get(),L"w:left")-twips(margin.Get(),L"w:right")-twips(margin.Get(),L"w:gutter");
    if(columns){
        const auto count=twips(columns.Get(),L"w:num",L"1");
        if(count<1)return 0;
        width=(width-(count-1)*twips(columns.Get(),L"w:space",L"720"))/count;
    }
    return width;
}

struct InstantCounters {long chapter{},section{},equation{};};
bool instantChapterField(const InstantField& field){
    const auto [command,name]=instantInstruction(field.code);
    return command==L"MACROBUTTON"&&(name==L"MTEditEquationSection"||name==L"MTEditEquationSection2");
}
unsigned instantChapterCounters(const InstantStory& story,const InstantField& outer,InstantCounters& counters){
    unsigned seen{};
    for(const auto& child:story.fields){
        if(child.begin<=outer.begin||child.end>=outer.end)continue;
        const auto [cmd,name]=instantInstruction(child.code);
        if(cmd!=L"SEQ")continue;
        const unsigned bit=name==L"MTChap"?4:name==L"MTSec"?2:name==L"MTEqn"?1:0;
        if(!bit)continue;
        auto& value=bit==4?counters.chapter:bit==2?counters.section:counters.equation;
        const auto reset=child.code.find(L"\\r");
        if(reset!=std::wstring::npos)value=std::max(0L,wcstol(child.code.c_str()+reset+2,nullptr,10));
        else if(child.code.find(L"\\c")==std::wstring::npos)++value;
        else continue;
        seen|=bit;
    }
    return seen;
}
#include "heading_recognition.h"

void rebuildHeadingBreaks(IXMLDOMDocument2* document,IXMLDOMDocument2* styles,IXMLDOMDocument2* numbering,const EquationNumbering& settings,InstantResult& result){
    struct Heading {ComPtr<IXMLDOMNode> paragraph;InstantCounters before,expected;bool chapter{},matched{};};
    const auto format=numberParts(settings,1);
    auto rows=readHeadingParagraphs(document,styles,numbering);
    classifyHeadings(rows);
    std::vector<Heading> headings;
    std::vector<InstantField> obsolete;
    InstantCounters current;
    bool managed=false,atHeading=false;
    for(const auto& row:rows){
        taskPulse();require(!taskCancelled(),"TASK_CANCELLED");
        const auto& para=row.paragraph;
        const bool chapter=row.role==HeadingRole::Chapter;
        const bool section=row.role==HeadingRole::Section;
        const bool heading=chapter||(section&&(!format.hasChapter||current.chapter==row.chapter));
        if(heading){
            // 两级标题都参与定位。未选的层级只用来清理旧断点，不应重置式号。
            managed=true;
            atHeading=chapter?format.hasChapter:format.hasSection;
            if(atHeading){
                const InstantCounters expected{chapter?row.chapter:current.chapter,chapter?1:row.section,0};
                headings.push_back({para,current,expected,chapter});
                current=expected;
            }
        }else if(row.role==HeadingRole::Uncertain||section){
            // 没有可靠上层章时，保留这一段范围内的手工断点和实际计数。
            managed=false;atHeading=false;
        }else if(row.role==HeadingRole::Lower)atHeading=false;

        if(row.fields){
            InstantStory local;instantIndex(local,para.Get());
            for(const auto& field:local.fields)if(instantChapterField(field)){
                if(!managed||!row.body){instantChapterCounters(local,field,current);continue;}
                bool keep=false;
                if(atHeading&&!headings.back().matched&&field.last){
                    auto& target=headings.back();auto after=target.before;
                    const auto bits=instantChapterCounters(local,field,after);
                    auto start=field.simple?field.first:ultraParent(field.first.Get());
                    const bool placed=heading||!select(start.Get(),L"preceding-sibling::*[.//w:t[normalize-space(.)!=''] or .//w:object or .//m:oMath]");
                    keep=placed&&bits==(target.chapter?7u:3u)&&after.chapter==target.expected.chapter&&after.section==target.expected.section&&after.equation==0;
                    if(keep)target.matched=true;
                }
                if(!keep)obsolete.push_back(field);
            }
        }
        if(!heading&&row.content)atHeading=false;
    }
    for(const auto& field:obsolete){
        for(const auto& child:instantFieldNodes(field)){
            if(instantMarker(child.Get()))continue;
            require(!select(child.Get(),L".//w:object | .//w:drawing | .//m:oMath | .//w:bookmarkStart | .//w:bookmarkEnd"),"Chapter field contains other document content");
            instantRemove(child.Get());
        }
        ++result.removedBreaks;
    }
    if(headings.empty())return;
    const auto sectionStyle=styles?select(styles,L"/w:styles/w:style[@w:type='character' and (w:name/@w:val='MTEquationSection' or @w:styleId='MTEquationSection')]"):ComPtr<IXMLDOMNode>();
    const auto styleId=sectionStyle?attribute(sectionStyle.Get(),L"w:styleId"):L"MTEquationSection";
    for(const auto& heading:headings)if(!heading.matched){
        // 标题尾部挂接隐藏域，段落数、标题文字和 Word 分节符都不变。
        const std::wstring run=L"<w:r><w:rPr><w:rStyle w:val='"+fieldXmlText(styleId)+L"'/><w:vanish/></w:rPr>";
        const auto begin=run+L"<w:fldChar w:fldCharType='begin'/></w:r>",end=run+L"<w:fldChar w:fldCharType='end'/></w:r>";
        auto instruction=[&](const std::wstring& code){return run+L"<w:instrText xml:space='preserve'>"+code+L"</w:instrText></w:r>";};
        auto counter=[&](const std::wstring& name,long value,bool advance=false){
            const auto reset=advance?std::wstring():L" \\r "+std::to_wstring(value);
            return begin+instruction(L" SEQ "+name+reset+L" \\h \\* MERGEFORMAT ")+end;
        };
        const bool next=heading.chapter?heading.expected.chapter==heading.before.chapter+1:heading.expected.section==heading.before.section+1;
        const auto label=heading.chapter?L"公式章 "+(next?std::wstring(L"(下一章)"):std::to_wstring(heading.expected.chapter))+L" 节 1":
                                         L"公式节 "+(next?std::wstring(L"(下一节)"):std::to_wstring(heading.expected.section));
        auto xml=begin+instruction(L" MACROBUTTON MTEditEquationSection2 ")+instruction(label)+
                 counter(L"MTEqn",0)+counter(L"MTSec",heading.expected.section,!heading.chapter&&next);
        if(heading.chapter)xml+=counter(L"MTChap",heading.expected.chapter,next);
        appendXml(document,heading.paragraph.Get(),xml+end);++result.chapterBreaks;
    }
}

bool ensureHidden(IXMLDOMDocument2* document,IXMLDOMNode* owner,bool style=false){
    auto props=select(owner,L"w:rPr");
    if(!props){
        props=importXml(document,L"<w:rPr/>");
        auto first=style?ComPtr<IXMLDOMNode>():select(owner,L"*[1]");
        if(first)check(owner->insertBefore(props.Get(),Value(first.Get()).v,nullptr),"Insert character properties");
        else append(owner,props.Get());
    }
    if(auto hidden=select(props.Get(),L"w:vanish")){
        auto value=select(hidden.Get(),L"@w:val");
        if(!value||nodeText(value.Get())==L"1"||nodeText(value.Get())==L"true"||nodeText(value.Get())==L"on")return false;
        check(value->put_text(Value(L"1").v.bstrVal),"Hide equation section mark");return true;
    }
    auto before=select(props.Get(),L"*[not(self::w:rStyle or self::w:rFonts or self::w:b or self::w:bCs or self::w:i or self::w:iCs or self::w:caps or self::w:smallCaps or self::w:strike or self::w:dstrike or self::w:outline or self::w:shadow or self::w:emboss or self::w:imprint or self::w:noProof or self::w:snapToGrid)][1]");
    auto hidden=importXml(document,L"<w:vanish/>");
    if(before)check(props->insertBefore(hidden.Get(),Value(before.Get()).v,nullptr),"Insert hidden character property");
    else append(props.Get(),hidden.Get());
    return true;
}

using NumberBookmarks=std::map<std::wstring,std::wstring>;
void updateBodyNumberReferences(const std::vector<InstantField>& references,const NumberBookmarks& numbers,InstantResult& result){
    if(numbers.empty())return;
    for(const auto& field:references){
        const auto name=instantInstruction(field.code).second;
        if(!field.simple&&!field.separator)continue;
        auto value=numbers.find(bookmarkKey(name));if(value==numbers.end())continue;
        const auto locked=attribute(field.first.Get(),L"w:fldLock");
        if(locked==L"1"||locked==L"true"||locked==L"on")continue;
        // 只同步返回书签文字的 REF。位置、段号等开关由 Word 按原域代码计算。
        std::wistringstream words(field.code);std::wstring word;words>>word>>word;
        bool textResult=true;
        while(words>>word){
            if(word==L"\\h")continue;
            if(word==L"\\*"&&words>>word&&(!_wcsicmp(word.c_str(),L"MERGEFORMAT")||!_wcsicmp(word.c_str(),L"CHARFORMAT")))continue;
            textResult=false;break;
        }
        if(!textResult)continue;
        std::vector<ComPtr<IXMLDOMNode>> runs;
        if(field.simple)runs=nodes(field.first.Get(),L"*");
        else{
            auto separator=ultraParent(field.separator.Get()),end=ultraParent(field.last.Get());
            if(!select(separator.Get(),L"self::w:r[count(*[not(self::w:rPr)])=1]")||
               !select(end.Get(),L"self::w:r[count(*[not(self::w:rPr)])=1]"))continue;
            for(auto next=instantSibling(separator.Get());next&&!ultraSame(next.Get(),end.Get());next=instantSibling(next.Get()))
                runs.push_back(next);
        }
        std::vector<ComPtr<IXMLDOMNode>> texts;
        for(const auto& run:runs){
            if(!select(run.Get(),L"self::w:r[not(*[not(self::w:rPr or self::w:t)])]")){texts.clear();break;}
            for(const auto& node:nodes(run.Get(),L"w:t"))texts.push_back(node);
        }
        if(texts.empty())continue;
        std::wstring cached;for(const auto& node:texts)cached+=nodeText(node.Get());
        if(cached==value->second)continue;
        ultraText(texts.front().Get(),value->second);
        for(size_t i=1;i<texts.size();++i)ultraText(texts[i].Get(),L"");
        ++result.references;
    }
}

bool rebuildRightNumbers(IXMLDOMDocument2* document,InstantResult& result,const EquationNumbering& settings={}){
    // 只索引含 OLE 或域的段落。Word 节宽由结尾的 sectPr 决定，公式章节符则在当前位置生效。
    const auto sections=nodes(document,L"/w:document/w:body/w:p/w:pPr/w:sectPr | /w:document/w:body/w:sectPr");
    std::vector<long> widths;
    for(const auto& section:sections)widths.push_back(instantSectionWidth(section.Get()));
    std::vector<std::pair<wchar_t,wchar_t>> components;
    auto numberTemplate=importXml(document,L"<root/>");number(document,numberTemplate.Get(),1,settings,&components);
    const auto tab=importXml(document,L"<w:r><w:tab/></w:r>");
    std::map<long,ComPtr<IXMLDOMNode>> layouts;
    size_t sectionIndex{};
    InstantCounters counters;
    bool hasBreaks=false;
    NumberBookmarks bookmarks;
    std::vector<InstantField> references;
    auto& sequence=counters.equation;
    for(const auto& para:nodes(document,L"/w:document/w:body//w:p[not(ancestor::w:txbxContent) and (w:r/w:object or w:r/w:fldChar or w:fldSimple or w:pPr/w:sectPr)]")){
        taskPulse();require(!taskCancelled(),"TASK_CANCELLED");
        const auto width=sectionIndex<widths.size()?widths[sectionIndex]:0;
        const bool body=bool(select(para.Get(),L"parent::w:body"));
        if(body&&select(para.Get(),L"w:pPr/w:sectPr"))++sectionIndex;
        InstantStory local;instantIndex(local,para.Get());
        auto savedSequence=sequence;
        std::vector<ComPtr<IXMLDOMNode>> excluded,chapterNodes;
        ComPtr<IXMLDOMNode> anchor;
        size_t outerEnd{},oldNumbers{};
        bool unsafe{};
        for(const auto& field:local.fields){
            if(field.begin<=outerEnd)continue;
            if(!field.last){unsafe=true;continue;}
            outerEnd=field.end;
            if(instantInstruction(field.code).first==L"REF"){references.push_back(field);continue;}
            if(instantChapterField(field)){
                hasBreaks=true;
                // 旧模板可能仅隐藏了域边界，显示标签及缓存还带有显式的“非隐藏”。
                if(body){
                    auto first=field.simple?field.first:ultraParent(field.first.Get());
                    auto last=field.simple?field.last:ultraParent(field.last.Get());
                    for(auto node=first;node;){
                        const bool atEnd=ultraSame(node.Get(),last.Get());
                        // 与正文共用边界 run 时保留它的文字格式。
                        if(field.simple||(!atEnd&&!ultraSame(node.Get(),first.Get()))||!select(node.Get(),L"*[not(self::w:rPr or self::w:fldChar)]")){
                            for(const auto& run:nodes(node.Get(),L"(self::w:r | self::w:fldSimple//w:r)[not(w:object or w:drawing)]"))
                                result.hiddenChanged|=ensureHidden(document,run.Get());
                        }
                        if(atEnd)break;
                        node=instantSibling(node.Get());
                    }
                }
                instantChapterCounters(local,field,counters);
                if(body&&select(para.Get(),instantObject)){
                    const auto first=field.simple?field.first:ultraParent(field.first.Get());
                    if(select(first.Get(),L"preceding-sibling::w:r/w:object"))unsafe=true;
                    else{
                        auto children=instantFieldNodes(field);
                        chapterNodes.insert(chapterNodes.end(),children.begin(),children.end());
                        savedSequence=sequence;
                    }
                }
                continue;
            }
            const bool old=instantNumber(field);
            if(old){++sequence;++oldNumbers;}
            if(!body||(!old&&!instantReset(field)))continue;
            if(!old&&oldNumbers){unsafe=true;continue;}
            const auto first=field.simple?field.first:ultraParent(field.first.Get());
            if(!select(first.Get(),L"preceding-sibling::w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4']")){
                unsafe=true;continue;
            }
            if(!field.simple&&(nodes(first.Get(),L"*[not(self::w:rPr)]").size()!=1||
                nodes(ultraParent(field.last.Get()).Get(),L"*[not(self::w:rPr)]").size()!=1)){unsafe=true;continue;}
            if(old&&!anchor)anchor=first;
            for(const auto& child:instantFieldNodes(field)){
                if(!instantMarker(child.Get())&&(!select(child.Get(),L"self::w:r | self::w:fldSimple")||
                    select(child.Get(),L".//w:object | .//w:drawing | .//m:oMath | .//w:bookmarkStart | .//w:bookmarkEnd")))unsafe=true;
                excluded.push_back(child);
            }
        }
        if(!body||!select(para.Get(),instantObject))continue;
        if(unsafe||(!oldNumbers&&!excluded.empty())||
           (oldNumbers>1&&select(para.Get(),L"w:bookmarkStart | w:bookmarkEnd"))){++result.skipped;continue;}
        auto ignored=chapterNodes;
        ignored.insert(ignored.end(),excluded.begin(),excluded.end());
        auto item=instantEquation(para.Get(),local,ignored);
        if(!item.first){if(oldNumbers||!select(para.Get(),L"w:r/w:t[normalize-space(.)!='']"))++result.skipped;continue;}
        if(!ultraBlank(item.before)||(!ultraBlank(item.after)&&!manualEquationNumber(item.after))){
            if(oldNumbers)++result.skipped;
            continue;
        }
        const bool hasTabs=select(para.Get(),L"w:pPr/w:tabs/w:tab[@w:val='right']")&&
                           select(para.Get(),L"w:pPr/w:tabs/w:tab[@w:val='center']");
        if(!hasTabs&&width<=0){++result.skipped;continue;}
        if(!hasTabs){
            auto& prepared=layouts[width];
            if(!prepared){auto sample=importXml(document,L"<w:p/>");layout(document,sample.Get(),L"left",width);prepared=select(sample.Get(),L"w:pPr");}
            layout(document,para.Get(),L"left",width,prepared.Get());
            const auto props=select(para.Get(),L"w:pPr");
            if(auto section=select(props.Get(),L"w:sectPr"))append(props.Get(),section.Get());
        }
        // 在原编号处插入，保持外部书签范围。编号内部的书签边界移到新域两侧。
        if(!anchor)for(const auto& node:item.suffix)
            if(select(node.Get(),L"self::w:t[normalize-space(.)!='']")){anchor=ultraParent(node.Get());break;}
        sequence=savedSequence+1;
        auto group=ultraClone(numberTemplate.Get());
        size_t index{};
        for(const auto& slot:nodes(group.Get(),L"w:fldSimple/w:r/w:instrText")){
            const auto [component,style]=components.at(index++);
            const long value=component==L'C'?counters.chapter:component==L'S'?counters.section:sequence;
            check(slot->put_text(Value(value?numberText(value,style).c_str():L"0").v.bstrVal),"Set rebuilt number");
        }
        for(const auto& node:excluded)if(select(node.Get(),L"self::w:bookmarkStart"))
            check(para->insertBefore(node.Get(),Value(anchor.Get()).v,nullptr),"Preserve number bookmark start");
        auto numberRuns=nodes(group.Get(),L"*");
        std::wstring displayed;
        const auto starts=nodes(para.Get(),L"w:bookmarkStart");
        if(!starts.empty()){
            // 外域中首个子域负责递增，其后的文字及子域结果构成可见编号。
            for(const auto& text:nodes(group.Get(),L"w:r[preceding-sibling::w:r/w:fldChar[@w:fldCharType='end']]/w:instrText | w:fldSimple/w:r/w:instrText"))
                displayed+=nodeText(text.Get());
        }
        for(const auto& node:numberRuns){
            if(anchor)check(para->insertBefore(node.Get(),Value(anchor.Get()).v,nullptr),"Replace right number");
            else append(para.Get(),node.Get());
        }
        for(const auto& node:excluded)if(!instantMarker(node.Get()))instantRemove(node.Get());
        for(const auto* spacing:{&item.prefix,&item.suffix})for(const auto& node:*spacing){
            const auto run=ultraParent(node.Get());instantRemove(node.Get());
            if(!select(run.Get(),L"*[not(self::w:rPr)]"))instantRemove(run.Get());
        }
        check(para->insertBefore(ultraClone(tab.Get()).Get(),Value(item.first.Get()).v,nullptr),"Center rebuilt formula");
        ultraAfter(item.last.Get(),ultraClone(tab.Get()).Get());
        if(!starts.empty()){
            const auto ends=nodes(para.Get(),L"w:bookmarkEnd");
            for(const auto& start:starts){
                if(!instantAdjacentMark(numberRuns.front().Get(),start.Get(),true))continue;
                const auto id=attribute(start.Get(),L"w:id");
                for(const auto& end:ends)if(attribute(end.Get(),L"w:id")==id&&instantAdjacentMark(numberRuns.back().Get(),end.Get(),false))
                    bookmarks[bookmarkKey(attribute(start.Get(),L"w:name"))]=displayed;
            }
        }
        ++result.changed;
    }
    updateBodyNumberReferences(references,bookmarks,result);
    return hasBreaks;
}

void instantXmlSelfTest(){
    auto document=xmlDocument(L"<w:document "+std::wstring(namespaces)+LR"(><w:body>
        <w:p><w:pPr><w:pStyle w:val="MTDisplayEquation"/></w:pPr><w:r><w:object><o:OLEObject ProgID="Equation.DSMT4" Type="Embed"/></w:object></w:r></w:p>
        <w:p><w:r><w:t>\[x\]（3-5）</w:t></w:r></w:p>
        <w:p><w:r><w:t>说明 (5)</w:t></w:r></w:p>
        <w:p><w:r><w:t>正文引用</w:t></w:r><w:r><w:object><o:OLEObject ProgID="Equation.DSMT4" Type="Embed"/></w:object></w:r><w:r><w:t>(901)</w:t></w:r></w:p>
        <w:p><w:r><w:t>正文多式</w:t></w:r><w:r><w:object><o:OLEObject ProgID="Equation.DSMT4" Type="Embed"/></w:object></w:r><w:r><w:object><o:OLEObject ProgID="Equation.DSMT4" Type="Embed"/></w:object></w:r></w:p>
        <w:sectPr><w:pgSz w:w="10000"/><w:pgMar w:left="1000" w:right="1000"/></w:sectPr>
        </w:body></w:document>)");
    check(document->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Instant test namespaces");
    auto styles=xmlDocument(L"<w:styles "+std::wstring(namespaces)+LR"(>
        <w:style w:type="paragraph" w:styleId="MTDisplayEquation"><w:pPr><w:tabs>
        <w:tab w:val="center" w:pos="4000"/><w:tab w:val="right" w:pos="8000"/>
        </w:tabs></w:pPr></w:style></w:styles>)");
    check(styles->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Instant style test namespaces");
    std::vector<InstantStory> stories{{{},document}};
    InstantResult added;
    require(instantAddNumbers(stories.front(),{},added,styles.Get())&&added.changed==1,"Add right number with matching inherited display tabs");
    auto paragraph=select(document.Get(),L"/w:document/w:body/w:p[1]");
    auto first=select(paragraph.Get(),L"w:r[w:fldChar/@w:fldCharType='begin'][1]");
    ComPtr<IXMLDOMText> indentation;
    check(document->createTextNode(Value(L"\r\n  ").v.bstrVal,&indentation),"Create test XML indentation");
    ultraAfter(first.Get(),indentation.Get());
    auto seed=importXml(document.Get(),L"<w:fldSimple w:instr='SEQ MTEqn \\r 26 \\h'/>");
    check(paragraph->insertBefore(seed.Get(),Value(first.Get()).v,nullptr),"Insert test numbering seed");
    auto start=importXml(document.Get(),L"<w:bookmarkStart w:id='42' w:name='eq1'/>");
    check(paragraph->insertBefore(start.Get(),Value(first.Get()).v,nullptr),"Insert test equation bookmark");
    auto wide=importXml(document.Get(),L"<w:bookmarkStart w:id='43' w:name='whole'/>");
    auto beforeFormula=select(paragraph.Get(),L"w:r[1]");
    check(paragraph->insertBefore(wide.Get(),Value(beforeFormula.Get()).v,nullptr),"Insert broad test bookmark");
    appendXml(document.Get(),paragraph.Get(),L"<w:bookmarkEnd w:id='42'/><w:bookmarkEnd w:id='43'/>");
    auto second=select(document.Get(),L"/w:document/w:body/w:p[3]");
    appendXml(document.Get(),second.Get(),L"<w:fldSimple w:instr='REF eq1'><w:r><w:t>(1)</w:t></w:r></w:fldSimple>"
        L"<w:fldSimple w:instr='REF whole'><w:r><w:t>whole</w:t></w:r></w:fldSimple>"
        L"<w:fldSimple w:instr='MACROBUTTON MTEditEquationSection'><w:r><w:t>chapter</w:t></w:r></w:fldSimple>");
    auto rebuilt=xmlDocument(nodeXml(document.Get()));
    check(rebuilt->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Rebuild test namespaces");
    for(int pass=0;pass<2;++pass){
        InstantResult result;rebuildRightNumbers(rebuilt.Get(),result);
        require(result.changed==1&&!result.skipped&&nodes(rebuilt.Get(),L"//w:instrText[contains(.,'MTPlaceRef')]").size()==1&&
                !select(rebuilt.Get(),L"//w:fldSimple[contains(@w:instr,'\\r 26')]")&&
                select(rebuilt.Get(),L"//w:bookmarkStart[@w:name='eq1']/following-sibling::w:r[w:instrText[contains(.,'MTPlaceRef')]]/following-sibling::w:bookmarkEnd[@w:id='42']")&&
                select(rebuilt.Get(),L"//w:fldSimple[@w:instr='REF eq1']"),"Repeated rebuild removes old seed and preserves live number reference");
    }
    // 复用正文样本检查位置、去重、格式缓存以及标题样式继承。
    auto heading=importXml(rebuilt.Get(),L"<w:p><w:pPr><w:pStyle w:val='MyHeading'/></w:pPr><w:r><w:t>标题</w:t></w:r></w:p>");
    auto body=select(rebuilt.Get(),L"/w:document/w:body"),equation=select(body.Get(),L"w:p[1]");
    check(body->insertBefore(heading.Get(),Value(equation.Get()).v,nullptr),"Insert test heading");
    auto styleRoot=select(styles.Get(),L"/w:styles");
    appendXml(styles.Get(),styleRoot.Get(),L"<w:style w:type='paragraph' w:styleId='MyHeading'><w:basedOn w:val='Base'/></w:style><w:style w:type='paragraph' w:styleId='Base'><w:pPr><w:outlineLvl w:val='0'/></w:pPr></w:style>");
    for(int pass=0;pass<2;++pass){
        const EquationNumbering format{L"[#CI-#Ea]"};
        InstantResult result;rebuildHeadingBreaks(rebuilt.Get(),styles.Get(),nullptr,format,result);
        rebuildRightNumbers(rebuilt.Get(),result,format);
        require(result.chapterBreaks==(pass?0u:1u)&&result.removedBreaks==(pass?0u:1u)&&
                select(rebuilt.Get(),L"//w:fldSimple[@w:instr='REF eq1']/w:r/w:t[.='[I-a]']")&&
                select(rebuilt.Get(),L"//w:fldSimple[@w:instr='REF whole']/w:r/w:t[.='whole']")&&
                select(heading.Get(),L"w:r[w:instrText[contains(.,'MTEditEquationSection')]]/w:rPr/w:vanish")&&
                select(equation.Get(),L"w:fldSimple[contains(@w:instr,'MTChap')]/w:r/w:instrText[.='I']")&&
                select(equation.Get(),L"w:fldSimple[contains(@w:instr,'MTEqn')]/w:r/w:instrText[.='a']"),
                "Repair misplaced chapter once and format native number components");
    }
    // 同一份正文覆盖偏低的标题样式、章内局部编号、自动列表和应当保留的手工断点。
    auto hierarchy=xmlDocument(L"<w:document "+std::wstring(namespaces)+L"><w:body/></w:document>");
    check(hierarchy->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Heading test namespaces");
    auto list=xmlDocument(L"<w:numbering "+std::wstring(namespaces)+LR"(>
        <w:abstractNum w:abstractNumId="3">
          <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="ChapterStyle"/><w:lvlText w:val="%1."/></w:lvl>
          <w:lvl w:ilvl="1"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:pStyle w:val="SectionStyle"/><w:lvlText w:val="%1.%2"/></w:lvl>
        </w:abstractNum><w:num w:numId="5"><w:abstractNumId w:val="3"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="7"/></w:lvlOverride></w:num>
        </w:numbering>)");
    check(list->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Heading list test namespaces");
    appendXml(styles.Get(),styleRoot.Get(),LR"(
        <w:style w:type="paragraph" w:styleId="Cover"><w:name w:val="Title"/></w:style>
        <w:style w:type="paragraph" w:styleId="ChapterStyle"><w:pPr><w:numPr><w:numId w:val="5"/></w:numPr><w:outlineLvl w:val="2"/></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="SectionStyle"><w:pPr><w:numPr><w:numId w:val="5"/></w:numPr><w:outlineLvl w:val="3"/></w:pPr></w:style>)");
    auto testBody=select(hierarchy.Get(),L"/w:document/w:body");
    std::vector<std::pair<long,long>> expected;
    auto addHeading=[&](const wchar_t* title,int rank=9,long chapter=0,long section=0,std::wstring props=L""){
        if(rank!=9)props+=L"<w:outlineLvl w:val='"+std::to_wstring(rank)+L"'/>";
        auto item=importXml(hierarchy.Get(),L"<w:p><w:pPr>"+props+L"</w:pPr><w:r><w:t>"+title+L"</w:t></w:r></w:p>");
        append(testBody.Get(),item.Get());expected.emplace_back(chapter,section);return item;
    };
    addHeading(L"工程报告",9,0,0,L"<w:pStyle w:val='Cover'/>");
    addHeading(L"编制单位",0);
    addHeading(L"绪论",2,1,1,L"<w:pageBreakBefore/>");addHeading(L"概述",3,1,1);
    addHeading(L"2.研究方法",2,2,1);addHeading(L"2.1 数据",3,2,1);addHeading(L"2.1.1 初筛",4);
    addHeading(L"第五章 试验",2,5,1);addHeading(L"1.数据来源",3,5,1);addHeading(L"1.1 样本",4);addHeading(L"2.计算方法",3,5,2);
    addHeading(L"操作步骤如下：");addHeading(L"1.打开文件");addHeading(L"2.选择目录");
    auto ambiguous=addHeading(L"9.1 上层章不明",3);
    appendXml(hierarchy.Get(),ambiguous.Get(),L"<w:fldSimple w:instr='MACROBUTTON MTEditEquationSection'/>");
    addHeading(L"整定方案",9,7,1,L"<w:pStyle w:val='ChapterStyle'/>");addHeading(L"试验条件",9,7,3,L"<w:pStyle w:val='SectionStyle'/>");
    for(int pass=0;pass<2;++pass){
        InstantResult result;rebuildHeadingBreaks(hierarchy.Get(),styles.Get(),list.Get(),{L"(#C1.#S1-#E1)"},result);
        require(result.chapterBreaks==(pass?0u:9u)&&!result.removedBreaks&&select(ambiguous.Get(),L"w:fldSimple"),"Keep the manual break in an ambiguous section across repeated processing");
        InstantCounters count;const auto paragraphs=nodes(testBody.Get(),L"w:p");
        for(size_t i=0;i<paragraphs.size();++i){
            InstantStory story;instantIndex(story,paragraphs[i].Get());
            unsigned counters=0;
            for(const auto& field:story.fields)if(instantChapterField(field))counters|=instantChapterCounters(story,field,count);
            const auto [chapter,section]=expected[i];
            require(chapter?(counters&&count.chapter==chapter&&count.section==section):!counters,"Write chapter and section numbers at their semantic body headings only");
        }
    }
    // 同一副本切换编号格式后，上一种格式多出的章符或节符不能再重置式号。
    struct LevelCase{const wchar_t* format;size_t chapters,sections;};
    for(const LevelCase sample: {LevelCase{L"(#C1-#E1)",4,0},LevelCase{L"[#Si/#Ea]",0,5},LevelCase{L"(#E1)",0,0}}){
        InstantResult result;rebuildHeadingBreaks(hierarchy.Get(),styles.Get(),list.Get(),{sample.format},result);
        require(nodes(testBody.Get(),L"w:p/w:r/w:instrText[starts-with(.,'公式章 ')]").size()==sample.chapters&&
                nodes(testBody.Get(),L"w:p/w:r/w:instrText[starts-with(.,'公式节 ')]").size()==sample.sections&&
                select(ambiguous.Get(),L"w:fldSimple"),"Keep only the requested heading levels in recognized text");
    }
    instantIndex(stories.front());
    InstantResult repeated;
    require(!instantAddNumbers(stories.front(),{},repeated)&&repeated.changed==0,"Use existing numbers path when right numbering already exists");
    // 反向清理与独立删除编号共用样本，核对章节符、引用文字和无关书签的不同去向。
    auto exportDoc=xmlDocument(nodeXml(document.Get()));
    check(exportDoc->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Export test namespaces");
    std::vector<InstantStory> exported{{{},exportDoc}};instantIndex(exported.front());
    InstantResult cleared;instantEraseNumbers(exported,cleared,true);
    require(cleared.references==1&&!select(exportDoc.Get(),L"//w:instrText[contains(.,'MTPlaceRef')] | //w:fldSimple[contains(@w:instr,'MTEditEquationSection') or contains(@w:instr,'MTEqn') or @w:instr='REF eq1']")&&
            select(exportDoc.Get(),L"//w:p[3]/w:r/w:t[.='(1)']")&&select(exportDoc.Get(),L"//w:fldSimple[@w:instr='REF whole']"),"Reverse export clears equation fields and keeps reference text");
    InstantResult removed;instantEraseNumbers(stories,removed);
    require(removed.changed==2&&removed.references==1&&nodes(document.Get(),L"//o:OLEObject | //w:bookmarkStart | //w:bookmarkEnd").size()==8&&
            nodeText(select(document.Get(),L"/w:document/w:body/w:p[2]/w:r/w:t").Get())==L"\\[x\\]"&&
            !select(paragraph.Get(),L".//w:fldChar | .//w:fldSimple | w:r/w:tab[preceding::w:object]")&&
            select(second.Get(),L"w:r/w:t[.='(1)']")&&select(second.Get(),L"w:fldSimple[@w:instr='REF whole']")&&
            select(second.Get(),L"w:fldSimple[contains(@w:instr,'MTEditEquationSection')]"),
            "Remove numbers while preserving equations, unrelated text, chapter breaks and reference text");
}
