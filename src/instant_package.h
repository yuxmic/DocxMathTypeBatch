// 即时处理只改文档字段与排版。公式资产沿用原包并留在原有关系上。
#pragma once

struct InstantField {
    ComPtr<IXMLDOMNode> first,last,separator;
    std::wstring code;
    size_t begin{},end{};
    bool simple{},preserveStep{};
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
bool instantEquationStep(const InstantField& field){
    const auto [command,name]=instantInstruction(field.code);
    return command==L"SEQ"&&name==L"MTEqn"&&field.code.find(L"\\h")!=std::wstring::npos&&
           field.code.find(L"\\c")==std::wstring::npos&&field.code.find(L"\\r")==std::wstring::npos;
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
void instantRemoveNumber(const InstantField& field,bool removeTab=true,bool exported=false){
    const auto fieldNodes=instantFieldNodes(field);
    auto before=instantSibling(fieldNodes.front().Get(),true);
    while(before&&instantMarker(before.Get()))before=instantSibling(before.Get(),true);
    if(removeTab&&before&&select(before.Get(),L"self::w:r[w:tab and count(*[not(self::w:rPr)])=1]")&&
       (exported||select(ultraParent(before.Get()).Get(),L"self::w:p[.//w:object/o:OLEObject[@ProgID='Equation.DSMT4']]")))instantRemove(before.Get());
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

constexpr const wchar_t* instantObject=
    L"w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4' and @Type='Embed'] | "
    L"w:fldSimple/w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4' and @Type='Embed']";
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
                               const std::vector<ComPtr<IXMLDOMNode>>& excluded={}){
    const auto shapes=nodes(paragraph,instantObject);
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
void instantManuals(InstantStory& story,InstantResult& result){
    auto* document=story.document.Get();
    UltraResult ignored;
    for(auto& item:candidates(document,ignored,L"/w:document/w:body/w:p"))if(item.manualNumber){
        instantClearTail(item.paragraph.Get(),item.textStart+item.textLength);
        story.changed=true;++result.changed;
    }
    for(const auto& para:nodes(document,L"/w:document/w:body/w:p[w:r/w:object or w:fldSimple/w:r/w:object]")){
        InstantStory local;instantIndex(local,para.Get());
        const auto item=instantEquation(para.Get(),local);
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
// 在转换后的副本中定位成功项。未选择、失败或同文异源的公式不参与编号清理。
void restrictExportNumbers(std::vector<InstantStory>& stories,const ExportedFormulas& exported,InstantResult& result){
    auto& body=stories.front();UltraResult ignored;
    const auto items=candidates(body.document.Get(),ignored,L"/w:document/w:body/*",true);
    std::map<std::wstring,std::vector<const Candidate*>> found;
    for(const auto& item:items){
        std::wstring literal;
        for(const auto& slice:item.slices)literal+=nodeText(slice.text.Get()).substr(slice.offset,slice.length);
        if(exported.count(literal))found[literal].push_back(&item);
    }
    // 按段落的 COM 标识关联公式及其右侧编号，避免按文本猜测跨段位置。
    auto identity=[](IXMLDOMNode* node){ComPtr<IUnknown> id;check(node->QueryInterface(IID_PPV_ARGS(&id)),"Identify exported paragraph");return id.Get();};
    std::map<IUnknown*,const Candidate*> paragraphs;
    for(const auto& [literal,matches]:found){
        if(matches.size()!=exported.at(literal))continue;
        for(const auto* item:matches)if(item->standalone){
            if(item->manualNumber){
                instantClearTail(item->paragraph.Get(),item->textStart+item->textLength);
                body.changed=true;++result.changed;
            }else if(!select(item->paragraph.Get(),L".//w:object | .//w:drawing | .//m:oMath | .//w:sdt | .//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:br")){
                paragraphs.emplace(identity(item->paragraph.Get()),item);
            }
        }
    }
    std::set<size_t> allowed;
    bool preserved=std::any_of(stories.begin()+1,stories.end(),[](const InstantStory& other){
        return std::any_of(other.fields.begin(),other.fields.end(),instantNumber);
    });
    size_t lastRetained{};
    for(const auto& field:body.fields)if(instantNumber(field)){
        auto para=select(field.first.Get(),L"ancestor::w:p[1][parent::w:body]");
        const auto it=para?paragraphs.find(identity(para.Get())):paragraphs.end();
        bool right=false;
        if(it!=paragraphs.end()&&field.last){
            const auto boundary=field.simple?field.first:instantBoundary(field.first.Get());
            auto run=ultraParent(it->second->slices.back().text.Get());
            for(auto next=instantSibling(run.Get(),false);next;next=instantSibling(next.Get(),false)){
                if(ultraSame(next.Get(),boundary.Get())){right=true;break;}
            }
        }
        if(right)allowed.insert(field.begin);
        else{preserved=true;lastRetained=field.begin;}
    }
    // 前面的编号被移除时，后面保留的编号仍依赖它的隐藏计数。只接续实际存在的递增域。
    InstantField* outer{};
    for(auto& field:body.fields){
        if(field.begin>=lastRetained)break;
        if(allowed.count(field.begin))outer=&field;
        else if(outer&&field.end<outer->end&&field.last&&instantEquationStep(field))outer->preserveStep=true;
    }
    for(auto& story:stories){
        auto& fields=story.fields;
        fields.erase(std::remove_if(fields.begin(),fields.end(),[&](const InstantField& field){
            if(instantInstruction(field.code).first==L"REF")return false;
            if(&story!=&body||allowed.empty())return true;
            if(instantNumber(field))return !allowed.count(field.begin);
            // 部分导出时，保留仍可能被其余编号使用的章节和计数起点。
            return preserved||!instantNumberingField(field)||!select(field.first.Get(),L"ancestor::w:p[1][parent::w:body]");
        }),fields.end());
    }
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
                if(field.preserveStep){
                    auto step=importXml(story.document.Get(),L"<w:fldSimple w:instr=' SEQ MTEqn \\h '/>");
                    ultraAfter(instantBoundary(field.last.Get()).Get(),step.Get());
                }
                instantRemoveNumber(field,instantNumber(field),true);
                story.changed=true;if(instantNumber(field))++result.changed;removedThrough=field.end;
            }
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
unsigned instantChapterCounters(const InstantStory& story,const InstantField& outer,InstantCounters& counters,unsigned* resets=nullptr){
    unsigned seen{};
    for(const auto& child:story.fields){
        if(child.begin<=outer.begin||child.end>=outer.end)continue;
        const auto [cmd,name]=instantInstruction(child.code);
        if(cmd!=L"SEQ")continue;
        const unsigned bit=name==L"MTChap"?4:name==L"MTSec"?2:name==L"MTEqn"?1:0;
        if(!bit)continue;
        auto& value=bit==4?counters.chapter:bit==2?counters.section:counters.equation;
        const auto reset=child.code.find(L"\\r");
        if(reset!=std::wstring::npos){
            value=std::max(0L,wcstol(child.code.c_str()+reset+2,nullptr,10));
            if(resets)*resets|=bit;
        }
        else if(child.code.find(L"\\c")==std::wstring::npos)++value;
        else continue;
        seen|=bit;
    }
    return seen;
}
#include "heading_recognition.h"

void rebuildHeadingBreaks(IXMLDOMDocument2* document,IXMLDOMDocument2* styles,IXMLDOMDocument2* numbering,const EquationNumbering& settings,InstantResult& result){
    struct Heading {ComPtr<IXMLDOMNode> paragraph;InstantCounters before,expected;bool chapter{},forceReset{},matched{};};
    const auto format=numberParts(settings,1);
    auto rows=readHeadingParagraphs(document,styles,numbering);
    classifyHeadings(rows);
    std::vector<Heading> headings;
    std::vector<InstantField> obsolete;
    InstantCounters current;
    bool managed=false,atHeading=false,chapterSeed=false,sectionSeed=false;
    for(const auto& row:rows){
        taskPulse();require(!taskCancelled(),"TASK_CANCELLED");
        const auto& para=row.paragraph;
        const bool chapter=row.role==HeadingRole::Chapter;
        const bool section=row.role==HeadingRole::Section;
        const bool heading=chapter||(section&&(!format.hasChapter||current.chapter==row.chapter));
        if(heading){
            // 两级标题都参与定位。未选的层级只用来清理旧断点，不应重置式号。
            managed=true;
            // 章符本身已经进入第一节。不要在 1.1 标题再次插入清零式号的节符。
            atHeading=chapter?format.hasChapter:format.hasSection&&(!format.hasChapter||row.section!=current.section);
            if(atHeading){
                const InstantCounters expected{chapter?row.chapter:current.chapter,chapter?1:row.section,0};
                // 前言中旧公式的隐藏起点仍会被 Word 执行，首个标题要明确指定起始值。
                const bool forceReset=chapter?(current.chapter==0&&chapterSeed):(current.section==0&&sectionSeed);
                headings.push_back({para,current,expected,chapter,forceReset});
                current=expected;
            }
        }else if(row.role==HeadingRole::Uncertain||section){
            // 没有可靠上层章时，保留这一段范围内的手工断点和实际计数。
            managed=false;atHeading=false;
        }else if(row.role==HeadingRole::Lower)atHeading=false;

        if(row.fields){
            InstantStory local;instantIndex(local,para.Get());
            size_t outerEnd{};
            for(const auto& field:local.fields){
                if(field.begin<=outerEnd)continue;
                outerEnd=field.end;
                if(!instantChapterField(field)){
                    if(field.last&&instantReset(field)){
                        const auto name=instantInstruction(field.code).second;
                        chapterSeed|=name==L"MTChap";sectionSeed|=name==L"MTSec";
                    }
                    continue;
                }
                if(!managed||!row.body){instantChapterCounters(local,field,current);continue;}
                bool keep=false;
                if(atHeading&&!headings.back().matched&&field.last){
                    auto& target=headings.back();auto after=target.before;
                    unsigned resets{};
                    const auto bits=instantChapterCounters(local,field,after,&resets);
                    auto start=field.simple?field.first:ultraParent(field.first.Get());
                    const bool placed=heading||!select(start.Get(),L"preceding-sibling::*[.//w:t[normalize-space(.)!=''] or .//w:object or .//m:oMath]");
                    keep=placed&&(!target.forceReset||(resets&(target.chapter?4u:2u)))&&bits==(target.chapter?7u:3u)&&
                         after.chapter==target.expected.chapter&&after.section==target.expected.section&&after.equation==0;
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
        const bool next=!heading.forceReset&&(heading.chapter?heading.expected.chapter==heading.before.chapter+1:heading.expected.section==heading.before.section+1);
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

// 书签在原编号内部时，只迁移恰好包住一个可见 SEQ 子域的书签。
// 跨域、只覆盖部分文字或新格式没有对应分量时，整行保留，避免改变 REF 含义。
struct ComponentBookmark {
    ComPtr<IXMLDOMNode> start,end;
    size_t slot{};
};
bool mapComponentBookmarks(const InstantStory& local,const std::vector<ComPtr<IXMLDOMNode>>& removed,
                           const std::vector<std::pair<wchar_t,wchar_t>>& components,std::vector<ComponentBookmark>& mapped){
    size_t ends{};
    for(const auto& mark:removed){
        if(select(mark.Get(),L"self::w:bookmarkEnd"))++ends;
        if(!select(mark.Get(),L"self::w:bookmarkStart"))continue;
        const auto id=attribute(mark.Get(),L"w:id");
        const auto end=std::find_if(removed.begin(),removed.end(),[&](const auto& node){
            return select(node.Get(),L"self::w:bookmarkEnd")&&attribute(node.Get(),L"w:id")==id;
        });
        if(end==removed.end())return false;
        bool found{};
        for(const auto& field:local.fields){
            const auto [cmd,name]=instantInstruction(field.code);
            if(cmd!=L"SEQ"||!field.last||field.code.find(L"\\c")==std::wstring::npos)continue;
            const auto first=field.simple?field.first:ultraParent(field.first.Get());
            const auto last=field.simple?field.last:ultraParent(field.last.Get());
            if(!instantAdjacentMark(first.Get(),mark.Get(),true)||!instantAdjacentMark(last.Get(),end->Get(),false))continue;
            const auto key=name==L"MTEqn"?L'E':name==L"MTChap"?L'C':name==L"MTSec"?L'S':L'?';
            for(size_t i=0;i<components.size();++i)if(components[i].first==key){
                if(found)return false;
                mapped.push_back({mark,*end,i});found=true;
            }
        }
        if(!found)return false;
    }
    return mapped.size()==ends;
}

// 读取保留编号的完整显示值。缺失分量或未知域结构不能据此判断重号。
std::wstring retainedNumberText(const InstantStory& story,const InstantField& outer){
    if(outer.simple)return nodeText(outer.first.Get());
    std::wstring text;
    auto between=[&](IXMLDOMNode* start,IXMLDOMNode* end){
        if(ultraSame(start,end))return false;
        for(auto node=instantSibling(start);node;node=instantSibling(node.Get())){
            if(ultraSame(node.Get(),end))return true;
            if(instantMarker(node.Get()))continue;
            if(!select(node.Get(),L"self::w:r[not(*[not(self::w:rPr or self::w:t or self::w:instrText)])]"))return false;
            for(const auto& part:nodes(node.Get(),L"w:t | w:instrText"))text+=nodeText(part.Get());
        }
        return false;
    };
    auto end=ultraParent(outer.last.Get());
    if(outer.separator){
        auto separator=ultraParent(outer.separator.Get());
        if(!between(separator.Get(),end.Get()))return {};
        if(!text.empty())return text;
        end=separator;
    }
    // 原生 MTPlaceRef 通常没有外层结果。隐藏的递增域之后是字面量与可见 SEQ 缓存。
    ComPtr<IXMLDOMNode> previous;
    bool equation=false;
    for(const auto& child:story.fields){
        if(child.begin<=outer.begin||child.begin>=outer.end)continue;
        if(!child.last||child.end>=outer.end)return {};
        const auto last=child.simple?child.last:ultraParent(child.last.Get());
        if(!previous){
            if(!nativeIncrementCounter(child.code)||child.code.find(L"\\h")==std::wstring::npos)return {};
        }else{
            const auto [cmd,name]=instantInstruction(child.code);
            if(cmd!=L"SEQ"||(name!=L"MTChap"&&name!=L"MTSec"&&name!=L"MTEqn")||child.code.find(L"\\c")==std::wstring::npos)return {};
            auto first=child.simple?child.first:ultraParent(child.first.Get());
            if(!between(previous.Get(),first.Get()))return {};
            const auto size=text.size();
            if(child.simple)text+=nodeText(child.first.Get());
            else if(!child.separator||!between(ultraParent(child.separator.Get()).Get(),last.Get()))return {};
            if(text.size()==size)return {};
            equation|=name==L"MTEqn";
        }
        previous=last;
    }
    return equation&&between(previous.Get(),end.Get())?text:std::wstring();
}

bool rebuildRightNumbers(IXMLDOMDocument2* document,InstantResult& result,const EquationNumbering& settings={},
                         IXMLDOMDocument2* styles=nullptr){
    // 只索引含 OLE 或域的段落。Word 节宽由结尾的 sectPr 决定，公式章节符则在当前位置生效。
    const auto sections=nodes(document,L"/w:document/w:body/w:p/w:pPr/w:sectPr | /w:document/w:body/w:sectPr");
    std::vector<long> widths;
    for(const auto& section:sections)widths.push_back(instantSectionWidth(section.Get()));
    std::vector<std::pair<wchar_t,wchar_t>> components;
    auto numberTemplate=importXml(document,L"<root/>");number(document,numberTemplate.Get(),1,settings,&components);
    const auto tab=importXml(document,L"<w:r><w:tab/></w:r>");
    const ParagraphIndents indents(styles);
    size_t sectionIndex{};
    InstantCounters counters;
    bool hasBreaks=false;
    const auto format=numberParts(settings,1);
    // Word 会把一条指令拆到多个 run。预判前言与实际计数复用同一份合并后的域索引。
    const auto paragraphs=nodes(document,L"/w:document/w:body//w:p[not(ancestor::w:txbxContent) and (w:r/w:object or w:r/w:fldChar or w:fldSimple or w:pPr/w:sectPr)]");
    std::vector<InstantStory> indexed(paragraphs.size());
    bool hasMarkers=false;
    for(size_t i=0;i<paragraphs.size();++i){
        taskPulse();require(!taskCancelled(),"TASK_CANCELLED");
        instantIndex(indexed[i],paragraphs[i].Get());
        if(!hasMarkers&&std::any_of(indexed[i].fields.begin(),indexed[i].fields.end(),[](const auto& field){
            return field.last&&instantChapterField(field);
        })&&select(paragraphs[i].Get(),L"parent::w:body"))hasMarkers=true;
    }
    std::set<std::wstring> written;
    std::vector<std::pair<const InstantStory*,const InstantField*>> retained;
    NumberBookmarks bookmarks;
    std::vector<InstantField> references;
    auto& sequence=counters.equation;
    for(size_t paragraphIndex=0;paragraphIndex<paragraphs.size();++paragraphIndex){
        taskPulse();require(!taskCancelled(),"TASK_CANCELLED");
        const auto& para=paragraphs[paragraphIndex];
        const auto& local=indexed[paragraphIndex];
        const auto retainedBefore=retained.size();
        const auto width=sectionIndex<widths.size()?widths[sectionIndex]:0;
        const bool body=bool(select(para.Get(),L"parent::w:body"));
        if(body&&select(para.Get(),L"w:pPr/w:sectPr"))++sectionIndex;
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
                    if(select(first.Get(),L"preceding-sibling::w:r/w:object | preceding-sibling::w:fldSimple/w:r/w:object"))unsafe=true;
                    else{
                        auto children=instantFieldNodes(field);
                        chapterNodes.insert(chapterNodes.end(),children.begin(),children.end());
                        savedSequence=sequence;
                    }
                }
                continue;
            }
            if(instantEquationStep(field)){++sequence;continue;}
            const bool old=instantNumber(field);
            if(old){++sequence;++oldNumbers;retained.emplace_back(&local,&field);}
            if(!body||(!old&&!instantReset(field)))continue;
            if(!old&&oldNumbers){unsafe=true;continue;}
            const auto first=field.simple?field.first:ultraParent(field.first.Get());
            if(!select(first.Get(),L"preceding-sibling::w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4'] | preceding-sibling::w:fldSimple/w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4']")){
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
        std::vector<ComponentBookmark> mapped;
        if(!mapComponentBookmarks(local,excluded,components,mapped)){
            ++result.skipped;++result.unmappedBookmarks;continue;
        }
        const bool startChapter=format.hasChapter&&counters.chapter==0;
        const bool startSection=format.hasSection&&counters.section==0;
        if((startChapter||startSection)&&hasMarkers){
            // 已存在明确章节时，前置内容不能冒充第一章，也不能生成第零章。
            ++result.skipped;++result.unresolvedHeadings;continue;
        }
        const bool hasTabs=select(para.Get(),L"w:pPr/w:tabs/w:tab[@w:val='right']")&&
                           select(para.Get(),L"w:pPr/w:tabs/w:tab[@w:val='center']");
        const auto margins=indents.resolve(para.Get());
        if(margins.usable(width))layout(document,para.Get(),L"left",width,margins);
        else if(!hasTabs){++result.skipped;continue;}
        // 无章节信息的整篇文稿用隐藏序列初始化为 1，Word 更新域后仍从 1 开始。
        if(startChapter||startSection){
            auto seed=[&](const std::wstring& name){
                auto field=importXml(document,L"<w:fldSimple w:instr=' SEQ "+name+L" \\r 1 \\h '/>");
                ultraAfter(item.last.Get(),field.Get());
            };
            if(startChapter){seed(L"MTChap");counters.chapter=1;}
            if(startSection){seed(L"MTSec");counters.section=1;}
            ++result.defaultStarts;
        }
        // 在原编号处插入，保持外部书签范围。
        if(!anchor)for(const auto& node:item.suffix)
            if(select(node.Get(),L"self::w:t[normalize-space(.)!='']")){anchor=ultraParent(node.Get());break;}
        sequence=savedSequence+1;
        auto group=ultraClone(numberTemplate.Get());
        const auto slots=nodes(group.Get(),L"w:fldSimple");
        for(size_t i=0;i<slots.size();++i){
            const auto [component,style]=components.at(i);
            const long value=component==L'C'?counters.chapter:component==L'S'?counters.section:sequence;
            auto text=select(slots[i].Get(),L"w:r/w:instrText");
            check(text->put_text(Value(numberText(value,style).c_str()).v.bstrVal),"Set rebuilt number");
        }
        auto numberRuns=nodes(group.Get(),L"*");
        auto active=settings;active.chapter=counters.chapter;active.section=counters.section;
        const auto parts=numberParts(active,sequence);
        const auto displayed=parts.before+parts.digits+parts.after;
        require(written.insert(displayed).second,"DUPLICATE_EQUATION_NUMBER");
        const auto starts=nodes(para.Get(),L"w:bookmarkStart");
        for(const auto& node:numberRuns){
            if(anchor)check(para->insertBefore(node.Get(),Value(anchor.Get()).v,nullptr),"Replace right number");
            else append(para.Get(),node.Get());
        }
        for(const auto& mark:mapped){
            const auto& slot=slots[mark.slot];
            check(para->insertBefore(mark.start.Get(),Value(slot.Get()).v,nullptr),"Preserve component bookmark start");
            ultraAfter(slot.Get(),mark.end.Get());
            bookmarks[bookmarkKey(attribute(mark.start.Get(),L"w:name"))]=nodeText(slot.Get());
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
        retained.resize(retainedBefore);
        ++result.changed;
    }
    // 只核对本次实际写入的编号，独立存在的旧号之间不互相阻断。
    if(!written.empty())for(const auto& [story,field]:retained){
        const auto cached=retainedNumberText(*story,*field);
        require(cached.empty()||!written.count(cached),"DUPLICATE_EQUATION_NUMBER");
    }
    updateBodyNumberReferences(references,bookmarks,result);
    return hasBreaks;
}
