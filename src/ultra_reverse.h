// 反向导出只替换正文中的公式位置，OLE 内容由 MathType 的原生翻译器读取。
#pragma once

struct ReverseObject {
    ComPtr<IXMLDOMNode> object,simple;
    std::vector<ComPtr<IXMLDOMNode>> fieldControls;
    std::wstring id;
    size_t block{};
    bool safe{},unresolvedField{};
};

std::vector<ReverseObject> reverseObjects(IXMLDOMDocument2* document){
    std::vector<ReverseObject> objects;
    std::vector<ComPtr<IXMLDOMNode>> controls;
    size_t block{},startBlock{},firstObject{},depth{};
    bool separate{},clean{};std::wstring code;
    auto add=[&](IXMLDOMNode* object,IXMLDOMNode* simple,bool safe){
        auto ole=select(object,L"o:OLEObject[@ProgID='Equation.DSMT4']");
        if(!ole)return;
        safe=safe&&attribute(ole.Get(),L"Type")==L"Embed"&&nodes(object,L"o:OLEObject").size()==1;
        objects.push_back({object,simple,{},attribute(ole.Get(),L"r:id"),block,safe,depth!=0});
    };
    for(const auto& paragraph:nodes(document,L"/w:document/w:body/*")){
        ++block;
        if(!select(paragraph.Get(),L"self::w:p[w:r/w:object or w:r/w:fldChar or w:fldSimple]"))continue;
        for(const auto& node:nodes(paragraph.Get(),L"w:r/*[not(self::w:rPr)] | *[not(self::w:r or self::w:pPr or self::w:bookmarkStart or self::w:bookmarkEnd or self::w:proofErr)]")){
            if(select(node.Get(),L"self::w:fldChar")){
                const auto kind=attribute(node.Get(),L"w:fldCharType");
                if(kind==L"begin"){
                    if(!depth){firstObject=objects.size();startBlock=block;controls.clear();code.clear();separate=false;clean=true;}
                    else clean=false;
                    ++depth;controls.push_back(node);
                }else if(depth){
                    controls.push_back(node);
                    if(kind==L"separate"){clean=clean&&!separate;separate=true;}
                    else if(kind==L"end"&&!--depth&&clean&&separate&&block==startBlock&&objects.size()==firstObject+1&&isMathEmbed(code)){
                        objects.back().unresolvedField=false;objects.back().fieldControls=controls;
                    }
                }
            }else if(select(node.Get(),L"self::w:object")){
                if(depth&&(!separate||!select(node.Get(),L"o:OLEObject[@ProgID='Equation.DSMT4']")))clean=false;
                add(node.Get(),nullptr,true);
            }else if(select(node.Get(),L"self::w:fldSimple")){
                if(depth)clean=false;
                const auto children=nodes(node.Get(),L"w:r/w:object");
                const bool valid=!depth&&!children.empty()&&singleSimpleEmbed(node.Get());
                for(const auto& child:children)add(child.Get(),node.Get(),valid);
            }else if(depth){
                if(!separate&&select(node.Get(),L"self::w:instrText")){code+=nodeText(node.Get());controls.push_back(node);}
                else clean=false;
            }
        }
    }
    return objects;
}

bool normalizeReverseDelimiters(const Candidate& item,bool dollar){
    const auto width=(item.textLength-item.source.size())/2;
    const std::wstring open=item.display?(dollar?L"$$":L"\\["):L"$";
    const auto& first=item.slices.front();
    if(open.size()==width&&nodeText(first.text.Get()).at(first.offset)==open.front())return false;
    // 从右往左只改两端，即使反斜线、括号和公式内容分属不同格式也能保留内部 run。
    auto replace=[&](size_t at,const std::wstring& delimiter){
        size_t offset{};
        for(const auto& slice:item.slices){
            const auto begin=std::max(offset,at),end=std::min(offset+slice.length,at+width);
            if(end>begin){
                auto value=nodeText(slice.text.Get());value.replace(slice.offset+begin-offset,end-begin,begin==at?delimiter:L"");
                ultraText(slice.text.Get(),value);
            }
            offset+=slice.length;
        }
    };
    replace(item.textLength-width,item.display&&!dollar?L"\\]":open);replace(0,open);return true;
}

void replaceReverseObject(IXMLDOMNode* textTemplate,const ReverseObject& item,const std::wstring& latex){
    auto run=ultraParent(item.object.Get());
    auto text=ultraClone(textTemplate,false);ultraText(text.Get(),latex);
    auto position=select(run.Get(),L"w:rPr/w:position");
    if(position&&nodes(run.Get(),L"*[not(self::w:rPr)]").size()>1){
        // MathType 对象的基线偏移不应作用于导出的文字，混合 run 中的原字符保留偏移。
        auto props=select(run.Get(),L"w:rPr"),tail=ultraClone(run.Get(),false),formula=ultraClone(run.Get(),false);
        append(tail.Get(),ultraClone(props.Get()).Get());append(formula.Get(),ultraClone(props.Get()).Get());
        for(const auto& sibling:nodes(item.object.Get(),L"following-sibling::*"))append(tail.Get(),sibling.Get());
        instantRemove(select(formula.Get(),L"w:rPr/w:position").Get());append(formula.Get(),text.Get());ultraAfter(run.Get(),formula.Get());
        if(select(tail.Get(),L"*[not(self::w:rPr)]"))ultraAfter(formula.Get(),tail.Get());
        instantRemove(item.object.Get());
    }else{
        if(position)instantRemove(position.Get());
        check(run->replaceChild(text.Get(),item.object.Get(),nullptr),"Replace exported equation text");
    }
    for(const auto& control:item.fieldControls){
        auto parent=ultraParent(control.Get());instantRemove(control.Get());
        if(!select(parent.Get(),L"*[not(self::w:rPr)]"))instantRemove(parent.Get());
    }
    if(item.simple){
        auto parent=ultraParent(item.simple.Get());
        for(const auto& child:nodes(item.simple.Get(),L"*"))
            check(parent->insertBefore(child.Get(),Value(item.simple.Get()).v,nullptr),"Unwrap exported EMBED field");
        instantRemove(item.simple.Get());
    }
}

ComPtr<IOpcPartUri> internalTarget(IOpcRelationship* relation){
    OPC_URI_TARGET_MODE mode{};check(relation->GetTargetMode(&mode),"Read relationship target mode");
    if(mode!=OPC_URI_TARGET_MODE_INTERNAL)return {};
    ComPtr<IOpcUri> source;ComPtr<IUri> target;ComPtr<IOpcPartUri> uri;
    check(relation->GetSourceUri(&source),"Read relationship source");check(relation->GetTargetUri(&target),"Read relationship target");
    check(source->CombinePartUri(target.Get(),&uri),"Resolve embedded part URI");return uri;
}
std::wstring relationType(IOpcRelationship* relation){
    LPWSTR raw{};check(relation->GetRelationshipType(&raw),"Read relationship type");std::wstring type(raw);CoTaskMemFree(raw);return type;
}
constexpr const wchar_t* oleRelation=L"http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject";
constexpr const wchar_t* imageRelation=L"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
std::wstring uriKey(IOpcPartUri* uri){
    Value name;name.v.vt=VT_BSTR;check(uri->GetAbsoluteUri(&name.v.bstrVal),"Read absolute part URI");return bookmarkKey(name.v.bstrVal);
}

void removeExportedAssets(IOpcPackage* package,IOpcPartSet* parts,IOpcRelationshipSet* relations,IXMLDOMDocument2* document,std::set<std::wstring>& ids){
    if(ids.empty())return;
    for(const auto& ref:nodes(document,L"//@r:* | //@o:relid"))ids.erase(nodeText(ref.Get()));
    std::map<std::wstring,ComPtr<IOpcPartUri>> candidates;
    for(const auto& id:ids){
        BOOL exists{};check(relations->RelationshipExists(id.c_str(),&exists),"Find removed preview relationship");if(!exists)continue;
        ComPtr<IOpcRelationship> rel;check(relations->GetRelationship(id.c_str(),&rel),"Open removed relationship");
        const auto type=relationType(rel.Get());if(type!=oleRelation&&type!=imageRelation)continue;
        auto uri=internalTarget(rel.Get());if(uri)candidates.emplace(uriKey(uri.Get()),uri);
        check(relations->DeleteRelationship(id.c_str()),"Delete unused body relationship");
    }
    // 同一资产可能由别的 rId、页眉或其他部件引用。只删除整包没有入边的候选。
    auto keepTargets=[&](IOpcRelationshipSet* set){
        ComPtr<IOpcRelationshipEnumerator> all;check(set->GetEnumerator(&all),"Enumerate surviving relationships");
        BOOL more{};while(!candidates.empty()){
            check(all->MoveNext(&more),"Next surviving relationship");if(!more)break;
            ComPtr<IOpcRelationship> rel;check(all->GetCurrent(&rel),"Read surviving relationship");
            auto uri=internalTarget(rel.Get());if(uri)candidates.erase(uriKey(uri.Get()));
        }
    };
    ComPtr<IOpcRelationshipSet> root;check(package->GetRelationshipSet(&root),"Open root relationships");keepTargets(root.Get());
    ComPtr<IOpcPartEnumerator> all;check(parts->GetEnumerator(&all),"Enumerate referencing parts");
    while(!candidates.empty()){
        BOOL more{};check(all->MoveNext(&more),"Next referencing part");if(!more)break;
        ComPtr<IOpcPart> part;ComPtr<IOpcRelationshipSet> set;check(all->GetCurrent(&part),"Read referencing part");
        check(part->GetRelationshipSet(&set),"Open part relationships");keepTargets(set.Get());
    }
    all.Reset();
    for(const auto& entry:candidates){
        BOOL exists{};check(parts->PartExists(entry.second.Get(),&exists),"Find unreferenced asset");
        if(exists)check(parts->DeletePart(entry.second.Get()),"Delete unreferenced equation asset");
    }
}

bool exportUltraBody(MathTypeApi& api,IOpcPackage* package,IOpcPartSet* parts,IOpcPart* main,IXMLDOMDocument2* document,const UltraOptions& options,UltraResult& result){
    bool changed{};
    ExportedFormulas exported;
    const auto objects=reverseObjects(document);
    const auto texts=candidates(document,result,L"/w:document/w:body/*",true);
    result.texTargets=texts.size();result.targets=objects.size()+texts.size();
    checkCancelled(options);
    if(!objects.empty()&&!api.initialized){
        std::puts("UI_PHASE CONNECTING_MATHTYPE");require(api.init(0,10)>0,"Initialize ultra MathType API");api.initialized=true;taskMathTypeConnected();
    }
    size_t inlines=static_cast<size_t>(std::count_if(texts.begin(),texts.end(),[](const Candidate& item){return !item.display;}));
    std::puts("UI_PHASE CONVERTING");StageProgress progress("PROCESS_FORMULAS",result.targets,options.progress);
    for(auto it=texts.rbegin();it!=texts.rend();++it){
        checkCancelled(options);if(normalizeReverseDelimiters(*it,options.dollar))changed=true;
        if(!options.keepRightNumbers)++exported[(it->display?(options.dollar?L"$$":L"\\["):L"$")+it->source+(it->display?(options.dollar?L"$$":L"\\]"):L"$")];
        ++result.normalized;++result.succeeded;progress.advance();
    }
    ComPtr<IOpcRelationshipSet> relations;check(main->GetRelationshipSet(&relations),"Open body equation relationships");
    std::set<std::wstring> ids;std::map<std::wstring,ComPtr<IXMLDOMNode>> shapeTypes;
    std::map<std::vector<unsigned char>,std::wstring> cache;
    const auto textTemplate=importXml(document,L"<w:t/>");
    for(const auto& item:objects){
        checkCancelled(options);std::wstring latex;
        try{
            require(item.safe&&!item.unresolvedField,"Unsupported MathType object or enclosing field");
            ComPtr<IOpcRelationship> rel;check(relations->GetRelationship(item.id.c_str(),&rel),"Find embedded equation relationship");
            require(relationType(rel.Get())==oleRelation,"Expected embedded OLE relationship");
            auto uri=internalTarget(rel.Get());require(uri!=nullptr,"Expected internal equation part");
            ComPtr<IOpcPart> part;check(parts->GetPart(uri.Get(),&part),"Open embedded equation part");
            ComPtr<IStream> stream;check(part->GetContentStream(&stream),"Read embedded equation bytes");
            auto native=nativePayload(nativeFromOle(streamBytes(stream.Get())));
            size_t header{};const bool display=!nativeInlineEquation(native,header);if(!display)++inlines;
            auto found=cache.find(native);
            if(found!=cache.end()){latex=found->second;++result.cacheHits;}
            else{
                auto inner=exportedInner(exportNativeTex(api,native),display);
                latex=(display?(options.dollar?L"$$":L"\\["):L"$")+inner+(display?(options.dollar?L"$$":L"\\]"):L"$");
                cache.emplace(std::move(native),latex);
            }
        }catch(const std::exception& error){
            checkCancelled(options);const std::string why=error.what();const auto source=L"Equation.DSMT4 "+item.id;
            result.problems.push_back({item.block,source,std::wstring(why.begin(),why.end())});++result.failed;
            std::printf("UI_PROCESSING_ISSUE %s %s %s %s %s\n",wireHex(utf8(L"正文")).c_str(),wireHex("FORMULA_EXPORTING").c_str(),wireHex(why).c_str(),wireHex(utf8(L"正文块 "+std::to_wstring(item.block))).c_str(),wireHex(utf8(source)).c_str());
            progress.advance();continue;
        }
        for(const auto& ref:nodes(item.object.Get(),L".//@r:* | .//@o:relid"))ids.insert(nodeText(ref.Get()));
        for(const auto& type:nodes(item.object.Get(),L".//v:shapetype[@id]"))shapeTypes.emplace(attribute(type.Get(),L"id"),type);
        replaceReverseObject(textTemplate.Get(),item,latex);changed=true;++result.succeeded;++result.exported;progress.advance();
        if(!options.keepRightNumbers)++exported[latex];
    }
    if(!exported.empty()){
        std::vector<InstantStory> stories{{main,document}};InstantResult removed;
        erasePackageNumbers(parts,stories,removed,&exported);
        for(size_t i=1;i<stories.size();++i)if(stories[i].changed)writeXml(stories[i].part.Get(),stories[i].document.Get());
        result.numbersRemoved=removed.changed;result.referencesFrozen=removed.references;
        changed=changed||stories.front().changed;
    }
    if(options.progress)std::printf("UI_SCAN_COUNTS %zu %zu %zu 0\n",objects.size(),result.targets,inlines);
    // Word 常将多个预览共用的 VML 形状定义仅写在第一式中。
    if(!shapeTypes.empty()){
        for(const auto& type:nodes(document,L"//v:shapetype[@id]"))shapeTypes.erase(attribute(type.Get(),L"id"));
        for(const auto& shape:nodes(document,L"//v:shape[starts-with(@type,'#')]")){
            auto found=shapeTypes.find(attribute(shape.Get(),L"type").substr(1));if(found==shapeTypes.end())continue;
            check(ultraParent(shape.Get())->insertBefore(found->second.Get(),Value(shape.Get()).v,nullptr),"Keep shared VML shape definition");shapeTypes.erase(found);
        }
    }
    removeExportedAssets(package,parts,relations.Get(),document,ids);
    if(api.initialized){
        if(taskShared)InterlockedExchange(&taskShared->mathReady,0);std::puts("UI_PHASE TERMINATING_MATHTYPE");
        require(api.term()==0,"Terminate ultra MathType API");api.initialized=false;
    }
    return changed;
}
