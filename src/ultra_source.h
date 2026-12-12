// 极速正文扫描与定点替换；依赖 ultra_conversion.cpp 中的 DOM 小工具。
#pragma once

struct UltraTextSlice {ComPtr<IXMLDOMNode> text;size_t offset{},length{};};
struct Candidate {
    ComPtr<IXMLDOMNode> paragraph,container,math;
    size_t bodyBlock{},textStart{},textLength{};
    std::wstring alignment{L"center"},source;
    bool display{},tex{},manualNumber{},standalone{};
    std::vector<UltraTextSlice> slices;
};
bool ultraBlank(const std::wstring& value){return std::all_of(value.begin(),value.end(),[](wchar_t c){return iswspace(c)||c==0xa0||c==0x3000;});}
ComPtr<IXMLDOMNode> ultraClone(IXMLDOMNode* node,bool deep=true){ComPtr<IXMLDOMNode> copy;check(node->cloneNode(deep?VARIANT_TRUE:VARIANT_FALSE,&copy),"Clone ultra source node");return copy;}
ComPtr<IXMLDOMNode> ultraParent(IXMLDOMNode* node){ComPtr<IXMLDOMNode> parent;check(node->get_parentNode(&parent),"Ultra source parent");return parent;}
bool ultraSame(IXMLDOMNode* left,IXMLDOMNode* right){ComPtr<IUnknown> a,b;check(left->QueryInterface(IID_PPV_ARGS(&a)),"Ultra node identity");check(right->QueryInterface(IID_PPV_ARGS(&b)),"Ultra node identity");return a.Get()==b.Get();}
void ultraAfter(IXMLDOMNode* previous,IXMLDOMNode* node){auto parent=ultraParent(previous);ComPtr<IXMLDOMNode> next;check(previous->get_nextSibling(&next),"Next ultra source node");if(next)check(parent->insertBefore(node,Value(next.Get()).v,nullptr),"Insert ultra source sibling");else append(parent.Get(),node);}
void ultraText(IXMLDOMNode* node,const std::wstring& value){
    check(node->put_text(Value(value.c_str()).v.bstrVal),"Replace ultra text fragment");ComPtr<IXMLDOMElement> element;check(node->QueryInterface(IID_PPV_ARGS(&element)),"Ultra text element");
    // 原来的段中空格在切开 run 后可能成为首尾空格，必须显式保留。
    check(element->setAttribute(Value(L"xml:space").v.bstrVal,Value(L"preserve").v),"Preserve surrounding spaces");
}

struct UltraTextPiece {ComPtr<IXMLDOMNode> node;size_t start{},length{};};
void ultraTexCandidates(IXMLDOMNode* paragraph,size_t block,const std::wstring& text,const std::vector<UltraTextPiece>& pieces,size_t paragraphOffset,std::vector<Candidate>& selected,UltraResult& result){
    struct Marker{size_t at{},length{};int kind{};};
    Marker opening;bool haveOpening{};size_t pieceIndex{};
    const auto reject=[&](size_t begin,size_t end,const std::wstring& reason){
        result.problems.push_back({block,text.substr(begin,end-begin),reason,true});
    };
    // 一次线性扫描识别定界符，转义符及混用的定界符均不跨过去拼接。
    for(size_t at=0;at<text.size();){
        Marker token{at,0,0};
        if(text[at]==L'\\'&&at+1<text.size()){
            const wchar_t next=text[at+1];token.length=2;
            if(next==L'[')token.kind=3;else if(next==L']')token.kind=-3;else if(next==L'(')token.kind=4;else if(next==L')')token.kind=-4;
            if(!token.kind){at+=2;continue;}
        }else if(text[at]==L'$'){
            size_t end=at+1;while(end<text.size()&&text[end]==L'$')++end;
            token.length=end-at;
            if(haveOpening&&(opening.kind==1||opening.kind==2)&&token.length>opening.length){
                size_t next=end;
                while(next<text.size()&&text[next]!=L'$'){
                    if(text[next]==L'\\'&&next+1<text.size()){
                        if(std::wstring_view(L"[]()").find(text[next+1])!=std::wstring_view::npos)break;
                        ++next;
                    }
                    ++next;
                }
                if(adjacentDollars(opening.length,token.length,next<text.size()&&text[next]==L'$'))token.length=opening.length;
            }
            token.kind=token.length==1?1:token.length==2?2:5;
        }else{++at;continue;}
        at+=token.length;
        if(token.kind==5){reject(haveOpening?opening.at:token.at,at,L"AMBIGUOUS_DOLLARS");haveOpening=false;continue;}
        if(!haveOpening){
            if(token.kind>0){opening=token;haveOpening=true;}
            else reject(token.at,at,L"UNMATCHED_CLOSE");
            continue;
        }
        const bool closes=token.kind==(opening.kind<=2?opening.kind:-opening.kind);
        if(closes){
            Candidate item;item.paragraph=paragraph;item.bodyBlock=block;item.tex=true;item.display=opening.kind==2||opening.kind==3;
            item.source=text.substr(opening.at+opening.length,token.at-opening.at-opening.length);
            const size_t end=token.at+token.length;
            auto reason=lexicalReason(item.source);
            if(opening.kind==1){
                const auto price=currencyMatch(item.source,std::wstring_view(text).substr(end));
                if(price==CurrencyMatch::BeforeFormula){reject(opening.at,token.at,L"AMBIGUOUS_CURRENCY");opening=token;continue;}
                if(price==CurrencyMatch::Pair)reason=L"AMBIGUOUS_CURRENCY";
            }
            if(!reason.empty()){reject(opening.at,end,reason);haveOpening=false;continue;}
            item.textStart=paragraphOffset+opening.at;item.textLength=end-opening.at;
            while(pieceIndex<pieces.size()&&pieces[pieceIndex].start+pieces[pieceIndex].length<=opening.at)++pieceIndex;
            for(size_t index=pieceIndex;index<pieces.size();++index){const auto& piece=pieces[index];
                if(piece.start>=end)break;
                const size_t begin=std::max(opening.at,piece.start),finish=std::min(end,piece.start+piece.length);
                if(begin<finish)item.slices.push_back({piece.node,begin-piece.start,finish-begin});
            }
            selected.push_back(std::move(item));
        }else if(opening.kind==1&&token.kind>=3&&
                 currencyMatch(std::wstring_view(text).substr(opening.at+1,token.at-opening.at-1),{},false)==CurrencyMatch::BeforeFormula){
            reject(opening.at,token.at,L"AMBIGUOUS_CURRENCY");opening=token;continue;
        }else reject(opening.at,at,L"MIXED_DELIMITERS");
        haveOpening=false;
    }
    if(haveOpening){
        const bool price=opening.kind==1&&currencyMatch(std::wstring_view(text).substr(opening.at+1),{},false)==CurrencyMatch::BeforeFormula;
        reject(opening.at,text.size(),price?L"AMBIGUOUS_CURRENCY":L"UNMATCHED_OPEN");
    }
}

std::vector<Candidate> candidates(IXMLDOMDocument2* document,UltraResult& result,const wchar_t* paragraphs=L"/w:document/w:body/*",bool reverse=false){
    std::vector<Candidate> selected;size_t block{};long fieldDepth{};
    for(auto& paragraph:nodes(document,paragraphs)){
        ++block;if(!select(paragraph.Get(),L"self::w:p"))continue;
        const auto first=selected.size();std::wstring text,paragraphText;std::vector<UltraTextPiece> pieces;bool ordinary=true,hasTabs=false;
        auto flush=[&](){
            ultraTexCandidates(paragraph.Get(),block,text,pieces,paragraphText.size()-text.size(),selected,result);
            text.clear();pieces.clear();
        };
        auto addMath=[&](IXMLDOMNode* math,IXMLDOMNode* container,bool display){
            Candidate item;item.paragraph=paragraph;item.math=math;item.container=container;item.bodyBlock=block;item.display=display;item.source=nodeText(math);item.textStart=paragraphText.size();
            auto alignment=select(container,L"m:oMathParaPr/m:jc/@m:val");if(alignment){auto value=nodeText(alignment.Get());if(value==L"left"||value==L"right")item.alignment=std::move(value);}
            selected.push_back(std::move(item));++result.remaining;
        };
        for(auto& child:nodes(paragraph.Get(),L"*")){
            if(select(child.Get(),L"self::w:pPr | self::w:bookmarkStart | self::w:bookmarkEnd | self::w:proofErr"))continue;
            if(select(child.Get(),L"self::w:r")){
                for(auto& entry:nodes(child.Get(),L"*")){
                    if(select(entry.Get(),L"self::w:rPr"))continue;
                    if(select(entry.Get(),L"self::w:t")&&fieldDepth==0){auto value=nodeText(entry.Get());pieces.push_back({entry,text.size(),value.size()});text+=value;paragraphText+=value;continue;}
                    // Tab 仍是 LaTeX 拼接边界，但独立公式外侧可作为编号分隔空白。
                    if(select(entry.Get(),L"self::w:tab")&&fieldDepth==0){flush();paragraphText+=L'\t';hasTabs=true;continue;}
                    flush();ordinary=false;
                    if(select(entry.Get(),L"self::w:fldChar")){const auto kind=attribute(entry.Get(),L"w:fldCharType");if(kind==L"begin")++fieldDepth;else if(kind==L"end"&&fieldDepth)--fieldDepth;}
                }
                continue;
            }
            flush();
            if(!reverse&&!fieldDepth&&select(child.Get(),L"self::m:oMath")){addMath(child.Get(),child.Get(),false);continue;}
            if(!reverse&&!fieldDepth&&select(child.Get(),L"self::m:oMathPara")){for(auto& math:nodes(child.Get(),L"m:oMath"))addMath(math.Get(),child.Get(),true);continue;}
            // 域、内容控件、修订和额外容器是扫描边界，不读取其内部文本。
            ordinary=false;
        }
        flush();
        if(selected.size()==first+1){auto& item=selected.back();
            const bool leadingOnly=ultraBlank(paragraphText.substr(0,item.textStart));
            const auto trailing=paragraphText.substr(item.textStart+item.textLength);
            item.manualNumber=ordinary&&leadingOnly&&manualEquationNumber(trailing);
            item.standalone=leadingOnly&&(item.manualNumber||ultraBlank(trailing));
            if(!reverse&&ordinary&&item.standalone&&(item.manualNumber||!hasTabs))item.display=true;
        }
    }
    return selected;
}

bool ultraVisible(IXMLDOMNode* node){
    if(select(node,L"self::w:pPr | self::w:bookmarkStart | self::w:bookmarkEnd | self::w:proofErr"))return false;
    if(select(node,L"self::w:r"))return !ultraBlank(nodeText(node))||select(node,L"*[not(self::w:rPr or self::w:t)]")!=nullptr;
    return true;
}
ComPtr<IXMLDOMNode> ultraNewParagraph(IXMLDOMNode* paragraph){
    auto copy=ultraClone(paragraph,false);ComPtr<IXMLDOMElement> element;check(copy.As(&element),"Split paragraph element");
    for(auto& id:nodes(copy.Get(),L"@*[local-name()='paraId' or local-name()='textId']")){Value name;name.v.vt=VT_BSTR;check(id->get_nodeName(&name.v.bstrVal),"Paragraph identity name");check(element->removeAttribute(name.v.bstrVal),"Do not clone unique paragraph identity");}
    auto props=select(paragraph,L"w:pPr");if(props){props=ultraClone(props.Get());
        for(auto& extra:nodes(props.Get(),L"w:sectPr | w:pageBreakBefore | w:numPr"))check(props->removeChild(extra.Get(),nullptr),"Keep section, page break and list number once");append(copy.Get(),props.Get());}
    return copy;
}
ComPtr<IXMLDOMNode> ultraDisplayParagraph(IXMLDOMNode* paragraph,IXMLDOMNode* run){
    auto children=nodes(paragraph,L"*");size_t at{};while(at<children.size()&&!ultraSame(children[at].Get(),run))++at;require(at<children.size(),"Ultra equation belongs to paragraph");
    bool prefix{},suffix{};for(size_t i=0;i<at;++i)prefix=prefix||ultraVisible(children[i].Get());for(size_t i=at+1;i<children.size();++i)suffix=suffix||ultraVisible(children[i].Get());
    ComPtr<IXMLDOMNode> formula=paragraph,tail;
    if(suffix){tail=ultraNewParagraph(paragraph);for(size_t i=at+1;i<children.size();++i)append(tail.Get(),children[i].Get());ultraAfter(paragraph,tail.Get());}
    if(prefix){formula=ultraNewParagraph(paragraph);append(formula.Get(),run);ultraAfter(paragraph,formula.Get());}
    // 分段只保留一个节属性，并放在最后一段，避免意外产生新节。
    auto last=tail?tail:formula;auto section=select(paragraph,L"w:pPr/w:sectPr");if(section&&!ultraSame(last.Get(),paragraph)){auto props=select(last.Get(),L"w:pPr");append(props.Get(),section.Get());}
    return formula;
}

// 必须按候选的逆序调用：先处理后面的文本，前面各片段的字符偏移才始终有效。
ComPtr<IXMLDOMNode> replaceCandidate(IXMLDOMDocument2*,const Candidate& item,IXMLDOMNode* objectRun){
    ComPtr<IXMLDOMNode> paragraph;
    if(item.tex){
        const auto& first=item.slices.front();auto run=ultraParent(first.text.Get());paragraph=ultraParent(run.Get());
        for(const auto& slice:item.slices){auto value=nodeText(slice.text.Get());value.erase(slice.offset,slice.length);ultraText(slice.text.Get(),value);}
        auto tail=ultraClone(run.Get(),false);auto props=select(run.Get(),L"w:rPr");if(props)append(tail.Get(),ultraClone(props.Get()).Get());
        auto value=nodeText(first.text.Get());auto remainder=ultraClone(first.text.Get());ultraText(remainder.Get(),value.substr(first.offset));
        ultraText(first.text.Get(),value.substr(0,first.offset));append(tail.Get(),remainder.Get());
        ComPtr<IXMLDOMNode> child;check(first.text->get_nextSibling(&child),"Following TeX run content");
        while(child){ComPtr<IXMLDOMNode> next;check(child->get_nextSibling(&next),"Next TeX run content");append(tail.Get(),child.Get());child=std::move(next);}
        ultraAfter(run.Get(),objectRun);ultraAfter(objectRun,tail.Get());
    }else{
        auto parent=ultraParent(item.math.Get());
        if(select(parent.Get(),L"self::m:oMathPara")){
            paragraph=ultraParent(parent.Get());auto tail=ultraClone(parent.Get(),false);auto props=select(parent.Get(),L"m:oMathParaPr");if(props)append(tail.Get(),ultraClone(props.Get()).Get());
            ComPtr<IXMLDOMNode> child;check(item.math->get_nextSibling(&child),"Following display OMML");
            while(child){ComPtr<IXMLDOMNode> next;check(child->get_nextSibling(&next),"Next display OMML");append(tail.Get(),child.Get());child=std::move(next);}
            check(parent->removeChild(item.math.Get(),nullptr),"Remove converted display OMML");ultraAfter(parent.Get(),objectRun);
            if(select(tail.Get(),L"m:oMath"))ultraAfter(objectRun,tail.Get());
            if(!select(parent.Get(),L"m:oMath"))check(paragraph->removeChild(parent.Get(),nullptr),"Remove empty display wrapper");
        }else{paragraph=parent;check(paragraph->replaceChild(objectRun,item.math.Get(),nullptr),"Replace inline OMML");}
    }
    // 仅成功替换、整段只有一式和手动尾号时清理；失败候选完全不改原节点。
    if(item.manualNumber)for(auto& node:nodes(paragraph.Get(),L"w:r/w:t | w:r/w:tab"))check(ultraParent(node.Get())->removeChild(node.Get(),nullptr),"Remove manual equation number and whitespace");
    return item.display?ultraDisplayParagraph(paragraph.Get(),objectRun):paragraph;
}
