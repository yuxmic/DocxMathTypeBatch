// 只在开发探针中编译。直接核对文档 XML 的识别、排版、编号和引用，不启动 Word 或 MathType。
#pragma once

void ultraSourceSelfTest(){
    const std::wstring math=L"<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
    auto doc=xmlDocument(L"<w:document "+std::wstring(namespaces)+L"><w:body>"
        L"<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t xml:space='preserve'>A $x</w:t><w:t>+1$ B \\(y</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space='preserve'>\\) C $$z$$ D</w:t></w:r></w:p>"
        L"<w:p><w:r><w:t>mixed </w:t></w:r>"+math+L"<w:r><w:t> and $q$ end</w:t></w:r></w:p>"
        L"<w:p><m:oMathPara>"+math+math+L"</m:oMathPara></w:p><w:p>"+math+L"</w:p>"
        L"<w:tbl><w:tr><w:tc><w:p>"+math+L"<w:r><w:t>$ignored$</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        L"<w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:t>$field$</w:t></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r><w:r><w:t>$a$</w:t><w:tab/><w:t>$b$</w:t></w:r></w:p>"
        L"</w:body></w:document>");
    check(doc->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Ultra source test namespaces");UltraResult result;auto list=candidates(doc.Get(),result);
    require(list.size()==10&&result.remaining==4&&list[0].source==L"x+1"&&list[1].source==L"y"&&!list[0].display&&!list[2].display,"Scan split runs, mixed formulas and excluded regions");
    require(!list[3].display&&list[5].display&&list[6].display&&list[7].display,"Classify inline and display OMML");
    for(size_t i=list.size();i-->0;){auto run=importXml(doc.Get(),L"<w:r><w:object marker='"+std::to_wstring(i)+L"'/></w:r>");replaceCandidate(doc.Get(),list[i],run.Get());}
    require(nodes(doc.Get(),L"/w:document/w:body/w:p/w:r/w:object").size()==10&&nodes(doc.Get(),L"/w:document/w:body/w:p//m:oMath").empty(),"Replace every body formula independently");
    auto texts=nodes(doc.Get(),L"/w:document/w:body/w:p/w:r/w:t");std::wstring remaining;for(auto& text:texts)remaining+=nodeText(text.Get());
    require(remaining==L"A  B  C  Dmixed  and  end$field$","Preserve surrounding and field text");
    require(nodes(doc.Get(),L"//w:sectPr").size()==1&&select(doc.Get(),L"/w:document/w:body/w:p[1]/w:pPr/w:sectPr")!=nullptr,"Keep the section with the original mixed paragraph");
    require(select(doc.Get(),L"/w:document/w:body/w:p[1]/w:r[w:t='A ']/w:rPr/w:b")&&select(doc.Get(),L"/w:document/w:body/w:p[1]/w:r[w:t=' D']/w:rPr/w:i"),"Preserve split run formats");
    require(nodes(doc.Get(),L"//w:tbl//m:oMath").size()==1&&nodeText(select(doc.Get(),L"//w:tbl//w:t").Get())==L"$ignored$","Leave excluded tables intact");
    // 相邻定界符、金额和残缺的标记必须在同一轮扫描中分别计数。
    auto mixed=xmlDocument(L"<w:document "+std::wstring(namespaces)+LR"(><w:body>
        <w:p><w:r><w:t>$x$$y$</w:t></w:r></w:p><w:p><w:r><w:t>$$a$$$$b$$</w:t></w:r></w:p>
        <w:p><w:r><w:t>Budget $ 10 - $ 20</w:t></w:r></w:p>
        <w:p><w:r><w:t>Cost $10, then $x$ and $10+x$</w:t></w:r></w:p>
        <w:p><w:r><w:t>$u%ignored$</w:t></w:r></w:p><w:p><w:r><w:t>\[bad</w:t></w:r></w:p>
        </w:body></w:document>)");
    check(mixed->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Mixed delimiter namespaces");
    UltraResult issues;const auto valid=candidates(mixed.Get(),issues);
    require(valid.size()==6&&valid[0].source==L"x"&&valid[1].source==L"y"&&!valid[2].display&&!valid[3].display&&
            valid[4].source==L"x"&&valid[5].source==L"10+x"&&issues.partial()&&issues.problems.size()==4&&
            issues.problems[0].reason==L"AMBIGUOUS_CURRENCY"&&issues.problems[1].reason==L"AMBIGUOUS_CURRENCY"&&
            issues.problems[2].reason==L"UNSUPPORTED_TEX_COMMENT"&&issues.problems[3].reason==L"UNMATCHED_OPEN",
            "Adjacent formulas remain distinct and rejected expressions have a reason");
    // 与 Word 扫描使用相同的拒绝原因，金额后的反斜杠定界符仍可开启新公式。
    auto boundaries=xmlDocument(L"<w:document "+std::wstring(namespaces)+LR"(><w:body>
        <w:p><w:r><w:t>$$$$</w:t></w:r></w:p><w:p><w:r><w:t>价格 $10， \(x\)</w:t></w:r></w:p>
        <w:p><w:r><w:t>[z\]</w:t></w:r></w:p><w:p><w:r><w:t>export PATH=$JAVA_HOME/bin:$PATH</w:t></w:r></w:p>
        </w:body></w:document>)");
    check(boundaries->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Boundary namespaces");
    UltraResult boundaryIssues;
    const auto formulas=candidates(boundaries.Get(),boundaryIssues);
    require(formulas.size()==2&&formulas[0].source==L"x"&&!formulas[0].display&&
            formulas[1].source==L"z"&&formulas[1].display&&boundaryIssues.problems.size()==2&&
            boundaryIssues.problems[0].reason==L"EMPTY"&&boundaryIssues.problems[1].reason==L"AMBIGUOUS_CURRENCY",
            "Share empty delimiter, currency, shell assignment and repaired bracket rules");
    // 同段只有一式才清理；扫描不写 DOM，未执行成功替换的候选保留旧编号。
    const std::vector<std::wstring> numbered={
        L"<w:r><w:t>  $x+1$     (27)  </w:t></w:r>",
        L"<w:r><w:tab/><w:t>\\(x+1\\)</w:t><w:tab/><w:t>（3</w:t></w:r><w:r><w:t>－2）　</w:t></w:r>",
        L"<w:r><w:t> $$x+1$$  (3.2) </w:t></w:r>",
        L"<w:r><w:t> \\[x+1\\]  (3-2) </w:t></w:r>",
        L"<w:r><w:tab/><w:t> </w:t></w:r>"+math+L"<w:r><w:t>  (7) </w:t><w:tab/></w:r>",
        L"<m:oMathPara>"+math+L"</m:oMathPara><w:r><w:tab/><w:t> （8） </w:t></w:r>"
    };
    for(const auto& content:numbered){
        auto sample=xmlDocument(L"<w:document "+std::wstring(namespaces)+L"><w:body><w:p><w:pPr><w:spacing w:after='120'/></w:pPr><w:bookmarkStart w:id='0' w:name='formula'/>"+content+L"<w:bookmarkEnd w:id='0'/></w:p></w:body></w:document>");
        check(sample->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Manual number test namespaces");
        const auto before=nodeXml(sample.Get());UltraResult scanned;auto found=candidates(sample.Get(),scanned);
        require(found.size()==1&&found[0].display&&found[0].manualNumber&&nodeXml(sample.Get())==before,"Recognize manual number without mutating an unconverted formula");
        replaceCandidate(sample.Get(),found[0],importXml(sample.Get(),L"<w:r><w:object/></w:r>").Get());
        require(nodes(sample.Get(),L"//w:p").size()==1&&nodes(sample.Get(),L"//w:object").size()==1&&nodes(sample.Get(),L"//w:t | //w:tab | //m:oMath").empty(),"Clear manual number and spaces without creating blank paragraphs");
        require(nodes(sample.Get(),L"//w:bookmarkStart | //w:bookmarkEnd").size()==2&&select(sample.Get(),L"//w:spacing[@w:after='120']"),"Keep bookmarks and paragraph properties while clearing a number");
    }
    const std::vector<std::wstring> preserved={
        L"<w:r><w:t>正文 $x$ (27)</w:t></w:r>",
        L"<w:r><w:t>$f$(2)</w:t></w:r>",
        math+L"<w:r><w:t>（2）</w:t></w:r>",
        L"<w:r><w:t>$x$ (m/s)</w:t></w:r>",
        L"<w:r><w:t>$x$ $y$ (27)</w:t></w:r>",
        L"<w:r><w:t>$x$</w:t><w:fldChar w:fldCharType='begin'/><w:fldChar w:fldCharType='end'/><w:t> (27)</w:t></w:r>",
        L"<w:r><w:t>$x$</w:t></w:r><w:sdt><w:sdtContent><w:r><w:t> (27)</w:t></w:r></w:sdtContent></w:sdt>",
        L"<w:r><w:t>$x$</w:t><w:br/><w:t> (27)</w:t></w:r>"
    };
    for(const auto& content:preserved){
        auto sample=xmlDocument(L"<w:document "+std::wstring(namespaces)+L"><w:body><w:p>"+content+L"</w:p></w:body></w:document>");
        check(sample->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Preserved number test namespaces");UltraResult scanned;auto found=candidates(sample.Get(),scanned);
        require(!found.empty()&&std::none_of(found.begin(),found.end(),[](const Candidate& item){return item.manualNumber;}),"Keep prose, units, multiple formulas and protected boundaries out of cleanup");
    }
    // 没有旧号时保留原先的 Tab 边界，避免升级行外后把 Tab 拆成空段落。
    for(const auto& content:std::vector<std::wstring>{L"<w:r><w:tab/><w:t>$x$</w:t><w:tab/></w:r>",L"<w:r><w:tab/></w:r>"+math+L"<w:r><w:tab/></w:r>"}){
        auto sample=xmlDocument(L"<w:document "+std::wstring(namespaces)+L"><w:body><w:p>"+content+L"</w:p></w:body></w:document>");
        check(sample->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Unnumbered Tab test namespaces");UltraResult scanned;auto found=candidates(sample.Get(),scanned);
        require(found.size()==1&&!found[0].display&&!found[0].manualNumber,"Unnumbered Tabs retain the original inline classification");
        replaceCandidate(sample.Get(),found[0],importXml(sample.Get(),L"<w:r><w:object/></w:r>").Get());
        require(nodes(sample.Get(),L"//w:p").size()==1&&nodes(sample.Get(),L"//w:tab").size()==2,"Do not split unnumbered Tabs into empty paragraphs");
    }
}

void instantXmlSelfTest(){
    auto document=xmlDocument(L"<w:document "+std::wstring(namespaces)+LR"(><w:body>
        <w:p><w:pPr><w:pStyle w:val="MTDisplayEquation"/></w:pPr><w:r><w:object><o:OLEObject ProgID="Equation.DSMT4" Type="Embed"/></w:object></w:r></w:p>
        <w:p><w:r><w:t>\[x\] （3-5）</w:t></w:r></w:p>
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
    // 章与首节之间已有公式，首节不能把它的式号重新分配给下一式。
    const std::wstring object=L"<w:r><w:object><o:OLEObject ProgID='Equation.DSMT4' Type='Embed'/></w:object></w:r>";
    const std::wstring page=L"<w:sectPr><w:pgSz w:w='10000'/><w:pgMar w:left='1000' w:right='1000'/></w:sectPr>";
    auto numberedSample=[&](const std::wstring& rows){
        auto doc=xmlDocument(L"<w:document "+std::wstring(namespaces)+L"><w:body>"+rows+page+L"</w:body></w:document>");
        check(doc->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Number boundaries namespaces");return doc;
    };
    const std::wstring simpleObject=L"<w:p><w:fldSimple w:instr='EMBED Equation.DSMT4'>"+object+L"</w:fldSimple></w:p>";
    const std::wstring firstChapter=L"<w:p><w:pPr><w:outlineLvl w:val='0'/></w:pPr><w:r><w:t>第一章 模型</w:t></w:r></w:p>";
    auto sectionDoc=numberedSample(simpleObject+firstChapter+
        L"<w:p><w:pPr><w:pStyle w:val='MTDisplayEquation'/><w:tabs><w:tab w:val='clear' w:pos='3200'/></w:tabs>"
        L"<w:ind w:left='720' w:right='360'/></w:pPr>"+object+L"</w:p>"
        L"<w:p><w:pPr><w:outlineLvl w:val='1'/></w:pPr><w:r><w:t>1.1 参数</w:t></w:r></w:p><w:p>"+object+
        LR"(<w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText> MACROBUTTON MTPlaceRef </w:instrText></w:r>
        <w:bookmarkStart w:id='2' w:name='digit'/><w:fldSimple w:instr='SEQ MTEqn \c'><w:r><w:instrText>4</w:instrText></w:r></w:fldSimple>
        <w:bookmarkEnd w:id='2'/><w:r><w:fldChar w:fldCharType='end'/></w:r></w:p>
        <w:p><w:fldSimple w:instr='REF digit'><w:r><w:t>4</w:t></w:r></w:fldSimple></w:p>)"+simpleObject);
    const EquationNumbering compound{L"(#C1.#S1-#E1)"};
    InstantResult rebuiltSections;
    rebuildHeadingBreaks(sectionDoc.Get(),nullptr,nullptr,compound,rebuiltSections);
    auto splitCode=select(sectionDoc.Get(),L"//w:p[2]/w:r/w:instrText[contains(.,'MTEditEquationSection')]");
    require(splitCode!=nullptr,"Find chapter marker before splitting the instruction");
    ultraText(splitCode.Get(),L" MACROBUTTON MTEdit");
    ultraAfter(ultraParent(splitCode.Get()).Get(),importXml(sectionDoc.Get(),L"<w:r><w:instrText xml:space='preserve'>EquationSection2 </w:instrText></w:r>").Get());
    rebuildRightNumbers(sectionDoc.Get(),rebuiltSections,compound,styles.Get());
    require(rebuiltSections.changed==3&&rebuiltSections.unresolvedHeadings==1&&!rebuiltSections.defaultStarts&&rebuiltSections.references==1&&
        select(sectionDoc.Get(),L"//w:p[3]/w:pPr[w:ind/@w:left='720' and w:ind/@w:right='360']/w:tabs"
            L"[w:tab[@w:val='clear' and @w:pos='3200'] and w:tab[@w:val='clear' and @w:pos='4000'] and w:tab[@w:val='clear' and @w:pos='8000']"
            L" and w:tab[@w:val='center' and @w:pos='4180'] and w:tab[@w:val='right' and @w:pos='7640']]")&&
        select(sectionDoc.Get(),L"//w:bookmarkStart[@w:name='digit']/following-sibling::*[1][self::w:fldSimple and .='2']/following-sibling::*[1][self::w:bookmarkEnd]")&&
        select(sectionDoc.Get(),L"//w:fldSimple[@w:instr='REF digit' and .='2']"),"Keep indentation, component bookmarks, and section sequence");
    auto flat=numberedSample(simpleObject);
    InstantResult defaults;rebuildRightNumbers(flat.Get(),defaults,compound);
    require(defaults.changed==1&&defaults.defaultStarts==1&&nodes(flat.Get(),L"//w:fldSimple/w:r/w:instrText[.='1']").size()==3&&
        nodes(flat.Get(),L"//w:fldSimple[contains(@w:instr,'\\r 1')]").size()==2,"Initialize missing chapter and section fields without zero numbers");
    // 无标题时已写入的前言旧号要保留。后加第一章不能再次生成相同的 (1.1-1)。
    auto conflict=numberedSample(nodeXml(select(flat.Get(),L"//w:p[1]").Get())+firstChapter+simpleObject);
    InstantResult conflictResult;
    rebuildHeadingBreaks(conflict.Get(),nullptr,nullptr,compound,conflictResult);
    bool duplicate=false;
    try{rebuildRightNumbers(conflict.Get(),conflictResult,compound);}
    catch(const std::runtime_error& error){duplicate=std::string_view(error.what())=="DUPLICATE_EQUATION_NUMBER";}
    require(duplicate&&conflictResult.unresolvedHeadings==1&&
        select(conflict.Get(),L"//w:p[2]/w:r/w:instrText[contains(.,'SEQ MTChap \\r 1 ')]"),"Reject a rebuilt number that duplicates a retained preface number");
    const std::wstring standalone=L"<w:p><w:fldSimple w:instr='MACROBUTTON MTPlaceRef'><w:r><w:t>(A)</w:t></w:r></w:fldSimple></w:p>";
    auto independent=numberedSample(simpleObject+standalone+standalone);
    InstantResult independentResult;rebuildRightNumbers(independent.Get(),independentResult);
    require(independentResult.changed==1&&nodes(independent.Get(),L"//w:fldSimple[.='(A)']").size()==2,"Preserve unrelated standalone numbers");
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
        require(result.chapterBreaks==(pass?0u:6u)&&!result.removedBreaks&&select(ambiguous.Get(),L"w:fldSimple"),"Keep the manual break in an ambiguous section across repeated processing");
        InstantCounters count;const auto paragraphs=nodes(testBody.Get(),L"w:p");
        for(size_t i=0;i<paragraphs.size();++i){
            InstantStory story;instantIndex(story,paragraphs[i].Get());
            unsigned counters=0;
            for(const auto& field:story.fields)if(instantChapterField(field))counters|=instantChapterCounters(story,field,count);
            const auto [chapter,section]=expected[i];
            require(chapter?(count.chapter==chapter&&count.section==section):!counters,"Write chapter and section numbers at their semantic body headings only");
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
    auto formula=select(exportDoc.Get(),L"//w:p[1]/w:r/w:object");
    check(ultraParent(formula.Get())->replaceChild(importXml(exportDoc.Get(),L"<w:t>\\[y\\]</w:t>").Get(),formula.Get(),nullptr),"Simulate successful export");
    InstantResult cleared;restrictExportNumbers(exported,{{L"\\[y\\]",1}},cleared);instantEraseNumbers(exported,cleared,true);
    require(select(exportDoc.Get(),L"//w:p[2]/w:r/w:t[contains(.,'3-5')]"),"Keep unselected manual numbers when exporting a different equation");
    require(cleared.references==1&&!select(exportDoc.Get(),L"//w:instrText[contains(.,'MTPlaceRef')] | //w:fldSimple[contains(@w:instr,'MTEditEquationSection') or contains(@w:instr,'MTEqn') or @w:instr='REF eq1']")&&
            select(exportDoc.Get(),L"//w:p[3]/w:r/w:t[.='(1)']")&&select(exportDoc.Get(),L"//w:fldSimple[@w:instr='REF whole']"),"Reverse export clears equation fields and keeps reference text");
    auto scoped=numberedSample(L"<w:p><w:r><w:t>$x$ (21)</w:t></w:r></w:p><w:p><w:r><w:t>$f$(2)</w:t></w:r></w:p>"
        L"<w:p>"+object+L"<w:r><w:t> (22)</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>$x$ (27)</w:t></w:r></w:p></w:tc></w:tr></w:tbl>");
    std::vector<InstantStory> selected{{{},scoped}};instantIndex(selected.front());
    InstantResult scopedResult;restrictExportNumbers(selected,{{L"$x$",1},{L"$f$",1}},scopedResult);instantEraseNumbers(selected,scopedResult,true);
    require(scopedResult.changed==1&&select(scoped.Get(),L"//w:p[1]/w:r/w:t[.='$x$']")&&select(scoped.Get(),L"//w:t[.='$f$(2)']")&&
            select(scoped.Get(),L"//w:t[contains(.,'(22)')]")&&select(scoped.Get(),L"//w:tbl//w:t[contains(.,'(27)')]"),
            "Limit export cleanup to the successfully converted body paragraph");
    // 只转换第一式后，第二式在 Word 刷新域时仍应排在第二位。
    auto mixedExport=numberedSample(L"<w:p><w:r><w:t>$a$</w:t></w:r></w:p><w:p>"+object+L"</w:p>");
    number(mixedExport.Get(),select(mixedExport.Get(),L"//w:p[1]").Get(),1);
    number(mixedExport.Get(),select(mixedExport.Get(),L"//w:p[2]").Get(),2);
    std::vector<InstantStory> mixedStories{{{},mixedExport}};instantIndex(mixedStories.front());
    InstantResult mixedResult;restrictExportNumbers(mixedStories,{{L"$a$",1}},mixedResult);instantEraseNumbers(mixedStories,mixedResult,true);
    require(mixedResult.changed==1&&select(mixedExport.Get(),L"//w:p[1]/w:fldSimple[@w:instr=' SEQ MTEqn \\h ']")&&
            !select(mixedExport.Get(),L"//w:p[1]//w:instrText")&&select(mixedExport.Get(),L"//w:p[2]//w:instrText[contains(.,'MTPlaceRef')]"),
            "Keep the sequence step for a later retained equation");
    InstantResult removed;instantEraseNumbers(stories,removed);
    require(removed.changed==2&&removed.references==1&&nodes(document.Get(),L"//o:OLEObject | //w:bookmarkStart | //w:bookmarkEnd").size()==8&&
            nodeText(select(document.Get(),L"/w:document/w:body/w:p[2]/w:r/w:t").Get())==L"\\[x\\]"&&
            !select(paragraph.Get(),L".//w:fldChar | .//w:fldSimple | w:r/w:tab[preceding::w:object]")&&
            select(second.Get(),L"w:r/w:t[.='(1)']")&&select(second.Get(),L"w:fldSimple[@w:instr='REF whole']")&&
            select(second.Get(),L"w:fldSimple[contains(@w:instr,'MTEditEquationSection')]"),
            "Remove numbers while preserving equations, unrelated text, chapter breaks and reference text");
}

void ultraXmlSelfTest(){
    // 同一条公式同时含分式、根式与双脚本。普通文本的下划线不参与计数。
    const auto expected=texStructure(L"\\frac{x_1^2}{\\sqrt{y}}+\\text{bus_id}");
    require(expected.fractions==1&&expected.roots==1&&expected.subscripts==1&&expected.superscripts==1&&
        mathmlStructure(L"<math><mfrac><msubsup/><msqrt/></mfrac></math>").contains(expected)&&
        !mathmlStructure(L"<math><msubsup/><msqrt/></math>").contains(expected),"Detect lost imported structures");
    bool residual{};
    try{mathmlStructure(L"<math><mtext>&#x005C;Unknown</mtext></math>",L"\\Unknown{x}");}
    catch(const std::runtime_error& error){residual=std::string_view(error.what())=="UNPARSED_TEX_COMMAND";}
    require(residual,"Reject commands preserved as literal text by the native importer");
    auto document=xmlDocument(L"<w:document "+std::wstring(namespaces)+L"><w:body><w:p><w:pPr><w:jc w:val='left'/></w:pPr><m:oMathPara><m:oMathParaPr><m:jc m:val='center'/></m:oMathParaPr><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara></w:p><w:sectPr><w:pgSz w:w='10000'/><w:pgMar w:left='1000' w:right='1000'/></w:sectPr></w:body></w:document>");
    check(document->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Test ultra namespaces");UltraResult scan;auto chosen=candidates(document.Get(),scan);
    require(chosen.size()==1&&chosen[0].alignment==L"center"&&scan.remaining==1,"Capture original OMML alignment and count");
    layout(document.Get(),chosen[0].paragraph.Get(),chosen[0].alignment,0);require(nodeText(select(chosen[0].paragraph.Get(),L"w:pPr/w:jc/@w:val").Get())==L"center","Unnumbered equation retains center alignment");
    require(numberWidth(document.Get())==8000,"Number width prepared before generating assets");appendXml(document.Get(),select(document.Get(),L"/w:document/w:body").Get(),L"<w:sectPr/>");bool rejected{};try{numberWidth(document.Get());}catch(const std::exception&){rejected=true;}require(rejected,"Reject multi-section numbering before conversion");
    // 编号合并导入后仍产生原来的九个相邻节点，计数与位置直接复用候选扫描。
    const auto before=nodes(chosen[0].paragraph.Get(),L"*").size();number(document.Get(),chosen[0].paragraph.Get(),7);
    require(nodes(chosen[0].paragraph.Get(),L"*").size()==before+9&&nodeText(select(chosen[0].paragraph.Get(),L"w:fldSimple/w:r/w:instrText").Get())==L"7","Append complete equation number once");
    ultraSourceSelfTest();
    instantXmlSelfTest();
    // 同段的简式 EMBED 可展开，普通域里的对象须保留。跨格式定界符只改两端。
    const std::wstring ole=L"<w:object><o:OLEObject ProgID='Equation.DSMT4' Type='Embed' r:id='rId1'/></w:object>";
    auto reverseDoc=xmlDocument(L"<w:document "+std::wstring(namespaces)+L"><w:body><w:p>"
        L"<w:r><w:t>\\</w:t><w:t>(</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>x</w:t></w:r><w:r><w:t>\\) B </w:t></w:r>"
        L"<w:fldSimple w:instr='EMBED Equation.DSMT4'><w:r>"+ole+L"</w:r></w:fldSimple>"
        L"<w:r><w:fldChar w:fldCharType='begin'/><w:instrText>IF condition</w:instrText><w:fldChar w:fldCharType='separate'/>"+ole+
        L"<w:fldChar w:fldCharType='end'/></w:r></w:p></w:body></w:document>");
    check(reverseDoc->setProperty(Value(L"SelectionNamespaces").v.bstrVal,Value(namespaces).v),"Reverse test namespaces");
    auto objects=reverseObjects(reverseDoc.Get());auto existing=candidates(reverseDoc.Get(),scan,L"/w:document/w:body/*",true);
    require(objects.size()==2&&objects[0].safe&&!objects[0].unresolvedField&&objects[1].unresolvedField&&existing.size()==1,"Select simple EMBED and preserve ordinary field");
    normalizeReverseDelimiters(existing.front(),false);replaceReverseObject(importXml(reverseDoc.Get(),L"<w:t/>").Get(),objects.front(),L"$y$");
    require(nodes(reverseDoc.Get(),L"//o:OLEObject").size()==1&&!select(reverseDoc.Get(),L"//w:fldSimple")&&select(reverseDoc.Get(),L"//w:r[w:t='x']/w:rPr/w:i"),"Keep field result and mixed TeX formatting");
    std::wstring visible;for(const auto& t:nodes(reverseDoc.Get(),L"//w:t"))visible+=nodeText(t.Get());
    require(visible==L"$x$ B $y$","Replace only the selected object and delimiters");
    appendXml(reverseDoc.Get(),select(reverseDoc.Get(),L"//w:body").Get(),L"<w:p><w:fldSimple w:instr='EMBED Equation.DSMT4'><w:r>"+ole+L"</w:r></w:fldSimple><w:r><w:t>   (27)</w:t></w:r></w:p>");
    InstantStory story{{},reverseDoc};InstantResult removed;instantManuals(story,removed);
    require(removed.changed==1&&!select(reverseDoc.Get(),L"//w:t[contains(.,'(27)')]")&&select(reverseDoc.Get(),L"//w:fldSimple/w:r/w:object"),"Explicit number removal handles simple EMBED");
    std::puts("ULTRA_XML_SELF_TEST_PASSED");
}
