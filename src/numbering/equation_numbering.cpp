// 原生编号构造与重建。识别旧号，按章节计数，保留书签并交给引用模块更新。
#include "instant_package.h"
#include "number_references.h"
namespace package_edit {
long numberWidth(IXMLDOMDocument2* document) {
    require(!select(document, L"//w:instrText[contains(.,'MTEqn')] | //w:fldSimple[contains(@w:instr,'MTEqn')]"),
            "ULTRA_EXISTING_NUMBERS");
    auto sections = nodes(document, L"//w:sectPr");
    require(sections.size() == 1, "ULTRA_SINGLE_SECTION_REQUIRED");
    auto columns = select(sections[0].Get(), L"w:cols");
    require(!columns || attribute(columns.Get(), L"w:num", L"1") == L"1", "ULTRA_SINGLE_COLUMN_REQUIRED");
    auto page = select(sections[0].Get(), L"w:pgSz"), margin = select(sections[0].Get(), L"w:pgMar");
    require(page && margin, "ULTRA_PAGE_SIZE_REQUIRED");
    return std::stol(attribute(page.Get(), L"w:w")) - std::stol(attribute(margin.Get(), L"w:left", L"0")) -
           std::stol(attribute(margin.Get(), L"w:right", L"0")) -
           std::stol(attribute(margin.Get(), L"w:gutter", L"0"));
}
std::wstring fieldXmlText(const std::wstring& value) {
    std::wstring text;
    for (wchar_t ch : value) {
        if (ch == L'&')
            text += L"&amp;";
        else if (ch == L'<')
            text += L"&lt;";
        else if (ch == L'>')
            text += L"&gt;";
        else if (ch == L'\'')
            text += L"&apos;";
        else
            text += ch;
    }
    return text;
}
void number(IXMLDOMDocument2* document,
            IXMLDOMNode* p,
            size_t value,
            const EquationNumbering& settings,
            std::vector<std::pair<wchar_t, wchar_t>>* components) {
    // 极速转换与编号重构生成相同的原生外域，显示内容由嵌套的章、节、公式序列组成。
    std::wstring xml =
        L"<w:r><w:fldChar w:fldCharType='begin'/></w:r>"
        L"<w:r><w:instrText xml:space='preserve'> MACROBUTTON MTPlaceRef \\* MERGEFORMAT </w:instrText></w:r>"
        L"<w:r><w:fldChar w:fldCharType='begin'/></w:r>"
        L"<w:r><w:instrText xml:space='preserve'> SEQ MTEqn \\h \\* MERGEFORMAT </w:instrText></w:r>"
        L"<w:r><w:fldChar w:fldCharType='end'/></w:r>";
    std::wstring literal;
    auto flush = [&] {
        if (!literal.empty()) {
            xml += L"<w:r><w:instrText xml:space='preserve'>" + fieldXmlText(literal) + L"</w:instrText></w:r>";
            literal.clear();
        }
    };
    for (size_t i = 0; i < settings.format.size(); ++i) {
        const auto& format = settings.format;
        if (format[i] != L'#' || i + 2 >= format.size() ||
            std::wstring_view(L"CSE").find(format[i + 1]) == std::wstring_view::npos) {
            literal += format[i];
            continue;
        }
        flush();
        const auto component = format[i + 1], style = format[i + 2];
        i += 2;
        if (components)
            components->emplace_back(component, style);
        const auto counter = component == L'C' ? L"MTChap" : component == L'S' ? L"MTSec" : L"MTEqn";
        const long current = component == L'C'   ? settings.chapter
                             : component == L'S' ? settings.section
                                                 : static_cast<long>(value);
        xml += L"<w:fldSimple w:instr=' SEQ " + std::wstring(counter) + L" \\c \\* " + numberSwitch(style) +
               L" \\* MERGEFORMAT '><w:r><w:instrText>" + numberText(current, style) +
               L"</w:instrText></w:r></w:fldSimple>";
    }
    flush();
    appendXml(document, p, xml + L"<w:r><w:fldChar w:fldCharType='end'/></w:r>");
}
void numberProperties(IOpcFactory* factory,
                      IOpcPackage* package,
                      IOpcPartSet* parts,
                      const std::wstring& key,
                      const EquationNumbering& settings) {
    auto part = findPart(factory, parts, L"/docProps/custom.xml");
    const bool existed = part != nullptr;
    auto properties =
        part ? partXml(part.Get())
             : xmlDocument(
                   L"<Properties xmlns='http://schemas.openxmlformats.org/officeDocument/2006/custom-properties' "
                   L"xmlns:vt='http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'/>");
    auto root = select(properties.Get(), L"/*");
    long pid = 1;
    for (auto& child : nodes(root.Get(), L"*"))
        pid = std::max(pid, std::stol(attribute(child.Get(), L"pid")));
    for (const auto& entry : {std::make_pair(L"MTEquationNumber2", settings.format.c_str()),
                              std::make_pair(L"MTCustomEquationNumber", settings.custom ? L"1" : L"0"),
                              std::make_pair(L"MTEquationSection", L"1")}) {
        auto old = select(root.Get(), (L"*[@name='" + std::wstring(entry.first) + L"']").c_str());
        if (old)
            check(root->removeChild(old.Get(), nullptr), "Replace MathType property");
        appendXml(properties.Get(), root.Get(),
                  L"<property xmlns='http://schemas.openxmlformats.org/officeDocument/2006/custom-properties' "
                  L"xmlns:vt='http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes' "
                  L"fmtid='{D5CDD505-2E9C-101B-9397-08002B2CF9AE}' pid='" +
                      std::to_wstring(++pid) + L"' name='" + entry.first + L"'><vt:lpwstr>" +
                      fieldXmlText(entry.second) + L"</vt:lpwstr></property>");
    }
    if (!existed) {
        part = createPart(factory, parts, L"/docProps/custom.xml",
                          L"application/vnd.openxmlformats-officedocument.custom-properties+xml");
        ComPtr<IOpcRelationshipSet> relations;
        check(package->GetRelationshipSet(&relations), "Package root relationships");
        relationship(factory, relations.Get(), key + L"_custom", L"custom-properties", L"/docProps/custom.xml");
    }
    writeXml(part.Get(), properties.Get());
}
bool instantAddNumbers(InstantStory& main,
                       const EquationNumbering& settings,
                       InstantResult& result,
                       IXMLDOMDocument2* styles) {
    // 快路径只处理与原极速编号相同的布局和计数；其他文档交由 Word 处理。
    if (settings.start != 1 || settings.custom || settings.format != L"(#E1)" ||
        std::any_of(main.fields.begin(), main.fields.end(), instantNumberingField))
        return false;
    auto* document = main.document.Get();
    const auto sections = nodes(document, L"//w:sectPr");
    if (sections.size() != 1 || !select(sections.front().Get(), L"w:pgSz") ||
        !select(sections.front().Get(), L"w:pgMar") ||
        select(sections.front().Get(), L"w:bidi | w:rtlGutter | w:cols/w:col | w:pgMar[@w:gutter != '0']"))
        return false;
    const auto cols = select(sections.front().Get(), L"w:cols");
    if (cols && attribute(cols.Get(), L"w:num", L"1") != L"1")
        return false;
    const auto width = numberWidth(document);
    require(width > 0, "Positive immediate equation layout width");
    const auto center = std::to_wstring(width / 2), right = std::to_wstring(width);
    const auto matchingTabs = [&](IXMLDOMNode* owner) {
        const auto tabs = select(owner, L"w:pPr/w:tabs");
        if (!tabs)
            return true;
        const auto stops = nodes(tabs.Get(), L"*");
        if (stops.size() != 2)
            return false;
        bool hasCenter{}, hasRight{};
        for (const auto& stop : stops) {
            if (!select(stop.Get(), L"self::w:tab") || attribute(stop.Get(), L"w:leader", L"none") != L"none")
                return false;
            const auto alignment = attribute(stop.Get(), L"w:val"), position = attribute(stop.Get(), L"w:pos");
            hasCenter |= alignment == L"center" && position == center;
            hasRight |= alignment == L"right" && position == right;
        }
        return hasCenter && hasRight;
    };
    std::map<std::wstring, ComPtr<IXMLDOMNode>> paragraphStyles;
    std::wstring defaultStyle;
    constexpr auto unsupported = L"w:pPr/w:ind[@* != '0'] | w:pPr/w:numPr | w:pPr/w:bidi";
    if (styles) {
        if (auto defaults = select(styles, L"w:styles/w:docDefaults/w:pPrDefault");
            defaults && (select(defaults.Get(), unsupported) || !matchingTabs(defaults.Get())))
            return false;
        for (auto& style : nodes(styles, L"w:styles/w:style[@w:type='paragraph']")) {
            const auto id = attribute(style.Get(), L"w:styleId");
            paragraphStyles.emplace(id, style);
            const auto applied = attribute(style.Get(), L"w:default");
            if (applied == L"1" || applied == L"true" || applied == L"on")
                defaultStyle = id;
        }
    }
    std::vector<std::pair<ComPtr<IXMLDOMNode>, InstantEquation>> edits;
    for (auto& para : nodes(document, L"/w:document/w:body/w:p[.//o:OLEObject[@ProgID='Equation.DSMT4']]")) {
        // 同一段有正文及多式时是行内公式。独立但复杂的公式段落交给 Word 检查。
        if (nodes(para.Get(), instantObject).size() > 1 && select(para.Get(), L"w:r/w:t[normalize-space(.) != '']"))
            continue;
        auto item = instantEquation(para.Get(), main);
        if (!item.first)
            return false;
        if (!classifyFormula(item.before, item.after).standalone)
            continue;
        if (select(para.Get(), unsupported))
            return false;
        const auto applied = select(para.Get(), L"w:pPr/w:pStyle");
        auto id = applied ? attribute(applied.Get(), L"w:val") : defaultStyle;
        for (size_t depth = 0; !id.empty(); ++depth) {
            const auto style = paragraphStyles.find(id);
            if (style == paragraphStyles.end() || depth >= paragraphStyles.size() ||
                select(style->second.Get(), unsupported) || !matchingTabs(style->second.Get()))
                return false;
            auto parent = select(style->second.Get(), L"w:basedOn");
            id = parent ? attribute(parent.Get(), L"w:val") : L"";
        }
        edits.emplace_back(para, std::move(item));
    }
    if (edits.empty())
        return true;
    for (const auto& [para, item] : edits) {
        for (const auto& node : item.prefix)
            instantRemove(node.Get());
        for (const auto& node : item.suffix)
            instantRemove(node.Get());
        layout(document, para.Get(), L"left", width);
        auto tab = importXml(document, L"<w:r><w:tab/></w:r>");
        check(para->insertBefore(tab.Get(), Value(item.first.Get()).v, nullptr),
              "Center existing MathType formula");
        append(para.Get(), ultraClone(tab.Get()).Get());
        number(document, para.Get(), ++result.changed);
    }
    main.changed = true;
    return true;
}

long instantSectionWidth(IXMLDOMNode* section) {
    const auto page = select(section, L"w:pgSz"), margin = select(section, L"w:pgMar"),
               columns = select(section, L"w:cols");
    if (!page || !margin || select(section, L"w:bidi | w:cols/w:col"))
        return 0;
    const auto twips = [](IXMLDOMNode* node, const wchar_t* name, const wchar_t* fallback = L"0") {
        return std::stol(attribute(node, name, fallback));
    };
    long width = twips(page.Get(), L"w:w") - twips(margin.Get(), L"w:left") - twips(margin.Get(), L"w:right") -
                 twips(margin.Get(), L"w:gutter");
    if (columns) {
        const auto count = twips(columns.Get(), L"w:num", L"1");
        if (count < 1)
            return 0;
        width = (width - (count - 1) * twips(columns.Get(), L"w:space", L"720")) / count;
    }
    return width;
}

// 读取保留编号的完整显示值。缺失分量或未知域结构不能据此判断重号。
std::wstring retainedNumberText(const InstantStory& story, const InstantField& outer) {
    // 只取实际文字，避免把 XML 排版缩进当成缓存编号的一部分。
    auto simpleText = [](IXMLDOMNode* field) {
        std::wstring value;
        for (const auto& part : nodes(field, L"w:r/w:t | w:r/w:instrText"))
            value += nodeText(part.Get());
        return value;
    };
    if (outer.simple)
        return simpleText(outer.first.Get());
    std::wstring text;
    auto between = [&](IXMLDOMNode* start, IXMLDOMNode* end) {
        if (ultraSame(start, end))
            return false;
        for (auto node = instantSibling(start); node; node = instantSibling(node.Get())) {
            if (ultraSame(node.Get(), end))
                return true;
            if (instantMarker(node.Get()))
                continue;
            if (!select(node.Get(), L"self::w:r[not(*[not(self::w:rPr or self::w:t or self::w:instrText)])]"))
                return false;
            for (const auto& part : nodes(node.Get(), L"w:t | w:instrText"))
                text += nodeText(part.Get());
        }
        return false;
    };
    auto end = ultraParent(outer.last.Get());
    if (outer.separator) {
        auto separator = ultraParent(outer.separator.Get());
        if (!between(separator.Get(), end.Get()))
            return {};
        if (!text.empty())
            return text;
        end = separator;
    }
    // 原生 MTPlaceRef 通常没有外层结果。隐藏的递增域之后是字面量与可见 SEQ 缓存。
    ComPtr<IXMLDOMNode> previous;
    bool equation = false;
    for (const auto& child : story.fields) {
        if (child.begin <= outer.begin || child.begin >= outer.end)
            continue;
        if (!child.last || child.end >= outer.end)
            return {};
        const auto last = child.simple ? child.last : ultraParent(child.last.Get());
        if (!previous) {
            if (!nativeIncrementCounter(child.code) || child.code.find(L"\\h") == std::wstring::npos)
                return {};
        } else {
            const auto [cmd, name] = instantInstruction(child.code);
            if (cmd != L"SEQ" || (name != L"MTChap" && name != L"MTSec" && name != L"MTEqn") ||
                child.code.find(L"\\c") == std::wstring::npos)
                return {};
            auto first = child.simple ? child.first : ultraParent(child.first.Get());
            if (!between(previous.Get(), first.Get()))
                return {};
            const auto size = text.size();
            if (child.simple)
                text += simpleText(child.first.Get());
            else if (!child.separator || !between(ultraParent(child.separator.Get()).Get(), last.Get()))
                return {};
            if (text.size() == size)
                return {};
            equation |= name == L"MTEqn";
        }
        previous = last;
    }
    return equation && between(previous.Get(), end.Get()) ? text : std::wstring();
}

bool rebuildRightNumbers(IXMLDOMDocument2* document,
                         InstantResult& result,
                         const EquationNumbering& settings,
                         IXMLDOMDocument2* styles) {
    // 只索引含 OLE 或域的段落。Word 节宽由结尾的 sectPr 决定，公式章节符则在当前位置生效。
    const auto sections = nodes(document, L"/w:document/w:body/w:p/w:pPr/w:sectPr | /w:document/w:body/w:sectPr");
    std::vector<long> widths;
    for (const auto& section : sections)
        widths.push_back(instantSectionWidth(section.Get()));
    std::vector<std::pair<wchar_t, wchar_t>> components;
    auto numberTemplate = importXml(document, L"<root/>");
    number(document, numberTemplate.Get(), 1, settings, &components);
    const auto tab = importXml(document, L"<w:r><w:tab/></w:r>");
    const ParagraphIndents indents(styles);
    size_t sectionIndex{};
    InstantCounters counters;
    bool hasBreaks = false;
    const auto format = numberParts(settings, 1);
    // Word 会把一条指令拆到多个 run。预判前言与实际计数复用同一份合并后的域索引。
    const auto paragraphs = nodes(document, L"/w:document/w:body//w:p[not(ancestor::w:txbxContent) and "
                                            L"(w:r/w:object or w:r/w:fldChar or w:fldSimple or w:pPr/w:sectPr)]");
    std::vector<InstantStory> indexed(paragraphs.size());
    // 编号报告按正文段落定位，独立于 Word 是否已分页，单次顺序匹配。
    std::map<std::wstring, NumberReferenceTarget> textTargets;
    const auto bodyParagraphs =
        result.review ? nodes(document, L"/w:document/w:body/w:p") : std::vector<ComPtr<IXMLDOMNode>>{};
    size_t paragraphNumber{};
    bool hasMarkers = false;
    for (size_t i = 0; i < paragraphs.size(); ++i) {
        taskPulse();
        require(!taskCancelled(), "TASK_CANCELLED");
        instantIndex(indexed[i], paragraphs[i].Get());
        if (!hasMarkers &&
            std::any_of(indexed[i].fields.begin(), indexed[i].fields.end(),
                        [](const auto& field) { return field.last && instantChapterField(field); }) &&
            select(paragraphs[i].Get(), L"parent::w:body"))
            hasMarkers = true;
    }
    std::set<std::wstring> written;
    std::vector<std::pair<const InstantStory*, const InstantField*>> retained;
    NumberBookmarks bookmarks;
    std::vector<InstantField> references;
    auto& sequence = counters.equation;
    for (size_t paragraphIndex = 0; paragraphIndex < paragraphs.size(); ++paragraphIndex) {
        taskPulse();
        require(!taskCancelled(), "TASK_CANCELLED");
        const auto& para = paragraphs[paragraphIndex];
        const auto& local = indexed[paragraphIndex];
        const auto retainedBefore = retained.size();
        const auto width = sectionIndex < widths.size() ? widths[sectionIndex] : 0;
        const bool body = bool(select(para.Get(), L"parent::w:body"));
        if (body && select(para.Get(), L"w:pPr/w:sectPr"))
            ++sectionIndex;
        auto savedSequence = sequence;
        std::vector<ComPtr<IXMLDOMNode>> excluded, chapterNodes;
        ComPtr<IXMLDOMNode> anchor;
        size_t outerEnd{}, oldNumbers{};
        bool unsafe{};
        for (const auto& field : local.fields) {
            if (field.begin <= outerEnd)
                continue;
            if (!field.last) {
                unsafe = true;
                continue;
            }
            outerEnd = field.end;
            if (instantInstruction(field.code).first == L"REF") {
                references.push_back(field);
                continue;
            }
            if (instantChapterField(field)) {
                hasBreaks = true;
                // 旧模板可能仅隐藏了域边界，显示标签及缓存还带有显式的“非隐藏”。
                if (body) {
                    auto first = field.simple ? field.first : ultraParent(field.first.Get());
                    auto last = field.simple ? field.last : ultraParent(field.last.Get());
                    for (auto node = first; node;) {
                        const bool atEnd = ultraSame(node.Get(), last.Get());
                        // 与正文共用边界 run 时保留它的文字格式。
                        if (field.simple || (!atEnd && !ultraSame(node.Get(), first.Get())) ||
                            !select(node.Get(), L"*[not(self::w:rPr or self::w:fldChar)]")) {
                            for (const auto& run :
                                 nodes(node.Get(),
                                       L"(self::w:r | self::w:fldSimple//w:r)[not(w:object or w:drawing)]"))
                                result.hiddenChanged |= ensureHidden(document, run.Get());
                        }
                        if (atEnd)
                            break;
                        node = instantSibling(node.Get());
                    }
                }
                instantChapterCounters(local, field, counters);
                if (body && select(para.Get(), instantObject)) {
                    const auto first = field.simple ? field.first : ultraParent(field.first.Get());
                    if (select(first.Get(),
                               L"preceding-sibling::w:r/w:object | preceding-sibling::w:fldSimple/w:r/w:object"))
                        unsafe = true;
                    else {
                        auto children = instantFieldNodes(field);
                        chapterNodes.insert(chapterNodes.end(), children.begin(), children.end());
                        savedSequence = sequence;
                    }
                }
                continue;
            }
            if (instantEquationStep(field)) {
                ++sequence;
                continue;
            }
            const bool old = instantNumber(field);
            if (old) {
                ++sequence;
                ++oldNumbers;
                retained.emplace_back(&local, &field);
            }
            if (!body || (!old && !instantReset(field)))
                continue;
            if (!old && oldNumbers) {
                unsafe = true;
                continue;
            }
            const auto first = field.simple ? field.first : ultraParent(field.first.Get());
            if (!select(first.Get(),
                        L"preceding-sibling::w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4'] | "
                        L"preceding-sibling::w:fldSimple/w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4']")) {
                unsafe = true;
                continue;
            }
            if (!field.simple && (nodes(first.Get(), L"*[not(self::w:rPr)]").size() != 1 ||
                                  nodes(ultraParent(field.last.Get()).Get(), L"*[not(self::w:rPr)]").size() != 1)) {
                unsafe = true;
                continue;
            }
            if (old && !anchor)
                anchor = first;
            for (const auto& child : instantFieldNodes(field)) {
                if (!instantMarker(child.Get()) &&
                    (!select(child.Get(), L"self::w:r | self::w:fldSimple") ||
                     select(child.Get(),
                            L".//w:object | .//w:drawing | .//m:oMath | .//w:bookmarkStart | .//w:bookmarkEnd")))
                    unsafe = true;
                excluded.push_back(child);
            }
        }
        if (!body || !select(para.Get(), instantObject))
            continue;
        if (result.review) {
            while (paragraphNumber < bodyParagraphs.size() &&
                   !ultraSame(para.Get(), bodyParagraphs[paragraphNumber].Get()))
                ++paragraphNumber;
            require(paragraphNumber < bodyParagraphs.size(), "Locate numbered paragraph");
            ++paragraphNumber;
        }
        auto skip = [&](const wchar_t* reason) {
            ++result.skipped;
            if (result.review)
                result.review->rows.push_back({paragraphNumber, {}, {}, L"SKIPPED", reason});
        };
        if (unsafe || (!oldNumbers && !excluded.empty()) ||
            (oldNumbers > 1 && select(para.Get(), L"w:bookmarkStart | w:bookmarkEnd"))) {
            skip(L"UNSAFE_FIELD");
            continue;
        }
        auto ignored = chapterNodes;
        ignored.insert(ignored.end(), excluded.begin(), excluded.end());
        auto item = instantEquation(para.Get(), local, ignored);
        if (!item.first) {
            if (oldNumbers || !select(para.Get(), L"w:r/w:t[normalize-space(.)!='']"))
                skip(L"COMPLEX_EQUATION");
            continue;
        }
        if (!classifyFormula(item.before, item.after).standalone) {
            if (oldNumbers)
                skip(L"MIXED_TEXT");
            continue;
        }
        std::vector<ComponentBookmark> mapped;
        if (!mapComponentBookmarks(local, excluded, components, mapped)) {
            skip(L"UNMAPPED_BOOKMARK");
            ++result.unmappedBookmarks;
            continue;
        }
        const bool startChapter = format.hasChapter && counters.chapter == 0;
        const bool startSection = format.hasSection && counters.section == 0;
        if ((startChapter || startSection) && hasMarkers) {
            // 已存在明确章节时，前置内容不能冒充第一章，也不能生成第零章。
            skip(L"UNRESOLVED_HEADING");
            ++result.unresolvedHeadings;
            continue;
        }
        const bool hasTabs = select(para.Get(), L"w:pPr/w:tabs/w:tab[@w:val='right']") &&
                             select(para.Get(), L"w:pPr/w:tabs/w:tab[@w:val='center']");
        const auto margins = indents.resolve(para.Get());
        if (margins.usable(width))
            layout(document, para.Get(), L"left", width, margins);
        else if (!hasTabs) {
            skip(L"LAYOUT_UNAVAILABLE");
            continue;
        }
        // 无章节信息的整篇文稿用隐藏序列初始化为 1，Word 更新域后仍从 1 开始。
        if (startChapter || startSection) {
            auto seed = [&](const std::wstring& name) {
                auto field = importXml(document, L"<w:fldSimple w:instr=' SEQ " + name + L" \\r 1 \\h '/>");
                ultraAfter(item.last.Get(), field.Get());
            };
            if (startChapter) {
                seed(L"MTChap");
                counters.chapter = 1;
            }
            if (startSection) {
                seed(L"MTSec");
                counters.section = 1;
            }
            ++result.defaultStarts;
        }
        // 在原编号处插入，保持外部书签范围。
        if (!anchor)
            for (const auto& node : item.suffix)
                if (select(node.Get(), L"self::w:t[normalize-space(.)!='']")) {
                    anchor = ultraParent(node.Get());
                    break;
                }
        sequence = savedSequence + 1;
        auto group = ultraClone(numberTemplate.Get());
        const auto slots = nodes(group.Get(), L"w:fldSimple");
        for (size_t i = 0; i < slots.size(); ++i) {
            const auto [component, style] = components.at(i);
            const long value = component == L'C'   ? counters.chapter
                               : component == L'S' ? counters.section
                                                   : sequence;
            auto text = select(slots[i].Get(), L"w:r/w:instrText");
            check(text->put_text(Value(numberText(value, style).c_str()).v.bstrVal), "Set rebuilt number");
        }
        auto numberRuns = nodes(group.Get(), L"*");
        auto active = settings;
        active.chapter = counters.chapter;
        active.section = counters.section;
        const auto parts = numberParts(active, sequence);
        const auto displayed = parts.before + parts.digits + parts.after;
        require(written.insert(displayed).second, "DUPLICATE_EQUATION_NUMBER");
        if (auto* review = result.review) {
            std::wstring before, status;
            if (oldNumbers) {
                if (oldNumbers == 1)
                    before = retainedNumberText(local, *retained.back().second);
                if (before.empty()) {
                    ++review->unknown;
                    status = L"UNREADABLE";
                } else if (before != displayed) {
                    ++review->renumbered;
                    status = L"RENUMBER";
                } else
                    status = L"UNCHANGED";
            } else if (!ultraBlank(item.after)) {
                before = item.after;
                status = L"MANUAL";
                ++review->manual;
            } else {
                status = L"MISSING";
                ++review->missing;
            }
            before = trimNumberText(before);
            if (review->linkTextReferences && !before.empty()) {
                auto [position, unique] = textTargets.emplace(
                    before, NumberReferenceTarget{numberRuns.front(), numberRuns.back(), displayed, {}});
                // 旧号重复时不从多个目标中猜选。保留原文并在摘要中提示。
                if (!unique)
                    position->second.first.Reset();
            }
            review->rows.push_back({paragraphNumber, std::move(before), displayed, std::move(status)});
        }
        const auto starts = nodes(para.Get(), L"w:bookmarkStart");
        for (const auto& node : numberRuns) {
            if (anchor)
                check(para->insertBefore(node.Get(), Value(anchor.Get()).v, nullptr), "Replace right number");
            else
                append(para.Get(), node.Get());
        }
        for (const auto& mark : mapped) {
            const auto& slot = slots[mark.slot];
            check(para->insertBefore(mark.start.Get(), Value(slot.Get()).v, nullptr),
                  "Preserve component bookmark start");
            ultraAfter(slot.Get(), mark.end.Get());
            bookmarks[bookmarkKey(attribute(mark.start.Get(), L"w:name"))] = nodeText(slot.Get());
        }
        for (const auto& node : excluded)
            if (!instantMarker(node.Get()))
                instantRemove(node.Get());
        for (const auto* spacing : {&item.prefix, &item.suffix})
            for (const auto& node : *spacing) {
                const auto run = ultraParent(node.Get());
                instantRemove(node.Get());
                if (!select(run.Get(), L"*[not(self::w:rPr)]"))
                    instantRemove(run.Get());
            }
        check(para->insertBefore(ultraClone(tab.Get()).Get(), Value(item.first.Get()).v, nullptr),
              "Center rebuilt formula");
        ultraAfter(item.last.Get(), ultraClone(tab.Get()).Get());
        if (!starts.empty()) {
            const auto ends = nodes(para.Get(), L"w:bookmarkEnd");
            for (const auto& start : starts) {
                if (!instantAdjacentMark(numberRuns.front().Get(), start.Get(), true))
                    continue;
                const auto id = attribute(start.Get(), L"w:id");
                for (const auto& end : ends)
                    if (attribute(end.Get(), L"w:id") == id &&
                        instantAdjacentMark(numberRuns.back().Get(), end.Get(), false))
                        bookmarks[bookmarkKey(attribute(start.Get(), L"w:name"))] = displayed;
            }
        }
        retained.resize(retainedBefore);
        ++result.changed;
    }
    // 只核对本次实际写入的编号，独立存在的旧号之间不互相阻断。
    if (!written.empty())
        for (const auto& [story, field] : retained) {
            const auto cached = retainedNumberText(*story, *field);
            require(cached.empty() || !written.count(cached), "DUPLICATE_EQUATION_NUMBER");
            // 跳过的公式也可能与某个已改号的公式同号，原文引用不能猜测目标。
            if (!textTargets.empty())
                textTargets.erase(trimNumberText(cached));
        }
    updateBodyNumberReferences(references, bookmarks, result);
    if (result.review && result.review->linkTextReferences)
        linkTextReferences(document, bodyParagraphs, textTargets, result);
    return hasBreaks;
}
} // namespace package_edit
