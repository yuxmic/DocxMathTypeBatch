// 反向导出与独立清号的目标筛选、引用冻结及多部件清理。
#include "instant_package.h"

namespace package_edit {
// 在转换后的副本中定位成功项。未选择、失败或同文异源的公式不参与编号清理。
void restrictExportNumbers(std::vector<InstantStory>& stories,
                           const ExportedFormulas& exported,
                           InstantResult& result) {
    auto& body = stories.front();
    UltraResult ignored;
    const auto items = candidates(body.document.Get(), ignored, L"/w:document/w:body/*", true);
    std::map<std::wstring, std::vector<const Candidate*>> found;
    for (const auto& item : items) {
        std::wstring literal;
        for (const auto& slice : item.slices)
            literal += nodeText(slice.text.Get()).substr(slice.offset, slice.length);
        if (exported.count(literal))
            found[literal].push_back(&item);
    }
    // 按段落的 COM 标识关联公式及其右侧编号，避免按文本猜测跨段位置。
    auto identity = [](IXMLDOMNode* node) {
        ComPtr<IUnknown> id;
        check(node->QueryInterface(IID_PPV_ARGS(&id)), "Identify exported paragraph");
        return id.Get();
    };
    std::map<IUnknown*, const Candidate*> paragraphs;
    for (const auto& [literal, matches] : found) {
        if (matches.size() != exported.at(literal))
            continue;
        for (const auto* item : matches)
            if (item->standalone) {
                if (item->manualNumber) {
                    instantClearTail(item->paragraph.Get(), item->textStart + item->textLength);
                    body.changed = true;
                    ++result.changed;
                } else if (!select(item->paragraph.Get(),
                                   L".//w:object | .//w:drawing | .//m:oMath | .//w:sdt | .//w:ins | .//w:del | "
                                   L".//w:moveFrom | .//w:moveTo | .//w:br")) {
                    paragraphs.emplace(identity(item->paragraph.Get()), item);
                }
            }
    }
    std::set<size_t> allowed;
    bool preserved = std::any_of(stories.begin() + 1, stories.end(), [](const InstantStory& other) {
        return std::any_of(other.fields.begin(), other.fields.end(), instantNumber);
    });
    size_t lastRetained{};
    for (const auto& field : body.fields)
        if (instantNumber(field)) {
            auto para = select(field.first.Get(), L"ancestor::w:p[1][parent::w:body]");
            const auto it = para ? paragraphs.find(identity(para.Get())) : paragraphs.end();
            bool right = false;
            if (it != paragraphs.end() && field.last) {
                const auto boundary = field.simple ? field.first : instantBoundary(field.first.Get());
                auto run = ultraParent(it->second->slices.back().text.Get());
                for (auto next = instantSibling(run.Get(), false); next; next = instantSibling(next.Get(), false)) {
                    if (ultraSame(next.Get(), boundary.Get())) {
                        right = true;
                        break;
                    }
                }
            }
            if (right)
                allowed.insert(field.begin);
            else {
                preserved = true;
                lastRetained = field.begin;
            }
        }
    // 前面的编号被移除时，后面保留的编号仍依赖它的隐藏计数。只接续实际存在的递增域。
    InstantField* outer{};
    for (auto& field : body.fields) {
        if (field.begin >= lastRetained)
            break;
        if (allowed.count(field.begin))
            outer = &field;
        else if (outer && field.end < outer->end && field.last && instantEquationStep(field))
            outer->preserveStep = true;
    }
    for (auto& story : stories) {
        auto& fields = story.fields;
        fields.erase(std::remove_if(fields.begin(), fields.end(),
                                    [&](const InstantField& field) {
                                        if (instantInstruction(field.code).first == L"REF")
                                            return false;
                                        if (&story != &body || allowed.empty())
                                            return true;
                                        if (instantNumber(field))
                                            return !allowed.count(field.begin);
                                        // 部分导出时，保留仍可能被其余编号使用的章节和计数起点。
                                        return preserved || !instantNumberingField(field) ||
                                               !select(field.first.Get(), L"ancestor::w:p[1][parent::w:body]");
                                    }),
                     fields.end());
    }
}
void instantEraseNumbers(std::vector<InstantStory>& stories, InstantResult& result, bool forExport) {
    std::set<std::wstring> targets;
    for (const auto& story : stories)
        for (const auto& field : story.fields)
            if (instantNumber(field)) {
                require(field.last != nullptr, "Unclosed MathType numbered field");
                if (story.bookmarks.empty())
                    continue;
                const auto first = field.simple ? field.first : instantBoundary(field.first.Get());
                const auto last = field.simple ? field.last : instantBoundary(field.last.Get());
                // 编号书签的两个边界都在编号域内或紧贴编号域。覆盖整段或整章的普通引用保留。
                for (const auto& mark : story.bookmarks)
                    if (mark.last && mark.begin < field.end && mark.end > field.begin &&
                        (mark.begin > field.begin || instantAdjacentMark(first.Get(), mark.first.Get(), true)) &&
                        (mark.end < field.end || instantAdjacentMark(last.Get(), mark.last.Get(), false)))
                        targets.insert(bookmarkKey(mark.name));
            }
    if (!targets.empty())
        for (auto& story : stories)
            for (const auto& field : story.fields) {
                const auto [command, name] = instantInstruction(field.code);
                if (command == L"REF" && targets.count(bookmarkKey(name))) {
                    instantFreezeReference(field);
                    story.changed = true;
                    ++result.references;
                }
            }
    for (auto& story : stories) {
        if (forExport) {
            // 外层编号或章节符已经包含内部的 SEQ，按文档顺序只删除一次。
            size_t removedThrough{};
            for (const auto& field : story.fields) {
                if (field.begin <= removedThrough || !instantNumberingField(field))
                    continue;
                // 正文可单独引用当前章号或式号。独立 SEQ 只清除隐藏的计数辅助域。
                if (instantInstruction(field.code).first == L"SEQ" && field.code.find(L"\\h") == std::wstring::npos)
                    continue;
                if (!select(field.first.Get(), L"ancestor::w:p"))
                    continue;
                if (field.preserveStep) {
                    auto step = importXml(story.document.Get(), L"<w:fldSimple w:instr=' SEQ MTEqn \\h '/>");
                    ultraAfter(instantBoundary(field.last.Get()).Get(), step.Get());
                }
                instantRemoveNumber(field, instantNumber(field), true);
                story.changed = true;
                if (instantNumber(field))
                    ++result.changed;
                removedThrough = field.end;
            }
            continue;
        }
        if (&story == &stories.front())
            instantManuals(story, result);
        std::vector<const InstantField*> resets;
        for (const auto& field : story.fields)
            if (field.last && instantReset(field))
                resets.push_back(&field);
        for (const auto& field : story.fields)
            if (instantNumber(field)) {
                auto first = field.simple ? field.first : instantBoundary(field.first.Get());
                // 旧转换器把自定义起始序号写在编号前的相邻隐藏域。只移除属于本编号的序号种子。
                bool keepContext = false;
                for (;;) {
                    auto previous = instantSibling(first.Get(), true);
                    if (!previous)
                        break;
                    if (instantMarker(previous.Get())) {
                        first = std::move(previous);
                        continue;
                    }
                    auto seed = std::find_if(resets.begin(), resets.end(), [&](const InstantField* value) {
                        return field.begin > value->end &&
                               ultraSame(previous.Get(),
                                         value->simple ? value->last.Get() : ultraParent(value->last.Get()).Get());
                    });
                    if (seed == resets.end())
                        break;
                    const auto seedField = *seed;
                    const auto name = instantInstruction(seedField->code).second;
                    if (name == L"MTEqn" || (name == L"DMTBNumberOrigin" && !keepContext))
                        instantRemoveNumber(*seedField);
                    else {
                        keepContext = true;
                        first = seedField->simple ? seedField->first : instantBoundary(seedField->first.Get());
                    }
                    resets.erase(seed);
                }
                instantRemoveNumber(field);
                story.changed = true;
                ++result.changed;
            }
    }
}
void erasePackageNumbers(IOpcPartSet* parts,
                         std::vector<InstantStory>& stories,
                         InstantResult& result,
                         const ExportedFormulas* exported) {
    instantIndex(stories.front());
    // 脚注、尾注、页眉页脚等也可能保存对正文编号的引用，从文档部件类型查找。
    ComPtr<IOpcPartEnumerator> all;
    check(parts->GetEnumerator(&all), "Enumerate immediate processing package parts");
    for (;;) {
        BOOL more{};
        check(all->MoveNext(&more), "Next document part");
        if (!more)
            break;
        ComPtr<IOpcPart> part;
        check(all->GetCurrent(&part), "Open document part");
        LPWSTR raw{};
        check(part->GetContentType(&raw), "Read document part type");
        const std::wstring type(raw);
        CoTaskMemFree(raw);
        if (type == L"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml" ||
            type == L"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml" ||
            type == L"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml" ||
            type == L"application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml" ||
            type == L"application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml") {
            stories.push_back({part, partXml(part.Get())});
            instantIndex(stories.back());
        }
    }
    if (exported)
        restrictExportNumbers(stories, *exported, result);
    instantEraseNumbers(stories, result, exported != nullptr);
}
} // namespace package_edit
