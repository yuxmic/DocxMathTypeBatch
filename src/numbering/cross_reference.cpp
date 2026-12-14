// 更新已有 REF、迁移局部书签，并在明确要求时关联唯一匹配的正文手打引用。
#include "instant_package.h"
#include "number_references.h"
namespace package_edit {
void updateBodyNumberReferences(const std::vector<InstantField>& references,
                                const NumberBookmarks& numbers,
                                InstantResult& result) {
    if (numbers.empty())
        return;
    for (const auto& field : references) {
        const auto name = instantInstruction(field.code).second;
        if (!field.simple && !field.separator)
            continue;
        auto value = numbers.find(bookmarkKey(name));
        if (value == numbers.end())
            continue;
        const auto locked = attribute(field.first.Get(), L"w:fldLock");
        if (locked == L"1" || locked == L"true" || locked == L"on")
            continue;
        // 只同步返回书签文字的 REF。位置、段号等开关由 Word 按原域代码计算。
        std::wistringstream words(field.code);
        std::wstring word;
        words >> word >> word;
        bool textResult = true;
        while (words >> word) {
            if (word == L"\\h")
                continue;
            if (word == L"\\*" && words >> word &&
                (!_wcsicmp(word.c_str(), L"MERGEFORMAT") || !_wcsicmp(word.c_str(), L"CHARFORMAT")))
                continue;
            textResult = false;
            break;
        }
        if (!textResult)
            continue;
        std::vector<ComPtr<IXMLDOMNode>> runs;
        if (field.simple)
            runs = nodes(field.first.Get(), L"*");
        else {
            auto separator = ultraParent(field.separator.Get()), end = ultraParent(field.last.Get());
            if (!select(separator.Get(), L"self::w:r[count(*[not(self::w:rPr)])=1]") ||
                !select(end.Get(), L"self::w:r[count(*[not(self::w:rPr)])=1]"))
                continue;
            for (auto next = instantSibling(separator.Get()); next && !ultraSame(next.Get(), end.Get());
                 next = instantSibling(next.Get()))
                runs.push_back(next);
        }
        std::vector<ComPtr<IXMLDOMNode>> texts;
        for (const auto& run : runs) {
            if (!select(run.Get(), L"self::w:r[not(*[not(self::w:rPr or self::w:t)])]")) {
                texts.clear();
                break;
            }
            for (const auto& node : nodes(run.Get(), L"w:t"))
                texts.push_back(node);
        }
        if (texts.empty())
            continue;
        std::wstring cached;
        for (const auto& node : texts)
            cached += nodeText(node.Get());
        if (cached == value->second)
            continue;
        ultraText(texts.front().Get(), value->second);
        for (size_t i = 1; i < texts.size(); ++i)
            ultraText(texts[i].Get(), L"");
        ++result.references;
    }
}

bool mapComponentBookmarks(const InstantStory& local,
                           const std::vector<ComPtr<IXMLDOMNode>>& removed,
                           const std::vector<std::pair<wchar_t, wchar_t>>& components,
                           std::vector<ComponentBookmark>& mapped) {
    size_t ends{};
    for (const auto& mark : removed) {
        if (select(mark.Get(), L"self::w:bookmarkEnd"))
            ++ends;
        if (!select(mark.Get(), L"self::w:bookmarkStart"))
            continue;
        const auto id = attribute(mark.Get(), L"w:id");
        const auto end = std::find_if(removed.begin(), removed.end(), [&](const auto& node) {
            return select(node.Get(), L"self::w:bookmarkEnd") && attribute(node.Get(), L"w:id") == id;
        });
        if (end == removed.end())
            return false;
        bool found{};
        for (const auto& field : local.fields) {
            const auto [cmd, name] = instantInstruction(field.code);
            if (cmd != L"SEQ" || !field.last || field.code.find(L"\\c") == std::wstring::npos)
                continue;
            const auto first = field.simple ? field.first : ultraParent(field.first.Get());
            const auto last = field.simple ? field.last : ultraParent(field.last.Get());
            if (!instantAdjacentMark(first.Get(), mark.Get(), true) ||
                !instantAdjacentMark(last.Get(), end->Get(), false))
                continue;
            const auto key = name == L"MTEqn" ? L'E' : name == L"MTChap" ? L'C' : name == L"MTSec" ? L'S' : L'?';
            for (size_t i = 0; i < components.size(); ++i)
                if (components[i].first == key) {
                    if (found)
                        return false;
                    mapped.push_back({mark, *end, i});
                    found = true;
                }
        }
        if (!found)
            return false;
    }
    return mapped.size() == ends;
}

std::wstring trimNumberText(const std::wstring& text) {
    constexpr auto spaces = L" \t\r\n\u00a0\u3000";
    const auto start = text.find_first_not_of(spaces);
    return start == text.npos ? L"" : text.substr(start, text.find_last_not_of(spaces) - start + 1);
}

void linkTextReferences(IXMLDOMDocument2* document,
                        const std::vector<ComPtr<IXMLDOMNode>>& paragraphs,
                        std::map<std::wstring, NumberReferenceTarget>& targets,
                        InstantResult& result) {
    auto& review = *result.review;
    std::set<std::wstring> used;
    long id{};
    for (const auto& mark : nodes(document, L"//w:bookmarkStart")) {
        id = std::max(id, _wtol(attribute(mark.Get(), L"w:id").c_str()));
        used.insert(bookmarkKey(attribute(mark.Get(), L"w:name")));
    }
    auto ensureBookmark = [&](NumberReferenceTarget& target) {
        if (!target.bookmark.empty())
            return;
        do {
            require(id < LONG_MAX, "No available equation bookmark ID");
            target.bookmark = L"MTEquationRef" + std::to_wstring(++id);
        } while (!used.insert(bookmarkKey(target.bookmark)).second);
        auto start = importXml(document, L"<w:bookmarkStart w:id='" + std::to_wstring(id) + L"' w:name='" +
                                             target.bookmark + L"'/>");
        auto end = importXml(document, L"<w:bookmarkEnd w:id='" + std::to_wstring(id) + L"'/>");
        check(ultraParent(target.first.Get())->insertBefore(start.Get(), Value(target.first.Get()).v, nullptr),
              "Add equation reference bookmark");
        ultraAfter(target.last.Get(), end.Get());
    };
    long fieldDepth{};
    for (const auto& p : paragraphs) {
        taskPulse();
        require(!taskCancelled(), "TASK_CANCELLED");
        const auto fields = nodes(p.Get(), L"w:r/w:fldChar");
        const bool inside = fieldDepth > 0;
        for (const auto& field : fields) {
            const auto kind = attribute(field.Get(), L"w:fldCharType");
            if (kind == L"begin")
                ++fieldDepth;
            if (kind == L"end" && fieldDepth)
                --fieldDepth;
        }
        if (inside || !fields.empty() ||
            select(p.Get(), L"w:bookmarkStart|w:bookmarkEnd|w:fldSimple|w:ins|w:del|w:sdt"))
            continue;
        std::wstring preceding;
        for (const auto& run : nodes(p.Get(), L"*[not(self::w:pPr or self::w:proofErr)]")) {
            auto text = select(run.Get(), L"self::w:r[count(w:t)=1 and not(*[not(self::w:rPr or self::w:t)])]/w:t");
            if (!text) {
                preceding.clear();
                continue;
            }
            const auto s = nodeText(text.Get());
            auto put = [&](IXMLDOMNode* node) {
                check(p->insertBefore(node, Value(run.Get()).v, nullptr), "Insert reference text");
            };
            auto part = [&](const std::wstring& value) {
                auto copy = ultraClone(run.Get());
                ultraText(select(copy.Get(), L"w:t").Get(), value);
                return copy;
            };
            size_t copied{};
            for (size_t pos = s.find_first_of(L"(（"); pos != s.npos; pos = s.find_first_of(L"(（", pos + 1)) {
                auto prefix = trimNumberText(preceding + s.substr(0, pos));
                if (prefix.empty() || prefix.back() != L'式')
                    continue;
                if (prefix.size() > 1 && std::wstring_view(L"方模形格样").find(prefix[prefix.size() - 2]) != s.npos)
                    continue;
                const auto end = s.find_first_of(L")）", pos + 1);
                if (end == s.npos || end - pos > 40)
                    continue;
                const auto before = s.substr(pos, end - pos + 1);
                if (!manualEquationNumber(L" " + before))
                    continue;
                auto found = targets.find(before);
                if (found == targets.end() || !found->second.first) {
                    ++review.unlinked;
                    continue;
                }
                auto& target = found->second;
                ensureBookmark(target);
                if (copied < pos)
                    put(part(s.substr(copied, pos - copied)).Get());
                auto field = importXml(document, L"<w:fldSimple w:instr=' REF " + target.bookmark + L" \\h '/>");
                append(field.Get(), part(target.after).Get());
                put(field.Get());
                copied = end + 1;
                pos = end;
                ++review.linked;
                ++result.references;
            }
            if (copied) {
                if (copied < s.size())
                    ultraText(text.Get(), s.substr(copied));
                else
                    instantRemove(run.Get());
            }
            preceding += s;
            if (preceding.size() > 12)
                preceding.erase(0, preceding.size() - 12);
        }
    }
}
} // namespace package_edit
