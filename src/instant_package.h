// 编号模块的文档域索引、书签和章节计数。界面和 Skill 只通过 instant_options.h 请求处理。
#pragma once
#include "ultra_source.h"
#include "instant_options.h"
#include "numbering_rules.h"
#include "package_layout.h"
#include <sstream>
#include <array>
namespace package_edit {
struct InstantField {
    ComPtr<IXMLDOMNode> first, last, separator;
    std::wstring code;
    size_t begin{}, end{};
    bool simple{}, preserveStep{};
};
struct InstantBookmark {
    std::wstring name;
    size_t begin{}, end{};
    ComPtr<IXMLDOMNode> first, last;
};
struct InstantStory {
    ComPtr<IOpcPart> part;
    ComPtr<IXMLDOMDocument2> document;
    std::vector<InstantField> fields;
    std::vector<InstantBookmark> bookmarks;
    bool changed{};
};

inline constexpr const wchar_t* instantObject =
    L"w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4' and @Type='Embed'] | "
    L"w:fldSimple/w:r/w:object/o:OLEObject[@ProgID='Equation.DSMT4' and @Type='Embed']";
struct InstantEquation {
    ComPtr<IXMLDOMNode> first, last;
    std::vector<ComPtr<IXMLDOMNode>> prefix, suffix;
    std::wstring before, after;
};
struct InstantCounters {
    long chapter{}, section{}, equation{};
};
using NumberBookmarks = std::map<std::wstring, std::wstring>;
// 书签在原编号内部时，只迁移恰好包住一个可见 SEQ 子域的书签。
// 跨域、只覆盖部分文字或新格式没有对应分量时，整行保留，避免改变 REF 含义。
struct ComponentBookmark {
    ComPtr<IXMLDOMNode> start, end;
    size_t slot{};
};
void instantIndex(InstantStory& story, IXMLDOMNode* paragraph = nullptr);
std::pair<std::wstring, std::wstring> instantInstruction(const std::wstring& code);
bool instantNumber(const InstantField& field);
bool instantNumberingField(const InstantField& field);
bool instantReset(const InstantField& field);
bool instantEquationStep(const InstantField& field);
bool instantMarker(IXMLDOMNode* node);
void instantRemove(IXMLDOMNode* node);
ComPtr<IXMLDOMNode> instantBoundary(IXMLDOMNode* marker);
ComPtr<IXMLDOMNode> instantSibling(IXMLDOMNode* node, bool before = false);
std::vector<ComPtr<IXMLDOMNode>> instantFieldNodes(const InstantField& field);
void instantRemoveNumber(const InstantField& field, bool removeTab = true, bool exported = false);
void instantFreezeReference(const InstantField& field);
bool isMathEmbed(const std::wstring& code);
bool singleSimpleEmbed(IXMLDOMNode* field);
InstantEquation instantEquation(IXMLDOMNode* paragraph,
                                const InstantStory& story,
                                const std::vector<ComPtr<IXMLDOMNode>>& excluded = {});
void instantClearTail(IXMLDOMNode* paragraph, size_t offset);
void instantManuals(InstantStory& story, InstantResult& result);
bool instantAdjacentMark(IXMLDOMNode* boundary, IXMLDOMNode* mark, bool before);
std::wstring bookmarkKey(std::wstring name);
void restrictExportNumbers(std::vector<InstantStory>& stories,
                           const ExportedFormulas& exported,
                           InstantResult& result);
void instantEraseNumbers(std::vector<InstantStory>& stories, InstantResult& result, bool forExport = false);
bool instantAddNumbers(InstantStory& main,
                       const EquationNumbering& settings,
                       InstantResult& result,
                       IXMLDOMDocument2* styles = nullptr);
long instantSectionWidth(IXMLDOMNode* section);
bool instantChapterField(const InstantField& field);
unsigned instantChapterCounters(const InstantStory& story,
                                const InstantField& outer,
                                InstantCounters& counters,
                                unsigned* resets = nullptr);
void rebuildHeadingBreaks(IXMLDOMDocument2* document,
                          IXMLDOMDocument2* styles,
                          IXMLDOMDocument2* numbering,
                          const EquationNumbering& settings,
                          InstantResult& result);
bool ensureHidden(IXMLDOMDocument2* document, IXMLDOMNode* owner, bool style = false);
void updateBodyNumberReferences(const std::vector<InstantField>& references,
                                const NumberBookmarks& numbers,
                                InstantResult& result);
bool mapComponentBookmarks(const InstantStory& local,
                           const std::vector<ComPtr<IXMLDOMNode>>& removed,
                           const std::vector<std::pair<wchar_t, wchar_t>>& components,
                           std::vector<ComponentBookmark>& mapped);
std::wstring retainedNumberText(const InstantStory& story, const InstantField& outer);
bool rebuildRightNumbers(IXMLDOMDocument2* document,
                         InstantResult& result,
                         const EquationNumbering& settings = {},
                         IXMLDOMDocument2* styles = nullptr);
long numberWidth(IXMLDOMDocument2* document);
std::wstring fieldXmlText(const std::wstring& value);
void number(IXMLDOMDocument2* document,
            IXMLDOMNode* p,
            size_t value,
            const EquationNumbering& settings = {},
            std::vector<std::pair<wchar_t, wchar_t>>* components = nullptr);
void numberProperties(IOpcFactory* factory,
                      IOpcPackage* package,
                      IOpcPartSet* parts,
                      const std::wstring& key,
                      const EquationNumbering& settings = {});
void erasePackageNumbers(IOpcPartSet* parts,
                         std::vector<InstantStory>& stories,
                         InstantResult& result,
                         const ExportedFormulas* exported);
} // namespace package_edit
