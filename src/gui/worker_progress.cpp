// 阶段说明和计数单位集中在此，未知阶段仍按原始名称展示。
#include "worker_client.h"
#include "app_error.h"
#include <climits>
#include <istream>
#include <string_view>

namespace {
struct Phase {
    std::string_view code;
    ui::Text label;
};
constexpr Phase phases[] = {
    {"PREPARING", {L"正在检查输入文档…", L"Checking input document…"}},
    {"OPENING", {L"正在加载文档…", L"Loading document…"}},
    {"SCANNING", {L"正在识别文档公式…", L"Finding equations…"}},
    {"SCANNING_OBJECTS", {L"正在识别已有 MathType…", L"Finding MathType objects…"}},
    {"SOURCE_LOCATIONS", {L"正在记录原文公式位置…", L"Recording source positions…"}},
    {"INITIALIZING", {L"正在准备公式样式…", L"Preparing equation styles…"}},
    {"CONVERTING", {L"正在转换公式…", L"Converting equations…"}},
    {"SNAPSHOT_STRUCTURE", {L"正在记录文档结构…", L"Recording document structure…"}},
    {"SNAPSHOT_OMML", {L"正在记录原生公式内容…", L"Recording Word equations…"}},
    {"SNAPSHOT_BODY", {L"正在记录正文内容…", L"Recording body text…"}},
    {"SNAPSHOT_OBJECTS", {L"正在记录已有公式内容…", L"Recording existing equations…"}},
    {"NUMBERING", {L"正在准备公式编号…", L"Preparing numbering…"}},
    {"NUMBER_CHECKPOINT", {L"正在保存编号前恢复点…", L"Saving checkpoint before numbering…"}},
    {"INSTANT_NATIVE", {L"正在调用 MathType 编号工具…", L"Calling MathType numbering tools…"}},
    {"REBUILD_NUMBERS", {L"正在处理行外公式编号…", L"Numbering display equations…"}},
    {"DOC_IMPORT", {L"正在读取旧版 DOC…", L"Reading legacy DOC…"}},
    {"DOC_EXPORT", {L"正在写回并核对旧版 DOC…", L"Writing and checking legacy DOC…"}},
    {"VERIFYING", {L"正在核对公式、残留原文和文档结构…", L"Checking equations, retained text and structure…"}},
    {"SAVING", {L"正在保存副本…", L"Saving copy…"}},
    {"REOPENING", {L"正在重新打开并核验新公式…", L"Reopening and checking new equations…"}},
    {"RESCANNING", {L"正在检查保存后的正文…", L"Checking saved body text…"}},
    {"RESCANNING_OBJECTS", {L"正在检查保存后的公式对象…", L"Checking saved equation objects…"}},
    {"CLOSING", {L"正在关闭检查文档…", L"Closing verification document…"}},
    {"CLOSING_WORK_COPY", {L"正在关闭工作副本…", L"Closing working copy…"}},
    {"EXITING_WORD", {L"正在结束 Word 会话…", L"Ending Word session…"}},
    {"PACKAGE_VERIFY", {L"正在检查输出文件…", L"Checking output file…"}},
    {"PACKAGE_COMPARE", {L"正在核对原文件及公式数据…", L"Checking source and equation data…"}},
    {"PACKAGE_READ", {L"正在读取文档及原生公式…", L"Reading document and Word equations…"}},
    {"PACKAGE_WRITE", {L"正在写入转换文档…", L"Writing converted document…"}},
    {"SOURCE_SNAPSHOT", {L"正在读取原文件内容…", L"Reading source…"}},
    {"SOURCE_COMPARE", {L"正在确认原文件未被修改…", L"Checking source for changes…"}},
    {"COPYING_FILE", {L"正在复制文档副本…", L"Copying document…"}},
    {"LINK_SETTINGS", {L"正在检查文档链接设置…", L"Checking link settings…"}},
    {"RESTORE_LINKS", {L"正在恢复文档链接…", L"Restoring document links…"}},
    {"LINK_SETTINGS_WRITE", {L"正在保存文档链接设置…", L"Saving link settings…"}},
    {"LINK_SETTINGS_SERIALIZE", {L"正在整理文档链接设置…", L"Updating link settings…"}},
    {"PACKAGE_RELEASE", {L"正在释放文档数据包…", L"Releasing document package…"}},
    {"OPENING_PACKAGE", {L"正在打开文档数据包…", L"Opening document package…"}},
    {"PACKAGE_RELATIONSHIPS", {L"正在读取文档关联数据…", L"Reading document relationships…"}},
    {"PACKAGE_ENUMERATION", {L"正在枚举文档部件…", L"Listing document parts…"}},
    {"REPORT_BUILD", {L"正在整理转换报告…", L"Preparing conversion report…"}},
    {"REPORT_DETAILS", {L"正在整理问题与提醒…", L"Collecting issues and warnings…"}},
    {"REPORT_WRITE", {L"正在写入转换报告…", L"Writing conversion report…"}},
    {"PUBLISHING", {L"正在交付输出文件…", L"Saving output files…"}},
    {"PUBLISH_DOCUMENT", {L"正在交付转换文档…", L"Saving converted document…"}},
    {"PUBLISH_REPORT", {L"正在交付转换报告…", L"Saving conversion report…"}},
    {"PUBLISH_PREVIEW", {L"正在交付文档预览…", L"Saving document preview…"}},
    {"RESULT_SUMMARY", {L"正在汇总转换结果…", L"Summarizing results…"}},
    {"COM_UNINITIALIZE", {L"正在释放文档接口…", L"Releasing document interfaces…"}},
    {"WORKER_CLEANUP", {L"正在清理工作副本…", L"Removing working copy…"}},
    {"WORD_OPTIONS_RESTORE", {L"正在恢复 Word 设置…", L"Restoring Word settings…"}},
    {"WORD_COM_RELEASE", {L"正在释放 Word 会话…", L"Releasing Word session…"}},
    {"LOAD_MATHTYPE", {L"正在加载 MathType 接口…", L"Loading MathType interface…"}},
    {"MATHTYPE_INITIALIZE", {L"正在初始化 MathType…", L"Initializing MathType…"}},
    {"TERMINATING_MATHTYPE", {L"正在结束 MathType 转换会话…", L"Ending MathType session…"}},
    {"RELEASE_MATHTYPE", {L"正在释放 MathType 接口…", L"Releasing MathType interface…"}},
    {"WAITING_WORKER", {L"正在等待后台任务退出…", L"Waiting for worker to exit…"}},
    {"WAIT_WORKER_EXIT", {L"正在等待后台任务退出…", L"Waiting for worker to exit…"}},
    {"WAITING_WORD", {L"正在等待 Word 退出…", L"Waiting for Word to exit…"}},
    {"GUI_CONFIRM", {L"正在确认输出交付…", L"Confirming output…"}},
    {"TASK_CLEANUP", {L"正在清理任务临时文件…", L"Cleaning up temporary files…"}},
    {"RESTORE_PREFERENCES", {L"正在恢复任务设置…", L"Restoring task settings…"}},
    {"RECOVERY_MARKER_CLEANUP", {L"正在清理设置恢复记录…", L"Clearing recovery records…"}},
    {"VERIFY_BODY", {L"正在核对正文内容…", L"Checking body text…"}},
    {"VERIFY_COUNTS", {L"正在核对公式和文档数量…", L"Checking equation and document counts…"}},
    {"SAVED_STRUCTURE", {L"正在核对保存后的文档结构…", L"Checking saved structure…"}},
    {"SAVED_NATIVE", {L"正在读取保存后的公式内容…", L"Reading saved equations…"}},
    {"PAGINATING_SOURCE", {L"正在计算原文页码…", L"Calculating source page numbers…"}},
    {"CONNECTING_MATHTYPE", {L"正在连接 MathType…", L"Connecting to MathType…"}},
    {"READING_PREFERENCES", {L"正在读取公式样式设置…", L"Reading equation preferences…"}},
    {"PREPARING_TEMPLATE", {L"正在准备公式模板…", L"Preparing equation template…"}},
    {"FINALIZING_FORMULAS", {L"公式转换已完成，正在整理后续处理…", L"Conversion complete. Finalizing…"}},
    {"NUMBER_PREPARING", {L"正在准备公式编号范围…", L"Preparing numbering ranges…"}},
    {"NUMBER_RECOVERING", {L"正在恢复编号前的文档…", L"Restoring document before numbering…"}},
    {"VERIFY_PREFERENCES", {L"正在核对公式样式设置…", L"Checking equation preferences…"}},
    {"EXPORTING_PREVIEW", {L"正在导出文档预览…", L"Exporting document preview…"}},
    {"BODY_RECOVERING", {L"正在重建文档副本并恢复原式…", L"Rebuilding copy and restoring equations…"}},
    {"EXP_HEADER_REFERENCES", {L"正在读取页眉页脚关联…", L"Reading header and footer links…"}},
    {"EXP_ENUMERATING", {L"正在枚举额外区域…", L"Listing additional locations…"}},
    {"EXP_SCANNING", {L"正在识别额外区域公式…", L"Finding equations in additional locations…"}},
    {"EXP_BODY_NATIVE", {L"正在记录正文公式内容…", L"Recording body equations…"}},
    {"EXP_LAYOUT_SNAPSHOT", {L"正在记录额外区域版式…", L"Recording layout in additional locations…"}},
    {"EXP_OPENING", {L"正在打开额外区域工作副本…", L"Opening copy for additional locations…"}},
    {"EXP_CLOSING", {L"正在关闭额外区域检查文档…", L"Closing verification copy…"}},
    {"EXP_PACKAGE_VERIFY", {L"正在核对额外区域文档数据…", L"Checking additional locations…"}},
    {"EXP_RECOVERING", {L"正在恢复额外区域原文…", L"Restoring text in additional locations…"}},
    {"EXP_REOPENING", {L"正在重新打开额外区域文档…", L"Reopening additional locations…"}},
    {"EXP_SAVING", {L"正在保存额外区域转换结果…", L"Saving results for additional locations…"}},
    {"EXP_VERIFYING_BODY", {L"正在核对额外区域之外的正文…", L"Verifying unchanged body text…"}},
    {"SCAN_BOUNDARIES", {L"正在读取文档区域边界…", L"Reading document boundaries…"}},
    {"RESCAN_BOUNDARIES", {L"正在读取文档区域边界…", L"Reading document boundaries…"}},
    {"SCAN_TABLES", {L"正在读取表格范围…", L"Reading table ranges…"}},
    {"RESCAN_TABLES", {L"正在读取表格范围…", L"Reading table ranges…"}},
    {"SCAN_BOUNDARY_OBJECTS", {L"正在读取对象边界…", L"Reading object boundaries…"}},
    {"RESCAN_BOUNDARY_OBJECTS", {L"正在读取对象边界…", L"Reading object boundaries…"}},
    {"SCAN_OMML_BOUNDARIES", {L"正在读取原生公式边界…", L"Reading Word equation boundaries…"}},
    {"RESCAN_OMML_BOUNDARIES", {L"正在读取原生公式边界…", L"Reading Word equation boundaries…"}},
    {"SCAN_REVISIONS", {L"正在检查修订范围…", L"Checking revisions…"}},
    {"RESCAN_REVISIONS", {L"正在检查修订范围…", L"Checking revisions…"}},
    {"SCAN_CONTROLS", {L"正在检查内容控件…", L"Checking content controls…"}},
    {"RESCAN_CONTROLS", {L"正在检查内容控件…", L"Checking content controls…"}},
    {"SCAN_FIELDS", {L"正在检查文档域…", L"Checking fields…"}},
    {"RESCAN_FIELDS", {L"正在检查文档域…", L"Checking fields…"}},
    {"SCAN_FOOTNOTES", {L"正在检查脚注…", L"Checking footnotes…"}},
    {"RESCAN_FOOTNOTES", {L"正在检查脚注…", L"Checking footnotes…"}},
    {"SCAN_ENDNOTES", {L"正在检查尾注…", L"Checking endnotes…"}},
    {"RESCAN_ENDNOTES", {L"正在检查尾注…", L"Checking endnotes…"}},
    {"SCAN_OMML", {L"正在识别 Word 原生公式…", L"Finding Word equations…"}},
    {"RESCAN_OMML", {L"正在识别 Word 原生公式…", L"Finding Word equations…"}},
    {"SCAN_ORDERING", {L"正在整理公式顺序…", L"Sorting equations…"}},
    {"RESCAN_ORDERING", {L"正在整理公式顺序…", L"Sorting equations…"}},
    {"RESCAN_PARAGRAPHS", {L"正在读取保存后的段落信息…", L"Reading saved paragraphs…"}},
    {"FORMULA_SOURCE", {L"正在读取当前公式…", L"Reading equation…"}},
    {"FORMULA_PREPARING", {L"正在准备当前公式样式…", L"Preparing equation style…"}},
    {"FORMULA_STYLE", {L"正在应用当前公式样式…", L"Applying equation style…"}},
    {"FORMULA_INSERTING", {L"正在转换当前公式…", L"Converting equation…"}},
    {"FORMULA_IMPORTING", {L"正在转换当前公式…", L"Converting equation…"}},
    {"FORMULA_CLOSING", {L"正在关闭当前公式对象…", L"Closing equation object…"}},
    {"FORMULA_LAYOUT", {L"正在调整当前公式排版…", L"Adjusting equation layout…"}},
    {"FORMULA_VERIFYING", {L"正在核对当前公式…", L"Checking equation…"}},
    {"FORMULA_EXPORTING", {L"正在导出当前公式…", L"Exporting equation…"}},
    {"FORMULA_REPLACING", {L"正在替换当前公式…", L"Replacing equation…"}},
    {"FORMULA_RECOVERING", {L"正在恢复当前公式原文…", L"Restoring original equation…"}},
    {"FORMULA_CHECKPOINT", {L"正在保存当前公式恢复点…", L"Saving equation checkpoint…"}},
};

enum class StageKind { Other, Saved, Scan, Formula };
struct Stage {
    std::string_view code;
    ui::Text label;
    ui::Text unit;
    StageKind kind{StageKind::Other};
};
constexpr Stage progressSteps[] = {
    {"INPUT_PARTS", {L"正在检查输入文件", L"Checking input file"}, {L"项", L"items"}},
    {"SAVED_PARTS", {L"正在检查输出文件", L"Checking output file"}, {L"项", L"items"}, StageKind::Saved},
    {"SCAN_TEXT", {L"正在识别公式", L"Finding equations"}, {L"段", L"paragraphs"}, StageKind::Scan},
    {"RESCAN_TEXT",
     {L"正在检查保存后的正文", L"Checking saved body text"},
     {L"段", L"paragraphs"},
     StageKind::Saved},
    {"SCAN_OBJECTS",
     {L"正在识别已有公式", L"Finding existing equations"},
     {L"个对象", L"objects"},
     StageKind::Scan},
    {"RESCAN_OBJECTS",
     {L"正在检查保存后的公式对象", L"Checking saved equation objects"},
     {L"个对象", L"objects"},
     StageKind::Saved},
    {"SCAN_RANGES", {L"正在核对识别范围", L"Checking detected ranges"}, {L"项", L"items"}, StageKind::Scan},
    {"RESCAN_RANGES", {L"正在核对保留原文", L"Checking retained text"}, {L"项", L"items"}, StageKind::Saved},
    {"BIND_OBJECTS", {L"正在核对公式位置", L"Checking equation positions"}, {L"项", L"items"}},
    {"SOURCE_POSITIONS", {L"正在记录原文公式位置", L"Recording source positions"}, {L"项", L"items"}},
    {"OMML_SNAPSHOT", {L"正在记录原生公式内容", L"Recording Word equations"}, {L"项", L"items"}},
    {"BODY_SNAPSHOT", {L"正在记录正文内容", L"Recording body text"}, {L"段", L"paragraphs"}},
    {"CONVERTING", {L"正在处理公式", L"Processing equations"}, {L"项", L"items"}, StageKind::Formula},
    {"PROCESS_FORMULAS", {L"正在处理公式", L"Processing equations"}, {L"项", L"items"}, StageKind::Formula},
    {"VERIFY_POSITIONS",
     {L"正在核对保存后的公式位置", L"Checking saved positions"},
     {L"项", L"items"},
     StageKind::Saved},
    {"VERIFY_ITEMS", {L"正在核验转换结果", L"Verifying results"}, {L"项", L"items"}, StageKind::Saved},
    {"NUMBER_EQUATIONS", {L"正在添加公式编号", L"Adding equation numbers"}, {L"项", L"items"}},
    {"NUMBER_UPDATES", {L"正在更新公式编号", L"Updating equation numbers"}, {L"项", L"items"}},
    {"NUMBER_REFERENCES", {L"正在更新编号引用", L"Updating cross-references"}, {L"项", L"items"}},
    {"NUMBER_TEXT", {L"正在核对编号后的正文", L"Checking numbered body text"}, {L"项", L"items"}},
    {"SOURCE_SNAPSHOT", {L"正在读取原文件内容", L"Reading source"}, {L"块", L"blocks"}},
    {"SOURCE_COMPARE", {L"正在确认原文件未被修改", L"Checking source for changes"}, {L"块", L"blocks"}},
    {"COPY_FILE", {L"正在复制文档副本", L"Copying document"}, {L"", L""}},
    {"LINK_PARTS", {L"正在处理文档链接", L"Processing document links"}, {L"个部件", L"parts"}},
    {"RESTORE_LINK_PARTS", {L"正在恢复文档链接", L"Restoring document links"}, {L"个部件", L"parts"}},
    {"INPUT_STYLES", {L"正在读取文档样式", L"Reading styles"}, {L"个部件", L"parts"}},
    {"REPORT_ITEMS", {L"正在整理公式转换报告", L"Preparing equation report"}, {L"条公式", L"equations"}},
    {"REPORT_DETAILS", {L"正在整理问题与提醒", L"Collecting issues and warnings"}, {L"项", L"items"}},
    {"REPORT_WRITE", {L"正在写入转换报告", L"Writing conversion report"}, {L"步", L"steps"}},
    {"REPORT_FLUSH", {L"正在刷新报告文件", L"Flushing report"}, {L"步", L"steps"}},
    {"REPORT_CLOSE", {L"正在关闭报告文件", L"Closing report"}, {L"步", L"steps"}},
    {"PUBLISH_FILES", {L"正在交付输出文件", L"Saving output files"}, {L"个文件", L"files"}},
    {"PUBLISH_DOCUMENT", {L"正在交付转换文档", L"Saving converted document"}, {L"个文件", L"files"}},
    {"PUBLISH_REPORT", {L"正在交付转换报告", L"Saving conversion report"}, {L"个文件", L"files"}},
    {"PUBLISH_PREVIEW", {L"正在交付文档预览", L"Saving document preview"}, {L"个文件", L"files"}},
    {"TASK_CLEANUP", {L"正在清理任务临时文件", L"Cleaning up temporary files"}, {L"个文件", L"files"}},
    {"EXP_FORMULAS",
     {L"正在转换额外区域公式", L"Converting equations in additional locations"},
     {L"项", L"items"},
     StageKind::Formula},
    {"TABLE_STRUCTURE", {L"正在读取表格结构", L"Reading table structure"}, {L"个表格", L"tables"}},
    {"TABLE_CELLS", {L"正在读取表格单元格", L"Reading table cells"}, {L"个单元格", L"cells"}},
    {"NATIVE_READBACK", {L"正在回读公式实际内容", L"Reading back converted equations"}, {L"条公式", L"equations"}},
    {"PACKAGE_NATIVE", {L"正在读取公式数据", L"Reading equation data"}, {L"个对象", L"objects"}},
    {"NUMBER_RANGES", {L"正在读取编号范围", L"Reading numbering ranges"}, {L"个域", L"fields"}},
    {"NUMBER_REFERENCE_SCAN", {L"正在查找编号引用", L"Finding cross-references"}, {L"个域", L"fields"}},
    {"FIELD_SNAPSHOT", {L"正在记录文档域", L"Recording document fields"}, {L"个域", L"fields"}},
    {"EXP_TEXTBOXES", {L"正在查找文本框", L"Finding text boxes"}, {L"个对象", L"objects"}},
    {"EXP_HEADER_REFERENCES", {L"正在读取页眉页脚关联", L"Reading header and footer links"}, {L"节", L"sections"}},
    {"EXP_TABLES", {L"正在查找额外区域表格", L"Finding tables in additional locations"}, {L"个表格", L"tables"}},
    {"EXP_REGION_TABLES",
     {L"正在查找额外区域表格", L"Finding tables in additional locations"},
     {L"个表格", L"tables"}},
    {"EXP_HEADERS", {L"正在读取页眉页脚", L"Reading headers and footers"}, {L"个页眉页脚", L"headers/footers"}},
    {"EXP_NOTES", {L"正在读取脚注尾注", L"Reading footnotes and endnotes"}, {L"条注释", L"notes"}},
    {"EXP_BOUNDARIES", {L"正在读取额外区域边界", L"Reading additional boundaries"}, {L"项", L"items"}},
    {"EXP_FIELDS", {L"正在检查额外区域文档域", L"Checking additional fields"}, {L"个域", L"fields"}},
    {"EXP_OMML",
     {L"正在识别额外区域原生公式", L"Finding Word equations in additional locations"},
     {L"条公式", L"equations"}},
    {"EXP_OBJECTS", {L"正在识别额外区域公式对象", L"Finding additional equation objects"}, {L"个对象", L"objects"}},
    {"EXP_PARAGRAPH_BOUNDS",
     {L"正在读取额外区域段落范围", L"Reading additional paragraph ranges"},
     {L"段", L"paragraphs"}},
    {"EXP_TEXT", {L"正在识别额外区域正文", L"Scanning text in additional locations"}, {L"段", L"paragraphs"}},
    {"EXP_CANDIDATES",
     {L"正在核对额外区域公式范围", L"Checking additional equation ranges"},
     {L"条公式", L"equations"}},
    {"EXP_BINDINGS",
     {L"正在定位额外区域公式对象", L"Locating additional equation objects"},
     {L"个对象", L"objects"}},
    {"EXP_FIELDS_SNAPSHOT", {L"正在记录额外区域文档域", L"Recording additional fields"}, {L"个域", L"fields"}},
    {"EXP_NATIVE_SNAPSHOT",
     {L"正在记录额外区域公式内容", L"Recording additional equations"},
     {L"条公式", L"equations"}},
    {"EXP_PRESENCE", {L"正在核对保留的额外区域", L"Checking retained locations"}, {L"个区域", L"locations"}},
    {"EXP_REGIONS", {L"正在处理额外区域", L"Processing additional locations"}, {L"个区域", L"locations"}},
    {"EXP_SNAPSHOTS", {L"正在记录额外区域内容", L"Recording additional content"}, {L"个区域", L"locations"}},
    {"EXP_SOURCE_ITEMS",
     {L"正在记录原件额外区域公式", L"Recording additional source equations"},
     {L"条公式", L"equations"}},
    {"EXP_SOURCE_REGIONS",
     {L"正在读取原件额外区域", L"Reading additional source locations"},
     {L"个区域", L"locations"}},
    {"EXP_VERIFY_REGIONS",
     {L"正在核验保存后的额外区域", L"Verifying saved locations"},
     {L"个区域", L"locations"},
     StageKind::Saved},
    {"EXP_SAVED_PARTS",
     {L"正在检查额外区域输出文件", L"Checking additional output"},
     {L"个部件", L"parts"},
     StageKind::Saved},
    {"SCAN_TABLES", {L"正在读取表格范围", L"Reading table ranges"}, {L"个表格", L"tables"}, StageKind::Scan},
    {"RESCAN_TABLES",
     {L"正在读取保存后的表格范围", L"Reading saved table ranges"},
     {L"个表格", L"tables"},
     StageKind::Saved},
    {"SCAN_BOUNDARY_OBJECTS",
     {L"正在读取对象边界", L"Reading object boundaries"},
     {L"个对象", L"objects"},
     StageKind::Scan},
    {"RESCAN_BOUNDARY_OBJECTS",
     {L"正在读取保存后的对象边界", L"Reading saved object boundaries"},
     {L"个对象", L"objects"},
     StageKind::Saved},
    {"SCAN_OMML_BOUNDARIES",
     {L"正在读取原生公式边界", L"Reading Word equation boundaries"},
     {L"条公式", L"equations"},
     StageKind::Scan},
    {"RESCAN_OMML_BOUNDARIES",
     {L"正在读取保存后的原生公式边界", L"Reading saved Word equation boundaries"},
     {L"条公式", L"equations"},
     StageKind::Saved},
    {"SCAN_REVISIONS", {L"正在检查修订范围", L"Checking revisions"}, {L"条修订", L"revisions"}, StageKind::Scan},
    {"RESCAN_REVISIONS",
     {L"正在检查保存后的修订范围", L"Checking saved revisions"},
     {L"条修订", L"revisions"},
     StageKind::Saved},
    {"SCAN_CONTROLS",
     {L"正在检查内容控件", L"Checking content controls"},
     {L"个控件", L"controls"},
     StageKind::Scan},
    {"RESCAN_CONTROLS",
     {L"正在检查保存后的内容控件", L"Checking saved content controls"},
     {L"个控件", L"controls"},
     StageKind::Saved},
    {"SCAN_FIELDS", {L"正在检查文档域", L"Checking fields"}, {L"个域", L"fields"}, StageKind::Scan},
    {"RESCAN_FIELDS",
     {L"正在检查保存后的文档域", L"Checking saved fields"},
     {L"个域", L"fields"},
     StageKind::Saved},
    {"SCAN_FOOTNOTES", {L"正在检查脚注", L"Checking footnotes"}, {L"条脚注", L"footnotes"}, StageKind::Scan},
    {"RESCAN_FOOTNOTES",
     {L"正在检查保存后的脚注", L"Checking saved footnotes"},
     {L"条脚注", L"footnotes"},
     StageKind::Saved},
    {"SCAN_ENDNOTES", {L"正在检查尾注", L"Checking endnotes"}, {L"条尾注", L"endnotes"}, StageKind::Scan},
    {"RESCAN_ENDNOTES",
     {L"正在检查保存后的尾注", L"Checking saved endnotes"},
     {L"条尾注", L"endnotes"},
     StageKind::Saved},
    {"SCAN_OMML",
     {L"正在识别 Word 原生公式", L"Finding Word equations"},
     {L"条公式", L"equations"},
     StageKind::Scan},
    {"RESCAN_OMML",
     {L"正在核对保存后的原生公式", L"Checking saved Word equations"},
     {L"条公式", L"equations"},
     StageKind::Saved},
    {"RESCAN_PARAGRAPHS",
     {L"正在读取保存后的段落信息", L"Reading saved paragraphs"},
     {L"段", L"paragraphs"},
     StageKind::Saved},
};
} // namespace
WorkerUpdate WorkerState::readPhase(std::istream& stream) {
    std::string phase;
    require(static_cast<bool>(stream >> phase), "Worker phase record");
    progressStage = phase;
    const bool formulaStep = phase.rfind("FORMULA_", 0) == 0;
    if (!formulaStep)
        processingFormulas = false;
    ui::Text label{};
    for (const auto& step : phases)
        if (step.code == phase) {
            label = step.label;
            break;
        }
    lastStage = {label, fromUtf8(phase)};
    const auto description = lastStage.description();
    // 单式内部动作保留公式整体进度及错误上下文，由结果记录结束这条公式。
    if (formulaStep)
        return {WorkerEvent::Status, formulaConversionStage(phase)
                                         ? formulaLabel(formulaProgress, formulaTotal)
                                         : description + (formulaTotal ? ui::tr(L"  ·  已完成 ", L"  ·  Done ") +
                                                                             std::to_wstring(formulaProgress) +
                                                                             L" / " + std::to_wstring(formulaTotal)
                                                                       : L"")};
    if (phase == "CONVERTING") {
        formulaProgress = 0;
        formulaTotal = targets;
    }
    return {WorkerEvent::Phase,
            phase == "CONVERTING" ? formulaLabel(formulaProgress, formulaTotal) : description,
            0,
            targets,
            phase != "CONVERTING" || !targets,
            phase.rfind("SCAN_", 0) == 0,
            phase.rfind("RESCAN_", 0) == 0,
            phase == "REOPENING" || phase == "EXP_REOPENING"};
}

WorkerUpdate WorkerState::readProgress(std::istream& stream) {
    std::string stage;
    size_t current{}, total{};
    require(static_cast<bool>(stream >> stage >> current >> total) && total > 0 && current <= total &&
                total <= INT_MAX,
            "Stage progress record");
    progressStage = stage;
    if (stage == "CONVERTING" || stage == "PROCESS_FORMULAS" || stage == "EXP_FORMULAS") {
        formulaProgress = current;
        formulaTotal = total;
    }
    // 新进度阶段属于展示信息，不能把已经成功的转换判成失败。
    Stage step{stage, {L"正在处理文档", L"Processing document"}, {L"项", L"items"}};
    for (const auto& known : progressSteps)
        if (known.code == stage) {
            step = known;
            break;
        }
    if (step.kind == StageKind::Formula)
        processingFormulas = true;
    const auto* label = step.label.get();
    const auto* unit = step.unit.get();
    const auto counts = stage == "COPY_FILE" ? L" " + std::to_wstring(current) + L"%"
                                             : L" " + std::to_wstring(current) + L" / " + std::to_wstring(total);
    lastStage = {step.label, fromUtf8(stage), counts};
    return {WorkerEvent::Progress,
            formulaConversionStage(stage)
                ? formulaLabel(formulaProgress, formulaTotal)
                : std::wstring(label) + counts + (*unit ? L" " + std::wstring(unit) : L""),
            current,
            total,
            false,
            step.kind == StageKind::Scan,
            step.kind == StageKind::Saved};
}
