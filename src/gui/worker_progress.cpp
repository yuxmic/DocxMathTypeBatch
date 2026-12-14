// 阶段说明和计数单位集中在此，未知阶段仍按原始名称展示。
#include "worker_client.h"
#include "app_error.h"
#include <climits>
#include <istream>
#include <string_view>

namespace {
struct Phase {
    std::string_view code;
    const wchar_t* label;
};
constexpr Phase phases[] = {
    {"PREPARING", L"正在检查输入文档…"},
    {"OPENING", L"正在加载文档…"},
    {"SCANNING", L"正在识别文档公式…"},
    {"SCANNING_OBJECTS", L"正在识别已有 MathType…"},
    {"SOURCE_LOCATIONS", L"正在记录原文公式位置…"},
    {"INITIALIZING", L"正在准备公式样式…"},
    {"CONVERTING", L"正在转换公式…"},
    {"SNAPSHOT_STRUCTURE", L"正在记录文档结构…"},
    {"SNAPSHOT_OMML", L"正在记录原生公式内容…"},
    {"SNAPSHOT_BODY", L"正在记录正文内容…"},
    {"SNAPSHOT_OBJECTS", L"正在记录已有公式内容…"},
    {"NUMBERING", L"正在准备公式编号…"},
    {"NUMBER_CHECKPOINT", L"正在保存编号前恢复点…"},
    {"INSTANT_NATIVE", L"正在调用 MathType 编号工具…"},
    {"REBUILD_NUMBERS", L"正在处理行外公式编号…"},
    {"DOC_IMPORT", L"正在读取旧版 DOC…"},
    {"DOC_EXPORT", L"正在写回并核对旧版 DOC…"},
    {"VERIFYING", L"正在核对公式、残留原文和文档结构…"},
    {"SAVING", L"正在保存副本…"},
    {"REOPENING", L"正在重新打开并核验新公式…"},
    {"RESCANNING", L"正在检查保存后的正文…"},
    {"RESCANNING_OBJECTS", L"正在检查保存后的公式对象…"},
    {"CLOSING", L"正在关闭检查文档…"},
    {"CLOSING_WORK_COPY", L"正在关闭工作副本…"},
    {"EXITING_WORD", L"正在结束 Word 会话…"},
    {"PACKAGE_VERIFY", L"正在检查输出文件…"},
    {"PACKAGE_COMPARE", L"正在核对原文件及公式数据…"},
    {"PACKAGE_READ", L"正在读取文档及原生公式…"},
    {"PACKAGE_WRITE", L"正在写入转换文档…"},
    {"SOURCE_SNAPSHOT", L"正在读取原文件内容…"},
    {"SOURCE_COMPARE", L"正在确认原文件未被修改…"},
    {"COPYING_FILE", L"正在复制文档副本…"},
    {"LINK_SETTINGS", L"正在检查文档链接设置…"},
    {"RESTORE_LINKS", L"正在恢复文档链接…"},
    {"LINK_SETTINGS_WRITE", L"正在保存文档链接设置…"},
    {"LINK_SETTINGS_SERIALIZE", L"正在整理文档链接设置…"},
    {"PACKAGE_RELEASE", L"正在释放文档数据包…"},
    {"OPENING_PACKAGE", L"正在打开文档数据包…"},
    {"PACKAGE_RELATIONSHIPS", L"正在读取文档关联数据…"},
    {"PACKAGE_ENUMERATION", L"正在枚举文档部件…"},
    {"REPORT_BUILD", L"正在整理转换报告…"},
    {"REPORT_DETAILS", L"正在整理问题与提醒…"},
    {"REPORT_WRITE", L"正在写入转换报告…"},
    {"PUBLISHING", L"正在交付输出文件…"},
    {"PUBLISH_DOCUMENT", L"正在交付转换文档…"},
    {"PUBLISH_REPORT", L"正在交付转换报告…"},
    {"PUBLISH_PREVIEW", L"正在交付文档预览…"},
    {"RESULT_SUMMARY", L"正在汇总转换结果…"},
    {"COM_UNINITIALIZE", L"正在释放文档接口…"},
    {"WORKER_CLEANUP", L"正在清理工作副本…"},
    {"WORD_OPTIONS_RESTORE", L"正在恢复 Word 设置…"},
    {"WORD_COM_RELEASE", L"正在释放 Word 会话…"},
    {"LOAD_MATHTYPE", L"正在加载 MathType 接口…"},
    {"MATHTYPE_INITIALIZE", L"正在初始化 MathType…"},
    {"TERMINATING_MATHTYPE", L"正在结束 MathType 转换会话…"},
    {"RELEASE_MATHTYPE", L"正在释放 MathType 接口…"},
    {"WAITING_WORKER", L"正在等待后台任务退出…"},
    {"WAIT_WORKER_EXIT", L"正在等待后台任务退出…"},
    {"WAITING_WORD", L"正在等待 Word 退出…"},
    {"GUI_CONFIRM", L"正在确认输出交付…"},
    {"TASK_CLEANUP", L"正在清理任务临时文件…"},
    {"RESTORE_PREFERENCES", L"正在恢复任务设置…"},
    {"RECOVERY_MARKER_CLEANUP", L"正在清理设置恢复记录…"},
    {"VERIFY_BODY", L"正在核对正文内容…"},
    {"VERIFY_COUNTS", L"正在核对公式和文档数量…"},
    {"SAVED_STRUCTURE", L"正在核对保存后的文档结构…"},
    {"SAVED_NATIVE", L"正在读取保存后的公式内容…"},
    {"PAGINATING_SOURCE", L"正在计算原文页码…"},
    {"CONNECTING_MATHTYPE", L"正在连接 MathType…"},
    {"READING_PREFERENCES", L"正在读取公式样式设置…"},
    {"PREPARING_TEMPLATE", L"正在准备公式模板…"},
    {"FINALIZING_FORMULAS", L"公式转换已完成，正在整理后续处理…"},
    {"NUMBER_PREPARING", L"正在准备公式编号范围…"},
    {"NUMBER_RECOVERING", L"正在恢复编号前的文档…"},
    {"VERIFY_PREFERENCES", L"正在核对公式样式设置…"},
    {"EXPORTING_PREVIEW", L"正在导出文档预览…"},
    {"BODY_RECOVERING", L"正在重建文档副本并恢复原式…"},
    {"EXP_HEADER_REFERENCES", L"正在读取页眉页脚关联…"},
    {"EXP_ENUMERATING", L"正在枚举额外区域…"},
    {"EXP_SCANNING", L"正在识别额外区域公式…"},
    {"EXP_BODY_NATIVE", L"正在记录正文公式内容…"},
    {"EXP_LAYOUT_SNAPSHOT", L"正在记录额外区域版式…"},
    {"EXP_OPENING", L"正在打开额外区域工作副本…"},
    {"EXP_CLOSING", L"正在关闭额外区域检查文档…"},
    {"EXP_PACKAGE_VERIFY", L"正在核对额外区域文档数据…"},
    {"EXP_RECOVERING", L"正在恢复额外区域原文…"},
    {"EXP_REOPENING", L"正在重新打开额外区域文档…"},
    {"EXP_SAVING", L"正在保存额外区域转换结果…"},
    {"EXP_VERIFYING_BODY", L"正在核对额外区域之外的正文…"},
    {"SCAN_BOUNDARIES", L"正在读取文档区域边界…"},
    {"RESCAN_BOUNDARIES", L"正在读取文档区域边界…"},
    {"SCAN_TABLES", L"正在读取表格范围…"},
    {"RESCAN_TABLES", L"正在读取表格范围…"},
    {"SCAN_BOUNDARY_OBJECTS", L"正在读取对象边界…"},
    {"RESCAN_BOUNDARY_OBJECTS", L"正在读取对象边界…"},
    {"SCAN_OMML_BOUNDARIES", L"正在读取原生公式边界…"},
    {"RESCAN_OMML_BOUNDARIES", L"正在读取原生公式边界…"},
    {"SCAN_REVISIONS", L"正在检查修订范围…"},
    {"RESCAN_REVISIONS", L"正在检查修订范围…"},
    {"SCAN_CONTROLS", L"正在检查内容控件…"},
    {"RESCAN_CONTROLS", L"正在检查内容控件…"},
    {"SCAN_FIELDS", L"正在检查文档域…"},
    {"RESCAN_FIELDS", L"正在检查文档域…"},
    {"SCAN_FOOTNOTES", L"正在检查脚注…"},
    {"RESCAN_FOOTNOTES", L"正在检查脚注…"},
    {"SCAN_ENDNOTES", L"正在检查尾注…"},
    {"RESCAN_ENDNOTES", L"正在检查尾注…"},
    {"SCAN_OMML", L"正在识别 Word 原生公式…"},
    {"RESCAN_OMML", L"正在识别 Word 原生公式…"},
    {"SCAN_ORDERING", L"正在整理公式顺序…"},
    {"RESCAN_ORDERING", L"正在整理公式顺序…"},
    {"RESCAN_PARAGRAPHS", L"正在读取保存后的段落信息…"},
    {"FORMULA_SOURCE", L"正在读取当前公式…"},
    {"FORMULA_PREPARING", L"正在准备当前公式样式…"},
    {"FORMULA_STYLE", L"正在应用当前公式样式…"},
    {"FORMULA_INSERTING", L"正在转换当前公式…"},
    {"FORMULA_IMPORTING", L"正在转换当前公式…"},
    {"FORMULA_CLOSING", L"正在关闭当前公式对象…"},
    {"FORMULA_LAYOUT", L"正在调整当前公式排版…"},
    {"FORMULA_VERIFYING", L"正在核对当前公式…"},
    {"FORMULA_EXPORTING", L"正在导出当前公式…"},
    {"FORMULA_REPLACING", L"正在替换当前公式…"},
    {"FORMULA_RECOVERING", L"正在恢复当前公式原文…"},
    {"FORMULA_CHECKPOINT", L"正在保存当前公式恢复点…"},
};

enum class StageKind { Other, Saved, Scan, Formula };
struct Stage {
    std::string_view code;
    const wchar_t* label;
    const wchar_t* unit;
    StageKind kind{StageKind::Other};
};
constexpr Stage progressSteps[] = {
    {"INPUT_PARTS", L"正在检查输入文件", L"项"},
    {"SAVED_PARTS", L"正在检查输出文件", L"项", StageKind::Saved},
    {"SCAN_TEXT", L"正在识别公式", L"段", StageKind::Scan},
    {"RESCAN_TEXT", L"正在检查保存后的正文", L"段", StageKind::Saved},
    {"SCAN_OBJECTS", L"正在识别已有公式", L"个对象", StageKind::Scan},
    {"RESCAN_OBJECTS", L"正在检查保存后的公式对象", L"个对象", StageKind::Saved},
    {"SCAN_RANGES", L"正在核对识别范围", L"项", StageKind::Scan},
    {"RESCAN_RANGES", L"正在核对保留原文", L"项", StageKind::Saved},
    {"BIND_OBJECTS", L"正在核对公式位置", L"项"},
    {"SOURCE_POSITIONS", L"正在记录原文公式位置", L"项"},
    {"OMML_SNAPSHOT", L"正在记录原生公式内容", L"项"},
    {"BODY_SNAPSHOT", L"正在记录正文内容", L"段"},
    {"CONVERTING", L"正在处理公式", L"项", StageKind::Formula},
    {"PROCESS_FORMULAS", L"正在处理公式", L"项", StageKind::Formula},
    {"VERIFY_POSITIONS", L"正在核对保存后的公式位置", L"项", StageKind::Saved},
    {"VERIFY_ITEMS", L"正在核验转换结果", L"项", StageKind::Saved},
    {"NUMBER_EQUATIONS", L"正在添加公式编号", L"项"},
    {"NUMBER_UPDATES", L"正在更新公式编号", L"项"},
    {"NUMBER_REFERENCES", L"正在更新编号引用", L"项"},
    {"NUMBER_TEXT", L"正在核对编号后的正文", L"项"},
    {"SOURCE_SNAPSHOT", L"正在读取原文件内容", L"块"},
    {"SOURCE_COMPARE", L"正在确认原文件未被修改", L"块"},
    {"COPY_FILE", L"正在复制文档副本", L""},
    {"LINK_PARTS", L"正在处理文档链接", L"个部件"},
    {"RESTORE_LINK_PARTS", L"正在恢复文档链接", L"个部件"},
    {"INPUT_STYLES", L"正在读取文档样式", L"个部件"},
    {"REPORT_ITEMS", L"正在整理公式转换报告", L"条公式"},
    {"REPORT_DETAILS", L"正在整理问题与提醒", L"项"},
    {"REPORT_WRITE", L"正在写入转换报告", L"步"},
    {"REPORT_FLUSH", L"正在刷新报告文件", L"步"},
    {"REPORT_CLOSE", L"正在关闭报告文件", L"步"},
    {"PUBLISH_FILES", L"正在交付输出文件", L"个文件"},
    {"PUBLISH_DOCUMENT", L"正在交付转换文档", L"个文件"},
    {"PUBLISH_REPORT", L"正在交付转换报告", L"个文件"},
    {"PUBLISH_PREVIEW", L"正在交付文档预览", L"个文件"},
    {"TASK_CLEANUP", L"正在清理任务临时文件", L"个文件"},
    {"EXP_FORMULAS", L"正在转换额外区域公式", L"项", StageKind::Formula},
    {"TABLE_STRUCTURE", L"正在读取表格结构", L"个表格"},
    {"TABLE_CELLS", L"正在读取表格单元格", L"个单元格"},
    {"NATIVE_READBACK", L"正在回读公式实际内容", L"条公式"},
    {"PACKAGE_NATIVE", L"正在读取公式数据", L"个对象"},
    {"NUMBER_RANGES", L"正在读取编号范围", L"个域"},
    {"NUMBER_REFERENCE_SCAN", L"正在查找编号引用", L"个域"},
    {"FIELD_SNAPSHOT", L"正在记录文档域", L"个域"},
    {"EXP_TEXTBOXES", L"正在查找文本框", L"个对象"},
    {"EXP_HEADER_REFERENCES", L"正在读取页眉页脚关联", L"节"},
    {"EXP_TABLES", L"正在查找额外区域表格", L"个表格"},
    {"EXP_REGION_TABLES", L"正在查找额外区域表格", L"个表格"},
    {"EXP_HEADERS", L"正在读取页眉页脚", L"个页眉页脚"},
    {"EXP_NOTES", L"正在读取脚注尾注", L"条注释"},
    {"EXP_BOUNDARIES", L"正在读取额外区域边界", L"项"},
    {"EXP_FIELDS", L"正在检查额外区域文档域", L"个域"},
    {"EXP_OMML", L"正在识别额外区域原生公式", L"条公式"},
    {"EXP_OBJECTS", L"正在识别额外区域公式对象", L"个对象"},
    {"EXP_PARAGRAPH_BOUNDS", L"正在读取额外区域段落范围", L"段"},
    {"EXP_TEXT", L"正在识别额外区域正文", L"段"},
    {"EXP_CANDIDATES", L"正在核对额外区域公式范围", L"条公式"},
    {"EXP_BINDINGS", L"正在定位额外区域公式对象", L"个对象"},
    {"EXP_FIELDS_SNAPSHOT", L"正在记录额外区域文档域", L"个域"},
    {"EXP_NATIVE_SNAPSHOT", L"正在记录额外区域公式内容", L"条公式"},
    {"EXP_PRESENCE", L"正在核对保留的额外区域", L"个区域"},
    {"EXP_REGIONS", L"正在处理额外区域", L"个区域"},
    {"EXP_SNAPSHOTS", L"正在记录额外区域内容", L"个区域"},
    {"EXP_SOURCE_ITEMS", L"正在记录原件额外区域公式", L"条公式"},
    {"EXP_SOURCE_REGIONS", L"正在读取原件额外区域", L"个区域"},
    {"EXP_VERIFY_REGIONS", L"正在核验保存后的额外区域", L"个区域", StageKind::Saved},
    {"EXP_SAVED_PARTS", L"正在检查额外区域输出文件", L"个部件", StageKind::Saved},
    {"SCAN_TABLES", L"正在读取表格范围", L"个表格", StageKind::Scan},
    {"RESCAN_TABLES", L"正在读取保存后的表格范围", L"个表格", StageKind::Saved},
    {"SCAN_BOUNDARY_OBJECTS", L"正在读取对象边界", L"个对象", StageKind::Scan},
    {"RESCAN_BOUNDARY_OBJECTS", L"正在读取保存后的对象边界", L"个对象", StageKind::Saved},
    {"SCAN_OMML_BOUNDARIES", L"正在读取原生公式边界", L"条公式", StageKind::Scan},
    {"RESCAN_OMML_BOUNDARIES", L"正在读取保存后的原生公式边界", L"条公式", StageKind::Saved},
    {"SCAN_REVISIONS", L"正在检查修订范围", L"条修订", StageKind::Scan},
    {"RESCAN_REVISIONS", L"正在检查保存后的修订范围", L"条修订", StageKind::Saved},
    {"SCAN_CONTROLS", L"正在检查内容控件", L"个控件", StageKind::Scan},
    {"RESCAN_CONTROLS", L"正在检查保存后的内容控件", L"个控件", StageKind::Saved},
    {"SCAN_FIELDS", L"正在检查文档域", L"个域", StageKind::Scan},
    {"RESCAN_FIELDS", L"正在检查保存后的文档域", L"个域", StageKind::Saved},
    {"SCAN_FOOTNOTES", L"正在检查脚注", L"条脚注", StageKind::Scan},
    {"RESCAN_FOOTNOTES", L"正在检查保存后的脚注", L"条脚注", StageKind::Saved},
    {"SCAN_ENDNOTES", L"正在检查尾注", L"条尾注", StageKind::Scan},
    {"RESCAN_ENDNOTES", L"正在检查保存后的尾注", L"条尾注", StageKind::Saved},
    {"SCAN_OMML", L"正在识别 Word 原生公式", L"条公式", StageKind::Scan},
    {"RESCAN_OMML", L"正在核对保存后的原生公式", L"条公式", StageKind::Saved},
    {"RESCAN_PARAGRAPHS", L"正在读取保存后的段落信息", L"段", StageKind::Saved},
};
} // namespace
WorkerUpdate WorkerState::readPhase(std::istream& stream) {
    std::string phase;
    require(static_cast<bool>(stream >> phase), "Worker phase record");
    progressStage = phase;
    const bool formulaStep = phase.rfind("FORMULA_", 0) == 0;
    if (!formulaStep)
        processingFormulas = false;
    const wchar_t* label = nullptr;
    for (const auto& step : phases)
        if (step.code == phase) {
            label = step.label;
            break;
        }
    const auto description = label ? std::wstring(label) : L"正在执行后台步骤（" + fromUtf8(phase) + L"）…";
    lastStage = fromUtf8(phase) + L" · " + description;
    // 单式内部动作保留公式整体进度及错误上下文，由结果记录结束这条公式。
    if (formulaStep)
        return {WorkerEvent::Status,
                formulaConversionStage(phase)
                    ? formulaLabel(formulaProgress, formulaTotal)
                    : description + (formulaTotal ? L"  ·  已完成 " + std::to_wstring(formulaProgress) + L" / " +
                                                        std::to_wstring(formulaTotal)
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
    Stage step{stage, L"正在处理文档", L"项"};
    for (const auto& known : progressSteps)
        if (known.code == stage) {
            step = known;
            break;
        }
    if (step.kind == StageKind::Formula)
        processingFormulas = true;
    const auto* label = step.label;
    const auto* unit = step.unit;
    const auto counts = stage == "COPY_FILE" ? L" " + std::to_wstring(current) + L"%"
                                             : L" " + std::to_wstring(current) + L" / " + std::to_wstring(total);
    lastStage = fromUtf8(stage) + L" · " + label + counts;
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
