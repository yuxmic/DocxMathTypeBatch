// 将工作进程的错误码转换为可操作的提示。
#include "worker_client.h"
#include <algorithm>

static std::wstring reasonText(const std::wstring& reason) {
    if (reason == L"EMPTY")
        return L"公式为空";
    if (reason == L"UNBALANCED_BRACES")
        return L"花括号未配对";
    if (reason == L"UNBALANCED_ENVIRONMENTS")
        return L"LaTeX 环境未配对，请检查 begin/end 的名称和顺序";
    if (reason == L"UNMATCHED_OPEN")
        return L"缺少结束定界符或遇到结构边界";
    if (reason == L"AMBIGUOUS_CURRENCY")
        return L"美元符号后有疑似金额，已保留原文。";
    if (reason == L"UNMATCHED_CLOSE")
        return L"缺少起始定界符";
    if (reason == L"MIXED_DELIMITERS")
        return L"定界符混用";
    if (reason == L"AMBIGUOUS_DOLLARS")
        return L"连续美元符含义不明确";
    if (reason == L"UNSAFE_MISSING_DELIMITER")
        return L"公式缺少起始反斜杠，且不满足安全补全条件，请补齐定界符";
    if (reason == L"UNSUPPORTED_LINE_BREAK")
        return L"公式内含换行，原文保留";
    if (reason == L"UNSUPPORTED_NON_ASCII_TEX")
        return L"公式内容含非 ASCII 字符，原文保留";
    if (reason == L"UNPARSED_TEX_COMMAND")
        return L"MathType 未解析公式命令，已保留原式。请改用支持的命令";
    if (reason == L"IMPORTED_STRUCTURE_MISSING")
        return L"回读时未找到原式的分式、根式、矩阵或上下标结构，已保留原式";
    if (reason == L"UNSUPPORTED_TEX_MATHML_COMPATIBILITY")
        return L"MathType 无法完整保留该公式的符号或间距，原公式保留";
    if (reason == L"OMML_UNSUPPORTED_STRETCHY_BRACKET" || reason == L"UNSUPPORTED_TEX_BRACKET_WIDTH")
        return L"MathType 无法保留覆盖整组的括号，原公式保留";
    if (reason == L"OMML_UNSUPPORTED_STRETCHY_HARPOON" || reason == L"UNSUPPORTED_TEX_HARPOON_WIDTH")
        return L"MathType 无法保留覆盖整组的左鱼叉，原公式保留";
    if (reason == L"UNSUPPORTED_TEX_ARC_OPTIONS")
        return L"MathType 无法保留上弧的自定义宽度，原公式保留";
    if (reason == L"OMML_UNSUPPORTED_INVISIBLE_OPERATOR")
        return L"MathType 无法保留公式中的不可见运算符，原公式保留";
    if (reason == L"OMML_UNSUPPORTED_JOINING_CONTROL")
        return L"公式包含可能影响字符连写的控制符，原公式保留";
    if (reason == L"OMML_UNSUPPORTED_TAB_STOP")
        return L"公式包含依赖 Word 制表位的 Tab，原公式保留";
    if (reason == L"OMML_UNSUPPORTED_OGHAM_SPACE")
        return L"MathType 无法保留欧甘空格的可见字形，原公式保留";
    if (reason == L"STOP_REQUESTED")
        return L"已安全停止，尚未转换";
    if (reason == L"UNSUPPORTED_NON_ASCII_EXPORT")
        return L"导出内容含当前不支持的非 ASCII 字符，原对象保留";
    if (reason == L"Translate actual native equation")
        return L"MathType 翻译器未能导出此公式";
    if (reason == L"UNSUPPORTED_OR_INVALID_NATIVE_EXPORT")
        return L"导出内容为空、含换行或无法校验，原对象保留";
    if (reason == L"UNREADABLE_MATHTYPE_NATIVE")
        return L"未能读取原生公式，原对象保留";
    if (reason == L"UNSUPPORTED_TEX_COMMENT")
        return L"公式含未转义的百分号注释，原式保留；百分号符号请写为 \\%";
    if (reason == L"REGION_SKIPPED")
        return L"所在区域处理失败，该公式未转换";
    if (reason == L"BODY_RANGE_SKIPPED")
        return L"该公式恢复未通过核验，已从原件重建副本并保留原式";
    if (reason == L"EXPERIMENTAL_CHECKPOINT_RESTORED")
        return L"实验区域未能完成核验，已恢复到完成正文转换时的副本";
    if (reason == L"Experimental region identities preserved")
        return L"实验区域保存前后的边界不一致";
    if (reason == L"Experimental recovery restores full original formula and layout")
        return L"无法确认实验公式及所在段落已经完整恢复";
    if (reason == L"Saved experimental text, layout, fields, OMML and ordered native contents verified")
        return L"实验区域保存后的内容或版式核验未通过";
    if (reason == L"MATH_TYPE_IN_EXCLUDED_BOUNDARY")
        return L"公式位于修订、内容控件或普通域内，原对象保留";
    if (reason == L"LINKED_MATHTYPE_PRESERVED")
        return L"链接型 MathType 对象暂不导出";
    if (reason == L"UNSUPPORTED_MATHTYPE_CLASS")
        return L"当前不支持此 MathType 对象类型，原对象保留";
    if (reason == L"NO_TARGET_FORMULAS")
        return L"未找到需要转换的公式，请检查定界符及公式模式";
    if (reason == L"ULTRA_UNSUPPORTED_SETTINGS")
        return L"极速处理全部正文普通段落。正向使用指定字号及默认编号，反向可选行外定界符和保留右编号。";
    if (reason == L"Unsupported MathType object or enclosing field")
        return L"公式使用了链接对象或嵌套等特殊域结构，已保留原对象。";
    if (reason == L"ULTRA_EXISTING_NUMBERS")
        return L"文档已有 MathType 编号，极速模式不能重复添加编号";
    if (reason == L"ULTRA_SINGLE_SECTION_REQUIRED")
        return L"文档包含多个节，极速模式暂不支持为它添加右编号";
    if (reason == L"ULTRA_SINGLE_COLUMN_REQUIRED")
        return L"文档采用多栏排版，极速模式暂不支持为它添加右编号";
    if (reason == L"ULTRA_PAGE_SIZE_REQUIRED")
        return L"文档缺少页宽或页边距，无法为极速转换设置右编号位置";
    if (reason == L"TASK_TIMEOUT")
        return L"Word 或 MathType 接口长时间未返回，任务已自动终止";
    if (reason == L"GUI_COMMIT_TIMEOUT")
        return L"主界面未及时确认输出，任务未完成交付";
    if (reason == L"MATHTYPE_SERVICE_DISCONNECTED")
        return L"MathType 服务已失联，转换任务已终止";
    if (reason == L"PREFERENCE_RECOVERY_REQUIRED")
        return L"MathType 公式样式尚未确认恢复，请恢复 MathType 服务后重试";
    if (reason == L"MATHTYPE_TASK_BUSY")
        return L"另一个公式转换任务正在运行，请等待该任务结束";
    if (reason == L"TASK_COPY_CLEANUP_FAILED")
        return L"任务工作副本未能清理，请查看下方日志中的文件路径和系统错误码";
    if (reason == L"Word registration" || reason == L"Registered Word executable path")
        return L"未检测到桌面版 Word，或 Word 自动化组件未正确注册，请安装或修复 Word";
    if (reason == L"Start Word" || reason == L"Create Word atomically inside task job" ||
        reason == L"Task Word native object starts within deadline")
        return L"无法启动任务所需的 Word 实例，请确认 Word 可以正常启动且已完成激活";
    if (reason == L"Load x64 MathPage.wll" || reason == L"Missing MathType export")
        return L"无法加载 MathType 64 位接口，安装组件可能缺失或版本不兼容，请修复完整 MathType 安装";
    if (reason == L"MathType initialization")
        return L"MathType 接口初始化失败，请确认 MathType 能正常启动且已完成授权";
    if (reason == L"Unencrypted DOCX ZIP required")
        return L"文档不是有效的未加密 DOCX 文件，请确认文件格式并移除打开密码";
    if (reason.find(L"(Win32=32)") != std::wstring::npos || reason.find(L"(Win32=33)") != std::wstring::npos)
        return L"文档被其他程序占用，请保存并关闭文档后重试";
    if (reason.find(L"(Win32=2)") != std::wstring::npos || reason.find(L"(Win32=3)") != std::wstring::npos)
        return L"找不到文档或所在文件夹，请确认文件未被移动或删除";
    if (reason.find(L"(Win32=5)") != std::wstring::npos)
        return L"无法访问文档，当前用户没有所需的文件权限";
    if (reason == L"Task copy must be writable")
        return L"任务文档为只读状态，无法写入转换结果";
    if (reason == L"Disable revision tracking in source before batch conversion")
        return L"文件开启修订，请先关闭修订并保存后重试。";
    if (reason == L"Protected document cannot be converted")
        return L"文件已限制编辑，请解除编辑限制后重试。";
    if (reason == L"INSTANT_PROTECTED_OR_TRACKED")
        return L"文件开启修订或已限制编辑，请关闭后保存并重试";
    if (reason == L"INSTANT_REMOVE_PACKAGE_UNSUPPORTED")
        return L"无法安全识别该文档中的编号域和引用，文件已保留";
    if (reason == L"DUPLICATE_EQUATION_NUMBER")
        return L"发现重复的公式编号，未写入本次结果。请检查章、节起点，或改用带章号的编号格式。";
    if (reason == L"EQUATION_INDENT_UNSUPPORTED")
        return L"无法从文档确定公式段落的可用宽度，请使用标准模式或调整左右缩进。";
    if (reason == L"INSTANT_MATHTYPE_TEMPLATE_MISSING")
        return L"找不到本机 MathType 的 Word 命令模板，请检查 MathType 安装";
    if (reason == L"INSTANT_CHAPTER_BREAK_NOT_INSERTED")
        return L"未能确认 MathType 插入了章节符，本次结果未交付";
    if (reason == L"Existing output directory required")
        return L"输出文件夹不存在或无法访问，请重新选择保存位置";
    if (reason == L"Create independent task copy" || reason == L"Reserve independent task copy" ||
        reason == L"Fill reserved task copy")
        return L"无法在输出文件夹创建文档工作副本，请检查写入权限和磁盘剩余空间";
    if (reason == L"Publish verified file without overwrite")
        return L"无法交付输出文件，请检查目标文件是否被占用、文件夹写入权限及磁盘剩余空间";
    if (reason == L"Output already exists" || reason == L"No free output file name")
        return L"输出文件名已被占用，请修改文件名后缀或选择其他文件夹";
    if (reason == L"Write TeX into new object")
        return L"MathType 未能导入该公式的 LaTeX，请检查命令和环境是否受 MathType 支持";
    if (reason == L"Import OMML into new object")
        return L"MathType 未能导入该 Word 原生公式，原公式保留";
    if (reason == L"New equation contains native content")
        return L"MathType 未生成有效的公式内容，该公式转换未成功";
    if (reason == L"New equation native style matches task EQP")
        return L"生成公式的字号、样式或行内/行外类型与设置不一致";
    if (reason == L"Apply isolated equation preferences")
        return L"无法向新公式应用指定的字号和样式";
    if (reason == L"New equation dimensions" || reason == L"Saved OLE dimensions")
        return L"生成的公式宽度或高度无效";
    if (reason == L"Query native bytes" || reason == L"Read native bytes" || reason == L"Query TeX length" ||
        reason == L"Read TeX length")
        return L"无法读取 MathType 公式数据，公式对象可能损坏或接口未正常返回";
    if (reason == L"Native export delimiter matches true equation type")
        return L"MathType 导出公式的定界符与实际行内/行外类型不一致";
    if (reason == L"Close converted equation" || reason == L"Close failed task equation")
        return L"MathType 公式对象未能正常关闭，当前处理未完成";
    if (reason == L"Recovery must restore exact source text, character/paragraph formatting and object count" ||
        reason == L"Reverse recovery restores source, formatting and OLE" || reason == L"Undo failed conversion" ||
        reason == L"Undo failed reverse replacement")
        return L"转换失败后无法确认原式已完整恢复，已终止整份文档的转换";
    if (reason == L"Reopened target native content and style identical at its original position" ||
        reason == L"No unexpected residual items")
        return L"保存后核验发现公式内容、位置或残留原文不符合预期，未交付输出文档";
    if (reason == L"IDispatch::Invoke" || reason == L"GetIDsOfNames")
        return L"Word 或 MathType 自动化接口调用失败，请查看下方后台日志中的接口名称及详细错误";
    // 已有中文安装错误直接保留；未知内部错误也必须有中文说明，原始信息由调用者附上。
    if (std::any_of(reason.begin(), reason.end(), [](wchar_t c) { return c >= 0x4e00 && c <= 0x9fff; }))
        return reason;
    return L"程序在当前阶段处理失败，请查看下方原始错误和后台日志";
}
std::wstring failureText(const std::wstring& reason) {
    const auto chinese = reasonText(reason);
    return chinese == reason ? chinese : chinese + L"\r\n原始错误：" + reason;
}

std::wstring problemReason(const std::wstring& reason) {
    if (reason == L"OFFICE_OMML_TRANSFORM_MISSING")
        return L"Word 原生公式的转换组件缺失。";
    const auto translated = reasonText(reason);
    // 路径和接口原文留在技术日志，摘要只展示可读原因。
    if (translated.find(L":\\") != std::wstring::npos || translated.find(L"\\\\") != std::wstring::npos)
        return L"文件或安装组件无法访问，请查看原始日志中的具体位置。";
    if (translated == L"程序在当前阶段处理失败，请查看下方原始错误和后台日志")
        return L"此项处理失败，详细错误见原始日志。";
    return translated;
}
std::wstring problemAdvice(const std::wstring& reason) {
    if (reason.rfind(L"ULTRA_", 0) == 0)
        return L"切换为标准或快速模式保留现有设置；若只需转换正文公式，也可关闭右编号后使用极速模式。";
    if (reason == L"EMPTY")
        return L"补上公式内容，或删除空的公式定界符。";
    if (reason == L"AMBIGUOUS_CURRENCY")
        return L"金额无需处理。确实是公式时，请改用 \\(...\\) 标明范围。";
    if (reason == L"UNPARSED_TEX_COMMAND")
        return L"检查命令拼写，将自定义命令展开后重试。带边框的公式可在 MathType 中手动添加边框。";
    if (reason == L"IMPORTED_STRUCTURE_MISSING")
        return L"核对分式、根式、上下标及矩阵行列。可简化嵌套结构后再试，或手动编辑此式。";
    if (reason == L"UNBALANCED_BRACES")
        return L"检查并补齐成对的 { }，再重新转换。";
    if (reason == L"UNBALANCED_ENVIRONMENTS")
        return L"将每个 begin 与同名 end 配对，并检查嵌套顺序。";
    if (reason == L"UNMATCHED_OPEN" || reason == L"UNMATCHED_CLOSE" || reason == L"MIXED_DELIMITERS" ||
        reason == L"UNSAFE_MISSING_DELIMITER" || reason == L"AMBIGUOUS_DOLLARS")
        return L"检查这一处公式的起止定界符，使用完整配对的 $...$、$$...$$、\\(...\\) 或 \\[...\\]。";
    if (reason == L"UNSUPPORTED_NON_ASCII_TEX" || reason == L"UNSUPPORTED_NON_ASCII_EXPORT")
        return L"将中文说明移到公式外，或改用当前支持的 LaTeX 命令。";
    if (reason == L"UNSUPPORTED_TEX_COMMENT")
        return L"删除公式内的百分号注释；需要百分号符号时写为 \\%。";
    if (reason == L"UNSUPPORTED_LINE_BREAK")
        return L"删除公式中的普通换行，或改为受支持的 array、cases 等多行结构。";
    if (reason == L"Write TeX into new object" || reason == L"Experimental equation import")
        return L"检查该式使用的命令；可先将原式单独粘贴到 MathType，确认能正常导入。";
    if (reason == L"OFFICE_OMML_TRANSFORM_MISSING")
        return L"修复桌面版 Word 安装中的公式转换组件，再重试；可暂时关闭 OMML 转换。";
    if (reason == L"Import OMML into new object")
        return L"在 Word 中检查这一处原生公式；可暂时关闭 OMML 转换以保留它。";
    if (reason == L"Disable revision tracking in source before batch conversion")
        return L"在 Word 中关闭修订，保存并关闭原文后重试。";
    if (reason == L"Protected document cannot be converted")
        return L"在 Word 中解除编辑限制，保存并关闭原文后重试。";
    if (reason == L"MATHTYPE_TASK_BUSY")
        return L"等待正在运行的转换任务结束后再试。";
    if (reason == L"TASK_TIMEOUT" || reason == L"MATHTYPE_SERVICE_DISCONNECTED" ||
        reason == L"MathType initialization")
        return L"确认 Word 和 MathType 可正常启动，再重新处理原文。";
    if (reason.find(L"(Win32=32)") != std::wstring::npos || reason.find(L"(Win32=33)") != std::wstring::npos)
        return L"保存并关闭占用该文档的程序，再重试。";
    if (reason.find(L"(Win32=5)") != std::wstring::npos)
        return L"将文档和输出位置放到有读写权限的文件夹，再重试。";
    return L"打开原文检查所列位置；若仍无法处理，请复制原始日志进一步排查。";
}
