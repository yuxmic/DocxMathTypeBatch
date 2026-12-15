// 将工作进程的错误码转换为可操作的提示。
#include "worker_client.h"
#include <algorithm>

static std::wstring reasonText(const std::wstring& reason) {
    if (reason == L"EMPTY")
        return ui::tr(L"公式为空", L"Empty equation");
    if (reason == L"UNBALANCED_BRACES")
        return ui::tr(L"花括号未配对", L"Unmatched braces");
    if (reason == L"UNBALANCED_ENVIRONMENTS")
        return ui::tr(L"LaTeX 环境未配对，请检查 begin/end 的名称和顺序",
                      L"Mismatched LaTeX environments. Check begin/end names and nesting.");
    if (reason == L"UNMATCHED_OPEN")
        return ui::tr(L"缺少结束定界符或遇到结构边界",
                      L"Missing closing delimiter or a document boundary was reached");
    if (reason == L"AMBIGUOUS_CURRENCY")
        return ui::tr(L"美元符号后有疑似金额，已保留原文。",
                      L"Possible currency amount after a dollar sign. Original text kept.");
    if (reason == L"UNMATCHED_CLOSE")
        return ui::tr(L"缺少起始定界符", L"Missing opening delimiter");
    if (reason == L"MIXED_DELIMITERS")
        return ui::tr(L"定界符混用", L"Mixed delimiters");
    if (reason == L"AMBIGUOUS_DOLLARS")
        return ui::tr(L"连续美元符含义不明确", L"Ambiguous sequence of dollar signs");
    if (reason == L"UNSAFE_MISSING_DELIMITER")
        return ui::tr(L"公式缺少起始反斜杠，且不满足安全补全条件，请补齐定界符",
                      L"Missing opening backslash. Complete the delimiters manually.");
    if (reason == L"UNSUPPORTED_LINE_BREAK")
        return ui::tr(L"公式内含换行，原文保留", L"Line break inside equation. Original kept.");
    if (reason == L"UNSUPPORTED_NON_ASCII_TEX")
        return ui::tr(L"公式内容含非 ASCII 字符，原文保留", L"Non-ASCII equation text. Original kept.");
    if (reason == L"UNPARSED_TEX_COMMAND")
        return ui::tr(L"MathType 未解析公式命令，已保留原式。请改用支持的命令",
                      L"MathType could not parse a command. Original kept. Use a supported command.");
    if (reason == L"IMPORTED_STRUCTURE_MISSING")
        return ui::tr(L"回读时未找到原式的分式、根式、矩阵或上下标结构，已保留原式",
                      L"A fraction, radical, matrix or script was lost on readback. Original kept.");
    if (reason == L"UNSUPPORTED_TEX_MATHML_COMPATIBILITY")
        return ui::tr(L"MathType 无法完整保留该公式的符号或间距，原公式保留",
                      L"MathType could not preserve all symbols or spacing. Original kept.");
    if (reason == L"OMML_UNSUPPORTED_STRETCHY_BRACKET" || reason == L"UNSUPPORTED_TEX_BRACKET_WIDTH")
        return ui::tr(L"MathType 无法保留覆盖整组的括号，原公式保留",
                      L"MathType could not preserve the group bracket. Original kept.");
    if (reason == L"OMML_UNSUPPORTED_STRETCHY_HARPOON" || reason == L"UNSUPPORTED_TEX_HARPOON_WIDTH")
        return ui::tr(L"MathType 无法保留覆盖整组的左鱼叉，原公式保留",
                      L"MathType could not preserve the left harpoon across the group. Original kept.");
    if (reason == L"UNSUPPORTED_TEX_ARC_OPTIONS")
        return ui::tr(L"MathType 无法保留上弧的自定义宽度，原公式保留",
                      L"MathType could not preserve the custom arc width. Original kept.");
    if (reason == L"OMML_UNSUPPORTED_INVISIBLE_OPERATOR")
        return ui::tr(L"MathType 无法保留公式中的不可见运算符，原公式保留",
                      L"MathType could not preserve invisible operators. Original kept.");
    if (reason == L"OMML_UNSUPPORTED_JOINING_CONTROL")
        return ui::tr(L"公式包含可能影响字符连写的控制符，原公式保留",
                      L"A control character may affect glyph joining. Original kept.");
    if (reason == L"OMML_UNSUPPORTED_TAB_STOP")
        return ui::tr(L"公式包含依赖 Word 制表位的 Tab，原公式保留",
                      L"This equation depends on Word tab stops. Original kept.");
    if (reason == L"OMML_UNSUPPORTED_OGHAM_SPACE")
        return ui::tr(L"MathType 无法保留欧甘空格的可见字形，原公式保留",
                      L"MathType could not preserve the visible Ogham space. Original kept.");
    if (reason == L"STOP_REQUESTED")
        return ui::tr(L"已安全停止，尚未转换", L"Stopped safely before conversion.");
    if (reason == L"UNSUPPORTED_NON_ASCII_EXPORT")
        return ui::tr(L"导出内容含当前不支持的非 ASCII 字符，原对象保留",
                      L"Unsupported non-ASCII text in export. Original object kept.");
    if (reason == L"Translate actual native equation")
        return ui::tr(L"MathType 翻译器未能导出此公式", L"The MathType translator could not export this equation.");
    if (reason == L"UNSUPPORTED_OR_INVALID_NATIVE_EXPORT")
        return ui::tr(L"导出内容为空、含换行或无法校验，原对象保留",
                      L"Export was empty, multiline or unverifiable. Original object kept.");
    if (reason == L"UNREADABLE_MATHTYPE_NATIVE")
        return ui::tr(L"未能读取原生公式，原对象保留",
                      L"Could not read the native equation. Original object kept.");
    if (reason == L"UNSUPPORTED_TEX_COMMENT")
        return ui::tr(L"公式含未转义的百分号注释，原式保留；百分号符号请写为 \\%",
                      L"Unescaped percent comment. Original kept. Write a literal percent sign as \\%.");
    if (reason == L"REGION_SKIPPED")
        return ui::tr(L"所在区域处理失败，该公式未转换", L"This location failed. Equation not converted.");
    if (reason == L"BODY_RANGE_SKIPPED")
        return ui::tr(L"该公式恢复未通过核验，已从原件重建副本并保留原式",
                      L"Recovery could not be verified. The copy was rebuilt with the original equation.");
    if (reason == L"EXPERIMENTAL_CHECKPOINT_RESTORED")
        return ui::tr(
            L"实验区域未能完成核验，已恢复到完成正文转换时的副本",
            L"Additional locations failed verification. Restored the copy with body equations converted.");
    if (reason == L"Experimental region identities preserved")
        return ui::tr(L"实验区域保存前后的边界不一致", L"Additional location boundaries changed after saving.");
    if (reason == L"Experimental recovery restores full original formula and layout")
        return ui::tr(L"无法确认实验公式及所在段落已经完整恢复",
                      L"Could not verify recovery of the equation and its paragraph.");
    if (reason == L"Saved experimental text, layout, fields, OMML and ordered native contents verified")
        return ui::tr(L"实验区域保存后的内容或版式核验未通过",
                      L"Content or layout in an additional location failed verification after saving.");
    if (reason == L"MATH_TYPE_IN_EXCLUDED_BOUNDARY")
        return ui::tr(L"公式位于修订、内容控件或普通域内，原对象保留",
                      L"Equation in a revision, content control or ordinary field. Original kept.");
    if (reason == L"LINKED_MATHTYPE_PRESERVED")
        return ui::tr(L"链接型 MathType 对象暂不导出", L"Linked MathType objects cannot be exported.");
    if (reason == L"UNSUPPORTED_MATHTYPE_CLASS")
        return ui::tr(L"当前不支持此 MathType 对象类型，原对象保留",
                      L"Unsupported MathType object type. Original kept.");
    if (reason == L"NO_TARGET_FORMULAS")
        return ui::tr(L"未找到需要转换的公式，请检查定界符及公式模式",
                      L"No matching equations. Check delimiters and scope.");
    if (reason == L"ULTRA_UNSUPPORTED_SETTINGS")
        return ui::tr(L"极速处理全部正文普通段落。正向使用指定字号及默认编号，反向可选行外定界符和保留右编号。",
                      L"Ultra processes all ordinary body paragraphs. It uses fixed size and default numbering. "
                      L"Export supports display delimiters and keeping numbers.");
    if (reason == L"Unsupported MathType object or enclosing field")
        return ui::tr(L"公式使用了链接对象或嵌套等特殊域结构，已保留原对象。",
                      L"Linked object or nested field structure. Original kept.");
    if (reason == L"ULTRA_EXISTING_NUMBERS")
        return ui::tr(L"文档已有 MathType 编号，极速模式不能重复添加编号",
                      L"Ultra cannot add numbers to documents with existing MathType numbers.");
    if (reason == L"ULTRA_SINGLE_SECTION_REQUIRED")
        return ui::tr(L"文档包含多个节，极速模式暂不支持为它添加右编号",
                      L"Ultra cannot add numbers across multiple sections.");
    if (reason == L"ULTRA_SINGLE_COLUMN_REQUIRED")
        return ui::tr(L"文档采用多栏排版，极速模式暂不支持为它添加右编号",
                      L"Ultra cannot add numbers in multi-column documents.");
    if (reason == L"ULTRA_PAGE_SIZE_REQUIRED")
        return ui::tr(L"文档缺少页宽或页边距，无法为极速转换设置右编号位置",
                      L"Page width or margins are missing. Ultra cannot position equation numbers.");
    if (reason == L"TASK_TIMEOUT")
        return ui::tr(L"Word 或 MathType 接口长时间未返回，任务已自动终止",
                      L"Word or MathType timed out. The task was stopped.");
    if (reason == L"GUI_COMMIT_TIMEOUT")
        return ui::tr(L"主界面未及时确认输出，任务未完成交付",
                      L"The main window did not confirm the output in time.");
    if (reason == L"MATHTYPE_SERVICE_DISCONNECTED")
        return ui::tr(L"MathType 服务已失联，转换任务已终止", L"Connection to MathType lost. Conversion stopped.");
    if (reason == L"PREFERENCE_RECOVERY_REQUIRED")
        return ui::tr(L"MathType 公式样式尚未确认恢复，请恢复 MathType 服务后重试",
                      L"Style recovery is unconfirmed. Restore the MathType service and retry.");
    if (reason == L"MATHTYPE_TASK_BUSY")
        return ui::tr(L"另一个公式转换任务正在运行，请等待该任务结束",
                      L"Another conversion is running. Wait for it to finish.");
    if (reason == L"TASK_COPY_CLEANUP_FAILED")
        return ui::tr(L"任务工作副本未能清理，请查看下方日志中的文件路径和系统错误码",
                      L"Could not remove the working copy. See the path and system code in the log.");
    if (reason == L"Word registration" || reason == L"Registered Word executable path")
        return ui::tr(L"未检测到桌面版 Word，或 Word 自动化组件未正确注册，请安装或修复 Word",
                      L"Desktop Word or its automation components are missing. Install or repair Word.");
    if (reason == L"Start Word" || reason == L"Create Word atomically inside task job" ||
        reason == L"Task Word native object starts within deadline")
        return ui::tr(L"无法启动任务所需的 Word 实例，请确认 Word 可以正常启动且已完成激活",
                      L"Could not start Word. Check that it opens and is activated.");
    if (reason == L"Load x64 MathPage.wll" || reason == L"Missing MathType export")
        return ui::tr(L"无法加载 MathType 64 位接口，安装组件可能缺失或版本不兼容，请修复完整 MathType 安装",
                      L"Could not load the 64-bit MathType interface. Repair the full MathType installation.");
    if (reason == L"MathType initialization")
        return ui::tr(L"MathType 接口初始化失败，请确认 MathType 能正常启动且已完成授权",
                      L"MathType initialization failed. Check that it opens and is licensed.");
    if (reason == L"Unencrypted DOCX ZIP required")
        return ui::tr(L"文档不是有效的未加密 DOCX 文件，请确认文件格式并移除打开密码",
                      L"Invalid or encrypted DOCX. Check the file format and remove the opening password.");
    if (reason.find(L"(Win32=32)") != std::wstring::npos || reason.find(L"(Win32=33)") != std::wstring::npos)
        return ui::tr(L"文档被其他程序占用，请保存并关闭文档后重试",
                      L"File in use. Save and close it, then retry.");
    if (reason.find(L"(Win32=2)") != std::wstring::npos || reason.find(L"(Win32=3)") != std::wstring::npos)
        return ui::tr(L"找不到文档或所在文件夹，请确认文件未被移动或删除",
                      L"File or folder missing. Check whether it was moved or deleted.");
    if (reason.find(L"(Win32=5)") != std::wstring::npos)
        return ui::tr(L"无法访问文档，当前用户没有所需的文件权限",
                      L"Insufficient permissions to access the document.");
    if (reason == L"Task copy must be writable")
        return ui::tr(L"任务文档为只读状态，无法写入转换结果",
                      L"The working document is read-only. Unable to save changes.");
    if (reason == L"Disable revision tracking in source before batch conversion")
        return ui::tr(L"文件开启修订，请先关闭修订并保存后重试。",
                      L"Turn off Track Changes in Word and save the file before retrying.");
    if (reason == L"Protected document cannot be converted")
        return ui::tr(L"文件已限制编辑，请解除编辑限制后重试。", L"Remove editing restrictions and retry.");
    if (reason == L"INSTANT_PROTECTED_OR_TRACKED")
        return ui::tr(L"文件开启修订或已限制编辑，请关闭后保存并重试",
                      L"Disable Track Changes or editing restrictions, then save and retry.");
    if (reason == L"INSTANT_REMOVE_PACKAGE_UNSUPPORTED")
        return ui::tr(L"无法安全识别该文档中的编号域和引用，文件已保留",
                      L"Could not reliably identify numbering fields and references. File kept.");
    if (reason == L"DUPLICATE_EQUATION_NUMBER")
        return ui::tr(L"发现重复的公式编号，未写入本次结果。请检查章、节起点，或改用带章号的编号格式。",
                      L"Duplicate equation numbers. No output written. Check chapter and section starts or include "
                      L"chapter numbers.");
    if (reason == L"EQUATION_INDENT_UNSUPPORTED")
        return ui::tr(L"无法从文档确定公式段落的可用宽度，请使用标准模式或调整左右缩进。",
                      L"Paragraph width unknown. Use Standard or adjust left and right indents.");
    if (reason == L"INSTANT_MATHTYPE_TEMPLATE_MISSING")
        return ui::tr(L"找不到本机 MathType 的 Word 命令模板，请检查 MathType 安装",
                      L"MathType Commands template for Word is missing. Check the installation.");
    if (reason == L"INSTANT_CHAPTER_BREAK_NOT_INSERTED")
        return ui::tr(L"未能确认 MathType 插入了章节符，本次结果未交付",
                      L"Could not verify the new MathType chapter marker. No output saved.");
    if (reason == L"Existing output directory required")
        return ui::tr(L"输出文件夹不存在或无法访问，请重新选择保存位置",
                      L"Output folder missing or inaccessible. Choose another folder.");
    if (reason == L"Create independent task copy" || reason == L"Reserve independent task copy" ||
        reason == L"Fill reserved task copy")
        return ui::tr(L"无法在输出文件夹创建文档工作副本，请检查写入权限和磁盘剩余空间",
                      L"Cannot create a working copy. Check write access and free disk space.");
    if (reason == L"Publish verified file without overwrite")
        return ui::tr(L"无法交付输出文件，请检查目标文件是否被占用、文件夹写入权限及磁盘剩余空间",
                      L"Cannot save output. Check file locks, write access and free disk space.");
    if (reason == L"Output already exists" || reason == L"No free output file name")
        return ui::tr(L"输出文件名已被占用，请修改文件名后缀或选择其他文件夹",
                      L"Output name already in use. Change the suffix or folder.");
    if (reason == L"Write TeX into new object")
        return ui::tr(L"MathType 未能导入该公式的 LaTeX，请检查命令和环境是否受 MathType 支持",
                      L"MathType could not import this LaTeX. Check command and environment support.");
    if (reason == L"Import OMML into new object")
        return ui::tr(L"MathType 未能导入该 Word 原生公式，原公式保留",
                      L"MathType could not import this Word equation. Original kept.");
    if (reason == L"New equation contains native content")
        return ui::tr(L"MathType 未生成有效的公式内容，该公式转换未成功",
                      L"MathType returned invalid equation content. Conversion failed.");
    if (reason == L"New equation native style matches task EQP")
        return ui::tr(L"生成公式的字号、样式或行内/行外类型与设置不一致",
                      L"Font size, style or inline/display type does not match the settings.");
    if (reason == L"Apply isolated equation preferences")
        return ui::tr(L"无法向新公式应用指定的字号和样式",
                      L"Could not apply the selected equation size and style.");
    if (reason == L"New equation dimensions" || reason == L"Saved OLE dimensions")
        return ui::tr(L"生成的公式宽度或高度无效", L"Invalid equation width or height.");
    if (reason == L"Query native bytes" || reason == L"Read native bytes" || reason == L"Query TeX length" ||
        reason == L"Read TeX length")
        return ui::tr(L"无法读取 MathType 公式数据，公式对象可能损坏或接口未正常返回",
                      L"Cannot read MathType data. The object may be damaged or the interface failed.");
    if (reason == L"Native export delimiter matches true equation type")
        return ui::tr(L"MathType 导出公式的定界符与实际行内/行外类型不一致",
                      L"Exported delimiters do not match the equation type.");
    if (reason == L"Close converted equation" || reason == L"Close failed task equation")
        return ui::tr(L"MathType 公式对象未能正常关闭，当前处理未完成",
                      L"Could not close the MathType object. Processing incomplete.");
    if (reason == L"Recovery must restore exact source text, character/paragraph formatting and object count" ||
        reason == L"Reverse recovery restores source, formatting and OLE" || reason == L"Undo failed conversion" ||
        reason == L"Undo failed reverse replacement")
        return ui::tr(L"转换失败后无法确认原式已完整恢复，已终止整份文档的转换",
                      L"Original equation recovery could not be confirmed. Document conversion stopped.");
    if (reason == L"Reopened target native content and style identical at its original position" ||
        reason == L"No unexpected residual items")
        return ui::tr(L"保存后核验发现公式内容、位置或残留原文不符合预期，未交付输出文档",
                      L"Saved content, position or remaining source text failed verification. No output saved.");
    if (reason == L"IDispatch::Invoke" || reason == L"GetIDsOfNames")
        return ui::tr(L"Word 或 MathType 自动化接口调用失败，请查看下方后台日志中的接口名称及详细错误",
                      L"Word or MathType automation failed. See the interface name and error in the worker log.");
    // 后台的收尾错误是固定诊断，原文和第三方错误码留在技术日志中。
    if (ui::english()) {
        if (reason == L"后台进程未正常完成，原文件保留。")
            return L"The worker exited unexpectedly. Original kept.";
        if (reason == L"未收到转换结果摘要，原文件保留。")
            return L"No conversion summary received. Original kept.";
        if (reason == L"未找到输出文档，原文件保留。")
            return L"Output document missing. Original kept.";
        if (reason == L"未找到转换报告，原文件保留。")
            return L"Conversion report missing. Original kept.";
        if (reason == L"任务临时文件未能清理。")
            return L"Could not remove temporary task files.";
        if (reason == L"文件处理未能完成，请查看原始日志。")
            return L"Document processing failed. See the raw log.";
        if (reason.find(L"MathType 缺少组件：") == 0)
            return L"Missing MathType component: " +
                   reason.substr(wcslen(L"MathType 缺少组件："),
                                 reason.find(L'。') - wcslen(L"MathType 缺少组件：")) +
                   L". Repair MathType.";
        if (reason.find(L"未检测到 MathType") == 0 || reason.find(L"MathType 注册信息无效") == 0)
            return L"MathType or its Equation.DSMT4 registration is missing. Install or repair MathType.";
    } else if (std::any_of(reason.begin(), reason.end(), [](wchar_t c) { return c >= 0x4e00 && c <= 0x9fff; }))
        return reason;
    return ui::tr(L"程序在当前阶段处理失败，请查看下方原始错误和后台日志",
                  L"This step failed. See the original error and worker log.");
}
std::wstring failureText(const std::wstring& reason) {
    const auto message = reasonText(reason);
    return message == reason ? message : message + ui::tr(L"\r\n原始错误：", L"\r\nOriginal error: ") + reason;
}

std::wstring problemReason(const std::wstring& reason) {
    if (reason == L"OFFICE_OMML_TRANSFORM_MISSING")
        return ui::tr(L"Word 原生公式的转换组件缺失。", L"Missing Word equation conversion component.");
    const auto translated = reasonText(reason);
    // 路径和接口原文留在技术日志，摘要只展示可读原因。
    if (translated.find(L":\\") != std::wstring::npos || translated.find(L"\\\\") != std::wstring::npos)
        return ui::tr(L"文件或安装组件无法访问，请查看原始日志中的具体位置。",
                      L"File or component inaccessible. See the raw log for its location.");
    if (translated == ui::tr(L"程序在当前阶段处理失败，请查看下方原始错误和后台日志",
                             L"This step failed. See the original error and worker log."))
        return ui::tr(L"此项处理失败，详细错误见原始日志。", L"Processing failed. See the raw log for details.");
    return translated;
}
std::wstring problemAdvice(const std::wstring& reason) {
    if (reason.rfind(L"ULTRA_", 0) == 0)
        return ui::tr(L"切换为标准或快速模式保留现有设置；若只需转换正文公式，也可关闭右编号后使用极速模式。",
                      L"Use Standard or Fast with these settings. For body text only, you can turn off numbering "
                      L"and use Ultra.");
    if (reason == L"EMPTY")
        return ui::tr(L"补上公式内容，或删除空的公式定界符。",
                      L"Enter an equation or remove the empty delimiters.");
    if (reason == L"AMBIGUOUS_CURRENCY")
        return ui::tr(L"金额无需处理。确实是公式时，请改用 \\(...\\) 标明范围。",
                      L"Leave currency amounts as they are. For math, use \\(...\\).");
    if (reason == L"UNPARSED_TEX_COMMAND")
        return ui::tr(L"检查命令拼写，将自定义命令展开后重试。带边框的公式可在 MathType 中手动添加边框。",
                      L"Check spelling and expand custom commands. Add borders manually in MathType.");
    if (reason == L"IMPORTED_STRUCTURE_MISSING")
        return ui::tr(
            L"核对分式、根式、上下标及矩阵行列。可简化嵌套结构后再试，或手动编辑此式。",
            L"Check fractions, radicals, scripts and matrix dimensions. Simplify nesting or edit manually.");
    if (reason == L"UNBALANCED_BRACES")
        return ui::tr(L"检查并补齐成对的 { }，再重新转换。", L"Balance the braces { } and retry.");
    if (reason == L"UNBALANCED_ENVIRONMENTS")
        return ui::tr(L"将每个 begin 与同名 end 配对，并检查嵌套顺序。",
                      L"Match each begin with an end of the same name. Check nesting.");
    if (reason == L"UNMATCHED_OPEN" || reason == L"UNMATCHED_CLOSE" || reason == L"MIXED_DELIMITERS" ||
        reason == L"UNSAFE_MISSING_DELIMITER" || reason == L"AMBIGUOUS_DOLLARS")
        return ui::tr(L"检查这一处公式的起止定界符，使用完整配对的 $...$、$$...$$、\\(...\\) 或 \\[...\\]。",
                      L"Use paired delimiters: $...$, $$...$$, \\(...\\) or \\[...\\].");
    if (reason == L"UNSUPPORTED_NON_ASCII_TEX" || reason == L"UNSUPPORTED_NON_ASCII_EXPORT")
        return ui::tr(L"将中文说明移到公式外，或改用当前支持的 LaTeX 命令。",
                      L"Move Chinese text outside the equation or use supported LaTeX commands.");
    if (reason == L"UNSUPPORTED_TEX_COMMENT")
        return ui::tr(L"删除公式内的百分号注释；需要百分号符号时写为 \\%。",
                      L"Remove percent comments. Write a literal percent sign as \\%.");
    if (reason == L"UNSUPPORTED_LINE_BREAK")
        return ui::tr(L"删除公式中的普通换行，或改为受支持的 array、cases 等多行结构。",
                      L"Remove line breaks or use a supported multiline environment such as array or cases.");
    if (reason == L"Write TeX into new object" || reason == L"Experimental equation import")
        return ui::tr(L"检查该式使用的命令；可先将原式单独粘贴到 MathType，确认能正常导入。",
                      L"Check the commands. Paste this equation into MathType to test import.");
    if (reason == L"OFFICE_OMML_TRANSFORM_MISSING")
        return ui::tr(L"修复桌面版 Word 安装中的公式转换组件，再重试；可暂时关闭 OMML 转换。",
                      L"Repair the Word equation conversion component and retry. You can turn off OMML conversion "
                      L"temporarily.");
    if (reason == L"Import OMML into new object")
        return ui::tr(L"在 Word 中检查这一处原生公式；可暂时关闭 OMML 转换以保留它。",
                      L"Check this equation in Word. Turn off OMML conversion to keep it.");
    if (reason == L"Disable revision tracking in source before batch conversion")
        return ui::tr(L"在 Word 中关闭修订，保存并关闭原文后重试。",
                      L"Turn off Track Changes in Word. Save and close the original, then retry.");
    if (reason == L"Protected document cannot be converted")
        return ui::tr(L"在 Word 中解除编辑限制，保存并关闭原文后重试。",
                      L"Remove editing restrictions in Word. Save and close the original, then retry.");
    if (reason == L"MATHTYPE_TASK_BUSY")
        return ui::tr(L"等待正在运行的转换任务结束后再试。", L"Wait for the current conversion to finish.");
    if (reason == L"TASK_TIMEOUT" || reason == L"MATHTYPE_SERVICE_DISCONNECTED" ||
        reason == L"MathType initialization")
        return ui::tr(L"确认 Word 和 MathType 可正常启动，再重新处理原文。",
                      L"Check that Word and MathType open normally, then retry the original.");
    if (reason.find(L"(Win32=32)") != std::wstring::npos || reason.find(L"(Win32=33)") != std::wstring::npos)
        return ui::tr(L"保存并关闭占用该文档的程序，再重试。",
                      L"Save and close the document in the other application, then retry.");
    if (reason.find(L"(Win32=5)") != std::wstring::npos)
        return ui::tr(L"将文档和输出位置放到有读写权限的文件夹，再重试。",
                      L"Use folders with read and write access for the source and output.");
    return ui::tr(
        L"打开原文检查所列位置；若仍无法处理，请复制原始日志进一步排查。",
        L"Check the listed location in the original. Copy the raw log for further troubleshooting if needed.");
}
