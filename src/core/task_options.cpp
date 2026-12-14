// 将命令行解释、组合限制和路径检查放在工作副本创建之前。
#include "core/task_options.h"
#include "numbering_rules.h"
#include <charconv>
#include <sstream>

// 清单只含 SHA-256 和定长格式的 ASCII 字段；原式以 UTF-8 十六进制与重扫结果比较。
static std::string readBodyTargets(const std::wstring& path, BodyOptions& options) {
    TaskHandle file(CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING,
                                FILE_ATTRIBUTE_NORMAL, nullptr));
    LARGE_INTEGER size{};
    require(file.value != INVALID_HANDLE_VALUE && GetFileSizeEx(file.value, &size) && size.QuadPart > 0 &&
                size.QuadPart <= 4 * 1024 * 1024,
            "TARGET_SELECTION_INVALID");
    std::string bytes(static_cast<size_t>(size.QuadPart), '\0');
    DWORD read{};
    require(ReadFile(file.value, bytes.data(), static_cast<DWORD>(bytes.size()), &read, nullptr) &&
                read == bytes.size(),
            "TARGET_SELECTION_INVALID");
    std::istringstream input(std::move(bytes));
    std::string line;
    const auto next = [&]() {
        if (!std::getline(input, line))
            return false;
        if (!line.empty() && line.back() == '\r')
            line.pop_back();
        return true;
    };
    const auto hex = [](std::string_view field) {
        return !field.empty() && field.size() % 2 == 0 && std::all_of(field.begin(), field.end(), [](char c) {
            return (c >= '0' && c <= '9') || (c >= 'A' && c <= 'F');
        });
    };
    require(next() && line.size() == 64 && hex(line), "TARGET_SELECTION_INVALID");
    const auto sha256 = line;
    while (next()) {
        std::string_view remaining = line;
        const auto take = [&]() {
            const auto at = remaining.find('\t');
            require(at != std::string_view::npos, "TARGET_SELECTION_INVALID");
            const auto field = remaining.substr(0, at);
            remaining.remove_prefix(at + 1);
            return field;
        };
        const auto coordinate = [](std::string_view field) {
            long value{};
            const auto result = std::from_chars(field.data(), field.data() + field.size(), value);
            require(result.ec == std::errc() && result.ptr == field.data() + field.size() && value >= 0,
                    "TARGET_SELECTION_INVALID");
            return value;
        };
        const auto start = coordinate(take()), end = coordinate(take());
        const auto delimiter = take();
        require(end > start && hex(delimiter) && hex(remaining), "TARGET_SELECTION_INVALID");
        require(
            options.targets.emplace(start, BodyTarget{end, std::string(delimiter), std::string(remaining)}).second,
            "TARGET_SELECTION_INVALID");
    }
    require(!options.targets.empty(), "TARGET_SELECTION_INVALID");
    return sha256;
}

bool parseTaskMode(int argc, wchar_t** argv, BodyOptions& options) {
    const std::wstring mode = argc > 1 ? argv[1] : L"";
    const bool reverse = mode == L"--reverse" || mode == L"--worker-reverse" || mode == L"--self-test-reverse" ||
                         mode == L"--self-test-reverse-stop" || mode == L"--self-test-reverse-abort";
    const bool guiWorker = mode == L"--worker-convert" || mode == L"--worker-reverse";
    options.reverse = reverse;
    options.scan.progress = guiWorker;
    if ((guiWorker ? argc < 7 : argc < 6) ||
        (mode != L"--convert" && !reverse && !guiWorker && mode != L"--self-test" && mode != L"--self-test-abort" &&
         mode != L"--self-test-stop")) {
        std::puts("usage: docx-math-convert --convert <input.doc|docx> <new-output, same format> <new-report.json> "
                  "<paragraph|size=pt|task.eqp> [MathType-directory] [--scope=all|inline|display] [--numbers]");
        return false;
    }
    const bool selfTest = mode == L"--self-test" || mode == L"--self-test-abort" ||
                          mode == L"--self-test-reverse" || mode == L"--self-test-reverse-abort";
    const bool abortTest = mode == L"--self-test-abort" || mode == L"--self-test-reverse-abort";
    const bool stopTest = mode == L"--self-test-stop" || mode == L"--self-test-reverse-stop";
    options.selfTest = selfTest;
    options.abortTest = abortTest;
    options.stopTest = stopTest;
    return true;
}

namespace {
struct RequestedSettings {
    std::wstring explicitInstall, targetList;
    const wchar_t* numberFormat{};
};

RequestedSettings readFlags(int argc, wchar_t** argv, ConversionTask& task) {
    auto& options = task.options;
    auto& instant = task.instant;
    auto& experimentalOptions = task.regions;
    RequestedSettings flags;
    auto& [explicitInstall, targetList, numberFormat] = flags;
    for (int i = options.scan.progress ? 7 : 6; i < argc; ++i) {
        const std::wstring argument = argv[i];
#ifdef DOCX_MATH_AGENT
        if (argument == L"--link-text-references") {
            task.plan.linkTextReferences = true;
            continue;
        }
        if (argument == L"--audit-numbers") {
            task.plan.audit = true;
            continue;
        }
        if (argument == L"--after-smart" || argument == L"--after-rebuild") {
            task.plan.after = true;
            task.plan.smart = argument == L"--after-smart";
            continue;
        }
#else
        if (argument == L"--link-text-references") {
            task.linkTextReferences = true;
            continue;
        }
        if (argument == L"--preserve-manual-numbers") {
            options.scan.preserveManualNumbers = true;
            continue;
        }
#endif
        if (argument.rfind(L"--instant=", 0) == 0) {
            require(instant.action == InstantAction::None, "Duplicate instant action");
            instant.action = parseInstantAction(argument.substr(10));
        } else if (argument == L"--recognize-headings")
            instant.recognizeHeadings = true;
        else if (argument.rfind(L"--scope=", 0) == 0) {
            const auto scope = equationScope(std::wstring_view(argument).substr(8));
            require(scope.has_value(), "Unknown equation scope");
            options.scan.scope = *scope;
        } else if (argument == L"--experimental-fast")
            options.scan.fast = true;
        else if (argument == L"--ultra")
            task.ultra = true;
        else if (argument == L"--skip-omml")
            options.scan.convertOmml = false;
        else if (argument.rfind(L"--target-list-file=", 0) == 0) {
            require(targetList.empty() && argument.size() > 19, "TARGET_SELECTION_INVALID");
            targetList = absolutePath(argument.c_str() + 19);
        } else if (argument == L"--experimental-tables")
            experimentalOptions.tables = true;
        else if (argument == L"--experimental-textboxes")
            experimentalOptions.textboxes = true;
        else if (argument == L"--experimental-headers")
            experimentalOptions.headers = true;
        else if (argument == L"--experimental-notes")
            experimentalOptions.notes = true;
        else if (argument == L"--numbers")
            options.addRightNumbers = true;
        else if (argument == L"--keep-right-numbers")
            options.keepRightNumbers = true;
        else if (argument == L"--number-custom")
            options.numbering.custom = true;
        else if (argument.rfind(L"--inline-spacing=", 0) == 0)
            options.inlineSpacing = parseSpacing(argument.substr(17));
        else if (argument.rfind(L"--display-spacing=", 0) == 0)
            options.displaySpacing = parseSpacing(argument.substr(18));
        else if (argument.rfind(L"--number-format=", 0) == 0)
            numberFormat = argv[i] + 16;
        else if (argument.rfind(L"--number-start=", 0) == 0) {
            const auto value = settingNumber(argument.substr(15), 1, 999999);
            require(value == std::floor(value), "Integer start required");
            options.numbering.start = static_cast<long>(value);
        } else if (argument.rfind(L"--number-chapter=", 0) == 0) {
            const auto value = settingNumber(argument.substr(17), 1, 999999);
            require(value == std::floor(value), "Integer chapter required");
            options.numbering.chapter = static_cast<long>(value);
        } else if (argument.rfind(L"--number-section=", 0) == 0) {
            const auto value = settingNumber(argument.substr(17), 1, 999999);
            require(value == std::floor(value), "Integer section required");
            options.numbering.section = static_cast<long>(value);
        } else {
            require(argument.rfind(L"--", 0) != 0 && explicitInstall.empty(),
                    "Unknown or duplicate conversion argument");
            explicitInstall = absolutePath(argv[i]);
        }
    }
    return flags;
}

void configureNumbering(ConversionTask& task, const RequestedSettings& flags) {
    auto& options = task.options;
    auto& instant = task.instant;
    const auto& targetList = flags.targetList;
    const auto numberFormat = flags.numberFormat;
    const bool reverse = options.reverse;
    if (numberFormat)
        options.numbering.format = numberFormat;
    else if (instant.action == InstantAction::RebuildNumbers)
        options.numbering.format = defaultRebuildNumberFormat;
#ifdef DOCX_MATH_AGENT
    if (task.plan.after) {
        require(!reverse && !options.addRightNumbers && targetList.empty() && instant.action == InstantAction::None,
                "INVALID_OPTIONS");
        options.scan.preserveManualNumbers = true;
        if (numberFormat)
            task.plan.format = numberFormat;
        numberParts(EquationNumbering{task.plan.format}, 1);
        options.numbering = EquationNumbering{};
    }
#else
    require(!task.linkTextReferences || instant.action == InstantAction::RebuildNumbers,
            "Linking text references requires right-number rebuild");
    require(!options.scan.preserveManualNumbers || (!reverse && !options.addRightNumbers && targetList.empty() &&
                                                    instant.action == InstantAction::None),
            "Preserving manual numbers requires forward conversion without adding numbers");
#endif
    require(!reverse || !options.addRightNumbers, "Reverse cannot add equation numbers");
    require(reverse || !options.keepRightNumbers, "Keeping right numbers is a reverse export option");
    require(!reverse || (!options.inlineSpacing.mode && !options.displaySpacing.mode),
            "Reverse preserves paragraph spacing");

    require(!instant.recognizeHeadings || instant.action == InstantAction::RebuildNumbers,
            "Heading recognition requires right-number rebuild");
    if (task.immediate()) {
        require(!reverse && !task.ultra && !options.selfTest && !options.abortTest && !options.stopTest &&
                    !options.scan.fast && !options.addRightNumbers && targetList.empty() &&
                    !task.regions.enabled() && !options.inlineSpacing.mode && !options.displaySpacing.mode &&
                    options.scan.scope == EquationScope::All && options.scan.convertOmml,
                "Instant processing requires its own task");
        instant.numbering = options.numbering;
        if (instant.action == InstantAction::RebuildNumbers)
            require(options.numbering.start == 1 && options.numbering.chapter == 1 &&
                        options.numbering.section == 1,
                    "Right-number rebuild uses document chapter breaks, without starting values");
    }
    if (options.addRightNumbers || instant.action == InstantAction::FormatNumbers ||
        instant.action == InstantAction::AddRightNumbers || instant.action == InstantAction::RebuildNumbers)
        numberParts(options.numbering, options.numbering.start);
}

std::wstring requireInstall(const std::wstring& explicitInstall) {
    std::wstring installProblem;
    const auto install = explicitInstall.empty() ? findMathTypeInstall(installProblem) : explicitInstall;
    if (!install.empty())
        installProblem = mathTypeInstallProblem(install);
    require(installProblem.empty() && !install.empty(), utf8(installProblem).c_str());
    std::printf("MATHTYPE_DIRECTORY %s\n", wireHex(utf8(install)).c_str());
    return install;
}

void configureSelection(ConversionTask& task, const std::wstring& styleArgument, const std::wstring& targetList) {
    auto& options = task.options;
    const bool reverse = options.reverse;
    const bool followSize = !reverse && styleArgument == L"paragraph",
               fixedSize = !reverse && styleArgument.rfind(L"size=", 0) == 0;
    options.scan.capturePoints = followSize;
    double requestedPoints{};
    if (fixedSize) {
        wchar_t* end{};
        requestedPoints = wcstod(styleArgument.c_str() + 5, &end);
        require(end != styleArgument.c_str() + 5 && !*end && std::isfinite(requestedPoints) &&
                    requestedPoints >= 1 && requestedPoints <= 256,
                "Specified size must be 1..256 pt");
    }
    task.eqp = reverse || followSize || fixedSize ? styleArgument : absolutePath(styleArgument.c_str());
    options.requestedPoints = requestedPoints;
    const ConversionSelection selection{options.scan.scope, task.regions.enabled(), !options.scan.convertOmml,
                                        options.inlineSpacing.mode != 0 || options.displaySpacing.mode != 0};
    if (!targetList.empty()) {
        require(
            options.scan.progress &&
                selection.supportsTargets(!task.ultra && !options.scan.fast, reverse, options.addRightNumbers) &&
                !options.numbering.custom && options.numbering.format == L"(#E1)" && options.numbering.start == 1 &&
                options.numbering.chapter == 1 && options.numbering.section == 1 && (followSize || fixedSize),
            "TARGET_SELECTION_UNSUPPORTED");
        task.targetSourceSha = readBodyTargets(targetList, options);
        options.scan.exactTargets = true;
    }
    if (task.ultra) {
        require(!options.scan.fast && (reverse || fixedSize) && !options.selfTest && !options.stopTest &&
                    selection.allBodyFormulas(),
                "ULTRA_UNSUPPORTED_SETTINGS");
        require(!options.numbering.custom && options.numbering.format == L"(#E1)" && options.numbering.start == 1 &&
                    options.numbering.chapter == 1 && options.numbering.section == 1,
                "ULTRA_UNSUPPORTED_SETTINGS");
    }
    require(!reverse || task.eqp == L"bracket" || task.eqp == L"dollar",
            "Reverse display delimiter must be bracket or dollar");
    if (!task.immediate() && !reverse && !followSize && !fixedSize)
        require(GetFileAttributesW(task.eqp.c_str()) != INVALID_FILE_ATTRIBUTES, "Task EQP required");
}

void checkPaths(ConversionTask& task) {
    const auto& input = task.input;
    const auto& output = task.output;
    const auto& report = task.report;
    auto& options = task.options;
    options.legacyOutput = legacyWordFile(input);
    require(supportedWordFile(input) && supportedWordFile(output) && legacyWordFile(output) == options.legacyOutput,
            "DOC/DOCX input and matching output extension required");
    require(_wcsicmp(input.c_str(), output.c_str()) != 0 && _wcsicmp(output.c_str(), report.c_str()) != 0,
            "Distinct input/output/report paths required");
    require(GetFileAttributesW(output.c_str()) == INVALID_FILE_ATTRIBUTES, "Output already exists");
    require(GetFileAttributesW(report.c_str()) == INVALID_FILE_ATTRIBUTES, "Report already exists");
    if (options.selfTest)
        require(GetFileAttributesW((output + L".pdf").c_str()) == INVALID_FILE_ATTRIBUTES,
                "Test preview already exists");
    if (!options.legacyOutput)
        requireDocxZip(input);
}
} // namespace

void parseTaskOptions(int argc, wchar_t** argv, ConversionTask& task) {
    const auto flags = readFlags(argc, argv, task);
    configureNumbering(task, flags);
    if (!task.immediate())
        task.install = requireInstall(flags.explicitInstall);
    if (task.options.scan.progress)
        task.options.stopFile = absolutePath(argv[6]);
    task.input = absolutePath(argv[2]);
    task.output = absolutePath(argv[3]);
    task.report = absolutePath(argv[4]);
    configureSelection(task, argv[5], flags.targetList);
    checkPaths(task);
}
