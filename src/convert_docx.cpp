// 工作进程的入口负责进程初始化、退出码和错误上报。实际转换由任务控制器派发。
#include "core/task_workspace.h"
#include "conversion_timing.h"

int convertMain(int argc, wchar_t** argv) {
    setvbuf(stdout, nullptr, _IONBF, 0);
    ConversionTask task;
    if (!parseTaskMode(argc, argv, task.options))
        return 2;
    const auto initialized = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    if (FAILED(initialized))
        return 1;
    TaskWorkspace files(task);
    int code = 1;
    ConversionTimings timings;
    try {
        std::puts("UI_PHASE PREPARING");
        parseTaskOptions(argc, argv, task);
        files.prepare();
        runConversionTask(task, files, timings);
        code = 0;
    } catch (const std::exception& error) {
        taskError(error.what());
        std::printf("BATCH_CONVERSION_FAILED: %s\n", error.what());
    }
    timings.report();
    automationTimings.report();
    // 服务断连时先释放 COM 公寓，避免 OLE 存储的延迟释放阻止工作副本清理。
    const auto comReleaseStarted = GetTickCount64();
    std::puts("UI_PHASE COM_UNINITIALIZE");
    CoUninitialize();
    std::printf("COM_UNINITIALIZE_MS=%llu\n", GetTickCount64() - comReleaseStarted);
    return code;
}

int recoverPreferencesMain(const std::wstring& originalName);
#if !defined(DOCX_MATH_GUI) && !defined(DOCX_MATH_AGENT)
// 独立批处理入口保留；GUI 链接同一实现，工作模式不复制转换流程。
int wmain(int argc, wchar_t** argv) {
    if (argc > 3 && std::wstring(argv[1]) == L"--task-run") {
        try {
            TaskMapping mapping(argv[2], false);
            taskShared = mapping.state;
            const int code = std::wstring(argv[3]) == L"--worker-recover" && argc == 5
                                 ? recoverPreferencesMain(argv[4])
                                 : convertMain(argc - 2, argv + 2);
            taskShared = nullptr;
            return code;
        } catch (const std::exception& error) {
            taskError(error.what());
            return 1;
        }
    }
    return superviseTask(argc, argv);
}
#endif
