// 只供监管进程恢复本次作业登记的设置。
#include "equation_styles.h"
// 有界恢复进程只消费未知的 NEXT_EQN，再确认自然默认和全局偏好保持，绝不覆盖用户默认。
int recoverPreferencesMain(const std::wstring& originalName) {
    const auto initialized = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    if (FAILED(initialized))
        return 1;
    int code = 1;
    try {
        TaskMapping original(originalName, false);
        auto& originalState = *original.state;
        WordSession word;
        auto documents = get(word.application.Get(), L"Documents");
        word.document = asObject(invoke(documents.Get(), L"Add", DISPATCH_METHOD));
        word.verifyOwnership();
        invoke(word.application.Get(), L"Visible", DISPATCH_PROPERTYPUT, {false});
        invoke(word.application.Get(), L"DisplayAlerts", DISPATCH_PROPERTYPUT, {0L});
        invoke(word.application.Get(), L"AutomationSecurity", DISPATCH_PROPERTYPUT, {3L});
        if (originalState.linksChanged) {
            invoke(get(word.application.Get(), L"Options").Get(), L"UpdateLinksAtOpen", DISPATCH_PROPERTYPUT,
                   {originalState.originalLinks});
            InterlockedExchange(&originalState.linksChanged, 0);
            std::puts("WORD_OPTIONS_RECOVERY_PASSED");
        }
        if (originalState.pendingPrefs) {
            const auto& record = originalState.recovery;
            require(record.nativeLength && record.nativeLength <= TaskNativeCapacity,
                    "Recover only recorded preference baseline");
            MathTypeApi api(record.install);
            std::puts("UI_PHASE CONNECTING_MATHTYPE");
            require(api.init(0, 10) > 0, "Initialize preference recovery API");
            api.initialized = true;
            taskMathTypeConnected();
            require(readDefaultPrefs(api) == record.defaults, "User defaults changed; refuse preference recovery");
            const auto consumed = inspectStyle(emptyEquation(api, word));
            if (originalState.expectedPendingLength) {
                const auto expected = inspectStyle(std::vector<unsigned char>(
                    originalState.expectedPendingNative,
                    originalState.expectedPendingNative + originalState.expectedPendingLength));
                const auto natural =
                    inspectStyle(std::vector<unsigned char>(record.native, record.native + record.nativeLength));
                require((consumed.inlineEquation == expected.inlineEquation && consumed.sizes == expected.sizes &&
                         consumed.styles == expected.styles) ||
                            (consumed.inlineEquation == natural.inlineEquation && consumed.sizes == natural.sizes &&
                             consumed.styles == natural.styles),
                        "Recovered pending equation has task or natural style");
                std::puts("PENDING_STYLE_CONSUMPTION_VERIFIED");
            }
            requireStyle(
                inspectStyle(emptyEquation(api, word)),
                inspectStyle(std::vector<unsigned char>(record.native, record.native + record.nativeLength)));
            require(readDefaultPrefs(api) == record.defaults, "Global preferences unchanged after recovery");
            if (taskShared)
                InterlockedExchange(&taskShared->mathReady, 0);
            std::puts("UI_PHASE TERMINATING_MATHTYPE");
            require(api.term() == 0, "Terminate preference recovery API");
            api.initialized = false;
            InterlockedExchange(&originalState.pendingPrefs, 0);
            std::puts("PREFERENCE_RECOVERY_PASSED");
        }
        word.shutdown();
        code = 0;
    } catch (const std::exception& error) {
        taskError(error.what());
        std::printf("PREFERENCE_RECOVERY_FAILED: %s\n", error.what());
    }
    CoUninitialize();
    return code;
}
