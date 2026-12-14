// 两个前端共用相同的只读扫描、任务监管和偏好恢复入口。
#pragma once
#include "scan_file.h"
#include "body_conversion.h"

int convertMain(int argc,wchar_t** argv);
int recoverPreferencesMain(const std::wstring& originalName);

inline int scanWorker(int argc,wchar_t** argv) {
    const bool exactTargets=argc==7&&std::wstring(argv[4])==L"forward"&&std::wstring(argv[6])==L"--exact-targets";
    if((argc<4||argc>6)&&!exactTargets)return 2;
    if(argc>=5&&std::wstring(argv[4])!=L"reverse"&&std::wstring(argv[4])!=L"forward")return 2;
    setvbuf(stdout,nullptr,_IONBF,0);const auto initialized=CoInitializeEx(nullptr,COINIT_APARTMENTTHREADED);if(FAILED(initialized))return 1;
    int code=1;
    try {
        ScanOptions options;options.exactTargets=exactTargets;
        const auto result=scanReadOnlyFile(absolutePath(argv[2]),absolutePath(argv[3]),argc>=5&&std::wstring(argv[4])==L"reverse"?scanReverseDocument:scanDocument,options);
        emitGuiScan(result);code=0;
    } catch(const std::exception& error){taskError(error.what());}
    CoUninitialize();return code;
}

inline int runMappedWorker(int argc,wchar_t** argv){
    try {
        TaskMapping mapping(argv[2],false);
        taskShared=mapping.state;
        const std::wstring mode=argv[3];
        const int code=mode==L"--worker-recover"&&argc==5?recoverPreferencesMain(argv[4]):
            mode==L"--worker-scan"?scanWorker(argc-2,argv+2):convertMain(argc-2,argv+2);
        taskShared=nullptr;
        return code;
    }catch(const std::exception& error){
        taskShared=nullptr;
        taskError(error.what());return 1;
    }
}
