// 无窗口入口。监管进程只收发 JSON，Word/MathType 仍由隔离的工作进程持有。
#include "worker_entry.h"
#include "agent_interface.h"
#include <io.h>
#include <fcntl.h>

int agentRequest(const wchar_t* path);

// 单独保留调用者的标准输出。旧工作进程的技术日志只落到每个任务自己的目录。
static int jsonOutput=-1;
void agentWriteLine(const std::string& json){
    const std::string line=json+"\n";
    const auto wrote=_write(jsonOutput,line.data(),static_cast<unsigned>(line.size()));
    require(wrote>=0&&static_cast<size_t>(wrote)==line.size(),"Write JSON result");
}
int agentRun(const std::vector<std::wstring>& arguments,const std::wstring& log,long timeout,std::string& failure){
    FILE* stream{};
    if(_wfreopen_s(&stream,log.c_str(),L"wb",stdout)!=0)throw std::runtime_error("TASK_LOG_UNAVAILABLE");
    require(SetEnvironmentVariableW(L"DOCX_MATH_TIMEOUT_SECONDS",std::to_wstring(timeout).c_str())!=0,"Set task timeout");
    agentFailure.clear();
    const auto code=superviseTaskArguments(arguments);
    std::fflush(stdout);
    failure=agentFailure;
    return code;
}

int wmain(int argc,wchar_t** argv){
    if(argc>3&&std::wstring(argv[1])==L"--task-run")return runMappedWorker(argc,argv);
    if(argc>1&&std::wstring(argv[1])==L"--describe")return agentDescribe(argc,argv);
    if(argc==2&&std::wstring(argv[1])==L"--help")return agentHelp();
    if(argc!=3||std::wstring(argv[1])!=L"--request"){
        std::puts("{\"Status\":\"FAILED\",\"ErrorCode\":\"INVALID_ARGUMENT\",\"Message\":\"Use --request <path|-> or --describe --json\"}");
        return 2;
    }
    SetEnvironmentVariableW(L"DOCX_MATH_GUI_COMMIT",nullptr);
    jsonOutput=_dup(_fileno(stdout));
    if(jsonOutput<0)return 1;
    _setmode(jsonOutput,_O_BINARY);
    const auto code=agentRequest(argv[2]);
    _close(jsonOutput);return code;
}
