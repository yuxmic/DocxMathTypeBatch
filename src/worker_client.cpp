// 保留原有独立进程和句柄白名单；本模块不创建 Word 或绘制资源。
#include "worker_client.h"
#include "word_automation.h"
#include "worker_protocol.h"
#include <climits>
#include <sstream>
// 保留诊断末尾，防止长批次日志无限占用内存；失败原因通常位于末尾。
void appendWorkerLog(std::string& log, const std::string& line) {
    log += line;
    log += "\r\n";
    if (log.size() > MaximumLogBytes) {
        const std::string notice = "[Earlier log truncated; keeping the last 256 KiB]\r\n";
        size_t start = log.size() - (MaximumLogBytes - notice.size());
        const auto newline = log.find('\n', start);
        if (newline != std::string::npos && newline + 1 < log.size())
            start = newline + 1;
        log.erase(0, start);
        log.insert(0, notice);
    }
}

std::wstring fromUtf8(const std::string& bytes) {
    if (bytes.empty())
        return {};
    require(bytes.size() <= INT_MAX, "UTF-8 worker record bounds");
    const int length = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, bytes.data(),
                                           static_cast<int>(bytes.size()), nullptr, 0);
    require(length > 0, "Valid UTF-8 worker record");
    std::wstring value(static_cast<size_t>(length), L'\0');
    require(MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, bytes.data(), static_cast<int>(bytes.size()),
                                value.data(), length) == length,
            "Decode worker record");
    return value;
}

WorkerClient::~WorkerClient() {
    join();
}
void WorkerClient::join() {
    if (thread.joinable())
        thread.join();
}
void WorkerClient::start(HWND target,
                         const std::wstring& program,
                         const std::vector<std::wstring>& arguments,
                         bool trace) {
    join();
    thread = std::thread([target, program, arguments, trace]() {
        HANDLE read = nullptr, write = nullptr, nul = INVALID_HANDLE_VALUE;
        PROCESS_INFORMATION process{};
        DWORD code = 1;
        std::string log;
        auto post = [&](const std::string& line) {
            appendWorkerLog(log, line);
            if (!trace && line.rfind("UI_", 0) != 0 && line.rfind("CONVERT_PROGRESS", 0) != 0 &&
                line.rfind("OWNED_WORD_PID=", 0) != 0)
                return;
            auto value = std::make_unique<std::string>(line);
            if (PostMessageW(target, WorkerLine, 0, reinterpret_cast<LPARAM>(value.get())))
                value.release();
        };
        try {
            SECURITY_ATTRIBUTES security{sizeof(security), nullptr, TRUE};
            require(CreatePipe(&read, &write, &security, 0) != 0 &&
                        SetHandleInformation(read, HANDLE_FLAG_INHERIT, 0) != 0,
                    "Create worker output pipe");
            nul = CreateFileW(L"NUL", GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, &security, OPEN_EXISTING,
                              FILE_ATTRIBUTE_NORMAL, nullptr);
            require(nul != INVALID_HANDLE_VALUE, "Close worker standard input");
            STARTUPINFOW start{sizeof(start)};
            start.dwFlags = STARTF_USESTDHANDLES | STARTF_USESHOWWINDOW;
            start.wShowWindow = SW_HIDE;
            start.hStdInput = nul;
            start.hStdOutput = write;
            start.hStdError = write;
            std::wstring command = taskQuote(program);
            for (const auto& argument : arguments)
                command += L" " + taskQuote(argument);
            // STARTUPINFOEX 将可继承句柄限制为管道与 NUL，避免并发实例泄露其他句柄。
            SIZE_T bytes{};
            InitializeProcThreadAttributeList(nullptr, 1, 0, &bytes);
            std::vector<unsigned char> storage(bytes);
            auto attributes = reinterpret_cast<LPPROC_THREAD_ATTRIBUTE_LIST>(storage.data());
            require(InitializeProcThreadAttributeList(attributes, 1, 0, &bytes) != 0,
                    "Worker handle inheritance list");
            HANDLE handles[] = {write, nul};
            const bool updated = UpdateProcThreadAttribute(attributes, 0, PROC_THREAD_ATTRIBUTE_HANDLE_LIST,
                                                           handles, sizeof(handles), nullptr, nullptr) != 0;
            STARTUPINFOEXW extended{};
            extended.StartupInfo = start;
            extended.StartupInfo.cb = sizeof(extended);
            extended.lpAttributeList = attributes;
            const bool started = updated && CreateProcessW(program.c_str(), command.data(), nullptr, nullptr, TRUE,
                                                           CREATE_NO_WINDOW | EXTENDED_STARTUPINFO_PRESENT, nullptr,
                                                           nullptr, &extended.StartupInfo, &process) != 0;
            DeleteProcThreadAttributeList(attributes);
            require(started, "Start isolated native worker");
            CloseHandle(process.hThread);
            process.hThread = nullptr;
            CloseHandle(write);
            write = nullptr;
            CloseHandle(nul);
            nul = INVALID_HANDLE_VALUE;
            std::string pending;
            char buffer[4096];
            DWORD count{};
            bool oversized = false;
            while (ReadFile(read, buffer, sizeof(buffer), &count, nullptr) && count) {
                pending.append(buffer, count);
                size_t newline{};
                while ((newline = pending.find('\n')) != std::string::npos) {
                    auto line = pending.substr(0, newline);
                    while (!line.empty() && line.back() == '\r')
                        line.pop_back();
                    post(line);
                    pending.erase(0, newline + 1);
                }
                if (pending.size() > 4 * 1024 * 1024) {
                    pending.clear();
                    oversized = true;
                }
            }
            if (!pending.empty())
                post(pending);
            post("UI_PHASE WAIT_WORKER_EXIT");
            WaitForSingleObject(process.hProcess, INFINITE);
            require(GetExitCodeProcess(process.hProcess, &code) != 0, "Read worker exit code");
            if (oversized) {
                post("UI_ERROR " + wireHex("Worker output exceeded record bounds"));
                code = 1;
            }
        } catch (const std::exception& exception) {
            post("UI_ERROR " + wireHex(exception.what()));
        }
        if (read)
            CloseHandle(read);
        if (write)
            CloseHandle(write);
        if (nul != INVALID_HANDLE_VALUE)
            CloseHandle(nul);
        if (process.hThread)
            CloseHandle(process.hThread);
        if (process.hProcess)
            CloseHandle(process.hProcess);
        auto savedLog = std::make_unique<std::string>(std::move(log));
        if (PostMessageW(target, WorkerLog, 0, reinterpret_cast<LPARAM>(savedLog.get())))
            savedLog.release();
        PostMessageW(target, WorkerDone, code, 0);
    });
}
