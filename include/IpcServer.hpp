#pragma once

// -----------------------------------------------------------------------------
// The named-pipe IPC server that lives inside pckvm.exe.
//
// Runs a small pool of worker threads, each owning one pipe instance and looping
// connect -> read one JSON message -> dispatch -> write one JSON reply ->
// disconnect. All I/O is overlapped and gated by a stop event so shutdown never
// hangs (RV5). The pipe is created with an explicit DACL (current user + SYSTEM)
// and rejects remote clients (RV4).
// -----------------------------------------------------------------------------

#include <windows.h>

#include <atomic>
#include <mutex>
#include <string>
#include <thread>
#include <vector>

class IpcHost;

class IpcServer {
public:
    IpcServer(IpcHost& host, std::string instance, unsigned long sessionId);
    ~IpcServer();

    IpcServer(const IpcServer&) = delete;
    IpcServer& operator=(const IpcServer&) = delete;

    // Creates the pipe instances and starts the worker threads. Returns false
    // (and logs) if the pipe could not be created.
    bool start();

    // Signals the workers to stop, cancels in-flight I/O, and joins.
    void stop();

    const std::string& pipePath() const { return pipePath_; }
    const std::string& instance() const { return instance_; }

private:
    void workerLoop(std::size_t index);
    std::string dispatch(const std::string& rawRequest);

    IpcHost& host_;
    std::string instance_;
    unsigned long sessionId_;
    std::string pipePath_;

    std::vector<std::thread> workers_;
    std::vector<HANDLE> pipes_;
    HANDLE stopEvent_ = nullptr;
    std::atomic<bool> running_{false};

    // Serializes actual command execution across worker threads (RV5): pipe I/O
    // is concurrent, but one command runs at a time so shared state stays sane.
    std::mutex execMutex_;

    static constexpr std::size_t kPipeInstances = 4;
    static constexpr DWORD kIoTimeoutMs = 15000;
};
