#pragma once

#include <atomic>
#include <cstdint>
#include <string>
#include <vector>

namespace AppUpdater {
struct Release {
    std::wstring version;
    std::wstring downloadUrl;
    std::string sha256;
    std::uint64_t size = 0;
};

struct CheckResult {
    Release release;
    bool newer = false;
    std::wstring error;
};

struct PreparedUpdate {
    std::wstring directory;
    std::wstring readyEvent;
};

bool IsNewerVersion(const std::wstring& candidate, const std::wstring& current);
CheckResult ParseRelease(const std::string& response, const std::wstring& current);
CheckResult CheckLatest(const std::wstring& current, const std::atomic<bool>& running);
bool VerifyExecutable(const std::vector<unsigned char>& bytes, const Release& release);
PreparedUpdate Prepare(const Release& release, const std::wstring& target,
    const std::wstring& workingDirectory, const std::atomic<bool>& running,
    std::wstring& error);
bool Launch(const PreparedUpdate& prepared, std::wstring& error);
void Discard(const PreparedUpdate& prepared);
}
