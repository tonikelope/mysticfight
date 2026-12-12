#include "AppUpdater.h"

#include <algorithm>
#include <array>
#include <fstream>
#include <memory>
#include <stdexcept>
#define NOMINMAX
#include <windows.h>
#include <winhttp.h>
#include <bcrypt.h>
#include <nlohmann/json.hpp>

#pragma comment(lib, "winhttp.lib")
#pragma comment(lib, "bcrypt.lib")

namespace AppUpdater {
namespace {
constexpr std::size_t MaximumDownloadBytes = 32 * 1024 * 1024;
const std::wstring ReleaseBase = L"https://github.com/tonikelope/mysticfight/releases/download/";

struct InternetCloser {
    void operator()(void* handle) const { if (handle) WinHttpCloseHandle(handle); }
};
using InternetHandle = std::unique_ptr<void, InternetCloser>;

bool ParseVersion(const std::wstring& text, std::array<unsigned, 4>& parts) {
    parts = {};
    std::size_t position = !text.empty() && text[0] == L'v' ? 1 : 0;
    for (std::size_t component = 0; component < parts.size(); ++component) {
        const std::size_t start = position;
        while (position < text.size() && text[position] >= L'0' && text[position] <= L'9') {
            parts[component] = parts[component] * 10 + (text[position++] - L'0');
            if (parts[component] > 65535) return false;
        }
        if (position == start) return false;
        if (position == text.size()) return true;
        if (text[position++] != L'.') return false;
    }
    return false;
}

std::wstring AsciiWide(const std::string& text) {
    if (std::any_of(text.begin(), text.end(), [](unsigned char ch) { return ch > 127; })) {
        throw std::runtime_error("Non-ASCII release field");
    }
    return std::wstring(text.begin(), text.end());
}

std::vector<unsigned char> Fetch(const std::wstring& url, std::size_t limit,
    const std::atomic<bool>& running) {
    URL_COMPONENTS components = { sizeof(components) };
    components.dwHostNameLength = static_cast<DWORD>(-1);
    components.dwUrlPathLength = static_cast<DWORD>(-1);
    if (!WinHttpCrackUrl(url.c_str(), 0, 0, &components) ||
        components.nScheme != INTERNET_SCHEME_HTTPS) throw std::runtime_error("Invalid update URL");
    const std::wstring host(components.lpszHostName, components.dwHostNameLength);
    const std::wstring path(components.lpszUrlPath, components.dwUrlPathLength);
    InternetHandle session(WinHttpOpen(L"MysticFight-Updater", WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
        WINHTTP_NO_PROXY_NAME, WINHTTP_NO_PROXY_BYPASS, 0));
    if (!session) throw std::runtime_error("Cannot create update session");
    if (!WinHttpSetTimeouts(session.get(), 5000, 5000, 5000, 5000)) {
        throw std::runtime_error("Cannot set update connection timeouts");
    }
    InternetHandle connection(WinHttpConnect(session.get(), host.c_str(), INTERNET_DEFAULT_HTTPS_PORT, 0));
    if (!connection) throw std::runtime_error("Cannot connect to GitHub");
    InternetHandle request(WinHttpOpenRequest(connection.get(), L"GET", path.c_str(), nullptr,
        WINHTTP_NO_REFERER, WINHTTP_DEFAULT_ACCEPT_TYPES, WINHTTP_FLAG_SECURE));
    if (!request) throw std::runtime_error("Cannot create update request");
    DWORD redirects = WINHTTP_OPTION_REDIRECT_POLICY_DISALLOW_HTTPS_TO_HTTP;
    if (!WinHttpSetOption(request.get(), WINHTTP_OPTION_REDIRECT_POLICY, &redirects, sizeof(redirects))) {
        throw std::runtime_error("Cannot restrict update redirects to HTTPS");
    }
    if (!running || !WinHttpSendRequest(request.get(), L"Accept: application/vnd.github+json\r\n",
        static_cast<DWORD>(-1), WINHTTP_NO_REQUEST_DATA, 0, 0, 0) ||
        !WinHttpReceiveResponse(request.get(), nullptr)) throw std::runtime_error("GitHub request failed");
    DWORD status = 0, statusBytes = sizeof(status);
    if (!WinHttpQueryHeaders(request.get(), WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
        WINHTTP_HEADER_NAME_BY_INDEX, &status, &statusBytes, WINHTTP_NO_HEADER_INDEX) || status != 200) {
        throw std::runtime_error("GitHub HTTP " + std::to_string(status));
    }
    const ULONGLONG deadline = GetTickCount64() + 60000;
    std::vector<unsigned char> response;
    std::array<unsigned char, 4096> buffer{};
    while (running && GetTickCount64() < deadline) {
        DWORD read = 0;
        if (!WinHttpReadData(request.get(), buffer.data(), static_cast<DWORD>(buffer.size()), &read)) {
            throw std::runtime_error("Update download failed");
        }
        if (read == 0) return response;
        if (response.size() + read > limit) throw std::runtime_error("Update exceeds the size limit");
        response.insert(response.end(), buffer.begin(), buffer.begin() + read);
    }
    throw std::runtime_error("Update request cancelled or timed out");
}

std::wstring PsLiteral(const std::wstring& text) {
    std::wstring result = L"'";
    for (const wchar_t ch : text) {
        result.push_back(ch);
        if (ch == L'\'') result.push_back(ch);
    }
    return result + L"'";
}

void WriteUtf8Script(const std::wstring& path, const std::wstring& text) {
    const int size = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, text.data(),
        static_cast<int>(text.size()), nullptr, 0, nullptr, nullptr);
    if (size <= 0) throw std::runtime_error("Cannot encode update helper");
    std::string utf8(static_cast<std::size_t>(size), '\0');
    WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, text.data(), static_cast<int>(text.size()),
        utf8.data(), size, nullptr, nullptr);
    std::ofstream output(path, std::ios::binary);
    output.write("\xef\xbb\xbf", 3);
    output.write(utf8.data(), utf8.size());
    output.close();
    if (!output) throw std::runtime_error("Cannot save update helper");
}
}

bool IsNewerVersion(const std::wstring& candidate, const std::wstring& current) {
    std::array<unsigned, 4> next{}, installed{};
    return ParseVersion(candidate, next) && ParseVersion(current, installed) && next > installed;
}

CheckResult ParseRelease(const std::string& response, const std::wstring& current) {
    const auto release = nlohmann::json::parse(response);
    if (release.at("draft").get<bool>() || release.at("prerelease").get<bool>()) {
        throw std::runtime_error("Expected a stable published release");
    }
    CheckResult result;
    result.release.version = AsciiWide(release.at("tag_name").get<std::string>());
    std::array<unsigned, 4> version{};
    if (!ParseVersion(result.release.version, version)) throw std::runtime_error("Invalid release version");
    result.newer = IsNewerVersion(result.release.version, current);
    for (const auto& asset : release.at("assets")) {
        if (asset.at("name") != "MysticFight.exe") continue;
        result.release.downloadUrl = AsciiWide(asset.at("browser_download_url").get<std::string>());
        result.release.sha256 = asset.at("digest").get<std::string>();
        result.release.size = asset.at("size").get<std::uint64_t>();
        if (result.release.downloadUrl != ReleaseBase + result.release.version + L"/MysticFight.exe" ||
            result.release.sha256.size() != 71 || result.release.sha256.substr(0, 7) != "sha256:" ||
            result.release.sha256.find_first_not_of("0123456789abcdef", 7) != std::string::npos ||
            result.release.size < 1024 || result.release.size > MaximumDownloadBytes) {
            throw std::runtime_error("Invalid release asset metadata");
        }
        return result;
    }
    throw std::runtime_error("The release has no MysticFight.exe asset");
}

CheckResult CheckLatest(const std::wstring& current, const std::atomic<bool>& running) {
    try {
        const auto bytes = Fetch(L"https://api.github.com/repos/tonikelope/mysticfight/releases/latest",
            1024 * 1024, running);
        return ParseRelease(std::string(bytes.begin(), bytes.end()), current);
    }
    catch (const std::exception& exception) {
        CheckResult result;
        const std::string detail = exception.what();
        result.error = L"Could not check GitHub for updates. " + std::wstring(detail.begin(), detail.end());
        return result;
    }
}

bool VerifyExecutable(const std::vector<unsigned char>& bytes, const Release& release) {
    if (bytes.size() != release.size || bytes.size() < 64 || bytes[0] != 'M' || bytes[1] != 'Z') return false;
    DWORD peOffset = 0;
    memcpy(&peOffset, bytes.data() + 0x3c, sizeof(peOffset));
    if (peOffset > bytes.size() - 6 || memcmp(bytes.data() + peOffset, "PE\0\0\x64\x86", 6) != 0) return false;
    std::array<unsigned char, 32> digest{};
    if (BCryptHash(BCRYPT_SHA256_ALG_HANDLE, nullptr, 0,
        const_cast<unsigned char*>(bytes.data()), static_cast<ULONG>(bytes.size()),
        digest.data(), static_cast<ULONG>(digest.size())) < 0) return false;
    const char* hex = "0123456789abcdef";
    std::string computed = "sha256:";
    for (const unsigned char value : digest) {
        computed.push_back(hex[value >> 4]);
        computed.push_back(hex[value & 15]);
    }
    return computed == release.sha256;
}

void Discard(const PreparedUpdate& prepared) {
    if (prepared.directory.empty()) return;
    DeleteFileW((prepared.directory + L"\\MysticFight.exe").c_str());
    DeleteFileW((prepared.directory + L"\\apply.ps1").c_str());
    // A recovery backup is retained if an update did not finish successfully.
    RemoveDirectoryW(prepared.directory.c_str());
}

PreparedUpdate Prepare(const Release& release, const std::wstring& target,
    const std::wstring& workingDirectory, const std::atomic<bool>& running,
    std::wstring& error) {
    PreparedUpdate prepared;
    try {
        const auto bytes = Fetch(release.downloadUrl, MaximumDownloadBytes, running);
        if (!VerifyExecutable(bytes, release)) throw std::runtime_error("Update hash or PE validation failed");
        GUID id{};
        if (FAILED(CoCreateGuid(&id))) throw std::runtime_error("Cannot name update staging directory");
        wchar_t identifier[40]{};
        if (StringFromGUID2(id, identifier, static_cast<int>(std::size(identifier))) == 0) {
            throw std::runtime_error("Cannot format update staging identifier");
        }
        const std::size_t slash = target.find_last_of(L"\\/");
        if (slash == std::wstring::npos) throw std::runtime_error("Invalid executable path");
        prepared.directory = target.substr(0, slash + 1) + L".MysticFight-update-" + identifier;
        if (!CreateDirectoryW(prepared.directory.c_str(), nullptr)) {
            prepared.directory.clear();
            throw std::runtime_error("Cannot create staging directory next to MysticFight");
        }
        const std::wstring staged = prepared.directory + L"\\MysticFight.exe";
        prepared.readyEvent = L"Local\\MysticFight-update-ready-" + std::wstring(identifier);
        std::ofstream output(staged, std::ios::binary);
        output.write(reinterpret_cast<const char*>(bytes.data()), bytes.size());
        output.close();
        if (!output || !running) throw std::runtime_error("Cannot save update executable");
        const std::wstring backup = prepared.directory + L"\\previous.exe";
        const std::wstring digest(release.sha256.begin() + 7, release.sha256.end());
        FILETIME created{}, exited{}, kernel{}, user{};
        if (!GetProcessTimes(GetCurrentProcess(), &created, &exited, &kernel, &user)) {
            throw std::runtime_error("Cannot identify current application process");
        }
        const ULONGLONG creationTime = (static_cast<ULONGLONG>(created.dwHighDateTime) << 32) | created.dwLowDateTime;
        std::wstring script = L"$ErrorActionPreference='Stop'\n$target=" + PsLiteral(target) +
            L"\n$staged=" + PsLiteral(staged) + L"\n$backup=" + PsLiteral(backup) +
            L"\n$working=" + PsLiteral(workingDirectory) + L"\n$directory=" + PsLiteral(prepared.directory) +
            L"\n$readyName=" + PsLiteral(prepared.readyEvent) +
            L"\n$expected=" + PsLiteral(digest) + L"\n$parentId=" + std::to_wstring(GetCurrentProcessId()) +
            L"\n$parentCreated=" + std::to_wstring(creationTime) + L"\n";
        script += LR"PS(
$replacing=$false
$parentExited=$false
function FileHash([string]$path) {
    $stream=[IO.File]::OpenRead($path)
    $sha=[Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-','') }
    finally { $stream.Dispose(); $sha.Dispose() }
}
try {
    $ready=[Threading.EventWaitHandle]::OpenExisting($readyName)
    [void]$ready.Set()
    $ready.Dispose()
    $parent=$null
    try { $parent=[Diagnostics.Process]::GetProcessById($parentId) } catch [ArgumentException] {}
    if ($parent) {
        try {
            if ($parent.StartTime.ToUniversalTime().ToFileTimeUtc() -eq $parentCreated) {
                if (!$parent.WaitForExit(30000)) { throw 'MysticFight is still running. Update cancelled.' }
            }
        } catch [InvalidOperationException] {
            # The process can finish between looking it up and opening its handle.
        } catch [ComponentModel.Win32Exception] {
            if (!$parent.HasExited) { throw }
        }
        $parent.Dispose()
    }
    $parentExited=$true
    if ((FileHash $staged) -ne $expected) {
        throw 'Downloaded executable failed SHA-256 verification.'
    }
    [IO.File]::Copy($target,$backup,$false)
    $replacing=$true
    $deadline=[DateTime]::UtcNow.AddSeconds(15)
    while ($true) {
        try { [IO.File]::Copy($staged,$target,$true); break }
        catch [IO.IOException] { if ([DateTime]::UtcNow -ge $deadline) { throw }; [Threading.Thread]::Sleep(100) }
    }
    if ((FileHash $target) -ne $expected) {
        throw 'Installed executable failed SHA-256 verification.'
    }
    $start=[Diagnostics.ProcessStartInfo]::new()
    $start.FileName=$target
    $start.WorkingDirectory=$working
    $start.UseShellExecute=$false
    $process=[Diagnostics.Process]::Start($start)
    if (!$process) { throw 'Could not restart MysticFight.' }
    if ($process.WaitForExit(2000)) { throw 'The updated MysticFight exited during startup.' }
    $process.Dispose()
    try { [IO.File]::Delete($backup) } catch {}
} catch {
    $failure=$_.Exception.Message
    if ($parentExited) {
        try {
            if ($replacing) { [IO.File]::Copy($backup,$target,$true) }
            $start=[Diagnostics.ProcessStartInfo]::new()
            $start.FileName=$target
            $start.WorkingDirectory=$working
            $start.UseShellExecute=$false
            $restored=[Diagnostics.Process]::Start($start)
            if ($restored) { $restored.Dispose() }
        } catch { $failure += "`nRecovery copy: $backup" }
    }
    [void][Reflection.Assembly]::LoadWithPartialName('PresentationFramework')
    [Windows.MessageBox]::Show($failure,'MysticFight update','OK','Error') | Out-Null
} finally {
    try { [IO.File]::Delete($staged) } catch {}
    try { [IO.File]::Delete($PSCommandPath) } catch {}
    try { [IO.Directory]::Delete($directory,$false) } catch {}
}
)PS";
        WriteUtf8Script(prepared.directory + L"\\apply.ps1", script);
        return prepared;
    }
    catch (...) {
        Discard(prepared);
        error = L"Could not download or verify the update. Check your connection and installation-folder permissions.";
        return {};
    }
}

bool Launch(const PreparedUpdate& prepared, std::wstring& error) {
    error = L"Could not start the update helper.";
    wchar_t system[MAX_PATH]{};
    if (!GetSystemDirectoryW(system, MAX_PATH) || prepared.directory.empty() || prepared.readyEvent.empty()) return false;
    HANDLE ready = CreateEventW(nullptr, TRUE, FALSE, prepared.readyEvent.c_str());
    if (!ready) return false;
    const std::wstring powershell = std::wstring(system) + L"\\WindowsPowerShell\\v1.0\\powershell.exe";
    const std::wstring command = L"\"" + powershell +
        L"\" -NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File \"" +
        prepared.directory + L"\\apply.ps1\"";
    std::vector<wchar_t> arguments(command.begin(), command.end());
    arguments.push_back(L'\0');
    STARTUPINFOW startup = { sizeof(startup) };
    PROCESS_INFORMATION process{};
    if (!CreateProcessW(powershell.c_str(), arguments.data(), nullptr, nullptr, FALSE,
        CREATE_NO_WINDOW, nullptr, nullptr, &startup, &process)) {
        CloseHandle(ready);
        return false;
    }
    CloseHandle(process.hThread);
    HANDLE waits[] = { ready, process.hProcess };
    const DWORD result = WaitForMultipleObjects(2, waits, FALSE, 15000);
    if (result != WAIT_OBJECT_0) {
        // Keep MysticFight running if policy, antivirus or a failed helper
        // startup prevents it from acknowledging readiness for the hand-off.
        TerminateProcess(process.hProcess, 1);
        CloseHandle(process.hProcess);
        CloseHandle(ready);
        error = L"The update helper did not become ready. MysticFight is still running.";
        return false;
    }
    CloseHandle(process.hProcess);
    CloseHandle(ready);
    error.clear();
    return true;
}
}
