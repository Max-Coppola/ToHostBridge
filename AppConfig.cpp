#include "AppConfig.h"
#include "Logger.h"
#include <windows.h>
#include <winternl.h>
#include <shlobj.h>
#include <cstdio>
#include <iostream>

#include <winrt/Windows.Foundation.h>
#include <winrt/Windows.ApplicationModel.h>

bool AppConfigManager::IsWindows10OrGreater() {
    typedef NTSTATUS(WINAPI* RtlGetVersionFn)(PRTL_OSVERSIONINFOW);
    auto fn = (RtlGetVersionFn)GetProcAddress(GetModuleHandleW(L"ntdll.dll"), "RtlGetVersion");
    if (!fn) return false;
    RTL_OSVERSIONINFOW info = {};
    info.dwOSVersionInfoSize = sizeof(info);
    fn(&info);
    return info.dwMajorVersion >= 10;
}

bool AppConfigManager::IsPackagedProcess() {
    typedef LONG(WINAPI* GetCurrentPackageFullNameFn)(UINT32*, PWSTR);
    static auto fn = (GetCurrentPackageFullNameFn)GetProcAddress(
        GetModuleHandleW(L"kernel32.dll"), "GetCurrentPackageFullName");
    if (!fn) return false;
    UINT32 length = 0;
    LONG result = fn(&length, NULL);
    return result == ERROR_INSUFFICIENT_BUFFER;
}

// Wide, because a Windows user name can have letters the system's ANSI code page lacks
static std::wstring ExePath() {
    std::wstring path(32768, L'\0');
    path.resize(GetModuleFileNameW(NULL, path.data(), static_cast<DWORD>(path.size())));
    return path;
}

static std::wstring LocalAppData() {
    PWSTR path = NULL;
    std::wstring result;
    if (SHGetKnownFolderPath(FOLDERID_LocalAppData, 0, NULL, &path) == S_OK) result = path;
    CoTaskMemFree(path);
    return result;
}

std::wstring AppConfigManager::GetIniPath() {
    static const std::wstring path = [] {
        if (IsPackagedProcess()) {
            const std::wstring base = LocalAppData();
            if (!base.empty()) {
                const std::wstring dir = base + L"\\ToHostBridge";
                CreateDirectoryW(dir.c_str(), NULL);
                return dir + L"\\settings.ini";
            }
        }
        const std::wstring exe = ExePath();
        return exe.substr(0, exe.find_last_of(L"\\/")) + L"\\settings.ini";
    }();
    return path;
}

bool AppConfigManager::HasSettings() {
    return GetFileAttributesW(GetIniPath().c_str()) != INVALID_FILE_ATTRIBUTES;
}

const std::wstring& AppConfigManager::SbvmidiSetup() {
    static const std::wstring path = [] {
        const std::wstring exe = ExePath();
        const std::wstring setup = exe.substr(0, exe.find_last_of(L"\\/")) + L"\\sbvmidi-setup.exe";
        return GetFileAttributesW(setup.c_str()) != INVALID_FILE_ATTRIBUTES ? setup : std::wstring();
    }();
    return path;
}

void AppConfigManager::BringSettingsFromDefaultFolder() {
    if (IsPackagedProcess() || HasSettings()) return;
    // Only for a copy the installer put here, not for one started from anywhere
    wchar_t installed[1024] = L"";
    DWORD size = sizeof(installed);
    if (RegGetValueW(HKEY_CURRENT_USER, L"Software\\MaxCoppola\\ToHostBridge", L"InstallFolder",
                     RRF_RT_REG_SZ, nullptr, installed, &size) != ERROR_SUCCESS) return;
    if (_wcsicmp((std::wstring(installed) + L"settings.ini").c_str(), GetIniPath().c_str()) != 0) return;
    CopyFileW((LocalAppData() + L"\\ToHost Bridge\\settings.ini").c_str(), GetIniPath().c_str(), TRUE);
}

namespace {
    // The file stays in the ANSI code page, as every version wrote it. Only its path is wide.
    std::wstring FromAnsi(const std::string& s) {
        std::wstring w(MultiByteToWideChar(CP_ACP, 0, s.data(), static_cast<int>(s.size()), nullptr, 0), L'\0');
        MultiByteToWideChar(CP_ACP, 0, s.data(), static_cast<int>(s.size()), w.data(), static_cast<int>(w.size()));
        return w;
    }

    void WriteIni(const char* section, const std::string& key, const std::string& value) {
        WritePrivateProfileStringW(FromAnsi(section).c_str(), FromAnsi(key).c_str(), FromAnsi(value).c_str(),
                                   AppConfigManager::GetIniPath().c_str());
    }

    std::string ReadIni(const char* section, const std::string& key, const char* fallback = "") {
        std::vector<wchar_t> buf(32768);
        const DWORD len = GetPrivateProfileStringW(FromAnsi(section).c_str(), FromAnsi(key).c_str(), FromAnsi(fallback).c_str(),
                                                   buf.data(), static_cast<DWORD>(buf.size()), AppConfigManager::GetIniPath().c_str());
        std::string s(WideCharToMultiByte(CP_ACP, 0, buf.data(), len, nullptr, 0, nullptr, nullptr), '\0');
        WideCharToMultiByte(CP_ACP, 0, buf.data(), len, s.data(), static_cast<int>(s.size()), nullptr, nullptr);
        return s;
    }

    int ReadIniInt(const char* section, const std::string& key, int fallback) {
        return static_cast<int>(GetPrivateProfileIntW(FromAnsi(section).c_str(), FromAnsi(key).c_str(), fallback,
                                                      AppConfigManager::GetIniPath().c_str()));
    }
}

// Backend picked on the installer's "Virtual MIDI cable" page, used until the
// user changes it in Settings. 0 (Auto) when the app was not installed by the MSI.
int AppConfigManager::GetInstallerMidiBackend() {
    DWORD value = 0, size = sizeof(value), type = 0;
    if (RegGetValueA(HKEY_CURRENT_USER, "Software\\MaxCoppola\\ToHostBridge", "MidiBackend",
                     RRF_RT_REG_DWORD | RRF_RT_REG_SZ, &type, nullptr, nullptr) != ERROR_SUCCESS) {
        return 0;
    }
    if (type == REG_DWORD) {
        if (RegGetValueA(HKEY_CURRENT_USER, "Software\\MaxCoppola\\ToHostBridge", "MidiBackend",
                         RRF_RT_REG_DWORD, nullptr, &value, &size) == ERROR_SUCCESS) {
            return static_cast<int>(value);
        }
        return 0;
    }
    char sz[16] = "";
    DWORD szLen = sizeof(sz);
    if (RegGetValueA(HKEY_CURRENT_USER, "Software\\MaxCoppola\\ToHostBridge", "MidiBackend",
                     RRF_RT_REG_SZ, nullptr, sz, &szLen) == ERROR_SUCCESS) {
        return atoi(sz);
    }
    return 0;
}

// Changes each time someone goes through the installer's cable page. An install
// that skipped the page (silent upgrade, repair) writes "none".
std::string AppConfigManager::GetInstallerChoiceStamp() {
    char sz[128] = "";
    DWORD szLen = sizeof(sz);
    if (RegGetValueA(HKEY_CURRENT_USER, "Software\\MaxCoppola\\ToHostBridge", "CableChoiceStamp",
                     RRF_RT_REG_SZ, nullptr, sz, &szLen) != ERROR_SUCCESS) {
        return "";
    }
    std::string stamp(sz);
    return stamp == "none" ? "" : stamp;
}

namespace {
    struct LogColors { ImVec4 sys, in, out[7]; };

    const LogColors& DefaultLogColors(bool light) {
        static const LogColors dark{
            { 0.60f, 0.60f, 0.60f, 1.00f }, { 0.40f, 0.80f, 1.00f, 1.00f },
            { { 1.00f, 0.40f, 0.40f, 1.00f }, { 1.00f, 0.80f, 0.40f, 1.00f }, { 0.40f, 1.00f, 0.40f, 1.00f },
              { 0.80f, 0.40f, 1.00f, 1.00f }, { 0.40f, 1.00f, 1.00f, 1.00f }, { 1.00f, 1.00f, 0.40f, 1.00f },
              { 1.00f, 0.40f, 1.00f, 1.00f } } };
        static const LogColors lightColors{
            { 0.20f, 0.20f, 0.20f, 1.00f }, { 0.00f, 0.30f, 0.60f, 1.00f },
            { { 0.80f, 0.00f, 0.00f, 1.00f }, { 0.65f, 0.30f, 0.00f, 1.00f }, { 0.00f, 0.50f, 0.00f, 1.00f },
              { 0.50f, 0.00f, 0.50f, 1.00f }, { 0.00f, 0.40f, 0.40f, 1.00f }, { 0.65f, 0.30f, 0.00f, 1.00f },
              { 0.80f, 0.00f, 0.00f, 1.00f } } };
        return light ? lightColors : dark;
    }

    // The INI keeps two decimals
    bool SameColor(const ImVec4& a, const ImVec4& b) {
        auto near_ = [](float x, float y) { return x - y < 0.006f && y - x < 0.006f; };
        return near_(a.x, b.x) && near_(a.y, b.y) && near_(a.z, b.z) && near_(a.w, b.w);
    }
}

void AppConfigManager::SwitchLogColors(AppConfig& config, bool light) {
    const LogColors& from = DefaultLogColors(!light);
    const LogColors& to = DefaultLogColors(light);
    auto move = [](ImVec4& c, const ImVec4& oldDef, const ImVec4& newDef) { if (SameColor(c, oldDef)) c = newDef; };
    move(config.colSys, from.sys, to.sys);
    move(config.colIn, from.in, to.in);
    for (int i = 0; i < 7; ++i) move(config.colOut[i], from.out[i], to.out[i]);
}

static std::string EncodeIniData(const std::string& s) {
    std::string out; out.reserve(s.size());
    for (char c : s) out += (c == '\n') ? '|' : c;
    return out;
}

static std::string DecodeIniData(const std::string& s) {
    std::string out; out.reserve(s.size());
    for (char c : s) out += (c == '|') ? '\n' : c;
    return out;
}

void AppConfigManager::SaveImguiIniToSettings() {
    size_t sz = 0;
    const char* raw = ImGui::SaveIniSettingsToMemory(&sz);
    if (!raw || sz == 0) return;
    std::string encoded = EncodeIniData(std::string(raw, sz));
    WriteIni("ImGui", "Layout", encoded);
}

void AppConfigManager::LoadImguiIniFromSettings() {
    const std::string decoded = DecodeIniData(ReadIni("ImGui", "Layout"));
    if (!decoded.empty()) {
        ImGui::LoadIniSettingsFromMemory(decoded.c_str(), decoded.size());
    }
}

void AppConfigManager::SaveSettings(const AppConfig& config) {
    WriteIni("General", "ComPortName", config.comPortName);
    WriteIni("General", "BaseName", config.baseName);
    WriteIni("General", "AutoStartVirtualMidi", config.autoStartVirtualMidi ? "1" : "0");
    WriteIni("General", "StartWithWindows", config.startWithWindows ? "1" : "0");
    WriteIni("General", "ReduceToTray", config.reduceToTray ? "1" : "0");
    WriteIni("General", "AutoReconnect", config.autoReconnect ? "1" : "0");
    WriteIni("General", "StartToTray", config.startToTray ? "1" : "0");
    WriteIni("General", "MaxLogLines", std::to_string(config.maxLogLines));
    WriteIni("General", "TransmitSync", config.transmitSync ? "1" : "0");
    WriteIni("General", "StayOnTop", config.stayOnTop ? "1" : "0");
    WriteIni("General", "StartMinimized", config.startMinimized ? "1" : "0");
    WriteIni("General", "LightUI", config.lightUI ? "1" : "0");
    WriteIni("General", "AutoGetSynthInfo", config.autoGetSynthInfo ? "1" : "0");
    WriteIni("Ports", "PortInEnabled", config.portInEnabled ? "1" : "0");
    for (int p = 0; p < 7; ++p) {
        WriteIni("Ports", ("Port" + std::to_string(p + 1) + "Enabled"), config.portEnabled[p] ? "1" : "0");
    }
    WriteIni("Midi", "Backend", std::to_string(static_cast<int>(config.midiBackend)));
    for (int p = 0; p < 7; ++p) {
        WriteIni("Midi", ("CustomOut" + std::to_string(p + 1)), config.customOut[p]);
    }
    WriteIni("Midi", "CustomIn", config.customIn);
    WriteIni("Midi", "InstallerStamp", config.installerStamp);

    // For the installer, so that an update suggests the current cable
    if (!IsPackagedProcess()) {
        const std::string backend = std::to_string(static_cast<int>(config.midiBackend));
        RegSetKeyValueA(HKEY_CURRENT_USER, "Software\\MaxCoppola\\ToHostBridge", "CurrentBackend", REG_SZ,
                        backend.c_str(), static_cast<DWORD>(backend.size() + 1));
    }

    SaveImguiIniToSettings();

    auto saveColor = [&](const char* key, ImVec4 c) {
        char buf[64];
        snprintf(buf, sizeof(buf), "%.2f,%.2f,%.2f,%.2f", c.x, c.y, c.z, c.w);
        WriteIni("Colors", key, buf);
    };
    saveColor("ColSys", config.colSys);
    saveColor("ColIn", config.colIn);
    for (int i = 0; i < 7; i++) {
        saveColor(("ColOut" + std::to_string(i + 1)).c_str(), config.colOut[i]);
    }
}

void AppConfigManager::LoadSettings(AppConfig& config) {
    config.comPortName = ReadIni("General", "ComPortName");
    strncpy_s(config.baseName, ReadIni("General", "BaseName", "CBX").c_str(), _TRUNCATE);
    config.autoStartVirtualMidi = ReadIniInt("General", "AutoStartVirtualMidi", 0) != 0;
    config.startWithWindows     = ReadIniInt("General", "StartWithWindows", 0) != 0;
    config.reduceToTray         = ReadIniInt("General", "ReduceToTray", 0) != 0;
    config.autoReconnect        = ReadIniInt("General", "AutoReconnect", 0) != 0;
    config.startToTray          = ReadIniInt("General", "StartToTray", 0) != 0;
    config.maxLogLines          = ReadIniInt("General", "MaxLogLines", 500);
    // Up to 1.3.2, "Connect when the app starts" also reconnected a lost port. Those versions
    // did not save a backend, so this applies until the settings are saved once.
    if (config.autoStartVirtualMidi && ReadIni("Midi", "Backend").empty()) config.autoReconnect = true;
    if (config.maxLogLines < 100) config.maxLogLines = 100;
    if (config.maxLogLines > 5000) config.maxLogLines = 5000;
    Logger::SetMaxLogLines(config.maxLogLines);

    config.transmitSync     = ReadIniInt("General", "TransmitSync", 1) != 0;
    config.stayOnTop        = ReadIniInt("General", "StayOnTop", 0) != 0;
    config.startMinimized   = ReadIniInt("General", "StartMinimized", 0) != 0;
    // Old versions had a second setting for the same thing, which has no checkbox any more
    config.startMinimized   = config.startMinimized || config.startToTray;
    config.startToTray      = false;
    config.lightUI          = ReadIniInt("General", "LightUI", 0) != 0;
    config.autoGetSynthInfo = ReadIniInt("General", "AutoGetSynthInfo", 1) != 0;
    config.portInEnabled    = ReadIniInt("Ports", "PortInEnabled", 1) != 0;
    for (int p = 0; p < 7; ++p) {
        config.portEnabled[p] = ReadIniInt("Ports", ("Port" + std::to_string(p + 1) + "Enabled"), (p < 4 ? 1 : 0)) != 0;
    }

    int backend = ReadIniInt("Midi", "Backend", GetInstallerMidiBackend());
    // A cable picked in the installer since the last run wins over the saved one
    config.installerStamp = ReadIni("Midi", "InstallerStamp");
    const std::string stamp = GetInstallerChoiceStamp();
    if (!stamp.empty() && stamp != config.installerStamp) {
        backend = GetInstallerMidiBackend();
        config.installerStamp = stamp;
    }

    if (backend < 0 || backend > static_cast<int>(MidiBackend::Custom)) backend = 0;
    config.midiBackend = static_cast<MidiBackend>(backend);
    if (!HasWmsBackend() && config.midiBackend == MidiBackend::Wms) config.midiBackend = MidiBackend::Auto;
    for (int p = 0; p < 7; ++p) {
        config.customOut[p] = ReadIni("Midi", "CustomOut" + std::to_string(p + 1));
    }
    config.customIn = ReadIni("Midi", "CustomIn");

    auto loadColor = [&](const char* key, ImVec4 def) -> ImVec4 {
        float r, g, b, a;
        if (sscanf_s(ReadIni("Colors", key).c_str(), "%f,%f,%f,%f", &r, &g, &b, &a) == 4) return ImVec4(r, g, b, a);
        return def;
    };
    const LogColors& def = DefaultLogColors(config.lightUI);
    config.colSys = loadColor("ColSys", def.sys);
    config.colIn  = loadColor("ColIn", def.in);
    for (int i = 0; i < 7; ++i) {
        config.colOut[i] = loadColor(("ColOut" + std::to_string(i + 1)).c_str(), def.out[i]);
    }
}

void AppConfigManager::SetStartWithWindowsRegistry(bool enable) {
    if (IsPackagedProcess()) {
        try {
            auto task = winrt::Windows::ApplicationModel::StartupTask::GetAsync(L"ToHostBridgeStartup").get();
            auto state = task.State();

            if (enable) {
                if (state != winrt::Windows::ApplicationModel::StartupTaskState::Enabled) {
                    auto result = task.RequestEnableAsync().get();
                    if (result == winrt::Windows::ApplicationModel::StartupTaskState::DisabledByUser) {
                        Logger::AddLog(LogSourceType::APP_INFO, "[Startup] Start with Windows is turned off in Task Manager. Turn it back on there.");
                    } else if (result == winrt::Windows::ApplicationModel::StartupTaskState::Enabled) {
                        Logger::AddLog(LogSourceType::APP_INFO, "[Startup] Task enabled successfully.");
                    } else {
                        Logger::AddLog(LogSourceType::APP_INFO, "[Startup] Could not enable task. Status: " + std::to_string((int)result));
                    }
                }
            } else {
                task.Disable();
                Logger::AddLog(LogSourceType::APP_INFO, "[Startup] Task disabled.");
            }
        } catch (...) {
            Logger::AddLog(LogSourceType::APP_INFO, "Error setting Store startup task.");
        }
        return;
    }

    constexpr wchar_t RUN_KEY[] = L"Software\\Microsoft\\Windows\\CurrentVersion\\Run";
    const std::wstring exe = ExePath();
    if (enable) {
        const std::wstring command = L"\"" + exe + L"\"";
        RegSetKeyValueW(HKEY_CURRENT_USER, RUN_KEY, L"ToHostBridge", REG_SZ, command.c_str(),
                        static_cast<DWORD>((command.size() + 1) * sizeof(wchar_t)));
        return;
    }
    // Leave the entry of another installed copy alone
    wchar_t current[2048] = L"";
    DWORD size = sizeof(current);
    if (RegGetValueW(HKEY_CURRENT_USER, RUN_KEY, L"ToHostBridge", RRF_RT_REG_SZ, nullptr, current, &size) != ERROR_SUCCESS) return;
    std::wstring target = current;
    std::erase(target, L'"');
    if (_wcsicmp(target.c_str(), exe.c_str()) == 0 || GetFileAttributesW(target.c_str()) == INVALID_FILE_ATTRIBUTES) {
        RegDeleteKeyValueW(HKEY_CURRENT_USER, RUN_KEY, L"ToHostBridge");
    }
}

std::vector<std::string> AppConfigManager::GetAvailableComPorts() {
    std::vector<std::string> ports;
    char path[5000];
    for (int i = 1; i <= 255; i++) {
        std::string comName = "COM" + std::to_string(i);
        DWORD res = QueryDosDeviceA(comName.c_str(), path, sizeof(path));
        if (res != 0) {
            ports.push_back(comName);
        }
    }
    return ports;
}
