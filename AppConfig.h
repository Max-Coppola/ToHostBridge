#pragma once
#include <string>
#include <vector>
#include <array>
#include "imgui.h"
#include "VirtualMidi.h"

struct AppConfig {
    std::string comPortName;
    char baseName[128]{ "CBX" };
    bool autoStartVirtualMidi{ false };
    bool startWithWindows{ false };
    bool reduceToTray{ false };
    bool autoReconnect{ false };
    bool startToTray{ false };
    bool stayOnTop{ false };
    bool startMinimized{ false };
    bool lightUI{ false };
    bool transmitSync{ true };
    bool autoGetSynthInfo{ true };
    int maxLogLines{ 500 };

    ImVec4 colSys{ 0.60f, 0.60f, 0.60f, 1.00f };
    ImVec4 colIn{ 0.40f, 0.80f, 1.00f, 1.00f };
    ImVec4 colOut[7]{
        ImVec4(1.00f, 0.40f, 0.40f, 1.00f),
        ImVec4(1.00f, 0.80f, 0.40f, 1.00f),
        ImVec4(0.40f, 1.00f, 0.40f, 1.00f),
        ImVec4(0.80f, 0.40f, 1.00f, 1.00f),
        ImVec4(0.40f, 1.00f, 1.00f, 1.00f),
        ImVec4(1.00f, 1.00f, 0.40f, 1.00f),
        ImVec4(1.00f, 0.40f, 1.00f, 1.00f)
    };

    bool portEnabled[7]{ true, true, true, true, false, false, false };
    bool portInEnabled{ true };

    MidiBackend midiBackend{ MidiBackend::Auto };
    // MidiBackend::Custom: WinMM device names picked by the user.
    // customOut[i] is the MIDI *input* device that receives what the DAW sends to Out i+1;
    // customIn is the MIDI *output* device the DAW reads as its input.
    std::string customOut[7];
    std::string customIn;
    // CableChoiceStamp of the installer run whose cable choice has been applied
    std::string installerStamp;
};

class AppConfigManager {
public:
    static bool IsPackagedProcess();
    static bool IsWindows10OrGreater();
    static std::wstring GetIniPath();
    static bool HasSettings();
    // Springbeats' installer, which our MSI puts beside the exe. Empty if it is not there.
    static const std::wstring& SbvmidiSetup();
    // After installing to another folder than before, takes the settings along.
    static void BringSettingsFromDefaultFolder();
    static int GetInstallerMidiBackend();
    static std::string GetInstallerChoiceStamp();

    static void SaveSettings(const AppConfig& config);
    static void LoadSettings(AppConfig& config);
    static void SetStartWithWindowsRegistry(bool enable);
    // Moves log colors still at the other theme's default to this theme's; custom ones stay.
    static void SwitchLogColors(AppConfig& config, bool light);

    static void SaveImguiIniToSettings();
    static void LoadImguiIniFromSettings();

    static std::vector<std::string> GetAvailableComPorts();
};
