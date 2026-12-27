#define NOMINMAX
// Dear ImGui: standalone application for Windows API + DirectX 11
#include "imgui.h"
#include "imgui_impl_win32.h"
#include "imgui_impl_dx11.h"
#include <d3d11.h>
#include <tchar.h>
#include <shellapi.h>

#include <string>
#include <vector>
#include <memory>
#include <chrono>
#include <thread>
#include <atomic>
#include <cmath>
#include <algorithm>

#include "AppConfig.h"
#include "Logger.h"
#include "MidiEngine.h"
#include "TextRender.h"
#include "WinMmMidiPort.h"

// Forward declaration of IInitializeWithWindow for WinRT Store API
MIDL_INTERFACE("3E68D4BD-7135-4D10-8018-9FB6D9F33FA1")
IInitializeWithWindow : public IUnknown {
public:
    virtual HRESULT STDMETHODCALLTYPE Initialize(HWND hwnd) = 0;
};

#include <winrt/Windows.Foundation.h>
#include <winrt/Windows.Foundation.Collections.h>
#include <winrt/Windows.Services.Store.h>

#define WM_TRAYICON (WM_APP + 1)
#define IDI_ICON1 101

namespace {
    NOTIFYICONDATAW g_nid = {};
    std::atomic<bool> g_isShuttingDown{ false };
    std::atomic<bool> g_cleanupStarted{ false };
    std::atomic<bool> g_readyToExit{ false };
    std::atomic<bool> g_stuckAtExit{ false }; // a hung MIDI service or driver kept Shutdown from finishing
    // Set by a connect thread; the UI thread saves the settings (ImGui is not thread-safe)
    std::atomic<bool> g_saveAfterConnect{ false };

    std::atomic<bool> g_updateAvailable{ false };
    bool g_mockUpdate = false;

    HANDLE g_hInstanceMutex = NULL;
    // Set on the window once it is closing, for a second copy started meanwhile
    constexpr wchar_t CLOSING_PROP[] = L"ToHostBridgeClosing";
    ImFont* g_boldFont = nullptr;
    float g_mainScale = 1.0f; // for WndProc

    // At 100 % scaling. Every page fits without a scroll bar, except Settings with the user's
    // own cable: the window grows while that is shown.
    constexpr int WINDOW_W = 480, WINDOW_H = 394;
    constexpr int MIN_WINDOW_W = 480, MIN_WINDOW_H = 340;

    ID3D11Device*           g_pd3dDevice = nullptr;
    ID3D11DeviceContext*    g_pd3dDeviceContext = nullptr;
    IDXGISwapChain*         g_pSwapChain = nullptr;
    bool                    g_SwapChainOccluded = false;
    bool                    g_deviceLost = false;
    UINT                    g_ResizeWidth = 0, g_ResizeHeight = 0;
    ID3D11RenderTargetView* g_mainRenderTargetView = nullptr;
}

bool CreateDeviceD3D(HWND hWnd);
void CleanupDeviceD3D();
void CreateRenderTarget();
void CleanupRenderTarget();
bool RecreateDevice(HWND hWnd);
LRESULT WINAPI WndProc(HWND hWnd, UINT msg, WPARAM wParam, LPARAM lParam);

winrt::fire_and_forget CheckForUpdatesAsync(HWND hwnd) {
    if (g_mockUpdate) {
        std::this_thread::sleep_for(std::chrono::seconds(2));
        g_updateAvailable.store(true);
        co_return;
    }

    if (!AppConfigManager::IsPackagedProcess()) co_return;

    try {
        using namespace winrt::Windows::Services::Store;
        StoreContext context = StoreContext::GetDefault();
        auto initializeWithWindow = context.as<IInitializeWithWindow>();
        initializeWithWindow->Initialize(hwnd);

        auto updates = co_await context.GetAppAndOptionalStorePackageUpdatesAsync();
        if (updates.Size() > 0) {
            g_updateAvailable.store(true);
        }
    } catch (...) {
        // Silently ignore if Store service is unavailable
    }
}

// Colors for both themes, and a title bar to match
static void ApplyTheme(HWND hwnd, bool light) {
    if (light) ImGui::StyleColorsLight();
    else ImGui::StyleColorsDark();

    auto rgb = [](unsigned hex) {
        return ImVec4(((hex >> 16) & 255) / 255.0f, ((hex >> 8) & 255) / 255.0f, (hex & 255) / 255.0f, 1.0f);
    };
    const ImVec4 back    = rgb(light ? 0xF5F6F8 : 0x1C1E24);
    const ImVec4 panel   = rgb(light ? 0xFFFFFF : 0x15171B);
    const ImVec4 field   = rgb(light ? 0xFFFFFF : 0x2A2D36);
    const ImVec4 hover   = rgb(light ? 0xEAF1FB : 0x353944);
    const ImVec4 line    = rgb(light ? 0xC9CED6 : 0x3A3E49);
    const ImVec4 button  = rgb(light ? 0xDCE6F5 : 0x31405A);
    const ImVec4 buttonH = rgb(light ? 0xC8DAF3 : 0x3D5173);
    const ImVec4 accent  = rgb(light ? 0x2F6FCB : 0x5B9BF0);

    ImVec4* c = ImGui::GetStyle().Colors;
    c[ImGuiCol_Text] = rgb(light ? 0x20242B : 0xE6E8EC);
    c[ImGuiCol_TextDisabled] = rgb(light ? 0x666D78 : 0x9299A6);
    c[ImGuiCol_WindowBg] = back;
    c[ImGuiCol_PopupBg] = rgb(light ? 0xFFFFFF : 0x24272F);
    c[ImGuiCol_Border] = c[ImGuiCol_Separator] = line;
    c[ImGuiCol_FrameBg] = field;
    c[ImGuiCol_FrameBgHovered] = c[ImGuiCol_FrameBgActive] = hover;
    c[ImGuiCol_CheckMark] = accent;
    c[ImGuiCol_Button] = button;
    c[ImGuiCol_ButtonHovered] = c[ImGuiCol_ButtonActive] = buttonH;
    c[ImGuiCol_Header] = button;
    c[ImGuiCol_HeaderHovered] = c[ImGuiCol_HeaderActive] = buttonH;
    c[ImGuiCol_Tab] = back;
    c[ImGuiCol_TabHovered] = hover;
    c[ImGuiCol_TabSelected] = button;
    c[ImGuiCol_TabSelectedOverline] = accent;
    c[ImGuiCol_ChildBg] = ImVec4(0, 0, 0, 0);
    c[ImGuiCol_ScrollbarBg] = panel;

    // Dark title bar: Windows 10 2004 and later, ignored before that
    static const auto setAttribute = reinterpret_cast<HRESULT(WINAPI*)(HWND, DWORD, LPCVOID, DWORD)>(
        reinterpret_cast<void*>(GetProcAddress(LoadLibraryW(L"dwmapi.dll"), "DwmSetWindowAttribute")));
    if (setAttribute) {
        const BOOL dark = !light;
        setAttribute(hwnd, 20 /* DWMWA_USE_IMMERSIVE_DARK_MODE */, &dark, sizeof(dark));
    }
}

static void SectionTitle(const char* text) {
    ImGui::PushFont(g_boldFont);
    ImGui::SeparatorText(text);
    ImGui::PopFont();
}

// Out 1-7 and In as one row of on/off buttons
template <typename Flags>
static bool PortToggles(const char* id, Flags& outs, bool& in) {
    const ImGuiStyle& style = ImGui::GetStyle();
    const float gap = style.ItemInnerSpacing.x;
    const float width = (ImGui::GetContentRegionAvail().x - 7 * gap) / 8.0f;
    bool changed = false;
    auto toggle = [&](const char* label, bool& on) {
        ImGui::PushStyleColor(ImGuiCol_Button, on ? ImVec4(0.18f, 0.40f, 0.70f, 1.0f) : style.Colors[ImGuiCol_FrameBg]);
        ImGui::PushStyleColor(ImGuiCol_ButtonHovered, on ? ImVec4(0.24f, 0.48f, 0.80f, 1.0f) : style.Colors[ImGuiCol_FrameBgHovered]);
        ImGui::PushStyleColor(ImGuiCol_Text, on ? ImVec4(1.0f, 1.0f, 1.0f, 1.0f) : style.Colors[ImGuiCol_TextDisabled]);
        if (ImGui::Button(label, ImVec2(width, 24 * g_mainScale))) {
            on = !on;
            changed = true;
        }
        ImGui::PopStyleColor(3);
    };
    ImGui::PushID(id);
    ImGui::PushStyleVar(ImGuiStyleVar_FramePadding, ImVec2(0, style.FramePadding.y));
    for (int i = 0; i < 7; ++i) {
        toggle(("Out " + std::to_string(i + 1)).c_str(), outs[i]);
        ImGui::SameLine(0, gap);
    }
    toggle("In", in);
    ImGui::PopStyleVar();
    ImGui::PopID();
    return changed;
}

// Makes the window taller while Settings shows the port list for the user's own cable, and puts
// the old height back afterwards. The top edge stays where it is.
class WindowGrowth {
public:
    // contentH: height of that page, 0 while something else is shown. missingH: how much of it
    // does not fit (negative: spare room).
    void Update(HWND hwnd, int contentH, int missingH) {
        if (::IsIconic(hwnd) || ::IsZoomed(hwnd) || !::IsWindowVisible(hwnd)) return;
        RECT r;
        ::GetWindowRect(hwnd, &r);
        const int height = r.bottom - r.top;

        // A height the user drags is theirs to keep, until the page needs another one
        if (m_lastHeight != 0 && height != m_lastHeight) {
            m_heightBefore = 0;
            m_userSized = true;
        }
        if (contentH != m_contentH) m_userSized = false;
        m_contentH = contentH;

        int wanted = height;
        if (contentH == 0) {
            if (m_heightBefore != 0) wanted = m_heightBefore;
            m_heightBefore = 0;
        } else if (!m_userSized) {
            if (m_heightBefore == 0) m_heightBefore = height;
            MONITORINFO mi = { sizeof(mi) };
            ::GetMonitorInfoW(::MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST), &mi);
            const int room = static_cast<int>(mi.rcWork.bottom - r.top);
            wanted = (std::max)(m_heightBefore, (std::min)(height + missingH, room));
        }
        if (wanted != height) {
            ::SetWindowPos(hwnd, nullptr, 0, 0, r.right - r.left, wanted, SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);
            ::GetWindowRect(hwnd, &r);
        }
        m_lastHeight = r.bottom - r.top;
    }

private:
    int m_heightBefore = 0; // 0 = not grown
    int m_lastHeight = 0;
    int m_contentH = 0;
    bool m_userSized = false;
};

int APIENTRY wWinMain(_In_ HINSTANCE hInstance, _In_opt_ HINSTANCE /*hPrevInstance*/, _In_ LPWSTR /*lpCmdLine*/, _In_ int /*nCmdShow*/) {

    // Check single instance
    g_hInstanceMutex = CreateMutexW(NULL, TRUE, L"ToHostBridgeInstanceMutex");
    if (GetLastError() == ERROR_ALREADY_EXISTS) {
        HWND hExisting = FindWindowW(L"ToHostBridge", nullptr);
        if (hExisting && !GetPropW(hExisting, CLOSING_PROP)) {
            ShowWindow(hExisting, SW_RESTORE);
            SetForegroundWindow(hExisting);
            return 0;
        }
        // The other copy is hidden and still removing its ports: start once it is gone
        DWORD wait = WaitForSingleObject(g_hInstanceMutex, 30000);
        if (wait != WAIT_OBJECT_0 && wait != WAIT_ABANDONED) return 0;
    }

    // Windows 11 slows down programs without a visible window, and this one often runs in the tray
    {
        struct { ULONG version, controlMask, stateMask; } fullSpeed = { 1, 1 /* execution speed */, 0 };
        using SetProcessInformationFn = BOOL(WINAPI*)(HANDLE, int, LPVOID, DWORD);
        auto setInfo = reinterpret_cast<SetProcessInformationFn>(GetProcAddress(GetModuleHandleW(L"kernel32.dll"), "SetProcessInformation"));
        if (setInfo) setInfo(GetCurrentProcess(), 4 /* ProcessPowerThrottling */, &fullSpeed, sizeof(fullSpeed));
    }

    struct LogScope {
        LogScope() { Logger::Start(); }
        ~LogScope() { Logger::Stop(); }
    } logScope;

    // Parse command line arguments
    int argc = 0;
    LPWSTR* argv = CommandLineToArgvW(GetCommandLineW(), &argc);
    if (argv) {
        for (int i = 0; i < argc; i++) {
            if (wcscmp(argv[i], L"--mock-update") == 0) {
                g_mockUpdate = true;
            } else if (wcscmp(argv[i], L"--log-file") == 0 && i + 1 < argc) {
                char path[MAX_PATH] = "";
                WideCharToMultiByte(CP_ACP, 0, argv[++i], -1, path, MAX_PATH, nullptr, nullptr);
                Logger::OpenLogFile(path);
            }
        }
        LocalFree(argv);
    }

    // Initialize COM / WinRT
    if (AppConfigManager::IsWindows10OrGreater()) {
        winrt::init_apartment();
    } else {
        CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    }

    ImGui_ImplWin32_EnableDpiAwareness();
    float main_scale = ImGui_ImplWin32_GetDpiScaleForMonitor(::MonitorFromPoint(POINT{ 0, 0 }, MONITOR_DEFAULTTOPRIMARY));

    g_mainScale = main_scale;

    // The size for the title bar and the tray; LoadIcon would give a scaled-down large one
    const HICON smallIcon = static_cast<HICON>(::LoadImageW(hInstance, MAKEINTRESOURCEW(IDI_ICON1), IMAGE_ICON,
        ::GetSystemMetrics(SM_CXSMICON), ::GetSystemMetrics(SM_CYSMICON), LR_DEFAULTCOLOR));

    WNDCLASSEXW wc = {
        sizeof(wc), CS_CLASSDC, WndProc, 0L, 0L,
        GetModuleHandle(nullptr),
        LoadIcon(hInstance, MAKEINTRESOURCE(IDI_ICON1)),
        nullptr, nullptr, nullptr, L"ToHostBridge",
        smallIcon
    };
    ::RegisterClassExW(&wc);

    // Keep the whole window on small screens
    RECT work = { 0, 0, 1920, 1040 };
    ::SystemParametersInfoW(SPI_GETWORKAREA, 0, &work, 0);
    const int windowW = (std::min)(static_cast<int>(WINDOW_W * main_scale), static_cast<int>(work.right - work.left));
    const int windowH = (std::min)(static_cast<int>(WINDOW_H * main_scale), static_cast<int>(work.bottom - work.top));
    const int windowX = (std::min)(static_cast<int>(work.left) + 100, static_cast<int>(work.right) - windowW);
    const int windowY = (std::min)(static_cast<int>(work.top) + 100, static_cast<int>(work.bottom) - windowH);

    HWND hwnd = ::CreateWindowW(
        wc.lpszClassName, L"ToHost Bridge v2.1.0", WS_OVERLAPPEDWINDOW,
        windowX, windowY, windowW, windowH,
        nullptr, nullptr, wc.hInstance, nullptr);

    if (AppConfigManager::IsWindows10OrGreater()) {
        CheckForUpdatesAsync(hwnd);
    }

    g_nid.cbSize = sizeof(NOTIFYICONDATAW);
    g_nid.hWnd = hwnd;
    g_nid.uID = 1;
    g_nid.uFlags = NIF_ICON | NIF_MESSAGE | NIF_TIP;
    g_nid.uCallbackMessage = WM_TRAYICON;
    g_nid.hIcon = smallIcon;
    wcscpy_s(g_nid.szTip, L"ToHost Bridge");

    if (!CreateDeviceD3D(hwnd)) {
        CleanupDeviceD3D();
        ::UnregisterClassW(wc.lpszClassName, wc.hInstance);
        MessageBoxA(nullptr,
            "ToHost Bridge needs DirectX 11, and this PC doesn't have it.\n\n"
            "On Windows Vista SP2, install the Platform Update (KB971644).",
            "ToHost Bridge - DirectX 11 Required", MB_OK | MB_ICONERROR);
        return 1;
    }

    IMGUI_CHECKVERSION();
    ImGui::CreateContext();
    ImGuiIO& io = ImGui::GetIO();
    io.ConfigFlags |= ImGuiConfigFlags_NavEnableKeyboard;
    io.IniFilename = nullptr;

    const float fontSize = std::round(18.0f * main_scale); // whole pixels keep the letters sharp
    ImFontConfig fontConfig;
    fontConfig.PixelSnapH = true;
    fontConfig.OversampleH = 1;
    auto loadFont = [&](const char* file, const char* fallback) {
        ImFont* font = nullptr;
        for (const char* path : { file, fallback, "C:\\Windows\\Fonts\\arialbd.ttf" }) {
            if (GetFileAttributesA(path) != INVALID_FILE_ATTRIBUTES) font = io.Fonts->AddFontFromFileTTF(path, fontSize, &fontConfig);
            if (font) break;
        }
        return font ? font : io.Fonts->AddFontDefault();
    };
    // Only shown if Windows cannot draw the letters (see TextRender.h). Semibold, because
    // regular Segoe UI is too thin with ImGui's smoothing; Vista has no semibold.
    ImFont* mainFont = loadFont("C:\\Windows\\Fonts\\seguisb.ttf", "C:\\Windows\\Fonts\\segoeuib.ttf");
    g_boldFont = loadFont("C:\\Windows\\Fonts\\segoeuib.ttf", "C:\\Windows\\Fonts\\seguisb.ttf");

    if (TextRender::Init(g_pd3dDevice)) {
        TextRender::UseWindowsGlyphs(io.Fonts, mainFont, static_cast<int>(fontSize), false);
        TextRender::UseWindowsGlyphs(io.Fonts, g_boldFont, static_cast<int>(fontSize), true);
    }
    TextRender::BuildAtlas(io.Fonts);

    ImGuiStyle& style = ImGui::GetStyle();
    style.WindowPadding = ImVec2(10, 8);
    style.FramePadding = ImVec2(6, 2);
    style.ItemSpacing = ImVec2(8, 4);
    style.ItemInnerSpacing = ImVec2(6, 4);
    style.WindowBorderSize = 0.0f;
    style.FrameBorderSize = 1.0f;
    style.FrameRounding = 4.0f;
    style.ChildRounding = 5.0f;
    style.PopupRounding = 5.0f;
    style.TabRounding = 4.0f;
    style.TabBarOverlineSize = 0.0f;
    style.SeparatorTextBorderSize = 1.0f;
    style.SeparatorTextPadding = ImVec2(0, 2);
    style.ScaleAllSizes(main_scale);

    ImGui_ImplWin32_Init(hwnd);
    ImGui_ImplDX11_Init(g_pd3dDevice, g_pd3dDeviceContext);

    ImVec4 clear_color = ImVec4(0.11f, 0.12f, 0.14f, 1.00f);

    AppConfig config;
    AppConfigManager::BringSettingsFromDefaultFolder();
    AppConfigManager::LoadSettings(config);
    AppConfigManager::SetStartWithWindowsRegistry(config.startWithWindows);
    AppConfigManager::LoadImguiIniFromSettings();

    ApplyTheme(hwnd, config.lightUI);
    if (config.stayOnTop) SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE);

    if (!AppConfigManager::HasSettings()) AppConfigManager::SaveSettings(config);

    // Find the virtual MIDI cable in the background (Windows MIDI Services can be slow to start)
    MidiEngine::Instance().InitDriverStatus(config);

    // Device lists for the "own cable" pickers in Settings
    std::vector<std::string> midiInDevices, midiOutDevices;
    auto RefreshMidiDeviceLists = [&]() {
        midiInDevices.clear();
        midiOutDevices.clear();
        for (auto& n : ListMidiInDevices())  if (!n.empty()) midiInDevices.push_back(n);
        for (auto& n : ListMidiOutDevices()) if (!n.empty()) midiOutDevices.push_back(n);
    };
    if (config.midiBackend == MidiBackend::Custom) RefreshMidiDeviceLists();

    std::vector<std::string> comPortsVec = AppConfigManager::GetAvailableComPorts();
    std::vector<const char*> comPorts;
    for (const auto& p : comPortsVec) comPorts.push_back(p.c_str());

    int selectedComPort = 0;
    bool foundSavedPort = false;
    // -1 = nothing selected: the saved port is not there, so the user has to pick one
    if (!config.comPortName.empty()) selectedComPort = -1;
    if (!config.comPortName.empty()) {
        for (int i = 0; i < static_cast<int>(comPortsVec.size()); ++i) {
            if (comPortsVec[i] == config.comPortName) {
                selectedComPort = i;
                foundSavedPort = true;
                break;
            }
        }
    }

    if (config.startMinimized) {
        ::Shell_NotifyIconW(NIM_ADD, &g_nid);
        ::ShowWindow(hwnd, SW_HIDE);
    } else {
        ::ShowWindow(hwnd, SW_SHOWDEFAULT);
    }
    ::UpdateWindow(hwnd);

    // Auto-start with the saved port unplugged: wait for that port rather than
    // opening whatever port happens to be first in the list.
    std::string waitingForPort;
    if (config.autoStartVirtualMidi && !config.comPortName.empty() && !foundSavedPort) {
        waitingForPort = config.comPortName;
        MidiEngine::Instance().SetConnectionStatus("Waiting for " + config.comPortName + "...");
    }

    // Filter and log snapshot state
    FilterState filterState;
    FilterState lastFilterState;
    bool logPaused = false;
    bool showTimestamp = true;
    bool showNames = true;
    size_t snapshotLogVersion = SIZE_MAX;
    auto lastSnapshotTime = std::chrono::steady_clock::time_point{};
    std::vector<LogEntry> cachedSnapshot;
    std::vector<LogEntry> pausedLog; // everything in the log when it was paused

    auto RebuildSnapshot = [&]() {
        if (logPaused) {
            cachedSnapshot.clear();
            for (const auto& e : pausedLog) if (Logger::Passes(e, filterState)) cachedSnapshot.push_back(e);
        } else {
            cachedSnapshot = Logger::BuildSnapshot(filterState);
        }
        snapshotLogVersion = Logger::GetLogVersion();
        lastFilterState = filterState;
    };

    auto HasComPort = [&]() {
        return selectedComPort >= 0 && selectedComPort < static_cast<int>(comPortsVec.size());
    };

    auto DoConnect = [&]() {
        if (!HasComPort()) return;
        std::string portToOpen = comPortsVec[selectedComPort];
        MidiEngine::Instance().SetConnecting(true);
        MidiEngine::Instance().SetConnectionStatus("Connecting...");

        std::thread([portToOpen, config]() {
            if (MidiEngine::Instance().Connect(portToOpen, config)) g_saveAfterConnect.store(true);
            MidiEngine::Instance().SetConnecting(false);
        }).detach();
    };

    auto SelectComPort = [&](const std::string& name) {
        for (int i = 0; i < static_cast<int>(comPortsVec.size()); ++i) {
            if (comPortsVec[i] == name) { selectedComPort = i; return true; }
        }
        return false;
    };
    // Keeps the selected port by name: its position changes when ports come and go
    auto RefreshComPorts = [&]() {
        const bool hadSelection = HasComPort();
        const std::string selected = hadSelection ? comPortsVec[selectedComPort] : config.comPortName;
        comPortsVec = AppConfigManager::GetAvailableComPorts();
        comPorts.clear();
        for (const auto& p : comPortsVec) comPorts.push_back(p.c_str());
        if (!SelectComPort(selected)) selectedComPort = selected.empty() ? 0 : -1;
    };

    // Closing the port writes out what is queued first, so it runs off the UI thread.
    // IsConnecting() marks the engine as busy; the abort flag greys out Disconnect.
    auto RunCloseTask = [](const char* status, void (*task)()) {
        MidiEngine::Instance().SetConnecting(true);
        MidiEngine::Instance().AbortConnect();
        MidiEngine::Instance().SetConnectionStatus(status);
        std::thread([task]() {
            task();
            MidiEngine::Instance().SetConnecting(false);
        }).detach();
    };

    bool saveWhenReleased = false; // a color is being dragged: save once, at the end
    bool autoStartPending = config.autoStartVirtualMidi && waitingForPort.empty();
    bool done = false;
    WindowGrowth windowGrowth;

    while (!done && !g_readyToExit.load()) {
        MSG msg;
        while (::PeekMessage(&msg, nullptr, 0U, 0U, PM_REMOVE)) {
            ::TranslateMessage(&msg);
            ::DispatchMessage(&msg);
            if (msg.message == WM_QUIT) done = true;
        }
        if (done || g_readyToExit.load()) break;
        const bool shuttingDown = g_isShuttingDown.load();

        if (g_saveAfterConnect.exchange(false)) {
            config.comPortName = MidiEngine::Instance().GetActiveComName();
            AppConfigManager::SaveSettings(config);
        }

        // Auto-start once the cable check has finished
        if (autoStartPending && !shuttingDown && MidiEngine::Instance().GetDriverStatus() != MidiServiceStatus::INITIALIZING) {
            autoStartPending = false;
            if (MidiEngine::Instance().GetDriverStatus() == MidiServiceStatus::AVAILABLE) {
                DoConnect();
            }
        }

        // Auto-reconnect & bandwidth monitoring update (every 1s)
        MidiEngine::Instance().UpdateBandwidth(MidiEngine::Instance().IsConnected());

        static auto lastPoll = std::chrono::steady_clock::now();
        auto now = std::chrono::steady_clock::now();
        if (!shuttingDown && std::chrono::duration_cast<std::chrono::milliseconds>(now - lastPoll).count() > 1000) {
            lastPoll = now;

            if (MidiEngine::Instance().IsConnected()) waitingForPort.clear();
            if (!waitingForPort.empty() && !MidiEngine::Instance().IsConnecting() &&
                MidiEngine::Instance().GetDriverStatus() == MidiServiceStatus::AVAILABLE) {
                char dummy[1000];
                if (QueryDosDeviceA(waitingForPort.c_str(), dummy, sizeof(dummy)) != 0) {
                    RefreshComPorts();
                    if (SelectComPort(waitingForPort)) {
                        waitingForPort.clear();
                        DoConnect();
                    }
                }
            }

            static std::atomic<bool> releasingPort{ false };
            std::string activeName = MidiEngine::Instance().GetActiveComName();
            if (!activeName.empty()) {
                char dummy[1000];
                bool portExists = (QueryDosDeviceA(activeName.c_str(), dummy, sizeof(dummy)) != 0);

                if (MidiEngine::Instance().IsConnected() && !portExists && !MidiEngine::Instance().IsConnecting()) {
                    MidiEngine::Instance().OnSerialLost();
                }
                if (MidiEngine::Instance().HoldsLostPort() && !MidiEngine::Instance().IsConnecting() && !releasingPort.exchange(true)) {
                    std::thread([] {
                        MidiEngine::Instance().ReleaseLostPort();
                        releasingPort.store(false);
                    }).detach();
                }

                if (!MidiEngine::Instance().IsConnected() && MidiEngine::Instance().IsConnectionLost() &&
                    portExists && config.autoReconnect && !MidiEngine::Instance().IsConnecting() && !releasingPort.load()) {
                    RefreshComPorts();
                    SelectComPort(activeName);
                    DoConnect();
                }
            }
        }

        if (shuttingDown && !g_cleanupStarted.exchange(true)) {
            std::thread([]() {
                // Stop a connect in progress; CloseAllPorts waits for it to return
                MidiEngine::Instance().AbortConnect();
                // Silence the synth first; the TX thread writes it out before the port closes
                if (MidiEngine::Instance().IsConnected()) MidiEngine::Instance().SendPanic(true);
                if (!MidiEngine::Instance().Shutdown()) g_stuckAtExit.store(true);
                g_readyToExit.store(true);
            }).detach();
        }

        // The window is already hidden; only wait for the cleanup
        if (shuttingDown) {
            ::Sleep(10);
            continue;
        }

        if (saveWhenReleased && !ImGui::IsAnyItemActive()) {
            saveWhenReleased = false;
            AppConfigManager::SaveSettings(config);
        }

        // Nothing to draw in the tray or while minimized. Everything above still has to run, or
        // the app could not reconnect or close until the window is restored.
        if (!::IsWindowVisible(hwnd) || ::IsIconic(hwnd)) {
            ::Sleep(10);
            continue;
        }
        if (g_deviceLost) {
            static ULONGLONG lastTry = 0;
            const bool wait = GetTickCount64() - lastTry < 1000;
            if (!wait) lastTry = GetTickCount64();
            if (wait || !RecreateDevice(hwnd)) {
                ::Sleep(10);
                continue;
            }
            g_deviceLost = false;
        }
        if (g_SwapChainOccluded && g_pSwapChain->Present(0, DXGI_PRESENT_TEST) == DXGI_STATUS_OCCLUDED) {
            ::Sleep(10);
            continue;
        }
        g_SwapChainOccluded = false;

        if (g_ResizeWidth != 0 && g_ResizeHeight != 0) {
            CleanupRenderTarget();
            g_pSwapChain->ResizeBuffers(0, g_ResizeWidth, g_ResizeHeight, DXGI_FORMAT_UNKNOWN, 0);
            g_ResizeWidth = g_ResizeHeight = 0;
            CreateRenderTarget();
        }

        ImGui_ImplDX11_NewFrame();
        ImGui_ImplWin32_NewFrame();
        ImGui::NewFrame();
        TextRender::BeginFrame();
        int ownCableContentH = 0, ownCableMissingH = 0; // set by Settings with the user's own cable

        {
            ImGui::SetNextWindowPos(ImVec2(0, 0));
            ImGui::SetNextWindowSize(io.DisplaySize);
            ImGui::Begin("Main", nullptr, ImGuiWindowFlags_NoTitleBar | ImGuiWindowFlags_NoResize | ImGuiWindowFlags_NoMove);

            // Microsoft Store Update Popup
            static bool updatePopupOpened = false;
            if (g_updateAvailable.load() && !updatePopupOpened) {
                ImGui::OpenPopup("Update Available");
                updatePopupOpened = true;
            }

            ImVec2 center = ImGui::GetMainViewport()->GetCenter();
            ImGui::SetNextWindowPos(center, ImGuiCond_Appearing, ImVec2(0.5f, 0.5f));
            if (ImGui::BeginPopupModal("Update Available", nullptr, ImGuiWindowFlags_AlwaysAutoResize)) {
                ImGui::Spacing();
                auto centerText = [](const char* text) {
                    float windowWidth = ImGui::GetWindowSize().x;
                    float textWidth = ImGui::CalcTextSize(text).x;
                    ImGui::SetCursorPosX((windowWidth - textWidth) * 0.5f);
                    ImGui::TextUnformatted(text);
                };

                centerText("A new version is in the Microsoft Store.");
                if (g_mockUpdate) {
                    ImGui::PushStyleColor(ImGuiCol_Text, config.lightUI ? ImVec4(0.6f, 0.4f, 0.0f, 1.0f) : ImVec4(1.0f, 1.0f, 0.0f, 1.0f));
                    centerText("[MOCK MODE: v2.1.0]");
                    ImGui::PopStyleColor();
                }

                ImGui::Spacing();
                ImGui::Separator();
                ImGui::Spacing();

                float b1Width = 180.0f * main_scale;
                float b2Width = 140.0f * main_scale;
                float totalWidth = b1Width + b2Width + ImGui::GetStyle().ItemSpacing.x;
                ImGui::SetCursorPosX((ImGui::GetWindowSize().x - totalWidth) * 0.5f);

                if (ImGui::Button("Close & update", ImVec2(b1Width, 40 * main_scale))) {
                    if (g_mockUpdate) {
                        ::MessageBoxA(NULL, "Mock update triggered. PFN: MaxCoppola.ToHostBridge_cmgt2fcrje4mm", "Debug", MB_OK);
                    } else {
                        ::ShellExecuteA(NULL, "open", "ms-windows-store://pdp/?PFN=MaxCoppola.ToHostBridge_cmgt2fcrje4mm", NULL, NULL, SW_SHOWNORMAL);
                    }
                    ::PostMessageW(hwnd, WM_CLOSE, 0, 0);
                    ImGui::CloseCurrentPopup();
                }
                ImGui::SameLine();
                if (ImGui::Button("Not now", ImVec2(b2Width, 40 * main_scale))) {
                    ImGui::CloseCurrentPopup();
                }
                ImGui::EndPopup();
            }

            // Top-right device overlay
            float preTabY = ImGui::GetCursorPosY();
            std::string disp = MidiEngine::Instance().GetDetectedSynth();
            if (MidiEngine::Instance().IsConnected() && !disp.empty() && disp != "Querying...") {
                auto nameX = [&disp] { return ImGui::GetWindowContentRegionMax().x - ImGui::CalcTextSize(disp.c_str()).x; };
                const float tabsEnd = 318.0f * main_scale;
                if (nameX() < tabsEnd && disp.rfind("Yamaha ", 0) == 0) disp.erase(0, 7);
                if (nameX() >= tabsEnd) { // right of the tabs, or not at all
                    ImGui::SetCursorPos(ImVec2(nameX(), preTabY + ImGui::GetStyle().FramePadding.y));
                    ImGui::TextColored(config.lightUI ? ImVec4(0.18f, 0.44f, 0.80f, 1.0f) : ImVec4(0.49f, 0.76f, 1.0f, 1.0f), "%s", disp.c_str());
                    ImGui::SetCursorPosY(preTabY);
                }
            }

            if (ImGui::BeginTabBar("Tabs")) {
                // Connection Tab
                if (ImGui::BeginTabItem("Connection")) {
                    ImGui::Spacing();

                    MidiServiceStatus currentStatus = MidiEngine::Instance().GetDriverStatus();
                    if (currentStatus == MidiServiceStatus::INITIALIZING) {
                        ImGui::TextWrapped("Looking for a virtual MIDI cable...");
                        ImGui::Separator();
                    } else if (currentStatus == MidiServiceStatus::NOT_RESPONDING || currentStatus == MidiServiceStatus::UNAVAILABLE) {
                        MidiBackend requested = MidiEngine::Instance().GetRequestedBackend();
                        auto greenButton = [](const char* label) {
                            ImGui::PushStyleColor(ImGuiCol_Button, ImVec4(0.1f, 0.5f, 0.1f, 1.0f));
                            ImGui::PushStyleColor(ImGuiCol_ButtonHovered, ImVec4(0.2f, 0.6f, 0.2f, 1.0f));
                            ImGui::PushStyleColor(ImGuiCol_ButtonActive, ImVec4(0.0f, 0.4f, 0.0f, 1.0f));
                            bool clicked = ImGui::Button(label);
                            ImGui::PopStyleColor(3);
                            return clicked;
                        };

                        // Dark red in both themes, so the text on it is always light
                        ImGui::PushStyleColor(ImGuiCol_ChildBg, ImVec4(0.36f, 0.14f, 0.16f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_Text, ImVec4(1.0f, 1.0f, 1.0f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_Button, ImVec4(0.50f, 0.22f, 0.25f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_ButtonHovered, ImVec4(0.60f, 0.28f, 0.31f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_ButtonActive, ImVec4(0.45f, 0.18f, 0.21f, 1.0f));
                        ImGui::BeginChild("MidiError", ImVec2(0, 0), ImGuiChildFlags_Borders | ImGuiChildFlags_AutoResizeY);
                        const ImVec4 titleCol(1.0f, 0.6f, 0.6f, 1.0f);
                        auto tryAgainButton = [&]() {
                            if (greenButton("Try again")) MidiEngine::Instance().InitDriverStatus(config);
                        };
                        auto sbvmidiButton = [&]() {
                            ImGui::SameLine();
                            const std::wstring& setup = AppConfigManager::SbvmidiSetup();
                            if (setup.empty()) {
                                if (ImGui::Button("Download sbvmidi")) ShellExecuteA(NULL, "open", "https://springbeats.com/sbvmidi/", NULL, NULL, SW_SHOWNORMAL);
                            } else if (ImGui::Button("Install sbvmidi")) {
                                // On its own thread: ShellExecute waits for the administrator prompt
                                std::thread([setup] { ShellExecuteW(NULL, L"open", setup.c_str(), NULL, NULL, SW_SHOWNORMAL); }).detach();
                            }
                        };
                        if (currentStatus == MidiServiceStatus::NOT_RESPONDING) {
                            // No "Try again": the engine never calls a service that has hung once
                            ImGui::TextColored(ImVec4(1.0f, 0.8f, 0.0f, 1.0f), "The Windows MIDI Service stopped responding.");
                            ImGui::TextWrapped("Restart the PC, or end the Windows MIDI Service in Task Manager and reopen ToHost Bridge. Or pick another cable in Settings.");
                            if (ImGui::Button("Open Task Manager")) ShellExecuteA(NULL, "open", "taskmgr.exe", NULL, NULL, SW_SHOWNORMAL);
                        } else if (requested == MidiBackend::Wms) {
                            ImGui::TextColored(titleCol, "Windows MIDI Services didn't start.");
                            ImGui::TextWrapped("%s Try again, or pick another cable in Settings.", MidiEngine::Instance().GetDriverError().c_str());
                            tryAgainButton();
                            ImGui::SameLine();
                            if (ImGui::Button("About Windows MIDI Services")) ShellExecuteA(NULL, "open", "https://aka.ms/midi", NULL, NULL, SW_SHOWNORMAL);
                        } else if (requested == MidiBackend::Sbvmidi) {
                            ImGui::TextColored(titleCol, "Can't find the sbvmidi ports.");
                            ImGui::TextWrapped("Install sbvmidi, then click Try again.");
                            tryAgainButton();
                            sbvmidiButton();
                        } else {
                            ImGui::TextColored(titleCol, "No virtual MIDI cable found.");
                            if (HasWmsBackend()) ImGui::TextWrapped("%s", MidiEngine::Instance().GetDriverError().c_str());
                            ImGui::TextWrapped("Install sbvmidi, then click Try again. Already have a cable? Select it in Settings.");
                            tryAgainButton();
                            sbvmidiButton();
                        }
                        ImGui::EndChild();
                        ImGui::PopStyleColor(5);
                        ImGui::Separator();
                    }

                    bool portsRunning = MidiEngine::Instance().AnyPortsOpen();
                    bool isConnected = MidiEngine::Instance().IsConnected();
                    bool isConnecting = MidiEngine::Instance().IsConnecting();
                    const bool connectionLost = MidiEngine::Instance().IsConnectionLost();
                    const bool reconnecting = config.autoReconnect && connectionLost;

                    // Is there at least one port to open?
                    bool anyPortTicked = config.portInEnabled;
                    bool anyPortUsable = config.portInEnabled && !config.customIn.empty();
                    for (int i = 0; i < 7; ++i) {
                        if (!config.portEnabled[i]) continue;
                        anyPortTicked = true;
                        if (!config.customOut[i].empty()) anyPortUsable = true;
                    }
                    if (config.midiBackend != MidiBackend::Custom) anyPortUsable = anyPortTicked;

                    SectionTitle("COM port");
                    const float refreshWidth = 80 * main_scale;
                    bool disableComSelect = isConnected || isConnecting || comPorts.empty();
                    if (disableComSelect) ImGui::BeginDisabled();
                    ImGui::SetNextItemWidth(ImGui::GetContentRegionAvail().x - refreshWidth - ImGui::GetStyle().ItemSpacing.x);
                    if (ImGui::BeginCombo("##comport", HasComPort() ? comPorts[selectedComPort] : (comPorts.empty() ? "None" : "Choose"))) {
                        for (int i = 0; i < static_cast<int>(comPorts.size()); ++i) {
                            if (ImGui::Selectable(comPorts[i], i == selectedComPort)) {
                                selectedComPort = i;
                                config.comPortName = comPortsVec[i];
                                AppConfigManager::SaveSettings(config);
                                if (!waitingForPort.empty()) {
                                    // The user chose another port, so stop waiting for the saved one
                                    waitingForPort.clear();
                                    MidiEngine::Instance().SetConnectionStatus("");
                                }
                            }
                        }
                        ImGui::EndCombo();
                    }
                    if (disableComSelect) ImGui::EndDisabled();

                    ImGui::SameLine();
                    ImGui::BeginDisabled(isConnected || isConnecting);
                    if (ImGui::Button("Refresh", ImVec2(refreshWidth, 0))) {
                        RefreshComPorts();
                    }
                    ImGui::EndDisabled();

                    SectionTitle("MIDI ports");
                    ImGui::BeginDisabled(portsRunning || isConnected || isConnecting);
                    if (PortToggles("pe", config.portEnabled, config.portInEnabled)) AppConfigManager::SaveSettings(config);
                    ImGui::EndDisabled();

                    ImGui::Spacing();
                    ImGui::Spacing();
                    bool disableConnect = !HasComPort() || !anyPortUsable || isConnected || isConnecting || MidiEngine::Instance().GetDriverStatus() != MidiServiceStatus::AVAILABLE;
                    float halfBtnWidth = (ImGui::GetContentRegionAvail().x - ImGui::GetStyle().ItemSpacing.x) / 2.0f;

                    ImGui::BeginDisabled(disableConnect);
                    ImGui::PushStyleColor(ImGuiCol_Button, ImVec4(0.18f, 0.40f, 0.70f, 1.0f));
                    ImGui::PushStyleColor(ImGuiCol_ButtonHovered, ImVec4(0.24f, 0.48f, 0.80f, 1.0f));
                    ImGui::PushStyleColor(ImGuiCol_ButtonActive, ImVec4(0.14f, 0.33f, 0.60f, 1.0f));
                    ImGui::PushStyleColor(ImGuiCol_Text, ImVec4(1.0f, 1.0f, 1.0f, 1.0f));
                    if (ImGui::Button("Connect", ImVec2(halfBtnWidth, 30 * main_scale))) {
                        waitingForPort.clear();
                        DoConnect();
                    }
                    ImGui::PopStyleColor(4);
                    ImGui::EndDisabled();

                    ImGui::SameLine();
                    // While connecting, Disconnect asks the connect thread to stop. The
                    // buttons stay disabled until that thread has actually finished.
                    const bool waiting = !waitingForPort.empty();
                    const bool aborting = isConnecting && MidiEngine::Instance().IsAbortRequested();
                    const bool canCancel = !isConnected && !aborting && (isConnecting || waiting || reconnecting);
                    ImGui::BeginDisabled((!isConnected && !canCancel) || aborting);
                    if (ImGui::Button(canCancel ? "Cancel" : "Disconnect", ImVec2(halfBtnWidth, 30 * main_scale))) {
                        if (isConnecting) {
                            MidiEngine::Instance().AbortConnect();
                            MidiEngine::Instance().SetConnectionLost(false); // or it would try again
                            MidiEngine::Instance().SetConnectionStatus("Cancelling...");
                        } else if (waiting) {
                            waitingForPort.clear();
                            MidiEngine::Instance().SetConnectionStatus("");
                        } else {
                            // Also cancels auto-reconnect after the port was lost
                            RunCloseTask("Disconnecting...", [] { MidiEngine::Instance().DisconnectSerial(); });
                        }
                    }
                    ImGui::EndDisabled();

                    ImGui::Spacing();

                    // Status and controls
                    float footerHeight = isConnected ? (36.0f * main_scale) : 0.0f;

                    if (!isConnected && MidiEngine::Instance().AnyPortsOpen()) {
                        ImGui::Spacing();
                        ImGui::BeginDisabled(isConnecting);
                        ImGui::PushStyleColor(ImGuiCol_Button,        ImVec4(0.68f, 0.38f, 0.10f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_ButtonHovered, ImVec4(0.78f, 0.46f, 0.15f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_ButtonActive,  ImVec4(0.5f, 0.2f, 0.0f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_Text,          ImVec4(1.0f, 1.0f, 1.0f, 1.0f));
                        if (ImGui::Button("Stop virtual ports", ImVec2(-1, 26 * main_scale))) {
                            RunCloseTask("Closing the virtual ports...", [] {
                                MidiEngine::Instance().CloseAllPorts();
                                MidiEngine::Instance().SetConnectionStatus("Disconnected.");
                                Logger::AddLog(LogSourceType::APP_INFO, "Virtual MIDI ports closed.");
                            });
                        }
                        ImGui::PopStyleColor(4);
                        ImGui::EndDisabled();
                        ImGui::Spacing();
                    }

                    // Nothing to say while the message above the controls covers it
                    const bool showStatus = currentStatus == MidiServiceStatus::AVAILABLE || isConnected || isConnecting ||
                                            connectionLost || !MidiEngine::Instance().GetConnectionStatus().empty();
                    ImGui::PushStyleColor(ImGuiCol_ChildBg, ImGui::GetStyleColorVec4(ImGuiCol_ScrollbarBg));
                    ImGui::BeginChild("StatusScrollArea", ImVec2(0, -footerHeight), showStatus ? ImGuiChildFlags_Borders : ImGuiChildFlags_None,
                                      showStatus ? ImGuiWindowFlags_None : ImGuiWindowFlags_NoBackground);
                    ImGui::PopStyleColor();
                    if (isConnecting) {
                        std::string curStat = MidiEngine::Instance().GetConnectionStatus();
                        ImGui::TextWrapped("%s", curStat.c_str());
                    } else if (connectionLost) {
                        const std::string lostPort = MidiEngine::Instance().GetActiveComName();
                        // A failed reconnect leaves its own message
                        std::string curStat = MidiEngine::Instance().GetConnectionStatus();
                        if (curStat.empty() || curStat == "COM port disconnected!") curStat = lostPort + " was disconnected.";
                        ImGui::PushStyleColor(ImGuiCol_Text, config.lightUI ? ImVec4(0.75f, 0.0f, 0.0f, 1.0f) : ImVec4(1.0f, 0.4f, 0.4f, 1.0f));
                        ImGui::TextWrapped("%s", curStat.c_str());
                        ImGui::PopStyleColor();
                        ImGui::TextWrapped(reconnecting
                            ? "It will reconnect when %s is back."
                            : "Plug %s back in, then click Connect.", lostPort.c_str());
                    } else if (isConnected) {
                        ImGui::PushFont(g_boldFont);
                        ImGui::Text("Connected to %s", MidiEngine::Instance().GetActiveComName().c_str());
                        ImGui::PopFont();
                        ImGui::SameLine();
                        ImGui::TextDisabled("Cable: %s", MidiBackendName(MidiEngine::Instance().GetActiveBackend()));

                        char chargeBuf[64];
                        snprintf(chargeBuf, sizeof(chargeBuf), "Serial load: %.0f%%", MidiEngine::Instance().GetChargePercent());
                        ImVec4 chargeCol = config.lightUI ? ImVec4(0.0f, 0.45f, 0.0f, 1.0f) : ImVec4(0.6f, 1.0f, 0.6f, 1.0f);
                        ImGui::TextColored(chargeCol, "%s", chargeBuf);

                        // Up to 4 per row, like the buttons above: 8 ports fit without scrolling
                        const std::vector<std::string> ports = MidiEngine::Instance().GetOpenPortNames();
                        float widest = 1.0f;
                        for (const auto& name : ports) widest = (std::max)(widest, ImGui::CalcTextSize(name.c_str()).x);
                        const float cell = ImGui::GetTreeNodeToLabelSpacing() + widest;
                        const int columns = std::clamp(static_cast<int>(ImGui::GetContentRegionAvail().x / cell), 1, 4);
                        ImGui::Spacing();
                        if (ImGui::BeginTable("OpenPorts", columns, ImGuiTableFlags_NoPadInnerX)) {
                            for (const auto& name : ports) {
                                ImGui::TableNextColumn();
                                ImGui::BulletText("%s", name.c_str());
                            }
                            ImGui::EndTable();
                        }
                    } else {
                        const std::string curStat = MidiEngine::Instance().GetConnectionStatus();
                        if (!curStat.empty()) {
                            ImGui::TextWrapped("%s", curStat.c_str());
                            ImGui::Spacing();
                        }
                        // What is missing before Connect works, or how to start
                        if (currentStatus != MidiServiceStatus::AVAILABLE) {
                            // the message above the controls covers it
                        } else if (comPorts.empty()) {
                            ImGui::TextWrapped("No COM port found. Plug in your serial adapter and click Refresh.");
                        } else if (waiting) {
                            ImGui::TextWrapped("Plug it in to connect, or choose another port.");
                        } else if (!HasComPort()) {
                            ImGui::TextWrapped("%s isn't plugged in. Plug it in and click Refresh, or choose another port.", config.comPortName.c_str());
                        } else if (!anyPortTicked) {
                            ImGui::TextWrapped("Turn on at least one port above.");
                        } else if (!anyPortUsable) {
                            ImGui::TextWrapped("Choose your cable's ports in Settings first.");
                        } else if (curStat.empty()) {
                            ImGui::TextWrapped("1. Set the switch on the back of your synth to PC-2.");
                            ImGui::TextWrapped("2. Choose its COM port and turn on the MIDI ports you need.");
                            ImGui::TextWrapped("3. Click Connect.");
                            if (config.midiBackend == MidiBackend::Custom) ImGui::TextWrapped("4. In your DAW, use your cable's ports.");
                            else ImGui::TextWrapped("4. In your DAW, use \"%s Out 1\" and up, and \"%s In\".", config.baseName, config.baseName);
                        }
                    }
                    ImGui::EndChild();

                    if (isConnected) {
                        ImGui::Spacing();
                        ImGui::PushStyleColor(ImGuiCol_Button, ImVec4(0.70f, 0.22f, 0.24f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_ButtonHovered, ImVec4(0.80f, 0.28f, 0.30f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_ButtonActive, ImVec4(0.5f, 0.0f, 0.0f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_Text, ImVec4(1.0f, 1.0f, 1.0f, 1.0f));
                        if (ImGui::Button("Panic! (All Notes Off)", ImVec2(ImGui::GetContentRegionAvail().x * 0.5f, 26 * main_scale))) {
                            MidiEngine::Instance().SendPanic();
                        }
                        ImGui::PopStyleColor(4);

                        ImGui::SameLine();
                        ImGui::PushStyleColor(ImGuiCol_Button, ImVec4(0.18f, 0.40f, 0.70f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_ButtonHovered, ImVec4(0.24f, 0.48f, 0.80f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_ButtonActive, ImVec4(0.0f, 0.2f, 0.5f, 1.0f));
                        ImGui::PushStyleColor(ImGuiCol_Text, ImVec4(1.0f, 1.0f, 1.0f, 1.0f));
                        if (ImGui::Button("XG Reset", ImVec2(-1, 26 * main_scale))) {
                            MidiEngine::Instance().SendXgReset(config);
                        }
                        ImGui::PopStyleColor(4);
                    }

                    ImGui::EndTabItem();
                }

                // Debug View Tab
                if (ImGui::BeginTabItem("Debug View")) {
                    static bool showDebugFilters = false;
                    ImGui::Spacing();

                    if (showDebugFilters) {

                        // Ports (Out 1..7, In)
                        PortToggles("df", filterState.out, filterState.in_);
                        ImGui::Checkbox("System", &filterState.sys); ImGui::SameLine();
                        ImGui::Checkbox("Hide clock", &filterState.sync); ImGui::SameLine();
                        ImGui::Checkbox("Timestamp", &showTimestamp); ImGui::SameLine();
                        ImGui::Checkbox("Description", &showNames);
                        ImGui::Spacing();
                    }

                    size_t currentLogVersion = Logger::GetLogVersion();
                    bool filterChanged = (filterState != lastFilterState);
                    bool logChanged    = (currentLogVersion != snapshotLogVersion);

                    // Copying the log blocks the MIDI threads that write to it, so do it at most 10 times a second
                    auto snapshotNow = std::chrono::steady_clock::now();
                    bool rebuilt = false;
                    if (filterChanged || (!logPaused && logChanged && snapshotNow - lastSnapshotTime >= std::chrono::milliseconds(100))) {
                        RebuildSnapshot();
                        lastSnapshotTime = snapshotNow;
                        rebuilt = true;
                    }

                    ImGui::BeginChild("LogRegion", ImVec2(0, -ImGui::GetTextLineHeightWithSpacing() * 1.8f), true, ImGuiWindowFlags_HorizontalScrollbar);
                    // Follow new messages, unless the user scrolled up
                    const bool atBottom = ImGui::GetScrollY() >= ImGui::GetScrollMaxY() - 1.0f;
                    if (cachedSnapshot.empty()) ImGui::TextDisabled("No messages yet.");
                    ImGuiListClipper clipper;
                    clipper.Begin(static_cast<int>(cachedSnapshot.size()));
                    while (clipper.Step()) for (int row = clipper.DisplayStart; row < clipper.DisplayEnd; ++row) {
                        const LogEntry& line = cachedSnapshot[row];
                        ImVec4 drawCol;
                        switch (line.source) {
                            case LogSourceType::APP_INFO:    drawCol = config.colSys; break;
                            case LogSourceType::COM_IN:      
                            case LogSourceType::COM_IN_SYNC: drawCol = config.colIn; break;
                            case LogSourceType::APP_OUT_1:   drawCol = config.colOut[0]; break;
                            case LogSourceType::APP_OUT_2:   drawCol = config.colOut[1]; break;
                            case LogSourceType::APP_OUT_3:   drawCol = config.colOut[2]; break;
                            case LogSourceType::APP_OUT_4:   drawCol = config.colOut[3]; break;
                            case LogSourceType::APP_OUT_5:   drawCol = config.colOut[4]; break;
                            case LogSourceType::APP_OUT_6:   drawCol = config.colOut[5]; break;
                            case LogSourceType::APP_OUT_7:   drawCol = config.colOut[6]; break;
                            default: drawCol = ImVec4(1, 1, 1, 1); break;
                        }

                        std::string display = showTimestamp ? (line.timestamp + line.text) : line.text;
                        if (showNames && !line.cmdName.empty())
                            ImGui::TextColored(drawCol, "%s %s", display.c_str(), line.cmdName.c_str());
                        else
                            ImGui::TextColored(drawCol, "%s", display.c_str());
                    }

                    static bool jumpToEnd = false; // after Resume
                    if ((rebuilt && atBottom) || jumpToEnd) {
                        jumpToEnd = false;
                        ImGui::SetScrollHereY(1.0f);
                    }

                    ImGui::EndChild();

                    ImGui::Separator();
                    if (ImGui::Button("Clear")) {
                        Logger::ClearLogs();
                        cachedSnapshot.clear();
                        pausedLog.clear();
                    }
                    ImGui::SameLine();
                    if (ImGui::Button(logPaused ? "Resume" : "Pause", ImVec2(70 * main_scale, 0))) {
                        logPaused = !logPaused;
                        pausedLog.clear();
                        if (logPaused) {
                            FilterState everything;
                            everything.sync = false;
                            pausedLog = Logger::BuildSnapshot(everything);
                        } else {
                            jumpToEnd = true;
                        }
                        RebuildSnapshot();
                    }
                    ImGui::SameLine();
                    if (ImGui::Button("Copy")) {
                        std::string all;
                        for (const auto& l : cachedSnapshot) {
                            if (showTimestamp) all += l.timestamp;
                            all += l.text;
                            if (showNames && !l.cmdName.empty()) all += " " + l.cmdName;
                            all += "\r\n";
                        }
                        ImGui::SetClipboardText(all.c_str());
                    }
                    ImGui::SameLine();
                    if (ImGui::Button(showDebugFilters ? "Hide filters" : "Show filters")) {
                        showDebugFilters = !showDebugFilters;
                    }
                    ImGui::SameLine();
                    ImGui::BeginDisabled(!MidiEngine::Instance().IsConnected());
                    if (ImGui::Button("Get synth info")) {
                        MidiEngine::Instance().QuerySynthIdentity();
                    }
                    ImGui::EndDisabled();

                    ImGui::EndTabItem();
                }

                // Settings Tab
                if (ImGui::BeginTabItem("Settings")) {
                    bool settingsChanged = false;
                    // If the window cannot be tall enough, only this part scrolls
                    ImGui::BeginChild("SettingsScroll");

                    if (ImGui::BeginTable("Options", 2)) {
                        ImGui::TableNextColumn();
                        SectionTitle("Window");
                        if (ImGui::Checkbox("Start with Windows", &config.startWithWindows)) {
                            AppConfigManager::SetStartWithWindowsRegistry(config.startWithWindows);
                            settingsChanged = true;
                        }
                        if (ImGui::Checkbox("Start in the system tray", &config.startMinimized)) settingsChanged = true;
                        if (ImGui::Checkbox("Minimize to the system tray", &config.reduceToTray)) settingsChanged = true;
                        if (ImGui::Checkbox("Stay on top", &config.stayOnTop)) {
                            SetWindowPos(hwnd, config.stayOnTop ? HWND_TOPMOST : HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE);
                            settingsChanged = true;
                        }
                        if (ImGui::Checkbox("Light mode", &config.lightUI)) {
                            ApplyTheme(hwnd, config.lightUI);
                            AppConfigManager::SwitchLogColors(config, config.lightUI);
                            settingsChanged = true;
                        }

                        ImGui::TableNextColumn();
                        SectionTitle("Connection");
                        if (ImGui::Checkbox("Connect when the app starts", &config.autoStartVirtualMidi)) settingsChanged = true;
                        if (ImGui::Checkbox("Reconnect automatically", &config.autoReconnect)) settingsChanged = true;
                        if (ImGui::Checkbox("Pass MIDI clock and sync", &config.transmitSync)) {
                            MidiEngine::Instance().SetPassSync(config.transmitSync);
                            settingsChanged = true;
                        }
                        if (ImGui::Checkbox("Detect the synth model", &config.autoGetSynthInfo)) settingsChanged = true;
                        ImGui::EndTable();
                    }

                    // Virtual MIDI cable
                    SectionTitle("Virtual MIDI cable");
                    {
                        bool portsBusy = MidiEngine::Instance().AnyPortsOpen() || MidiEngine::Instance().IsConnected() ||
                                         MidiEngine::Instance().IsConnecting() ||
                                         MidiEngine::Instance().GetDriverStatus() == MidiServiceStatus::INITIALIZING;

                        std::vector<MidiBackend> choices = { MidiBackend::Auto };
                        if (HasWmsBackend()) choices.push_back(MidiBackend::Wms);
                        choices.push_back(MidiBackend::Sbvmidi);
                        choices.push_back(MidiBackend::Custom);

                        ImGui::BeginDisabled(portsBusy);
                        ImGui::SetNextItemWidth(205 * main_scale);
                        if (ImGui::BeginCombo("##backend", MidiBackendName(config.midiBackend))) {
                            for (MidiBackend b : choices) {
                                if (ImGui::Selectable(MidiBackendName(b), config.midiBackend == b) && config.midiBackend != b) {
                                    config.midiBackend = b;
                                    if (b == MidiBackend::Custom) RefreshMidiDeviceLists();
                                    MidiEngine::Instance().InitDriverStatus(config);
                                    settingsChanged = true;
                                }
                            }
                            ImGui::EndCombo();
                        }
                        ImGui::EndDisabled();
                        if (portsBusy && MidiEngine::Instance().AnyPortsOpen()) {
                            ImGui::SameLine();
                            ImGui::TextDisabled("(stop the ports to change this)");
                        } else if (config.midiBackend == MidiBackend::Custom) {
                            ImGui::SameLine();
                            if (ImGui::Button("Refresh ports")) RefreshMidiDeviceLists();
                        } else if (config.midiBackend == MidiBackend::Auto && MidiEngine::Instance().GetDriverStatus() == MidiServiceStatus::AVAILABLE) {
                            ImGui::SameLine();
                            ImGui::TextDisabled("In use: %s", MidiBackendName(MidiEngine::Instance().GetActiveBackend()));
                        }

                        switch (config.midiBackend) {
                            case MidiBackend::Auto:
                                ImGui::TextWrapped(HasWmsBackend()
                                    ? "Uses Windows MIDI Services, or sbvmidi if that doesn't work."
                                    : "Uses sbvmidi. Windows MIDI Services needs 64-bit Windows 11 25H2.");
                                break;
                            case MidiBackend::Wms:
                                ImGui::TextWrapped("ToHost Bridge creates the ports itself. You don't need to install anything.");
                                break;
                            case MidiBackend::Sbvmidi:
                                ImGui::TextWrapped("In your music software, Springbeats vMIDI1 to 7 are Out 1 to 7, and vMIDI8 is In.");
                                break;
                            case MidiBackend::Custom:
                                ImGui::TextWrapped("For each Out, pick the port that receives what your DAW plays. For In, pick the port that leads back to your DAW.");
                                break;
                        }

                        if (config.midiBackend == MidiBackend::Custom) {
                            ImGui::BeginDisabled(portsBusy);
                            auto deviceCombo = [&](const char* label, std::string& value, const std::vector<std::string>& devices) {
                                ImGui::SetNextItemWidth(ImGui::GetContentRegionAvail().x - ImGui::CalcTextSize("Out 7").x - ImGui::GetStyle().ItemInnerSpacing.x);
                                if (ImGui::BeginCombo(label, value.empty() ? "(not used)" : value.c_str())) {
                                    if (ImGui::Selectable("(not used)", value.empty())) { value.clear(); settingsChanged = true; }
                                    for (const auto& d : devices) {
                                        if (ImGui::Selectable(d.c_str(), d == value)) { value = d; settingsChanged = true; }
                                    }
                                    ImGui::EndCombo();
                                }
                            };
                            // Out 1-4 on the left, Out 5-7 and In on the right
                            if (ImGui::BeginTable("CablePorts", 2)) {
                                for (int cell = 0; cell < 8; ++cell) {
                                    ImGui::TableNextColumn();
                                    const int i = cell / 2 + (cell % 2) * 4;
                                    if (i == 7) {
                                        deviceCombo("In##custom", config.customIn, midiOutDevices);
                                    } else {
                                        std::string lbl = "Out " + std::to_string(i + 1) + "##custom";
                                        deviceCombo(lbl.c_str(), config.customOut[i], midiInDevices);
                                    }
                                }
                                ImGui::EndTable();
                            }
                            ImGui::EndDisabled();

                            // Same cable on both sides would feed the synth's output back into it
                            bool loop = false;
                            for (int i = 0; i < 7 && !config.customIn.empty(); ++i) {
                                if (config.customOut[i] == config.customIn) loop = true;
                            }
                            if (loop) {
                                ImGui::TextColored(config.lightUI ? ImVec4(0.65f, 0.3f, 0.0f, 1.0f) : ImVec4(1.0f, 0.6f, 0.0f, 1.0f),
                                    "In and Out share a port, so the synth would get its own data back.");
                            }
                        }
                    }
                    SectionTitle("Debug View colors");

                    if (ImGui::BeginTable("Colors", 5)) {
                        auto colorBox = [&](const char* label, ImVec4& color) {
                            ImGui::TableNextColumn();
                            if (ImGui::ColorEdit4(label, &color.x, ImGuiColorEditFlags_NoInputs)) saveWhenReleased = true;
                        };
                        for (int i = 0; i < 7; ++i) colorBox(("Out " + std::to_string(i + 1)).c_str(), config.colOut[i]);
                        colorBox("In", config.colIn);
                        colorBox("System", config.colSys);
                        ImGui::EndTable();
                    }
                    if (config.midiBackend == MidiBackend::Custom) {
                        ownCableContentH = static_cast<int>(std::ceil(ImGui::GetCursorPosY() - ImGui::GetStyle().ItemSpacing.y));
                        ownCableMissingH = ownCableContentH - static_cast<int>(ImGui::GetWindowHeight());
                    }
                    ImGui::EndChild();

                    if (settingsChanged) {
                        AppConfigManager::SaveSettings(config);
                    }

                    ImGui::EndTabItem();
                }

                // About Tab
                if (ImGui::BeginTabItem("About")) {
                    ImGui::Spacing();
                    ImGui::Spacing();

                    ImGui::TextWrapped("Connects Yamaha synths with a TO HOST serial port to Windows.");
                    ImGui::Spacing();
                    ImGui::TextWrapped("All 7 Out ports share one 38,400 baud serial cable, so you can play every part of a multi-port synth. You don't need Yamaha's old CBX driver.");
                    ImGui::Spacing();
                    ImGui::TextWrapped("The virtual ports come from Windows MIDI Services, sbvmidi or your own cable. sbvmidi is made by Springbeats and free for end users under the Springbeats license.");
                    ImGui::Spacing();
                    ImGui::Text("Made by");
                    ImGui::SameLine();
                    ImGui::TextColored(
                        config.lightUI ? ImVec4(0.0f, 0.2f, 0.6f, 1.0f) : ImVec4(0.4f, 0.8f, 1.0f, 1.0f),
                        "Maxime Coppola");
                    ImGui::Spacing();
                    if (HasWmsBackend()) {
                        if (ImGui::Button("aka.ms/midi")) {
                            ShellExecuteA(NULL, "open", "https://aka.ms/midi", NULL, NULL, SW_SHOWNORMAL);
                        }
                        ImGui::SameLine();
                    }
                    if (ImGui::Button("springbeats.com/sbvmidi")) {
                        ShellExecuteA(NULL, "open", "https://springbeats.com/sbvmidi/", NULL, NULL, SW_SHOWNORMAL);
                    }

                    ImGui::EndTabItem();
                }

                ImGui::EndTabBar();
            }
            ImGui::End();
        }

        ImGui::Render();
        const float clear_color_with_alpha[4] = { clear_color.x * clear_color.w, clear_color.y * clear_color.w, clear_color.z * clear_color.w, clear_color.w };
        g_pd3dDeviceContext->OMSetRenderTargets(1, &g_mainRenderTargetView, nullptr);
        g_pd3dDeviceContext->ClearRenderTargetView(g_mainRenderTargetView, clear_color_with_alpha);
        ImGui_ImplDX11_RenderDrawData(ImGui::GetDrawData());

        HRESULT hr = g_pSwapChain->Present(1, 0);
        g_SwapChainOccluded = (hr == DXGI_STATUS_OCCLUDED);
        // After a graphics driver update or crash. Present then returns at once, every time.
        if (FAILED(hr)) g_deviceLost = true;

        windowGrowth.Update(hwnd, ownCableContentH, ownCableMissingH);
    }

    // Exit Cleanup: Silence and stop
    if (!g_stuckAtExit.load()) {
        if (MidiEngine::Instance().IsConnected()) MidiEngine::Instance().SendPanic(true);
        if (!MidiEngine::Instance().Shutdown()) g_stuckAtExit.store(true);
    }

    if (saveWhenReleased) AppConfigManager::SaveSettings(config);
    else AppConfigManager::SaveImguiIniToSettings();
    if (g_stuckAtExit.load()) {
        // The stuck thread still holds the engine, so a normal exit would wait for it forever
        Logger::AddLog(LogSourceType::APP_INFO, "The MIDI ports did not close in time. Exiting anyway.");
        Logger::Stop();
        TerminateProcess(GetCurrentProcess(), 0);
    }

    TextRender::Shutdown();
    if (io.BackendRendererUserData) ImGui_ImplDX11_Shutdown();
    ImGui_ImplWin32_Shutdown();
    ImGui::DestroyContext();

    CleanupDeviceD3D();
    ::DestroyWindow(hwnd);
    ::UnregisterClassW(wc.lpszClassName, wc.hInstance);

    if (!AppConfigManager::IsWindows10OrGreater()) {
        CoUninitialize();
    }
    if (g_hInstanceMutex) {
        CloseHandle(g_hInstanceMutex);
        g_hInstanceMutex = NULL;
    }

    return 0;
}

bool CreateDeviceD3D(HWND hWnd) {
    HMODULE hD3D11 = LoadLibraryA("d3d11.dll");
    if (!hD3D11) return false;

    typedef HRESULT(WINAPI* PFND3D11CreateDeviceAndSwapChain)(
        IDXGIAdapter*, D3D_DRIVER_TYPE, HMODULE, UINT,
        const D3D_FEATURE_LEVEL*, UINT, UINT,
        const DXGI_SWAP_CHAIN_DESC*, IDXGISwapChain**,
        ID3D11Device**, D3D_FEATURE_LEVEL*, ID3D11DeviceContext**);

    auto pD3D11CreateDeviceAndSwapChain = reinterpret_cast<PFND3D11CreateDeviceAndSwapChain>(GetProcAddress(hD3D11, "D3D11CreateDeviceAndSwapChain"));
    if (!pD3D11CreateDeviceAndSwapChain) return false;

    DXGI_SWAP_CHAIN_DESC sd = {};
    sd.BufferCount = 2;
    sd.BufferDesc.Width = 0;
    sd.BufferDesc.Height = 0;
    sd.BufferDesc.Format = DXGI_FORMAT_R8G8B8A8_UNORM;
    sd.BufferDesc.RefreshRate.Numerator = 60;
    sd.BufferDesc.RefreshRate.Denominator = 1;
    sd.Flags = DXGI_SWAP_CHAIN_FLAG_ALLOW_MODE_SWITCH;
    sd.BufferUsage = DXGI_USAGE_RENDER_TARGET_OUTPUT;
    sd.OutputWindow = hWnd;
    sd.SampleDesc.Count = 1;
    sd.SampleDesc.Quality = 0;
    sd.Windowed = TRUE;
    sd.SwapEffect = DXGI_SWAP_EFFECT_DISCARD;

    UINT createDeviceFlags = 0;
    D3D_FEATURE_LEVEL featureLevel;
    const D3D_FEATURE_LEVEL featureLevelArray[2] = { D3D_FEATURE_LEVEL_11_0, D3D_FEATURE_LEVEL_10_0 };
    HRESULT res = pD3D11CreateDeviceAndSwapChain(nullptr, D3D_DRIVER_TYPE_HARDWARE, nullptr, createDeviceFlags, featureLevelArray, 2, D3D11_SDK_VERSION, &sd, &g_pSwapChain, &g_pd3dDevice, &featureLevel, &g_pd3dDeviceContext);
    if (FAILED(res)) { // draw without the graphics card
        res = pD3D11CreateDeviceAndSwapChain(nullptr, D3D_DRIVER_TYPE_WARP, nullptr, createDeviceFlags, featureLevelArray, 2, D3D11_SDK_VERSION, &sd, &g_pSwapChain, &g_pd3dDevice, &featureLevel, &g_pd3dDeviceContext);
    }

    if (res != S_OK) return false;

    CreateRenderTarget();
    return true;
}

// False if the graphics card is not back yet; the caller tries again later
bool RecreateDevice(HWND hWnd) {
    static const bool ownText = TextRender::IsActive(); // the font atlas then needs our shader
    TextRender::Shutdown();
    if (ImGui::GetIO().BackendRendererUserData) ImGui_ImplDX11_Shutdown();
    CleanupDeviceD3D();
    if (!CreateDeviceD3D(hWnd) || (ownText && !TextRender::Init(g_pd3dDevice))) return false;
    g_ResizeWidth = g_ResizeHeight = 0; // the new swap chain has the window's size
    g_SwapChainOccluded = false;
    return ImGui_ImplDX11_Init(g_pd3dDevice, g_pd3dDeviceContext);
}

void CleanupDeviceD3D() {
    CleanupRenderTarget();
    if (g_pSwapChain) { g_pSwapChain->Release(); g_pSwapChain = nullptr; }
    if (g_pd3dDeviceContext) { g_pd3dDeviceContext->Release(); g_pd3dDeviceContext = nullptr; }
    if (g_pd3dDevice) { g_pd3dDevice->Release(); g_pd3dDevice = nullptr; }
}

void CreateRenderTarget() {
    ID3D11Texture2D* pBackBuffer = nullptr;
    g_pSwapChain->GetBuffer(0, IID_PPV_ARGS(&pBackBuffer));
    if (pBackBuffer) {
        g_pd3dDevice->CreateRenderTargetView(pBackBuffer, nullptr, &g_mainRenderTargetView);
        pBackBuffer->Release();
    }
}

void CleanupRenderTarget() {
    if (g_mainRenderTargetView) { g_mainRenderTargetView->Release(); g_mainRenderTargetView = nullptr; }
}

extern IMGUI_IMPL_API LRESULT ImGui_ImplWin32_WndProcHandler(HWND hWnd, UINT msg, WPARAM wParam, LPARAM lParam);

LRESULT WINAPI WndProc(HWND hWnd, UINT msg, WPARAM wParam, LPARAM lParam) {
    // Sent when the taskbar appears: at logon, or after Explorer restarted
    static const UINT taskbarCreated = RegisterWindowMessageW(L"TaskbarCreated");
    if (msg == taskbarCreated && !::IsWindowVisible(hWnd) && !g_isShuttingDown.load()) {
        Shell_NotifyIconW(NIM_ADD, &g_nid);
        return 0;
    }
    if (ImGui_ImplWin32_WndProcHandler(hWnd, msg, wParam, lParam))
        return true;

    switch (msg) {
    case WM_GETMINMAXINFO:
        // Below this the port checkboxes and tabs no longer fit
        reinterpret_cast<MINMAXINFO*>(lParam)->ptMinTrackSize = {
            static_cast<LONG>(MIN_WINDOW_W * g_mainScale), static_cast<LONG>(MIN_WINDOW_H * g_mainScale) };
        return 0;
    case WM_SIZE:
        if (wParam == SIZE_MINIMIZED) {
            // Check reduceToTray
            AppConfig cfg;
            AppConfigManager::LoadSettings(cfg);
            if (cfg.reduceToTray) {
                Shell_NotifyIconW(NIM_ADD, &g_nid);
                ShowWindow(hWnd, SW_HIDE);
            }
            return 0;
        }
        g_ResizeWidth = static_cast<UINT>(LOWORD(lParam));
        g_ResizeHeight = static_cast<UINT>(HIWORD(lParam));
        return 0;
    case WM_SHOWWINDOW:
        if (wParam) Shell_NotifyIconW(NIM_DELETE, &g_nid); // also when a second copy brought it back
        break;
    case WM_TRAYICON:
        if (lParam == WM_LBUTTONUP || lParam == WM_RBUTTONUP || lParam == WM_LBUTTONDBLCLK) {
            ShowWindow(hWnd, SW_RESTORE);
            SetForegroundWindow(hWnd);
            Shell_NotifyIconW(NIM_DELETE, &g_nid);
        }
        return 0;
    case WM_CLOSE:
        // Hide right away; the main loop removes the ports, then exits
        ::SetPropW(hWnd, CLOSING_PROP, reinterpret_cast<HANDLE>(1));
        ::ShowWindow(hWnd, SW_HIDE);
        Shell_NotifyIconW(NIM_DELETE, &g_nid);
        g_isShuttingDown.store(true);
        return 0;
    case WM_SYSCOMMAND:
        if ((wParam & 0xfff0) == SC_KEYMENU) return 0;
        break;
    case WM_DESTROY:
        ::RemovePropW(hWnd, CLOSING_PROP);
        Shell_NotifyIconW(NIM_DELETE, &g_nid);
        ::PostQuitMessage(0);
        return 0;
    }
    return ::DefWindowProcW(hWnd, msg, wParam, lParam);
}
