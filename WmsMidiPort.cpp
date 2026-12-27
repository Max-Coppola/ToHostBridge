#include "WmsMidiPort.h"

#include <windows.h>
#include <cfgmgr32.h>
#include <algorithm>
#include <array>
#include <atomic>
#include <mutex>
#include <vector>

// Windows.Devices.Midi2 is the Windows MIDI Services API that ships with Windows 11.
// On PCs without it, C++/WinRT loads the copy of Windows.Devices.Midi2.dll next to the exe.
#include <winrt/Windows.Foundation.h>
#include <winrt/Windows.Foundation.Collections.h>
#include <winrt/Windows.Devices.Midi2.h>
#include <winrt/Windows.Devices.Midi2.Enumeration.h>
#include <winrt/Windows.Devices.Midi2.Transports.Virtual.h>

#pragma comment(lib, "cfgmgr32.lib")

using namespace winrt::Windows::Devices::Midi2;
using namespace winrt::Windows::Devices::Midi2::Enumeration;
using namespace winrt::Windows::Devices::Midi2::Transports::Virtual;
using MidiDir = MidiFunctionBlockDirection;

namespace {
    std::mutex g_wmsMutex;
    MidiSession g_session{ nullptr };
    std::atomic<bool> g_ready{ false };

    struct PreRegistered {
        std::string name;
        MidiDir direction{ MidiDir::Bidirectional };
        MidiVirtualDevice device{ nullptr };
    };
    std::vector<PreRegistered> g_preRegs;
    std::mutex g_registerMutex;               // held while PreRegister creates ports
    std::atomic<bool> g_shuttingDown{ false };

    constexpr size_t MAX_SYSEX_SIZE = 1024 * 1024;

    // WinRT calls work from any thread once it is in the MTA.
    void EnsureMta() {
        static thread_local bool done = false;
        if (!done) {
            CoInitializeEx(nullptr, COINIT_MULTITHREADED);
            done = true;
        }
    }

    std::wstring Widen(const std::string& s) {
        if (s.empty()) return {};
        int len = MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()), nullptr, 0);
        std::wstring w(len, L'\0');
        MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()), w.data(), len);
        return w;
    }

    // RtlGetVersion reports the real build even without a compatibility manifest.
    DWORD GetWindowsBuild() {
        using RtlGetVersionFn = LONG(WINAPI*)(PRTL_OSVERSIONINFOW);
        auto fn = reinterpret_cast<RtlGetVersionFn>(GetProcAddress(GetModuleHandleW(L"ntdll.dll"), "RtlGetVersion"));
        RTL_OSVERSIONINFOW info{};
        info.dwOSVersionInfoSize = sizeof(info);
        if (!fn || fn(&info) != 0) return 0;
        return info.dwBuildNumber;
    }

    void CloseDevice(MidiVirtualDevice& device) {
        if (!device) return;
        try { device.as<winrt::Windows::Foundation::IClosable>().Close(); } catch (...) {}
        device = nullptr;
    }

    // The service refuses ids with anything but A-Z a-z 0-9 - _ (CreateVirtualDevice then
    // returns null, without a reason), and only the first 32 characters count.
    // Two devices with the same id can crash the service, so names that don't fit are hashed.
    // https://github.com/microsoft/MIDI/issues/1399
    std::wstring ProductInstanceIdFor(const std::wstring& name) {
        std::wstring id = L"THB-";
        bool fits = true;
        for (wchar_t c : name) {
            const bool plain = (c >= L'A' && c <= L'Z') || (c >= L'a' && c <= L'z') || (c >= L'0' && c <= L'9');
            if (plain) id += c;
            else if (c == L' ') id += L'-';
            else fits = false;
        }
        if (fits && id.size() <= 30) return id; // room for FreeProductInstanceId's suffix

        uint64_t hash = 14695981039346656037ull; // FNV-1a
        for (wchar_t c : name) hash = (hash ^ static_cast<uint64_t>(c)) * 1099511628211ull;
        wchar_t buf[32];
        swprintf_s(buf, L"THB-%016llx", static_cast<unsigned long long>(hash));
        return buf;
    }

    // The id for this port, or a variant if a device already has it (left behind by a crash,
    // or still being removed). Empty when they are all taken.
    // Asks Plug and Play: listing the MIDI endpoints takes seconds, for every port.
    std::wstring FreeProductInstanceId(const std::wstring& name) {
        const std::wstring base = ProductInstanceIdFor(name);
        for (int n = 1; n <= 9; ++n) {
            const std::wstring id = n == 1 ? base : base + L"-" + std::to_wstring(n);
            std::wstring deviceId = L"SWD\\MIDISRV\\MIDIU_APPDEV_" + id;
            DEVINST device = 0;
            if (CM_Locate_DevNodeW(&device, deviceId.data(), CM_LOCATE_DEVNODE_NORMAL) == CR_NO_SUCH_DEVNODE) return id;
        }
        return {};
    }

    MidiVirtualDevice CreateDevice(const std::string& name, MidiDir direction) {
        std::wstring wName = Widen(name);
        const std::wstring instanceId = FreeProductInstanceId(wName);
        if (instanceId.empty()) return nullptr;

        MidiDeclaredEndpointInfo info;
        info.Name(wName);
        info.ProductInstanceId(instanceId);
        info.SpecificationVersionMajor(1);
        info.SpecificationVersionMinor(1);
        info.SupportsMidi10Protocol(true);
        info.SupportsMidi20Protocol(false);
        info.SupportsReceivingJitterReductionTimestamps(false);
        info.SupportsSendingJitterReductionTimestamps(false);
        info.HasStaticFunctionBlocks(true);
        info.DeclaredFunctionBlockCount(1);

        MidiVirtualDeviceCreationConfig config(wName, L"ToHost Bridge virtual MIDI port", L"ToHost Bridge", info);

        // One MIDI 1.0 port: group 1 only, so WinMM apps see a single port with this name
        MidiFunctionBlock fb;
        fb.Number(0);
        fb.IsActive(true);
        fb.Name(wName);
        fb.FirstGroup(MidiGroup(static_cast<uint8_t>(0)));
        fb.GroupCount(1);
        fb.Direction(direction);
        fb.RepresentsMidi10Connection(MidiFunctionBlockRepresentsMidi10Connection::YesBandwidthUnrestricted);
        if (direction == MidiDir::BlockInput)       fb.UIHint(MidiFunctionBlockUIHint::Receiver);
        else if (direction == MidiDir::BlockOutput) fb.UIHint(MidiFunctionBlockUIHint::Sender);
        else                                        fb.UIHint(MidiFunctionBlockUIHint::Bidirectional);
        config.FunctionBlocks().Append(fb);

        return MidiVirtualDeviceManager::CreateVirtualDevice(config);
    }

    // Takes a pre-registered device with this name and direction, if there is one.
    MidiVirtualDevice TakePreRegistered(const std::string& name, MidiDir direction) {
        std::lock_guard<std::mutex> lk(g_wmsMutex);
        for (auto it = g_preRegs.begin(); it != g_preRegs.end(); ++it) {
            if (it->name == name && it->direction == direction && it->device) {
                MidiVirtualDevice d = it->device;
                g_preRegs.erase(it);
                return d;
            }
        }
        return nullptr;
    }
}

// ----------------------------------------------------------------------------
// One Windows MIDI Services virtual device plus our connection to it.
// ----------------------------------------------------------------------------
// Always created with make_shared: the receive handler holds a weak reference.
class WmsMidiPort : public IVirtualMidiPort, public std::enable_shared_from_this<WmsMidiPort> {
public:
    WmsMidiPort(std::string name, MidiVirtualDevice device, MidiRxCallback rxCb, MidiLogCallback logCb)
        : m_name(std::move(name)), m_device(std::move(device)), m_rxCb(std::move(rxCb)), m_logCb(std::move(logCb)) {}

    ~WmsMidiPort() override { Close(); }

    bool Open() {
        if (!m_device || !g_session) return false;
        try {
            m_connection = g_session.CreateEndpointConnection(m_device.DeviceEndpointDeviceId());
            if (!m_connection) return false;
            if (m_rxCb) {
                // Revoking a WinRT handler does not wait for a call already running, so the
                // handler keeps the port alive (strong ref) for the duration of each call.
                std::weak_ptr<WmsMidiPort> weak = weak_from_this();
                m_rxToken = m_connection.MessageReceived(
                    [weak](IMidiMessageReceivedEventSource const& source, MidiMessageReceivedEventArgs const& args) {
                        if (auto self = weak.lock()) self->OnMessageReceived(source, args);
                    });
            }
            // The device answers endpoint/function block discovery through this plugin
            if (m_connection.AddMessageProcessingPlugin(m_device) != MidiMessageProcessingPluginAddResult::Succeeded) {
                Log("[WMS] Could not attach '" + m_name + "' to its connection");
                return false;
            }
            // Opening the device-side connection is what makes the port visible to other apps
            if (!m_connection.Open()) {
                Log("[WMS] Could not open '" + m_name + "'");
                return false;
            }
            m_open.store(true);
            return true;
        } catch (winrt::hresult_error const& ex) {
            Log("[WMS] Could not open '" + m_name + "': " + winrt::to_string(ex.message()));
        } catch (...) {
            Log("[WMS] Could not open '" + m_name + "'");
        }
        return false; // the connection stays set, so that Close() disconnects it
    }

    bool IsOpen() const override { return m_open.load(); }
    std::string GetName() const override { return m_name; }

    // Safe to call twice: the destructor calls it again, possibly from the receive
    // thread when a running handler held the last reference, and then it does nothing.
    void Close() override {
        m_open.store(false); // a handler still running drops what it receives

        std::lock_guard<std::mutex> lk(m_mutex);

        try {
            if (m_connection) {
                if (m_rxToken.value != 0) {
                    try { m_connection.MessageReceived(m_rxToken); } catch (...) {}
                    m_rxToken = {};
                }
                // Closes the connection too. Microsoft advises against calling its Close():
                // the session would keep it, and Windows would not remove the port.
                try { g_session.DisconnectEndpointConnection(m_connection.ConnectionId()); } catch (...) {}
                m_connection = nullptr;
            }
            CloseDevice(m_device); // removes the port from Windows
        } catch (...) {}
    }

    // MIDI 1.0 byte stream -> UMP. Data comes in as whole messages.
    bool Send(std::span<const uint8_t> data) override {
        if (!m_open.load() || data.empty()) return false;
        std::lock_guard<std::mutex> lk(m_mutex);
        if (!m_connection) return false;

        try {
            size_t i = 0;
            while (i < data.size()) {
                uint8_t status = data[i];
                if (status >= 0xF8 || status == 0xF6) {
                    // Realtime and Tune Request: MT=1, no data bytes
                    SendWords(0, (0x1u << 28) | (static_cast<uint32_t>(status) << 16));
                    i += 1;
                } else if (status == 0xF1 || status == 0xF3) {
                    if (i + 1 >= data.size()) break;
                    SendWords(0, (0x1u << 28) | (static_cast<uint32_t>(status) << 16) |
                                                           (static_cast<uint32_t>(data[i + 1]) << 8));
                    i += 2;
                } else if (status == 0xF2) {
                    if (i + 2 >= data.size()) break;
                    SendWords(0, (0x1u << 28) | (static_cast<uint32_t>(status) << 16) |
                                                           (static_cast<uint32_t>(data[i + 1]) << 8) | data[i + 2]);
                    i += 3;
                } else if (status >= 0x80 && status <= 0xEF) {
                    uint8_t cmd = status & 0xF0;
                    size_t len = (cmd == 0xC0 || cmd == 0xD0) ? 2 : 3;
                    if (i + len > data.size()) break;
                    uint32_t word = (0x2u << 28) | (static_cast<uint32_t>(status) << 16) | (static_cast<uint32_t>(data[i + 1]) << 8);
                    if (len == 3) word |= data[i + 2];
                    SendWords(0, word);
                    i += len;
                } else if (status == 0xF0) {
                    std::vector<uint8_t> payload;
                    ++i;
                    while (i < data.size()) {
                        uint8_t b = data[i++];
                        if (b == 0xF7) break;
                        if (b < 0x80) payload.push_back(b);
                    }
                    SendSysEx7(payload);
                } else {
                    ++i; // stray byte
                }
            }
            return true;
        } catch (winrt::hresult_error const& ex) {
            Log("[WMS] Send failed on '" + m_name + "': " + winrt::to_string(ex.message()));
        } catch (...) {
            Log("[WMS] Send failed on '" + m_name + "'");
        }
        return false;
    }

private:
    void Log(const std::string& msg) { if (m_logCb) m_logCb(msg); }

    template <typename... Words>
    void SendWords(uint64_t timestamp, Words... words) {
        const auto result = m_connection.SendSingleMessageWords(timestamp, words...);
        const bool ok = MidiEndpointConnection::SendMessageSucceeded(result);
        if (!ok && !m_sendFailed) {
            char code[16];
            sprintf_s(code, "0x%08X", static_cast<unsigned>(result));
            Log("[WMS] Windows did not take a message for '" + m_name + "' (" + code + ")");
        }
        m_sendFailed = !ok; // logged once per run of failures
    }

    // SysEx7 (UMP MT=3): payload without F0/F7, 6 bytes per packet.
    void SendSysEx7(const std::vector<uint8_t>& sysex) {
        if (sysex.empty()) {
            SendWords(0, 0x3u << 28, 0);
            return;
        }
        size_t sent = 0;
        while (sent < sysex.size()) {
            size_t count = std::min<size_t>(sysex.size() - sent, 6);
            uint32_t umpStatus;
            if (sysex.size() <= 6)              umpStatus = 0; // complete
            else if (sent == 0)                 umpStatus = 1; // start
            else if (sent + count >= sysex.size()) umpStatus = 3; // end
            else                                umpStatus = 2; // continue

            uint32_t w0 = (0x3u << 28) | (umpStatus << 20) | (static_cast<uint32_t>(count) << 16);
            uint32_t w1 = 0;
            const uint8_t* p = sysex.data() + sent;
            if (count >= 1) w0 |= static_cast<uint32_t>(p[0]) << 8;
            if (count >= 2) w0 |= p[1];
            if (count >= 3) w1 |= static_cast<uint32_t>(p[2]) << 24;
            if (count >= 4) w1 |= static_cast<uint32_t>(p[3]) << 16;
            if (count >= 5) w1 |= static_cast<uint32_t>(p[4]) << 8;
            if (count >= 6) w1 |= p[5];
            SendWords(0, w0, w1);
            sent += count;
        }
    }

    // UMP -> MIDI 1.0 bytes for the serial side.
    void OnMessageReceived(IMidiMessageReceivedEventSource const&, MidiMessageReceivedEventArgs const& args) {
        if (!m_open.load() || !m_rxCb) return;

        MidiMessageStruct msg;
        args.FillMessageStruct(msg);
        uint32_t w0 = msg.Word0;
        uint32_t w1 = msg.Word1;
        uint8_t mt = (w0 >> 28) & 0x0F;

        if (mt == 0x1) {
            uint8_t status = (w0 >> 16) & 0xFF;
            std::array<uint8_t, 3> bytes{ status, static_cast<uint8_t>((w0 >> 8) & 0x7F), static_cast<uint8_t>(w0 & 0x7F) };
            size_t len = 1;
            if (status == 0xF1 || status == 0xF3) len = 2;
            else if (status == 0xF2) len = 3;
            m_rxCb(std::span<const uint8_t>(bytes.data(), len));
        } else if (mt == 0x2) {
            uint8_t status = (w0 >> 16) & 0xFF;
            uint8_t cmd = status & 0xF0;
            std::array<uint8_t, 3> bytes{ status, static_cast<uint8_t>((w0 >> 8) & 0xFF), static_cast<uint8_t>(w0 & 0xFF) };
            m_rxCb(std::span<const uint8_t>(bytes.data(), (cmd == 0xC0 || cmd == 0xD0) ? 2 : 3));
        } else if (mt == 0x3) {
            uint8_t umpStatus = (w0 >> 20) & 0x0F;
            uint8_t numBytes = (w0 >> 16) & 0x0F;
            if (numBytes > 6) return;

            if (umpStatus == 0 || umpStatus == 1) {
                m_sysex.clear();
                m_sysex.push_back(0xF0);
            } else if (m_sysex.empty()) {
                return; // continuation without a start
            }
            const uint8_t b[6] = {
                static_cast<uint8_t>((w0 >> 8) & 0xFF), static_cast<uint8_t>(w0 & 0xFF),
                static_cast<uint8_t>((w1 >> 24) & 0xFF), static_cast<uint8_t>((w1 >> 16) & 0xFF),
                static_cast<uint8_t>((w1 >> 8) & 0xFF), static_cast<uint8_t>(w1 & 0xFF) };
            for (int k = 0; k < numBytes; ++k) {
                if (b[k] < 0x80) m_sysex.push_back(b[k]);
            }
            if (m_sysex.size() > MAX_SYSEX_SIZE) {
                m_sysex.clear();
                return;
            }
            if (umpStatus == 0 || umpStatus == 3) {
                m_sysex.push_back(0xF7);
                m_rxCb(m_sysex);
                m_sysex.clear();
            }
        }
    }

    std::string m_name;
    MidiVirtualDevice m_device{ nullptr };
    MidiEndpointConnection m_connection{ nullptr };
    winrt::event_token m_rxToken{};
    MidiRxCallback m_rxCb;
    MidiLogCallback m_logCb;
    std::atomic<bool> m_open{ false };
    bool m_sendFailed{ false };
    std::mutex m_mutex;
    std::vector<uint8_t> m_sysex;
};

// Windows only removes a virtual device after a connection to it closes. Closing one that was
// never opened leaves it behind until the MIDI service restarts, so open it first.
static void RemoveUnusedDevice(PreRegistered& r) {
    if (!r.device) return;
    auto port = std::make_shared<WmsMidiPort>(r.name, r.device, nullptr, nullptr);
    r.device = nullptr;
    port->Open();
    port->Close();
}

namespace WmsBackend {

bool IsSupportedByWindows() {
    // Microsoft's guidance: the API is only supported from Windows 11 25H2 (build 26200).
    // 24H2 has an older service that runs the same code but never gets the API or fixes.
    static const bool supported = GetWindowsBuild() >= 26200;
    return supported;
}

bool Initialize(std::string& error) {
    if (g_ready.load()) return true;
    EnsureMta();
    try {
        if (!IsSupportedByWindows()) {
            error = "Windows MIDI Services needs Windows 11 25H2 or later.";
            return false;
        }
        std::lock_guard<std::mutex> lk(g_wmsMutex);
        if (MidiApi::GetCurrentlySelectedApiMode() == MidiApiMode::LegacyMode) {
            error = "Windows is set to the legacy MIDI stack (Legacy API mode).";
            return false;
        }
        if (!MidiApi::EnsureServiceAvailable()) {
            error = "The Windows MIDI Service is turned off or could not be started.";
            return false;
        }
        if (!MidiVirtualDeviceManager::IsTransportAvailable()) {
            error = "Windows MIDI Services cannot create virtual devices on this system.";
            return false;
        }
        g_session = MidiSession::Create(L"ToHost Bridge");
        if (!g_session) {
            error = "Could not create a Windows MIDI Services session.";
            return false;
        }
    } catch (winrt::hresult_class_not_registered const&) {
        error = "Windows MIDI Services is not available on this version of Windows.";
        return false;
    } catch (winrt::hresult_error const& ex) {
        error = "Windows MIDI Services error: " + winrt::to_string(ex.message());
        return false;
    } catch (...) {
        error = "Windows MIDI Services could not be started.";
        return false;
    }
    g_ready.store(true);
    return true;
}

bool IsInitialized() { return g_ready.load(); }

bool PreRegister(const std::vector<std::string>& dawOutNames, const std::string& dawInName, MidiLogCallback logCb) {
    if (!g_ready.load()) return false;
    EnsureMta();
    std::lock_guard<std::mutex> registering(g_registerMutex);
    // Release earlier registrations first: the new ones reuse their names and instance IDs
    ReleaseUnusedPreRegistrations();

    std::vector<PreRegistered> regs;
    auto add = [&](const std::string& name, MidiDir dir) {
        if (g_shuttingDown.load()) return;
        try {
            PreRegistered r{ name, dir, CreateDevice(name, dir) };
            if (r.device) regs.push_back(std::move(r));
            else if (logCb) logCb("[WMS] Could not register '" + name + "'");
        } catch (winrt::hresult_error const& ex) {
            if (logCb) logCb("[WMS] Could not register '" + name + "': " + winrt::to_string(ex.message()));
        } catch (...) {
            if (logCb) logCb("[WMS] Could not register '" + name + "'");
        }
    };
    for (const auto& n : dawOutNames) add(n, MidiDir::BlockInput);   // DAW sees an output
    if (!dawInName.empty()) add(dawInName, MidiDir::BlockOutput);    // DAW sees an input

    const size_t wanted = dawOutNames.size() + (dawInName.empty() ? 0 : 1);
    const bool ok = regs.size() == wanted;
    std::lock_guard<std::mutex> lk(g_wmsMutex);
    for (auto& old : g_preRegs) RemoveUnusedDevice(old); // from a concurrent call, if any
    g_preRegs = std::move(regs);
    return ok;
}

void ReleaseUnusedPreRegistrations() {
    std::lock_guard<std::mutex> lk(g_wmsMutex);
    for (auto& r : g_preRegs) RemoveUnusedDevice(r);
    g_preRegs.clear();
}

void Shutdown() {
    g_shuttingDown.store(true);
    EnsureMta();
    std::lock_guard<std::mutex> registering(g_registerMutex);
    ReleaseUnusedPreRegistrations();
}

static std::shared_ptr<IVirtualMidiPort> OpenPort(const std::string& name, MidiDir dir,
                                                  MidiRxCallback rxCb, MidiLogCallback logCb) {
    if (!g_ready.load()) return nullptr;
    EnsureMta();

    // Fast path: device already registered at startup.
    if (MidiVirtualDevice device = TakePreRegistered(name, dir)) {
        auto port = std::make_shared<WmsMidiPort>(name, device, rxCb, logCb);
        if (port->Open()) return port;
    }

    // Slow path. A stale device left by a crash can block the name, so try a few suffixes.
    for (int attempt = 1; attempt <= 5; ++attempt) {
        std::string tryName = (attempt == 1) ? name : name + " (" + std::to_string(attempt) + ")";
        try {
            MidiVirtualDevice device = CreateDevice(tryName, dir);
            if (!device) continue;
            auto port = std::make_shared<WmsMidiPort>(tryName, device, rxCb, logCb);
            if (port->Open()) return port;
        } catch (winrt::hresult_error const& ex) {
            if (logCb) logCb("[WMS] Could not create '" + tryName + "': " + winrt::to_string(ex.message()));
        } catch (...) {}
    }
    return nullptr;
}

std::shared_ptr<IVirtualMidiPort> OpenDawOutPort(const std::string& name, MidiRxCallback rxCb, MidiLogCallback logCb) {
    return OpenPort(name, MidiDir::BlockInput, std::move(rxCb), std::move(logCb));
}

std::shared_ptr<IVirtualMidiPort> OpenDawInPort(const std::string& name, MidiLogCallback logCb) {
    return OpenPort(name, MidiDir::BlockOutput, nullptr, std::move(logCb));
}

} // namespace WmsBackend
