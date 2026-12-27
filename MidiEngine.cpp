#include "MidiEngine.h"
#include "Logger.h"
#include "WinMmMidiPort.h"
#if TOHOST_HAS_WMS
#include "WmsMidiPort.h"
#endif
#include <chrono>
#include <thread>
#include <algorithm>
#include <functional>

namespace {
    const YamahaSynthIdentity g_xgSynthTable[] = {
        {0x00, 0x41, 0x01, 0x02, "Yamaha MU128"},
        {0x00, 0x41, 0x42, 0x03, "Yamaha MU128 V2"},
        {0x00, 0x41, 0x01, 0x01, "Yamaha MU100"},
        {0x00, 0x41, 0x02, 0x01, "Yamaha MU100R"},
        {0x00, 0x41, 0x5A, 0x00, "Yamaha MU90"},
        {0x00, 0x41, 0x5B, 0x00, "Yamaha MU90R"},
        {0x00, 0x41, 0x4F, 0x00, "Yamaha MU80"},
        {0x00, 0x41, 0x52, 0x00, "Yamaha MU50"},
        {0x00, 0x41, 0x1B, 0x04, "Yamaha MU2000"},
        {0x00, 0x41, 0x1C, 0x04, "Yamaha MU1000"},
        {0x00, 0x41, 0x51, 0x03, "Yamaha MU15"},
        {0x00, 0x41, 0x59, 0x00, "Yamaha MU10"},
        {0x00, 0x41, 0x0C, 0x02, "Yamaha VL70-m"},
        {0x00, 0x41, 0x10, 0x02, "Yamaha CS1x"},
        {0x00, 0x41, 0x4F, 0x03, "Yamaha CS2x"},
        {0x00, 0x41, 0x02, 0x55, "Yamaha QY70/QY100"},
        {0x00, 0x41, 0x04, 0x34, "Yamaha QY100"},
        {0x00, 0x41, 0x2D, 0x02, "Yamaha B2000"},
        {0x00, 0x41, 0x48, 0x01, "Yamaha QS300"},
        {0x00, 0x41, 0x4C, 0x01, "Yamaha B900"},
        {0x00, 0x41, 0x6B, 0x01, "Yamaha CBX-K1XG"},
        {0x00, 0x41, 0x7A, 0x01, "Yamaha SK1XG"},
        {0x00, 0x43, 0x52, 0x14, "Yamaha Clavinova CVP-109"},
        {0x00, 0x43, 0x51, 0x14, "Yamaha Clavinova CVP-107"},
        {0x00, 0x43, 0x50, 0x14, "Yamaha Clavinova CVP-105"},
        {0x00, 0x43, 0x4F, 0x14, "Yamaha Clavinova CVP-103"},
        {0x00, 0x43, 0x0E, 0x0A, "Yamaha Clavinova CVP-98"},
        {0x00, 0x43, 0x0A, 0x0A, "Yamaha Clavinova CVP-96"},
        {0x00, 0x43, 0x08, 0x0A, "Yamaha Clavinova CVP-94"},
        {0x00, 0x43, 0x06, 0x0A, "Yamaha Clavinova CVP-92"},
        {0x00, 0x43, 0x3C, 0x14, "Yamaha Clavinova CLP-870"},
        {0x00, 0x44, 0x5F, 0x14, "Yamaha PSR-9000"},
        {0x00, 0x44, 0x64, 0x14, "Yamaha PSR-9000 Pro"},
        {0x00, 0x44, 0x1C, 0x0A, "Yamaha PSR-8000"},
        {0x00, 0x44, 0x5E, 0x14, "Yamaha PSR-740"},
        {0x00, 0x44, 0x1A, 0x0A, "Yamaha PSR-730"},
        {0x00, 0x44, 0x5D, 0x14, "Yamaha PSR-640"},
        {0x00, 0x44, 0x19, 0x0A, "Yamaha PSR-630"},
        {0x00, 0x44, 0x5C, 0x14, "Yamaha PSR-540"},
        {0x00, 0x44, 0x18, 0x0A, "Yamaha PSR-530/B50"}
    };
    constexpr int g_xgSynthTableSize = sizeof(g_xgSynthTable) / sizeof(YamahaSynthIdentity);
}

namespace {
    // Callbacks never wait for the serial port, so the queue absorbs bursts such
    // as a librarian sending a bulk dump faster than 38,400 baud. Past the limit
    // (minutes of serial time) data is dropped and the drop is logged.
    constexpr size_t TX_QUEUE_LIMIT  = 1024 * 1024;
    // On disconnect, at most this much queued data (~2 s) is still written; older data is discarded.
    // A message already being sent is cut short if more than this is left of it.
    constexpr size_t TX_DRAIN_LIMIT  = 8 * 1024;
    constexpr size_t TX_WRITE_CHUNK  = 256; // ~70 ms, how fast a disconnect interrupts a long SysEx
    constexpr size_t TX_CLOCK_CHUNK  = 32;  // ~8 ms, so a MIDI clock can go in between
    constexpr size_t TX_REALTIME_LIMIT = 1024;
    constexpr size_t MAX_SYSEX_BYTES = 1024 * 1024;
    constexpr int    WMS_INIT_TIMEOUT_S = 15;
    constexpr int    WMS_SHUTDOWN_TIMEOUT_S = 10;
    constexpr int    EXIT_TIMEOUT_S = 20;

    const char SYNTH_QUERYING[] = "Querying...";

    void LogInfo(const std::string& msg) { Logger::AddLog(LogSourceType::APP_INFO, msg); }

    // For the window's own calls that take the transmit lock. Windows could otherwise pause a
    // normal thread that holds it, and the MIDI threads would wait until it runs again.
    class UrgentScope {
    public:
        UrgentScope() : m_previous(GetThreadPriority(GetCurrentThread())) {
            SetThreadPriority(GetCurrentThread(), THREAD_PRIORITY_TIME_CRITICAL);
        }
        ~UrgentScope() { SetThreadPriority(GetCurrentThread(), m_previous); }
        UrgentScope(const UrgentScope&) = delete;
        UrgentScope& operator=(const UrgentScope&) = delete;
    private:
        int m_previous;
    };

    // sbvmidi always installs the same 8 cables, "Springbeats vMIDI1" to "Springbeats vMIDI8".
    // The first 7 are Out 1-7, the last one is In.
    constexpr int SBVMIDI_IN_CABLE = 8;
    std::string SbvmidiName(int cable) { return "Springbeats vMIDI" + std::to_string(cable); }

    bool SbvmidiPresent() {
        for (int i = 1; i <= 7; ++i) {
            if (FindMidiInDeviceByName(SbvmidiName(i)) >= 0) return true;
        }
        return FindMidiOutDeviceByName(SbvmidiName(SBVMIDI_IN_CABLE)) >= 0;
    }

    // Calls into the MIDI service can block forever on a stuck or mismatched
    // service, so they run on their own thread and we only wait a bounded time.
    // Returns 1 = ok, 0 = failed (error set), -1 = timed out (the thread is left behind).
    int RunBounded(std::function<bool(std::string&)> fn, std::string& error, int timeoutS = WMS_INIT_TIMEOUT_S) {
        struct State {
            std::mutex m;
            std::condition_variable cv;
            bool done = false;
            bool ok = false;
            std::string error;
        };
        auto st = std::make_shared<State>();
        std::thread([st, fn = std::move(fn)]() {
            std::string err;
            bool ok = fn(err);
            std::lock_guard<std::mutex> lk(st->m);
            st->ok = ok;
            st->error = err;
            st->done = true;
            st->cv.notify_all();
        }).detach();

        std::unique_lock<std::mutex> lk(st->m);
        if (!st->cv.wait_for(lk, std::chrono::seconds(timeoutS), [&] { return st->done; })) return -1;
        error = st->error;
        return st->ok ? 1 : 0;
    }

#if TOHOST_HAS_WMS
    // Set once a call into the service has hung; we never call it again in this run.
    std::atomic<bool> g_wmsHung{ false };

    // Starts the service and creates the ports up front. Creating the ports is
    // part of the check: a service can start fine and still hang on devices.
    int InitWms(const std::vector<std::string>& preOut, const std::string& preIn, std::string& error) {
        if (g_wmsHung.load()) {
            error = "The Windows MIDI Service is not responding.";
            return -1;
        }
        int r = RunBounded([](std::string& e) { return WmsBackend::Initialize(e); }, error);
        if (r == 1) {
            r = RunBounded([preOut, preIn](std::string& e) {
                bool ok = WmsBackend::PreRegister(preOut, preIn, [](const std::string& msg) { LogInfo(msg); });
                if (!ok) e = "Windows MIDI Services could not create the virtual ports.";
                return ok;
            }, error);
        }
        if (r < 0) {
            g_wmsHung.store(true);
            error = "The Windows MIDI Service is not responding.";
        }
        return r;
    }
#endif
}

bool HasWmsBackend() {
#if TOHOST_HAS_WMS
    return WmsBackend::IsSupportedByWindows();
#else
    return false;
#endif
}

const char* MidiBackendName(MidiBackend b) {
    switch (b) {
        case MidiBackend::Auto:    return "Automatic";
        case MidiBackend::Wms:     return "Windows MIDI Services";
        case MidiBackend::Sbvmidi: return "sbvmidi";
        case MidiBackend::Custom:  return "My own virtual MIDI cable";
    }
    return "?";
}

MidiEngine& MidiEngine::Instance() {
    static MidiEngine engine;
    return engine;
}

MidiEngine::MidiEngine() = default;
MidiEngine::~MidiEngine() {
    CloseAllPorts();
}

void MidiEngine::InitDriverStatus(const AppConfig& config) {
    const MidiBackend requested = config.midiBackend;
    const int gen = ++m_initGeneration;
    m_requestedBackend.store(requested);
    m_midiStatus.store(MidiServiceStatus::INITIALIZING);
    {
        std::lock_guard<std::mutex> lk(m_statusMutex);
        m_driverError.clear();
    }

    const std::string baseName(config.baseName);
    std::vector<std::string> preOut;
    for (int i = 0; i < 7; ++i) {
        if (config.portEnabled[i]) preOut.push_back(baseName + " Out " + std::to_string(i + 1));
    }
    const std::string preIn = config.portInEnabled ? baseName + " In" : std::string();

    std::thread([this, requested, gen, baseName, preOut, preIn]() {
        auto finish = [&](MidiBackend active, MidiServiceStatus status, const std::string& error) {
            if (gen != m_initGeneration.load()) return; // superseded by a newer call
            m_activeBackend.store(active);
            {
                std::lock_guard<std::mutex> lk(m_statusMutex);
                m_driverError = error;
            }
            m_midiStatus.store(status);
        };

#if TOHOST_HAS_WMS
        // Leaving Windows MIDI Services: remove the ports it registered for us
        if (requested != MidiBackend::Auto && requested != MidiBackend::Wms &&
            !g_wmsHung.load() && WmsBackend::IsInitialized()) {
            WmsBackend::ReleaseUnusedPreRegistrations();
        }
#endif

        if (requested == MidiBackend::Custom) {
            LogInfo("Virtual MIDI: using your own ports (set them in Settings).");
            finish(MidiBackend::Custom, MidiServiceStatus::AVAILABLE, "");
            return;
        }

        std::string wmsError;
#if TOHOST_HAS_WMS
        if (HasWmsBackend() && (requested == MidiBackend::Auto || requested == MidiBackend::Wms)) {
            LogInfo("Starting Windows MIDI Services...");
            int r = InitWms(preOut, preIn, wmsError);
            if (r == 1) {
                LogInfo("Windows MIDI Services ready.");
                finish(MidiBackend::Wms, MidiServiceStatus::AVAILABLE, "");
                return;
            }
            LogInfo("Windows MIDI Services unavailable: " + wmsError);
            if (requested == MidiBackend::Wms) {
                finish(MidiBackend::Wms, r < 0 ? MidiServiceStatus::NOT_RESPONDING : MidiServiceStatus::UNAVAILABLE, wmsError);
                return;
            }
        }
#endif
        if (SbvmidiPresent()) {
            LogInfo("sbvmidi detected.");
            finish(MidiBackend::Sbvmidi, MidiServiceStatus::AVAILABLE, "");
            return;
        }

        std::string error = "The sbvmidi ports (Springbeats vMIDI1 to 8) were not found.";
        if (requested == MidiBackend::Auto && HasWmsBackend()) {
            error = wmsError + " " + error;
        }
        LogInfo("Virtual MIDI unavailable: " + error);
        finish(requested == MidiBackend::Auto ? MidiBackend::Auto : MidiBackend::Sbvmidi,
               MidiServiceStatus::UNAVAILABLE, error);
    }).detach();
}

std::string MidiEngine::GetDriverError() const {
    std::lock_guard<std::mutex> lock(m_statusMutex);
    return m_driverError;
}

void MidiEngine::SetConnecting(bool connecting) {
    if (connecting) m_abortConnect.store(false);
    m_isConnecting.store(connecting);
}

void MidiEngine::ResetSafeSerialPort() {
    // Flush queued writes while the port still exists, then release it.
    // The SerialPort destructor joins its read thread, so this must never run
    // on that thread (OnSerialLost only sets flags for this reason).
    StopTxThread();
    m_serialPort.reset();
    m_dawIn.reset(); // the read thread is gone
    m_serialHeld.store(false);
}

void MidiEngine::ReleaseLostPort() {
    std::lock_guard<std::mutex> life(m_lifecycleMutex);
    // A Connect that ran meanwhile has a port of its own
    if (!m_isConnected.load()) ResetSafeSerialPort();
}

bool MidiEngine::AnyPortsOpen() const {
    std::lock_guard<std::mutex> lk(m_midiPtrMutex);
    if (m_midiOut && m_midiOut->IsOpen()) return true;
    for (int i = 0; i < 7; ++i) {
        if (m_midiIns[i] && m_midiIns[i]->IsOpen()) return true;
    }
    return false;
}

std::string MidiEngine::GetActiveComName() const {
    std::lock_guard<std::mutex> lock(m_statusMutex);
    return m_activeComName;
}

std::string MidiEngine::GetConnectionStatus() const {
    std::lock_guard<std::mutex> lock(m_statusMutex);
    return m_connectionStatus;
}

void MidiEngine::SetConnectionStatus(const std::string& status) {
    std::lock_guard<std::mutex> lock(m_statusMutex);
    m_connectionStatus = status;
}

void MidiEngine::DisconnectSerial() {
    std::lock_guard<std::mutex> life(m_lifecycleMutex);
    ResetSafeSerialPort();
    m_isConnected.store(false);
    m_connectionLost.store(false);
    SetConnectionStatus("Disconnected (virtual ports still active).");
    LogInfo("Disconnected from COM port.");
}

void MidiEngine::CloseAllPorts() {
    std::lock_guard<std::mutex> life(m_lifecycleMutex);
    ResetSafeSerialPort();
    m_isConnected.store(false);
    m_connectionLost.store(false); // or auto-reconnect would open the ports again

    std::shared_ptr<IVirtualMidiPort> ports[8];
    {
        std::lock_guard<std::mutex> lk(m_midiPtrMutex);
        ports[7] = std::move(m_midiOut);
        for (int i = 0; i < 7; ++i) ports[i] = std::move(m_midiIns[i]);
    }
    for (auto& port : ports) {
        if (port) port->Close();
    }
}

bool MidiEngine::Shutdown() {
    // Bounded, so a hung MIDI service or driver cannot keep the app open
    std::string error;
    return RunBounded([this](std::string& e) {
        CloseAllPorts();
#if TOHOST_HAS_WMS
        // Ports registered at startup stay in Windows after we exit unless they are released.
        // Even from a service that seemed to hang: it may only have been slow.
        return RunBounded([](std::string&) { WmsBackend::Shutdown(); return true; }, e, WMS_SHUTDOWN_TIMEOUT_S) == 1;
#else
        (void)e;
        return true;
#endif
    }, error, EXIT_TIMEOUT_S) == 1;
}

std::vector<std::string> MidiEngine::GetOpenPortNames() const {
    std::lock_guard<std::mutex> lk(m_midiPtrMutex);
    std::vector<std::string> names;
    auto add = [&](const std::shared_ptr<IVirtualMidiPort>& port, const std::string& role) {
        if (!port || !port->IsOpen()) return;
        // Only our own ports are named after what they are used for
        names.push_back(m_activeBackend.load() == MidiBackend::Wms ? port->GetName() : role + ": " + port->GetName());
    };
    for (int i = 0; i < 7; ++i) add(m_midiIns[i], "Out " + std::to_string(i + 1));
    add(m_midiOut, "In");
    return names;
}

#if TOHOST_HAS_WMS
// A service that stops answering must not keep Connect, and with it Disconnect and exit, waiting.
std::shared_ptr<IVirtualMidiPort> MidiEngine::OpenWmsBounded(std::function<std::shared_ptr<IVirtualMidiPort>()> open) {
    if (g_wmsHung.load()) return nullptr;
    auto port = std::make_shared<std::shared_ptr<IVirtualMidiPort>>();
    std::string error;
    if (RunBounded([port, open = std::move(open)](std::string&) { *port = open(); return true; }, error) < 0) {
        // If the port opens after all, it closes with the abandoned thread
        g_wmsHung.store(true);
        {
            std::lock_guard<std::mutex> lk(m_statusMutex);
            m_driverError = "The Windows MIDI Service is not responding.";
        }
        m_midiStatus.store(MidiServiceStatus::NOT_RESPONDING);
        LogInfo("The Windows MIDI Service is not responding.");
        return nullptr;
    }
    return std::move(*port);
}
#endif

std::shared_ptr<IVirtualMidiPort> MidiEngine::OpenDawOutPort(int portNum, const AppConfig& config, MidiRxCallback rxCb) {
    const std::string baseName(config.baseName);
    const std::string name = baseName + " Out " + std::to_string(portNum);
    MidiLogCallback log = [](const std::string& msg) { LogInfo(msg); };

    switch (m_activeBackend.load()) {
#if TOHOST_HAS_WMS
    case MidiBackend::Wms:
        return OpenWmsBounded([=]() { return WmsBackend::OpenDawOutPort(name, rxCb, log); });
#endif
    case MidiBackend::Sbvmidi: {
        const std::string cable = SbvmidiName(portNum);
        int devId = FindMidiInDeviceByName(cable);
        if (devId < 0) {
            LogInfo("sbvmidi: no port named '" + cable + "', skipped.");
            return nullptr;
        }
        return std::make_shared<WinMmMidiIn>(devId, cable, std::move(rxCb), log);
    }
    case MidiBackend::Custom: {
        const std::string& wanted = config.customOut[portNum - 1];
        if (wanted.empty()) {
            LogInfo("Out " + std::to_string(portNum) + ": no MIDI port selected in Settings, skipped.");
            return nullptr;
        }
        int devId = FindMidiInDeviceByName(wanted);
        if (devId < 0) {
            LogInfo("Out " + std::to_string(portNum) + ": MIDI port '" + wanted + "' not found.");
            return nullptr;
        }
        return std::make_shared<WinMmMidiIn>(devId, wanted, std::move(rxCb), log);
    }
    default:
        return nullptr;
    }
}

std::shared_ptr<IVirtualMidiPort> MidiEngine::OpenDawInPort(const AppConfig& config) {
    const std::string baseName(config.baseName);
    const std::string name = baseName + " In";
    MidiLogCallback log = [](const std::string& msg) { LogInfo(msg); };

    switch (m_activeBackend.load()) {
#if TOHOST_HAS_WMS
    case MidiBackend::Wms:
        return OpenWmsBounded([=]() { return WmsBackend::OpenDawInPort(name, log); });
#endif
    case MidiBackend::Sbvmidi: {
        const std::string cable = SbvmidiName(SBVMIDI_IN_CABLE);
        int devId = FindMidiOutDeviceByName(cable);
        if (devId < 0) {
            LogInfo("sbvmidi: no port named '" + cable + "', skipped.");
            return nullptr;
        }
        return std::make_shared<WinMmMidiOut>(devId, cable, log);
    }

    case MidiBackend::Custom: {
        if (config.customIn.empty()) {
            LogInfo("In: no MIDI port selected in Settings, skipped.");
            return nullptr;
        }
        int devId = FindMidiOutDeviceByName(config.customIn);
        if (devId < 0) {
            LogInfo("In: MIDI port '" + config.customIn + "' not found.");
            return nullptr;
        }
        return std::make_shared<WinMmMidiOut>(devId, config.customIn, log);
    }
    default:
        return nullptr;
    }
}

// Opens the enabled ports that are not open yet, so a port that failed last
// time (or was skipped by an abort) is tried again on the next Connect.
bool MidiEngine::OpenVirtualPorts(const AppConfig& config) {
    std::string currentlyOpened;
    int newlyOpened = 0;
    auto isOpen = [this](const std::shared_ptr<IVirtualMidiPort>& p) {
        std::lock_guard<std::mutex> lk(m_midiPtrMutex);
        return p && p->IsOpen();
    };

    // DAW -> serial: ports 1..7
    for (int i = 1; i <= 7; ++i) {
        if (m_abortConnect.load()) {
            LogInfo("Connection aborted by user.");
            return false;
        }
        if (!config.portEnabled[i - 1]) continue;
        if (isOpen(m_midiIns[i - 1])) {
            if (!currentlyOpened.empty()) currentlyOpened += ", ";
            currentlyOpened += "Out " + std::to_string(i);
            continue;
        }

        std::string statusStr = "Virtual ports: ";
        if (!currentlyOpened.empty()) statusStr += currentlyOpened + ", ";
        statusStr += "opening Out " + std::to_string(i) + "...";
        SetConnectionStatus(statusStr);

        LogSourceType srcType = static_cast<LogSourceType>(static_cast<int>(LogSourceType::APP_OUT_1) + (i - 1));
        auto rxCb = [this, i, srcType](std::span<const uint8_t> data) {
            if (data.empty()) return;
            if (data[0] >= 0xF8 && !m_passSync.load(std::memory_order_relaxed)) return;
            // F5 would change the synth's port selection behind the TX thread's back
            if (data[0] == 0xF5 || data[0] == 0xF4) return;
            if (SendToSerial(i, data)) Logger::LogMidi(srcType, i, data);
        };

        auto port = OpenDawOutPort(i, config, rxCb);
        if (port && port->IsOpen()) {
            if (!currentlyOpened.empty()) currentlyOpened += ", ";
            currentlyOpened += "Out " + std::to_string(i);
            ++newlyOpened;
            std::lock_guard<std::mutex> lk(m_midiPtrMutex);
            m_midiIns[i - 1] = std::move(port);
        } else if (port) {
            LogInfo("Could not open " + port->GetName() + ".");
        }
    }

    // Serial -> DAW
    if (config.portInEnabled && !isOpen(m_midiOut)) {
        if (m_abortConnect.load()) {
            LogInfo("Connection aborted by user.");
            return false;
        }
        SetConnectionStatus(currentlyOpened.empty()
            ? "Virtual ports: opening In..."
            : "Virtual ports: " + currentlyOpened + ", opening In...");

        auto port = OpenDawInPort(config);
        if (port && port->IsOpen()) {
            ++newlyOpened;
            std::lock_guard<std::mutex> lk(m_midiPtrMutex);
            m_midiOut = std::move(port);
        } else if (port) {
            LogInfo("Could not open " + port->GetName() + ".");
        }
    }

#if TOHOST_HAS_WMS
    if (m_activeBackend.load() == MidiBackend::Wms && !g_wmsHung.load()) {
        std::string error;
        if (RunBounded([](std::string&) { WmsBackend::ReleaseUnusedPreRegistrations(); return true; }, error) < 0) g_wmsHung.store(true);
    }
#endif

    if (!AnyPortsOpen()) {
        LogInfo("No virtual MIDI port could be opened. Connection cancelled.");
        SetConnectionStatus("No virtual MIDI port could be opened.");
        return false;
    }
    SetConnectionStatus("");
    if (newlyOpened > 0) {
        LogInfo(std::string("Virtual MIDI ports open (") + MidiBackendName(m_activeBackend.load()) + ").");
    }
    return true;
}

bool MidiEngine::Connect(const std::string& comPort, const AppConfig& config) {
    std::lock_guard<std::mutex> life(m_lifecycleMutex);
    if (m_isConnected.load() || m_midiStatus.load() != MidiServiceStatus::AVAILABLE) return false;
    if (comPort.empty()) return false;

    ResetSafeSerialPort();
    {
        std::lock_guard<std::mutex> lock(m_statusMutex);
        m_activeComName = comPort;
    }

    if (!OpenVirtualPorts(config)) {
        if (m_abortConnect.load()) SetConnectionStatus("Connection aborted.");
        return false;
    }
    if (m_abortConnect.load()) {
        LogInfo("Connection aborted by user.");
        SetConnectionStatus("Connection aborted.");
        return false;
    }

    // The previous SerialPort (and its read thread) is gone, so the parser is ours.
    m_parser = MidiParser{};
    m_passSync.store(config.transmitSync);
    if (config.portInEnabled) {
        std::lock_guard<std::mutex> lk(m_midiPtrMutex);
        m_dawIn = m_midiOut;
    }

    auto sp = std::make_unique<SerialPort>(comPort,
        [this](std::span<const uint8_t> data) { OnSerialBytes(data); },
        [this]() { OnSerialLost(); },
        [](const std::string& msg) { LogInfo(msg); });

    if (sp->IsOpen()) {
        m_serialPort = std::move(sp);
        m_serialHeld.store(true);
        StartTxThread();
        LogInfo("Connected to " + comPort + " (" + std::string(config.baseName) + ")");
        m_connectionLost.store(false);
        m_isConnected.store(true);

        if (config.autoGetSynthInfo) {
            QuerySynthIdentity();
        }

        SetConnectionStatus("");
        // Unplugged before m_isConnected was set: OnSerialLost had nothing to do then
        if (!m_serialPort->IsOpen()) OnSerialLost();
        return true;
    }

    LogInfo("Failed to open " + comPort);
    SetConnectionStatus("Failed to open " + comPort + ". Is it in use?");
    return false;
}

// Usually on the serial read thread, so it must not destroy the SerialPort (its destructor
// joins that thread). The window calls ReleaseLostPort for that.
void MidiEngine::OnSerialLost() {
    if (!m_isConnected.exchange(false)) return;
    m_connectionLost.store(true);
    SetConnectionStatus("COM port disconnected!");
    LogInfo("COM port connection lost.");
}

void MidiEngine::ForwardToDaw(std::span<const uint8_t> msg) {
    if (m_dawIn) m_dawIn->Send(msg);
}

// Serial read thread: parse the synth's byte stream into whole MIDI messages.
void MidiEngine::OnSerialBytes(std::span<const uint8_t> data) {
    m_bytesReceived.fetch_add(data.size(), std::memory_order_relaxed);
    MidiParser& p = m_parser;

    for (uint8_t b : data) {
        // Realtime bytes can appear anywhere, even inside SysEx
        if (b >= 0xF8) {
            std::array<uint8_t, 1> rt = { b };
            if (m_passSync.load(std::memory_order_relaxed)) ForwardToDaw(rt);
            Logger::LogMidi(LogSourceType::COM_IN_SYNC, 0, rt);
            continue;
        }

        if (b == 0xF0) {
            p.isSysEx = true;
            p.sysexTooLong = false;
            p.sysexBuffer.assign(1, 0xF0);
            p.buffer.clear();
            p.runningStatus = 0; // SysEx cancels running status
            continue;
        }
        if (p.isSysEx) {
            if (b < 0x80) {
                if (p.sysexBuffer.size() < MAX_SYSEX_BYTES) p.sysexBuffer.push_back(b);
                else p.sysexTooLong = true;
                continue;
            }
            p.isSysEx = false;
            if (b == 0xF7 && p.sysexTooLong) {
                LogInfo("[COM->App] SysEx over 1 MB dropped.");
                continue;
            }
            if (b == 0xF7) {
                p.sysexBuffer.push_back(0xF7);
                ForwardToDaw(p.sysexBuffer);
                Logger::LogMidi(LogSourceType::COM_IN, 0, p.sysexBuffer);

                // Identity Reply: F0 7E [dev] 06 02 43 [fMSB] [fLSB] [mMSB] [mLSB] ... F7
                const auto& sx = p.sysexBuffer;
                if (sx.size() >= 12 && sx[1] == 0x7E && sx[3] == 0x06 && sx[4] == 0x02 && sx[5] == 0x43) {
                    for (int k = 0; k < g_xgSynthTableSize; ++k) {
                        const auto& id = g_xgSynthTable[k];
                        if (id.fMSB == sx[6] && id.fLSB == sx[7] && id.mMSB == sx[8] && id.mLSB == sx[9]) {
                            m_detectedSynth.store(id.name);
                            m_waitingForIdentity.store(false);
                            break;
                        }
                    }
                }
                continue;
            }
            // Any other status byte ends the (truncated) SysEx and is handled below
        }

        if (b == 0xF7) continue; // stray end of SysEx

        if (b >= 0xF1 && b <= 0xF6) {
            // System Common: cancels running status
            p.runningStatus = 0;
            p.buffer.assign(1, b);
            p.expected = (b == 0xF2) ? 3 : (b == 0xF1 || b == 0xF3 || b == 0xF5) ? 2 : 1;
        } else if (b >= 0x80) {
            p.runningStatus = b;
            p.buffer.assign(1, b);
            uint8_t cmd = b & 0xF0;
            p.expected = (cmd == 0xC0 || cmd == 0xD0) ? 2 : 3;
        } else {
            if (p.buffer.empty()) {
                if (p.runningStatus == 0) continue; // data byte without status
                p.buffer.assign(1, p.runningStatus);
                uint8_t cmd = p.runningStatus & 0xF0;
                p.expected = (cmd == 0xC0 || cmd == 0xD0) ? 2 : 3;
            }
            p.buffer.push_back(b);
        }

        if (p.buffer.size() < p.expected) continue;

        if (p.buffer[0] == 0xF5) {
            // TO HOST port select from the synth: protocol framing, not MIDI
            Logger::LogMidi(LogSourceType::COM_IN, 0, p.buffer);
        } else if (p.buffer[0] != 0xF4) {
            ForwardToDaw(p.buffer);
            Logger::LogMidi(LogSourceType::COM_IN, 0, p.buffer);
        }
        p.buffer.clear();
    }
}

void MidiEngine::StartTxThread() {
    StopTxThread();
    {
        std::lock_guard<std::mutex> lk(m_txMutex);
        m_txQueue.clear();
        m_txRealtime.clear();
        m_txQueuedBytes = 0;
        m_txDroppedBytes = 0;
        m_txOrderedSync = 0;
        m_txStop = false;
        m_txCutLong = false;
    }
    m_lastSentPort = 0;
    m_txThread = std::thread(&MidiEngine::TxThreadProc, this);
}

void MidiEngine::StopTxThread() {
    {
        UrgentScope urgent;
        std::lock_guard<std::mutex> lk(m_txMutex);
        m_txStop = true;
        // Keep the newest data (a panic sent just before disconnecting) and drop the rest
        while (m_txQueuedBytes > TX_DRAIN_LIMIT) {
            m_txQueuedBytes -= m_txQueue.front().data.size();
            m_txQueue.pop_front();
        }
    }
    m_txCv.notify_all();
    if (m_txThread.joinable()) m_txThread.join();
}

// A clock may overtake notes. Start, Continue and Stop may not: they belong to the
// Song Position and notes around them.
static bool IsTimingByte(std::span<const uint8_t> data) {
    return data.size() == 1 && (data[0] == 0xF8 || data[0] == 0xFE);
}
static bool IsTransport(std::span<const uint8_t> data) {
    return data.size() == 1 && data[0] >= 0xF8 && !IsTimingByte(data);
}

void MidiEngine::TxThreadProc() {
    // Ahead of the window and everything else that is not realtime
    SetThreadPriority(GetCurrentThread(), THREAD_PRIORITY_TIME_CRITICAL);
    SerialPort* const sp = m_serialPort.get();
    ULONGLONG lastTiming = 0;

    for (;;) {
        TxItem item;
        uint64_t dropped = 0;
        {
            std::unique_lock<std::mutex> lk(m_txMutex);
            m_txCv.wait(lk, [&] { return m_txStop || !m_txQueue.empty() || !m_txRealtime.empty(); });
            m_txCutLong = false;
            if (!m_txRealtime.empty()) {
                item = std::move(m_txRealtime.front());
                m_txRealtime.pop_front();
            } else if (!m_txQueue.empty()) {
                item = std::move(m_txQueue.front());
                m_txQueue.pop_front();
                m_txQueuedBytes -= item.data.size();
                if (IsTransport(item.data)) --m_txOrderedSync;
            } else {
                break; // stopped and drained
            }
            std::swap(dropped, m_txDroppedBytes);
        }
        if (dropped > 0) {
            LogInfo("Serial queue full: dropped " + std::to_string(dropped) + " bytes from the DAW.");
        }

        if (!sp->IsOpen()) continue; // port died: drop what is left
        if (IsTimingByte(item.data)) lastTiming = GetTickCount64();

        // Yamaha TO HOST multi-port: F5 <port> before data for a different port
        if (item.port > 0 && item.port != m_lastSentPort) {
            std::array<uint8_t, 2> mux = { 0xF5, static_cast<uint8_t>(item.port) };
            // Not known to have arrived: send it again before the next message
            m_lastSentPort = sp->Write(mux) ? item.port : 0;
            m_bytesSent.fetch_add(mux.size(), std::memory_order_relaxed);
            Logger::LogPortSelect(item.port);
        }

        for (size_t sent = 0; sent < item.data.size();) {
            const size_t left = item.data.size() - sent;
            if (sent > 0) {
                // Between two parts of a SysEx: a clock for the same port can go in here.
                // Another port's has to wait, because F5 would end the SysEx.
                bool cut = false;
                std::vector<uint8_t> timing;
                {
                    std::lock_guard<std::mutex> lk(m_txMutex);
                    cut = left > TX_DRAIN_LIMIT && (m_txStop || m_txCutLong);
                    while (!m_txRealtime.empty() && (m_txRealtime.front().port == 0 || m_txRealtime.front().port == item.port)) {
                        timing.push_back(m_txRealtime.front().data[0]);
                        m_txRealtime.pop_front();
                    }
                }
                if (!timing.empty()) {
                    lastTiming = GetTickCount64();
                    sp->Write(timing);
                    m_bytesSent.fetch_add(timing.size(), std::memory_order_relaxed);
                }
                if (cut) {
                    // End the SysEx so the synth doesn't take what follows as part of it
                    const std::array<uint8_t, 1> eox = { 0xF7 };
                    sp->Write(eox);
                    LogInfo("Interrupted a long SysEx: the last " + std::to_string(left) + " bytes were not sent.");
                    break;
                }
            }
            const size_t chunk = lastTiming != 0 && GetTickCount64() - lastTiming < 1000 ? TX_CLOCK_CHUNK : TX_WRITE_CHUNK;
            const size_t n = left < chunk ? left : chunk;
            if (!sp->Write(std::span<const uint8_t>(item.data.data() + sent, n))) {
                // The adapter stopped taking data. When disconnecting, don't wait for a
                // write timeout on every remaining chunk.
                std::lock_guard<std::mutex> lk(m_txMutex);
                if (m_txStop) {
                    m_txQueue.clear();
                    m_txRealtime.clear();
                    m_txQueuedBytes = 0;
                    m_txOrderedSync = 0;
                    LogInfo("The COM port is not accepting data. The rest was not sent.");
                    break;
                }
            }
            m_bytesSent.fetch_add(n, std::memory_order_relaxed);
            sent += n;
        }
    }
}

bool MidiEngine::SendToSerial(int portIdx, std::span<const uint8_t> data) {
    if (data.empty()) return false;
    const bool timing = IsTimingByte(data);
    const bool transport = IsTransport(data);
    TxItem item{ portIdx, std::vector<uint8_t>(data.begin(), data.end()) }; // allocates, so before the lock
    {
        std::lock_guard<std::mutex> lk(m_txMutex);
        if (m_txStop) return false; // not connected
        // A clock right after Start counts from it, so it stays behind a Start still in the queue
        if (timing && m_txOrderedSync == 0) {
            if (m_txRealtime.size() >= TX_REALTIME_LIMIT) return false;
            m_txRealtime.push_back(std::move(item));
        } else {
            // A single large item is always accepted into an empty queue
            if (m_txQueuedBytes > 0 && m_txQueuedBytes + data.size() > TX_QUEUE_LIMIT) {
                m_txDroppedBytes += data.size();
                return false;
            }
            m_txQueue.push_back(std::move(item));
            m_txQueuedBytes += data.size();
            if (transport) ++m_txOrderedSync;
        }
    }
    m_txCv.notify_one();
    return true;
}

void MidiEngine::SendPanic(bool stopPlayback) {
    if (!stopPlayback) {
        // Silence comes first: whatever still waits would play after it
        UrgentScope urgent;
        std::deque<TxItem> waiting; // freed after the lock
        std::lock_guard<std::mutex> lk(m_txMutex);
        waiting.swap(m_txQueue);
        m_txQueuedBytes = 0;
        m_txOrderedSync = 0;
        m_txCutLong = true;
    }
    bool sent = true;
    for (int p = 1; p <= 7; ++p) {
        std::vector<uint8_t> pData;
        for (int ch = 0; ch < 16; ++ch) {
            pData.insert(pData.end(), { static_cast<uint8_t>(0xB0 | ch), 120, 0 });
            pData.insert(pData.end(), { static_cast<uint8_t>(0xB0 | ch), 123, 0 });
            pData.insert(pData.end(), { static_cast<uint8_t>(0xB0 | ch), 121, 0 });
        }
        if (stopPlayback) pData.push_back(0xFC); // for a sequencer in the synth
        UrgentScope urgent;
        sent = SendToSerial(p, pData) && sent;
    }
    LogInfo(sent ? "Sent Panic (All Sound/Notes Off, Reset CC) to all ports/channels."
                 : "Panic could not be sent: the synth is not connected.");
}

void MidiEngine::SendXgReset(const AppConfig& config) {
    std::vector<uint8_t> resetMsg = { 0xF0, 0x43, 0x10, 0x4C, 0x00, 0x00, 0x7E, 0x00, 0xF7 };
    for (int p = 1; p <= 7; ++p) {
        if (!config.portEnabled[p - 1]) continue;
        UrgentScope urgent;
        SendToSerial(p, resetMsg);
    }
    LogInfo("Sent XG System On Reset to all active ports.");
}

void MidiEngine::QuerySynthIdentity() {
    if (!m_isConnected.load()) {
        m_detectedSynth.store("Port Closed");
        return;
    }

    const int query = ++m_identityQuery;
    m_detectedSynth.store(SYNTH_QUERYING);
    m_waitingForIdentity.store(true);

    std::array<uint8_t, 6> stdId = { 0xF0, 0x7E, 0x7F, 0x06, 0x01, 0xF7 };
    {
        UrgentScope urgent;
        SendToSerial(0, stdId);
    }
    LogInfo("[System] " + Logger::BytesToHex(stdId) + " (Identity Request)");

    std::thread([this, query]() {
        std::this_thread::sleep_for(std::chrono::seconds(15));
        if (m_identityQuery.load() != query) return; // a newer query owns the state
        if (m_waitingForIdentity.exchange(false)) {
            const char* expected = SYNTH_QUERYING;
            m_detectedSynth.compare_exchange_strong(expected, "");
        }
    }).detach();
}

std::string MidiEngine::GetDetectedSynth() const {
    return m_detectedSynth.load();
}

void MidiEngine::UpdateBandwidth(bool isConnected) {
    static auto lastCheck = std::chrono::steady_clock::now();
    static uint64_t prevSent = 0, prevRecv = 0;
    auto nowCheck = std::chrono::steady_clock::now();
    if (std::chrono::duration_cast<std::chrono::milliseconds>(nowCheck - lastCheck).count() > 1000) {
        lastCheck = nowCheck;

        uint64_t curSent = m_bytesSent.load(std::memory_order_relaxed);
        uint64_t curRecv = m_bytesReceived.load(std::memory_order_relaxed);
        double sentRate = static_cast<double>(curSent - prevSent);
        double recvRate = static_cast<double>(curRecv - prevRecv);
        double maxRate = (sentRate > recvRate) ? sentRate : recvRate;
        double saturationPoint = 1500.0;
        double chargeRaw = (maxRate / saturationPoint) * 100.0;
        prevSent = curSent;
        prevRecv = curRecv;

        float newCharge = isConnected ? (static_cast<float>(chargeRaw) > 100.0f ? 100.0f : static_cast<float>(chargeRaw)) : 0.0f;
        if (newCharge == 0.0f) {
            m_chargePercent = 0.0f;
        } else {
            m_chargePercent = (m_chargePercent * 0.3f) + (newCharge * 0.7f);
        }
    }
}
