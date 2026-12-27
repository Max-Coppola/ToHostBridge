#pragma once
#include <string>
#include <vector>
#include <span>
#include <memory>
#include <atomic>
#include <mutex>
#include <array>
#include <deque>
#include <thread>
#include <condition_variable>
#include <functional>
#include "AppConfig.h"
#include "SerialPort.h"
#include "VirtualMidi.h"

enum class MidiServiceStatus {
    INITIALIZING,
    AVAILABLE,
    UNAVAILABLE,
    NOT_RESPONDING
};

struct YamahaSynthIdentity {
    uint8_t fMSB, fLSB, mMSB, mLSB;
    const char* name;
};

class MidiEngine {
public:
    static MidiEngine& Instance();

    // Resolves config.midiBackend to a working backend. Runs in the background;
    // the status is INITIALIZING until it finishes. Call again after the user
    // changes the backend (only while no ports are open).
    void InitDriverStatus(const AppConfig& config);
    MidiServiceStatus GetDriverStatus() const { return m_midiStatus.load(); }
    void SetDriverStatus(MidiServiceStatus status) { m_midiStatus.store(status); }
    MidiBackend GetRequestedBackend() const { return m_requestedBackend.load(); }
    MidiBackend GetActiveBackend() const { return m_activeBackend.load(); }
    std::string GetDriverError() const;

    // Connect, DisconnectSerial and CloseAllPorts are serialized: a call waits
    // for one already running on another thread.
    bool Connect(const std::string& comPort, const AppConfig& config);
    void DisconnectSerial();
    void CloseAllPorts();
    // For exit: CloseAllPorts, then removes the ports registered at startup. False if a hung
    // MIDI service or driver kept it from finishing; the process then has to be terminated.
    bool Shutdown();

    bool IsConnected() const { return m_isConnected.load(); }
    // True from the moment the UI starts a worker thread until that thread ends.
    bool IsConnecting() const { return m_isConnecting.load(); }
    void SetConnecting(bool connecting);
    // Asks a running Connect to stop. IsConnecting stays true until it has.
    void AbortConnect() { m_abortConnect.store(true); }
    bool IsAbortRequested() const { return m_abortConnect.load(); }

    bool IsConnectionLost() const { return m_connectionLost.load(); }
    void SetConnectionLost(bool lost) { m_connectionLost.store(lost); }
    // The COM port is gone. Safe from any thread, and does nothing the second time.
    void OnSerialLost();
    // A lost COM port stays reserved, so Windows may give the replugged adapter another
    // number, until ReleaseLostPort closes it. That can take a moment: not for the UI thread.
    bool HoldsLostPort() const { return !m_isConnected.load() && m_serialHeld.load(); }
    void ReleaseLostPort();

    bool AnyPortsOpen() const;
    std::string GetActiveComName() const;
    std::string GetConnectionStatus() const;
    void SetConnectionStatus(const std::string& status);

    // Queues data for the serial port and returns at once (safe from MIDI
    // callbacks). portIdx 1..7 selects the TO HOST port (an F5 nn prefix is
    // sent when it changes); 0 sends without a port prefix. MIDI clock skips
    // ahead of queued data. Returns false if the data was dropped.
    bool SendToSerial(int portIdx, std::span<const uint8_t> data);
    void SetPassSync(bool pass) { m_passSync.store(pass); } // MIDI clock and transport, both ways
    // Drops what is still queued. On exit (stopPlayback) it goes last instead, with a MIDI Stop.
    void SendPanic(bool stopPlayback = false);
    void SendXgReset(const AppConfig& config);
    void QuerySynthIdentity();

    std::string GetDetectedSynth() const;
    bool IsWaitingForIdentity() const { return m_waitingForIdentity.load(); }

    void UpdateBandwidth(bool isConnected);
    float GetChargePercent() const { return m_chargePercent; }
    uint64_t GetBytesSent() const { return m_bytesSent.load(std::memory_order_relaxed); }
    uint64_t GetBytesReceived() const { return m_bytesReceived.load(std::memory_order_relaxed); }

    std::vector<std::string> GetOpenPortNames() const; // the outputs, then the input

private:
    MidiEngine();
    ~MidiEngine();

    void ResetSafeSerialPort();

    bool OpenVirtualPorts(const AppConfig& config);
    std::shared_ptr<IVirtualMidiPort> OpenDawOutPort(int portNum, const AppConfig& config, MidiRxCallback rxCb);
    std::shared_ptr<IVirtualMidiPort> OpenDawInPort(const AppConfig& config);
#if TOHOST_HAS_WMS
    std::shared_ptr<IVirtualMidiPort> OpenWmsBounded(std::function<std::shared_ptr<IVirtualMidiPort>()> open);
#endif
    void OnSerialBytes(std::span<const uint8_t> data);
    void ForwardToDaw(std::span<const uint8_t> msg);

    void StartTxThread();
    void StopTxThread();
    void TxThreadProc();

    std::atomic<MidiServiceStatus> m_midiStatus{ MidiServiceStatus::INITIALIZING };
    std::atomic<MidiBackend> m_requestedBackend{ MidiBackend::Auto };
    std::atomic<MidiBackend> m_activeBackend{ MidiBackend::Auto };
    std::atomic<int> m_initGeneration{ 0 };
    std::string m_driverError;

    std::atomic<bool> m_isConnected{ false };
    std::atomic<bool> m_isConnecting{ false };
    std::atomic<bool> m_abortConnect{ false };
    std::atomic<bool> m_connectionLost{ false };
    std::mutex m_lifecycleMutex; // Connect / DisconnectSerial / CloseAllPorts

    mutable std::mutex m_statusMutex;
    std::string m_connectionStatus;
    std::string m_activeComName;

    // Set before the TX thread starts and reset after it ends, so that thread needs no lock
    std::unique_ptr<SerialPort> m_serialPort;
    std::atomic<bool> m_serialHeld{ false }; // m_serialPort is set

    // Virtual ports. The window reads these for display, so the MIDI threads stay away from
    // m_midiPtrMutex: the serial read thread has its own m_dawIn.
    mutable std::mutex m_midiPtrMutex;
    std::shared_ptr<IVirtualMidiPort> m_midiOut;                   // bridge -> DAW ("CBX In")
    std::array<std::shared_ptr<IVirtualMidiPort>, 7> m_midiIns;     // DAW -> bridge ("CBX Out 1..7")

    // "CBX In" for the serial read thread. Only changed while that thread is not running.
    std::shared_ptr<IVirtualMidiPort> m_dawIn;

    // Serial transmit queue. Virtual port callbacks only enqueue; one thread
    // owns the TO HOST port selection and does the (slow) serial writes.
    struct TxItem {
        int port;
        std::vector<uint8_t> data;
    };
    std::mutex m_txMutex;
    std::condition_variable m_txCv;
    std::deque<TxItem> m_txQueue;
    std::deque<TxItem> m_txRealtime; // clock and active sensing, sent before m_txQueue
    int m_txOrderedSync{ 0 };        // Start, Continue, Stop and Reset waiting in m_txQueue
    size_t m_txQueuedBytes{ 0 };
    uint64_t m_txDroppedBytes{ 0 };
    bool m_txStop{ true }; // true while no serial port is connected
    bool m_txCutLong{ false }; // Panic: don't finish the long SysEx being sent
    std::thread m_txThread;
    int m_lastSentPort{ 0 }; // TX thread only

    // COM -> DAW parser state (serial read thread only)
    struct MidiParser {
        uint8_t runningStatus = 0;
        std::vector<uint8_t> buffer;
        size_t expected = 0;
        bool isSysEx = false;
        bool sysexTooLong = false;
        std::vector<uint8_t> sysexBuffer;
    } m_parser;
    std::atomic<bool> m_passSync{ true };

    // Bandwidth
    std::atomic<uint64_t> m_bytesSent{ 0 };
    std::atomic<uint64_t> m_bytesReceived{ 0 };
    float m_chargePercent{ 0.0f };

    // Synth discovery
    std::atomic<const char*> m_detectedSynth{ "" }; // always a literal, so the serial thread needs no lock
    std::atomic<bool> m_waitingForIdentity{ false };
    std::atomic<int> m_identityQuery{ 0 };
};
