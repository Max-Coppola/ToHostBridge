#pragma once
#include <windows.h>
#include <mmsystem.h>
#include <span>
#include <vector>
#include <string>
#include <mutex>
#include <atomic>
#include <cstdint>
#include "VirtualMidi.h"

// ----------------------------------------------------------------------------
// WinMM device lookup. Used for sbvmidi and for user-chosen ("own cable") ports.
// ----------------------------------------------------------------------------

// Device names as WinMM reports them, in device-ID order.
std::vector<std::string> ListMidiInDevices();
std::vector<std::string> ListMidiOutDevices();

// Exact (case-insensitive) name match. Returns the WinMM device ID, or -1.
int FindMidiInDeviceByName(const std::string& name);
int FindMidiOutDeviceByName(const std::string& name);

// ----------------------------------------------------------------------------
// WinMmMidiOut: wraps a HMIDIOUT handle (bridge -> DAW direction).
// ----------------------------------------------------------------------------
class WinMmMidiOut : public IVirtualMidiPort {
public:
    WinMmMidiOut(int deviceId, std::string name, MidiLogCallback logCb = nullptr);
    ~WinMmMidiOut() override;

    WinMmMidiOut(const WinMmMidiOut&) = delete;
    WinMmMidiOut& operator=(const WinMmMidiOut&) = delete;

    bool IsOpen() const override;
    bool Send(std::span<const uint8_t> data) override;
    void Close() override;
    std::string GetName() const override { return m_name; }

private:
    bool SendShort(std::span<const uint8_t> data);
    bool SendSysEx(std::span<const uint8_t> data);
    bool WaitForPendingSysEx();

    HMIDIOUT           m_hOut{ nullptr };
    HANDLE             m_hSysexEvent{ nullptr };
    int                m_deviceId{ -1 };
    std::string        m_name;
    mutable std::mutex m_mutex;
    std::atomic<bool>  m_open{ false };
    MidiLogCallback    m_logCb;

    // SysEx header kept alive during async send
    MIDIHDR            m_sysexHdr{};
    std::vector<uint8_t> m_sysexBuf;
    bool               m_stuck{ false }; // the last SysEx never finished
};

// ----------------------------------------------------------------------------
// WinMmMidiIn: wraps a HMIDIIN handle (DAW -> bridge direction).
// The DAW sends to the cable's output end; we receive it here and forward it
// to the serial port through the rx callback.
// ----------------------------------------------------------------------------
class WinMmMidiIn : public IVirtualMidiPort {
public:
    WinMmMidiIn(int deviceId, std::string name, MidiRxCallback rxCb, MidiLogCallback logCb = nullptr);
    ~WinMmMidiIn() override;

    WinMmMidiIn(const WinMmMidiIn&) = delete;
    WinMmMidiIn& operator=(const WinMmMidiIn&) = delete;

    bool IsOpen() const override;
    void Close() override;
    std::string GetName() const override { return m_name; }

private:
    static void CALLBACK MidiInProc(HMIDIIN hMidiIn, UINT wMsg,
                                    DWORD_PTR dwInstance,
                                    DWORD_PTR dwParam1, DWORD_PTR dwParam2);

    void HandleShortMsg(DWORD rawMsg);
    void HandleSysEx(const uint8_t* data, DWORD length);
    void RequeueHeader(MIDIHDR* hdr);

    HMIDIIN            m_hIn{ nullptr };
    int                m_deviceId{ -1 };
    std::string        m_name;
    mutable std::mutex m_mutex;
    std::atomic<bool>  m_open{ false };
    std::atomic<int>   m_callbacksRunning{ 0 };
    MidiRxCallback     m_rxCb;
    MidiLogCallback    m_logCb;

    // Two sysex buffers (ping-pong) so one can be queued while the other is processed.
    static constexpr size_t SYSEX_BUF_SIZE = 65536;
    MIDIHDR            m_sysexHdrs[2]{};
    std::vector<uint8_t> m_sysexBufs[2];
    static constexpr size_t MAX_SYSEX_SIZE = 1024 * 1024;
    std::vector<uint8_t> m_sysex; // the start of one still arriving (driver thread only)
};
