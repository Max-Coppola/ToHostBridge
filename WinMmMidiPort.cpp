#define NOMINMAX  // prevent Windows.h min/max macros from conflicting with std::min/max
#include "WinMmMidiPort.h"
#include <cstring>
#include <algorithm>
#include <array>

// ============================================================================
// Free helpers
// ============================================================================

static std::string ToLower(std::string s) {
    std::transform(s.begin(), s.end(), s.begin(), [](unsigned char c) { return static_cast<char>(::tolower(c)); });
    return s;
}

// Entries keep their WinMM device ID as index; unreadable devices become "".
std::vector<std::string> ListMidiInDevices() {
    std::vector<std::string> names;
    UINT numDevs = midiInGetNumDevs();
    for (UINT i = 0; i < numDevs; ++i) {
        MIDIINCAPSA caps{};
        names.push_back(midiInGetDevCapsA(i, &caps, sizeof(caps)) == MMSYSERR_NOERROR ? caps.szPname : "");
    }
    return names;
}

std::vector<std::string> ListMidiOutDevices() {
    std::vector<std::string> names;
    UINT numDevs = midiOutGetNumDevs();
    for (UINT i = 0; i < numDevs; ++i) {
        MIDIOUTCAPSA caps{};
        names.push_back(midiOutGetDevCapsA(i, &caps, sizeof(caps)) == MMSYSERR_NOERROR ? caps.szPname : "");
    }
    return names;
}

static int FindByName(const std::vector<std::string>& names, const std::string& wanted) {
    if (wanted.empty()) return -1;
    // settings.ini cannot keep a space at the end of a name, and WinMM cuts names at 31 characters
    auto key = [](const std::string& s) { return ToLower(s.substr(0, s.find_last_not_of(' ') + 1)); };
    std::string w = key(wanted);
    for (size_t i = 0; i < names.size(); ++i) {
        if (!names[i].empty() && key(names[i]) == w) return static_cast<int>(i);
    }
    return -1;
}

int FindMidiInDeviceByName(const std::string& name)  { return FindByName(ListMidiInDevices(), name); }
int FindMidiOutDeviceByName(const std::string& name) { return FindByName(ListMidiOutDevices(), name); }

// ============================================================================
// WinMmMidiOut
// ============================================================================

WinMmMidiOut::WinMmMidiOut(int deviceId, std::string name, MidiLogCallback logCb)
    : m_deviceId(deviceId), m_name(std::move(name)), m_logCb(std::move(logCb))
{
    m_hSysexEvent = CreateEvent(NULL, FALSE, FALSE, NULL);

    MMRESULT res = midiOutOpen(&m_hOut,
                               static_cast<UINT>(deviceId),
                               reinterpret_cast<DWORD_PTR>(m_hSysexEvent),
                               0,
                               CALLBACK_EVENT);
    if (res == MMSYSERR_NOERROR) {
        m_open.store(true);
    } else {
        m_hOut = nullptr;
        if (m_hSysexEvent) {
            CloseHandle(m_hSysexEvent);
            m_hSysexEvent = nullptr;
        }
        if (m_logCb) m_logCb("[WinMM] midiOutOpen failed for '" + m_name + "', error " + std::to_string(res));
    }
}

WinMmMidiOut::~WinMmMidiOut() {
    Close();
}

bool WinMmMidiOut::IsOpen() const {
    return m_open.load();
}

void WinMmMidiOut::Close() {
    bool expected = true;
    if (!m_open.compare_exchange_strong(expected, false)) return;

    std::lock_guard<std::mutex> lk(m_mutex);
    if (m_hOut) {
        // Reset first so a pending sysex buffer is returned, then unprepare it
        midiOutReset(m_hOut);
        if (m_sysexHdr.dwFlags & MHDR_PREPARED) {
            midiOutUnprepareHeader(m_hOut, &m_sysexHdr, sizeof(MIDIHDR));
            m_sysexHdr = {};
        }
        midiOutClose(m_hOut);
        m_hOut = nullptr;
    }
    if (m_hSysexEvent) {
        CloseHandle(m_hSysexEvent);
        m_hSysexEvent = nullptr;
    }
}

bool WinMmMidiOut::SendShort(std::span<const uint8_t> data) {
    if (!m_open.load() || data.empty()) return false;

    // Pack up to 3 bytes into a DWORD for midiOutShortMsg
    DWORD msg = 0;
    size_t len = std::min(data.size(), size_t(3));
    for (size_t i = 0; i < len; ++i) {
        msg |= (static_cast<DWORD>(data[i]) << (i * 8));
    }

    std::lock_guard<std::mutex> lk(m_mutex);
    if (!m_hOut) return false;
    MMRESULT res = midiOutShortMsg(m_hOut, msg);
    if (res != MMSYSERR_NOERROR && m_logCb)
        m_logCb("[WinMM] midiOutShortMsg error " + std::to_string(res) + " on '" + m_name + "'");
    return res == MMSYSERR_NOERROR;
}

// Caller holds m_mutex. Returns false if the previous chunk is still owned by
// the driver, in which case its buffer must not be touched.
bool WinMmMidiOut::WaitForPendingSysEx() {
    if (!(m_sysexHdr.dwFlags & MHDR_PREPARED)) return true;

    DWORD start = GetTickCount();
    while (!(m_sysexHdr.dwFlags & MHDR_DONE)) {
        // A chunk takes 40 ms even on a real MIDI cable. This runs on the serial read thread, so
        // a port that is stuck is waited for once and then skipped until it answers.
        if (m_stuck || GetTickCount() - start > 200) {
            if (!m_stuck && m_logCb) m_logCb("[WinMM] '" + m_name + "' does not take SysEx. Skipped until it does.");
            m_stuck = true;
            return false;
        }
        if (m_hSysexEvent) WaitForSingleObject(m_hSysexEvent, 50);
        else Sleep(1);
    }
    m_stuck = false;
    if (midiOutUnprepareHeader(m_hOut, &m_sysexHdr, sizeof(MIDIHDR)) != MMSYSERR_NOERROR) return false;
    m_sysexHdr = {};
    return true;
}

bool WinMmMidiOut::SendSysEx(std::span<const uint8_t> data) {
    if (!m_open.load() || data.size() < 2) return false;

    std::lock_guard<std::mutex> lk(m_mutex);
    if (!m_hOut) return false;

    constexpr size_t CHUNK_SIZE = 120;
    for (size_t offset = 0; offset < data.size(); offset += CHUNK_SIZE) {
        size_t size = std::min(data.size() - offset, CHUNK_SIZE);

        if (!WaitForPendingSysEx()) return false;

        m_sysexBuf.assign(data.begin() + offset, data.begin() + offset + size);
        ZeroMemory(&m_sysexHdr, sizeof(MIDIHDR));
        m_sysexHdr.lpData         = reinterpret_cast<LPSTR>(m_sysexBuf.data());
        m_sysexHdr.dwBufferLength = static_cast<DWORD>(m_sysexBuf.size());

        MMRESULT res = midiOutPrepareHeader(m_hOut, &m_sysexHdr, sizeof(MIDIHDR));
        if (res != MMSYSERR_NOERROR) {
            if (m_logCb) m_logCb("[WinMM] PrepareHeader error " + std::to_string(res));
            m_sysexHdr = {};
            return false;
        }

        if (m_hSysexEvent) {
            ResetEvent(m_hSysexEvent);
        }

        res = midiOutLongMsg(m_hOut, &m_sysexHdr, sizeof(MIDIHDR));
        if (res != MMSYSERR_NOERROR) {
            if (m_logCb) m_logCb("[WinMM] midiOutLongMsg error " + std::to_string(res));
            midiOutUnprepareHeader(m_hOut, &m_sysexHdr, sizeof(MIDIHDR));
            m_sysexHdr = {};
            return false;
        }
    }
    return true;
}

bool WinMmMidiOut::Send(std::span<const uint8_t> data) {
    if (data.empty()) return false;
    if (data[0] == 0xF0) return SendSysEx(data);
    return SendShort(data);
}

// ============================================================================
// WinMmMidiIn
// ============================================================================

WinMmMidiIn::WinMmMidiIn(int deviceId, std::string name, MidiRxCallback rxCb, MidiLogCallback logCb)
    : m_deviceId(deviceId), m_name(std::move(name)), m_rxCb(std::move(rxCb)), m_logCb(std::move(logCb))
{
    // Allocate sysex buffers
    for (int i = 0; i < 2; ++i) {
        m_sysexBufs[i].resize(SYSEX_BUF_SIZE);
        ZeroMemory(&m_sysexHdrs[i], sizeof(MIDIHDR));
    }

    MMRESULT res = midiInOpen(&m_hIn,
                              static_cast<UINT>(deviceId),
                              reinterpret_cast<DWORD_PTR>(&WinMmMidiIn::MidiInProc),
                              reinterpret_cast<DWORD_PTR>(this),
                              CALLBACK_FUNCTION);
    if (res != MMSYSERR_NOERROR) {
        m_hIn = nullptr;
        if (m_logCb) m_logCb("[WinMM] midiInOpen failed for '" + m_name + "', error " + std::to_string(res) +
                              (res == MMSYSERR_ALLOCATED ? " (port in use by another app)" : ""));
        return;
    }

    // Open before queuing the buffers: the callback only re-queues a buffer while open
    m_open.store(true);

    // Queue both sysex receive buffers
    for (int i = 0; i < 2; ++i) {
        m_sysexHdrs[i].lpData         = reinterpret_cast<LPSTR>(m_sysexBufs[i].data());
        m_sysexHdrs[i].dwBufferLength  = static_cast<DWORD>(SYSEX_BUF_SIZE);
        m_sysexHdrs[i].dwUser          = static_cast<DWORD>(i);
        MMRESULT pr = midiInPrepareHeader(m_hIn, &m_sysexHdrs[i], sizeof(MIDIHDR));
        if (pr == MMSYSERR_NOERROR)
            midiInAddBuffer(m_hIn, &m_sysexHdrs[i], sizeof(MIDIHDR));
    }

    midiInStart(m_hIn);
}

WinMmMidiIn::~WinMmMidiIn() {
    Close();
}

bool WinMmMidiIn::IsOpen() const {
    return m_open.load();
}

void WinMmMidiIn::Close() {
    bool expected = true;
    if (!m_open.compare_exchange_strong(expected, false)) return;

    // A callback that got past its m_open check may still hand a buffer back, so let it
    // finish before the buffers and the handle go away
    auto waitForCallbacks = [this] {
        const DWORD start = GetTickCount();
        while (m_callbacksRunning.load() > 0 && GetTickCount() - start < 2000) Sleep(1);
    };
    waitForCallbacks();

    std::lock_guard<std::mutex> lk(m_mutex);
    if (m_hIn) {
        midiInStop(m_hIn);
        midiInReset(m_hIn); // cancels pending sysex buffers
        for (int i = 0; i < 2; ++i) {
            if (m_sysexHdrs[i].dwFlags & MHDR_PREPARED)
                midiInUnprepareHeader(m_hIn, &m_sysexHdrs[i], sizeof(MIDIHDR));
        }
        midiInClose(m_hIn);
        m_hIn = nullptr;
    }

    waitForCallbacks(); // the object is usually destroyed right after Close
}

// Static WinMM callback, called on a WinMM driver thread. It must return quickly:
// the rx callback only queues the data. The one WinMM call made here is
// midiInAddBuffer to hand a SysEx buffer back, which drivers commonly allow.
void CALLBACK WinMmMidiIn::MidiInProc(HMIDIIN /*hMidiIn*/, UINT wMsg,
                                       DWORD_PTR dwInstance,
                                       DWORD_PTR dwParam1, DWORD_PTR /*dwParam2*/)
{
    auto* self = reinterpret_cast<WinMmMidiIn*>(dwInstance);
    if (!self) return;
    self->m_callbacksRunning.fetch_add(1);
    struct Leave { WinMmMidiIn* s; ~Leave() { s->m_callbacksRunning.fetch_sub(1); } } leave{ self };
    if (!self->m_open.load()) return;

    switch (wMsg) {
    case MIM_DATA: {
        // Short message: dwParam1 = packed MIDI bytes
        self->HandleShortMsg(static_cast<DWORD>(dwParam1));
        break;
    }
    case MIM_LONGDATA: {
        // SysEx: dwParam1 = MIDIHDR*
        auto* hdr = reinterpret_cast<MIDIHDR*>(dwParam1);
        if (hdr && hdr->dwBytesRecorded > 0) {
            self->HandleSysEx(reinterpret_cast<const uint8_t*>(hdr->lpData),
                              hdr->dwBytesRecorded);
        }
        // Re-queue the buffer for the next SysEx
        self->RequeueHeader(hdr);
        break;
    }
    case MIM_LONGERROR: {
        // Incomplete SysEx: drop it, but give the buffer back or SysEx input stops
        auto* hdr = reinterpret_cast<MIDIHDR*>(dwParam1);
        self->m_sysex.clear();
        if (self->m_logCb) self->m_logCb("[WinMM] Incomplete SysEx dropped on '" + self->m_name + "'");
        self->RequeueHeader(hdr);
        break;
    }
    default:
        break;
    }
}

void WinMmMidiIn::HandleShortMsg(DWORD rawMsg) {
    if (!m_rxCb) return;

    uint8_t b0 = rawMsg & 0xFF;
    uint8_t b1 = (rawMsg >> 8) & 0xFF;
    uint8_t b2 = (rawMsg >> 16) & 0xFF;

    // Stack storage for standard short MIDI message (max 3 bytes)
    std::array<uint8_t, 3> msg;
    size_t len = 0;

    if (b0 >= 0xF8) {
        // Single-byte realtime
        msg[0] = b0;
        len = 1;
    } else if (b0 == 0xF1 || b0 == 0xF3) {
        // 2-byte system
        msg[0] = b0; msg[1] = b1;
        len = 2;
    } else if (b0 == 0xF6 || b0 == 0xF7) {
        msg[0] = b0;
        len = 1;
    } else {
        uint8_t cmd = b0 & 0xF0;
        if (cmd == 0xC0 || cmd == 0xD0) {
            msg[0] = b0; msg[1] = b1;
            len = 2;
        } else {
            msg[0] = b0; msg[1] = b1; msg[2] = b2;
            len = 3;
        }
    }
    m_rxCb(std::span<const uint8_t>(msg.data(), len));
}

void WinMmMidiIn::HandleSysEx(const uint8_t* data, DWORD length) {
    if (!m_rxCb || length == 0) return;
    // A SysEx can arrive in several buffers. Passed on in pieces, another port's data could
    // get in between on the serial cable, so put it together first.
    if (data[0] == 0xF0) m_sysex.clear();
    else if (m_sysex.empty()) return; // the start is missing
    const bool complete = data[length - 1] == 0xF7;
    if (complete && m_sysex.empty()) {
        m_rxCb(std::span<const uint8_t>(data, length));
        return;
    }
    if (m_sysex.size() + length > MAX_SYSEX_SIZE) {
        m_sysex.clear();
        if (m_logCb) m_logCb("[WinMM] SysEx over 1 MB dropped on '" + m_name + "'");
        return;
    }
    m_sysex.insert(m_sysex.end(), data, data + length);
    if (!complete) return;
    m_rxCb(m_sysex);
    m_sysex.clear();
}

void WinMmMidiIn::RequeueHeader(MIDIHDR* hdr) {
    if (!hdr || !m_open.load() || !m_hIn) return;

    hdr->dwBytesRecorded = 0;
    midiInAddBuffer(m_hIn, hdr, sizeof(MIDIHDR));
}
