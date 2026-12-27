#include "SerialPort.h"
#include <array>

static void DefaultLog(const std::string& /*msg*/) {}

SerialPort::SerialPort(const std::string& portName,
                       SerialRxCallback         rxCallback,
                       SerialDisconnectCallback disconnectCallback,
                       SerialLogCallback        logCallback)
    : m_portName(portName)
    , m_rxCallback(std::move(rxCallback))
    , m_disconnectCallback(std::move(disconnectCallback))
    , m_logCallback(logCallback ? std::move(logCallback) : DefaultLog)
{
    // Pre-allocate the reusable overlapped write event
    m_osWrite = {};
    m_osWrite.hEvent = CreateEvent(NULL, TRUE, FALSE, NULL);

    std::string fullPortName = "\\\\.\\" + portName;
    m_hComm = CreateFileA(fullPortName.c_str(),
        GENERIC_READ | GENERIC_WRITE,
        0, NULL,
        OPEN_EXISTING,
        FILE_FLAG_OVERLAPPED,
        NULL);

    if (m_hComm == INVALID_HANDLE_VALUE) {
        m_logCallback("Serial: Access denied or port not found: " + portName);
        return;
    }

    DCB dcbSerialParams = {};
    dcbSerialParams.DCBlength = sizeof(dcbSerialParams);
    if (!GetCommState(m_hComm, &dcbSerialParams)) {
        m_logCallback("Serial: GetCommState failed on " + portName);
        CloseHandle(m_hComm);
        m_hComm = INVALID_HANDLE_VALUE;
        return;
    }

    dcbSerialParams.BaudRate    = 38400;
    dcbSerialParams.ByteSize    = 8;
    dcbSerialParams.StopBits    = ONESTOPBIT;
    dcbSerialParams.Parity      = NOPARITY;
    // Yamaha TO HOST requires DTR/RTS asserted
    dcbSerialParams.fDtrControl    = DTR_CONTROL_ENABLE;
    dcbSerialParams.fRtsControl    = RTS_CONTROL_ENABLE;
    dcbSerialParams.fOutxCtsFlow   = FALSE;
    dcbSerialParams.fOutxDsrFlow   = FALSE;
    // GetCommState returns whatever the driver or the last program left behind.
    // Clear everything that would alter or drop MIDI bytes: XON/XOFF eats 0x11/0x13,
    // fNull drops 0x00, and fAbortOnError fails every read after one framing error.
    dcbSerialParams.fBinary           = TRUE;
    dcbSerialParams.fParity           = FALSE;
    dcbSerialParams.fOutX             = FALSE;
    dcbSerialParams.fInX              = FALSE;
    dcbSerialParams.fNull             = FALSE;
    dcbSerialParams.fErrorChar        = FALSE;
    dcbSerialParams.fAbortOnError     = FALSE;
    dcbSerialParams.fDsrSensitivity   = FALSE;
    dcbSerialParams.fTXContinueOnXoff = TRUE;

    if (!SetCommState(m_hComm, &dcbSerialParams)) {
        m_logCallback("Serial: SetCommState (38400 8N1) failed on " + portName);
        CloseHandle(m_hComm);
        m_hComm = INVALID_HANDLE_VALUE;
        return;
    }

    // MAXDWORD/MAXDWORD/N: ReadFile returns as soon as at least one byte is
    // buffered, or after N ms with nothing. Same latency as a pure non-blocking
    // read, without spinning a CPU core while the synth is idle.
    COMMTIMEOUTS timeouts = {};
    timeouts.ReadIntervalTimeout         = MAXDWORD;
    timeouts.ReadTotalTimeoutMultiplier  = MAXDWORD;
    timeouts.ReadTotalTimeoutConstant    = 100;
    timeouts.WriteTotalTimeoutConstant   = 50;
    timeouts.WriteTotalTimeoutMultiplier = 10;
    if (!SetCommTimeouts(m_hComm, &timeouts)) {
        m_logCallback("Serial: SetCommTimeouts failed on " + portName);
        CloseHandle(m_hComm);
        m_hComm = INVALID_HANDLE_VALUE;
        return;
    }

    // Drop anything buffered before we opened the port
    PurgeComm(m_hComm, PURGE_RXCLEAR | PURGE_TXCLEAR);
    DWORD commErrors = 0;
    ClearCommError(m_hComm, &commErrors, nullptr);

    m_isOpen.store(true);
    m_running.store(true);

    m_readThread = std::thread(&SerialPort::ReadThread, this);
}

SerialPort::~SerialPort() {
    m_running.store(false);
    m_isOpen.store(false);

    if (m_hComm != INVALID_HANDLE_VALUE) {
        CancelIoEx(m_hComm, NULL); // unblock any pending overlapped read
    }
    if (m_readThread.joinable()) {
        m_readThread.join();
    }
    if (m_hComm != INVALID_HANDLE_VALUE) {
        CloseHandle(m_hComm);
        m_hComm = INVALID_HANDLE_VALUE;
    }
    if (m_osWrite.hEvent) {
        CloseHandle(m_osWrite.hEvent);
        m_osWrite.hEvent = NULL;
    }
}

bool SerialPort::IsOpen() const {
    return m_isOpen.load();
}

bool SerialPort::Write(std::span<const uint8_t> data) {
    if (data.empty()) return true;
    if (!m_isOpen.load() || m_hComm == INVALID_HANDLE_VALUE) return false;

    std::lock_guard<std::mutex> lock(m_writeMutex);

    if (!m_osWrite.hEvent) return false;
    ResetEvent(m_osWrite.hEvent);

    DWORD dwWritten = 0;
    bool ok = true;
    if (!WriteFile(m_hComm, data.data(), static_cast<DWORD>(data.size()), &dwWritten, &m_osWrite)) {
        if (GetLastError() == ERROR_IO_PENDING) {
            if (!GetOverlappedResult(m_hComm, &m_osWrite, &dwWritten, TRUE)) {
                m_logCallback("Serial: Write overlapped result failed.");
                ok = false;
            }
        } else {
            m_logCallback("Serial: WriteFile failed.");
            ok = false;
        }
    }
    if (!ok) {
        m_isOpen.store(false);
        NotifyDisconnect();
    }
    return ok && dwWritten == data.size();
}

void SerialPort::NotifyDisconnect() {
    if (m_disconnectNotified.exchange(true)) return;
    if (m_disconnectCallback) m_disconnectCallback();
}

void SerialPort::ReadThread() {
    // Passes the data on to the DAW itself, so it must not wait behind the window
    SetThreadPriority(GetCurrentThread(), THREAD_PRIORITY_TIME_CRITICAL);

    OVERLAPPED osReader = {};
    osReader.hEvent = CreateEvent(NULL, TRUE, FALSE, NULL);
    if (!osReader.hEvent) return;

    std::array<uint8_t, 16384> buffer;
    DWORD dwRead = 0;

    // Some virtual COM port drivers ignore the read timeout and return at once with nothing
    int emptyReads = 0;

    while (m_running.load()) {
        if (emptyReads > 50) Sleep(1);
        const DWORD readStart = GetTickCount();
        dwRead = 0;
        ResetEvent(osReader.hEvent);
        if (!ReadFile(m_hComm, buffer.data(), static_cast<DWORD>(buffer.size()), &dwRead, &osReader)) {
            DWORD err = GetLastError();
            if (err == ERROR_IO_PENDING) {
                if (GetOverlappedResult(m_hComm, &osReader, &dwRead, TRUE)) {
                    if (dwRead > 0 && m_rxCallback) {
                        m_rxCallback(std::span<const uint8_t>(buffer.data(), dwRead));
                    }
                } else {
                    // Port disconnected or cancelled
                    if (m_running.load()) {
                        m_logCallback("Serial: Port disconnected or read error.");
                        m_isOpen.store(false);
                        NotifyDisconnect();
                    }
                    break;
                }
            } else {
                if (m_running.load()) {
                    m_logCallback("Serial: ReadFile error " + std::to_string(err));
                    m_isOpen.store(false);
                    NotifyDisconnect();
                }
                break;
            }
        } else {
            if (dwRead > 0 && m_rxCallback) {
                m_rxCallback(std::span<const uint8_t>(buffer.data(), dwRead));
            }
        }
        emptyReads = dwRead == 0 && GetTickCount() - readStart < 20 ? emptyReads + 1 : 0;
    }

    CloseHandle(osReader.hEvent);
}
