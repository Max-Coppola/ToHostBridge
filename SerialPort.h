#pragma once
#include <windows.h>
#include <string>
#include <span>
#include <vector>
#include <thread>
#include <atomic>
#include <mutex>
#include <functional>

using SerialRxCallback         = std::function<void(std::span<const uint8_t>)>;
using SerialDisconnectCallback = std::function<void()>;
using SerialLogCallback        = std::function<void(const std::string&)>;

class SerialPort {
public:
    SerialPort(const std::string& portName,
               SerialRxCallback         rxCallback,
               SerialDisconnectCallback disconnectCallback = nullptr,
               SerialLogCallback        logCallback        = nullptr);
    ~SerialPort();

    SerialPort(const SerialPort&) = delete;
    SerialPort& operator=(const SerialPort&) = delete;

    bool IsOpen() const;
    // False when the port failed or did not take all of it before the write timeout
    bool Write(std::span<const uint8_t> data);
    bool Write(const std::vector<uint8_t>& data) {
        return Write(std::span<const uint8_t>(data.data(), data.size()));
    }

private:
    void ReadThread();
    void NotifyDisconnect();

    HANDLE               m_hComm{ INVALID_HANDLE_VALUE };
    std::atomic<bool>    m_isOpen{ false };
    std::string          m_portName;
    SerialRxCallback     m_rxCallback;
    SerialDisconnectCallback m_disconnectCallback;
    SerialLogCallback    m_logCallback;

    std::thread          m_readThread;
    std::atomic<bool>    m_running{ false };
    std::atomic<bool>    m_disconnectNotified{ false };

    std::mutex           m_writeMutex;
    OVERLAPPED           m_osWrite{};
};
