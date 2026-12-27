#pragma once
#include <string>
#include <string_view>
#include <vector>
#include <deque>
#include <span>
#include <mutex>
#include <cstdint>

enum class LogSourceType {
    APP_INFO,
    COM_IN,
    COM_IN_SYNC,
    APP_OUT_1,
    APP_OUT_2,
    APP_OUT_3,
    APP_OUT_4,
    APP_OUT_5,
    APP_OUT_6,
    APP_OUT_7
};

inline constexpr int LOG_SOURCE_COUNT = 10;

struct LogEntry {
    LogSourceType source;
    std::string timestamp; // "[HH:MM:SS.mmm] "
    std::string text;      // body without timestamp
    std::string cmdName;
    bool isSync;
    uint64_t seqNum;
};

struct FilterState {
    bool sys{ true };
    bool in_{ true };
    bool sync{ true };
    bool out[7]{ true, true, true, true, true, true, true };

    bool operator!=(const FilterState& o) const {
        if (sys != o.sys || in_ != o.in_ || sync != o.sync) return true;
        for (int i = 0; i < 7; ++i) {
            if (out[i] != o.out[i]) return true;
        }
        return false;
    }
};

// The MIDI threads must never wait for the window or the disk. AddLog and LogMidi only copy
// into a lock-free queue; a low-priority thread turns that into text for the log.
// When the queue is full the line is left out of the log.
class Logger {
public:
    static void Start();
    static void Stop(); // writes out what is queued
    static void AddLog(LogSourceType source, std::string_view msg);
    // portIdx: the Out number for data from the DAW, 0 for data from the synth
    static void LogMidi(LogSourceType source, int portIdx, std::span<const uint8_t> data);
    static void LogPortSelect(int portIdx); // F5 nn sent to the synth
    static void ClearLogs();
    static void OpenLogFile(const std::string& path); // also append every entry to this file
    static size_t GetLogVersion();
    static void SetMaxLogLines(int maxLines);
    static int GetMaxLogLines();
    static std::vector<LogEntry> BuildSnapshot(const FilterState& filter);
    static bool Passes(const LogEntry& entry, const FilterState& filter);

    static std::string BytesToHex(std::span<const uint8_t> data);
    static std::string BytesToHex(const std::vector<uint8_t>& data) {
        return BytesToHex(std::span<const uint8_t>(data.data(), data.size()));
    }

    static std::string GetMidiCommandName(std::span<const uint8_t> data);
    static std::string GetMidiCommandName(const std::vector<uint8_t>& data) {
        return GetMidiCommandName(std::span<const uint8_t>(data.data(), data.size()));
    }
};
