#include "Logger.h"
#include <algorithm>
#include <atomic>
#include <cstdio>
#include <cstring>
#include <share.h>
#include <thread>
#include <windows.h>

namespace {
    // Shared by the window and the log thread. The MIDI threads never take it.
    std::mutex g_logMutex;
    std::deque<LogEntry> g_logBySource[LOG_SOURCE_COUNT];
    // Clock and other realtime messages, kept apart so they can't push notes out of the log
    std::deque<LogEntry> g_syncBySource[LOG_SOURCE_COUNT];
    int g_maxLogLines = 500;
    uint64_t g_logSeq = 0;
    size_t g_logVersion = 0;

    std::mutex g_fileMutex;
    FILE* g_logFile = nullptr; // --log-file

    // ---- Queue from the MIDI threads to the log thread
    constexpr size_t MAX_HEX_BYTES = 256;
    enum class RecordKind : uint8_t { Text, Midi, PortSelect };
    struct Record {
        std::atomic<size_t> turn; // whose turn it is, see Push and Pop
        FILETIME time;
        LogSourceType source;
        RecordKind kind;
        uint8_t port;
        uint16_t stored;
        size_t total; // before cutting
        uint8_t data[512];
    };
    // Bounded queue by Dmitry Vyukov: any number of writers, and none of them ever waits
    constexpr size_t QUEUE_SIZE = 4096; // a power of two
    // Never freed: a background thread may still log while the app exits
    Record* const g_queue = [] {
        auto* q = new Record[QUEUE_SIZE];
        for (size_t i = 0; i < QUEUE_SIZE; ++i) q[i].turn.store(i, std::memory_order_relaxed);
        return q;
    }();
    std::atomic<size_t> g_writePos{ 0 };
    size_t g_readPos = 0; // log thread only
    std::atomic<unsigned> g_skipped{ 0 };
    HANDLE g_wake = CreateEventW(nullptr, FALSE, FALSE, nullptr);
    std::atomic<bool> g_stop{ false };
    std::thread g_thread;

    void Push(LogSourceType source, RecordKind kind, int port, const void* data, size_t size, size_t maxStored) {
        size_t pos = g_writePos.load(std::memory_order_relaxed);
        Record* r;
        for (;;) {
            r = &g_queue[pos & (QUEUE_SIZE - 1)];
            const auto diff = static_cast<intptr_t>(r->turn.load(std::memory_order_acquire) - pos);
            if (diff == 0) {
                if (g_writePos.compare_exchange_weak(pos, pos + 1, std::memory_order_relaxed)) break;
            } else if (diff < 0) {
                g_skipped.fetch_add(1, std::memory_order_relaxed); // full
                return;
            } else {
                pos = g_writePos.load(std::memory_order_relaxed);
            }
        }
        GetSystemTimeAsFileTime(&r->time);
        r->source = source;
        r->kind = kind;
        r->port = static_cast<uint8_t>(port);
        r->total = size;
        r->stored = static_cast<uint16_t>((std::min)(size, maxStored));
        memcpy(r->data, data, r->stored);
        r->turn.store(pos + 1, std::memory_order_release);
        SetEvent(g_wake);
    }

    std::string Timestamp(const FILETIME& utc) {
        FILETIME local;
        SYSTEMTIME st = {};
        FileTimeToLocalFileTime(&utc, &local);
        FileTimeToSystemTime(&local, &st);
        char buf[20];
        snprintf(buf, sizeof(buf), "[%02u:%02u:%02u.%03u] ", st.wHour, st.wMinute, st.wSecond, st.wMilliseconds);
        return buf;
    }

    std::string Hex(const uint8_t* data, size_t stored, size_t total) {
        static const char digits[] = "0123456789ABCDEF";
        std::string out;
        out.reserve(stored * 3 + 32);
        for (size_t i = 0; i < stored; ++i) {
            out += digits[data[i] >> 4];
            out += digits[data[i] & 0x0F];
            out += ' ';
        }
        if (stored < total) out += "... (" + std::to_string(total) + " bytes) ";
        return out;
    }

    LogEntry Format(const Record& r) {
        LogEntry e{ r.source, Timestamp(r.time), {}, {}, false, 0 };
        const std::span<const uint8_t> data(r.data, r.stored);
        switch (r.kind) {
        case RecordKind::Text:
            e.text.assign(reinterpret_cast<const char*>(r.data), r.stored);
            break;
        case RecordKind::PortSelect:
            e.text = "[Port Select] F5 " + Hex(r.data, 1, 1);
            e.cmdName = r.port == 5 ? "(Addressing MIDI OUT)"
                : "(Addressing Parts " + std::to_string((r.port - 1) * 16 + 1) + "-" + std::to_string(r.port * 16) + ")";
            break;
        case RecordKind::Midi:
            e.isSync = r.total == 1 && r.data[0] >= 0xF8;
            if (r.port > 0) e.text = "[App->COM] P" + std::to_string(r.port) + ": ";
            else e.text = r.data[0] == 0xF0 ? "[COM->App] SysEx: " : "[COM->App] ";
            e.text += Hex(r.data, r.stored, r.total);
            if (r.port == 0 && r.data[0] == 0xF0) e.cmdName = "System Exclusive";
            else if (r.port == 0 && r.data[0] == 0xF5) e.cmdName = "(Port Select)";
            else e.cmdName = Logger::GetMidiCommandName(data);
            break;
        }
        return e;
    }

    void Store(LogEntry e) {
        {
            std::lock_guard<std::mutex> lock(g_fileMutex);
            if (g_logFile) {
                fprintf(g_logFile, "%s%s%s%s\n", e.timestamp.c_str(), e.text.c_str(), e.cmdName.empty() ? "" : " ", e.cmdName.c_str());
                fflush(g_logFile);
            }
        }
        const int idx = static_cast<int>(e.source);
        std::lock_guard<std::mutex> lock(g_logMutex);
        auto& log = e.isSync ? g_syncBySource[idx] : g_logBySource[idx];
        e.seqNum = ++g_logSeq;
        log.push_back(std::move(e));
        ++g_logVersion;
        if (static_cast<int>(log.size()) > g_maxLogLines) log.pop_front();
    }

    void LogThread() {
        SetThreadPriority(GetCurrentThread(), THREAD_PRIORITY_BELOW_NORMAL);
        for (;;) {
            const bool stopping = g_stop.load(); // read first, so nothing queued before Stop is lost
            for (;;) {
                Record& r = g_queue[g_readPos & (QUEUE_SIZE - 1)];
                if (r.turn.load(std::memory_order_acquire) != g_readPos + 1) break;
                LogEntry e = Format(r);
                r.turn.store(g_readPos + QUEUE_SIZE, std::memory_order_release);
                ++g_readPos;
                Store(std::move(e));
            }
            if (const unsigned skipped = g_skipped.exchange(0)) {
                Logger::AddLog(LogSourceType::APP_INFO, std::to_string(skipped) + " log lines skipped. The MIDI data itself was sent.");
                continue;
            }
            if (stopping) return;
            WaitForSingleObject(g_wake, INFINITE);
        }
    }
}

void Logger::Start() {
    if (!g_thread.joinable()) g_thread = std::thread(LogThread);
}

void Logger::Stop() {
    g_stop.store(true);
    SetEvent(g_wake);
    if (g_thread.joinable()) g_thread.join();
}

void Logger::OpenLogFile(const std::string& path) {
    std::lock_guard<std::mutex> lock(g_fileMutex);
    if (g_logFile) fclose(g_logFile);
    g_logFile = _fsopen(path.c_str(), "a", _SH_DENYWR);
}

void Logger::AddLog(LogSourceType source, std::string_view msg) {
    Push(source, RecordKind::Text, 0, msg.data(), msg.size(), sizeof(Record::data));
}

// Long messages (bulk dumps) are cut after MAX_HEX_BYTES so one message can't
// put hundreds of KB in the log.
void Logger::LogMidi(LogSourceType source, int portIdx, std::span<const uint8_t> data) {
    if (!data.empty()) Push(source, RecordKind::Midi, portIdx, data.data(), data.size(), MAX_HEX_BYTES);
}

void Logger::LogPortSelect(int portIdx) {
    const uint8_t port = static_cast<uint8_t>(portIdx);
    Push(LogSourceType::APP_INFO, RecordKind::PortSelect, portIdx, &port, 1, 1);
}

void Logger::ClearLogs() {
    std::lock_guard<std::mutex> lock(g_logMutex);
    for (int i = 0; i < LOG_SOURCE_COUNT; ++i) {
        g_logBySource[i].clear();
        g_syncBySource[i].clear();
    }
    ++g_logVersion;
}

size_t Logger::GetLogVersion() {
    std::lock_guard<std::mutex> lock(g_logMutex);
    return g_logVersion;
}

void Logger::SetMaxLogLines(int maxLines) {
    std::lock_guard<std::mutex> lock(g_logMutex);
    g_maxLogLines = std::clamp(maxLines, 100, 5000);
}

int Logger::GetMaxLogLines() {
    std::lock_guard<std::mutex> lock(g_logMutex);
    return g_maxLogLines;
}

static bool SourceShown(LogSourceType source, const FilterState& filter) {
    switch (source) {
        case LogSourceType::APP_INFO:    return filter.sys;
        case LogSourceType::COM_IN:      return filter.in_;
        case LogSourceType::COM_IN_SYNC: return filter.in_ && !filter.sync;
        default: return filter.out[static_cast<int>(source) - static_cast<int>(LogSourceType::APP_OUT_1)];
    }
}

bool Logger::Passes(const LogEntry& entry, const FilterState& filter) {
    return SourceShown(entry.source, filter) && !(filter.sync && entry.isSync);
}

std::vector<LogEntry> Logger::BuildSnapshot(const FilterState& filter) {
    std::lock_guard<std::mutex> lock(g_logMutex);
    std::vector<LogEntry> merged;
    for (int s = 0; s < LOG_SOURCE_COUNT; ++s) {
        if (!SourceShown(static_cast<LogSourceType>(s), filter)) continue;
        merged.insert(merged.end(), g_logBySource[s].begin(), g_logBySource[s].end());
        if (!filter.sync) merged.insert(merged.end(), g_syncBySource[s].begin(), g_syncBySource[s].end());
    }
    std::sort(merged.begin(), merged.end(), [](const LogEntry& a, const LogEntry& b) {
        return a.seqNum < b.seqNum;
    });
    return merged;
}

std::string Logger::BytesToHex(std::span<const uint8_t> data) {
    return Hex(data.data(), (std::min)(data.size(), MAX_HEX_BYTES), data.size());
}

std::string Logger::GetMidiCommandName(std::span<const uint8_t> data) {
    if (data.empty()) return "";
    uint8_t st = data[0];
    if (st >= 0xF8) {
        switch (st) {
            case 0xF8: return "(Clock)";
            case 0xFA: return "(Start)";
            case 0xFB: return "(Continue)";
            case 0xFC: return "(Stop)";
            case 0xFE: return "(Active Sensing)";
            case 0xFF: return "(Reset)";
            default: return "(Realtime)";
        }
    }
    uint8_t cmd = st & 0xF0;
    switch (cmd) {
        case 0x80: return "(Note Off)";
        case 0x90: return (data.size() > 2 && data[2] == 0) ? "(Note Off)" : "(Note On)";
        case 0xA0: return "(Poly Aftertouch)";
        case 0xB0: {
            if (data.size() < 2) return "(CC)";
            uint8_t cc = data[1];
            switch (cc) {
                case 0:   return "(Bank Select MSB)";
                case 32:  return "(Bank Select LSB)";
                case 1:   return "(Modulation)";
                case 7:   return "(Volume)";
                case 10:  return "(Pan)";
                case 11:  return "(Expression)";
                case 64:  return "(Sustain)";
                case 120: return "(All Sound Off)";
                case 121: return "(Reset All CC)";
                case 123: return "(All Notes Off)";
                default:  return "(CC " + std::to_string(cc) + ")";
            }
        }
        case 0xC0: return "(Program Change)";
        case 0xD0: return "(Channel Aftertouch)";
        case 0xE0: return "(Pitch Bend)";
        case 0xF0: {
            if (st == 0xF0) {
                // Check common SysEx
                if (data.size() >= 6 && data[1] == 0x7E && data[3] == 0x09 && data[4] == 0x01) return "(GM System On)";
                if (data.size() >= 9 && data[1] == 0x43 && data[3] == 0x4C && data[6] == 0x7E) return "(XG System On)";
                if (data.size() >= 9 && data[1] == 0x43 && data[3] == 0x4C && data[6] == 0x7D) return "(XG All Parameter Reset)";
                return "(SysEx)";
            }
            return "";
        }
    }
    return "";
}
