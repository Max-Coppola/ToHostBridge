// Console test for the Windows MIDI Services backend.
// Opens one "Out" and one "In" port through WmsBackend (as the bridge does on
// Connect), then plays the DAW's part over WinMM and checks that note and SysEx
// data arrive unchanged in both directions. No COM port or synth needed.
//
//   cmake --build build-x64 --config Release --target wms_loopback_test
//   build-x64\Release\wms_loopback_test.exe
#include <windows.h>
#include <cstdio>
#include <atomic>
#include <mutex>
#include <thread>
#include <chrono>
#include <vector>
#include <string>
#include "../WmsMidiPort.h"
#include "../WinMmMidiPort.h"

namespace {
    std::mutex g_mutex;
    std::vector<std::vector<uint8_t>> g_fromDaw, g_toDaw;

    void Log(const std::string& s) { printf("  log: %s\n", s.c_str()); }

    std::string Hex(const std::vector<uint8_t>& v) {
        std::string s;
        char b[4];
        for (uint8_t x : v) { snprintf(b, sizeof(b), "%02X ", x); s += b; }
        return s;
    }

    int FindIn(const std::string& part) {
        auto names = ListMidiInDevices();
        for (size_t i = 0; i < names.size(); ++i) if (names[i].find(part) != std::string::npos) return static_cast<int>(i);
        return -1;
    }
    int FindOut(const std::string& part) {
        auto names = ListMidiOutDevices();
        for (size_t i = 0; i < names.size(); ++i) if (names[i].find(part) != std::string::npos) return static_cast<int>(i);
        return -1;
    }

    bool WaitFor(std::vector<std::vector<uint8_t>>& list, size_t count, int ms) {
        for (int t = 0; t < ms; t += 20) {
            { std::lock_guard<std::mutex> lk(g_mutex); if (list.size() >= count) return true; }
            std::this_thread::sleep_for(std::chrono::milliseconds(20));
        }
        return false;
    }

    bool Check(const char* what, const std::vector<std::vector<uint8_t>>& got, const std::vector<std::vector<uint8_t>>& want) {
        bool ok = got == want;
        printf("%s %s\n", ok ? "PASS" : "FAIL", what);
        if (!ok) {
            for (auto& w : want) printf("   want %s\n", Hex(w).c_str());
            for (auto& g : got)  printf("   got  %s\n", Hex(g).c_str());
        }
        return ok;
    }
}

int main() {
    setvbuf(stdout, nullptr, _IONBF, 0);
    std::string err;
    if (!WmsBackend::Initialize(err)) {
        printf("FAIL Windows MIDI Services init: %s\n", err.c_str());
        return 1;
    }
    printf("PASS Windows MIDI Services init\n");

    auto out1 = WmsBackend::OpenDawOutPort("THB Test Out 1", [](std::span<const uint8_t> d) {
        std::lock_guard<std::mutex> lk(g_mutex);
        g_fromDaw.emplace_back(d.begin(), d.end());
    }, Log);
    auto in = WmsBackend::OpenDawInPort("THB Test In", Log);
    if (!out1 || !in) {
        printf("FAIL could not open virtual ports\n");
        return 1;
    }
    printf("PASS opened '%s' and '%s'\n", out1->GetName().c_str(), in->GetName().c_str());

    // Wait for the WinMM (MIDI 1.0) side of the endpoints to appear
    int dawOutId = -1, dawInId = -1;
    for (int t = 0; t < 100 && (dawOutId < 0 || dawInId < 0); ++t) {
        dawOutId = FindOut("THB Test Out 1");
        dawInId = FindIn("THB Test In");
        std::this_thread::sleep_for(std::chrono::milliseconds(100));
    }
    printf("WinMM inputs : ");  for (auto& n : ListMidiInDevices())  printf("[%s] ", n.c_str()); printf("\n");
    printf("WinMM outputs: ");  for (auto& n : ListMidiOutDevices()) printf("[%s] ", n.c_str()); printf("\n");
    if (dawOutId < 0 || dawInId < 0) {
        printf("FAIL ports not visible to WinMM apps\n");
        return 1;
    }
    printf("PASS ports visible to WinMM apps\n");

    const std::vector<uint8_t> noteOn  = { 0x91, 0x3C, 0x64 };
    const std::vector<uint8_t> program = { 0xC2, 0x05 };
    std::vector<uint8_t> sysex = { 0xF0, 0x43, 0x10, 0x4C };
    for (int i = 0; i < 40; ++i) sysex.push_back(static_cast<uint8_t>(i));
    sysex.push_back(0xF7);

    bool ok = true;

    // DAW -> bridge
    {
        WinMmMidiOut daw(dawOutId, "daw", Log);
        daw.Send(noteOn);
        daw.Send(program);
        daw.Send(sysex);
        WaitFor(g_fromDaw, 3, 3000);
        std::lock_guard<std::mutex> lk(g_mutex);
        ok &= Check("DAW -> bridge (note, program, 45-byte SysEx)", g_fromDaw, { noteOn, program, sysex });
    }

    // bridge -> DAW
    {
        WinMmMidiIn daw(dawInId, "daw", [](std::span<const uint8_t> d) {
            std::lock_guard<std::mutex> lk(g_mutex);
            g_toDaw.emplace_back(d.begin(), d.end());
        }, Log);
        std::this_thread::sleep_for(std::chrono::milliseconds(200));
        in->Send(noteOn);
        in->Send(program);
        in->Send(sysex);
        WaitFor(g_toDaw, 3, 3000);
        std::lock_guard<std::mutex> lk(g_mutex);
        ok &= Check("bridge -> DAW (note, program, 45-byte SysEx)", g_toDaw, { noteOn, program, sysex });
    }

    out1->Close();
    in->Close();
    std::this_thread::sleep_for(std::chrono::milliseconds(500));
    bool gone = FindOut("THB Test Out 1") < 0 && FindIn("THB Test In") < 0;
    printf("%s ports removed after Close\n", gone ? "PASS" : "FAIL");
    ok &= gone;

    printf(ok ? "\nALL PASSED\n" : "\nSOME TESTS FAILED\n");
    return ok ? 0 : 1;
}
