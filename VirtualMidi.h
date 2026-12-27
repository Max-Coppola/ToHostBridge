#pragma once
#include <span>
#include <string>
#include <functional>
#include <cstdint>

using MidiRxCallback  = std::function<void(std::span<const uint8_t>)>;
using MidiLogCallback = std::function<void(const std::string&)>;

// Which virtual MIDI cable the app talks to. Stored in settings.ini as an int
// and written by the installer to HKCU\Software\MaxCoppola\ToHostBridge\MidiBackend.
enum class MidiBackend : int {
    Auto    = 0, // Windows MIDI Services if present, otherwise sbvmidi
    Wms     = 1, // Windows MIDI Services virtual devices (x64 / Windows 11 only)
    Sbvmidi = 2, // sbvmidi ports found by name through WinMM
    Custom  = 3  // any WinMM ports the user picks
};

const char* MidiBackendName(MidiBackend b);

// One end of a virtual cable as seen by the bridge.
// "DAW out" ports (CBX Out n) only deliver data through the rx callback;
// the "DAW in" port (CBX In) is written to with Send().
class IVirtualMidiPort {
public:
    virtual ~IVirtualMidiPort() = default;
    virtual bool IsOpen() const = 0;
    virtual bool Send(std::span<const uint8_t> /*data*/) { return false; }
    virtual void Close() = 0;
    virtual std::string GetName() const = 0;
};

// True when this build contains the Windows MIDI Services backend and this version of
// Windows can run it. Otherwise the app must not offer it.
bool HasWmsBackend();
