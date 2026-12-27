#pragma once
// Windows MIDI Services backend (x64 builds only, TOHOST_HAS_WMS=1).
// The app creates its own virtual devices, so no third-party cable is needed.
#include <memory>
#include <string>
#include <vector>
#include "VirtualMidi.h"

namespace WmsBackend {
    // Windows 11 25H2 or later. Older versions cannot install it.
    bool IsSupportedByWindows();

    // Starts the Windows MIDI Service and opens a session. Blocking, and can
    // take a long time on a cold service, so call it from a worker thread.
    bool Initialize(std::string& error);
    bool IsInitialized();

    // Registers devices ahead of time so Windows finishes PnP while the UI loads.
    // Connect then only has to open the endpoint connections. Returns false if
    // any device could not be created. Can block on a stuck service.
    bool PreRegister(const std::vector<std::string>& dawOutNames, const std::string& dawInName, MidiLogCallback logCb = nullptr);
    // Removes pre-registered devices that Connect did not use (e.g. after a rename).
    void ReleaseUnusedPreRegistrations();
    // For exit: releases them and stops a PreRegister that is still running.
    void Shutdown();

    // Port the DAW sends to (we receive through rxCb).
    std::shared_ptr<IVirtualMidiPort> OpenDawOutPort(const std::string& name, MidiRxCallback rxCb, MidiLogCallback logCb);
    // Port the DAW reads from (we write with Send).
    std::shared_ptr<IVirtualMidiPort> OpenDawInPort(const std::string& name, MidiLogCallback logCb);
}
