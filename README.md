# ToHost Bridge
Connects Yamaha synths with a TO HOST serial port to Windows. Roland synths with a COMPUTER serial port can work too.

## What it does
Yamaha's CBX serial drivers were written for 16-bit and 32-bit Windows and don't work on 64-bit systems. ToHost Bridge does their job: it gives your DAW virtual MIDI ports and sends them to the synth through a COM port at 38,400 baud.

It works with single-port and multi-port Yamaha hardware:
* MU series: MU2000, MU1000, MU128, MU100, MU90, MU80, MU50, MU15, MU10, MU5
* QY series: QY100, QY70
* CS and AN series: CS6x, CS6R, CS2x, CS1x, AN1x
* S and VL series: S90, S80, S30, VL70-m
* Keyboards and modules: CBX-K1, CBX-K2, and TO HOST equipped Clavinova or PSR models
* Any Yamaha synth with a TO HOST port

### Roland synths
Some Roland synths have the same kind of mini-DIN port, called COMPUTER or SERIAL.
* Tested: SC-88VL, with all 32 parts
* Should work, but not tested: SC-88, SC-88 Pro, SC-8820, SC-8850, SC-55mkII, JV-1010, XP-10, PMA-5

If you try one of these, please open an issue and say whether it works.

## Interface
These pictures show a Yamaha CS1x on COM4.

**Connection:** choose the COM port, turn on the MIDI ports you need and click Connect.

![Connection tab](docs/assets/Connection%20tab.png)

**Debug View:** every MIDI message going to and from the synth, with a color for each port. You can filter, pause and copy it.

![Debug View tab](docs/assets/Debug%20tab.png)

**Settings:** startup, reconnecting, the virtual MIDI cable and the log colors.

![Settings tab](docs/assets/Settings%20tab.png)

## Features
* Up to 7 virtual output ports (112 channels) and 1 input port
* SysEx support for bulk dumps, parameter edits, and XG voice editors
* Can reconnect when the COM port comes back
* Can minimize to the system tray
* Shows the MIDI traffic live, in hex
* Panic, XG Reset and GS Reset buttons
* Detects the synth model. Most Roland synths only show as "Roland GS synth".
* Dark and light mode
* Works with Windows MIDI Services, sbvmidi, or a virtual MIDI cable you already use
* 64-bit build for Windows 10 and 11, 32-bit build for Windows 7 and later. The 32-bit build should also work on Windows Vista SP2 with the KB971644 update (DirectX 11), but it was only tested on 32-bit Windows 7. On Vista you need your own virtual MIDI cable, because sbvmidi starts at Windows 7.

## Hardware setup
Connect your PC to the synthesizer TO HOST (Yamaha) or COMPUTER (Roland) mini-DIN 8-pin port using a USB serial adapter (FTDI recommended) or a standard RS-232 serial cable.

<img src="docs/assets/usb-cable.png" width="320" alt="USB to 8-pin mini-DIN serial cable, with the pin numbers of the plug">

Example of a USB to mini-DIN cable. Buy one made for Yamaha TO HOST or Roland COMPUTER ports: cables with the same plug are also sold for other devices and can be wired differently.

Set the switch on the back of your synthesizer to `PC-2` (38.4 kbps).

Serial port parameters:
* Baud rate: 38400
* Data bits: 8
* Parity: None
* Stop bits: 1
* Flow control: None

Tip: In Windows Device Manager, open your USB serial adapter properties, go to Port Settings -> Advanced, and set the Latency Timer to 1 ms.

## Getting started
1. Run the installer. On the "Virtual MIDI cable" page, choose where the virtual MIDI ports come from. It only lists what works on your version of Windows:
   * Windows MIDI Services: built into Windows 11 25H2 and later, so you don't install anything else. 64-bit build only.
   * [sbvmidi](https://springbeats.com/sbvmidi/): a free driver by Springbeats for Windows 7 and later. The installer includes Springbeats' own setup and opens it after ToHost Bridge is installed. It needs administrator rights. Its ports have fixed names: `Springbeats vMIDI1` to `vMIDI7` are Out 1 to 7, and `vMIDI8` is In. If your DAW sends more than about 240 bytes of SysEx in one go, sbvmidi can lose part of it (seen on Windows 11 with sbvmidi 1.0.2). If your SysEx program has a buffer size and a delay setting, 128 bytes and 40 ms work. Otherwise use Windows MIDI Services for large dumps to the synth. Recording dumps from the synth works.
   * Your own cable: pick its ports in Settings after setup.
2. Launch `ToHostBridge.exe`.
3. Choose your COM port, turn on the MIDI ports you need and click Connect.
4. In your DAW, use `CBX Out 1` and up to play the synth, and `CBX In` to record from it. With sbvmidi, use the Springbeats ports instead.

You can switch cables later in Settings. Keep ToHost Bridge open while you play; it can sit in the system tray.

If something doesn't connect, start the app with `--log-file thb.log` and check the log.

## Port routing
Yamaha:
* CBX Out 1: Parts 1-16
* CBX Out 2: Parts 17-32
* CBX Out 3: Parts 33-48
* CBX Out 4: Parts 49-64
* CBX Out 5: Parts 65-80 / Hardware MIDI OUT
* CBX Out 6 and 7: extra ports, mostly for PLG plug-in boards. A normal MU does not use them.

Roland:
* CBX Out 1: Part group A (A01-A16)
* CBX Out 2: Part group B (B01-B16), on 32-part synths such as the SC-88VL
* CBX Out 3 and 4: Part groups C and D, SC-8850 only (not tested)
* On a synth with 16 parts, only use CBX Out 1.

CBX In goes from the synth to your DAW on both.

## License
MIT License. Created by Maxime Coppola.

## Credits
[sbvmidi](https://springbeats.com/sbvmidi/) is made by [Springbeats](https://springbeats.com/), who kindly allowed ToHost Bridge to include its installer. sbvmidi is free and open source under the GNU GPL v2 or later, or the GNU AGPL v3. Its [source code](https://bitbucket.org/springbeats/sbvmidi) is on Bitbucket.
