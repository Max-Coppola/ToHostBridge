cmake_minimum_required(VERSION 3.15)
project(ToHostBridge VERSION 2.1.0 LANGUAGES CXX)

set(CMAKE_CXX_STANDARD 20)
set(CMAKE_CXX_STANDARD_REQUIRED True)

# Statically link MSVC runtime (/MT instead of /MD) to avoid dynamic dependency on win-8 only MSVCP140.dll
set(CMAKE_MSVC_RUNTIME_LIBRARY "MultiThreaded$<$<CONFIG:Debug>:Debug>")

# Keep the build folder path out of the exe
add_compile_definitions(WINRT_NO_SOURCE_LOCATION)
add_link_options(/PDBALTPATH:%_PDB%)

# x64: Windows MIDI Services + WinMM backends, Windows 10/11.
# x86: WinMM backends only (sbvmidi or the user's own cable), Windows Vista SP2 and later.
if(CMAKE_SIZEOF_VOID_P EQUAL 8)
    set(TOHOST_DEFAULT_WMS ON)
else()
    set(TOHOST_DEFAULT_WMS OFF)
endif()
option(TOHOST_WMS "Build the Windows MIDI Services backend (x64 only)" ${TOHOST_DEFAULT_WMS})

# Delay-load WinRT APISets so the x86 build still starts on Windows Vista and 7 (WinMM is always present).
set(CMAKE_EXE_LINKER_FLAGS "${CMAKE_EXE_LINKER_FLAGS} delayimp.lib /DELAYLOAD:api-ms-win-core-winrt-l1-1-0.dll /DELAYLOAD:api-ms-win-core-winrt-error-l1-1-1.dll /DELAYLOAD:api-ms-win-core-winrt-error-l1-1-0.dll")

if(TOHOST_WMS)
    add_compile_definitions(WINVER=0x0A00 _WIN32_WINNT=0x0A00 TOHOST_HAS_WMS=1)
else()
    add_compile_definitions(WINVER=0x0600 _WIN32_WINNT=0x0600 TOHOST_HAS_WMS=0)
endif()

include(FetchContent)
FetchContent_Declare(
    imgui
    URL https://github.com/ocornut/imgui/archive/refs/tags/v1.91.8.zip
)
FetchContent_MakeAvailable(imgui)

set(IMGUI_SRCS
    ${imgui_SOURCE_DIR}/imgui.cpp
    ${imgui_SOURCE_DIR}/imgui_draw.cpp
    ${imgui_SOURCE_DIR}/imgui_tables.cpp
    ${imgui_SOURCE_DIR}/imgui_widgets.cpp
    ${imgui_SOURCE_DIR}/backends/imgui_impl_win32.cpp
    ${imgui_SOURCE_DIR}/backends/imgui_impl_dx11.cpp
)

set(APP_SRCS
    main.cpp
    AppConfig.h AppConfig.cpp
    Logger.h Logger.cpp
    MidiEngine.h MidiEngine.cpp
    SerialPort.h SerialPort.cpp
    TextRender.h TextRender.cpp
    VirtualMidi.h
    WinMmMidiPort.h WinMmMidiPort.cpp
    resources.rc
)
if(TOHOST_WMS)
    list(APPEND APP_SRCS WmsMidiPort.h WmsMidiPort.cpp)
endif()

if(CMAKE_SIZEOF_VOID_P EQUAL 4)
    # Functions Windows Vista and 7 lack
    enable_language(ASM_MASM)
    set(CMAKE_ASM_MASM_FLAGS "${CMAKE_ASM_MASM_FLAGS} /safeseh")
    list(APPEND APP_SRCS VistaCompat.cpp VistaCompatImports.asm)
endif()

add_executable(ToHostBridge WIN32 ${APP_SRCS} ${IMGUI_SRCS})

# C++/WinRT headers are generated from the Windows SDK (and, for x64, the
# Windows.Devices.Midi2 winmd) with the cppwinrt.exe in packages/, so every
# header comes from the same cppwinrt version. Run setup.ps1 once to get packages/.
set(CPPWINRT_EXE "${CMAKE_CURRENT_SOURCE_DIR}/packages/Microsoft.Windows.CppWinRT.2.0.240405.15/bin/cppwinrt.exe")
if(NOT EXISTS "${CPPWINRT_EXE}")
    message(FATAL_ERROR "cppwinrt.exe not found in packages/. Run setup.ps1 first.")
endif()
set(WINRT_INPUTS -input ${CMAKE_VS_WINDOWS_TARGET_PLATFORM_VERSION})

if(TOHOST_WMS)
    # Windows MIDI Services (Windows.Devices.Midi2) from the NuGet package in packages/.
    set(MIDI2_VERSION "0.99.92-preview.11")
    set(MIDI2_PKG "${CMAKE_CURRENT_SOURCE_DIR}/packages/Windows.Devices.Midi2.${MIDI2_VERSION}")
    if(NOT EXISTS "${MIDI2_PKG}/ref/native/Windows.Devices.Midi2.winmd")
        message(FATAL_ERROR "Windows.Devices.Midi2 ${MIDI2_VERSION} not found in packages/. "
            "Run setup.ps1, or configure with -DTOHOST_WMS=OFF.")
    endif()
    list(APPEND WINRT_INPUTS -input "${MIDI2_PKG}/ref/native/Windows.Devices.Midi2.winmd")
endif()

# Regenerate when the inputs change (SDK version, MIDI2_VERSION), not only when missing
set(WINRT_GEN "${CMAKE_BINARY_DIR}/winrt-gen")
set(WINRT_STAMP "${WINRT_GEN}/inputs.txt")
string(REPLACE ";" " " WINRT_INPUTS_TEXT "${WINRT_INPUTS}")
set(WINRT_OLD_INPUTS "")
if(EXISTS "${WINRT_STAMP}")
    file(READ "${WINRT_STAMP}" WINRT_OLD_INPUTS)
endif()
if(NOT WINRT_OLD_INPUTS STREQUAL WINRT_INPUTS_TEXT)
    message(STATUS "Generating C++/WinRT headers")
    file(REMOVE_RECURSE "${WINRT_GEN}")
    execute_process(
        COMMAND "${CPPWINRT_EXE}" ${WINRT_INPUTS} -output "${WINRT_GEN}"
        RESULT_VARIABLE CPPWINRT_RESULT)
    if(NOT CPPWINRT_RESULT EQUAL 0)
        message(FATAL_ERROR "cppwinrt.exe failed (${CPPWINRT_RESULT})")
    endif()
    file(WRITE "${WINRT_STAMP}" "${WINRT_INPUTS_TEXT}")
endif()
target_include_directories(ToHostBridge PRIVATE ${WINRT_GEN})

if(TOHOST_WMS)
    # Fallback copy of the API for PCs where Windows does not have it yet
    add_custom_command(TARGET ToHostBridge POST_BUILD
        COMMAND ${CMAKE_COMMAND} -E copy_if_different
            "${MIDI2_PKG}/runtimes/win-x64/native/Windows.Devices.Midi2.dll"
            "${MIDI2_PKG}/runtimes/win-x64/native/Windows.Devices.Midi2.pri"
            "$<TARGET_FILE_DIR:ToHostBridge>")

    # Loopback test for the WMS backend (not built by default)
    add_executable(wms_loopback_test EXCLUDE_FROM_ALL
        tests/wms_loopback_test.cpp WmsMidiPort.cpp WinMmMidiPort.cpp)
    target_include_directories(wms_loopback_test PRIVATE ${WINRT_GEN})
    target_link_libraries(wms_loopback_test PRIVATE winmm runtimeobject)
    add_custom_command(TARGET wms_loopback_test POST_BUILD
        COMMAND ${CMAKE_COMMAND} -E copy_if_different
            "${MIDI2_PKG}/runtimes/win-x64/native/Windows.Devices.Midi2.dll"
            "${MIDI2_PKG}/runtimes/win-x64/native/Windows.Devices.Midi2.pri"
            "$<TARGET_FILE_DIR:wms_loopback_test>")
endif()

target_include_directories(ToHostBridge PRIVATE
    ${imgui_SOURCE_DIR}
    ${imgui_SOURCE_DIR}/backends
)

target_link_libraries(ToHostBridge
    PRIVATE winmm
    PRIVATE d3dcompiler
    PRIVATE shell32
    PRIVATE advapi32
    PRIVATE runtimeobject
)
