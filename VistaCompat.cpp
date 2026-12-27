// Windows functions that Vista (and for the first one, Windows 7) does not have, but that
// the C++ standard library and C++/WinRT import directly. An exe with such an import does
// not start at all. x86 build only; VistaCompatImports.asm points the imports here.
// Each one uses the real function when Windows has it.
//
// Deliberately without <windows.h>, which declares CoGetApartmentType as a DLL import.
extern "C" {
    __declspec(dllimport) void* __stdcall GetModuleHandleA(const char* name);
    __declspec(dllimport) void* __stdcall GetProcAddress(void* module, const char* name);
    __declspec(dllimport) void __stdcall GetSystemTimeAsFileTime(void* fileTime);
    long __cdecl _InterlockedCompareExchange(long volatile* target, long value, long expected);
}
#pragma intrinsic(_InterlockedCompareExchange)

template <typename Fn>
static Fn Find(const char* module, const char* name) {
    void* handle = GetModuleHandleA(module);
    return handle ? reinterpret_cast<Fn>(GetProcAddress(handle, name)) : nullptr;
}

// Windows 8. The older function is less precise (about 16 ms); only the wall clock uses it.
extern "C" void __stdcall Compat_GetSystemTimePreciseAsFileTime(void* fileTime) {
    using Fn = void(__stdcall*)(void*);
    if (Fn real = Find<Fn>("kernel32.dll", "GetSystemTimePreciseAsFileTime")) real(fileTime);
    else GetSystemTimeAsFileTime(fileTime);
}

// Windows 7. An unlocked SRWLOCK is 0 and bit 0 means locked, on Vista as well.
extern "C" unsigned char __stdcall Compat_TryAcquireSRWLockExclusive(void* lock) {
    using Fn = unsigned char(__stdcall*)(void*);
    if (Fn real = Find<Fn>("kernel32.dll", "TryAcquireSRWLockExclusive")) return real(lock);
    return _InterlockedCompareExchange(static_cast<long volatile*>(lock), 1, 0) == 0;
}

// Windows 7. C++/WinRT calls it, which the app only uses on Windows 10 and later.
extern "C" long __stdcall CoGetApartmentType(int* type, int* qualifier) {
    using Fn = long(__stdcall*)(int*, int*);
    if (Fn real = Find<Fn>("ole32.dll", "CoGetApartmentType")) return real(type, qualifier);
    return static_cast<long>(0x800401F0); // CO_E_NOTINITIALIZED
}
