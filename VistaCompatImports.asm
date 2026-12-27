; Import table entries for VistaCompat.cpp. The linker takes these instead of the ones in
; kernel32.lib, so the exe does not import the functions. C++ cannot declare these names.
.686
.model flat
option casemap:none

extern _Compat_GetSystemTimePreciseAsFileTime@4:proc
extern _Compat_TryAcquireSRWLockExclusive@4:proc
public __imp__GetSystemTimePreciseAsFileTime@4
public __imp__TryAcquireSRWLockExclusive@4

.const
__imp__GetSystemTimePreciseAsFileTime@4 dd _Compat_GetSystemTimePreciseAsFileTime@4
__imp__TryAcquireSRWLockExclusive@4     dd _Compat_TryAcquireSRWLockExclusive@4

end
