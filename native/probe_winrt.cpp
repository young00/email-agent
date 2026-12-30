// Syntax-only check for a toolchain with standard C++20 coroutine support.
#if !defined(_MSVC_LANG) || _MSVC_LANG < 202002L
#error C++20 mode is unavailable
#endif
#include <winrt/Windows.Foundation.h>
