//==============================================================================
//  File         AxCADCrt.cpp
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      The few C runtime pieces the compiler itself expects
//
//  Description  The control is linked without the C runtime and without ATL (/NODEFAULTLIB). The
//               compiler still emits calls to memset, memcpy, memmove and memcmp, uses _fltused
//               when floating point appears, and needs _purecall for abstract classes and operator
//               new/delete for C++ allocation. They are supplied here, on top of the process heap.
//
//  Used by      The linker (every other source file)
//  Notes        #pragma function forces real calls, and optimisation is switched off around the
//               four routines so the compiler cannot turn these loops into calls to themselves.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
// The few C runtime pieces the compiler itself expects. The control is linked
// without the CRT (and without ATL), so these come from here instead.
#include <windows.h>

extern "C"
{
    // Tells the linker floating point is used (normally defined by the CRT).
    int _fltused = 0;

// Plain byte loops. Optimisation is off here so the compiler does not recognise the loop and
// replace it with a call to the function being defined.
#pragma optimize("", off)
#pragma function(memset, memcpy, memcmp, memmove)

    // memset: fill with a byte value.
    void* __cdecl memset(void* pDst, int nVal, size_t nCount)
    {
        unsigned char* p = (unsigned char*)pDst;
        while (nCount--)
            *p++ = (unsigned char)nVal;
        return pDst;
    }

    // memcpy: copy forward (the ranges must not overlap).
    void* __cdecl memcpy(void* pDst, const void* pSrc, size_t nCount)
    {
        unsigned char* d = (unsigned char*)pDst;
        const unsigned char* s = (const unsigned char*)pSrc;
        while (nCount--)
            *d++ = *s++;
        return pDst;
    }

    // memmove: copy that is safe for overlapping ranges - forward when the destination is below the
    // source, backward otherwise.
    void* __cdecl memmove(void* pDst, const void* pSrc, size_t nCount)
    {
        unsigned char* d = (unsigned char*)pDst;
        const unsigned char* s = (const unsigned char*)pSrc;
        if (d == s || !nCount)
            return pDst;
        if (d < s || d >= s + nCount)
        {
            while (nCount--)
                *d++ = *s++;
        }
        else
        {
            d += nCount;
            s += nCount;
            while (nCount--)
                *--d = *--s;
        }
        return pDst;
    }

    // memcmp: byte-wise compare, returns -1, 0 or 1.
    int __cdecl memcmp(const void* pA, const void* pB, size_t nCount)
    {
        const unsigned char* a = (const unsigned char*)pA;
        const unsigned char* b = (const unsigned char*)pB;
        while (nCount--)
        {
            if (*a != *b)
                return *a < *b ? -1 : 1;
            a++;
            b++;
        }
        return 0;
    }
#pragma optimize("", on)

    // Referenced by the vtables of abstract interface classes.
    int __cdecl _purecall(void)
    {
        return 0;
    }
}

// new, new[], delete and delete[] on the process heap. A request for 0 bytes is rounded up to 1.
void* __cdecl operator new(size_t nSize)
{
    return HeapAlloc(GetProcessHeap(), 0, nSize ? nSize : 1);
}

// (the array forms are the same as the plain ones)
void* __cdecl operator new[](size_t nSize)
{
    return HeapAlloc(GetProcessHeap(), 0, nSize ? nSize : 1);
}

void __cdecl operator delete(void* p)
{
    if (p)
        HeapFree(GetProcessHeap(), 0, p);
}

// (sized delete: the size is not needed, the heap knows it)
void __cdecl operator delete(void* p, size_t)
{
    if (p)
        HeapFree(GetProcessHeap(), 0, p);
}

void __cdecl operator delete[](void* p)
{
    if (p)
        HeapFree(GetProcessHeap(), 0, p);
}

void __cdecl operator delete[](void* p, size_t)
{
    if (p)
        HeapFree(GetProcessHeap(), 0, p);
}
