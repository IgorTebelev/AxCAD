//==============================================================================
//  File         AxCADSnap.cpp
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      SnapSelf(): manual import-table fixup and TLS callbacks for an EXE-shaped module
//
//  Description  The OS loader does not resolve imports or run TLS callbacks when a non-DLL image
//               is loaded with LoadLibrary. SnapSelf() does both by hand, before any other code of
//               the module runs, so the same binary can be used as an in-proc COM server.
//
//               The difficulty is that our own imports are unusable until fixed, so the three
//               functions needed to fix them (LoadLibraryA, GetProcAddress, VirtualProtect) are
//               found without any import: walk the PEB loader list to kernel32 and read its export
//               table.
//
//  Used by      AxCADCom.cpp, AxCADReg.cpp
//  Depends on   AxCAD.h (__ImageBase), AxCADSnap.h
//  Threading    Guarded by an interlocked flag; the work is done once per process.
//  Notes        No CRT and no imports may be used in the code that runs before the fixup. The PEB
//               and loader structure offsets differ for 32-bit and 64-bit, hence the #ifdef _WIN64
//               blocks. Ported from the AxWithSystem ResolveImage.cpp mechanism; McpSnap.cpp in
//               Mcp2Com is its twin.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
#include "AxCAD.h"
#include "AxCADSnap.h"
#include <intrin.h>

// The three kernel32 functions needed to repair the import table.
struct Resolver
{
    HMODULE (WINAPI* pLoadLibraryA)(LPCSTR);
    FARPROC (WINAPI* pGetProcAddress)(HMODULE, LPCSTR);
    BOOL (WINAPI* pVirtualProtect)(LPVOID, SIZE_T, DWORD, PDWORD);
};

// Filled in by FindResolver().
static Resolver g_res;

// Names to look for in kernel32's export table, in the same order as the Resolver fields.
static const char* kNeed[] =
{
    "LoadLibraryA",
    "GetProcAddress",
    "VirtualProtect",
};

// Matches "ker" case-insensitively at the start of a UTF-16 module name,
// which is enough to pick out kernel32.dll from the loader list without
// calling any string-compare import.
static int HasKern(PCWSTR lpcwstrName)
{
    return lpcwstrName
        && ((*(DWORD*)lpcwstrName | 0x00200020) == 0x0065006B)
        && ((*(DWORD*)(lpcwstrName + 2) | 0x00200020) == 0x006E0072);
}

// strcmp replacement (no CRT).
static int NameEq(const char* lpszA, const char* lpszB)
{
    while (*lpszA && *lpszA == *lpszB)
    {
        lpszA++;
        lpszB++;
    }
    return *lpszA == *lpszB;
}

// Walks a module's export table directly (no GetProcAddress available yet)
// looking for the three bootstrap functions.
static void WalkExports(BYTE* lpbBase, FARPROC* lpSlots)
{
    DWORD dwExpRva, dwExpSz, nCount, i, k;
    DWORD* lpdwNames;
    WORD* lpwOrds;
    DWORD* lpdwFns;
    BYTE* lpbExp;
    if (!lpbBase)
        return;
    // Export DataDirectory entry offset from the NT header: 0x78/0x7C for a
    // PE32 (32-bit) OptionalHeader, 0x88/0x8C for PE32+ (64-bit) -- the
    // ImageBase field and a few others widen in PE32+, shifting everything
    // after them by 16 bytes. A 32-bit process only ever maps 32-bit
    // modules (kernel32 included), so the compile-time bitness decides this,
    // not anything read at runtime.
#ifdef _WIN64
    dwExpRva = *(DWORD*)(lpbBase + *(DWORD*)(lpbBase + 0x3C) + 0x88);
    dwExpSz = *(DWORD*)(lpbBase + *(DWORD*)(lpbBase + 0x3C) + 0x8C);
#else
    dwExpRva = *(DWORD*)(lpbBase + *(DWORD*)(lpbBase + 0x3C) + 0x78);
    dwExpSz = *(DWORD*)(lpbBase + *(DWORD*)(lpbBase + 0x3C) + 0x7C);
#endif
    if (!dwExpRva || !dwExpSz)
        return;
    lpbExp = lpbBase + dwExpRva;
    nCount = *(DWORD*)(lpbExp + 24);
    lpdwNames = (DWORD*)(lpbBase + *(DWORD*)(lpbExp + 32));
    lpwOrds = (WORD*)(lpbBase + *(DWORD*)(lpbExp + 36));
    lpdwFns = (DWORD*)(lpbBase + *(DWORD*)(lpbExp + 28));
    for (i = 0; i < nCount; i++)
    {
        const char* lpszName = (const char*)(lpbBase + lpdwNames[i]);
        DWORD dwRva = lpdwFns[lpwOrds[i]];
        if (dwRva >= dwExpRva && dwRva < dwExpRva + dwExpSz)
            continue; // forwarder entry, not a real export
        for (k = 0; k < 3; k++)
        {
            if (lpSlots[k])
                continue;
            if (NameEq(lpszName, kNeed[k]))
                lpSlots[k] = (FARPROC)(lpbBase + dwRva);
        }
    }
}

// Finds LoadLibraryA / GetProcAddress / VirtualProtect in kernel32 by
// walking the current thread's PEB -> Ldr -> InMemoryOrderModuleList and
// matching module names by hand, since GetModuleHandle/GetProcAddress
// aren't safe to call yet (they're imports of THIS module).
static void FindResolver()
{
    BYTE* lpbLdr;
    LIST_ENTRY* lpHead;
    LIST_ENTRY* lpEntry;
    FARPROC* lpSlots;
    if (g_res.pLoadLibraryA && g_res.pGetProcAddress && g_res.pVirtualProtect)
        return;
    lpSlots = (FARPROC*)&g_res;
#ifdef _WIN64
    lpbLdr = *(BYTE**)((BYTE*)__readgsqword(0x60) + 0x18);
    lpHead = (LIST_ENTRY*)(lpbLdr + 0x10);
#else
    lpbLdr = *(BYTE**)((BYTE*)__readfsdword(0x30) + 0x0C);
    lpHead = (LIST_ENTRY*)(lpbLdr + 0x0C);
#endif
    for (lpEntry = lpHead->Flink; lpEntry != lpHead; lpEntry = lpEntry->Flink)
    {
#ifdef _WIN64
        if (HasKern(*(PWSTR*)((BYTE*)lpEntry + 0x60)))
            WalkExports(*(BYTE**)((BYTE*)lpEntry + 0x30), lpSlots);
#else
        if (HasKern(*(PWSTR*)((BYTE*)lpEntry + 0x30)))
            WalkExports(*(BYTE**)((BYTE*)lpEntry + 0x18), lpSlots);
#endif
        if (g_res.pLoadLibraryA && g_res.pGetProcAddress && g_res.pVirtualProtect)
            return;
    }
}

// Set to 1 by the first SnapSelf() call.
static volatile LONG g_lSnapped;

// Bounds check used before every RVA is dereferenced, so a damaged header cannot read
// outside the image.
static BOOL IsRangeInsideImage(DWORD dwRva, size_t cbSize, size_t cbImage)
{
    return (size_t)dwRva <= cbImage && cbSize <= (cbImage - (size_t)dwRva);
}

// Converts a pointer stored in the PE headers (an absolute address built for the preferred
// base) into a pointer inside the image as actually loaded.
static void* ResolveMappedPointer(BYTE* lpbImage, size_t cbImage, DWORD64 qwImageBase, DWORD64 qwAddr)
{
    DWORD64 qwStart = (DWORD64)lpbImage;
    DWORD64 qwEnd = qwStart + cbImage;
    if (qwAddr >= qwStart && qwAddr < qwEnd)
        return (void*)qwAddr;
    if (qwAddr >= qwImageBase)
    {
        DWORD64 qwRva = qwAddr - qwImageBase;
        if (qwRva < cbImage)
            return lpbImage + qwRva;
    }
    return NULL;
}

// Writes one import-table entry; the table is read-only after load, so the page protection
// is changed for the write and restored afterwards.
static BOOL WriteIatSlot(PIMAGE_THUNK_DATA pIat, ULONG_PTR pfn)
{
    DWORD dwOld;
    if (!g_res.pVirtualProtect(pIat, sizeof(*pIat), PAGE_READWRITE, &dwOld))
        return FALSE;
    pIat->u1.Function = pfn;
    g_res.pVirtualProtect(pIat, sizeof(*pIat), dwOld, &dwOld);
    return TRUE;
}

// Walks the import directory: for every imported DLL it loads the library and replaces each
// import address table slot with the real function address (by name or by ordinal).
static BOOL ResolveImports(BYTE* lpbImage, PIMAGE_NT_HEADERS pNt)
{
    FindResolver();
    if (!g_res.pLoadLibraryA || !g_res.pGetProcAddress || !g_res.pVirtualProtect)
        return FALSE;

    IMAGE_DATA_DIRECTORY dirImports = pNt->OptionalHeader.DataDirectory[IMAGE_DIRECTORY_ENTRY_IMPORT];
    if (dirImports.VirtualAddress == 0 || dirImports.Size == 0)
        return TRUE;
    if (!IsRangeInsideImage(dirImports.VirtualAddress, dirImports.Size, pNt->OptionalHeader.SizeOfImage))
        return FALSE;

    BYTE* lpbImportBase = lpbImage + dirImports.VirtualAddress;
    BYTE* lpbImportEnd = lpbImportBase + dirImports.Size;
    PIMAGE_IMPORT_DESCRIPTOR pDesc = (PIMAGE_IMPORT_DESCRIPTOR)lpbImportBase;

    while ((BYTE*)(pDesc + 1) <= lpbImportEnd)
    {
        if (pDesc->Name == 0 && pDesc->OriginalFirstThunk == 0 && pDesc->FirstThunk == 0)
            return TRUE;
        if (!IsRangeInsideImage(pDesc->Name, 1, pNt->OptionalHeader.SizeOfImage))
            return FALSE;

        const char* lpszDll = (const char*)(lpbImage + pDesc->Name);
        HMODULE hLib = g_res.pLoadLibraryA(lpszDll);
        if (!hLib)
            return FALSE;

        DWORD dwThunkRva = (pDesc->OriginalFirstThunk != 0) ? pDesc->OriginalFirstThunk : pDesc->FirstThunk;
        if (!IsRangeInsideImage(dwThunkRva, sizeof(IMAGE_THUNK_DATA), pNt->OptionalHeader.SizeOfImage) ||
            !IsRangeInsideImage(pDesc->FirstThunk, sizeof(IMAGE_THUNK_DATA), pNt->OptionalHeader.SizeOfImage))
            return FALSE;

        PIMAGE_THUNK_DATA pThunk = (PIMAGE_THUNK_DATA)(lpbImage + dwThunkRva);
        PIMAGE_THUNK_DATA pIat = (PIMAGE_THUNK_DATA)(lpbImage + pDesc->FirstThunk);

        while (pThunk->u1.AddressOfData != 0)
        {
            FARPROC pfn = NULL;
            if (IMAGE_SNAP_BY_ORDINAL(pThunk->u1.Ordinal))
            {
                pfn = g_res.pGetProcAddress(hLib, (LPCSTR)IMAGE_ORDINAL(pThunk->u1.Ordinal));
            }
            else
            {
                DWORD dwNameRva = (DWORD)pThunk->u1.AddressOfData;
                if (!IsRangeInsideImage(dwNameRva, sizeof(IMAGE_IMPORT_BY_NAME), pNt->OptionalHeader.SizeOfImage))
                    return FALSE;
                PIMAGE_IMPORT_BY_NAME pName = (PIMAGE_IMPORT_BY_NAME)(lpbImage + dwNameRva);
                pfn = g_res.pGetProcAddress(hLib, (LPCSTR)pName->Name);
            }
            if (!pfn)
                return FALSE;
            if (!WriteIatSlot(pIat, (ULONG_PTR)pfn))
                return FALSE;
            pThunk++;
            pIat++;
        }
        pDesc++;
    }
    return FALSE; // unreachable unless the import directory was malformed
}

// Runs the module's TLS callbacks with DLL_PROCESS_ATTACH, as the loader would have done.
static void ExecuteGuestTls(BYTE* lpbImage, PIMAGE_NT_HEADERS pNt)
{
    size_t cbImage = pNt->OptionalHeader.SizeOfImage;
    IMAGE_DATA_DIRECTORY dirTls = pNt->OptionalHeader.DataDirectory[IMAGE_DIRECTORY_ENTRY_TLS];
    if (dirTls.VirtualAddress == 0 || dirTls.Size < sizeof(IMAGE_TLS_DIRECTORY) ||
        !IsRangeInsideImage(dirTls.VirtualAddress, sizeof(IMAGE_TLS_DIRECTORY), cbImage))
        return;

    PIMAGE_TLS_DIRECTORY pTlsDir = (PIMAGE_TLS_DIRECTORY)(lpbImage + dirTls.VirtualAddress);
    PIMAGE_TLS_CALLBACK* lpCallbacks = (PIMAGE_TLS_CALLBACK*)ResolveMappedPointer(
        lpbImage, cbImage, pNt->OptionalHeader.ImageBase, pTlsDir->AddressOfCallBacks);
    if (!lpCallbacks)
        return;

    size_t cMax = cbImage / sizeof(PIMAGE_TLS_CALLBACK);
    for (size_t i = 0; i < cMax; i++)
    {
        if (!lpCallbacks[i])
            break;
        PIMAGE_TLS_CALLBACK pCallback = (PIMAGE_TLS_CALLBACK)ResolveMappedPointer(
            lpbImage, cbImage, pNt->OptionalHeader.ImageBase, (DWORD64)lpCallbacks[i]);
        if (!pCallback)
            break;
        pCallback((LPVOID)lpbImage, DLL_PROCESS_ATTACH, NULL);
    }
}

// Entry point used by the exported COM functions. Returns S_OK at once on repeated calls.
HRESULT SnapSelf()
{
    BYTE* lpbBase = (BYTE*)&__ImageBase;
    IMAGE_DOS_HEADER* pDos;
    IMAGE_NT_HEADERS* pNt;

    if (InterlockedCompareExchange(&g_lSnapped, 1, 0) != 0)
        return S_OK;

    FindResolver();
    if (!g_res.pLoadLibraryA || !g_res.pGetProcAddress || !g_res.pVirtualProtect)
    {
        g_lSnapped = 0;
        return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);
    }

    pDos = (IMAGE_DOS_HEADER*)lpbBase;
    pNt = (IMAGE_NT_HEADERS*)(lpbBase + pDos->e_lfanew);
    if (!ResolveImports(lpbBase, pNt))
    {
        g_lSnapped = 0;
        return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);
    }
    ExecuteGuestTls(lpbBase, pNt);
    return S_OK;
}
