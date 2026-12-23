//==============================================================================
//  File         AxCADReg.cpp
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      Registration: DllRegisterServer and DllUnregisterServer
//
//  Description  Writes and removes the registry entries of the control, always per user
//               (HKCU\Software\Classes), in this build's own registry view only. InprocServer32 and
//               LocalServer32 (the out-of-process server, started with -Embedding):
//               the entries point at this module's own path, and the type library is registered with RegisterTypeLibForUser. Entries:
//               AxCAD.View and AxCAD.View.1 (ProgIDs), CLSID with InprocServer32
//               (ThreadingModel Apartment), ToolboxBitmap32 (resource 106), TypeLib, Version,
//               Control, Insertable, MiscStatus and the two "Implemented Categories"
//               ({7DD95801...} safe for scripting and {7DD95802...} safe for initializing).
//               The key InprocHandler32 (with the values Server and Retry, read by the class
//               factory in AxCADCom.cpp) is NOT written here: it turns the in-proc entry into
//               a forwarder to the local server, so it is the user's choice (a .reg file) and
//               registering again leaves it as it is. The CAD key (CLSID\{...}\CAD) holds one
//               value per CAD: the control adds them itself; registering only makes the key.
//
//  Used by      AxCADExe.cpp (/regserver, /unregserver), regsvr32
//  Depends on   AxCAD.h, AxCADSnap.h
//  Notes        These two exports can be reached without DllGetClassObject having run first, so
//               each calls SnapSelf() itself before using any import.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
// Registration. Always per user (HKCU\Software\Classes), as before --
// InprocServer32 and LocalServer32 (the out-of-process server), both in this build's own view.
// The in-proc entries are unchanged by the move to an EXE
// shape: these entries just point at whatever this module's own path is,
// and DllGetClassObject (AxCADCom.cpp) is reached the same way
// (LoadLibrary + GetProcAddress) whichever shape the file is. These two
// exports can be reached without DllGetClassObject ever running first (the
// /regserver and /unregserver command-line paths in AxCADExe.cpp
// call them directly), so each snaps this module's own imports itself
// before calling anything imported (RegCreateKeyExW, LoadTypeLib, ...).
#include "AxCAD.h"
#include "AxCADSnap.h"

// Names used in the registry.
static const WCHAR kName[] = L"AxCAD Control";
static const WCHAR kProgId[] = L"AxCAD.View";
static const WCHAR kProgId1[] = L"AxCAD.View.1";
// MiscStatus value written under MiscStatus\1; see kMiscStatus in AxCAD.cpp.
static const WCHAR kMisc[] = L"131473"; // see kMiscStatus in AxCAD.cpp

// Bounded string append.
static void Cat(WCHAR* lpwszDst, int nCap, const WCHAR* lpcwstrSrc)
{
    int nLen = lstrlenW(lpwszDst);
    int nI = 0;
    while (lpcwstrSrc[nI] && nLen + nI < nCap - 1)
    {
        lpwszDst[nLen + nI] = lpcwstrSrc[nI];
        nI++;
    }
    lpwszDst[nLen + nI] = 0;
}

#ifndef KEY_WOW64_64KEY
#define KEY_WOW64_64KEY 0x0100
#endif
// Sets a value under HKCU\Software\Classes\<path>. A NULL valueName sets the
// default value, and a NULL text just creates the key.
static LONG SetKey(const WCHAR* lpcwstrPath, const WCHAR* lpcwstrValueName, const WCHAR* lpcwstrText)
{
    WCHAR full[512];
    HKEY hKey = NULL;
    full[0] = 0;
    Cat(full, 512, L"Software\\Classes\\");
    Cat(full, 512, lpcwstrPath);
    LONG lRes = RegCreateKeyExW(HKEY_CURRENT_USER, full, 0, NULL, 0, KEY_WRITE, NULL, &hKey, NULL);
    if (lRes != ERROR_SUCCESS)
        return lRes;
    if (lpcwstrText)
        lRes = RegSetValueExW(hKey, lpcwstrValueName, 0, REG_SZ, (const BYTE*)lpcwstrText, (DWORD)((lstrlenW(lpcwstrText) + 1) * sizeof(WCHAR)));
    RegCloseKey(hKey);
    return lRes;
}

// creates a string value under HKCU\Software\Classes\<path> with empty text, only if it is not there yet,
// so that registering again does not erase what a script saved.
static void EnsureValue(const WCHAR* lpcwstrPath, const WCHAR* lpcwstrValueName)
{
    WCHAR full[512];
    HKEY hKey = NULL;
    full[0] = 0;
    Cat(full, 512, L"Software\\Classes\\");
    Cat(full, 512, lpcwstrPath);
    if (RegCreateKeyExW(HKEY_CURRENT_USER, full, 0, NULL, 0, KEY_READ | KEY_WRITE | ((lpcwstrValueName && lstrcmpW(lpcwstrValueName, L"McpServer") == 0) ? 0 : KEY_WOW64_64KEY), NULL, &hKey, NULL) != ERROR_SUCCESS)
        return;
    if (RegQueryValueExW(hKey, lpcwstrValueName, NULL, NULL, NULL, NULL) != ERROR_SUCCESS)
        RegSetValueExW(hKey, lpcwstrValueName, 0, REG_SZ, (const BYTE*)L"", sizeof(WCHAR));
    RegCloseKey(hKey);
}

// CLSID or LIBID as text, "{...}".
static void ClsidText(const GUID& id, WCHAR* lpwszOut)
{
    StringFromGUID2(id, lpwszOut, 64);
}

// Registers the type library first (so a missing .tlb fails early), then the ProgIDs, the CLSID and
// its sub-keys.
STDAPI DllRegisterServer(void)
{
    WCHAR clsid[64];
    WCHAR libid[64];
    WCHAR module[MAX_PATH + 1];
    WCHAR path[256];
    WCHAR text[MAX_PATH + 32];
    DWORD dwLen;
    HRESULT hrSnap = SnapSelf();
    if (FAILED(hrSnap))
        return hrSnap;
    dwLen = GetModuleFileNameW((HMODULE)&__ImageBase, module, MAX_PATH);
    if (!dwLen || dwLen >= MAX_PATH)
        return E_FAIL;
    ClsidText(CLSID_View, clsid);
    ClsidText(LIBID_AxCADLib, libid);

    ITypeLib* lib = NULL;
    HRESULT hr = LoadTypeLib(module, &lib);
    if (FAILED(hr))
        return hr;
    hr = RegisterTypeLibForUser(lib, module, NULL);
    lib->Release();
    if (FAILED(hr))
        return hr;

    SetKey(kProgId1, NULL, kName);
    path[0] = 0; Cat(path, 256, kProgId1); Cat(path, 256, L"\\CLSID");
    SetKey(path, NULL, clsid);
    path[0] = 0; Cat(path, 256, kProgId1); Cat(path, 256, L"\\Insertable");
    SetKey(path, NULL, NULL);

    SetKey(kProgId, NULL, kName);
    path[0] = 0; Cat(path, 256, kProgId); Cat(path, 256, L"\\CLSID");
    SetKey(path, NULL, clsid);
    path[0] = 0; Cat(path, 256, kProgId); Cat(path, 256, L"\\CurVer");
    SetKey(path, NULL, kProgId1);

    WCHAR base[128];
    base[0] = 0;
    Cat(base, 128, L"CLSID\\");
    Cat(base, 128, clsid);
    SetKey(base, NULL, kName);
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\CAD"); // the control adds one value per CAD (<name>.ini in its folder) when it loads: the name is the CAD name, the text the path of the program
    EnsureValue(path, NULL); // default value of the CAD key = the name of the default CAD; empty = none
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\ProgID");
    SetKey(path, NULL, kProgId1);
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\VersionIndependentProgID");
    SetKey(path, NULL, kProgId);
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\InprocServer32");
    SetKey(path, NULL, module);
    SetKey(path, L"ThreadingModel", L"Apartment");
    text[0] = 0; Cat(text, MAX_PATH + 32, module); Cat(text, MAX_PATH + 32, L", 106");
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\ToolboxBitmap32");
    SetKey(path, NULL, text);
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\TypeLib");
    SetKey(path, NULL, libid);
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\Version");
    SetKey(path, NULL, L"1.0");
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\Control");
    SetKey(path, NULL, NULL);
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\Insertable");
    SetKey(path, NULL, NULL);
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\MiscStatus");
    SetKey(path, NULL, L"0");
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\MiscStatus\\1");
    SetKey(path, NULL, kMisc);
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\Implemented Categories\\{7DD95801-9882-11CF-9FA9-00AA006C42C4}");
    SetKey(path, NULL, NULL);
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\Implemented Categories\\{7DD95802-9882-11CF-9FA9-00AA006C42C4}");
    SetKey(path, NULL, NULL);

    // The out-of-process server: the same file, started by COM with -Embedding. LocalServer32 is
    // written next to InprocServer32, in this build's own registry view only.
    WCHAR quoted[MAX_PATH + 3];
    quoted[0] = L'"';
    quoted[1] = 0;
    Cat(quoted, MAX_PATH + 3, module);
    Cat(quoted, MAX_PATH + 3, L"\"");
    path[0] = 0; Cat(path, 256, base); Cat(path, 256, L"\\LocalServer32");
    LONG lRes = SetKey(path, NULL, quoted);
    if (lRes != ERROR_SUCCESS)
        return HRESULT_FROM_WIN32(lRes);
    return lRes == ERROR_SUCCESS ? S_OK : HRESULT_FROM_WIN32(lRes);
}

// Deletes a key and all keys below it (under HKCU\Software\Classes).
static void DelKey(const WCHAR* lpcwstrPath)
{
    WCHAR full[512];
    full[0] = 0;
    Cat(full, 512, L"Software\\Classes\\");
    Cat(full, 512, lpcwstrPath);
    RegDeleteTreeW(HKEY_CURRENT_USER, full);
}

// Removes the CLSID tree, both ProgIDs and the type library registration.
STDAPI DllUnregisterServer(void)
{
    WCHAR clsid[64];
    WCHAR path[128];
    HRESULT hrSnap = SnapSelf();
    if (FAILED(hrSnap))
        return hrSnap;
    ClsidText(CLSID_View, clsid);
    path[0] = 0;
    Cat(path, 128, L"CLSID\\");
    Cat(path, 128, clsid);
    DelKey(path);
    DelKey(kProgId1);
    DelKey(kProgId);
#ifdef _WIN64
    UnRegisterTypeLibForUser(LIBID_AxCADLib, 1, 0, 0, SYS_WIN64);
#else
    UnRegisterTypeLibForUser(LIBID_AxCADLib, 1, 0, 0, SYS_WIN32);
#endif
    return S_OK;
}
