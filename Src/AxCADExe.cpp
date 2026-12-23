//==============================================================================
//  File         AxCADExe.cpp
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      Command-line side of the module: /regserver, /unregserver and /dir
//
//  Description  The file is EXE-shaped but serves as an ordinary in-proc COM server: Excel finds
//               it under InprocServer32 (AxCADReg.cpp), calls LoadLibrary on the path and
//               calls the exported DllGetClassObject by name (AxCADCom.cpp). LoadLibrary
//               does not call the entry point of a non-DLL image, so the code in this file never
//               runs on that path. It runs only when the file is started directly: a double-click
//               or a command line. One more way: COM starts the file with -Embedding when a client
//               asks for the LocalServer32 class, and then it is an out-of-process server
//               (AxRunLocalServer, AxCADCom.cpp). Switches:  /regserver  /unregserver
//               /cad <name> /dir "<folder or the CAD's program>"  /silent  (a leading - works too), and
//               -Embedding (only COM uses it: this is how the local server is started, for a
//               control that the in-proc entry forwarded because of InprocHandler32, or for
//               CreateOutProc).
//
//  Used by      The user; installers and scripts
//  Depends on   AxCADLogic.h (CadLogic::SaveDirToRegistry), DllRegisterServer /
//               DllUnregisterServer (AxCADReg.cpp)
//  Notes        No ATL, no CRT (/NODEFAULTLIB): the command line is scanned by hand with
//               GetCommandLineW. /dir can be combined with /regserver. It stores the CAD
//               folder for the current user, after checking that the CAD's program is there.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
// This module is EXE-shaped, but it serves as an ordinary in-proc COM server:
// Excel finds it under InprocServer32 (AxCADReg.cpp), calls plain
// LoadLibrary on the path, and calls the exported DllGetClassObject by name
// (AxCADCom.cpp) -- exactly as it would for a .dll. LoadLibrary does
// not invoke a module's entry point unless the module is DLL-shaped, so the
// code below NEVER runs for that path.
//
// It only runs when this file is started directly: a double-click, a command
// line with /regserver, /unregserver or /dir, or COM starting it with
// -Embedding as the out-of-process server (LocalServer32).
//
// No ATL, no CRT: linked with /NODEFAULTLIB, so no argv, no CRT startup.
// GetCommandLineW() and a hand-rolled switch scan stand in for argv.
#include <windows.h>
#include "AxCADLogic.h"

// The out-of-process server (AxCADCom.cpp), run when COM starts this file with -Embedding.
int AxRunLocalServer();

// Registration functions (AxCADReg.cpp), called directly from here.
extern "C" HRESULT __stdcall DllRegisterServer(void);
extern "C" HRESULT __stdcall DllUnregisterServer(void);

// Texts of the message boxes.
static const WCHAR kTitle[] = L"AxCAD Control";
static const WCHAR kHelp[] =
    L"AxCAD Control is an ActiveX control, not a program to run.\r\n\r\n"
    L"/regserver    register this control for the current user\r\n"
    L"/unregserver  remove that registration\r\n"
    L"/cad <name> /dir <path>  set the full path of the program of that CAD for the current user\r\n"
    L"/silent       no message box for any of the above";

// Looks for "/name" or "-name" as a whole word on the command line. Returns the position just after
// the name, or NULL if it is not there.
static const WCHAR* FindSwitch(const WCHAR* lpcwstrCmd, const WCHAR* lpcwstrName)
{
    const WCHAR* p;
    int nLen = lstrlenW(lpcwstrName);
    for (p = lpcwstrCmd; *p; p++)
    {
        if ((p == lpcwstrCmd || p[-1] == L' ' || p[-1] == L'\t') && (*p == L'-' || *p == L'/'))
        {
            const WCHAR* a = p + 1;
            int i;
            if (*a == L'-')
                a++;
            for (i = 0; i < nLen; i++)
            {
                WCHAR ca = a[i], cb = lpcwstrName[i];
                if (ca >= L'A' && ca <= L'Z') ca = (WCHAR)(ca - L'A' + L'a');
                if (cb >= L'A' && cb <= L'Z') cb = (WCHAR)(cb - L'A' + L'a');
                if (ca != cb)
                    break;
            }
            if (i == nLen && (a[nLen] == 0 || a[nLen] == L' ' || a[nLen] == L'\t'))
                return a + nLen;
        }
    }
    return NULL;
}

// True when the switch is present.
static BOOL HasSwitch(const WCHAR* lpcwstrCmd, const WCHAR* lpcwstrName)
{
    return FindSwitch(lpcwstrCmd, lpcwstrName) != NULL;
}

// The word after "/name", or the "quoted text" after it. FALSE if the switch or its value is missing.
static BOOL SwitchValue(const WCHAR* lpcwstrCmd, const WCHAR* lpcwstrName, WCHAR* lpwszOut, int cchOut)
{
    const WCHAR* p = FindSwitch(lpcwstrCmd, lpcwstrName);
    int n = 0;
    WCHAR stop;
    if (!p)
        return FALSE;
    while (*p == L' ' || *p == L'\t')
        p++;
    stop = L' ';
    if (*p == L'"')
    {
        stop = L'"';
        p++;
    }
    while (*p && *p != stop && n < cchOut - 1)
        lpwszOut[n++] = *p++;
    lpwszOut[n] = 0;
    return n > 0;
}

// True if the path names an existing file (the program).
static BOOL HasProgram(const WCHAR* lpcwstrPath)
{
    DWORD dwAttr = GetFileAttributesW(lpcwstrPath);
    return dwAttr != INVALID_FILE_ATTRIBUTES && !(dwAttr & FILE_ATTRIBUTE_DIRECTORY);
}

// Message box helper (suppressed by /silent).
static void Tell(const WCHAR* lpcwstrText)
{
    MessageBoxW(NULL, lpcwstrText, kTitle, MB_OK | MB_ICONINFORMATION);
}

// Order of work: /unregserver, then /regserver (which continues to /dir if both were given), then
// -Embedding (the out-of-process server; it ends when its last object is gone), then /dir. With no
// switch the help text is shown. The result is the process exit code: 0 success, 1 failure.
static int ExeMain()
{
    const WCHAR* cmd = GetCommandLineW();
    BOOL bSilent = HasSwitch(cmd, L"silent");
    HRESULT hr;

    if (HasSwitch(cmd, L"unregserver"))
    {
        hr = DllUnregisterServer();
        if (!bSilent)
            Tell(FAILED(hr) ? L"Unregister failed." : L"Unregistered.");
        return FAILED(hr) ? 1 : 0;
    }
    if (HasSwitch(cmd, L"regserver"))
    {
        hr = DllRegisterServer();
        if (!bSilent)
            Tell(FAILED(hr) ? L"Register failed." : L"Registered (current user).");
        if (FAILED(hr))
            return 1;
        if (!HasSwitch(cmd, L"dir"))
            return 0;
    }
    if (HasSwitch(cmd, L"embedding"))
        return AxRunLocalServer();
    if (HasSwitch(cmd, L"dir"))
    {
        WCHAR dir[1024];
        WCHAR msg[1200];
        WCHAR cadName[64];
        int nCadDir = 0;
        if (SwitchValue(cmd, L"cad", cadName, 64))
            nCadDir = CadLogic::CadByName(cadName);
        if (!nCadDir)
        {
            if (!bSilent)
                Tell(L"/dir needs the CAD: /cad <name> /dir <full path of the program>");
            return 1;
        }
        if (!SwitchValue(cmd, L"dir", dir, 1024))
        {
            if (!bSilent)
                Tell(L"/dir needs the full path of the program: /cad <name> /dir <full path of the program>");
            return 1;
        }
        if (!HasProgram(dir))
        {
            if (!bSilent)
            {
                lstrcpyW(msg, L"The program was not found:\r\n");
                lstrcatW(msg, dir);
                Tell(msg);
            }
            return 1;
        }
        CadLogic::SaveDirToRegistry(dir, nCadDir);
        if (!bSilent)
        {
            lstrcpyW(msg, L"Program path saved:\r\n");
            lstrcatW(msg, dir);
            Tell(msg);
        }
        return 0;
    }
    if (!bSilent)
        Tell(kHelp);
    return 0;
}

// Signature matches DllMain's (HMODULE, DWORD, LPVOID) on purpose: the linker
// treats /ENTRY as a drop-in replacement for the usual DllMain slot and warns
// (LNK4086) if the decorated name's argument size doesn't match. The three
// parameters are never used -- this only ever runs as a real process's entry
// point, never as a module callback.
extern "C" void WINAPI EntryPoint(HMODULE hModule, DWORD dwReason, LPVOID lpReserved)
{
    (void)hModule;
    (void)dwReason;
    (void)lpReserved;
    ExitProcess((UINT)ExeMain());
}
