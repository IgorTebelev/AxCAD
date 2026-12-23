//==============================================================================
//  File         AxCADCom.cpp
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      COM activation: class factory, DllGetClassObject, DllCanUnloadNow
//
//  Description  Hand-written class factory for the AxCAD.View control. Three ways to get a control.
//               In-proc: AxCADReg.cpp registers the module under InprocServer32, and Excel
//               reaches it with LoadLibrary and GetProcAddress, exactly as for a DLL. The control
//               lives in the host's process.
//               In-proc entry, control in the local server: when the CLSID also has an
//               InprocHandler32 key (not written by AxCADReg.cpp: a .reg file or the user adds
//               it; see the .reg files in the Doc folder), CreateInstance does not make the
//               control in the host. It asks COM for the local server and returns that object, so
//               the host (a 32-bit Excel) gets a proxy and the CAD and the control run in a
//               separate process, of the platform given by the value "Server" (64 or 32). The
//               value "Retry" says how far to go when that fails. The key's own default value
//               (ole32.dll) is not used by this code. A proxy cannot give the server a device
//               context, so such a control cannot be drawn through IViewObject::Draw: it hands the
//               container a metafile through IDataObject::GetData instead (AxCAD.cpp).
//               Out-of-process: the module is also registered under LocalServer32; COM starts the
//               exe with -Embedding and AxRunLocalServer registers the factory with
//               CoRegisterClassObject and pumps messages until the last object and lock are gone.
//
//               The module is EXE-shaped, so the OS loader leaves its imports and TLS callbacks
//               unresolved. DllGetClassObject therefore starts with SnapSelf()
//               (AxCADSnap.cpp), before anything - including "new" - touches an imported
//               function.
//
//  Used by      COM / Excel (exported by name from AxCAD.def)
//  Depends on   AxCAD.h, AxCAD_i.c (generated from the IDL),
//               AxCADSnap.h
//  Threading    The control is apartment-threaded (see AxCADReg.cpp). The counters use
//               Interlocked calls.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
// COM activation: class factory, DllGetClassObject, DllCanUnloadNow, and the out-of-process server loop.
// No ATL, no CRT. In-proc: registered under InprocServer32 by
// AxCADReg.cpp, reached by ordinary LoadLibrary + GetProcAddress --
// the same whether this module is .dll- or .exe-shaped. Nothing here cares
// which one it is, EXCEPT that an EXE-shaped module loaded this way has its
// imports and TLS left unresolved by the OS loader (see AxCADSnap.*),
// so DllGetClassObject fixes that up first, before anything else here --
// including "new" -- touches an imported function.
#include "AxCAD.h"
#include "AxCAD_i.c"
#include "AxCADSnap.h"

// Switch of the InprocHandler32 way (see the header). 1: in the host's process the class factory looks for InprocHandler32 under the CLSID: if it is there it does not make the control itself but asks COM
// for the local server (CLSCTX_LOCAL_SERVER) and returns that object (a proxy); if not, the control is made in the host's process. 0: always in the
// host's process.
#ifndef AXCAD_FORWARD_TO_LOCAL_SERVER
#define AXCAD_FORWARD_TO_LOCAL_SERVER 1
#endif
// Which local server: the one of the same platform as this build (the caller), unless the value "Server" under InprocHandler32 says "64" or "32".
#ifndef CLSCTX_ACTIVATE_32_BIT_SERVER
#define CLSCTX_ACTIVATE_32_BIT_SERVER 0x40000
#endif
#ifndef CLSCTX_ACTIVATE_64_BIT_SERVER
#define CLSCTX_ACTIVATE_64_BIT_SERVER 0x80000
#endif

// Live control objects and server locks. DllCanUnloadNow answers S_OK only when both are zero.
LONG g_lObjects = 0;
LONG g_lLocks = 0;

// Out-of-process server state (AxRunLocalServer). g_bOut is TRUE only while AxRunLocalServer runs; in-proc, nothing may
// end the host, so AxObjectsChanged then does nothing.
static volatile LONG g_bOut = 0;
static HANDLE g_hStop = NULL;
static DWORD g_dwPump = 0;

// TRUE while this process is the out-of-process server.
BOOL AxIsLocalServer()
{
    return g_bOut ? TRUE : FALSE;
}

// Called when an object is released or a lock is dropped. As a local server with nothing left,
// it tells the pump to finish, and wakes it if the call came from another thread.
void AxObjectsChanged()
{
    HANDLE hStop = g_hStop;
    if (g_bOut && g_lObjects == 0 && g_lLocks == 0 && hStop)
    {
        SetEvent(hStop);
        if (g_dwPump && g_dwPump != GetCurrentThreadId())
            PostThreadMessageW(g_dwPump, WM_QUIT, 0, 0);
    }
}

// TRUE when the control's CLSID has an InprocHandler32 key (read in the registry view of this build). That key decides the way: with it the factory
// asks COM for the local server, without it the control is made in this process, as before. *pnServer gets the value "Server" of that key (text "64"
// or "32"): the platform of the local server, 0 when the value is missing: the same platform as this build. *pnRetry gets the value "Retry" (text "0",
// "1" or "2"): how far the factory goes when a start fails: 0 the server asked for only, 1 then the opposite platform, 2 then the control in this
// process; missing: 2.
static BOOL AxHasInprocHandler(int* pnServer, int* pnRetry)
{
    HKEY hKey = NULL;
    *pnServer = 0;
    *pnRetry = 2;
    LONG lRes = RegOpenKeyExW(HKEY_CLASSES_ROOT, L"CLSID\\{7C4E9A21-5B38-4D6F-A1E0-2F8C6B9D3E47}\\InprocHandler32", 0, KEY_READ, &hKey);
    if (lRes != ERROR_SUCCESS)
        return FALSE;
    WCHAR text[16];
    DWORD dwType = 0;
    DWORD dwSize = sizeof(text) - sizeof(WCHAR);
    ZeroMemory(text, sizeof(text));
    if (RegQueryValueExW(hKey, L"Server", NULL, &dwType, (LPBYTE)text, &dwSize) == ERROR_SUCCESS && dwType == REG_SZ)
    {
        if (text[0] == L'6' && text[1] == L'4' && text[2] == 0)
            *pnServer = 64;
        else if (text[0] == L'3' && text[1] == L'2' && text[2] == 0)
            *pnServer = 32;
    }
    dwSize = sizeof(text) - sizeof(WCHAR);
    ZeroMemory(text, sizeof(text));
    if (RegQueryValueExW(hKey, L"Retry", NULL, &dwType, (LPBYTE)text, &dwSize) == ERROR_SUCCESS && dwType == REG_SZ)
    {
        if ((text[0] == L'0' || text[0] == L'1' || text[0] == L'2') && text[1] == 0)
            *pnRetry = text[0] - L'0';
    }
    RegCloseKey(hKey);
    return TRUE;
}

// The context for CoCreateInstance that starts the local server of a platform (64 or 32): the platform of this build needs no flag, the other one its flag.
static DWORD AxServerContext(int nPlatform)
{
    DWORD dwCtx = CLSCTX_LOCAL_SERVER;
#ifdef _WIN64
    if (nPlatform == 32)
        dwCtx |= CLSCTX_ACTIVATE_32_BIT_SERVER;
#else
    if (nPlatform == 64)
        dwCtx |= CLSCTX_ACTIVATE_64_BIT_SERVER;
#endif
    return dwCtx;
}

// IClassFactory for CAxView. Created by DllGetClassObject; lives while COM holds it.
class CFactory : public IClassFactory
{
public:
    CFactory() : m_lRef(1) {}

    STDMETHOD(QueryInterface)(REFIID riid, void** ppv)
    {
        if (!ppv)
            return E_POINTER;
        if (InlineIsEqualGUID(riid, IID_IUnknown) || InlineIsEqualGUID(riid, IID_IClassFactory))
        {
            *ppv = static_cast<IClassFactory*>(this);
            AddRef();
            return S_OK;
        }
        *ppv = NULL;
        return E_NOINTERFACE;
    }
    STDMETHOD_(ULONG, AddRef)()
    {
        return (ULONG)InterlockedIncrement(&m_lRef);
    }
    STDMETHOD_(ULONG, Release)()
    {
        LONG lRef = InterlockedDecrement(&m_lRef);
        if (lRef == 0)
            delete this;
        return (ULONG)lRef;
    }
    // Creates a control. Aggregation is supported in the way COM defines it: the caller must ask
    // for IUnknown, and then receives the inner (non-delegating) one.
    STDMETHOD(CreateInstance)(IUnknown* pOuter, REFIID riid, void** ppv)
    {
        if (!ppv)
            return E_POINTER;
        *ppv = NULL;
        // Aggregation: the caller must ask for IUnknown, and gets the inner one.
        if (pOuter && !InlineIsEqualGUID(riid, IID_IUnknown))
            return CLASS_E_NOAGGREGATION;
#if AXCAD_FORWARD_TO_LOCAL_SERVER
        int nServer = 0;
        int nRetry = 2;
        if (!AxIsLocalServer() && AxHasInprocHandler(&nServer, &nRetry))
        {
            // In-proc, inside the host (Excel), with InprocHandler32 registered: the control lives in the local server (this same file, started by COM with -Embedding) and the
            // host gets what that object returns. Aggregation does not cross a process: an outer given by the host is ignored.
            // The platform asked for: the value "Server" (64 or 32), else the same as this build. The value "Retry" says how far to go when a start fails: 0 stop, 1 once more with the opposite platform, 2 then make the control in this process.
#ifdef _WIN64
            int nFirst = nServer ? nServer : 64;
#else
            int nFirst = nServer ? nServer : 32;
#endif
            HRESULT hrLocal = CoCreateInstance(CLSID_View, NULL, AxServerContext(nFirst), riid, ppv);
            if (FAILED(hrLocal) && nRetry >= 1)
            {
                *ppv = NULL;
                hrLocal = CoCreateInstance(CLSID_View, NULL, AxServerContext(nFirst == 64 ? 32 : 64), riid, ppv);
            }
            if (SUCCEEDED(hrLocal) || nRetry < 2)
                return hrLocal;
            *ppv = NULL; // no local server could be started: the control is made in this process, below
        }
#endif
        CAxView* pView = new CAxView;
        if (!pView)
            return E_OUTOFMEMORY;
        pView->SetOuter(pOuter);
        HRESULT hr = pView->InnerQueryInterface(riid, ppv);
        pView->InnerRelease();
        return hr;
    }
    // IClassFactory::LockServer: keeps the module loaded while a client asks for it.
    STDMETHOD(LockServer)(BOOL bLock)
    {
        if (bLock)
            InterlockedIncrement(&g_lLocks);
        else
        {
            InterlockedDecrement(&g_lLocks);
            AxObjectsChanged();
        }
        return S_OK;
    }

private:
    LONG m_lRef;
};

// Entry point used by COM. Only CLSID_View is served. SnapSelf() runs first.
STDAPI DllGetClassObject(REFCLSID rclsid, REFIID riid, LPVOID* ppv)
{
    HRESULT hrSnap = SnapSelf();
    if (FAILED(hrSnap))
        return hrSnap;
    if (!ppv)
        return E_POINTER;
    *ppv = NULL;
    if (!InlineIsEqualGUID(rclsid, CLSID_View))
        return CLASS_E_CLASSNOTAVAILABLE;
    CFactory* pFactory = new CFactory;
    if (!pFactory)
        return E_OUTOFMEMORY;
    HRESULT hr = pFactory->QueryInterface(riid, ppv);
    pFactory->Release();
    return hr;
}

// S_OK when nothing is alive. The window class is unregistered first, because it points into this
// module.
STDAPI DllCanUnloadNow(void)
{
    // Defensive: in practice DllGetClassObject always runs first and snaps
    // once, but this export can in principle be reached independently.
    if (FAILED(SnapSelf()))
        return S_FALSE;
    if (g_lObjects == 0 && g_lLocks == 0)
    {
        AxUnregisterWndClass();
        return S_OK;
    }
    return S_FALSE;
}

// The out-of-process server, started by COM with -Embedding (see AxCADExe.cpp). Runs in a
// real process, so the loader has resolved the imports and SnapSelf is not needed. OLE on the main
// thread (apartment), the factory registered for every client (REGCLS_MULTIPLEUSE), then a message
// pump that serves the calls and the windows of the controls. It ends when AxObjectsChanged sees
// no object and no lock. Returns the process exit code.
int AxRunLocalServer()
{
    DWORD dwCookie = 0;
    int nPumpFailed = 0;
    if (FAILED(OleInitialize(NULL)))
        return 1;
    HANDLE hStop = CreateEventW(NULL, TRUE, FALSE, NULL);
    if (!hStop)
    {
        OleUninitialize();
        return 1;
    }
    g_hStop = hStop;
    g_dwPump = GetCurrentThreadId();
    InterlockedExchange(&g_bOut, 1);
    CFactory* pFactory = new CFactory;
    HRESULT hr = pFactory ? CoRegisterClassObject(CLSID_View, pFactory, CLSCTX_LOCAL_SERVER, REGCLS_MULTIPLEUSE, &dwCookie) : E_OUTOFMEMORY;
    if (pFactory)
        pFactory->Release();
    if (FAILED(hr))
    {
        InterlockedExchange(&g_bOut, 0);
        g_hStop = NULL;
        CloseHandle(hStop);
        OleUninitialize();
        return 1;
    }
    for (;;)
    {
        MSG msg;
        DWORD dwWait = MsgWaitForMultipleObjects(1, &hStop, FALSE, INFINITE, QS_ALLINPUT);
        if (dwWait == WAIT_OBJECT_0)
            break;
        if (dwWait != WAIT_OBJECT_0 + 1)
        {
            nPumpFailed = 1;
            break;
        }
        while (PeekMessageW(&msg, NULL, 0, 0, PM_REMOVE))
        {
            if (msg.message == WM_QUIT)
            {
                SetEvent(hStop);
                break;
            }
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
        if (WaitForSingleObject(hStop, 0) == WAIT_OBJECT_0)
            break;
    }
    // Shutdown: no new clients, then clean up. The window class points into this module.
    InterlockedExchange(&g_bOut, 0);
    g_hStop = NULL;
    CoRevokeClassObject(dwCookie);
    CloseHandle(hStop);
    AxUnregisterWndClass();
    OleUninitialize();
    return nPumpFailed;
}
