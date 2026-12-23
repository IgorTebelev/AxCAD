//==============================================================================
//  File         AxCADMcp.cpp
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      CadMcp implementation: talking to Mcp2Com by IDispatch
//
//  Description  Mcp2Com has no type library, so everything here is late bound: the methods used
//               are fixed DISPIDs (ConnectStdio 1, Disconnect 3, CallTool 5, AdviseEventSink 7,
//               UnadviseEventSink 8, see McpObject.h in Mcp2Com) and FindFreePort is looked up by
//               name.
//
//               Free port: the control asks the local-server Mcp2Com (Mcp2Com.Object32 or
//               Object64). One server process then serves every Excel on the machine and keeps one
//               list of reserved ports. That object is held until ReleasePortServer(), because the
//               server and its list end with its last object. If the local server is not
//               registered, the class the control is configured for is used, whose list is per
//               process.
//
//  Used by      AxCAD.cpp
//  Depends on   AxCADMcp.h; Mcp2Com registered (Mcp2Com64.exe or Mcp2Com32.exe /RegServer)
//  Threading    Not thread-safe: use from the UI thread. The event sink may be called from another
//               thread.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
#include <windows.h>
#include <objbase.h>
#include <oleauto.h>
#include "AxCADMcp.h"

#ifdef _WIN64
// CLSID of the in-proc Mcp2Com class for this bitness (same values as McpPlatform.h in Mcp2Com).
static const CLSID CLSID_McpInproc =
    { 0xC3A91E40, 0x5D27, 0x4B8E, { 0xA6, 0xF1, 0x2E, 0x9B, 0x7C, 0x4D, 0x8B, 0x64 } };
#else
static const CLSID CLSID_McpInproc =
    { 0xC3A91E40, 0x5D27, 0x4B8E, { 0xA6, 0xF1, 0x2E, 0x9B, 0x7C, 0x4D, 0x8B, 0x32 } };
#endif

// The fixed Mcp2Com DISPIDs used here.
static const DISPID DISPID_ConnectStdio = 1;
static const DISPID DISPID_ConnectHttp = 2; //
static const DISPID DISPID_Disconnect = 3;
static const DISPID DISPID_CallTool = 5;
static const DISPID DISPID_AdviseEventSink = 7;
static const DISPID DISPID_UnadviseEventSink = 8;
static const DISPID DISPID_SpawnOutproc = 16; //

// Event sink handed to Mcp2Com's AdviseEventSink. Mcp2Com looks up the method
// name "OnMcpEvent" through GetIDsOfNames and calls it with (name, payload).
class CScMcpSink : public IDispatch
{
public:
    void* m_ctx;
    CadMcpEventFn m_fn;

    CScMcpSink()
    {
        m_lRef = 1;
        m_ctx = NULL;
        m_fn = NULL;
    }

    STDMETHOD(QueryInterface)(REFIID riid, void** ppv)
    {
        if (!ppv)
            return E_POINTER;
        if (InlineIsEqualGUID(riid, IID_IUnknown) || InlineIsEqualGUID(riid, IID_IDispatch))
        {
            *ppv = static_cast<IDispatch*>(this);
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
    STDMETHOD(GetTypeInfoCount)(UINT* count)
    {
        if (!count)
            return E_POINTER;
        *count = 0;
        return S_OK;
    }
    STDMETHOD(GetTypeInfo)(UINT, LCID, ITypeInfo**)
    {
        return E_NOTIMPL;
    }
    // The only method of the sink is OnMcpEvent (id 1).
    STDMETHOD(GetIDsOfNames)(REFIID, LPOLESTR* names, UINT count, LCID, DISPID* ids)
    {
        if (!names || !ids || !count)
            return E_POINTER;
        if (count == 1 && names[0] && lstrcmpiW(names[0], L"OnMcpEvent") == 0)
        {
            ids[0] = 1;
            return S_OK;
        }
        return DISP_E_UNKNOWNNAME;
    }
    // OnMcpEvent(name, payload): the arguments come last-first, so the name is rgvarg[1] and the
    // payload rgvarg[0].
    STDMETHOD(Invoke)(DISPID id, REFIID, LCID, WORD, DISPPARAMS* dp, VARIANT*, EXCEPINFO*, UINT*)
    {
        if (id != 1 || !m_fn || !dp || dp->cArgs < 2)
            return S_OK;
        VARIANT* name = &dp->rgvarg[1];
        if (name->vt == (VT_VARIANT | VT_BYREF) && name->pvarVal)
            name = name->pvarVal;
        BSTR text = NULL;
        if (name->vt == VT_BSTR)
            text = name->bstrVal;
        else if (name->vt == (VT_BSTR | VT_BYREF) && name->pbstrVal)
            text = *name->pbstrVal;
        m_fn(m_ctx, text, &dp->rgvarg[0]);
        return S_OK;
    }

private:
    LONG m_lRef;
};

// Constructor and destructor (Close releases everything).
CadMcp::CadMcp()
{
    m_mcp = NULL;
    m_sink = NULL;
    m_lCookie = 0;
}

// Disconnects and releases the Mcp2Com objects.
CadMcp::~CadMcp()
{
    Close();
}

// Fills EXCEPINFO so the script sees the error text.
HRESULT CadMcp::Fail(EXCEPINFO* ex, const wchar_t* lpcwstrWhy)
{
    if (ex)
    {
        memset(ex, 0, sizeof(*ex));
        ex->scode = E_FAIL;
        ex->bstrSource = SysAllocString(L"AxCAD");
        ex->bstrDescription = SysAllocString(lpcwstrWhy ? lpcwstrWhy : L"AxCAD");
    }
    return DISP_E_EXCEPTION;
}

// Calls one Mcp2Com method by DISPID.
HRESULT CadMcp::Invoke(DISPID id, VARIANT* args, UINT count, VARIANT* result, EXCEPINFO* ex)
{
    DISPPARAMS dp;
    if (!m_mcp)
        return Fail(ex, L"not connected");
    memset(&dp, 0, sizeof(dp));
    dp.rgvarg = args;
    dp.cArgs = count;
    return m_mcp->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dp, result, ex, NULL);
}

// see the header.
void CadMcp::SetClient(void* ctx)
{
    if (m_sink)
        static_cast<CScMcpSink*>(m_sink)->m_ctx = ctx;
}

// Unadvise the sink, Disconnect, release the sink and the object. Safe to call twice.
void CadMcp::Close()
{
    if (m_mcp && m_lCookie)
    {
        VARIANT arg;
        VariantInit(&arg);
        arg.vt = VT_I4;
        arg.lVal = m_lCookie;
        Invoke(DISPID_UnadviseEventSink, &arg, 1, NULL, NULL);
        VariantClear(&arg);
    }
    m_lCookie = 0;
    if (m_mcp)
        Invoke(DISPID_Disconnect, NULL, 0, NULL, NULL);
    if (m_sink)
    {
        m_sink->Release();
        m_sink = NULL;
    }
    if (m_mcp)
    {
        m_mcp->Release();
        m_mcp = NULL;
    }
}

// The Mcp2Com class named by the caller: text starting with "{" is a CLSID, anything else is a ProgID.
static HRESULT ServerClass(const wchar_t* lpcwstrServer, CLSID* pId)
{
    if (lpcwstrServer[0] == L'{')
        return CLSIDFromString((LPOLESTR)lpcwstrServer, pId);
    return CLSIDFromProgID(lpcwstrServer, pId);
}

// Steps: create the Mcp2Com object, connect it to the CLI command (ConnectStdio returns False when
// it fails), create the event sink and register it. Any failure closes everything again.
HRESULT CadMcp::Connect(const wchar_t* lpcwstrServer, void* ctx, CadMcpEventFn fn, const wchar_t* lpcwstrCommand)
{
    HRESULT hr;
    BSTR cmd = NULL;
    VARIANT arg;
    VARIANT cookie;
    CScMcpSink* sink = NULL;
    CLSID id = CLSID_McpInproc;
    DWORD dwCtxFlags = CLSCTX_INPROC_SERVER;
    if (!(lpcwstrCommand && lpcwstrCommand[0])) // the command line comes from the ::McpCommand text of the CAD
        return E_INVALIDARG;
    Close();
    if (lpcwstrServer && lpcwstrServer[0])
    {
        hr = ServerClass(lpcwstrServer, &id);
        if (FAILED(hr))
            return hr;
        dwCtxFlags = CLSCTX_ALL;
    }
    hr = CoCreateInstance(id, NULL, dwCtxFlags, IID_IDispatch, (void**)&m_mcp);
    if (FAILED(hr))
        return hr;
    cmd = SysAllocString(lpcwstrCommand);
    hr = cmd ? S_OK : E_OUTOFMEMORY;
    if (FAILED(hr))
    {
        Close();
        return hr;
    }
    VariantInit(&arg);
    arg.vt = VT_BSTR;
    arg.bstrVal = cmd;
    VARIANT connected;
    VariantInit(&connected);
    // a command line that is a URL ("http://127.0.0.1:<port>/mcp") is an HTTP server: ConnectHttp instead of ConnectStdio.
    BOOL bHttp = lpcwstrCommand && lstrlenW(lpcwstrCommand) >= 8 && (CompareStringOrdinal(lpcwstrCommand, 7, L"http://", 7, TRUE) == CSTR_EQUAL
        || CompareStringOrdinal(lpcwstrCommand, 8, L"https://", 8, TRUE) == CSTR_EQUAL);
    hr = Invoke(bHttp ? DISPID_ConnectHttp : DISPID_ConnectStdio, &arg, 1, &connected, NULL);
    VariantClear(&arg);
    if (SUCCEEDED(hr))
    {
        // ConnectStdio returns a Boolean. False means it did not connect.
        if (connected.vt == VT_BOOL && connected.boolVal == VARIANT_FALSE)
            hr = E_FAIL;
        else if (connected.vt == (VT_BOOL | VT_BYREF) && connected.pboolVal && *connected.pboolVal == VARIANT_FALSE)
            hr = E_FAIL;
    }
    VariantClear(&connected);
    if (FAILED(hr))
    {
        Close();
        return hr;
    }
    sink = new CScMcpSink;
    if (!sink)
        return E_OUTOFMEMORY;
    sink->m_ctx = ctx;
    sink->m_fn = fn;
    m_sink = sink; // the sink's initial reference is the one m_sink owns
    VariantInit(&arg);
    arg.vt = VT_DISPATCH;
    arg.pdispVal = m_sink;
    m_sink->AddRef();
    VariantInit(&cookie);
    hr = Invoke(DISPID_AdviseEventSink, &arg, 1, &cookie, NULL);
    VariantClear(&arg);
    if (FAILED(hr))
        return hr;
    if (cookie.vt == VT_I4)
        m_lCookie = cookie.lVal;
    else if (cookie.vt == VT_I2)
        m_lCookie = cookie.iVal;
    VariantClear(&cookie);
    return S_OK;
}

// The local-server Mcp2Com kept alive for FindFreePort.
static IDispatch* g_pPortServer = NULL; // local-server Mcp2Com kept alive for FindFreePort

#ifdef _WIN64
// ProgID of the local server for this bitness.
static const wchar_t kLocalProgid[] = L"Mcp2Com.Object64";
#else
static const wchar_t kLocalProgid[] = L"Mcp2Com.Object32";
#endif

// Runs FindFreePort(min, max, waitSeconds) on an Mcp2Com object; 0 when there is none. Arguments
// are passed last-first, as IDispatch wants.
static long CallFindFreePort(IDispatch* pMcp, long lMin, long lMax, long lWaitSeconds)
{
    long lPort = 0;
    LPOLESTR lpwszName = (LPOLESTR)L"FindFreePort";
    DISPID dispid = 0;
    if (FAILED(pMcp->GetIDsOfNames(IID_NULL, &lpwszName, 1, LOCALE_USER_DEFAULT, &dispid)))
        return 0;
    VARIANT argv[3]; // arguments arrive last-first: waitSeconds, portMax, portMin
    VARIANT result;
    DISPPARAMS dp;
    for (int nI = 0; nI < 3; nI++)
        VariantInit(&argv[nI]);
    argv[0].vt = VT_I4;
    argv[0].lVal = lWaitSeconds;
    argv[1].vt = VT_I4;
    argv[1].lVal = lMax;
    argv[2].vt = VT_I4;
    argv[2].lVal = lMin;
    VariantInit(&result);
    memset(&dp, 0, sizeof(dp));
    dp.rgvarg = argv;
    dp.cArgs = 3;
    if (SUCCEEDED(pMcp->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dp, &result, NULL, NULL)))
    {
        if (result.vt == VT_I4)
            lPort = result.lVal;
        else if (SUCCEEDED(VariantChangeType(&result, &result, 0, VT_I4)))
            lPort = result.lVal;
    }
    VariantClear(&result);
    return lPort;
}

// Uses the held local-server object (created on first use), otherwise creates the configured class
// for a single call.
long CadMcp::FindFreePort(const wchar_t* lpcwstrServer, long lMin, long lMax, long lWaitSeconds)
{
    long lPort = 0;
    if (!g_pPortServer)
    {
        CLSID idLocal;
        if (SUCCEEDED(CLSIDFromProgID(kLocalProgid, &idLocal)))
            CoCreateInstance(idLocal, NULL, CLSCTX_LOCAL_SERVER, IID_IDispatch, (void**)&g_pPortServer);
    }
    if (g_pPortServer)
        return CallFindFreePort(g_pPortServer, lMin, lMax, lWaitSeconds);

    // No local server: the class Connect would use (a per-process list when that is the in-proc one).
    CLSID id = CLSID_McpInproc;
    DWORD dwCtxFlags = CLSCTX_INPROC_SERVER;
    IDispatch* pMcp = NULL;
    if (lpcwstrServer && lpcwstrServer[0])
    {
        if (FAILED(ServerClass(lpcwstrServer, &id)))
            return 0;
        dwCtxFlags = CLSCTX_ALL;
    }
    if (FAILED(CoCreateInstance(id, NULL, dwCtxFlags, IID_IDispatch, (void**)&pMcp)))
        return 0;
    lPort = CallFindFreePort(pMcp, lMin, lMax, lWaitSeconds);
    pMcp->Release();
    return lPort;
}

// Lets go of the shared local server (the last control in the process does this).
void CadMcp::ReleasePortServer()
{
    if (g_pPortServer)
    {
        g_pPortServer->Release();
        g_pPortServer = NULL;
    }
}

// see the header. Arguments go last to first.
HRESULT CadMcp::SpawnCall(const wchar_t* lpcwstrCommand, const wchar_t* lpcwstrTool, const wchar_t* lpcwstrArgs, HWND hTarget, UINT uMsg)
{
    VARIANT argv[5];
    HRESULT hr;
    int i;
    for (i = 0; i < 5; i++)
        VariantInit(&argv[i]);
    argv[0].vt = VT_I4;
    argv[0].lVal = (LONG)uMsg;
    argv[1].vt = VT_I4;
    argv[1].lVal = (LONG)(LONG_PTR)hTarget;
    argv[2].vt = VT_BSTR;
    argv[2].bstrVal = SysAllocString(lpcwstrArgs ? lpcwstrArgs : L"");
    argv[3].vt = VT_BSTR;
    argv[3].bstrVal = SysAllocString(lpcwstrTool ? lpcwstrTool : L"");
    argv[4].vt = VT_BSTR;
    argv[4].bstrVal = SysAllocString(lpcwstrCommand ? lpcwstrCommand : L"");
    if (!argv[2].bstrVal || !argv[3].bstrVal || !argv[4].bstrVal)
        hr = E_OUTOFMEMORY;
    else
        hr = Invoke(DISPID_SpawnOutproc, argv, 5, NULL, NULL);
    for (i = 0; i < 5; i++)
        VariantClear(&argv[i]);
    return hr;
}

// Runs CallTool(name, argsJson) on Mcp2Com and returns whatever it answers (an object, or a plain string from a tool that answers one), unchanged. The caller owns *out (VariantClear).
HRESULT CadMcp::CallToolRaw(const wchar_t* lpcwstrName, const wchar_t* lpcwstrArgs, VARIANT* out, EXCEPINFO* ex)
{
    VARIANT argv[2];
    HRESULT hr;
    if (!out)
        return E_POINTER;
    VariantInit(out);
    if (!m_mcp)
        return Fail(ex, L"not connected");
    VariantInit(&argv[0]);
    VariantInit(&argv[1]);
    argv[0].vt = VT_BSTR;
    argv[0].bstrVal = SysAllocString(lpcwstrArgs && lpcwstrArgs[0] ? lpcwstrArgs : L"{}");
    argv[1].vt = VT_BSTR;
    argv[1].bstrVal = SysAllocString(lpcwstrName ? lpcwstrName : L"");
    if (!argv[0].bstrVal || !argv[1].bstrVal)
    {
        VariantClear(&argv[0]);
        VariantClear(&argv[1]);
        return E_OUTOFMEMORY;
    }
    hr = Invoke(DISPID_CallTool, argv, 2, out, ex);
    VariantClear(&argv[0]);
    VariantClear(&argv[1]);
    if (FAILED(hr))
    {
        VariantClear(out);
        return hr;
    }
    if (out->vt & VT_BYREF)           // do not hand out a pointer into Mcp2Com: copy the value
    {
        VARIANT v;
        VariantInit(&v);
        hr = VariantCopyInd(&v, out);
        VariantClear(out);
        if (FAILED(hr))
            return hr;
        *out = v;
    }
    return S_OK;
}

// Same, for callers that need an object reply (the control's own file.new / execute_code calls).
HRESULT CadMcp::CallTool(const wchar_t* lpcwstrName, const wchar_t* lpcwstrArgs, IDispatch** out, EXCEPINFO* ex)
{
    VARIANT result;
    HRESULT hr;
    if (!out)
        return E_POINTER;
    *out = NULL;
    hr = CallToolRaw(lpcwstrName, lpcwstrArgs, &result, ex);
    if (FAILED(hr))
        return hr;
    if (result.vt == VT_DISPATCH && result.pdispVal)
    {
        *out = result.pdispVal;
        result.pdispVal = NULL;
        result.vt = VT_EMPTY;
    }
    else if (result.vt == (VT_DISPATCH | VT_BYREF) && result.ppdispVal && *result.ppdispVal)
    {
        *out = *result.ppdispVal;
        (*out)->AddRef();
    }
    VariantClear(&result);
    if (!*out)
        return Fail(ex, L"CallTool did not return an object");
    return S_OK;
}
