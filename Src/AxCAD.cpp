//==============================================================================
//  File         AxCAD.cpp
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      CAxView: the control itself (COM interfaces, window, persistence, events)
//
//  Description  Contents, in order: the type library loader; the connection points (events and
//               property notifications); construction and the interface table (with aggregation);
//               IDispatch (Invoke handles Dir, Port, Dock (Full window), Init, CallTool
//               and the text map); the OLE interfaces a container needs for an in-place control;
//               persistence; the window procedure; and the glue to CadLogic and CadMcp (starting,
//               connecting, events); and standalone mode at the end of the file (an object created
//               without a container gets its own thread, frame window and message loop). Most of
//               the OLE interfaces are required by the container but
//               need little work here: the CAD draws in its own window, the control is only its
//               holder.
//
//  Used by      Excel (through COM); created by CFactory in AxCADCom.cpp
//  Depends on   AxCAD.h and the three helpers it includes
//  Threading    Apartment threaded. Mcp2Com notifications from another thread are queued and
//               raised on the UI thread. In standalone mode (no container) the frame thread owns the
//               frame window and the CAD handling and raises the events itself, straight into
//               the client's sink; the MCP connection and CallTool stay on the caller's thread.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
#include "AxCAD.h"
#include <commdlg.h>
#include <shellapi.h>
#include <wincodec.h>
#pragma comment(lib, "comdlg32.lib")
static HRESULT InitFail(EXCEPINFO* ex, HRESULT hr, const wchar_t* lpcwstrStage); // defined below, used by the CAD property

// Compares two GUIDs.
#define SAMEIID(a, b) InlineIsEqualGUID(a, b)
// asked of another control of this module by CadHost (the sheet hands us its IDispatch): the answer is that control's own IDispatch
static const GUID IID_AxCadHost = { 0x5d1b7e40, 0x3c2a, 0x4f18, { 0x9b, 0x6d, 0x7a, 0x0e, 0x4c, 0x8f, 0x2d, 0x91 } };

// Window class name of the control.
const WCHAR kAxWndClass[] = L"AxCAD";
#define WM_APP_CAD_START (WM_APP + 33) // posted after WM_APP_GET_EXCEL: the CAD starts only now, when the sheet has answered Starting (it may have set CadHost)
#define WM_APP_GET_EXCEL (WM_APP + 32) // posted when the window is made: the control tells the sheet it is starting (event Starting)
// Window class of the frame used in standalone mode.
const WCHAR kAuxWndClass[] = L"AxCADFrame";
// OLEMISC flags reported to the container (GetMiscStatus): recompose on resize, no linking inside,
// activate inside-out and when visible, and the client site is set before the object is loaded.
static const DWORD kMiscStatus = OLEMISC_RECOMPOSEONRESIZE | OLEMISC_CANTLINKINSIDE | OLEMISC_INSIDEOUT |
    OLEMISC_ACTIVATEWHENVISIBLE | OLEMISC_SETCLIENTSITEFIRST;
// Name of the stream used for IPersistStorage.
static const WCHAR kContents[] = L"Contents";
static const wchar_t* CadName(int nCad); // defined below, used by the status texts
static BOOL GetProp(IDispatch* pObj, const WCHAR* lpcwstrName, VARIANT* pOut); // defined below, reads a property of a reply
static IDispatch* GetObjProp(IDispatch* pObj, const wchar_t* lpcwstrName); // defined below, a property that is an object (AddRef'd), or NULL
static BSTR SheetRowText(IDispatch* pSheet, const wchar_t* lpcwstrRow); // defined below, the text of the sheet's row (Assembly.Name, Part.1.Name ...; SysFreeString it), or NULL
// Non-zero while the window class is registered.
static LONG g_lClassReg = 0;

// Loads the type library from this module's own resources (the TYPELIB resource in the .rc).
HRESULT AxLoadTypeLib(ITypeLib** ppLib)
{
    WCHAR path[MAX_PATH + 1];
    DWORD dwLen = GetModuleFileNameW((HMODULE)&__ImageBase, path, MAX_PATH);
    if (!dwLen || dwLen >= MAX_PATH)
        return E_FAIL;
    return LoadTypeLib(path, ppLib);
}

// Unregisters the window class; DllCanUnloadNow calls it before the module goes away.
void AxUnregisterWndClass()
{
    if (InterlockedExchange(&g_lClassReg, 0))
        UnregisterClassW(kAxWndClass, (HINSTANCE)&__ImageBase);
    UnregisterClassW(kAuxWndClass, (HINSTANCE)&__ImageBase); // fails harmlessly when it was never registered
}

// ---------------------------------------------------------------------------
// Connection point for _DAxCADEvents
// ---------------------------------------------------------------------------

// Connection point: the sinks that were advised, up to kMax of them. One instance serves the events
// interface, another IPropertyNotifySink.
CConnPoint::CConnPoint()
{
    m_pOwner = NULL;
    m_dwNext = 0;
    m_piid = &DIID__DAxCADEvents;
    for (int nI = 0; nI < kMax; nI++)
    {
        m_sink[nI] = NULL;
        m_cookie[nI] = 0;
    }
}

// Events interface (the default of the constructor).
void CConnPoint::Init(CAxView* pOwner)
{
    m_pOwner = pOwner;
}

// Same class, serving IPropertyNotifySink.
void CConnPoint::InitNotify(CAxView* pOwner)
{
    m_pOwner = pOwner;
    m_piid = &IID_IPropertyNotifySink;
}

// Releases every sink.
void CConnPoint::Clear()
{
    for (int nI = 0; nI < kMax; nI++)
    {
        if (m_sink[nI])
        {
            m_sink[nI]->Release();
            m_sink[nI] = NULL;
        }
        m_cookie[nI] = 0;
    }
}

// The connection point is part of the control: AddRef and Release go to the control.
STDMETHODIMP CConnPoint::QueryInterface(REFIID riid, void** ppv)
{
    if (!ppv)
        return E_POINTER;
    if (SAMEIID(riid, IID_IUnknown) || SAMEIID(riid, IID_IConnectionPoint))
    {
        *ppv = static_cast<IConnectionPoint*>(this);
        AddRef();
        return S_OK;
    }
    *ppv = NULL;
    return E_NOINTERFACE;
}

// The connection point has no count of its own: AddRef and Release go to the control that owns it.
STDMETHODIMP_(ULONG) CConnPoint::AddRef()
{
    return m_pOwner ? ((IDispatch*)m_pOwner)->AddRef() : 1;
}

STDMETHODIMP_(ULONG) CConnPoint::Release()
{
    return m_pOwner ? ((IDispatch*)m_pOwner)->Release() : 1;
}

// The interface this point serves.
STDMETHODIMP CConnPoint::GetConnectionInterface(IID* pIid)
{
    if (!pIid)
        return E_POINTER;
    *pIid = *m_piid;
    return S_OK;
}

// The owning control.
STDMETHODIMP CConnPoint::GetConnectionPointContainer(IConnectionPointContainer** ppCpc)
{
    if (!ppCpc)
        return E_POINTER;
    return m_pOwner ? ((IDispatch*)m_pOwner)->QueryInterface(IID_IConnectionPointContainer, (void**)ppCpc) : E_UNEXPECTED;
}

// Adds a sink after checking that it supports IDispatch (or IPropertyNotifySink). Returns a cookie,
// CONNECT_E_ADVISELIMIT when kMax sinks are in use.
STDMETHODIMP CConnPoint::Advise(IUnknown* pUnk, DWORD* pdwCookie)
{
    if (!pUnk || !pdwCookie)
        return E_POINTER;
    *pdwCookie = 0;
    IUnknown* pCheck = NULL;
    if (FAILED(pUnk->QueryInterface(m_piid == &IID_IPropertyNotifySink ? IID_IPropertyNotifySink : IID_IDispatch, (void**)&pCheck)))
        return CONNECT_E_CANNOTCONNECT;
    pCheck->Release();
    for (int nI = 0; nI < kMax; nI++)
    {
        if (!m_sink[nI])
        {
            pUnk->AddRef();
            m_sink[nI] = pUnk;
            m_cookie[nI] = ++m_dwNext;
            *pdwCookie = m_cookie[nI];
            return S_OK;
        }
    }
    return CONNECT_E_ADVISELIMIT;
}

// Removes the sink with that cookie.
STDMETHODIMP CConnPoint::Unadvise(DWORD dwCookie)
{
    for (int nI = 0; nI < kMax; nI++)
    {
        if (m_sink[nI] && m_cookie[nI] == dwCookie)
        {
            IUnknown* pUnk = m_sink[nI];
            m_sink[nI] = NULL;
            m_cookie[nI] = 0;
            pUnk->Release();
            return S_OK;
        }
    }
    return CONNECT_E_NOCONNECTION;
}

// Not implemented.
STDMETHODIMP CConnPoint::EnumConnections(IEnumConnections** ppEnum)
{
    if (ppEnum)
        *ppEnum = NULL;
    return E_NOTIMPL;
}

// IPropertyNotifySink::OnChanged for one property: tells the container that the control has to be
// saved again.
HRESULT CConnPoint::FireChanged(DISPID dispid)
{
    IPropertyNotifySink* list[kMax];
    int nCount = 0;
    for (int nI = 0; nI < kMax; nI++)
    {
        IPropertyNotifySink* pSink = NULL;
        if (m_sink[nI] && SUCCEEDED(m_sink[nI]->QueryInterface(IID_IPropertyNotifySink, (void**)&pSink)))
            list[nCount++] = pSink;
    }
    for (int nK = 0; nK < nCount; nK++)
    {
        list[nK]->OnChanged(dispid);
        list[nK]->Release();
    }
    return S_OK;
}

// Takes AddRef'd IDispatch pointers first, so a handler that unsubscribes while
// it runs cannot pull a sink out from under the loop.
HRESULT CConnPoint::FireMcpEvent(BSTR name, VARIANT* payload)
{
    IDispatch* list[kMax];
    int nCount = 0;
    for (int nI = 0; nI < kMax; nI++)
    {
        IDispatch* pDisp = NULL;
        if (m_sink[nI] && SUCCEEDED(m_sink[nI]->QueryInterface(IID_IDispatch, (void**)&pDisp)))
            list[nCount++] = pDisp;
    }
    for (int nK = 0; nK < nCount; nK++)
    {
        VARIANT args[2];
        VARIANT none;
        VariantInit(&none);
        VariantInit(&args[0]);
        VariantInit(&args[1]);
        args[0].vt = VT_VARIANT | VT_BYREF; // OnEvent takes payload by reference: the handler may change it
        args[0].pvarVal = payload ? payload : &none;
        args[1].vt = VT_BSTR;
        args[1].bstrVal = name;
        DISPPARAMS params;
        params.rgvarg = args;
        params.rgdispidNamedArgs = NULL;
        params.cArgs = 2;
        params.cNamedArgs = 0;
        list[nK]->Invoke(2, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &params, NULL, NULL, NULL);
        list[nK]->Release();
    }
    return S_OK;
}

// ---------------------------------------------------------------------------
// Construction, identity
// ---------------------------------------------------------------------------

// Constructor: reference count 1, 2 x 1.5 inch default size, the Full window callback wired to the logic, and
// the object counted in g_lObjects.
CAxView::CAxView()
{
    m_pSes = new CadSession;
    m_bHosted = FALSE;
    m_lRef = 1;
    m_pOuter = NULL;
    m_inner.m_pOwner = this;
    Logic().SetDockNotify(&CAxView::DockChanged, this);
    m_hWnd = NULL;
    m_pSite = NULL;
    m_pIPSite = NULL;
    m_pFrame = NULL;
    m_pDoc = NULL;
    m_pAdvHolder = NULL;
    m_pViewSink = NULL;
    m_pDataAdvise = NULL;
    m_dwViewAspects = 0;
    m_dwViewAdvf = 0;
    m_pStg = NULL;
    m_pTypeInfo = NULL;
    m_rcPos.left = m_rcPos.top = 0;
    m_rcPos.right = m_rcPos.bottom = 0;
    m_sizeExtent.cx = 5080; // 2 inches by 1.5 inches, in HIMETRIC units
    m_sizeExtent.cy = 3810;
    m_nParts = 0;
    m_nPartCount = 0;
    m_nOpenPart = 0;
    m_nLastCell = 0;
    m_nBuildStart = -1;
    m_nMenuCell = -2;
    m_lpwszOpenFile = NULL;
    m_bInPlace = FALSE;
    m_bUIActive = FALSE;
    m_bDirty = FALSE;
    m_bAutoStarted = FALSE;
    m_bstrCad = NULL; //
    m_nLastCad = 0;
    m_bstrPic = NULL;
    m_bWhite = FALSE;
    m_bDrawn = FALSE;
    m_nSaveTicks = 0;
    m_hPic = NULL;
    m_bPicTried = FALSE;
    m_nPicCad = -1;
    m_nPartCad = -1;
    for (int nP = 0; nP < kPartPics; nP++)
    {
        m_bstrPart[nP] = NULL;
        m_hPart[nP] = NULL;
        m_bPartTried[nP] = FALSE;
        m_szPartName[nP][0] = 0;
    }
    m_nFreeze = 0;
    m_sim.bRun = FALSE;
    m_sim.bSent = FALSE;
    m_sim.lpwszBody = NULL;
    m_sim.pApp = NULL;
    m_mcpServer = NULL;
    m_bPlain = FALSE; // set from the CAD property (ApplyCad)
    m_lScanPort = 0;
    m_nFoTicks = 0;
    m_pApp = NULL;
    m_pBook = NULL;
    m_pSheet = NULL;
    m_pExcel = NULL;
    m_bExcelAsked = FALSE;
    m_dwUiThread = GetCurrentThreadId();
    m_hAuxThread = NULL;
    m_hAuxUp = NULL;
    m_hAuxReady = NULL;
    m_hAux = NULL;
    m_bScClosed = 0;
    m_evHead = NULL;
    m_evTail = NULL;
    m_evPosted = 0;
    m_evOpen = 1;
    InitializeCriticalSection(&m_evLock);
    m_cp.Init(this);
    m_cpNotify.InitNotify(this);
    Logic().SetFreePortFn(&CAxView::FreePort, this);
    InterlockedIncrement(&g_lObjects);
}

// The control asks the Mcp2Com class it is configured for (a CLSID, a ProgID, or the in-proc one) for a free port;
// the port stays reserved for 30 seconds, long enough for the CAD to start listening on it.
long CAxView::FreePort(void* ctx, long lMin, long lMax)
{
    CAxView* pThis = (CAxView*)ctx;
    return CadMcp::FindFreePort(pThis->m_mcpServer, lMin, lMax, 30);
}

// Destructor, in this order: destroy the window, close MCP, stop accepting events, release
// everything the container gave us. The last control in the process releases the shared Mcp2Com
// port server.
CAxView::~CAxView()
{
    LeaveSharedSession();
    StopSim(FALSE);
    if (m_hAuxThread)
        StopStandalone();
    if (m_hWnd && IsWindow(m_hWnd))
        DestroyWindow(m_hWnd);
    Mcp().Close();
    InterlockedExchange(&m_evOpen, 0);
    DrainEvents(false);
    DeleteCriticalSection(&m_evLock);
    SysFreeString(m_mcpServer);
    m_mcpServer = NULL;
    SysFreeString(m_bstrCad); //
    m_bstrCad = NULL;
    SysFreeString(m_bstrPic);
    m_bstrPic = NULL;
    if (m_hPic)
        DeleteObject(m_hPic);
    m_hPic = NULL;
    for (int nP = 0; nP < kPartPics; nP++)
    {
        SysFreeString(m_bstrPart[nP]);
        m_bstrPart[nP] = NULL;
        if (m_hPart[nP])
            DeleteObject(m_hPart[nP]);
        m_hPart[nP] = NULL;
    }
    if (m_pApp)
    {
        m_pApp->Release();
        m_pApp = NULL;
    }
    if (m_pBook)
    {
        m_pBook->Release();
        m_pBook = NULL;
    }
    if (m_pSheet)
    {
        m_pSheet->Release();
        m_pSheet = NULL;
    }
    if (m_pExcel)
    {
        m_pExcel->Release();
        m_pExcel = NULL;
    }
    Logic().Shutdown();
    m_cp.Clear();
    m_cpNotify.Clear();
    ReleaseSites();
    if (m_pAdvHolder)
        m_pAdvHolder->Release();
    if (m_pViewSink)
        m_pViewSink->Release();
    if (m_pDataAdvise)
        m_pDataAdvise->Release();
    if (m_pStg)
        m_pStg->Release();
    if (m_pTypeInfo)
        m_pTypeInfo->Release();
    if (InterlockedDecrement(&g_lObjects) == 0)
        CadMcp::ReleasePortServer(); // the last control in this process lets go of the shared Mcp2Com server
    AxObjectsChanged(); // an out-of-process server ends when nothing is left
    delete m_pSes;
    m_pSes = NULL;
}

// Releases the container's sites (frame, document window, in-place site, client site).
void CAxView::ReleaseSites()
{
    if (m_pFrame)
    {
        m_pFrame->Release();
        m_pFrame = NULL;
    }
    if (m_pDoc)
    {
        m_pDoc->Release();
        m_pDoc = NULL;
    }
    if (m_pIPSite)
    {
        m_pIPSite->Release();
        m_pIPSite = NULL;
    }
    if (m_pSite)
    {
        m_pSite->Release();
        m_pSite = NULL;
    }
}

// IUnknown: delegates to the outer object when aggregated, otherwise it is the real one. The inner
// (non-delegating) versions follow.
STDMETHODIMP CAxView::QueryInterface(REFIID riid, void** ppv)
{
    return m_pOuter ? m_pOuter->QueryInterface(riid, ppv) : InnerQueryInterface(riid, ppv);
}

// The control's IUnknown for the outside: with aggregation the calls go to the outer object, else to the control's own inner IUnknown.
STDMETHODIMP_(ULONG) CAxView::AddRef()
{
    return m_pOuter ? m_pOuter->AddRef() : InnerAddRef();
}

STDMETHODIMP_(ULONG) CAxView::Release()
{
    return m_pOuter ? m_pOuter->Release() : InnerRelease();
}

// The inner IUnknown: calls the real implementation.
STDMETHODIMP CInnerUnknown::QueryInterface(REFIID riid, void** ppv)
{
    return m_pOwner->InnerQueryInterface(riid, ppv);
}

// (the counting calls of the inner IUnknown go to the control's own count)
STDMETHODIMP_(ULONG) CInnerUnknown::AddRef()
{
    return m_pOwner->InnerAddRef();
}

STDMETHODIMP_(ULONG) CInnerUnknown::Release()
{
    return m_pOwner->InnerRelease();
}

// The interface table: every interface the control offers, selected by IID. The events
// dispinterface answers with IDispatch.
HRESULT CAxView::InnerQueryInterface(REFIID riid, void** ppv)
{
    void* p = NULL;
    if (!ppv)
        return E_POINTER;
    if (SAMEIID(riid, IID_IUnknown))
    {
        *ppv = static_cast<IUnknown*>(&m_inner);
        InnerAddRef();
        return S_OK;
    }
    if (SAMEIID(riid, IID_IDispatch) || SAMEIID(riid, DIID__DAxCAD))
        p = static_cast<IDispatch*>(this);
    else if (SAMEIID(riid, IID_IOleObject))
        p = static_cast<IOleObject*>(this);
    else if (SAMEIID(riid, IID_IOleControl))
        p = static_cast<IOleControl*>(this);
    else if (SAMEIID(riid, IID_IOleWindow) || SAMEIID(riid, IID_IOleInPlaceObject))
        p = static_cast<IOleInPlaceObject*>(this);
    else if (SAMEIID(riid, IID_IOleInPlaceActiveObject))
        p = static_cast<IOleInPlaceActiveObject*>(this);
    else if (SAMEIID(riid, IID_IViewObject) || SAMEIID(riid, IID_IViewObject2))
        p = static_cast<IViewObject2*>(this);
    else if (SAMEIID(riid, IID_IPersist) || SAMEIID(riid, IID_IPersistStreamInit))
        p = static_cast<IPersistStreamInit*>(this);
    else if (SAMEIID(riid, IID_IPersistStorage))
        p = static_cast<IPersistStorage*>(this);
    else if (SAMEIID(riid, IID_IDataObject))
        p = static_cast<IDataObject*>(this);
    else if (SAMEIID(riid, IID_IProvideClassInfo) || SAMEIID(riid, IID_IProvideClassInfo2))
        p = static_cast<IProvideClassInfo2*>(this);
    else if (SAMEIID(riid, IID_IConnectionPointContainer))
        p = static_cast<IConnectionPointContainer*>(this);
    else if (SAMEIID(riid, IID_AxCadHost))
        p = static_cast<IDispatch*>(this);
    if (!p)
    {
        *ppv = NULL;
        return E_NOINTERFACE;
    }
    *ppv = p;
    AddRef();
    return S_OK;
}

// Reference counting; the last Release deletes the object.
ULONG CAxView::InnerAddRef()
{
    return (ULONG)InterlockedIncrement(&m_lRef);
}

// The control's own Release: the last one deletes it.
ULONG CAxView::InnerRelease()
{
    LONG lRef = InterlockedDecrement(&m_lRef);
    if (lRef == 0)
    {
        m_lRef = 1000; // guards against re-entry while the destructor runs
        delete this;
        return 0;
    }
    return (ULONG)lRef;
}

// ---------------------------------------------------------------------------
// IDispatch
// ---------------------------------------------------------------------------

// One type information: the control's dispinterface, from the type library in this module's
// resources.
STDMETHODIMP CAxView::GetTypeInfoCount(UINT* pn)
{
    if (!pn)
        return E_POINTER;
    *pn = 1;
    return S_OK;
}

// Loads (once) the type information of the control's dispinterface.
HRESULT CAxView::GetTI(ITypeInfo** ppInfo)
{
    if (!m_pTypeInfo)
    {
        ITypeLib* lib = NULL;
        HRESULT hr = AxLoadTypeLib(&lib);
        if (FAILED(hr))
            return hr;
        hr = lib->GetTypeInfoOfGuid(DIID__DAxCAD, &m_pTypeInfo);
        lib->Release();
        if (FAILED(hr))
            return hr;
    }
    m_pTypeInfo->AddRef();
    *ppInfo = m_pTypeInfo;
    return S_OK;
}

// IDispatch::GetTypeInfo.
STDMETHODIMP CAxView::GetTypeInfo(UINT nIndex, LCID, ITypeInfo** ppInfo)
{
    if (!ppInfo)
        return E_POINTER;
    *ppInfo = NULL;
    if (nIndex != 0)
        return DISP_E_BADINDEX;
    return GetTI(ppInfo);
}

// Name to id: taken from the type library.
STDMETHODIMP CAxView::GetIDsOfNames(REFIID, LPOLESTR* names, UINT nCount, LCID, DISPID* ids)
{
    ITypeInfo* info = NULL;
    HRESULT hr = GetTI(&info);
    if (FAILED(hr))
        return hr;
    hr = info->GetIDsOfNames(names, nCount, ids);
    info->Release();
    return hr;
}

// The workbook has one CAD: controls that share the CAD side (the same CadSession) share its choice. A choice made in another control (the menu, the
// CAD property) is the CAD property of this one too; without this a control that was not asked would still name, save and start the CAD it had
// before. Does nothing when this control has its CAD to itself or when no CAD is set in the shared side.
void CAxView::SyncCadFromSession()
{
    if (!m_pSes || m_pSes->refs <= 1)
        return;
    int nCad = Logic().Cad();
    if (nCad < 1 || nCad > MAX_CADS)
        return;
    const wchar_t* lpcwstrName = CadName(nCad);
    if (m_bstrCad && lstrcmpiW(m_bstrCad, lpcwstrName) == 0)
        return;
    SysFreeString(m_bstrCad);
    m_bstrCad = SysAllocString(lpcwstrName);
    m_nLastCad = nCad;
    m_bPlain = !CadLogic::PortOwn(nCad);
    m_bDirty = TRUE;
    RefreshPartCount(); // another CAD has its own bag, so its own number of parts
}

// The CAD property is "None": no CAD on purpose (not the same as empty, which means the default CAD of the registry).
BOOL CAxView::IsNoneCad()
{
    SyncCadFromSession();
    return m_bstrCad && lstrcmpiW(m_bstrCad, L"None") == 0;
}

// reads the CAD property (the name of a CAD, any case) into the logic; anything else is "not set".
void CAxView::ApplyCad()
{
    int nCad = CadLogic::CadByName(m_bstrCad); // the names come from the registry
    Logic().SetCad(nCad);
    if (nCad)
        m_nLastCad = nCad; // CADLastUsed: the last CAD that was set; it stays when the CAD is set to none
    m_bPlain = nCad && !CadLogic::PortOwn(nCad); // a CAD whose ::Program args: line has no <<Port>> is started without a port
}

// text helpers for the CAD action texts (no CRT).
// The first non-empty line of a text, trimmed (new[]; the caller frees it with delete[]); NULL when there is none.
static wchar_t* FirstLine(const wchar_t* lpcwstrText)
{
    int nS = 0, nE, nI;
    wchar_t* lpwszOut;
    if (!lpcwstrText)
        return NULL;
    while (lpcwstrText[nS] == L' ' || lpcwstrText[nS] == L'\t' || lpcwstrText[nS] == L'\r' || lpcwstrText[nS] == L'\n')
        nS++;
    nE = nS;
    while (lpcwstrText[nE] && lpcwstrText[nE] != L'\r' && lpcwstrText[nE] != L'\n')
        nE++;
    while (nE > nS && (lpcwstrText[nE - 1] == L' ' || lpcwstrText[nE - 1] == L'\t'))
        nE--;
    if (nE == nS)
        return NULL;
    lpwszOut = new wchar_t[nE - nS + 1];
    if (!lpwszOut)
        return NULL;
    for (nI = 0; nI < nE - nS; nI++)
        lpwszOut[nI] = lpcwstrText[nS + nI];
    lpwszOut[nE - nS] = 0;
    return lpwszOut;
}

// TRUE when lpcwstrText starts with the token lpcwstrTok (case sensitive).
static BOOL MatchAt(const wchar_t* lpcwstrText, const wchar_t* lpcwstrTok)
{
    while (*lpcwstrTok)
    {
        if (*lpcwstrText != *lpcwstrTok)
            return FALSE;
        lpcwstrText++;
        lpcwstrTok++;
    }
    return TRUE;
}

// The first place of lpcwstrTok in lpcwstrText, or NULL.
static const wchar_t* FindText(const wchar_t* lpcwstrText, const wchar_t* lpcwstrTok)
{
    for (; *lpcwstrText; lpcwstrText++)
    {
        if (MatchAt(lpcwstrText, lpcwstrTok))
            return lpcwstrText;
    }
    return NULL;
}

// Every lpcwstrTok in lpwszSrc replaced by lpcwstrVal. The new text is returned, lpwszSrc is freed (NULL on no memory).
static wchar_t* ReplaceAll(wchar_t* lpwszSrc, const wchar_t* lpcwstrTok, const wchar_t* lpcwstrVal)
{
    int nTok = lstrlenW(lpcwstrTok), nVal = lstrlenW(lpcwstrVal), nSrc = lstrlenW(lpwszSrc), nCnt = 0, nI, nO = 0;
    wchar_t* lpwszOut;
    for (nI = 0; nI < nSrc;)
    {
        if (MatchAt(lpwszSrc + nI, lpcwstrTok))
        {
            nCnt++;
            nI += nTok;
        }
        else
            nI++;
    }
    if (!nCnt)
        return lpwszSrc;
    lpwszOut = new wchar_t[nSrc + nCnt * nVal + 1];
    if (!lpwszOut)
    {
        delete[] lpwszSrc;
        return NULL;
    }
    for (nI = 0; nI < nSrc;)
    {
        if (MatchAt(lpwszSrc + nI, lpcwstrTok))
        {
            for (int nK = 0; nK < nVal; nK++)
                lpwszOut[nO++] = lpcwstrVal[nK];
            nI += nTok;
        }
        else
            lpwszOut[nO++] = lpwszSrc[nI++];
    }
    lpwszOut[nO] = 0;
    delete[] lpwszSrc;
    return lpwszOut;
}

// the MCP command line of a CAD: the first line of its ::McpCommand action text, with <<Dir>> (the folder of the program), <<Port>>
// and <<AllowPath>> ( --allow-path "<folder>" when lpcwstrAllowDir is given, else nothing) replaced. NULL when the CAD has no such text,
// or the text needs a port and there is none (free it with SysFreeString).
BSTR CAxView::McpCommandText(int nCad, long lPort, const wchar_t* lpcwstrAllowDir)
{
    BSTR bstrAct = CadLogic::ActionGet(nCad, L":McpCommand");
    wchar_t* lpwszCmd = FirstLine(bstrAct);
    wchar_t exe[MAX_PATH], num[16];
    wchar_t* lpwszAllow;
    BSTR bstrOut;
    int nSlash = -1;
    SysFreeString(bstrAct);
    if (!lpwszCmd)
        return NULL;
    if (lPort <= 0 && FindText(lpwszCmd, L"<<Port>>"))
    {
        delete[] lpwszCmd;
        return NULL;
    }
    exe[0] = 0;
    if (nCad == Logic().Cad() && Logic().ResolvedExe())
        lstrcpynW(exe, Logic().ResolvedExe(), MAX_PATH);
    if (!exe[0])
        CadLogic::ReadCadPath(nCad, exe, MAX_PATH);
    if (!exe[0])
        CadLogic::DetectCadPath(nCad, exe, MAX_PATH);
    for (int nI = 0; exe[nI]; nI++)
    {
        if (exe[nI] == L'\\' || exe[nI] == L'/')
            nSlash = nI;
    }
    if (nSlash >= 0)
        exe[nSlash] = 0; // the folder of the program
    wsprintfW(num, L"%ld", lPort);
    lpwszCmd = ReplaceAll(lpwszCmd, L"<<Dir>>", exe);
    if (lpwszCmd)
        lpwszCmd = ReplaceAll(lpwszCmd, L"<<Port>>", num);
    if (lpwszCmd)
    {
        if (lpcwstrAllowDir && lpcwstrAllowDir[0])
        {
            lpwszAllow = new wchar_t[lstrlenW(lpcwstrAllowDir) + 20];
            if (lpwszAllow)
            {
                lstrcpyW(lpwszAllow, L" --allow-path \"");
                lstrcatW(lpwszAllow, lpcwstrAllowDir);
                lstrcatW(lpwszAllow, L"\"");
                lpwszCmd = ReplaceAll(lpwszCmd, L"<<AllowPath>>", lpwszAllow);
                delete[] lpwszAllow;
            }
        }
        else
            lpwszCmd = ReplaceAll(lpwszCmd, L"<<AllowPath>>", L"");
    }
    if (!lpwszCmd)
        return NULL;
    bstrOut = SysAllocString(lpwszCmd);
    delete[] lpwszCmd;
    return bstrOut;
}

// the tool call of an action text of a CAD (::Close, ::Discard): its first line is {"tool":"name","args":{...}}, as in the ::Image text.
// The tool name and its arguments are returned (new[], the caller frees them with delete[]); FALSE when the CAD has no such text.
static BOOL ToolCallText(int nCad, const wchar_t* lpcwstrLabel, wchar_t** ppTool, wchar_t** ppArgs)
{
    BSTR bstrAct = CadLogic::ActionGet(nCad, lpcwstrLabel);
    wchar_t* lpwszLine = FirstLine(bstrAct);
    const wchar_t* lpcwstrTool;
    const wchar_t* lpcwstrEnd;
    const wchar_t* lpcwstrArgs;
    int nLen, nI;
    SysFreeString(bstrAct);
    *ppTool = NULL;
    *ppArgs = NULL;
    if (!lpwszLine)
        return FALSE;
    lpcwstrTool = FindText(lpwszLine, L"\"tool\":\"");
    if (!lpcwstrTool)
    {
        delete[] lpwszLine;
        return FALSE;
    }
    lpcwstrTool += 8;
    lpcwstrEnd = lpcwstrTool;
    while (*lpcwstrEnd && *lpcwstrEnd != L'"')
        lpcwstrEnd++;
    nLen = (int)(lpcwstrEnd - lpcwstrTool);
    *ppTool = new wchar_t[nLen + 1];
    if (!*ppTool)
    {
        delete[] lpwszLine;
        return FALSE;
    }
    for (nI = 0; nI < nLen; nI++)
        (*ppTool)[nI] = lpcwstrTool[nI];
    (*ppTool)[nLen] = 0;
    lpcwstrArgs = FindText(lpcwstrEnd, L"\"args\":");
    if (lpcwstrArgs)
    {
        lpcwstrArgs += 7;
        nLen = lstrlenW(lpcwstrArgs);
        while (nLen > 0 && lpcwstrArgs[nLen - 1] == L' ')
            nLen--;
        if (nLen > 0 && lpcwstrArgs[nLen - 1] == L'}')
            nLen--; // the closing brace of the {"tool":...,"args":...} wrapper
        *ppArgs = new wchar_t[nLen + 1];
        if (*ppArgs)
        {
            for (nI = 0; nI < nLen; nI++)
                (*ppArgs)[nI] = lpcwstrArgs[nI];
            (*ppArgs)[nLen] = 0;
        }
    }
    else
    {
        *ppArgs = new wchar_t[3];
        if (*ppArgs)
            lstrcpyW(*ppArgs, L"{}");
    }
    delete[] lpwszLine;
    if (!*ppArgs)
    {
        delete[] *ppTool;
        *ppTool = NULL;
        return FALSE;
    }
    return TRUE;
}

// ends a running program (nCad: its CAD) without waiting for it. The window is hidden and released from
// Excel at once. The documents are closed here (DiscardDesign); the close of the program
// itself (the ::Close call, then WM_CLOSE) is handed to Mcp2Com's SpawnOutproc: the local server does it on its own, also after
// Excel has gone. If that cannot be done, the window is closed the plain way.
void CAxView::CloseCadAway(int nCad)
{
    BSTR bstrCmd;
    wchar_t* lpwszTool = NULL;
    wchar_t* lpwszArgs = NULL;
    long lPort = CadLogic::PortScan(nCad) ? m_lScanPort : Logic().Port(); // before EndSessionTake forgets it
    HWND hOld;
    HRESULT hr = E_FAIL;
    Logic().HideCad();
    Logic().DetachHidden();
    // the MCP command line (::McpCommand) and the close call (::Close) are texts of the CAD, in its CAD actions
    bstrCmd = McpCommandText(nCad, lPort, NULL);
    if (bstrCmd && !ToolCallText(nCad, L":Close", &lpwszTool, &lpwszArgs))
    {
        SysFreeString(bstrCmd);
        bstrCmd = NULL;
    }
    DiscardDesign(nCad); // the documents close here, while Excel is still there (the close below happens after Excel has gone)
    hOld = Logic().EndSessionTake();
    if (bstrCmd)
        hr = Mcp().SpawnCall(bstrCmd, lpwszTool, lpwszArgs, hOld, WM_CLOSE);
    Mcp().Close();
    m_lScanPort = 0;
    SysFreeString(bstrCmd);
    delete[] lpwszTool;
    delete[] lpwszArgs;
    if (FAILED(hr) && hOld)
        PostMessageW(hOld, WM_CLOSE, 0, 0);
}

// The CAD was changed while a program runs. The running program is closed (CloseCadAway), then the program of the new CAD
// is started. Its Ready event follows when its window is there.
void CAxView::SwitchRunning(int nOldCad)
{
    HWND hDest = m_hAux ? m_hAux : m_hWnd;
    Logic().KeepClipForSwitch(); // the clip window stays, showing the old program's last picture until the new one is embedded
    CloseCadAway(nOldCad);
    { wchar_t sayLoad[200]; wsprintfW(sayLoad, L"Loading %s... please wait", CadName(Logic().Cad())); Say(sayLoad, FALSE); }
    if (FAILED(Logic().Start(hDest, m_bPlain ? false : true)))
        Logic().DropClipPicture();
    FireCad(L"CadChanged", m_bstrCad); // Ready follows when its window is up
}

// fires OnEvent(name, payload) with the CAD text (the name of the CAD, or what the script gave) as the payload.
void CAxView::FireCad(const wchar_t* lpcwstrEvent, const wchar_t* lpcwstrCad)
{
    VARIANT v;
    VariantInit(&v);
    v.vt = VT_BSTR;
    v.bstrVal = SysAllocString(lpcwstrCad ? lpcwstrCad : L"");
    ReportMcp(lpcwstrEvent, &v);
    VariantClear(&v);
}

// the Config window. One row per CAD: a tick (in use), the path of its program and Browse. A tick is kept as the registry
// Path of that CAD (an untick clears it). The path shown is the registry one, or else the one the install key points to.
struct CfgData
{
    int nSheetCad;          // The CAD the sheet asks for (0 = none)
    wchar_t path[MAX_CADS][MAX_PATH];
    void (*pfnOther)(void*); // opens the statistics window; NULL when this window was opened from it (the button is off)
    void* pCtx;
};

// The most labels the Build menu lists.
static const int kMaxLabels = 40;

static const UINT_PTR kSimTimer = 0x5C51; // steps a simulation
static const UINT_PTR kStatusTimer = 0x5C52; // clears a status text
static const UINT_PTR kFileOpenTimer = 0x5C53; // waits for the CAD's own document before FileOpen (a CAD with a ::HasDoc text)
static const UINT_PTR kSaveTimer = 0x5C54; // Save Compact: waits for the white picture to be drawn, then saves
static const UINT_PTR kReleaseTimer = 0x5C55; // a moment after a call to the CAD: makes Excel the foreground window again

// The name of a CAD by its number (1..MAX_CADS): the CAD list of the registry has it.
static const wchar_t* CadName(int nCad)
{
    return CadLogic::CadName(nCad);
}

// Config window: the Browse button of row nRow (0..). Asks for the program of that CAD with the file dialog (starting in the folder of the path the row
// shows, the file name offered is the exe: line of the CAD's ::Program text), puts the path in the row and ticks it. FALSE when the user cancels.
static BOOL CfgBrowse(HWND hDlg, int nRow)
{
    wchar_t file[MAX_PATH];
    wchar_t dir[MAX_PATH];
    OPENFILENAMEW ofn;
    file[0] = 0;
    // The dialog starts in the folder of the path shown in the row (when it names a folder that exists).
    GetDlgItemTextW(hDlg, IDC_CFG_CAD1_PATH + 3 * nRow, dir, MAX_PATH);
    int nSlash = -1;
    for (int nI = 0; dir[nI]; nI++)
        if (dir[nI] == L'\\' || dir[nI] == L'/')
            nSlash = nI;
    if (nSlash > 0)
        dir[nSlash] = 0;
    else
        dir[0] = 0;
    DWORD dwAttr = dir[0] ? GetFileAttributesW(dir) : INVALID_FILE_ATTRIBUTES;
    if (dwAttr == INVALID_FILE_ATTRIBUTES || !(dwAttr & FILE_ATTRIBUTE_DIRECTORY))
        dir[0] = 0;
    wchar_t exeName[130];
    wchar_t filt[320];
    wchar_t selTitle[160];
    CadLogic::ExeName(nRow + 1, exeName, 130); // the file name from the exe: line of the ::Program text
    if (!exeName[0])
        lstrcpyW(exeName, L"*.exe");
    {
        // "<exe>\0<exe>\0Programs (*.exe)\0*.exe\0\0"
        const wchar_t* lpcwstrAll = L"Programs (*.exe)";
        int nF = 0;
        for (int nTwice = 0; nTwice < 2; nTwice++)
        {
            for (int nI = 0; exeName[nI]; nI++)
                filt[nF++] = exeName[nI];
            filt[nF++] = 0;
        }
        for (int nI = 0; lpcwstrAll[nI]; nI++)
            filt[nF++] = lpcwstrAll[nI];
        filt[nF++] = 0;
        lstrcpyW(filt + nF, L"*.exe");
        nF += 5;
        filt[nF++] = 0;
        filt[nF] = 0;
    }
    wsprintfW(selTitle, L"Select %s", exeName);
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hDlg;
    ofn.lpstrFilter = filt;
    ofn.lpstrFile = file;
    ofn.nMaxFile = MAX_PATH;
    ofn.lpstrInitialDir = dir[0] ? dir : NULL;
    ofn.lpstrTitle = selTitle;
    ofn.Flags = OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_HIDEREADONLY | OFN_NOCHANGEDIR;
    if (!GetOpenFileNameW(&ofn) || !file[0])
        return FALSE;
    SetDlgItemTextW(hDlg, IDC_CFG_CAD1_PATH + 3 * nRow, file);
    CheckDlgButton(hDlg, IDC_CFG_CAD1_CHK + 3 * nRow, BST_CHECKED);
    return TRUE;
}

// The rows of the Config dialog (IDD_CONFIG in the resource): one for each CAD slot it shows, each row three controls. Below MAX_CADS only when the dialog has fewer rows.
static const int kCfgRows = 3;

// Dialog procedure of the Config window (IDD_CONFIG): on each row the check box (the CAD is available on this computer), the path of its program and
// Browse. A row of a CAD without a path is filled with what DetectCadPath finds, but not ticked: the user decides. OK writes the ticked paths
// to the registry (CadLogic::SetCadPath) and clears the unticked ones; the Stats button opens the Stats window.
static INT_PTR CALLBACK CfgProc(HWND hDlg, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
    switch (uMsg)
    {
    case WM_INITDIALOG:
    {
        CfgData* pData = (CfgData*)lParam;
        wchar_t note[512];
        BOOL bSheetTicked = FALSE;
        SetWindowLongPtrW(hDlg, GWLP_USERDATA, (LONG_PTR)pData);
        for (int nRow = 0; nRow < kCfgRows; nRow++)
        {
            wchar_t path[MAX_PATH];
            CadLogic::ReadCadPath(nRow + 1, path, MAX_PATH);
            BOOL bTick = path[0] != 0;
            if (!bTick)
                CadLogic::DetectCadPath(nRow + 1, path, MAX_PATH); // shown, not ticked: the user decides
            SetDlgItemTextW(hDlg, IDC_CFG_CAD1_PATH + 3 * nRow, path);
            CheckDlgButton(hDlg, IDC_CFG_CAD1_CHK + 3 * nRow, bTick ? BST_CHECKED : BST_UNCHECKED);
            if (bTick && pData->nSheetCad == nRow + 1)
                bSheetTicked = TRUE;
        }
        if (pData->nSheetCad && !bSheetTicked)
        {
            lstrcpyW(note, CadName(pData->nSheetCad));
            lstrcatW(note, L" might not be set up properly, or does not exist on this computer.\r\n\r\n");
        }
        else
            note[0] = 0;
        lstrcatW(note, L"Please perform the one-time configuration of the AxCAD system for proper behavior on this computer. "
            L"Select the CAD systems available here by checking the appropriate box, and enter the path to the program (Browse).");
        SetDlgItemTextW(hDlg, IDC_CFG_NOTE, note);
        EnableWindow(GetDlgItem(hDlg, IDC_CFG_STATS), pData->pfnOther != NULL);
        return TRUE;
    }
    case WM_COMMAND:
    {
        int id = LOWORD(wParam);
        if (HIWORD(wParam) == BN_CLICKED && (id == IDC_CFG_CAD1_BROWSE || id == IDC_CFG_CAD2_BROWSE || id == IDC_CFG_CAD3_BROWSE))
        {
            CfgBrowse(hDlg, (id - IDC_CFG_CAD1_BROWSE) / 3);
            return TRUE;
        }
        if (HIWORD(wParam) == BN_CLICKED && (id == IDC_CFG_CAD1_CHK || id == IDC_CFG_CAD2_CHK || id == IDC_CFG_CAD3_CHK))
        {
            int nRow = (id - IDC_CFG_CAD1_CHK) / 3;
            wchar_t path[MAX_PATH];
            GetDlgItemTextW(hDlg, IDC_CFG_CAD1_PATH + 3 * nRow, path, MAX_PATH);
            if (IsDlgButtonChecked(hDlg, id) == BST_CHECKED && !path[0] && !CfgBrowse(hDlg, nRow))
                CheckDlgButton(hDlg, id, BST_UNCHECKED); // ticked without a program: ask, or undo the tick
            return TRUE;
        }
        if (HIWORD(wParam) == BN_CLICKED && id == IDC_CFG_STATS)
        {
            CfgData* pData = (CfgData*)GetWindowLongPtrW(hDlg, GWLP_USERDATA);
            if (pData && pData->pfnOther)
                pData->pfnOther(pData->pCtx);
            return TRUE;
        }
        if (id == IDOK)
        {
            for (int nRow = 0; nRow < kCfgRows; nRow++)
            {
                wchar_t path[MAX_PATH];
                GetDlgItemTextW(hDlg, IDC_CFG_CAD1_PATH + 3 * nRow, path, MAX_PATH);
                BOOL bTick = IsDlgButtonChecked(hDlg, IDC_CFG_CAD1_CHK + 3 * nRow) == BST_CHECKED && path[0];
                CadLogic::SetCadPath(nRow + 1, bTick ? path : L"");
            }
            EndDialog(hDlg, 1);
            return TRUE;
        }
        if (id == IDCANCEL)
        {
            EndDialog(hDlg, 0);
            return TRUE;
        }
        break;
    }
    }
    return FALSE;
}

// ---------------------------------------------------------------------------
// Simulate. The label's text: settings lines at the top (Low, High, Step, Cycles, Delay in ms, Home = number), then the step lines, in which
// <<Value>> stands for the current value. The value runs Low, Low+Step ... High and back down to Low, Cycles times; every value is one call to
// The CAD (how the lines are run depends on the CAD). Home (default Low)
// is sent last, also when the simulation is interrupted.
// ---------------------------------------------------------------------------

// A label whose name starts with Simulate is run by the control.
static BOOL IsSimLabel(const wchar_t* lpcwstrKey)
{
    static const wchar_t kName[] = L"Simulate";
    for (int nI = 0; kName[nI]; nI++)
        if (lpcwstrKey[nI] != kName[nI])
            return FALSE;
    return TRUE;
}

// A label line that starts with two colons (::FileOpen) has a name that starts with a colon: it is not shown in the Build / Simulate menu.
static BOOL IsHiddenLabel(const wchar_t* lpcwstrKey)
{
    return lpcwstrKey[0] == L':';
}

// A blank in the text of a build line: space, tab or CR.
static BOOL IsBlank(wchar_t ch)
{
    return ch == L' ' || ch == L'\t' || ch == L'\r';
}

// [-]digits[.digits] with blanks around, as thousandths (more than three decimals are cut). FALSE when the text is not a number.
static BOOL ParseMilli(const wchar_t* lpcwstr, int nLen, LONG* plOut)
{
    int nI = 0;
    LONG lSign = 1, lInt = 0, lFrac = 0;
    int nDigits = 0, nFrac = 0;
    while (nI < nLen && IsBlank(lpcwstr[nI]))
        nI++;
    if (nI < nLen && (lpcwstr[nI] == L'-' || lpcwstr[nI] == L'+'))
    {
        if (lpcwstr[nI] == L'-')
            lSign = -1;
        nI++;
    }
    while (nI < nLen && lpcwstr[nI] >= L'0' && lpcwstr[nI] <= L'9')
    {
        if (lInt < 2000000)
            lInt = lInt * 10 + (lpcwstr[nI] - L'0');
        nDigits++;
        nI++;
    }
    if (nI < nLen && lpcwstr[nI] == L'.')
    {
        nI++;
        while (nI < nLen && lpcwstr[nI] >= L'0' && lpcwstr[nI] <= L'9')
        {
            if (nFrac < 3)
            {
                lFrac = lFrac * 10 + (lpcwstr[nI] - L'0');
                nFrac++;
            }
            nDigits++;
            nI++;
        }
    }
    while (nFrac < 3)
    {
        lFrac *= 10;
        nFrac++;
    }
    while (nI < nLen && IsBlank(lpcwstr[nI]))
        nI++;
    if (nDigits == 0 || nI != nLen || lInt >= 2000000)
        return FALSE;
    *plOut = lSign * (lInt * 1000 + lFrac);
    return TRUE;
}

// Thousandths as text: 12500 -> 12.5, -5000 -> -5. lpwszOut holds at least 24 characters.
static void FormatMilli(LONG lVal, wchar_t* lpwszOut)
{
    LONG lAbs = lVal < 0 ? -lVal : lVal;
    LONG lFrac = lAbs % 1000;
    int nLen = wsprintfW(lpwszOut, L"%s%ld", lVal < 0 ? L"-" : L"", lAbs / 1000);
    if (lFrac)
    {
        wchar_t frac[8];
        int nKeep = 3;
        wsprintfW(frac, L"%03ld", lFrac);
        while (nKeep > 0 && frac[nKeep - 1] == L'0')
            nKeep--;
        frac[nKeep] = 0;
        lpwszOut[nLen] = L'.';
        lstrcpyW(lpwszOut + nLen + 1, frac);
    }
}

// Is the name (n characters) the given one, in either case.
static BOOL NameIs(const wchar_t* lpcwstr, int nLen, const wchar_t* lpcwstrName)
{
    if (nLen != lstrlenW(lpcwstrName))
        return FALSE;
    for (int nI = 0; nI < nLen; nI++)
    {
        wchar_t a = lpcwstr[nI], b = lpcwstrName[nI];
        if (a >= L'a' && a <= L'z')
            a = (wchar_t)(a - 32);
        if (b >= L'a' && b <= L'z')
            b = (wchar_t)(b - 32);
        if (a != b)
            return FALSE;
    }
    return TRUE;
}

// Splits the text of a Simulate label into the settings and the step lines (s->lpwszBody, allocated). FALSE with a message in lpwszErr.
static BOOL ParseSim(const wchar_t* lpcwstrText, CadSimData* s, wchar_t* lpwszErr)
{
    int nLen = lstrlenW(lpcwstrText);
    int nPos = 0;
    int nBodyAt = -1;
    BOOL bHome = FALSE;
    s->lLow = 0;
    s->lHigh = 0;
    s->lStep = 0;
    s->lHome = 0;
    s->lCycles = 1;
    s->lDelay = 0;
    s->lpwszBody = NULL;
    while (nPos <= nLen && nBodyAt < 0)
    {
        int nEnd = nPos;
        int nA, nB, nEq;
        BOOL bSetting = FALSE;
        while (nEnd < nLen && lpcwstrText[nEnd] != L'\n')
            nEnd++;
        nA = nPos;
        nB = nEnd;
        while (nA < nB && IsBlank(lpcwstrText[nA]))
            nA++;
        while (nB > nA && IsBlank(lpcwstrText[nB - 1]))
            nB--;
        if (nB > nA)
        {
            nEq = nA;
            while (nEq < nB && lpcwstrText[nEq] != L'=')
                nEq++;
            if (nEq < nB && nEq > nA)
            {
                int nNameEnd = nEq;
                LONG lVal;
                while (nNameEnd > nA && IsBlank(lpcwstrText[nNameEnd - 1]))
                    nNameEnd--;
                if (ParseMilli(lpcwstrText + nEq + 1, nB - nEq - 1, &lVal))
                {
                    const wchar_t* lpName = lpcwstrText + nA;
                    int nNameLen = nNameEnd - nA;
                    bSetting = TRUE;
                    if (NameIs(lpName, nNameLen, L"Low"))
                        s->lLow = lVal;
                    else if (NameIs(lpName, nNameLen, L"High"))
                        s->lHigh = lVal;
                    else if (NameIs(lpName, nNameLen, L"Step"))
                        s->lStep = lVal;
                    else if (NameIs(lpName, nNameLen, L"Cycles"))
                        s->lCycles = lVal / 1000;
                    else if (NameIs(lpName, nNameLen, L"Delay"))
                        s->lDelay = lVal / 1000;
                    else if (NameIs(lpName, nNameLen, L"Home"))
                    {
                        s->lHome = lVal;
                        bHome = TRUE;
                    }
                    else
                        bSetting = FALSE; // another name: this is where the step lines start
                }
            }
            if (!bSetting)
                nBodyAt = nPos;
        }
        nPos = nEnd + 1;
    }
    if (nBodyAt < 0)
    {
        lstrcpyW(lpwszErr, L"The Simulate text has no step line (a line that sets the joint, with <<Value>> in it).");
        return FALSE;
    }
    if (s->lHigh <= s->lLow)
    {
        lstrcpyW(lpwszErr, L"The Simulate text needs Low and High, with High above Low (for example Low = 0 and High = 180).");
        return FALSE;
    }
    if (s->lStep <= 0)
    {
        lstrcpyW(lpwszErr, L"The Simulate text needs a Step above 0 (for example Step = 5).");
        return FALSE;
    }
    if (s->lCycles < 1)
        s->lCycles = 1;
    if (s->lCycles > 1000)
        s->lCycles = 1000;
    if (s->lDelay < 0)
        s->lDelay = 0;
    if (s->lDelay > 60000)
        s->lDelay = 60000;
    if (!bHome)
        s->lHome = s->lLow;
    {
        // the step lines: without CR, without blank lines at the end
        int nO = 0;
        wchar_t* lpwszBody = new wchar_t[nLen - nBodyAt + 1];
        if (!lpwszBody)
        {
            lstrcpyW(lpwszErr, L"Out of memory.");
            return FALSE;
        }
        for (int nI = nBodyAt; nI < nLen; nI++)
            if (lpcwstrText[nI] != L'\r')
                lpwszBody[nO++] = lpcwstrText[nI];
        while (nO > 0 && (lpwszBody[nO - 1] == L'\n' || lpwszBody[nO - 1] == L' ' || lpwszBody[nO - 1] == L'\t'))
            nO--;
        lpwszBody[nO] = 0;
        s->lpwszBody = lpwszBody;
    }
    return TRUE;
}

// Does the text at p start with the token (for example <<Value>>).
static BOOL IsToken(const wchar_t* p, const wchar_t* lpcwstrToken)
{
    for (int nI = 0; lpcwstrToken[nI]; nI++)
        if (p[nI] != lpcwstrToken[nI])
            return FALSE;
    return TRUE;
}

// The body with every lpcwstrToken replaced by the text lpcwstrVal (allocated, the caller frees it).
static wchar_t* ExpandToken(const wchar_t* lpcwstrBody, const wchar_t* lpcwstrToken, const wchar_t* lpcwstrVal)
{
    int nLen = lstrlenW(lpcwstrBody);
    int nTok = lstrlenW(lpcwstrToken);
    int nVal = lstrlenW(lpcwstrVal);
    int nCount = 0;
    int nO = 0;
    wchar_t* lpwszOut;
    for (int nI = 0; nI < nLen; nI++)
        if (IsToken(lpcwstrBody + nI, lpcwstrToken))
        {
            nCount++;
            nI += nTok - 1;
        }
    lpwszOut = new wchar_t[nLen + nCount * (nVal > nTok ? nVal : nTok) + 1];
    if (!lpwszOut)
        return NULL;
    for (int nI = 0; nI < nLen; nI++)
    {
        if (IsToken(lpcwstrBody + nI, lpcwstrToken))
        {
            lstrcpyW(lpwszOut + nO, lpcwstrVal);
            nO += nVal;
            nI += nTok - 1;
        }
        else
            lpwszOut[nO++] = lpcwstrBody[nI];
    }
    lpwszOut[nO] = 0;
    return lpwszOut;
}

// Text for inside a JSON string, appended to lpwszOut; returns the length added.
static int JsonEscape(const wchar_t* lpcwstr, wchar_t* lpwszOut)
{
    int nO = 0;
    if (!lpcwstr || !lpwszOut)
        return 0;
    for (int nI = 0; lpcwstr[nI]; nI++)
    {
        wchar_t ch = lpcwstr[nI];
        if (ch == L'"' || ch == L'\\')
        {
            lpwszOut[nO++] = L'\\';
            lpwszOut[nO++] = ch;
        }
        else if (ch == L'\n')
        {
            lpwszOut[nO++] = L'\\';
            lpwszOut[nO++] = L'n';
        }
        else if (ch == L'\t')
        {
            lpwszOut[nO++] = L'\\';
            lpwszOut[nO++] = L't';
        }
        else if (ch == L'\r')
            continue;
        else if (ch < 0x20)
            lpwszOut[nO++] = L' ';
        else
            lpwszOut[nO++] = ch;
    }
    lpwszOut[nO] = 0;
    return nO;
}

// the tool and its arguments for a body (the lines of a text) in the CAD nCad: the one-line ::Run text of the CAD, {"tool":"name","args":{...}},
// with these tokens replaced: <<Script>> the body escaped for a JSON string, <<Script4>> the same with every non-empty line indented by four spaces,
// <<Commands>> the non-empty lines, trimmed, joined by commas, <<NoRollback>> ,"rollback":false when bNoRollback (else nothing). The body
// lpwszEx is freed. Returns the arguments and the tool name in *ppTool (both new[], the caller frees them); NULL when the CAD has no ::Run text.
static wchar_t* BodyArgs(int nCad, wchar_t* lpwszEx, wchar_t** ppTool, BOOL bNoRollback)
{
    wchar_t* lpwszArgs = NULL;
    wchar_t* lpwszInd;
    wchar_t* lpwszVal;
    int nLen, nI, nO;
    *ppTool = NULL;
    if (!lpwszEx)
        return NULL;
    // MsgBox: a line of the text that starts with this word is not sent to the CAD; the rest of the line (the tokens are already replaced) is shown in a message box
    {
        int nR = 0;
        int nW = 0;
        while (lpwszEx[nR])
        {
            int nEnd = nR;
            int nS = nR;
            while (lpwszEx[nEnd] && lpwszEx[nEnd] != L'\n')
                nEnd++;
            while (nS < nEnd && IsBlank(lpwszEx[nS]))
                nS++;
            if (nEnd - nS >= 6 && (lpwszEx[nS] | 0x20) == L'm' && (lpwszEx[nS + 1] | 0x20) == L's' && (lpwszEx[nS + 2] | 0x20) == L'g'
                && (lpwszEx[nS + 3] | 0x20) == L'b' && (lpwszEx[nS + 4] | 0x20) == L'o' && (lpwszEx[nS + 5] | 0x20) == L'x'
                && (nEnd - nS == 6 || IsBlank(lpwszEx[nS + 6])))
            {
                wchar_t shown[1024];
                int nA = nS + 6;
                int nL = 0;
                while (nA < nEnd && IsBlank(lpwszEx[nA]))
                    nA++;
                while (nA < nEnd && lpwszEx[nA] != L'\r' && nL < 1023)
                    shown[nL++] = lpwszEx[nA++];
                shown[nL] = 0;
                MessageBoxW(GetActiveWindow(), shown, L"AxCAD - MsgBox", MB_OK);
            }
            else
            {
                for (int nK = nR; nK < nEnd; nK++)
                    lpwszEx[nW++] = lpwszEx[nK];
                if (lpwszEx[nEnd])
                    lpwszEx[nW++] = L'\n';
            }
            nR = lpwszEx[nEnd] ? nEnd + 1 : nEnd;
        }
        lpwszEx[nW] = 0;
    }
    if (!ToolCallText(nCad, L":Run", ppTool, &lpwszArgs))
    {
        delete[] lpwszEx;
        return NULL;
    }
    nLen = lstrlenW(lpwszEx);
    lpwszInd = new wchar_t[6 * nLen + 16];
    lpwszVal = new wchar_t[12 * nLen + 40];
    if (!lpwszInd || !lpwszVal)
    {
        delete[] lpwszInd;
        delete[] lpwszVal;
        delete[] lpwszEx;
        delete[] lpwszArgs;
        delete[] *ppTool;
        *ppTool = NULL;
        return NULL;
    }
    // <<Script>>
    JsonEscape(lpwszEx, lpwszVal);
    lpwszArgs = ReplaceAll(lpwszArgs, L"<<Script>>", lpwszVal);
    // <<Script4>>: the lines indented by four spaces
    nO = 0;
    for (nI = 0; nI <= nLen;)
    {
        int nEnd = nI;
        while (nEnd < nLen && lpwszEx[nEnd] != L'\n')
            nEnd++;
        if (nEnd > nI)
        {
            for (int nK = 0; nK < 4; nK++)
                lpwszInd[nO++] = L' ';
            for (int nK = nI; nK < nEnd; nK++)
                lpwszInd[nO++] = lpwszEx[nK];
            lpwszInd[nO++] = L'\n';
        }
        nI = nEnd + 1;
    }
    lpwszInd[nO] = 0;
    if (lpwszArgs)
    {
        JsonEscape(lpwszInd, lpwszVal);
        lpwszArgs = ReplaceAll(lpwszArgs, L"<<Script4>>", lpwszVal);
    }
    // <<Commands>>: the lines, trimmed, joined by commas
    nO = 0;
    for (nI = 0; nI <= nLen;)
    {
        int nEnd = nI;
        int nA, nB;
        while (nEnd < nLen && lpwszEx[nEnd] != L'\n')
            nEnd++;
        nA = nI;
        nB = nEnd;
        while (nA < nB && IsBlank(lpwszEx[nA]))
            nA++;
        while (nB > nA && IsBlank(lpwszEx[nB - 1]))
            nB--;
        if (nB > nA)
        {
            if (nO)
                lpwszInd[nO++] = L',';
            for (int nK = nA; nK < nB; nK++)
                lpwszInd[nO++] = lpwszEx[nK];
        }
        nI = nEnd + 1;
    }
    lpwszInd[nO] = 0;
    if (lpwszArgs)
        lpwszArgs = ReplaceAll(lpwszArgs, L"<<Commands>>", lpwszInd);
    if (lpwszArgs)
        lpwszArgs = ReplaceAll(lpwszArgs, L"<<NoRollback>>", bNoRollback ? L",\"rollback\":false" : L"");
    delete[] lpwszInd;
    delete[] lpwszVal;
    delete[] lpwszEx;
    if (!lpwszArgs)
    {
        delete[] *ppTool;
        *ppTool = NULL;
    }
    return lpwszArgs;
}

// One step of a simulation: <<Value>> becomes the value.
static wchar_t* SimArgs(int nCad, const wchar_t* lpcwstrBody, LONG lVal, wchar_t** ppTool)
{
    wchar_t val[32];
    FormatMilli(lVal, val);
    return BodyArgs(nCad, ExpandToken(lpcwstrBody, L"<<Value>>", val), ppTool, FALSE);
}

// Excel's Application for the status bar: the one the sheet gave with SetApp, else the one of the container the control sits in (the extended
// control of the site, Excel's OLEObject, has an Application property). AddRef'd, NULL when there is none.
static IDispatch* SimApp(IDispatch* pGiven, IOleClientSite* pSite)
{
    IOleControlSite* pCtl = NULL;
    IDispatch* pExt = NULL;
    IDispatch* pApp = NULL;
    if (pGiven)
    {
        pGiven->AddRef();
        return pGiven;
    }
    if (!pSite || FAILED(pSite->QueryInterface(IID_IOleControlSite, (void**)&pCtl)) || !pCtl)
        return NULL;
    if (SUCCEEDED(pCtl->GetExtendedControl(&pExt)) && pExt)
    {
        DISPID dispid = 0;
        LPOLESTR lpwszName = (LPOLESTR)L"Application";
        DISPPARAMS dpNone;
        VARIANT v;
        dpNone.rgvarg = NULL;
        dpNone.rgdispidNamedArgs = NULL;
        dpNone.cArgs = 0;
        dpNone.cNamedArgs = 0;
        VariantInit(&v);
        if (SUCCEEDED(pExt->GetIDsOfNames(IID_NULL, &lpwszName, 1, LOCALE_USER_DEFAULT, &dispid)) &&
            SUCCEEDED(pExt->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &dpNone, &v, NULL, NULL)))
        {
            if (v.vt == VT_DISPATCH && v.pdispVal)
            {
                pApp = v.pdispVal;
                pApp->AddRef();
            }
            VariantClear(&v);
        }
        pExt->Release();
    }
    pCtl->Release();
    return pApp;
}

// Excel's Application.StatusBar: the text, or NULL to give the status bar back to Excel. The control does it itself, so no VBA runs
// during a simulation (VBA that runs would see Esc and break).
static void PutStatus(IDispatch* pApp, const wchar_t* lpcwstrText)
{
    DISPID dispid = 0;
    DISPID dispidPut = DISPID_PROPERTYPUT;
    LPOLESTR lpwszName = (LPOLESTR)L"StatusBar";
    VARIANT arg;
    DISPPARAMS dp;
    if (!pApp || FAILED(pApp->GetIDsOfNames(IID_NULL, &lpwszName, 1, LOCALE_USER_DEFAULT, &dispid)))
        return;
    VariantInit(&arg);
    if (lpcwstrText)
    {
        arg.vt = VT_BSTR;
        arg.bstrVal = SysAllocString(lpcwstrText);
        if (!arg.bstrVal)
            return;
    }
    else
    {
        arg.vt = VT_BOOL;
        arg.boolVal = VARIANT_FALSE;
    }
    dp.rgvarg = &arg;
    dp.rgdispidNamedArgs = &dispidPut;
    dp.cArgs = 1;
    dp.cNamedArgs = 1;
    pApp->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &dp, NULL, NULL, NULL);
    VariantClear(&arg);
}

// Status text (not during a simulation, which owns the status bar, and only on the UI thread: the Excel object belongs to it).
void CAxView::Say(const wchar_t* lpcwstrText, BOOL bExpire)
{
    IDispatch* pApp;
    if (m_sim.bRun || GetCurrentThreadId() != m_dwUiThread)
        return;
    pApp = SimApp(m_pApp ? m_pApp : m_pExcel, m_pSite);
    if (!pApp)
        return;
    PutStatus(pApp, lpcwstrText);
    pApp->Release();
    if (m_hWnd && IsWindow(m_hWnd))
    {
        KillTimer(m_hWnd, kStatusTimer);
        if (lpcwstrText && bExpire)
            SetTimer(m_hWnd, kStatusTimer, 5000, NULL);
    }
}

// Copies the END of lpcwstr (at most nCap - 1 characters): in a traceback the error is on the last line.
static void CopyTail(wchar_t* lpwszDst, const wchar_t* lpcwstr, int nCap)
{
    int nLen = lstrlenW(lpcwstr);
    lstrcpynW(lpwszDst, nLen < nCap ? lpcwstr : lpcwstr + (nLen - (nCap - 1)), nCap);
}

// Does lpcwstr contain lpcwstrNeedle.
static BOOL HasText(const wchar_t* lpcwstr, const wchar_t* lpcwstrNeedle)
{
    int nLen = lstrlenW(lpcwstrNeedle);
    for (int nI = 0; lpcwstr[nI]; nI++)
    {
        int nK = 0;
        while (nK < nLen && lpcwstr[nI + nK] == lpcwstrNeedle[nK])
            nK++;
        if (nK == nLen)
            return TRUE;
    }
    return FALSE;
}

// the next line of a rule text, split at its first colon into a key and a value (both trimmed, 199 characters at most). FALSE at the end.
static BOOL RuleLine(const wchar_t** ppText, wchar_t* lpwszKey, wchar_t* lpwszVal)
{
    const wchar_t* p = *ppText;
    int nK = 0, nV = 0;
    while (*p == L'\r' || *p == L'\n')
        p++;
    if (!*p)
    {
        *ppText = p;
        return FALSE;
    }
    while (*p && *p != L'\r' && *p != L'\n' && *p != L':')
    {
        if (nK < 199)
            lpwszKey[nK++] = *p;
        p++;
    }
    if (*p == L':')
        p++;
    while (*p == L' ' || *p == L'\t')
        p++;
    while (*p && *p != L'\r' && *p != L'\n')
    {
        if (nV < 199)
            lpwszVal[nV++] = *p;
        p++;
    }
    while (nK > 0 && (lpwszKey[nK - 1] == L' ' || lpwszKey[nK - 1] == L'\t'))
        nK--;
    while (nV > 0 && (lpwszVal[nV - 1] == L' ' || lpwszVal[nV - 1] == L'\t'))
        nV--;
    lpwszKey[nK] = 0;
    lpwszVal[nV] = 0;
    *ppText = p;
    return TRUE;
}

// A property of a reply object; a name with a dot (a.b) is the property b of the object a.
static BOOL ReplyProp(IDispatch* pObj, const wchar_t* lpcwstrName, VARIANT* pOut)
{
    wchar_t part[100];
    int nDot = -1;
    for (int nI = 0; lpcwstrName[nI]; nI++)
    {
        if (lpcwstrName[nI] == L'.')
        {
            nDot = nI;
            break;
        }
    }
    if (nDot < 0)
        return GetProp(pObj, lpcwstrName, pOut);
    lstrcpynW(part, lpcwstrName, nDot < 100 ? nDot + 1 : 100);
    VARIANT v;
    if (!GetProp(pObj, part, &v))
        return FALSE;
    if (v.vt != VT_DISPATCH || !v.pdispVal)
    {
        VariantClear(&v);
        return FALSE;
    }
    BOOL bOk = GetProp(v.pdispVal, lpcwstrName + nDot + 1, pOut);
    VariantClear(&v);
    return bOk;
}

// Did the CAD say that the call failed? The reply is what the tool returned. The ::Reply text of the CAD says how to tell, one rule per line:
//   text-needs: <text>       the reply is a text: it failed when the text does not contain <text>
//   flag-false: <name>       the reply is an object: it failed when its property <name> is False
//   object-present: <name>   the reply is an object: it failed when its property <name> is an object (the failures)
//   why: <a>, <b.c> ...      where the text of a failure is: properties of the reply (b.c: the property c of the object b), the first with a text
// lpwszWhy (240 characters) gets what it said. A CAD without a ::Reply text never fails.
static BOOL ReplyFailed(int nCad, VARIANT* pReply, wchar_t* lpwszWhy)
{
    BSTR bstrRules = CadLogic::ActionGet(nCad, L":Reply");
    const wchar_t* p;
    wchar_t key[200];
    wchar_t val[200];
    VARIANT v;
    BOOL bFailed = FALSE;
    BOOL bObj = pReply->vt == VT_DISPATCH && pReply->pdispVal;
    lpwszWhy[0] = 0;
    if (!bstrRules)
        return FALSE;
    p = bstrRules;
    while (RuleLine(&p, key, val))
    {
        if (lstrcmpiW(key, L"text-needs") == 0)
        {
            if (pReply->vt == VT_BSTR && pReply->bstrVal && !HasText(pReply->bstrVal, val))
            {
                CopyTail(lpwszWhy, pReply->bstrVal, 240);
                bFailed = TRUE;
            }
        }
        else if (lstrcmpiW(key, L"flag-false") == 0)
        {
            if (bObj && GetProp(pReply->pdispVal, val, &v))
            {
                if (v.vt == VT_BOOL && v.boolVal == VARIANT_FALSE)
                    bFailed = TRUE;
                VariantClear(&v);
            }
        }
        else if (lstrcmpiW(key, L"object-present") == 0)
        {
            if (bObj && GetProp(pReply->pdispVal, val, &v))
            {
                if (v.vt == VT_DISPATCH && v.pdispVal)
                    bFailed = TRUE;
                VariantClear(&v);
            }
        }
    }
    if (bFailed && !lpwszWhy[0] && bObj)
    {
        p = bstrRules;
        while (RuleLine(&p, key, val))
        {
            int nI = 0;
            if (lstrcmpiW(key, L"why") != 0)
                continue;
            while (val[nI] && !lpwszWhy[0])
            {
                wchar_t nm[100];
                int nN = 0;
                while (val[nI] == L' ' || val[nI] == L',')
                    nI++;
                while (val[nI] && val[nI] != L',')
                {
                    if (nN < 99)
                        nm[nN++] = val[nI];
                    nI++;
                }
                while (nN > 0 && nm[nN - 1] == L' ')
                    nN--;
                nm[nN] = 0;
                if (nm[0] && ReplyProp(pReply->pdispVal, nm, &v))
                {
                    if (v.vt == VT_BSTR && v.bstrVal)
                        CopyTail(lpwszWhy, v.bstrVal, 240);
                    VariantClear(&v);
                }
            }
        }
    }
    SysFreeString(bstrRules);
    return bFailed;
}

// One call to the CAD with the value lValue (thousandths).
HRESULT CAxView::SimSend(LONG lValue)
{
    wchar_t* lpwszTool = NULL;
    wchar_t* lpwszArgs;
    VARIANT reply;
    HRESULT hr;
    if (!m_sim.lpwszBody)
        return E_UNEXPECTED;
    lpwszArgs = SimArgs(Logic().Cad(), m_sim.lpwszBody, lValue, &lpwszTool);
    if (!lpwszArgs)
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND); // no ::Run text for this CAD (or no memory)
    EXCEPINFO exc;
    ZeroMemory(&exc, sizeof(exc));
    m_sim.why[0] = 0;
    VariantInit(&reply);
    hr = Mcp().CallToolRaw(lpwszTool, lpwszArgs, &reply, &exc);
    AfterCadCall();
    if (FAILED(hr))
    {
        if (exc.bstrDescription)
            CopyTail(m_sim.why, exc.bstrDescription, 240);
    }
    else if (ReplyFailed(Logic().Cad(), &reply, m_sim.why))
        hr = E_FAIL; // the call went through but the CAD says the step failed
    SysFreeString(exc.bstrSource);
    SysFreeString(exc.bstrDescription);
    SysFreeString(exc.bstrHelpFile);
    VariantClear(&reply);
    delete[] lpwszArgs;
    delete[] lpwszTool;
    return hr;
}

// Starts the simulation of the label lpcwstrKey of the bag of the current CAD. The first step comes with the first timer tick.
BOOL CAxView::StartSim(const wchar_t* lpcwstrKey)
{
    wchar_t err[300];
    BSTR bstrText;
    HWND hOwner = (m_hWnd && IsWindow(m_hWnd)) ? m_hWnd : ((m_hAux && IsWindow(m_hAux)) ? m_hAux : GetActiveWindow());
    if (m_sim.bRun || !m_hWnd || !IsWindow(m_hWnd))
        return FALSE;
    bstrText = Bag().Get(lpcwstrKey);
    if (!bstrText)
        return FALSE;
    {
        BSTR bstrClean = CadLogic::StripComments(bstrText); // the ; comment lines are not part of the text
        SysFreeString(bstrText);
        bstrText = bstrClean;
        if (!bstrText)
            return FALSE;
    }
    err[0] = 0;
    if (!ParseSim(bstrText, &m_sim, err))
    {
        MessageBoxW(hOwner, err, L"AxCAD - simulate", MB_OK | MB_ICONWARNING);
        SysFreeString(bstrText);
        return FALSE;
    }
    SysFreeString(bstrText);
    m_sim.lCur = m_sim.lLow;
    m_sim.nDir = 1;
    m_sim.lCycle = 0;
    m_sim.bSent = FALSE;
    m_sim.pApp = SimApp(m_pApp ? m_pApp : m_pExcel, m_pSite);
    m_sim.bRun = TRUE;
    if (!SetTimer(m_hWnd, kSimTimer, 10, NULL))
    {
        StopSim(FALSE);
        return FALSE;
    }
    return TRUE;
}

// Stops the simulation; bRestore sends Home once more (when a value has been sent).
void CAxView::StopSim(BOOL bRestore)
{
    if (!m_sim.bRun)
        return;
    m_sim.bRun = FALSE;
    if (m_hWnd && IsWindow(m_hWnd))
        KillTimer(m_hWnd, kSimTimer);
    if (bRestore && m_sim.bSent && m_sim.lpwszBody)
        SimSend(m_sim.lHome);
    delete[] m_sim.lpwszBody;
    m_sim.lpwszBody = NULL;
    PutStatus(m_sim.pApp, NULL); // the status bar goes back to Excel
    if (m_sim.pApp)
    {
        m_sim.pApp->Release();
        m_sim.pApp = NULL;
    }
}

// One timer tick: Esc stops; otherwise the current value goes to the CAD and the next one is worked out.
void CAxView::SimTick()
{
    LONG lNext = m_sim.lCur;
    BOOL bDone = FALSE;
    HRESULT hr;
    if (m_hWnd)
        KillTimer(m_hWnd, kSimTimer);
    if (!m_sim.bRun)
        return;
    if (GetAsyncKeyState(VK_ESCAPE) & 0x8001)
    {
        StopSim(TRUE);
        return;
    }
    hr = SimSend(m_sim.lCur);
    if (FAILED(hr))
    {
        wchar_t msg[420];
        HWND hOwner = (m_hWnd && IsWindow(m_hWnd)) ? m_hWnd : GetActiveWindow();
        StopSim(FALSE);
        wsprintfW(msg, L"The simulation stopped: the CAD did not accept a step (error 0x%08X).\n\n%.240s", (unsigned int)hr, m_sim.why);
        MessageBoxW(hOwner, msg, L"AxCAD - simulate", MB_OK | MB_ICONWARNING);
        return;
    }
    m_sim.bSent = TRUE;
    {
        wchar_t status[96];
        wchar_t val[32];
        FormatMilli(m_sim.lCur, val);
        wsprintfW(status, L"Simulate %s  (Esc or a click stops)", val);
        PutStatus(m_sim.pApp, status);
    }
    if (m_sim.nDir > 0)
    {
        if (m_sim.lCur >= m_sim.lHigh)
        {
            m_sim.nDir = -1;
            lNext = m_sim.lCur - m_sim.lStep;
            if (lNext < m_sim.lLow)
                lNext = m_sim.lLow;
        }
        else
        {
            lNext = m_sim.lCur + m_sim.lStep;
            if (lNext > m_sim.lHigh)
                lNext = m_sim.lHigh;
        }
    }
    else
    {
        if (m_sim.lCur <= m_sim.lLow)
        {
            m_sim.lCycle++;
            if (m_sim.lCycle >= m_sim.lCycles)
                bDone = TRUE;
            else
            {
                m_sim.nDir = 1;
                lNext = m_sim.lCur + m_sim.lStep;
                if (lNext > m_sim.lHigh)
                    lNext = m_sim.lHigh;
            }
        }
        else
        {
            lNext = m_sim.lCur - m_sim.lStep;
            if (lNext < m_sim.lLow)
                lNext = m_sim.lLow;
        }
    }
    if (bDone)
    {
        StopSim(TRUE);
        return;
    }
    m_sim.lCur = lNext;
    if (!SetTimer(m_hWnd, kSimTimer, m_sim.lDelay > 10 ? (UINT)m_sim.lDelay : 10, NULL))
        StopSim(TRUE);
}

// the ::HasDoc text may start with the line "wait: <seconds>": how long FileOpen waits for the document before it opens the model anyway.
// Returns the seconds (0 when there is no such line) and, in *ppBody, the script that follows the line (the whole text when there is none).
static int HasDocWait(const wchar_t* lpcwstrText, const wchar_t** ppBody)
{
    const wchar_t* p = lpcwstrText;
    int nSecs = 0;
    *ppBody = lpcwstrText;
    while (*p == L' ' || *p == L'\t' || *p == L'\r' || *p == L'\n')
        p++;
    if (lstrlenW(p) < 5 || CompareStringOrdinal(p, 5, L"wait:", 5, TRUE) != CSTR_EQUAL)
        return 0;
    p += 5;
    while (*p == L' ' || *p == L'\t')
        p++;
    for (; *p >= L'0' && *p <= L'9' && nSecs < 100000; p++)
        nSecs = nSecs * 10 + (*p - L'0');
    while (*p && *p != L'\r' && *p != L'\n')
        p++;
    while (*p == L'\r' || *p == L'\n')
        p++;
    *ppBody = p;
    return nSecs;
}

// how many seconds FileOpen waits for the document: doc-wait of the ::WaitDelays text; else the "wait:" line of the ::HasDoc text (the
// earlier form); else 20.
int CAxView::DocWaitSeconds()
{
    const wchar_t* lpcwstrBody;
    int nSecs = (int)CadLogic::WaitSeconds(Logic().Cad(), L"doc-wait", 0);
    if (nSecs <= 0)
    {
        BSTR bstrText = ActionText(L":HasDoc");
        if (bstrText)
            nSecs = HasDocWait(bstrText, &lpcwstrBody);
        SysFreeString(bstrText);
    }
    return nSecs > 0 ? nSecs : 20;
}

// TRUE when the CAD has its document. The ::HasDoc text of the CAD is a script that raises an error when it has none, which ReplyFailed
// reports. A CAD without a ::HasDoc text always has one.
BOOL CAxView::CadHasDoc()
{
    wchar_t* lpwszTool = NULL;
    wchar_t why[240];
    BOOL bOk = FALSE;
    BSTR bstrText = ActionText(L":HasDoc");
    why[0] = 0;
    if (!bstrText)
        return TRUE;
    const wchar_t* lpcwstrBody;
    HasDocWait(bstrText, &lpcwstrBody); // the "wait:" line is not part of the script
    wchar_t* lpwszArgs = BodyArgs(Logic().Cad(), ExpandToken(lpcwstrBody, L"<<File>>", L""), &lpwszTool, FALSE);
    SysFreeString(bstrText);
    if (!lpwszArgs)
        return FALSE;
    VARIANT reply;
    VariantInit(&reply);
    EXCEPINFO exc;
    ZeroMemory(&exc, sizeof(exc));
    HRESULT hr = Mcp().CallToolRaw(lpwszTool, lpwszArgs, &reply, &exc);
    AfterCadCall();
    bOk = SUCCEEDED(hr) && !ReplyFailed(Logic().Cad(), &reply, why);
    SysFreeString(exc.bstrSource);
    SysFreeString(exc.bstrDescription);
    SysFreeString(exc.bstrHelpFile);
    VariantClear(&reply);
    delete[] lpwszArgs;
    delete[] lpwszTool;
    return bOk;
}

// TRUE when the CAD has a ::HasDoc text: it needs a moment before it has its document, so FileOpen waits for it (FileOpenSoon).
BOOL CAxView::CadNeedsDoc()
{
    BSTR bstrText = ActionText(L":HasDoc");
    BOOL bYes = bstrText != NULL;
    SysFreeString(bstrText);
    return bYes;
}

// After the MCP connection: FileOpen runs at once, or when the CAD has its document (CadNeedsDoc).
void CAxView::FileOpenAfterConnect()
{
    if (CadNeedsDoc())
        FileOpenSoon();
    else
        RunFileOpen(FALSE);
}

// The text of a label of the current CAD: the one in the workbook (the bag) when it has one, else the CAD action of that name in the registry
// (shared by every workbook). NULL when there is none. The caller frees it.
BSTR CAxView::ActionText(const wchar_t* lpcwstrKey)
{
    wchar_t other[80];
    BSTR bstr = NULL;
    int nTry;
    // the workbook's own text of this label, in either spelling (::Name hidden, :Name visible), beats the one of the CAD (ini, registry)
    for (nTry = 0; nTry < 2 && !(bstr && bstr[0]); nTry++)
    {
        const wchar_t* lpcwstrAs = lpcwstrKey;
        SysFreeString(bstr);
        bstr = NULL;
        if (nTry)
        {
            if (lstrlenW(lpcwstrKey) > 70)
                break;
            if (lpcwstrKey[0] == L':')
                lstrcpynW(other, lpcwstrKey + 1, 80);
            else
            {
                other[0] = L':';
                lstrcpynW(other + 1, lpcwstrKey, 78);
            }
            lpcwstrAs = other;
        }
        bstr = Bag().Get(lpcwstrAs);
        if (bstr && bstr[0])
        {
            BSTR bstrClean = CadLogic::StripComments(bstr); // the ; comment lines are not part of the text
            SysFreeString(bstr);
            bstr = NULL;
            if (bstrClean && bstrClean[0])
                return bstrClean;
            SysFreeString(bstrClean);
        }
    }
    SysFreeString(bstr);
    return CadLogic::ActionGet(Logic().Cad(), lpcwstrKey);
}

// Starts the wait for the CAD's document when there is a FileOpen text; nothing to do without one.
void CAxView::FileOpenSoon()
{
    BSTR bstrText = ActionText(L":FileOpen"); // ::FileOpen (hidden in the menu), else :FileOpen
    if (!bstrText)
        bstrText = ActionText(L"FileOpen");
    if (!bstrText)
        return;
    SysFreeString(bstrText);
    m_nFoTicks = 0;
    { wchar_t sayDoc[200]; wsprintfW(sayDoc, L"Waiting for %s to open its design... please wait", CadName(Logic().Cad())); Say(sayDoc, FALSE); }
    KillTimer(m_hWnd, kFileOpenTimer);
    SetTimer(m_hWnd, kFileOpenTimer, 1000, NULL);
}

// The one-second timer of the wait for the CAD's document (kFileOpenTimer): when the CAD and its MCP connection are up and no simulation runs, the model
// is opened (RunFileOpen) as soon as the CAD has its document (::HasDoc) or the seconds of DocWaitSeconds are over; else it waits another second.
void CAxView::FileOpenTick()
{
    KillTimer(m_hWnd, kFileOpenTimer); // not again while the call below is running
    m_nFoTicks++;
    if (!Logic().IsRunning() || Logic().McpIsDone() == FALSE || m_sim.bRun)
        return;
    if (m_nFoTicks > DocWaitSeconds() || CadHasDoc()) // The CAD has its document, or the wait: seconds of ::HasDoc are over: open the model anyway
    {
        RunFileOpen(FALSE);
        return;
    }
    SetTimer(m_hWnd, kFileOpenTimer, 1000, NULL);
}

// The Mcp2Com server class (ProgID) that serves CAD nCad: the one set from outside (m_mcpServer), else the value McpServer of the CAD's ::Settings. buf
// is the room for it. NULL when there is none: the CAD is then served in-process.
const wchar_t* CAxView::McpClass(int nCad, wchar_t* buf, int nCap)
{
    if (m_mcpServer && m_mcpServer[0])
        return m_mcpServer;
    buf[0] = 0;
    CadLogic::CadValue(nCad, L"McpServer", buf, nCap);
    return buf[0] ? buf : NULL;
}

// TRUE when the model file of cell nCell (0 the assembly, n the part n; a class of one part: its one file) of the current CAD is in the CAD's folder next to
// the workbook: the same names RunFileOpen looks for.
BOOL CAxView::CellFileExists(int nCell)
{
    wchar_t dir[64];
    wchar_t ext[32];
    wchar_t find[1024];
    wchar_t onePart[100];
    wchar_t onePartLabel[64];
    WIN32_FIND_DATAW fd;
    BOOL bExists = FALSE;
    int nCad = Logic().Cad();
    if (nCad < 1 || nCad > MAX_CADS)
        return FALSE;
    CadLogic::CadDir(nCad, dir, 64);
    CadLogic::CadExt(nCad, ext, 32);
    BSTR bstrBook = WorkbookDir();
    BSTR bstrAsm = AssemblyName();
    onePart[0] = 0;
    if (OnePartLabel(onePartLabel, 64))
    {
        wsprintfW(find, L"%s.Name", onePartLabel);
        BSTR bstrPartName = RowText(find);
        if (bstrPartName && lstrlenW(bstrPartName) < 100)
            lstrcpyW(onePart, bstrPartName);
        SysFreeString(bstrPartName);
    }
    if (nCell > 0)
    {
        wchar_t partKey[16];
        wsprintfW(partKey, L"Part.%d", nCell);
        onePart[0] = 0;
        if (!PartDisplayName(partKey, onePart, 100))
            onePart[0] = 0;
    }
    if (bstrBook && lstrlenW(bstrBook) < 500 && bstrAsm && lstrlenW(bstrAsm) < 100 && dir[0] && ext[0])
    {
        if (IsPartClass())
            wsprintfW(find, L"%s\\%s\\%s.%s", bstrBook, dir, bstrAsm, ext);
        else if (onePart[0])
            wsprintfW(find, L"%s\\%s\\%s.%s.%s", bstrBook, dir, bstrAsm, onePart, ext);
        else
            wsprintfW(find, L"%s\\%s\\%s.Assembly.%s", bstrBook, dir, bstrAsm, ext);
        HANDLE hFind = FindFirstFileW(find, &fd);
        if (hFind != INVALID_HANDLE_VALUE)
        {
            bExists = TRUE;
            FindClose(hFind);
        }
    }
    SysFreeString(bstrBook);
    SysFreeString(bstrAsm);
    return bExists;
}

// Runs the :CleanUp text of the CAD nCad (the workbook's, else the CAD's) in the CAD, as before a build: what an earlier model left open is closed.
// A failure is not reported (the CAD may not be connected yet); the callers go on.
void CAxView::RunCleanUpText(int nCad)
{
    BSTR bstrClean = ActionText(L"CleanUp");
    if (!bstrClean)
        return;
    wchar_t* lpwszCleanTool = NULL;
    wchar_t* lpwszCleanArgs = BodyArgs(nCad, ExpandToken(bstrClean, L"<<File>>", L""), &lpwszCleanTool, TRUE);
    if (lpwszCleanArgs)
    {
        VARIANT replyClean;
        VariantInit(&replyClean);
        EXCEPINFO excClean;
        ZeroMemory(&excClean, sizeof(excClean));
        Mcp().CallToolRaw(lpwszCleanTool, lpwszCleanArgs, &replyClean, &excClean);
        AfterCadCall();
        SysFreeString(excClean.bstrSource);
        SysFreeString(excClean.bstrDescription);
        SysFreeString(excClean.bstrHelpFile);
        VariantClear(&replyClean);
        delete[] lpwszCleanArgs;
    }
    delete[] lpwszCleanTool;
    SysFreeString(bstrClean);
}

// FileOpen: the label's text is sent to the CAD with <<File>> replaced by the newest <Name>.Assembly.<ext> file in the CAD's folder next to the workbook
// (forward slashes). Nothing happens when there is no such file, no workbook folder or no FileOpen text. TRUE when the CAD was called.
BOOL CAxView::RunFileOpen(BOOL bTell)
{
    wchar_t dir[64];
    wchar_t ext[32];
    wchar_t find[1024];
    wchar_t path[1024];
    wchar_t name[MAX_PATH];
    BSTR bstrBook;
    BSTR bstrAsm;
    wchar_t onePart[100];
    wchar_t onePartLabel[64];
    BSTR bstrText;
    WIN32_FIND_DATAW fd;
    FILETIME best;
    HANDLE hFind;
    BOOL bFound = FALSE;
    BOOL bDone = FALSE;
    HRESULT hrCall = E_FAIL;
    wchar_t why[240];
    int nCad = Logic().Cad();
    HWND hOwner = (m_hWnd && IsWindow(m_hWnd)) ? m_hWnd : GetActiveWindow();
    if (m_sim.bRun || nCad < 1 || nCad > MAX_CADS)
        return FALSE;
    bstrText = ActionText(L":FileOpen"); // ::FileOpen (hidden in the menu), else :FileOpen
    if (!bstrText)
        bstrText = ActionText(L"FileOpen");
    if (!bstrText)
        return FALSE;
    CadLogic::CadDir(nCad, dir, 64);
    CadLogic::CadExt(nCad, ext, 32);
    bstrBook = WorkbookDir();
    bstrAsm = AssemblyName();
    onePart[0] = 0;
    if (OnePartLabel(onePartLabel, 64)) // the part is the assembly: <Assembly.Name>.<Part.n.Name>, not <Assembly.Name>.Assembly
    {
        wsprintfW(find, L"%s.Name", onePartLabel);
        BSTR bstrPartName = RowText(find);
        if (bstrPartName && lstrlenW(bstrPartName) < 100)
            lstrcpyW(onePart, bstrPartName);
        SysFreeString(bstrPartName);
    }
    int nOpen = m_nOpenPart;
    if (nOpen <= 0 && m_nParts && OwnsCad() && Logic().Cell() > 0)
        nOpen = Logic().Cell(); // not told which cell (the menu, the start of the CAD): the cell the CAD is in
    if (nOpen > 0) // a part of the column of cells: <Assembly.Name>.<Part.n.Name>, the same file as a hidden single part
    {
        wchar_t partKey[16];
        wsprintfW(partKey, L"Part.%d", nOpen);
        onePart[0] = 0;
        if (!PartDisplayName(partKey, onePart, 100))
            onePart[0] = 0;
    }
    name[0] = 0;
    why[0] = 0;
    best.dwLowDateTime = 0;
    best.dwHighDateTime = 0;
    BOOL bGiven = m_lpwszOpenFile && m_lpwszOpenFile[0] && lstrlenW(m_lpwszOpenFile) < 1000; // a file chosen in the menu
    if (bGiven)
    {
        const wchar_t* lpwszSlash = m_lpwszOpenFile;
        for (const wchar_t* lpwszP = m_lpwszOpenFile; *lpwszP; lpwszP++)
            if (*lpwszP == L'\\' || *lpwszP == L'/')
                lpwszSlash = lpwszP + 1;
        lstrcpynW(name, lpwszSlash, MAX_PATH);
        bFound = TRUE;
    }
    else if (bstrBook && lstrlenW(bstrBook) < 500 && dir[0] && ext[0])
    {
        if (bstrAsm && lstrlenW(bstrAsm) < 100 && IsPartClass())
            wsprintfW(find, L"%s\\%s\\%s.%s", bstrBook, dir, bstrAsm, ext); // a class of one part: <Part.Class>.<Part.Name>.<ext>
        else if (bstrAsm && lstrlenW(bstrAsm) < 100 && onePart[0])
            wsprintfW(find, L"%s\\%s\\%s.%s.%s", bstrBook, dir, bstrAsm, onePart, ext); // one hidden part: its own file
        else if (bstrAsm && lstrlenW(bstrAsm) < 100)
            wsprintfW(find, L"%s\\%s\\%s.Assembly.%s", bstrBook, dir, bstrAsm, ext); // only this sheet's assembly (<Assembly.Name>.Assembly)
        else
            wsprintfW(find, L"%s\\%s\\*.Assembly.%s", bstrBook, dir, ext);
        hFind = FindFirstFileW(find, &fd);
        if (hFind != INVALID_HANDLE_VALUE)
        {
            do
            {
                if ((fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) || lstrlenW(fd.cFileName) >= MAX_PATH)
                    continue;
                if (!bFound || CompareFileTime(&fd.ftLastWriteTime, &best) > 0)
                {
                    best = fd.ftLastWriteTime;
                    lstrcpyW(name, fd.cFileName);
                    bFound = TRUE;
                }
            } while (FindNextFileW(hFind, &fd));
            FindClose(hFind);
        }
    }
    if (bFound && (bGiven || lstrlenW(bstrBook) + lstrlenW(dir) + lstrlenW(name) + 4 < 1024))
    {
        wchar_t* lpwszTool = NULL;
        wchar_t* lpwszArgs;
        if (bGiven)
            lstrcpynW(path, m_lpwszOpenFile, 1024);
        else
            wsprintfW(path, L"%s\\%s\\%s", bstrBook, dir, name);
        for (int nI = 0; path[nI]; nI++)
            if (path[nI] == L'\\')
                path[nI] = L'/';
        {
            wchar_t sayOpen[400]; // what is done and the file
            wsprintfW(sayOpen, L"Loading model: %.300s... please wait", name);
            Say(sayOpen, FALSE);
        }
        lpwszArgs = BodyArgs(nCad, ExpandToken(bstrText, L"<<File>>", path), &lpwszTool, TRUE);
        if (lpwszArgs)
        {
            VARIANT reply;
            VariantInit(&reply);
            EXCEPINFO exc;
            ZeroMemory(&exc, sizeof(exc));
            hrCall = Mcp().CallToolRaw(lpwszTool, lpwszArgs, &reply, &exc);
            AfterCadCall();
            bDone = SUCCEEDED(hrCall);
            if (!bDone && exc.bstrDescription)
                CopyTail(why, exc.bstrDescription, 240); // what the CAD or MCP said
            else if (bDone && ReplyFailed(nCad, &reply, why))
            {
                bDone = FALSE; // the call went through but the CAD says it failed
                hrCall = E_FAIL;
            }
            SysFreeString(exc.bstrSource);
            SysFreeString(exc.bstrDescription);
            SysFreeString(exc.bstrHelpFile);
            VariantClear(&reply);
            delete[] lpwszArgs;
        }
        delete[] lpwszTool;
        if (bDone)
        {
            wchar_t sayOk[400];
            wsprintfW(sayOk, L"Model opened: %.300s", name); // the file that was asked for
            Say(sayOk, TRUE);
        }
        else
        {
            wchar_t sayBad[560];
            wsprintfW(sayBad, L"The model could not be opened (%s, error 0x%08X): %.60s\n\n%.240s", CadName(nCad), (unsigned int)hrCall, name, why);
            Say(sayBad, TRUE);
            if (bTell || why[0])
                MessageBoxW(hOwner, sayBad, L"AxCAD - FileOpen", MB_OK | MB_ICONWARNING); // the status bar goes away after a few seconds
        }
    }
    else if (!bTell)
    {
        wchar_t sayNo[400];
        wsprintfW(sayNo, L"Nothing to open: no file %.300s", find); // the cell is shown, the model of it is not saved yet (build it first)
        RunCleanUpText(nCad); // the CAD still shows the model of the sheet before: empty it
        Say(sayNo, TRUE);
    }
    else if (bTell)
        MessageBoxW(hOwner, L"There is no <Name>.Assembly file of this CAD in its folder next to the workbook yet. Build the assembly first.", L"AxCAD - FileOpen", MB_OK | MB_ICONINFORMATION);
    SysFreeString(bstrText);
    SysFreeString(bstrBook);
    SysFreeString(bstrAsm);
    return bDone;
}

// TRUE when the bag of this CAD (slot 1..MAX_CADS) has build instructions in this workbook.
BOOL CAxView::NewCadHasSteps(int nCad)
{
    return nCad >= 1 && nCad <= MAX_CADS && m_bag[nCad - 1].Count() > 0;
}

// Sets the CAD property to this CAD, as a choice in the menu does (events, program question, switch of a running program).
void CAxView::SwitchCad(int nCad)
{
    VARIANT arg;
    DISPPARAMS dp;
    VariantInit(&arg);
    arg.vt = VT_BSTR;
    arg.bstrVal = SysAllocString(CadName(nCad));
    dp.rgvarg = &arg;
    dp.rgdispidNamedArgs = NULL;
    dp.cArgs = 1;
    dp.cNamedArgs = 0;
    Invoke(17, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &dp, NULL, NULL, NULL); // The CAD property
    VariantClear(&arg);
}

// the popup menu of the top edge (right button down on the 8 pixel strip): Build (a label per part and the assembly, Build All, Edit build instructions), Select CAD, a submenu with all CADs, the current one
// checked and those that are not configured greyed out, and CAD Config; then Available Designs, with for each CAD a submenu with the files, and Full window (checked while the CAD is full) of its folder next to the workbook (the Dir of the CAD), where a
// click opens that file in the running CAD (its FileOpen text). Choosing a CAD does what setting the CAD property does
// (events, program question, switch of a running program).
void CAxView::CadMenu()
{
    const int kFileId = 100;   // menu ids of the files start here
    const int kDockId = 10;    // menu id of Full window (the CAD in the sheet area, or back in the control)
    const int kBuildId = 20;   // menu ids of Build: 20 All, 21 Workbook All, 24 Edit build/simulate instructions
    const int kLabelId = 200;  // 200 + n runs the n-th label of the bag (0-based)
    const int kActId = 300;    // 300 + n runs the n-th CAD action of the registry that the bag does not have
    const int kSaveId = 30;    // Save Compact
    const int kNoCadId = 31;   // Export To...
    const int kPartsId = 32;   // Parts Images: 32 the check mark item (on or off)
    const int kGoId = 33;      // the first item on a picture: the CAD goes into that cell (as a double click)
    const int kHereId = 34;    // the first item when the CAD is in this cell: its popup has Build or Rebuild
    const int kHereAllId = 35; // ... and Build All or Rebuild All (the All of the Build menu), when the sheet has an All
    const int kMaxPer = 40;    // files listed per CAD
    const int kMaxAll = 3 * kMaxPer;
    HMENU hMenu = CreatePopupMenu();
    HMENU hSub[MAX_CADS] = { NULL };
    BOOL bAttached[MAX_CADS] = { FALSE };
    wchar_t (*files)[MAX_PATH] = new wchar_t[kMaxAll][MAX_PATH];
    int nFiles = 0;
    BSTR bstrBook = WorkbookDir();
    POINT pt;
    int nCur = Logic().Cad();
    int nCmd;
    int nMenuCell = m_nMenuCell; // where the right click was: a cell of this control's picture, -1 with no cells, -2 not on the picture (the top strip)
    m_nMenuCell = -2;
    if (m_sim.bRun)
    {
        StopSim(TRUE); // the click on the top strip stops a running simulation; the menu comes with the next click
        DestroyMenu(hMenu);
        delete[] files;
        SysFreeString(bstrBook);
        return;
    }
    if (!hMenu || !files)
    {
        if (hMenu)
            DestroyMenu(hMenu);
        delete[] files;
        SysFreeString(bstrBook);
        return;
    }
    int nShow = nMenuCell;  // the cell the first item is about
    int nHereCell = -1;     // the cell of the CAD when the click was on the strip over it: the item is a popup with Build or Rebuild
    HMENU hHereMenu = NULL; // that popup: Build All / Rebuild All is added to it when the Build menu has All
    BOOL bHereRebuild = FALSE;
    if (nShow == -2 && OwnsCad() && Logic().IsRunning())
    {
        nShow = m_nParts ? Logic().Cell() : 0;
        nHereCell = nShow;
    }
    if (nShow != -2) // on a picture (a metafile) of this control, or on the CAD of this control: the first item says what it is
    {
        wchar_t what[200];
        what[0] = 0;
        if (nShow >= 1)
        {
            wchar_t key[16];
            wsprintfW(key, L"Part.%d", nShow);
            if (!PartDisplayName(key, what, 190))
                lstrcpyW(what, key);
        }
        else
        {
            BSTR bstrAsm = AssemblyName();
            if (bstrAsm && lstrlenW(bstrAsm) < 180)
            {
                if (IsPartClass())
                    lstrcpyW(what, bstrAsm); // a class of one part: <Class>.<Name>
                else
                    wsprintfW(what, L"%s.Assembly", bstrAsm); // the assembly: <file name>.Assembly
            }
            SysFreeString(bstrAsm);
        }
        if (what[0] && nHereCell >= 0) // The CAD is in this cell: Build when the model file is not there yet, Rebuild when it is
        {
            HMENU hHere = CreatePopupMenu();
            if (hHere)
            {
                bHereRebuild = CellFileExists(nHereCell);
                AppendMenuW(hHere, MF_STRING, (UINT_PTR)kHereId, bHereRebuild ? L"Rebuild" : L"Build");
                hHereMenu = hHere;
                AppendMenuW(hMenu, MF_POPUP | MF_STRING, (UINT_PTR)hHere, what); // the submenu goes with hMenu
                AppendMenuW(hMenu, MF_SEPARATOR, 0, NULL);
            }
        }
        else if (what[0]) // enabled when a CAD is running (in this control or another of the workbook): a click takes it into this cell, as a double click does
        {
            AppendMenuW(hMenu, MF_STRING | (Logic().IsRunning() ? 0 : MF_GRAYED), (UINT_PTR)kGoId, what);
            AppendMenuW(hMenu, MF_SEPARATOR, 0, NULL);
        }
    }
    // Build (and Simulate): the labels of the build instructions in the bag of the current CAD, in this order: the parts and the assembly (every label
    // that is not CleanUp or Simulate...), CleanUp, a separator, All, a separator, Edit build/simulate
    // instructions.... The Simulate labels are not in Build: they follow it in the root menu (an item, or a popup when there are several).
    // A build is raised as OnEvent("BuildRequested", label) or label All (the sheet's code does the work); a Simulate label
    // is run by the control itself.
    BOOL bPartsListed = TRUE; // FALSE when the bag has no visible Part.n label: then there are no part pictures to arrange
    HMENU hBuild = nCur ? CreatePopupMenu() : NULL; // no CAD (None): no Build / Simulate and no Full window
    if (hBuild)
    {
        wchar_t label[160];
        int nLabels = Bag().Count() < kMaxLabels ? Bag().Count() : kMaxLabels;
        int nBuilds = 0;
        int nSims = 0;
        BOOL bShowAll = !Bag().Count(); // All is listed when the bag has a visible Part.n label (an empty bag keeps its greyed All)
        for (int nI = 0; nI < nLabels; nI++)
        {
            BSTR bstrKey = Bag().NameAt(nI);
            if (bstrKey)
            {
                if (!IsHiddenLabel(bstrKey) && !IsSimLabel(bstrKey) && bstrKey[0] == L'P' && bstrKey[1] == L'a' && bstrKey[2] == L'r' && bstrKey[3] == L't' && bstrKey[4] == L'.')
                    bShowAll = TRUE;
                SysFreeString(bstrKey);
            }
        }
        wchar_t onePart[64];
        wchar_t model[128];
        wchar_t partText[128];
        wchar_t asmText[160];
        model[0] = 0;
        asmText[0] = 0;
        BOOL bOneLabel = OnePartLabel(onePart, 64); // the part is the assembly: no All, no part pictures
        BOOL bPartCls = IsPartClass(); // a class of one part shows <Class>.<Name> for the entry that builds it (the :Assembly action of the CAD, or the Part label)
        if (bOneLabel || bPartCls)
            bShowAll = FALSE;
        {
            BSTR bstrModel = AssemblyName();
            if (bstrModel && lstrlenW(bstrModel) < 120)
            {
                if (bPartCls)
                    lstrcpyW(model, bstrModel);
                else
                    wsprintfW(asmText, L"%s.Assembly", bstrModel); // the entry shows the file it makes: <file name>.Assembly
            }
            SysFreeString(bstrModel);
        }
        bPartsListed = bShowAll;
        if (hHereMenu && bShowAll) // the popup of the first item: the same All as in the Build menu, as Build All / Rebuild All
            AppendMenuW(hHereMenu, MF_STRING, (UINT_PTR)kHereAllId, bHereRebuild ? L"Rebuild All" : L"Build All");
        HMENU hSim = NULL;      // the Simulate labels go to the root menu, not into Build: one label is an item, several are a popup
        UINT nSimFirstId = 0;
        wchar_t simFirst[160];
        simFirst[0] = 0;
        for (int nPass = 0; nPass < 4; nPass++) // 0 the labels of the sheet, 1 the other actions of the CAD, 2 All and Simulate..., 3 CleanUp and FileOpen (at the bottom, above Edit)
        {
            if (nPass == 2)
            {
                if (nBuilds)
                    AppendMenuW(hBuild, MF_SEPARATOR, 0, NULL);
                if (bShowAll) // not when no part is listed (the one part is hidden, ::Part.1: it is the assembly): All would only repeat the assembly
                {
                    AppendMenuW(hBuild, MF_STRING | (nLabels ? 0 : MF_GRAYED), (UINT_PTR)kBuildId, L"All");
                    if (m_pSes->refs > 1) // other controls of the workbook share this CAD: we are not alone
                        AppendMenuW(hBuild, MF_STRING, (UINT_PTR)(kBuildId + 1), L"Workbook All");
                    AppendMenuW(hBuild, MF_SEPARATOR, 0, NULL);
                }
                else if (m_pSes->refs > 1)
                {
                    AppendMenuW(hBuild, MF_STRING, (UINT_PTR)(kBuildId + 1), L"Workbook All");
                    AppendMenuW(hBuild, MF_SEPARATOR, 0, NULL);
                }
            }
            for (int nI = 0; nI < nLabels; nI++)
            {
                BSTR bstrKey = Bag().NameAt(nI);
                if (bstrKey)
                {
                    int nKind = IsSimLabel(bstrKey) ? 2 : ((lstrcmpW(bstrKey, L"CleanUp") == 0 || lstrcmpW(bstrKey, L"FileOpen") == 0) ? 3 : 0);
                    if (nKind == nPass && !IsHiddenLabel(bstrKey))
                    {
                        if (model[0] && (lstrcmpW(bstrKey, L"Assembly") == 0 || lstrcmpW(bstrKey, onePart) == 0))
                            wsprintfW(label, L"%.100s", model); // the entry builds the part; its text is the model's name
                        else if (asmText[0] && lstrcmpW(bstrKey, L"Assembly") == 0)
                            wsprintfW(label, L"%.100s", asmText);
                        else if (PartDisplayName(bstrKey, partText, 100))
                            wsprintfW(label, L"%.100s", partText); // Part.n: the name of the part from the sheet
                        else
                            wsprintfW(label, L"%.100s", bstrKey);
                        if (nPass == 2) // a Simulate label
                        {
                            if (!hSim)
                                hSim = CreatePopupMenu();
                            if (hSim)
                                AppendMenuW(hSim, MF_STRING, (UINT_PTR)(kLabelId + nI), label);
                            if (!nSims)
                            {
                                nSimFirstId = (UINT)(kLabelId + nI);
                                lstrcpynW(simFirst, label, 160);
                            }
                            nSims++;
                        }
                        else
                        {
                            AppendMenuW(hBuild, MF_STRING, (UINT_PTR)(kLabelId + nI), label);
                            nBuilds++;
                        }
                    }
                    SysFreeString(bstrKey);
                }
            }
            if (nPass == 1 || nPass == 3) // The CAD actions of the registry that the workbook does not have; CleanUp and FileOpen go last (pass 3), the hidden ones stay out
            {
                for (int nA = 0; nA < kMaxLabels; nA++)
                {
                    BSTR bstrAct = CadLogic::ActionName(Logic().Cad(), nA);
                    if (!bstrAct)
                        break;
                    BOOL bBottom = (lstrcmpW(bstrAct, L"CleanUp") == 0 || lstrcmpW(bstrAct, L"FileOpen") == 0);
                    if (!IsHiddenLabel(bstrAct) && !Bag().Has(bstrAct) && !IsSimLabel(bstrAct) && bBottom == (nPass == 3))
                    {
                        if (model[0] && lstrcmpW(bstrAct, L"Assembly") == 0)
                            wsprintfW(label, L"%.100s", model); // The CAD's Assembly action builds the part of a class of one part
                        else if (asmText[0] && lstrcmpW(bstrAct, L"Assembly") == 0)
                            wsprintfW(label, L"%.100s", asmText); // the assembly entry shows <file name>.Assembly
                        else
                            wsprintfW(label, L"%.100s", bstrAct);
                        AppendMenuW(hBuild, MF_STRING, (UINT_PTR)(kActId + nA), label);
                        nBuilds++;
                    }
                    SysFreeString(bstrAct);
                }
            }
        }
        AppendMenuW(hBuild, MF_STRING, (UINT_PTR)(kBuildId + 4), L"Edit build/simulate instructions...");
        AppendMenuW(hMenu, MF_POPUP | MF_STRING, (UINT_PTR)hBuild, L"Build"); // the submenu goes with hMenu
        if (nSims == 1) // Simulate next to Build: the one Simulate label is an item with its own name, several are a popup
        {
            AppendMenuW(hMenu, MF_STRING, (UINT_PTR)nSimFirstId, simFirst);
            DestroyMenu(hSim);
        }
        else if (nSims > 1)
            AppendMenuW(hMenu, MF_POPUP | MF_STRING, (UINT_PTR)hSim, L"Simulate"); // goes with hMenu
        else if (hSim)
            DestroyMenu(hSim);
        AppendMenuW(hMenu, MF_SEPARATOR, 0, NULL);
    }
    HMENU hSwitch = CreatePopupMenu();
    if (hSwitch)
    {
        for (int nI = 1; nI <= MAX_CADS; nI++)
        {
            // a CAD that is not configured (no program in the registry, as in the Config window) is greyed out; the current one never is
            wchar_t path[MAX_PATH];
            CadLogic::ReadCadPath(nI, path, MAX_PATH);
            wchar_t item[160];
            if (path[0] || nI == nCur)
                wsprintfW(item, L"%.100s", CadName(nI));
            else
                wsprintfW(item, L"%.100s (configure to enable)", CadName(nI));
            AppendMenuW(hSwitch, MF_STRING | (nI == nCur ? MF_CHECKED : 0) | (path[0] || nI == nCur ? 0 : MF_GRAYED), (UINT_PTR)nI, item);
            if (nI != nCur && nI == m_nLastCad) // the last used CAD (when none is current) has a round mark instead of the check
            {
                MENUITEMINFOW mii;
                ZeroMemory(&mii, sizeof(mii));
                mii.cbSize = sizeof(mii);
                mii.fMask = MIIM_FTYPE | MIIM_STATE;
                mii.fType = MFT_STRING | MFT_RADIOCHECK;
                mii.fState = MFS_CHECKED | (path[0] ? 0 : MFS_GRAYED);
                SetMenuItemInfoW(hSwitch, (UINT)nI, FALSE, &mii);
            }
        }
        AppendMenuW(hSwitch, MF_STRING | (nCur == 0 ? MF_CHECKED : 0), 6, L"None");
        AppendMenuW(hSwitch, MF_SEPARATOR, 0, NULL);
        AppendMenuW(hSwitch, MF_STRING, 4, L"CAD Config...");
        AppendMenuW(hSwitch, MF_STRING, 5, L"CAD Statistics...");
        AppendMenuW(hMenu, MF_POPUP | MF_STRING, (UINT_PTR)hSwitch, L"Select CAD"); // the submenu goes with hMenu
    }
    AppendMenuW(hMenu, MF_SEPARATOR, 0, NULL);
    BSTR bstrAsm = AssemblyName(); // only the files <Assembly.Name>.* of this sheet are listed (all of them when the sheet has no such name)
    int nAsm = bstrAsm ? lstrlenW(bstrAsm) : 0;
    HMENU hDesigns = CreatePopupMenu(); // "Available Designs": one entry per CAD, then its files
    if (hDesigns)
    {
        wchar_t head[200];
        if (nAsm && nAsm < 100 && IsPartClass())
            wsprintfW(head, L"%s", bstrAsm); // <Class>.<Name> of a class of one part
        else if (nAsm && nAsm < 100)
            wsprintfW(head, L"Assembly: %s", bstrAsm);
        else
            wsprintfW(head, L"Assembly name not found: all files are listed");
        AppendMenuW(hDesigns, MF_STRING | MF_GRAYED, 0, head); // shows which name the list is filtered by
        AppendMenuW(hDesigns, MF_SEPARATOR, 0, NULL);
    }
    for (int nI = 1; nI <= MAX_CADS; nI++)
    {
        wchar_t dir[64];
        wchar_t ext[64];
        wchar_t label[300];
        wchar_t find[1024];
        int nHere = 0;
        BOOL bMore = FALSE;
        CadLogic::CadDir(nI, dir, 64);
        CadLogic::CadExt(nI, ext, 64); // only the files of the CAD (*.ext), shown without the extension
        hSub[nI - 1] = CreatePopupMenu();
        if (nI == nCur && bstrBook && lstrlenW(bstrBook) < 500 && hSub[nI - 1] && ext[0]) // only the files of the running CAD: a click opens one in it
        {
            WIN32_FIND_DATAW fd;
            HANDLE hFind;
            wsprintfW(find, L"%s\\%s\\*.%s", bstrBook, dir, ext);
            hFind = FindFirstFileW(find, &fd);
            if (hFind != INVALID_HANDLE_VALUE)
            {
                do
                {
                    if (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)
                        continue;
                    int nName = lstrlenW(fd.cFileName);
                    int nExt = lstrlenW(ext);
                    if (nName <= nExt + 1 || fd.cFileName[nName - nExt - 1] != L'.' || lstrcmpiW(fd.cFileName + nName - nExt, ext) != 0)
                        continue; // the pattern can also match longer extensions
                    if (nAsm && (nName <= nAsm + 1 || fd.cFileName[nAsm] != L'.' || CompareStringW(LOCALE_USER_DEFAULT, NORM_IGNORECASE, fd.cFileName, nAsm, bstrAsm, nAsm) != CSTR_EQUAL))
                        continue; // another assembly's file
                    if (nHere >= kMaxPer)
                    {
                        bMore = TRUE;
                        break;
                    }
                    wsprintfW(files[nFiles], L"%s\\%s\\%s", bstrBook, dir, fd.cFileName);
                    fd.cFileName[nName - nExt - 1] = 0; // the menu shows the name without the extension
                    AppendMenuW(hSub[nI - 1], MF_STRING, (UINT_PTR)(kFileId + nFiles), fd.cFileName);
                    nFiles++;
                    nHere++;
                } while (FindNextFileW(hFind, &fd));
                FindClose(hFind);
            }
        }
        if (bMore)
            AppendMenuW(hSub[nI - 1], MF_STRING | MF_GRAYED, 0, L"(more files in the folder)");
        wsprintfW(label, L"%s files (%s)", CadName(nI), dir);
        if (nHere && hSub[nI - 1])
        {
            AppendMenuW(hDesigns, MF_POPUP | MF_STRING, (UINT_PTR)hSub[nI - 1], label);
            bAttached[nI - 1] = hDesigns != NULL;
        }
        else if (nI != nCur)
        {
            wsprintfW(label, L"%s files (%s)", CadName(nI), dir);
            AppendMenuW(hDesigns, MF_STRING | MF_GRAYED, 0, label); // not the running CAD: its files cannot be opened in this one
        }
        else
        {
            wsprintfW(label, L"%s files (%s): none", CadName(nI), dir);
            AppendMenuW(hDesigns, MF_STRING | MF_GRAYED, 0, label); // no folder, or nothing in it
        }
    }
    if (hDesigns && hBuild) // a CAD is set: the designs are in the Build submenu, above Edit build/simulate instructions
    {
        InsertMenuW(hBuild, (UINT)(kBuildId + 4), MF_BYCOMMAND | MF_SEPARATOR, 0, NULL);
        InsertMenuW(hBuild, (UINT)(kBuildId + 4), MF_BYCOMMAND | MF_POPUP | MF_STRING, (UINT_PTR)hDesigns, L"Available Designs"); // goes with hBuild, with its submenus
    }
    else if (hDesigns)
        AppendMenuW(hMenu, MF_POPUP | MF_STRING, (UINT_PTR)hDesigns, L"Available Designs"); // goes with hMenu, with its submenus
    // Full window: the CAD over the sheet area, the tab bar free (checked while it is). Chosen again it goes back into the control.
    if (nCur)
        AppendMenuW(hMenu, MF_STRING | (Logic().DockMode() == 1 ? MF_CHECKED : 0), (UINT_PTR)kDockId, L"Full window");
    if (bPartsListed) // Parts Images: the assembly and every part in its own cell
    {
        AppendMenuW(hMenu, MF_STRING | (m_nParts ? MF_CHECKED : 0), (UINT_PTR)kPartsId, L"Parts Images"); // a check mark: on or off
    }
    AppendMenuW(hMenu, MF_SEPARATOR, 0, NULL);
    HMENU hSave = CreatePopupMenu(); // Save: Save Compact, and the copy without the CAD (made by the sheet: OnEvent("BuildRequested", "NoCad"))
    if (hSave)
    {
        AppendMenuW(hSave, MF_STRING, (UINT_PTR)kNoCadId, L"Export Workbook To...");
        AppendMenuW(hSave, MF_STRING, (UINT_PTR)kSaveId, L"Save Compressed Workbook");
        AppendMenuW(hMenu, MF_POPUP | MF_STRING, (UINT_PTR)hSave, L"Save"); // goes with hMenu
    }
    GetCursorPos(&pt);
    SetForegroundWindow(m_hWnd);
    nCmd = (int)TrackPopupMenu(hMenu, TPM_RETURNCMD | TPM_RIGHTBUTTON, pt.x, pt.y, 0, m_hWnd, NULL);
    PostMessageW(m_hWnd, WM_NULL, 0, 0); // lets the menu close properly
    if (nCmd >= kFileId && nCmd < kFileId + nFiles)
    {
        if (Logic().IsRunning())
        {
            if (!OwnsCad())
                TakeCad(); // a shared CAD: from the control that has it
            m_lpwszOpenFile = files[nCmd - kFileId]; // FileOpen of exactly this file
            RunFileOpen(TRUE);
            m_lpwszOpenFile = NULL;
        }
        else
            Say(L"The CAD is not running: nothing opened", TRUE);
    }
    for (int nI = 0; nI < MAX_CADS; nI++)
        if (hSub[nI] && !bAttached[nI])
            DestroyMenu(hSub[nI]); // made but not used (no folder or no files)
    DestroyMenu(hMenu); // destroys the attached submenus too
    delete[] files;
    SysFreeString(bstrBook);
    SysFreeString(bstrAsm);
    if (nCmd == kDockId)
    {
        VARIANT arg;
        DISPPARAMS dp;
        VariantInit(&arg);
        arg.vt = VT_I4;
        arg.lVal = Logic().DockMode() == 1 ? 0 : 1;
        dp.rgvarg = &arg;
        dp.rgdispidNamedArgs = NULL;
        dp.cArgs = 1;
        dp.cNamedArgs = 0;
        Invoke(5, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &dp, NULL, NULL, NULL); // the Dock property
    }
    else if (nCmd == kGoId)
        MoveCadToCell(nMenuCell >= 0 ? nMenuCell : 0);
    else if (nCmd == kHereId && nHereCell >= 0)
    {
        wchar_t key[16];
        if (nHereCell >= 1)
            wsprintfW(key, L"Part.%d", nHereCell);
        else
            lstrcpyW(key, L"Assembly");
        BuildKey(key); // asks the sheet to build that part (or the assembly), as the Build / Simulate entries do
    }
    else if (nCmd == kHereAllId)
    {
        if (Bag().Count() > 0 || EditAllSteps())
            BuildKey(L"All"); // the All of the Build menu
    }
    else if (nCmd == kPartsId)
    {
        RefreshPartCount(); // the cells are the Part.n labels of the build steps
        SetPartsMode(m_nParts ? 0 : 3);
    }
    else if (nCmd == kBuildId)
    {
        if (Bag().Count() > 0 || EditAllSteps())
            BuildKey(L"All");
    }
    else if (nCmd == kBuildId + 1)
        BuildKey(L"WorkbookAll"); // the sheet's code builds every sheet of the workbook that has a control
    else if (nCmd == kBuildId + 4)
        EditAllSteps();
    else if (nCmd >= kLabelId && nCmd < kLabelId + kMaxLabels)
    {
        BSTR bstrKey = Bag().NameAt(nCmd - kLabelId);
        if (bstrKey)
        {
            if (IsSimLabel(bstrKey))
                StartSim(bstrKey);
            else if (lstrcmpW(bstrKey, L"FileOpen") == 0)
                RunFileOpen(TRUE); // run by the control, not a build of the sheet
            else
                BuildKey(bstrKey);
            SysFreeString(bstrKey);
        }
    }
    else if (nCmd >= kActId && nCmd < kActId + kMaxLabels)
    {
        BSTR bstrKey = CadLogic::ActionName(Logic().Cad(), nCmd - kActId);
        if (bstrKey)
        {
            if (lstrcmpW(bstrKey, L"FileOpen") == 0)
                RunFileOpen(TRUE);
            else
                BuildKey(bstrKey);
            SysFreeString(bstrKey);
        }
    }
    else if (nCmd == kSaveId)
        SaveCompact();
    else if (nCmd == kNoCadId)
        BuildKey(L"NoCad");
    else if (nCmd == 4)
        ShowConfig();
    else if (nCmd == 5)
        ShowStats();
    else if (nCmd == 6 && nCur != 0)
    {
        VARIANT arg;
        DISPPARAMS dp;
        VariantInit(&arg);
        arg.vt = VT_BSTR;
        arg.bstrVal = SysAllocString(L"None");
        dp.rgvarg = &arg;
        dp.rgdispidNamedArgs = NULL;
        dp.cArgs = 1;
        dp.cNamedArgs = 0;
        Invoke(17, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &dp, NULL, NULL, NULL); // The CAD property
        VariantClear(&arg);
    }
    else if (nCmd >= 1 && nCmd <= MAX_CADS && nCmd != nCur && !NewCadHasSteps(nCmd))
    {
        // a CAD that has no build instructions in this workbook is not started: the Edit window opens first, for that CAD, with the labels of the
        // current CAD as a start (all the labels it has, no bodies). Only with text left in it the CAD is switched to.
        // every label the current CAD has, in its order, each with an empty body
        wchar_t* start = new wchar_t[4096];
        if (!start)
            return;
        start[0] = 0;
        // the labels of the current CAD; with None, of the last used one
        const AxStrMap& src = nCur ? Bag() : (m_nLastCad ? m_bag[m_nLastCad - 1] : m_bag[0]);
        for (int nI = 0; nI < src.Count(); nI++)
        {
            BSTR bstrName = src.NameAt(nI);
            if (bstrName && lstrlenW(start) + lstrlenW(bstrName) + 8 < 4096)
            {
                lstrcatW(start, L":");
                lstrcatW(start, bstrName);
                lstrcatW(start, L"\r\n\r\n");
            }
            SysFreeString(bstrName);
        }
        BOOL bGo = EditAllSteps(nCmd, start);
        delete[] start;
        if (bGo)
            SwitchCad(nCmd);
    }
    else if (nCmd >= 1 && nCmd <= MAX_CADS && nCmd != nCur)
    {
        VARIANT arg;
        DISPPARAMS dp;
        VariantInit(&arg);
        arg.vt = VT_BSTR;
        arg.bstrVal = SysAllocString(CadName(nCmd));
        dp.rgvarg = &arg;
        dp.rgdispidNamedArgs = NULL;
        dp.cArgs = 1;
        dp.cNamedArgs = 0;
        Invoke(17, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &dp, NULL, NULL, NULL); // The CAD property
        VariantClear(&arg);
    }
}

// ---------------------------------------------------------------------------
// The CAD Statistics window: for each CAD the program, the files in its folder next to the workbook, what CleanUp would remove, the
// build steps stored in the control, and the registry settings, as a table in a fixed font. Read only.
// ---------------------------------------------------------------------------

static void PutText(wchar_t* lpwszBuf, int nCap, const wchar_t* lpcwstrText)
{
    int nLen = lstrlenW(lpwszBuf);
    int nK = 0;
    while (lpcwstrText[nK] && nLen + nK < nCap - 1)
    {
        lpwszBuf[nLen + nK] = lpcwstrText[nK];
        nK++;
    }
    lpwszBuf[nLen + nK] = 0;
}

// One row of the table: the label and one cell per CAD (one per CAD slot).
static void PutRow(wchar_t* lpwszBuf, int nCap, const wchar_t* lpcwstrLabel, wchar_t cell[MAX_CADS][64])
{
    wchar_t line[400];
    wsprintfW(line, L"%-20s%-20s%-20s%-20s\r\n", lpcwstrLabel, cell[0], cell[1], cell[2]);
    PutText(lpwszBuf, nCap, line);
}

// TRUE when lpcwstrText begins with lpcwstrStart.
static BOOL StartsWith(const wchar_t* lpcwstrText, const wchar_t* lpcwstrStart)
{
    int nI = 0;
    while (lpcwstrStart[nI])
    {
        if (lpcwstrText[nI] != lpcwstrStart[nI])
            return FALSE;
        nI++;
    }
    return TRUE;
}

struct FolderStat
{
    int nFiles;
    DWORD dwKB;
    FILETIME ftNew;
    int nLeft;
};

// Files directly in <book>\<dir>: count, size in KB (rounded down per file), newest time; and the leftovers of the CAD (temp is a
// folder name: the files in it; with a leading dot: the files of the folder with that extension). FALSE when the folder is not there.
static BOOL ScanFolder(const wchar_t* lpcwstrBook, const wchar_t* lpcwstrDir, const wchar_t* lpcwstrTemp, FolderStat* pSt)
{
    wchar_t find[1024];
    WIN32_FIND_DATAW fd;
    HANDLE hFind;
    int nTemp = lstrlenW(lpcwstrTemp);
    pSt->nFiles = 0;
    pSt->dwKB = 0;
    pSt->ftNew.dwLowDateTime = 0;
    pSt->ftNew.dwHighDateTime = 0;
    pSt->nLeft = 0;
    wsprintfW(find, L"%s\\%s\\*", lpcwstrBook, lpcwstrDir);
    hFind = FindFirstFileW(find, &fd);
    if (hFind == INVALID_HANDLE_VALUE)
        return FALSE;
    do
    {
        if (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)
            continue;
        pSt->nFiles++;
        pSt->dwKB += (fd.nFileSizeHigh << 22) | (fd.nFileSizeLow >> 10);
        if (CompareFileTime(&fd.ftLastWriteTime, &pSt->ftNew) > 0)
            pSt->ftNew = fd.ftLastWriteTime;
        if (lpcwstrTemp[0] == L'.')
        {
            int nName = lstrlenW(fd.cFileName);
            if (nName > nTemp && lstrcmpiW(fd.cFileName + nName - nTemp, lpcwstrTemp) == 0)
                pSt->nLeft++;
        }
    } while (FindNextFileW(hFind, &fd));
    FindClose(hFind);
    if (lpcwstrTemp[0] && lpcwstrTemp[0] != L'.')
    {
        wsprintfW(find, L"%s\\%s\\%s\\*", lpcwstrBook, lpcwstrDir, lpcwstrTemp);
        hFind = FindFirstFileW(find, &fd);
        if (hFind != INVALID_HANDLE_VALUE)
        {
            do
            {
                if (!(fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY))
                    pSt->nLeft++;
            } while (FindNextFileW(hFind, &fd));
            FindClose(hFind);
        }
    }
    return TRUE;
}

// Builds the text of the Stats window: a table with one column for each CAD slot (program configured, state, MCP server class, port, MCP command, the
// folder, and what the workbook holds for it) in lpwszOut, nCap characters at most.
void CAxView::BuildStats(wchar_t* lpwszOut, int nCap)
{
    const wchar_t* kName[MAX_CADS];
    wchar_t cell[MAX_CADS][64];
    wchar_t line[1200];
    int nParts[MAX_CADS] = { 0 };
    BOOL bAsm[MAX_CADS] = { FALSE };
    DWORD dwChars[MAX_CADS] = { 0 };
    for (int nName = 0; nName < MAX_CADS; nName++)
        kName[nName] = CadLogic::CadName(nName + 1);
    BSTR bstrBook = WorkbookDir();
    int nCur = Logic().Cad();
    lpwszOut[0] = 0;
    wsprintfW(line, L"Workbook folder: %s\r\n\r\n", bstrBook ? bstrBook : L"(the workbook has not been saved)");
    PutText(lpwszOut, nCap, line);
    for (int nI = 0; nI < MAX_CADS; nI++)
        lstrcpyW(cell[nI], kName[nI]);
    PutRow(lpwszOut, nCap, L"", cell);
    // program
    for (int nI = 0; nI < MAX_CADS; nI++)
    {
        wchar_t path[MAX_PATH];
        CadLogic::ReadCadPath(nI + 1, path, MAX_PATH);
        lstrcpyW(cell[nI], path[0] ? L"yes" : L"no");
    }
    PutRow(lpwszOut, nCap, L"Program configured", cell);
    for (int nI = 0; nI < MAX_CADS; nI++)
        lstrcpyW(cell[nI], nCur == nI + 1 ? (Logic().IsRunning() ? L"current, running" : L"current") : L"");
    PutRow(lpwszOut, nCap, L"State", cell);
    // MCP: the Mcp2Com class of each CAD (registry McpServer; empty = in-process), and what is known of the running one
    for (int nI = 0; nI < MAX_CADS; nI++)
    {
        CadLogic::CadValue(nI + 1, L"McpServer", cell[nI], 64);
        if (!cell[nI][0])
            lstrcpyW(cell[nI], L"in-process");
    }
    PutRow(lpwszOut, nCap, L"MCP server class", cell);
    for (int nI = 0; nI < MAX_CADS; nI++)
        lstrcpyW(cell[nI], L"-");
    if (nCur && CadLogic::PortOwn(nCur) && Logic().IsRunning() && Logic().Port() > 0)
        wsprintfW(cell[nCur - 1], L"%ld", Logic().Port());
    if (nCur && CadLogic::PortScan(nCur) && Logic().IsRunning() && m_lScanPort > 0)
        wsprintfW(cell[nCur - 1], L"%ld", m_lScanPort);
    PutRow(lpwszOut, nCap, L"Port (running)", cell);
    for (int nI = 0; nI < MAX_CADS; nI++)
    {
        BSTR bstrAct = CadLogic::ActionGet(nI + 1, L":McpCommand"); // the ::McpCommand text of the CAD, as it is
        wchar_t* lpwszLine = FirstLine(bstrAct);
        lstrcpynW(cell[nI], lpwszLine ? lpwszLine : L"-", 64);
        delete[] lpwszLine;
        SysFreeString(bstrAct);
    }
    PutRow(lpwszOut, nCap, L"MCP command", cell);
    // the folder of each CAD
    {
        FolderStat st[MAX_CADS];
        BOOL bFolder[MAX_CADS];
        ZeroMemory(st, sizeof(st));
        for (int nI = 0; nI < MAX_CADS; nI++)
        {
            wchar_t dir[64];
            wchar_t temp[64];
            CadLogic::CadDir(nI + 1, dir, 64);
            CadLogic::CadTemp(nI + 1, temp, 64);
            bFolder[nI] = bstrBook && lstrlenW(bstrBook) < 500 && ScanFolder(bstrBook, dir, temp, &st[nI]);
        }
        for (int nI = 0; nI < MAX_CADS; nI++)
            wsprintfW(cell[nI], bFolder[nI] ? L"%d" : L"no folder", st[nI].nFiles);
        PutRow(lpwszOut, nCap, L"Files in folder", cell);
        for (int nI = 0; nI < MAX_CADS; nI++)
            wsprintfW(cell[nI], bFolder[nI] ? L"%lu" : L"", (unsigned long)st[nI].dwKB);
        PutRow(lpwszOut, nCap, L"Size (KB)", cell);
        for (int nI = 0; nI < MAX_CADS; nI++)
        {
            cell[nI][0] = 0;
            if (bFolder[nI] && (st[nI].ftNew.dwLowDateTime || st[nI].ftNew.dwHighDateTime))
            {
                FILETIME ftLocal;
                SYSTEMTIME stm;
                if (FileTimeToLocalFileTime(&st[nI].ftNew, &ftLocal) && FileTimeToSystemTime(&ftLocal, &stm))
                    wsprintfW(cell[nI], L"%04d-%02d-%02d %02d:%02d", stm.wYear, stm.wMonth, stm.wDay, stm.wHour, stm.wMinute);
            }
        }
        PutRow(lpwszOut, nCap, L"Newest file", cell);
        for (int nI = 0; nI < MAX_CADS; nI++)
        {
            wchar_t temp[64];
            CadLogic::CadTemp(nI + 1, temp, 64);
            if (!temp[0])
                lstrcpyW(cell[nI], L"-");
            else
                wsprintfW(cell[nI], bFolder[nI] ? L"%d" : L"", st[nI].nLeft);
        }
        PutRow(lpwszOut, nCap, L"Leftovers (Temp)", cell);
    }
    // the build steps stored in the control: each CAD has its own bag, with the names Part.<n> and Assembly
    for (int nI = 0; nI < MAX_CADS; nI++)
    {
        for (int nK = 0, nCount = m_bag[nI].Count(); nK < nCount; nK++)
        {
            BSTR bstrName = m_bag[nI].NameAt(nK);
            if (!bstrName)
                continue;
            if (lstrcmpW(bstrName, L"Assembly") == 0)
                bAsm[nI] = TRUE;
            else if (StartsWith(bstrName, L"Part."))
                nParts[nI]++;
            else
            {
                SysFreeString(bstrName);
                continue; // another name in the bag
            }
            BSTR bstrText = m_bag[nI].Get(bstrName);
            if (bstrText)
            {
                dwChars[nI] += SysStringLen(bstrText);
                SysFreeString(bstrText);
            }
            SysFreeString(bstrName);
        }
    }
    for (int nI = 0; nI < MAX_CADS; nI++)
        wsprintfW(cell[nI], L"%d", nParts[nI]);
    PutRow(lpwszOut, nCap, L"Stored part steps", cell);
    for (int nI = 0; nI < MAX_CADS; nI++)
        lstrcpyW(cell[nI], bAsm[nI] ? L"yes" : L"no");
    PutRow(lpwszOut, nCap, L"Stored assembly", cell);
    for (int nI = 0; nI < MAX_CADS; nI++)
        wsprintfW(cell[nI], L"%lu", (unsigned long)dwChars[nI]);
    PutRow(lpwszOut, nCap, L"Steps (characters)", cell);
    // registry settings
    for (int nI = 0; nI < MAX_CADS; nI++)
        CadLogic::CadExt(nI + 1, cell[nI], 64);
    PutRow(lpwszOut, nCap, L"Extension", cell);
    for (int nI = 0; nI < MAX_CADS; nI++)
        CadLogic::CadDir(nI + 1, cell[nI], 64);
    PutRow(lpwszOut, nCap, L"Folder", cell);
    for (int nI = 0; nI < MAX_CADS; nI++)
    {
        CadLogic::CadTemp(nI + 1, cell[nI], 64);
        if (!cell[nI][0])
            lstrcpyW(cell[nI], L"-");
    }
    PutRow(lpwszOut, nCap, L"Temp", cell);
    for (int nI = 0; nI < MAX_CADS; nI++)
    {
        CadLogic::CadValue(nI + 1, L"WindowClass", cell[nI], 64);
        if (!cell[nI][0])
            lstrcpyW(cell[nI], L"(default)");
    }
    PutRow(lpwszOut, nCap, L"Window class", cell);
    PutText(lpwszOut, nCap, L"\r\nPrograms:\r\n");
    for (int nI = 0; nI < MAX_CADS; nI++)
    {
        wchar_t path[MAX_PATH];
        CadLogic::ReadCadPath(nI + 1, path, MAX_PATH);
        wsprintfW(line, L"  %-12s%s\r\n", kName[nI], path[0] ? path : L"(not set)");
        PutText(lpwszOut, nCap, line);
    }
    SysFreeString(bstrBook);
}

struct StatsData
{
    wchar_t* text;                                  // the table
    int nCap;
    void (*pfnOther)(void*);                        // opens the Config window; NULL when this window was opened from it
    void (*pfnText)(void*, wchar_t*, int);          // builds the table again (the Config window may have changed things)
    void* pCtx;
};

// Dialog procedure of the Stats window (IDD_STATS): a read-only box with the table in a fixed font, resizable. The Config button opens the Config
// window (not enabled when this window was opened from it) and builds the table again afterwards.
static INT_PTR CALLBACK StatsProc(HWND hDlg, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
    switch (uMsg)
    {
    case WM_INITDIALOG:
    {
        StatsData* pData = (StatsData*)lParam;
        SetWindowLongPtrW(hDlg, GWLP_USERDATA, (LONG_PTR)pData);
        SendDlgItemMessageW(hDlg, IDC_STAT_TEXT, WM_SETFONT, (WPARAM)GetStockObject(ANSI_FIXED_FONT), FALSE);
        SetDlgItemTextW(hDlg, IDC_STAT_TEXT, pData->text);
        EnableWindow(GetDlgItem(hDlg, IDC_STAT_CONFIG), pData->pfnOther != NULL);
        return TRUE;
    }
    case WM_SIZE:
    {
        RECT rc;
        GetClientRect(hDlg, &rc);
        MoveWindow(GetDlgItem(hDlg, IDC_STAT_TEXT), 6, 6, rc.right - 12, rc.bottom - 40, TRUE);
        MoveWindow(GetDlgItem(hDlg, IDOK), rc.right - 62, rc.bottom - 28, 56, 22, TRUE);
        MoveWindow(GetDlgItem(hDlg, IDC_STAT_CONFIG), 6, rc.bottom - 28, 100, 22, TRUE);
        return TRUE;
    }
    case WM_COMMAND:
        if (LOWORD(wParam) == IDC_STAT_CONFIG && HIWORD(wParam) == BN_CLICKED)
        {
            StatsData* pData = (StatsData*)GetWindowLongPtrW(hDlg, GWLP_USERDATA);
            if (pData && pData->pfnOther)
            {
                pData->pfnOther(pData->pCtx);
                pData->pfnText(pData->pCtx, pData->text, pData->nCap); // Config may have changed the programs
                SetDlgItemTextW(hDlg, IDC_STAT_TEXT, pData->text);
            }
            return TRUE;
        }
        if (LOWORD(wParam) == IDOK || LOWORD(wParam) == IDCANCEL)
        {
            EndDialog(hDlg, 1);
            return TRUE;
        }
        break;
    }
    return FALSE;
}

// The Stats and Config windows open each other through these: the window that was opened from the other has no button back.
void CAxView::StatsFromConfig(void* pCtx)
{
    static_cast<CAxView*>(pCtx)->ShowStats(TRUE);
}

void CAxView::ConfigFromStats(void* pCtx)
{
    static_cast<CAxView*>(pCtx)->ShowConfig(TRUE);
}

// Callback of the Stats window: builds the table again.
void CAxView::StatsText(void* pCtx, wchar_t* lpwszOut, int nCap)
{
    static_cast<CAxView*>(pCtx)->BuildStats(lpwszOut, nCap);
}

// Shows the Stats window (modal). bFromConfig: opened from the Config window, so it has no Config button.
void CAxView::ShowStats(BOOL bFromConfig)
{
    StatsData data;
    wchar_t* lpwszText = new wchar_t[8000];
    HWND hOwner = (m_hWnd && IsWindow(m_hWnd)) ? m_hWnd : ((m_hAux && IsWindow(m_hAux)) ? m_hAux : GetActiveWindow());
    if (!lpwszText)
        return;
    BuildStats(lpwszText, 8000);
    data.text = lpwszText;
    data.nCap = 8000;
    data.pfnOther = bFromConfig ? NULL : &CAxView::ConfigFromStats;
    data.pfnText = &CAxView::StatsText;
    data.pCtx = this;
    DialogBoxParamW((HINSTANCE)&__ImageBase, MAKEINTRESOURCEW(IDD_STATS), hOwner, StatsProc, (LPARAM)&data);
    delete[] lpwszText;
}

// the build instructions window: one multi-line edit box. data.in is the text to show (lines ended by CR LF); after OK data.out is
// the new text (allocated here, the caller frees it).
struct StepsData
{
    const wchar_t* title;
    const wchar_t* in;
    wchar_t* out;
};

// Import: reads a text file (UTF-8, else the ANSI code page) into the box, replacing its text. Export: writes the text of the box as UTF-8.
static void StepsImport(HWND hDlg)
{
    wchar_t file[MAX_PATH];
    OPENFILENAMEW ofn;
    HANDLE hFile;
    DWORD dwSize, dwRead = 0;
    char* lpBytes;
    file[0] = 0;
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hDlg;
    ofn.lpstrFilter = L"Text files (*.txt;*.bas)\0*.txt;*.bas\0All files (*.*)\0*.*\0";
    ofn.lpstrFile = file;
    ofn.nMaxFile = MAX_PATH;
    ofn.lpstrTitle = L"Import build instructions";
    ofn.Flags = OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_HIDEREADONLY | OFN_NOCHANGEDIR;
    if (!GetOpenFileNameW(&ofn) || !file[0])
        return;
    hFile = CreateFileW(file, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    if (hFile == INVALID_HANDLE_VALUE)
    {
        MessageBoxW(hDlg, L"The file cannot be opened.", L"AxCAD - build instructions", MB_OK | MB_ICONWARNING);
        return;
    }
    dwSize = GetFileSize(hFile, NULL);
    lpBytes = new char[dwSize + 1];
    if (lpBytes && ReadFile(hFile, lpBytes, dwSize, &dwRead, NULL))
    {
        const char* lpSrc = lpBytes;
        int nSrc = (int)dwRead;
        UINT cp = CP_UTF8;
        int nWide;
        wchar_t* lpwsz;
        if (nSrc >= 3 && (unsigned char)lpSrc[0] == 0xEF && (unsigned char)lpSrc[1] == 0xBB && (unsigned char)lpSrc[2] == 0xBF)
        {
            lpSrc += 3; // a UTF-8 mark
            nSrc -= 3;
        }
        nWide = MultiByteToWideChar(cp, MB_ERR_INVALID_CHARS, lpSrc, nSrc, NULL, 0);
        if (nWide <= 0 && nSrc > 0)
        {
            cp = CP_ACP; // not UTF-8
            nWide = MultiByteToWideChar(cp, 0, lpSrc, nSrc, NULL, 0);
        }
        lpwsz = new wchar_t[2 * (nWide > 0 ? nWide : 0) + 2];
        if (lpwsz)
        {
            wchar_t* lpwszTmp = new wchar_t[(nWide > 0 ? nWide : 0) + 1];
            if (lpwszTmp)
            {
                int nO = 0;
                if (nWide > 0)
                    MultiByteToWideChar(cp, cp == CP_UTF8 ? MB_ERR_INVALID_CHARS : 0, lpSrc, nSrc, lpwszTmp, nWide);
                for (int nI = 0; nI < nWide; nI++) // lines to CR LF
                {
                    if (lpwszTmp[nI] == L'\r')
                        continue;
                    if (lpwszTmp[nI] == L'\n')
                        lpwsz[nO++] = L'\r';
                    lpwsz[nO++] = lpwszTmp[nI];
                }
                lpwsz[nO] = 0;
                SetDlgItemTextW(hDlg, IDC_STEPS_TEXT, lpwsz);
                delete[] lpwszTmp;
            }
            delete[] lpwsz;
        }
    }
    delete[] lpBytes;
    CloseHandle(hFile);
}

// The Export button of the build instructions window: saves its text to a .txt file chosen in the Save dialog.
static void StepsExport(HWND hDlg)
{
    wchar_t file[MAX_PATH];
    OPENFILENAMEW ofn;
    int nLen = GetWindowTextLengthW(GetDlgItem(hDlg, IDC_STEPS_TEXT));
    wchar_t* lpwsz = new wchar_t[nLen + 1];
    file[0] = 0;
    if (!lpwsz)
        return;
    GetDlgItemTextW(hDlg, IDC_STEPS_TEXT, lpwsz, nLen + 1);
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hDlg;
    ofn.lpstrFilter = L"Text files (*.txt)\0*.txt\0All files (*.*)\0*.*\0";
    ofn.lpstrFile = file;
    ofn.nMaxFile = MAX_PATH;
    ofn.lpstrDefExt = L"txt";
    ofn.lpstrTitle = L"Export build instructions";
    ofn.Flags = OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST | OFN_HIDEREADONLY | OFN_NOCHANGEDIR;
    if (GetSaveFileNameW(&ofn) && file[0])
    {
        int nBytes = nLen > 0 ? WideCharToMultiByte(CP_UTF8, 0, lpwsz, nLen, NULL, 0, NULL, NULL) : 0;
        char* lpBytes = new char[nBytes + 1];
        HANDLE hFile = lpBytes ? CreateFileW(file, GENERIC_WRITE, 0, NULL, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL) : INVALID_HANDLE_VALUE;
        DWORD dwWritten = 0;
        if (hFile != INVALID_HANDLE_VALUE)
        {
            if (nBytes > 0)
                WideCharToMultiByte(CP_UTF8, 0, lpwsz, nLen, lpBytes, nBytes, NULL, NULL);
            if (!WriteFile(hFile, lpBytes, (DWORD)nBytes, &dwWritten, NULL) || dwWritten != (DWORD)nBytes)
                MessageBoxW(hDlg, L"The file could not be written.", L"AxCAD - build instructions", MB_OK | MB_ICONWARNING);
            CloseHandle(hFile);
        }
        else
            MessageBoxW(hDlg, L"The file cannot be created.", L"AxCAD - build instructions", MB_OK | MB_ICONWARNING);
        delete[] lpBytes;
    }
    delete[] lpwsz;
}

// Dialog procedure of the build instructions window (IDD_STEPS): one big multi-line edit box in a fixed font; Export saves the text to a file; OK
// hands the edited text back in StepsData::out.
static INT_PTR CALLBACK StepsProc(HWND hDlg, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
    switch (uMsg)
    {
    case WM_INITDIALOG:
    {
        StepsData* pData = (StepsData*)lParam;
        SetWindowLongPtrW(hDlg, GWLP_USERDATA, (LONG_PTR)pData);
        SetWindowTextW(hDlg, pData->title);
        SendDlgItemMessageW(hDlg, IDC_STEPS_TEXT, WM_SETFONT, (WPARAM)GetStockObject(ANSI_FIXED_FONT), FALSE);
        SendDlgItemMessageW(hDlg, IDC_STEPS_TEXT, EM_SETLIMITTEXT, 0, 0); // as much as the box can hold
        SetDlgItemTextW(hDlg, IDC_STEPS_TEXT, pData->in);
        SendDlgItemMessageW(hDlg, IDC_STEPS_TEXT, EM_SETSEL, 0, 0);
        SetFocus(GetDlgItem(hDlg, IDC_STEPS_TEXT));
        return FALSE; // the focus is set here
    }
    case WM_SIZE:
    {
        RECT rc;
        GetClientRect(hDlg, &rc);
        MoveWindow(GetDlgItem(hDlg, IDC_STEPS_TEXT), 6, 6, rc.right - 12, rc.bottom - 40, TRUE);
        MoveWindow(GetDlgItem(hDlg, IDC_STEPS_CLEAR), 6, rc.bottom - 28, 56, 22, TRUE);
        MoveWindow(GetDlgItem(hDlg, IDC_STEPS_IMPORT), 66, rc.bottom - 28, 66, 22, TRUE);
        MoveWindow(GetDlgItem(hDlg, IDC_STEPS_EXPORT), 136, rc.bottom - 28, 66, 22, TRUE);
        MoveWindow(GetDlgItem(hDlg, IDOK), rc.right - 122, rc.bottom - 28, 56, 22, TRUE);
        MoveWindow(GetDlgItem(hDlg, IDCANCEL), rc.right - 62, rc.bottom - 28, 56, 22, TRUE);
        return TRUE;
    }
    case WM_COMMAND:
        if (LOWORD(wParam) == IDC_STEPS_CLEAR)
        {
            SetDlgItemTextW(hDlg, IDC_STEPS_TEXT, L"");
            SetFocus(GetDlgItem(hDlg, IDC_STEPS_TEXT));
            return TRUE;
        }
        if (LOWORD(wParam) == IDC_STEPS_IMPORT)
        {
            StepsImport(hDlg);
            return TRUE;
        }
        if (LOWORD(wParam) == IDC_STEPS_EXPORT)
        {
            StepsExport(hDlg);
            return TRUE;
        }
        if (LOWORD(wParam) == IDOK)
        {
            StepsData* pData = (StepsData*)GetWindowLongPtrW(hDlg, GWLP_USERDATA);
            int nLen = GetWindowTextLengthW(GetDlgItem(hDlg, IDC_STEPS_TEXT));
            pData->out = new wchar_t[nLen + 1];
            if (pData->out)
                GetDlgItemTextW(hDlg, IDC_STEPS_TEXT, pData->out, nLen + 1);
            EndDialog(hDlg, pData->out ? 1 : 0);
            return TRUE;
        }
        if (LOWORD(wParam) == IDCANCEL)
        {
            EndDialog(hDlg, 0);
            return TRUE;
        }
        break;
    }
    return FALSE;
}

// Shows the box with *pText (lines ended by LF) and, after OK, replaces *pText with the new text (lines ended by LF, no trailing line
// breaks). FALSE on Cancel: *pText is left as it was.
static BOOL EditStepsBox(HWND hOwner, const wchar_t* lpcwstrTitle, BSTR* pText)
{
    StepsData data;
    int nLen = *pText ? (int)SysStringLen(*pText) : 0;
    wchar_t* lpwszIn = new wchar_t[2 * nLen + 1];
    int nO = 0;
    INT_PTR nRes;
    if (!lpwszIn)
        return FALSE;
    for (int nI = 0; nI < nLen; nI++)
    {
        wchar_t ch = (*pText)[nI];
        if (ch == L'\r')
            continue;
        if (ch == L'\n')
            lpwszIn[nO++] = L'\r';
        lpwszIn[nO++] = ch;
    }
    lpwszIn[nO] = 0;
    data.title = lpcwstrTitle;
    data.in = lpwszIn;
    data.out = NULL;
    nRes = DialogBoxParamW((HINSTANCE)&__ImageBase, MAKEINTRESOURCEW(IDD_STEPS), hOwner, StepsProc, (LPARAM)&data);
    delete[] lpwszIn;
    if (nRes != 1 || !data.out)
    {
        delete[] data.out;
        return FALSE;
    }
    nLen = lstrlenW(data.out);
    nO = 0;
    for (int nI = 0; nI < nLen; nI++)
        if (data.out[nI] != L'\r')
            data.out[nO++] = data.out[nI];
    while (nO > 0 && data.out[nO - 1] == L'\n')
        nO--;
    SysFreeString(*pText);
    *pText = SysAllocStringLen(data.out, (UINT)nO);
    delete[] data.out;
    return *pText != NULL;
}

// Joins the entries of the bag into the text of the window: a label line :<name>, then the lines of that entry, entries separated by a blank line.
static BSTR JoinSteps(const AxStrMap& bag)
{
    int nTotal = 0;
    BSTR bstrOut;
    wchar_t* lpwszAll;
    for (int nI = 0; nI < bag.Count(); nI++)
    {
        BSTR bstrKey = bag.NameAt(nI);
        BSTR bstrText = bstrKey ? bag.Get(bstrKey) : NULL;
        nTotal += (bstrKey ? (int)SysStringLen(bstrKey) : 0) + (bstrText ? (int)SysStringLen(bstrText) : 0) + 4;
        SysFreeString(bstrKey);
        SysFreeString(bstrText);
    }
    lpwszAll = new wchar_t[nTotal + 1];
    if (!lpwszAll)
        return NULL;
    lpwszAll[0] = 0;
    for (int nI = 0; nI < bag.Count(); nI++)
    {
        BSTR bstrKey = bag.NameAt(nI);
        BSTR bstrText = bstrKey ? bag.Get(bstrKey) : NULL;
        if (bstrKey)
        {
            if (nI > 0)
                lstrcatW(lpwszAll, L"\n");
            lstrcatW(lpwszAll, L":");
            lstrcatW(lpwszAll, bstrKey);
            lstrcatW(lpwszAll, L"\n");
            if (bstrText)
            {
                lstrcatW(lpwszAll, bstrText);
                lstrcatW(lpwszAll, L"\n");
            }
        }
        SysFreeString(bstrKey);
        SysFreeString(bstrText);
    }
    bstrOut = SysAllocString(lpwszAll);
    delete[] lpwszAll;
    return bstrOut;
}

// Splits the text of the window at its label lines into tmp. A label line is a line that is only :<name> (blanks around it do not count). FALSE
// with a message in lpwszErr when something is wrong: text before the first label (a ; comment line is allowed there), an empty or repeated label.
static BOOL SplitSteps(const wchar_t* lpcwstrText, AxStrMap* pTmp, wchar_t* lpwszErr)
{
    int nLen = lstrlenW(lpcwstrText);
    int nLine = 0;
    int nPos = 0;
    wchar_t key[128];
    wchar_t* lpwszBody = new wchar_t[nLen + 2];
    int nBody = 0;
    BOOL bHaveKey = FALSE;
    BOOL bOk = TRUE;
    if (!lpwszBody)
        return FALSE;
    key[0] = 0;
    while (bOk && nPos <= nLen)
    {
        int nEnd = nPos;
        int nFrom, nTo;
        nLine++;
        while (nEnd < nLen && lpcwstrText[nEnd] != L'\n')
            nEnd++;
        nFrom = nPos;
        nTo = nEnd;
        while (nFrom < nTo && (lpcwstrText[nFrom] == L' ' || lpcwstrText[nFrom] == L'\t'))
            nFrom++;
        while (nTo > nFrom && (lpcwstrText[nTo - 1] == L' ' || lpcwstrText[nTo - 1] == L'\t'))
            nTo--;
        if (nTo > nFrom && lpcwstrText[nFrom] == L':')
        {
            // a label: first store the lines of the previous one
            if (bHaveKey)
            {
                while (nBody > 0 && lpwszBody[nBody - 1] == L'\n')
                    nBody--;
                lpwszBody[nBody] = 0;
                if (nBody > 0)
                    pTmp->Set(key, lpwszBody);
            }
            nBody = 0;
            nFrom++;
            while (nFrom < nTo && (lpcwstrText[nFrom] == L' ' || lpcwstrText[nFrom] == L'\t'))
                nFrom++;
            if (nTo - nFrom <= 0 || nTo - nFrom >= 128)
            {
                wsprintfW(lpwszErr, L"Line %d: a label must be : and a name (for example :Part.1).", nLine);
                bOk = FALSE;
            }
            else
            {
                lstrcpynW(key, lpcwstrText + nFrom, nTo - nFrom + 1);
                if (pTmp->Has(key))
                {
                    wsprintfW(lpwszErr, L"Line %d: the label :%.100s is used twice.", nLine, key);
                    bOk = FALSE;
                }
                else
                {
                    pTmp->Set(key, L""); // marks the label as used; an empty entry is dropped below
                    bHaveKey = TRUE;
                }
            }
        }
        else if (!bHaveKey)
        {
            if (nTo > nFrom && lpcwstrText[nFrom] != L';') // a ; comment line may come before the first label
            {
                wsprintfW(lpwszErr, L"Line %d: a line before the first label. Start with a label such as :Part.1.", nLine);
                bOk = FALSE;
            }
        }
        else
        {
            for (int nI = nPos; nI < nEnd; nI++)
                lpwszBody[nBody++] = lpcwstrText[nI];
            lpwszBody[nBody++] = L'\n';
        }
        nPos = nEnd + 1;
    }
    if (bOk && bHaveKey)
    {
        while (nBody > 0 && lpwszBody[nBody - 1] == L'\n')
            nBody--;
        lpwszBody[nBody] = 0;
        pTmp->Set(key, lpwszBody);
    }
    delete[] lpwszBody;
    return bOk;
}

// The window with all build instructions of the current CAD: a label line (:Part.1 ...) before each part's lines. The labels are free: any
// number of parts, written or copied here. The window has Clear, Import (from a text file) and Export. After OK the whole bag is replaced by
// what the text says (labels without lines are dropped); a mistake in the labels is reported and the window opens again with the same text.
// TRUE when the bag has entries afterwards.
BOOL CAxView::EditAllSteps(int nCad, const wchar_t* lpcwstrStart)
{
    wchar_t title[200], err[300];
    int nUse = nCad ? nCad : Logic().Cad(); // The CAD whose bag is edited: the one given, else the current one
    AxStrMap& bag = (nCad >= 1 && nCad <= MAX_CADS) ? m_bag[nCad - 1] : Bag();
    BSTR bstrText = lpcwstrStart ? SysAllocString(lpcwstrStart) : JoinSteps(bag);
    HWND hOwner = (m_hWnd && IsWindow(m_hWnd)) ? m_hWnd : ((m_hAux && IsWindow(m_hAux)) ? m_hAux : GetActiveWindow());
    if (!bstrText)
        bstrText = SysAllocString(L"");
    if (!bstrText)
        return bag.Count() > 0;
    wsprintfW(title, L"Build/simulate instructions - %s", CadName(nUse));
    for (;;)
    {
        AxStrMap tmp;
        err[0] = 0;
        if (!EditStepsBox(hOwner, title, &bstrText))
            break; // Cancel: nothing changes
        if (SplitSteps(bstrText, &tmp, err))
        {
            bag.Clear();
            for (int nI = 0; nI < tmp.Count(); nI++)
            {
                BSTR bstrKey = tmp.NameAt(nI);
                BSTR bstrBody = bstrKey ? tmp.Get(bstrKey) : NULL;
                if (bstrKey && bstrBody && bstrBody[0])
                    bag.Set(bstrKey, bstrBody);
                SysFreeString(bstrKey);
                SysFreeString(bstrBody);
            }
            m_bDirty = TRUE;
            m_cpNotify.FireChanged(13); // as SetText and RemoveText do
            RefreshPartCount();
            break;
        }
        MessageBoxW(hOwner, err, L"AxCAD - build instructions", MB_OK | MB_ICONWARNING);
    }
    SysFreeString(bstrText);
    return bag.Count() > 0;
}

// Asks the sheet to build: OnEvent("BuildRequested", key) with the label (Part.1, Assembly ...) or All.
// The assembly of ONE part that is hidden (::Part.1, the part is the assembly): Assembly then builds that part. With more parts, Assembly brings the saved parts together as before.
void CAxView::BuildKey(const wchar_t* lpcwstrKey)
{
    wchar_t part[64];
    if (lstrcmpW(lpcwstrKey, L"Assembly") == 0 && OnePartLabel(part, 64))
    {
        FireCad(L"BuildRequested", part);
        return;
    }
    FireCad(L"BuildRequested", lpcwstrKey);
}

// shows the Config window (only on an interactive desktop; modal, with its own message loop, so the host needs no pump).
// After OK: if the current CAD has a program, it is used. If the sheet's CAD has none and exactly one CAD is ticked, that CAD
// becomes the CAD property. TRUE when the current CAD has a program afterwards.
BOOL CAxView::ShowConfig(BOOL bFromStats)
{
    USEROBJECTFLAGS uof;
    DWORD dwNeed = 0;
    memset(&uof, 0, sizeof(uof));
    if (!GetUserObjectInformationW(GetProcessWindowStation(), UOI_FLAGS, &uof, sizeof(uof), &dwNeed) || !(uof.dwFlags & WSF_VISIBLE))
        return FALSE; // no interactive desktop: nobody could answer
    CfgData data;
    memset(&data, 0, sizeof(data));
    data.nSheetCad = Logic().Cad();
    data.pfnOther = bFromStats ? NULL : &CAxView::StatsFromConfig;
    data.pCtx = this;
    HWND hOwner = (m_hWnd && IsWindow(m_hWnd)) ? m_hWnd : ((m_hAux && IsWindow(m_hAux)) ? m_hAux : GetActiveWindow());
    if (DialogBoxParamW((HINSTANCE)&__ImageBase, MAKEINTRESOURCEW(IDD_CONFIG), hOwner, CfgProc, (LPARAM)&data) != 1)
        return FALSE;
    wchar_t path[MAX_CADS][MAX_PATH];
    for (int nRead = 0; nRead < MAX_CADS; nRead++)
        CadLogic::ReadCadPath(nRead + 1, path[nRead], MAX_PATH);
    int nCad = Logic().Cad();
    if (nCad == 0 || nCad > MAX_CADS || !path[nCad - 1][0])
    {
        int nOnly = 0;
        int nTicked = 0;
        for (int nI = 0; nI < MAX_CADS; nI++)
            if (path[nI][0])
            {
                nTicked++;
                nOnly = nI + 1;
            }
        if (nTicked == 1)
        {
            SysFreeString(m_bstrCad);
            m_bstrCad = SysAllocString(CadName(nOnly));
            ApplyCad();
            RefreshPartCount(); // another CAD has its own bag, so its own number of parts
            m_bDirty = TRUE;
            m_cpNotify.FireChanged(17);
            nCad = nOnly;
        }
        else if (nCad != 0 && !Logic().IsRunning())
        {
            // The CAD of the sheet (the active one) is not ticked, so it has no program on this computer: the control is in None
            SysFreeString(m_bstrCad);
            m_bstrCad = SysAllocString(L"None");
            ApplyCad();
            RefreshPartCount(); // another CAD has its own bag, so its own number of parts
            m_bDirty = TRUE;
            m_cpNotify.FireChanged(17);
            nCad = 0;
        }
    }
    if (nCad)
        Logic().ResolveForCad();
    return nCad && Logic().ResolvedExe() != NULL;
}

// kept for the callers that used to ask for the program: they now get the Config window.
BOOL CAxView::AskProgram()
{
    return ShowConfig();
}

// when the CAD property is not set, the default CAD of the registry is used (the property stays empty, so it is
// not saved in the workbook). FALSE when there is none.
BOOL CAxView::EnsureCad()
{
    if (Logic().Cad() != 0)
        return TRUE;
    if (IsNoneCad())
        return FALSE; // None is a choice, the default CAD is not taken
    int nCad = CadLogic::DefaultCad();
    if (nCad == 0)
        return FALSE;
    Logic().SetCad(nCad);
    m_nLastCad = nCad;
    m_bPlain = nCad && !CadLogic::PortOwn(nCad);
    Logic().ResolveForCad();
    return TRUE;
}

// IDispatch::Invoke: the properties and methods of _DAxCAD by id (the ids are in the IDL, which has the full list and the description of each).
// A call from outside stops a running simulation. Ids written out below: 1 Dir (CADPath), 2 Port, 5 Dock (0 embedded, 1 Full window), 6 Init,
// 7 CallTool, 8 to 13 the texts (SetText, GetText, HasText, TextCount, TextName, RemoveText), 14 CreateOutProc, 15 Info, 16 SetApp. The ones that
// change something saved with the workbook mark the control dirty and tell the container (FireChanged).
static BOOL HasPathChar(const wchar_t* lpcwstrName);

STDMETHODIMP CAxView::Invoke(DISPID id, REFIID, LCID, WORD flags, DISPPARAMS* dp, VARIANT* result, EXCEPINFO* ex, UINT*)
{
    if (m_sim.bRun)
        StopSim(TRUE); // any call from outside interrupts a simulation (nothing is set on the control while one runs)
    if (id == 7 && (flags & DISPATCH_METHOD))
        return CallToolCall(dp, result, ex);
    if (id == 6 && (flags & DISPATCH_METHOD))
        return InitCall(dp, ex);
    if (id == 14 && (flags & DISPATCH_METHOD))
        return CreateOutProcCall(dp, result, ex);
    if (id == 15 && (flags & DISPATCH_METHOD))
        return InfoCall(result);
    if (id == 16 && (flags & DISPATCH_METHOD))
        return SetAppCall(dp);
    if (id == 21 && (flags & DISPATCH_METHOD)) // SavePath(name)
        return SavePathCall(dp, result, ex);
    if (id == 26 && (flags & DISPATCH_METHOD)) // SaveCompressed
    {
        SaveCompact();
        return S_OK;
    }
    if (id == 35 && (flags & DISPATCH_METHOD)) // SetWhite(on): the white picture on or off, without a save (the sheet's code does it for the other controls)
    {
        VARIANT vOn;
        VARIANT vBool;
        if (!dp || dp->cArgs < 1)
            return DISP_E_BADPARAMCOUNT;
        VariantInit(&vOn);
        VariantInit(&vBool);
        if (FAILED(VariantCopyInd(&vOn, &dp->rgvarg[0])) || FAILED(VariantChangeType(&vBool, &vOn, 0, VT_BOOL)))
        {
            VariantClear(&vOn);
            return DISP_E_TYPEMISMATCH;
        }
        SetWhite(vBool.boolVal != VARIANT_FALSE);
        VariantClear(&vOn);
        return S_OK;
    }
    if (id == 27 && (flags & DISPATCH_PROPERTYGET)) // Compressing
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        result->vt = VT_BOOL;
        result->boolVal = m_bWhite ? VARIANT_TRUE : VARIANT_FALSE;
        return S_OK;
    }
    if (id == 33 && (flags & DISPATCH_PROPERTYGET)) // CadCell: where the CAD is in this control, else the cell this control had it in last
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        result->vt = VT_I4;
        result->lVal = !m_nParts ? 0 : ((OwnsCad() && Logic().IsRunning()) ? Logic().Cell() : m_nLastCell);
        return S_OK;
    }
    if (id == 33 && (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF))) // CadCell = n: the CAD comes into that cell of this control
    {
        VARIANT vCell;
        if (!dp || dp->cArgs < 1)
            return DISP_E_BADPARAMCOUNT;
        VariantInit(&vCell);
        if (FAILED(VariantChangeType(&vCell, &dp->rgvarg[0], 0, VT_I4)))
            return DISP_E_TYPEMISMATCH;
        if (Logic().IsRunning() && vCell.lVal >= 0 && !(OwnsCad() && vCell.lVal == Logic().Cell() && Logic().DockMode() == 0))
            MoveCadToCell(vCell.lVal);
        return S_OK;
    }
    if (id == 28 && (flags & DISPATCH_PROPERTYGET)) // PartImagesRequested
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        result->vt = VT_I4;
        result->lVal = m_nParts;
        return S_OK;
    }
    if (id == 28 && (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)))
    {
        if (!dp || dp->cArgs < 1)
            return DISP_E_BADPARAMCOUNT;
        VARIANT tmp;
        VariantInit(&tmp);
        HRESULT hr = VariantCopyInd(&tmp, &dp->rgvarg[0]);
        if (FAILED(hr))
            return hr;
        if (tmp.vt != VT_I4 && FAILED(VariantChangeType(&tmp, &tmp, 0, VT_I4)))
        {
            VariantClear(&tmp);
            return DISP_E_TYPEMISMATCH;
        }
        long lMode = tmp.lVal;
        VariantClear(&tmp);
        if (lMode < 0 || lMode > 4)
            return DISP_E_OVERFLOW;
        SetPartsMode((int)lMode); // as the menu Parts Images does
        return S_OK;
    }
    if (id == 32 && (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF))) // Worksheet = worksheet
    {
        IDispatch* pNew = NULL;
        if (dp && dp->cArgs >= 1)
        {
            VARIANT v;
            VariantInit(&v);
            if (SUCCEEDED(VariantCopyInd(&v, &dp->rgvarg[0])) && v.vt == VT_DISPATCH && v.pdispVal)
            {
                pNew = v.pdispVal;
                pNew->AddRef();
            }
            VariantClear(&v);
        }
        SetSheet(pNew);
        if (pNew)
            pNew->Release();
        return S_OK;
    }
    if (id == 34 && (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF))) // CadHost = control
        return SetCadHostCall(dp);
    if (id == 34 && (flags & DISPATCH_PROPERTYGET)) // CadHost: not given back
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        return S_OK;
    }
    if (id == 32 && (flags & DISPATCH_PROPERTYGET)) // Worksheet
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        if (m_pSheet)
        {
            result->vt = VT_DISPATCH;
            result->pdispVal = m_pSheet;
            m_pSheet->AddRef();
        }
        return S_OK;
    }
    if (id == 31 && (flags & DISPATCH_METHOD)) // SetWorkbook(workbook)
    {
        IDispatch* pNew = NULL;
        if (dp && dp->cArgs >= 1)
        {
            VARIANT v;
            VariantInit(&v);
            if (SUCCEEDED(VariantCopyInd(&v, &dp->rgvarg[dp->cArgs - 1])) && v.vt == VT_DISPATCH && v.pdispVal)
            {
                pNew = v.pdispVal;
                pNew->AddRef();
            }
            VariantClear(&v);
        }
        if (m_pBook)
            m_pBook->Release();
        m_pBook = pNew;
        return S_OK;
    }
    if (id == 29 && (flags & DISPATCH_METHOD)) // GetPartImageFile(index)
    {
        if (!dp || dp->cArgs < 1)
            return DISP_E_BADPARAMCOUNT;
        VARIANT vI;
        VariantInit(&vI);
        HRESULT hr = VariantCopyInd(&vI, &dp->rgvarg[0]);
        if (FAILED(hr))
            return hr;
        if (vI.vt != VT_I4 && FAILED(VariantChangeType(&vI, &vI, 0, VT_I4)))
        {
            VariantClear(&vI);
            return DISP_E_TYPEMISMATCH;
        }
        long lI = vI.lVal;
        VariantClear(&vI);
        if (!result)
            return E_POINTER;
        VariantInit(result);
        result->vt = VT_BSTR;
        result->bstrVal = SysAllocString(lI >= 1 && lI <= kPartPics && m_bstrPart[lI - 1] ? m_bstrPart[lI - 1] : L"");
        return result->bstrVal ? S_OK : E_OUTOFMEMORY;
    }
    if (id == 30 && (flags & DISPATCH_METHOD)) // SetPartImageFile(index, name)
    {
        if (!dp || dp->cArgs < 2)
            return DISP_E_BADPARAMCOUNT;
        VARIANT vI;
        VARIANT vN;
        VariantInit(&vI);
        VariantInit(&vN);
        HRESULT hr = VariantCopyInd(&vI, &dp->rgvarg[1]); // the arguments come last to first
        if (SUCCEEDED(hr))
            hr = VariantCopyInd(&vN, &dp->rgvarg[0]);
        if (FAILED(hr))
        {
            VariantClear(&vI);
            VariantClear(&vN);
            return hr;
        }
        if ((vI.vt != VT_I4 && FAILED(VariantChangeType(&vI, &vI, 0, VT_I4))) ||
            (vN.vt != VT_BSTR && FAILED(VariantChangeType(&vN, &vN, 0, VT_BSTR))))
        {
            VariantClear(&vI);
            VariantClear(&vN);
            return DISP_E_TYPEMISMATCH;
        }
        long lI = vI.lVal;
        VariantClear(&vI);
        if (lI >= 1 && lI <= kPartPics)
        {
            int nK = (int)lI - 1;
            SysFreeString(m_bstrPart[nK]);
            m_bstrPart[nK] = SysAllocString(vN.bstrVal ? vN.bstrVal : L"");
            if (m_hPart[nK])
                DeleteObject(m_hPart[nK]);
            m_hPart[nK] = NULL;
            m_bPartTried[nK] = FALSE;
            m_bDirty = TRUE; // the names are saved with the workbook (the pictures are read from their files)
            RefreshPartCount(); // the control is as large as the pictures that are ready: with the layout on it grows (or shrinks) here
            if (m_nParts)
            {
                if (m_hWnd && IsWindow(m_hWnd))
                    InvalidateRect(m_hWnd, NULL, FALSE);
                ViewChanged();
            }
        }
        VariantClear(&vN);
        return S_OK;
    }
    if (id == 37 && (flags & DISPATCH_PROPERTYGET)) // CellCount
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        result->vt = VT_I4;
        result->lVal = (m_nParts && m_nPartCount >= 1) ? m_nPartCount + 1 : 0; // as CellAt: the cells are equally high
        return S_OK;
    }
    if (id == 36 && (flags & DISPATCH_METHOD)) // ShowCell(cell)
    {
        VARIANT vCell;
        if (!dp || dp->cArgs < 1)
            return DISP_E_BADPARAMCOUNT;
        VariantInit(&vCell);
        if (FAILED(VariantChangeType(&vCell, &dp->rgvarg[0], 0, VT_I4)))
            return DISP_E_TYPEMISMATCH;
        ShowCellCall(vCell.lVal);
        return S_OK;
    }
    if (id == 22 && (flags & DISPATCH_METHOD)) // CleanUp
        return CleanUpCall(dp, ex);
    if (id == 25 && (flags & DISPATCH_PROPERTYGET)) // ImageFullPath
    {
        wchar_t full[1024];
        wchar_t dir[64];
        int nPic = Logic().Cad() ? Logic().Cad() : m_nLastCad; // with None: the folder of the last used CAD
        BSTR bstrBook = WorkbookDir();
        if (!result)
        {
            SysFreeString(bstrBook);
            return E_POINTER;
        }
        full[0] = 0;
        if (nPic >= 1 && bstrBook && m_bstrPic && m_bstrPic[0] && !HasPathChar(m_bstrPic) && lstrlenW(bstrBook) < 500 && lstrlenW(m_bstrPic) < 200)
        {
            CadLogic::CadDir(nPic, dir, 64);
            wsprintfW(full, L"%s\\%s\\%s", bstrBook, dir, m_bstrPic);
        }
        SysFreeString(bstrBook);
        VariantInit(result);
        result->vt = VT_BSTR;
        result->bstrVal = SysAllocString(full);
        return result->bstrVal ? S_OK : E_OUTOFMEMORY;
    }
    if (id == 24 && (flags & DISPATCH_PROPERTYGET)) // CADLastUsed
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        result->vt = VT_BSTR;
        result->bstrVal = SysAllocString(m_nLastCad ? CadName(m_nLastCad) : L"");
        return result->bstrVal ? S_OK : E_OUTOFMEMORY;
    }
    if (id == 23 && (flags & DISPATCH_PROPERTYGET)) // ImageFile
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        result->vt = VT_BSTR;
        result->bstrVal = SysAllocString(m_bstrPic ? m_bstrPic : L"");
        return S_OK;
    }
    if (id == 23 && (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)))
    {
        if (!dp || dp->cArgs < 1)
            return DISP_E_BADPARAMCOUNT;
        VARIANT tmp;
        VariantInit(&tmp);
        HRESULT hr = VariantCopyInd(&tmp, &dp->rgvarg[0]);
        if (FAILED(hr))
            return hr;
        if (tmp.vt != VT_BSTR && FAILED(VariantChangeType(&tmp, &tmp, 0, VT_BSTR)))
        {
            VariantClear(&tmp);
            return DISP_E_TYPEMISMATCH;
        }
        SysFreeString(m_bstrPic);
        m_bstrPic = SysAllocString(tmp.bstrVal ? tmp.bstrVal : L"");
        VariantClear(&tmp);
        if (m_hPic)
            DeleteObject(m_hPic);
        m_hPic = NULL;
        m_bPicTried = FALSE;
        m_bDirty = TRUE;
        if (m_hWnd && IsWindow(m_hWnd))
            InvalidateRect(m_hWnd, NULL, FALSE);
        ViewChanged();
        return S_OK;
    }
    if ((id == 19 || id == 20) && (flags & DISPATCH_PROPERTYGET)) // CADExt, CADDir
    {
        wchar_t text[64];
        if (!result)
            return E_POINTER;
        if (id == 19)
            CadLogic::CadExt(Logic().Cad(), text, 64);
        else
            CadLogic::CadDir(Logic().Cad(), text, 64);
        VariantInit(result);
        result->vt = VT_BSTR;
        result->bstrVal = SysAllocString(text);
        return result->bstrVal ? S_OK : E_OUTOFMEMORY;
    }
    if (id == 18 && (flags & DISPATCH_METHOD)) // Config
    {
        ShowConfig();
        return S_OK;
    }
    if (id == 17 && (flags & DISPATCH_PROPERTYGET)) // CAD
    {
        if (!result)
            return E_POINTER;
        SyncCadFromSession();
        VariantInit(result);
        result->vt = VT_BSTR;
        result->bstrVal = SysAllocString(m_bstrCad ? m_bstrCad : L"");
        return result->bstrVal ? S_OK : E_OUTOFMEMORY;
    }
    if (id == 17 && (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF))) // CAD
    {
        if (!dp || dp->cArgs < 1)
            return DISP_E_BADPARAMCOUNT;
        VARIANT tmp;
        VariantInit(&tmp);
        HRESULT hr = VariantCopyInd(&tmp, &dp->rgvarg[0]);
        if (FAILED(hr))
            return hr;
        if (tmp.vt != VT_BSTR && FAILED(VariantChangeType(&tmp, &tmp, 0, VT_BSTR)))
        {
            VariantClear(&tmp);
            return DISP_E_TYPEMISMATCH;
        }
        BSTR bstrNew = SysAllocString(tmp.bstrVal ? tmp.bstrVal : L"");
        VariantClear(&tmp);
        if (!bstrNew)
            return E_OUTOFMEMORY;
        SyncCadFromSession(); // the CAD that is set in the shared side is the old one of this control too
        BSTR bstrOld = m_bstrCad; // kept until it is clear whether the CAD really changes
        BSTR bstrReq = SysAllocString(bstrNew); // the requested text, for the events
        int nOld = Logic().Cad();
        if (lstrcmpiW(bstrNew, bstrOld ? bstrOld : L"") != 0)
            FireCad(L"CadChangeRequested", bstrReq);
        BOOL bRunning = Logic().IsRunning();
        BOOL bWasNone = bstrOld && lstrcmpiW(bstrOld, L"None") == 0;
        m_bstrCad = bstrNew;
        ApplyCad();
        RefreshPartCount(); // another CAD has its own bag, so its own number of parts
        if (IsNoneCad()) // None: no CAD. A running program is closed; the last picture stays; no program is asked for.
        {
            if (bRunning && nOld)
                CloseCadAway(nOld);
            Logic().RemoveCadWindows(); // the clip window and the edge strip go; the control's own window shows the last picture (ImageFile) or black
            if (m_hWnd)
                InvalidateRect(m_hWnd, NULL, TRUE);
            FireCad(L"CadChanged", m_bstrCad);
            SysFreeString(bstrOld);
            SysFreeString(bstrReq);
            m_bDirty = TRUE;
            m_cpNotify.FireChanged(id);
            return S_OK;
        }
        if (!Logic().ResolveForCad()) // only when the CAD is set, not when the control loads
            AskProgram();
        int nNew = Logic().Cad();
        if (bRunning && nOld && nNew != nOld)
        {
            if (nNew && Logic().ResolvedExe())
                SwitchRunning(nOld); // the new CAD has its program: close the running one, start the new one
            else
            {
                // No program for the new CAD: the running one is left alone and the property goes back.
                SysFreeString(m_bstrCad);
                m_bstrCad = bstrOld;
                ApplyCad();
                Logic().ResolveForCad();
                FireCad(L"CadChangeFailed", bstrReq);
                SysFreeString(bstrReq);
                return InitFail(ex, E_FAIL, L"CAD: the program of that CAD was not found; the running program is unchanged");
            }
        }
        if (bWasNone && !bRunning && nNew && m_hWnd && Logic().ResolvedExe())
        {
            // from None to a CAD: the CAD is started now (the control is on screen), as when the workbook opens
            wchar_t sayLoad[200];
            wsprintfW(sayLoad, L"Loading %s... please wait", CadName(nNew));
            Say(sayLoad, FALSE);
            if (FAILED(Logic().Start(m_hWnd, m_bPlain ? false : true)))
                Logic().DropClipPicture();
            FireCad(L"CadChanged", m_bstrCad);
        }
        SysFreeString(bstrOld);
        SysFreeString(bstrReq);
        m_bDirty = TRUE;
        m_cpNotify.FireChanged(id);
        return S_OK;
    }
    if (id == 1 && (flags & DISPATCH_PROPERTYGET))
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        // CADPath (read only) is the full path of the program in use: the one found for the current CAD, else the stored one.
        const wchar_t* lpcwstrExe = Logic().ResolvedExe();
        if (!lpcwstrExe || !lpcwstrExe[0])
            lpcwstrExe = Logic().Exe();
        result->vt = VT_BSTR;
        result->bstrVal = SysAllocString(lpcwstrExe ? lpcwstrExe : L"");
        return result->bstrVal ? S_OK : E_OUTOFMEMORY;
    }
    if (id == 2 && (flags & DISPATCH_PROPERTYGET))
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        result->vt = VT_I4;
        result->lVal = Logic().Port();
        return S_OK;
    }
    if (id >= 8 && id <= 13 && (flags & DISPATCH_METHOD))
        return MapCall(id, dp, result);
    if (id == 5 && (flags & DISPATCH_PROPERTYGET))
    {
        if (!result)
            return E_POINTER;
        VariantInit(result);
        result->vt = VT_I4;
        result->lVal = Logic().DockMode();
        return S_OK;
    }
    if (id == 1 && (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)))
        return DISP_E_MEMBERNOTFOUND; // CADPath is read only
    if ((id == 2 || id == 5) && (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)))
    {
        if (!dp || dp->cArgs < 1)
            return DISP_E_BADPARAMCOUNT;
        VARIANT tmp;
        VariantInit(&tmp);
        HRESULT hr = VariantCopyInd(&tmp, &dp->rgvarg[0]);
        if (FAILED(hr))
            return hr;
        if (id == 1)
        {
            if (tmp.vt != VT_BSTR && FAILED(VariantChangeType(&tmp, &tmp, 0, VT_BSTR)))
            {
                VariantClear(&tmp);
                return DISP_E_TYPEMISMATCH;
            }
            if (tmp.bstrVal && tmp.bstrVal[0])
                {
                    Logic().SetDir(tmp.bstrVal);              // folder, or a full path to the .exe
                    CadLogic::SaveDirToRegistry(Logic().Exe(), Logic().Cad());  // also the machine default for every workbook (the exe path, per CAD)
                }
            else
                Logic().SetExe(NULL);          // empty clears it; Init then uses the default
        }
        else
        {
            if (tmp.vt != VT_I4 && FAILED(VariantChangeType(&tmp, &tmp, 0, VT_I4)))
            {
                VariantClear(&tmp);
                return DISP_E_TYPEMISMATCH;
            }
            if (id == 5)
            {
                // Standalone: the frame belongs to the frame thread, so it does the move. The
                // application window is asked here, on the caller's thread, because the application
                // object belongs to it.
                if (m_pApp)
                    ResolveApp();
                BOOL bDockOk = m_hAux ? SendMessageW(m_hAux, WM_APP_AUX_DOCK, (WPARAM)tmp.lVal, 0) != 0
                                      : Logic().SetDockMode(tmp.lVal);
                if (!bDockOk)
                {
                    VariantClear(&tmp);
                    return DISP_E_OVERFLOW;
                }
            }
            else
                Logic().SetPort(tmp.lVal);
        }
        VariantClear(&tmp);
        m_bDirty = TRUE;
        m_cpNotify.FireChanged(id);
        return S_OK;
    }
    return DISP_E_MEMBERNOTFOUND;
}

// True for a missing optional argument (empty, null or "parameter not found").
bool CAxView::Omitted(const VARIANT* value)
{
    if (!value)
        return true;
    if (value->vt == VT_EMPTY || value->vt == VT_NULL)
        return true;
    return value->vt == VT_ERROR && value->scode == DISP_E_PARAMNOTFOUND;
}

// Replaces *dest with the argument as a new BSTR; an omitted argument gives NULL.
HRESULT CAxView::TakeString(const VARIANT* arg, BSTR* dest)
{
    SysFreeString(*dest);
    *dest = NULL;
    if (!arg || Omitted(arg))
        return S_OK;
    VARIANT tmp;
    VariantInit(&tmp);
    HRESULT hr = VariantCopyInd(&tmp, arg);
    if (FAILED(hr))
        return hr;
    if (tmp.vt != VT_BSTR && FAILED(VariantChangeType(&tmp, &tmp, 0, VT_BSTR)))
    {
        VariantClear(&tmp);
        return DISP_E_TYPEMISMATCH;
    }
    *dest = tmp.bstrVal;
    tmp.vt = VT_EMPTY;
    tmp.bstrVal = NULL;
    VariantClear(&tmp);
    return S_OK;
}

// Fills the error object for a failure inside Init, so the client sees which step failed and the
// HRESULT, as "stage (0x80004005)". Returns DISP_E_EXCEPTION.
static HRESULT InitFail(EXCEPINFO* ex, HRESULT hr, const wchar_t* lpcwstrStage)
{
    wchar_t text[256];
    int nLen = 0;
    int nShift;
    while (lpcwstrStage[nLen] && nLen < 200)
    {
        text[nLen] = lpcwstrStage[nLen];
        nLen++;
    }
    text[nLen++] = L' ';
    text[nLen++] = L'(';
    text[nLen++] = L'0';
    text[nLen++] = L'x';
    for (nShift = 28; nShift >= 0; nShift -= 4)
        text[nLen++] = L"0123456789ABCDEF"[((DWORD)hr >> nShift) & 0xF];
    text[nLen++] = L')';
    text[nLen] = 0;
    if (!ex)
        return hr;
    memset(ex, 0, sizeof(*ex));
    ex->scode = hr;
    ex->bstrSource = SysAllocString(L"AxCAD.View");
    ex->bstrDescription = SysAllocString(text);
    return DISP_E_EXCEPTION;
}

// Init([Dir], [Server]). The arguments arrive last-first, and any trailing ones may be missing.
// A CAD with a control port starts on a free port, and MCP is connected. Dir is the
// the CAD folder (also stored as the default for the machine); Server selects the Mcp2Com
// class: a CLSID in braces or a ProgID (empty = in-proc). Then CadLogic::Start launches the CAD.
HRESULT CAxView::InitCall(DISPPARAMS* dp, EXCEPINFO* ex)
{
    const VARIANT* dirArg = NULL;
    const VARIANT* serverArg = NULL;
    UINT count = dp ? dp->cArgs : 0;
    if (count >= 2)
    {
        dirArg = &dp->rgvarg[1];
        serverArg = &dp->rgvarg[0];
    }
    else if (count == 1)
    {
        dirArg = &dp->rgvarg[0];
    }
    if (!EnsureCad()) // The CAD property, or the default CAD of the registry
        return InitFail(ex, E_FAIL, L"Init: the CAD is not set (set the CAD property, or the default value of the registry key CAD)");
    if (!Logic().ResolvedExe() && !(dirArg && !Omitted(dirArg)))
        AskProgram(); // no program found: ask the user
    if (dirArg && !Omitted(dirArg))
    {
        VARIANT tmp;
        VariantInit(&tmp);
        HRESULT hr = VariantCopyInd(&tmp, dirArg);
        if (FAILED(hr))
            return hr;
        if (tmp.vt != VT_BSTR && FAILED(VariantChangeType(&tmp, &tmp, 0, VT_BSTR)))
        {
            VariantClear(&tmp);
            return DISP_E_TYPEMISMATCH;
        }
        Logic().SetDir(tmp.bstrVal);
        CadLogic::SaveDirToRegistry(Logic().Exe(), Logic().Cad()); // the exe path, per CAD
        VariantClear(&tmp);
        m_bDirty = TRUE;
    }
    HRESULT hr = TakeString(serverArg, &m_mcpServer);
    if (FAILED(hr))
        return hr;
    if (!m_pSite)
        return InitStandalone(ex); // no container: nothing of ours to pump messages
    if (m_bHosted && Logic().IsRunning())
        return S_OK; // The CAD is shared and already running
    { wchar_t sayLoad[200]; wsprintfW(sayLoad, L"Loading %s... please wait", CadName(Logic().Cad())); Say(sayLoad, FALSE); }
    hr = Logic().Start(m_hWnd, m_bPlain ? false : true); // a CAD without <<Port>> in its ::Program args is started plain, the others with the port
    return FAILED(hr) ? InitFail(ex, hr, L"Init: starting the program failed") : hr; //
}

// CreateOutProc([bits]): asks COM for this class from the local server (LocalServer32), so the
// object lives in its own process, and returns its IDispatch. bits: 0 or omitted = the server
// registered for the caller's bitness, 32 or 64 = that bitness of the server.
#ifndef CLSCTX_ACTIVATE_32_BIT_SERVER
#define CLSCTX_ACTIVATE_32_BIT_SERVER 0x40000
#endif
#ifndef CLSCTX_ACTIVATE_64_BIT_SERVER
#define CLSCTX_ACTIVATE_64_BIT_SERVER 0x80000
#endif
// CreateOutProc([bits]): creates this control in its own process (the local server, started by COM with -Embedding) and returns it. bits 32 or 64 picks
// the platform of the server, 0 or missing: the one COM chooses. Unlike the InprocHandler32 way of the class factory, the caller asks for it by hand.
HRESULT CAxView::CreateOutProcCall(DISPPARAMS* dp, VARIANT* result, EXCEPINFO* ex)
{
    DWORD dwCtx = CLSCTX_LOCAL_SERVER;
    if (dp && dp->cArgs >= 1 && !Omitted(&dp->rgvarg[0]))
    {
        VARIANT tmp;
        VariantInit(&tmp);
        HRESULT hr = VariantCopyInd(&tmp, &dp->rgvarg[0]);
        if (FAILED(hr))
            return hr;
        if (tmp.vt != VT_I4 && FAILED(VariantChangeType(&tmp, &tmp, 0, VT_I4)))
        {
            VariantClear(&tmp);
            return DISP_E_TYPEMISMATCH;
        }
        long lBits = tmp.lVal;
        VariantClear(&tmp);
        if (lBits == 32)
            dwCtx |= CLSCTX_ACTIVATE_32_BIT_SERVER;
        else if (lBits == 64)
            dwCtx |= CLSCTX_ACTIVATE_64_BIT_SERVER;
        else if (lBits != 0)
            return E_INVALIDARG;
    }
    IDispatch* pDisp = NULL;
    HRESULT hr = CoCreateInstance(CLSID_View, NULL, dwCtx, IID_IDispatch, (void**)&pDisp);
    if (FAILED(hr))
        return InitFail(ex, hr, L"CreateOutProc: could not start the out-of-process server");
    if (!result)
    {
        pDisp->Release();
        return S_OK;
    }
    if (m_pApp)
    {
        // The new server goes into the same application.
        DISPID dispid = 0;
        LPOLESTR lpwszName = (LPOLESTR)L"SetApp";
        if (SUCCEEDED(pDisp->GetIDsOfNames(IID_NULL, &lpwszName, 1, LOCALE_USER_DEFAULT, &dispid)))
        {
            VARIANT arg;
            DISPPARAMS dpArgs;
            VariantInit(&arg);
            arg.vt = VT_DISPATCH;
            arg.pdispVal = m_pApp;
            dpArgs.rgvarg = &arg;
            dpArgs.rgdispidNamedArgs = NULL;
            dpArgs.cArgs = 1;
            dpArgs.cNamedArgs = 0;
            pDisp->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dpArgs, NULL, NULL, NULL);
        }
    }
    VariantInit(result);
    result->vt = VT_DISPATCH;
    result->pdispVal = pDisp;
    return S_OK;
}

// A property of an object, as a number or an object (by name, through IDispatch). FALSE if it is
// not there or the call fails, for instance because Excel is busy.
static BOOL GetProp(IDispatch* pObj, const WCHAR* lpcwstrName, VARIANT* pOut)
{
    DISPID dispid = 0;
    LPOLESTR lpwszName = (LPOLESTR)lpcwstrName;
    DISPPARAMS dpNone;
    dpNone.rgvarg = NULL;
    dpNone.rgdispidNamedArgs = NULL;
    dpNone.cArgs = 0;
    dpNone.cNamedArgs = 0;
    VariantInit(pOut);
    if (FAILED(pObj->GetIDsOfNames(IID_NULL, &lpwszName, 1, LOCALE_USER_DEFAULT, &dispid)))
        return FALSE;
    return SUCCEEDED(pObj->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &dpNone, pOut, NULL, NULL));
}

// Asks the application object for its main window (Application.Hwnd) and the window of its active
// document (Application.ActiveWindow.Hwnd; names are matched without regard to case, so PowerPoint's
// HWND works as well) and gives both to the logic. Runs on the caller's thread: the application object
// belongs to that thread's apartment. When the application does not answer (Excel is busy, for
// instance), the previous windows stay.
void CAxView::ResolveApp()
{
    VARIANT v;
    HWND hWndMain = NULL;
    HWND hWndWindow = NULL;
    if (!m_pApp)
        return;
    if (GetProp(m_pApp, L"Hwnd", &v))
    {
        if (SUCCEEDED(VariantChangeType(&v, &v, 0, VT_I4)))
            hWndMain = (HWND)(LONG_PTR)v.lVal;
        VariantClear(&v);
    }
    if (GetProp(m_pApp, L"ActiveWindow", &v))
    {
        if (v.vt == VT_DISPATCH && v.pdispVal)
        {
            VARIANT vHwnd;
            if (GetProp(v.pdispVal, L"Hwnd", &vHwnd))
            {
                if (SUCCEEDED(VariantChangeType(&vHwnd, &vHwnd, 0, VT_I4)))
                    hWndWindow = (HWND)(LONG_PTR)vHwnd.lVal;
                VariantClear(&vHwnd);
            }
        }
        VariantClear(&v);
    }
    if (hWndMain || hWndWindow)
        Logic().SetAppWindows(hWndMain, hWndWindow);
}

// SetApp(application): the application Full window covers when the control runs without a container
// (see CadLogic::SetAppWindows). application is its Application object (Excel, Word, PowerPoint, ...);
// Nothing or no argument clears it, and Full window uses the screen again. If the CAD is in Full window at that
// moment, it moves.
HRESULT CAxView::SetAppCall(DISPPARAMS* dp)
{
    IDispatch* pNew = NULL;
    if (dp && dp->cArgs >= 1 && !Omitted(&dp->rgvarg[0]))
    {
        VARIANT tmp;
        VariantInit(&tmp);
        HRESULT hr = VariantCopyInd(&tmp, &dp->rgvarg[0]);
        if (FAILED(hr))
            return hr;
        if (tmp.vt == VT_DISPATCH)
        {
            pNew = tmp.pdispVal;
            if (pNew)
                pNew->AddRef();
        }
        else if (tmp.vt != VT_NULL && tmp.vt != VT_EMPTY && tmp.vt != VT_UNKNOWN)
        {
            VariantClear(&tmp);
            return DISP_E_TYPEMISMATCH;
        }
        VariantClear(&tmp);
    }
    if (m_pApp)
        m_pApp->Release();
    m_pApp = pNew;
    if (m_pApp)
        ResolveApp();
    else
        Logic().SetAppWindows(NULL, NULL);
    if (m_hAux && Logic().DockMode())
        SendMessageW(m_hAux, WM_APP_AUX_DOCK, (WPARAM)Logic().DockMode(), 0); // Full window again, in the new place
    return S_OK;
}

// Info: "<path of this module>; in-proc|out-of-proc; 32-bit|64-bit; pid <process id>" and, when
// in-proc, "; host <path of the exe of the process that loaded us>". It shows which build and role
// a client got, and in which process the object lives.
HRESULT CAxView::InfoCall(VARIANT* result)
{
    if (!result)
        return E_POINTER;
    WCHAR text[MAX_PATH * 2 + 96];
    WCHAR path[MAX_PATH];
    int nLen;
    BOOL bOut = AxIsLocalServer();
    DWORD dwLen = GetModuleFileNameW((HMODULE)&__ImageBase, path, MAX_PATH);
    if (!dwLen || dwLen >= MAX_PATH)
        path[0] = 0;
    lstrcpyW(text, path);
    lstrcatW(text, bOut ? L"; out-of-proc" : L"; in-proc");
#ifdef _WIN64
    lstrcatW(text, L"; 64-bit");
#else
    lstrcatW(text, L"; 32-bit");
#endif
    nLen = lstrlenW(text);
    wsprintfW(text + nLen, L"; pid %lu", GetCurrentProcessId());
    if (!bOut)
    {
        dwLen = GetModuleFileNameW(NULL, path, MAX_PATH);
        if (dwLen && dwLen < MAX_PATH)
        {
            lstrcatW(text, L"; host ");
            lstrcatW(text, path);
        }
    }
    VariantInit(result);
    result->vt = VT_BSTR;
    result->bstrVal = SysAllocString(text);
    return result->bstrVal ? S_OK : E_OUTOFMEMORY;
}

// ---------------------------------------------------------------------------
// Name -> text map (ids 8..13). Arguments arrive last-first in dp->rgvarg.
// ---------------------------------------------------------------------------

// The bag of the current CAD. Each CAD keeps its own name -> text map, so the same names (Part.1, Assembly) hold each CAD's build steps.
AxStrMap& CAxView::Bag()
{
    int nCad = Logic().Cad();
    return m_bag[nCad >= 1 && nCad <= MAX_CADS ? nCad - 1 : 0];
}

// SetText, GetText, HasText, TextCount, TextName and RemoveText, all on the bag of the current CAD. RemoveText with no name clears that bag.
HRESULT CAxView::MapCall(DISPID id, DISPPARAMS* dp, VARIANT* result)
{
    UINT count = dp ? dp->cArgs : 0;
    BSTR bstrName = NULL;
    BSTR bstrText = NULL;
    HRESULT hr = S_OK;
    if (result)
        VariantInit(result);
    if (id == 11) // TextCount()
    {
        if (!result)
            return S_OK;
        result->vt = VT_I4;
        result->lVal = Bag().Count();
        return S_OK;
    }
    if (id == 12) // TextName(Index): 0-based, empty when out of range
    {
        VARIANT tmp;
        if (count < 1)
            return DISP_E_BADPARAMCOUNT;
        VariantInit(&tmp);
        hr = VariantCopyInd(&tmp, &dp->rgvarg[0]);
        if (FAILED(hr))
            return hr;
        if (tmp.vt != VT_I4 && FAILED(VariantChangeType(&tmp, &tmp, 0, VT_I4)))
        {
            VariantClear(&tmp);
            return DISP_E_TYPEMISMATCH;
        }
        bstrName = Bag().NameAt(tmp.lVal);
        VariantClear(&tmp);
        if (result)
        {
            result->vt = VT_BSTR;
            result->bstrVal = bstrName ? bstrName : SysAllocString(L"");
            return result->bstrVal ? S_OK : E_OUTOFMEMORY;
        }
        SysFreeString(bstrName);
        return S_OK;
    }
    if (id == 13 && (count == 0 || Omitted(&dp->rgvarg[count - 1]))) // RemoveText with no name: clear all
    {
        Bag().Clear();
        m_bDirty = TRUE;
        m_cpNotify.FireChanged(id);
        RefreshPartCount();
        return S_OK;
    }
    // The rest take the name as the first argument: SetText(Name, Text), GetText(Name), HasText(Name), RemoveText(Name)
    if (count < 1)
        return DISP_E_BADPARAMCOUNT;
    hr = TakeString(&dp->rgvarg[count - 1], &bstrName);
    if (FAILED(hr))
        return hr;
    if (id == 8) // SetText
    {
        if (count < 2)
        {
            SysFreeString(bstrName);
            return DISP_E_BADPARAMCOUNT;
        }
        hr = TakeString(&dp->rgvarg[count - 2], &bstrText);
        if (SUCCEEDED(hr))
        {
            if (!Bag().Set(bstrName, bstrText))
                hr = E_INVALIDARG; // empty name, or out of memory
            else
            {
                m_bDirty = TRUE;
                m_cpNotify.FireChanged(id);
                RefreshPartCount();
            }
        }
    }
    else if (id == 9) // GetText: empty when the name is not there
    {
        wchar_t hidden[200];
        BSTR bstrOut;
        hidden[0] = 0;
        if (bstrName && bstrName[0] != L':' && !Bag().Has(bstrName) && lstrlenW(bstrName) < 190)
        {
            wsprintfW(hidden, L":%s", bstrName); // a hidden label (::Part.1) answers to its plain name too
            if (!Bag().Has(hidden))
                hidden[0] = 0;
        }
        bstrOut = bstrName ? ActionText(hidden[0] ? hidden : bstrName) : NULL; // the workbook's text, else the CAD action of that name
        if (result)
        {
            result->vt = VT_BSTR;
            result->bstrVal = bstrOut ? bstrOut : SysAllocString(L"");
            if (!result->bstrVal)
                hr = E_OUTOFMEMORY;
        }
        else
            SysFreeString(bstrOut);
    }
    else if (id == 10) // HasText
    {
        if (result)
        {
            result->vt = VT_BOOL;
            BSTR bstrAct = (bstrName && !Bag().Has(bstrName)) ? CadLogic::ActionGet(Logic().Cad(), bstrName) : NULL;
            result->boolVal = bstrName && (Bag().Has(bstrName) || bstrAct) ? VARIANT_TRUE : VARIANT_FALSE;
            SysFreeString(bstrAct);
        }
    }
    else // 13 RemoveText(Name)
    {
        if (bstrName && Bag().Remove(bstrName))
        {
            m_bDirty = TRUE;
            m_cpNotify.FireChanged(id);
            RefreshPartCount();
        }
    }
    SysFreeString(bstrName);
    SysFreeString(bstrText);
    return hr;
}

// After a call to the CAD: the CAD (Fusion) may leave the foreground and the input with itself, and Excel then ignores clicks. Brings Excel's
// window to the top and makes it the foreground window, now and once more 400 ms later (the CAD may take it just after its reply).
void CAxView::AfterCadCall()
{
    Logic().ReclaimForeground();
    if (m_hWnd && IsWindow(m_hWnd))
        SetTimer(m_hWnd, kReleaseTimer, 400, NULL);
}

// CallTool(Name, [ArgsJson]): runs an MCP tool through Mcp2Com and returns the reply object
// (IDispatch; a tool that answers a plain string is passed on as it is). ArgsJson defaults to {}.
HRESULT CAxView::CallToolCall(DISPPARAMS* dp, VARIANT* result, EXCEPINFO* ex)
{
    UINT count = dp ? dp->cArgs : 0;
    if (count < 1)
        return DISP_E_BADPARAMCOUNT;
    const VARIANT* nameArg = &dp->rgvarg[count - 1];
    const VARIANT* argsArg = count >= 2 ? &dp->rgvarg[0] : NULL;
    VARIANT name;
    VARIANT args;
    VariantInit(&name);
    VariantInit(&args);
    HRESULT hr = VariantCopyInd(&name, nameArg);
    if (FAILED(hr))
        return hr;
    if (name.vt != VT_BSTR && FAILED(VariantChangeType(&name, &name, 0, VT_BSTR)))
    {
        VariantClear(&name);
        return DISP_E_TYPEMISMATCH;
    }
    if (argsArg && !Omitted(argsArg))
    {
        hr = VariantCopyInd(&args, argsArg);
        if (FAILED(hr))
        {
            VariantClear(&name);
            return hr;
        }
        if (args.vt != VT_BSTR && FAILED(VariantChangeType(&args, &args, 0, VT_BSTR)))
        {
            VariantClear(&name);
            VariantClear(&args);
            return DISP_E_TYPEMISMATCH;
        }
    }
    VARIANT reply;
    VariantInit(&reply);
    hr = Mcp().CallToolRaw(name.bstrVal, args.vt == VT_BSTR ? args.bstrVal : L"{}", &reply, ex);
    AfterCadCall();
    VariantClear(&name);
    VariantClear(&args);
    if (FAILED(hr))
        return hr;
    if (!result)
    {
        VariantClear(&reply);
        return S_OK;
    }
    *result = reply;                  // an object, or a plain string, as Mcp2Com gave it
    return S_OK;
}

// ---------------------------------------------------------------------------
// IOleObject
// ---------------------------------------------------------------------------

// IOleObject. The container hands us its client site.
STDMETHODIMP CAxView::SetClientSite(IOleClientSite* pSite)
{
    if (m_pIPSite)
    {
        m_pIPSite->Release();
        m_pIPSite = NULL;
    }
    if (m_pSite)
        m_pSite->Release();
    m_pSite = pSite;
    if (m_pSite)
        m_pSite->AddRef();
    return S_OK;
}

// Returns the site given to SetClientSite.
STDMETHODIMP CAxView::GetClientSite(IOleClientSite** ppSite)
{
    if (!ppSite)
        return E_POINTER;
    *ppSite = m_pSite;
    if (m_pSite)
        m_pSite->AddRef();
    return S_OK;
}

// No use for the host names.
STDMETHODIMP CAxView::SetHostNames(LPCOLESTR, LPCOLESTR)
{
    return S_OK;
}

// Closes the control: asks the site to save it when it is dirty (unless OLECLOSE_NOSAVE),
// deactivates in place, destroys the window and tells the advise sinks.
STDMETHODIMP CAxView::Close(DWORD dwSaveOption)
{
    if (dwSaveOption != OLECLOSE_NOSAVE && m_bDirty && m_pSite)
        m_pSite->SaveObject();
    if (m_bInPlace)
        InPlaceDeactivate();
    if (m_hWnd && IsWindow(m_hWnd))
        DestroyWindow(m_hWnd);
    if (m_pAdvHolder)
        m_pAdvHolder->SendOnClose();
    return S_OK;
}

// Monikers are not supported.
STDMETHODIMP CAxView::SetMoniker(DWORD, IMoniker*)
{
    return E_NOTIMPL;
}

// IOleObject methods the control does not support (no moniker, no clipboard data, nothing to update): they answer as the interface allows.
STDMETHODIMP CAxView::GetMoniker(DWORD, DWORD, IMoniker** ppMk)
{
    if (ppMk)
        *ppMk = NULL;
    return E_NOTIMPL;
}

// Not supported.
STDMETHODIMP CAxView::InitFromData(IDataObject*, BOOL, DWORD)
{
    return E_NOTIMPL;
}

STDMETHODIMP CAxView::GetClipboardData(DWORD, IDataObject** ppData)
{
    if (ppData)
        *ppData = NULL;
    return E_NOTIMPL;
}

// Primary, Show and InPlaceActivate activate in place; UIActivate also takes the UI; Hide hides the
// window; Open and DiscardUndoState do nothing; any other verb is invalid.
STDMETHODIMP CAxView::DoVerb(LONG iVerb, LPMSG, IOleClientSite*, LONG, HWND, LPCRECT)
{
    switch (iVerb)
    {
    case OLEIVERB_PRIMARY:
    case OLEIVERB_SHOW:
    case OLEIVERB_INPLACEACTIVATE:
        return InPlaceActivate(FALSE);
    case OLEIVERB_UIACTIVATE:
        return InPlaceActivate(TRUE);
    case OLEIVERB_HIDE:
        if (m_hWnd && IsWindow(m_hWnd))
            ShowWindow(m_hWnd, SW_HIDE);
        return S_OK;
    case OLEIVERB_OPEN:
    case OLEIVERB_DISCARDUNDOSTATE:
        return S_OK;
    }
    return OLEOBJ_E_INVALIDVERB;
}

// Verb enumeration comes from the registry.
STDMETHODIMP CAxView::EnumVerbs(IEnumOLEVERB** ppEnum)
{
    return OleRegEnumVerbs(CLSID_View, ppEnum);
}

// The picture is always current.
STDMETHODIMP CAxView::Update()
{
    return S_OK;
}

STDMETHODIMP CAxView::IsUpToDate()
{
    return S_OK;
}

// The control's CLSID.
STDMETHODIMP CAxView::GetUserClassID(CLSID* pClsid)
{
    if (!pClsid)
        return E_POINTER;
    *pClsid = CLSID_View;
    return S_OK;
}

// The name shown to the user comes from the registry (the default value of the CLSID key).
STDMETHODIMP CAxView::GetUserType(DWORD dwForm, LPOLESTR* ppszType)
{
    return OleRegGetUserType(CLSID_View, dwForm, ppszType);
}

// HIMETRIC (0.01 mm) to pixels at the screen's DPI.
static void HimetricToPixels(const SIZEL* pIn, SIZE* pOut)
{
    HDC hdc = GetDC(NULL);
    int nDpiX = hdc ? GetDeviceCaps(hdc, LOGPIXELSX) : 96;
    int nDpiY = hdc ? GetDeviceCaps(hdc, LOGPIXELSY) : 96;
    if (hdc)
        ReleaseDC(NULL, hdc);
    pOut->cx = MulDiv(pIn->cx, nDpiX, 2540);
    pOut->cy = MulDiv(pIn->cy, nDpiY, 2540);
}

// Size from the container in HIMETRIC. When active, the site is told the new position rectangle
// (OnPosRectChange).
STDMETHODIMP CAxView::SetExtent(DWORD dwAspect, SIZEL* pSize)
{
    if (!pSize)
        return E_POINTER;
    if (dwAspect != DVASPECT_CONTENT)
        return DV_E_DVASPECT;
    m_sizeExtent = *pSize;
    if (m_bInPlace && m_pIPSite)
    {
        SIZE px;
        HimetricToPixels(pSize, &px);
        RECT rc = m_rcPos;
        rc.right = rc.left + px.cx;
        rc.bottom = rc.top + px.cy;
        m_pIPSite->OnPosRectChange(&rc);
    }
    m_bDirty = TRUE;
    ViewChanged();
    return S_OK;
}

// IOleObject::GetExtent: the size in HIMETRIC.
STDMETHODIMP CAxView::GetExtent(DWORD dwAspect, SIZEL* pSize)
{
    if (!pSize)
        return E_POINTER;
    if (dwAspect != DVASPECT_CONTENT)
        return DV_E_DVASPECT;
    *pSize = m_sizeExtent;
    return S_OK;
}

// Parts Images: the layout of the control, always growing downward. nMode: 0 off, 1 one row of pictures below the CAD, 2 two rows, 3 one column,
// 4 two columns. nCount is the number of parts: one cell for each. A cell has the proportions of the CAD. A column is as wide as the control
// divided by the number of columns and as high as the CAD in the same proportion.


// The Parts Images layout is ON (m_nParts 3) or OFF (0). ON: the height of the control is divided into equal cells in one column: the CAD in the first one
// (the assembly) and one cell for each part below it, so with n parts every cell is the height / (n + 1). The control keeps its size on the sheet.
// OFF: the CAD has the whole control. The cell of a part without a picture yet is a grey placeholder with the name of the part.
static const int kCellDiv = 1; // a cell is as high as the CAD cell

// The number of cells below the CAD cell: one for each part with Parts Images on, none with it off.
static int PartsRows(int nMode, int nCount)
{
    return nMode ? nCount : 0;
}

// The height added below the CAD, in percent of the CAD's height.
static int PartsExtraPct(int nMode, int nCount)
{
    return PartsRows(nMode, nCount) * 100 / kCellDiv;
}

// Splits rc into the CAD rectangle (the top) and the rectangle below it that holds the pictures.
static void PartsSplit(int nMode, int nCount, const RECT& rc, RECT* pCad, RECT* pLow)
{
    int nCad = MulDiv(rc.bottom - rc.top, 100, 100 + PartsExtraPct(nMode, nCount));
    *pCad = rc;
    *pLow = rc;
    pCad->bottom = rc.top + nCad;
    pLow->top = rc.top + nCad;
}

static HBITMAP UnderBitmap(int nCad); // the picture of a cell without a part picture: the line placeholder: of ::Settings (below)
static void PaintWatermark(HDC hdc, const RECT& rc, int nCad); // the line watermark: of ::Settings, in the middle of a picture (below)
static BOOL PaintCentered(HDC hdc, const RECT& rc, HBITMAP hBmp, int nPct, DWORD dwRop); // a picture in the middle, not stretched up (below)
static RECT g_rcPicDrawn; // where PaintBmp drew its picture last (the picture itself, not the area it sits in): the watermark and the copyright go on it
static void PaintTextPic(HDC hdc, const RECT& rcBox, int nUnitW, const wchar_t* psz, COLORREF cr, int nH, int nV, int nPad, BOOL bXor); // a text as a picture (below)
static void PaintCopyright(HDC hdc, const RECT& rc, int nCad); // the line copyright: of ::Settings, small, in the right bottom corner (below)

// The picture of the control (the CAD area, where the CAD window covers it) and, in the area below, the column of cells: cell number n shows the picture of
// part n (SetPartImageFile), a grey placeholder with the name of the part while there is none.
void CAxView::PaintParts(HDC hdc, const RECT& rc)
{
    RECT rcCad;
    RECT rcLow;
    PartsSplit(m_nParts, m_nPartCount, rc, &rcCad, &rcLow);
    if (!PaintPic(hdc, rcCad))
        FillRect(hdc, &rcCad, (HBRUSH)GetStockObject(BLACK_BRUSH));
    if (m_nParts == 0)
        return;
    int nRows = PartsRows(m_nParts, m_nPartCount);
    int nCellH = (rcCad.bottom - rcCad.top) / kCellDiv;
    FillRect(hdc, &rcLow, (HBRUSH)GetStockObject(WHITE_BRUSH)); // the area of the cells is white, the pictures come on it
    for (int nR = 0; nR < nRows; nR++)
    {
        RECT rcCell = rcLow;
        rcCell.top = rcLow.top + nR * nCellH;
        rcCell.bottom = nR == nRows - 1 ? rcLow.bottom : rcCell.top + nCellH;
        if (!PaintBmp(hdc, rcCell, PartBitmap(nR + 1), &rcLow, 0, 1)) // no picture (yet): the placeholder
        {
            HBITMAP hUnder = UnderBitmap(Logic().Cad() ? Logic().Cad() : m_nLastCad); // the placeholder picture of the CAD, the name of the part under it; without the file the grey box
            RECT rcImg = rcCell;
            int nUnitW = rcCell.right - rcCell.left; // the texts are as high as the width of the picture says, also in a metafile (PaintTextPic)
            int nFh = nUnitW / 70 < 9 ? 9 : nUnitW / 70;
            // the texts are as high as the width of the picture says, also in a metafile
            if (hUnder && rcCell.bottom - rcCell.top > nFh * 4)
                rcImg.bottom -= nFh * 3 / 2;
            if (hUnder && PaintCentered(hdc, rcImg, hUnder, 100, SRCCOPY)) // as it is, not stretched
            {
                wchar_t nm[80];
                if (m_szPartName[nR][0])
                    lstrcpynW(nm, m_szPartName[nR], 80);
                else
                    wsprintfW(nm, L"Part %d", nR + 1);
                RECT rcNm = rcCell;
                rcNm.top = rcImg.bottom;
                PaintTextPic(hdc, rcNm, nUnitW, nm, RGB(110, 116, 128), 1, 1, 0, FALSE);
                continue;
            }
            RECT rcBox = rcCell;
            InflateRect(&rcBox, -1, -1);
            HBRUSH hBr = CreateSolidBrush(RGB(232, 235, 240));
            FillRect(hdc, &rcBox, hBr);
            DeleteObject(hBr);
            wchar_t txt[80];
            if (m_szPartName[nR][0])
                lstrcpynW(txt, m_szPartName[nR], 80);
            else
                wsprintfW(txt, L"Part %d", nR + 1);
            RECT rcName = rcBox; // the name above the middle, below it what is to be done: this part has no picture, so it is not built yet
            RECT rcNote = rcBox;
            int nMid = (rcBox.top + rcBox.bottom) / 2;
            rcName.bottom = nMid;
            rcNote.top = nMid;
            PaintTextPic(hdc, rcName, nUnitW, txt, RGB(110, 116, 128), 1, 2, 1, FALSE);
            PaintTextPic(hdc, rcNote, nUnitW, L"Not built yet: Build it", RGB(180, 90, 40), 1, 0, 1, FALSE);
        }
        else
        {
            RECT rcPicA = g_rcPicDrawn; // the picture itself, not the cell around it
            PaintWatermark(hdc, rcPicA, Logic().Cad() ? Logic().Cad() : m_nLastCad); // over the picture of the part
            PaintCopyright(hdc, rcPicA, Logic().Cad() ? Logic().Cad() : m_nLastCad);
        }
    }
}

// The Parts Images menu: sets the layout and asks the container for the matching size: the size of the CAD part (taken from the size now and the old
// layout) plus what the new layout adds below it. The container decides; the control tells it with the position rectangle (OnPosRectChange, as
// SetExtent does) and RequestNewObjectLayout.
void CAxView::ApplyParts(int nOldMode, int nOldCount, int nMode, int nCount)
{
    SIZE px;
    SIZEL sz = m_sizeExtent;
    int nWpx = m_rcPos.right - m_rcPos.left; // the real size on the sheet now (m_sizeExtent can still be the default one)
    int nHpx = m_rcPos.bottom - m_rcPos.top;
    HDC hdc = GetDC(NULL);
    int nDpiX = hdc ? GetDeviceCaps(hdc, LOGPIXELSX) : 96;
    int nDpiY = hdc ? GetDeviceCaps(hdc, LOGPIXELSY) : 96;
    if (hdc)
        ReleaseDC(NULL, hdc);
    if (nWpx > 0 && nHpx > 0)
    {
        sz.cx = MulDiv(nWpx, 2540, nDpiX); // pixels back to HIMETRIC (the inverse of HimetricToPixels)
        sz.cy = MulDiv(nHpx, 2540, nDpiY);
    }
    {
        // the cell of the CAD keeps its height: off divides the control's height by the number of cells, on multiplies it by the same number
        int nOldExtra = nOldMode ? PartsExtraPct(nOldMode, nOldCount) : 0;
        int nNewExtra = nMode ? PartsExtraPct(nMode, nCount) : 0;
        if (nOldExtra != nNewExtra)
            sz.cy = MulDiv(sz.cy, 100 + nNewExtra, 100 + nOldExtra);
    }
    m_nParts = nMode;
    m_nPartCount = nCount;
    if (OwnsCad() || !Logic().IsRunning()) // a shared CAD that is in another control keeps that control's share
        Logic().SetPartsExtra(PartsExtraPct(nMode, nCount)); // The CAD takes the top while the control has pictures below
    m_sizeExtent = sz;
    if (m_bInPlace && m_pIPSite)
    {
        RECT rc = m_rcPos;
        HimetricToPixels(&sz, &px);
        rc.right = rc.left + px.cx;
        rc.bottom = rc.top + px.cy;
        m_pIPSite->OnPosRectChange(&rc);
    }
    if (m_pSite)
        m_pSite->RequestNewObjectLayout();
    m_bDirty = TRUE; // the layout is saved with the workbook
    if (m_hWnd)
        InvalidateRect(m_hWnd, NULL, FALSE);
    ViewChanged();
}

// The Parts Images menu and PartImagesRequested: 0 off, any of 1..4 on (the one column), for the number of parts the control has.
void CAxView::SetPartsMode(int nMode)
{
    if (nMode < 0 || nMode > 4)
        return;
    if (nMode)
        nMode = 3; // on: the one column (1, 2 and 4 are accepted from callers and mean the same)
    if (nMode == m_nParts)
        return;
    BOOL bOff = nMode == 0;
    int nCellBefore = (OwnsCad() && Logic().IsRunning()) ? Logic().Cell() : 0; // the cell the CAD is in, in this control
    ApplyParts(m_nParts, m_nPartCount, nMode, m_nPartCount);
    if (bOff && nCellBefore > 0)
        MoveCadToCell(0); // no cells now: the control is the CAD's one cell, the assembly, so the assembly opens (it was in the cell of a part)
}

// The number of cells of the layout (0..kPartPics). With the layout off only the number is kept; with it on the size follows.
void CAxView::SetPartCount(int nCount)
{
    if (nCount < 0)
        nCount = 0;
    if (nCount > kPartPics)
        nCount = kPartPics;
    if (nCount == m_nPartCount)
        return;
    if (m_nParts == 0)
    {
        m_nPartCount = nCount;
        m_bDirty = TRUE; // the number is saved with the workbook
        return;
    }
    ApplyParts(m_nParts, m_nPartCount, m_nParts, nCount);
}

// The number of cells: the highest visible Part.n label of the build steps (the parts are known before anything is built, so the control does not grow
// as the pictures come). Without such a label (a class of one part) it is the highest part number that has a picture set (SetPartImageFile), 0 when
// none has: the picture names left in a copied control cannot add cells above the labels.
int CAxView::ShownPartCount()
{
    int nLabeled = 0;
    int nLabels = Bag().Count() < kMaxLabels ? Bag().Count() : kMaxLabels;
    for (int nI = 0; nI < nLabels; nI++)
    {
        BSTR bstrKey = Bag().NameAt(nI);
        if (bstrKey)
        {
            if (!IsHiddenLabel(bstrKey) && !IsSimLabel(bstrKey) && bstrKey[0] == L'P' && bstrKey[1] == L'a' && bstrKey[2] == L'r' && bstrKey[3] == L't' && bstrKey[4] == L'.')
            {
                int nN = 0;
                const wchar_t* p = bstrKey + 5;
                while (*p >= L'0' && *p <= L'9' && nN < 1000)
                    nN = nN * 10 + (*p++ - L'0');
                if (nN > nLabeled && !*p)
                    nLabeled = nN;
            }
            SysFreeString(bstrKey);
        }
    }
    if (nLabeled > 0)
        return nLabeled < kPartPics ? nLabeled : kPartPics;
    for (int nK = kPartPics - 1; nK >= 0; nK--)
    {
        if (m_bstrPart[nK] && m_bstrPart[nK][0])
            return nK + 1;
    }
    return 0;
}

// The names of the parts for the placeholders: Part.n.Name from the sheet (PartDisplayName), kept here because a paint must not ask the sheet.
// TRUE when any name is not what it was.
BOOL CAxView::RefreshPartNames()
{
    BOOL bChanged = FALSE;
    for (int nI = 0; nI < kPartPics; nI++)
    {
        wchar_t key[16];
        wchar_t name[48];
        name[0] = 0;
        if (nI < m_nPartCount)
        {
            wsprintfW(key, L"Part.%d", nI + 1);
            if (!PartDisplayName(key, name, 48))
                name[0] = 0;
        }
        if (lstrcmpW(name, m_szPartName[nI]) != 0)
        {
            lstrcpynW(m_szPartName[nI], name, 48);
            bChanged = TRUE;
        }
    }
    return bChanged;
}

// The cell of the column that the client y falls in: 0 the assembly (the top one), 1.. the parts; -1 when the layout is off or has no part.
int CAxView::CellAt(int nY)
{
    RECT rc;
    if (!m_nParts || m_nPartCount < 1 || !m_hWnd || !GetClientRect(m_hWnd, &rc))
        return -1;
    int nCellH = (rc.bottom - rc.top) / (m_nPartCount + 1);
    if (nCellH < 1)
        return -1;
    int nCell = nY / nCellH;
    return nCell < 0 ? 0 : (nCell > m_nPartCount ? m_nPartCount : nCell);
}

// Parts Images: the CAD goes into cell nCell, embedded in the control (a CAD in Full window comes back), and opens the model of that cell: the
// assembly for the first one, part n for the others. The cell it left shows its picture again (the control paints all the cells).
void CAxView::MoveCadToCell(int nCell, BOOL bOpen)
{
    if (nCell < 0 || m_sim.bRun)
        return;
    if (!m_nParts)
        nCell = 0; // no cells: the whole control, the assembly
    else if (nCell > m_nPartCount)
        return;
    if (!OwnsCad())
        TakeCad(); // a shared CAD: from the control that has it
    Logic().SetCell(nCell);
    if (m_nLastCell != nCell)
    {
        m_nLastCell = nCell; // remembered with the workbook: the sheet gets the CAD back in this cell when it is activated
        m_bDirty = TRUE;
    }
    if (Logic().DockMode() != 0)
    {
        VARIANT arg;
        DISPPARAMS dp;
        VariantInit(&arg);
        arg.vt = VT_I4;
        arg.lVal = 0; // the Dock property: back in the control
        dp.rgvarg = &arg;
        dp.rgdispidNamedArgs = NULL;
        dp.cArgs = 1;
        dp.cNamedArgs = 0;
        Invoke(5, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &dp, NULL, NULL, NULL);
    }
    if (!bOpen)
    {
        // only the move: the build that follows makes the model
    }
    else if (Logic().IsRunning())
    {
        m_nOpenPart = nCell; // 0 opens the assembly
        RunFileOpen(FALSE);
        m_nOpenPart = 0;
    }
    else
        Say(L"The CAD is not running: nothing opened", TRUE);
    if (m_hWnd && IsWindow(m_hWnd))
        InvalidateRect(m_hWnd, NULL, FALSE);
}

// ShowCell(n): while the sheet builds all the parts the CAD goes into the cell of the part (0 the assembly), without opening a model. Only when the CAD
// is in this control's cells (Parts Images on, not in Full window, not busy with a simulation). The cell it was in is remembered at the first move;
// ShowCell(-1) takes the CAD back there and opens that model, as a double click on that cell does.
void CAxView::ShowCellCall(long lCell)
{
    if (m_sim.bRun)
        return;
    if (lCell < 0)
    {
        int nBack = m_nBuildStart;
        m_nBuildStart = -1;
        if (nBack >= 0 && m_nParts && Logic().IsRunning() && OwnsCad() && Logic().DockMode() == 0)
            MoveCadToCell(nBack, TRUE);
        return;
    }
    if (!m_nParts || !Logic().IsRunning() || !OwnsCad() || Logic().DockMode() != 0 || lCell > m_nPartCount)
        return;
    if (m_nBuildStart < 0)
        m_nBuildStart = Logic().Cell();
    if ((int)lCell != Logic().Cell())
        MoveCadToCell((int)lCell, FALSE);
}

// CadHost: the sheet gives the control whose CAD this control shares (its IDispatch). The other control tells its own address back through a private
// interface of this module, so this works inside one process; a CAD in another process needs the interface that is still to come.
HRESULT CAxView::SetCadHostCall(DISPPARAMS* dp)
{
    VARIANT v;
    void* pv = NULL;
    if (!dp || dp->cArgs < 1)
        return DISP_E_BADPARAMCOUNT;
    VariantInit(&v);
    if (FAILED(VariantCopyInd(&v, &dp->rgvarg[0])))
        return DISP_E_TYPEMISMATCH;
    if (v.vt == VT_DISPATCH && v.pdispVal && SUCCEEDED(v.pdispVal->QueryInterface(IID_AxCadHost, &pv)) && pv)
    {
        IDispatch* pDisp = static_cast<IDispatch*>(pv);
        JoinHost(static_cast<CAxView*>(pDisp));
        pDisp->Release();
    }
    VariantClear(&v);
    return S_OK;
}

// This control uses the CAD side of pHost: its own, never started, goes. Only before this control has its own CAD running.
void CAxView::JoinHost(CAxView* pHost)
{
    if (!pHost || pHost == this || pHost->m_pSes == m_pSes || Logic().IsRunning())
        return;
    delete m_pSes;
    m_pSes = pHost->m_pSes;
    InterlockedIncrement(&m_pSes->refs);
    m_bHosted = TRUE; // The CAD is started by the first control that has its window (StartCadNow), this one or another
}

// The shared CAD goes into this control: the callbacks and the MCP events come here, the CAD takes this control's window and its Parts Images share.
void CAxView::TakeCad()
{
    if (OwnsCad() || !m_hWnd || !IsWindow(m_hWnd))
        return;
    Logic().SetPartsExtra(m_nParts ? PartsExtraPct(m_nParts, m_nPartCount) : 0);
    Logic().SetDockNotify(&CAxView::DockChanged, this);
    Mcp().SetClient(this);
    Logic().MoveTo(m_hWnd);
    InvalidateRect(m_hWnd, NULL, FALSE);
}

// This control goes (or is destroyed) while other controls use the same CAD side: it lets go, and takes a new, unused one for the rest of its
// life. The CAD keeps running for the others; when it was in this control's window it is passed back hidden first.
void CAxView::LeaveSharedSession()
{
    if (!m_pSes || m_pSes->refs <= 1)
        return;
    if (OwnsCad())
    {
        Logic().DetachHidden(); // the program's window leaves this control's window before it is destroyed
        Logic().SetWindow(NULL);
        Logic().SetDockNotify(NULL, NULL);
        Logic().SetFreePortFn(NULL, NULL);
        Mcp().SetClient(NULL);
    }
    InterlockedDecrement(&m_pSes->refs);
    m_pSes = new CadSession;
    m_bHosted = FALSE;
}

// Parts Images: counts the parts of the current class again (the control gets as many cells as the last part that has a picture) and redraws the
// placeholders when a part name changed.
void CAxView::RefreshPartCount()
{
    SetPartCount(ShownPartCount());
    if (m_nParts && RefreshPartNames() && m_hWnd && IsWindow(m_hWnd))
        InvalidateRect(m_hWnd, NULL, FALSE); // a name changed: the placeholders are drawn again
}

// IOleObject::Advise through an OLE advise holder.
STDMETHODIMP CAxView::Advise(IAdviseSink* pSink, DWORD* pdwConn)
{
    if (!m_pAdvHolder)
    {
        HRESULT hr = CreateOleAdviseHolder(&m_pAdvHolder);
        if (FAILED(hr))
            return hr;
    }
    return m_pAdvHolder->Advise(pSink, pdwConn);
}

// IOleObject::Unadvise and EnumAdvise: through the same OLE advise holder as Advise.
STDMETHODIMP CAxView::Unadvise(DWORD dwConn)
{
    return m_pAdvHolder ? m_pAdvHolder->Unadvise(dwConn) : OLE_E_NOCONNECTION;
}

STDMETHODIMP CAxView::EnumAdvise(IEnumSTATDATA** ppEnum)
{
    if (ppEnum)
        *ppEnum = NULL;
    return m_pAdvHolder ? m_pAdvHolder->EnumAdvise(ppEnum) : E_FAIL;
}

// Returns kMiscStatus.
STDMETHODIMP CAxView::GetMiscStatus(DWORD dwAspect, DWORD* pdwStatus)
{
    if (!pdwStatus)
        return E_POINTER;
    if (dwAspect != DVASPECT_CONTENT)
    {
        *pdwStatus = 0;
        return S_OK;
    }
    *pdwStatus = kMiscStatus;
    return S_OK;
}

// Methods of IOleObject and IOleInPlaceActiveObject that the control does not need; they answer with the neutral result.
STDMETHODIMP CAxView::SetColorScheme(LOGPALETTE*)
{
    return E_NOTIMPL;
}

// ---------------------------------------------------------------------------
// IOleControl
// ---------------------------------------------------------------------------

// IOleControl: no control info; mnemonics and ambient property changes need no action.
STDMETHODIMP CAxView::GetControlInfo(CONTROLINFO*)
{
    return E_NOTIMPL;
}

STDMETHODIMP CAxView::OnMnemonic(MSG*)
{
    return S_OK;
}

STDMETHODIMP CAxView::OnAmbientPropertyChange(DISPID)
{
    return S_OK;
}

// While events are frozen nothing is fired; a count, because freezing nests.
STDMETHODIMP CAxView::FreezeEvents(BOOL bFreeze)
{
    if (bFreeze)
        m_nFreeze++;
    else if (m_nFreeze > 0)
        m_nFreeze--;
    return S_OK;
}

// ---------------------------------------------------------------------------
// In-place activation
// ---------------------------------------------------------------------------

// The control's window handle.
STDMETHODIMP CAxView::GetWindow(HWND* phWnd)
{
    if (!phWnd)
        return E_POINTER;
    *phWnd = m_hWnd;
    return m_hWnd ? S_OK : E_FAIL;
}

STDMETHODIMP CAxView::ContextSensitiveHelp(BOOL)
{
    return E_NOTIMPL;
}

// Registers the window class once (double clicks enabled, arrow cursor).
BOOL CAxView::RegisterClassOnce()
{
    if (g_lClassReg)
        return TRUE;
    WNDCLASSEXW wc;
    memset(&wc, 0, sizeof(wc));
    wc.cbSize = sizeof(wc);
    wc.style = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    wc.lpfnWndProc = &CAxView::WndProc;
    wc.hInstance = (HINSTANCE)&__ImageBase;
    wc.hCursor = LoadCursorW(NULL, IDC_ARROW);
    wc.lpszClassName = kAxWndClass;
    if (!RegisterClassExW(&wc) && GetLastError() != ERROR_CLASS_ALREADY_EXISTS)
        return FALSE;
    InterlockedExchange(&g_lClassReg, 1);
    return TRUE;
}

// Activates the control in place: get IOleInPlaceSite from the client site, ask CanInPlaceActivate,
// tell the site, get its window as the parent, get the frame and the rectangles from
// GetWindowContext, create the child window, show it. With bUI the control also takes the UI.
HRESULT CAxView::InPlaceActivate(BOOL bUI)
{
    if (!m_pSite)
    {
        return E_UNEXPECTED;
    }
    if (m_bInPlace)
    {
        if (m_hWnd && IsWindow(m_hWnd))
            ShowWindow(m_hWnd, SW_SHOW);
        if (bUI && !m_bUIActive)
            UIActivate();
        return S_OK;
    }
    if (!m_pIPSite)
    {
        HRESULT hrQi = m_pSite->QueryInterface(IID_IOleInPlaceSite, (void**)&m_pIPSite);
        if (FAILED(hrQi) || !m_pIPSite)
            return E_FAIL;
    }
    HRESULT hr = m_pIPSite->CanInPlaceActivate();
    if (hr != S_OK)
        return FAILED(hr) ? hr : E_FAIL;

    IOleInPlaceSiteEx* pSiteEx = NULL;
    if (SUCCEEDED(m_pIPSite->QueryInterface(IID_IOleInPlaceSiteEx, (void**)&pSiteEx)) && pSiteEx)
    {
        BOOL bNoRedraw = FALSE;
        pSiteEx->OnInPlaceActivateEx(&bNoRedraw, 0);
        pSiteEx->Release();
    }
    else
    {
        m_pIPSite->OnInPlaceActivate();
    }

    HWND hWndParent = NULL;
    hr = m_pIPSite->GetWindow(&hWndParent);
    if (FAILED(hr) || !hWndParent)
    {
        m_pIPSite->OnInPlaceDeactivate();
        return FAILED(hr) ? hr : E_FAIL;
    }

    RECT rcClip;
    OLEINPLACEFRAMEINFO fi;
    memset(&fi, 0, sizeof(fi));
    fi.cb = sizeof(fi);
    if (m_pFrame)
    {
        m_pFrame->Release();
        m_pFrame = NULL;
    }
    if (m_pDoc)
    {
        m_pDoc->Release();
        m_pDoc = NULL;
    }
    hr = m_pIPSite->GetWindowContext(&m_pFrame, &m_pDoc, &m_rcPos, &rcClip, &fi);
    if (FAILED(hr))
    {
        m_pIPSite->OnInPlaceDeactivate();
        return hr;
    }

    if (!m_hWnd || !IsWindow(m_hWnd))
    {
        if (!RegisterClassOnce())
        {
            m_pIPSite->OnInPlaceDeactivate();
            return E_FAIL;
        }
        int nW = m_rcPos.right - m_rcPos.left;
        int nH = m_rcPos.bottom - m_rcPos.top;
        if (nW < 1 || nH < 1)
        {
            SIZE px;
            HimetricToPixels(&m_sizeExtent, &px);
            nW = px.cx;
            nH = px.cy;
        }
        HWND hWnd = CreateWindowExW(0, kAxWndClass, NULL, WS_CHILD | WS_CLIPSIBLINGS | WS_CLIPCHILDREN,
            m_rcPos.left, m_rcPos.top, nW, nH, hWndParent, NULL, (HINSTANCE)&__ImageBase, this);
        if (!hWnd)
        {
            m_pIPSite->OnInPlaceDeactivate();
            return E_FAIL;
        }
    }
    m_bInPlace = TRUE;
    ApplyRects(&m_rcPos, &rcClip);
    ShowWindow(m_hWnd, SW_SHOW);
    if (bUI)
        UIActivate();
    return S_OK;
}

// UI activation: tell the site (OnUIActivate), set the focus and make the control the active object
// of the frame and the document window.
void CAxView::UIActivate()
{
    if (m_bUIActive || !m_pIPSite)
        return;
    m_bUIActive = TRUE;
    m_pIPSite->OnUIActivate();
    if (m_hWnd && IsWindow(m_hWnd))
        SetFocus(m_hWnd);
    if (m_pFrame)
        m_pFrame->SetActiveObject(static_cast<IOleInPlaceActiveObject*>(this), NULL);
    if (m_pDoc)
        m_pDoc->SetActiveObject(static_cast<IOleInPlaceActiveObject*>(this), NULL);
}

// Reverse of InPlaceActivate: drop the UI, destroy the window, tell the site and release the frame
// and document window.
STDMETHODIMP CAxView::InPlaceDeactivate()
{
    if (!m_bInPlace)
        return S_OK;
    if (m_bUIActive)
        UIDeactivate();
    m_bInPlace = FALSE;
    if (m_hWnd && IsWindow(m_hWnd))
        DestroyWindow(m_hWnd);
    if (m_pIPSite)
        m_pIPSite->OnInPlaceDeactivate();
    if (m_pFrame)
    {
        m_pFrame->Release();
        m_pFrame = NULL;
    }
    if (m_pDoc)
    {
        m_pDoc->Release();
        m_pDoc = NULL;
    }
    return S_OK;
}

// Tells the site that the control no longer has the UI.
STDMETHODIMP CAxView::UIDeactivate()
{
    if (!m_bUIActive)
        return S_OK;
    m_bUIActive = FALSE;
    if (m_pFrame)
        m_pFrame->SetActiveObject(NULL, NULL);
    if (m_pDoc)
        m_pDoc->SetActiveObject(NULL, NULL);
    if (m_pIPSite)
        m_pIPSite->OnUIDeactivate(FALSE);
    return S_OK;
}

// The window is moved to the container's rectangle and clipped to its clip
// rectangle with a window region, so a control scrolled partly out of view
// does not paint over the sheet's headers.
void CAxView::ApplyRects(LPCRECT pPos, LPCRECT pClip)
{
    if (!pPos)
        return;
    m_rcPos = *pPos;
    if (!m_hWnd || !IsWindow(m_hWnd))
        return;
    int nW = pPos->right - pPos->left;
    int nH = pPos->bottom - pPos->top;
    SetWindowPos(m_hWnd, NULL, pPos->left, pPos->top, nW, nH, SWP_NOZORDER | SWP_NOACTIVATE);
    RECT rcI;
    if (!pClip || (pClip->left <= pPos->left && pClip->top <= pPos->top &&
                   pClip->right >= pPos->right && pClip->bottom >= pPos->bottom))
    {
        SetWindowRgn(m_hWnd, NULL, TRUE);
    }
    else if (IntersectRect(&rcI, pPos, pClip))
    {
        HRGN hRgn = CreateRectRgn(rcI.left - pPos->left, rcI.top - pPos->top, rcI.right - pPos->left, rcI.bottom - pPos->top);
        if (hRgn && !SetWindowRgn(m_hWnd, hRgn, TRUE))
            DeleteObject(hRgn);
    }
    else
    {
        HRGN hRgn = CreateRectRgn(0, 0, 0, 0);
        if (hRgn && !SetWindowRgn(m_hWnd, hRgn, TRUE))
            DeleteObject(hRgn);
    }
}

// The container moved or resized the control.
STDMETHODIMP CAxView::SetObjectRects(LPCRECT pPos, LPCRECT pClip)
{
    if (!pPos)
        return E_POINTER;
    ApplyRects(pPos, pClip);
    return S_OK;
}

// Not implemented.
STDMETHODIMP CAxView::ReactivateAndUndo()
{
    return E_NOTIMPL;
}

// The active-object notifications (frame and document window activation, accelerators, border
// resize, modeless) need no action.
STDMETHODIMP CAxView::OnFrameWindowActivate(BOOL)
{
    return S_OK;
}

STDMETHODIMP CAxView::OnDocWindowActivate(BOOL)
{
    return S_OK;
}

STDMETHODIMP CAxView::TranslateAccelerator(LPMSG)
{
    return S_FALSE;
}

STDMETHODIMP CAxView::ResizeBorder(LPCRECT, IOleInPlaceUIWindow*, BOOL)
{
    return S_OK;
}

STDMETHODIMP CAxView::EnableModeless(BOOL)
{
    return S_OK;
}

// ---------------------------------------------------------------------------
// IViewObject2
// ---------------------------------------------------------------------------

static BOOL HasPathChar(const wchar_t* lpcwstrName);
// Reads the picture file full (a full path) with WIC into a new 32-bit DIB (the file is the only copy); NULL if there is none or it cannot be read.
static HBITMAP LoadPicPath(const wchar_t* full)
{
    static const GUID kClsWicFactory = { 0xcacaf262, 0x9370, 0x4615, { 0xa1, 0x3b, 0x9f, 0x55, 0x39, 0xda, 0x4c, 0x0a } };
    static const GUID kFmtPbgra = { 0x6fddc324, 0x4e03, 0x4bfe, { 0xb1, 0x85, 0x3d, 0x77, 0x76, 0x8d, 0xc9, 0x10 } };
    HBITMAP hResult = NULL;
    IWICImagingFactory* pF = NULL;
    IWICBitmapDecoder* pDec = NULL;
    IWICBitmapFrameDecode* pFr = NULL;
    IWICFormatConverter* pConv = NULL;
    UINT nW = 0, nH = 0;
    if (SUCCEEDED(CoCreateInstance(kClsWicFactory, NULL, CLSCTX_INPROC_SERVER, __uuidof(IWICImagingFactory), (void**)&pF)) && pF &&
        SUCCEEDED(pF->CreateDecoderFromFilename(full, NULL, GENERIC_READ, WICDecodeMetadataCacheOnDemand, &pDec)) && pDec &&
        SUCCEEDED(pDec->GetFrame(0, &pFr)) && pFr &&
        SUCCEEDED(pF->CreateFormatConverter(&pConv)) && pConv &&
        SUCCEEDED(pConv->Initialize(pFr, kFmtPbgra, WICBitmapDitherTypeNone, NULL, 0.0, WICBitmapPaletteTypeCustom)) &&
        SUCCEEDED(pConv->GetSize(&nW, &nH)) && nW && nH && nW < 16384 && nH < 16384)
    {
        BITMAPINFO bi;
        void* pBits = NULL;
        ZeroMemory(&bi, sizeof(bi));
        bi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
        bi.bmiHeader.biWidth = (LONG)nW;
        bi.bmiHeader.biHeight = -(LONG)nH; // top-down
        bi.bmiHeader.biPlanes = 1;
        bi.bmiHeader.biBitCount = 32;
        bi.bmiHeader.biCompression = BI_RGB;
        HBITMAP hBmp = CreateDIBSection(NULL, &bi, DIB_RGB_COLORS, &pBits, NULL, 0);
        if (hBmp && pBits && SUCCEEDED(pConv->CopyPixels(NULL, nW * 4, nW * nH * 4, (BYTE*)pBits)))
            hResult = hBmp;
        else if (hBmp)
            DeleteObject(hBmp);
    }
    if (pConv)
        pConv->Release();
    if (pFr)
        pFr->Release();
    if (pDec)
        pDec->Release();
    if (pF)
        pF->Release();
    return hResult;
}



// The picture of a cell whose part has no picture yet: the file of the line placeholder: in ::Settings of the CAD (UnderConstruction.png when there is no
// such line), in the folder of the control's program (the one with the .ini files) or with a full path; read once for each CAD; NULL when the file is not
// there (the cell then shows the grey box).
static HBITMAP g_hUnder[MAX_CADS + 1] = { NULL };
static BOOL g_bUnderTried[MAX_CADS + 1] = { FALSE };
static HBITMAP g_hMark[MAX_CADS + 1] = { NULL };
static BOOL g_bMarkTried[MAX_CADS + 1] = { FALSE };

// A picture file of the program: name is a full path, or a file name in the folder of the control's program (the one with the .ini files).
static HBITMAP LoadProgramPic(const wchar_t* name)
{
    wchar_t path[MAX_PATH * 2];
    if (!name[0])
        return NULL;
    if (name[1] == L':' || (name[0] == L'\\' && name[1] == L'\\'))
        lstrcpyW(path, name); // a full path
    else
    {
        DWORD dwLen = GetModuleFileNameW((HMODULE)&__ImageBase, path, MAX_PATH);
        if (!dwLen || dwLen >= MAX_PATH)
            return NULL;
        wchar_t* pSlash = path + dwLen;
        while (pSlash > path && *pSlash != L'\\')
            pSlash--;
        if (*pSlash != L'\\')
            return NULL;
        lstrcpynW(pSlash + 1, name, MAX_PATH);
    }
    return LoadPicPath(path);
}

static HBITMAP UnderBitmap(int nCad)
{
    if (nCad < 1 || nCad > MAX_CADS)
        return NULL;
    if (g_hUnder[nCad] || g_bUnderTried[nCad])
        return g_hUnder[nCad];
    g_bUnderTried[nCad] = TRUE;
    wchar_t name[MAX_PATH];
    CadLogic::CadPlaceholder(nCad, name, MAX_PATH);
    g_hUnder[nCad] = LoadProgramPic(name);
    return g_hUnder[nCad];
}

// The watermark of the CAD (the line watermark: of ::Settings; none without it): the picture is flattened on white, so that what is not covered by the
// picture (transparent) is white too and does not darken anything when it is drawn with SRCAND.
static HBITMAP MarkBitmap(int nCad)
{
    if (nCad < 1 || nCad > MAX_CADS)
        return NULL;
    if (g_hMark[nCad] || g_bMarkTried[nCad])
        return g_hMark[nCad];
    g_bMarkTried[nCad] = TRUE;
    wchar_t name[MAX_PATH];
    CadLogic::CadWatermark(nCad, name, MAX_PATH);
    HBITMAP h = LoadProgramPic(name);
    BITMAP bm;
    if (h && GetObject(h, sizeof(bm), &bm) && bm.bmBits && bm.bmBitsPixel == 32)
    {
        BYTE* p = (BYTE*)bm.bmBits;
        LONG nPx = bm.bmWidth * (bm.bmHeight < 0 ? -bm.bmHeight : bm.bmHeight);
        for (LONG nI = 0; nI < nPx; nI++, p += 4) // premultiplied BGRA: the colour plus the white that shows through
        {
            int nInv = 255 - p[3];
            for (int nC = 0; nC < 3; nC++)
            {
                int nV = p[nC] + nInv;
                p[nC] = (BYTE)(nV > 255 ? 255 : nV);
            }
            p[3] = 255;
        }
    }
    g_hMark[nCad] = h;
    return h;
}

// The copyright text of the CAD (the line copyright: of ::Settings; none without it), read once for each CAD.
static wchar_t g_szCopy[MAX_CADS + 1][128];
static BOOL g_bCopyTried[MAX_CADS + 1] = { FALSE };

// A text as a picture: it is drawn once into a memory bitmap in the normal size (11 pixel font, grey on white) and stretched into rcBox like any
// picture, rop SRCAND (white leaves what is there). A recorded metafile then holds a picture, not text, which scales right in every container (letters
// drawn as text in a very small metafile get their widths rounded to whole pixels and come out spread apart). bXor: black background and XOR, the text
// then contrasts with every picture (the copyright); else white background and AND (the texts on the light placeholder). nUnitW: the width of the whole picture,
// the text is nUnitW / 70 high. nH: 0 left, 1 centre, 2 right; nV: 0 top, 1 middle, 2 bottom, inside rcBox. nPad: the distance from the edges.
static void PaintTextPic(HDC hdc, const RECT& rcBox, int nUnitW, const wchar_t* psz, COLORREF cr, int nH, int nV, int nPad, BOOL bXor)
{
    if (!psz || !psz[0])
        return;
    int nLen = lstrlenW(psz);
    HDC hMem = CreateCompatibleDC(NULL);
    if (!hMem)
        return;
    LOGFONTW lf;
    HFONT hFont = NULL;
    if (GetObjectW(GetStockObject(DEFAULT_GUI_FONT), sizeof(lf), &lf))
    {
        lf.lfQuality = ANTIALIASED_QUALITY;
        hFont = CreateFontIndirectW(&lf);
    }
    HGDIOBJ hOldF = SelectObject(hMem, hFont ? (HGDIOBJ)hFont : GetStockObject(DEFAULT_GUI_FONT));
    SIZE sz;
    if (!GetTextExtentPoint32W(hMem, psz, nLen, &sz) || sz.cx <= 0 || sz.cy <= 0)
        sz.cx = 0;
    HBITMAP hBmp = NULL;
    if (sz.cx > 0)
    {
        HDC hScr = GetDC(NULL);
        hBmp = CreateCompatibleBitmap(hScr, sz.cx + 2, sz.cy + 2);
        ReleaseDC(NULL, hScr);
    }
    if (hBmp)
    {
        HGDIOBJ hOldB = SelectObject(hMem, hBmp);
        RECT rcAll = { 0, 0, sz.cx + 2, sz.cy + 2 };
        FillRect(hMem, &rcAll, (HBRUSH)GetStockObject(bXor ? BLACK_BRUSH : WHITE_BRUSH)); // XOR: black leaves what is there, the text colour contrasts with it
        SetBkMode(hMem, TRANSPARENT);
        SetTextColor(hMem, cr);
        TextOutW(hMem, 1, 1, psz, nLen);
        int nUnit = nUnitW / 70; // the target height of the text, as 11 pixels in a picture 780 wide
        DWORD dwType = GetObjectType(hdc);
        if (dwType != OBJ_ENHMETADC && dwType != OBJ_METADC && nUnit < 9)
            nUnit = 9;
        if (nUnit < 1)
            nUnit = 1;
        int nDw = MulDiv(sz.cx + 2, nUnit, 11);
        int nDh = MulDiv(sz.cy + 2, nUnit, 11);
        int nAvail = rcBox.right - rcBox.left - 2 * nPad;
        if (nAvail > 0 && nDw > nAvail) // too wide: smaller, the proportions kept
        {
            nDh = MulDiv(nDh, nAvail, nDw);
            nDw = nAvail;
        }
        if (nDw > 0 && nDh > 0)
        {
            int x = nH == 0 ? rcBox.left + nPad : nH == 1 ? (rcBox.left + rcBox.right - nDw) / 2 : rcBox.right - nPad - nDw;
            int nPadV = bXor ? nPad / 3 : nPad; // the copyright sits low, close to the bottom edge
            int y = nV == 0 ? rcBox.top + nPadV : nV == 1 ? (rcBox.top + rcBox.bottom - nDh) / 2 : rcBox.bottom - nPadV - nDh;
            int nOldMode = SetStretchBltMode(hdc, HALFTONE);
            SetBrushOrgEx(hdc, 0, 0, NULL);
            StretchBlt(hdc, x, y, nDw, nDh, hMem, 0, 0, sz.cx + 2, sz.cy + 2, bXor ? SRCINVERT : SRCAND);
            SetStretchBltMode(hdc, nOldMode);
        }
        SelectObject(hMem, hOldB);
        DeleteObject(hBmp);
    }
    SelectObject(hMem, hOldF);
    if (hFont)
        DeleteObject(hFont);
    DeleteDC(hMem);
}

// The copyright text in the right bottom corner of rc (a little above the edge), small, in light grey, over what is there.
static void PaintCopyright(HDC hdc, const RECT& rc, int nCad)
{
    if (nCad < 1 || nCad > MAX_CADS)
        return;
    if (!g_bCopyTried[nCad])
    {
        g_bCopyTried[nCad] = TRUE;
        CadLogic::CadCopyright(nCad, g_szCopy[nCad], 128);
    }
    if (!g_szCopy[nCad][0] || rc.right - rc.left < 40 || rc.bottom - rc.top < 24)
        return;
    PaintTextPic(hdc, rc, rc.right - rc.left, g_szCopy[nCad], RGB(176, 180, 188), 2, 2, (rc.right - rc.left) / 90 + 2, TRUE); // right bottom, a little above the edge
}

// A picture in the middle of rc: at most nPct percent of the shorter side, the proportions kept, never larger than the picture itself (no stretching
// up). rop SRCAND: white leaves what is there as it is, the grey darkens it a little; SRCCOPY: the picture as it is. FALSE when nothing was drawn.
static BOOL PaintCentered(HDC hdc, const RECT& rc, HBITMAP hBmp, int nPct, DWORD dwRop)
{
    BITMAP bm;
    if (!hBmp || !GetObject(hBmp, sizeof(bm), &bm) || bm.bmWidth <= 0 || bm.bmHeight <= 0)
        return FALSE;
    int nW = rc.right - rc.left;
    int nH = rc.bottom - rc.top;
    int nSide = (nW < nH ? nW : nH) * nPct / 100;
    int nDw = bm.bmWidth;
    int nDh = bm.bmHeight;
    if (nSide < 8)
        return FALSE;
    if (nDw > nSide || nDh > nSide)
    {
        if (nDw >= nDh)
        {
            nDh = MulDiv(nDh, nSide, nDw);
            nDw = nSide;
        }
        else
        {
            nDw = MulDiv(nDw, nSide, nDh);
            nDh = nSide;
        }
    }
    if (nDw < 1 || nDh < 1)
        return FALSE;
    HDC hMem = CreateCompatibleDC(hdc);
    if (!hMem)
        return FALSE;
    HGDIOBJ hOld = SelectObject(hMem, hBmp);
    int nOldMode = SetStretchBltMode(hdc, HALFTONE);
    SetBrushOrgEx(hdc, 0, 0, NULL);
    StretchBlt(hdc, rc.left + (nW - nDw) / 2, rc.top + (nH - nDh) / 2, nDw, nDh, hMem, 0, 0, bm.bmWidth, bm.bmHeight, dwRop);
    SetStretchBltMode(hdc, nOldMode);
    SelectObject(hMem, hOld);
    DeleteDC(hMem);
    return TRUE;
}

// The watermark in the middle of rc: about 60% of the shorter side, not larger than the picture itself, drawn with SRCAND.
static void PaintWatermark(HDC hdc, const RECT& rc, int nCad)
{
    PaintCentered(hdc, rc, MarkBitmap(nCad), 60, SRCAND);
}

// Reads the picture file lpwszName (a file name, no path) in the folder of the CAD nCad, next to the workbook, with WIC into a new 32-bit DIB
// (the file is the only copy); NULL if there is none or it cannot be read.
HBITMAP CAxView::LoadPicFile(int nCad, const wchar_t* lpwszName)
{
    wchar_t full[1024];
    {
        wchar_t dir[64];
        BSTR bstrBook = WorkbookDir();
        if (nCad < 1 || !bstrBook || lstrlenW(bstrBook) > 500 || lstrlenW(lpwszName) > 200)
        {
            SysFreeString(bstrBook);
            return NULL;
        }
        CadLogic::CadDir(nCad, dir, 64);
        wsprintfW(full, L"%s\\%s\\%s", bstrBook, dir, lpwszName);
        SysFreeString(bstrBook);
    }
    return LoadPicPath(full);
}

// The picture of ImageFile (a file name, no path: the file is in the folder of the current CAD next to the workbook), as a bitmap; NULL if none or unreadable.
// Tried once per file name: a failure is not retried until ImageFile is set again.
HBITMAP CAxView::PicBitmap()
{
    int nPicCad = Logic().Cad() ? Logic().Cad() : m_nLastCad; // with None: the picture of the last used CAD
    if (m_nPicCad != nPicCad) // another CAD: its folder holds its own picture of that name
    {
        if (m_hPic)
            DeleteObject(m_hPic);
        m_hPic = NULL;
        m_bPicTried = FALSE;
        m_nPicCad = nPicCad;
    }
    if (m_hPic || m_bPicTried || !m_bstrPic || !m_bstrPic[0] || HasPathChar(m_bstrPic))
        return m_hPic;
    m_bPicTried = TRUE;
    m_hPic = LoadPicFile(m_nPicCad, m_bstrPic);
    return m_hPic;
}

// The picture of part number nI (1..kPartPics), set with SetPartImageFile: read when first needed, once per name; as PicBitmap for the CAD.
HBITMAP CAxView::PartBitmap(int nI)
{
    if (nI < 1 || nI > kPartPics)
        return NULL;
    int nK = nI - 1;
    int nCad = Logic().Cad() ? Logic().Cad() : m_nLastCad;
    if (m_nPartCad != nCad)
    {
        for (int nP = 0; nP < kPartPics; nP++)
        {
            if (m_hPart[nP])
                DeleteObject(m_hPart[nP]);
            m_hPart[nP] = NULL;
            m_bPartTried[nP] = FALSE;
        }
        m_nPartCad = nCad;
    }
    if (m_hPart[nK] || m_bPartTried[nK] || !m_bstrPart[nK] || !m_bstrPart[nK][0] || HasPathChar(m_bstrPart[nK]))
        return m_hPart[nK];
    m_bPartTried[nK] = TRUE;
    m_hPart[nK] = LoadPicFile(m_nPartCad, m_bstrPart[nK]);
    return m_hPart[nK];
}

// Paints the picture of ImageFile into rcFull. Returns FALSE (nothing painted) if there is no picture.
BOOL CAxView::PaintPic(HDC hdc, const RECT& rcFull)
{
    BOOL bOk = PaintBmp(hdc, rcFull, PicBitmap());
    if (bOk)
    {
        RECT rcPicA = g_rcPicDrawn;
        PaintWatermark(hdc, rcPicA, Logic().Cad() ? Logic().Cad() : m_nLastCad);
        PaintCopyright(hdc, rcPicA, Logic().Cad() ? Logic().Cad() : m_nLastCad);
    }
    return bOk;
}

// Paints a picture, as large as fits and centered, on white (the whole rcFull), the picture 1 pixel inside rcFull. With prcRow (the area of all the cells
// of the layout, already white) it paints no white and, if there are several columns, puts the picture of column nCol so that the first one starts and
// the last one ends exactly at the edges of prcRow (1 pixel in, as the others). Returns FALSE (nothing painted) if there is no picture.
BOOL CAxView::PaintBmp(HDC hdc, const RECT& rcFull, HBITMAP hPic, const RECT* prcRow, int nCol, int nCols)
{
    RECT rc = rcFull;
    InflateRect(&rc, -1, -1); // one pixel inside, so that a line stays around
    BITMAP bm;
    if (!hPic || !GetObject(hPic, sizeof(bm), &bm) || bm.bmWidth <= 0 || bm.bmHeight <= 0)
        return FALSE;
    int nCw = rc.right - rc.left, nCh = rc.bottom - rc.top;
    if (nCw <= 0 || nCh <= 0)
        return TRUE;
    SetRectEmpty(&g_rcPicDrawn);
    int nW = nCw, nH = MulDiv(nCw, bm.bmHeight, bm.bmWidth);
    if (nH > nCh)
    {
        nH = nCh;
        nW = MulDiv(nCh, bm.bmWidth, bm.bmHeight);
    }
    int nX = rc.left + (nCw - nW) / 2, nY = rc.top + (nCh - nH) / 2;
    if (prcRow && nCols > 1) // the pictures of a row spread over the whole width: the first at the left edge, the last at the right edge, the same gaps between
    {
        int nTotal = (prcRow->right - 1) - (prcRow->left + 1);
        nX = prcRow->left + 1 + MulDiv(nCol, nTotal - nW, nCols - 1);
    }
    SetRect(&g_rcPicDrawn, nX, nY, nX + nW, nY + nH);
    // The picture is a DIB section: its pixels go to the DC as they are (StretchDIBits), with no memory DC, which a metafile DC records cleanly.
    DIBSECTION ds;
    if (!GetObject(hPic, sizeof(ds), &ds) || !ds.dsBm.bmBits || ds.dsBmih.biSize < sizeof(BITMAPINFOHEADER))
        return FALSE;
    if (!prcRow) // with a row given the caller has filled the area white already
        FillRect(hdc, &rcFull, (HBRUSH)GetStockObject(WHITE_BRUSH));
    BITMAPINFO bi;
    ZeroMemory(&bi, sizeof(bi));
    bi.bmiHeader = ds.dsBmih;
    // GetObject reports the height positive, but the pictures are made top-down (LoadPicFile: the first row of pixels is the top), so say so.
    bi.bmiHeader.biHeight = -(LONG)bm.bmHeight;
    const void* pBits = ds.dsBm.bmBits;
    BYTE* pFlip = NULL;
    if (bi.bmiHeader.biHeight < 0 && bi.bmiHeader.biBitCount == 32 && bi.bmiHeader.biCompression == BI_RGB)
    {
        // A top-down DIB (negative height) is not read the same way everywhere (a metafile played on a printer shows it upside down): hand over
        // a bottom-up copy, the form every device understands.
        int nRow = bm.bmWidth * 4, nRows = -bi.bmiHeader.biHeight;
        pFlip = (BYTE*)HeapAlloc(GetProcessHeap(), 0, (SIZE_T)nRow * nRows);
        if (pFlip)
        {
            for (int nR = 0; nR < nRows; nR++)
                CopyMemory(pFlip + (SIZE_T)nR * nRow, (const BYTE*)ds.dsBm.bmBits + (SIZE_T)(nRows - 1 - nR) * nRow, nRow);
            bi.bmiHeader.biHeight = nRows;
            pBits = pFlip;
        }
    }
    int nMode = SetStretchBltMode(hdc, HALFTONE);
    SetBrushOrgEx(hdc, 0, 0, NULL);
    StretchDIBits(hdc, nX, nY, nW, nH, 0, 0, bm.bmWidth, bm.bmHeight, pBits, &bi, DIB_RGB_COLORS, SRCCOPY);
    SetStretchBltMode(hdc, nMode);
    if (pFlip)
        HeapFree(GetProcessHeap(), 0, pFlip);
    return TRUE;
}

// IViewObject::Draw: draws the control into the container's device context when the window itself cannot (design mode, print, print preview). It
// draws the same as the window paint: Parts Images layout (PaintParts), else the picture of ImageFile (PaintPic), else a black rectangle; while Save
// Compressed has the control white (m_bWhite), an empty white rectangle. This works when the control lives in the container's process only: a device
// context belongs to one process and is not marshaled, so a control served by the local server (InprocHandler32 or CreateOutProc) never gets a
// usable one here. The container takes the picture from IDataObject::GetData then (see below).
STDMETHODIMP CAxView::Draw(DWORD dwAspect, LONG, void*, DVTARGETDEVICE*, HDC, HDC hdcDraw,
    LPCRECTL pBounds, LPCRECTL, BOOL (STDMETHODCALLTYPE*)(ULONG_PTR), ULONG_PTR)
{
    if (dwAspect != DVASPECT_CONTENT)
        return DV_E_DVASPECT;
    if (hdcDraw && pBounds)
    {
        RECT rc;
        rc.left = pBounds->left;
        rc.top = pBounds->top;
        rc.right = pBounds->right;
        rc.bottom = pBounds->bottom;
        if (m_bWhite) // Save Compact: an empty white picture, so that the container keeps that one in the file
        {
            FillRect(hdcDraw, &rc, (HBRUSH)GetStockObject(WHITE_BRUSH));
            m_bDrawn = TRUE;
            return S_OK;
        }
        if (m_nParts)
            PaintParts(hdcDraw, rc); // Parts Images: design mode and printing come here, not to the window paint
        else if (!PaintPic(hdcDraw, rc))
            FillRect(hdcDraw, &rc, (HBRUSH)GetStockObject(BLACK_BRUSH));
    }
    return S_OK;
}

// No palette.
STDMETHODIMP CAxView::GetColorSet(DWORD, LONG, void*, DVTARGETDEVICE*, HDC, LOGPALETTE** ppColors)
{
    if (ppColors)
        *ppColors = NULL;
    return E_NOTIMPL;
}

// Freeze and Unfreeze: not supported (the picture is not frozen while a container prints).
STDMETHODIMP CAxView::Freeze(DWORD, LONG, void*, DWORD*)
{
    return E_NOTIMPL;
}

STDMETHODIMP CAxView::Unfreeze(DWORD)
{
    return E_NOTIMPL;
}

// Keeps the container's view advise sink (and releases the previous one).
STDMETHODIMP CAxView::SetAdvise(DWORD dwAspects, DWORD dwAdvf, IAdviseSink* pSink)
{
    if (pSink)
        pSink->AddRef();
    if (m_pViewSink)
        m_pViewSink->Release();
    m_pViewSink = pSink;
    m_dwViewAspects = dwAspects;
    m_dwViewAdvf = dwAdvf;
    return S_OK;
}

// Gives back what SetAdvise kept.
STDMETHODIMP CAxView::GetAdvise(DWORD* pdwAspects, DWORD* pdwAdvf, IAdviseSink** ppSink)
{
    if (pdwAspects)
        *pdwAspects = m_dwViewAspects;
    if (pdwAdvf)
        *pdwAdvf = m_dwViewAdvf;
    if (ppSink)
    {
        *ppSink = m_pViewSink;
        if (m_pViewSink)
            m_pViewSink->AddRef();
    }
    return S_OK;
}

// IViewObject2::GetExtent.
STDMETHODIMP CAxView::GetExtent(DWORD dwAspect, LONG, DVTARGETDEVICE*, LPSIZEL pSize)
{
    if (!pSize)
        return E_POINTER;
    if (dwAspect != DVASPECT_CONTENT)
        return DV_E_DVASPECT;
    *pSize = m_sizeExtent;
    return S_OK;
}

// ---------------------------------------------------------------------------
// Persistence (IPersistStreamInit): a small stream of our own, saved with the workbook, one for each control. Save writes the version 1 (kStreamMagic,
// below). Load reads only that: a stream of another build or an older layout is ignored and the sheet's Init call sets everything again.
// ---------------------------------------------------------------------------

// The saved state, version 1 (what Save writes): the magic kStreamMagic, the version, then only what a workbook needs, in this order: the CAD (name),
// the last used CAD, the last cell of the CAD, the Parts Images on/off, the file name of the picture, the file names of the part pictures, the number
// of the text bags and the bags. No port (it is taken again at each start), no program path (it comes from the registry, the ini or the Dir property),
// no tags: a change of the layout is a new version number.
static const DWORD kStreamMagic = 0x53435841; // "AXCS"
static const DWORD kStreamVersion = 1;

// A string as a stream: the character count and the characters. An empty or missing string is the count 0.
static HRESULT WriteStr(IStream* pStm, BSTR bstr, DWORD dwMax)
{
    ULONG cb = 0;
    DWORD dwLen = bstr ? SysStringLen(bstr) : 0;
    if (dwLen > dwMax)
        dwLen = 0;
    HRESULT hr = pStm->Write(&dwLen, sizeof(DWORD), &cb);
    if (SUCCEEDED(hr) && dwLen)
        hr = pStm->Write(bstr, dwLen * sizeof(wchar_t), &cb);
    return hr;
}

// Reads such a string: S_OK with *pbstr the string (NULL for the count 0); an error when the stream is short or the count is above dwMax. *pbstr is not freed first.
static HRESULT ReadStr(IStream* pStm, DWORD dwMax, BSTR* pbstr)
{
    ULONG cb = 0;
    DWORD dwLen = 0;
    *pbstr = NULL;
    if (FAILED(pStm->Read(&dwLen, sizeof(DWORD), &cb)) || cb != sizeof(DWORD) || dwLen > dwMax)
        return E_FAIL;
    if (dwLen == 0)
        return S_OK;
    BSTR bstr = SysAllocStringLen(NULL, dwLen);
    if (!bstr)
        return E_OUTOFMEMORY;
    cb = 0;
    if (FAILED(pStm->Read(bstr, dwLen * sizeof(wchar_t), &cb)) || cb != dwLen * sizeof(wchar_t))
    {
        SysFreeString(bstr);
        return E_FAIL;
    }
    *pbstr = bstr;
    return S_OK;
}

static HRESULT WriteDword(IStream* pStm, DWORD dw)
{
    ULONG cb = 0;
    return pStm->Write(&dw, sizeof(DWORD), &cb);
}

static BOOL ReadDword(IStream* pStm, DWORD* pdw)
{
    ULONG cb = 0;
    return SUCCEEDED(pStm->Read(pdw, sizeof(DWORD), &cb)) && cb == sizeof(DWORD);
}

// The control's CLSID.
STDMETHODIMP CAxView::GetClassID(CLSID* pClsid)
{
    if (!pClsid)
        return E_POINTER;
    *pClsid = CLSID_View;
    return S_OK;
}

// S_OK when something changed since the last save.
STDMETHODIMP CAxView::IsDirty()
{
    return m_bDirty ? S_OK : S_FALSE;
}

// Reads the state (version 1, see kStreamMagic). A stream with another magic or version (also what an older build saved) or a damaged one is not an
// error: the defaults stay and the sheet's Init call sets everything again.
STDMETHODIMP CAxView::Load(IStream* pStm)
{
    DWORD dwMagic = 0;
    if (!pStm)
        return E_POINTER;
    if (!ReadDword(pStm, &dwMagic) || dwMagic != kStreamMagic)
        return S_OK;
    DWORD dwVer = 0, dwLast = 0, dwCell = 0, dwParts = 0, dwNPics = 0, dwBags = 0;
    BSTR bstrCad = NULL, bstrPic = NULL;
    BSTR bstrPart[kPartPics];
    int nP;
    for (nP = 0; nP < kPartPics; nP++)
        bstrPart[nP] = NULL;
    // read everything first: a short or damaged stream leaves the defaults
    BOOL bOk = ReadDword(pStm, &dwVer) && dwVer >= 1 && dwVer <= kStreamVersion && ReadDword(pStm, &dwLast) && ReadDword(pStm, &dwCell) &&
               ReadDword(pStm, &dwParts) && SUCCEEDED(ReadStr(pStm, 255, &bstrCad)) && SUCCEEDED(ReadStr(pStm, 1023, &bstrPic)) &&
               ReadDword(pStm, &dwNPics) && dwNPics <= (DWORD)kPartPics;
    for (DWORD dwI = 0; bOk && dwI < dwNPics; dwI++)
        bOk = SUCCEEDED(ReadStr(pStm, 260, &bstrPart[dwI]));
    bOk = bOk && ReadDword(pStm, &dwBags) && dwBags <= 64;
    if (!bOk)
    {
        SysFreeString(bstrCad);
        SysFreeString(bstrPic);
        for (nP = 0; nP < kPartPics; nP++)
            SysFreeString(bstrPart[nP]);
        return S_OK;
    }
    for (DWORD dwB = 0; dwB < dwBags && (int)dwB < MAX_CADS; dwB++) // bags above this build's slots are left unread: they are the last
        m_bag[dwB].Read(pStm);
    SysFreeString(m_bstrCad);
    m_bstrCad = bstrCad;
    SysFreeString(m_bstrPic);
    m_bstrPic = bstrPic;
    m_bPicTried = FALSE;
    m_nLastCad = dwLast >= 1 && dwLast <= (DWORD)MAX_CADS ? (int)dwLast : 0;
    m_nLastCell = dwCell <= (DWORD)kPartPics ? (int)dwCell : 0;
    m_nParts = dwParts ? 3 : 0;
    for (nP = 0; nP < kPartPics; nP++)
    {
        SysFreeString(m_bstrPart[nP]);
        m_bstrPart[nP] = bstrPart[nP];
        if (m_hPart[nP])
            DeleteObject(m_hPart[nP]);
        m_hPart[nP] = NULL;
        m_bPartTried[nP] = FALSE;
    }
    m_nPartCad = -1;
    ApplyCad();
    m_nPartCount = ShownPartCount();
    Logic().SetPartsExtra(PartsExtraPct(m_nParts, m_nPartCount));
    m_bDirty = FALSE;
    return S_OK;
}

// Writes the state, version 1 (see kStreamMagic).
STDMETHODIMP CAxView::Save(IStream* pStm, BOOL bClearDirty)
{
    ULONG cb = 0;
    if (!pStm)
        return E_POINTER;
    SyncCadFromSession(); // the CAD of the shared side is the one that is saved
    DWORD dwHead[2] = { kStreamMagic, kStreamVersion };
    HRESULT hr = pStm->Write(dwHead, sizeof(dwHead), &cb);
    if (SUCCEEDED(hr))
        hr = WriteDword(pStm, (DWORD)m_nLastCad);
    if (SUCCEEDED(hr))
        hr = WriteDword(pStm, (DWORD)m_nLastCell);
    if (SUCCEEDED(hr))
        hr = WriteDword(pStm, m_nParts ? 1 : 0);
    if (SUCCEEDED(hr))
        hr = WriteStr(pStm, m_bstrCad, 255);
    if (SUCCEEDED(hr))
        hr = WriteStr(pStm, m_bstrPic, 1023);
    if (SUCCEEDED(hr))
        hr = WriteDword(pStm, (DWORD)kPartPics);
    for (int nP = 0; SUCCEEDED(hr) && nP < kPartPics; nP++)
        hr = WriteStr(pStm, m_bstrPart[nP], 260);
    if (SUCCEEDED(hr))
        hr = WriteDword(pStm, (DWORD)MAX_CADS);
    for (int nB = 0; SUCCEEDED(hr) && nB < MAX_CADS; nB++)
        hr = m_bag[nB].Write(pStm);
    if (SUCCEEDED(hr) && bClearDirty)
        m_bDirty = FALSE;
    return hr;
}

// Upper bound of what Save writes.
STDMETHODIMP CAxView::GetSizeMax(ULARGE_INTEGER* pSize)
{
    if (!pSize)
        return E_POINTER;
    SyncCadFromSession();
    pSize->QuadPart = 8 * sizeof(DWORD) + 3 * sizeof(DWORD) + (255 + 1023) * sizeof(wchar_t) + kPartPics * (sizeof(DWORD) + 260 * sizeof(wchar_t));
    for (int nB = 0; nB < MAX_CADS; nB++)
        pSize->QuadPart += m_bag[nB].SizeBytes();
    return S_OK;
}

// New control, nothing to load.
STDMETHODIMP CAxView::InitNew()
{
    m_bDirty = TRUE;
    return S_OK;
}

// IPersistStorage: keeps the storage and treats the control as new.
STDMETHODIMP CAxView::InitNew(IStorage* pStg)
{
    if (!pStg)
        return E_POINTER;
    if (m_pStg)
        m_pStg->Release();
    m_pStg = pStg;
    m_pStg->AddRef();
    m_bDirty = TRUE;
    return S_OK;
}

// Opens the stream "Contents" of the storage and loads from it.
STDMETHODIMP CAxView::Load(IStorage* pStg)
{
    if (!pStg)
        return E_POINTER;
    if (m_pStg)
        m_pStg->Release();
    m_pStg = pStg;
    m_pStg->AddRef();
    IStream* pStm = NULL;
    if (SUCCEEDED(pStg->OpenStream(kContents, NULL, STGM_READ | STGM_SHARE_EXCLUSIVE, 0, &pStm)) && pStm)
    {
        Load(pStm);
        pStm->Release();
    }
    m_bDirty = FALSE;
    return S_OK;
}

// Writes the state to the stream "Contents".
STDMETHODIMP CAxView::Save(IStorage* pStgSave, BOOL bSameAsLoad)
{
    if (!pStgSave)
        return E_POINTER;
    IStream* pStm = NULL;
    HRESULT hr = pStgSave->CreateStream(kContents, STGM_READWRITE | STGM_SHARE_EXCLUSIVE | STGM_CREATE, 0, 0, &pStm);
    if (FAILED(hr))
        return hr;
    hr = Save(pStm, FALSE);
    pStm->Release();
    if (SUCCEEDED(hr) && bSameAsLoad)
        m_bDirty = FALSE;
    return hr;
}

// The storage may have changed after a save.
STDMETHODIMP CAxView::SaveCompleted(IStorage* pStgNew)
{
    if (pStgNew)
    {
        if (m_pStg)
            m_pStg->Release();
        m_pStg = pStgNew;
        m_pStg->AddRef();
    }
    return S_OK;
}

// Releases the storage.
STDMETHODIMP CAxView::HandsOffStorage()
{
    if (m_pStg)
    {
        m_pStg->Release();
        m_pStg = NULL;
    }
    return S_OK;
}

// ---------------------------------------------------------------------------
// IDataObject, IProvideClassInfo2, IConnectionPointContainer
// ---------------------------------------------------------------------------

// IDataObject: this is how a control that lives in another process (the local server) gets its picture into the container. Excel keeps a picture of
// every control in the workbook (xl/media/image1.emf is that one) and draws it for printing, print preview and the file; for a control in another
// process it cannot call IViewObject::Draw (see Draw), so it asks the control for the picture with GetData and listens to DAdvise for changes.
// The control offers its picture as a metafile, for DVASPECT_CONTENT: an enhanced metafile (CF_ENHMETAFILE, TYMED_ENHMF) or a metafile picture
// (CF_METAFILEPICT, TYMED_MFPICT). A container that holds the control in another process keeps that picture and draws it itself (printing, Print Preview,
// the picture saved in the file), since a device context cannot be used across processes. A target device (a printer) in the FORMATETC is accepted: the
// picture is the same. DAdvise sinks are told (SendOnDataChange) whenever the picture changes.
static BOOL IsContentAll(const FORMATETC* pfe)
{
    return pfe && pfe->dwAspect == DVASPECT_CONTENT && (pfe->lindex == -1 || pfe->lindex == 0);
}

// The two formats GetData serves: the enhanced metafile and the (older) metafile picture.
static BOOL IsEmfFormat(const FORMATETC* pfe)
{
    return IsContentAll(pfe) && pfe->cfFormat == CF_ENHMETAFILE && (pfe->tymed & TYMED_ENHMF);
}

static BOOL IsWmfFormat(const FORMATETC* pfe)
{
    return IsContentAll(pfe) && pfe->cfFormat == CF_METAFILEPICT && (pfe->tymed & TYMED_MFPICT);
}

// Tells the container's view sink and the data advise sinks that the picture changed.
void CAxView::ViewChanged()
{
    if (m_pViewSink)
        m_pViewSink->OnViewChange(DVASPECT_CONTENT, -1);
    if (m_pDataAdvise)
        m_pDataAdvise->SendOnDataChange(static_cast<IDataObject*>(this), 0, 0);
}

// Records the picture of the control into a new metafile of the extent size (m_sizeExtent, HIMETRIC; not the zoomed window size) and hands it over
// in pmed, which the caller frees. The drawing is the same as on the screen: white while Save Compressed has the control white, else the Parts Images
// cells, else the picture of ImageFile, else black. Units: an enhanced metafile counts in the pixels of its reference device, so the frame is worked
// out from HORZRES / HORZSIZE and not from the 96 dpi that the server reports (see below).
STDMETHODIMP CAxView::GetData(FORMATETC* pfe, STGMEDIUM* pmed)
{
    BOOL bEmf = IsEmfFormat(pfe);
    BOOL bWmf = !bEmf && IsWmfFormat(pfe);
    if (!pmed || (!bEmf && !bWmf))
        return DV_E_FORMATETC;
    ZeroMemory(pmed, sizeof(*pmed));
    // The size: the stored extent (HIMETRIC), what the container sizes the object by; it does not change with the zoom of the sheet. The position
    // rectangle (pixels) does, so it is not used: a picture recorded at the zoomed size is larger than the object and the container shows part of it.
    SIZEL sz = m_sizeExtent;
    {
        // The proportions are those of the control on the sheet now (m_rcPos, as the window shows it), not those of the stored extent: Excel can
        // resize the control without telling us (SetExtent), and a picture recorded in other proportions than the rectangle it is played into is
        // stretched (a picture of 1.6 : 1 comes out 2.2 : 1). The zoom changes both sides alike, so only the proportions are taken; the width of
        // the extent stays.
        int nWp = m_rcPos.right - m_rcPos.left, nHp = m_rcPos.bottom - m_rcPos.top;
        if (nWp > 0 && nHp > 0 && sz.cx > 0)
        {
            LONG lCy = MulDiv(sz.cx, nHp, nWp);
            if (lCy > 0)
                sz.cy = lCy;
        }
    }
    int nW = 0, nH = 0;
    if (sz.cx > 0 && sz.cy > 0)
    {
        SIZE px;
        HimetricToPixels(&sz, &px);
        nW = px.cx;
        nH = px.cy;
    }
    if (nW <= 0 || nH <= 0 || sz.cx <= 0 || sz.cy <= 0)
        return E_FAIL;
    RECT rc;
    rc.left = 0;
    rc.top = 0;
    rc.right = nW;
    rc.bottom = nH;
    HDC hMf;
    if (bEmf)
    {
        RECT rcFrame; // .01 mm
        rcFrame.left = 0;
        rcFrame.top = 0;
        rcFrame.right = sz.cx;
        rcFrame.bottom = sz.cy;
        hMf = CreateEnhMetaFileW(NULL, NULL, &rcFrame, NULL);
    }
    else
    {
        hMf = CreateMetaFileW(NULL);
        if (hMf)
        {
            SetMapMode(hMf, MM_ANISOTROPIC);
            SetWindowOrgEx(hMf, 0, 0, NULL);
            SetWindowExtEx(hMf, nW, nH, NULL);
        }
    }
    if (!hMf)
        return E_FAIL;
    if (bEmf)
    {
        // An enhanced metafile counts in the pixels of its reference device (the screen: HORZRES pixels over HORZSIZE mm), not in LOGPIXELS dpi, which
        // the server reports as 96: draw in those pixels, so that the drawing fills the frame exactly.
        int nResX = GetDeviceCaps(hMf, HORZRES), nResY = GetDeviceCaps(hMf, VERTRES);
        int nMmX = GetDeviceCaps(hMf, HORZSIZE), nMmY = GetDeviceCaps(hMf, VERTSIZE);
        if (nResX > 0 && nResY > 0 && nMmX > 0 && nMmY > 0)
        {
            nW = MulDiv(sz.cx, nResX, nMmX * 100);
            nH = MulDiv(sz.cy, nResY, nMmY * 100);
            if (nW > 0 && nH > 0)
            {
                rc.right = nW;
                rc.bottom = nH;
            }
            else
            {
                nW = rc.right;
                nH = rc.bottom;
            }
        }
    }
    if (m_bWhite)
        FillRect(hMf, &rc, (HBRUSH)GetStockObject(WHITE_BRUSH));
    else if (m_nParts)
        PaintParts(hMf, rc);
    else if (!PaintPic(hMf, rc))
        FillRect(hMf, &rc, (HBRUSH)GetStockObject(BLACK_BRUSH));
    if (bEmf)
    {
        HENHMETAFILE hEmf = CloseEnhMetaFile(hMf);
        if (!hEmf)
            return E_FAIL;
        pmed->tymed = TYMED_ENHMF;
        pmed->hEnhMetaFile = hEmf;
    }
    else
    {
        HMETAFILE hWmf = CloseMetaFile(hMf);
        if (!hWmf)
            return E_FAIL;
        HGLOBAL hMem = GlobalAlloc(GMEM_MOVEABLE | GMEM_SHARE, sizeof(METAFILEPICT));
        METAFILEPICT* pPict = hMem ? (METAFILEPICT*)GlobalLock(hMem) : NULL;
        if (!pPict)
        {
            if (hMem)
                GlobalFree(hMem);
            DeleteMetaFile(hWmf);
            return E_OUTOFMEMORY;
        }
        pPict->mm = MM_ANISOTROPIC;
        pPict->xExt = sz.cx;
        pPict->yExt = sz.cy;
        pPict->hMF = hWmf;
        GlobalUnlock(hMem);
        pmed->tymed = TYMED_MFPICT;
        pmed->hMetaFilePict = hMem;
    }
    pmed->pUnkForRelease = NULL;
    return S_OK;
}

// IDataObject methods without a use here: only GetData, QueryGetData and EnumFormatEtc matter (the formats are the two above).
STDMETHODIMP CAxView::GetDataHere(FORMATETC*, STGMEDIUM*)
{
    return DV_E_FORMATETC;
}

STDMETHODIMP CAxView::QueryGetData(FORMATETC* pfe)
{
    return (IsEmfFormat(pfe) || IsWmfFormat(pfe)) ? S_OK : DV_E_FORMATETC;
}

STDMETHODIMP CAxView::GetCanonicalFormatEtc(FORMATETC*, FORMATETC* pOut)
{
    if (pOut)
        pOut->ptd = NULL;
    return DATA_S_SAMEFORMATETC;
}

STDMETHODIMP CAxView::SetData(FORMATETC*, STGMEDIUM*, BOOL)
{
    return E_NOTIMPL;
}

// The formats of GetData, in the order of preference: the enhanced metafile, then the metafile picture.
class CFmtEnum : public IEnumFORMATETC
{
public:
    CFmtEnum(ULONG nPos) : m_lRef(1), m_nPos(nPos) {}
    STDMETHOD(QueryInterface)(REFIID riid, void** ppv)
    {
        if (!ppv)
            return E_POINTER;
        if (InlineIsEqualGUID(riid, IID_IUnknown) || InlineIsEqualGUID(riid, IID_IEnumFORMATETC))
        {
            *ppv = static_cast<IEnumFORMATETC*>(this);
            AddRef();
            return S_OK;
        }
        *ppv = NULL;
        return E_NOINTERFACE;
    }
    STDMETHOD_(ULONG, AddRef)() { return (ULONG)InterlockedIncrement(&m_lRef); }
    STDMETHOD_(ULONG, Release)()
    {
        LONG lRef = InterlockedDecrement(&m_lRef);
        if (lRef == 0)
            delete this;
        return (ULONG)lRef;
    }
    STDMETHOD(Next)(ULONG nCount, FORMATETC* pOut, ULONG* pnGot)
    {
        ULONG nDone = 0;
        while (nDone < nCount && m_nPos < 2)
        {
            pOut[nDone].cfFormat = m_nPos == 0 ? CF_ENHMETAFILE : CF_METAFILEPICT;
            pOut[nDone].ptd = NULL;
            pOut[nDone].dwAspect = DVASPECT_CONTENT;
            pOut[nDone].lindex = -1;
            pOut[nDone].tymed = m_nPos == 0 ? TYMED_ENHMF : TYMED_MFPICT;
            nDone++;
            m_nPos++;
        }
        if (pnGot)
            *pnGot = nDone;
        return nDone == nCount ? S_OK : S_FALSE;
    }
    STDMETHOD(Skip)(ULONG nCount)
    {
        m_nPos += nCount;
        return m_nPos <= 2 ? S_OK : S_FALSE;
    }
    STDMETHOD(Reset)()
    {
        m_nPos = 0;
        return S_OK;
    }
    STDMETHOD(Clone)(IEnumFORMATETC** ppEnum)
    {
        if (!ppEnum)
            return E_POINTER;
        *ppEnum = new CFmtEnum(m_nPos);
        return *ppEnum ? S_OK : E_OUTOFMEMORY;
    }
private:
    LONG m_lRef;
    ULONG m_nPos;
};

STDMETHODIMP CAxView::EnumFormatEtc(DWORD dwDirection, IEnumFORMATETC** ppEnum)
{
    if (!ppEnum)
        return E_POINTER;
    *ppEnum = NULL;
    if (dwDirection != DATADIR_GET)
        return E_NOTIMPL;
    *ppEnum = new CFmtEnum(0);
    return *ppEnum ? S_OK : E_OUTOFMEMORY;
}

// Advise: sinks that want to know when the picture changes (the container's handler refetches it). Kept by OLE's data advise holder.
STDMETHODIMP CAxView::DAdvise(FORMATETC* pfe, DWORD dwAdvf, IAdviseSink* pSink, DWORD* pdwConn)
{
    if (!m_pDataAdvise && FAILED(CreateDataAdviseHolder(&m_pDataAdvise)))
        return E_OUTOFMEMORY;
    return m_pDataAdvise->Advise(static_cast<IDataObject*>(this), pfe, dwAdvf, pSink, pdwConn);
}

STDMETHODIMP CAxView::DUnadvise(DWORD dwConn)
{
    return m_pDataAdvise ? m_pDataAdvise->Unadvise(dwConn) : OLE_E_NOCONNECTION;
}

// DUnadvise and EnumDAdvise: through the data advise holder, as DAdvise.
STDMETHODIMP CAxView::EnumDAdvise(IEnumSTATDATA** ppEnum)
{
    if (ppEnum)
        *ppEnum = NULL;
    return m_pDataAdvise ? m_pDataAdvise->EnumAdvise(ppEnum) : OLE_E_ADVISENOTSUPPORTED;
}

// IProvideClassInfo: lets the container find the event interface from the type library. GetGUID
// returns that interface's IID.
STDMETHODIMP CAxView::GetClassInfo(ITypeInfo** ppInfo)
{
    if (!ppInfo)
        return E_POINTER;
    *ppInfo = NULL;
    ITypeLib* lib = NULL;
    HRESULT hr = AxLoadTypeLib(&lib);
    if (FAILED(hr))
        return hr;
    hr = lib->GetTypeInfoOfGuid(CLSID_View, ppInfo);
    lib->Release();
    return hr;
}

// IProvideClassInfo2: the GUID of the events interface (so a container can connect without reading the type library first).
STDMETHODIMP CAxView::GetGUID(DWORD dwKind, GUID* pGuid)
{
    if (!pGuid)
        return E_POINTER;
    if (dwKind == GUIDKIND_DEFAULT_SOURCE_DISP_IID)
    {
        *pGuid = DIID__DAxCADEvents;
        return S_OK;
    }
    *pGuid = GUID_NULL;
    return E_INVALIDARG;
}

// Not implemented (FindConnectionPoint is used).
STDMETHODIMP CAxView::EnumConnectionPoints(IEnumConnectionPoints** ppEnum)
{
    if (ppEnum)
        *ppEnum = NULL;
    return E_NOTIMPL;
}

// The events interface (or IDispatch) gives the events point, IPropertyNotifySink the notification
// point.
STDMETHODIMP CAxView::FindConnectionPoint(REFIID riid, IConnectionPoint** ppCp)
{
    if (!ppCp)
        return E_POINTER;
    *ppCp = NULL;
    if (SAMEIID(riid, DIID__DAxCADEvents) || SAMEIID(riid, IID_IDispatch))
    {
        *ppCp = &m_cp;
        AddRef();
        return S_OK;
    }
    if (SAMEIID(riid, IID_IPropertyNotifySink))
    {
        *ppCp = &m_cpNotify;
        AddRef();
        return S_OK;
    }
    return CONNECT_E_NOCONNECTION;
}

// ---------------------------------------------------------------------------
// The window
// ---------------------------------------------------------------------------

// Static window procedure: on WM_NCCREATE the object pointer is taken from the creation parameter
// and kept in the window's user data; every other message goes to OnMsg.
LRESULT CALLBACK CAxView::WndProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
    CAxView* self;
    if (uMsg == WM_NCCREATE)
    {
        CREATESTRUCTW* cs = (CREATESTRUCTW*)lParam;
        self = cs ? (CAxView*)cs->lpCreateParams : NULL;
        SetWindowLongPtrW(hWnd, GWLP_USERDATA, (LONG_PTR)self);
        if (self)
            self->m_hWnd = hWnd;
        return DefWindowProcW(hWnd, uMsg, wParam, lParam);
    }
    self = (CAxView*)GetWindowLongPtrW(hWnd, GWLP_USERDATA);
    if (!self)
        return DefWindowProcW(hWnd, uMsg, wParam, lParam);
    return self->OnMsg(hWnd, uMsg, wParam, lParam);
}

// Window messages. Create and destroy start and stop the CAD; size and show messages are passed
// to CadLogic; a double-click toggles the embed; the application messages are the ones CadLogic and
// the MCP event queue post.
LRESULT CAxView::OnMsg(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
    switch (uMsg)
    {
    case WM_CREATE:
        OnCreateWnd();
        return 0;
    case WM_DESTROY:
        StopSim(FALSE);
        OnDestroyWnd();
        break;
    case WM_NCDESTROY:
        SetWindowLongPtrW(hWnd, GWLP_USERDATA, 0);
        m_hWnd = NULL;
        return DefWindowProcW(hWnd, uMsg, wParam, lParam);
    case WM_SIZE:
        Logic().OnSize();
        break;
    case WM_SHOWWINDOW:
        Logic().OnShow(wParam != 0);
        break;
    case WM_WINDOWPOSCHANGED:
        Logic().OnSize();
        break;
    case WM_ERASEBKGND:
        return 1;
    case WM_PAINT:
    {
        PAINTSTRUCT ps;
        HDC hdc = BeginPaint(hWnd, &ps);
        if (hdc)
        {
            RECT rcAll;
            GetClientRect(hWnd, &rcAll);
            if (m_nParts)
                PaintParts(hdc, rcAll); // Parts Images: the CAD area and the lanes
            else if (!PaintPic(hdc, rcAll))
                FillRect(hdc, &ps.rcPaint, (HBRUSH)GetStockObject(BLACK_BRUSH));
        }
        EndPaint(hWnd, &ps);
        return 0;
    }
    case WM_RBUTTONDOWN:
        // The CAD menu opens from the whole surface of the control; where a CAD window covers it, the click goes to that window
        m_nMenuCell = CellAt((short)HIWORD(lParam)); // the cell under the click (-1: no cells), for the first item of the menu
        PostMessageW(m_hWnd, WM_APP_CAD_MENU, 0, 0);
        return 0;
    case WM_LBUTTONDBLCLK:
        if (m_sim.bRun)
        {
            StopSim(TRUE); // a double click stops a simulation instead of toggling the embed
            return 0;
        }
        {
            int nCell = CellAt((short)HIWORD(lParam));
            BOOL bAway = !OwnsCad() && Logic().IsRunning(); // a shared CAD that is in another control: it comes here
            if (bAway || (nCell >= 0 && (nCell != Logic().Cell() || Logic().DockMode() != 0)))
            {
                MoveCadToCell(nCell >= 0 ? nCell : 0); // Parts Images: a double click on a cell takes the CAD there
                return 0;
            }
        }
        Logic().ToggleEmbed();
        return 0;
    case WM_TIMER:
        if (wParam == kHideTimer)
        {
            Logic().OnHideTimer();
            return 0;
        }
        if (wParam == kReleaseTimer)
        {
            KillTimer(m_hWnd, kReleaseTimer);
            Logic().ReclaimForeground();
            return 0;
        }
        if (wParam == kSimTimer)
        {
            SimTick();
            return 0;
        }
        if (wParam == kFileOpenTimer)
        {
            FileOpenTick();
            return 0;
        }
        if (wParam == kSaveTimer)
        {
            SaveCompactTick();
            return 0;
        }
        if (wParam == kStatusTimer)
        {
            KillTimer(m_hWnd, kStatusTimer);
            Say(NULL, FALSE);
            return 0;
        }
        break;
    case WM_APP_CAD_FOCUS:
        Logic().FocusSource();
        return 0;
    case WM_APP_CAD_MENU:
        CadMenu(); // right button down on the top edge strip
        return 0;
    case WM_APP_CAD_STOPSIM:
        StopSim(TRUE); // left button down on the top edge strip (nothing when no simulation runs)
        return 0;
    case WM_LBUTTONDOWN:
        StopSim(TRUE); // a click on the control stops a simulation, as the status bar says
        return 0;
    case WM_APP_GET_EXCEL:
        AskWorkbook();
        return 0;
    case WM_APP_CAD_START:
        StartCadNow(wParam != 0);
        return 0;
    case WM_APP_CAD_CONFIG:
        ShowConfig();
        if (m_hWnd)
            OnCreateWnd(TRUE); // now the CAD is started, with what the Config window saved
        return 0;
    case WM_APP_CAD_READY:
        OnScReady(wParam != 0);
        return 0;
    case WM_APP_CAD_MCPPORT:
        OnScanPort((long)lParam);
        return 0;
    case WM_APP_CAD_EVENT:
        // Allow the next event to post a new wake-up, then deliver everything queued.
        InterlockedExchange(&m_evPosted, 0);
        DrainEvents(true);
        return 0;
    }
    return DefWindowProcW(hWnd, uMsg, wParam, lParam);
}

// Window created. The CAD is started now (unless the CAD is None), with the saved Dir and Port.
void CAxView::OnCreateWnd(BOOL bAfterConfig)
{
    HWND hOwn = Logic().Window();
    if (!Logic().IsRunning() || !hOwn || hOwn == m_hWnd || !IsWindow(hOwn)) // a shared CAD that sits in another control's window stays there: TakeCad moves it
        Logic().SetWindow(m_hWnd);
    if (!m_pBook && !bAfterConfig)
        PostMessageW(m_hWnd, WM_APP_GET_EXCEL, 0, 0); // asks the sheet for its workbook once the window is up
    if (CadLogic::NewCads())
    {
        PostMessageW(m_hWnd, WM_APP_CAD_CONFIG, 0, 0); // The CAD values were not in the registry yet (first time on this computer): the user is taken to the Config window
        return; // and the CAD is started only after it (WM_APP_CAD_CONFIG calls this again)
    }
    if (!m_bAutoStarted && !IsNoneCad())
        PostMessageW(m_hWnd, WM_APP_CAD_START, bAfterConfig ? 1 : 0, 0); // after the Starting event: the sheet may give CadHost
}

// The start of OnCreateWnd, run when the sheet has answered Starting. The first control that gets here starts the CAD, also one with CadHost (its host
// may be on a sheet that has not been shown); the controls that share it and come later find it running.
void CAxView::StartCadNow(BOOL bAfterConfig)
{
    if (m_bAutoStarted || IsNoneCad())
        return;
    if (Logic().IsRunning()) // a shared CAD that another control started (the one whose sheet was shown first): nothing to start here
    {
        m_bAutoStarted = TRUE;
        return;
    }
    {
        m_bAutoStarted = TRUE;
        EnsureCad(); //
        if (Logic().Cad() && !Logic().ResolvedExe() && !Logic().ResolveForCad() && !bAfterConfig) // a workbook opened on another machine: the
            AskProgram();                                                                         // program is elsewhere, so ask for it here
        if (Logic().Cad() && !Logic().ResolvedExe())
            return; // this CAD has no program on this computer (not configured): there is nothing to start
        { wchar_t sayLoad[200]; wsprintfW(sayLoad, L"Loading %s... please wait", CadName(Logic().Cad())); Say(sayLoad, FALSE); }
        // The CAD side may be shared (and made by another control): this control gives it its own share of the cells, its callbacks and its events
        Logic().SetPartsExtra(m_nParts ? PartsExtraPct(m_nParts, m_nPartCount) : 0);
        Logic().SetDockNotify(&CAxView::DockChanged, this);
        Mcp().SetClient(this);
        Logic().SetCell(m_nParts && m_nLastCell > 0 && m_nLastCell <= m_nPartCount ? m_nLastCell : 0); // starts in the cell it was in when saved
        Logic().Start(m_hWnd, m_bPlain ? false : true); // Same as Init() with no arguments: saved Dir and Port
    }
}

// Window destroyed: hide the CAD at once, discard its design (see AXCAD_DISCARD_ON_CLOSE), close
// MCP and then the CAD.
void CAxView::OnDestroyWnd()
{
    KillTimer(m_hWnd, kFileOpenTimer);
    KillTimer(m_hWnd, kSaveTimer);
    m_bWhite = FALSE;
    if (m_pSes->refs > 1) // a CAD that other controls still use: this control only lets go of it
    {
        LeaveSharedSession();
        InterlockedExchange(&m_evOpen, 0);
        DrainEvents(false);
    }
    else if (Logic().IsRunning() && Logic().Cad()) // the program is closed by Mcp2Com's local server, Excel does not wait
    {
        CloseCadAway(Logic().Cad());
        InterlockedExchange(&m_evOpen, 0);
        DrainEvents(false);
    }
    else
    {
        Logic().HideCad();
#if AXCAD_DISCARD_ON_CLOSE
        DiscardDesign();
#endif
        Mcp().Close();
        InterlockedExchange(&m_evOpen, 0);
        DrainEvents(false);
        Logic().CloseCad();
    }
    for (int nI = 1; nI <= MAX_CADS; nI++)
        DropTemp(nI); // the one place that deletes the temp: folders: of every CAD, not only the current one (the documents are closed by now; quietly: what is still open stays)
}

// A workbook on OneDrive or SharePoint reports an https:// path: that is not a folder the CAD can use.
static bool IsUrlPath(const wchar_t* lpcwstrPath)
{
    for (; lpcwstrPath[0] && lpcwstrPath[1] && lpcwstrPath[2]; lpcwstrPath++)
    {
        if (lpcwstrPath[0] == L':' && lpcwstrPath[1] == L'/' && lpcwstrPath[2] == L'/')
            return true;
    }
    return false;
}

// Reads one property of an automation object as an object (e.g. "Parent"). Returns NULL on failure.
static IDispatch* GetObjProp(IDispatch* pObj, const wchar_t* lpcwstrName)
{
    DISPID id;
    LPOLESTR name = (LPOLESTR)lpcwstrName;
    DISPPARAMS dp = { NULL, NULL, 0, 0 };
    VARIANT v;
    IDispatch* pOut = NULL;
    if (!pObj)
        return NULL;
    HRESULT hr = pObj->GetIDsOfNames(IID_NULL, &name, 1, LOCALE_USER_DEFAULT, &id);
    if (FAILED(hr))
        return NULL;
    VariantInit(&v);
    hr = pObj->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &dp, &v, NULL, NULL);
    if (SUCCEEDED(hr))
    {
        if (v.vt == VT_DISPATCH && v.pdispVal)
        {
            pOut = v.pdispVal;
            pOut->AddRef();
        }
        VariantClear(&v);
    }
    return pOut;
}

// The text of a row of the sheet (Part.Class, Part.Name, Assembly.Class, Assembly.Name, Part.1.Name ...): the row is looked for in A1:B1000
// (column A = name, column B = value). Not by Worksheet.Evaluate(name): a defined name that is left over from a renamed row would still answer.
// NULL when there is no sheet, no such row or no text; the caller then does not filter by name.
static BSTR SheetRowText(IDispatch* pSheet, const wchar_t* lpcwstrRow)
{
    DISPID id;
    LPOLESTR rn = (LPOLESTR)L"Range";
    VARIANT arg;
    VARIANT res;
    DISPPARAMS dp;
    BSTR out = NULL;
    IDispatch* pRange = NULL;
    if (!pSheet)
        return NULL;
    VariantInit(&arg);
    VariantInit(&res);
    dp.rgdispidNamedArgs = NULL;
    dp.cNamedArgs = 0;
    dp.cArgs = 1;
    dp.rgvarg = &arg;
    arg.vt = VT_BSTR;
    arg.bstrVal = SysAllocString(L"A1:B1000");
    if (SUCCEEDED(pSheet->GetIDsOfNames(IID_NULL, &rn, 1, LOCALE_USER_DEFAULT, &id)) &&
        SUCCEEDED(pSheet->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD | DISPATCH_PROPERTYGET, &dp, &res, NULL, NULL)) &&
        res.vt == VT_DISPATCH && res.pdispVal)
    {
        pRange = res.pdispVal;
        pRange->AddRef();
    }
    VariantClear(&res);
    VariantClear(&arg);
    if (pRange)
    {
        VARIANT vals;
        VariantInit(&vals);
        if (GetProp(pRange, L"Value", &vals) && (vals.vt & VT_ARRAY) && vals.parray && SafeArrayGetDim(vals.parray) == 2)
        {
            long lLo1, lHi1, lLo2;
            SafeArrayGetLBound(vals.parray, 1, &lLo1);
            SafeArrayGetUBound(vals.parray, 1, &lHi1);
            SafeArrayGetLBound(vals.parray, 2, &lLo2);
            for (long r = lLo1; r <= lHi1 && !out; r++)
            {
                VARIANT a;
                VARIANT b;
                long ix[2];
                VariantInit(&a);
                VariantInit(&b);
                ix[0] = r;
                ix[1] = lLo2;
                SafeArrayGetElement(vals.parray, ix, &a);
                ix[1] = lLo2 + 1;
                SafeArrayGetElement(vals.parray, ix, &b);
                if (a.vt == VT_BSTR && a.bstrVal && lstrcmpiW(a.bstrVal, lpcwstrRow) == 0 && b.vt == VT_BSTR && b.bstrVal && b.bstrVal[0])
                    out = SysAllocString(b.bstrVal);
                VariantClear(&a);
                VariantClear(&b);
            }
        }
        VariantClear(&vals);
        pRange->Release();
    }
    return out;
}

// The text of a row of the sheet that Worksheet gave, else of the sheet the control sits on (the extended control's Parent).
BSTR CAxView::RowText(const wchar_t* lpcwstrRow)
{
    BSTR out = NULL;
    if (m_pSheet)
        out = SheetRowText(m_pSheet, lpcwstrRow);
    if (!out && m_pSite)
    {
        IOleControlSite* pCs = NULL;
        IDispatch* pExt = NULL;
        if (SUCCEEDED(m_pSite->QueryInterface(IID_IOleControlSite, (void**)&pCs)) && pCs)
        {
            if (SUCCEEDED(pCs->GetExtendedControl(&pExt)) && pExt)
            {
                IDispatch* pSheet = GetObjProp(pExt, L"Parent");
                if (pSheet)
                {
                    out = SheetRowText(pSheet, lpcwstrRow);
                    pSheet->Release();
                }
                pExt->Release();
            }
            pCs->Release();
        }
    }
    return out;
}

// The name of a part for the menu: key is the label Part.n; the text of the row <Class>.Part.n (Class = Assembly.Class), else Part.n.Name.
// FALSE when key is not Part.<number> or the sheet has no such row; the menu then shows the label itself.
BOOL CAxView::PartDisplayName(const wchar_t* key, wchar_t* out, int nMax)
{
    BOOL bOk = FALSE;
    BSTR bstrName = NULL;
    BSTR bstrClass;
    wchar_t row[200];
    if (!key || lstrlenW(key) < 6 || lstrlenW(key) > 12 || key[0] != L'P' || key[1] != L'a' || key[2] != L'r' || key[3] != L't' || key[4] != L'.')
        return FALSE;
    for (const wchar_t* p = key + 5; *p; p++)
    {
        if (*p < L'0' || *p > L'9')
            return FALSE;
    }
    bstrClass = RowText(L"Assembly.Class");
    if (bstrClass && lstrlenW(bstrClass) < 100)
    {
        wsprintfW(row, L"%s.%s", bstrClass, key); // <Class>.Part.n
        bstrName = RowText(row);
        if (bstrName && !bstrName[0])
        {
            SysFreeString(bstrName); // an empty text is no name: take Part.n.Name
            bstrName = NULL;
        }
    }
    SysFreeString(bstrClass);
    if (!bstrName)
    {
        wsprintfW(row, L"%s.Name", key); // Part.n.Name
        bstrName = RowText(row);
    }
    if (bstrName && lstrlenW(bstrName) < nMax)
    {
        lstrcpynW(out, bstrName, nMax);
        bOk = TRUE;
    }
    SysFreeString(bstrName);
    return bOk;
}

// A class of ONE part has the rows Part.Class and Part.Name and no Assembly.Class: the part is the whole model.
BOOL CAxView::IsPartClass()
{
    BOOL bRet = FALSE;
    BSTR bstrPart = RowText(L"Part.Class");
    if (bstrPart)
    {
        BSTR bstrAsm = RowText(L"Assembly.Class");
        bRet = (bstrAsm == NULL);
        SysFreeString(bstrAsm);
        SysFreeString(bstrPart);
    }
    return bRet;
}

// The start of the file names of the sheet: the row Part.Filename (Assembly.Filename) when it has a text, else <Part.Class>.<Part.Name> for a
// class of one part (Gear.Gear, Gear.Gear40), else Assembly.Name.
BSTR CAxView::AssemblyName()
{
    BSTR bstrFile = RowText(IsPartClass() ? L"Part.Filename" : L"Assembly.Filename"); // the sheet's own formula for the file name, when it has one
    if (bstrFile)
        return bstrFile;
    if (IsPartClass())
    {
        BSTR bstrClass = RowText(L"Part.Class");
        BSTR bstrName = RowText(L"Part.Name");
        BSTR bstrOut = NULL;
        if (bstrClass && bstrName && lstrlenW(bstrClass) + lstrlenW(bstrName) < 200)
        {
            wchar_t both[256];
            wsprintfW(both, L"%s.%s", bstrClass, bstrName);
            bstrOut = SysAllocString(both);
        }
        SysFreeString(bstrClass);
        SysFreeString(bstrName);
        return bstrOut;
    }
    return RowText(L"Assembly.Name");
}

// TRUE when the bag has exactly one Part.n label and the part is the assembly: the label is hidden (::Part.1), or the sheet is a class of one
// part (Part.Class and Part.Name rows). part gets its label (Part.1).
BOOL CAxView::OnePartLabel(wchar_t* part, int nMax)
{
    int nParts = 0;
    BOOL bHidden = FALSE;
    int nLabels = Bag().Count();
    part[0] = 0;
    for (int nI = 0; nI < nLabels; nI++)
    {
        BSTR bstrKey = Bag().NameAt(nI);
        if (bstrKey)
        {
            const wchar_t* pName = bstrKey[0] == L':' ? bstrKey + 1 : bstrKey;
            if (pName[0] == L'P' && pName[1] == L'a' && pName[2] == L'r' && pName[3] == L't' && pName[4] == L'.')
            {
                nParts++;
                bHidden = bstrKey[0] == L':';
                lstrcpynW(part, pName, nMax);
            }
            SysFreeString(bstrKey);
        }
    }
    if (nParts != 1)
        return FALSE;
    return bHidden || IsPartClass();
}

// Calls a method without arguments on an automation object.
static HRESULT CallMethod0(IDispatch* pObj, const wchar_t* lpcwstrName)
{
    DISPID id;
    LPOLESTR name = (LPOLESTR)lpcwstrName;
    DISPPARAMS dp = { NULL, NULL, 0, 0 };
    HRESULT hr;
    if (!pObj)
        return E_POINTER;
    hr = pObj->GetIDsOfNames(IID_NULL, &name, 1, LOCALE_USER_DEFAULT, &id);
    if (FAILED(hr))
        return hr;
    return pObj->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dp, NULL, NULL, NULL);
}

// The white picture on or off, without a save (SetWhite, IDL id 35): the picture the container keeps of this control is an empty white rectangle while
// m_bWhite is set, and the container is told that the view changed. Save Compressed uses it for its own control; the sheet's code uses it, through
// CadCommon.WhiteAll, for every other control of the workbook (the events WhiteOn and WhiteOff).
void CAxView::SetWhite(BOOL bOn)
{
    if ((bOn != FALSE) == (m_bWhite != FALSE))
        return;
    m_bWhite = bOn ? TRUE : FALSE;
    ViewChanged();
}

// Save Compressed Workbook (the menu item and the method SaveCompressed). Excel stores a picture of every control in the file (xl/media/image1.emf);
// for this control that is the whole bitmap as raw pixels, which makes the file large. So first the control becomes white: Draw (or GetData, for a
// control in another process) gives an empty white rectangle (m_bWhite), the container is told that the view changed (OnViewChange), and the event
// WhiteOn lets the sheet's code do the same for the other controls. A timer (every 100 ms) waits until Draw has been called (m_bDrawn), at most
// 2 seconds, and then SaveCompactTick saves the workbook the control sits in (Workbook.Save; a workbook that was never saved gets Excel's Save As
// dialog) and gives the real picture back (the event WhiteOff).
void CAxView::SaveCompact()
{
    if (m_bWhite || !m_hWnd || !IsWindow(m_hWnd))
        return;
    FireCad(L"WhiteOn", L""); // the sheet's code makes the other controls of the workbook white too (CadCommon.WhiteAll), before this one saves
    m_bWhite = TRUE;
    m_bDrawn = FALSE;
    m_nSaveTicks = 0;
    ViewChanged();
    if (!SetTimer(m_hWnd, kSaveTimer, 100, NULL))
    {
        m_bWhite = FALSE;
        ViewChanged();
    }
}

// The timer of Save Compact: waits for Draw (or 2 seconds), then saves the workbook and shows the picture again.
void CAxView::SaveCompactTick()
{
    IOleControlSite* pCs = NULL;
    IDispatch* pExt = NULL;
    IDispatch* pSheet = NULL;
    IDispatch* pBook = NULL;
    HRESULT hr = E_FAIL;
    m_nSaveTicks++;
    if (!m_bDrawn && m_nSaveTicks < 20)
        return;
    KillTimer(m_hWnd, kSaveTimer);
    if (m_pBook)
        hr = CallMethod0(m_pBook, L"Save"); // the workbook the sheet gave
    if (FAILED(hr) && m_pSite && SUCCEEDED(m_pSite->QueryInterface(IID_IOleControlSite, (void**)&pCs)) && pCs)
    {
        if (SUCCEEDED(pCs->GetExtendedControl(&pExt)) && pExt)
        {
            pSheet = GetObjProp(pExt, L"Parent");
            pBook = GetObjProp(pSheet, L"Parent");
            if (pBook)
                hr = CallMethod0(pBook, L"Save");
        }
        if (pBook)
            pBook->Release();
        if (pSheet)
            pSheet->Release();
        if (pExt)
            pExt->Release();
        pCs->Release();
    }
    m_bWhite = FALSE; // the picture comes back
    ViewChanged();
    FireCad(L"WhiteOff", L""); // and the pictures of the other controls (CadCommon.WhiteAll)
    if (FAILED(hr))
        MessageBoxW(m_hWnd, L"Save Compact: the workbook could not be saved.", L"AxCAD", MB_OK | MB_ICONWARNING);
}

// Folder of the workbook this control sits in, through the container's extended control
// (OLEObject.Parent = worksheet, Worksheet.Parent = workbook, Workbook.Path).
// NULL when the host is not Excel or the workbook has not been saved.
// Workbook.Path of a workbook object (not a URL, not empty), or NULL.
static BSTR BookPath(IDispatch* pBook)
{
    BSTR bstrPath = NULL;
    DISPID id;
    LPOLESTR name = (LPOLESTR)L"Path";
    DISPPARAMS dp = { NULL, NULL, 0, 0 };
    VARIANT v;
    VariantInit(&v);
    HRESULT hrPath = pBook->GetIDsOfNames(IID_NULL, &name, 1, LOCALE_USER_DEFAULT, &id);
    if (SUCCEEDED(hrPath))
        hrPath = pBook->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &dp, &v, NULL, NULL);
    if (SUCCEEDED(hrPath))
    {
        if (v.vt == VT_BSTR && v.bstrVal && v.bstrVal[0] && !IsUrlPath(v.bstrVal))
            bstrPath = SysAllocString(v.bstrVal);
        VariantClear(&v);
    }
    return bstrPath;
}

// The folder of the workbook the control sits in: through the workbook the sheet gave (SetWorkbook), else through the container's site; if neither
// has it, the sheet is told (event Starting) and answers with Worksheet (or SetWorkbook).
BSTR CAxView::WorkbookDir()
{
    BSTR bstrPath = NULL;
    if (m_pBook)
        bstrPath = BookPath(m_pBook);
    if (!bstrPath)
        bstrPath = WorkbookDirSite();
    if (!bstrPath && !m_pBook)
    {
        AskWorkbook();
        if (m_pBook)
            bstrPath = BookPath(m_pBook);
    }
    return bstrPath;
}

// Worksheet = pSheet: keeps the worksheet (pSheet is AddRef'd here, NULL forgets it) and takes the workbook (Worksheet.Parent) and Excel
// (Worksheet.Application) from it. Excel goes to m_pExcel, not to m_pApp: SetApp also decides where Full window goes.
void CAxView::SetSheet(IDispatch* pSheet)
{
    if (m_pSheet)
        m_pSheet->Release();
    m_pSheet = pSheet;
    if (m_pSheet)
        m_pSheet->AddRef();
    if (m_pBook)
    {
        m_pBook->Release();
        m_pBook = NULL;
    }
    if (m_pExcel)
    {
        m_pExcel->Release();
        m_pExcel = NULL;
    }
    if (m_pSheet)
    {
        m_pBook = GetObjProp(m_pSheet, L"Parent");
        m_pExcel = GetObjProp(m_pSheet, L"Application");
    }
}

// Raises OnEvent("Starting", ""): the sheet answers with Worksheet (Set Control.Worksheet = Me). Raised again whenever the workbook is needed and still missing (an early
// event may have come before the sheet listened); m_bExcelAsked only stops it from being raised again from inside its own answer.
void CAxView::AskWorkbook()
{
    if (m_pBook || m_pSheet || m_bExcelAsked)
        return;
    m_bExcelAsked = TRUE;
    FireCad(L"Starting", L"");
    m_bExcelAsked = FALSE;
}

// The folder of the workbook, asked through the container's site when the sheet has not handed the workbook over (SetSheet): IOleControlSite gives the
// control's extended object, whose Parent is the worksheet and its Parent the workbook. NULL when there is none or the workbook has not been saved.
BSTR CAxView::WorkbookDirSite()
{
    BSTR bstrPath = NULL;
    IOleControlSite* pCs = NULL;
    IDispatch* pExt = NULL;
    IDispatch* pSheet = NULL;
    IDispatch* pBook = NULL;
    if (!m_pSite)
    {
        return NULL;
    }
    HRESULT hrQi = m_pSite->QueryInterface(IID_IOleControlSite, (void**)&pCs);
    if (FAILED(hrQi) || !pCs)
    {
        return NULL;
    }
    HRESULT hrExt = pCs->GetExtendedControl(&pExt);
    if (SUCCEEDED(hrExt) && pExt)
    {
        pSheet = GetObjProp(pExt, L"Parent");
        pBook = GetObjProp(pSheet, L"Parent");
        if (pBook)
        {
            bstrPath = BookPath(pBook);
        }
    }
    if (pBook)
        pBook->Release();
    if (pSheet)
        pSheet->Release();
    if (pExt)
        pExt->Release();
    pCs->Release();
    return bstrPath;
}

// TRUE if the text has a character that a file name cannot have (no CRT here, so no wcspbrk).
static BOOL HasPathChar(const wchar_t* lpcwstrName)
{
    const wchar_t* lpcwstrBad = L"\\/:*?\"<>|";
    for (int nI = 0; lpcwstrName[nI]; nI++)
    {
        if (lpcwstrName[nI] < L' ')
            return TRUE;
        for (int nJ = 0; lpcwstrBad[nJ]; nJ++)
            if (lpcwstrName[nI] == lpcwstrBad[nJ])
                return TRUE;
    }
    return FALSE;
}

// SavePath(name): <folder of the workbook>\<CADDir>\<name>.<CADExt> for the current CAD. The CAD folder is created when missing.
HRESULT CAxView::SavePathCall(DISPPARAMS* dp, VARIANT* result, EXCEPINFO* ex)
{
    BSTR bstrName = NULL;
    BSTR bstrBook = NULL;
    wchar_t ext[64];
    wchar_t dir[64];
    wchar_t full[1024];
    int nCad = Logic().Cad();
    int nLen;
    BOOL bBad;
    HRESULT hr;
    if (!dp || dp->cArgs < 1)
        return DISP_E_BADPARAMCOUNT;
    hr = TakeString(&dp->rgvarg[dp->cArgs - 1], &bstrName);
    if (FAILED(hr))
        return hr;
    bBad = !bstrName || !bstrName[0] || lstrlenW(bstrName) > 200 || HasPathChar(bstrName);
    if (bBad)
    {
        SysFreeString(bstrName);
        return InitFail(ex, E_INVALIDARG, L"SavePath: the name is empty or has path characters");
    }
    if (nCad < 1)
    {
        SysFreeString(bstrName);
        return InitFail(ex, E_FAIL, L"SavePath: no CAD is set");
    }
    bstrBook = WorkbookDir();
    if (!bstrBook || lstrlenW(bstrBook) > 500)
    {
        SysFreeString(bstrName);
        SysFreeString(bstrBook);
        return InitFail(ex, E_FAIL, L"SavePath: the workbook has not been saved (no folder)");
    }
    CadLogic::CadExt(nCad, ext, 64);
    CadLogic::CadDir(nCad, dir, 64);
    wsprintfW(full, L"%s\\%s", bstrBook, dir);
    SysFreeString(bstrBook);
    if (!CreateDirectoryW(full, NULL) && GetLastError() != ERROR_ALREADY_EXISTS)
    {
        SysFreeString(bstrName);
        return InitFail(ex, HRESULT_FROM_WIN32(GetLastError()), L"SavePath: could not create the CAD folder");
    }
    nLen = lstrlenW(full);
    wsprintfW(full + nLen, L"\\%s.%s", bstrName, ext);
    SysFreeString(bstrName);
    if (!result)
        return S_OK;
    VariantInit(result);
    result->vt = VT_BSTR;
    result->bstrVal = SysAllocString(full);
    return result->bstrVal ? S_OK : E_OUTOFMEMORY;
}

// TRUE when the text matches "<name>.<stamp><ext>": the file name starts with name and a dot, ends with ext, and what is between
// has no dot (a CAD's backup stamp), so the backups of Hinge.Pin.Cap are not taken for those of Hinge.Pin.
static BOOL IsBackupOf(const wchar_t* lpcwstrFile, const wchar_t* lpcwstrName, const wchar_t* lpcwstrExt)
{
    int nFile = lstrlenW(lpcwstrFile);
    int nName = lstrlenW(lpcwstrName);
    int nExt = lstrlenW(lpcwstrExt);
    if (nFile < nName + 1 + 1 + nExt)
        return FALSE;
    if (CompareStringOrdinal(lpcwstrFile, nName, lpcwstrName, nName, TRUE) != CSTR_EQUAL || lpcwstrFile[nName] != L'.')
        return FALSE;
    if (CompareStringOrdinal(lpcwstrFile + nFile - nExt, nExt, lpcwstrExt, nExt, TRUE) != CSTR_EQUAL)
        return FALSE;
    for (int nI = nName + 1; nI < nFile - nExt; nI++)
        if (lpcwstrFile[nI] == L'.')
            return FALSE;
    return TRUE;
}

// CleanUp(name): name is a part name without extension, or *. What the CAD leaves (registry Temp of the CAD):
// a folder: <workbook folder>\<CADDir>\<Temp>\<name>.<CADExt>, or with * the whole folder;
// an extension (leading dot): <workbook folder>\<CADDir>\<name>.<stamp><Temp>, or with * every file with that extension.
HRESULT CAxView::CleanUpCall(DISPPARAMS* dp, EXCEPINFO* ex)
{
    wchar_t temp[64];
    wchar_t dir[64];
    wchar_t ext[64];
    wchar_t full[1024];
    BSTR bstrName = NULL;
    BSTR bstrBook;
    BOOL bAll;
    int nCad = Logic().Cad();
    int nLen;
    HRESULT hr;
    if (!dp || dp->cArgs < 1)
        return DISP_E_BADPARAMCOUNT;
    hr = TakeString(&dp->rgvarg[dp->cArgs - 1], &bstrName);
    if (FAILED(hr))
        return hr;
    bAll = bstrName && bstrName[0] == L'*' && !bstrName[1];
    if (!bstrName || !bstrName[0] || lstrlenW(bstrName) > 200 || (!bAll && HasPathChar(bstrName)))
    {
        SysFreeString(bstrName);
        return InitFail(ex, E_INVALIDARG, L"CleanUp: the name is empty or has path characters");
    }
    CadLogic::CadTemp(nCad, temp, 64);
    if (!temp[0])
    {
        SysFreeString(bstrName);
        return S_OK; // this CAD leaves nothing
    }
    if (HasPathChar(temp[0] == L'.' ? temp + 1 : temp) || (temp[0] == L'.' && !temp[1]))
    {
        SysFreeString(bstrName);
        return InitFail(ex, E_INVALIDARG, L"CleanUp: the registry value Temp is not a folder name or an extension");
    }
    bstrBook = WorkbookDir();
    if (!bstrBook || lstrlenW(bstrBook) > 500)
    {
        SysFreeString(bstrName);
        SysFreeString(bstrBook);
        return InitFail(ex, E_FAIL, L"CleanUp: the workbook has not been saved (no folder)");
    }
    CadLogic::CadDir(nCad, dir, 64);
    CadLogic::CadExt(nCad, ext, 64);
    if (temp[0] == L'.')
    {
        // backup files next to the files of the CAD
        WIN32_FIND_DATAW fd;
        HANDLE hFind;
        wsprintfW(full, L"%s\\%s\\*%s", bstrBook, dir, temp);
        hFind = FindFirstFileW(full, &fd);
        if (hFind != INVALID_HANDLE_VALUE)
        {
            do
            {
                if (!(fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) && (bAll || IsBackupOf(fd.cFileName, bstrName, temp)))
                {
                    wsprintfW(full, L"%s\\%s\\%s", bstrBook, dir, fd.cFileName);
                    DeleteFileW(full);
                }
            } while (FindNextFileW(hFind, &fd));
            FindClose(hFind);
        }
    }
    else if (bAll)
    {
        SHFILEOPSTRUCTW op;
        wsprintfW(full, L"%s\\%s\\%s", bstrBook, dir, temp);
        if (GetFileAttributesW(full) != INVALID_FILE_ATTRIBUTES)
        {
            nLen = lstrlenW(full);
            full[nLen + 1] = 0; // SHFileOperation wants a double-null list
            ZeroMemory(&op, sizeof(op));
            op.wFunc = FO_DELETE;
            op.pFrom = full;
            op.fFlags = FOF_NOCONFIRMATION | FOF_SILENT | FOF_NOERRORUI;
            if (SHFileOperationW(&op) != 0 || op.fAnyOperationsAborted)
                hr = E_FAIL;
        }
    }
    else
    {
        wsprintfW(full, L"%s\\%s\\%s\\%s.%s", bstrBook, dir, temp, bstrName, ext);
        DeleteFileW(full);
        wsprintfW(full, L"%s\\%s\\%s", bstrBook, dir, temp);
        RemoveDirectoryW(full); // only succeeds when it is empty
    }
    SysFreeString(bstrBook);
    SysFreeString(bstrName);
    if (FAILED(hr))
        return InitFail(ex, hr, L"CleanUp: the folder could not be deleted");
    return S_OK;
}

// Deletes the temp: folder of the CAD (next to its files) when it has one: the CAD keeps copies of its open documents there. Called when the CAD has
// just closed its documents. Quiet: what is still locked stays, nothing is reported.
void CAxView::DropTemp(int nCad)
{
    wchar_t temp[64];
    wchar_t dir[64];
    wchar_t full[1024];
    SHFILEOPSTRUCTW op;
    BSTR bstrBook;
    if (nCad == 0)
        nCad = Logic().Cad();
    if (nCad < 1 || nCad > MAX_CADS)
        return;
    CadLogic::CadTemp(nCad, temp, 64);
    if (!temp[0] || temp[0] == L'.' || HasPathChar(temp))
        return; // nothing, or an extension of backup files (CleanUp deletes those)
    bstrBook = WorkbookDir();
    if (!bstrBook)
        return;
    if (lstrlenW(bstrBook) <= 500)
    {
        CadLogic::CadDir(nCad, dir, 64);
        wsprintfW(full, L"%s\\%s\\%s", bstrBook, dir, temp);
        if (GetFileAttributesW(full) != INVALID_FILE_ATTRIBUTES)
        {
            full[lstrlenW(full) + 1] = 0; // SHFileOperation wants a double-null list
            ZeroMemory(&op, sizeof(op));
            op.wFunc = FO_DELETE;
            op.pFrom = full;
            op.fFlags = FOF_NOCONFIRMATION | FOF_SILENT | FOF_NOERRORUI;
            SHFileOperationW(&op);
        }
    }
    SysFreeString(bstrBook);
}

// The CAD is up. Reports Ready (or Restarted), connects Mcp2Com to it (Connecting, then
// Connected, or ConnectFailed with the HRESULT).
void CAxView::OnScReady(bool bRestart)
{
    if (!Logic().OnReady(bRestart))
        return;
    Logic().DropClipPicture(); // the new program covers the area now
    VARIANT port;
    VariantInit(&port);
    port.vt = VT_I4;
    port.lVal = m_bPlain ? 0 : Logic().Port(); // a CAD without a port: Ready carries 0
    // The CAD's window is up and embedded. "Restarted" means the CAD was
    // started again after it had closed; "Ready" is the normal first start.
    ReportMcp(bRestart ? L"Restarted" : L"Ready", &port);
    if (CadLogic::PortScan(Logic().Cad()))
    {
        wchar_t sayScan[200];
        wsprintfW(sayScan, L"%s is up - waiting for its MCP port... please wait", CadName(Logic().Cad()));
        Say(sayScan, FALSE);
        return; // the window is embedded; its MCP port comes later (WM_APP_CAD_MCPPORT, OnScanPort)
    }
    {
        wchar_t sayUp[200];
        wsprintfW(sayUp, L"%s is up - connecting MCP... please wait", CadName(Logic().Cad()));
        Say(sayUp, FALSE);
    }
    ReportMcp(L"Connecting", &port);
    // The folder of the workbook that hosts this control: the CAD's MCP may write files there.
    BSTR bstrDir = WorkbookDir();
    wchar_t srv[128];
    BSTR bstrMcpCmd = McpCommandText(Logic().Cad(), Logic().Port(), bstrDir); // the ::McpCommand text of the CAD
    HRESULT hr = bstrMcpCmd ? Mcp().Connect(McpClass(Logic().Cad(), srv, 128), this, &CAxView::McpEvent, bstrMcpCmd) : HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    SysFreeString(bstrMcpCmd);
    SysFreeString(bstrDir);
    if (SUCCEEDED(hr))
    {
        wchar_t sayOk[200];
        wsprintfW(sayOk, L"%s ready (MCP connected)", CadName(Logic().Cad()));
        Say(sayOk, TRUE);
        ReportMcp(L"Connected", &port);
        FileOpenAfterConnect(); // the FileOpen label opens the last assembly after every MCP connect, also after a restart
    }
    else
    {
        wchar_t sayBad[200];
        wsprintfW(sayBad, L"%s: the MCP connection failed (error 0x%08X)", CadName(Logic().Cad()), (unsigned int)hr);
        Say(sayBad, TRUE);
        VARIANT fail;
        VariantInit(&fail);
        fail.vt = VT_I4;
        fail.lVal = (LONG)hr;
        ReportMcp(L"ConnectFailed", &fail);
    }
}

// A port that the CAD process listens on. It is tried as the MCP server (http://127.0.0.1:<port>/mcp); a port that is
// not an MCP server fails to connect and is skipped silently (the CAD may have others, for instance a debugging port).
void CAxView::OnScanPort(long lPort)
{
    BSTR url;
    if (!CadLogic::PortScan(Logic().Cad()) || !Logic().IsRunning() || Logic().McpIsDone() || lPort <= 0 || lPort > 65535)
        return;
    url = McpCommandText(Logic().Cad(), lPort, NULL); // the ::McpCommand text of the CAD, with its port
    if (!url)
        return;
    // The CAD's HTTP calls must not run on Excel's UI thread (it stalls while the CAD's window is embedded in Excel's): the registry value
    // McpServer of the CAD names the Mcp2Com class (registered as the local server of this bitness, so the request is made in its own process).
    wchar_t srv[128];
    HRESULT hrUrl = Mcp().Connect(McpClass(Logic().Cad(), srv, 128), this, &CAxView::McpEvent, url);
    SysFreeString(url);
    if (FAILED(hrUrl))
        return;
    m_lScanPort = lPort;
    Logic().McpPortDone();
    VARIANT port;
    VariantInit(&port);
    port.vt = VT_I4;
    port.lVal = lPort;
    {
        wchar_t sayOkScan[200];
        wsprintfW(sayOkScan, L"%s ready (MCP connected)", CadName(Logic().Cad()));
        Say(sayOkScan, TRUE);
    }
    ReportMcp(L"Connected", &port);
    FileOpenAfterConnect(); // FileOpen follows when the CAD has its own document
}

// the step before the program is asked to close, so that it has nothing unsaved and shows no "save changes?" prompt: the tool
// call of the ::Discard text of the CAD. nCad is the CAD of the running program; 0 means the current one.
void CAxView::DiscardDesign(int nCad)
{
    IDispatch* reply = NULL;
    wchar_t* lpwszTool;
    wchar_t* lpwszArgs;
    if (nCad == 0)
        nCad = Logic().Cad();
    // The ::Discard text of the CAD (its CAD actions): {"tool":"name","args":{...}}. Does nothing when the CAD has none, or when MCP is
    // not connected (CallTool then fails at once).
    if (!ToolCallText(nCad, L":Discard", &lpwszTool, &lpwszArgs))
        return;
    if (SUCCEEDED(Mcp().CallTool(lpwszTool, lpwszArgs, &reply, NULL)) && reply)
        reply->Release();
    delete[] lpwszTool;
    delete[] lpwszArgs;
}

// Raises OnEvent(name, payload) unless events are frozen.
void CAxView::ReportMcp(const wchar_t* lpcwstrName, VARIANT* payload)
{
    if (m_nFreeze != 0)
        return;
    BSTR text = SysAllocString(lpcwstrName);
    if (!text)
        return;
    m_cp.FireMcpEvent(text, payload);
    SysFreeString(text);
}

// Full window turned on or off (mode 1 or 0): notifies the container and raises the event DockChanged(mode). Not saved, so the
// control is not marked dirty.
void CAxView::DockChanged(void* ctx, long lMode)
{
    VARIANT v;
    VariantInit(&v);
    v.vt = VT_I4;
    v.lVal = lMode;
    static_cast<CAxView*>(ctx)->m_cpNotify.FireChanged(5);
    static_cast<CAxView*>(ctx)->ReportMcp(L"DockChanged", &v);
}

// Mcp2Com notification. On the UI thread it is raised at once, from any other thread it is queued.
void CAxView::McpEvent(void* ctx, BSTR name, VARIANT* payload)
{
    CAxView* self = static_cast<CAxView*>(ctx);
    if (!self)
        return; // a shared CAD that no control holds now
    if (GetCurrentThreadId() == self->m_dwUiThread)
    {
        if (self->m_nFreeze == 0)
            self->m_cp.FireMcpEvent(name, payload);
        return;
    }
    self->QueueEvent(name, payload);
}

// Copies the event into the queue and posts one WM_APP_CAD_EVENT (at most one is outstanding).
void CAxView::QueueEvent(BSTR name, VARIANT* payload)
{
    if (!m_evOpen)
        return;
    PendingEvent* ev = new PendingEvent;
    if (!ev)
        return;
    ev->name = name ? SysAllocString(name) : NULL;
    VariantInit(&ev->payload);
    // A payload that is an object is only AddRef'd, not marshaled to the UI thread.
    if (payload && FAILED(VariantCopyInd(&ev->payload, payload)))
        VariantInit(&ev->payload);
    ev->next = NULL;
    EnterCriticalSection(&m_evLock);
    if (m_evTail)
        m_evTail->next = ev;
    else
        m_evHead = ev;
    m_evTail = ev;
    LeaveCriticalSection(&m_evLock);
    if (InterlockedExchange(&m_evPosted, 1) == 0)
    {
        HWND hPost = m_hWnd ? m_hWnd : m_hAux; // standalone: the frame thread raises the event
        if (!hPost || !PostMessageW(hPost, WM_APP_CAD_EVENT, 0, 0))
            InterlockedExchange(&m_evPosted, 0);
    }
}

// Empties the queue, raising each event when bFire is set, otherwise just freeing them.
void CAxView::DrainEvents(bool bFire)
{
    for (;;)
    {
        EnterCriticalSection(&m_evLock);
        PendingEvent* ev = m_evHead;
        if (ev)
        {
            m_evHead = ev->next;
            if (!m_evHead)
                m_evTail = NULL;
        }
        LeaveCriticalSection(&m_evLock);
        if (!ev)
            break;
        if (bFire && m_nFreeze == 0)
            m_cp.FireMcpEvent(ev->name, &ev->payload);
        SysFreeString(ev->name);
        VariantClear(&ev->payload);
        delete ev;
    }
}

// ---------------------------------------------------------------------------
// Standalone mode (no container). See the declarations in AxCAD.h.
// ---------------------------------------------------------------------------

// Init without a container, synchronous: returns when the CAD is up and MCP is
// connected, or with an error. Called again after the CAD was closed it starts it anew.
//  1. First call: start the frame thread and wait until its window exists.
//  2. CadLogic::Start runs on this (the caller's) thread, because the free-port request creates a
//     COM object that must live in the caller's apartment.
//  3. The frame thread gets the "the CAD is ready" message and sets m_hAuxReady.
//  4. Back on this thread: connect Mcp2Com, so CallTool and its replies stay in this apartment.
HRESULT CAxView::InitStandalone(EXCEPINFO* ex)
{
    const DWORD dwWaitMs = (DWORD)CadLogic::WaitSeconds(Logic().Cad(), L"start-wait", 60) * 1000; // ::WaitDelays, 60 s when not there
    HRESULT hr;
    if (!m_hAuxThread)
    {
        m_hAuxUp = CreateEventW(NULL, TRUE, FALSE, NULL);
        m_hAuxReady = CreateEventW(NULL, TRUE, FALSE, NULL);
        if (!m_hAuxUp || !m_hAuxReady)
            return InitFail(ex, E_OUTOFMEMORY, L"Init: could not create the events");
        m_hAuxThread = CreateThread(NULL, 0, AuxThunk, this, 0, NULL);
        if (!m_hAuxThread)
            return InitFail(ex, HRESULT_FROM_WIN32(GetLastError()), L"Init: could not start the frame thread");
        WaitForSingleObject(m_hAuxUp, 10000);
        if (!m_hAux)
        {
            WaitForSingleObject(m_hAuxThread, 5000);
            CloseHandle(m_hAuxThread);
            m_hAuxThread = NULL;
            return InitFail(ex, E_FAIL, L"Init: the frame window could not be created");
        }
        Logic().SetOwnHost(TRUE);
        Logic().SetWindow(m_hAux);
    }
    else
        SendMessageW(m_hAux, WM_APP_AUX_DETACH, 0, 0); // a previous CAD that ended
    ResetEvent(m_hAuxReady);
    InterlockedExchange(&m_bScClosed, 0);
    if (!Logic().ResolvedExe())
        return InitFail(ex, E_FAIL, L"Init: program not found (set Dir to its folder or the full path of the .exe)"); //
    { wchar_t sayLoad[200]; wsprintfW(sayLoad, L"Loading %s... please wait", CadName(Logic().Cad())); Say(sayLoad, FALSE); }
    hr = Logic().Start(m_hAux, m_bPlain ? false : true); //
    if (FAILED(hr))
        return InitFail(ex, hr, L"Init: no free port, or the program could not be started");
    if (WaitForSingleObject(m_hAuxReady, dwWaitMs) != WAIT_OBJECT_0)
        return InitFail(ex, HRESULT_FROM_WIN32(ERROR_TIMEOUT), L"Init: timed out waiting for the program to start"); //
    if (m_bScClosed)
        return InitFail(ex, E_FAIL, L"Init: the program closed while starting"); //
    if (CadLogic::PortScan(Logic().Cad()))
        return hr; // MCP is not connected yet (its port is scanned for)
    wchar_t srv[128];
    BSTR bstrMcpCmd = McpCommandText(Logic().Cad(), Logic().Port(), NULL); // the ::McpCommand text of the CAD
    if (!bstrMcpCmd)
        return InitFail(ex, HRESULT_FROM_WIN32(ERROR_NOT_FOUND), L"Init: this CAD has no ::McpCommand text (its action file <CAD name>.ini is in the folder of the control)");
    hr = Mcp().Connect(McpClass(Logic().Cad(), srv, 128), this, &CAxView::McpEvent, bstrMcpCmd);
    SysFreeString(bstrMcpCmd);
    return FAILED(hr) ? InitFail(ex, hr, L"Init: connecting Mcp2Com failed") : hr;
}

// Release in standalone mode: hide the CAD, discard its design, close MCP, then let the frame
// thread close the CAD and its window (they belong to that thread) and wait for it to end.
void CAxView::StopStandalone()
{
    Logic().HideCad();
#if AXCAD_DISCARD_ON_CLOSE
    DiscardDesign();
#endif
    Mcp().Close();
    InterlockedExchange(&m_evOpen, 0);
    if (m_hAux)
        SendMessageW(m_hAux, WM_APP_AUX_QUIT, 0, 0);
    WaitForSingleObject(m_hAuxThread, 20000);
    CloseHandle(m_hAuxThread);
    m_hAuxThread = NULL;
    m_hAux = NULL;
    CloseHandle(m_hAuxUp);
    CloseHandle(m_hAuxReady);
    m_hAuxUp = NULL;
    m_hAuxReady = NULL;
    DrainEvents(false);
}

// Start routine of the frame thread: calls AuxRun.
DWORD WINAPI CAxView::AuxThunk(void* pParam)
{
    return static_cast<CAxView*>(pParam)->AuxRun();
}

// The frame thread: creates the (hidden) frame window and runs a message loop until the window is
// destroyed. The frame is shown only while the CAD is in Full window (Dock 1).
DWORD CAxView::AuxRun()
{
    WNDCLASSW wc;
    HINSTANCE hInst = (HINSTANCE)&__ImageBase;
    HWND hWnd = NULL;
    CoInitializeEx(NULL, COINIT_APARTMENTTHREADED);
    BOOL bClass = ::GetClassInfoW(hInst, kAuxWndClass, &wc);
    if (!bClass)
    {
        memset(&wc, 0, sizeof(wc));
        wc.lpfnWndProc = &CAxView::AuxProc;
        wc.hInstance = hInst;
        wc.hCursor = LoadCursorW(NULL, IDC_ARROW);
        wc.hbrBackground = (HBRUSH)GetStockObject(BLACK_BRUSH);
        wc.lpszClassName = kAuxWndClass;
        bClass = RegisterClassW(&wc) != 0;
    }
    if (bClass)
        hWnd = CreateWindowExW(0, kAuxWndClass, CadName(Logic().Cad()), WS_OVERLAPPEDWINDOW, //
            CW_USEDEFAULT, CW_USEDEFAULT, 1024, 768, NULL, NULL, hInst, this);
    m_hAux = hWnd;
    SetEvent(m_hAuxUp);
    if (hWnd)
    {
        MSG msg;
        while (GetMessageW(&msg, NULL, 0, 0) > 0)
        {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
    CoUninitialize();
    return 0;
}

// Window procedure of the frame window: keeps the control in the window's user data and passes the messages to AuxMsg.
LRESULT CALLBACK CAxView::AuxProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
    CAxView* self;
    if (uMsg == WM_NCCREATE)
    {
        CREATESTRUCTW* cs = (CREATESTRUCTW*)lParam;
        SetWindowLongPtrW(hWnd, GWLP_USERDATA, (LONG_PTR)(cs ? cs->lpCreateParams : NULL));
        return DefWindowProcW(hWnd, uMsg, wParam, lParam);
    }
    self = (CAxView*)GetWindowLongPtrW(hWnd, GWLP_USERDATA);
    if (!self)
        return DefWindowProcW(hWnd, uMsg, wParam, lParam);
    return self->AuxMsg(hWnd, uMsg, wParam, lParam);
}

// Messages of the frame window, all on the frame thread.
LRESULT CAxView::AuxMsg(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
    switch (uMsg)
    {
    case WM_SIZE:
    case WM_MOVE: // the edge strip is a separate window and has to follow the frame
        Logic().OnSize();
        break;
    case WM_TIMER:
        Logic().OnPollTimer((UINT_PTR)wParam); // Full window in an application: keeps the layout current
        return 0;
    case WM_APP_CAD_EDGE:
        Logic().ToggleEmbed(); // double-click on the top edge, Full window in an application
        return 0;
    case WM_CLOSE:
        // The user closed the frame: the CAD goes back to running on its own (Dock 0).
        Logic().SetHostDock(0, TRUE);
        return 0;
    case WM_APP_CAD_READY:
        Logic().OnReady(wParam != 0);
        SetEvent(m_hAuxReady);
        return 0;
    case WM_APP_CAD_CLOSED:
        InterlockedExchange(&m_bScClosed, 1);
        SetEvent(m_hAuxReady); // also ends an Init that was still waiting
        {
            VARIANT v;
            VariantInit(&v);
            Say(L"The CAD program was closed", TRUE);
            ReportMcp(L"Closed", &v);
        }
        return 0;
    case WM_APP_CAD_FOCUS:
        Logic().FocusSource();
        return 0;
    case WM_APP_CAD_EVENT:
        InterlockedExchange(&m_evPosted, 0);
        DrainEvents(true);
        return 0;
    case WM_APP_AUX_DOCK:
        return Logic().SetHostDock((long)wParam, FALSE) ? 1 : 0;
    case WM_APP_AUX_DETACH:
        Logic().DetachHost();
        return 0;
    case WM_APP_AUX_QUIT:
        Logic().CloseCad();
        DestroyWindow(hWnd);
        return 0;
    case WM_DESTROY:
        SetWindowLongPtrW(hWnd, GWLP_USERDATA, 0);
        PostQuitMessage(0);
        break;
    }
    return DefWindowProcW(hWnd, uMsg, wParam, lParam);
}
