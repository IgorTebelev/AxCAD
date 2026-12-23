//==============================================================================
//  File         AxCADLogic.cpp
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      CadLogic: starting the CAD, embedding its window, Full window
//
//  Description  What this file does, in order of use:
//                 1. Find the CAD's program: a Dir set by a script, the Path of the CAD under the control's
//                   CLSID key, then the Dir saved in the workbook (ResolvedExe).
//                 2. Take a free TCP port from Mcp2Com (ClaimPort, through a callback), start
//                   "the CAD's program --control <port>" and watch it on a worker thread (Start,
//                   WorkerRun).
//                 3. When the CAD's window exists and the port is listening, tell the control
//                   (WM_APP_CAD_READY). The control then embeds the window (OnReady, ToggleEmbed)
//                   and connects Mcp2Com to the port.
//                 4. Embedding: the window sits in a clip window that is a child of the control
//                   (mode 0) or, in Full window (mode 1), of the sheet window EXCEL7. FitEmbed
//                   keeps it sized to the control or to the sheet area above the tab bar. A thin
//                   transparent strip on top of the control receives the double-click that
//                   switches between the two.
//                 5. Keyboard focus: a low-level mouse hook gives the CAD the focus when it is
//                   clicked, because it is a window of another process inside Excel's window tree.
//
//  Used by      AxCAD.cpp
//  Depends on   AxCADLogic.h; iphlpapi (TCP table), comctl32 (window subclassing)
//  Threading    UI thread, except WorkerRun, which only reads process and window state and posts a
//               message.
//  Notes        Port range: the lines port-min: and port-max: of ::Settings in the action file of the CAD;
//               the defaults are 27910 .. 27941. No Winsock: "is the port listening?" is answered
//               from the system's TCP table.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
#include <winsock2.h> // headers only (iphlpapi needs their types); no Winsock call, no ws2_32.lib
#include <ws2tcpip.h>
#include <windows.h>
#include <iphlpapi.h>
#include <commctrl.h>
#include <shlobj.h> // the Desktop folder and its shortcuts (IShellLink)
#include <shobjidl.h>
#include "AxCADLogic.h"

// Libraries the code needs: window subclassing and the TCP table.
#pragma comment(lib, "comctl32.lib")
#pragma comment(lib, "iphlpapi.lib")
#pragma comment(lib, "shell32.lib")
#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "uuid.lib")

// Default port range: 32 ports starting at 27878.
static const long lPortBase = 27910; // FC: SolidCraft's control starts at 27878; its 32 ports end at 27909
static const long lPortCount = 32; // default width of the port range

// Small string helpers (no CRT): length, number to text, heap copy (delete[] it).
static int WLen(const wchar_t* lpcwstrStr)
{
    int nLen = 0;
    if (!lpcwstrStr)
        return 0;
    while (lpcwstrStr[nLen])
        nLen++;
    return nLen;
}

// An unsigned number as decimal text (no CRT, so no itow).
static void UToW(DWORD dwValue, wchar_t* lpwszDst)
{
    wchar_t tmp[16];
    int nI = 0;
    if (dwValue == 0)
        tmp[nI++] = L'0';
    while (dwValue)
    {
        tmp[nI++] = (wchar_t)(L'0' + (dwValue % 10));
        dwValue /= 10;
    }
    int nJ = 0;
    while (nI > 0)
        lpwszDst[nJ++] = tmp[--nI];
    lpwszDst[nJ] = 0;
}

// A copy of the text made with new[] (NULL stays NULL); the caller delete[]s it.
static wchar_t* Dup(const wchar_t* lpcwstrStr)
{
    if (!lpcwstrStr)
        return NULL;
    int nLen = WLen(lpcwstrStr);
    wchar_t* lpwszCopy = new wchar_t[nLen + 1];
    for (int nI = 0; nI <= nLen; nI++)
        lpwszCopy[nI] = lpcwstrStr[nI];
    return lpwszCopy;
}

// True while the process with that id is still running.
static BOOL PidAlive(DWORD dwPid)
{
    if (!dwPid)
        return FALSE;
    HANDLE hProcess = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, dwPid);
    if (!hProcess)
        return FALSE;
    DWORD dwCode = 0;
    BOOL bOk = GetExitCodeProcess(hProcess, &dwCode);
    CloseHandle(hProcess);
    return bOk && dwCode == STILL_ACTIVE;
}

// how the main window of a CAD is recognized. The values come from the registry (CAD\<name>\WindowClass, WindowStyle,
// WindowTitle, WindowTop) each time a window is looked for, so a change there takes effect without a rebuild; the defaults are
// used for a value that is not there. LoadWinRule is below, with the other registry readers.
struct WinRule
{
    wchar_t cls[96];   // the class name; * and ? match any run and any one character (Qt has the version in it: Qt683QWindowIcon)
    wchar_t title[96]; // text the window title must contain (any case); empty = not checked
    DWORD dwStyle;     // style bits the window must have; 0 = not checked
    BOOL bTop;         // visible and without an owner (leaves out splash and tool windows)
};
static void LoadWinRule(int nCad, WinRule* pRule);

// Wildcard match of a class name: * = any run (also empty), ? = any one character. Case-sensitive, like window classes.
static BOOL WildMatch(const wchar_t* lpcwstrPat, const wchar_t* lpcwstrText)
{
    while (*lpcwstrPat)
    {
        if (*lpcwstrPat == L'*')
        {
            while (*lpcwstrPat == L'*')
                lpcwstrPat++;
            if (!*lpcwstrPat)
                return TRUE;
            for (; *lpcwstrText; lpcwstrText++)
                if (WildMatch(lpcwstrPat, lpcwstrText))
                    return TRUE;
            return FALSE;
        }
        if (!*lpcwstrText || (*lpcwstrPat != L'?' && *lpcwstrPat != *lpcwstrText))
            return FALSE;
        lpcwstrPat++;
        lpcwstrText++;
    }
    return !*lpcwstrText;
}

// One character in capitals (CharUpperW with a character instead of a pointer, as documented).
static wchar_t UpChar(wchar_t c)
{
    return (wchar_t)(DWORD_PTR)CharUpperW((LPWSTR)(DWORD_PTR)c);
}

// Does this window fit the rule of the CAD?
static BOOL WinMatch(HWND hWnd, const wchar_t* lpcwstrClass, const WinRule* pRule)
{
    if (!pRule->cls[0] || !WildMatch(pRule->cls, lpcwstrClass))
        return FALSE;
    if (pRule->bTop && (!IsWindowVisible(hWnd) || GetWindow(hWnd, GW_OWNER)))
        return FALSE;
    if (pRule->dwStyle && ((DWORD)GetWindowLongW(hWnd, GWL_STYLE) & pRule->dwStyle) != pRule->dwStyle)
        return FALSE;
    if (pRule->title[0])
    {
        wchar_t title[256];
        int nName = WLen(pRule->title);
        title[0] = 0;
        GetWindowTextW(hWnd, title, 256);
        for (int nI = 0; title[nI]; nI++)
        {
            int nK = 0;
            while (nK < nName && title[nI + nK] && UpChar(title[nI + nK]) == UpChar(pRule->title[nK]))
                nK++;
            if (nK == nName)
                return TRUE;
        }
        return FALSE;
    }
    return TRUE;
}

// Search state for WindowForPid: a window that the window rule of the CAD matches is preferred; failing that, the first visible, unowned, non-tool window.
struct FindCtx
{
    WinRule rule; // how the main window of the CAD looks
    DWORD dwPid;
    HWND hWndPrefer;
    HWND hWndAny;
};

// Looks for the CAD's main window among a window's children (windows of the process that the window rule matches).
static BOOL CALLBACK EnumChildTask(HWND hWnd, LPARAM lp)
{
    FindCtx* ctx = (FindCtx*)lp;
    DWORD dwPid = 0;
    wchar_t cls[64];
    if (ctx->hWndPrefer)
        return FALSE;
    GetWindowThreadProcessId(hWnd, &dwPid);
    if (dwPid == ctx->dwPid)
    {
        cls[0] = 0;
        GetClassNameW(hWnd, cls, 64);
        if (WinMatch(hWnd, cls, &ctx->rule)) // the rule of the CAD
        {
            ctx->hWndPrefer = hWnd;
            return FALSE;
        }
    }
    EnumChildWindows(hWnd, EnumChildTask, lp);
    return ctx->hWndPrefer ? FALSE : TRUE;
}

// Top-level window enumeration for WindowForPid.
static BOOL CALLBACK EnumTask(HWND hWnd, LPARAM lp)
{
    FindCtx* ctx = (FindCtx*)lp;
    DWORD dwPid = 0;
    wchar_t cls[64];
    if (ctx->hWndPrefer)
        return FALSE;
    GetWindowThreadProcessId(hWnd, &dwPid);
    if (dwPid != ctx->dwPid)
    {
        EnumChildWindows(hWnd, EnumChildTask, lp);
        return ctx->hWndPrefer ? FALSE : TRUE;
    }
    cls[0] = 0;
    GetClassNameW(hWnd, cls, 64);
    if (WinMatch(hWnd, cls, &ctx->rule)) // the rule of the CAD
    {
        ctx->hWndPrefer = hWnd;
        return FALSE;
    }
    if (!IsWindowVisible(hWnd))
        return TRUE;
    if (GetWindow(hWnd, GW_OWNER))
        return TRUE;
    if (GetWindowLongW(hWnd, GWL_EXSTYLE) & WS_EX_TOOLWINDOW)
        return TRUE;
    if (!ctx->hWndAny)
        ctx->hWndAny = hWnd;
    return TRUE;
}

// The main window of a process: the window of the CAD's window class (the one its window rule matches) if there is
// one, otherwise the first top-level candidate. With bStrict only the class match counts: a program
// started without a control port must not be taken for ready on any other window.
static HWND WindowForPid(DWORD dwPid, BOOL bStrict, int nCad) // nCad picks the window rule
{
    FindCtx ctx;
    LoadWinRule(nCad, &ctx.rule);
    ctx.dwPid = dwPid;
    ctx.hWndPrefer = NULL;
    ctx.hWndAny = NULL;
    EnumWindows(EnumTask, (LPARAM)&ctx);
    if (ctx.hWndPrefer)
        return ctx.hWndPrefer;
    return bStrict ? NULL : ctx.hWndAny; //
}

// The TCP table stores the port in network byte order in the low 16 bits.
static long HostPort(DWORD dwPort)
{
    return (long)(((dwPort & 0xFF) << 8) | ((dwPort >> 8) & 0xFF));
}

// The table of listening TCP sockets for one address family (AF_INET or AF_INET6), or NULL. Caller delete[]s it.
static BYTE* ListenTable(ULONG ulFamily)
{
    BYTE* pTable = NULL;
    DWORD dwBytes = 0;
    for (int nTry = 0; nTry < 4; nTry++)
    {
        DWORD dwRc = GetExtendedTcpTable(pTable, &dwBytes, FALSE, ulFamily, TCP_TABLE_OWNER_PID_LISTENER, 0);
        if (dwRc == NO_ERROR)
            return pTable;
        delete[] pTable;
        pTable = NULL;
        if (dwRc != ERROR_INSUFFICIENT_BUFFER)
            return NULL;
        pTable = new BYTE[dwBytes];
    }
    delete[] pTable;
    return NULL;
}

// Is something listening on this port? Read from the system's TCP table, so no Winsock and no WSAStartup.
static BOOL TcpOpen(long lPort)
{
    BOOL bOk = FALSE;
    if (lPort <= 0 || lPort > 65535)
        return FALSE;
    BYTE* p4 = ListenTable(AF_INET);
    if (p4)
    {
        MIB_TCPTABLE_OWNER_PID* t = (MIB_TCPTABLE_OWNER_PID*)p4;
        for (DWORD dwI = 0; dwI < t->dwNumEntries && !bOk; dwI++)
            if (HostPort(t->table[dwI].dwLocalPort) == lPort)
                bOk = TRUE;
        delete[] p4;
    }
    if (!bOk)
    {
        BYTE* p6 = ListenTable(AF_INET6);
        if (p6)
        {
            MIB_TCP6TABLE_OWNER_PID* t = (MIB_TCP6TABLE_OWNER_PID*)p6;
            for (DWORD dwI = 0; dwI < t->dwNumEntries && !bOk; dwI++)
                if (HostPort(t->table[dwI].dwLocalPort) == lPort)
                    bOk = TRUE;
            delete[] p6;
        }
    }
    return bOk;
}


// adds a port to a small sorted list (no duplicates).
static void AddPort(long* lpPorts, int* pnN, int nMax, long lPort)
{
    int nI;
    for (nI = 0; nI < *pnN; nI++)
        if (lpPorts[nI] == lPort)
            return;
    if (*pnN >= nMax)
        return;
    nI = *pnN;
    while (nI > 0 && lpPorts[nI - 1] > lPort)
    {
        lpPorts[nI] = lpPorts[nI - 1];
        nI--;
    }
    lpPorts[nI] = lPort;
    (*pnN)++;
}

// the TCP ports a process listens on (ascending), from the system's TCP table. Returns how many.
static int PortsOfPid(DWORD dwPid, long* lpPorts, int nMax)
{
    int nN = 0;
    BYTE* p4 = ListenTable(AF_INET);
    if (p4)
    {
        MIB_TCPTABLE_OWNER_PID* t = (MIB_TCPTABLE_OWNER_PID*)p4;
        for (DWORD dwI = 0; dwI < t->dwNumEntries; dwI++)
            if (t->table[dwI].dwOwningPid == dwPid)
                AddPort(lpPorts, &nN, nMax, HostPort(t->table[dwI].dwLocalPort));
        delete[] p4;
    }
    BYTE* p6 = ListenTable(AF_INET6);
    if (p6)
    {
        MIB_TCP6TABLE_OWNER_PID* t = (MIB_TCP6TABLE_OWNER_PID*)p6;
        for (DWORD dwI = 0; dwI < t->dwNumEntries; dwI++)
            if (t->table[dwI].dwOwningPid == dwPid)
                AddPort(lpPorts, &nN, nMax, HostPort(t->table[dwI].dwLocalPort));
        delete[] p6;
    }
    return nN;
}

// "port: scan": offers the control the ports the CAD process listens on, each once. The control tries each one (an MCP connect fails on a
// port that is not an MCP server) and tells us with McpPortDone. lPrefer (the port-prefer: line of the ::Program text, 0 = none) is offered at
// once; any other port only when it has not shown up for dwWaitMs (port-wait:). Without a preferred port every port is offered at once.
// (a CAD whose MCP server port is known: it is not offered unless that port is taken, for instance by a second instance.)
static void ScanPorts(HWND hWnd, DWORD dwPid, DWORD dwBegin, long* lpPosted, int* pnPosted, long lPrefer, DWORD dwWaitMs)
{
    long ports[32];
    int nN = PortsOfPid(dwPid, ports, 32);
    BOOL bPref = FALSE;
    for (int nI = 0; nI < nN; nI++)
        if (lPrefer > 0 && ports[nI] == lPrefer)
            bPref = TRUE;
    for (int nI = 0; nI < nN; nI++)
    {
        BOOL bSeen = FALSE;
        for (int nK = 0; nK < *pnPosted; nK++)
            if (lpPosted[nK] == ports[nI])
                bSeen = TRUE;
        if (bSeen)
            continue;
        if (lPrefer > 0 && ports[nI] != lPrefer && (bPref || GetTickCount() - dwBegin < dwWaitMs))
            continue;
        if (*pnPosted < 32)
            lpPosted[(*pnPosted)++] = ports[nI];
        PostMessageW(hWnd, WM_APP_CAD_MCPPORT, 0, (LPARAM)ports[nI]);
    }
}

// The control's own CLSID key (CLSID_View). A "Dir" value on it names the CAD folder (or the .exe).
#ifndef RRF_SUBKEY_WOW6464KEY
#define RRF_SUBKEY_WOW6464KEY 0x00010000 // RegGetValue: the 64-bit registry view
#endif
#ifndef KEY_WOW64_64KEY
#define KEY_WOW64_64KEY 0x0100
#endif
static const wchar_t kClsidKey[] = L"CLSID\\{7C4E9A21-5B38-4D6F-A1E0-2F8C6B9D3E47}";
static wchar_t* CadsKey(wchar_t* lpwszOut, int nCap); // defined below

// the registry is read in the shared 64-bit view, so a 32-bit and a 64-bit control agree. Same arguments as RegGetValueW without the key handle.
static LSTATUS CadGet(const wchar_t* lpcwstrSub, const wchar_t* lpcwstrValue, DWORD dwFlags, DWORD* pdwType, void* pvData, DWORD* pcbData)
{
    return RegGetValueW(HKEY_CLASSES_ROOT, lpcwstrSub, lpcwstrValue, dwFlags | RRF_SUBKEY_WOW6464KEY, pdwType, pvData, pcbData);
}

static void ReadCadText(int nCad, const wchar_t* lpcwstrValue, const wchar_t* lpcwstrDefault, wchar_t* lpwszOut, int nCap);
static void CadPathText(int nCad, wchar_t* lpwszOut, int nCap);
static DWORD ParseBits(const wchar_t* lpcwstrText);

// The port range handed to FindFreePort, from the lines port-min: and port-max: of ::Settings of the CAD.
// Defaults: lPortBase up to lPortBase + lPortCount - 1.
static void PortRange(int nCad, long* lpMin, long* lpMax)
{
    wchar_t text[32];
    DWORD dwMin;
    DWORD dwMax;
    long lMin = lPortBase;
    long lMax = lPortBase + lPortCount - 1;
    ReadCadText(nCad, L"PortMin", L"", text, 32);
    dwMin = ParseBits(text);
    if (dwMin >= 1024 && dwMin <= 65535)
    {
        lMin = (long)dwMin;
        lMax = lMin + lPortCount - 1;
    }
    ReadCadText(nCad, L"PortMax", L"", text, 32);
    dwMax = ParseBits(text);
    if (dwMax != 0 && (long)dwMax >= lMin && dwMax <= 65535)
        lMax = (long)dwMax;
    *lpMin = lMin;
    *lpMax = lMax;
}

// Starts the program in its own folder with the arguments text of its ::Program text (already resolved: the port is in it). Returns the
// process id and handle.
static BOOL Launch(const wchar_t* lpcwstrExe, const wchar_t* lpcwstrArgs, DWORD* dwPidOut, HANDLE* hProcOut)
{
    int nExeLen = WLen(lpcwstrExe);
    int nArgsLen = WLen(lpcwstrArgs);
    size_t nCmdCap = (size_t)nExeLen + (size_t)nArgsLen + 8;
    wchar_t* lpwszCmd = new wchar_t[nCmdCap];
    wchar_t* lpwszDir = new wchar_t[(size_t)nExeLen + 2];
    memset(lpwszCmd, 0, nCmdCap * sizeof(wchar_t));
    memset(lpwszDir, 0, ((size_t)nExeLen + 2) * sizeof(wchar_t));
    int nI = 0;
    lpwszCmd[nI++] = L'"';
    for (int nK = 0; nK < nExeLen; nK++)
        lpwszCmd[nI++] = lpcwstrExe[nK];
    lpwszCmd[nI++] = L'"';
    if (nArgsLen > 0)
    {
        lpwszCmd[nI++] = L' ';
        for (int nK = 0; nK < nArgsLen; nK++)
            lpwszCmd[nI++] = lpcwstrArgs[nK];
    }
    lpwszCmd[nI] = 0;
    int nSlash = -1;
    for (int nK = 0; nK < nExeLen; nK++)
    {
        lpwszDir[nK] = lpcwstrExe[nK];
        if (lpcwstrExe[nK] == L'\\' || lpcwstrExe[nK] == L'/')
            nSlash = nK;
    }
    if (nSlash >= 0)
        lpwszDir[nSlash] = 0;
    else
        lpwszDir[0] = 0;
    STARTUPINFOW si;
    memset(&si, 0, sizeof(si));
    si.cb = sizeof(si);
    si.dwFlags = STARTF_USESHOWWINDOW;
    si.wShowWindow = SW_SHOWNORMAL;
    PROCESS_INFORMATION pi;
    memset(&pi, 0, sizeof(pi));
    BOOL bOk = CreateProcessW(lpcwstrExe, lpwszCmd, NULL, NULL, FALSE, 0, NULL, lpwszDir[0] ? lpwszDir : NULL, &si, &pi);
    delete[] lpwszCmd;
    delete[] lpwszDir;
    if (!bOk)
        return FALSE;
    *dwPidOut = pi.dwProcessId;
    CloseHandle(pi.hThread);
    if (hProcOut)
        *hProcOut = pi.hProcess;
    else
        CloseHandle(pi.hProcess);
    return TRUE;
}

// Constructor: everything starts empty. Two places only: inside the control and Full (the double-click on the top
// edge steps between them).
CadLogic::CadLogic()
{
    m_lpwszExe = NULL;
    m_lpwszLaunchExe = NULL;
    m_lpwszLaunchArgs = NULL;
    m_bScanPort = FALSE;
    m_lScanPrefer = 0;
    m_dwScanWaitMs = 30000;
    m_lpwszRegExe = NULL;
    m_lpwszDefExe = NULL;
    m_nExtraPct = 0;
    m_nCell = 0;
    m_lPort = 0;
    m_dwPid = 0;
    m_hWndSource = NULL;
    m_hWnd = NULL;
    m_bClaimed = FALSE;
    m_pfnFreePort = NULL;
    m_pFreePortCtx = NULL;
    m_bStarted = FALSE;
    m_bClosed = FALSE;
    m_bUseControl = TRUE;
    m_nCad = 0; //
    m_lPortDone = 0;
    m_bOwnHost = FALSE;
    memset(&m_park, 0, sizeof(m_park));
    m_lDockMode = 0;
    m_lDockWant = 0;
    m_hWndAppHost = NULL;
    m_dwAppTid = 0;
    m_dwEdgeTime = 0;
    m_ptEdge.x = 0;
    m_ptEdge.y = 0;
    m_pfnDock = NULL;
    m_dwAttachedTid = 0;
    m_bCtlGone = FALSE;
    m_bHidePending = FALSE;
    m_pDockCtx = NULL;
    m_lParkEx = 0;
    m_bEmbedded = FALSE;
    m_bSheet = FALSE;
    m_bFitting = FALSE;
    m_hWndHost = NULL;
    m_hWndClip = NULL;
    m_bKeepClip = FALSE; //
    m_bQuiet = FALSE;
    m_hWndEdge = NULL;
    m_lSavedStyle = 0;
    m_hStop = NULL;
    m_hThread = NULL;
    m_hProcess = NULL;
}

// Stops the worker and lets go of the embedding (Shutdown).
CadLogic::~CadLogic()
{
    Shutdown();
}

// Exe path handling: SetExe takes the program path of this session; SetDir accepts a folder or a full .exe path.
void CadLogic::SetExe(const wchar_t* lpcwstrExe)
{
    wchar_t* lpwszNext = Dup(lpcwstrExe && lpcwstrExe[0] ? lpcwstrExe : NULL);
    delete[] m_lpwszExe;
    m_lpwszExe = lpwszNext;
}

// The CAD (0 not set, 1..MAX_CADS the CAD slot).
void CadLogic::SetCad(int nCad)
{
    m_nCad = nCad;
}

// The number of the CAD now set, 0 when none.
int CadLogic::Cad() const
{
    return m_nCad;
}

// The CADs: every <name>.ini in the folder of the control with a slot: line in ::Settings is a CAD, named <name>. Its registry value CLSID\{...}\CAD\<name> (made here when missing) holds the path of the program. Its action file
// <name>.ini (in the folder of the control) says in ::Settings which of the CAD slots it takes (the line slot: 1..MAX_CADS).
static wchar_t s_cadName[MAX_CADS][64];

static const wchar_t kActionExt[] = L".ini"; // the extension of the action files

static wchar_t* ReadTextFile(const wchar_t* lpcwstrPath);
static BOOL ActionsPathByName(const wchar_t* lpcwstrName, wchar_t* lpwszOut, int nCap);
static BOOL ActionEntry(const wchar_t* lpcwstrText, int nIndex, const wchar_t* lpcwstrKey, BSTR* pName, BSTR* pBody);
static BOOL LabelLineIn(const wchar_t* lpcwstrText, const wchar_t* lpcwstrKey, int nNth, wchar_t* lpwszOut, int nCap);

// The slot (1..MAX_CADS) that the action file of the CAD with this name asks for, 0 when there is no such file or line.
static int SlotFromFile(const wchar_t* lpcwstrName)
{
    wchar_t path[520];
    wchar_t val[16];
    wchar_t* lpwszText;
    BSTR bstrBody = NULL;
    int nSlot = 0;
    if (!ActionsPathByName(lpcwstrName, path, 520))
        return 0;
    lpwszText = ReadTextFile(path);
    if (!lpwszText)
        return 0;
    if (ActionEntry(lpwszText, 0, L":Settings", NULL, &bstrBody) && bstrBody)
    {
        BSTR bstrClean = CadLogic::StripComments(bstrBody);
        if (bstrClean && LabelLineIn(bstrClean, L"slot", 0, val, 16) && val[0] >= L'1' && val[0] <= (wchar_t)(L'0' + MAX_CADS) && !val[1])
            nSlot = val[0] - L'0';
        SysFreeString(bstrClean);
    }
    SysFreeString(bstrBody);
    delete[] lpwszText;
    return nSlot;
}

static BOOL s_bCadsNew; // a CAD value was created (see CadLogic::NewCads)

// Makes sure the CAD key has a value named after the CAD (empty), so the user sees it and its Path can be set. An existing value is kept.
static void EnsureCadValue(const wchar_t* lpcwstrName)
{
    wchar_t key[256];
    wchar_t full[320];
    HKEY hKey = NULL;
    int nAt = 0;
    const wchar_t* lpcwstrHead = L"Software\\Classes\\";
    for (int nI = 0; lpcwstrHead[nI]; nI++)
        full[nAt++] = lpcwstrHead[nI];
    CadsKey(key, 256);
    for (int nI = 0; key[nI] && nAt < 319; nI++)
        full[nAt++] = key[nI];
    full[nAt] = 0;
    if (RegCreateKeyExW(HKEY_CURRENT_USER, full, 0, NULL, 0, KEY_READ | KEY_WRITE | KEY_WOW64_64KEY, NULL, &hKey, NULL) != ERROR_SUCCESS)
        return;
    if (RegQueryValueExW(hKey, lpcwstrName, NULL, NULL, NULL, NULL) != ERROR_SUCCESS
        && RegSetValueExW(hKey, lpcwstrName, 0, REG_SZ, (const BYTE*)L"", sizeof(wchar_t)) == ERROR_SUCCESS)
        s_bCadsNew = TRUE;
    RegCloseKey(hKey);
}

// The CADs are the action files <name>.ini in the folder of the control that have a slot: line in ::Settings. Each gets its registry value.
static void LoadCadNames()
{
    wchar_t pattern[520];
    WIN32_FIND_DATAW fd;
    HANDLE hFind;
    int nExt = WLen(kActionExt);
    if (!ActionsPathByName(L"*", pattern, 520))
        return;
    hFind = FindFirstFileW(pattern, &fd);
    if (hFind == INVALID_HANDLE_VALUE)
        return;
    do
    {
        wchar_t name[64];
        int nLen = WLen(fd.cFileName) - nExt;
        int nSlot;
        if ((fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) || nLen < 1 || nLen > 63)
            continue;
        for (int nI = 0; nI < nLen; nI++)
            name[nI] = fd.cFileName[nI];
        name[nLen] = 0;
        nSlot = SlotFromFile(name);
        if (nSlot >= 1 && nSlot <= MAX_CADS)
        {
            lstrcpyW(s_cadName[nSlot - 1], name);
            EnsureCadValue(name);
        }
    } while (FindNextFileW(hFind, &fd));
    FindClose(hFind);
}

// The name of CAD nCad (1..MAX_CADS) as the registry has it ("" when it is not registered).
const wchar_t* CadLogic::CadName(int nCad)
{
    if (nCad < 1 || nCad > MAX_CADS)
        return L"";
    if (!s_cadName[nCad - 1][0])
        LoadCadNames();
    return s_cadName[nCad - 1];
}

// The number (1..MAX_CADS) of the CAD with this name (any case), 0 when there is none.
int CadLogic::CadByName(const wchar_t* lpcwstrName)
{
    if (!lpcwstrName || !lpcwstrName[0])
        return 0;
    for (int nI = 1; nI <= MAX_CADS; nI++)
        if (lstrcmpiW(lpcwstrName, CadName(nI)) == 0)
            return nI;
    return 0;
}

// the ::Program and ::WaitDelays texts of a CAD (hidden labels, stored under the keys :Program and :WaitDelays) hold lines "key: value". Copies the value of the
// nNth (0-based) line with this key (case does not matter, the value is trimmed) to lpwszOut. FALSE when there is no such line.
static BOOL LabelLineIn(const wchar_t* lpcwstrText, const wchar_t* lpcwstrKey, int nNth, wchar_t* lpwszOut, int nCap)
{
    int nKeyLen = WLen(lpcwstrKey);
    int nFound = 0;
    BOOL bOk = FALSE;
    const wchar_t* p = lpcwstrText;
    lpwszOut[0] = 0;
    if (!lpcwstrText)
        return FALSE;
    while (*p && !bOk)
    {
        const wchar_t* lpcwstrEnd = p;
        const wchar_t* q = p;
        while (*lpcwstrEnd && *lpcwstrEnd != L'\r' && *lpcwstrEnd != L'\n')
            lpcwstrEnd++;
        while (q < lpcwstrEnd && (*q == L' ' || *q == L'\t'))
            q++;
        if (lpcwstrEnd - q > nKeyLen && q[nKeyLen] == L':' && CompareStringOrdinal(q, nKeyLen, lpcwstrKey, nKeyLen, TRUE) == CSTR_EQUAL)
        {
            if (nFound++ == nNth)
            {
                const wchar_t* e = lpcwstrEnd;
                int nI = 0;
                q += nKeyLen + 1;
                while (q < e && (*q == L' ' || *q == L'\t'))
                    q++;
                while (e > q && (e[-1] == L' ' || e[-1] == L'\t'))
                    e--;
                for (; q < e && nI < nCap - 1; q++)
                    lpwszOut[nI++] = *q;
                lpwszOut[nI] = 0;
                bOk = TRUE;
            }
        }
        p = lpcwstrEnd;
        while (*p == L'\r' || *p == L'\n')
            p++;
    }
    return bOk;
}

// The nNth line that starts with lpcwstrKey: in the text of the label lpcwstrLabel of the CAD (the workbook's text of that name, else the ini one);
// what follows the key goes to lpwszOut. FALSE when there is no such line.
static BOOL LabelLine(int nCad, const wchar_t* lpcwstrLabel, const wchar_t* lpcwstrKey, int nNth, wchar_t* lpwszOut, int nCap)
{
    BSTR bstr = CadLogic::ActionGet(nCad, lpcwstrLabel);
    BOOL bOk = LabelLineIn(bstr, lpcwstrKey, nNth, lpwszOut, nCap);
    lpwszOut[0] = bOk ? lpwszOut[0] : 0;
    SysFreeString(bstr);
    return bOk;
}

// The same for the ::Program text (find:, exe:, args: ...).
static BOOL ProgramLine(int nCad, const wchar_t* lpcwstrKey, int nNth, wchar_t* lpwszOut, int nCap)
{
    return LabelLine(nCad, L":Program", lpcwstrKey, nNth, lpwszOut, nCap);
}

// The file name of the program from the exe: line, with a backslash in front ("\name.exe"); "" when there is none.
static void ExeTail(int nCad, wchar_t* lpwszOut, int nCap)
{
    wchar_t name[120];
    lpwszOut[0] = 0;
    if (!ProgramLine(nCad, L"exe", 0, name, 120) || !name[0] || WLen(name) + 2 > nCap)
        return;
    lpwszOut[0] = L'\\';
    lstrcpyW(lpwszOut + 1, name);
}

// The file name of the program from the exe: line, without the backslash ("" when there is none).
void CadLogic::ExeName(int nCad, wchar_t* lpwszOut, int nCap)
{
    wchar_t tail[130];
    ExeTail(nCad, tail, 130);
    lpwszOut[0] = 0;
    if (tail[0] && WLen(tail) <= nCap)
        lstrcpyW(lpwszOut, tail + 1);
}

// The args: line with <<Port>> replaced by the port (bPort FALSE: removed). new[]; "" when there is no line.
static wchar_t* ProgramArgs(int nCad, long lPort, BOOL bPort)
{
    wchar_t args[400];
    wchar_t num[16];
    const wchar_t* lpcwstrTok = L"<<Port>>";
    int nTok = WLen(lpcwstrTok);
    wchar_t* lpwszOut;
    int nAt = 0;
    if (!ProgramLine(nCad, L"args", 0, args, 400))
        args[0] = 0;
    UToW((DWORD)(lPort > 0 ? lPort : 0), num);
    lpwszOut = new wchar_t[(size_t)WLen(args) * 2 + 16];
    for (int nI = 0; args[nI]; )
    {
        if (WLen(args + nI) >= nTok && CompareStringOrdinal(args + nI, nTok, lpcwstrTok, nTok, FALSE) == CSTR_EQUAL)
        {
            if (bPort)
                for (int nK = 0; num[nK]; nK++)
                    lpwszOut[nAt++] = num[nK];
            nI += nTok;
        }
        else
            lpwszOut[nAt++] = args[nI++];
    }
    lpwszOut[nAt] = 0;
    return lpwszOut;
}

// TRUE when the args: line has <<Port>>: the control chooses a port, starts the program with it, and starts it again when it ends.
BOOL CadLogic::PortOwn(int nCad)
{
    wchar_t args[400];
    const wchar_t* lpcwstrTok = L"<<Port>>";
    if (!ProgramLine(nCad, L"args", 0, args, 400))
        return FALSE;
    for (int nI = 0; args[nI]; nI++)
        if (WLen(args + nI) >= 8 && CompareStringOrdinal(args + nI, 8, lpcwstrTok, 8, FALSE) == CSTR_EQUAL)
            return TRUE;
    return FALSE;
}

// A number from a line of the ::Program text (lDefault when there is no such line or no number in it).
static long LabelNumber(int nCad, const wchar_t* lpcwstrLabel, const wchar_t* lpcwstrKey, long lDefault)
{
    wchar_t val[32];
    long lOut = 0;
    int nI = 0;
    if (!LabelLine(nCad, lpcwstrLabel, lpcwstrKey, 0, val, 32) || val[0] < L'0' || val[0] > L'9')
        return lDefault;
    for (; val[nI] >= L'0' && val[nI] <= L'9' && lOut < 1000000; nI++)
        lOut = lOut * 10 + (val[nI] - L'0');
    return lOut;
}

// a time in seconds from the ::WaitDelays text of the CAD (lines "key: seconds"; these depend on the speed of the computer).
long CadLogic::WaitSeconds(int nCad, const wchar_t* lpcwstrKey, long lDefault)
{
    return LabelNumber(nCad, L":WaitDelays", lpcwstrKey, lDefault);
}

// TRUE for the line "port: scan": the program picks its MCP port itself, the control looks for it among the ports of the process.
BOOL CadLogic::PortScan(int nCad)
{
    wchar_t mode[32];
    return ProgramLine(nCad, L"port", 0, mode, 32) && lstrcmpiW(mode, L"scan") == 0;
}

// Dir set by a script or the sheet: a folder (the CAD's file name is added) or the full path of the program; the saved one in the workbook is only used
// when nothing else names a program.
void CadLogic::SetDir(const wchar_t* lpcwstrDir)
{
    if (!lpcwstrDir || !lpcwstrDir[0])
        return;
    int nLen = WLen(lpcwstrDir);
    if (nLen > 4 && lstrcmpiW(lpcwstrDir + nLen - 4, L".exe") == 0)
    {
        SetExe(lpcwstrDir);
        return;
    }
    while (nLen > 0 && (lpcwstrDir[nLen - 1] == L'\\' || lpcwstrDir[nLen - 1] == L'/'))
        nLen--;
    wchar_t tail[130];
    ExeTail(m_nCad, tail, 130);
    const wchar_t* lpcwstrTail = tail; // the file name from the exe: line of the ::Program text
    wchar_t* lpwszPath = new wchar_t[(size_t)nLen + 140];
    for (int nI = 0; nI < nLen; nI++)
        lpwszPath[nI] = lpcwstrDir[nI];
    int nAt = nLen;
    for (int nK = 0; lpcwstrTail[nK]; nK++)
        lpwszPath[nAt++] = lpcwstrTail[nK];
    lpwszPath[nAt] = 0;
    SetExe(lpwszPath);
    delete[] lpwszPath;
}

// The stored exe path (not resolved).
const wchar_t* CadLogic::Exe() const
{
    return m_lpwszExe;
}

// The CAD key under the control's CLSID key: CLSID\{...}\CAD. Its default value names the default CAD, and each other value is a CAD:
// the value name is the CAD name (the name of the CAD) and its text is the full path of the program (.exe) or its folder. Returns the buffer.
static wchar_t* CadsKey(wchar_t* lpwszOut, int nCap)
{
    int nAt = 0;
    const wchar_t* lpcwstrTail = L"\\CAD";
    for (int nI = 0; kClsidKey[nI] && nAt < nCap - 1; nI++)
        lpwszOut[nAt++] = kClsidKey[nI];
    for (int nI = 0; lpcwstrTail[nI] && nAt < nCap - 1; nI++)
        lpwszOut[nAt++] = lpcwstrTail[nI];
    lpwszOut[nAt] = 0;
    return lpwszOut;
}

// the default value of the CAD key names the default CAD.
int CadLogic::DefaultCad()
{
    wchar_t key[256];
    wchar_t val[64];
    DWORD dwBytes = sizeof(val) - sizeof(wchar_t);
    val[0] = 0;
    if (CadGet(CadsKey(key, 256), NULL, RRF_RT_REG_SZ, NULL, val, &dwBytes) != ERROR_SUCCESS)
        return 0;
    return CadLogic::CadByName(val);
}

static void WriteRegDir(const wchar_t* lpcwstrDir, int nCad); // writes any text, also ""

// Writes a path as the program of CAD nCad to the registry (the Config window and the /dir switch do it).
void CadLogic::SaveDirToRegistry(const wchar_t* lpcwstrDir, int nCad)
{
    if (!lpcwstrDir || !lpcwstrDir[0])
        return;
    WriteRegDir(lpcwstrDir, nCad);
}

// Writes the value CAD\<name> under the control's CLSID key (HKCU, 64-bit view) for CAD nCad; nothing for a CAD that is not in the list.
static void WriteRegDir(const wchar_t* lpcwstrDir, int nCad)
{
    if (!lpcwstrDir || nCad < 1 || nCad > MAX_CADS || !CadLogic::CadName(nCad)[0])
        return;
    wchar_t full[320];
    wchar_t key[256];
    int nAt = 0;
    const wchar_t* lpcwstrHead = L"Software\\Classes\\";
    for (int nI = 0; lpcwstrHead[nI]; nI++)
        full[nAt++] = lpcwstrHead[nI];
    CadsKey(key, 256);
    for (int nI = 0; key[nI] && nAt < 319; nI++)
        full[nAt++] = key[nI];
    full[nAt] = 0;
    HKEY hKey = NULL;
    if (RegCreateKeyExW(HKEY_CURRENT_USER, full, 0, NULL, 0, KEY_WRITE | KEY_WOW64_64KEY, NULL, &hKey, NULL) != ERROR_SUCCESS)
        return;
    RegSetValueExW(hKey, CadLogic::CadName(nCad), 0, REG_SZ, (const BYTE*)lpcwstrDir, (DWORD)((WLen(lpcwstrDir) + 1) * sizeof(wchar_t))); // CAD\<name> = the path
    RegCloseKey(hKey);
}

// True for an existing file (not a folder).
static BOOL IsFile(const wchar_t* lpcwstrPath)
{
    DWORD dwAttr = lpcwstrPath ? GetFileAttributesW(lpcwstrPath) : INVALID_FILE_ATTRIBUTES;
    return dwAttr != INVALID_FILE_ATTRIBUTES && !(dwAttr & FILE_ATTRIBUTE_DIRECTORY);
}

// A Dir value (a folder, or the full path of the .exe) as the path of the CAD's program. Caller delete[]s it.
static wchar_t* ExeFromDir(const wchar_t* lpcwstrDir, int nCad)
{
    int nLen = WLen(lpcwstrDir);
    if (nLen > 4 && lstrcmpiW(lpcwstrDir + nLen - 4, L".exe") == 0)
        return Dup(lpcwstrDir);
    while (nLen > 0 && (lpcwstrDir[nLen - 1] == L'\\' || lpcwstrDir[nLen - 1] == L'/'))
        nLen--;
    wchar_t tail[130];
    ExeTail(nCad, tail, 130);
    const wchar_t* lpcwstrTail = tail; // the file name from the exe: line of the ::Program text
    wchar_t* lpwszOut = new wchar_t[(size_t)nLen + 140];
    for (int nI = 0; nI < nLen; nI++)
        lpwszOut[nI] = lpcwstrDir[nI];
    int nAt = nLen;
    for (int nK = 0; lpcwstrTail[nK]; nK++)
        lpwszOut[nAt++] = lpcwstrTail[nK];
    lpwszOut[nAt] = 0;
    return lpwszOut;
}

// Helpers for the find: lines below (the registry is read from the 64-bit view).
#ifndef KEY_WOW64_64KEY
#define KEY_WOW64_64KEY 0x0100
#endif
// root and tail with exactly one backslash between them; a new[] text.
static wchar_t* JoinPath(const wchar_t* lpcwstrRoot, const wchar_t* lpcwstrTail)
{
    int nLen = WLen(lpcwstrRoot);
    while (nLen > 0 && (lpcwstrRoot[nLen - 1] == L'\\' || lpcwstrRoot[nLen - 1] == L'/'))
        nLen--;
    wchar_t* lpwszOut = new wchar_t[(size_t)nLen + (size_t)WLen(lpcwstrTail) + 2];
    int nAt = 0;
    for (int nI = 0; nI < nLen; nI++)
        lpwszOut[nAt++] = lpcwstrRoot[nI];
    for (int nK = 0; lpcwstrTail[nK]; nK++)
        lpwszOut[nAt++] = lpcwstrTail[nK];
    lpwszOut[nAt] = 0;
    return lpwszOut;
}

// A REG_SZ value of an open key as text; FALSE when it is missing, not text or empty.
static BOOL ReadRegString(HKEY hKey, const wchar_t* lpcwstrName, wchar_t* lpwszOut, DWORD dwChars)
{
    DWORD dwType = 0;
    DWORD dwBytes = (dwChars - 1) * sizeof(wchar_t);
    if (RegQueryValueExW(hKey, lpcwstrName, NULL, &dwType, (BYTE*)lpwszOut, &dwBytes) != ERROR_SUCCESS || dwType != REG_SZ)
        return FALSE;
    lpwszOut[dwBytes / sizeof(wchar_t)] = 0;
    return lpwszOut[0] != 0;
}

// where the program of a CAD is installed comes from the find: lines of its ::Program text. They are tried in the order typed; the first
// that gives an existing file wins. The fields of a line are separated by | :
//   find: reg | <key under HKLM> | <value name, or - for the default value> | <tail>
//         the value is a folder; the program is that folder + the tail (for example \name.exe)
//   find: regkeys | <key under HKLM> | <start of name>* | <value name or -> | <tail>
//         the same for every subkey whose name starts so; the last one whose program exists wins
//   find: lnk | <pattern> | [<up> | <then>]
//         shortcuts on the Desktop and the public Desktop that match the pattern (*Name*.lnk). Without more fields the target is the
//         program itself (a file with the name of the exe: line). With <up> the target is cut by that many names, and <then> (a path
//         with one * folder, for instance *\Name.exe) is looked for in the folder that is left, as with newest
//   find: newest | <path with one \*\ folder; %NAME% is replaced>
//         of the folders at the * the newest one that holds the rest of the path wins
// The registry is read from the 64-bit view (a 32-bit process would be redirected to WOW6432Node otherwise).

// Splits the text in place at | and trims every part; returns the number of parts (at most nMax).
static int SplitBars(wchar_t* lpwszText, wchar_t** pParts, int nMax)
{
    int nCount = 0;
    wchar_t* p = lpwszText;
    for (;;)
    {
        wchar_t* lpwszStart = p;
        wchar_t cEnd;
        wchar_t* e;
        while (*p && *p != L'|')
            p++;
        cEnd = *p;
        *p = 0;
        while (*lpwszStart == L' ' || *lpwszStart == L'\t')
            lpwszStart++;
        e = lpwszStart + WLen(lpwszStart);
        while (e > lpwszStart && (e[-1] == L' ' || e[-1] == L'\t'))
            *--e = 0;
        if (nCount < nMax)
            pParts[nCount++] = lpwszStart;
        if (!cEnd)
            break;
        p++;
    }
    return nCount;
}

// A path with one folder written as * (\*\): the newest folder (by write time) there in which the rest of the path is an existing file.
static wchar_t* NewestMatch(const wchar_t* lpcwstrPattern)
{
    wchar_t pat[1100];
    DWORD dwLen = ExpandEnvironmentStringsW(lpcwstrPattern, pat, 1100);
    int nStar = -1;
    const wchar_t* lpcwstrRest;
    wchar_t* lpwszPat;
    WIN32_FIND_DATAW fd;
    HANDLE hFind;
    wchar_t* lpwszBest = NULL;
    FILETIME ftBest;
    if (dwLen == 0 || dwLen > 1100)
        return NULL;
    for (int nI = 0; pat[nI] && pat[nI + 1] && pat[nI + 2]; nI++)
    {
        if (pat[nI] == L'\\' && pat[nI + 1] == L'*' && pat[nI + 2] == L'\\')
        {
            nStar = nI;
            break;
        }
    }
    if (nStar <= 0)
        return NULL;
    pat[nStar] = 0; // pat is the folder before the *
    lpcwstrRest = pat + nStar + 2; // \ and the rest
    lpwszPat = JoinPath(pat, L"\\*");
    hFind = FindFirstFileW(lpwszPat, &fd);
    delete[] lpwszPat;
    if (hFind == INVALID_HANDLE_VALUE)
        return NULL;
    ftBest.dwLowDateTime = 0;
    ftBest.dwHighDateTime = 0;
    do
    {
        wchar_t* lpwszTail;
        wchar_t* lpwszFile;
        int nAt = 0;
        if (!(fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) || fd.cFileName[0] == L'.')
            continue;
        lpwszTail = new wchar_t[(size_t)WLen(fd.cFileName) + (size_t)WLen(lpcwstrRest) + 2];
        lpwszTail[nAt++] = L'\\';
        for (int nI = 0; fd.cFileName[nI]; nI++)
            lpwszTail[nAt++] = fd.cFileName[nI];
        for (int nI = 0; lpcwstrRest[nI]; nI++)
            lpwszTail[nAt++] = lpcwstrRest[nI];
        lpwszTail[nAt] = 0;
        lpwszFile = JoinPath(pat, lpwszTail);
        delete[] lpwszTail;
        if (IsFile(lpwszFile) && (!lpwszBest || CompareFileTime(&fd.ftLastWriteTime, &ftBest) > 0))
        {
            delete[] lpwszBest;
            lpwszBest = lpwszFile;
            ftBest = fd.ftLastWriteTime;
        }
        else
            delete[] lpwszFile;
    } while (FindNextFileW(hFind, &fd));
    FindClose(hFind);
    return lpwszBest;
}

// The target of a shortcut (.lnk), or false.
static BOOL LinkTarget(const wchar_t* lpcwstrLnk, wchar_t* lpwszOut, int nCap)
{
    BOOL bOk = FALSE;
    IShellLinkW* pLink = NULL;
    lpwszOut[0] = 0;
    HRESULT hrInit = CoInitializeEx(NULL, COINIT_APARTMENTTHREADED);
    if (SUCCEEDED(CoCreateInstance(CLSID_ShellLink, NULL, CLSCTX_INPROC_SERVER, IID_IShellLinkW, (void**)&pLink)) && pLink)
    {
        IPersistFile* pFile = NULL;
        if (SUCCEEDED(pLink->QueryInterface(IID_IPersistFile, (void**)&pFile)) && pFile)
        {
            if (SUCCEEDED(pFile->Load(lpcwstrLnk, STGM_READ)) && SUCCEEDED(pLink->GetPath(lpwszOut, nCap, NULL, 0)) && lpwszOut[0])
                bOk = TRUE;
            pFile->Release();
        }
        pLink->Release();
    }
    if (SUCCEEDED(hrInit))
        CoUninitialize();
    return bOk;
}

// True when the path ends with the file name (case does not matter).
static BOOL EndsWithName(const wchar_t* lpcwstrPath, const wchar_t* lpcwstrName)
{
    int nPath = WLen(lpcwstrPath);
    int nName = WLen(lpcwstrName);
    return nPath > nName && lstrcmpiW(lpcwstrPath + nPath - nName, lpcwstrName) == 0;
}

// The shortcuts that match the pattern in one Desktop folder (see the find: lnk line above). lpcwstrTail is the program's file name with a
// backslash in front.
static wchar_t* LnkInFolder(REFKNOWNFOLDERID idFolder, const wchar_t* lpcwstrPattern, int nUp, const wchar_t* lpcwstrThen, const wchar_t* lpcwstrTail)
{
    wchar_t desk[MAX_PATH];
    PWSTR lpwszKnown = NULL;
    wchar_t* lpwszPat;
    WIN32_FIND_DATAW fd;
    HANDLE hFind;
    wchar_t* lpwszFound = NULL;
    if (FAILED(SHGetKnownFolderPath(idFolder, 0, NULL, &lpwszKnown)) || !lpwszKnown)
        return NULL;
    desk[0] = 0;
    if (WLen(lpwszKnown) < MAX_PATH)
        lstrcpyW(desk, lpwszKnown);
    CoTaskMemFree(lpwszKnown);
    if (!desk[0])
        return NULL;
    {
        wchar_t tail[300];
        int nAt = 0;
        tail[nAt++] = L'\\';
        for (int nI = 0; lpcwstrPattern[nI] && nAt < 290; nI++)
            tail[nAt++] = lpcwstrPattern[nI];
        tail[nAt] = 0;
        lpwszPat = JoinPath(desk, tail);
    }
    hFind = FindFirstFileW(lpwszPat, &fd);
    delete[] lpwszPat;
    if (hFind == INVALID_HANDLE_VALUE)
        return NULL;
    do
    {
        wchar_t tail[300];
        wchar_t target[MAX_PATH];
        wchar_t* lpwszLnk;
        int nAt = 0;
        tail[nAt++] = L'\\';
        for (int nI = 0; fd.cFileName[nI] && nAt < 290; nI++)
            tail[nAt++] = fd.cFileName[nI];
        tail[nAt] = 0;
        lpwszLnk = JoinPath(desk, tail);
        if (LinkTarget(lpwszLnk, target, MAX_PATH))
        {
            if (nUp <= 0)
            {
                if (lpcwstrTail[0] && EndsWithName(target, lpcwstrTail) && IsFile(target))
                    lpwszFound = Dup(target);
            }
            else if (lpcwstrThen[0])
            {
                // cut nUp names off the target, then look for <what is left>\<then>
                int nCut = WLen(target);
                for (int nK = 0; nK < nUp && nCut > 0; nK++)
                {
                    while (nCut > 0 && target[nCut - 1] != L'\\')
                        nCut--;
                    if (nCut > 0)
                        nCut--;
                }
                target[nCut] = 0;
                {
                    wchar_t* lpwszTail2 = new wchar_t[(size_t)WLen(lpcwstrThen) + 2];
                    wchar_t* lpwszPath;
                    lpwszTail2[0] = L'\\';
                    lstrcpyW(lpwszTail2 + 1, lpcwstrThen);
                    lpwszPath = JoinPath(target, lpwszTail2);
                    lpwszFound = NewestMatch(lpwszPath);
                    delete[] lpwszPath;
                    delete[] lpwszTail2;
                }
            }
        }
        delete[] lpwszLnk;
    } while (!lpwszFound && FindNextFileW(hFind, &fd));
    FindClose(hFind);
    return lpwszFound;
}

// reg | key | value | tail
static wchar_t* FindReg(wchar_t** pPart, int nParts)
{
    HKEY hKey = NULL;
    wchar_t val[1024];
    wchar_t* lpwszFound = NULL;
    if (nParts < 4)
        return NULL;
    if (RegOpenKeyExW(HKEY_LOCAL_MACHINE, pPart[1], 0, KEY_READ | KEY_WOW64_64KEY, &hKey) != ERROR_SUCCESS)
        return NULL;
    if (ReadRegString(hKey, lstrcmpW(pPart[2], L"-") == 0 ? NULL : pPart[2], val, 1024))
    {
        wchar_t* lpwszExe = JoinPath(val, pPart[3]);
        if (IsFile(lpwszExe))
            lpwszFound = lpwszExe;
        else
            delete[] lpwszExe;
    }
    RegCloseKey(hKey);
    return lpwszFound;
}

// regkeys | key | start* | value | tail
static wchar_t* FindRegKeys(wchar_t** pPart, int nParts)
{
    HKEY hParent = NULL;
    wchar_t name[256];
    wchar_t val[1024];
    wchar_t* lpwszFound = NULL;
    int nPre;
    if (nParts < 5)
        return NULL;
    nPre = WLen(pPart[2]);
    if (nPre > 0 && pPart[2][nPre - 1] == L'*')
        nPre--;
    if (RegOpenKeyExW(HKEY_LOCAL_MACHINE, pPart[1], 0, KEY_READ | KEY_WOW64_64KEY, &hParent) != ERROR_SUCCESS)
        return NULL;
    for (DWORD dwI = 0; ; dwI++)
    {
        DWORD dwChars = 256;
        HKEY hSub = NULL;
        if (RegEnumKeyExW(hParent, dwI, name, &dwChars, NULL, NULL, NULL, NULL) != ERROR_SUCCESS)
            break;
        if ((int)dwChars < nPre || (nPre > 0 && CompareStringOrdinal(name, nPre, pPart[2], nPre, TRUE) != CSTR_EQUAL))
            continue;
        if (RegOpenKeyExW(hParent, name, 0, KEY_READ | KEY_WOW64_64KEY, &hSub) != ERROR_SUCCESS)
            continue;
        if (ReadRegString(hSub, lstrcmpW(pPart[3], L"-") == 0 ? NULL : pPart[3], val, 1024))
        {
            wchar_t* lpwszExe = JoinPath(val, pPart[4]);
            if (IsFile(lpwszExe))
            {
                delete[] lpwszFound;
                lpwszFound = lpwszExe;
            }
            else
                delete[] lpwszExe;
        }
        RegCloseKey(hSub);
    }
    RegCloseKey(hParent);
    return lpwszFound;
}

// The program of the CAD found where it is normally installed: the find: lines of its ::Program text are tried one after the other (a new[] text, NULL
// when none exists). Only the Config window uses it, to suggest a path; it never starts a CAD by itself.
static wchar_t* InstalledExe(int nCad)
{
    wchar_t tail[130];
    wchar_t line[1100];
    wchar_t* pPart[8];
    ExeTail(nCad, tail, 130);
    for (int nN = 0; ProgramLine(nCad, L"find", nN, line, 1100); nN++)
    {
        int nParts = SplitBars(line, pPart, 8);
        wchar_t* lpwszFound = NULL;
        if (nParts < 2)
            continue;
        if (lstrcmpiW(pPart[0], L"reg") == 0)
            lpwszFound = FindReg(pPart, nParts);
        else if (lstrcmpiW(pPart[0], L"regkeys") == 0)
            lpwszFound = FindRegKeys(pPart, nParts);
        else if (lstrcmpiW(pPart[0], L"newest") == 0)
            lpwszFound = NewestMatch(pPart[1]);
        else if (lstrcmpiW(pPart[0], L"lnk") == 0)
        {
            int nUp = 0;
            const wchar_t* lpcwstrThen = nParts > 3 ? pPart[3] : L"";
            if (nParts > 2)
                for (int nI = 0; pPart[2][nI] >= L'0' && pPart[2][nI] <= L'9'; nI++)
                    nUp = nUp * 10 + (pPart[2][nI] - L'0');
            lpwszFound = LnkInFolder(FOLDERID_Desktop, pPart[1], nUp, lpcwstrThen, tail);
            if (!lpwszFound)
                lpwszFound = LnkInFolder(FOLDERID_PublicDesktop, pPart[1], nUp, lpcwstrThen, tail);
        }
        if (lpwszFound)
            return lpwszFound;
    }
    return NULL;
}

// Lookup order: (1) Dir set in this session, (2) registry CAD\<name>\Path. The first that names an existing file wins; the strings are kept in members so the returned pointer stays valid until the next call.
const wchar_t* CadLogic::ResolvedExe()
{
    delete[] m_lpwszRegExe;
    m_lpwszRegExe = NULL;
    delete[] m_lpwszDefExe;
    m_lpwszDefExe = NULL;
    // 1. a Dir set by a script (or Init) in this session
    if (m_lpwszExe && m_lpwszExe[0] && IsFile(m_lpwszExe))
        return m_lpwszExe;
    // 2. the Dir value on the control's CLSID key
    wchar_t dir[1024];
    CadPathText(m_nCad, dir, 1024);
    if (dir[0])
    {
        m_lpwszRegExe = ExeFromDir(dir, m_nCad); //
        if (IsFile(m_lpwszRegExe))
            return m_lpwszRegExe;
        delete[] m_lpwszRegExe;
        m_lpwszRegExe = NULL;
    }
    // a CAD that has no path (not ticked in the Config window, no path: in its action file) is not used: the find: rules only fill in the
    // Config window (DetectCadPath), they never start a CAD by themselves.
    return NULL;
}

// TRUE once after a CAD was found for the first time on this computer (its registry value was just made): the control then opens the Config window.
BOOL CadLogic::NewCads()
{
    BOOL bNew;
    CadName(1); // makes sure the action files have been scanned
    bNew = s_bCadsNew;
    s_bCadsNew = FALSE;
    return bNew;
}

// for the Config window, see the header.
void CadLogic::ReadCadPath(int nCad, wchar_t* lpwszOut, int nCap)
{
    lpwszOut[0] = 0;
    CadPathText(nCad, lpwszOut, nCap);
    if (!lpwszOut[0])
        return;
    wchar_t* lpwszExe = ExeFromDir(lpwszOut, nCad); // a folder is accepted too
    if (!IsFile(lpwszExe) || WLen(lpwszExe) >= nCap)
        lpwszOut[0] = 0;
    else
    {
        for (int nI = 0; ; nI++)
        {
            lpwszOut[nI] = lpwszExe[nI];
            if (!lpwszExe[nI])
                break;
        }
    }
    delete[] lpwszExe;
}

// The program of CAD nCad as found by InstalledExe, for the Config window; empty when not found.
void CadLogic::DetectCadPath(int nCad, wchar_t* lpwszOut, int nCap)
{
    lpwszOut[0] = 0;
    wchar_t* lpwszExe = InstalledExe(nCad);
    if (!lpwszExe)
        return;
    if (WLen(lpwszExe) < nCap)
    {
        for (int nI = 0; ; nI++)
        {
            lpwszOut[nI] = lpwszExe[nI];
            if (!lpwszExe[nI])
                break;
        }
    }
    delete[] lpwszExe;
}

// Sets (or with empty text clears) the registry path of CAD nCad: the Config window's OK.
void CadLogic::SetCadPath(int nCad, const wchar_t* lpcwstrPath)
{
    WriteRegDir(lpcwstrPath ? lpcwstrPath : L"", nCad);
}

// a setting of the CAD: the line of that name in ::Settings of its action file, or the default when it is not there or empty.
// The names are those the code asks for; the file has them in lower case with dashes (Ext: ext:, WindowClass: window-class:, McpServer:
// mcp-server64: or mcp-server32: by the bitness of this build, PortMin: port-min:).
static void ReadCadText(int nCad, const wchar_t* lpcwstrValue, const wchar_t* lpcwstrDefault, wchar_t* lpwszOut, int nCap)
{
    static const wchar_t* const names[][2] = {
        { L"Ext", L"ext" }, { L"Dir", L"dir" }, { L"Path", L"path" }, { L"Temp", L"temp" },
        { L"WindowClass", L"window-class" }, { L"WindowStyle", L"window-style" }, { L"WindowTitle", L"window-title" }, { L"WindowTop", L"window-top" },
        { L"PortMin", L"port-min" }, { L"PortMax", L"port-max" }, { L"Placeholder", L"placeholder" }, { L"Watermark", L"watermark" }, { L"Copyright", L"copyright" } };
    const wchar_t* lpcwstrKey = lpcwstrValue;
    lpwszOut[0] = 0;
    if (lstrcmpW(lpcwstrValue, L"McpServer") == 0)
        lpcwstrKey = sizeof(void*) == 8 ? L"mcp-server64" : L"mcp-server32";
    for (int nI = 0; nI < (int)(sizeof(names) / sizeof(names[0])); nI++)
        if (lstrcmpW(lpcwstrValue, names[nI][0]) == 0)
            lpcwstrKey = names[nI][1];
    if (!LabelLine(nCad, L":Settings", lpcwstrKey, 0, lpwszOut, nCap))
        lpwszOut[0] = 0;
    if (!lpwszOut[0])
    {
        int nI = 0;
        for (; lpcwstrDefault[nI] && nI < nCap - 1; nI++)
            lpwszOut[nI] = lpcwstrDefault[nI];
        lpwszOut[nI] = 0;
    }
}

// the program (path or folder) of a CAD: the registry value named after the CAD under the CAD key; when that is empty, the line path: of
// ::Settings in its action file (the default of the programmer; %NAME% is expanded).
static void CadPathText(int nCad, wchar_t* lpwszOut, int nCap)
{
    wchar_t key[256];
    wchar_t def[1024];
    DWORD dwBytes = (DWORD)(nCap - 1) * sizeof(wchar_t);
    lpwszOut[0] = 0;
    if (nCad < 1 || nCad > MAX_CADS)
        return;
    if (CadGet(CadsKey(key, 256), CadLogic::CadName(nCad), RRF_RT_REG_SZ | RRF_RT_REG_EXPAND_SZ, NULL, lpwszOut, &dwBytes) != ERROR_SUCCESS)
        lpwszOut[0] = 0;
    if (lpwszOut[0])
        return;
    ReadCadText(nCad, L"Path", L"", def, 1024);
    if (!def[0])
        return;
    if (ExpandEnvironmentStringsW(def, lpwszOut, (DWORD)nCap) > (DWORD)nCap)
        lpwszOut[0] = 0;
}

// parses text like 0x00CC0000 or a decimal number; 0 for empty or unreadable text.
static DWORD ParseBits(const wchar_t* lpcwstrText)
{
    DWORD dwBase = 10;
    DWORD dwOut = 0;
    if (lpcwstrText[0] == L'0' && (lpcwstrText[1] == L'x' || lpcwstrText[1] == L'X'))
    {
        dwBase = 16;
        lpcwstrText += 2;
    }
    for (; *lpcwstrText; lpcwstrText++)
    {
        DWORD dwDigit;
        if (*lpcwstrText >= L'0' && *lpcwstrText <= L'9')
            dwDigit = (DWORD)(*lpcwstrText - L'0');
        else if (dwBase == 16 && *lpcwstrText >= L'a' && *lpcwstrText <= L'f')
            dwDigit = (DWORD)(*lpcwstrText - L'a' + 10);
        else if (dwBase == 16 && *lpcwstrText >= L'A' && *lpcwstrText <= L'F')
            dwDigit = (DWORD)(*lpcwstrText - L'A' + 10);
        else
            return 0;
        dwOut = dwOut * dwBase + dwDigit;
    }
    return dwOut;
}

// the window rule of a CAD: the lines window-class:, window-style: (style bits, 0x... or decimal), window-title: and window-top: (1 or 0)
// of ::Settings. There are no defaults in the code.
static void LoadWinRule(int nCad, WinRule* pRule)
{
    wchar_t text[32];
    pRule->cls[0] = 0;
    pRule->title[0] = 0;
    pRule->dwStyle = 0;
    pRule->bTop = FALSE;
    if (nCad < 1 || nCad > MAX_CADS)
        return;
    ReadCadText(nCad, L"WindowClass", L"", pRule->cls, 96);
    ReadCadText(nCad, L"WindowTitle", L"", pRule->title, 96);
    ReadCadText(nCad, L"WindowStyle", L"", text, 32);
    pRule->dwStyle = ParseBits(text);
    ReadCadText(nCad, L"WindowTop", L"", text, 32);
    pRule->bTop = text[0] == L'1';
}

// A setting of CAD nCad from its ::Settings by name (Ext, Dir, Temp, McpServer, WindowClass, PortMin ...), empty when it has none.
void CadLogic::CadValue(int nCad, const wchar_t* lpcwstrName, wchar_t* lpwszOut, int nCap)
{
    lpwszOut[0] = 0;
    if (nCad >= 1 && nCad <= MAX_CADS)
        ReadCadText(nCad, lpcwstrName, L"", lpwszOut, nCap);
}

// The CAD actions are ONE text per CAD, a text file in the folder of the control (read only: a programmer edits it, for instance in Notepad).
// The file is named after the CAD: <CAD name>.ini. The text is label lines (:Name, or ::Name for a hidden one, which is stored as the key :Name)
// and the lines of each label below them; the order is the order in the file. The hidden label ::Settings has the settings of the CAD (slot,
// ext, dir, temp, window-*, mcp-server64/32, port-min/max). The file is read again when its write time changes, so an edit is seen without a restart.
extern "C" IMAGE_DOS_HEADER __ImageBase;

static wchar_t* s_actText[MAX_CADS];
static FILETIME s_actTime[MAX_CADS];
static wchar_t s_actPath[MAX_CADS][520];

// The full path of the action file of the CAD with this name: the folder of this module + the name + kActionExt. FALSE when it does not fit.
static BOOL ActionsPathByName(const wchar_t* lpcwstrName, wchar_t* lpwszOut, int nCap)
{
    DWORD dwLen;
    if (!lpcwstrName || !lpcwstrName[0])
        return FALSE;
    dwLen = GetModuleFileNameW((HMODULE)&__ImageBase, lpwszOut, (DWORD)nCap);
    if (dwLen == 0 || dwLen >= (DWORD)nCap)
        return FALSE;
    while (dwLen > 0 && lpwszOut[dwLen - 1] != L'\\')
        dwLen--;
    if ((int)dwLen + WLen(lpcwstrName) + WLen(kActionExt) + 1 > nCap)
        return FALSE;
    lstrcpyW(lpwszOut + dwLen, lpcwstrName);
    lstrcatW(lpwszOut, kActionExt);
    return TRUE;
}

// The text of a file (UTF-8 with or without a BOM, else the ANSI code page) as new[]; NULL when it cannot be read.
static wchar_t* ReadTextFile(const wchar_t* lpcwstrPath)
{
    HANDLE hFile = CreateFileW(lpcwstrPath, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    DWORD dwSize;
    DWORD dwRead = 0;
    BYTE* lpbBuf;
    BOOL bOk;
    int nFrom = 0;
    int nW;
    UINT uCp = CP_UTF8;
    wchar_t* lpwszOut;
    if (hFile == INVALID_HANDLE_VALUE)
        return NULL;
    dwSize = GetFileSize(hFile, NULL);
    if (dwSize == INVALID_FILE_SIZE || dwSize > 4u * 1024u * 1024u)
    {
        CloseHandle(hFile);
        return NULL;
    }
    lpbBuf = new BYTE[(size_t)dwSize + 1];
    bOk = ReadFile(hFile, lpbBuf, dwSize, &dwRead, NULL) && dwRead == dwSize;
    CloseHandle(hFile);
    if (!bOk)
    {
        delete[] lpbBuf;
        return NULL;
    }
    if (dwSize >= 3 && lpbBuf[0] == 0xEF && lpbBuf[1] == 0xBB && lpbBuf[2] == 0xBF)
        nFrom = 3;
    nW = dwSize > (DWORD)nFrom ? MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, (LPCSTR)lpbBuf + nFrom, (int)dwSize - nFrom, NULL, 0) : 0;
    if (nW == 0 && dwSize > (DWORD)nFrom)
    {
        uCp = CP_ACP; // not valid UTF-8
        nW = MultiByteToWideChar(CP_ACP, 0, (LPCSTR)lpbBuf + nFrom, (int)dwSize - nFrom, NULL, 0);
    }
    lpwszOut = new wchar_t[(size_t)nW + 1];
    if (nW > 0)
        MultiByteToWideChar(uCp, uCp == CP_UTF8 ? MB_ERR_INVALID_CHARS : 0, (LPCSTR)lpbBuf + nFrom, (int)dwSize - nFrom, lpwszOut, nW);
    lpwszOut[nW] = 0;
    delete[] lpbBuf;
    return lpwszOut;
}

// The whole actions text of a CAD, or NULL when there is none (the file is not there). Caller frees.
BSTR CadLogic::ActionsAll(int nCad)
{
    wchar_t path[520];
    WIN32_FILE_ATTRIBUTE_DATA fad;
    int nSlot = nCad - 1;
    if (nCad < 1 || nCad > MAX_CADS)
        return NULL;
    if (!ActionsPathByName(CadLogic::CadName(nCad), path, 520) || !GetFileAttributesExW(path, GetFileExInfoStandard, &fad))
        return NULL;
    if (!s_actText[nSlot] || lstrcmpiW(s_actPath[nSlot], path) != 0 || CompareFileTime(&fad.ftLastWriteTime, &s_actTime[nSlot]) != 0)
    {
        wchar_t* lpwszNew = ReadTextFile(path);
        if (!lpwszNew)
            return NULL;
        delete[] s_actText[nSlot];
        s_actText[nSlot] = lpwszNew;
        s_actTime[nSlot] = fad.ftLastWriteTime;
        lstrcpyW(s_actPath[nSlot], path);
    }
    return SysAllocString(s_actText[nSlot]);
}

// An entry of the actions text: entry number nIndex (0-based) when lpcwstrKey is NULL, else the one named lpcwstrKey. A label line is a line that
// is only :<name> (blanks around do not count); one colon is dropped, so ::FileOpen is the key :FileOpen. *pName and *pBody are allocated;
// the body is NULL when there are no lines under the label.
static BOOL ActionEntry(const wchar_t* lpcwstrText, int nIndex, const wchar_t* lpcwstrKey, BSTR* pName, BSTR* pBody)
{
    int nLen = lstrlenW(lpcwstrText);
    int nPos = 0;
    int nSeen = -1;
    BOOL bIn = FALSE;
    int nBodyFrom = 0;
    int nBodyTo = nLen;
    wchar_t name[260];
    name[0] = 0;
    while (nPos <= nLen)
    {
        int nEnd = nPos;
        int nFrom, nTo;
        while (nEnd < nLen && lpcwstrText[nEnd] != L'\n')
            nEnd++;
        nFrom = nPos;
        nTo = nEnd;
        while (nFrom < nTo && (lpcwstrText[nFrom] == L' ' || lpcwstrText[nFrom] == L'\t'))
            nFrom++;
        while (nTo > nFrom && (lpcwstrText[nTo - 1] == L' ' || lpcwstrText[nTo - 1] == L'\t' || lpcwstrText[nTo - 1] == L'\r'))
            nTo--;
        if (nTo > nFrom && lpcwstrText[nFrom] == L':')
        {
            if (bIn)
            {
                nBodyTo = nPos;
                break;
            }
            nFrom++;
            while (nFrom < nTo && (lpcwstrText[nFrom] == L' ' || lpcwstrText[nFrom] == L'\t'))
                nFrom++;
            nSeen++;
            if (nTo - nFrom > 0 && nTo - nFrom < 260)
            {
                lstrcpynW(name, lpcwstrText + nFrom, nTo - nFrom + 1);
                if ((!lpcwstrKey && nSeen == nIndex) || (lpcwstrKey && lstrcmpW(name, lpcwstrKey) == 0))
                {
                    bIn = TRUE;
                    nBodyFrom = nEnd < nLen ? nEnd + 1 : nLen;
                }
            }
        }
        nPos = nEnd + 1;
    }
    if (!bIn)
        return FALSE;
    while (nBodyTo > nBodyFrom && (lpcwstrText[nBodyTo - 1] == L'\n' || lpcwstrText[nBodyTo - 1] == L'\r' || lpcwstrText[nBodyTo - 1] == L' ' || lpcwstrText[nBodyTo - 1] == L'\t'))
        nBodyTo--;
    if (pName)
        *pName = SysAllocString(name);
    if (pBody)
        *pBody = nBodyTo > nBodyFrom ? SysAllocStringLen(lpcwstrText + nBodyFrom, (UINT)(nBodyTo - nBodyFrom)) : NULL;
    return TRUE;
}

// the text without its comment lines: a line whose first non-blank character is ; is dropped (as in INI files). The caller frees the result.
BSTR CadLogic::StripComments(const wchar_t* lpcwstrText)
{
    int nLen = lstrlenW(lpcwstrText);
    int nPos = 0;
    int nOut = 0;
    wchar_t* lpwszOut = new wchar_t[(size_t)nLen + 1];
    BSTR bstr;
    while (nPos < nLen)
    {
        int nEnd = nPos;
        int nFrom = nPos;
        while (nEnd < nLen && lpcwstrText[nEnd] != L'\n')
            nEnd++;
        while (nFrom < nEnd && (lpcwstrText[nFrom] == L' ' || lpcwstrText[nFrom] == L'\t'))
            nFrom++;
        if (!(nFrom < nEnd && lpcwstrText[nFrom] == L';'))
        {
            int nCopyTo = nEnd < nLen ? nEnd + 1 : nEnd;
            for (int nI = nPos; nI < nCopyTo; nI++)
                lpwszOut[nOut++] = lpcwstrText[nI];
        }
        nPos = nEnd + 1;
    }
    bstr = SysAllocStringLen(lpwszOut, (UINT)nOut);
    delete[] lpwszOut;
    return bstr;
}

// The text of the label lpcwstrKey of the CAD's action file (the ini), a new BSTR; NULL when there is none.
BSTR CadLogic::ActionGet(int nCad, const wchar_t* lpcwstrKey)
{
    BSTR bstrAll;
    BSTR bstrBody = NULL;
    if (!lpcwstrKey || !lpcwstrKey[0])
        return NULL;
    bstrAll = ActionsAll(nCad);
    if (!bstrAll)
        return NULL;
    ActionEntry(bstrAll, 0, lpcwstrKey, NULL, &bstrBody);
    SysFreeString(bstrAll);
    if (bstrBody)
    {
        BSTR bstrClean = StripComments(bstrBody); // the ; comment lines are not part of the text
        SysFreeString(bstrBody);
        bstrBody = bstrClean;
        while (bstrBody && SysStringLen(bstrBody) > 0 && (bstrBody[SysStringLen(bstrBody) - 1] == L'\n' || bstrBody[SysStringLen(bstrBody) - 1] == L'\r' || bstrBody[SysStringLen(bstrBody) - 1] == L' ' || bstrBody[SysStringLen(bstrBody) - 1] == L'\t'))
        {
            BSTR bstrShort = SysAllocStringLen(bstrBody, SysStringLen(bstrBody) - 1);
            SysFreeString(bstrBody);
            bstrBody = bstrShort;
        }
        if (bstrBody && SysStringLen(bstrBody) == 0)
        {
            SysFreeString(bstrBody);
            bstrBody = NULL; // only comments: no text
        }
    }
    return bstrBody;
}

// The name of label number nIndex (0-based, in the order of the file), a new BSTR; NULL past the last.
BSTR CadLogic::ActionName(int nCad, int nIndex)
{
    BSTR bstrAll;
    BSTR bstrName = NULL;
    if (nIndex < 0)
        return NULL;
    bstrAll = ActionsAll(nCad);
    if (!bstrAll)
        return NULL;
    if (!ActionEntry(bstrAll, nIndex, NULL, &bstrName, NULL))
        bstrName = NULL;
    SysFreeString(bstrAll);
    return bstrName;
}

// The ext:, temp: and dir: settings of the CAD: the file extension of its documents (no dot), the pattern of what it leaves behind, and the name of
// its folder next to the workbook (the extension in capitals unless dir: says otherwise).
void CadLogic::CadExt(int nCad, wchar_t* lpwszOut, int nCap)
{
    lpwszOut[0] = 0;
    if (nCad >= 1 && nCad <= MAX_CADS)
        ReadCadText(nCad, L"Ext", L"", lpwszOut, nCap);
}

void CadLogic::CadTemp(int nCad, wchar_t* lpwszOut, int nCap)
{
    lpwszOut[0] = 0;
    if (nCad >= 1 && nCad <= MAX_CADS)
        ReadCadText(nCad, L"Temp", L"", lpwszOut, nCap);
}

void CadLogic::CadPlaceholder(int nCad, wchar_t* lpwszOut, int nCap)
{
    lpwszOut[0] = 0;
    if (nCad < 1 || nCad > MAX_CADS)
        return;
    ReadCadText(nCad, L"Placeholder", L"UnderConstruction.png", lpwszOut, nCap);
}

void CadLogic::CadWatermark(int nCad, wchar_t* lpwszOut, int nCap)
{
    lpwszOut[0] = 0;
    if (nCad < 1 || nCad > MAX_CADS)
        return;
    ReadCadText(nCad, L"Watermark", L"", lpwszOut, nCap);
}

void CadLogic::CadCopyright(int nCad, wchar_t* lpwszOut, int nCap)
{
    lpwszOut[0] = 0;
    if (nCad < 1 || nCad > MAX_CADS)
        return;
    ReadCadText(nCad, L"Copyright", L"", lpwszOut, nCap);
}

void CadLogic::CadDir(int nCad, wchar_t* lpwszOut, int nCap)
{
    wchar_t def[64];
    lpwszOut[0] = 0;
    if (nCad < 1 || nCad > MAX_CADS)
        return;
    CadExt(nCad, def, 64);
    CharUpperW(def); // the folder is the extension in capitals
    ReadCadText(nCad, L"Dir", def, lpwszOut, nCap);
}

// see the header.
BOOL CadLogic::ResolveForCad()
{
    wchar_t* lpwszExe = NULL;
    wchar_t dir[1024];
    if (m_nCad < 1 || m_nCad > MAX_CADS)
        return FALSE;
    CadPathText(m_nCad, dir, 1024);
    if (dir[0])
    {
        lpwszExe = ExeFromDir(dir, m_nCad);
        if (!IsFile(lpwszExe))
        {
            delete[] lpwszExe;
            lpwszExe = NULL;
            WriteRegDir(L"", m_nCad); // a path without the program: back to ""
        }
    }
    SetExe(lpwszExe); // the session program: the result, or none
    BOOL bFound = lpwszExe != NULL;
    delete[] lpwszExe;
    return bFound;
}

// Port and port callback.
void CadLogic::SetPort(long lPort)
{
    m_lPort = lPort;
}

// The function that finds a free port in a range (the control gives the one of Mcp2Com).
void CadLogic::SetFreePortFn(long (*pfn)(void*, long, long), void* ctx)
{
    m_pfnFreePort = pfn;
    m_pFreePortCtx = ctx;
}

// The port the CAD was told to listen on, 0 when none.
long CadLogic::Port() const
{
    return m_lPort;
}

// Where the CAD sits now (or the mode asked for before it was embedded).
long CadLogic::DockMode() const
{
    return m_bEmbedded ? m_lDockMode : m_lDockWant;
}

// Sets where the CAD sits: 0 in the control, 1 full (the sheet area, the tab bar stays free). It is temporary and not
// saved. Before the CAD is embedded the mode is kept and applied when it is.
BOOL CadLogic::SetDockMode(long lMode)
{
    if (lMode != 0 && lMode != 1)
        return FALSE;
    m_lDockWant = lMode;
    if (m_bEmbedded && m_hWndClip && IsWindow(m_hWndClip))
        ApplyDockMode(lMode);
    return TRUE;
}

// The next mode for a double-click: Full from the control, the control from Full.
long CadLogic::NextDockMode() const
{
    return m_lDockMode ? 0 : 1;
}

// Turns the CAD's window back into a top-level window (it may have been created as a child).
static void ReleaseChild(HWND hWnd)
{
    RECT wr;
    LONG lStyle;
    if (!hWnd || !IsWindow(hWnd))
        return;
    lStyle = GetWindowLongW(hWnd, GWL_STYLE);
    if (!(lStyle & WS_CHILD))
        return;
    GetWindowRect(hWnd, &wr);
    SetWindowLongW(hWnd, GWL_STYLE, lStyle & ~WS_CHILD);
    SetParent(hWnd, NULL);
    SetWindowPos(hWnd, NULL, wr.left, wr.top, 0, 0,
        SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS | SWP_FRAMECHANGED);
    if (IsIconic(hWnd))
        ShowWindow(hWnd, SW_RESTORE);
}

// Used to find where Excel's sheet tab bar and scroll bars begin, so the Full window does not
// cover them.
struct TabEdge
{
    HWND hWndHost;
    int nHostRight;
    int nHostBottom;
    int nX;
    int nY;
};

// Looks at the scroll bars (NUIScrollbar) and the tab/status control (XLCTL) of the sheet window
// and records the left-most vertical and top-most horizontal edge.
static BOOL CALLBACK TabEdgeProc(HWND hWnd, LPARAM lp)
{
    TabEdge* pEdge;
    wchar_t cls[32];
    wchar_t name[32];
    RECT rcBar;
    BOOL bHorz;
    BOOL bVert;
    pEdge = (TabEdge*)lp;
    if (GetParent(hWnd) != pEdge->hWndHost || !IsWindowVisible(hWnd))
        return TRUE;
    cls[0] = 0;
    GetClassNameW(hWnd, cls, 32);
    if (!GetWindowRect(hWnd, &rcBar) || rcBar.bottom <= rcBar.top)
        return TRUE;
    if (lstrcmpW(cls, L"NUIScrollbar") == 0)
    {
        name[0] = 0;
        GetWindowTextW(hWnd, name, 32);
        bHorz = lstrcmpW(name, L"Horizontal") == 0;
        bVert = lstrcmpW(name, L"Vertical") == 0;
        if (!bHorz && !bVert && name[0] == 0)
        {
            if ((rcBar.right - rcBar.left) > (rcBar.bottom - rcBar.top))
                bHorz = TRUE;
            else
                bVert = TRUE;
        }
        if (bHorz && rcBar.top < pEdge->nY)
            pEdge->nY = rcBar.top;
        if (bVert && rcBar.left < pEdge->nX)
            pEdge->nX = rcBar.left;
    }
    else if (lstrcmpW(cls, L"XLCTL") == 0 && rcBar.bottom == pEdge->nHostBottom && rcBar.top < pEdge->nY)
        pEdge->nY = rcBar.top;
    return TRUE;
}

// Window procedure of the clip window: it paints nothing (the child covers it), except during a CAD switch: then it shows the
// old program's last picture (a bitmap kept as the window property below) until the new program covers it.
static const wchar_t kClipPic[] = L"AxCADPic";

// Window procedure of the clip window: no background erase (the CAD covers it); it paints the kept last picture of the CAD (property kClipPic) while there
// is one, and frees that picture when it is destroyed.
static LRESULT CALLBACK ClipProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
    if (uMsg == WM_ERASEBKGND)
        return 1;
    if (uMsg == WM_PAINT)
    {
        HBITMAP hbm = (HBITMAP)GetPropW(hWnd, kClipPic);
        if (hbm)
        {
            PAINTSTRUCT ps;
            BITMAP bm;
            HDC hdc = BeginPaint(hWnd, &ps);
            HDC hMem = hdc ? CreateCompatibleDC(hdc) : NULL;
            if (hMem && GetObjectW(hbm, sizeof(bm), &bm))
            {
                HGDIOBJ hPrev = SelectObject(hMem, hbm);
                BitBlt(hdc, 0, 0, bm.bmWidth, bm.bmHeight, hMem, 0, 0, SRCCOPY);
                SelectObject(hMem, hPrev);
            }
            if (hMem)
                DeleteDC(hMem);
            EndPaint(hWnd, &ps);
            return 0;
        }
    }
    if (uMsg == WM_NCDESTROY)
    {
        HBITMAP hbm = (HBITMAP)RemovePropW(hWnd, kClipPic);
        if (hbm)
            DeleteObject(hbm);
    }
    return DefWindowProcW(hWnd, uMsg, wParam, lParam);
}

// see the header.
void CadLogic::KeepClipForSwitch()
{
    RECT rc;
    POINT pt;
    HDC hScr;
    HDC hMem;
    HBITMAP hbm;
    if (!m_bEmbedded || !m_hWndClip || !IsWindow(m_hWndClip) || !IsWindowVisible(m_hWndClip))
        return;
    if (!GetClientRect(m_hWndClip, &rc) || rc.right < 1 || rc.bottom < 1)
        return;
    pt.x = 0;
    pt.y = 0;
    ClientToScreen(m_hWndClip, &pt);
    hScr = GetDC(NULL);
    if (!hScr)
        return;
    hMem = CreateCompatibleDC(hScr);
    hbm = CreateCompatibleBitmap(hScr, rc.right, rc.bottom);
    if (hMem && hbm)
    {
        HGDIOBJ hPrev = SelectObject(hMem, hbm);
        BitBlt(hMem, 0, 0, rc.right, rc.bottom, hScr, pt.x, pt.y, SRCCOPY | CAPTUREBLT);
        SelectObject(hMem, hPrev);
        DropClipPicture();
        SetPropW(m_hWndClip, kClipPic, (HANDLE)hbm);
        m_bKeepClip = TRUE;
    }
    else if (hbm)
        DeleteObject(hbm);
    if (hMem)
        DeleteDC(hMem);
    ReleaseDC(NULL, hScr);
}

// see the header. The clip window is destroyed when no program is embedded in it (a switch whose new program did not start).
void CadLogic::DropClipPicture()
{
    HBITMAP hbm;
    if (!m_hWndClip || !IsWindow(m_hWndClip))
        return;
    hbm = (HBITMAP)RemovePropW(m_hWndClip, kClipPic);
    if (hbm)
        DeleteObject(hbm);
    if (!m_bEmbedded && !m_bKeepClip)
    {
        DestroyWindow(m_hWndClip);
        m_hWndClip = NULL;
    }
    else
        InvalidateRect(m_hWndClip, NULL, FALSE);
}

// see the header.
void CadLogic::RemoveCadWindows()
{
    m_bKeepClip = FALSE;
    DestroyEdge();
    if (m_hWndClip && IsWindow(m_hWndClip) && !m_bEmbedded)
    {
        DestroyWindow(m_hWndClip); // its picture property goes with it
        m_hWndClip = NULL;
    }
}

// Creates the clip window (class AxCADClip) as a child of the control, once.
BOOL CadLogic::EnsureClip()
{
    HMODULE hMod;
    WNDCLASSW wc;
    if (m_hWndClip && IsWindow(m_hWndClip))
        return TRUE;
    if (!m_hWnd)
        return FALSE;
    hMod = NULL;
    GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS | GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
        (LPCWSTR)ClipProc, &hMod);
    if (!GetClassInfoW(hMod, L"AxCADClip", &wc))
    {
        memset(&wc, 0, sizeof(wc));
        wc.lpfnWndProc = ClipProc;
        wc.hInstance = hMod;
        wc.lpszClassName = L"AxCADClip";
        if (!RegisterClassW(&wc))
            return FALSE;
    }
    m_hWndClip = CreateWindowExW(0, L"AxCADClip", NULL,
        WS_CHILD | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        0, 0, 0, 0, m_hWnd, NULL, hMod, NULL);
    return m_hWndClip != NULL;
}

// True when hWnd already sits at x, y with size w x h in hWndParent's client coordinates.
static BOOL SamePlace(HWND hWnd, HWND hWndParent, int x, int y, int w, int h)
{
    RECT rc;
    if (!GetWindowRect(hWnd, &rc))
        return FALSE;
    MapWindowPoints(NULL, hWndParent, (POINT*)&rc, 2);
    return rc.left == x && rc.top == y && rc.right - rc.left == w && rc.bottom - rc.top == h;
}

// Sizes the clip window and the CAD inside it. In Full window: it covers the sheet client area, the vertical
// scroll bar too. The height ends above the horizontal bar (the tab bar stays free). The CAD is placed offset by (-edge, -(caption + edge)) so its title bar and
// border fall outside the clip.
void CadLogic::FitEmbed()
{
    RECT rc;
    POINT pt;
    int nEdge;
    int nCap;
    int nLeft;
    int nTop;
    int nW;
    int nH;
    UINT uFlags;
    if (m_bFitting || !m_bEmbedded || !m_hWndClip || !m_hWndHost || !m_hWndSource)
        return;
    if (!IsWindow(m_hWndClip) || !IsWindow(m_hWndHost) || !IsWindow(m_hWndSource))
        return;
    nLeft = 0;
    nTop = 0;
    if (m_bSheet)
    {
        // Full: it starts at the sheet's left edge and covers the sheet client area.
        if (!GetClientRect(m_hWndHost, &rc))
            return;
        nW = rc.right;
        nH = rc.bottom - rc.top;
    }
    else
    {
        if (!GetClientRect(m_hWnd, &rc))
            return;
        nW = rc.right - rc.left;
        nH = rc.bottom - rc.top;
        if (m_nExtraPct > 0)
        {
            nH = MulDiv(nH, 100, 100 + m_nExtraPct); // Parts Images: the control is divided into equal cells (extra = 100 for each part), the CAD takes one
            if (m_nCell > m_nExtraPct / 100)
                m_nCell = m_nExtraPct / 100;
            nTop = m_nCell * nH;
        }
        else
            m_nCell = 0;
    }
    nEdge = 10;
    nCap = GetSystemMetrics(SM_CYCAPTION);
    if (m_bSheet)
    {
        TabEdge edge;
        RECT rcHost;
        int nTab;
        edge.hWndHost = m_hWndHost;
        edge.nX = 0;
        edge.nY = 0;
        edge.nHostRight = 0;
        edge.nHostBottom = 0;
        if (GetWindowRect(m_hWndHost, &rcHost))
        {
            edge.nHostRight = rcHost.right;
            edge.nHostBottom = rcHost.bottom;
            edge.nX = rcHost.right;
            edge.nY = rcHost.bottom;
            EnumChildWindows(m_hWndHost, TabEdgeProc, (LPARAM)&edge);
        }
        pt.x = edge.nX;
        pt.y = edge.nY;
        nTab = nH;
        if (ScreenToClient(m_hWndHost, &pt))
        {
            if (edge.nY < edge.nHostBottom)
                nTab = pt.y - nTop;
        }
        if (nTab > 0 && nTab < nH)
            nH = nTab;
        else
            nH -= nCap + nEdge;
    }
    if (nW < 1 || nH < 1)
        return;
    // Excel sends many messages while it scrolls or moves between rows, and each one
    // lands here. Touch a window only when it is not already where it should be, and
    // show or hide the clip window only when its visibility really changes. Moving,
    // reframing and repainting on every message is what made the CAD flicker.
    BOOL bWantShow = (m_bOwnHost && m_bSheet)
        ? (IsWindowVisible(m_hWndHost) && !IsIconic(GetAncestor(m_hWndHost, GA_ROOT)))
        : IsWindowVisible(m_hWnd);
    // In Full window, the CAD does not depend on the control's own window.
    // Excel hides and shows that window for a moment whenever the selection moves to
    // another row or the sheet scrolls, and following it made the CAD vanish and
    // come back. Keep the CAD shown through short blips and hide it only if the
    // control stays hidden (another sheet, for instance) for a moment.
    if (m_bSheet && !m_bOwnHost)
    {
        if (bWantShow)
        {
            if (m_bHidePending)
                KillTimer(m_hWnd, kHideTimer);
            m_bHidePending = FALSE;
            m_bCtlGone = FALSE;
        }
        else
        {
            if (!m_bCtlGone && !m_bHidePending && (GetWindowLongW(m_hWndClip, GWL_STYLE) & WS_VISIBLE))
                m_bHidePending = SetTimer(m_hWnd, kHideTimer, 300, NULL) != 0;
            bWantShow = !m_bCtlGone && IsWindowVisible(m_hWndHost) &&
                (GetWindowLongW(m_hWndClip, GWL_STYLE) & WS_VISIBLE) != 0;
        }
    }
    BOOL bIsShown = (GetWindowLongW(m_hWndClip, GWL_STYLE) & WS_VISIBLE) != 0;
    BOOL bChanged = FALSE;
    uFlags = SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOCOPYBITS;
    if (bWantShow && !bIsShown)
        uFlags |= SWP_SHOWWINDOW;
    else if (!bWantShow && bIsShown)
        uFlags |= SWP_HIDEWINDOW;
    m_bFitting = TRUE;
    if ((uFlags & (SWP_SHOWWINDOW | SWP_HIDEWINDOW)) || !SamePlace(m_hWndClip, m_hWndHost, nLeft, nTop, nW, nH))
    {
        SetWindowPos(m_hWndClip, NULL, nLeft, nTop, nW, nH, uFlags);
        bChanged = TRUE;
    }
    if (!SamePlace(m_hWndSource, m_hWndClip, -nEdge, -(nCap + nEdge), nW + nEdge * 2, nH + nCap + nEdge * 2))
    {
        SetWindowPos(m_hWndSource, NULL, -nEdge, -(nCap + nEdge), nW + nEdge * 2, nH + nCap + nEdge * 2,
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED | SWP_SHOWWINDOW | SWP_NOCOPYBITS);
        bChanged = TRUE;
    }
    if (m_bSheet && !m_bOwnHost)
        WatchBars();
    m_bFitting = FALSE;
    if (bChanged)
        RedrawWindow(m_hWndClip, NULL, NULL, RDW_INVALIDATE | RDW_UPDATENOW);
    if (bWantShow)
        PlaceEdge();
    else
        HideEdge();
}

// The sheet window: the nearest ancestor of class "EXCEL7".
HWND CadLogic::SheetHost()
{
    HWND hWndWalk;
    wchar_t cls[32];
    hWndWalk = m_hWnd;
    while (hWndWalk)
    {
        cls[0] = 0;
        GetClassNameW(hWndWalk, cls, 32);
        if (lstrcmpW(cls, L"EXCEL7") == 0)
            return hWndWalk;
        hWndWalk = GetParent(hWndWalk);
    }
    return NULL;
}

// The edge strip: hide it, destroy it.
void CadLogic::HideEdge()
{
    if (m_hWndEdge)
        ShowWindow(m_hWndEdge, SW_HIDE);
}

// Destroys the edge strip (see HideEdge).
void CadLogic::DestroyEdge()
{
    if (!m_hWndEdge)
        return;
    DestroyWindow(m_hWndEdge);
    m_hWndEdge = NULL;
}

// Window procedure of the edge strip: a double-click toggles the embed, the cursor shows a cross
// (Full window) or four arrows.
LRESULT CALLBACK CadLogic::EdgeProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam)
{
    CadLogic* pLogic;
    if (uMsg == WM_NCCREATE)
    {
        SetWindowLongPtrW(hWnd, GWLP_USERDATA, (LONG_PTR)((CREATESTRUCTW*)lParam)->lpCreateParams);
        return DefWindowProcW(hWnd, uMsg, wParam, lParam);
    }
    if (uMsg == WM_SETCURSOR || uMsg == WM_MOUSEMOVE)
    {
        pLogic = (CadLogic*)GetWindowLongPtrW(hWnd, GWLP_USERDATA);
        SetCursor(LoadCursorW(NULL, pLogic && pLogic->m_bSheet ? IDC_CROSS : IDC_SIZEALL));
        return TRUE;
    }
    if (uMsg == WM_LBUTTONDBLCLK)
    {
        pLogic = (CadLogic*)GetWindowLongPtrW(hWnd, GWLP_USERDATA);
        if (pLogic)
            pLogic->ToggleEmbed();
        return 0;
    }
    if (uMsg == WM_LBUTTONDOWN) // a click stops a running simulation (the control ignores the message when none runs)
    {
        pLogic = (CadLogic*)GetWindowLongPtrW(hWnd, GWLP_USERDATA);
        if (pLogic && pLogic->m_hWnd)
            PostMessageW(pLogic->m_hWnd, WM_APP_CAD_STOPSIM, 0, 0);
        return 0;
    }
    if (uMsg == WM_RBUTTONDOWN) // the control shows the CAD menu (choose the CAD, CAD Config)
    {
        pLogic = (CadLogic*)GetWindowLongPtrW(hWnd, GWLP_USERDATA);
        if (pLogic && pLogic->m_hWnd)
            PostMessageW(pLogic->m_hWnd, WM_APP_CAD_MENU, 0, 0);
        return 0;
    }
    if (uMsg == WM_ERASEBKGND)
        return 1;
    return DefWindowProcW(hWnd, uMsg, wParam, lParam);
}

// Creates and positions the 8 pixel transparent strip along the top of the clip window. It is a
// layered popup (alpha 1) owned by Excel's top-level window, so it stays above Excel only and hides
// when Excel is minimised. In standalone mode it is owned by the frame.
void CadLogic::PlaceEdge()
{
    RECT rc;
    POINT pt;
    int nW;
    HMODULE hMod;
    WNDCLASSW wc;
    if (!m_bEmbedded || !m_hWndClip || !IsWindow(m_hWndClip))
        return;
    if (!GetClientRect(m_hWndClip, &rc))
        return;
    nW = rc.right - rc.left;
    if (rc.bottom - rc.top < 1)
        return;
    pt.x = 0;
    pt.y = 0;
    if (!ClientToScreen(m_hWndClip, &pt))
        return;
    if (nW < 1)
        return;
    if (!m_hWndEdge)
    {
        hMod = NULL;
        GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS | GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
            (LPCWSTR)EdgeProc, &hMod);
        if (!GetClassInfoW(hMod, L"AxCADEdge", &wc))
        {
            memset(&wc, 0, sizeof(wc));
            wc.style = CS_DBLCLKS;
            wc.lpfnWndProc = EdgeProc;
            wc.hInstance = hMod;
            wc.hCursor = LoadCursorW(NULL, IDC_SIZEALL);
            wc.lpszClassName = L"AxCADEdge";
            if (!RegisterClassW(&wc))
                return;
        }
        // Owned by Excel's top-level window, so it stays above Excel only: it does
        // not float over other applications and it hides when Excel is minimized.
        // In Full window in another application's window (SetApp) the owner is that window's top-level.
        HWND hWndOwner = (m_bOwnHost && m_bSheet && m_hWndHost) ? GetAncestor(m_hWndHost, GA_ROOT) : GetAncestor(m_hWnd, GA_ROOT);
        DWORD dwEdgeEx = WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_LAYERED;
        if (!hWndOwner)
            dwEdgeEx |= WS_EX_TOPMOST;
        m_hWndEdge = CreateWindowExW(
            dwEdgeEx,
            L"AxCADEdge", NULL, WS_POPUP,
            pt.x, pt.y, nW, 8, hWndOwner, NULL, hMod, this);
        if (!m_hWndEdge)
            return;
        SetLayeredWindowAttributes(m_hWndEdge, 0, 1, LWA_ALPHA);
    }
    RECT rcEdge;
    if (!IsWindowVisible(m_hWndEdge) || !GetWindowRect(m_hWndEdge, &rcEdge) ||
        rcEdge.left != pt.x || rcEdge.top != pt.y || rcEdge.right - rcEdge.left != nW || rcEdge.bottom - rcEdge.top != 8)
        SetWindowPos(m_hWndEdge, NULL, pt.x, pt.y, nW, 8, SWP_NOACTIVATE | SWP_NOZORDER | SWP_SHOWWINDOW);
    if (GetCursorPos(&pt))
    {
        if (WindowFromPoint(pt) == m_hWndEdge)
            SetCursor(LoadCursorW(NULL, m_bSheet ? IDC_CROSS : IDC_SIZEALL));
    }
}

// Subclasses the sheet's scroll bars (and the XLCTL window): when one shows, hides or moves, the
// layout is recomputed.
BOOL CALLBACK CadLogic::WatchBarProc(HWND hWnd, LPARAM lp)
{
    CadLogic* pLogic;
    wchar_t cls[32];
    pLogic = (CadLogic*)lp;
    if (!pLogic->m_hWndHost || GetParent(hWnd) != pLogic->m_hWndHost)
        return TRUE;
    cls[0] = 0;
    GetClassNameW(hWnd, cls, 32);
    if (lstrcmpW(cls, L"NUIScrollbar") != 0 && lstrcmpW(cls, L"XLCTL") != 0)
        return TRUE;
    SetWindowSubclass(hWnd, BarProc, (UINT_PTR)pLogic, (DWORD_PTR)pLogic);
    return TRUE;
}

// EnumChildWindows callback: removes the bar subclass (BarProc) from a child of the sheet window.
BOOL CALLBACK CadLogic::UnwatchBarProc(HWND hWnd, LPARAM lp)
{
    CadLogic* pLogic;
    pLogic = (CadLogic*)lp;
    RemoveWindowSubclass(hWnd, BarProc, (UINT_PTR)pLogic);
    return TRUE;
}

// Subclass the scroll bars of the sheet window.
void CadLogic::WatchBars()
{
    if (!m_bSheet || !m_hWndHost || m_hWndHost == m_hWnd)
        return;
    EnumChildWindows(m_hWndHost, WatchBarProc, (LPARAM)this);
}

// Subclass procedure of a scroll bar.
LRESULT CALLBACK CadLogic::BarProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData)
{
    CadLogic* pLogic;
    if (uMsg == WM_NCDESTROY)
    {
        RemoveWindowSubclass(hWnd, BarProc, uIdSubclass);
        return DefSubclassProc(hWnd, uMsg, wParam, lParam);
    }
    if (uMsg == WM_SHOWWINDOW || uMsg == WM_WINDOWPOSCHANGED)
    {
        pLogic = (CadLogic*)dwRefData;
        if (pLogic && pLogic->m_bSheet && !pLogic->m_bFitting)
            pLogic->FitEmbed();
    }
    return DefSubclassProc(hWnd, uMsg, wParam, lParam);
}

// Subclassing of the sheet window and its bars: remove, add.
void CadLogic::UnwatchSheet()
{
    if (!m_hWndHost || m_hWndHost == m_hWnd)
        return;
    EnumChildWindows(m_hWndHost, UnwatchBarProc, (LPARAM)this);
    RemoveWindowSubclass(m_hWndHost, HostSizeProc, (UINT_PTR)this);
}

// In Full window: subclasses the sheet window to follow its size and moves (HostSizeProc); UnwatchSheet undoes it.
void CadLogic::WatchSheet()
{
    if (!m_bSheet || !m_hWndHost || m_hWndHost == m_hWnd)
        return;
    SetWindowSubclass(m_hWndHost, HostSizeProc, (UINT_PTR)this, (DWORD_PTR)this);
}

// Subclass procedure of the sheet window: size changes refit the CAD, moves reposition the
// strip, children created or destroyed refit it again. When the sheet window is destroyed, the host
// pointer is forgotten.
LRESULT CALLBACK CadLogic::HostSizeProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData)
{
    CadLogic* pLogic;
    if (uMsg == WM_SIZE)
    {
        pLogic = (CadLogic*)dwRefData;
        if (pLogic)
            pLogic->FitEmbed();
    }
    if (uMsg == WM_MOVE)
    {
        pLogic = (CadLogic*)dwRefData;
        if (pLogic)
            pLogic->PlaceEdge();
    }
    if (uMsg == WM_PARENTNOTIFY && (LOWORD(wParam) == WM_CREATE || LOWORD(wParam) == WM_DESTROY))
    {
        pLogic = (CadLogic*)dwRefData;
        if (pLogic && pLogic->m_bSheet && !pLogic->m_bFitting)
            pLogic->FitEmbed();
    }
    if (uMsg == WM_NCDESTROY)
    {
        RemoveWindowSubclass(hWnd, HostSizeProc, uIdSubclass);
        pLogic = (CadLogic*)dwRefData;
        if (pLogic && pLogic->m_hWndHost == hWnd)
            pLogic->m_hWndHost = NULL;
    }
    return DefSubclassProc(hWnd, uMsg, wParam, lParam);
}

// Click-to-focus. The CAD is a window of another process placed inside Excel's
// window tree. Mouse messages go straight to it, so the control never sees them, and
// after a click on a cell Excel keeps the focus and the CAD ignores clicks. A
// low-level mouse hook, installed only while the CAD is embedded, notices a left
// or right button press over the CAD and moves the focus to it before the click
// is delivered. It never swallows or changes the click.
struct FocusTarget
{
    HWND hWndSC;
    HWND hWndCtrl;
    CadLogic* pLogic;
};

// The shared low-level mouse hook and its targets.
static HHOOK g_hFocusHook = NULL;
static FocusTarget g_focusTargets[16];

// Hook procedure: on a left or right button press over an embedded CAD window, give it the
// keyboard focus first. The click itself is never changed or swallowed.
static LRESULT CALLBACK FocusMouseProc(int nCode, WPARAM wParam, LPARAM lParam)
{
    if (nCode == HC_ACTION && (wParam == WM_LBUTTONDOWN || wParam == WM_RBUTTONDOWN))
    {
        const MSLLHOOKSTRUCT* ms = (const MSLLHOOKSTRUCT*)lParam;
        HWND hWndUnder = WindowFromPoint(ms->pt);
        if (hWndUnder)
        {
            for (int nI = 0; nI < 16; nI++)
            {
                HWND hWndSC = g_focusTargets[nI].hWndSC;
                if (!hWndSC)
                    continue;
                if (hWndUnder == hWndSC || IsChild(hWndSC, hWndUnder))
                {
                    // Set the focus now, before the click is delivered, so the CAD
                    // sees the first click with the focus already in place.
                    if (g_focusTargets[nI].pLogic)
                    {
                        g_focusTargets[nI].pLogic->FocusSource();
                        if (wParam == WM_LBUTTONDOWN)
                            g_focusTargets[nI].pLogic->EdgeDown(ms->pt, ms->time);
                    }
                    break;
                }
            }
        }
    }
    return CallNextHookEx(g_hFocusHook, nCode, wParam, lParam);
}

// Registers a target; the hook is installed with the first one.
static void InstallFocusHook(CadLogic* pLogic, HWND hWndControl, HWND hWndCad)
{
    int nSlot = -1;
    if (!hWndControl || !hWndCad)
        return;
    for (int nI = 0; nI < 16; nI++)
    {
        if (g_focusTargets[nI].hWndCtrl == hWndControl)
        {
            nSlot = nI;
            break;
        }
        if (nSlot < 0 && !g_focusTargets[nI].hWndSC)
            nSlot = nI;
    }
    if (nSlot < 0)
        return;
    g_focusTargets[nSlot].hWndSC = hWndCad;
    g_focusTargets[nSlot].hWndCtrl = hWndControl;
    g_focusTargets[nSlot].pLogic = pLogic;
    if (g_hFocusHook)
        return;
    HMODULE hMod = NULL;
    GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS | GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
        (LPCWSTR)FocusMouseProc, &hMod);
    g_hFocusHook = SetWindowsHookExW(WH_MOUSE_LL, FocusMouseProc, hMod, 0);
}

// Removes a target; the hook is removed with the last one.
static void RemoveFocusHook(HWND hWndControl)
{
    BOOL bAny = FALSE;
    for (int nI = 0; nI < 16; nI++)
    {
        if (g_focusTargets[nI].hWndCtrl == hWndControl)
        {
            g_focusTargets[nI].hWndSC = NULL;
            g_focusTargets[nI].hWndCtrl = NULL;
            g_focusTargets[nI].pLogic = NULL;
        }
        else if (g_focusTargets[nI].hWndSC)
            bAny = TRUE;
    }
    if (bAny || !g_hFocusHook)
        return;
    UnhookWindowsHookEx(g_hFocusHook);
    g_hFocusHook = NULL;
}

// Raises the CAD, makes Excel's top-level window the foreground window and moves the focus into
// the CAD.
void CadLogic::FocusSource()
{
    if (!m_bEmbedded || !m_hWndSource || !IsWindow(m_hWndSource))
        return;
    // The classic sequence: bring the CAD to the top of its siblings, make Excel's
    // top-level window the foreground window, then move the focus into the CAD.
    HWND hWndRoot = GetAncestor(m_hWndSource, GA_ROOT);
    BOOL bForeground = !hWndRoot || GetForegroundWindow() == hWndRoot;
    if (bForeground && GetFocus() == m_hWndSource)
        return;
    if (m_hWndClip && IsWindow(m_hWndClip))
        BringWindowToTop(m_hWndClip);
    BringWindowToTop(m_hWndSource);
    if (hWndRoot)
        SetForegroundWindow(hWndRoot);
    SetFocus(m_hWndSource);
}

// After a call to the CAD (Fusion leaves the foreground and the input with itself, or with nobody, after a build): Excel's top-level window
// is made the active and foreground window again, on top and with the focus, so Excel takes the clicks. Everything that can be done:
//  1. the input is joined for a moment to the thread that holds the foreground (the way around the foreground lock; the CAD's thread is
//     joined already while it is embedded),
//  2. BringWindowToTop, SetActiveWindow, SetForegroundWindow and SetFocus on Excel's frame,
//  3. when Windows still refused the foreground: the frame is minimized and restored, which is what the user does by hand.
// Only while the CAD is embedded and Excel is not minimized, and only when the foreground window is nobody's, the CAD's or Excel's: a window
// of another program that the user switched to is left alone.
void CadLogic::ReclaimForeground()
{
    HWND hWndRoot;
    HWND hWndFg;
    DWORD dwFg = 0;
    DWORD dwRoot = 0;
    DWORD dwCad = 0;
    DWORD dwMe = GetCurrentThreadId();
    DWORD dwFgTid = 0;
    BOOL bJoined = FALSE;
    if (!m_bEmbedded || !m_hWndSource || !IsWindow(m_hWndSource))
        return;
    hWndRoot = GetAncestor(m_hWndSource, GA_ROOT);
    if (!hWndRoot || hWndRoot == m_hWndSource || IsIconic(hWndRoot))
        return;
    hWndFg = GetForegroundWindow();
    if (hWndFg && hWndFg != hWndRoot)
    {
        dwFgTid = GetWindowThreadProcessId(hWndFg, &dwFg);
        GetWindowThreadProcessId(hWndRoot, &dwRoot);
        GetWindowThreadProcessId(m_hWndSource, &dwCad);
        if (dwFg != dwRoot && dwFg != dwCad)
            return;
        if (dwFgTid && dwFgTid != dwMe && dwFgTid != m_dwAttachedTid)
            bJoined = AttachThreadInput(dwMe, dwFgTid, TRUE);
    }
    BringWindowToTop(hWndRoot);
    SetActiveWindow(hWndRoot);
    SetForegroundWindow(hWndRoot);
    SetFocus(hWndRoot);
    if (bJoined)
        AttachThreadInput(dwMe, dwFgTid, FALSE);
    if (GetForegroundWindow() != hWndRoot)
    {
        ShowWindow(hWndRoot, SW_MINIMIZE);
        ShowWindow(hWndRoot, SW_RESTORE);
        SetForegroundWindow(hWndRoot);
    }
}

// Undoes the embedding: stops watching, destroys the strip and hook, detaches the input queues,
// restores the CAD's original styles and position and destroys the clip window.
void CadLogic::ReleaseEmbed()
{
    int nW;
    int nH;
    if (!m_bEmbedded)
        return;
    UnwatchSheet();
    DestroyEdge();
    RemoveFocusHook(m_hWnd);
    KillTimer(m_hWnd, kHideTimer);
    KillTimer(m_hWnd, kPollTimer);
    if (m_dwAppTid)
    {
        AttachThreadInput(GetCurrentThreadId(), m_dwAppTid, FALSE);
        m_dwAppTid = 0;
    }
    m_bHidePending = FALSE;
    m_bCtlGone = FALSE;
    if (m_dwAttachedTid)
    {
        AttachThreadInput(GetCurrentThreadId(), m_dwAttachedTid, FALSE);
        m_dwAttachedTid = 0;
    }
    m_bEmbedded = FALSE;
    m_bSheet = FALSE;
    m_lDockMode = 0;
    m_hWndHost = NULL;
    if (m_hWndSource && IsWindow(m_hWndSource))
    {
        if (m_bClosed || m_bQuiet) // hide first, then reparent: nothing of the closing program is seen as a top-level window
            ShowWindow(m_hWndSource, SW_HIDE);
        SetWindowLongW(m_hWndSource, GWL_STYLE, m_lSavedStyle);
        SetWindowLongW(m_hWndSource, GWL_EXSTYLE, m_lParkEx);
        SetParent(m_hWndSource, NULL);
        nW = m_park.right - m_park.left;
        nH = m_park.bottom - m_park.top;
        if (nW < 1)
            nW = 1;
        if (nH < 1)
            nH = 1;
        SetWindowPos(m_hWndSource, NULL, m_park.left, m_park.top, nW, nH, SWP_NOZORDER | SWP_NOACTIVATE | (m_bClosed || m_bQuiet ? 0 : SWP_SHOWWINDOW));
    }
    if (m_hWndClip && !m_bKeepClip) // a CAD switch keeps it, with the old picture
    {
        DestroyWindow(m_hWndClip);
        m_hWndClip = NULL;
    }
}

// Reparents the CAD into the clip window: its popup and thick-frame styles are replaced by
// WS_CHILD, and its input queue is joined to ours with AttachThreadInput. Without the join SetFocus
// into the other process's window fails. The join stays for as long as the window is embedded.
BOOL CadLogic::AttachSource()
{
    LONG lStyle;
    LONG lEx;
    if (!m_hWndSource || !IsWindow(m_hWndSource) || !m_hWndClip || !IsWindow(m_hWndClip))
        return FALSE;
    if (!GetWindowRect(m_hWndSource, &m_park))
        return FALSE;
    m_lSavedStyle = GetWindowLongW(m_hWndSource, GWL_STYLE);
    m_lParkEx = GetWindowLongW(m_hWndSource, GWL_EXSTYLE);
    ShowWindow(m_hWndSource, SW_HIDE);
    SetParent(m_hWndSource, NULL);
    SetParent(m_hWndSource, m_hWndClip);
    lStyle = (m_lSavedStyle & ~(WS_POPUP | WS_THICKFRAME)) | WS_CHILD | WS_VISIBLE;
    SetWindowLongW(m_hWndSource, GWL_STYLE, lStyle);
    lEx = (m_lParkEx | WS_EX_APPWINDOW) & ~WS_EX_TOOLWINDOW;
    SetWindowLongW(m_hWndSource, GWL_EXSTYLE, lEx);
    SetWindowPos(m_hWndSource, NULL, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED | SWP_SHOWWINDOW);
    // The CAD is a window of another process, and Windows did not join its input
    // queue to ours (it became a child by a style change after SetParent). Without
    // the join SetFocus into it fails. Join them once for as long as it is embedded;
    // a short attach followed by a detach breaks the link after the first click.
    DWORD dwThem = GetWindowThreadProcessId(m_hWndSource, NULL);
    if (dwThem && dwThem != GetCurrentThreadId() && m_dwAttachedTid != dwThem)
    {
        if (m_dwAttachedTid)
            AttachThreadInput(GetCurrentThreadId(), m_dwAttachedTid, FALSE);
        if (AttachThreadInput(GetCurrentThreadId(), dwThem, TRUE))
            m_dwAttachedTid = dwThem;
    }
    InstallFocusHook(this, m_hWnd, m_hWndSource);
    return TRUE;
}

// Sets the function called when the CAD goes into or out of Full window (see ApplyDockMode).
void CadLogic::SetDockNotify(void (*pfn)(void*, long), void* ctx)
{
    m_pfnDock = pfn;
    m_pDockCtx = ctx;
}

// Moves the clip window (and the CAD in it) to the host for a mode: 0 the control, 1 Full window (the whole sheet). Falls back to the control if the sheet
// window is not found. Notifies the control when the mode changed.
void CadLogic::ApplyDockMode(long lMode)
{
    HWND hWndHost;
    long lOld = m_lDockMode;
    if (m_bEmbedded)
        UnwatchSheet();
    m_lDockMode = lMode;
    m_bSheet = lMode != 0;
    hWndHost = m_bSheet ? SheetHost() : m_hWnd;
    if (!hWndHost)
    {
        m_lDockMode = 0;
        m_bSheet = FALSE;
        hWndHost = m_hWnd;
    }
    HideEdge();
    ShowWindow(m_hWndClip, SW_HIDE);
    SetParent(m_hWndClip, NULL);
    SetParent(m_hWndClip, hWndHost);
    m_hWndHost = hWndHost;
    m_bEmbedded = TRUE;
    WatchSheet();
    FitEmbed();
    if (m_lDockMode != lOld && m_pfnDock)
        m_pfnDock(m_pDockCtx, m_lDockMode);
}

// Standalone mode: m_hWnd is our own frame window (see CAxView::InitStandalone).
void CadLogic::SetOwnHost(BOOL bOwn)
{
    m_bOwnHost = bOwn;
}

// Releases the embedding (the CAD becomes a top-level window again) and hides the frame.
void CadLogic::DetachHost()
{
    if (m_bEmbedded)
        ReleaseEmbed();
    if (m_hWnd && IsWindow(m_hWnd))
        ShowWindow(m_hWnd, SW_HIDE);
}

// Standalone Full window: moves the frame to the work area of its monitor.
static void PlaceFrame(HWND hWnd)
{
    MONITORINFO mi;
    memset(&mi, 0, sizeof(mi));
    mi.cbSize = sizeof(mi);
    if (!GetMonitorInfoW(MonitorFromWindow(hWnd, MONITOR_DEFAULTTONEAREST), &mi))
        return;
    SetWindowPos(hWnd, NULL, mi.rcWork.left, mi.rcWork.top, mi.rcWork.right - mi.rcWork.left, mi.rcWork.bottom - mi.rcWork.top, SWP_NOZORDER | SWP_NOACTIVATE);
}

// Standalone: 0 = the CAD on its own and the frame hidden; 1 = Full window.
// Without an application (SetAppWindows) it sits in the frame, which is shown and placed on the screen over the full
// work area. With one, it sits in that application's window instead, all of it, and the frame stays hidden. When the CAD is
// not up yet, the mode is only remembered; OnReady applies it.
BOOL CadLogic::SetHostDock(long lMode, BOOL bNotify)
{
    long lOld = m_lDockMode;
    if (lMode != 0 && lMode != 1)
        return FALSE;
    m_lDockWant = lMode;
    if (lMode == 0)
        DetachHost();
    else
    {
        if (!m_hWndSource || !IsWindow(m_hWndSource) || !m_hWnd || !IsWindow(m_hWnd))
            return TRUE;
        if (!EnsureClip())
            return FALSE;
        if (!m_bEmbedded && !AttachSource())
            return FALSE;
        HWND hWndSheet = (m_hWndAppHost && IsWindow(m_hWndAppHost)) ? m_hWndAppHost : NULL;
        m_lDockMode = lMode;
        m_bEmbedded = TRUE;
        if (hWndSheet)
        {
            // Full window over the window of the application the client named (SetApp). The CAD and the clip
            // window are children of it, the frame stays hidden. Excel's thread joins our input
            // queue, as the CAD's does, so focus and keyboard work across the processes.
            if (m_hWndHost != hWndSheet)
            {
                HideEdge();
                ShowWindow(m_hWndClip, SW_HIDE);
                SetParent(m_hWndClip, NULL);
                SetParent(m_hWndClip, hWndSheet);
            }
            m_hWndHost = hWndSheet;
            m_bSheet = TRUE;
            ShowWindow(m_hWnd, SW_HIDE);
            DWORD dwXl = GetWindowThreadProcessId(hWndSheet, NULL);
            if (dwXl && dwXl != GetCurrentThreadId() && m_dwAppTid != dwXl)
            {
                if (m_dwAppTid)
                    AttachThreadInput(GetCurrentThreadId(), m_dwAppTid, FALSE);
                if (AttachThreadInput(GetCurrentThreadId(), dwXl, TRUE))
                    m_dwAppTid = dwXl;
            }
            SetTimer(m_hWnd, kPollTimer, 250, NULL);
        }
        else
        {
            if (m_hWndHost != m_hWnd)
            {
                ShowWindow(m_hWndClip, SW_HIDE);
                SetParent(m_hWndClip, NULL);
                SetParent(m_hWndClip, m_hWnd);
            }
            m_hWndHost = m_hWnd;
            m_bSheet = FALSE;
            KillTimer(m_hWnd, kPollTimer);
            ShowWindow(m_hWnd, SW_SHOWNORMAL);
            PlaceFrame(m_hWnd);
        }
        FitEmbed();
    }
    if (bNotify && m_lDockMode != lOld && m_pfnDock)
        m_pfnDock(m_pDockCtx, m_lDockMode);
    return TRUE;
}

// The first EXCEL7 window below hWnd that is visible.
static BOOL CALLBACK FindExcel7Proc(HWND hWnd, LPARAM lp)
{
    wchar_t cls[16];
    cls[0] = 0;
    GetClassNameW(hWnd, cls, 16);
    if (lstrcmpW(cls, L"EXCEL7") == 0 && IsWindowVisible(hWnd))
    {
        *(HWND*)lp = hWnd;
        return FALSE;
    }
    return TRUE;
}

// Stores the window Full window covers. hWndWindow is the application's active window (Window.Hwnd),
// hWndMain the application's own main window (Application.Hwnd); either may be NULL. For Excel the
// workbook window, class EXCEL7, is wanted: it is taken from hWndWindow, or searched below it, or
// below hWndMain. Any other application, or an Excel without such a window, uses hWndWindow,
// or else hWndMain, as it is. Only the handle is stored; the frame thread applies it.
void CadLogic::SetAppWindows(HWND hWndMain, HWND hWndWindow)
{
    HWND hWndFound = NULL;
    wchar_t cls[16];
    if (hWndWindow && !IsWindow(hWndWindow))
        hWndWindow = NULL;
    if (hWndMain && !IsWindow(hWndMain))
        hWndMain = NULL;
    if (hWndWindow)
    {
        cls[0] = 0;
        GetClassNameW(hWndWindow, cls, 16);
        if (lstrcmpW(cls, L"EXCEL7") == 0)
            hWndFound = hWndWindow;
        else
            EnumChildWindows(hWndWindow, FindExcel7Proc, (LPARAM)&hWndFound);
    }
    if (!hWndFound && hWndMain && !hWndWindow)
        EnumChildWindows(hWndMain, FindExcel7Proc, (LPARAM)&hWndFound);
    if (!hWndFound)
        hWndFound = hWndWindow ? hWndWindow : hWndMain;
    m_hWndAppHost = hWndFound;
}

// Frame thread timer while in Full window in an application: its window is in another thread, possibly another
// process, so its size changes cannot be subclassed. The layout is refitted every 250 ms (FitEmbed
// touches a window only when it really moved). When the sheet window is gone the CAD goes back to
// running on its own.
void CadLogic::OnPollTimer(UINT_PTR id)
{
    if (id != kPollTimer)
        return;
    if (!m_bEmbedded || !m_bOwnHost || !m_bSheet)
    {
        KillTimer(m_hWnd, kPollTimer);
        return;
    }
    if (!m_hWndHost || !IsWindow(m_hWndHost))
    {
        SetHostDock(0, TRUE);
        return;
    }
    FitEmbed();
}

// Mouse hook (see FocusMouseProc): a left-button press over the CAD. In Full window in an application the edge
// strip normally takes the double-click. This is the fallback while the strip is not shown (it could not be
// created): two presses within the double-click time on the top 8 pixels count as the double-click.
void CadLogic::EdgeDown(POINT pt, DWORD dwTime)
{
    RECT rc;
    if (!m_bOwnHost || !m_bSheet || !m_hWndClip || !m_hWnd)
        return;
    if (m_hWndEdge && IsWindowVisible(m_hWndEdge)) // the strip takes the double-click itself
        return;
    if (!GetWindowRect(m_hWndClip, &rc) || pt.x < rc.left || pt.x >= rc.right || pt.y < rc.top || pt.y >= rc.top + 8)
    {
        m_dwEdgeTime = 0;
        return;
    }
    int nDx = pt.x - m_ptEdge.x;
    int nDy = pt.y - m_ptEdge.y;
    if (nDx < 0)
        nDx = -nDx;
    if (nDy < 0)
        nDy = -nDy;
    if (m_dwEdgeTime && dwTime - m_dwEdgeTime <= GetDoubleClickTime() &&
        nDx <= GetSystemMetrics(SM_CXDOUBLECLK) && nDy <= GetSystemMetrics(SM_CYDOUBLECLK))
    {
        m_dwEdgeTime = 0;
        PostMessageW(m_hWnd, WM_APP_CAD_EDGE, 0, 0);
        return;
    }
    m_dwEdgeTime = dwTime ? dwTime : 1;
    m_ptEdge = pt;
}

// The first call embeds the CAD in the control. After that it is the
// double-click: the control and Full take turns.
void CadLogic::ToggleEmbed()
{
    if (!m_hWndSource || !IsWindow(m_hWndSource))
    {
        OutputDebugStringW(L"AxCAD: ToggleEmbed: no source window\n");
        return;
    }
    if (!m_hWnd)
    {
        OutputDebugStringW(L"AxCAD: ToggleEmbed: no control window\n");
        return;
    }
    if (m_bOwnHost && m_bEmbedded)
    {
        // Standalone: the double-click goes to Full if it is not there. It never goes to 0 (Dock = 0 is the client's
        // choice).
        if (m_lDockMode != 1)
            SetHostDock(1, TRUE);
        return;
    }
    if (!EnsureClip())
    {
        OutputDebugStringW(L"AxCAD: ToggleEmbed: could not create the clip window\n");
        return;
    }
    if (!m_bEmbedded)
    {
        if (!AttachSource())
        {
                OutputDebugStringW(L"AxCAD: ToggleEmbed: could not read the source window\n");
            return;
        }
        ApplyDockMode(m_lDockWant);
        return;
    }
    ApplyDockMode(NextDockMode());
}

// The control stayed hidden past the grace period: the CAD may be hidden too.
void CadLogic::OnHideTimer()
{
    KillTimer(m_hWnd, kHideTimer);
    m_bHidePending = FALSE;
    if (!m_bEmbedded || !m_bSheet)
        return;
    if (!IsWindowVisible(m_hWnd))
        m_bCtlGone = TRUE;
    FitEmbed();
}

// The control was shown or hidden. In Full window, hiding waits for the timer (see FitEmbed).
void CadLogic::OnShow(BOOL bShow)
{
    if (!m_bEmbedded || !m_hWndClip)
        return;
    if (!bShow && m_bSheet)
    {
        FitEmbed(); // waits a moment before hiding, see FitEmbed
        return;
    }
    if (!bShow)
    {
        ShowWindow(m_hWndClip, SW_HIDE);
        HideEdge();
        return;
    }
    FitEmbed();
    ShowWindow(m_hWndClip, SW_SHOWNA);
    PlaceEdge();
}

// The control's window the CAD belongs to now.
void CadLogic::SetWindow(HWND hWndDest)
{
    m_hWnd = hWndDest;
}

// see the header.
HWND CadLogic::Window() const
{
    return m_hWnd;
}

// see the header.
void CadLogic::MoveTo(HWND hWndNew)
{
    BOOL bQuiet;
    if (!hWndNew || (hWndNew == m_hWnd && m_bEmbedded))
        return;
    bQuiet = m_bQuiet;
    m_bQuiet = TRUE; // the program's window stays hidden while it is passed on
    ReleaseEmbed();
    m_bQuiet = bQuiet;
    m_hWnd = hWndNew;
    m_lDockWant = 0; // it comes into the control, not to Full window
    if (m_bStarted && !m_bClosed && m_hWndSource && IsWindow(m_hWndSource))
        ToggleEmbed();
}

// Parts Images: the share of the control that is below the CAD (see the header); refits the CAD when it is embedded.
void CadLogic::SetPartsExtra(int nExtraPct)
{
    m_nExtraPct = nExtraPct > 0 ? nExtraPct : 0;
    if (m_bEmbedded)
        FitEmbed();
}

// Parts Images: the cell the CAD sits in (0 the top one); refits the CAD when it is embedded.
void CadLogic::SetCell(int nCell)
{
    m_nCell = nCell > 0 ? nCell : 0;
    if (m_bEmbedded)
        FitEmbed();
}

// The cell the CAD sits in.
int CadLogic::Cell() const
{
    return m_nCell;
}

// The control was resized: refits the CAD.
void CadLogic::OnSize()
{
    if (!m_bEmbedded)
        return;
    FitEmbed();
}

// Called when the worker reports that the CAD's window exists and its port listens. Finds the
// window, makes it a top-level window, then embeds it (first start) or re-embeds it (the CAD was
// restarted).
bool CadLogic::OnReady(bool bRestart)
{
    (void)bRestart;
    if (!m_hWnd || !m_bStarted)
        return false;
    HWND hWndFound = WindowForPid(m_dwPid, !m_bUseControl, m_nCad); //
    if (!hWndFound)
        return false;
    m_hWndSource = hWndFound;
    ReleaseChild(m_hWndSource);
    if (m_bOwnHost)
    {
        // Standalone: the CAD stays on its own unless Full window was asked for.
        if (m_lDockWant)
            SetHostDock(m_lDockWant, FALSE);
        return true;
    }
    if (!m_bEmbedded)
        ToggleEmbed();
    else if (m_hWndClip && IsWindow(m_hWndClip) && AttachSource())
        FitEmbed();
    else
        OutputDebugStringW(L"AxCAD: could not re-embed the restarted CAD window\n");
    return true;
}

// Called first when the control is destroyed, so the user does not watch
// the CAD shut down. Async, so a busy CAD cannot block Excel here.
void CadLogic::HideCad()
{
    UINT uFlags = SWP_HIDEWINDOW | SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS;
    if (m_hWndEdge && IsWindow(m_hWndEdge))
        ShowWindow(m_hWndEdge, SW_HIDE);
    if (m_hWndClip && IsWindow(m_hWndClip) && !m_bKeepClip) // not during a CAD switch: the clip window shows the old picture
        ShowWindow(m_hWndClip, SW_HIDE);
    HWND hWnd = m_hWndSource;
    if ((!hWnd || !IsWindow(hWnd)) && m_dwPid)
        hWnd = WindowForPid(m_dwPid, FALSE, m_nCad); //
    if (hWnd && IsWindow(hWnd))
        SetWindowPos(hWnd, NULL, 0, 0, 0, 0, uFlags);
}

// Ends the session: undo the embedding, stop the worker and ask the CAD to close (WM_CLOSE is
// posted, not sent).
void CadLogic::CloseCad()
{
    if (m_bClosed)
        return;
    m_bClosed = TRUE;
    ReleaseEmbed();
    if (m_hWndClip && !m_bEmbedded) // a clip window kept for a CAD switch, but no program came
    {
        DestroyWindow(m_hWndClip);
        m_hWndClip = NULL;
    }
    StopWorker();
    HWND hWnd = m_hWndSource;
    if ((!hWnd || !IsWindow(hWnd)) && m_dwPid)
        hWnd = WindowForPid(m_dwPid, FALSE, m_nCad); //
    if (hWnd && IsWindow(hWnd))
    {
        // Posted, not sent, and not hidden first: if the CAD asks to save,
        // the prompt stays visible and Excel is not blocked waiting for it.
        PostMessageW(hWnd, WM_CLOSE, 0, 0);
    }
    m_hWndSource = NULL;
    m_hWnd = NULL;
    ReleasePort();
}

// see the header.
BOOL CadLogic::IsRunning() const
{
    return m_bStarted && !m_bClosed;
}

// McpPortDone and McpIsDone: a flag the control sets once it has connected Mcp2Com to the CAD's port (set on the UI thread, read by the worker).
void CadLogic::McpPortDone()
{
    InterlockedExchange((volatile LONG*)&m_lPortDone, 1);
}

BOOL CadLogic::McpIsDone() const
{
    return m_lPortDone != 0;
}

// see the header.
void CadLogic::DetachHidden()
{
    m_bQuiet = TRUE;  // the window is hidden before it is reparented, and stays hidden
    ReleaseEmbed();
    m_bQuiet = FALSE;
    HideCad();      // (also hides it if ReleaseEmbed found it already released)
    m_bKeepClip = FALSE; // the clip window (if kept) now stays only for the picture: CloseCad destroys it if no program comes
}

// see the header.
HWND CadLogic::EndSessionTake()
{
    HWND hWnd = NULL;
    if (!m_bClosed)
    {
        m_bClosed = TRUE;
        ReleaseEmbed();
        StopWorker();
        hWnd = m_hWndSource;
        if ((!hWnd || !IsWindow(hWnd)) && m_dwPid)
            hWnd = WindowForPid(m_dwPid, FALSE, m_nCad);
        m_hWndSource = NULL;
        m_hWnd = NULL;
        ReleasePort();
    }
    LeaveRunning();
    return hWnd;
}

// Signals the worker thread, waits up to 15 seconds and closes the handles.
void CadLogic::StopWorker()
{
    if (m_hStop)
        SetEvent(m_hStop);
    if (m_hThread)
    {
        WaitForSingleObject(m_hThread, 15000);
        CloseHandle(m_hThread);
        m_hThread = NULL;
    }
    if (m_hStop)
    {
        CloseHandle(m_hStop);
        m_hStop = NULL;
    }
    if (m_hProcess)
    {
        CloseHandle(m_hProcess);
        m_hProcess = NULL;
    }
}

// Nothing to give back: the reservation made by FindFreePort runs out by itself, and once
// the CAD listens, the system's TCP table shows the port as taken.
void CadLogic::ReleasePort()
{
    m_bClaimed = FALSE;
    m_bStarted = FALSE;
}

// Forget a CAD that is still running (start again with a new one).
void CadLogic::LeaveRunning()
{
    StopWorker();
    m_hWndSource = NULL;
    m_dwPid = 0;
    m_bClaimed = FALSE;
    m_lPort = 0;
    m_bStarted = FALSE;
    m_bClosed = FALSE;
}

// Closes everything and frees the stored paths.
void CadLogic::Shutdown()
{
    CloseCad();
    delete[] m_lpwszLaunchExe;
    m_lpwszLaunchExe = NULL;
    delete[] m_lpwszLaunchArgs;
    m_lpwszLaunchArgs = NULL;
    delete[] m_lpwszExe;
    m_lpwszExe = NULL;
    delete[] m_lpwszRegExe;
    m_lpwszRegExe = NULL;
    delete[] m_lpwszDefExe;
    m_lpwszDefExe = NULL;
}

// Asks the port callback (Mcp2Com FindFreePort) for a free port in the configured range.
HRESULT CadLogic::ClaimPort()
{
    if (m_bClaimed)
        return S_OK;
    if (!ResolvedExe())
        return E_FAIL;
    if (!m_pfnFreePort)
        return E_FAIL;
    long lMin = lPortBase;
    long lMax = lPortBase + lPortCount - 1;
    PortRange(m_nCad, &lMin, &lMax);
    long lPort = m_pfnFreePort(m_pFreePortCtx, lMin, lMax);
    if (lPort <= 0)
        return E_OUTOFMEMORY; // no free port in the range, or Mcp2Com could not be created
    m_lPort = lPort;
    m_bClaimed = TRUE;
    m_dwPid = 0;
    m_hWndSource = NULL;
    return S_OK;
}

// Resolves the exe, takes a port, and starts the worker thread. With bUseControl false the CAD
// is started without its control port (no <<Port>> in its args) and without MCP through that port.
HRESULT CadLogic::Start(HWND hWndDest, bool bUseControl)
{
    if (hWndDest)
        m_hWnd = hWndDest;
    if (m_hThread || m_bClaimed)
        LeaveRunning();
    m_bUseControl = bUseControl ? TRUE : FALSE;
    m_lPortDone = 0;
    if (m_nCad < 1 || m_nCad > MAX_CADS)
        return E_FAIL; // CAD not set
    if (!ResolvedExe())
        return E_FAIL; // no Dir property and no Dir value in the registry
    if (m_bUseControl)
    {
        HRESULT hr = ClaimPort();
        if (FAILED(hr))
            return hr;
    }
    else
    {
        m_dwPid = 0;
        m_hWndSource = NULL;
        m_bClaimed = FALSE;
    }
    delete[] m_lpwszLaunchExe;
    m_lpwszLaunchExe = Dup(ResolvedExe());
    if (!m_lpwszLaunchExe)
        return E_OUTOFMEMORY;
    delete[] m_lpwszLaunchArgs;
    m_lpwszLaunchArgs = ProgramArgs(m_nCad, m_lPort, m_bUseControl);
    m_bScanPort = PortScan(m_nCad);
    m_lScanPrefer = LabelNumber(m_nCad, L":Program", L"port-prefer", 0);
    m_dwScanWaitMs = (DWORD)WaitSeconds(m_nCad, L"port-wait", 30) * 1000;
    m_hStop = CreateEventW(NULL, TRUE, FALSE, NULL);
    if (!m_hStop)
        return E_FAIL;
    m_hThread = CreateThread(NULL, 0, WorkerThunk, this, 0, NULL);
    if (!m_hThread)
    {
        CloseHandle(m_hStop);
        m_hStop = NULL;
        ReleasePort();
        return E_FAIL;
    }
    m_bStarted = TRUE;
    return S_OK;
}

// Worker thread. Loop: start the CAD if it is not running; wait until it has a window (and, with
// its control port, until that port is listening); post WM_APP_CAD_READY to the control; then wait for the
// process to end. When the CAD exits and its control port is used, it is started again and the next
// READY carries the restart flag.
DWORD WINAPI CadLogic::WorkerThunk(void* param)
{
    ((CadLogic*)param)->WorkerRun();
    return 0;
}

// The worker thread: until stopped it watches the CAD's process. When it is gone and the CAD is to be started (or started again) it launches it, then waits
// for its window and for the port to listen, and posts WM_APP_CAD_READY to the control. It only reads process and window state; everything else is done
// on the UI thread.
void CadLogic::WorkerRun()
{
    BOOL bRestart = FALSE;
    for (;;)
    {
        if (WaitForSingleObject(m_hStop, 0) == WAIT_OBJECT_0)
            return;
        if (!PidAlive(m_dwPid))
        {
            DWORD dwPid = 0;
            HANDLE hProc = NULL;
            if (!m_bUseControl && m_hProcess)
                return;
            if (!m_lpwszLaunchExe || !Launch(m_lpwszLaunchExe, m_lpwszLaunchArgs ? m_lpwszLaunchArgs : L"", &dwPid, &hProc))
            {
                if (WaitForSingleObject(m_hStop, 500) == WAIT_OBJECT_0)
                    return;
                continue;
            }
            if (WaitForSingleObject(m_hStop, 0) == WAIT_OBJECT_0)
            {
                HWND hWnd = NULL;
                for (int nTry = 0; nTry < 20 && !hWnd; nTry++)
                {
                    hWnd = WindowForPid(dwPid, FALSE, m_nCad); //
                    if (!hWnd)
                        Sleep(100);
                }
                if (hWnd)
                {
                    ShowWindow(hWnd, SW_HIDE);
                    SendMessage(hWnd, WM_CLOSE, 0, 0);
                }
                CloseHandle(hProc);
                return;
            }
            if (m_hProcess)
                CloseHandle(m_hProcess);
            m_hProcess = hProc;
            m_dwPid = dwPid;
        }
        if (!m_hWnd || !WindowForPid(m_dwPid, !m_bUseControl, m_nCad) || (m_bUseControl && !TcpOpen(m_lPort))) //
        {
            if (WaitForSingleObject(m_hStop, 200) == WAIT_OBJECT_0)
                return;
            continue;
        }
        if (!PostMessageW(m_hWnd, WM_APP_CAD_READY, bRestart ? 1 : 0, 0))
        {
            if (WaitForSingleObject(m_hStop, 200) == WAIT_OBJECT_0)
                return;
            continue;
        }
        HANDLE hProc = m_hProcess;
        BOOL bBorrowed = FALSE;
        if (!hProc)
        {
            hProc = OpenProcess(SYNCHRONIZE, FALSE, m_dwPid);
            bBorrowed = TRUE;
        }
        if (!hProc)
        {
            bRestart = TRUE;
            m_dwPid = 0;
            continue;
        }
        HANDLE hWaits[2];
        hWaits[0] = m_hStop;
        hWaits[1] = hProc;
        DWORD dwWait = WAIT_TIMEOUT;
        long lPosted[32];
        int nPosted = 0;
        DWORD dwBegin = GetTickCount();
        while (dwWait == WAIT_TIMEOUT)
        {
            // a CAD with "port: scan": until its MCP port is connected, look at the ports of the process twice a second.
            BOOL bScan = m_bScanPort && !m_bOwnHost && !m_lPortDone;
            dwWait = WaitForMultipleObjects(2, hWaits, FALSE, bScan ? 500 : INFINITE);
            if (dwWait == WAIT_TIMEOUT && m_hWnd)
                ScanPorts(m_hWnd, m_dwPid, dwBegin, lPosted, &nPosted, m_lScanPrefer, m_dwScanWaitMs);
        }
        if (bBorrowed)
            CloseHandle(hProc);
        if (dwWait == WAIT_OBJECT_0 || dwWait == WAIT_FAILED)
            return;
        if (m_bOwnHost)
        {
            // Standalone: the CAD is not started again. The frame thread tells the client.
            PostMessageW(m_hWnd, WM_APP_CAD_CLOSED, 0, 0);
            return;
        }
        if (!m_bUseControl)
            return;
        bRestart = TRUE;
        m_dwPid = 0;
        if (m_hProcess)
        {
            CloseHandle(m_hProcess);
            m_hProcess = NULL;
        }
    }
}


