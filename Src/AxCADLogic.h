//==============================================================================
//  File         AxCADLogic.h
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      CadLogic: the CAD process, its window and its Full window
//
//  Description  CadLogic starts the CAD's program (with its control port), watches it on a worker
//               thread, and puts its window inside Excel. The CAD's window is parented to a
//               clip window, which is a child of the control. A double-click on the top 8 pixels
//               of the control (an invisible edge strip) moves the clip window to the sheet window
//               (EXCEL7), over the sheet area (Full window), and back.
//               The CAD stays a child of the clip window, shifted up so its title bar and
//               border are outside the visible area.
//
//               Dock numbers: 0 inside the control, 1 Full window (the sheet area above the tab bar).
//
//  Used by      AxCAD.cpp (member m_logic)
//  Depends on   AxCADLogic.cpp
//  Threading    Everything runs on the UI thread (in standalone mode: the frame thread) except
//               WorkerRun: it launches the CAD, waits
//               for its window and for the port to listen, and then posts WM_APP_CAD_READY to the
//               control.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
#pragma once

#include <windows.h>

// The number of CAD slots: the CAD property takes 1..MAX_CADS, and each slot has its own bag of texts, name and registry key.
#define MAX_CADS 3

// Private window messages sent to the control: the CAD is up (wParam 1 = it was restarted); an
// MCP event arrived on another thread; give the keyboard focus to the CAD.
#define WM_APP_CAD_READY (WM_APP + 20)
#define WM_APP_CAD_EVENT (WM_APP + 22)
#define WM_APP_CAD_MCPPORT (WM_APP + 29) // lParam = a port the program listens on (a candidate for its MCP server)
#define WM_APP_CAD_FOCUS (WM_APP + 23)
// Standalone mode only (see CAxView::InitStandalone). The CAD has ended; the client asks the
// frame thread to switch Full window (wParam), to let go of the embedding, or to shut down.
#define WM_APP_CAD_CLOSED (WM_APP + 24)
#define WM_APP_AUX_DOCK (WM_APP + 25)
#define WM_APP_AUX_DETACH (WM_APP + 26)
#define WM_APP_CAD_MENU (WM_APP + 30)   // right button down on the top edge strip: the CAD menu
#define WM_APP_CAD_STOPSIM (WM_APP + 34) // left button down on the top edge strip: stops a running simulation
#define WM_APP_CAD_CONFIG (WM_APP + 31) // posted when the control has just created the registry value of a CAD (first time on this computer): opens the Config window
#define WM_APP_CAD_EDGE (WM_APP + 28)   // standalone, Full window in an application: double-click on the top edge
#define WM_APP_AUX_QUIT (WM_APP + 27)
// Timer id: waits out short hide/show blips of the control while in Full window.
static const UINT_PTR kPollTimer = 0x5C03;  // standalone, Full window in an application: keeps the layout current
static const UINT_PTR kHideTimer = 0x5C02;  // waits out short hide/show blips of the control

// The CAD process, its port, and worker. The CAD is parented to a
// clip window. That clip window is a child of the control, and a double-click
// on the top 8 pixels reparents it to the EXCEL7 sheet window. The CAD
// stays a child of the clip window, offset up by the caption height.
class CadLogic
{
public:
    CadLogic();
    ~CadLogic();

    // Where the CAD's program is: SetExe takes the exe path, SetDir a folder or an .exe path.
    void SetExe(const wchar_t* lpcwstrExe);
    void SetDir(const wchar_t* lpcwstrDir);
    const wchar_t* Exe() const;
    // The exe to run: the first of these whose program exists. A Dir set by a script (or Init) in this
    // session; the Path of the CAD under the control's own CLSID key (HKCR\CLSID\{...}\CAD\<name>); the Dir saved in the
    // workbook. NULL if none exists, so the caller (Init, or the script behind it) must ask for the folder. The find: lines of the
    // CAD never start it; they only fill in the Config window. The registry value is never saved in the workbook.
    const wchar_t* ResolvedExe();
    // Writes the Dir value on the control's CLSID key (HKCU\Software\Classes). Called when a script sets Dir.
    // writes CAD\<name>\Dir of the CAD nCad (under the control's CLSID key).
    static void SaveDirToRegistry(const wchar_t* lpcwstrDir, int nCad = 0);
    // which CAD this is: 0 not set, else its number. It decides the program name, the registry
    // value, the install lookup and whether the program is started with its control port.
    void SetCad(int nCad);
    int Cad() const;
    // called when the CAD is set. Checks the Dir value of that CAD in the registry: a folder whose program exists is kept; one
    // without the program is cleared to ""; an empty one is filled from the install key (HKLM) when the program is there (the value is the full path of the exe).
    // Then the session Dir is set to the result (cleared when there is none), which also drops a program path left
    // over from the other CAD.
    BOOL ResolveForCad(); // TRUE when the program was found
    // the default CAD from the registry (the default value of CLSID\{...}\CAD): its number, 0 none or unknown.
    static int DefaultCad();
    // The CADs: every <name>.ini in the folder of the control is a CAD (its registry value CLSID\{...}\CAD\<name> holds the path of the program), and the line slot: (1..3) of ::Settings in its action file says which place it takes. CadName: the name
    // of CAD 1..3 ("" when it is not registered). CadByName: the number of the CAD with that name (any case), 0 when there is none.
    static const wchar_t* CadName(int nCad);
    static int CadByName(const wchar_t* lpcwstrName);
    // from the ::Program text of the CAD (lines "key: value", see Mcp labels.txt). ExeName: the file name of the program (exe:). PortOwn:
    // TRUE when args: has <<Port>>, the control chooses the port and passes it. PortScan: TRUE for "port: scan", the program picks its MCP
    // port and the control looks for it (port-prefer: <port> offers that one first; how long to wait for it before
    // offering the others is port-wait in ::WaitDelays, 30 when not there). Neither: the program is started plain and has no port.
    static void ExeName(int nCad, wchar_t* lpwszOut, int nCap);
    static BOOL PortOwn(int nCad);
    static BOOL PortScan(int nCad);
    // a time in seconds from the ::WaitDelays text of the CAD (lines "key: seconds": doc-wait, port-wait, start-wait), lDefault when it has none.
    static long WaitSeconds(int nCad, const wchar_t* lpcwstrKey, long lDefault);
    // for the Config window. ReadCadPath: the registry Path of a CAD if the program is there, else "". DetectCadPath: the
    // install key's program of that CAD, else "". SetCadPath: writes the registry Path (empty text clears it).
    static void ReadCadPath(int nCad, wchar_t* lpwszOut, int nCap);
    // TRUE (once) when the control has just created the registry value of a CAD: the first time on this computer, or a new <name>.ini. The
    // control then opens the Config window.
    static BOOL NewCads();
    static void DetectCadPath(int nCad, wchar_t* lpwszOut, int nCap);
    static void SetCadPath(int nCad, const wchar_t* lpcwstrPath);
    // the file extension (without the dot) and the folder name that the files of a CAD are saved with: the lines ext: and dir:
    // of ::Settings (dir: is the extension in capitals when it is not there). Empty for nCad 0.
    static void CadExt(int nCad, wchar_t* lpwszOut, int nCap);
    static void CadDir(int nCad, wchar_t* lpwszOut, int nCap);
    // the picture of a cell without a part picture: the line placeholder: of ::Settings (a file name in the folder of the program, or a full path);
    // UnderConstruction.png when there is no such line.
    static void CadPlaceholder(int nCad, wchar_t* lpwszOut, int nCap);
    // the watermark: the line watermark: of ::Settings, a light grey picture on white drawn in the middle of the cells; empty when there is none.
    static void CadWatermark(int nCad, wchar_t* lpwszOut, int nCap);
    // the copyright text: the line copyright: of ::Settings, drawn small in light grey in the right bottom corner of the pictures; empty when there is none.
    static void CadCopyright(int nCad, wchar_t* lpwszOut, int nCap);
    // what the CAD leaves next to its files that can be deleted after a build (registry CAD\<name>\Temp): a folder name inside
    // The CAD folder, or, with a leading dot, an extension of backup files. Empty when none.
    static void CadTemp(int nCad, wchar_t* lpwszOut, int nCap);
    // a text value of the CAD key as it is in the registry ("" when it is not there), for the statistics window.
    static void CadValue(int nCad, const wchar_t* lpcwstrName, wchar_t* lpwszOut, int nCap);
    // The CAD actions (FileOpen, Image, CleanUp...): ONE text per CAD, a read-only text file in the folder of the control, named
    // <CAD name>.ini (label lines :Name, ::Name for a hidden one, and the lines under each; the order is the order in the
    // file). Shared by every workbook. ActionsAll: the whole text, NULL when there is none. ActionGet: the lines under
    // a label (key :FileOpen for ::FileOpen), NULL when there are none. ActionName: the key of label number nIndex (0-based), NULL past the last.
    // The returned strings are the caller's to free.
    static BSTR ActionsAll(int nCad);
    static BSTR ActionGet(int nCad, const wchar_t* lpcwstrKey);
    // the text without its comment lines (a line whose first non-blank character is ; is dropped). ActionGet already does this. Caller frees.
    static BSTR StripComments(const wchar_t* lpcwstrText);
    static BSTR ActionName(int nCad, int nIndex);
    // The port the CAD listens on.
    void SetPort(long lPort);
    // The port is not chosen here: the callback asks Mcp2Com's FindFreePort for one in [lMin, lMax]. 0 = none.
    void SetFreePortFn(long (*pfn)(void*, long, long), void* ctx);
    long Port() const;
    // Where the CAD is now: 0 in the control, 1 Full window. SetDockMode moves the CAD; it returns FALSE for an invalid mode.
    long DockMode() const;
    BOOL SetDockMode(long lMode);
    // Standalone mode (no control window): the window given to Start is our own frame, on our own
    // thread. SetHostDock 0 lets the CAD run on its own and hides the frame; 1 embeds
    // the CAD in the frame and shows it over the full work area of the monitor.
    // A double-click on the top edge goes to Full (never to 0). DetachHost releases the embedding and hides the frame
    // (used before the CAD is started again). The worker does not restart the CAD when it
    // ends, it posts WM_APP_CAD_CLOSED.
    void SetOwnHost(BOOL bOwn);
    BOOL SetHostDock(long lMode, BOOL bNotify);
    void DetachHost();
    // Called on the UI thread whenever the CAD goes into or out of Full window.
    void SetDockNotify(void (*pfn)(void*, long), void* ctx);

    // Starts the CAD: finds the exe, takes a port (bUseControl) and starts the worker thread.
    HRESULT Start(HWND hWndDest, bool bUseControl);
    // The control's window; OnSize, OnShow and OnHideTimer are forwarded from its window procedure.
    void SetWindow(HWND hWndDest);
    // the control window the CAD belongs to now (what Start or MoveTo was given), NULL when none.
    HWND Window() const;
    // a CAD shared by several controls: the CAD goes into the window of another control (embedded, in the cell set by SetCell/SetPartsExtra).
    // The old control's clip window and edge strip go; the program keeps running.
    void MoveTo(HWND hWndNew);
    void OnSize();
    // Parts Images: the control is taller than the CAD needs, by nExtraPct percent of the CAD's height (the part pictures go below the CAD). The CAD
    // window (embedded in the control) takes the top, the rest is left to the control's own painting. A share of the control, not pixels, so it follows
    // when the sheet is zoomed. 0 = the whole control.
    void SetPartsExtra(int nExtraPct);
    // Parts Images: the CAD (embedded in the control) sits in cell nCell of the column of equal cells: 0 the top one (the assembly), 1.. the parts. Kept
    // within the cells the layout has. Cell() is the one now.
    void SetCell(int nCell);
    int Cell() const;
    // Standalone, with an application (SetApp): its main window and its active window.
    // Full window then covers that window (all of it) instead of the screen
    // frame. Excel's workbook window (class EXCEL7) is preferred. Called on any thread, only stores
    // the handle.
    void SetAppWindows(HWND hWndMain, HWND hWndSheet);
    void OnPollTimer(UINT_PTR id);
    // Called from the mouse hook for every left-button press over the CAD. Two presses on its top
    // edge, in Full window in an application, count as the double-click that switches Full window.
    void EdgeDown(POINT pt, DWORD dwTime);
    void OnShow(BOOL bShow);
    // The CAD's window exists and the port listens: embed it. Returns false when it is not
    // possible yet.
    bool OnReady(bool bRestart);
    // First call embeds the CAD; later calls (the double-click) switch between the control and Full
    // window.
    void ToggleEmbed();
    void OnHideTimer();
    // Gives the keyboard focus to the embedded CAD window.
    void FocusSource(); // gives the keyboard focus to the embedded CAD window
    void ReclaimForeground(); // after a call to the CAD: makes Excel's window the foreground window again (see the .cpp)
    // Hides the CAD at once (control being destroyed). CloseCad asks it to close; Shutdown
    // frees everything.
    void HideCad();
    void CloseCad();
    void Shutdown();
    // switching the CAD while a program runs. IsRunning: a program was started and the session is not closed.
    BOOL IsRunning() const;
    // the control has connected to the program's MCP server; the worker stops offering ports.
    void McpPortDone();
    BOOL McpIsDone() const;
    // first step of a CAD switch: gives the embedding back (so the program's input is no longer joined to Excel's)
    // and hides the program's window, so nothing of its closing is seen. The program keeps running until it is closed.
    void DetachHidden();
    // a CAD switch shows the old program's last picture in the clip window until the new program is embedded.
    // KeepClipForSwitch takes the picture (before anything is hidden) and keeps the clip window through the next release.
    // DropClipPicture removes it (the new program is embedded, or did not start).
    void KeepClipForSwitch();
    void DropClipPicture();
    // None: destroys the clip window and the edge strip (nothing is embedded any more), so the control's own window shows through.
    void RemoveCadWindows();
    // like closing the session, but the program is not asked to close: its window is returned, and the caller closes it (posts
    // WM_CLOSE) when it is ready. Returns NULL if there is no window.
    HWND EndSessionTake();

// Worker thread, port handling, the clip window, the edge strip and the subclasses that watch
// Excel's sheet window and scroll bars (they move the CAD when Excel scrolls or resizes).
private:
    static DWORD WINAPI WorkerThunk(void* param);
    void WorkerRun();
    HRESULT ClaimPort();
    void ReleasePort();
    void LeaveRunning();
    void StopWorker();
    BOOL EnsureClip();
    BOOL AttachSource();
    void ApplyDockMode(long lMode);
    long NextDockMode() const;
    void FitEmbed();
    void ReleaseEmbed();
    HWND SheetHost();
    void WatchSheet();
    void UnwatchSheet();
    void WatchBars();
    static BOOL CALLBACK WatchBarProc(HWND hWnd, LPARAM lp);
    static BOOL CALLBACK UnwatchBarProc(HWND hWnd, LPARAM lp);
    static LRESULT CALLBACK BarProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData);
    void PlaceEdge();
    void HideEdge();
    void DestroyEdge();
    static LRESULT CALLBACK EdgeProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam);
    static LRESULT CALLBACK HostSizeProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData);

    // Exe paths: the one set by a script or loaded from the workbook, the one in use, and the ones
    // from the registry and the default folder.
    wchar_t* m_lpwszExe;
    wchar_t* m_lpwszLaunchExe;
    wchar_t* m_lpwszLaunchArgs; // the args: line of the ::Program text, with the port in it
    long m_lScanPrefer;         // port-prefer: of the ::Program text
    DWORD m_dwScanWaitMs;       // port-wait: of the ::Program text, in ms
    BOOL m_bScanPort;           // "port: scan" in the ::Program text of the CAD
    wchar_t* m_lpwszRegExe;
    wchar_t* m_lpwszDefExe;
    int m_nExtraPct;            // see SetPartsExtra
    int m_nCell;                // see SetCell
    BOOL m_bCtlGone;      // the control stayed hidden past the grace period
    BOOL m_bQuiet;        // ReleaseEmbed hides the program's window before it is reparented and does not show it again
    BOOL m_bKeepClip;     // ReleaseEmbed and HideCad leave the clip window alone (a CAD switch)
    BOOL m_bHidePending;  // the grace timer is running
    DWORD m_dwAttachedTid; // The CAD thread whose input queue is joined to ours
    HWND m_hWndAppHost;    // standalone: the application window Full window covers, or NULL
    DWORD m_dwAppTid;       // thread of that window, whose input queue is joined to ours
    DWORD m_dwEdgeTime;    // time of the last press on the top edge
    POINT m_ptEdge;        // and where
    void (*m_pfnDock)(void*, long);
    void* m_pDockCtx;
    long m_lDockWant; // Dock value asked for before the CAD was embedded
    long m_lDockMode; // where the CAD is now: 0 control, 1 full
    long m_lPort;
    DWORD m_dwPid;
    HWND m_hWndSource;
    HWND m_hWnd;
    // A port has been obtained; m_pfnFreePort asks for one.
    BOOL m_bClaimed;
    long (*m_pfnFreePort)(void*, long, long);
    void* m_pFreePortCtx;
    BOOL m_bStarted;
    BOOL m_bClosed;
    BOOL m_bUseControl;
    int m_nCad;           // 0 not set, else the number (1..3) of the CAD, see CadName
    volatile LONG m_lPortDone; // with "port: scan": the MCP port has been found and connected
    BOOL m_bOwnHost;      // standalone: m_hWnd is our own frame
    RECT m_park;
    LONG m_lParkEx;
    BOOL m_bEmbedded;
    BOOL m_bSheet;
    BOOL m_bFitting;
    HWND m_hWndHost;
    HWND m_hWndClip;
    HWND m_hWndEdge;
    LONG m_lSavedStyle;
    HANDLE m_hStop;
    HANDLE m_hThread;
    HANDLE m_hProcess;
};
