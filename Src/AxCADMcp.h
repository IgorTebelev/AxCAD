//==============================================================================
//  File         AxCADMcp.h
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      CadMcp: the control's client of Mcp2Com
//
//  Description  CadMcp creates an Mcp2Com object, connects it to the CAD's MCP server
//               (solidcraft-cli.exe mcp --structured --connect 127.0.0.1:<port>), forwards
//               CallTool and delivers Mcp2Com notifications back to the control through a
//               callback. It also asks Mcp2Com for a free TCP port (FindFreePort).
//
//  Used by      AxCAD.h (member of CAxView)
//  Depends on   Mcp2Com, reached only through IDispatch (late bound, no type library)
//  Threading    Used from the UI thread. Notifications may arrive on another thread; the control
//               handles that (see CAxView::McpEvent).
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
#pragma once

#include <windows.h>
#include <oaidl.h>

// Callback for notifications: the event name and its payload.
typedef void (*CadMcpEventFn)(void* ctx, BSTR name, VARIANT* payload);

// In-proc Mcp2Com for this process. CallTool forwards there.
// Notifications come back through the callback.
class CadMcp
{
public:
    CadMcp();
    ~CadMcp();

    void Close();
    // the control that gets the notifications from now on (a shared CAD moves from one control to another). NULL: nobody.
    void SetClient(void* ctx);
    // Creates the Mcp2Com object (named by lpcwstrServer: a CLSID in braces or a ProgID; empty means
    // the in-proc class of this bitness), starts the MCP command line through ConnectStdio,
    // and registers an event sink.
    // lpcwstrCommand is the whole MCP command line, from the ::McpCommand text of the CAD (it is required; the port, the program and
    // the workbook folder are already in it). A command line that starts with http:// or https:// is the URL of an HTTP MCP
    // server and is connected with ConnectHttp.
    HRESULT Connect(const wchar_t* lpcwstrServer, void* ctx, CadMcpEventFn fn, const wchar_t* lpcwstrCommand);
    // Calls an MCP tool and returns the reply object. "args" is JSON text; empty means {}.
    HRESULT CallTool(const wchar_t* lpcwstrName, const wchar_t* lpcwstrArgs, IDispatch** out, EXCEPINFO* ex);
    // The reply as Mcp2Com gives it (object or plain string); the caller clears it.
    HRESULT CallToolRaw(const wchar_t* lpcwstrName, const wchar_t* lpcwstrArgs, VARIANT* out, EXCEPINFO* ex);
    // hands a whole job to the local-server Mcp2Com (SpawnOutproc) and returns at once: it connects with lpcwstrCommand, calls the
    // tool, disconnects and posts the window message (WM_CLOSE) to hTarget. It goes on after this process ends.
    HRESULT SpawnCall(const wchar_t* lpcwstrCommand, const wchar_t* lpcwstrTool, const wchar_t* lpcwstrArgs, HWND hTarget, UINT uMsg);
    // Asks Mcp2Com for a free TCP port in [lMin, lMax] and keeps it reserved for lWaitSeconds. Returns 0 if
    // there is none. It uses the local-server Mcp2Com (Object32 or Object64): one server process serves every
    // Excel on the machine, so they share one reservation list. That object is held until ReleasePortServer(),
    // because the server (and its list) ends with its last object. If the local server is not registered it
    // falls back to the class Connect would use, whose list is per process.
    static long FindFreePort(const wchar_t* lpcwstrServer, long lMin, long lMax, long lWaitSeconds);
    static void ReleasePortServer();

// Invoke runs one Mcp2Com method by DISPID; Fail fills EXCEPINFO.
private:
    HRESULT Invoke(DISPID id, VARIANT* args, UINT count, VARIANT* result, EXCEPINFO* ex);
    HRESULT Fail(EXCEPINFO* ex, const wchar_t* lpcwstrWhy);

    // The Mcp2Com object, the event sink we registered with it, its cookie and the port in use.
    IDispatch* m_mcp;
    IDispatch* m_sink;
    LONG m_lCookie;
};
