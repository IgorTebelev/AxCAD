//==============================================================================
//  File         AxCADSnap.h
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      Declaration of SnapSelf(): hand-made import fixup for this module
//
//  Description  This module is EXE-shaped (no IMAGE_FILE_DLL flag) so that it can also run
//               standalone (AxCADExe.cpp). Excel loads it in-proc like a DLL - LoadLibraryW
//               on the InprocServer32 path, then GetProcAddress for DllGetClassObject - but the OS
//               loader does NOT resolve a non-DLL image's imports or run its TLS callbacks, and
//               there is no DllMain. Without help, the first call through the module's own import
//               table (new, RegCreateKeyExW, the window class registration, anything) jumps
//               through an empty slot and crashes the host. SnapSelf() repairs the import table by
//               hand and runs the TLS callbacks, once.
//
//  Used by      AxCADCom.cpp, AxCADReg.cpp
//  Notes        It must be the first thing any exported entry point does, before anything else in
//               the module runs. Same mechanism as McpSnap.cpp in Mcp2Com.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
#pragma once
#include <windows.h>

// This module is EXE-shaped (ConfigurationType=Application, no
// IMAGE_FILE_DLL characteristic) so it can also run standalone (see
// AxCADExe.cpp). Excel loads it in-proc exactly like a .dll would be
// -- plain LoadLibraryW on the InprocServer32 path, then GetProcAddress for
// DllGetClassObject -- but the OS loader does NOT snap a non-DLL image's
// imports or run its TLS callbacks the way it does for a real DLL. Without
// this, the first call through our own unresolved IAT (new, RegCreateKeyExW,
// CAxView's window-class registration, anything) jumps through a zeroed
// thunk and crashes the host process.
//
// SnapSelf() patches this module's own IAT by hand (bootstrapped by walking
// the PEB's loader list for kernel32, since our own imports aren't usable
// yet) and then runs any TLS callbacks, exactly once. It must be the first
// thing any exported entry point does, before anything else in this module
// --  including an implicit "new" -- runs. Ported from the proven
// AxWithSystem\Common ResolveImage.cpp/SnapSelf mechanism.
HRESULT SnapSelf();
