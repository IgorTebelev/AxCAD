# Out-of-process run sequence: Excel 32-bit with the 64-bit control server

Written 18 Dec 2026 from the code (AxCADCom.cpp, AxCADReg.cpp, AxCAD.cpp) and from the lines of %TEMP%\AxCAD.log that Igor sent.
What the code does is read from the files; what the log shows is marked "log"; what is not checked is marked "not verified".

## Before Excel: the registration (each build registers itself)

- AxCAD32.exe (32-bit view of the registry, HKCU\Software\Classes\...\CLSID\{7C4E9A21-5B38-4D6F-A1E0-2F8C6B9D3E47}):
  InprocServer32 (ThreadingModel Apartment) = the 32-bit file, LocalServer32 = the same file, quoted, started with -Embedding, plus ProgID
  AxCAD.View, Control, Insertable, MiscStatus, TypeLib, Implemented Categories.
- AxCAD64.exe: the same keys in the 64-bit view, both pointing to the 64-bit file. The 64-bit LocalServer32 is what the 32-bit control asks for.
- Both builds must be registered (a call of each build).
- ALL THREE must be under the CLSID in the 32-bit view: InprocServer32, InprocHandler32 (= ole32.dll, the default OLE handler) and
  LocalServer32 (the 32-bit file, quoted, -Embedding). The 64-bit view needs its own LocalServer32 too, with the 64-bit file: so a
  LocalServer32 in each view, each with its own file. That is the setup Igor runs and it works (insertion, screen, printing). Without InprocServer32 Excel says "cannot insert control". Not verified:
  whether it also works without the handler. NOTE: AxCADReg.cpp does not write InprocHandler32 yet; the value came from the .reg file
  (InprocServer plus Handler.reg). If it is required, the registration code has to write it.

## The sequence

1. Excel loads the sheet (or the user inserts the control) and looks the CLSID up: it finds InprocServer32 in its own bitness (32-bit) and
   loads AxCAD32.exe with LoadLibrary, as a DLL. The file is an .exe; the OS loader leaves its imports unresolved.
2. Excel calls DllGetClassObject. First thing there: SnapSelf() (AxCADSnap.cpp) fixes the imports and TLS. Log: "DllGetClassObject snap=0x00000000
   host=...EXCEL.EXE". CFactory is returned. (Log: Excel called it twice in a row at the same millisecond.)
3. Excel calls CFactory::CreateInstance. The factory looks for the key InprocHandler32 under the CLSID (AxHasInprocHandler, HKEY_CLASSES_ROOT,
   the view of this build). Without it the control is made in this process (log: "CreateInstance: no InprocHandler32 ..."), Draw works as
   before. With it, AXSC_FORWARD_TO_LOCAL_SERVER = 1 and AxIsLocalServer() false (we are inside Excel), the factory does not create the control. It calls
       CoCreateInstance(CLSID_View, NULL, CLSCTX_LOCAL_SERVER | CLSCTX_ACTIVATE_64_BIT_SERVER, riid, ppv)
   (an outer from Excel is ignored: aggregation does not cross a process). The flag CLSCTX_ACTIVATE_64_BIT_SERVER (only in the 32-bit build,
   AXSC_SERVER_64 = 1) makes COM read the 64-bit view of the registry.
4. COM starts AxCAD64.exe with -Embedding. AxRunLocalServer: OleInitialize, an event for the stop, CoRegisterClassObject(CLSID_View,
   CLSCTX_LOCAL_SERVER, REGCLS_MULTIPLEUSE), then a message pump (MsgWaitForMultipleObjects + PeekMessage). Log: "AxRunLocalServer: started",
   "CoRegisterClassObject hr=0x00000000". Then g_bOut = 1, so AxIsLocalServer() is true in that process.
5. COM asks the server's CFactory::CreateInstance. Now AxIsLocalServer() is true, so it makes the control: new CAxView, the object lives in the
   64-bit process. COM returns a proxy for it. Log in Excel: "CoCreateInstance(LOCAL_SERVER) hr=0x00000000 ppv=set".
   (Log: two controls of the sheet gave two server processes, pids 6360 and 2652, one after the other. Not verified why, or whether it is one
   process per control or per call.)
6. Excel uses the proxy as its ActiveX control: IOleObject, IOleInPlaceObject, IViewObject, IPersistStorage and so on, marshaled by COM
   (the type library registered with RegisterTypeLibForUser). The control's windows (the CAD window, the pictures) are made by the server;
   the CAD windows are children of the Excel window that Excel gives in the site (screen display works: verified).
7. The sheet's VBA reaches the control through the proxy (CallTool, SetWorkbook, OnEvent ...). Events come back from the server to Excel
   (OnEvent("GetWorkbook", "") and so on).
8. Printing and Print Preview. IViewObject::Draw cannot take a DC across processes, so the server cannot draw into Excel's printer DC
   (Draw got a handle of type 0). Excel instead asks the server's IDataObject::GetData for a metafile (log: GetData ... target=display for
   the screen, target=device for the printer):
   - the server makes an enhanced metafile with CreateEnhMetaFileW(NULL, NULL, frame = the stored extent in .01 mm);
   - the drawing size is taken from the metafile DC's reference device: width = extent.cx * HORZRES / (HORZSIZE * 100), height the same with
     VERT. It is NOT the LOGPIXELS dpi (the server reports 96); with that the last cell was cut;
   - PaintParts draws into it: the Assembly (CAD picture) on top and the part pictures in equal cells, each picture with StretchDIBits from a
     bottom-up copy of its DIB (a top-down DIB comes out upside down in a metafile on a printer);
   - the metafile is returned as TYMED_ENHMF (or a METAFILEPICT for CF_METAFILEPICT). The server also keeps a copy in %TEMP%
     (AxCAD_device.emf / AxCAD_display.emf, diagnostics; to be removed).
   - When the picture changes the server tells Excel with ViewChanged(): OnViewChange to the view sink and SendOnDataChange to the DAdvise holder.
9. Close. When the last object and the last lock are gone, AxObjectsChanged sets the stop event, the pump ends, CoRevokeClassObject, the server
   process exits. The 32-bit module in Excel is unloaded by DllCanUnloadNow when nothing is alive there (not verified that it unloads).

## Switches

- AXSC_FORWARD_TO_LOCAL_SERVER 1/0: out of process / the control inside Excel (then Draw gets a real DC and prints as before).
- AXSC_SERVER_64 1/0 (32-bit build only): the 64-bit server / the 32-bit server of the same build.

## Not verified

64-bit Excel with this build; Save Compact file size out of process; the unload of the 32-bit module; why two server processes at start; the
black Assembly cell that shows up now and then (the CAD picture was not there when the metafile was made).
