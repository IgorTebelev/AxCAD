# Out-of-process control and printing: what we found (18 Dec 2026)

Status: checked on Igor's machine unless marked "not verified". Excel 32-bit (Office 15), control AxCAD32.exe, server AxCAD64.exe.

## 1. Out of process: what works

- The in-proc 32-bit control's class factory (CFactory::CreateInstance, AxCADCom.cpp) can forward the creation:
  CoCreateInstance(CLSID_View, NULL, CLSCTX_LOCAL_SERVER | CLSCTX_ACTIVATE_64_BIT_SERVER, riid, ppv).
  The control then runs in the 64-bit local server (AxRunLocalServer, -Embedding). Switch: AXSC_FORWARD_TO_LOCAL_SERVER (1 = forward,
  0 = in-process control as before); AXSC_SERVER_64 (1 = 64-bit server, 0 = 32-bit server).
- Verified: the CAD window on the sheet, Build, the Fusion window, the part thumbnails all work; the Excel process is almost empty.
- The server cannot read the workbook through the control's site (GetObjProp(Parent) fails with 0x80020006 out of process). Hand-off: the sheet
  calls SetWorkbook (IDL id 31), or the control raises OnEvent("GetWorkbook", "") and the sheet answers with CadCommon.OnLoad ThisWorkbook.
  Not verified: the log still said "the sheet gave nothing" in the last runs we looked at.

## 2. Out of process: what fails

- IViewObject::Draw cannot give the server a usable DC: Draw got a handle with GetObjectType == 0 and no wbounds. Microsoft: a DC is valid in one
  process only, so IViewObject is not marshaled; handlers and in-process servers implement it. Print and Print Preview were blank.
- OleCreateDefaultHandler (from the factory) gave "Cannot insert object" in Excel. A registry-only InprocHandler32 = ole32.dll with
  InprocServer32 REMOVED gave "cannot insert control". Both were rewound. Cause not found, but the second test removed InprocServer32 itself,
  so it said nothing about the handler.
- Igor's check on 18 Dec 2026: InprocServer32, InprocHandler32 (= ole32.dll) and LocalServer32 are all in the registry now, all of them should be there, and insertion and printing work. So the handler
  value is not what broke insertion; a missing InprocServer32 was. Not verified: whether Excel uses the handler for anything here. The two .reg
  files in this folder (InprocHandler test.reg, InprocServer plus Handler.reg) belong to that experiment.

## 3. What works for printing: IDataObject::GetData with a metafile

- The server implements IDataObject::GetData and returns a metafile (CF_ENHMETAFILE / TYMED_ENHMF, or CF_METAFILEPICT / TYMED_MFPICT,
  DVASPECT_CONTENT, lindex -1 or 0, any ptd), plus DAdvise through CreateDataAdviseHolder, and ViewChanged() (OnViewChange +
  SendOnDataChange) whenever the picture changes. Excel asks for it (log lines target=display and target=device) and Print Preview shows the
  control's pictures. Not verified: whether Excel still calls Draw at all (a Draw log line exists since st74 to find out).
- The picture is drawn with the same PaintParts / PaintPic as on screen, into the metafile DC.

## 4. Three details that cost most of the time

1. Units. A metafile counts in the pixels of its reference device (the screen: HORZRES pixels over HORZSIZE mm), not in LOGPIXELSX/Y dpi,
   which the server reports as 96. We sized the drawing from the extent at 96 dpi (459 x 1446); the frame, in the reference device's pixels,
   held about 390 x 1237, so the last cell was cut. Found by reading the header of the dumped EMF (bounds 0,0,458,1445; frame 12144 x 38259
   in .01 mm; device 2560 x 1080 px over 798 x 334 mm). Fix (GetData): after CreateEnhMetaFileW take HORZRES/VERTRES/HORZSIZE/VERTSIZE from
   the metafile DC and size the drawing as extent * res / (mm * 100). Verified: all five cells whole in Print Preview.
2. Flipped bitmap. GetObject reports a DIB section's height positive although LoadPicFile makes it top-down. PaintBmp declares a negative
   height and hands StretchDIBits a bottom-up copy of the rows. Verified: the flip is gone.
3. Cells. The layout is the whole height divided into (columns + rows) equal units (one column, 4 parts: 5 units; the Assembly takes the first),
   without subtracting the top first.

## 5. Open

- The Assembly (CAD) cell is black in some runs: PicBitmap() was empty when the metafile was recorded, the four part pictures were there. Not
  analysed. It was fine in the last run.
- Not verified: 64-bit Excel with this build; the size of the file after Save Compact out of process; unload of AxCAD32 after the forwarding
  step; reuse of an old AxCAD64.exe server process after a rebuild (close Excel, end the server, rebuild both, register both).
- Diagnostics in the code that can be removed: the .emf dump to %TEMP% (AxCAD_device.emf, AxCAD_display.emf), the Draw: line, the
  PaintParts: and PaintBmp: lines (g_bLogPaint) and the GetData: line.
