# Current state and rules of extending

Written 2026-12-18 from the files in `4. Samples\3. CADs` (CadCommon.bas, SolidCraft.ini, FreeCAD.ini, Fusion.ini) and the
documents in this folder; brought up to date on 2026-12-21 (sections 13 to 17 are new, and sections 3, 5, 8 and 9 were corrected), after the product was
renamed from AxScFcFu to AxCAD.
What is marked "not tested" has not been run. Control changes after 2026-12-18 were written without compiling: the control must be
rebuilt and registered (both builds) before any of them counts as working. Read `Project overview.md` first for the big picture;
this document is for the person who adds something (a part, a class, a CAD, a token).

## 1. The one idea

Every CAD gets the SAME sequence from the sheet. What differs between CADs is only text, and that text lives in
`<CAD name>.ini` next to the control's .exe. The control (C++) and the VBA (`CadCommon.bas`) do not know what a hinge, a gear
or a FreeCAD script is. A new part, a new class of parts or a new CAD is a change of data and text, not of code.

## 2. The sequence (CadCommon.BuildAssembly)

1. For every part n: new design, the sheet's parameters, the steps of the part, save as `<Assembly.Name>.<Part>`.
2. The assembly: new design, the parameters, the saved parts brought in, the steps of the assembly (and the joints), save.
3. The control's CleanUp: with the part name after one part button, with `*` after the whole assembly.

Also: the `:CleanUp` text runs before every build; `::Image` makes a picture after each build when Parts Images is on.
Messages: only a failure shows one. Success is silent.

## 3. Where things live

| What | Where |
|---|---|
| Parameters of one design | the sheet: column A dotted name, B value, C unit, D comment |
| Number of parts, their names | cells `Assembly.Parts`, `Part.n.Name`; the class of the design: `Assembly.Class` ("Model" when empty) |
| How a CAD is found, started, talked to, closed | `::Settings`, `::Program`, `::WaitDelays`, `::McpCommand`, `::Run`, `::Reply`, `::Discard`, `::Close`, `::HasDoc` in `<CAD>.ini` |
| Opening the model, taking a picture | `::FileOpen`, `::Image` in `<CAD>.ini` |
| The frame of a part script and of the assembly script (Python CADs) | `::Helpers`, `::PartFrame`, `:Assembly`, `:CleanUp` in `<CAD>.ini` |
| The steps of one part, of the assembly, of the joints | the control's text of that CAD: `:Part.1` ... `:Part.n`, `:Assembly`, `::Joint` or `:Joint` (Build > Edit build instructions) |
| Hinge steps as VBA that write those lines | `ScSteps.bas`, `FcSteps.bas`, `FuSteps.bas` (not called from CadCommon.bas; how they reach the control was not traced here) |
| Everything generic (reading the sheet, the sequence, tokens) | `CadCommon.bas` |
| The pictures, the process, the MCP call | the control (`2. AxCAD`) and Mcp2Com (`1. Mcp2Com`) |

Label notation: a label with two colons (`::Name`) is hidden, with one colon (`:Name`) it is a menu item. A line that starts with `;`
is a comment. The details of every label are in `CAD action texts.md`.

Free labels: the names the VBA and the control look for (`::Settings`, `::Program`, `::Run`, `:Part.n`, `:Assembly`, ...) are
reserved; every other label is a name of the user's own and its text is a CAD script that the control runs. A free label shows in the Build /
Simulate menu (unless it starts with two colons). A label of the same name in the workbook (the
control's text, Build > Edit build instructions) replaces the label of the ini file: the workbook's text wins.

Labels per CAD today:

- SolidCraft: `::Settings ::Program ::WaitDelays ::McpCommand ::Run ::Reply ::Discard ::Close ::FileOpen ::Image :Assembly :CleanUp`
  (the steps are JSON command lines, so there is no `::Helpers` or `::PartFrame`).
- FreeCAD: the same as SolidCraft plus `::Helpers ::PartFrame` (Python frames).
- Fusion: as FreeCAD, with `::HasDoc` instead of `::Discard`.

## 4. Tokens

In the frames of the Python CADs (expanded by `CadCommon.PyFrame` / `PyTokens`):

| Token | Gives |
|---|---|
| `<<Helpers>>` (alone on a line) | the text of `::Helpers` |
| `<<Parameters>>` (alone on a line) | one Python assignment per numeric or text row of the sheet |
| `<<Steps>>` (alone on a line) | the steps of the part (its `:Part.n` text) |
| `<<Joint>>` (alone on a line) | the `::Joint` text, else the `:Joint` text |
| `<<ObjName>>`, `<<FilePath>>`, `<<DocName>>` | the part's object name, file and document name, as Python strings |
| `<<ClassName>>` | `Assembly.Class` as a Python string, the group name of custom properties (Fusion attributes, FreeCAD properties) |
| `<<AsmPath>>`, `<<AsmDoc>>` | the assembly file and document name |
| `<<Parts>>` | the list of (component name, part file) pairs |

A block token keeps the indent of its line for every line it brings.

In `::Run`: `<<Script>>` (the lines as one escaped JSON string), `<<Script4>>` (indented 4), `<<Commands>>` (joined with commas),
`<<NoRollback>>`. In `::FileOpen` and `::Image`: `<<File>>`. In `::McpCommand`: `<<Dir>>`, `<<Port>>`, `<<AllowPath>>`.

SolidCraft: its steps are JSON commands and take `<<name>>` as the value of the sheet row of that name (`CadCommon.Expand`),
for example `<<Aux.Plate.1.X.Left>>`.

Sheet rows become Python variables with the dots replaced by underscores: `Plate.1.Length` -> `Plate_1_Length`
(`Aux.*` helper rows too). Column A is the one place where a row gets its name; `NameRows` makes the workbook name from it,
so the cell formulas can use it.

## 5. Rules for extending

1. **Same sequence.** Do not add a step to the sequence for one CAD. If a CAD needs something extra, put it in its text.
2. **Nothing CAD-specific in the control or in VBA.** Tool names, JSON wrapping, Python, result words belong in `<CAD>.ini`.
3. **Nothing class-specific in the ini files.** No part, material or class name (the word "Hinge" must not appear). Use
   `<<ClassName>>`. The steps of a class belong to the sheet's class (the `:Part.n` texts), not to the CAD text.
4. **A new class of parts** (a gear, a cabinet): a new sheet with its parameters and `Assembly.*`, `Part.n.Name`, and for each CAD
   the steps of each part, the assembly steps and the joint text. No change in the control or in `CadCommon.bas`
   unless it needs something new (see 6).
5. **A new CAD:** a new `<Name>.ini` with the same labels, a free slot (1 to MAX_CADS in `::Settings`; MAX_CADS is 3 in the build),
   and its MCP command. The ini file alone adds the CAD to the list: the control makes its registry value `CAD\<name>` the first
   time and opens the Config window. Its scripts print result lines in the form the other CADs use (section 7). More than three CADs
   need the changes listed in section 16.
6. **A new token or a new kind of step:** add it only if it is general (usable by more than one class and CAD). Put it in
   `PyTokens` or `PyFrame`, and add it to the table in section 4 of this document at once.
7. **Results.** A script prints one `*_BUILT` line (FreeCAD: `FC_BUILT name volume= area= faces= edges= vertices=`), warnings as
   `FC_WARN` / `FU_WARN` and failures as `FC_ERROR` / `FU_ERROR`. The `::Reply` rules tell the control when a call failed.
   Comparing the printed volume and area across the three CADs is the first test of a new part.
8. **Material and colour:** an empty `Part.N.Material` takes `Assembly.Material`; the same rule is decided for `Part.N.Color`
   and `Assembly.Color` (Color is not used by any build text yet).
9. **Files:** `CadCommon.bas`, other `.bas` and `.ini` are CRLF; control sources (`.cpp`, `.h`, `.idl`) are LF; text pasted into the
   Edit window needs CR/LF; `.reg` files UTF-16LE with BOM; documents here CRLF, ASCII.
10. **Never put into a published folder:** private keys, certificates, customer or licensing files, Autodesk or Microsoft SDK
    files, personal paths. No obfuscation.

## 6. Where the rules are not yet met

Found in `CadCommon.bas` as read on 2026-12-18; the list of 2026-12-16 in `TODO.md` is the same one.

- `Kind()` and `Tag()` branch on the CAD's name (SolidCraft, FreeCAD, Fusion).
- A SolidCraft path remains in the code: `ScBatch`, `ScRun`, `ScSave`, `ScPartInserts`, `ScBuildAssemblyDoc`, `ParamCommands`,
  `Expand`, and the SolidCraft-only buttons Save Model and Push Parameters.
- The result prefixes `FC_` and `FU_` are written in `ResultLines` and `PyRun`.

Igor decides whether and when these are removed.

## 7. State of the three CADs

| | SolidCraft | FreeCAD | Fusion |
|---|---|---|---|
| Parts and assembly | built | built | built |
| Joints | `Hinge_J` revolute, limits 0 to 180 deg, two rigid joints | none: the assembly is a plain document of copied shapes | `<<Joint>>` line exists in `:Assembly`; a joint text was not checked |
| Picture | `::Image` | `::Image` | `::Image` |
| Class name in properties | not needed | `<<ClassName>>` | `<<ClassName>>` |

FreeCAD joint, to try next (from the FreeCAD wiki): the built-in Assembly workbench (solver of Ondsel) has a revolute joint, and a
Simulation tool from FreeCAD 1.1 that moves an assembly over a time range (default 0 to 4 s). Needed: the installed FreeCAD
version; the `:Assembly` text changed from loose `Part::Feature` copies to an assembly container with joints; whether the revolute
joint can carry a 0 to 180 deg limit.

## 8. 32-bit and 64-bit: what we tried (InprocHandler32, Server, Retry)

Details are in `Out of process control and printing.md` and `Out of process run sequence.md`. Two things in the older documents are
out of date: the compile switch `AXSC_SERVER_64` is no longer in `AxCADCom.cpp` (the registry value `Server` took its place), and
`GetWorkbook` was replaced by the `Worksheet` property and the `Starting` event.

**Aim.** A 32-bit Excel can only load a 32-bit in-process server, but the control should run as a 64-bit program. The control is
one file in two builds, `AxCAD32.exe` and `AxCAD64.exe`, with the same CLSID, each registered by itself (HKCU) in its own
registry view. Both builds must be registered after every rebuild.

**What was tried, in order**

| Step | Result |
|---|---|
| The 32-bit in-process factory forwards the creation: `CoCreateInstance(CLSID_View, NULL, CLSCTX_LOCAL_SERVER \| CLSCTX_ACTIVATE_64_BIT_SERVER)`; the control then lives in the 64-bit local server (`-Embedding`) | Works (checked with 32-bit Excel, Office 15): CAD window, Build, Fusion window, part thumbnails. The Excel process stays almost empty. |
| Print and Print Preview through `IViewObject::Draw` | Fails: a DC is valid in one process only, so the server got no usable DC; blank output. |
| `IDataObject::GetData` returning a metafile (plus `ViewChanged`) | Works. Sized from the metafile's reference device (HORZRES/VERTRES over HORZSIZE/VERTSIZE), not from 96 dpi; the DIB is handed over bottom-up. Verified: five cells whole in Print Preview. |
| `OleCreateDefaultHandler` from the factory | "Cannot insert object" in Excel; rewound. |
| Registry only: `InprocHandler32` = `ole32.dll` with `InprocServer32` removed (`InprocHandler test.reg`) | "Cannot insert control"; rewound. It proved nothing about the handler, because `InprocServer32` itself was gone. |
| `InprocServer32` + `InprocHandler32` (= `ole32.dll`) + `LocalServer32` in the 32-bit view, and a `LocalServer32` of the 64-bit file in the 64-bit view (`InprocServer plus Handler.reg`) | Works: insertion, screen, printing. This is the setup that runs. |

**What decides the way.** The factory (`AxHasInprocHandler` in `AxCADCom.cpp`) looks for the key `InprocHandler32` under the CLSID,
in the registry view of its own build. With the key and not already inside the server, it asks COM for the local server. Without the
key the control is made inside the host, as before, and `Draw` gets a real DC. `AXCAD_FORWARD_TO_LOCAL_SERVER` (1 or 0, compile time; it was `AXSC_FORWARD_TO_LOCAL_SERVER`)
turns the whole forwarding off. Whether Excel uses the handler for anything itself was not verified; what the tests showed is that a
missing `InprocServer32`, not the handler, broke insertion.

**`Server` and `Retry`** (text values under `InprocHandler32`; the code is written, **not tested**):

| Value | Meaning |
|---|---|
| `Server` = `64` or `32` | the platform of the local server that is asked for first; missing: the same platform as this build |
| `Retry` = `0` | stop if that server does not start |
| `Retry` = `1` | then try once more with the opposite platform |
| `Retry` = `2` | then make the control inside the host process; this is also the value when `Retry` is missing |

`InprocHandler Server Retry.reg` writes `Server` = 64 and `Retry` = 2 in both views (the 32-bit view: 32-bit host, 64-bit server;
the 64-bit view: the same platform). The registration code (`AxCADReg.cpp`) writes `InprocServer32` and `LocalServer32` only:
`InprocHandler32`, `Server` and `Retry` come from the `.reg` files today. If they are to be part of the registration, that code has
to write them.

**Limits found**

- Aggregation does not cross a process, so the control has no Excel wrapper around it out of process: the container properties
  (Name, Left, Top, Width ...) are missing from the Properties window; the control still answers to its name from VBA.
- The server cannot read the workbook through the control's site (`GetObjProp(Parent)` fails with 0x80020006), so the sheet hands it over:
  the `Worksheet` property (id 32), and the event `Starting` answered by `CadCommon.OnLoad Me`. A first Assembly picture is missing when
  `Workbook_Open` does not call `OnLoad`; the cause was not found.
- After a rebuild close Excel and end any old `AxCAD64.exe` (the old server process may be reused), rebuild and register both
  builds, and delete the workbook's `.exd` after an IDL change; re-register the type library for the `Worksheet` property.

## 9. Not tested (state of 2026-12-18; section 17 has the list of the control changes since)

- 64-bit Excel; the `Server` / `Retry` code under `InprocHandler32` (section 8); Save Compact out of process; resizing five or six times
  in one build (the control now follows the part pictures); a FreeCAD or Fusion run of the class-agnostic ini
  (`<<ClassName>>`); the `OutDir` change in the published `Mcp2Com.vcxproj`.

## 10. The gear: the first class after the hinge (4. Samples\3. CADs\Gear.xlsm)

Built on 2026-12-18 from HingeClass.xlsm (one sheet, Assembly.Class = Gear, one part, Part.1.Name = Gear). The tooth outline is
closed-form (involute points of the Rust gears plugin, checked to 1e-13 mm): one tooth wedge = 11 flank points per side, as ordinary
Aux.Gear.* rows (a mirrored side is the same row with Yn). So the list token expected earlier was not needed: the points are plain
numeric tokens. The "step that appears only sometimes" was also avoided: one formula covers every tooth count (the bore must be above 0).
Input check: Gear.Check.Text (OK, or what is wrong).

Steps are import files for Build > Edit build instructions (each starts with :Part.1; Import replaces the bag of that CAD):
Gear steps SolidCraft.txt (tried: the gear builds, 20 and 40 teeth), Gear steps FreeCAD.txt and Gear steps Fusion.txt (not tried; only
syntax checked). Steps of all three: wedge sketch (2 lines, 3 arcs, 2 splines), extrude, rotate/pattern by the tooth count and join,
hub disk, bore, material. No root fillet yet.

## 11. A class of one part: the part is the assembly

A gear (like any single part) needs no assembly document. Mark the part label hidden with two colons: ::Part.1. Then:

- Build / Simulate lists Assembly and CleanUp only; All is not listed (it is listed when the bag has a visible Part.n label), and
  Parts Images is not listed either (no part pictures to arrange).
- Menu Assembly builds the part: the control asks the sheet for Part.n instead of Assembly (BuildKey) when the bag has exactly one
  Part.n label and it is hidden. With more parts, Assembly brings the saved parts together as before.
- GetText("Part.1") also finds the hidden label ":Part.1" (HasText wants the hidden name, ":Part.1").
- The Build/Rebuild button calls CadCommon.BuildAssembly: with PartCount() = 1 and a hidden :Part.1 it builds the part and stops
  (RunImage, NameClean): no assembly document and no clean-up, so the part stays open in the CAD and its files stay.
- The file is <Assembly.Name>.<Part.1.Name> (Gear.Gear). FileOpen looks only for <Assembly.Name>.Assembly.<ext>, so it finds nothing
  after a one-part build (idea: fall back to the newest <Assembly.Name>.* file). Not done.

## 12. Available Designs and FileOpen follow Assembly.Name

The menu Available Designs lists only the files <Assembly.Name>.* of each CAD's folder (the control reads the sheet's row Assembly.Name:
Worksheet.Evaluate, else the rows A1:B400; no name found = all files). The first line of the submenu shows the name ("Assembly: Gear"),
or says it was not found. FileOpen opens the newest <Assembly.Name>.Assembly.<ext>.

Code changes of this day (all untested until the control is rebuilt): AxCAD.cpp (AssemblyName, menu filter, All and Parts Images
hidden, BuildKey, GetText of a hidden label) and AxCAD.h; CadCommon.bas (BuildAssembly, one part).

Ideas only (nothing decided): variants chosen from pictures (a preset writes values into the cells); one sheet per configuration
generated from templates, sample 10 of 100; a gear train (two gears and a revolute joint) as the first real assembly.

## 13. The control since 2026-12-18 (written, not compiled)

All of this was changed in `2. AxCAD` without compiling. Rebuild and register both builds, restart Excel, delete the workbook's
`.exd` (the IDL changed), re-import `CadCommon.bas`.

- **Names.** The classes are `CadLogic` and `CadMcp` (they were `ScLogic` and `ScMcp`); the messages are `WM_APP_CAD_*`, the switches
  `AXCAD_*`. The product is now `AxCAD` (it was `AxScFcFu`): the files, the ProgID (`AxCAD.View`), the type library and window class names, the
  built files (`AxCAD32.exe`, `AxCAD64.exe`) and the resource ids (`IDB_AXCAD`, `IDC_CFG_CAD1_*` to `IDC_CFG_CAD3_*`). The CLSID and the LIBID
  were kept, so a workbook that holds the control still finds it. Run `AxScFcFu32.exe /unregserver` (and the 64-bit one) before the
  first `/regserver` of the new build, or the old ProgIDs stay in the registry. Comments say "the CAD", not a
  CAD's name, except where a text is really about one (the port base 27910, the MCP command line of SolidCraft).
- **One CAD, many controls.** Several controls (on several sheets) can share one CAD. `CadHost` (id 34, set from the `Starting` event
  before the CAD starts) names the control whose CAD this one shares; this control then starts no CAD of its own, and the CAD window
  moves into it on a double-click (`TakeCad`, `MoveTo`). `CadCell` (id 33) is the cell of the Parts Images column that holds the
  CAD for this control (0 the assembly, n the part n); while the CAD is in another control it is the cell this control had it in last,
  and it is saved with the workbook. Setting it takes the CAD into that cell and opens its model. A `Worksheet_Activate` in the
  sheet's code calls `CadCommon.OnActivate`, which sets it, so the CAD follows the sheet that is shown.
- **Dock is reduced to two states.** `Dock` (id 5) is 0 (the CAD is inside the control) or 1 (Full window: the CAD covers the sheet
  area of Excel's window and stops above the tab bar). It is temporary and not saved with the workbook. It ends when another sheet is
  shown (`Worksheet_Activate`) or with the same gesture again: a double-click on the top edge, or the menu item Full window.
  `AllowDock` and the Left and Right modes are gone from the IDL. The old samples `TestAxApp.bas` and the `door` sheet code still use
  `AllowDock` and fail against this control.
- **Parts Images On / Off.** On: the control shows the CAD and one picture for every part; Off: the whole control is the CAD again, and
  the CAD goes back to the assembly (it opens the assembly model). Tried by Igor ("works perfect").
- **Available Designs.** The menu lists the files of the current Assembly.Name in the CAD's folder, and a click opens one.
- **Messages.** A build that works shows no message box; only a failure does.
- **Save Compressed.** Excel stores a raw-pixel picture of every control in the file, which makes the file large. The menu Save
  Compressed Workbook (method `SaveCompressed`, id 26) makes the control white, saves, and gives the real picture back. The control
  raises `WhiteOn` first and `WhiteOff` last; the sheet's `CAD_OnEvent` answers with `CadCommon.WhiteAll`, which calls `SetWhite`
  (id 35) on every control of the workbook, so that all the pictures are small. The sheet code needs a `Case "WhiteOn"` and a
  `Case "WhiteOff"` line. Save As is not compacted (it passes through).
- **Menu.** The first item of the menu names what was clicked (a picture of the control or the CAD). Not tested.
- **Saved state.** The control writes its own stream into the workbook: the header (port, two Dock fields no longer used, the program
  path), the text bags of the CADs and short trailers (`CAD1` the CAD name, `IMG1`, `LST1`, `PTS1`, `PIM1`, `CEL1`, `BGN1`). The
  Dock fields are read and ignored. The magic number of the header is unchanged, so older workbooks still load. A clean-up of this
  layout (the unused header fields, the Port, the program path stored in the workbook, which is a personal path) is planned for a time
  when the workbooks can be saved once again; see section 16.

## 14. A class sheet, in short

Header rows `Part` / `Part.Class` / `Part.Name` / `Part.Filename` (a class of one part) or `Assembly.*` (parts and an assembly); the
public rows are prefixed with the class name. Sections: `Public Input:` (yellow cells the user changes), `Public Output:` (derived
values: counts, checks), `Private:`, `Aux:` (helper numbers such as the points of a tooth), `Sequence:`. A class of one part marks its
part label hidden (`::Part.1`, section 11); an assembly has `:Part.n` labels. The steps of SolidCraft are JSON lines with
`<<Row.Name>>` tokens; the steps of FreeCAD and Fusion are Python.

## 15. The samples (4. Samples\3. CADs)

| Class | Files | State |
|---|---|---|
| Hinge | `Hinge.xlsm`, `HingeClass.xlsm`, `HingeClass1.xlsm`, `ScSteps.bas`, `FcSteps.bas`, `FuSteps.bas` | built in all three CADs |
| Gear | `Gear.xlsm`, `Gear steps *.txt` | SolidCraft tried; FreeCAD and Fusion not run (section 10) |
| Rack and pinion | `RackPinion rows.txt`, `RackPinion steps *.txt` | rows and steps for the three CADs written; this document does not record which of them were run |
| Helical gear | `Helical rows.txt`, `Helical steps *.txt` | built in SolidCraft (the teeth lean); FreeCAD and Fusion not run |
| Planetary gear set | `Planetary rows.txt`, `Planetary steps *.txt` | SolidCraft built; the carrier, the joints and Simulate are not finished; FreeCAD and Fusion not run |

`Gears.xlsm` to `Gears5.xlsm` are Igor's own working copies of the gear sheets. A rows file is pasted into a sheet and a steps file
imported into Build > Edit build instructions (it starts with its `:Part.n` label; Import replaces the bag of that CAD).

Helical: the hand is the row `Helical.Hand` (`Right` or `Left`). A data-validation list on that cell (Data > Data Validation > List,
`Right,Left`) is the better way to choose it, but a validation cannot travel in a pasted rows file. The sign of the twist for the
left hand was not verified in any CAD (set it to Left, rebuild, look at the lean; Fusion's twist sign especially).

## 16. What is still fixed at three CADs, and what is open

- `MAX_CADS` (in `AxCADLogic.h`) is the number of CAD slots in the control; all loops and checks use it. Raising it also needs:
  rows in the Config dialog resource (`IDD_CONFIG`; the code reads `kCfgRows`, 3), menu ids (the CAD menu uses 1 to MAX_CADS, and Full
  window uses 10, so MAX_CADS must stay below 10), and the saved state: the first three bags have fixed places in the stream, the
  bags of slots above three go into the trailer `BGN1` (count, then the bags).
- `Kind()` and `Tag()` in `CadCommon.bas` still branch on the CAD name; SolidCraft takes a JSON batch and FreeCAD and Fusion Python,
  as in section 6.
- Not decided: `SetApp` (a control that runs without a container docks into another application's window instead of the screen) is
  the one place left that is more than "inside the control" or "Full window".
- Ideas, not decided: an export that makes a folder with a copy of the workbook ("send fixed": the current CAD only, steps expanded and
  formulas turned into values; "send full": all CADs, unchanged), designs and pictures stored inside the control's stream;
  inverse sheets driven by a stock part (design around the pin you have); a part that remembers the sheet it came from.

## 17. Not tested since 2026-12-18

Everything in section 13 except Parts Images On / Off; the `MAX_CADS` edits and the trailer `BGN1`; the renamed identifiers
(`Cad*`, `AXCAD_*`); the comments added on 2026-12-21 were checked to leave the code unchanged but the control was not rebuilt.
Add to the list of section 9 the FreeCAD and Fusion builds of the gear classes of section 15.
