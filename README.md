![AxCAD](Doc/Images/AxCADLogo.png)

# AxCAD: Excel as the design surface for SolidCraft, FreeCAD and Fusion

One Excel sheet holds the parameters of a part or an assembly. A small ActiveX control on the sheet starts a CAD, shows it
inside the sheet, and builds the same part in SolidCraft, FreeCAD or Fusion from the same table. The parameters stay in Excel,
where they have formulas, tables, drop-downs, comments and the rest of what Excel offers.

[<!-- Embed Gears.xlsm / SolidCraft demo GIF or MP4 here -->](https://github.com/user-attachments/assets/dc88852d-ae1d-4f7a-b062-64bf3c48b55e)

It is a generator, in the sense of a CAD plugin: every change of a parameter is a rebuild from the steps, not an edit of a
feature tree in the CAD. What it adds is one definition that drives three CADs, written in a sheet that anyone can read and change
without programming a plugin.

## Where it fits

AI-aided CAD through MCP is contemporary, and the author believes it has an extremely bright future. But the majority of engineers
still work with the tools they have used for many years: Excel, and the CAD systems they know. AxCAD starts from there. It puts
the CAD inside an Excel sheet and drives it from the sheet, so those engineers keep working the way they work.

The parametric parts in the sample sheets (hinge, gears, planetary set) were designed inside Excel once, with the help of AI.



After that no AI is needed. The sheets and workbooks run without it: Excel talks to the CAD through COM (the control and Mcp2Com,
and the CAD's MCP server is an ordinary program), so the existing engineering crowd can reuse them as they are.

## What is in it

    Excel sheet + VBA  ->  the AxCAD control (ActiveX)  ->  Mcp2Com (COM front end)  ->  MCP server of the CAD
                                                                                              SolidCraft: solidcraft-cli mcp
                                                                                              FreeCAD:    execute_code
                                                                                              Fusion:     fusion_mcp_execute

| Folder | What |
|---|---|
| `Src` | the control: C++ with no ATL and no C runtime, one `.exe`-shaped file that Excel loads as a server. `AxCAD.sln`, `build.cmd` |
| `Bin\Release` | the built control (`AxCAD32.exe`, `AxCAD64.exe`), `Mcp2Com32.exe` and `Mcp2Com64.exe`, and the three `.ini` files the control reads from its own folder |
| `Samples` | `CadCommon.bas` (the build sequence), the sample workbooks, and the rows and steps files of the sample classes: hinge, gear, rack and pinion, helical gear, planetary gear set |
| `Doc` | notes: `Current state and rules of extending.md`, and the two out-of-process notes (`Out of process control and printing.md`, `Out of process run sequence.md`), and `Images` |

The notes in `Doc` were written in the working folders of the author. Their names map to these folders: `2. AxCAD` is `Src`,
`3. Bin\Release` is `Bin\Release`, `4. Samples\3. CADs` is `Samples`, `5. Doc` is `Doc`, and `1. Mcp2Com` is the separate
Mcp2Com repository.

## The idea in four lines

1. Every CAD gets the same sequence from the sheet: each part, then the assembly, then the pictures.
2. What differs between CADs is only text, and it lives in `<CAD name>.ini` next to the control. Neither the control nor the VBA
   knows what a hinge or a FreeCAD script is.
3. A new part, a new class of parts or a new CAD is a change of data and text, not of code. A new CAD needs only its own `.ini` and new build instructions, with the logic and the commands specific to that CAD.
4. A label in the workbook (Build > Edit build instructions) replaces the label of the same name in the `.ini`.

## New system features

The control is more than a CAD viewer on a sheet: it is both an in-process and an out-of-process ActiveX control. It might run in
its own process, as a local server, and still sits in the client's window, activates, draws and prints there as if it were
in-process. That takes four COM techniques that are not found together in ordinary ActiveX controls, and they matter beyond this
project:

1. **One binary is both an EXE and a DLL.** `AxCAD32.exe` and `AxCAD64.exe` are normal executables, and Excel, or any other client (container), also loads the
   same file as an in-process DLL, through `LoadLibrary` and `DllGetClassObject`. At load time the control relocates itself: it resolves its own imports and
   sets up its thread-local storage. There is no second build and no separate DLL.
2. **One binary is both the in-process and the local (out-of-process) server.** `InprocServer32` and `LocalServer32` of the
   control's CLSID point to that one file. Loaded by Excel or another client it is the in-process server; started with `-Embedding` it is a
   local server. The same code serves both.
3. **An out-of-process control that prints.** COM cannot pass a device context between processes, so an out-of-process control
   normally shows blank in Print and Print Preview. This one answers `IDataObject::GetData` with a metafile drawn by the same
   code as the screen, and Excel, or another client, uses it for the picture, for printing and for print preview. The control is registered with
   `InprocHandler32` next to `InprocServer32` and `LocalServer32`, so insertion, display and printing all work.
4. **A 64-bit or 32-bit out-of-process control in a container of the opposite bitness.** The protocol is plain COM: the
   container loads the in-process module of its own bitness and calls the class factory as for any usual ActiveX control. In
   addition to the in-process creation, that custom class factory is optionally able to create a local server of the same CLSID,
   of the same or the other bitness (`CLSCTX_ACTIVATE_64_BIT_SERVER` for a 64-bit server, the 32-bit counterpart for the other
   direction). Either way the control lives in its own process, with the CAD window inside the sheet, and the container process
   stays almost empty. A 32-bit Excel, or any other 32-bit client, hosts the 64-bit control this way, so a modern 64-bit CAD can
   live in an older 32-bit Office or another 32-bit application.

In addition to the mixed-platform advantage and the smaller memory footprint in the container, this technique makes any ActiveX
container able to withstand a possible crash of an ActiveX component, as the component is now out of process.

The details and the switches are in `Doc\Out of process run sequence.md` and `Doc\Out of process control and printing.md`.

## Requirements

- Windows, Excel with macros enabled. Developed and tried on one machine: 32-bit Office 2013. 64-bit Excel is not tested.
- Visual Studio with the C++ desktop workload (the project uses toolset v145 and the Windows 10 SDK).
- `Mcp2Com` registered (`Mcp2Com64.exe /RegServer` or `Mcp2Com32.exe /RegServer`). Its source is in its own repository, [IgorTebelev/Mcp2Com](https://github.com/IgorTebelev/Mcp2Com); the two
  executables are in `Bin\Release` for convenience.
- At least one of SolidCraft, FreeCAD or Fusion. The CADs are not part of this repository and none of their files are.
- FreeCAD: the FreeCAD MCP addon (`freecad-mcp`) in FreeCAD's `Mod` folder, of the same version as the `freecad-mcp` that `uvx` starts;
  a mismatch is reported when a model is opened. Fusion: its own MCP server must be on.

## Quick start

The CADs and their MCP servers, where to get them:

- SolidCraft: [solidcraft.io/download](https://solidcraft.io/download). The MCP server is `solidcraft-cli mcp`, in the same download.
- FreeCAD: [freecad.org](https://www.freecad.org). The MCP addon is [freecad-mcp](https://github.com/neka-nat/freecad-mcp).
- Fusion: [autodesk.com/products/fusion-360](https://www.autodesk.com/products/fusion-360). Its MCP server is built in, see
  [Autodesk Fusion MCPs Overview](https://help.autodesk.com/view/fusion360/ENU/?guid=FMCP-OVERVIEW).

1. Build: `Src\build.cmd` for Win32, and `Src\build.cmd x64` if you want the 64-bit server. Close Excel first. The result goes to
   `Bin\Release`. Or use the files that are already there: they are built from the current source, but have not had a full
   regression pass since the recent edits (see State, honestly).
2. Register for the current user: run `Bin\Release\register.bat` (it registers the AxCAD and Mcp2Com exes that are in the folder;
   `unregister.bat` removes them). If an older build with the name `AxScFcFu` was registered, run its `/unregserver` first.
3. The three `.ini` files stay in the same folder as the control: it reads them from there. Edit them in that folder.
4. Open a sample workbook from `Samples`, import `CadCommon.bas` if the workbook does not have it, and use the control's menu. The
   first time, the Config window asks which CADs are on this computer and where their programs are.
5. Build > Edit build/simulate instructions: enter the build instructions for your CAD and your part.

## What the control does

- Starts the CAD and puts its window inside the control, in a cell of the sheet. A double-click on the top edge, or the menu item
  Full window, makes it cover the sheet area of Excel's window; it goes back by itself when another sheet is shown.
- The menu, Parts Images, Workbook All and the compressed save are described under Using the control, below.
- Out of process: a 32-bit Excel can host the 64-bit control. The control then draws itself for Excel as a metafile through
  `IDataObject::GetData`, which is what makes printing and print preview work.
  `Doc\Out of process control and printing.md` has the details; it is written up so that it can be read on its own.

## Extending it

Read `Doc\Current state and rules of extending.md`. The rules in one place: nothing CAD-specific in the control or in the VBA,
nothing class-specific in the `.ini` files, and a new class of parts is a sheet and its steps.

## State, honestly

- All the sample classes (hinge, gears, rack and pinion, helical gear, planetary set) are built in all three CADs. The planetary
  set has no finished carrier, joints or Simulate yet.
- Parts of the control were changed after the last full test (Full window, the number of CAD slots, the saved-state layout, many
  comments, the rename to AxCAD). `Bin\Release` holds binaries built from the current source, but they have not had a full regression pass since those edits. Build it yourself before relying on any of it.
- A Fusion model that is opened gets the name of the model as its document name, and nothing is saved to the cloud.
- The number of CADs is a build setting (`MAX_CADS` in `AxCADLogic.h`), three in this build. Nothing in the design stops you from
  reducing or extending it. More CADs need rows in the Config dialog and a few more changes, listed in
  `Doc\Current state and rules of extending.md`, section 16.
- Provided AS IS, without warranty and without support.

## Using the control

This part is for engineers, and for anyone who wants to experiment with the sample sheets. It walks through the control on a sheet,
from the first look to the last menu item. Every picture is a still from a screen recording of the sample hinge and gear workbooks
with SolidCraft.

### 1. What you see on the sheet

The control sits in a few cells of the sheet, next to the table of parameters. It starts a CAD and shows the CAD window inside
those cells. Nothing else is added to the sheet: no toolbar, no buttons. Everything the control offers is in one menu.

![A gear sheet with the CAD in the control](Doc/Images/gear-sheet-with-cad.png)

The sheet is the definition of the part. The control reads its labels and values, and a build sends the steps of the class to the
CAD with those values filled in. Change a value, build again, and the CAD shows the new part.

### 2. The top edge

The menu is on a thin strip along the top edge of the control. Move the mouse onto it: the pointer turns into a four-way arrow.
That is the place to press the right mouse button. Anywhere else in the control the mouse belongs to the CAD, as usual.

![The pointer on the top edge](Doc/Images/edge-cross-cursor.png)

Two more things happen on that strip:

- A double-click switches Full window: the CAD covers the sheet area of Excel's window. A second double-click, or the menu item
  Full window, puts it back. It also goes back by itself when another sheet is shown.
- The right button opens the menu described below.

### 3. The menu

The right button on the top edge gives this menu. The first item is the part or the assembly of the cell under the cursor. Then
Build, Simulate (only when the sheet has simulation steps), Select CAD, Full window, Parts Images, and Save.

![The menu on the top edge](Doc/Images/edge-menu-main.png)

Full window has a check mark while the CAD covers the sheet area. Parts Images has one while the pictures are shown.

#### The first item: this part or the assembly

When the CAD is in the cell of a part, the first item is a submenu named after that part. It holds one command for the part and,
when the sheet has an All, one for everything. The wording depends on the file: Build when the model file is not there yet,
Rebuild when it is. Build All and Rebuild All are the same All as in the Build menu.

![Rebuild and Rebuild All](Doc/Images/edge-menu-assembly-rebuild.png)

#### Build

Build lists the labels of the build instructions of the current CAD, in this order: every part, then the assembly, then CleanUp,
then All, then Available Designs and Edit build/simulate instructions.

![The Build menu](Doc/Images/edge-menu-build.png)

- A part or the assembly: builds just that one. The control does not build anything itself; it raises the event
  `BuildRequested` with the label, and the VBA of the sheet (`CadCommon.bas`) does the work.
- All: every part, then the assembly.
- CleanUp: closes the documents that the CAD has open and removes what the build left in its folder.
- Available Designs: the files of the CAD that are already in its folder next to the workbook, listed for each CAD. The list is
  limited to the files of this sheet's assembly name. A click opens the file in the running CAD.
- Edit build/simulate instructions: opens the steps, see below.

When two or more sheets of the workbook have a control, they share one CAD, and Workbook All appears below All. It builds every
sheet that has a control, in tab order, the CAD follows from sheet to sheet, and the sheet you started from is shown again at the
end. It stops at the first sheet that fails.

![The Build menu with Workbook All](Doc/Images/build-menu-workbook-all.png)

#### Edit build/simulate instructions

The steps of the class are plain text, a block for each part, written in the language of the CAD (for SolidCraft these are
commands, for FreeCAD and Fusion they are scripts). The window shows the steps of the current CAD.

![Edit build/simulate instructions](Doc/Images/build-instructions-dialog.png)

Clear empties the box. Import reads the steps from a file, Export writes them to a file. OK keeps the text in the workbook. A
label stored in the workbook replaces the label of the same name in the CAD's `.ini` file, so a sheet can carry its own steps
without touching the program's files.

These instructions are not fixed. They were written by the designer or programmer of the sheet, possibly with the help of AI,
for that specific CAD system. They can be adjusted, or rewritten for a different part or for a different build logic, right here
in this window, and the next build uses the new text.

#### Simulate

When the sheet has simulation steps, they appear next to Build: one item with its own name, or a submenu when there are several.
The control runs a simulation itself, and Esc or a click stops it.

#### Select CAD

The sheet can be built in SolidCraft, FreeCAD or Fusion from the same table. Select CAD switches between them. The check mark is
the CAD that is set; a CAD that is not configured is greyed out. None leaves the sheet without a CAD (then there are no Build,
Simulate or Full window items).

![Select CAD](Doc/Images/edge-menu-select-cad.png)

- CAD Config... sets the program of each CAD: the path, a check box, and Browse.
- CAD Statistics... shows, for each CAD, the program, the files in its folder next to the workbook, what CleanUp would remove, the
  build steps stored in the control and the registry settings. It is read only.

Both windows show folder paths of your computer, so they are not pictured here.

#### Full window

Puts the CAD over the whole sheet area, with the tab bar free, and back again. The same as a double-click on the top edge.

#### Parts Images

With Parts Images on, the control shows a picture of the assembly and of every part, one in its own cell below the CAD, as in the
picture of the hinge. A part that has no model file yet shows an Under Construction mark.

![The menu on a part cell](Doc/Images/part-cell-menu.png)

The CAD can be taken into any of those cells to open the model of that part. A double-click on a picture does it, and so does the
first item of the menu when the menu is opened over that picture. After that, the first item is the submenu with Build or Rebuild
described above.

![Parts Images and the Build menu](Doc/Images/parts-images-menu.png)

#### Save

- Save Compressed Workbook: the default Excel save keeps a metafile picture of every control in the file, and for a control that
  shows a CAD that picture is large. The control reduces the size of that metafile: while saving, it draws an empty white
  rectangle instead of the CAD, so the file stays small.
- Export Workbook To...: writes a copy of the workbook without the CAD. The sheet makes the copy.

## License

MIT. See `LICENSE`. SolidCraft, FreeCAD and Fusion are products of their owners; this project is not affiliated with them.

*Copyright Igor G. Tebelev TIG(c) 2026*
