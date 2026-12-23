Bin\Release

The folder of the control. Excel loads the control from here, and the control reads its CAD files from here.

AxCAD32.exe, AxCAD64.exe
    The control (a 32-bit and a 64-bit server). Built from Src.
Mcp2Com32.exe, Mcp2Com64.exe
    The COM front end for MCP servers. Its source is in the Mcp2Com repository.
SolidCraft.ini, FreeCAD.ini, Fusion.ini
    One file per CAD: how it is found and started, and the text of its actions. The control reads them from this folder.
UnderConstruction.png, WaterMark.png
    The pictures the .ini files name in placeholder: and watermark:. The control reads them from this folder.
register.bat, unregister.bat
    Register and unregister everything that is in this folder.

Run register.bat to register everything that is in this folder for the current user, and unregister.bat to remove it. Close Excel first.
By hand: AxCAD32.exe /regserver and Mcp2Com32.exe /regserver (/unregserver removes).

A new CAD is a new <name>.ini here with a slot: line in its ::Settings label, and the build instructions for that CAD.
