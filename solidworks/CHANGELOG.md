# Changelog

All notable changes to ePDM for SolidWorks are documented in this file. Until 0.9 the macros
and the drawing sheet were released with ePDM itself; see the
[ePDM changelog](https://github.com/pawelcel/EasyPDM/blob/main/CHANGELOG.md) for that history.

## [Unreleased]

### Changed (ePDM, December 2026)
- File properties use the prefix `EPDM_` (`EPDM_ItemId`, `EPDM_ItemNumber`, `EPDM_ContentVersion`, `EPDM_Name`, `EPDM_Mass`, `EPDM_Material`); the Upload macro migrates the old `EasyPDM_*` ones, the add-in reads both. Settings registry branch `ePDM` with fallback to `EasyPDM`. Drawing objects are named `ePDM …` (old `EasyPDM …` ones are replaced). Polish and German texts removed from the add-in and the sheet-format macro.

### Added (ePDM, December 2026)
- `EPDM_category` (item category, codes from `GET /api/item-categories`) and `EPDM_Type` (item kind, Ukrainian label) kept in sync with ePDM on every CAD upload; a conflict asks which side wins.

## [0.9.6] (ePDM-uk)

### Changed (ePDM-uk)
- **CAD files keep their own name.** Upload no longer saves the part, assembly or drawing under the record name: the file is uploaded under its own name (the part / assembly code) from its own folder, so the references of assemblies and drawings stay as SOLIDWORKS saved them. Only a never-saved document is saved under the record name. The server refuses a CAD name already used by another item. A rename is done in SOLIDWORKS (Rename with references, Pack and Go) and uploaded again. STEP, PDF and the model image are still named record + revision.

## [0.9.5] (ePDM-uk)

### Changed (ePDM-uk)
- **English only, ePDM name, port 5055.** The Upload and Download macros speak English only (the Polish and German text tables and the language detection were removed), user-facing texts say "ePDM" instead of "ePDM", and the default server address of the macros and the add-in is http://localhost:5055/api. Unchanged on purpose: module names EasyPDMUpload / EasyPDMDownload (the add-in calls them), the registry section "ePDM" (login shared with the add-in), the custom properties ePDM_* in existing files and the drawing table names.

## [0.9.4] (ePDM-uk)

### Changed (ePDM-uk)
- **CAD file names without a revision.** Upload names the part, assembly and drawing "C0012(Bracket).SLDPRT" (no "R3"), so assemblies and drawings keep finding their components across revisions; the revision label goes into the custom property **EPDM_Revision** of the file instead (usable in title blocks and BOM columns). STEP, PDF and the model image still carry the label ("...R3.pdf"). The server keeps only the current CAD file and drawing, and a PDF / STEP per revision. Download asks before replacing a local file of the same name that differs from the one in ePDM, and the add-in reads the local revision from EPDM_Revision.

## [0.9.3] (ePDM-uk)

### Added (ePDM-uk)
- **Revision phases R / Y / G.** Needs the ePDM-uk server with migration 082. Files are named with the server's revision label ("C0012(Bracket).R3.SLDPRT", ".G1.step", ...) instead of a letter computed by the macro (an older server still gets the letter). When Upload returns a released item to work it asks for the phase of the new revision (R development, Y pre-series, G serial production; forward only, R -> G allowed; purchased / standard / client-supplied items stay G). The document panel shows the phase in colour and has a "Revision phase..." button for an item In progress, and the outdated-component check compares phase labels (R < Y < G, then the counter); files named with old letters are compared by revision number as before.

## [0.9.2]

**In short:** the target folder of Download and Upload no longer nests a new subfolder on every run.

Update: close SOLIDWORKS, unpack the new zip over the old folder and run `install.cmd` as administrator again.

### Fixed
- **Nested target folders.** A target folder typed as a bare name (e.g. `test`) was taken relative to the current SolidWorks folder, which is the folder last downloaded into, so every Download or Upload added another level (`D:\Documents\test\test\test…`). Both macros now ask for a full path (`D:\…` or `\\server\…`) and no longer offer a relative one remembered by an older version. ([#1](https://github.com/pawelcel/EasyPDM-SolidWorks-Addon/issues/1))

## [0.9.1]

**In short:** assembly drawings get a parts list, and their balloons follow it. Upload draws the assembly's direct components as a table above the processes table, numbered by their position in the structure in ePDM, and sets the drawing's balloons to the same numbers. Needs [ePDM 0.9.4](https://github.com/pawelcel/EasyPDM/releases/tag/v0.9.4) or later.

![An assembly drawing in SOLIDWORKS: the parts list above the title block, balloons numbered from it](https://raw.githubusercontent.com/pawelcel/EasyPDM-SolidWorks-Addon/v0.9.1/docs/images/drawing-parts-list.png)

Update: close SOLIDWORKS, unpack the new zip and both new `.swp` macros over the old folder and run `install.cmd` as administrator again.

### Added
- **Parts list on assembly drawings.** On the first sheet of an assembly's drawing, Upload builds a parts list above the processes table, as ePDM for FreeCAD 0.9.9 does: number, drawing number (with the name's translations under it), manufacturer / standard, order numbers and quantity of each direct component, numbered by its position in the assembly's structure in ePDM, 156 mm wide against the frame's right edge, continued in a column to the left when it would reach the revisions table or the top of the frame. Needs ePDM 0.9.4 or later.
- **Balloons numbered from the parts list.** Every balloon on the drawing gets the number of the component it is attached to (through the component's ePDM item), so the balloons, the list and the structure in ePDM agree; a balloon on something not on the list keeps its text. The number becomes the balloon's own text (as "Balloon text: Text" in its properties), so the balloon keeps its place, leader, style and size.

## [0.9.0]

**In short:** the first release of ePDM for SolidWorks on its own, and the first with an add-in. An ePDM tab in the CommandManager with Upload, Download, Lock and Log in/out; a document panel in the Task Pane with the item's record, revision, status and lock, and for an assembly the tree of its components marked current or outdated; an Upload that refuses work built on outdated files; signing in through the browser, so SOLIDWORKS never sees your password; English, Polish and German, following SOLIDWORKS' language.

![The ePDM tab in SOLIDWORKS: Upload, Download, Lock (pressed: you hold the lock) and Log in/out (pressed: signed in)](https://raw.githubusercontent.com/pawelcel/EasyPDM-SolidWorks-Addon/v0.9.0/docs/images/ribbon.png)

![A part with the ePDM document panel in the Task Pane: its record, revision, status and who holds the lock](https://raw.githubusercontent.com/pawelcel/EasyPDM-SolidWorks-Addon/v0.9.0/docs/images/panel-part.png)

![The document panel for an assembly not uploaded yet: its component, twice, is the newest file in ePDM](https://raw.githubusercontent.com/pawelcel/EasyPDM-SolidWorks-Addon/v0.9.0/docs/images/panel-assembly-closeup.png)

**Install** (Windows, SOLIDWORKS 2024 SP5 tested; needs an [ePDM 0.9](https://github.com/pawelcel/EasyPDM/releases) server):

1. Download `ePDM_SolidWorks_Addin_v0.9.0.zip` and the two compiled macros `EasyPDMUpload.swp` and `EasyPDMDownload.swp` below.
2. Unpack the zip into a folder that stays (for example `C:\ePDM\SolidWorks`) and put both `.swp` files into the same folder.
3. Close SOLIDWORKS, right-click `install.cmd` → **Run as administrator**.
4. Start SOLIDWORKS: the **ePDM** tab appears for parts, assemblies and drawings (other Windows users tick ePDM under Tools → Add-Ins). **Log in/out** signs you in through the browser.

Updating from a test build: close SOLIDWORKS, replace the files in the same folder and run `install.cmd` again. `uninstall.cmd` (as administrator) removes the add-in.

The ePDM drawing sheet formats and templates are not attached; take them from [`templates/` at this release](https://github.com/pawelcel/EasyPDM-SolidWorks-Addon/tree/v0.9.0/templates). Until now the SolidWorks macros and sheets were released with ePDM itself, up to [ePDM 0.9.0](https://github.com/pawelcel/EasyPDM/blob/main/CHANGELOG.md).

### Added
- **The ePDM add-in**: an ePDM tab in the CommandManager for parts, assemblies and drawings, and a Tools → ePDM menu. Upload, Download and Log in/out run the ePDM macros, compiled next to the add-in, so they behave exactly like the macros; the add-in finds the macro's module by itself, whatever it was named when the macro was compiled.
- **Document panel** in the Task Pane: who is signed in and where, the active document's item (record, name, revision, status, who holds the lock) with Refresh, Open in browser, Lock / Release, Upload and Log in / Log out, and for an assembly the tree of its components marked ✓ newest, • changed here, – not in ePDM yet or ⚠ newer file in ePDM, with who uploaded it and when. It follows the active document and asks the server in the background.
- **Lock** and **Log in/out**, one button each: Lock is pressed while you hold the lock and greyed out for a released item or someone else's lock; Log in/out is pressed while you are signed in.
- **Upload refuses work built on outdated files**: when the document or one of its components has a newer file in ePDM (a new revision, or the same revision uploaded again), Upload lists them with who uploaded the newer file and when, instead of sending. Needs an ePDM 0.9 server.
- **Version stamp on every upload.** The Upload macro writes a new `EPDM_ContentVersion` custom property into the part or assembly before sending it, so ePDM recognises the file also after SOLIDWORKS saves it again unchanged. For files the macro copies into ePDM's shared storage the server keeps the stamp from the next ePDM release; until then those files are recognised by their content and revision.
- **Signing in through the browser everywhere**: when the login is missing or expired, Upload and Download (from the add-in or as macros) open the browser sign-in instead of asking for a login and password. The password login remains only for ePDM servers before 0.9.
- English, Polish and German, in SOLIDWORKS' own language (English when "Use English language menus" is ticked); the macros follow it too instead of the Windows display language.
- The add-in writes what it asked the server and decided to `%TEMP%\ePDM_addin.log`, beside the macros' logs.
- **A repository of its own**, moved out of ePDM (`EasyPDM.SolidWorks/`) with its history.

### Fixed
- **Signing in through the browser left the macros logged out** (the macros of ePDM 0.9.0). They talked to the server through WinINet, whose cookie jar, shared with Internet Explorer, kept the cookie of an earlier password login and sent it beside the new token; the server took the old, revoked one. They now use WinHTTP (`MSXML2.ServerXMLHTTP.6.0`), which has no shared jar and no cache.
- **Log in on a server before 0.9** said the login failed; it now says the server is too old for the browser sign-in.
