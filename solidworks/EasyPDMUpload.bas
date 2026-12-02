Attribute VB_Name = "EasyPDMUpload"
Option Explicit

' ============================================================================
' EasyPDMUpload -- SolidWorks macro that uploads the active document to ePDM.
'
' All comments/strings are in plain English (ASCII only) on purpose -- VBA's file import
' does not reliably handle UTF-8, and Polish diacritics got corrupted (mojibake) both in
' the code editor and in dialogs shown to the actual user. Confirmed in practice.
'
' This is the COUNTERPART of ePDM-FreeCAD-Addon/freecad/ePDM/upload.py, not a 1:1 port -- VBA
' has no built-in JSON and no dialog windows without separate binary files (UserForm), so:
'   - JSON: own minimal parser/builder (below), good enough for this specific API's
'     response shapes -- NOT general purpose.
'   - Dialogs: plain InputBox/MsgBox instead of dropdowns/Qt forms -- a plain InputBox
'     cannot mask a typed password with asterisks. NO UserForm anywhere in this file --
'     see the "browser ticket flow" section below for how the wait-for-browser step works
'     without one.
'   - Recognizing an "already uploaded" document: NOT via label/filename (SolidWorks has
'     no equivalent of FreeCAD's free-form label) -- via document Custom Properties
'     (EPDM_ItemId/EPDM_ItemNumber), written into the file itself after a successful
'     upload. More durable than the FreeCAD approach (also works in a brand NEW session,
'     no need to manually save after a label change) -- and reliable enough that THIS ONE
'     decision point stays fully local/native, see "What it does" below. CAVEAT (confirmed
'     in practice, no code-level defense possible): SolidWorks's own native "Save As" (done
'     manually by the user, outside this macro) COPIES Custom Properties along with
'     everything else -- Save-As'ing an already-linked part to start a genuinely DIFFERENT
'     part silently inherits the old EPDM_ItemId/EPDM_ItemNumber, so the macro would
'     otherwise "recognize" the new part as the OLD item and overwrite its content on the
'     next upload. The "already linked, attach as new revision?" confirmation (see "What it
'     does" below) shows the linked item's own number/name specifically so the user has a
'     chance to notice a mismatch before confirming -- if this ever happens, decline (No)
'     and link the new part to the CORRECT item manually via the browser's "Attach to
'     existing" instead of "already linked".
'
' What it does (top-level document, Sub "main"):
'   - Document ALREADY linked to a PDM item (Custom Property present): asks locally
'     whether to attach the current version as a new revision, then uploads -- exactly
'     like before. No browser involved: SolidWorks already knows the target with
'     certainty, a browser round-trip would add nothing.
'   - Document NOT yet linked: opens the SAME web browser flow as upload.py (FreeCAD)
'     (already logged in via a one-time login-bridge ticket, see "Logowanie" below) on the
'     "pending request from a CAD macro" popup -- "New item" / "Duplicate" / "Attach to
'     existing" all decided THERE, not locally, exactly like the FreeCAD macro. The macro
'     waits (WaitForTicket, polling GET /create-tickets/{ticket}; Escape cancels, no
'     UserForm needed) and then finishes the job: rename+upload the file, and (see below)
'     export+upload a STEP and/or PDF attachment.
'   - STEP/PDF export: for any ticket path (top-level document OR an auto-detected assembly
'     component, see next point), whether to export EACH of STEP and PDF is its OWN,
'     independent checkbox in the browser (same as FreeCAD for STEP; PDF is checked
'     separately and defaults to off, unlike STEP which defaults to on) -- see
'     UploadStepAttachment/UploadPdfAttachment. For the "already linked" native path (top-
'     level document only), where there is no browser round-trip to host a checkbox in,
'     the SAME two choices are instead asked as plain native Yes/No questions right after
'     the "attach as new revision?" confirmation -- a couple of native prompts for a SINGLE
'     document is not the "opening N popups" problem that drove the assembly components
'     over to the browser ticket flow (next point). Components already in PDM discovered
'     while walking an assembly tree are never re-uploaded at all (nothing about them is
'     assumed to have changed), so this question does not apply to them.
'   - Assembly components: if the active document is an Assembly, the macro first walks
'     its component tree (IAssemblyDoc.GetComponents, recursively) and offers to send any
'     component NOT yet linked to a PDM item, leaves-first -- same idea as FreeCAD's
'     App::Link auto-detection. Each new component gets the SAME browser ticket flow as
'     the top-level document above (New item/Duplicate/Attach to existing decided in the
'     browser) -- opened ONE TAB AT A TIME, one component after another, never several at
'     once (confusing to juggle); cancelling any single ticket aborts the whole remaining
'     walk. Each new component gets linked via Custom Properties too, so re-running the
'     macro on it later (alone or as part of another assembly) recognizes it as done.
'     Declining ("No") skips creating/uploading new components, but components ALREADY in
'     PDM are still attached into the BOM structure -- "No" is not "send nothing at all".
'   - Local "Save As" under the PDM name: every document actually uploaded (the top-level
'     one AND every new assembly component) is also locally SAVED AS "number (name).
'     REVISION.ext" in a target folder asked for ONCE at the very start of the run (see
'     RenameAndUpload/GetDownloadFolder -- same shared folder as EasyPDMDownload.bas's
'     download folder). Components are processed leaves-first (see "Assembly components"
'     above), so by the time an assembly itself gets saved, its references to any
'     just-processed component already point at the new path -- avoids the "Link broken"
'     problem this exact ordering was designed to prevent in upload.py (FreeCAD).
'
' Installation:
'   SolidWorks -> Tools -> Macro -> New... (create any empty macro project),
'   in the VBA editor: File -> Import File... -> pick EasyPDMUpload.bas. Run via
'   Tools -> Macro -> Run (or F5 inside the VBA editor with the cursor inside Sub "main"),
'   Sub "main". A separate Sub "Logout" logs out and can be bound to your own toolbar
'   button/shortcut.
'
' The API address (default http://localhost:5055/api) and session token are stored in the
' Windows registry via SaveSetting/GetSetting (branch "HKEY_CURRENT_USER\Software\VB and
' VBA Program Settings\ePDM\Connection") -- same purpose as FreeCAD's User parameter,
' just a different storage mechanism appropriate for VBA.
' ============================================================================

Private Const APP_SETTINGS_NAME As String = "ePDM"
Private Const SETTINGS_SECTION As String = "Connection"
Private Const DEFAULT_BASE_URL As String = "http://localhost:5055/api"
Private Const SESSION_COOKIE_NAME As String = "pdm_session"
' Shown in Settings -> Users next to the macro token this macro logs in with.
Private Const MACRO_CLIENT_NAME As String = "SolidWorks Upload"

' Names of the document Custom Properties used to store the PDM link -- see module header.
Private Const CUSTPROP_ITEM_ID As String = "EPDM_ItemId"
Private Const CUSTPROP_ITEM_NUMBER As String = "EPDM_ItemNumber"
' Version stamp of the CAD file: a new GUID written before each upload and sent with it, so
' the server can tell a copy of this exact upload from an older or a changed one
' (POST /api/items/cad-versions, ePDM 0.9). Unlike the file's hash it survives SolidWorks
' saving the file again unchanged -- which it does to components whenever their assembly is
' saved. The ePDM add-in reads it to mark outdated components; FreeCAD keeps the same
' stamp in the document's Meta.
Private Const CUSTPROP_CONTENT_VERSION As String = "EPDM_ContentVersion"
' ePDM-uk: the revision label of the item ("R3", "G1") written into the CAD file and the drawing
' on every upload. Their FILE NAMES carry no revision any more (assemblies and drawings refer to
' components by file name, so a name changing with each revision breaks them) -- this property
' is where the revision of a CAD file is seen, e.g. in a title block or a BOM column.
Private Const CUSTPROP_REVISION As String = "EPDM_Revision"
' Nazwa elementu z PDM, zapisywana jako wlasciwosc dokumentu, zeby dalo sie ja wciagnac do
' wlasnych szablonow rysunku/tabelki ($PRP:"EPDM_Name"). Potrzebna zwlaszcza wtedy, gdy
' nazwa elementu NIE wchodzi w nazwe pliku (Ustawienia -> Numeracja): wtedy plik nazywa sie
' samym numerem i jest to jedyne miejsce w dokumencie, gdzie nazwa w ogole wystepuje.
Private Const CUSTPROP_ITEM_NAME As String = "EPDM_Name"
' Masa czesci -- NIE liczba, tylko wyrazenie SolidWorksa, ktore sam program rozwiazuje do
' wyliczonej masy dokumentu: "SW-Mass@@Default@<nazwa pliku z rozszerzeniem>". Dzieki temu
' wartosc sama nadaza za modelem (zmiana geometrii czy materialu = inna masa), a makro moze
' ja odczytac i wpisac do pola Masa elementu w PDM.
Private Const CUSTPROP_MASS As String = "EPDM_Mass"
' Material czesci -- tak samo jak masa wyzej NIE wartosc, tylko wyrazenie SolidWorksa
' "SW-Material@@Default@<nazwa pliku>", ktore program rozwiazuje do materialu przypisanego
' dokumentowi. Dzieki temu nadaza za modelem, a makro odczytuje rozwiazana nazwe i wysyla do
' PDM; jesli katalog PDM takiego materialu nie zna, serwer zaklada go sam (zob.
' PropertyEndpoints).
Private Const CUSTPROP_MATERIAL As String = "EPDM_Material"
' ePDM: classification of the item, kept in the file as well as in ePDM (see SyncClassificationOn).
' EPDM_category holds the category CODE from the ePDM catalog (MET, FIX, 3D_pnt, ...);
' EPDM_Type holds the kind as its Ukrainian label (Vyhotovliuvana / Pokupna / Standartnyi vyrib /
' Davalnytska -- built with ChrW, this file must stay ASCII).
Private Const CUSTPROP_CATEGORY As String = "EPDM_category"
Private Const CUSTPROP_TYPE As String = "EPDM_Type"
' ePDM: property names written by older versions (prefix EasyPDM). MigrateLegacyPropsOn moves
' their values to the EPDM_* names above and deletes them.
Private Const LEGACY_PROP_NAMES As String = "EasyPDM_ItemId|EasyPDM_ItemNumber|EasyPDM_ContentVersion|EasyPDM_Name|EasyPDM-Mass|EasyPDM_Material"
' ePDM: registry branch used by older versions -- read as a fallback (see GetCfg).
Private Const LEGACY_SETTINGS_NAME As String = "EasyPDM"

' Own error numbers (Err.Raise) -- distinguish "missing/expired session" (ERR_AUTH, should
' trigger a fresh login) from a plain API error (ERR_API, just show the message).
Private Const ERR_AUTH As Long = vbObjectError + 1001
Private Const ERR_API As Long = vbObjectError + 1002

' SolidWorks application object -- CONTRARY to this module's earlier (wrong) assumption,
' "swApp" is NOT automatically visible in EVERY VBA module of the project, only in the one
' SolidWorks itself generates via "Tools -> Macro -> New" (that one gets its own "Dim
' swApp"). This file is imported as a SEPARATE module, so it needs its own declaration --
' and its own assignment at the start of main() via "Application.SldWorks" (the standard
' way to obtain the application object from VBA hosted inside SolidWorks itself). Declared
' here, grouped with the module's other Private/Const declarations, all BEFORE any
' Sub/Function -- moved back here (from after the T/T_PL/T_EN/T_DE Function blocks) as the
' suspected fix for "Variable not defined" seen on swApp on a live SolidWorks 2026 install;
' not yet confirmed which exact factor was the real cause, but this restores the same
' "declarations before any Sub/Function" layout the module had before the translation
' functions were inserted in between.
Private swApp As Object

' Values from SolidWorks enums (swDocumentTypes_e, swCustomInfoType_e,
' swCustomPropertyAddOption_e) -- declared here EXPLICITLY as numbers instead of relying on
' the bare constant names (swDocPART, swCustomInfoText, ...) resolving on their own through
' a SolidWorks type library reference. This whole module deliberately uses late binding
' (Object type instead of SldWorks.*), so without this, "Option Explicit" at the top of the
' file treats those bare names as undeclared variables ("Variable not defined" at compile
' time), confirmed in practice. Values are stable, documented in the SolidWorks API,
' unchanged across many versions (including 2026). Grouped here at the very top of the
' module (not next to where they are used) on purpose -- pure module-level Const/Dim
' placement should never matter in VBA, but grouping them here rules that out completely
' as a possible cause if "Variable not defined" is ever seen on one of these again.
Private Const SW_DOC_PART As Long = 1                      ' swDocumentTypes_e.swDocPART
Private Const SW_DOC_ASSEMBLY As Long = 2                   ' swDocumentTypes_e.swDocASSEMBLY
Private Const SW_DOC_DRAWING As Long = 3                    ' swDocumentTypes_e.swDocDRAWING
Private Const SW_BALLOON_TEXT_CUSTOM As Long = 0            ' swBalloonTextContent_e.swBalloonTextCustom
Private Const SW_TABLE_ANCHOR_BOTTOM_RIGHT As Long = 4      ' swBOMConfigurationAnchorType_e.swBOMConfigurationAnchor_BottomRight
Private Const SW_CUSTOM_INFO_TEXT As Long = 30              ' swCustomInfoType_e.swCustomInfoText
Private Const SW_CUSTOM_PROPERTY_REPLACE As Long = 2        ' swCustomPropertyAddOption_e.swCustomPropertyReplaceValue
' Bumped by hand on every change and written into the first log line, so a log shows at once
' whether the latest macro was imported or an older copy ran (happened twice in testing).
Private Const MACRO_REVISION As String = "2026-11-24.4"
Private Const SW_SAVE_AS_SILENT As Long = 1                 ' swSaveAsOptions_e.swSaveAsOptions_Silent -- UNVERIFIED against a
                                                             ' live SolidWorks install, confirm on first real test (see
                                                             ' UploadStepAttachment).
' Trzy ustawienia koloru tla widoku. W odroznieniu od stalych wyzej te NIE sa zgadniete:
' odczytane z zywego SolidWorksa (Debug.Print w oknie Immediate), bo dokumentacja Dassault
' podaje nazwy stalych bez ich wartosci, a modul jest late-bound (bez biblioteki typow), wiec
' same nazwy sa tu niedostepne. Ciagly blok 99-101 potwierdza, ze trafilismy we wlasciwa grupe.
'
' Ustawiamy WSZYSTKIE TRZY, bo nie da sie stad odczytac, ktory tryb tla jest wlaczony
' ('Jednolity' uzywa tla widoku, 'Gradient' dwoch kolorow gradientu) -- stala tego trybu nie
' istnieje pod zadna nazwa, ktora udalo sie potwierdzic. Ustawienie wszystkich trzech daje ten
' sam efekt w obu trybach i jest tansze niz zgadywanie czwartej stalej. Pierwsza proba
' zmieniala tylko tlo widoku i nie dawala efektu wlasnie dlatego, ze tlo bylo gradientem.
Private Const SW_SYSCOLOR_VIEWPORT_BACKGROUND As Long = 99
Private Const SW_SYSCOLOR_TOP_GRADIENT As Long = 100
Private Const SW_SYSCOLOR_BOTTOM_GRADIENT As Long = 101

' Tlo zrzutu: ciemny szary #333333, NIE czarny. SolidWorks rysuje krawedzie modelu na czarno,
' wiec na czarnym tle znikalaby cala sylwetka czesci. Szary ma rowne wartosci trzech kanalow,
' wiec ta sama liczba wychodzi niezaleznie od tego, czy SolidWorks pakuje kolor jako RGB czy
' BGR -- jedna niewiadoma mniej przy ustawieniu, ktorego nie da sie tu zweryfikowac.
' Klucz pozycji dokumentu nadrzednego na liscie postepu. Stala, bo odhaczany jest w innym
' miejscu (main) niz dodawany do listy (ProcessAssemblyTree), a literal w dwoch miejscach
' rozjechalby sie przy pierwszej zmianie.
Private Const TOP_DOCUMENT_PROGRESS_KEY As String = "__top__"

' Identyfikator JEDNEGO biegu makra i informacja, czy jakas karta przegladarki na TEJ
' maszynie juz go zna. Karta podejmuje wylacznie prosby ze swoim runId -- bez tego
' wystarczylo, ze to samo konto bylo zalogowane w przegladarce na DRUGIM komputerze, zeby
' prosba stad trafila do karty tam i pokazala formularz komus innemu (zgloszone z praktyki).
'
' Dlatego PIERWSZY komponent biegu zawsze otwiera karte (to otwarcie i tak przejmuje fokus,
' bo jest pierwsze w biegu) -- i dopiero ta karta, znajac runId, obsluguje reszte bez
' kolejnych kart.
Private gRunId As String
Private gRunTabOpened As Boolean
' Decyzja o samym dokumencie glownym podjeta juz na liscie "zaktualizowac?" przy jego
' komponentach (zob. ProcessAssemblyTree) -- main uzywa jej zamiast pytac drugi raz o
' podpiecie i o STEP/PDF. Zerowane na poczatku kazdego biegu: zmienne modulu VBA zyja
' miedzy uruchomieniami makra.
Private gTopPresetItemId As String
Private gTopPresetStep As Boolean
Private gTopPresetPdf As Boolean
' Lista plikow z blokujacym statusem pokazana juz przed wysylka -- wtedy main nie powtarza
' jej na koncu biegu.
Private gLockedShown As Boolean
' Czy ten bieg zalozyl juz liste postepu (zob. ProgressStart) -- pojedyncza czesc nie
' przechodzi przez drzewo zlozenia, wiec main zaklada wtedy liste z jedna pozycja.
Private gProgressStarted As Boolean
' Uzytkownik kliknal "Anuluj" w panelu postepu -- zob. TransferCancelled. Zerowana na
' starcie main: zmienne modulu VBA potrafia przezyc miedzy uruchomieniami makra, a
' pozostawiona tu prawda zatrzymywalaby kazdy kolejny bieg, zanim by ruszyl.
Private gCancelledFromBrowser As Boolean

Private Const SW_SCREENSHOT_BACKGROUND As Long = 3355443   ' RGB(51, 51, 51)

' Tryb tla widoku ('Wyglad tla' na stronie Kolory w Opcjach systemowych). Dopoki stal na 3,
' czyli na tle SCENY dokumentu, scena przykrywala wszystkie trzy kolory wyzej i zrzut
' powstawal na tle uzytkownika mimo ich ustawienia -- to byl powod, dla ktorego dwie
' wczesniejsze proby nie dawaly zadnego efektu.
'
' Numer i znaczenie wartosci ustalone empirycznie na zywym SolidWorksie: zrzut WSZYSTKICH
' ustawien calkowitych przed i po recznej zmianie tej opcji dal DOKLADNIE JEDNA roznice,
' 305: 3 -> 0. Zadna nazwa stalej nie pasowala, a dokumentacja Dassault podaje nazwy bez
' wartosci, wiec to jedyny sposob, zeby miec tu pewnosc zamiast zgadywania.
Private Const SW_SYSPREF_BACKGROUND_APPEARANCE As Long = 305
Private Const SW_BACKGROUND_APPEARANCE_PLAIN As Long = 0     ' 3 = tlo sceny dokumentu

' NIE PROBUJ TU PRZEZROCZYSTOSCI. Opcja 'Usun tlo' (Opcje systemowe -> Eksport ->
' TIF/PSD/JPG/PNG) daje PNG z przezroczystym tlem, ktore dopasowaloby sie do motywu aplikacji
' samo, i siedzi w ustawieniu numer 9. Sprawdzone na zywym SolidWorksie: wlaczenie jej recznie
' zmienia 9 z 1 na 50, wiec ODCZYT przez GetUserPreferenceIntegerValue dziala -- ale ZAPIS tej
' wartosci z makra nie odnosi zadnego skutku, zrzut nadal wychodzi z tlem. Probowane i
' wycofane; zostaje jednolite ciemne tlo ponizej.
'
' Uzytkownik moze wlaczyc ta opcje u siebie RECZNIE, raz -- wtedy zrzuty beda przezroczyste
' niezaleznie od tego makra, a ustawienia ponizej po prostu przestana miec znaczenie.

' Win32 API used ONLY by WaitForTicket (below) to poll the ticket endpoint while keeping
' SolidWorks responsive and letting the user cancel with Escape -- this module has no
' UserForm (see file header), so there is no button to click during the wait; Escape is
' the only available cancel gesture without one. "#If VBA7" is the standard compatibility
' guard for 32/64-bit Office/host installs (SolidWorks 2026 is VBA7, but the guard is
' cheap and future-proof).
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#End If
Private Const VK_ESCAPE As Long = &H1B



' ============================================================================
' User-facing texts (ePDM-uk: English only -- the Polish and German tables were removed).
' Every user-facing string literal (MsgBox/InputBox text and titles, status bar text) goes
' through T(key); LogLine messages stay hardcoded. Strings needing a dynamic value keep only
' their static part here; the call site concatenates the value with "&".
' Texts MUST stay plain ASCII -- see the file-header note ("Input past end of file" on import).
' ============================================================================

' ePDM: a setting from HKCU\Software\VB and VBA Program Settings\ePDM\Connection; when it is not
' there yet, the value saved by an older version under ...\EasyPDM\Connection (login, address
' and download folder survive the rename without asking again).
Private Function GetCfg(ByVal settingName As String, ByVal defaultValue As String) As String
    Dim v As String
    v = GetSetting(APP_SETTINGS_NAME, SETTINGS_SECTION, settingName, vbNullChar)
    If v = vbNullChar Then v = GetSetting(LEGACY_SETTINGS_NAME, SETTINGS_SECTION, settingName, defaultValue)
    GetCfg = v
End Function

Private Function T(ByVal key As String) As String
    T = T_EN(key)
End Function

Private Function T_EN(ByVal key As String) As String
    Select Case key
        Case "StatusWaitingForBrowser": T_EN = "ePDM: waiting for the browser... (Esc to cancel)"
        Case "TitleLoginToPdm": T_EN = "Log in to PDM"
        Case "PromptApiAddress": T_EN = "ePDM API address:"
        Case "PromptUsername": T_EN = "Username:"
        Case "PromptPassword": T_EN = "Password (NOTE: this field does not mask typed characters):"
        Case "LoggedInAsPrefix": T_EN = "Logged in as "
        Case "AppTitle": T_EN = "ePDM"
        Case "CategoryUnknownPrefix": T_EN = "The file property EPDM_category = """
        Case "CategoryUnknownSuffix": T_EN = """ is not a category of the ePDM catalog (MET, FIX, 3D_pnt, FW, SW, PCBA, CNT, CAB, BAT, MOT, WOD, CRB, CMP, ELM, MEC, PK, PRD). It was not sent to ePDM."
        Case "CategoryConflictPrefix": T_EN = "Category differs. In the file (EPDM_category): "
        Case "KindConflictPrefix": T_EN = "Kind differs. In the file (EPDM_Type): "
        Case "ConflictInPdm": T_EN = "; in ePDM: "
        Case "ConflictQuestion": T_EN = "." & vbCrLf & vbCrLf & "Yes = save the file value to ePDM." & vbCrLf & "No = overwrite the file with the ePDM value."
        Case "UnnamedFallback": T_EN = "unnamed"
        Case "LoginFailedPrefix": T_EN = "Login failed: "
        Case "LoginFailedNoSession": T_EN = "Login failed -- the server did not return a session."
        Case "TitleNewRevision": T_EN = "New revision"
        Case "PromptRevisionPhasePrefix": T_EN = "Phase of the new revision: R = development, Y = pre-series, G = serial production. The phase only moves forward (R -> Y -> G, also R -> G). Now: "
        Case "PromptRevisionPhaseSuffix": T_EN = ". Empty = keep the phase."
        Case "RevisionPhaseInvalidPrefix": T_EN = "Invalid phase. Type R, Y or G, not lower than the current one ("
        Case "RevisionPhaseInvalidSuffix": T_EN = ")."
        Case "ItemStatusReleasedPrefix": T_EN = "Item #"
        Case "ItemStatusReleasedSuffix": T_EN = " is in status ""Released"" -- attaching a file requires a new revision. Create a new revision?"
        Case "TitleUploadBlocked": T_EN = "Upload blocked"
        Case "UploadBlockedReviewPrefix": T_EN = "Cannot upload -- item #"
        Case "UploadBlockedReviewSuffix": T_EN = " has status ""Under review"". Wait until the review finishes (the item returns to ""In progress""), or change the status manually in the web application."
        Case "StatusLabelSprawdzany": T_EN = "Under review"
        Case "StatusLabelWydany": T_EN = "Released"
        Case "LockedComponentsTailPrefix": T_EN = "Note: "
        Case "LockedComponentsTailSuffix": T_EN = " already-linked component(s) in the assembly have a locked status -- they were NOT updated (the assembly tree never re-sends already-existing components, but these are additionally locked by status -- if you changed them locally, upload them separately after moving the status back to ""In progress""):"
        Case "StaleChildrenConfirmPrefix": T_EN = "Sub-item(s) of this item: "
        Case "StaleChildrenConfirmSuffix": T_EN = " exist in PDM, but are no longer in the local assembly structure (removed from the tree since the last upload). Remove these links from PDM? (The items themselves will NOT be deleted, only their attachment under this assembly.)"
        Case "PromptRevisionComment": T_EN = "New revision comment (optional):"
        Case "FolderNotAbsolute": T_EN = "Enter the full path of the folder, e.g. D:\Documents\Project. A bare folder name would be taken from the current SolidWorks folder, adding another subfolder every time."
        Case "PromptTargetFolder": T_EN = "Target folder for local copies (named under the PDM number):"
        Case "TitleTargetFolder": T_EN = "Target folder"
        Case "AssemblyDetectedTitle": T_EN = "Assembly detected"
        Case "AlreadyInPdmAsPrefix": T_EN = " -> ALREADY in PDM as #"
        Case "NewComponentBrowserPromptPrefix": T_EN = "New component in the tree: "
        Case "NewComponentBrowserPromptSuffix": T_EN = ". Click OK to open the browser and fill it in (it may open in the background -- check the taskbar)."
        Case "AssemblyLinksPart1": T_EN = "This assembly links to "
        Case "AssemblyLinksPart2": T_EN = " other file(s) (parts/sub-assemblies):"
        Case "AssemblyLinksPart3": T_EN = "Send them automatically together with this document (leaves first, this document last)?"
        Case "AssemblyLinksPart4": T_EN = "'No' will not send/create any NEW components -- but components ALREADY in PDM will still be attached to this assembly's structure."
        Case "CreatedButFailedAttachPart1": T_EN = "Created "
        Case "CreatedButFailedAttachPart2": T_EN = ", but failed to attach it under "
        Case "CreatedButFailedAttachPart3": T_EN = ": "
        Case "FailedToSaveDocument": T_EN = "Failed to save the document -- save it manually (Ctrl+S) and run the macro again."
        Case "UnsavedDocumentPrompt": T_EN = "This document hasn't been saved yet. Save it now as a new item in ePDM (you'll pick the name and revision in the browser) and continue?"
        Case "UnsavedComponentsWarningPrefix": T_EN = "Found "
        Case "UnsavedComponentsWarningSuffix": T_EN = " component(s) in the assembly with no saved file (virtual/embedded) -- they will NOT be uploaded. Save them manually in SolidWorks first (File -> Save), then run the macro again:"
        Case "MustRunInsideSolidWorks": T_EN = "This macro must be run from inside SolidWorks."
        Case "NoActiveSavedDocument": T_EN = "No active, saved document."
        Case "ExportStepPrompt": T_EN = "Export and upload STEP model (3D preview)?"
        Case "ExportPdfPrompt": T_EN = "Export and upload a PDF file?"
        Case "AssemblyUpdateNote": T_EN = "Files already in the PDM with status 'In work' will be updated (their CAD file replaces the same revision)."
        Case "NotSentSuffix": T_EN = ", will not be sent"
        Case "LockedNotSent": T_EN = "These files will not be sent -- they are in the PDM with a status that blocks changes. To update them, create a new revision or take them out of review:"
        Case "UpdateExistingStepPrompt": T_EN = "Export and upload a fresh STEP model (3D preview) for these files?"
        Case "UpdateExistingPdfPrompt": T_EN = "Export and upload a fresh PDF for these files?"
        Case "UpdateExistingFailedPrefix": T_EN = "Could not update the component: "
        Case "Dwg_CannotIdentifyItem": T_EN = "Could not identify which PDM item this drawing belongs to -- save the Part/Assembly through ePDM first (so it gets a filename in the 'number (name)' format), then save the drawing from that file."
        Case "Dwg_ReferencedPartNotLinkedPrompt": T_EN = "This drawing documents a Part/Assembly that hasn't been uploaded to ePDM yet. Upload it now as a new item (you'll pick the number/name/revision in the browser), then this drawing?"
        Case "Dwg_UnlinkedReferencesBlockedPrefix": T_EN = "This drawing documents more than one element, and "
        Case "Dwg_UnlinkedReferencesBlockedSuffix": T_EN = " of them isn't in ePDM yet -- the drawing was NOT uploaded (linking it now would create a link to a part with no PDM record of its own, which wouldn't download correctly elsewhere). Upload the missing Part(s)/Assembly(-ies) through ePDM first, then save this drawing again:"
        Case "Dwg_ItemNotFoundPrefix": T_EN = "Could not find ePDM item number "
        Case "Dwg_ItemNotFoundSuffix": T_EN = "."
        Case "Dwg_NotPartOrAssembly": T_EN = "The found item is not a Part or an Assembly -- drawings can only be attached to those."
        Case "Dwg_UploadedPrefix": T_EN = "Drawing uploaded and attached to item number "
        Case "Dwg_UploadedSuffix": T_EN = "."
        Case "AlreadyLinkedConfirm": T_EN = "This document is already linked to a PDM item. Attach the current version as a new revision/update?"
        Case "AlreadyLinkedConfirmPrefix": T_EN = "This document is already linked to PDM item #"
        Case "AlreadyLinkedConfirmSuffix": T_EN = ". If this is NOT the same part (e.g. you did a Save As from a different, already-linked part) -- click No and link this file manually to the correct item instead. Attach the current version as a new revision/update to THIS item?"
        Case "StaleLinkCleared": T_EN = "The PDM item this document was linked to no longer exists (it was deleted) -- the stale link has been cleared, this document will be treated as not yet sent."
        Case "CancelledNothingSent": T_EN = "Cancelled -- nothing was sent."
        Case "FailedToAttachSubComponent": T_EN = "Failed to attach one of the sub-components under the main element: "
        Case "RunLogPrefix": T_EN = "Run log: "
        Case "SessionExpiredPrompt": T_EN = "Session expired -- run the macro again to log in."
        Case "ErrorPrefix": T_EN = "Error: "
        Case "LoggedOutMessage": T_EN = "Logged out of ePDM."
        Case "BrowserLoginServer": T_EN = "ePDM server address:"
        Case "BrowserLoginOldServer": T_EN = "This ePDM server is older than 0.9 -- log in when running the Upload macro (login and password)."
        Case "BrowserLoginWait": T_EN = "ePDM opened in the browser. Check that it shows the code {code}, click Allow there, then OK here."
        Case "BrowserLoginDone": T_EN = "Logged in to ePDM as {name}."
        Case "ServerErrorPrefix": T_EN = "Server error ("
        Case "NoConnectionPrefix": T_EN = "No connection to "
        Case "AttachmentRegistrationFailedPrefix": T_EN = "Attachment registration failed: "
        Case "ItemAlreadyChangedPart1": T_EN = "The status/revision of item #"
        Case "ItemAlreadyChangedPart2": T_EN = " have already been changed on the server (revision "
        Case "ItemAlreadyChangedPart3": T_EN = ", status 'w_pracy'), but attaching the file failed: "
        Case "ItemAlreadyChangedPart4": T_EN = "The item in PDM now has a new revision, but still the file of the previous version -- fix this manually in the web app (attach the file again) or retry from this macro."
    End Select
End Function


' ============================================================================
' Log -- the only way to see step by step what the macro actually did (and exactly where it
' failed), since there is no console here like in FreeCAD/the browser. A plain text file in
' %TEMP%, appended to (not overwritten) on every run -- open it with Notepad. The path is
' also shown in the summary dialog at the end of "main".
' ============================================================================

Function LogFilePath() As String
    LogFilePath = Environ$("TEMP") & "\ePDM_macro.log"
End Function

Sub LogLine(ByVal message As String)
    On Error Resume Next
    Dim fileNum As Integer
    fileNum = FreeFile
    Open LogFilePath() For Append As #fileNum
    Print #fileNum, Format(Now, "yyyy-mm-dd hh:nn:ss") & "  " & message
    Close #fileNum
    On Error GoTo 0
End Sub


' ============================================================================
' Settings (API address / session token / saved display name) -- Windows registry via
' SaveSetting/GetSetting, VBA's standard built-in mechanism for this purpose.
' ============================================================================

Function GetBaseUrl() As String
    Dim url As String
    url = GetCfg("ApiBaseUrl", DEFAULT_BASE_URL)
    If Right(url, 1) = "/" Then url = Left(url, Len(url) - 1)
    GetBaseUrl = url
End Function

Sub SetBaseUrl(ByVal url As String)
    If Right(url, 1) = "/" Then url = Left(url, Len(url) - 1)
    SaveSetting APP_SETTINGS_NAME, SETTINGS_SECTION, "ApiBaseUrl", url
End Sub

Function GetSessionToken() As String
    GetSessionToken = GetCfg("SessionToken", "")
End Function

Sub SetSessionToken(ByVal token As String)
    SaveSetting APP_SETTINGS_NAME, SETTINGS_SECTION, "SessionToken", token
End Sub

Function GetSavedDisplayName() As String
    GetSavedDisplayName = GetCfg("DisplayName", "")
End Function

Sub SetSavedDisplayName(ByVal displayName As String)
    SaveSetting APP_SETTINGS_NAME, SETTINGS_SECTION, "DisplayName", displayName
End Sub

' Same registry key as the download folder in EasyPDMDownload.bas -- deliberately shared,
' so uploaded (locally re-saved under the PDM name) and downloaded files land in the same
' place by default.
' A folder typed without a drive or UNC root (e.g. "test") is relative to the current
' directory, which SolidWorks moves to the folder of the last opened document -- the folder
' just downloaded into. Stored as typed, the next default "test" then meant one level deeper,
' and each run nested another "test" (GitHub issue #1). So only absolute paths are accepted
' and remembered, and a relative one stored by an older macro is not offered again.
Function GetDownloadFolder() As String
    GetDownloadFolder = GetCfg("DownloadFolder", "")
    If Not IsAbsoluteFolder(GetDownloadFolder) Then GetDownloadFolder = ""
End Function

Function IsAbsoluteFolder(ByVal path As String) As Boolean
    If Len(path) >= 3 And Mid(path, 2, 2) = ":\" And UCase(Left(path, 1)) Like "[A-Z]" Then
        IsAbsoluteFolder = True
    ElseIf Left(path, 2) = "\\" And Len(path) > 2 Then
        IsAbsoluteFolder = True
    End If
End Function

' Asks for the target folder until an absolute path is given; "" when cancelled. The trailing
' backslash is dropped after the check, so "D:\" is accepted (and stored as "D:", as before).
Function AskTargetFolder(ByVal prompt As String, ByVal title As String) As String
    Dim answer As String
    answer = GetDownloadFolder()
    Do
        answer = Trim(InputBox(prompt, title, answer))
        If answer = "" Then Exit Function
        If IsAbsoluteFolder(answer) Then Exit Do
        MsgBoxFront T("FolderNotAbsolute"), vbExclamation, T("AppTitle")
    Loop
    If Right(answer, 1) = "\" Then answer = Left(answer, Len(answer) - 1)
    AskTargetFolder = answer
End Function

Sub SetDownloadFolder(ByVal folder As String)
    SaveSetting APP_SETTINGS_NAME, SETTINGS_SECTION, "DownloadFolder", folder
End Sub

' Recursively creates path and all missing parent directories -- identical to
' EasyPDMDownload.bas's own copy (duplicated per this module's no-shared-import
' convention, see file header).
Sub EnsureDirectory(ByVal path As String)
    If path = "" Then Exit Sub
    If Dir(path, vbDirectory) <> "" Then Exit Sub

    Dim parent As String
    Dim sepPos As Long
    Dim trimmed As String
    trimmed = path
    If Right(trimmed, 1) = "\" Then trimmed = Left(trimmed, Len(trimmed) - 1)
    sepPos = InStrRev(trimmed, "\")
    If sepPos > 0 Then
        parent = Left(trimmed, sepPos - 1)
        ' Stop recursing once we hit a drive root ("C:") or UNC root -- Dir()/MkDir cannot
        ' go any higher than that anyway.
        If Len(parent) > 2 And Right(parent, 1) <> ":" Then
            EnsureDirectory parent
        End If
    End If

    On Error Resume Next
    MkDir trimmed
    On Error GoTo 0
End Sub


' ============================================================================
' Minimal JSON -- own parser/builder, good enough for THIS API's response shapes (plain
' objects/arrays/strings/numbers/bool/null), NOT general purpose.
' JSON object -> Scripting.Dictionary, JSON array -> Collection.
' ============================================================================

Function JsonStringEscape(ByVal s As String) As String
    Dim result As String
    result = s
    result = Replace(result, "\", "\\")
    result = Replace(result, """", "\""")
    result = Replace(result, vbCrLf, "\n")
    result = Replace(result, vbCr, "\n")
    result = Replace(result, vbLf, "\n")
    result = Replace(result, vbTab, "\t")
    JsonStringEscape = result
End Function

Function JsonStr(ByVal s As String) As String
    JsonStr = """" & JsonStringEscape(s) & """"
End Function

Function JsonParse(ByVal jsonText As String) As Object
    Dim pos As Long
    pos = 1
    Dim ch As String
    JsonSkipWhitespace jsonText, pos
    ch = Mid(jsonText, pos, 1)
    If ch = "[" Then
        Set JsonParse = JsonParseArray(jsonText, pos)
    Else
        Set JsonParse = JsonParseObject(jsonText, pos)
    End If
End Function

Private Sub JsonSkipWhitespace(ByVal s As String, ByRef pos As Long)
    Dim ch As String
    Do While pos <= Len(s)
        ch = Mid(s, pos, 1)
        If ch <> " " And ch <> vbTab And ch <> vbCr And ch <> vbLf Then Exit Do
        pos = pos + 1
    Loop
End Sub

Private Function JsonParseValue(ByVal s As String, ByRef pos As Long) As Variant
    JsonSkipWhitespace s, pos
    Dim ch As String
    ch = Mid(s, pos, 1)
    If ch = "{" Then
        Set JsonParseValue = JsonParseObject(s, pos)
    ElseIf ch = "[" Then
        Set JsonParseValue = JsonParseArray(s, pos)
    ElseIf ch = """" Then
        JsonParseValue = JsonParseString(s, pos)
    ElseIf ch = "t" Then
        pos = pos + 4 ' "true"
        JsonParseValue = True
    ElseIf ch = "f" Then
        pos = pos + 5 ' "false"
        JsonParseValue = False
    ElseIf ch = "n" Then
        pos = pos + 4 ' "null"
        JsonParseValue = Null
    Else
        JsonParseValue = JsonParseNumber(s, pos)
    End If
End Function

Private Function JsonParseObject(ByVal s As String, ByRef pos As Long) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    JsonSkipWhitespace s, pos
    If Mid(s, pos, 1) <> "{" Then
        Set JsonParseObject = dict
        Exit Function
    End If
    pos = pos + 1 ' "{"
    JsonSkipWhitespace s, pos
    If Mid(s, pos, 1) = "}" Then
        pos = pos + 1
        Set JsonParseObject = dict
        Exit Function
    End If

    Dim key As String
    Do
        JsonSkipWhitespace s, pos
        key = JsonParseString(s, pos)
        JsonSkipWhitespace s, pos
        pos = pos + 1 ' ":"
        dict.Add key, JsonParseValue(s, pos)
        JsonSkipWhitespace s, pos
        If Mid(s, pos, 1) = "," Then
            pos = pos + 1
        Else
            Exit Do
        End If
    Loop
    JsonSkipWhitespace s, pos
    pos = pos + 1 ' "}"
    Set JsonParseObject = dict
End Function

Private Function JsonParseArray(ByVal s As String, ByRef pos As Long) As Object
    Dim coll As New Collection
    pos = pos + 1 ' "["
    JsonSkipWhitespace s, pos
    If Mid(s, pos, 1) = "]" Then
        pos = pos + 1
        Set JsonParseArray = coll
        Exit Function
    End If
    Do
        coll.Add JsonParseValue(s, pos)
        JsonSkipWhitespace s, pos
        If Mid(s, pos, 1) = "," Then
            pos = pos + 1
        Else
            Exit Do
        End If
    Loop
    JsonSkipWhitespace s, pos
    pos = pos + 1 ' "]"
    Set JsonParseArray = coll
End Function

Private Function JsonParseString(ByVal s As String, ByRef pos As Long) As String
    Dim result As String
    Dim ch As String
    Dim nextCh As String
    Dim hexCode As String
    result = ""
    If Mid(s, pos, 1) = """" Then pos = pos + 1 ' skip opening "
    Do While pos <= Len(s)
        ch = Mid(s, pos, 1)
        If ch = """" Then
            pos = pos + 1
            Exit Do
        ElseIf ch = "\" Then
            nextCh = Mid(s, pos + 1, 1)
            Select Case nextCh
                Case """": result = result & """"
                Case "\": result = result & "\"
                Case "/": result = result & "/"
                Case "n": result = result & vbLf
                Case "r": result = result & vbCr
                Case "t": result = result & vbTab
                Case "u"
                    hexCode = Mid(s, pos + 2, 4)
                    result = result & ChrW(Val("&H" & hexCode))
                    pos = pos + 4
                Case Else
                    result = result & nextCh
            End Select
            pos = pos + 2
        Else
            result = result & ch
            pos = pos + 1
        End If
    Loop
    JsonParseString = result
End Function

Private Function JsonParseNumber(ByVal s As String, ByRef pos As Long) As Double
    Dim startPos As Long
    startPos = pos
    Do While pos <= Len(s) And InStr("0123456789+-.eE", Mid(s, pos, 1)) > 0
        pos = pos + 1
    Loop
    ' Val() (not CDbl!) -- CDbl depends on the current system locale's decimal separator
    ' (e.g. a comma on Polish Windows), which would misinterpret "0.1" from JSON; Val()
    ' always expects a dot, regardless of locale.
    JsonParseNumber = Val(Mid(s, startPos, pos - startPos))
End Function

' Safe read of a string field from a parsed object (Dictionary) -- returns defaultValue if
' the object is Nothing, the field does not exist, or it is a JSON null.
Function JsonGetString(ByVal obj As Object, ByVal key As String, Optional ByVal defaultValue As String = "") As String
    If obj Is Nothing Then
        JsonGetString = defaultValue
        Exit Function
    End If
    If Not obj.Exists(key) Then
        JsonGetString = defaultValue
        Exit Function
    End If
    If IsNull(obj.Item(key)) Then
        JsonGetString = defaultValue
    Else
        JsonGetString = CStr(obj.Item(key))
    End If
End Function

Function JsonGetLong(ByVal obj As Object, ByVal key As String, Optional ByVal defaultValue As Long = 0) As Long
    If obj Is Nothing Then
        JsonGetLong = defaultValue
        Exit Function
    End If
    If Not obj.Exists(key) Then
        JsonGetLong = defaultValue
        Exit Function
    End If
    If IsNull(obj.Item(key)) Then
        JsonGetLong = defaultValue
    Else
        JsonGetLong = CLng(obj.Item(key))
    End If
End Function


' ============================================================================
' HTTP -- MSXML2.XMLHTTP (synchronous), with the session cookie attached MANUALLY to every
' request (we don't rely on automatic cookie handling by the COM component).
' ============================================================================

' ServerXMLHTTP (WinHTTP), not XMLHTTP (WinINet): WinINet keeps a cookie jar shared with
' Internet Explorer and adds its cookies to every request. The password login
' (/auth/macro-login) answers with a pdm_session cookie, which WinINet kept and sent beside
' the token this macro sets by hand -- so after a browser sign-in (token in the body only)
' the server got the old, revoked token as well and answered 401 (seen on SolidWorks 2026).
' WinHTTP has no shared jar and no cache, so the token sent is always the stored one.
' Timeouts (ms): resolve, connect, send, receive -- longer than WinHTTP's 30 s defaults, for
' big files on a slow link.
Private Function NewHttpRequest() As Object
    Set NewHttpRequest = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    NewHttpRequest.setTimeouts 0, 60000, 600000, 600000
End Function

' Used ONLY by ApiUploadFile (binary/multipart body) -- see the comment there for why plain
' MSXML2.XMLHTTP is not used for that one call. WinHttpRequest is a standard, universally
' available Windows component (WinHTTP, present since Windows XP SP2/Server 2003).
Private Function NewBinaryHttpRequest() As Object
    Set NewBinaryHttpRequest = CreateObject("WinHttp.WinHttpRequest.5.1")
End Function

Private Function AuthCookieHeader() As String
    Dim token As String
    token = GetSessionToken()
    If token <> "" Then
        AuthCookieHeader = SESSION_COOKIE_NAME & "=" & token
    Else
        AuthCookieHeader = ""
    End If
End Function

Private Sub RaiseForStatus(ByVal status As Long, ByVal responseText As String)
    If status = 401 Then
        Err.Raise ERR_AUTH, "ePDM", responseText
    ElseIf status < 200 Or status >= 300 Then
        Err.Raise ERR_API, "ePDM", T("ServerErrorPrefix") & status & "): " & responseText
    End If
End Sub

Function ApiGet(ByVal path As String) As Object
    Dim http As Object
    Set http = NewHttpRequest()
    ' MSXML2.XMLHTTP.6.0 GETs can be served from Windows' local HTTP cache -- confirmed in
    ' practice: after a status/revision change on the server, a later GET for the SAME URL
    ' kept returning the response from the VERY FIRST time this URL was ever fetched, making
    ' the macro believe an item was permanently stuck at its original status/revision. The
    ' Cache-Control/Pragma headers below are the standard way to ask for a fresh response,
    ' but the query-string cache-buster guarantees one regardless of whether those headers
    ' are actually honored (a different URL can never hit an old cache entry).
    Dim cacheBuster As String
    cacheBuster = IIf(InStr(path, "?") > 0, "&", "?") & "_ts=" & Format(Now, "yyyymmddhhnnss") & CStr(Timer)
    http.Open "GET", GetBaseUrl() & path & cacheBuster, False
    http.setRequestHeader "Cache-Control", "no-cache, no-store"
    http.setRequestHeader "Pragma", "no-cache"
    Dim cookie As String
    cookie = AuthCookieHeader()
    If cookie <> "" Then http.setRequestHeader "Cookie", cookie

    On Error GoTo NetErr
    http.send
    On Error GoTo 0

    LogLine "GET " & path & " -> " & http.Status
    RaiseForStatus http.Status, http.responseText
    If Trim(http.responseText) = "" Then
        Set ApiGet = Nothing
    Else
        Set ApiGet = JsonParse(http.responseText)
    End If
    Exit Function
NetErr:
    LogLine "GET " & path & " -> NO CONNECTION: " & Err.Description
    Err.Raise ERR_API, "ePDM", T("NoConnectionPrefix") & GetBaseUrl() & ": " & Err.Description
End Function

Function ApiPostJson(ByVal path As String, ByVal bodyJson As String) As Object
    Dim http As Object
    Set http = NewHttpRequest()
    http.Open "POST", GetBaseUrl() & path, False
    http.setRequestHeader "Content-Type", "application/json"
    Dim cookie As String
    cookie = AuthCookieHeader()
    If cookie <> "" Then http.setRequestHeader "Cookie", cookie

    On Error GoTo NetErr
    http.send bodyJson
    On Error GoTo 0

    LogLine "POST " & path & " -> " & http.Status
    RaiseForStatus http.Status, http.responseText
    If Trim(http.responseText) = "" Then
        Set ApiPostJson = Nothing
    Else
        Set ApiPostJson = JsonParse(http.responseText)
    End If
    Exit Function
NetErr:
    LogLine "POST " & path & " -> NO CONNECTION: " & Err.Description
    Err.Raise ERR_API, "ePDM", T("NoConnectionPrefix") & GetBaseUrl() & ": " & Err.Description
End Function

Function ApiPatchJson(ByVal path As String, ByVal bodyJson As String) As Object
    Dim http As Object
    Set http = NewHttpRequest()
    http.Open "PATCH", GetBaseUrl() & path, False
    http.setRequestHeader "Content-Type", "application/json"
    Dim cookie As String
    cookie = AuthCookieHeader()
    If cookie <> "" Then http.setRequestHeader "Cookie", cookie

    On Error GoTo NetErr
    http.send bodyJson
    On Error GoTo 0

    LogLine "PATCH " & path & " -> " & http.Status
    RaiseForStatus http.Status, http.responseText
    If Trim(http.responseText) = "" Then
        Set ApiPatchJson = Nothing
    Else
        Set ApiPatchJson = JsonParse(http.responseText)
    End If
    Exit Function
NetErr:
    LogLine "PATCH " & path & " -> NO CONNECTION: " & Err.Description
    Err.Raise ERR_API, "ePDM", T("NoConnectionPrefix") & GetBaseUrl() & ": " & Err.Description
End Function

Function ApiRegisterAttachment(ByVal itemId As String, ByVal filePath As String, Optional ByVal role As String = "", Optional ByVal contentVersion As String = "") As Object
    Dim bodyJson As String
    bodyJson = "{""filePath"":" & JsonStr(filePath)
    If role <> "" Then bodyJson = bodyJson & ",""role"":" & JsonStr(role)
    ' Servers before 0.9 ignore the unknown field (and keep no version stamps).
    If contentVersion <> "" Then bodyJson = bodyJson & ",""contentVersion"":" & JsonStr(contentVersion)
    bodyJson = bodyJson & "}"
    Set ApiRegisterAttachment = ApiPostJson("/items/" & itemId & "/attachments/register", bodyJson)
End Function

' Reads the whole file as a byte array -- used for the plain HTTP upload (when the PDM
' storage is not visible in this machine's file system). Deliberately the plain legacy
' Open/Get/Close statements, NOT ADODB.Stream -- confirmed in practice that this exact
' pattern (reading a Polish-named file RenameAndUpload/SaveAs just wrote, which SolidWorks
' is still holding open as the active document) already works fine here. An ADODB.Stream
' rewrite, tried as a preemptive fix mirroring WriteBytesToFile's real Unicode-path bug in
' EasyPDMDownload.bas, turned out to be unnecessary for READING and caused two different new
' failures instead ("Cannot open file", then "Permission denied") -- reverted.
Private Function ReadFileBytes(ByVal filePath As String) As Byte()
    Dim fileNum As Integer
    Dim buffer() As Byte
    fileNum = FreeFile
    Open filePath For Binary Access Read As #fileNum
    If LOF(fileNum) > 0 Then
        ReDim buffer(1 To LOF(fileNum))
        Get #fileNum, , buffer
    Else
        ReDim buffer(0 To -1) ' empty array
    End If
    Close #fileNum
    ReadFileBytes = buffer
End Function

Private Sub CopyBytesInto(ByRef dest() As Byte, ByRef destOffset As Long, ByRef src() As Byte)
    Dim n As Long
    n = UBound(src) - LBound(src) + 1
    If n <= 0 Then Exit Sub
    Dim i As Long
    For i = 0 To n - 1
        dest(destOffset + i) = src(LBound(src) + i)
    Next i
    destOffset = destOffset + n
End Sub

' Plain HTTP upload (multipart/form-data), used as a fallback when the PDM storage is not
' visible in this machine's file system -- the same mechanism as attaching CAD files from
' the properties panel in the web app.
Function ApiUploadFile(ByVal path As String, ByVal filePath As String, Optional ByVal overrideFilename As String = "", Optional ByVal extraFieldName As String = "", Optional ByVal extraFieldValue As String = "", Optional ByVal extraFieldName2 As String = "", Optional ByVal extraFieldValue2 As String = "") As Object
    Dim boundary As String
    boundary = "----ePDMBoundary" & Format(Now, "yyyymmddhhnnss") & CStr(Int(Rnd * 100000))

    Dim fileName As String
    If overrideFilename <> "" Then
        fileName = overrideFilename
    Else
        fileName = Mid(filePath, InStrRev(filePath, "\") + 1)
    End If

    ' Extra plain form field BEFORE the file part -- "role=step" (see UploadStepAttachment)
    ' or "role=cad" (see RenameAndUpload, tags the actual uploaded CAD file so the web app
    ' can show it separately from ordinary, manually-added attachments).
    Dim head As String
    head = ""
    If extraFieldName <> "" Then
        head = head & "--" & boundary & vbCrLf & _
               "Content-Disposition: form-data; name=""" & extraFieldName & """" & vbCrLf & vbCrLf & _
               extraFieldValue & vbCrLf
    End If
    ' A second field: "sheetLayout" next to "role=pdf" (see UploadPdfAttachment).
    If extraFieldName2 <> "" Then
        head = head & "--" & boundary & vbCrLf & _
               "Content-Disposition: form-data; name=""" & extraFieldName2 & """" & vbCrLf & vbCrLf & _
               extraFieldValue2 & vbCrLf
    End If
    head = head & "--" & boundary & vbCrLf & _
           "Content-Disposition: form-data; name=""file""; filename=""" & fileName & """" & vbCrLf & _
           "Content-Type: application/octet-stream" & vbCrLf & vbCrLf

    Dim tail As String
    tail = vbCrLf & "--" & boundary & "--" & vbCrLf

    Dim headBytes() As Byte, tailBytes() As Byte, fileBytes() As Byte
    ' Utf8EncodeBytes, NOT StrConv(..., vbFromUnicode) -- the server assumes UTF-8
    ' throughout; StrConv goes through the Windows machine's current ANSI code page and
    ' mangled a Polish item name in the "filename=" header (confirmed in practice: it showed
    ' up as replacement characters in the web app after upload).
    headBytes = Utf8EncodeBytes(head)
    tailBytes = Utf8EncodeBytes(tail)
    fileBytes = ReadFileBytes(filePath)

    Dim totalLen As Long
    totalLen = (UBound(headBytes) - LBound(headBytes) + 1) + _
               (UBound(fileBytes) - LBound(fileBytes) + 1) + _
               (UBound(tailBytes) - LBound(tailBytes) + 1)

    Dim body() As Byte
    ReDim body(0 To totalLen - 1)
    Dim offset As Long
    offset = 0
    CopyBytesInto body, offset, headBytes
    CopyBytesInto body, offset, fileBytes
    CopyBytesInto body, offset, tailBytes

    ' WinHttp.WinHttpRequest.5.1 (NOT MSXML2.XMLHTTP -- see NewHttpRequest/NewBinaryHttpRequest)
    ' for this one call: MSXML2.XMLHTTP.send() rejects a raw Byte() array ("The parameter is
    ' incorrect") and sending it wrapped in an ADODB.Stream instead -- the commonly documented
    ' workaround for that -- was ITSELF unreliable in practice (a real upload failed with a
    ' generic "NO CONNECTION"/WinINet-style error while plain JSON requests to the very same
    ' server succeeded moments earlier, on a live SolidWorks 2026 install). WinHttpRequest
    ' accepts a Byte() array directly via .Send and handles Content-Length for it reliably --
    ' standard, well-documented approach for binary/multipart POST bodies from VBA.
    Dim http As Object
    Set http = NewBinaryHttpRequest()
    http.Open "POST", GetBaseUrl() & path, False
    http.SetRequestHeader "Content-Type", "multipart/form-data; boundary=" & boundary
    Dim cookie As String
    cookie = AuthCookieHeader()
    If cookie <> "" Then http.SetRequestHeader "Cookie", cookie

    On Error GoTo NetErr
    If totalLen > 0 Then
        http.Send body
    Else
        http.Send
    End If
    On Error GoTo 0

    LogLine "POST (upload, " & totalLen & " B) " & path & " -> " & http.Status
    RaiseForStatus http.Status, http.ResponseText
    If Trim(http.ResponseText) = "" Then
        Set ApiUploadFile = Nothing
    Else
        Set ApiUploadFile = JsonParse(http.ResponseText)
    End If
    Exit Function
NetErr:
    LogLine "POST (upload) " & path & " -> NO CONNECTION: " & Err.Description
    Err.Raise ERR_API, "ePDM", T("NoConnectionPrefix") & GetBaseUrl() & ": " & Err.Description
End Function

Sub ApiDeleteRequest(ByVal path As String)
    Dim http As Object
    Set http = NewHttpRequest()
    http.Open "DELETE", GetBaseUrl() & path, False
    Dim cookie As String
    cookie = AuthCookieHeader()
    If cookie <> "" Then http.setRequestHeader "Cookie", cookie

    On Error GoTo NetErr
    http.send
    On Error GoTo 0

    LogLine "DELETE " & path & " -> " & http.Status
    RaiseForStatus http.Status, http.responseText
    Exit Sub
NetErr:
    LogLine "DELETE " & path & " -> NO CONNECTION: " & Err.Description
    Err.Raise ERR_API, "ePDM", T("NoConnectionPrefix") & GetBaseUrl() & ": " & Err.Description
End Sub


' ============================================================================
' Browser ticket flow -- lets the web app (already running, same backend) decide "new item
' vs duplicate vs attach to existing" instead of a native dialog, exactly like
' ePDM-FreeCAD-Addon/freecad/ePDM/upload.py's submit_via_browser. The macro: generates a GUID
' ticket, opens the browser on the login bridge (GET /api/auth/browser-login) with
' a deep-link to "?ticket=...", waits (WaitForTicket) while the user resolves it in the
' "pending request from a CAD macro" popup, then reads back what happened via
' GET /api/create-tickets/{ticket}.
' ============================================================================

' A v4-ish GUID good enough for a short-lived, purely correlational ticket (never stored
' anywhere persistent) -- VBA has no built-in GUID generator, this is the standard
' workaround. Scriptlet.TypeLib.Guid returns "{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}";
' strip the braces defensively via InStr rather than assuming fixed positions, in case a
' particular Windows/VBA combination pads it differently.
Function NewGuid() As String
    Dim raw As String
    raw = CreateObject("Scriptlet.TypeLib").Guid

    Dim openBrace As Long, closeBrace As Long
    openBrace = InStr(raw, "{")
    closeBrace = InStr(raw, "}")
    If openBrace > 0 And closeBrace > openBrace Then
        raw = Mid(raw, openBrace + 1, closeBrace - openBrace - 1)
    End If
    If Len(raw) > 36 Then raw = Left(raw, 36)
    NewGuid = LCase(raw)
End Function

' Percent-encoding for a query string component -- VBA has no built-in URL encoder.
' Operates on UTF-8 BYTES (not characters), so a document name with Polish diacritics
' encodes correctly, not just plain ASCII tickets/names.
' Converts a VBA (Unicode) string to its UTF-8 byte representation -- NOT StrConv(s,
' vbFromUnicode), which goes through the Windows machine's current ANSI code page instead
' and silently mangles any character outside it (confirmed in practice: a Polish item name
' sent this way through ApiUploadFile's multipart Content-Disposition header arrived at the
' server, which assumes UTF-8 throughout, as invalid byte sequences -- shown as literal
' replacement characters in the web app).
Function Utf8EncodeBytes(ByVal s As String) As Byte()
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText s
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    Dim bytes() As Byte
    bytes = stream.Read
    stream.Close

    ' ADODB.Stream prepends a UTF-8 BOM (EF BB BF) when converting text->binary this way
    ' (confirmed in practice) -- must be stripped, or it corrupts the very first encoded
    ' character.
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim trimmed() As Byte
            ReDim trimmed(0 To UBound(bytes) - 3)
            Dim k As Long
            For k = 3 To UBound(bytes)
                trimmed(k - 3) = bytes(k)
            Next k
            bytes = trimmed
        End If
    End If

    Utf8EncodeBytes = bytes
End Function

Function UrlEncode(ByVal s As String) As String
    If Len(s) = 0 Then
        UrlEncode = ""
        Exit Function
    End If

    Dim bytes() As Byte
    bytes = Utf8EncodeBytes(s)

    Dim result As String
    Dim i As Long, b As Byte
    result = ""
    For i = LBound(bytes) To UBound(bytes)
        b = bytes(i)
        If (b >= 65 And b <= 90) Or (b >= 97 And b <= 122) Or (b >= 48 And b <= 57) _
           Or b = 45 Or b = 95 Or b = 46 Or b = 126 Then ' A-Z a-z 0-9 - _ . ~
            result = result & Chr(b)
        Else
            result = result & "%" & Right("0" & Hex(b), 2)
        End If
    Next i
    UrlEncode = result
End Function

' Okno komunikatu, ktore na pewno BEDZIE WIDOCZNE, nawet gdy fokus ma przegladarka.
'
' Zgloszone z praktyki: po zapisaniu ostatniego elementu koncowy raport pojawial sie w SolidWorks,
' ale ekran zostawal na przegladarce -- czyli uzytkownik patrzyl na karte, a makro czekalo na
' klikniecie w oknie, ktorego nie widzial ("nie wiadomo co sie dzieje").
'
' Powod: po oddaniu fokusu karcie (zob. AppActivate "ePDM" przy prosbie o formularz) SolidWorks
' stoi w TLE, a okno utworzone przez proces w tle powstaje ZA oknem aktywnej aplikacji.
'
' vbSystemModal (4096) nadaje oknu atrybut "zawsze na wierzchu" -- i to dziala rowniez dla
' procesu w tle, w odroznieniu od samego przejecia fokusu, ktorego Windows takiemu procesowi
' nie da (ta sama regula, ktora kazala klikac OK przed KOLEJNYMI oknami przegladarki).
'
' Proba AppActivate jest dodatkiem: gdy sie uda, okno dostaje tez klawiature, a gdy nie --
' jest widoczne mimo wszystko. Dopasowanie idzie po POCZATKU tytulu okna, a blad jest
' polykany, bo to wygoda, a nie czesc wysylki.
Private Function MsgBoxFront(ByVal prompt As String, ByVal buttons As VbMsgBoxStyle, ByVal title As String) As VbMsgBoxResult
    On Error Resume Next
    AppActivate "SOLIDWORKS"
    Err.Clear
    On Error GoTo 0
    MsgBoxFront = MsgBox(prompt, buttons + vbSystemModal, title)
End Function

Sub OpenUrlInBrowser(ByVal url As String)
    CreateObject("WScript.Shell").Run """" & url & """", 1, False
End Sub

' Address that logs the browser in and deep-links straight to the "pending request from a
' CAD macro" popup for THIS ticket -- see pending-create-ticket.ts/PendingTicketBanner in
' the web app. Deliberately WITHOUT a suggested item number hint (unlike the FreeCAD
' version): this macro already has a MORE reliable way to recognize "already uploaded" via
' Custom Properties (see GetLinkedItemId), so there is nothing useful to suggest here.
' NOTE: "ticket" in the /auth/browser-login query string below (the login bridge ticket,
' minted fresh by POST /auth/browser-bridge-ticket) is a DIFFERENT thing from the "ticket"
' parameter of THIS function (the create-correlation ticket, embedded inside the encoded
' "redirect"). The login bridge ticket is one-time and short-lived -- the macro's actual,
' long-lived session token never appears in the URL, so it can't leak via browser history.
' Material dokumentu odczytany WPROST z SolidWorksa, a nie z wlasciwosci EPDM_Material --
' ta trzyma wyrazenie rozwiazywane dopiero przy zapisie, a tutaj jestesmy PRZED utworzeniem
' elementu, wiec zadnego zapisu jeszcze nie bylo. Zlozenie nie ma wlasnego materialu.
' UNVERIFIED na zywym SolidWorksie: GetMaterialPropertyName2 istnieje na IPartDoc, a drugi
' parametr jest wyjsciowy -- late-bound VBA przekazuje zmienna przez referencje. Blad jest
' pochlaniany: pusty material oznacza po prostu niewypelnione pole w przegladarce.
Function MaterialNameOf(ByVal model As Object) As String
    MaterialNameOf = ""
    On Error Resume Next
    If model.GetType() <> SW_DOC_PART Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    Dim dbName As String, matName As String
    Err.Clear
    matName = model.GetMaterialPropertyName2("", dbName)
    If Err.Number = 0 Then MaterialNameOf = Trim(matName)
    Err.Clear
    On Error GoTo 0
End Function

' "assembly" dla zlozenia, "part" dla reszty -- do wstepnego zaznaczenia przycisku w oknie
' dodawania. Bez tego okno startowalo bez wyboru i zlozenie latwo powstawalo jako Czesc, a do
' Czesci nie da sie nic podpiac w strukturze -- makro dostawalo wtedy 400 przy podpinaniu
' komponentow i cala struktura BOM nie powstawala (zgloszone z praktyki).
Function ItemTypeOf(ByVal model As Object) As String
    On Error Resume Next
    ItemTypeOf = "part"
    If model.GetType() = SW_DOC_ASSEMBLY Then ItemTypeOf = "assembly"
    On Error GoTo 0
End Function


' ============================================================================
' Prosba o formularz podawana JUZ OTWARTEJ karcie przegladarki, zamiast otwierania nowej.
' Zob. CadRequestStore.cs po pelne uzasadnienie.
'
' Skrot: Windows przepuszcza przejecie fokusu tylko PIERWSZEMU programowemu otwarciu
' przegladarki w danym biegu, kazde kolejne otwiera sie po cichu w tle -- dlatego przed
' kazda karta trzeba bylo klikac OK. Jesli jednak karta juz jest otwarta i odpytuje serwer,
' zadna nowa nie jest potrzebna i problem znika razem z klikaniem.
'
' Zabezpieczenie: przegladarka moze byc zamknieta. Dlatego po zostawieniu prosby czekamy
' chwile na sygnal 'ktos to podjal' i dopiero gdy go nie ma, wracamy do starej sciezki
' (OK + nowa karta). Bez tego makro czekaloby na formularz, ktorego nikt nigdy nie zobaczy.
' ============================================================================

' Identyfikator biegu, tworzony przy pierwszym uzyciu i staly do konca uruchomienia makra.
Function RunId() As String
    If gRunId = "" Then gRunId = NewGuid()
    RunId = gRunId
End Function

' Zwraca True, gdy otwarta karta podjela prosbe -- wtedy NIE otwieramy nowej.
Function PublishCadRequest(ByVal ticket As String, ByVal name As String, ByVal itemType As String, _
                           ByVal materialName As String, ByVal documentSizeBytes As Long, _
                           Optional ByVal isComponent As Boolean = False) As Boolean
    On Error Resume Next
    PublishCadRequest = False

    ' Dopoki zadna karta na TEJ maszynie nie zna runId tego biegu, nie ma komu podac prosby
    ' -- a podanie jej 'komukolwiek' trafialoby w przegladarke na innym komputerze
    ' zalogowana tym samym kontem. Pierwszy komponent biegu idzie wiec stara sciezka.
    If Not gRunTabOpened Then Exit Function

    Dim body As String
    body = "{""runId"":""" & JsonStringEscape(RunId()) & """,""ticket"":""" & JsonStringEscape(ticket) & """,""mode"":""create"""
    If name <> "" Then body = body & ",""name"":""" & JsonStringEscape(name) & """"
    If itemType <> "" Then body = body & ",""itemType"":""" & JsonStringEscape(itemType) & """"
    If materialName <> "" Then body = body & ",""material"":""" & JsonStringEscape(materialName) & """"
    If documentSizeBytes > 0 Then body = body & ",""documentSize"":" & CStr(documentSizeBytes)
    ' Komponent zlozenia: jego miejsce w strukturze wynika z drzewa CAD, wiec przegladarka
    ' nie pokazuje dla niego wyboru projektu ani rodzica. Zob. BuildBrowserCreateUrl.
    If isComponent Then body = body & ",""component"":true"
    body = body & "}"

    Dim http As Object
    Set http = NewHttpRequest()
    http.Open "PUT", GetBaseUrl() & "/cad-requests", False
    http.setRequestHeader "Content-Type", "application/json"
    Dim cookie As String
    cookie = AuthCookieHeader()
    If cookie <> "" Then http.setRequestHeader "Cookie", cookie
    http.send body
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    If http.Status < 200 Or http.Status > 299 Then
        On Error GoTo 0
        Exit Function
    End If

    ' Czekamy na 'taken'. Krotko -- to tylko sprawdzenie, czy ktos patrzy, a nie czekanie
    ' na wypelnienie formularza (tym zajmuje sie WaitForTicket).
    Const TAKE_TIMEOUT_MS As Long = 6000
    Const TAKE_TICK_MS As Long = 400
    Dim waited As Long
    waited = 0
    Do While waited < TAKE_TIMEOUT_MS
        Sleep TAKE_TICK_MS
        waited = waited + TAKE_TICK_MS
        ' Plaska liczba zamiast wartosci logicznej w zagniezdzonym obiekcie -- parser JSON
        ' w tym module ma tylko JsonGetString i JsonGetLong (zob. endpoint /cad-requests/taken).
        Dim probe As Object
        Err.Clear
        Set probe = ApiGet("/cad-requests/taken?ticket=" & UrlEncode(ticket))
        If Err.Number = 0 And Not probe Is Nothing Then
            If JsonGetLong(probe, "taken", 0) = 1 Then
                PublishCadRequest = True

                ' Oddajemy fokus przegladarce. Bez tego uzytkownik zostaje w CAD-zie i musi
                ' sam przelaczyc okno, zeby zobaczyc formularz -- a CAD wyszedl na wierzch
                ' chwile wczesniej nie bez powodu: dla POPRZEDNIEGO komponentu zapisywal plik,
                ' eksportowal STEP i robil zrzut modelu (ViewZoomtofit2/GraphicsRedraw2
                ' przerysowuja okno graficzne).
                '
                ' Dziala, bo Windows pozwala oddac fokus aplikacji, ktora AKTUALNIE go ma -- a
                ' ma go teraz CAD. To ta sama regula, ktora wczesniej wymuszala klikanie OK,
                ' tylko uzyta w druga strone.
                '
                ' Dopasowanie po POCZATKU tytulu okna (AppActivate tak dziala): strona ma
                ' <title> zaczynajacy sie od "ePDM", a przegladarki doklejaja wlasna nazwe
                ' na koncu. Gdy ePDM jest w karcie W TLE, tytul okna jest inny i nic sie nie
                ' stanie -- blad jest polykany, bo to wygoda, a nie czesc wysylki.
                On Error Resume Next
                AppActivate "ePDM"
                Err.Clear

                On Error GoTo 0
                Exit Function
            End If
        End If
        Err.Clear
    Loop

    ' Nikt nie podjal -- prosba zostaje skasowana, zeby karta otwarta pozniej nie pokazala
    ' formularza dla komponentu, ktory tymczasem przeszedl stara sciezka.
    Dim del As Object
    Set del = NewHttpRequest()
    del.Open "DELETE", GetBaseUrl() & "/cad-requests?ticket=" & UrlEncode(ticket), False
    If cookie <> "" Then del.setRequestHeader "Cookie", cookie
    del.send ""
    Err.Clear
    On Error GoTo 0
End Function

Function BuildBrowserCreateUrl(ByVal ticket As String, ByVal name As String, Optional ByVal materialName As String = "", Optional ByVal documentSizeBytes As Long = 0, Optional ByVal itemType As String = "", Optional ByVal isComponent As Boolean = False) As String
    Dim redirectPath As String
    redirectPath = "/?ticket=" & UrlEncode(ticket)
    If name <> "" Then redirectPath = redirectPath & "&name=" & UrlEncode(name)
    ' Material trafia do formularza w przegladarce jako wartosc poczatkowa pola Material --
    ' bez tego pole startuje puste, uzytkownik nie wie, co wpisac, a po wysylce i tak
    ' pojawia sie material z CAD-a, co wyglada, jakby wzial sie znikad.
    If materialName <> "" Then redirectPath = redirectPath & "&material=" & UrlEncode(materialName)
    ' Rozmiar dokumentu sluzy WYLACZNIE do ostrzezenia pod opcja eksportu STEP: ten eksport
    ' robi CAD, zanim cokolwiek poleci na serwer, i przy duzym modelu trwa minuty. Serwer tej
    ' liczby nie zna -- w tym momencie nic jeszcze nie zostalo zapisane ani wyslane.
    If documentSizeBytes > 0 Then redirectPath = redirectPath & "&documentSize=" & CStr(documentSizeBytes)
    ' Typ rozpoznany z samego pliku -- przegladarka zaznacza wtedy wlasciwy przycisk zamiast
    ' startowac bez wyboru. Zob. ItemTypeOf.
    If itemType <> "" Then redirectPath = redirectPath & "&itemType=" & UrlEncode(itemType)
    ' Komponent zlozenia trafia do projektu razem z elementem glownym, a pod rodzica podpina
    ' go samo makro wedlug drzewa CAD. Wybor projektu/rodzica w przegladarce dla kazdej
    ' czesci z osobna pozwalal zbudowac strukture, ktora nie odpowiada zlozeniu.
    If isComponent Then redirectPath = redirectPath & "&component=1"
    ' Identyfikator biegu: karta go zapamietuje i od tej chwili podejmuje prosby tego biegu
    ' bez otwierania kolejnych kart. Zob. gRunId.
    redirectPath = redirectPath & "&runId=" & UrlEncode(RunId())
    gRunTabOpened = True

    Dim loginTicketResponse As Object
    Set loginTicketResponse = ApiPostJson("/auth/browser-bridge-ticket", "{}")
    Dim loginTicket As String
    loginTicket = JsonGetString(loginTicketResponse, "ticket")

    BuildBrowserCreateUrl = GetBaseUrl() & "/auth/browser-login?ticket=" & UrlEncode(loginTicket) & "&redirect=" & UrlEncode(redirectPath)
End Function

' Rozmiar pliku dokumentu na dysku w bajtach, 0 gdy dokument nie byl jeszcze zapisany (wtedy
' nie ma czego mierzyc) albo gdy pliku z jakiegos powodu nie da sie odczytac. Uzywane tylko
' do ostrzezenia o dlugim eksporcie STEP -- blad tutaj nie moze zatrzymac wysylki, wiec
' wszystko jest polkniete przez On Error Resume Next.
Function DocumentSizeOf(ByVal swModel As Object) As Long
    On Error Resume Next
    DocumentSizeOf = 0
    Dim path As String
    path = swModel.GetPathName()
    If path <> "" Then
        If Dir(path) <> "" Then DocumentSizeOf = FileLen(path)
    End If
    On Error GoTo 0
End Function

' Same two-ticket nesting as BuildBrowserCreateUrl above (login-bridge ticket wrapping the
' real redirect), but for the "pick which item this drawing belongs to" popup (see
' pending-drawing-ticket.ts/PendingDrawingTicketBanner) -- used when the drawing's own views
' reference MULTIPLE different already-linked items (see UploadDrawingForActiveDoc) and this
' macro can't disambiguate on its own. candidateItemIds is a Collection of item id strings
' (guids) -- passed straight through in the URL, comma-separated; the browser side fetches
' each one's own display details itself (GET /items/{id}, same as everywhere else in the web
' app), so nothing but the bare ids needs to travel here.
Function BuildBrowserDrawingUrl(ByVal ticket As String, ByVal candidateItemIds As Collection) As String
    Dim candidatesParam As String
    candidatesParam = ""
    Dim id As Variant
    For Each id In candidateItemIds
        If candidatesParam <> "" Then candidatesParam = candidatesParam & ","
        candidatesParam = candidatesParam & id
    Next id

    Dim redirectPath As String
    redirectPath = "/?drawingTicket=" & UrlEncode(ticket) & "&candidates=" & UrlEncode(candidatesParam)

    Dim loginTicketResponse As Object
    Set loginTicketResponse = ApiPostJson("/auth/browser-bridge-ticket", "{}")
    Dim loginTicket As String
    loginTicket = JsonGetString(loginTicketResponse, "ticket")

    BuildBrowserDrawingUrl = GetBaseUrl() & "/auth/browser-login?ticket=" & UrlEncode(loginTicket) & "&redirect=" & UrlEncode(redirectPath)
End Function

' Polls GET {endpointPath}{ticket} until the user resolves it in the browser, the wait times
' out (10 minutes), or the user presses Escape. Returns the parsed ticket data (Dictionary
' with itemId plus whatever else that endpoint returns -- itemNumber/name/exportStep/existing
' for a create-ticket, or exportPdf for a drawing-ticket, see DrawingTicketStore.cs) on
' success, or Nothing on cancel/timeout -- the caller treats both the same way ("nothing was
' sent"). endpointPath defaults to the create-ticket namespace; pass "/drawing-tickets/" for
' the "pick which item this drawing belongs to" flow (BuildBrowserDrawingUrl) -- both
' endpoints share the same two-state shape (pending vs. non-empty "itemId"), so nothing else
' here needs to change per ticket kind.
'
' No UserForm exists in this file (see file header) to host a visible "Cancel" button, so
' Escape (checked every tick via GetAsyncKeyState) is the only available cancel gesture;
' progress is shown in SolidWorks's own status bar instead of a dialog. Uses tick/poll
' COUNTERS rather than Timer()/Now() on purpose -- Timer() resets at midnight, which would
' misfire the 10-minute timeout for a wait that happens to straddle it.
' ============================================================================
' Postep wysylki/pobierania pokazywany w aplikacji webowej jako lista plikow odhaczana w
' trakcie pracy makra (zob. TransferProgressStore.cs / TransferProgressPanel.tsx).
'
' CELOWO nie korzysta z ApiPostJson/ApiPatchJson: tamte wolaja RaiseForStatus i rzucaja
' wyjatkiem, a raportowanie postepu NIE MOZE przerwac wysylki. Zadna awaria tutaj -- brak
' polaczenia, zrestartowany serwer, starsza wersja bez tych endpointow -- nie ma prawa
' zatrzymac tego, po co uzytkownik uruchomil makro. Dlatego wlasny, cichy wariant.
' ============================================================================

Private Sub ProgressSend(ByVal method As String, ByVal path As String, ByVal bodyJson As String)
    On Error Resume Next
    Dim http As Object
    Set http = NewHttpRequest()
    http.Open method, GetBaseUrl() & path, False
    http.setRequestHeader "Content-Type", "application/json"
    Dim cookie As String
    cookie = AuthCookieHeader()
    If cookie <> "" Then http.setRequestHeader "Cookie", cookie
    http.send bodyJson
    Err.Clear
    On Error GoTo 0
End Sub

' Zglasza CALA liste, zanim cokolwiek poleci. Klucze musza byc unikalne (serwer odrzuca
' duplikaty) -- przy wysylce kluczem jest sciezka pliku, ktora w kolekcji 'order' jest
' juz zdeduplikowana przez VisitAssemblyComponents.
' edges (opcjonalnie): pary rodzic-dziecko z DiscoverComponentTree, po ktorych serwer uklada
' liste w drzewo z wcieciami (zob. ProgressTree.cs). Rodzic rowny topPath dostaje klucz
' TOP_DOCUMENT_PROGRESS_KEY, bo pod nim dokument nadrzedny stoi na liscie. Bez edges lista
' zostaje plaska, jak dotad.
Sub ProgressStart(ByVal kind As String, ByRef keys As Collection, ByRef labels As Collection, _
                  Optional ByVal edges As Collection, Optional ByVal topPath As String = "")
    On Error Resume Next
    If keys Is Nothing Then Exit Sub
    If keys.Count = 0 Then Exit Sub
    Dim body As String, i As Long
    body = "{""kind"":""" & kind & """,""entries"":["
    For i = 1 To keys.Count
        If i > 1 Then body = body & ","
        body = body & "{""key"":""" & JsonStringEscape(CStr(keys(i))) & _
               """,""label"":""" & JsonStringEscape(CStr(labels(i))) & """}"
    Next i
    body = body & "]"
    If Not edges Is Nothing Then
        If edges.Count > 0 Then
            Dim edge As Variant, parentKey As String, firstEdge As Boolean
            firstEdge = True
            body = body & ",""edges"":["
            For Each edge In edges
                parentKey = CStr(edge("parent"))
                If parentKey = topPath Then parentKey = TOP_DOCUMENT_PROGRESS_KEY
                If Not firstEdge Then body = body & ","
                body = body & "{""parent"":""" & JsonStringEscape(parentKey) & _
                       """,""child"":""" & JsonStringEscape(CStr(edge("child"))) & """}"
                firstEdge = False
            Next edge
            body = body & "]"
        End If
    End If
    body = body & "}"
    ProgressSend "PUT", "/progress", body
    gProgressStarted = True
    LogLine "Progress: started " & kind & " with " & keys.Count & " entry(ies)."
    On Error GoTo 0
End Sub

' status: "active" | "done" | "failed" | "skipped"
Sub ProgressMark(ByVal key As String, ByVal status As String)
    On Error Resume Next
    If key = "" Then Exit Sub
    ProgressSend "PATCH", "/progress", "{""key"":""" & JsonStringEscape(key) & """,""status"":""" & status & """}"
    On Error GoTo 0
End Sub

' Sama nazwa pliku z rozszerzeniem: "C:\prj\bracket.SLDPRT" -> "bracket.SLDPRT". W
' odroznieniu od BaseNameFromPath ZOSTAWIA rozszerzenie -- na liscie plikow to wlasnie ono
' mowi uzytkownikowi, czy patrzy na czesc, zlozenie czy rysunek.
Function ProgressLabelFor(ByVal path As String) As String
    If path = "" Then
        ProgressLabelFor = "(bez nazwy)"
    Else
        ProgressLabelFor = Mid(path, InStrRev(path, "\") + 1)
    End If
End Function

Sub ProgressFinish()
    On Error Resume Next
    ProgressSend "POST", "/progress/finish", "{}"
    On Error GoTo 0
End Sub

' Czy uzytkownik kliknal "Anuluj" w panelu postepu w przegladarce. Serwer niczego sam nie
' przerywa -- tylko zapisuje prosbe -- wiec to makro pyta o nia w dwoch miejscach: przy
' kazdym odpytaniu o formularz (WaitForTicket) i przed kazdym kolejnym komponentem. Plik,
' ktory akurat leci, zostaje wiec dokonczony; przerwanie w polowie zostawiloby go uszkodzonego.
'
' Pierwsze "tak" jest zapamietywane w gCancelledFromBrowser, zeby nie pytac serwera za
' kazdym razem. Kazdy blad (brak polaczenia, starszy serwer bez tego endpointu) znaczy "nie
' anulowano" -- to wygoda, ktora nie ma prawa zatrzymac wysylki.
Function TransferCancelled() As Boolean
    If Not gCancelledFromBrowser Then
        On Error Resume Next
        Dim data As Object
        Set data = ApiGet("/progress/cancelled")
        If Not data Is Nothing Then
            If JsonGetLong(data, "cancelled", 0) = 1 Then gCancelledFromBrowser = True
        End If
        Err.Clear
        On Error GoTo 0
    End If
    TransferCancelled = gCancelledFromBrowser
End Function


Function WaitForTicket(ByVal ticket As String, Optional ByVal endpointPath As String = "/create-tickets/") As Object
    Const TICK_MS As Long = 400
    Const POLL_EVERY_MS As Long = 2000
    Const TIMEOUT_MS As Long = 600000 ' 10 minutes, same as upload.py (FreeCAD)

    Dim elapsedMs As Long, sincePollMs As Long
    elapsedMs = 0
    sincePollMs = POLL_EVERY_MS ' poll right away on the very first tick

    On Error Resume Next
    swApp.Frame.SetStatusBarText T("StatusWaitingForBrowser")
    On Error GoTo 0

    Do While elapsedMs < TIMEOUT_MS
        Sleep TICK_MS
        DoEvents
        elapsedMs = elapsedMs + TICK_MS
        sincePollMs = sincePollMs + TICK_MS

        If (GetAsyncKeyState(VK_ESCAPE) And &H8000) <> 0 Then
            LogLine "WaitForTicket: cancelled by Escape."
            GoTo TimedOutOrCancelled
        End If

        If sincePollMs >= POLL_EVERY_MS Then
            sincePollMs = 0
            If TransferCancelled() Then
                LogLine "WaitForTicket: cancelled from the browser."
                GoTo TimedOutOrCancelled
            End If
            Dim data As Object
            Set data = Nothing
            On Error Resume Next
            Set data = ApiGet(endpointPath & ticket)
            On Error GoTo 0
            If Not data Is Nothing Then
                If JsonGetString(data, "itemId", "") <> "" Then
                    Set WaitForTicket = data
                    GoTo Cleanup
                End If
            End If
        End If
    Loop
    LogLine "WaitForTicket: timed out after " & (TIMEOUT_MS \ 1000) & "s."

TimedOutOrCancelled:
    Set WaitForTicket = Nothing
Cleanup:
    On Error Resume Next
    swApp.Frame.SetStatusBarText ""
    On Error GoTo 0
End Function


' ============================================================================
' Login / session
' ============================================================================

Function ApiLogin(ByVal username As String, ByVal password As String) As Object
    Dim http As Object
    Set http = NewHttpRequest()
    ' Macro login (POST /api/auth/macro-login) issues a separate macro token -- listed and
    ' revocable in Settings -> Users -- instead of a browser session. The response has the same
    ' shape as /auth/login (token in sessionToken), so the rest is unchanged. A server older
    ' than 0.8 does not know this path (404): fall back to the browser login, as before.
    http.Open "POST", GetBaseUrl() & "/auth/macro-login", False
    http.setRequestHeader "Content-Type", "application/json"

    Dim bodyJson As String
    bodyJson = "{""username"":" & JsonStr(username) & ",""password"":" & JsonStr(password) & _
        ",""client"":" & JsonStr(MACRO_CLIENT_NAME) & "}"

    On Error GoTo NetErr
    http.send bodyJson
    If http.Status = 404 Then
        Set http = NewHttpRequest()
        http.Open "POST", GetBaseUrl() & "/auth/login", False
        http.setRequestHeader "Content-Type", "application/json"
        http.send bodyJson
    End If
    On Error GoTo 0

    LogLine "POST /auth/macro-login -> " & http.Status & " (user: " & username & ")"
    If http.Status = 401 Or http.Status < 200 Or http.Status >= 300 Then
        LogLine "Login failed: " & http.responseText
        Err.Raise ERR_API, "ePDM", T("LoginFailedPrefix") & http.responseText
    End If

    Dim user As Object
    Set user = JsonParse(http.responseText)

    ' Token read FIRST from the JSON response body ("sessionToken") -- MSXML2.XMLHTTP.6.0
    ' does not reliably expose the Set-Cookie header (known limitation of COM/WinHTTP
    ' components), so the server also puts the token there specifically for this reason.
    ' The cookie stays as a fallback source (older server versions, in case the API was
    ' not updated).
    Dim token As String
    token = JsonGetString(user, "sessionToken", "")
    If token = "" Then token = ExtractSessionCookie(http)
    If token = "" Then
        LogLine "Login: server responded 2xx, but no session token was found either in the response body or in the headers."
        Err.Raise ERR_API, "ePDM", T("LoginFailedNoSession")
    End If

    SetSessionToken token
    Dim displayName As String
    displayName = JsonGetString(user, "displayName", "")
    If displayName = "" Then displayName = JsonGetString(user, "username", username)
    SetSavedDisplayName displayName
    LogLine "Logged in as " & displayName & "."

    Set ApiLogin = user
    Exit Function
NetErr:
    LogLine "POST /auth/macro-login -> NO CONNECTION: " & Err.Description
    Err.Raise ERR_API, "ePDM", T("NoConnectionPrefix") & GetBaseUrl() & ": " & Err.Description
End Function

' getResponseHeader("Set-Cookie") is sometimes filtered out by MSXML/WinINet security
' measures -- as a fallback we search for the same header in the FULL header list, if the
' first attempt returns nothing. Kept as a secondary source now that the token is normally
' read from the JSON response body instead (see ApiLogin).
Private Function ExtractSessionCookie(ByVal http As Object) As String
    Dim raw As String
    Dim result As String

    On Error Resume Next
    raw = http.getResponseHeader("Set-Cookie")
    On Error GoTo 0
    result = FindCookieInText(raw)
    If result <> "" Then
        ExtractSessionCookie = result
        Exit Function
    End If

    On Error Resume Next
    raw = http.getAllResponseHeaders()
    On Error GoTo 0
    ExtractSessionCookie = FindCookieInText(raw)
End Function

Private Function FindCookieInText(ByVal text As String) As String
    Dim normalized As String
    normalized = Replace(text, vbCrLf, vbLf)
    normalized = Replace(normalized, vbCr, vbLf)

    Dim marker As String
    marker = SESSION_COOKIE_NAME & "="
    Dim startPos As Long
    startPos = InStr(1, normalized, marker, vbTextCompare)
    If startPos = 0 Then
        FindCookieInText = ""
        Exit Function
    End If

    Dim rest As String
    rest = Mid(normalized, startPos + Len(marker))
    Dim semiPos As Long, linePos As Long, endPos As Long
    semiPos = InStr(1, rest, ";")
    linePos = InStr(1, rest, vbLf)
    If linePos > 0 And (semiPos = 0 Or linePos < semiPos) Then
        endPos = linePos
    Else
        endPos = semiPos
    End If

    If endPos = 0 Then
        FindCookieInText = Trim(rest)
    Else
        FindCookieInText = Trim(Left(rest, endPos - 1))
    End If
End Function

Sub ApiLogout()
    Dim token As String
    token = GetSessionToken()
    If token <> "" Then
        On Error Resume Next
        Dim http As Object
        Set http = NewHttpRequest()
        http.Open "POST", GetBaseUrl() & "/auth/logout", False
        http.setRequestHeader "Cookie", SESSION_COOKIE_NAME & "=" & token
        http.send
        On Error GoTo 0
    End If
    SetSessionToken ""
    SetSavedDisplayName ""
End Sub

' Checks whether the saved session is still valid (GET /auth/me); if there is none, or it
' expired/was revoked, shows the login dialog. Returns True if there is an active session
' after this call (can continue), False if the user cancelled the login.
Function EnsureLoggedIn() As Boolean
    If GetSessionToken() <> "" Then
        Dim result As Object
        On Error Resume Next
        Err.Clear
        Set result = ApiGet("/auth/me")
        Dim errNum As Long
        errNum = Err.Number
        On Error GoTo 0

        If errNum = 0 Then
            EnsureLoggedIn = True
            Exit Function
        ElseIf errNum = ERR_AUTH Then
            SetSessionToken "" ' token expired/invalid -- don't try it again
        Else
            ' E.g. no connection -- don't block with a login prompt at this check stage;
            ' the error will surface clearly at the first real API call anyway.
            EnsureLoggedIn = True
            Exit Function
        End If
    End If

    ' The browser first; the login and password only for a server before 0.9.
    Dim browserResult As Long
    browserResult = BrowserLogin()
    If browserResult = -1 Then
        EnsureLoggedIn = PromptLogin()
    Else
        EnsureLoggedIn = (browserResult = 1)
    End If
End Function

Private Function PromptLogin() As Boolean
    Dim serverUrl As String
    serverUrl = InputBox(T("PromptApiAddress"), T("TitleLoginToPdm"), GetBaseUrl())
    If Trim(serverUrl) = "" Then
        PromptLogin = False
        Exit Function
    End If
    SetBaseUrl serverUrl

    Dim attempt As Integer
    For attempt = 1 To 3
        Dim username As String, password As String
        username = InputBox(T("PromptUsername"), T("TitleLoginToPdm"))
        If Trim(username) = "" Then
            PromptLogin = False
            Exit Function
        End If
        ' A plain InputBox does not mask typed text with asterisks -- a limitation of this
        ' simplified macro (no custom UserForm with a password field).
        password = InputBox(T("PromptPassword"), T("TitleLoginToPdm"))
        If password = "" Then
            PromptLogin = False
            Exit Function
        End If

        Dim user As Object
        Dim loginErrNum As Long, loginErrDesc As String
        On Error Resume Next
        Err.Clear
        Set user = ApiLogin(username, password)
        loginErrNum = Err.Number
        loginErrDesc = Err.Description
        On Error GoTo 0

        If loginErrNum = 0 Then
            MsgBoxFront T("LoggedInAsPrefix") & JsonGetString(user, "displayName", username) & ".", vbInformation, T("AppTitle")
            PromptLogin = True
            Exit Function
        Else
            MsgBoxFront T("LoginFailedPrefix") & loginErrDesc, vbExclamation, T("AppTitle")
        End If
    Next attempt
    PromptLogin = False
End Function


' ============================================================================
' Helpers -- filename sanitization, revision label formatting, Part/Assembly properties.
' ============================================================================

Function SanitizeFilename(ByVal name As String) As String
    Dim result As String
    result = name
    Dim badChars As String
    badChars = "\/:*?""<>|"
    Dim i As Long
    For i = 1 To Len(badChars)
        result = Replace(result, Mid(badChars, i, 1), "_")
    Next i
    result = Trim(result)
    If result = "" Then result = T("UnnamedFallback")
    SanitizeFilename = result
End Function

' Revisions as uppercase letters instead of digits: 1->A, 2->B, ..., 26->Z, 27->AA... (like
' spreadsheet column numbering) -- the same conversion as revisionLabel() in the web
' frontend and in the FreeCAD macro; the actual number in the database (revisionNumber)
' does not change.
Function RevisionLabel(ByVal n As Long) As String
    Dim label As String
    Dim remainder As Long
    label = ""
    Do While n > 0
        remainder = (n - 1) Mod 26
        label = Chr(65 + remainder) & label
        n = (n - 1) \ 26
    Loop
    If label = "" Then label = "A"
    RevisionLabel = label
End Function

' ePDM-uk: revision label as the SERVER names it -- revision phase and counter ("R3", "Y1",
' "G2", migration 082 of the ePDM-uk server), no longer a letter computed here. Asked from
' GET /items/{id} when that item is at the given revision; the local letter (RevisionLabel
' above) only against an older server that does not send "revisionLabel", or when the item
' cannot be read. Used for every file name this macro gives ("record.R3.sldprt", ".step",
' ".pdf", ".png"), so the files on disk carry the same label as the item in ePDM.
Function RevisionLabelFor(ByVal itemId As String, ByVal revision As Long) As String
    Dim it As Object
    Dim serverLabel As String

    RevisionLabelFor = RevisionLabel(revision)
    If Len(itemId) = 0 Then Exit Function

    On Error Resume Next
    Set it = ApiGet("/items/" & itemId)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

    If it Is Nothing Then Exit Function
    If JsonGetLong(it, "revisionNumber", -1) <> revision Then Exit Function
    serverLabel = JsonGetString(it, "revisionLabel", "")
    If Len(serverLabel) > 0 Then RevisionLabelFor = SanitizeFilename(serverLabel)
End Function

' ePDM-uk: asks for the phase of the NEW revision when a released item goes back to work
' (R development, Y pre-series, G serial production; forward only, R -> G allowed). Returns
' "" to keep the phase of the released revision, or "R" / "Y" / "G". Cancel or an empty
' answer keeps it. Purchased / standard / client-supplied items are always G -- the server
' refuses anything else, so they are not asked at all.
Function AskRevisionPhase(ByVal currentPhase As String, ByVal kind As String) As String
    Dim answer As String
    Dim rankCurrent As Long

    AskRevisionPhase = ""
    If Len(currentPhase) = 0 Then Exit Function
    If kind = "Zakupowa" Or kind = "Zakupowe" Or kind = "Normalia" Or kind = "Klienta" Then Exit Function
    rankCurrent = InStr("RYG", currentPhase)

    Do
        answer = UCase(Trim(InputBox(T("PromptRevisionPhasePrefix") & currentPhase & T("PromptRevisionPhaseSuffix"), T("TitleNewRevision"), currentPhase)))
        If answer = "" Or answer = currentPhase Then Exit Function
        If (answer = "R" Or answer = "Y" Or answer = "G") And InStr("RYG", answer) >= rankCurrent Then
            AskRevisionPhase = answer
            Exit Function
        End If
        MsgBoxFront T("RevisionPhaseInvalidPrefix") & currentPhase & T("RevisionPhaseInvalidSuffix"), vbExclamation, T("TitleNewRevision")
    Loop
End Function

' ============================================================================
' PDM file storage -- if visible in this machine's file system (client and server on the
' same disk), the copy goes directly there and is REGISTERED without a second HTTP
' upload; otherwise a plain upload (see ApiUploadFile).
' ============================================================================

Function GetStorageRoot() As String
    Dim result As String
    result = ""
    On Error Resume Next
    Dim config As Object
    Set config = ApiGet("/config")
    If Not config Is Nothing Then result = JsonGetString(config, "storageRoot", "")
    On Error GoTo 0
    GetStorageRoot = result
End Function

' Shared ending of both modes. ePDM-uk: the document keeps its own file name and folder (the
' part / assembly code, unique in the database); only a never-saved document is SAVED AS
' "number (name).extension" in targetFolder. The revision is the custom property EPDM_Revision.
' Before: always saved as "number (name).REVISION.extension" in targetFolder (same convention as itemDisplayLabel
' in the frontend and _save_local_as_pdm_name/_rename_and_upload in the FreeCAD macro --
' so that an assembly referencing this document, saved AFTER it in the same or a later
' macro run, picks up the new file path automatically instead of reporting a broken link),
' then uploads THAT (possibly just-renamed) file into PDM. Skips the Save As if the file is
' ALREADY at the target path (re-uploading the same revision without a new one -- a no-op
' Save As onto the document's own current path). The ORIGINAL file at its old path/name, if
' different, is left on disk untouched -- neither moved nor deleted. Every upload is tagged
' role="cad" (both the storage-copy register path and the plain HTTP upload path below), so
' the web app can show it under its "CAD attachments" section, separately from ordinary,
' attachments -- one per revision (unique filename per revision means these ACCUMULATE,
' unlike the single-slot "pdf"/"step" roles which replace the previous attachment).
' Pelna NAZWA REKORDU tak, jak ma wygladac w nazwie pliku -- gotowa z serwera (recordName:
' literowy prefiks rodzaju, zera wiodace i -- zaleznie od ustawienia zamrozonego na elemencie
' -- nazwa elementu w nawiasie, zob. Ustawienia -> Numeracja). Dotad makro sklejalo ja z samej
' liczby, przez co plik na dysku nazywal sie inaczej niz element w bazie.
'
' Pobieramy to tutaj, zamiast przeciagac przez kilkanascie wywolan po drodze: jedno dodatkowe
' GET na wysylke jest nieodczuwalne, a sygnatury pozostalych funkcji zostaja nietkniete.
' Starszy serwer nie zwraca tego pola -- wtedy, jak i przy bledzie, zostaje stara konwencja
' "numer(nazwa)".
Function RecordNameFor(ByVal itemId As String, ByVal fallbackNumber As Long, ByVal fallbackName As String) As String
    Dim it As Object
    Dim recordText As String

    RecordNameFor = CStr(fallbackNumber) & "(" & SanitizeFilename(fallbackName) & ")"
    If Len(itemId) = 0 Then Exit Function

    On Error Resume Next
    Set it = ApiGet("/items/" & itemId)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

    If it Is Nothing Then Exit Function
    recordText = JsonGetString(it, "recordName", "")
    ' Nazwa elementu wchodzi do recordName surowa -- sanityzujemy calosc. SanitizeFilename
    ' podmienia tylko znaki zakazane w nazwach plikow, nawiasow nie rusza.
    If Len(recordText) > 0 Then RecordNameFor = SanitizeFilename(recordText)
End Function

Function RenameAndUpload(ByVal swModel As Object, ByVal filePath As String, ByVal itemId As String, ByVal itemNumber As Long, ByVal name As String, ByVal revision As Long, ByVal targetFolder As String, Optional ByVal role As String = "cad") As Boolean
    Dim ext As String
    Dim dotPos As Long
    dotPos = InStrRev(filePath, ".")
    If dotPos > 0 Then
        ext = Mid(filePath, dotPos)
    Else
        ' filePath has no extension to read -- true for a never-saved document (GetActiveDocInfo
        ' left it as "" on purpose, see its own comment), where this SaveAs call below is what
        ' gives the document its VERY FIRST location on disk. Derive the extension from the
        ' document's own type instead.
        Select Case swModel.GetType()
            Case SW_DOC_PART: ext = ".sldprt"
            Case SW_DOC_ASSEMBLY: ext = ".sldasm"
            Case Else: ext = ""
        End Select
    End If

    ' ePDM-uk (30.11.2026): the CAD file and the drawing KEEP THEIR OWN NAME -- the designer names
    ' them with the part / assembly code before uploading, and the server refuses a name already
    ' used by another item. No Save As, no move: the file is uploaded from where it is, so the
    ' references of assemblies and drawings stay exactly as SOLIDWORKS saved them. A rename is
    ' done in SOLIDWORKS itself (Rename with references, Pack and Go) and then uploaded again.
    ' The revision goes into the custom property EPDM_Revision below. Only a never-saved
    ' document, which has no name yet, is saved into targetFolder under the record name.
    ' (STEP / PDF / PNG are still named record + revision: see UploadStepAttachment etc.)
    Dim newFilename As String
    If filePath <> "" Then
        newFilename = Mid(filePath, InStrRev(filePath, "\") + 1)
    Else
        newFilename = RecordNameFor(itemId, itemNumber, name) & ext
    End If

    ' UNVERIFIED against a live SolidWorks install for this SPECIFIC use (same-format
    ' native Save As, as opposed to UploadStepAttachment's format-CONVERTING SaveAs) --
    ' written from documented SolidWorks API behavior (IModelDocExtension.SaveAs to the
    ' same file extension updates the open document's own identity/path, same as File ->
    ' Save As). A failure here is logged but NOT fatal -- the upload below still proceeds
    ' from the original path, matching the tolerant style already used for STEP export.
    Dim newLocalPath As String
    newLocalPath = targetFolder & "\" & newFilename
    If filePath = "" Then
        Dim saveErrors As Long, saveWarnings As Long
        Dim saveOk As Boolean
        Dim saveAsErrNum As Long
        On Error Resume Next
        Err.Clear
        saveOk = swModel.Extension.SaveAs(newLocalPath, 0, SW_SAVE_AS_SILENT, Nothing, saveErrors, saveWarnings)
        saveAsErrNum = Err.Number
        On Error GoTo 0
        If saveOk And saveAsErrNum = 0 Then
            LogLine "Saved local copy under PDM name: " & newLocalPath
            filePath = newLocalPath
        Else
            LogLine "Local Save As to """ & newLocalPath & """ failed (errors=" & saveErrors & ", warnings=" & saveWarnings & ", err=" & saveAsErrNum & ") -- uploading from the original path instead."
        End If
    End If

    ' Unlike every other caller, a never-saved document (see GetActiveDocInfo) arrives here
    ' with filePath = "" -- if the SaveAs above also failed, there is no "original path" to
    ' fall back to at all (the tolerant fallback in the Else branch just above assumes one
    ' always exists). Uploading from an empty path would fail deep inside the HTTP/file-read
    ' code with a confusing error, so stop here with a clear one instead.
    If filePath = "" Then
        MsgBoxFront T("FailedToSaveDocument"), vbExclamation, T("AppTitle")
        LogLine "RenameAndUpload: never-saved document still has no local path after a failed Save As -- aborting."
        RenameAndUpload = False
        Exit Function
    End If

    ' Embed the PDM link into the file itself BEFORE uploading -- setting the Custom
    ' Property alone only changes the in-memory document; SolidWorks only writes it to disk
    ' on the NEXT save, so without this extra save (even when no SaveAs happened above) the
    ' copy of the file that lands on the server -- and therefore any later download of this
    ' item via EasyPDMDownload.bas -- would never carry the link (confirmed in practice:
    ' downloaded files were missing EPDM_ItemId/EPDM_ItemNumber entirely, because the
    ' property used to be set only AFTER the upload already happened, from the caller's side
    ' -- see main()/ProcessAssemblyTree, whose own SetLinkedItem/SetLinkedItemOn calls after
    ' a successful upload are now a redundant final refresh, not the only place it happens).
    ' A failure here is logged but NOT fatal, matching this function's existing tolerant
    ' style -- the upload still proceeds even if the file ends up missing the embedded link.
    SetLinkedItemOn swModel, itemId, CStr(itemNumber), name

    ' ePDM-uk: current revision label into the file itself, saved with it below.
    Dim revisionText As String
    revisionText = RevisionLabelFor(itemId, revision)
    On Error Resume Next
    Err.Clear
    Dim revisionMgr As Object
    Set revisionMgr = GetCustPropMgrOn(swModel)
    revisionMgr.Add3 CUSTPROP_REVISION, SW_CUSTOM_INFO_TEXT, revisionText, SW_CUSTOM_PROPERTY_REPLACE
    If Err.Number <> 0 Then
        LogLine "Warning: could not write " & CUSTPROP_REVISION & " (" & Err.Description & ")."
    Else
        LogLine CUSTPROP_REVISION & " = " & revisionText
    End If
    On Error GoTo 0

    ' Tylko dla wlasciwego pliku CAD (Czesc/Zlozenie) -- rysunek (role="drawing") nie ma masy,
    ' a wyrazenie wskazujace na .SLDDRW nie mialoby czego rozwiazac.
    '
    ' Wyrazenie masy musi wskazywac na RZECZYWISTA nazwe dokumentu, wiec czytamy ja z modelu
    ' PO ewentualnym Save As wyzej -- gdyby Save As zawiodl, dokument ma nadal stara nazwe i
    ' wyrazenie ma sie odnosic wlasnie do niej, inaczej SolidWorks go nie rozwiaze.
    If role = "cad" Then SetMassPropertyOn swModel
    If role = "cad" Then SetMaterialPropertyOn swModel
    ' ePDM: category and kind -- file properties EPDM_category / EPDM_Type <-> ePDM.
    If role = "cad" Then SyncClassificationOn swModel, itemId

    ' A fresh version stamp, saved into the file below and sent with it (see
    ' CUSTPROP_CONTENT_VERSION). Only for the CAD file itself: the server keeps stamps for
    ' role "cad" only, and a drawing is never a component of an assembly.
    Dim contentVersion As String
    contentVersion = ""
    If role = "cad" Then
        On Error Resume Next
        Err.Clear
        contentVersion = NewGuid()
        Dim stampMgr As Object
        Set stampMgr = GetCustPropMgrOn(swModel)
        stampMgr.Add3 CUSTPROP_CONTENT_VERSION, SW_CUSTOM_INFO_TEXT, contentVersion, SW_CUSTOM_PROPERTY_REPLACE
        If Err.Number <> 0 Then
            LogLine "Warning: could not write the version stamp (" & Err.Description & ") -- the file is known by its hash only."
            contentVersion = ""
        End If
        On Error GoTo 0
    End If

    Dim linkSaveErrors As Long, linkSaveWarnings As Long
    On Error Resume Next
    Err.Clear
    swModel.Save3 0, linkSaveErrors, linkSaveWarnings
    If Err.Number <> 0 Then
        LogLine "Warning: could not re-save after setting the PDM link Custom Property (" & Err.Description & ") -- the uploaded copy may be missing it."
    End If
    On Error GoTo 0

    ' Dopiero PO zapisie -- SolidWorks rozwiazuje wyrazenia wlasciwosci przy przebudowie/
    ' zapisie, wiec odczyt tuz po samym dodaniu wlasciwosci zwrocilby pusty lancuch.
    If role = "cad" Then PushCadPropertiesToPdm swModel, itemId

    LogLine "RenameAndUpload: item #" & itemNumber & ", local file """ & filePath & """, new name """ & newFilename & """"

    Dim storageRoot As String
    storageRoot = GetStorageRoot()
    If storageRoot <> "" Then
        LogLine "PDM storage visible locally: " & storageRoot
    Else
        LogLine "PDM storage not visible from this machine (GET /config failed or empty response) -- will use plain HTTP upload."
    End If

    Dim targetPath As String
    targetPath = ""
    If storageRoot <> "" Then
        Dim componentsDir As String
        componentsDir = storageRoot & "\components"
        On Error Resume Next
        If Dir(componentsDir, vbDirectory) = "" Then MkDir componentsDir
        On Error GoTo 0

        If Dir(componentsDir, vbDirectory) <> "" Then
            Dim candidate As String
            candidate = componentsDir & "\" & newFilename
            Dim copyErrNum As Long
            On Error Resume Next
            Err.Clear
            FileCopy filePath, candidate
            copyErrNum = Err.Number
            On Error GoTo 0
            If copyErrNum = 0 Then
                targetPath = candidate
                LogLine "Copied file to: " & candidate
            Else
                LogLine "Copying to storage failed (error " & copyErrNum & ") -- falling back to plain HTTP upload."
            End If
        End If
    End If

    If targetPath <> "" Then
        ' If a copy of THE SAME revision (exact same name) is already registered, FileCopy
        ' has just overwritten its bytes in place. It is registered again all the same, so
        ' the server records the new file (its hash and version stamp) -- servers from 0.7
        ' replace a same-name "cad" attachment on registration and keep the file, since it
        ' is the same path. An older server refuses (unique file_path); then the bytes are
        ' in place as before and only the version record is missing, so that refusal is
        ' logged and the copy is NOT deleted. Attachments of other revisions (different
        ' letter) stay untouched.
        Dim alreadyRegistered As Boolean
        alreadyRegistered = False
        On Error Resume Next
        Dim existingAttachments As Object
        Set existingAttachments = ApiGet("/items/" & itemId & "/attachments")
        On Error GoTo 0
        If Not existingAttachments Is Nothing Then
            Dim a As Variant
            For Each a In existingAttachments
                If JsonGetString(a, "fileName", "") = newFilename Then
                    alreadyRegistered = True
                    Exit For
                End If
            Next a
        End If

        Dim registerErrNum As Long, registerErrDesc As String
        On Error Resume Next
        Err.Clear
        ApiRegisterAttachment itemId, targetPath, role, contentVersion
        registerErrNum = Err.Number
        registerErrDesc = Err.Description
        On Error GoTo 0

        If alreadyRegistered Then
            If registerErrNum <> 0 Then
                LogLine "Attachment """ & newFilename & """ already registered; storage copy overwritten with fresh bytes, re-registration refused (" & registerErrDesc & ") -- an ePDM server before 0.7."
            Else
                LogLine "Attachment """ & newFilename & """ overwritten and registered again."
            End If
        Else
            If registerErrNum <> 0 Then
                ' Registration failed -- without cleanup the copy in storage/components/
                ' would be orphaned: never registered as an attachment, taking up space on
                ' the server disk with no matching database entry.
                LogLine "Attachment registration failed: " & registerErrDesc & " -- deleting orphaned copy " & targetPath
                On Error Resume Next
                Kill targetPath
                On Error GoTo 0
                Err.Raise ERR_API, "ePDM", T("AttachmentRegistrationFailedPrefix") & registerErrDesc
            End If
            LogLine "Registered attachment: " & targetPath
        End If

        RenameAndUpload = True
        Exit Function
    End If

    ' Unlike the register path above (which overwrites the SAME physical file in place via
    ' FileCopy, so re-registering an unchanged name is correctly a no-op), a plain HTTP
    ' upload always lands at a BRAND NEW server-generated path with no relation to
    ' "newFilename" -- without this check, repeated uploads while the revision letter stays
    ' the same (e.g. several saves in a row while still "w_pracy", no status change) would
    ' each add ANOTHER "cad" attachment instead of replacing the one for THIS revision,
    ' accumulating indefinitely (confirmed in practice). Delete any previous attachment with
    ' the exact same name first, so re-uploading the same revision replaces it instead.
    Dim existingCadAttachments As Object
    On Error Resume Next
    Set existingCadAttachments = ApiGet("/items/" & itemId & "/attachments")
    On Error GoTo 0
    If Not existingCadAttachments Is Nothing Then
        Dim existingCad As Variant
        For Each existingCad In existingCadAttachments
            If JsonGetString(existingCad, "fileName", "") = newFilename Then
                On Error Resume Next
                ApiDeleteRequest "/attachments/" & JsonGetString(existingCad, "id", "")
                On Error GoTo 0
                Exit For
            End If
        Next existingCad
    End If

    LogLine "Plain HTTP upload: /items/" & itemId & "/attachments as """ & newFilename & """"
    If contentVersion <> "" Then
        ApiUploadFile "/items/" & itemId & "/attachments", filePath, newFilename, "role", role, "contentVersion", contentVersion
    Else
        ApiUploadFile "/items/" & itemId & "/attachments", filePath, newFilename, "role", role
    End If
    RenameAndUpload = True
End Function

' Entry point for an active Drawing (.SLDDRW) document -- see the SW_DOC_DRAWING branch in
' main(). A drawing is never itself a PDM item; it documents an existing Part/Assembly.
' Matched two ways, tried in order:
'   1) Read directly off the drawing's own views (FindLinkedCandidatesInDrawingViews below):
'      each view (besides the sheet-format view itself) has a ReferencedDocument -- the
'      actual Part/Assembly model it's showing. If that model is CURRENTLY OPEN in this
'      SolidWorks session and was already linked to ePDM (has the EPDM_ItemId Custom
'      Property, same as GetLinkedItemIdOn already reads for assembly components), that's a
'      far more reliable signal than the drawing's own filename -- doesn't depend on any
'      naming convention at all. A drawing can reference MORE THAN ONE distinct item this way
'      (e.g. an assembly drawing with a detail view of one specific part) -- if so, this
'      macro can't guess which one is right, so it opens the browser with the found
'      candidates instead (AskBrowserWhichItemForDrawing) rather than picking one blindly.
'   2) If NO linked model could be found this way (referenced model closed, or never sent
'      through ePDM before), falls back to parsing the leading "<itemNumber> (" that
'      RenameAndUpload already gives every Part/Assembly file it saves (SolidWorks proposes
'      this exact base filename by default when a drawing is created FROM an already-renamed
'      model, so this still holds in the common case where (1) doesn't apply).
' Either way, uploads through the SAME RenameAndUpload used for the model itself -- identical
' Save-As/embed-link/accumulate-per-revision mechanics -- just with role="drawing" instead of
' the default "cad" -- and, on confirmation, exports the drawing sheet itself to PDF via
' UploadPdfAttachment (see UploadDrawingToItem below).
'
' UNVERIFIED against a live SolidWorks install: the view-walking in step 1 (GetFirstView/
' GetNextView/ReferencedDocument) -- confirm on the first real run, especially that
' ReferencedDocument only resolves when the referenced model is actually open.
Sub UploadDrawingForActiveDoc(ByVal swModel As Object, ByVal filePath As String)
    Dim candidateIds As Collection
    Set candidateIds = FindLinkedCandidatesInDrawingViews(swModel)

    Dim refDocs As Collection
    Set refDocs = FindReferencedDocsInDrawingViews(swModel)

    LogLine "Drawing upload: view walk found " & candidateIds.Count & " linked candidate(s) and " & refDocs.Count & " total distinct referenced document(s) (see per-view lines above)."

    ' The drawing's views can reference MORE distinct documents than are linked to a PDM
    ' item -- e.g. an assembly drawing with an extra detail view of one of the assembly's
    ' own components that was never itself uploaded. Letting the upload proceed anyway
    ' (attached to whichever item IS linked, silently ignoring the rest) would create a PDM
    ' drawing that documents a part with no PDM record of its own -- downloading that item
    ' elsewhere later would be missing it. Block outright rather than guessing/dropping it.
    ' The one exception (exactly one reference total, and it's not linked at all) is offered
    ' an automatic upload below instead of being blocked here.
    If refDocs.Count > candidateIds.Count And Not (refDocs.Count = 1 And candidateIds.Count = 0) Then
        Dim unlinkedNames As New Collection
        Dim refDocForCheck As Variant
        For Each refDocForCheck In refDocs
            If GetLinkedItemIdOn(refDocForCheck) = "" Then
                Dim refTitle As String
                refTitle = refDocForCheck.GetPathName()
                If refTitle = "" Then
                    refTitle = refDocForCheck.GetTitle()
                Else
                    refTitle = BaseNameFromPath(refTitle)
                End If
                unlinkedNames.Add refTitle
            End If
        Next refDocForCheck

        Dim unlinkedList As String
        Dim unlinkedNameVariant As Variant
        For Each unlinkedNameVariant In unlinkedNames
            unlinkedList = unlinkedList & "- " & unlinkedNameVariant & vbCrLf
        Next unlinkedNameVariant

        MsgBoxFront T("Dwg_UnlinkedReferencesBlockedPrefix") & unlinkedNames.Count & T("Dwg_UnlinkedReferencesBlockedSuffix") & vbCrLf & vbCrLf & unlinkedList, _
               vbExclamation, T("AppTitle")
        LogLine "Drawing upload: blocked -- " & unlinkedNames.Count & " referenced document(s) not linked to any PDM item (alongside " & candidateIds.Count & " that are)."
        Exit Sub
    End If

    If candidateIds.Count = 1 Then
        Dim singleItem As Object
        Set singleItem = FetchItemById(CStr(candidateIds(1)))
        If Not singleItem Is Nothing Then
            UploadDrawingToItemNatively swModel, filePath, singleItem
            Exit Sub
        End If
        ' Stale/deleted link -- fall through to the filename-based fallback below instead of
        ' failing outright, same tolerant spirit as the rest of this macro.
    ElseIf candidateIds.Count > 1 Then
        AskBrowserWhichItemForDrawing swModel, filePath, candidateIds
        Exit Sub
    End If

    ' No already-linked candidate found via the view tree -- per the guard above, at this
    ' point the drawing references either no (resolvable) documents at all, or exactly one,
    ' entirely unlinked one. If it's the latter and it's a Part/Assembly, offer to upload it
    ' first (full flow, incl. the browser round-trip for its own number/name/revision) and
    ' then continue straight into the drawing upload, instead of forcing a separate, manual
    ' macro run on the part first.
    If candidateIds.Count = 0 And refDocs.Count = 1 Then
        Dim onlyRefDoc As Object
        Set onlyRefDoc = refDocs(1)
        Dim refDocType As Long
        refDocType = onlyRefDoc.GetType()
        If refDocType = SW_DOC_PART Or refDocType = SW_DOC_ASSEMBLY Then
            If MsgBoxFront(T("Dwg_ReferencedPartNotLinkedPrompt"), vbYesNo + vbQuestion, T("AppTitle")) = vbYes Then
                Dim refFilePath As String, refItemTypeGuess As String, refDefaultName As String
                If GetDocInfo(onlyRefDoc, refFilePath, refItemTypeGuess, refDefaultName) Then
                    Dim refResult As Object
                    Set refResult = UploadPartOrAssemblyDoc(onlyRefDoc, refFilePath, refItemTypeGuess, refDefaultName)
                    If Not refResult Is Nothing Then
                        Dim linkedItem As Object
                        Set linkedItem = FetchItemById(CStr(refResult.Item("itemId")))
                        If Not linkedItem Is Nothing Then
                            UploadDrawingToItemNatively swModel, filePath, linkedItem
                            Exit Sub
                        End If
                    End If
                End If
                ' Cancelled or failed partway through the referenced part's own upload
                ' (already messaged by UploadPartOrAssemblyDoc/GetDocInfo themselves) --
                ' stop here rather than confusingly falling through to the filename
                ' fallback for a part we just tried to upload.
                LogLine "Drawing upload: referenced part/assembly auto-upload did not complete -- done."
                Exit Sub
            End If
        End If
    End If

    Dim fname As String
    fname = Mid(filePath, InStrRev(filePath, "\") + 1)

    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    ' [A-Za-z]*0* przed numerem: nazwa moze miec literowy prefiks rodzaju i zera
    ' wiodace, a pliki sprzed wlaczenia tych ustawien maja sam numer -- oba musza pasowac.
    ' Po nazwie rekordu moze stac "(" (nazwa elementu) albo od razu "." (gdy nazwa jest
    ' wylaczona w Ustawieniach -> Numeracja, plik nazywa sie samym numerem).
    re.Pattern = "^[A-Za-z]*0*(\d+)\s*(?:\(|\.)"
    If Not re.Test(fname) Then
        MsgBoxFront T("Dwg_CannotIdentifyItem"), vbExclamation, T("AppTitle")
        LogLine "Drawing upload: could not parse an item number out of """ & fname & """ -- done."
        Exit Sub
    End If

    Dim m As Object
    Set m = re.Execute(fname)
    Dim itemNumber As Long
    itemNumber = CLng(m(0).SubMatches(0))

    Dim item As Object
    On Error Resume Next
    Err.Clear
    Set item = ApiGet("/items/by-number/" & itemNumber)
    Dim lookupErrNum As Long
    lookupErrNum = Err.Number
    On Error GoTo 0
    If item Is Nothing Or lookupErrNum <> 0 Then
        If lookupErrNum = ERR_AUTH Then
            MsgBoxFront T("SessionExpiredPrompt") & vbCrLf & vbCrLf & T("RunLogPrefix") & LogFilePath(), vbExclamation, T("AppTitle")
            SetSessionToken ""
        Else
            MsgBoxFront T("Dwg_ItemNotFoundPrefix") & itemNumber & T("Dwg_ItemNotFoundSuffix"), vbExclamation, T("AppTitle")
        End If
        LogLine "Drawing upload: item #" & itemNumber & " lookup failed (err=" & lookupErrNum & ")."
        Exit Sub
    End If

    If Not FileNameMatchesRecord(fname, JsonGetString(item, "recordName")) Then
        MsgBoxFront T("Dwg_CannotIdentifyItem"), vbExclamation, T("AppTitle")
        LogLine "Drawing upload: """ & fname & """ is not the PDM record name of item #" & itemNumber & " -- done."
        Exit Sub
    End If

    UploadDrawingToItemNatively swModel, filePath, item
End Sub

' Czy nazwa pliku to DOKLADNIE nazwa rekordu elementu z PDM (z litera rewizji i
' rozszerzeniem na koncu), a nie tylko cos, z czego da sie wyluskac ten sam numer.
' Wzorzec "^[A-Za-z]*0*(\d+)" dopuszcza dowolne litery przed numerem (prefiks rodzaju, np.
' "C" w "C0005"), wiec sam w sobie lapal tez zwykle nazwy uzytkownika: "testc2.SLDDRW"
' czytal jako numer 2 i podpinal rysunek pod istniejacy element #2 (ten sam blad zgloszony
' z makra FreeCAD). Pelna nazwa rekordu z serwera rozstrzyga jednoznacznie. Pusta
' recordName = starszy serwer bez tego pola -- wtedy zostaje samo dopasowanie numeru.
Function FileNameMatchesRecord(ByVal fname As String, ByVal recordName As String) As Boolean
    If recordName = "" Then
        FileNameMatchesRecord = True
        Exit Function
    End If
    Dim base As String
    base = fname
    If InStrRev(base, ".") > 0 Then base = Left(base, InStrRev(base, ".") - 1)
    Dim revRe As Object
    Set revRe = CreateObject("VBScript.RegExp")
    revRe.Pattern = "\.[A-Za-z]+$"
    base = revRe.Replace(base, "")
    FileNameMatchesRecord = (LCase(Replace(base, " ", "")) = LCase(Replace(recordName, " ", "")))
End Function

' Collects the DISTINCT item ids (guids) of already-ePDM-linked models referenced by any
' of the active drawing's views -- see UploadDrawingForActiveDoc's header comment. Skips
' views whose ReferencedDocument is Nothing (model not currently open) and models with no
' EPDM_ItemId Custom Property set (never linked). Returns an empty Collection if nothing
' was found (caller falls back to filename parsing).
Function FindLinkedCandidatesInDrawingViews(ByVal swDraw As Object) As Collection
    Dim result As New Collection
    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")

    Dim view As Object
    On Error Resume Next
    Set view = swDraw.GetFirstView()
    On Error GoTo 0
    Do While Not view Is Nothing
        Dim refDoc As Object
        On Error Resume Next
        Set refDoc = view.ReferencedDocument
        On Error GoTo 0
        If Not refDoc Is Nothing Then
            Dim linkedId As String
            linkedId = GetLinkedItemIdOn(refDoc)
            If linkedId <> "" And Not seen.Exists(linkedId) Then
                seen.Add linkedId, True
                ' The Custom Property is only local evidence of a PAST link -- the PDM item
                ' it points at may have since been deleted server-side (stale link, same
                ' concept as ItemStillExists/StaleLinkCleared for the active document itself,
                ' see UploadPartOrAssemblyDoc). Confirmed in practice: a stale link here was
                ' silently counted as a real candidate, so the drawing upload went ahead
                ' attached to a genuinely-deleted item while the browser ticket dialog (which
                ' re-fetches each candidate by id) simply couldn't show it. Clear the local
                ' property and do NOT treat this document as a linked candidate instead.
                If ItemStillExists(linkedId) Then
                    result.Add linkedId
                Else
                    LogLine "Drawing upload: view's referenced document had a stale link to deleted item " & linkedId & " -- clearing it, treating as unlinked."
                    SetLinkedItemOn refDoc, "", "", ""
                End If
            End If
        End If
        Dim nextView As Object
        On Error Resume Next
        Set nextView = view.GetNextView()
        On Error GoTo 0
        Set view = nextView
    Loop

    Set FindLinkedCandidatesInDrawingViews = result
End Function

' Same view-walk as FindLinkedCandidatesInDrawingViews above, but collects every DISTINCT
' referenced document OBJECT regardless of link status (used to offer auto-uploading a
' still-unlinked Part/Assembly the drawing documents -- see UploadDrawingForActiveDoc).
' Deduplicates by path; a never-saved document has no path (GetPathName() = ""), so those
' fall back to an in-memory identity key (ObjPtr) instead, so two different unsaved
' documents are never merged into one.
' Logs one line per view it walks (name, referenced document path/title or "Nothing", and
' linked-item-id status) -- diagnostic output only (no MsgBox), kept permanently since the
' view-walking behavior here is UNVERIFIED against a live SolidWorks install and this is the
' only way to see what it actually found without attaching a debugger.
Function FindReferencedDocsInDrawingViews(ByVal swDraw As Object) As Collection
    Dim result As New Collection
    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")

    Dim view As Object
    On Error Resume Next
    Set view = swDraw.GetFirstView()
    On Error GoTo 0
    Dim viewIndex As Long
    viewIndex = 0
    Do While Not view Is Nothing
        viewIndex = viewIndex + 1
        Dim viewName As String
        viewName = ""
        On Error Resume Next
        viewName = view.Name
        On Error GoTo 0

        Dim refDoc As Object
        On Error Resume Next
        Set refDoc = view.ReferencedDocument
        On Error GoTo 0
        If refDoc Is Nothing Then
            LogLine "Drawing upload: view #" & viewIndex & " (""" & viewName & """) -- ReferencedDocument is Nothing."
        Else
            Dim refKey As String
            refKey = refDoc.GetPathName()
            Dim refDisplayName As String
            refDisplayName = refKey
            If refKey = "" Then
                refKey = "objptr:" & ObjPtr(refDoc)
                Dim refTitleDiag As String
                refTitleDiag = ""
                On Error Resume Next
                refTitleDiag = refDoc.GetTitle()
                On Error GoTo 0
                refDisplayName = "(unsaved: " & refTitleDiag & ")"
            End If
            LogLine "Drawing upload: view #" & viewIndex & " (""" & viewName & """) -- referenced document """ & refDisplayName & """, linked item id = """ & GetLinkedItemIdOn(refDoc) & """."
            If Not seen.Exists(refKey) Then
                seen.Add refKey, True
                result.Add refDoc
            End If
        End If

        Dim nextView As Object
        On Error Resume Next
        Set nextView = view.GetNextView()
        On Error GoTo 0
        Set view = nextView
    Loop

    Set FindReferencedDocsInDrawingViews = result
End Function

' GET /items/{id} -- Nothing (rather than raising) on any failure, including auth expiry --
' callers of this helper treat "couldn't resolve" as "fall back to the filename-based path"
' rather than a hard error, so a stale/expired link here should never abort the whole upload.
Function FetchItemById(ByVal itemId As String) As Object
    Dim result As Object
    Set result = Nothing
    On Error Resume Next
    Set result = ApiGet("/items/" & itemId)
    On Error GoTo 0
    Set FetchItemById = result
End Function

' Opens the browser for the "pick which item this drawing belongs to" popup (multiple
' distinct candidates found, see FindLinkedCandidatesInDrawingViews) and waits for the
' resolution -- same wait/cancel/timeout mechanics as the ordinary create-ticket flow
' (WaitForTicket), just against the /drawing-tickets/ namespace, and the PDF export choice is
' asked THERE (as a checkbox alongside the item picker) instead of a separate native MsgBox.
Sub AskBrowserWhichItemForDrawing(ByVal swModel As Object, ByVal filePath As String, ByVal candidateIds As Collection)
    On Error GoTo Failed

    Dim ticket As String
    ticket = NewGuid()

    Dim url As String
    url = BuildBrowserDrawingUrl(ticket, candidateIds)
    OpenUrlInBrowser url

    Dim ticketData As Object
    Set ticketData = WaitForTicket(ticket, "/drawing-tickets/")
    If ticketData Is Nothing Then
        If Not gCancelledFromBrowser Then MsgBoxFront T("CancelledNothingSent"), vbInformation, T("AppTitle")
        LogLine "Drawing upload: browser disambiguation cancelled/timed out -- done."
        Exit Sub
    End If

    Dim chosenItem As Object
    Set chosenItem = ApiGet("/items/" & JsonGetString(ticketData, "itemId", ""))
    Dim exportPdfChoice As Boolean
    exportPdfChoice = ticketData.Exists("exportPdf") And CBool(ticketData.Item("exportPdf"))

    UploadDrawingToItem swModel, filePath, chosenItem, exportPdfChoice
    Exit Sub

Failed:
    LogLine "=== ERROR (" & Err.Number & "): " & Err.Description & " ==="
    If Err.Number = ERR_AUTH Then
        MsgBoxFront T("SessionExpiredPrompt") & vbCrLf & vbCrLf & T("RunLogPrefix") & LogFilePath(), vbExclamation, T("AppTitle")
        SetSessionToken ""
    Else
        MsgBoxFront T("ErrorPrefix") & Err.Description & vbCrLf & vbCrLf & T("RunLogPrefix") & LogFilePath(), vbCritical, T("AppTitle")
    End If
End Sub

' Fast, fully native path (single unambiguous match, either via the drawing's own views or
' the filename fallback) -- asks ExportPdfPrompt exactly like the top-level document upload
' flow does (off by default via vbDefaultButton2), then delegates to UploadDrawingToItem.
Sub UploadDrawingToItemNatively(ByVal swModel As Object, ByVal filePath As String, ByVal item As Object)
    Dim nativeExportPdf As Boolean
    nativeExportPdf = (MsgBoxFront(T("ExportPdfPrompt"), vbYesNo + vbQuestion + vbDefaultButton2, T("AppTitle")) = vbYes)
    UploadDrawingToItem swModel, filePath, item, nativeExportPdf
End Sub

' Shared tail end for all three drawing-upload paths above (single view-match, filename
' fallback, browser-resolved) -- validates item type, uploads the drawing itself via
' RenameAndUpload(role="drawing"), and optionally the drawing's own PDF export via
' UploadPdfAttachment (replacing the item's single "pdf" slot with a real, print-quality
' drawing sheet instead of the rendered 3D-view snapshot it might hold today).
' ============================================================================
' Drawing title block -- the ePDM sheet format (EasyPDMSheetFormat.bas) has notes linked to
' the drawing's own custom properties ($PRP:"pdm_drawn_by", $PRP:"pdm_label_drawn_by", ...).
' FillDrawingSheet writes those properties from GET /items/{id}/title-block right before the
' drawing is saved and sent, so the .SLDDRW and its PDF in ePDM carry the current title
' block: drawn by / approved by with dates (current revision only), name with translations
' (multilingual projects), drawing number, revision, material, mass, company, and the labels in
' the project's main language. Scale and sheet number come from SolidWorks itself.
'
' Only drawings that use the ePDM sheet: a "pdm_sheet_format" property (set by the ePDM
' drawing template) or a sheet format file named ePDM_*. Any other drawing is left alone.
' A failure here is logged and never stops the upload.
' ============================================================================
Function IsEasyPdmDrawing(ByVal swModel As Object) As Boolean
    On Error Resume Next
    Dim mgr As Object, names As Variant, i As Long
    Set mgr = swModel.Extension.CustomPropertyManager("")
    names = mgr.GetNames
    If IsArray(names) Then
        For i = LBound(names) To UBound(names)
            If LCase(CStr(names(i))) = "pdm_sheet_format" Then
                IsEasyPdmDrawing = True
                Exit Function
            End If
        Next i
    End If
    Dim sheet As Object
    Set sheet = swModel.GetCurrentSheet
    If Not sheet Is Nothing Then
        If InStr(1, sheet.GetTemplateName, "ePDM_", vbTextCompare) > 0 Then IsEasyPdmDrawing = True
        If InStr(1, sheet.GetTemplateName, "EasyPDM_", vbTextCompare) > 0 Then IsEasyPdmDrawing = True
    End If
End Function

Function JsonChild(ByVal obj As Object, ByVal key As String) As Object
    Set JsonChild = Nothing
    If obj Is Nothing Then Exit Function
    If Not obj.Exists(key) Then Exit Function
    If IsObject(obj.Item(key)) Then Set JsonChild = obj.Item(key)
End Function

Private Sub SetDwgProp(ByVal mgr As Object, ByVal name As String, ByVal value As String)
    On Error Resume Next
    mgr.Add3 name, SW_CUSTOM_INFO_TEXT, value, SW_CUSTOM_PROPERTY_REPLACE
    If Err.Number <> 0 Then LogLine "Title block: property " & name & " failed: " & Err.Description
End Sub

Private Function LabelOf(ByVal labels As Object, ByVal key As String, ByVal english As String) As String
    Dim v As String
    v = JsonGetString(labels, key, "")
    If v = "" Then v = english
    LabelOf = UCase(v)
End Function

' ----------------------------------------------------------------------------
' Processes and revision tables and the logo, on the drawing's current sheet. General
' tables anchored to the ePDM sheet: the processes table with its bottom-left corner on
' the top edge of the title block (so it grows upward, header in its last row), the revision
' table with its top-right corner in the frame's top-right corner (grows downward, header on
' top, revision A not listed). Each table's feature is named "ePDM processes" /
' "ePDM revisions" (and carries that as a hidden title); the next upload deletes the
' features with those names and builds them again, and leaves every other table alone. The logo is a picture in the square
' at the right end of the NAME row; only a picture inside that square is replaced.
' Every step is logged -- first written without a live SolidWorks to check the table API on.
' ----------------------------------------------------------------------------
Private Function WrapForCell(ByVal text As String, ByVal widthMm As Double, ByVal sizeMm As Double) As String
    Dim words() As String, i As Long, line As String, result As String, maxChars As Long
    If Trim(text) = "" Then Exit Function
    maxChars = Int(widthMm / (sizeMm * 0.55))
    If maxChars < 8 Then maxChars = 8
    words = Split(text, " ")
    For i = LBound(words) To UBound(words)
        If line = "" Then
            line = words(i)
        ElseIf Len(line) + 1 + Len(words(i)) > maxChars Then
            If result <> "" Then result = result & vbLf
            result = result & line
            line = words(i)
        Else
            line = line & " " & words(i)
        End If
    Next i
    If result <> "" Then result = result & vbLf
    WrapForCell = result & line
End Function

Private Function AddLines(ByVal cell As String, ByVal more As String) As String
    If more = "" Then
        AddLines = cell
    ElseIf cell = "" Then
        AddLines = more
    Else
        AddLines = cell & vbLf & more
    End If
End Function

' The tables and the logo get fixed feature names when they are inserted ("ePDM processes",
' "ePDM revisions", "ePDM logo"); a rerun deletes the features with those names before it
' builds new ones. The earlier attempts (the sheet view's table list, a walk over the top-level
' features) found nothing, so the name is the handle.
Private Function NameFeature(ByVal feat As Object, ByVal newName As String) As Boolean
    On Error Resume Next
    If feat Is Nothing Then Exit Function
    feat.Name = newName
    NameFeature = (feat.Name = newName)
    LogLine "Sheet objects: feature named """ & feat.Name & """" & IIf(NameFeature, "", " (wanted """ & newName & """)")
End Function

Private Function DeleteFeaturesNamed(ByVal swModel As Object, ByVal featName As String) As Long
    On Error Resume Next
    Dim feat As Object, guard As Long
    Do
        Set feat = Nothing
        Set feat = swModel.FeatureByName(featName)
        If feat Is Nothing Then Exit Do
        swModel.ClearSelection2 True
        If Not feat.Select2(False, 0) Then Exit Do
        swModel.EditDelete
        DeleteFeaturesNamed = DeleteFeaturesNamed + 1
        guard = guard + 1
        If guard > 20 Then Exit Do
    Loop
    swModel.ClearSelection2 True
    LogLine "Sheet objects: deleted " & DeleteFeaturesNamed & " feature(s) named """ & featName & """"
End Function

Private Sub DeleteEasyPdmSheetObjects(ByVal swModel As Object)
    ' Confirmed on SolidWorks 2024: the renamed table and picture features are found by name
    ' and deleted, so a rerun replaces them. (The sheet view's table list and a walk over the
    ' feature tree did not reach them: general tables are not listed there, and the walk saw
    ' only the anchors inside the sheet format.) Tables inserted before the features were
    ' named have no such name and have to be deleted by hand once.
    DeleteFeaturesNamed swModel, "ePDM processes"
    DeleteFeaturesNamed swModel, "ePDM revisions"
    DeleteFeaturesNamed swModel, "ePDM logo"
    ' ePDM: the same objects as named by older versions.
    DeleteFeaturesNamed swModel, "EasyPDM processes"
    DeleteFeaturesNamed swModel, "EasyPDM revisions"
    DeleteFeaturesNamed swModel, "EasyPDM logo"
    DeleteFeaturesNamed swModel, "EasyPDM parts list"
    ' The parts list of an assembly drawing, with its continuation columns.
    DeleteFeaturesNamed swModel, "ePDM parts list"
    Dim col As Long
    For col = 2 To 6
        DeleteFeaturesNamed swModel, "ePDM parts list " & col
    Next col
End Sub

Private Function NewSheetTable(ByVal swModel As Object, ByVal x As Double, ByVal y As Double, ByVal anchorType As Long, ByVal rows As Long, ByVal cols As Long, ByVal title As String) As Object
    On Error Resume Next
    Dim t As Object
    Set t = swModel.InsertTableAnnotation2(False, x, y, anchorType, "", rows, cols)
    If t Is Nothing Or Err.Number <> 0 Then
        LogLine "Sheet tables: InsertTableAnnotation2 failed for " & title & " (" & Err.Description & ")"
        Set NewSheetTable = Nothing
        Exit Function
    End If
    LogLine "Sheet tables: inserted " & title & ", " & t.RowCount & " rows x " & t.ColumnCount & " columns"
    t.Title = title
    t.TitleVisible = False
    ' The table's own feature gets the same name, which is how a rerun finds it.
    Dim gtf As Object
    Set gtf = Nothing
    Set gtf = t.GeneralTableFeature
    If gtf Is Nothing Then
        LogLine "Sheet tables: no GeneralTableFeature for " & title & " (" & Err.Description & ")"
        Err.Clear
    Else
        NameFeature gtf.GetFeature, title
    End If
    Dim tf As Object
    Set tf = t.GetTextFormat
    tf.CharHeight = 0.0026
    t.SetTextFormat False, tf
    If Err.Number <> 0 Then LogLine "Sheet tables: formatting " & title & " error " & Err.Number & ": " & Err.Description
    Err.Clear
    Set NewSheetTable = t
End Function

Private Sub SetCell(ByVal t As Object, ByVal r As Long, ByVal c As Long, ByVal text As String, Optional ByVal bold As Boolean = False)
    On Error Resume Next
    t.Text(r, c) = text
    If bold Then
        Dim tf As Object
        Set tf = t.GetTextFormat
        tf.Bold = True
        t.SetCellTextFormat r, c, False, tf
    End If
    If Err.Number <> 0 Then
        LogLine "Sheet tables: cell " & r & "," & c & " error " & Err.Number & ": " & Err.Description
        Err.Clear
    End If
End Sub

' The sheet's scale (0.5 for 1:2). A picture lives in the sheet's sketch, whose coordinates
' SolidWorks multiplies by the sheet scale -- confirmed live: on a 1:2 sheet the logo came out
' at half the size and half the distance from the corner -- so its position and size are
' divided by this. Tables and notes are annotations in sheet space and need nothing.
Private Function SheetScale(ByVal sheet As Object) As Double
    On Error Resume Next
    Dim props As Variant
    SheetScale = 1
    props = sheet.GetProperties2
    If IsArray(props) Then
        If props(2) > 0 And props(3) > 0 Then SheetScale = props(2) / props(3)
    End If
End Function

Private Function DownloadLogo() As String
    On Error GoTo Failed
    Dim http As Object, st As Object, ctype As String, ext As String, f As String, cookie As String
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "GET", GetBaseUrl() & "/settings/company/logo", False
    cookie = AuthCookieHeader()
    If cookie <> "" Then http.SetRequestHeader "Cookie", cookie
    http.Send
    LogLine "GET /settings/company/logo -> " & http.Status
    If http.Status <> 200 Then Exit Function
    ctype = LCase(http.GetResponseHeader("Content-Type"))
    ext = IIf(InStr(ctype, "png") > 0, ".png", ".jpg")
    f = Environ$("TEMP") & "\ePDM_logo" & ext
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write http.ResponseBody
    st.SaveToFile f, 2
    st.Close
    DownloadLogo = f
    Exit Function
Failed:
    LogLine "Logo: download failed (" & Err.Number & "): " & Err.Description
End Function

' Lines in a table cell (its text joined with vbLf), at least one.
Private Function CellLines(ByVal cell As String) As Long
    CellLines = UBound(Split(cell, vbLf)) + 1
    If CellLines < 1 Then CellLines = 1
End Function

' A row's height in metres, estimated from its lines at the tables' 2.6 mm lettering. Used to
' decide where the parts list breaks into a new column; the real height of a table already
' on the sheet comes from TableHeight.
Private Function EstRowHeight(ByVal lines As Long) As Double
    EstRowHeight = lines * 0.0026 * 1.5 + 0.0025
End Function

' A table's height in metres: the sum of its rows as SolidWorks laid them out, or `estimate`
' when the rows cannot be read.
Private Function TableHeight(ByVal t As Object, ByVal estimate As Double) As Double
    On Error Resume Next
    Dim r As Long, total As Double, rh As Double
    For r = 0 To t.RowCount - 1
        rh = 0
        rh = t.GetRowHeight(r)
        If Err.Number <> 0 Or rh <= 0 Then
            Err.Clear
            LogLine "Sheet tables: row heights not readable, estimated " & Format(estimate * 1000, "0.0") & " mm"
            TableHeight = estimate
            Exit Function
        End If
        total = total + rh
    Next r
    TableHeight = total
End Function

Private Function IsFirstSheet(ByVal swModel As Object) As Boolean
    On Error Resume Next
    Dim names As Variant
    IsFirstSheet = True
    names = swModel.GetSheetNames
    If IsArray(names) Then IsFirstSheet = (CStr(names(LBound(names))) = swModel.GetCurrentSheet.GetName)
End Function

' The parts list of an assembly drawing, as in ePDM for FreeCAD: number, drawing number
' (with the name's translations under it), manufacturer / standard, order numbers and quantity
' of each direct component, numbered by its position in the assembly's structure in ePDM.
' 156 mm wide against the frame's right
' edge, on the processes table (bottom at procTop), header at the bottom and row 1 above it.
' When a column would reach the revisions table (firstTop) or the frame, the rest continues
' in a column to its left, with its own header and the same bottom line.
Private Sub BuildPartsList(ByVal swModel As Object, ByVal tb As Object, ByVal w As Double, ByVal h As Double, ByVal procTop As Double, ByVal firstTop As Double)
    On Error Resume Next
    Dim bom As Object, n As Long, i As Long
    Set bom = JsonChild(tb, "bom")
    If bom Is Nothing Then Exit Sub
    n = bom.Count
    If n = 0 Then Exit Sub
    If Not IsFirstSheet(swModel) Then
        LogLine "Parts list: not the first sheet -- left off."
        Exit Sub
    End If

    Dim labels As Object
    Set labels = JsonChild(tb, "labels")
    Dim cNo() As String, cName() As String, cQty() As String, cMaker() As String, cOrder() As String, est() As Double
    ReDim cNo(1 To n): ReDim cName(1 To n): ReDim cQty(1 To n): ReDim cMaker(1 To n): ReDim cOrder(1 To n): ReDim est(1 To n)
    Dim lines As Long
    Dim row As Object, trs As Object, tr As Object, cell As String
    For i = 1 To n
        Set row = bom(i)
        cNo(i) = JsonGetString(row, "position", CStr(i))
        cQty(i) = JsonGetString(row, "quantity", "")
        cell = WrapForCell(JsonGetString(row, "drawingNumber", JsonGetString(row, "name", "")), 63, 2.6)
        Set trs = JsonChild(row, "nameTranslations")
        If Not trs Is Nothing Then
            For Each tr In trs
                If JsonGetString(tr, "name", "") <> "" Then
                    cell = AddLines(cell, WrapForCell(JsonGetString(tr, "languageCode", "") & ": " & JsonGetString(tr, "name", ""), 63, 2.6))
                End If
            Next tr
        End If
        cName(i) = cell
        ' Manufacturer and standard, order numbers 1 and 2: each on a line of its own.
        cMaker(i) = AddLines(WrapForCell(JsonGetString(row, "manufacturer", ""), 33, 2.6), WrapForCell(JsonGetString(row, "standard", ""), 33, 2.6))
        cOrder(i) = AddLines(WrapForCell(JsonGetString(row, "orderNumber", ""), 27, 2.6), WrapForCell(JsonGetString(row, "orderNumber2", ""), 27, 2.6))
        lines = CellLines(cell)
        If CellLines(cMaker(i)) > lines Then lines = CellLines(cMaker(i))
        If CellLines(cOrder(i)) > lines Then lines = CellLines(cOrder(i))
        est(i) = EstRowHeight(lines)
    Next i

    Dim first As Long, last As Long, col As Long, used As Double, room As Double
    Dim t As Object, m As Long, j As Long, k As Long, title As String
    first = 1
    col = 0
    Do While first <= n
        If col = 0 Then room = firstTop - procTop - EstRowHeight(1) Else room = (h - 0.015) - procTop - EstRowHeight(1)
        used = 0
        last = first
        Do While last <= n
            If last > first And used + est(last) > room Then Exit Do
            used = used + est(last)
            last = last + 1
        Loop
        last = last - 1
        m = last - first + 1
        title = "ePDM parts list"
        If col > 0 Then title = title & " " & (col + 1)
        Set t = NewSheetTable(swModel, w - 0.01 - col * 0.156, procTop, SW_TABLE_ANCHOR_BOTTOM_RIGHT, m + 1, 5, title)
        If t Is Nothing Then Exit Sub
        t.SetColumnWidth 0, 0.01, 0
        t.SetColumnWidth 1, 0.066, 0
        t.SetColumnWidth 2, 0.036, 0
        t.SetColumnWidth 3, 0.03, 0
        t.SetColumnWidth 4, 0.014, 0
        ' Rows top to bottom: the column's last item down to its first, then the header.
        For j = 0 To m - 1
            k = last - j
            SetCell t, j, 0, cNo(k)
            SetCell t, j, 1, cName(k)
            SetCell t, j, 2, cMaker(k)
            SetCell t, j, 3, cOrder(k)
            SetCell t, j, 4, cQty(k)
        Next j
        SetCell t, m, 0, LabelOf(labels, "bomNo", "No."), True
        SetCell t, m, 1, LabelOf(labels, "bomDrawingNumber", "Drawing number"), True
        SetCell t, m, 2, LabelOf(labels, "bomManufacturer", "Manufacturer / Standard"), True
        SetCell t, m, 3, LabelOf(labels, "bomOrderNumber", "Order number"), True
        SetCell t, m, 4, LabelOf(labels, "bomQuantity", "Qty"), True
        LogLine "Parts list: column " & (col + 1) & " with items " & first & ".." & last
        first = last + 1
        col = col + 1
        If col > 5 Then
            LogLine "Parts list: more than six columns -- the rest left off."
            Exit Do
        End If
    Loop
    If Err.Number <> 0 Then LogLine "Parts list: error " & Err.Number & ": " & Err.Description
End Sub

' Sets every balloon on the drawing to the parts list number of the component it is attached
' to, so the balloons, the list and the structure in ePDM say the same. The balloon's
' attached entity leads to its component, that to the assembly's direct component it belongs
' to, and that to its ePDM item through the EPDM_ItemId property. A balloon whose
' component is not on the list keeps its text.
'
' The number goes in as the balloon's custom text through ModelDocExtension.
' EditBalloonProperties2 on the selected balloon, keeping its style and size -- the same as
' "Balloon text: Text" in its PropertyManager. Confirmed on SolidWorks 2024 (2026-11-24):
' Note.SetBomBalloonText returns True and changes nothing, EditBalloonProperties2 works. The
' balloons are edited after the walk over the notes, since the edit may replace the note
' and break GetNext.
Sub NumberBalloons(ByVal swModel As Object, ByVal tb As Object)
    On Error Resume Next
    Dim bom As Object, row As Object, byItem As Object
    Set bom = JsonChild(tb, "bom")
    If bom Is Nothing Then Exit Sub
    If bom.Count = 0 Then Exit Sub
    Set byItem = CreateObject("Scripting.Dictionary")
    For Each row In bom
        byItem(LCase(JsonGetString(row, "itemId", ""))) = JsonGetString(row, "position", "")
    Next row

    Dim sheets As Variant, views As Variant, s As Long, v As Long
    Dim note As Object, ann As Object, ents As Variant, e As Long, comp As Object, parent As Object
    Dim itemId As String, num As String, why As String, done As Long, skipped As Long
    Dim jobs As New Collection, job As Variant
    sheets = swModel.GetViews
    If Not IsArray(sheets) Then Exit Sub
    For s = LBound(sheets) To UBound(sheets)
        views = sheets(s)
        If IsArray(views) Then
            ' Element 0 is the sheet itself; its own notes are not attached to a model.
            For v = LBound(views) + 1 To UBound(views)
                Set note = views(v).GetFirstNote
                Do While Not note Is Nothing
                    If note.IsBomBalloon Then
                        num = ""
                        why = ""
                        Set ann = note.GetAnnotation
                        ents = Empty
                        ents = ann.GetAttachedEntities3
                        If Not IsArray(ents) Then
                            why = "no attached entities"
                        Else
                            For e = LBound(ents) To UBound(ents)
                                Set comp = Nothing
                                Set comp = ents(e).GetComponent
                                If comp Is Nothing Then
                                    why = why & " entity " & e & ": no component (" & TypeName(ents(e)) & ");"
                                Else
                                    Do
                                        Set parent = Nothing
                                        Set parent = comp.GetParent
                                        If parent Is Nothing Then Exit Do
                                        Set comp = parent
                                    Loop
                                    itemId = LCase(GetLinkedItemIdOn(comp.GetModelDoc2))
                                    If byItem.Exists(itemId) Then
                                        num = byItem(itemId)
                                    Else
                                        why = why & " component """ & comp.Name2 & """ item id """ & itemId & """ not on the list;"
                                    End If
                                End If
                                If num <> "" Then Exit For
                            Next e
                        End If
                        Err.Clear
                        If num = "" Then
                            LogLine "Balloon """ & note.GetText & """ in view """ & views(v).Name & """: kept (" & Trim(why) & ")"
                            skipped = skipped + 1
                        Else
                            jobs.Add Array(note, ann, num, views(v).Name)
                        End If
                    End If
                    Set note = note.GetNext
                Loop
            Next v
        End If
    Next s

    Dim was As String, edited As Object, how As String
    For Each job In jobs
        Set note = job(0)
        Set ann = job(1)
        num = job(2)
        was = note.GetText
        Err.Clear
        swModel.ClearSelection2 True
        Set edited = Nothing
        how = ""
        If ann.Select3(False, Nothing) Then
            how = "Select3"
        Else
            ' The same balloon by name, the way a recorded macro selects it.
            Err.Clear
            If swModel.Extension.SelectByID2(ann.GetName & "@" & job(3), "NOTE", 0, 0, 0, False, 0, Nothing, 0) Then how = "SelectByID2"
        End If
        If how <> "" Then
            Set edited = swModel.Extension.EditBalloonProperties2(note.GetBalloonStyle, note.GetBalloonSize, _
                SW_BALLOON_TEXT_CUSTOM, num, SW_BALLOON_TEXT_CUSTOM, "", 0, False, 0, "", 0)
        End If
        If how = "" Then
            LogLine "Balloon """ & was & """ (" & ann.GetName & ") in view """ & job(3) & """: could not be selected (" & Err.Description & ")"
            skipped = skipped + 1
        ElseIf edited Is Nothing Then
            LogLine "Balloon """ & was & """ in view """ & job(3) & """: selected (" & how & ", " & swModel.SelectionManager.GetSelectedObjectCount2(-1) & " selected) but EditBalloonProperties2 did not set " & num & " (" & Err.Description & ")"
            skipped = skipped + 1
        Else
            LogLine "Balloon """ & was & """ in view """ & job(3) & """: -> " & num
            done = done + 1
        End If
        Err.Clear
    Next job
    swModel.ClearSelection2 True
    swModel.GraphicsRedraw2
    LogLine "Balloons: numbered from the parts list " & done & ", left as they were " & skipped
End Sub

Sub BuildSheetTables(ByVal swModel As Object, ByVal tb As Object)
    On Error Resume Next
    Dim sheet As Object, w As Double, h As Double
    Set sheet = swModel.GetCurrentSheet
    sheet.GetSize w, h
    Dim scl As Double
    scl = SheetScale(sheet)
    LogLine "Sheet tables: sheet " & Format(w * 1000, "0") & " x " & Format(h * 1000, "0") & " mm, scale " & scl
    DeleteEasyPdmSheetObjects swModel

    Dim labels As Object
    Set labels = JsonChild(tb, "labels")

    ' --- processes: rows top to bottom are process N .. 1, then the header ---
    Dim procs As Object, n As Long, t As Object, r As Long, k As Long, p As Object
    Dim trs As Object, tr As Object, names As String, descs As String, line As String
    Dim procTop As Double, procEst As Double, firstTop As Double, revEst As Double
    procTop = 0.054
    firstTop = h - 0.015
    Set procs = JsonChild(tb, "processes")
    If Not procs Is Nothing Then n = procs.Count
    If n > 0 Then
        ' Anchor type 3 = bottom-left (swBOMConfigurationAnchor_BottomLeft).
        Set t = NewSheetTable(swModel, w - 0.19, 0.054, 3, n + 1, 3, "ePDM processes")
        If Not t Is Nothing Then
            procEst = EstRowHeight(1)
            t.SetColumnWidth 0, 0.01, 0
            t.SetColumnWidth 1, 0.06, 0
            t.SetColumnWidth 2, 0.11, 0
            For r = 0 To n - 1
                k = n - r
                Set p = procs(k)
                names = WrapForCell(JsonGetString(p, "name", ""), 57, 2.6)
                descs = WrapForCell(JsonGetString(p, "description", ""), 107, 2.6)
                Set trs = JsonChild(p, "translations")
                line = ""
                If Not trs Is Nothing Then
                    For Each tr In trs
                        If JsonGetString(tr, "name", "") <> "" Then
                            If line <> "" Then line = line & " " & ChrW(183) & " "
                            line = line & JsonGetString(tr, "languageCode", "") & ": " & JsonGetString(tr, "name", "")
                        End If
                        If JsonGetString(tr, "description", "") <> "" Then
                            descs = AddLines(descs, WrapForCell(JsonGetString(tr, "languageCode", "") & ": " & JsonGetString(tr, "description", ""), 107, 2.6))
                        End If
                    Next tr
                End If
                names = AddLines(names, WrapForCell(line, 57, 2.6))
                If CellLines(names) > CellLines(descs) Then procEst = procEst + EstRowHeight(CellLines(names)) Else procEst = procEst + EstRowHeight(CellLines(descs))
                SetCell t, r, 0, CStr(k)
                SetCell t, r, 1, names
                SetCell t, r, 2, descs
            Next r
            SetCell t, n, 0, LabelOf(labels, "processNo", "No."), True
            SetCell t, n, 1, LabelOf(labels, "process", "Process"), True
            SetCell t, n, 2, LabelOf(labels, "processDescription", "Description"), True
            procTop = 0.054 + TableHeight(t, procEst)
        End If
    End If

    ' --- revisions: header on top, then B, C, ... ---
    Dim revs As Object, rv As Object
    Set revs = JsonChild(tb, "revisions")
    n = 0
    If Not revs Is Nothing Then n = revs.Count
    If n > 0 Then
        ' Anchor type 2 = top-right (swBOMConfigurationAnchor_TopRight).
        Set t = NewSheetTable(swModel, w - 0.01, h - 0.01, 2, n + 1, 4, "ePDM revisions")
        If Not t Is Nothing Then
            t.SetColumnWidth 0, 0.012, 0
            t.SetColumnWidth 1, 0.022, 0
            t.SetColumnWidth 2, 0.1, 0
            t.SetColumnWidth 3, 0.026, 0
            SetCell t, 0, 0, LabelOf(labels, "revisionLetter", "Rev."), True
            SetCell t, 0, 1, LabelOf(labels, "revisionDate", "Date"), True
            SetCell t, 0, 2, LabelOf(labels, "revisionDescription", "Change description"), True
            SetCell t, 0, 3, LabelOf(labels, "revisionBy", "By"), True
            For r = 1 To n
                Set rv = revs(r)
                SetCell t, r, 0, JsonGetString(rv, "revisionLabel", "")
                SetCell t, r, 1, Left(JsonGetString(rv, "at", ""), 10)
                SetCell t, r, 2, WrapForCell(JsonGetString(rv, "description", ""), 97, 2.6)
                SetCell t, r, 3, WrapForCell(JsonGetString(rv, "by", ""), 23, 2.6)
                revEst = revEst + EstRowHeight(CellLines(WrapForCell(JsonGetString(rv, "description", ""), 97, 2.6)))
            Next r
            firstTop = h - 0.01 - TableHeight(t, revEst + EstRowHeight(1)) - 0.005
        End If
    End If

    ' --- parts list of an assembly, on the processes table ---
    BuildPartsList swModel, tb, w, h, procTop, firstTop

    ' --- logo in the 17 mm square at the right end of the NAME row ---
    ' hasLogo is a JSON boolean; read it as one -- CStr(True) is "Prawda" on a Polish Windows.
    Dim company As Object, logoFile As String, pic As Object, hasLogo As Boolean
    Set company = JsonChild(tb, "company")
    If Not company Is Nothing Then
        If company.Exists("hasLogo") Then
            If Not IsNull(company.Item("hasLogo")) Then hasLogo = CBool(company.Item("hasLogo"))
        End If
    End If
    If hasLogo Then
        logoFile = DownloadLogo()
        If logoFile <> "" Then
            Set pic = swModel.SketchManager.InsertSketchPicture(logoFile)
            If pic Is Nothing Then
                LogLine "Logo: InsertSketchPicture failed (" & Err.Description & ")"
            Else
                pic.SetSize 0.014 / scl, 0.014 / scl, True
                pic.SetOrigin (w - 0.0255) / scl, 0.0275 / scl
                NameFeature pic.GetFeature, "ePDM logo"
                LogLine "Logo: inserted from " & logoFile
            End If
            Kill logoFile
        End If
    End If
    If Err.Number <> 0 Then LogLine "Sheet tables: error " & Err.Number & ": " & Err.Description
End Sub

Sub FillDrawingSheet(ByVal swModel As Object, ByVal itemId As String)
    On Error GoTo Failed
    If Not IsEasyPdmDrawing(swModel) Then
        LogLine "Title block: not an ePDM sheet -- left as it is."
        Exit Sub
    End If

    Dim tb As Object
    Set tb = ApiGet("/items/" & itemId & "/title-block")
    If tb Is Nothing Then Exit Sub

    Dim mgr As Object, labels As Object, who As Object, company As Object
    Set mgr = swModel.Extension.CustomPropertyManager("")
    Set labels = JsonChild(tb, "labels")

    SetDwgProp mgr, "pdm_label_drawn_by", LabelOf(labels, "drawnBy", "Drawn by")
    SetDwgProp mgr, "pdm_label_drawn_date", LabelOf(labels, "date", "Date")
    SetDwgProp mgr, "pdm_label_approved_by", LabelOf(labels, "approvedBy", "Approved by")
    SetDwgProp mgr, "pdm_label_approved_date", LabelOf(labels, "date", "Date")
    SetDwgProp mgr, "pdm_label_material", LabelOf(labels, "material", "Material")
    SetDwgProp mgr, "pdm_label_scale", LabelOf(labels, "scale", "Scale")
    SetDwgProp mgr, "pdm_label_sheet", LabelOf(labels, "sheet", "Sheet")
    SetDwgProp mgr, "pdm_label_mass", LabelOf(labels, "mass", "Mass")
    SetDwgProp mgr, "pdm_label_company", LabelOf(labels, "company", "Company")
    SetDwgProp mgr, "pdm_label_name", LabelOf(labels, "name", "Name")
    SetDwgProp mgr, "pdm_label_drawing_number", LabelOf(labels, "drawingNumber", "Drawing number")
    SetDwgProp mgr, "pdm_label_revision", LabelOf(labels, "revision", "Revision")
    SetDwgProp mgr, "pdm_label_format", LabelOf(labels, "format", "Format")

    ' Dates come as ISO timestamps; the first ten characters are the date.
    ' DRAWN BY stays empty: it is whoever sends the revision for review, and the server writes
    ' it into the PDF at that moment (DrawingStamp.cs). Filled in here it named whoever
    ' happened to export the drawing. Cleared, so a value from an older run does not linger.
    SetDwgProp mgr, "pdm_drawn_by", ""
    SetDwgProp mgr, "pdm_drawn_date", ""
    Set who = JsonChild(tb, "approvedBy")
    SetDwgProp mgr, "pdm_approved_by", JsonGetString(who, "name", "")
    SetDwgProp mgr, "pdm_approved_date", Left(JsonGetString(who, "at", ""), 10)

    SetDwgProp mgr, "pdm_material", JsonGetString(tb, "material", "")
    Dim mass As String
    mass = JsonGetString(tb, "mass", "")
    If mass <> "" Then mass = mass & " kg"
    SetDwgProp mgr, "pdm_mass", mass
    Set company = JsonChild(tb, "company")
    SetDwgProp mgr, "pdm_company", JsonGetString(company, "name", "")
    SetDwgProp mgr, "pdm_name", JsonGetString(tb, "name", "")
    SetDwgProp mgr, "pdm_drawing_number", JsonGetString(tb, "drawingNumber", "")
    SetDwgProp mgr, "pdm_revision", JsonGetString(tb, "revisionLabel", "")

    ' "EN: Cube - DE: Wuerfel" joined with a middle dot (ChrW, the source stays ASCII).
    Dim translations As Object, tr As Object, joined As String
    Set translations = JsonChild(tb, "nameTranslations")
    If Not translations Is Nothing Then
        For Each tr In translations
            If joined <> "" Then joined = joined & " " & ChrW(183) & " "
            joined = joined & JsonGetString(tr, "languageCode", "") & ": " & JsonGetString(tr, "name", "")
        Next tr
    End If
    SetDwgProp mgr, "pdm_name_translations", joined

    ' Balloons before the tables and the logo: InsertSketchPicture may leave the drawing in a
    ' state where a view's annotations cannot be selected, and the balloons are edited through
    ' the selection (an upload with them after the logo failed on every balloon).
    NumberBalloons swModel, tb
    BuildSheetTables swModel, tb
    swModel.ForceRebuild3 False
    LogLine "Title block: filled from ePDM for item " & itemId & "."
    Exit Sub

Failed:
    LogLine "Title block: could not fill it (" & Err.Number & "): " & Err.Description
End Sub

Sub UploadDrawingToItem(ByVal swModel As Object, ByVal filePath As String, ByVal item As Object, ByVal exportPdf As Boolean)
    Dim itemNumber As Long
    itemNumber = JsonGetLong(item, "itemNumber", 0)

    Dim itemType As String
    itemType = JsonGetString(item, "itemType", "")
    If itemType <> "part" And itemType <> "assembly" Then
        MsgBoxFront T("Dwg_NotPartOrAssembly"), vbExclamation, T("AppTitle")
        LogLine "Drawing upload: item #" & itemNumber & " is a '" & itemType & "', not part/assembly -- done."
        Exit Sub
    End If

    Dim itemId As String, name As String, revision As Long
    itemId = JsonGetString(item, "id", "")
    name = JsonGetString(item, "fileName", "")
    revision = JsonGetLong(item, "revisionNumber", 1)

    LogLine "Drawing upload: matched item #" & itemNumber & " (" & name & "), uploading as role=drawing."

    ' The title block first, so the saved .SLDDRW and its PDF carry it.
    FillDrawingSheet swModel, itemId

    On Error GoTo Failed
    Dim uploadOk As Boolean
    ' The remembered folder, else the drawing's own (none remembered, or only a relative one
    ' from an older macro -- see GetDownloadFolder), else ask.
    Dim dwgFolder As String
    dwgFolder = GetDownloadFolder()
    If dwgFolder = "" And InStrRev(filePath, "\") > 0 Then dwgFolder = Left(filePath, InStrRev(filePath, "\") - 1)
    If Not IsAbsoluteFolder(dwgFolder & "\") Then dwgFolder = AskTargetFolder(T("PromptTargetFolder"), T("TitleTargetFolder"))
    If dwgFolder = "" Then
        LogLine "Drawing upload: no target folder -- done."
        Exit Sub
    End If
    uploadOk = RenameAndUpload(swModel, filePath, itemId, itemNumber, name, revision, dwgFolder, "drawing")
    If uploadOk And exportPdf Then
        UploadPdfAttachment swModel, itemId, itemNumber, name, revision
    End If
    MsgBoxFront T("Dwg_UploadedPrefix") & itemNumber & T("Dwg_UploadedSuffix"), vbInformation, T("AppTitle")
    Exit Sub

Failed:
    LogLine "=== ERROR (" & Err.Number & "): " & Err.Description & " ==="
    If Err.Number = ERR_AUTH Then
        MsgBoxFront T("SessionExpiredPrompt") & vbCrLf & vbCrLf & T("RunLogPrefix") & LogFilePath(), vbExclamation, T("AppTitle")
        SetSessionToken ""
    Else
        MsgBoxFront T("ErrorPrefix") & Err.Description & vbCrLf & vbCrLf & T("RunLogPrefix") & LogFilePath(), vbCritical, T("AppTitle")
    End If
End Sub

' Exports swModel's visible geometry to a temporary .step file and uploads it as an
' attachment tagged role="step" (replacing any previous "step" attachment first) -- feeds
' the item's 2D/3D preview in the web app, same purpose as _upload_step_attachment in
' upload.py (FreeCAD). Deliberately swallows ALL errors (On Error Resume Next for the
' whole body): by the time this is called, the real upload (the .FCStd/.SLDPRT/.SLDASM
' file itself) has already succeeded, so a failed STEP export (e.g. no visible geometry --
' an empty assembly, a pure sketch) must not look like the whole operation failed.
'
' UNVERIFIED against a live SolidWorks install: the exact IModelDocExtension.SaveAs
' parameter count/meaning (SaveAsVersion/SaveAsOptions) below is written from documented
' SolidWorks API behavior, not tested here (no SolidWorks in this environment) -- confirm
' on the first real run and adjust SW_SAVE_AS_SILENT/argument order if SolidWorks reports
' a different signature.
Sub UploadStepAttachment(ByVal swModel As Object, ByVal itemId As String, ByVal itemNumber As Long, ByVal name As String, ByVal revision As Long)
    On Error Resume Next

    Dim tempPath As String
    tempPath = Environ$("TEMP") & "\ePDM_step_" & Format(Now, "yyyymmddhhnnss") & CStr(Int(Rnd * 100000)) & ".step"

    Dim saveErrors As Long, saveWarnings As Long
    Dim saveOk As Boolean
    saveOk = swModel.Extension.SaveAs(tempPath, 0, SW_SAVE_AS_SILENT, Nothing, saveErrors, saveWarnings)
    If Not saveOk Or Dir(tempPath) = "" Then
        LogLine "STEP export failed for item " & itemId & " (SaveAs errors=" & saveErrors & ", warnings=" & saveWarnings & ")."
        Exit Sub
    End If

    ' Uploaded under the SAME "number (name).REVISION.ext" convention as RenameAndUpload's
    ' local Save As, so the STEP attachment shown/downloaded from the web app is immediately
    ' recognizable instead of a meaningless temp filename. "One file per role" (a new STEP
    ' replaces any previous one, physically deleted from disk too) is enforced server-side
    ' now (see ReplaceExistingRoleAttachmentAsync in AttachmentEndpoints.cs) -- no need to
    ' fetch/delete the old one from here anymore.
    Dim stepDisplayName As String
    stepDisplayName = RecordNameFor(itemId, itemNumber, name) & "." & RevisionLabelFor(itemId, revision) & ".step"

    ApiUploadFile "/items/" & itemId & "/attachments", tempPath, stepDisplayName, "role", "step"
    LogLine "Uploaded STEP attachment for item " & itemId & " as """ & stepDisplayName & """ (from " & tempPath & ")."

    Kill tempPath

    ' Zrzut modelu idzie RAZEM ze STEP-em i tylko z nim: to on jest podgladem tego modelu w
    ' aplikacji, a bez STEP-a nie mialby czego przedstawiac. Usuniecie STEP-a kasuje go po
    ' stronie serwera (zob. MapDelete w AttachmentEndpoints.cs), wiec nie zostaja sieroty.
    UploadModelImageAttachment swModel, itemId, itemNumber, name, revision

    On Error GoTo 0
End Sub

' Zapisuje widok modelu do PNG i wysyla go jako zalacznik role="image" -- to JEST podglad
' modelu pokazywany w aplikacji. Wczesniej aplikacja renderowala w przegladarce sam plik STEP
' (occt-import-js + three.js), zeby otrzymac NIERUCHOMY obraz: bez obracania, jedno
' renderer.render(). Cena byla placona przy KAZDYM otwarciu elementu, u kazdego uzytkownika --
' pobranie bryly, teselacja przez OpenCascade w WebAssembly i liczenie krawedzi dla kazdej
' bryly. Tutaj robi sie to RAZ, na maszynie, ktora i tak ma model otwarty i policzony.
'
' Tak samo tolerancyjne na bledy jak UploadStepAttachment/UploadPdfAttachment: wlasciwy plik
' jest juz dawno wyslany, wiec nieudany zrzut (np. dokument bez widocznej geometrii) nie moze
' wygladac jak niepowodzenie calej operacji.
'
' UNVERIFIED against a live SolidWorks install -- confirm on the first real run:
'   - ShowNamedView2 "*Isometric" ustawia widok izometryczny; nazwa widoku jest zalezna od
'     wersji jezykowej SolidWorksa, wiec blad jest tu polykany i zrzut powstaje z biezacego
'     widoku zamiast z izometrycznego -- gorszy kadr, ale nadal uzyteczny obraz.
'   - IModelDocExtension.SaveAs do pliku .png: rozdzielczosc bierze sie z ustawien
'     SolidWorksa (Narzedzia -> Opcje -> Eksport -> PNG), domyslnie z rozmiaru okna.
Sub UploadModelImageAttachment(ByVal swModel As Object, ByVal itemId As String, ByVal itemNumber As Long, ByVal name As String, ByVal revision As Long)
    On Error Resume Next

    ' Dokument MUSI byc aktywny, zanim zrobimy zrzut. SaveAs do obrazu zapisuje AKTYWNE okno
    ' graficzne, a NIE dokument, na ktorym wywolano metode -- przy wysylce zlozenia aktywne
    ' jest zlozenie, wiec kazdy komponent dostawal obraz zlozenia zamiast wlasnego (zgloszone
    ' z praktyki). Poprzednio aktywny dokument przywracamy nizej, zeby makro nie zostawilo
    ' uzytkownika w innym oknie niz to, w ktorym pracowal.
    '
    ' UNVERIFIED: dokladna sygnatura ActivateDoc2(nazwa, silent, errors) -- potwierdzic przy
    ' pierwszym uruchomieniu. Nieudana aktywacja psuje tylko kadr zrzutu, nic wiecej.
    Dim prevActiveTitle As String
    prevActiveTitle = ""
    If Not swApp.ActiveDoc Is Nothing Then prevActiveTitle = swApp.ActiveDoc.GetTitle()
    Dim thisTitle As String
    thisTitle = swModel.GetTitle()
    Dim activateErrors As Long
    If thisTitle <> "" And thisTitle <> prevActiveTitle Then
        swApp.ActivateDoc2 thisTitle, True, activateErrors
        Err.Clear
    End If

    ' Ustawiony kadr: izometria i dopasowanie do okna. Bez tego zrzut pokazalby to, na czym
    ' akurat stal uzytkownik -- zblizenie na fragment albo widok z boku.
    swModel.ShowNamedView2 "*Isometric", -1
    swModel.ViewZoomtofit2

    ' Jednolite, ciemne tlo na czas zrzutu. To sa USTAWIENIA SYSTEMOWE SolidWorksa, nie wlasciwosci
    ' dokumentu -- zostalyby wlaczone po zamknieciu programu, wiec zapamietujemy poprzednie
    ' wartosci i przywracamy je NATYCHMIAST po zapisie pliku, jeszcze przed wysylka (ta moze
    ' trwac i moze sie wywrocic, a uzytkownik ma w tym czasie pracowac na swoim tle).
    ' Tryb tla MUSI isc pierwszy: dopoki stoi na scenie dokumentu, kolory ponizej nie maja
    ' zadnego znaczenia. Kolory gradientu ustawiamy mimo wymuszenia trybu 'jednolite' -- sa
    ' tanie, a chronia przed sytuacja, w ktorej zapis trybu sie nie powiedzie.
    Dim bgPref(0 To 3) As Long
    Dim bgWant(0 To 3) As Long
    Dim bgPrev(0 To 3) As Long
    Dim bgChanged(0 To 3) As Boolean
    bgPref(0) = SW_SYSPREF_BACKGROUND_APPEARANCE:  bgWant(0) = SW_BACKGROUND_APPEARANCE_PLAIN
    bgPref(1) = SW_SYSCOLOR_VIEWPORT_BACKGROUND:   bgWant(1) = SW_SCREENSHOT_BACKGROUND
    bgPref(2) = SW_SYSCOLOR_TOP_GRADIENT:          bgWant(2) = SW_SCREENSHOT_BACKGROUND
    bgPref(3) = SW_SYSCOLOR_BOTTOM_GRADIENT:       bgWant(3) = SW_SCREENSHOT_BACKGROUND

    Dim bgIndex As Long
    For bgIndex = 0 To 3
        bgChanged(bgIndex) = False
        Err.Clear
        bgPrev(bgIndex) = swApp.GetUserPreferenceIntegerValue(bgPref(bgIndex))
        If Err.Number = 0 Then
            swApp.SetUserPreferenceIntegerValue bgPref(bgIndex), bgWant(bgIndex)
            bgChanged(bgIndex) = (Err.Number = 0)
        End If
        Err.Clear
    Next bgIndex

    swModel.GraphicsRedraw2

    Dim tempPath As String
    tempPath = Environ$("TEMP") & "\ePDM_img_" & Format(Now, "yyyymmddhhnnss") & CStr(Int(Rnd * 100000)) & ".png"

    Dim saveErrors As Long, saveWarnings As Long
    Dim saveOk As Boolean
    saveOk = swModel.Extension.SaveAs(tempPath, 0, SW_SAVE_AS_SILENT, Nothing, saveErrors, saveWarnings)

    ' Przywrocenie tla PRZED jakimkolwiek wyjsciem z procedury -- takze tym ponizej, gdy
    ' eksport sie nie powiodl. Inaczej nieudany zrzut zostawialby uzytkownika z czarnym tlem.
    For bgIndex = 0 To 3
        If bgChanged(bgIndex) Then swApp.SetUserPreferenceIntegerValue bgPref(bgIndex), bgPrev(bgIndex)
    Next bgIndex
    Err.Clear
    swModel.GraphicsRedraw2

    ' Wracamy do dokumentu aktywnego przed zrzutem -- razem z kolorami tla i z tego samego
    ' powodu: makro nie ma zostawiac po sobie zmienionego stanu CAD-a.
    If prevActiveTitle <> "" And prevActiveTitle <> thisTitle Then
        swApp.ActivateDoc2 prevActiveTitle, True, activateErrors
        Err.Clear
    End If

    If Not saveOk Or Dir(tempPath) = "" Then
        LogLine "Model image export failed for item " & itemId & " (SaveAs errors=" & saveErrors & ", warnings=" & saveWarnings & ")."
        Exit Sub
    End If

    ' Ta sama konwencja nazwy co STEP/PDF -- "numer (nazwa).REWIZJA.png".
    Dim imageDisplayName As String
    imageDisplayName = RecordNameFor(itemId, itemNumber, name) & "." & RevisionLabelFor(itemId, revision) & ".png"

    ApiUploadFile "/items/" & itemId & "/attachments", tempPath, imageDisplayName, "role", "image"
    LogLine "Uploaded model image for item " & itemId & " as """ & imageDisplayName & """ (from " & tempPath & ")."

    Kill tempPath
    On Error GoTo 0
End Sub

' Same idea as UploadStepAttachment, but exports to PDF instead of STEP and tags the
' attachment role="pdf" -- an independent opt-in choice from the browser ticket form (see
' file header/main()), NOT tied to whether STEP export was also requested. SolidWorks
' supports "Save As PDF" directly from a Part/Assembly document (renders the current view),
' not just from a Drawing -- same tolerant, error-swallowing style as UploadStepAttachment:
' a failed PDF export must not look like the whole upload failed.
'
' UNVERIFIED against a live SolidWorks install, same caveat as UploadStepAttachment above --
' confirm on the first real run.
' "easypdm-A3" / "-A2" / "-A1" when the current sheet is an ePDM sheet of that size, else "".
' The server stamps the approval only into a PDF marked this way, at the title block position
' the layout implies -- so a sheet of another size, or someone else's format, is not marked.
Function EasyPdmSheetLayout(ByVal swModel As Object) As String
    On Error Resume Next
    EasyPdmSheetLayout = ""
    If Not IsEasyPdmDrawing(swModel) Then Exit Function
    Dim sheet As Object, w As Double, h As Double
    Set sheet = swModel.GetCurrentSheet
    If sheet Is Nothing Then Exit Function
    sheet.GetSize w, h
    w = w * 1000
    h = h * 1000
    If Abs(w - 420) <= 3 And Abs(h - 297) <= 3 Then EasyPdmSheetLayout = "easypdm-A3"
    If Abs(w - 594) <= 3 And Abs(h - 420) <= 3 Then EasyPdmSheetLayout = "easypdm-A2"
    If Abs(w - 841) <= 3 And Abs(h - 594) <= 3 Then EasyPdmSheetLayout = "easypdm-A1"
End Function

Sub UploadPdfAttachment(ByVal swModel As Object, ByVal itemId As String, ByVal itemNumber As Long, ByVal name As String, ByVal revision As Long)
    ' The item's "pdf" slot is its DRAWING. A part or assembly saved as PDF is only a picture
    ' of the 3D view, and uploading it replaced the real drawing PDF (reported from practice),
    ' so a PDF is exported only from a drawing document -- whatever asked for it.
    If swModel.GetType <> SW_DOC_DRAWING Then
        LogLine "PDF skipped for item " & itemId & ": a PDF is exported only from a drawing."
        Exit Sub
    End If
    On Error Resume Next

    Dim tempPath As String
    tempPath = Environ$("TEMP") & "\ePDM_pdf_" & Format(Now, "yyyymmddhhnnss") & CStr(Int(Rnd * 100000)) & ".pdf"

    Dim saveErrors As Long, saveWarnings As Long
    Dim saveOk As Boolean
    saveOk = swModel.Extension.SaveAs(tempPath, 0, SW_SAVE_AS_SILENT, Nothing, saveErrors, saveWarnings)
    If Not saveOk Or Dir(tempPath) = "" Then
        LogLine "PDF export failed for item " & itemId & " (SaveAs errors=" & saveErrors & ", warnings=" & saveWarnings & ")."
        Exit Sub
    End If

    ' Same "number (name).REVISION.pdf" naming convention as the STEP attachment -- see
    ' UploadStepAttachment's comment for why, and ReplaceExistingRoleAttachmentAsync for
    ' why no manual pre-delete of the previous "pdf" attachment is needed here.
    Dim pdfDisplayName As String
    pdfDisplayName = RecordNameFor(itemId, itemNumber, name) & "." & RevisionLabelFor(itemId, revision) & ".pdf"

    ' On an ePDM sheet the PDF is marked with its layout, so the server can write
    ' "approved by" and the date into it when the item is released (DrawingStamp.cs).
    Dim layout As String
    layout = EasyPdmSheetLayout(swModel)
    If layout <> "" Then
        ApiUploadFile "/items/" & itemId & "/attachments", tempPath, pdfDisplayName, "role", "pdf", "sheetLayout", layout
    Else
        ApiUploadFile "/items/" & itemId & "/attachments", tempPath, pdfDisplayName, "role", "pdf"
    End If
    LogLine "Uploaded PDF attachment for item " & itemId & " as """ & pdfDisplayName & """ (from " & tempPath & ", sheet layout """ & layout & """)."

    Kill tempPath
    On Error GoTo 0
End Sub


' ============================================================================
' PDM core: new item / attach to an existing item (with revision handling).
' ============================================================================

' Attaches the current document as the current file of an ALREADY EXISTING Part/Assembly --
' without creating a new record. If the item's status is "wydany" (released -- PDM does not
' allow attaching files in that status), asks for consent to create a new revision plus an
' optional comment -- the exact same mechanism as in the web app (PATCH /items/{id}/status
' bumps the revision number). Returns Nothing if the user declined the new revision.
Function PushToExistingItem(ByVal swModel As Object, ByVal itemId As String, ByVal filePath As String, ByVal targetFolder As String) As Object
    Dim item As Object
    Set item = ApiGet("/items/" & itemId)

    Dim revision As Long
    revision = JsonGetLong(item, "revisionNumber", 1)
    If revision = 0 Then revision = 1
    ' Server sends "revisionLabel" pre-computed alongside "revisionNumber" (see
    ' RevisionLabeling.cs) -- carried through resultInfo below so the final success message
    ' doesn't need to recompute it locally. Left "" here (falls back to local RevisionLabel()
    ' at the point of use) whenever the exact revision this function ends up returning has no
    ' matching server-sent label (e.g. the "revision = revision + 1" guess below, when the
    ' PATCH response didn't include revisionNumber).
    Dim revisionLabelStr As String
    revisionLabelStr = JsonGetString(item, "revisionLabel", "")
    Dim currentStatus As String
    currentStatus = JsonGetString(item, "status", "")
    Dim itemNumber As Long
    itemNumber = JsonGetLong(item, "itemNumber", 0)
    Dim fileName As String
    fileName = JsonGetString(item, "fileName", "")
    LogLine "Attaching to existing item #" & itemNumber & " (id " & itemId & "), status """ & currentStatus & """, current revision " & revision

    ' Server sends "isLocked" pre-computed alongside "status" (see ItemEndpoints.IsLocked,
    ' the same rule the backend itself enforces) -- prefer it over re-deriving the "which
    ' statuses block attaching" rule from the raw string locally, falls back to the local
    ' comparison only against an older server that doesn't send the field yet. "wydany" gets
    ' its own branch below regardless (it is locked too, but offers a revision bump instead
    ' of a hard block).
    Dim locked As Boolean
    If item.Exists("isLocked") And Not IsNull(item.Item("isLocked")) Then
        locked = CBool(item.Item("isLocked"))
    Else
        locked = (currentStatus <> "" And currentStatus <> "w_pracy")
    End If

    Dim statusChanged As Boolean
    statusChanged = False

    If currentStatus = "wydany" Then
        Dim proceed As VbMsgBoxResult
        proceed = MsgBoxFront(T("ItemStatusReleasedPrefix") & itemNumber & T("ItemStatusReleasedSuffix"), vbYesNo + vbQuestion, T("TitleNewRevision"))
        If proceed <> vbYes Then
            Set PushToExistingItem = Nothing
            Exit Function
        End If

        Dim comment As String
        comment = InputBox(T("PromptRevisionComment"), T("TitleNewRevision"))

        ' ePDM-uk: phase of the new revision (R / Y / G) -- sent with the same status change,
        ' the server starts the counter again at 1 when the phase changes (R3 -> G1).
        Dim newPhase As String
        Dim itemKind As String
        itemKind = ""
        On Error Resume Next
        itemKind = JsonGetString(item.Item("properties"), "rodzaj", "")
        Err.Clear
        On Error GoTo 0
        newPhase = AskRevisionPhase(JsonGetString(item, "revisionPhase", ""), itemKind)

        Dim statusBody As String
        If Trim(comment) <> "" Then
            statusBody = "{""status"":""w_pracy"",""comment"":" & JsonStr(comment)
        Else
            statusBody = "{""status"":""w_pracy"",""comment"":null"
        End If
        If newPhase <> "" Then statusBody = statusBody & ",""phase"":" & JsonStr(newPhase)
        statusBody = statusBody & "}"

        Dim statusResult As Object
        Set statusResult = ApiPatchJson("/items/" & itemId & "/status", statusBody)
        Dim newRevision As Long
        newRevision = JsonGetLong(statusResult, "revisionNumber", 0)
        If newRevision > 0 Then
            revision = newRevision
            revisionLabelStr = JsonGetString(statusResult, "revisionLabel", "")
        Else
            revision = revision + 1
            revisionLabelStr = "" ' no server-sent label matches this guessed value
        End If
        statusChanged = True
    ElseIf locked Then
        ' Any status other than "w_pracy" (in progress) blocks attaching files on the
        ' backend -- the only other real state here is "sprawdzany" (under review),
        ' since "wydany" has its own branch above. Unlike "wydany" (where going back to
        ' "w_pracy" is a deliberate, wanted "new revision" action), "sprawdzany" means
        ' someone is actively reviewing this item -- silently reverting to "w_pracy" and
        ' uploading a new file would silently blow away a review in progress, without
        ' asking anyone. Hard-block instead, with a message -- the previous behavior
        ' (silent PATCH + upload) was a bug.
        MsgBoxFront T("UploadBlockedReviewPrefix") & itemNumber & T("UploadBlockedReviewSuffix"), vbExclamation, T("TitleUploadBlocked")
        Set PushToExistingItem = Nothing
        Exit Function
    End If

    Dim uploadErrNum As Long, uploadErrDesc As String
    On Error Resume Next
    Err.Clear
    RenameAndUpload swModel, filePath, itemId, itemNumber, fileName, revision, targetFolder
    uploadErrNum = Err.Number
    uploadErrDesc = Err.Description
    On Error GoTo 0

    If uploadErrNum <> 0 Then
        If statusChanged Then
            ' Status/revision were already bumped on the server (they had to be, for
            ' attaching a file to be allowed at all) -- since the file copy/registration
            ' itself failed, the PDM item is now in an inconsistent state: new
            ' revision/status in the database, but still the file of the previous
            ' revision. Rolling back is NOT safely possible here -- the backend does not
            ' allow a direct "w_pracy" -> "wydany" transition -- so instead of a silent/
            ' confusing rollback attempt, we state loudly exactly what happened.
            Err.Raise ERR_API, "ePDM", _
                T("ItemAlreadyChangedPart1") & itemNumber & T("ItemAlreadyChangedPart2") & _
                revision & T("ItemAlreadyChangedPart3") & _
                uploadErrDesc & vbCrLf & vbCrLf & _
                T("ItemAlreadyChangedPart4")
        Else
            Err.Raise ERR_API, "ePDM", uploadErrDesc
        End If
    End If

    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result.Add "itemId", itemId
    result.Add "itemNumber", itemNumber
    result.Add "name", fileName
    result.Add "revision", revision
    If revisionLabelStr = "" Then revisionLabelStr = RevisionLabelFor(itemId, revision)
    result.Add "revisionLabel", revisionLabelStr
    Set PushToExistingItem = result
End Function

' Looks up a Part/Assembly by the number visible to the user (e.g. in the name
' "67 (Name)") -- NOT by GUID, which a regular user never sees anywhere. Searches the
' WHOLE database, not just the current project -- a component can be used across multiple
' projects.
' ============================================================================
' Assembly tree auto-detection -- walks an Assembly's components (IAssemblyDoc, native SW
' structure, no equivalent of FreeCAD's "App::Link vs native geometry" distinction needed:
' every SolidWorks assembly is inherently built from separate component documents) and
' offers to send any component not yet linked to a PDM item, leaves-first, exactly like
' ePDM-FreeCAD-Addon/freecad/ePDM/upload.py's discover_component_tree/process_assembly_tree --
' each new component gets the SAME browser ticket flow as the top-level document (one tab
' at a time, never several at once -- see file header and ProcessAssemblyTree below).
' Confirmed working on a live SolidWorks 2026 install (late-bound GetComponents/
' GetModelDoc2/Name2 all resolve fine without a type library reference, as expected).
'
' Declining to send new components (MsgBox "No") does NOT skip the tree entirely -- see
' "sendNewComponents" below: components ALREADY linked to PDM still get attached into the
' BOM structure (no upload needed, nothing about them changed); only not-yet-linked ones
' are skipped, and any relation involving one of those (as parent or child) is skipped too.
' ============================================================================

' Recursively visits DIRECT children of parentModel (if it is itself an Assembly), THEN
' recurses into any child that is itself an Assembly, appending to "order" only AFTER
' recursing -- this is what makes "order" come out leaves-first. "qty" for an edge is the
' number of sibling instances of the SAME referenced file directly under THIS parent
' (SolidWorks allows the same part to appear multiple times in one assembly, e.g. 4
' identical bolts) -- mirrors FreeCAD's ElementCount aggregation. Suppressed/unresolved/
' virtual (no file) components are skipped: GetModelDoc2() returning Nothing or an empty
' GetPathName() is used as the "cannot inspect, skip it" signal rather than hardcoding a
' swComponentSuppressionState_e enum value that cannot be verified without SolidWorks.
Private Sub VisitAssemblyComponents(ByVal parentModel As Object, ByVal parentPath As String, ByRef order As Collection, ByRef models As Object, ByRef edges As Collection, ByRef visited As Object, ByRef unsavedComponentNames As Collection)
    If parentModel Is Nothing Then Exit Sub
    If parentModel.GetType() <> SW_DOC_ASSEMBLY Then Exit Sub

    Dim comps As Variant
    comps = parentModel.GetComponents(True) ' top-level components of THIS assembly only

    ' Diagnostic -- GetComponents(True) returning Empty/nothing usable is exactly what makes
    ' the whole tree walk silently look like "no components at all" further up (no popup, no
    ' further log lines), which is otherwise indistinguishable from a genuinely empty
    ' assembly. Logged unconditionally (not just on failure) so a real run always shows what
    ' SolidWorks actually reported here.
    If IsEmpty(comps) Then
        LogLine "VisitAssemblyComponents: GetComponents(True) on """ & parentPath & """ returned Empty (no top-level components)."
    Else
        LogLine "VisitAssemblyComponents: GetComponents(True) on """ & parentPath & """ returned " & (UBound(comps) - LBound(comps) + 1) & " component(s)."
    End If

    ' Group by referenced file path first, so a part used several times under the same
    ' parent becomes ONE edge with qty>1 instead of several qty=1 edges.
    Dim qtyByPath As Object
    Set qtyByPath = CreateObject("Scripting.Dictionary")
    Dim modelByPath As Object
    Set modelByPath = CreateObject("Scripting.Dictionary")

    Dim i As Long
    If Not IsEmpty(comps) Then
        For i = LBound(comps) To UBound(comps)
            Dim comp As Object
            Set comp = comps(i)
            If comp Is Nothing Then
                LogLine "Skipping Nothing entry at index " & i & " in GetComponents(True) result."
                GoTo NextComp
            End If

            Dim childModel As Object
            Set childModel = comp.GetModelDoc2()
            If childModel Is Nothing Then
                ' Raw suppression state (swComponentSuppressionState_e) logged as a plain
                ' number -- deliberately not decoded/hardcoded here (cannot be verified
                ' without a live SolidWorks session), but the number itself tells us
                ' immediately whether this is suppression, lightweight, or something else.
                Dim suppErrNum As Long, suppErrDesc As String, suppState As Long
                On Error Resume Next
                Err.Clear
                suppState = comp.GetSuppression2()
                suppErrNum = Err.Number
                suppErrDesc = Err.Description
                On Error GoTo 0
                If suppErrNum <> 0 Then
                    LogLine "Skipping component with no resolvable document: " & comp.Name2 & " (GetSuppression2 failed: " & suppErrDesc & ")"
                Else
                    LogLine "Skipping component with no resolvable document: " & comp.Name2 & " (GetSuppression2 = " & suppState & ")"
                End If
                GoTo NextComp
            End If

            Dim childPath As String
            childPath = childModel.GetPathName()
            If childPath = "" Then
                LogLine "Skipping component with no file on disk (virtual/embedded): " & comp.Name2
                unsavedComponentNames.Add comp.Name2
                GoTo NextComp
            End If

            If qtyByPath.Exists(childPath) Then
                qtyByPath(childPath) = qtyByPath(childPath) + 1
            Else
                qtyByPath.Add childPath, 1
                Set modelByPath(childPath) = childModel
            End If
NextComp:
        Next i
    End If

    Dim pathKey As Variant
    For Each pathKey In qtyByPath.Keys
        Dim childModel2 As Object
        Set childModel2 = modelByPath(pathKey)

        If Not visited.Exists(pathKey) Then
            visited.Add pathKey, True
            VisitAssemblyComponents childModel2, CStr(pathKey), order, models, edges, visited, unsavedComponentNames
            If Not models.Exists(pathKey) Then
                Set models(pathKey) = childModel2
                order.Add pathKey
            End If
        End If

        Dim edge As Object
        Set edge = CreateObject("Scripting.Dictionary")
        edge.Add "parent", parentPath
        edge.Add "child", pathKey
        edge.Add "qty", qtyByPath(pathKey)
        edges.Add edge
    Next pathKey
End Sub

' Returns a Dictionary with "order" (Collection of file paths, leaves-first, EXCLUDING
' topModel itself), "models" (Dictionary path->ModelDoc2) and "edges" (Collection of
' Dictionary{parent,child,qty} for every parent-child pair in the tree, INCLUDING edges
' where the parent is topModel -- the caller attaches those separately once topModel has
' its own item id, see ProcessAssemblyTree/main()). Mirrors discover_component_tree.
Function DiscoverComponentTree(ByVal topModel As Object) As Object
    Dim order As New Collection
    Dim models As Object
    Set models = CreateObject("Scripting.Dictionary")
    Dim edges As New Collection
    Dim visited As Object
    Set visited = CreateObject("Scripting.Dictionary")
    Dim unsavedComponentNames As New Collection

    Dim topPath As String
    topPath = topModel.GetPathName()
    visited.Add topPath, True
    VisitAssemblyComponents topModel, topPath, order, models, edges, visited, unsavedComponentNames

    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result.Add "order", order
    result.Add "models", models
    result.Add "edges", edges
    result.Add "unsavedComponentNames", unsavedComponentNames
    Set DiscoverComponentTree = result
End Function

' If topModel is an Assembly, discovers its component tree and (on user consent) sends
' every component NOT yet linked to a PDM item (leaves-first), wiring up parent-child
' relations as it goes -- mirrors process_assembly_tree. Newly created components are
' ALSO linked via Custom Properties on their OWN document (SetLinkedItem), so re-running
' the macro on one of them later (standalone or inside another assembly) recognizes it as
' already done -- an improvement FreeCAD cannot make (it has no equally reliable local
' link), made possible here because GetLinkedItemId/SetLinkedItem already exist for the
' top-level document.
'
' Returns True if the user cancelled (edgesForTop may be partially filled from components
' created before the cancellation -- like the rest of this macro, already-created PDM
' items are NOT rolled back). "edgesForTop" collects (childItemId, qty) pairs where the
' parent is topModel ITSELF, for the caller to attach once topModel has its own item id.
' "lockedComponents" collects one formatted line per already-linked component whose status
' is "sprawdzany"/"wydany" -- see the summary-building loop below for why.
Function StatusLabel(ByVal status As String) As String
    Select Case status
        Case "sprawdzany": StatusLabel = T("StatusLabelSprawdzany")
        Case "wydany": StatusLabel = T("StatusLabelWydany")
        Case Else: StatusLabel = status
    End Select
End Function

' Detects children of "parentItemId" that exist in PDM but are no longer among
' "localChildIds" (a Scripting.Dictionary used as a set, keyed by item id -- children
' just discovered in the local assembly/component structure) -- removed from the tree
' since the last upload. The macro only ever ADDED relations before this; a component
' deleted from the assembly in SolidWorks and re-uploaded left the stale relation in PDM
' untouched, a real bug found and fixed in practice. Asks natively for confirmation before
' removing anything (the relation may have been added manually in the web app for an
' unrelated reason) -- declining, or a failed fetch of the current children, removes
' nothing. Each successful removal also unassigns the removed child from ANY project
' (PATCH .../project {projectId:null}) instead of dumping it into the current project's
' root -- the item stays fully visible and findable via the global search ("Cala baza"),
' it just stops cluttering the structure of a project it no longer has anything to do
' with. The exact same mechanism as the web application's own "Remove from structure".
Sub SyncStaleChildren(ByVal parentItemId As String, ByVal localChildIds As Object)
    Dim rows As Object
    On Error Resume Next
    Err.Clear
    Set rows = ApiGet("/items/" & parentItemId & "/children")
    On Error GoTo 0
    If rows Is Nothing Then Exit Sub

    Dim staleList As New Collection
    Dim row As Variant
    For Each row In rows
        If row.Exists("item") Then
            Dim childItem As Object
            Set childItem = row("item")
            Dim childId As String
            childId = JsonGetString(childItem, "id", "")
            If childId <> "" Then
                If Not localChildIds.Exists(childId) Then
                    staleList.Add childItem
                End If
            End If
        End If
    Next row

    If staleList.Count = 0 Then Exit Sub

    Dim lines As String
    Dim c As Variant
    For Each c In staleList
        lines = lines & "- " & JsonGetLong(c, "itemNumber", 0) & "(" & JsonGetString(c, "fileName", "") & ")" & vbCrLf
    Next c

    Dim choice As VbMsgBoxResult
    choice = MsgBoxFront(T("StaleChildrenConfirmPrefix") & staleList.Count & T("StaleChildrenConfirmSuffix") & vbCrLf & vbCrLf & lines, _
                     vbYesNo + vbQuestion, T("AppTitle"))
    If choice <> vbYes Then Exit Sub

    For Each c In staleList
        Dim cid As String
        cid = JsonGetString(c, "id", "")
        On Error Resume Next
        ApiDeleteRequest "/items/" & parentItemId & "/children/" & cid
        ApiPatchJson "/items/" & cid & "/project", "{""projectId"":null}"
        On Error GoTo 0
    Next c
End Sub

' Lista do okna "Wykryto zlozenie" ulozona w drzewo z wcieciami: zlozenie glowne, pod nim
' jego czesci i podzlozenia, pod podzlozeniem jego czesci -- o poziom glebiej kazde. Ta sama
' zasada co w panelu postepu w przegladarce (ProgressTree.cs) i w makrze FreeCAD: dzieci w
' kolejnosci z drzewa CAD, a czesc uzyta w kilku zlozeniach stoi pod KAZDYM z nich (choc
' wysylana jest raz). Plik nie moze byc wlasnym przodkiem -- to chroni przed cyklem.
' Komponent, do ktorego nie prowadzi zadna relacja, trafia na koniec na pierwszy poziom,
' zeby nic nie zginelo z listy. lineByPath: sciezka -> nazwa pliku z dopiskiem
' "JUZ w PDM jako ...".
Function TreeSummaryText(ByVal topPath As String, ByVal order As Collection, ByVal edges As Collection, ByVal lineByPath As Object) As String
    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    Dim ancestors As Object
    Set ancestors = CreateObject("Scripting.Dictionary")
    Dim acc As String
    acc = "- " & Mid(topPath, InStrRev(topPath, "\") + 1) & vbCrLf
    seen(topPath) = True
    ancestors(topPath) = True
    AppendTreeSummaryChildren topPath, 1, edges, lineByPath, seen, ancestors, acc
    Dim p As Variant
    For Each p In order
        If Not seen.Exists(CStr(p)) Then
            seen(CStr(p)) = True
            acc = acc & "    - " & lineByPath(CStr(p)) & vbCrLf
        End If
    Next p
    TreeSummaryText = acc
End Function

Private Sub AppendTreeSummaryChildren(ByVal parentPath As String, ByVal depth As Long, ByVal edges As Collection, _
                                      ByVal lineByPath As Object, ByVal seen As Object, ByVal ancestors As Object, ByRef acc As String)
    Dim e As Variant
    For Each e In edges
        If CStr(e("parent")) = parentPath Then
            Dim childPath As String
            childPath = CStr(e("child"))
            If Not ancestors.Exists(childPath) Then
                seen(childPath) = True
                Dim entryText As String
                If lineByPath.Exists(childPath) Then
                    entryText = lineByPath(childPath)
                Else
                    entryText = Mid(childPath, InStrRev(childPath, "\") + 1)
                End If
                If CLng(e("qty")) > 1 Then entryText = entryText & " x" & CLng(e("qty"))
                acc = acc & String(depth * 4, " ") & "- " & entryText & vbCrLf
                ancestors(childPath) = True
                AppendTreeSummaryChildren childPath, depth + 1, edges, lineByPath, seen, ancestors, acc
                ancestors.Remove childPath
            End If
        End If
    Next e
End Sub

Function ProcessAssemblyTree(ByVal topModel As Object, ByRef edgesForTop As Collection, ByVal targetFolder As String, ByRef lockedComponents As Collection) As Boolean
    ProcessAssemblyTree = False
    If topModel.GetType() <> SW_DOC_ASSEMBLY Then Exit Function

    ' Force full resolution of any Lightweight components BEFORE walking the tree --
    ' IComponent2.GetModelDoc2() returns Nothing for a component that is still Lightweight
    ' (a SolidWorks performance optimization: only partial data loaded, unrelated to whether
    ' it LOOKS fully displayed in the graphics area), which otherwise makes every lightweight
    ' part silently indistinguishable from "no components at all" -- confirmed in practice
    ' (GetComponents(True) found 2 components, GetModelDoc2() returned Nothing for both).
    ' ResolveAllLightWeightComponents is an IAssemblyDoc method -- called directly on
    ' topModel (same as GetComponents below), NOT via .Extension (ModelDocExtension does not
    ' have this method; a first attempt through .Extension silently failed, see log below).
    ' Recursive: resolves the whole tree, not just this assembly's direct children.
    Dim resolveErrNum As Long, resolveErrDesc As String
    Dim resolvedOk As Boolean
    On Error Resume Next
    Err.Clear
    resolvedOk = topModel.ResolveAllLightWeightComponents(True)
    resolveErrNum = Err.Number
    resolveErrDesc = Err.Description
    On Error GoTo 0
    If resolveErrNum <> 0 Then
        LogLine "ResolveAllLightWeightComponents failed (" & resolveErrNum & "): " & resolveErrDesc
    Else
        LogLine "ResolveAllLightWeightComponents returned " & resolvedOk
    End If

    Dim tree As Object
    Set tree = DiscoverComponentTree(topModel)

    ' Components with no file on disk yet (virtual/embedded, never individually saved) are
    ' silently excluded from "order" by VisitAssemblyComponents -- surfaced here as one
    ' explicit warning instead, so the user knows some of what they see in the SolidWorks
    ' tree won't show up in ePDM, rather than wondering why the BOM looks incomplete.
    Dim unsavedComponentNames As Collection
    Set unsavedComponentNames = tree("unsavedComponentNames")
    If unsavedComponentNames.Count > 0 Then
        Dim unsavedList As String
        Dim unsavedName As Variant
        For Each unsavedName In unsavedComponentNames
            unsavedList = unsavedList & "- " & unsavedName & vbCrLf
        Next unsavedName
        MsgBoxFront T("UnsavedComponentsWarningPrefix") & unsavedComponentNames.Count & T("UnsavedComponentsWarningSuffix") & vbCrLf & vbCrLf & unsavedList, _
               vbExclamation, T("AppTitle")
        LogLine "ProcessAssemblyTree: " & unsavedComponentNames.Count & " component(s) skipped (no file on disk)."
    End If

    Dim order As Collection
    Set order = tree("order")
    LogLine "ProcessAssemblyTree: discovered " & order.Count & " component(s) in the tree (excluding the top-level document itself)."
    If order.Count = 0 Then Exit Function

    Dim models As Object
    Set models = tree("models")

    ' Shows the TARGET item number/name for every ALREADY-linked component, not just its
    ' filename -- the only chance the user gets to notice a stale link before anything is
    ' touched. SolidWorks's own native "Save As" (done manually, outside this macro) COPIES
    ' Custom Properties along with everything else: Save-As'ing an already-linked part to
    ' start a genuinely DIFFERENT part silently inherits the old EPDM_ItemId, so without
    ' this the macro would otherwise "recognize" the new part as the OLD item and attach it
    ' into the BOM as a duplicate of something else, instead of creating it -- confirmed in
    ' practice (a component named unlike anything already in PDM still showed up "already
    ' linked" to an unrelated item). See the same caveat in the file header for the
    ' top-level document's own version of this warning.
    Dim summary As String
    Dim lineByPath As Object
    Set lineByPath = CreateObject("Scripting.Dictionary")
    Dim updatablePaths As Object
    Set updatablePaths = CreateObject("Scripting.Dictionary")
    Dim lockedList As String
    Dim p As Variant
    For Each p In order
        Dim summaryLine As String
        summaryLine = Mid(p, InStrRev(p, "\") + 1)

        Dim summaryLinkedId As String
        summaryLinkedId = GetLinkedItemIdOn(models(p))
        If summaryLinkedId <> "" Then
            Dim summaryLinkedInfo As Object
            On Error Resume Next
            Set summaryLinkedInfo = ApiGet("/items/" & summaryLinkedId)
            On Error GoTo 0
            If Not summaryLinkedInfo Is Nothing Then
                summaryLine = summaryLine & T("AlreadyInPdmAsPrefix") & JsonGetLong(summaryLinkedInfo, "itemNumber", 0) & _
                              " (" & JsonGetString(summaryLinkedInfo, "fileName", "") & ")"

                ' Already-linked components are ONLY ever referenced, never re-uploaded,
                ' regardless of status (the assembly tree never updates already-existing
                ' components) -- but if status is "sprawdzany"/"wydany", flag it here so the
                ' final summary in main() can tell the user which linked components did NOT
                ' get updated, in case they changed one of them locally.
                Dim summaryStatus As String
                summaryStatus = JsonGetString(summaryLinkedInfo, "status", "")
                ' W pracy = mozna dograc plik bez nowej rewizji -- aktualizowany po "Tak" w
                ' oknie "Wykryto zlozenie" (zob. updateExisting nizej).
                If summaryStatus <> "sprawdzany" And summaryStatus <> "wydany" Then
                    updatablePaths(CStr(p)) = True
                End If
                If summaryStatus = "sprawdzany" Or summaryStatus = "wydany" Then
                    summaryLine = summaryLine & " -- " & StatusLabel(summaryStatus) & T("NotSentSuffix")
                    lockedList = lockedList & "- " & Mid(p, InStrRev(p, "\") + 1) & " -- " & StatusLabel(summaryStatus) & vbCrLf
                    lockedComponents.Add JsonGetLong(summaryLinkedInfo, "itemNumber", 0) & "(" & _
                                         JsonGetString(summaryLinkedInfo, "fileName", "") & ") -- " & StatusLabel(summaryStatus)
                End If
            End If
        End If

        lineByPath(CStr(p)) = summaryLine
    Next p
    summary = TreeSummaryText(topModel.GetPathName(), order, tree("edges"), lineByPath)

    ' Sam dokument glowny, jesli juz jest w PDM i w pracy, jest aktualizowany razem z
    ' komponentami -- liczone PRZED oknem, bo okno mowi, ze pliki w pracy zostana
    ' zaktualizowane. Wydany albo sprawdzany zostaje przy swojej sciezce w main.
    Dim topLinkedId As String
    topLinkedId = GetLinkedItemIdOn(topModel)
    Dim topUpdatable As Boolean
    topUpdatable = False
    If topLinkedId <> "" Then
        Dim topInfo As Object
        Set topInfo = Nothing
        On Error Resume Next
        Set topInfo = ApiGet("/items/" & topLinkedId)
        On Error GoTo 0
        If Not topInfo Is Nothing Then
            Dim topStatus As String
            topStatus = JsonGetString(topInfo, "status", "")
            If topStatus <> "sprawdzany" And topStatus <> "wydany" Then topUpdatable = True
        End If
    End If
    Dim anyUpdatable As Boolean
    anyUpdatable = (updatablePaths.Count > 0 Or topUpdatable)

    ' JEDNO okno decyduje o calym zlozeniu: "Tak" wysyla nowe komponenty i aktualizuje te juz
    ' bedace w PDM w pracy (plik CAD zastepuje te sama rewizje), lacznie z dokumentem
    ' glownym. Wczesniej po nim padalo osobne "zaktualizowac?" -- dwa okna pytajace o to
    ' samo (zgloszone z praktyki). STEP/PDF dla aktualizowanych to dwa krotkie pytania
    ' nizej, bo MsgBox nie ma pol wyboru (makro FreeCAD ma je w tym samym oknie).
    Dim updateNote As String
    If anyUpdatable Then updateNote = vbCrLf & vbCrLf & T("AssemblyUpdateNote")
    Dim choice As VbMsgBoxResult
    choice = MsgBoxFront(T("AssemblyLinksPart1") & order.Count & T("AssemblyLinksPart2") & vbCrLf & vbCrLf & _
                     summary & vbCrLf & _
                     T("AssemblyLinksPart3") & vbCrLf & vbCrLf & _
                     T("AssemblyLinksPart4") & updateNote, _
                     vbYesNoCancel + vbQuestion, T("AssemblyDetectedTitle"))
    If choice = vbCancel Then
        ProcessAssemblyTree = True
        Exit Function
    End If
    ' "No" skips creating new components AND updating existing ones. Components already
    ' linked still get attached into the BOM structure below (no file upload); a
    ' not-yet-linked component with sendNewComponents=False is skipped entirely (never added
    ' to pathToItemId below), so any relation involving it is skipped too by the existing
    ' pathToItemId.Exists(...) guards further down.
    Dim sendNewComponents As Boolean
    sendNewComponents = (choice = vbYes)

    Dim updateExisting As Boolean
    Dim updateStep As Boolean
    Dim updatePdf As Boolean
    updateExisting = (sendNewComponents And anyUpdatable)
    If updateExisting Then
        updateStep = (MsgBoxFront(T("UpdateExistingStepPrompt"), vbYesNo + vbQuestion + vbDefaultButton1, T("AppTitle")) = vbYes)
        ' No PDF question: components are parts/assemblies, and their PDF slot holds the
        ' drawing (see UploadPdfAttachment).
        updatePdf = False
        If topUpdatable Then
            gTopPresetItemId = topLinkedId
            gTopPresetStep = updateStep
            gTopPresetPdf = updatePdf
        End If
    End If

    ' Drugie okno tylko informuje: pliki wydane/sprawdzane nie pojda, bo wymagaja nowej
    ' rewizji albo zdjecia ze sprawdzania. Pokazane tutaj, wiec main nie powtarza listy na
    ' koncu (gLockedShown).
    If sendNewComponents And lockedList <> "" Then
        MsgBoxFront T("LockedNotSent") & vbCrLf & vbCrLf & lockedList, vbInformation, T("AppTitle")
        gLockedShown = True
    End If

    ' Lista do panelu postepu w przegladarce -- zglaszana TERAZ, bo dopiero teraz wiadomo,
    ' ze uzytkownik potwierdzil. Komponenty w kolejnosci wysylki (liscmi do gory), a na
    ' koncu sam dokument nadrzedny, ktory leci po nich (zob. main). Etykieta to sama nazwa
    ' pliku, bez sciezki -- pelna sciezka nie zmiesci sie w panelu i nic nie wnosi.
    Dim progKeys As New Collection
    Dim progLabels As New Collection
    Dim progPath As Variant
    For Each progPath In order
        progKeys.Add CStr(progPath)
        progLabels.Add ProgressLabelFor(CStr(progPath))
    Next progPath
    progKeys.Add TOP_DOCUMENT_PROGRESS_KEY
    progLabels.Add ProgressLabelFor(topModel.GetPathName())
    ProgressStart "upload", progKeys, progLabels, tree("edges"), topModel.GetPathName()

    Dim edges As Collection
    Set edges = tree("edges")

    ' path -> item id, for components processed so far in this run (existing OR
    ' newly created) -- needed to resolve child ids when attaching parent-child relations.
    Dim pathToItemId As Object
    Set pathToItemId = CreateObject("Scripting.Dictionary")

    ' Paths CREATED in this run (as opposed to already-linked components merely being
    ' referenced) -- once such an item's relation to its real parent is attached below, it
    ' gets hidden from the project root (show_in_tree=false). It was never an independent
    ' item; its creation here is purely a side effect of the leaves-first upload order
    ' (create the leaf, THEN attach it under its actual parent). An ALREADY-linked component
    ' is a pre-existing, possibly intentionally independent catalog item -- attaching it here
    ' must NOT touch its existing root visibility (same reasoning as linking an existing item
    ' to an assembly from the web UI).
    Dim newlyCreatedPaths As Object
    Set newlyCreatedPaths = CreateObject("Scripting.Dictionary")

    ' Poprzednia pozycja jest odhaczana na POCZATKU nastepnej, a ostatnia tuz za petla.
    ' Dzieki temu wpiecie w te procedure to dwa pojedyncze miejsca, a nie rozsiane po calym
    ' ciele petli -- ktore ma kilkanascie sciezek wyjscia i kazda musialaby pamietac o
    ' odhaczeniu.
    Dim progPrevKey As String
    progPrevKey = ""

    Dim filePath As Variant
    For Each filePath In order
        If progPrevKey <> "" Then ProgressMark progPrevKey, "done"
        ' Anulowanie z przegladarki: zatrzymujemy sie PRZED kolejnym komponentem. Poprzedni
        ' jest juz wyslany i odhaczony linijke wyzej; ten i nastepne zostaja nieruszone.
        If TransferCancelled() Then
            LogLine "Assembly tree: cancelled from the browser before " & CStr(filePath)
            ProcessAssemblyTree = True
            Exit Function
        End If
        ProgressMark CStr(filePath), "active"
        progPrevKey = CStr(filePath)
        Dim childModel As Object
        Set childModel = models(filePath)

        Dim existingItemId As String
        existingItemId = GetLinkedItemIdOn(childModel)
        If existingItemId <> "" Then
            If Not ItemStillExists(existingItemId) Then
                LogLine "Component's linked PDM item " & existingItemId & " no longer exists (deleted?) -- clearing stale link: " & filePath
                SetLinkedItemOn childModel, "", "", ""
                existingItemId = ""
            End If
        End If

        If existingItemId <> "" Then
            pathToItemId.Add filePath, existingItemId
            If updateExisting And updatablePaths.Exists(CStr(filePath)) Then
                ' Ta sama droga co reczne dogranie do istniejacego elementu. Blad jednego
                ' komponentu nie przerywa biegu: reszta zlozenia i tak ma pojsc, a ten plik
                ' dostaje w panelu czerwony krzyzyk.
                Dim updRes As Object
                Set updRes = Nothing
                On Error Resume Next
                Err.Clear
                Set updRes = PushToExistingItem(childModel, existingItemId, CStr(filePath), targetFolder)
                Dim updErr As Long
                Dim updErrText As String
                updErr = Err.Number
                updErrText = Err.Description
                On Error GoTo 0
                If updErr <> 0 Then
                    ProgressMark CStr(filePath), "failed"
                    progPrevKey = ""
                    LogLine "Updating existing component failed (" & updErr & " " & updErrText & "): " & filePath
                    MsgBoxFront T("UpdateExistingFailedPrefix") & Mid(filePath, InStrRev(filePath, "\") + 1) & vbCrLf & updErrText, vbExclamation, T("AppTitle")
                ElseIf Not updRes Is Nothing Then
                    If updateStep Then UploadStepAttachment childModel, existingItemId, JsonGetLong(updRes, "itemNumber", 0), JsonGetString(updRes, "name", ""), JsonGetLong(updRes, "revision", 1)
                    If updatePdf Then UploadPdfAttachment childModel, existingItemId, JsonGetLong(updRes, "itemNumber", 0), JsonGetString(updRes, "name", ""), JsonGetLong(updRes, "revision", 1)
                    LogLine "Updated existing component " & existingItemId & ": " & filePath
                End If
            End If
            LogLine "Component already linked to PDM item " & existingItemId & ": " & filePath
        ElseIf sendNewComponents Then
            ' Same "let the browser decide new/duplicate/attach-existing" flow as the
            ' top-level document (BuildBrowserCreateUrl/WaitForTicket, see file header) --
            ' opened ONE TAB AT A TIME, one component after another in the same
            ' leaves-first order as everything else here (never several tabs at once --
            ' confusing to juggle). Cancelling any single ticket aborts the whole
            ' remaining tree walk, same as every other hiccup in this loop.
            ' Formularz dla komponentu pokazuje JUZ OTWARTA karta przegladarki -- makro tylko
            ' zostawia prosbe na serwerze (PublishCadRequest). Nowa karta powstaje wylacznie
            ' wtedy, gdy nikt tej prosby nie podjal, czyli gdy przegladarka jest zamknieta.
            '
            ' Dlaczego ta sciezka awaryjna ma natywne okno MsgBox: ochrona Windows przed
            ' kradzieza fokusu przepuszcza PIERWSZE programowe otwarcie przegladarki w danym
            ' biegu, ale kolejne otwiera po cichu w tle, bez zadnego sygnalu -- WaitForTicket
            ' czekalby wtedy na formularz, ktorego nikt nie widzi. Kliniecie OK liczy sie jako
            ' swieza interakcja uzytkownika i przywraca mozliwosc przejecia fokusu.
            '
            ' Przy otwartej karcie nie ma ani okna, ani nowej karty -- a przy zlozeniu na
            ' kilkadziesiat czesci bylo to kilkadziesiat klikniec i tylez kart.
            Dim compSuggestedName As String
            compSuggestedName = BaseNameFromPath(CStr(filePath))

            Dim compTicket As String
            compTicket = NewGuid()
            ' Najpierw zostawiamy prosbe juz otwartej karcie. Nowa karta (i natywne okno,
            ' ktore przywraca mozliwosc przejecia fokusu) tylko wtedy, gdy nikt jej nie
            ' podjal -- czyli gdy przegladarka jest zamknieta. Zob. CadRequestStore.cs.
            If Not PublishCadRequest(compTicket, compSuggestedName, ItemTypeOf(childModel), _
                                     MaterialNameOf(childModel), DocumentSizeOf(childModel), True) Then
                ' Okno TYLKO wtedy, gdy karta tego biegu juz raz powstala. PIERWSZE otwarcie
                ' przegladarki w biegu i tak przejmuje fokus (to wlasnie ta regula Windows
                ' kazala klikac OK przed KOLEJNYMI), wiec dla pierwszego komponentu okno jest
                ' zbedne -- a to on otwiera karte, ktora obsluzy cala reszte bez kart i okien.
                If gRunTabOpened Then MsgBoxFront T("NewComponentBrowserPromptPrefix") & compSuggestedName & T("NewComponentBrowserPromptSuffix"), vbInformation, T("AppTitle")
                OpenUrlInBrowser BuildBrowserCreateUrl(compTicket, compSuggestedName, MaterialNameOf(childModel), DocumentSizeOf(childModel), ItemTypeOf(childModel), True)
            End If

            Dim compTicketData As Object
            Set compTicketData = WaitForTicket(compTicket)
            If compTicketData Is Nothing Then
                ProcessAssemblyTree = True
                Exit Function
            End If

            Dim compExportStep As Boolean
            compExportStep = True
            If compTicketData.Exists("exportStep") Then
                If Not IsNull(compTicketData.Item("exportStep")) Then compExportStep = CBool(compTicketData.Item("exportStep"))
            End If

            Dim compExportPdf As Boolean
            compExportPdf = False
            If compTicketData.Exists("exportPdf") Then
                If Not IsNull(compTicketData.Item("exportPdf")) Then compExportPdf = CBool(compTicketData.Item("exportPdf"))
            End If

            Dim compIsExisting As Boolean
            compIsExisting = False
            If compTicketData.Exists("existing") Then
                If compTicketData.Item("existing") = True Then compIsExisting = True
            End If

            Dim compTicketItemId As String
            compTicketItemId = JsonGetString(compTicketData, "itemId", "")

            Dim created As Object
            If compIsExisting Then
                Set created = PushToExistingItem(childModel, compTicketItemId, CStr(filePath), targetFolder)
                If created Is Nothing Then
                    ' Existing item is "wydany" and the user declined a new revision --
                    ' treat like any other cancellation here (see comment above).
                    ProcessAssemblyTree = True
                    Exit Function
                End If
            Else
                ' New item -- it already exists server-side (the browser called POST
                ' /nodes with this ticket), so finish DIRECTLY with the file upload;
                ' creating another item here through the API would create a SECOND item --
                ' same reasoning as the top-level document's own ticket handling in main().
                Dim compTicketItemNumber As Long
                compTicketItemNumber = JsonGetLong(compTicketData, "itemNumber", 0)
                Dim compTicketName As String
                compTicketName = JsonGetString(compTicketData, "name", compSuggestedName)

                RenameAndUpload childModel, CStr(filePath), compTicketItemId, compTicketItemNumber, compTicketName, 1, targetFolder
                Set created = CreateObject("Scripting.Dictionary")
                created.Add "itemId", compTicketItemId
                created.Add "itemNumber", compTicketItemNumber
                created.Add "name", compTicketName
                created.Add "revision", 1
            End If

            Dim newItemId As String
            newItemId = JsonGetString(created, "itemId", "")
            If compExportStep Then UploadStepAttachment childModel, newItemId, JsonGetLong(created, "itemNumber", 0), JsonGetString(created, "name", ""), JsonGetLong(created, "revision", 1)
            If compExportPdf Then UploadPdfAttachment childModel, newItemId, JsonGetLong(created, "itemNumber", 0), JsonGetString(created, "name", ""), JsonGetLong(created, "revision", 1)
            ' Redundant final refresh -- RenameAndUpload/PushToExistingItem's own upload
            ' path already set (and saved) this same Custom Property BEFORE uploading, so
            ' the file actually sent to the server already carries it. Kept here as cheap
            ' insurance.
            SetLinkedItemOn childModel, newItemId, CStr(JsonGetLong(created, "itemNumber", 0)), JsonGetString(created, "name", "")
            pathToItemId.Add filePath, newItemId
            newlyCreatedPaths.Add filePath, True
        Else
            ' Not yet linked and the user declined sending new components -- skip it
            ' entirely (never added to pathToItemId), so it simply cannot take part in any
            ' relation below, neither as parent nor as child.
            LogLine "Component not yet linked, skipping (user declined sending new components): " & filePath
        End If

        ' Attach relations where THIS file is the parent, now that it has an item id --
        ' every child in "edges" at this point already has one too, since "order" is
        ' leaves-first (children were processed in earlier iterations of this same loop).
        ' Guarded by pathToItemId.Exists(filePath): a component skipped just above (declined
        ' new component) never got an item id, so it cannot be a relation parent either.
        If pathToItemId.Exists(filePath) Then
            ' Before attaching CURRENT relations below, check whether PDM still has relations
            ' to children that are no longer in this sub-assembly's local structure (removed
            ' from the SolidWorks tree since the last upload) -- see SyncStaleChildren.
            Dim localChildIdsHere As Object
            Set localChildIdsHere = CreateObject("Scripting.Dictionary")
            Dim edgePre As Variant
            For Each edgePre In edges
                If edgePre("parent") = filePath And pathToItemId.Exists(edgePre("child")) Then
                    If Not localChildIdsHere.Exists(pathToItemId(edgePre("child"))) Then
                        localChildIdsHere.Add pathToItemId(edgePre("child")), True
                    End If
                End If
            Next edgePre
            SyncStaleChildren pathToItemId(filePath), localChildIdsHere

            Dim edge2 As Variant
            For Each edge2 In edges
                If edge2("parent") = filePath Then
                    If pathToItemId.Exists(edge2("child")) Then
                        Dim relErr As String
                        relErr = ""
                        On Error Resume Next
                        Err.Clear
                        ApiPostJson "/items/" & pathToItemId(filePath) & "/children", "{""childId"":" & JsonStr(pathToItemId(edge2("child"))) & ",""quantity"":" & edge2("qty") & "}"
                        If Err.Number <> 0 Then relErr = Err.Description
                        On Error GoTo 0
                        If relErr <> "" Then
                            MsgBoxFront T("CreatedButFailedAttachPart1") & Mid(CStr(edge2("child")), InStrRev(CStr(edge2("child")), "\") + 1) & _
                                   T("CreatedButFailedAttachPart2") & Mid(filePath, InStrRev(filePath, "\") + 1) & T("CreatedButFailedAttachPart3") & relErr, vbExclamation, T("AppTitle")
                        ElseIf newlyCreatedPaths.Exists(edge2("child")) Then
                            ' Now properly nested under its real parent -- hide it from the
                            ' project root (see "newlyCreatedPaths" comment above). Left
                            ' visible at root if the attach above failed, so it can still be
                            ' found and fixed manually.
                            On Error Resume Next
                            ApiPatchJson "/items/" & pathToItemId(edge2("child")) & "/visibility", "{""showInTree"":false}"
                            On Error GoTo 0
                        End If
                    End If
                End If
            Next edge2
        End If
    Next filePath

    If progPrevKey <> "" Then ProgressMark progPrevKey, "done"

    ' Relations where topModel itself is the parent could not be attached above (topModel
    ' does not have an item id yet -- that is decided by the rest of main()) -- return them
    ' for the caller to attach once it does.
    Dim topPath As String
    topPath = topModel.GetPathName()
    Dim edge3 As Variant
    For Each edge3 In edges
        If edge3("parent") = topPath Then
            If pathToItemId.Exists(edge3("child")) Then
                edgesForTop.Add Array(pathToItemId(edge3("child")), edge3("qty"), newlyCreatedPaths.Exists(edge3("child")))
            End If
        End If
    Next edge3
End Function


' ============================================================================
' SolidWorks -- active document, save, Custom Properties (PDM link).
' "swApp" is declared and assigned at the start of Sub main() (see module header) -- we do
' NOT rely on SolidWorks providing it automatically.
' ============================================================================

' Returns the file path, the PDM item type ("part"/"assembly"/"file") derived from the
' SolidWorks document type, and a default name (file name without extension). Saves the
' document if it was not saved yet -- the user must then choose a path via SolidWorks's
' standard "Save As" dialog (Save3 with an empty file name opens it automatically).
' Strips the directory and extension from a full file path -- "C:\...\a.SLDPRT" -> "a".
' Used for the suggested/default name shown to the user: SolidWorks's own GetTitle() and a
' raw path both include the extension, which does not belong in a PDM item name.
Function BaseNameFromPath(ByVal path As String) As String
    Dim baseName As String
    baseName = Mid(path, InStrRev(path, "\") + 1)
    Dim dotPos As Long
    dotPos = InStrRev(baseName, ".")
    If dotPos > 0 Then baseName = Left(baseName, dotPos - 1)
    BaseNameFromPath = baseName
End Function

' A never-saved (untitled) active document is handled differently from one that already has
' a path on disk but unsaved CHANGES pending:
'   - Already has a path -- Save3 is the right call (writes to that same path, no dialog
'     needed) and a failure there is a real, unexpected problem worth stopping for.
'   - No path at all (GetPathName() = "") -- Save3 CANNOT succeed silently (there is nowhere
'     to write yet), and calling it from macro code does NOT reliably pop SolidWorks' own
'     interactive Save As dialog either (confirmed in practice: it just fails outright).
'     Rather than forcing the user out to a manual Ctrl+S first, ask once and, on
'     confirmation, let the REST of the normal flow give it a location for the first time --
'     RenameAndUpload's own SaveAs (once the browser round-trip has resolved a real item
'     number/name/revision) works fine on a document with no existing path, unlike Save3.
'     filePath stays "" through this branch on purpose; RenameAndUpload derives the file
'     extension from the document's own type in that case instead of from filePath.
' Parametrized by model (not just the active document) so UploadDrawingForActiveDoc can run
' the exact same "unsaved? ask to save; else Save3" logic on a drawing's still-unlinked
' referenced Part/Assembly, not only on swApp.ActiveDoc -- same wrapper pattern as
' GetLinkedItemId/GetLinkedItemIdOn and SetLinkedItem/SetLinkedItemOn below.
Function GetDocInfo(ByVal swModel As Object, ByRef filePath As String, ByRef itemTypeGuess As String, ByRef defaultName As String) As Boolean
    filePath = swModel.GetPathName()

    If filePath = "" Then
        If MsgBoxFront(T("UnsavedDocumentPrompt"), vbYesNo + vbQuestion, T("AppTitle")) <> vbYes Then
            GetDocInfo = False
            Exit Function
        End If
    Else
        Dim saveErr As Long, saveWarn As Long
        Dim saveOk As Boolean
        saveOk = swModel.Save3(0, saveErr, saveWarn)
        If Not saveOk Then
            MsgBoxFront T("FailedToSaveDocument"), vbExclamation, T("AppTitle")
            GetDocInfo = False
            Exit Function
        End If
        filePath = swModel.GetPathName()
        If filePath = "" Then
            GetDocInfo = False
            Exit Function
        End If
    End If

    Select Case swModel.GetType()
        Case SW_DOC_PART
            itemTypeGuess = "part"
        Case SW_DOC_ASSEMBLY
            itemTypeGuess = "assembly"
        Case Else
            itemTypeGuess = "file"
    End Select

    defaultName = BaseNameFromPath(filePath)

    GetDocInfo = True
End Function

Function GetActiveDocInfo(ByRef filePath As String, ByRef itemTypeGuess As String, ByRef defaultName As String) As Boolean
    If swApp.ActiveDoc Is Nothing Then
        GetActiveDocInfo = False
        Exit Function
    End If
    GetActiveDocInfo = GetDocInfo(swApp.ActiveDoc, filePath, itemTypeGuess, defaultName)
End Function

Private Function GetCustPropMgrOn(ByVal model As Object) As Object
    Set GetCustPropMgrOn = model.Extension.CustomPropertyManager("")
End Function

' Reads the PDM item id saved in ANY document's Custom Properties (if it was already
' uploaded via this macro before) -- empty string if not yet linked to any PDM item.
' Parametrized by model (not just the active document) so ProcessAssemblyTree can check
' this on each COMPONENT's own document, not only on whatever is active in SolidWorks.
' ePDM: moves the link/mass/material properties written by older versions (EasyPDM_ItemId,
' EasyPDM-Mass, ...) to the EPDM_* names and deletes the old ones. A value already present under
' the new name wins. Tolerant: a read-only document is simply left as it is.
Sub MigrateLegacyPropsOn(ByVal model As Object)
    If model Is Nothing Then Exit Sub
    Dim mgr As Object
    On Error Resume Next
    Set mgr = GetCustPropMgrOn(model)
    If mgr Is Nothing Then Exit Sub
    Dim olds() As String, news As Variant, i As Long
    Dim oldVal As String, oldRes As String, newVal As String, newRes As String
    olds = Split(LEGACY_PROP_NAMES, "|")
    news = Array(CUSTPROP_ITEM_ID, CUSTPROP_ITEM_NUMBER, CUSTPROP_CONTENT_VERSION, CUSTPROP_ITEM_NAME, CUSTPROP_MASS, CUSTPROP_MATERIAL)
    For i = LBound(olds) To UBound(olds)
        oldVal = "": oldRes = "": newVal = "": newRes = ""
        Err.Clear
        mgr.Get4 olds(i), False, oldVal, oldRes
        If Err.Number = 0 And Len(oldVal) > 0 Then
            mgr.Get4 CStr(news(i)), False, newVal, newRes
            If Len(newVal) = 0 Then mgr.Add3 CStr(news(i)), SW_CUSTOM_INFO_TEXT, oldVal, SW_CUSTOM_PROPERTY_REPLACE
            mgr.Delete2 olds(i)
            LogLine "Legacy property " & olds(i) & " moved to " & CStr(news(i)) & "."
        End If
        Err.Clear
    Next i
    On Error GoTo 0
End Sub

Function GetLinkedItemIdOn(ByVal model As Object) As String
    MigrateLegacyPropsOn model
    Dim mgr As Object
    Set mgr = GetCustPropMgrOn(model)
    Dim valOut As String, resolvedOut As String
    On Error Resume Next
    mgr.Get4 CUSTPROP_ITEM_ID, False, valOut, resolvedOut
    On Error GoTo 0
    GetLinkedItemIdOn = valOut
End Function

' Saves the document-to-PDM-item link as Custom Properties on ANY document -- unlike the
' FreeCAD approach (changing the label, NOT saved to disk), this works reliably in a brand
' NEW SolidWorks session too, since Properties are part of the file itself.
Sub SetLinkedItemOn(ByVal model As Object, ByVal itemId As String, ByVal itemNumberText As String, ByVal itemName As String)
    Dim mgr As Object
    Set mgr = GetCustPropMgrOn(model)
    mgr.Add3 CUSTPROP_ITEM_ID, SW_CUSTOM_INFO_TEXT, itemId, SW_CUSTOM_PROPERTY_REPLACE
    mgr.Add3 CUSTPROP_ITEM_NUMBER, SW_CUSTOM_INFO_TEXT, itemNumberText, SW_CUSTOM_PROPERTY_REPLACE
    ' Zapisywana tak samo jak dwie powyzsze -- razem z nimi, zeby nie dalo sie rozjechac:
    ' wyczyszczenie powiazania ("", "", "") czysci rowniez nazwe.
    mgr.Add3 CUSTPROP_ITEM_NAME, SW_CUSTOM_INFO_TEXT, itemName, SW_CUSTOM_PROPERTY_REPLACE
End Sub

' Sama nazwa pliku dokumentu (bez sciezki), do wyrazen "SW-Mass@@..."/"SW-Material@@...".
' Czytana z modelu, a nie z wyliczonej wczesniej nazwy: gdyby Save As zawiodl, dokument ma
' nadal stara nazwe i wyrazenie ma sie odnosic wlasnie do niej, inaczej SolidWorks go nie
' rozwiaze. Pusty lancuch oznacza dokument jeszcze nigdy niezapisany.
Private Function DocumentFileNameOf(ByVal model As Object) As String
    Dim docPath As String
    On Error Resume Next
    docPath = model.GetPathName()
    On Error GoTo 0
    If Len(docPath) = 0 Then
        DocumentFileNameOf = ""
    Else
        DocumentFileNameOf = Mid(docPath, InStrRev(docPath, "\") + 1)
    End If
End Function

' Zapisuje wlasciwosc z wyrazeniem masy. Osobno od SetLinkedItemOn, bo w odroznieniu od
' powiazania (ktore ma sens dla kazdego dokumentu, takze przy czyszczeniu) ta wlasciwosc
' dotyczy wylacznie dokumentu wlasnie wysylanego i wymaga jego finalnej nazwy pliku.
Sub SetMassPropertyOn(ByVal model As Object)
    Dim docName As String
    docName = DocumentFileNameOf(model)
    If Len(docName) = 0 Then
        LogLine "SetMassPropertyOn: document has no path yet -- mass property NOT set."
        Exit Sub
    End If

    Dim mgr As Object
    Set mgr = GetCustPropMgrOn(model)
    On Error Resume Next
    Err.Clear
    ' Cudzyslowy sa CZESCIA WARTOSCI, nie ozdoba zapisu: SolidWorks rozwiazuje wyrazenie
    ' tylko wtedy, gdy wartosc wlasciwosci zaczyna sie i konczy znakiem ". Bez nich zostaje
    ' w dokumencie goly tekst "SW-Mass@@Default@plik.SLDPRT" i nic sie nie wylicza.
    ' W VBA podwojony "" wewnatrz literalu daje jeden znak cudzyslowu.
    Dim massExpr As String
    massExpr = """SW-Mass@@Default@" & docName & """"

    mgr.Add3 CUSTPROP_MASS, SW_CUSTOM_INFO_TEXT, massExpr, SW_CUSTOM_PROPERTY_REPLACE
    If Err.Number <> 0 Then
        LogLine "SetMassPropertyOn: could not set " & CUSTPROP_MASS & " (" & Err.Description & ")."
        Err.Clear
    Else
        LogLine "SetMassPropertyOn: " & CUSTPROP_MASS & "=" & massExpr & "."
    End If
    On Error GoTo 0
End Sub

' Zapisuje wlasciwosc z wyrazeniem materialu -- ten sam mechanizm co przy masie, tylko
' "SW-Material" zamiast "SW-Mass". Tylko dla Czesci: zlozenie nie ma wlasnego materialu, a
' wyrazenie wskazujace na .SLDASM nie mialoby czego rozwiazac.
Sub SetMaterialPropertyOn(ByVal model As Object)
    If model.GetType() <> SW_DOC_PART Then Exit Sub

    Dim docName As String
    docName = DocumentFileNameOf(model)
    If Len(docName) = 0 Then
        LogLine "SetMaterialPropertyOn: document has no path yet -- material property NOT set."
        Exit Sub
    End If

    Dim mgr As Object
    Set mgr = GetCustPropMgrOn(model)
    On Error Resume Next
    Err.Clear
    ' Cudzyslowy jak przy masie wyzej -- bez nich wyrazenie sie nie rozwiazuje.
    Dim matExpr As String
    matExpr = """SW-Material@@Default@" & docName & """"

    mgr.Add3 CUSTPROP_MATERIAL, SW_CUSTOM_INFO_TEXT, matExpr, SW_CUSTOM_PROPERTY_REPLACE
    If Err.Number <> 0 Then
        LogLine "SetMaterialPropertyOn: could not set " & CUSTPROP_MATERIAL & " (" & Err.Description & ")."
        Err.Clear
    Else
        LogLine "SetMaterialPropertyOn: " & CUSTPROP_MATERIAL & "=" & matExpr & "."
    End If
    On Error GoTo 0
End Sub

' Czy to, co wrocilo z Get4 jako "rozwiazane", jest nadal samym wyrazeniem. SolidWorks
' oddaje wtedy surowy tekst zamiast wartosci -- np. gdy czesc nie ma przypisanego materialu
' albo nazwa pliku w wyrazeniu nie zgadza sie z dokumentem. Taki tekst trafil raz do bazy
' jako "materlial" ("SW-Material@@Default@C0014.A.SLDPRT"), stad ten straznik.
Private Function LooksUnresolved(ByVal s As String) As Boolean
    LooksUnresolved = (InStr(s, "@@") > 0) Or (InStr(s, "SW-Mass") > 0) Or (InStr(s, "SW-Material") > 0)
End Function

' Odczytuje ROZWIAZANA mase i material, i zapisuje oba do wlasciwosci elementu w PDM --
' JEDNYM PATCH-em, zeby nie robic dwoch zapisow (kazdy i tak przeliczalby prefiks po stronie
' serwera). Caly krok jest tolerancyjny: pusta albo nieliczbowa masa i brak materialu sa
' tylko logowane i pomijane -- to informacje dodatkowe, ich brak nie przerywa wysylki.
Sub PushCadPropertiesToPdm(ByVal model As Object, ByVal itemId As String)
    If Len(itemId) = 0 Then Exit Sub

    Dim mgr As Object
    Set mgr = GetCustPropMgrOn(model)

    Dim fields As String
    fields = ""

    Dim valOut As String, resolvedOut As String
    On Error Resume Next
    Err.Clear
    mgr.Get4 CUSTPROP_MASS, False, valOut, resolvedOut
    If Err.Number <> 0 Then
        LogLine "PushCadPropertiesToPdm: could not read " & CUSTPROP_MASS & " (" & Err.Description & ")."
        Err.Clear
        resolvedOut = ""
    End If
    On Error GoTo 0

    Dim massText As String
    massText = ""
    If LooksUnresolved(resolvedOut) Then
        LogLine "PushCadPropertiesToPdm: mass expression did not resolve (got """ & resolvedOut & """) -- mass not sent. SolidWorks evaluates it on rebuild/save."
    Else
        massText = NormalizeMassText(resolvedOut)
        If Len(massText) = 0 Then
            LogLine "PushCadPropertiesToPdm: resolved mass is empty or not numeric (raw=""" & resolvedOut & """) -- mass not sent."
        End If
    End If
    If Len(massText) > 0 Then fields = """mass"":" & JsonStr(massText)

    Dim matValue As String, matResolved As String
    On Error Resume Next
    Err.Clear
    mgr.Get4 CUSTPROP_MATERIAL, False, matValue, matResolved
    If Err.Number <> 0 Then
        Err.Clear
        matResolved = ""
    End If
    On Error GoTo 0

    matResolved = Trim(matResolved)
    If LooksUnresolved(matResolved) Then
        LogLine "PushCadPropertiesToPdm: material expression did not resolve (got """ & matResolved & """) -- material not sent. The part may simply have no material assigned."
        matResolved = ""
    End If
    If Len(matResolved) > 0 Then
        If Len(fields) > 0 Then fields = fields & ","
        fields = fields & """material"":" & JsonStr(matResolved)
    End If

    If Len(fields) = 0 Then Exit Sub

    On Error Resume Next
    Err.Clear
    ApiPatchJson "/items/" & itemId & "/properties", "{" & fields & "}"
    If Err.Number <> 0 Then
        LogLine "PushCadPropertiesToPdm: PATCH /properties failed (" & Err.Description & ") -- values not saved in PDM."
        Err.Clear
    Else
        LogLine "PushCadPropertiesToPdm: saved {" & fields & "} on item " & itemId & "."
    End If
    On Error GoTo 0
End Sub

' Rozwiazana masa przychodzi jako tekst w ustawieniach dokumentu -- bywa z jednostka
' ("1234.56 g") i z przecinkiem dziesietnym w polskiej lokalizacji. Pole Masa w PDM jest
' liczbowe, wiec zostawiamy same cyfry i JEDNA kropke dziesietna; cokolwiek innego oznacza
' wartosc, ktorej nie umiemy bezpiecznie zinterpretowac i wtedy nie wysylamy nic.
Function NormalizeMassText(ByVal raw As String) As String
    Dim s As String, i As Long, ch As String, result As String, dotSeen As Boolean
    s = Trim(Replace(raw, ",", "."))

    ' Czytamy wylacznie od POCZATKU lancucha i przerywamy na pierwszym znaku, ktory nie jest
    ' czescia liczby. Wczesniejsza wersja zbierala cyfry z CALEGO tekstu, wiec z
    ' nierozwiazanego "SW-Mass@@Default@C0014.A.SLDPRT" robila "0014." i wysylala to jako mase.
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            result = result & ch
        ElseIf ch = "." And Not dotSeen And Len(result) > 0 Then
            result = result & ch
            dotSeen = True
        Else
            Exit For
        End If
    Next i

    ' Sama kropka albo zakonczenie kropka ("12.") to nie jest liczba, ktorej ufamy.
    If result = "." Then result = ""
    If Len(result) > 0 Then
        If Right(result, 1) = "." Then result = Left(result, Len(result) - 1)
    End If
    NormalizeMassText = result
End Function

' Thin wrappers over the active document -- kept so the rest of the file (Sub main, which
' always deals with swApp.ActiveDoc) does not need to pass it explicitly everywhere.
Function GetLinkedItemId() As String
    GetLinkedItemId = GetLinkedItemIdOn(swApp.ActiveDoc)
End Function

Sub SetLinkedItem(ByVal itemId As String, ByVal itemNumberText As String, ByVal itemName As String)
    SetLinkedItemOn swApp.ActiveDoc, itemId, itemNumberText, itemName
End Sub

' Checks whether a linked PDM item still exists on the server -- recovers from a STALE
' Custom Property link (e.g. the item was deleted in the web app after this document was
' linked to it; deleting server-side does not touch the document's own Custom Property, so
' the macro would otherwise keep "believing" the link is good and fail with a raw 404 the
' moment it tries to use it, confirmed in practice). Only a genuine 404 counts as "gone" --
' any other outcome (200, a different error, no connection) is treated as "still there", so
' a transient network hiccup can never be misread as "deleted" and silently start a brand
' new item instead of updating the real one.
Function ItemStillExists(ByVal itemId As String) As Boolean
    Dim http As Object
    Set http = NewHttpRequest()
    http.Open "GET", GetBaseUrl() & "/items/" & itemId, False
    Dim cookie As String
    cookie = AuthCookieHeader()
    If cookie <> "" Then http.setRequestHeader "Cookie", cookie

    On Error Resume Next
    Err.Clear
    http.send
    If Err.Number <> 0 Then
        ItemStillExists = True ' network error -- assume still there, don't guess
        Exit Function
    End If
    On Error GoTo 0

    ItemStillExists = (http.Status <> 404)
End Function


' ============================================================================
' Entry point -- run via Tools -> Macro -> Run (or F5 in the VBA editor).
' ============================================================================

Sub main()
    LogLine "=== ePDM macro started (revision " & MACRO_REVISION & ") ==="
    gCancelledFromBrowser = False

    On Error Resume Next
    Set swApp = Application.SldWorks
    On Error GoTo 0

    If swApp Is Nothing Then
        MsgBoxFront T("MustRunInsideSolidWorks"), vbCritical, T("AppTitle")
        Exit Sub
    End If

    If Not EnsureLoggedIn() Then
        LogLine "Login cancelled -- done."
        Exit Sub
    End If

    Dim filePath As String, itemTypeGuess As String, defaultName As String
    If Not GetActiveDocInfo(filePath, itemTypeGuess, defaultName) Then
        MsgBoxFront T("NoActiveSavedDocument"), vbExclamation, T("AppTitle")
        LogLine "No active/saved document -- done."
        Exit Sub
    End If
    LogLine "Active document: """ & filePath & """, detected type: " & itemTypeGuess

    ' A Drawing (.SLDDRW) is never itself a PDM item -- it's documentation FOR an existing
    ' Part/Assembly, uploaded as a "drawing"-role attachment on that item instead. Never
    ' linked via the EPDM_ItemId custom property (nothing above ever sets it on a
    ' Drawing), so this is handled as its own early, separate path -- entirely before (and
    ' instead of) the itemTypeGuess-based Part/Assembly dispatch below, which assumes the
    ' active document itself becomes/updates a top-level item.
    If swApp.ActiveDoc.GetType() = SW_DOC_DRAWING Then
        UploadDrawingForActiveDoc swApp.ActiveDoc, filePath
        ProgressFinish
        Exit Sub
    End If

    Dim uploadResult As Object
    Set uploadResult = UploadPartOrAssemblyDoc(swApp.ActiveDoc, filePath, itemTypeGuess, defaultName)

    ' Dokument nadrzedny leci jako ostatni, juz po calym drzewie -- odhaczany tutaj, bo
    ' UploadPartOrAssemblyDoc ma wiele sciezek wyjscia i kazda musialaby o tym pamietac.
    ' Gdy listy nie ma (pojedyncza czesc, bez drzewa zlozenia), serwer odpowiada
    ' matched=false i nic sie nie dzieje.
    ' TYLKO gdy dokument faktycznie poszedl. Dotad odhaczany bezwarunkowo, wiec bieg
    ' anulowany (z przegladarki, Esc albo odmowa nowej rewizji) konczyl sie raportem, wedlug
    ' ktorego dokument nadrzedny zostal wyslany. Nieodhaczony liczy sie w raporcie jako
    ' "nie doszlo do niego", co jest prawda.
    If Not uploadResult Is Nothing Then ProgressMark TOP_DOCUMENT_PROGRESS_KEY, "done"
    ProgressFinish
End Sub

' Runs the full "upload this Part/Assembly document to ePDM" flow -- target folder
' prompt, assembly component tree (Step 1), already-linked-vs-new-item-in-browser decision
' (Step 2), attaching Step 1's components under the result (Step 3), and the final
' success/error messaging -- against an ARBITRARY model document, not necessarily
' swApp.ActiveDoc. Extracted out of Sub main() so UploadDrawingForActiveDoc can run this
' same flow on a drawing's still-unlinked referenced Part/Assembly before continuing with
' the drawing itself (see its own comment) -- ordinary use from main() on the active
' document is unchanged, just routed through this function instead of being inlined.
' Returns the resultInfo Dictionary (keys: itemId/itemNumber/name/revision) on success,
' Nothing if cancelled or failed at any point (messaging for every such case happens here,
' same as it always has -- callers don't need to show anything more themselves).
Function UploadPartOrAssemblyDoc(ByVal swModel As Object, ByVal filePath As String, ByVal itemTypeGuess As String, ByVal defaultName As String) As Object
    ' Target folder for local "Save As under the PDM name" copies -- asked ONCE, up front,
    ' before Step 1, so it covers BOTH the auto-detected assembly components (leaves-first,
    ' see ProcessAssemblyTree) AND the top-level document itself. Same registry key as
    ' EasyPDMDownload.bas's download folder (see GetDownloadFolder) -- shared on
    ' purpose, so uploaded and downloaded files land together by default, same as the
    ' FreeCAD macros.
    Dim targetFolder As String
    targetFolder = AskTargetFolder(T("PromptTargetFolder"), T("TitleTargetFolder"))
    If targetFolder = "" Then
        LogLine "Target folder prompt cancelled -- done."
        Exit Function
    End If
    EnsureDirectory targetFolder
    SetDownloadFolder targetFolder

    On Error GoTo Failed

    ' Step 1: assembly component tree -- offer to auto-detect/send new components first
    ' (leaves-first), before deciding anything about the top-level document itself. See
    ' file header / ProcessAssemblyTree for the one-browser-tab-at-a-time ticket flow used
    ' for each new component. Each new component gets its own local Save As (see
    ' RenameAndUpload) BEFORE this function returns, so by the time the top-level document
    ' below is itself saved, any of its references to a just-processed component already
    ' point at the new, PDM-named path.
    Dim edgesForTop As New Collection
    Dim lockedComponents As New Collection
    gTopPresetItemId = ""
    gTopPresetStep = False
    gTopPresetPdf = False
    gLockedShown = False
    gProgressStarted = False
    If itemTypeGuess = "assembly" Then
        If ProcessAssemblyTree(swModel, edgesForTop, targetFolder, lockedComponents) Then
            LogLine "Cancelled during assembly tree processing -- done."
            Exit Function
        End If
    End If

    ' Pojedyncza czesc (albo zlozenie bez komponentow) nie przeszla przez drzewo, wiec lista
    ' postepu jeszcze nie istnieje -- bez tego panel w przegladarce w ogole sie nie
    ' pokazywal, a odhaczenie dokumentu na koncu trafialo w nicosc. Jedna pozycja wystarczy.
    If Not gProgressStarted Then
        Dim singleKeys As New Collection
        Dim singleLabels As New Collection
        singleKeys.Add TOP_DOCUMENT_PROGRESS_KEY
        singleLabels.Add ProgressLabelFor(filePath)
        ProgressStart "upload", singleKeys, singleLabels
    End If
    ProgressMark TOP_DOCUMENT_PROGRESS_KEY, "active"

    Dim linkedItemId As String
    linkedItemId = GetLinkedItemIdOn(swModel)

    If linkedItemId <> "" Then
        If Not ItemStillExists(linkedItemId) Then
            LogLine "Linked PDM item " & linkedItemId & " no longer exists on the server (deleted?) -- clearing the stale local link, treating this document as not yet linked."
            SetLinkedItemOn swModel, "", "", ""
            MsgBoxFront T("StaleLinkCleared"), vbInformation, T("AppTitle")
            linkedItemId = ""
        End If
    End If

    Dim resultInfo As Object

    If linkedItemId <> "" Then
        ' Already linked -- SolidWorks knows the target with certainty (Custom Property),
        ' no browser round-trip needed. Whether to export STEP/PDF is asked here as two
        ' plain native Yes/No questions instead -- unlike the per-component assembly tree
        ' walk (see file header), this happens ONCE per run for a single document, so a
        ' couple of native prompts is not the "opening N popups" problem that drove the
        ' assembly components over to the browser ticket flow.
        '
        ' Shows the LINKED ITEM'S OWN number/name in the confirmation, not just a generic
        ' "already linked?" question -- SolidWorks's native "Save As" (done manually by the
        ' user, not through this macro) COPIES Custom Properties along with everything else:
        ' Save-As'ing an already-linked part to start a genuinely DIFFERENT part would
        ' silently inherit the old EPDM_ItemId, and without this the user would have no
        ' way to notice before overwriting the WRONG item's content with the new part's
        ' file. Falls back to the generic wording if this lookup itself fails (a transient
        ' error) -- the item's own existence was already confirmed moments ago above via
        ' ItemStillExists.
        Dim linkedItemInfo As Object
        On Error Resume Next
        Set linkedItemInfo = ApiGet("/items/" & linkedItemId)
        On Error GoTo 0

        Dim confirmText As String
        If Not linkedItemInfo Is Nothing Then
            confirmText = T("AlreadyLinkedConfirmPrefix") & JsonGetLong(linkedItemInfo, "itemNumber", 0) & _
                          " (" & JsonGetString(linkedItemInfo, "fileName", "") & ")" & T("AlreadyLinkedConfirmSuffix")
        Else
            confirmText = T("AlreadyLinkedConfirm")
        End If

        Dim confirmUpdate As VbMsgBoxResult
        Dim usePreset As Boolean
        usePreset = (gTopPresetItemId <> "" And gTopPresetItemId = linkedItemId)
        If usePreset Then
            confirmUpdate = vbYes
        Else
            confirmUpdate = MsgBoxFront(confirmText, vbYesNo + vbQuestion, T("AppTitle"))
        End If
        If confirmUpdate <> vbYes Then Exit Function

        Set resultInfo = PushToExistingItem(swModel, linkedItemId, filePath, targetFolder)
        ' STEP/PDF export questions asked ONLY AFTER PushToExistingItem's own status/
        ' revision gate has already passed -- it internally asks "create a new revision?"
        ' for a "wydany" item (Nothing back if declined) and hard-blocks "sprawdzany"
        ' entirely (also Nothing back). Asking export questions BEFORE that, as this used
        ' to, risked the user answering "yes, export STEP" for an item whose revision they
        ' then decline, or one that turns out blocked -- an answer to a question for an
        ' operation that then never happens.
        If Not resultInfo Is Nothing Then
            ' Defaults match the browser checkboxes' own defaults (STEP on, PDF off) via
            ' vbDefaultButton1/2 -- Enter alone picks the same answer the browser form
            ' would start with.
            Dim nativeExportStep As Boolean
            If usePreset Then
                nativeExportStep = gTopPresetStep
            Else
                nativeExportStep = (MsgBoxFront(T("ExportStepPrompt"), vbYesNo + vbQuestion + vbDefaultButton1, T("AppTitle")) = vbYes)
            End If
            ' No PDF question for a part or assembly: the PDF slot holds the drawing, which
            ' is uploaded from the drawing document itself (see UploadPdfAttachment).
            Dim nativeExportPdf As Boolean
            nativeExportPdf = False

            If nativeExportStep Then UploadStepAttachment swModel, linkedItemId, JsonGetLong(resultInfo, "itemNumber", 0), JsonGetString(resultInfo, "name", ""), JsonGetLong(resultInfo, "revision", 1)
            If nativeExportPdf Then UploadPdfAttachment swModel, linkedItemId, JsonGetLong(resultInfo, "itemNumber", 0), JsonGetString(resultInfo, "name", ""), JsonGetLong(resultInfo, "revision", 1)
        End If
    Else
        ' Not yet linked -- "new item vs duplicate vs attach to existing" is decided in
        ' the browser, not locally, exactly like upload.py (FreeCAD)'s
        ' submit_via_browser. See BuildBrowserCreateUrl/WaitForTicket above.
        Dim ticket As String
        ticket = NewGuid()
        ' Po komponentach zlozenia karta tego biegu juz jest otwarta i wlasnie podjela ich
        ' formularze -- glowny dokument trafia do niej tak samo. Wczesniej szedl zawsze
        ' przez nowa karte, wiec po ostatnim komponencie wyskakiwala druga karta tylko po
        ' to, zeby wypelnic formularz zlozenia (zgloszone przez uzytkownika). Przy
        ' pojedynczym pliku karty jeszcze nie ma i PublishCadRequest od razu oddaje False.
        If Not PublishCadRequest(ticket, defaultName, ItemTypeOf(swModel), MaterialNameOf(swModel), DocumentSizeOf(swModel)) Then
            OpenUrlInBrowser BuildBrowserCreateUrl(ticket, defaultName, MaterialNameOf(swModel), DocumentSizeOf(swModel), ItemTypeOf(swModel))
        End If

        Dim ticketData As Object
        Set ticketData = WaitForTicket(ticket)
        If ticketData Is Nothing Then
            If Not gCancelledFromBrowser Then MsgBoxFront T("CancelledNothingSent"), vbInformation, T("AppTitle")
            LogLine "=== Finished: browser ticket cancelled/timed out ==="
            Exit Function
        End If

        Dim exportStep As Boolean
        exportStep = True
        If ticketData.Exists("exportStep") Then
            If Not IsNull(ticketData.Item("exportStep")) Then exportStep = CBool(ticketData.Item("exportStep"))
        End If

        Dim exportPdf As Boolean
        exportPdf = False
        If ticketData.Exists("exportPdf") Then
            If Not IsNull(ticketData.Item("exportPdf")) Then exportPdf = CBool(ticketData.Item("exportPdf"))
        End If

        Dim ticketItemId As String
        ticketItemId = JsonGetString(ticketData, "itemId", "")

        Dim isExisting As Boolean
        isExisting = False
        If ticketData.Exists("existing") Then
            If ticketData.Item("existing") = True Then isExisting = True
        End If

        If isExisting Then
            Set resultInfo = PushToExistingItem(swModel, ticketItemId, filePath, targetFolder)
            If resultInfo Is Nothing Then
                MsgBoxFront T("CancelledNothingSent"), vbInformation, T("AppTitle")
                LogLine "=== Finished: existing item declined a new revision ==="
                Exit Function
            End If
            linkedItemId = ticketItemId
            If exportStep Then UploadStepAttachment swModel, ticketItemId, JsonGetLong(resultInfo, "itemNumber", 0), JsonGetString(resultInfo, "name", ""), JsonGetLong(resultInfo, "revision", 1)
            If exportPdf Then UploadPdfAttachment swModel, ticketItemId, JsonGetLong(resultInfo, "itemNumber", 0), JsonGetString(resultInfo, "name", ""), JsonGetLong(resultInfo, "revision", 1)
        Else
            ' New item -- it already exists server-side (the browser called POST /nodes
            ' with this ticket), so finish DIRECTLY with the file upload; creating another
            ' item here through the API would create a SECOND item.
            Dim ticketItemNumber As Long
            ticketItemNumber = JsonGetLong(ticketData, "itemNumber", 0)
            Dim ticketName As String
            ticketName = JsonGetString(ticketData, "name", defaultName)

            RenameAndUpload swModel, filePath, ticketItemId, ticketItemNumber, ticketName, 1, targetFolder
            linkedItemId = ticketItemId
            Set resultInfo = CreateObject("Scripting.Dictionary")
            resultInfo.Add "itemId", ticketItemId
            resultInfo.Add "itemNumber", ticketItemNumber
            resultInfo.Add "name", ticketName
            resultInfo.Add "revision", 1
            ' ePDM-uk: revision 1 of a new item is R1, Y1 or G1 -- the phase was chosen in the browser.
            resultInfo.Add "revisionLabel", RevisionLabelFor(ticketItemId, 1)
            If exportStep Then UploadStepAttachment swModel, ticketItemId, ticketItemNumber, ticketName, 1
            If exportPdf Then UploadPdfAttachment swModel, ticketItemId, ticketItemNumber, ticketName, 1
        End If
    End If

    ' Step 3: attach components discovered in step 1 under THIS element, now that it has
    ' an item id -- regardless of whether it was brand new or already existing.
    If Not resultInfo Is Nothing Then
        ' Before attaching CURRENT relations below, check whether PDM still has relations to
        ' children no longer in the local assembly structure (removed from the tree since
        ' the last upload) -- see SyncStaleChildren.
        Dim localTopChildIds As Object
        Set localTopChildIds = CreateObject("Scripting.Dictionary")
        Dim edgeTopPre As Variant
        For Each edgeTopPre In edgesForTop
            If Not localTopChildIds.Exists(edgeTopPre(0)) Then localTopChildIds.Add edgeTopPre(0), True
        Next edgeTopPre
        SyncStaleChildren linkedItemId, localTopChildIds

        Dim edgeVariant As Variant
        For Each edgeVariant In edgesForTop
            Dim topRelErr As String
            topRelErr = ""
            On Error Resume Next
            Err.Clear
            ApiPostJson "/items/" & linkedItemId & "/children", "{""childId"":" & JsonStr(edgeVariant(0)) & ",""quantity"":" & edgeVariant(1) & "}"
            If Err.Number <> 0 Then topRelErr = Err.Description
            On Error GoTo 0
            If topRelErr <> "" Then
                MsgBoxFront T("FailedToAttachSubComponent") & topRelErr, vbExclamation, T("AppTitle")
            ElseIf edgeVariant(2) Then
                ' Newly created purely as a leaves-first side effect of this upload (see
                ' ProcessAssemblyTree's "newlyCreatedPaths") -- now properly nested under
                ' THIS document, hide it from the project root. Left visible if the attach
                ' above failed, so it can still be found and fixed manually.
                On Error Resume Next
                ApiPatchJson "/items/" & edgeVariant(0) & "/visibility", "{""showInTree"":false}"
                On Error GoTo 0
            End If
        Next edgeVariant
    End If

    If Not resultInfo Is Nothing Then
        ' Redundant final refresh -- RenameAndUpload (called by whichever path produced
        ' resultInfo above) already set and saved this same Custom Property BEFORE
        ' uploading, so the file actually sent to the server already carries it. Kept here
        ' as cheap insurance for the top-level document specifically.
        SetLinkedItemOn swModel, linkedItemId, CStr(JsonGetLong(resultInfo, "itemNumber", 0)), JsonGetString(resultInfo, "name", "")
        LogLine "=== Finished successfully: item #" & JsonGetLong(resultInfo, "itemNumber", 0) & _
                ", revision " & JsonGetString(resultInfo, "revisionLabel", "A") & " ==="

        ' Bez okna "wyslano element nr X". Raport z calego biegu sklada teraz serwer przy
        ' POST /api/progress/finish i zostawia go jako powiadomienie w przegladarce -- tam,
        ' gdzie czlowiek i tak patrzy, bo fokus po wysylce wraca do karty. Okno powstawalo
        ' ZA przegladarka i wisialo, czekajac na klikniecie, ktorego nikt nie widzial
        ' (zgloszone z praktyki). Numer elementu i rewizja zostaja w logu ponizej.
        '
        ' JEDEN wyjatek: komponenty juz podpiete do PDM, ktore maja status "sprawdzany" albo
        ' "wydany". Takich makro NIGDY nie aktualizuje, wiec jesli ktos zmienil taki plik
        ' lokalnie, jego zmiana NIE poszla na serwer -- a tego raport z listy plikow nie
        ' powie, bo z jego punktu widzenia nic sie nie wydarzylo. To warto zatrzymac przed
        ' oczami i dlatego dla tego jednego przypadku okno zostaje.
        If lockedComponents.Count > 0 And Not gLockedShown Then
            Dim lockedTail As String
            lockedTail = ""
            Dim lockedLine As Variant
            For Each lockedLine In lockedComponents
                lockedTail = lockedTail & "- " & lockedLine & vbCrLf
            Next lockedLine
            MsgBoxFront T("LockedComponentsTailPrefix") & lockedComponents.Count & _
                   T("LockedComponentsTailSuffix") & vbCrLf & lockedTail & vbCrLf & _
                   T("RunLogPrefix") & LogFilePath(), vbExclamation, T("AppTitle")
        End If
    Else
        LogLine "=== Finished without uploading (cancelled or no new revision) ==="
    End If
    Set UploadPartOrAssemblyDoc = resultInfo
    Exit Function

Failed:
    LogLine "=== ERROR (" & Err.Number & "): " & Err.Description & " ==="
    If Err.Number = ERR_AUTH Then
        MsgBoxFront T("SessionExpiredPrompt") & vbCrLf & vbCrLf & _
               T("RunLogPrefix") & LogFilePath(), vbExclamation, T("AppTitle")
        SetSessionToken ""
    Else
        MsgBoxFront T("ErrorPrefix") & Err.Description & vbCrLf & vbCrLf & T("RunLogPrefix") & LogFilePath(), vbCritical, T("AppTitle")
    End If
End Function

' Separate Sub -- can be bound to your own toolbar button/shortcut to log out of ePDM
' without running the whole upload flow (the next run of "main" will ask to log in again).
' Log in by approving it in the browser (ePDM servers from 0.9, DeviceLoginEndpoints on the
' server): the macro never sees the password and gets its own macro token, listed and revocable
' under Settings > Users. Meant for a toolbar button: Tools > Customize > Commands > Macro, this
' .swp, procedure LoginInBrowser. A VBA macro cannot wait in the background while a message is
' open, so it asks to click OK once the sign-in is allowed, then checks for a few seconds.
Sub LoginInBrowser()
    If BrowserLogin() = -1 Then MsgBoxFront T("BrowserLoginOldServer"), vbExclamation, T("AppTitle")
End Sub

' The sign-in through the browser (ePDM 0.9): asks for the server address, opens ePDM
' with a code, waits until the person allowed it there, and stores this macro's token.
' 1 = signed in, 0 = cancelled or failed (already said why), -1 = a server before 0.9, which
' has no browser sign-in. Used by LoginInBrowser and by EnsureLoggedIn, so a missing or
' expired login is renewed in the browser, not with a password typed into SolidWorks.
Function BrowserLogin() As Long
    BrowserLogin = 0
    Dim server As String
    server = InputBox(T("BrowserLoginServer"), T("AppTitle"), GetBaseUrl())
    If Trim(server) = "" Then Exit Function
    server = Trim(server)
    If Right(server, 1) = "/" Then server = Left(server, Len(server) - 1)
    If InStr(server, "://") = 0 Then server = "http://" & server
    If LCase(Right(server, 4)) <> "/api" Then server = server & "/api"

    Dim http As Object
    On Error GoTo NetErr
    Set http = NewHttpRequest()
    http.Open "POST", server & "/auth/device/start", False
    http.setRequestHeader "Content-Type", "application/json"
    http.send "{""client"":" & JsonStr("ePDM for SolidWorks") & "}"
    On Error GoTo 0
    LogLine "POST /auth/device/start -> " & http.Status
    ' A server before 0.9 has no such route: 404, or 401 where its login check answers
    ' before routing (seen locally). From 0.9 the route needs no login, so 401 means old.
    If http.Status = 404 Or http.Status = 401 Then
        BrowserLogin = -1
        Exit Function
    End If
    If http.Status <> 200 Then
        MsgBoxFront T("LoginFailedPrefix") & http.responseText, vbExclamation, T("AppTitle")
        Exit Function
    End If

    Dim start As Object, deviceCode As String, userCode As String
    Set start = JsonParse(http.responseText)
    deviceCode = JsonGetString(start, "deviceCode", "")
    userCode = JsonGetString(start, "userCode", "")
    OpenUrlInBrowser Left(server, Len(server) - 4) & JsonGetString(start, "verificationPath", "")

    Dim httpStatus As Long, i As Long
    Do
        If MsgBoxFront(Replace(T("BrowserLoginWait"), "{code}", userCode), vbOKCancel + vbInformation, T("AppTitle")) <> vbOK Then Exit Function
        For i = 1 To 10
            On Error GoTo NetErr
            Set http = NewHttpRequest()
            http.Open "POST", server & "/auth/device/token", False
            http.setRequestHeader "Content-Type", "application/json"
            http.send "{""deviceCode"":" & JsonStr(deviceCode) & "}"
            On Error GoTo 0
            httpStatus = http.Status
            If httpStatus <> 202 Then Exit For
            Sleep 1000
        Next i
    Loop While httpStatus = 202
    LogLine "POST /auth/device/token -> " & httpStatus

    If httpStatus <> 200 Then
        MsgBoxFront T("LoginFailedPrefix") & http.responseText, vbExclamation, T("AppTitle")
        Exit Function
    End If
    Dim user As Object, displayName As String
    Set user = JsonParse(http.responseText)
    displayName = JsonGetString(user, "displayName", JsonGetString(user, "username", ""))
    SetBaseUrl server
    SetSessionToken JsonGetString(user, "sessionToken", "")
    SetSavedDisplayName displayName
    MsgBoxFront Replace(T("BrowserLoginDone"), "{name}", displayName), vbInformation, T("AppTitle")
    BrowserLogin = 1
    Exit Function
NetErr:
    MsgBoxFront T("NoConnectionPrefix") & server & ": " & Err.Description, vbExclamation, T("AppTitle")
End Function

Sub Logout()
    ApiLogout
    MsgBoxFront T("LoggedOutMessage"), vbInformation, T("AppTitle")
End Sub

' ============================================================================
' ePDM: category (EPDM_category) and kind (EPDM_Type) of a Part/Assembly.
'
' The same value lives in two places -- the file property and the item in ePDM (card ->
' "Category" / "Kind"). On every upload of the CAD file:
'   * only ePDM has a value  -> it is written into the file;
'   * only the file has one  -> it is sent to ePDM (if it is a known category / a valid kind);
'   * both differ            -> the user chooses: Yes = file wins, No = ePDM wins.
'     A kind ePDM no longer lets change (item has files in the dedicated slots, or is not
'     "In progress") is simply written back into the file.
' Nothing here stops the upload: errors are logged and the step is skipped.
' ============================================================================

Private Function UniText(ByVal codes As String) As String
    Dim parts() As String, i As Long, r As String
    parts = Split(codes, ",")
    For i = LBound(parts) To UBound(parts)
        r = r & ChrW(CLng(parts(i)))
    Next i
    UniText = r
End Function

' Ukrainian label written into EPDM_Type for a stored kind (properties.rodzaj).
Function KindLabelFor(ByVal rodzaj As String) As String
    Select Case rodzaj
        Case "Wykonywana", "Wykonywane": KindLabelFor = UniText("1042,1080,1075,1086,1090,1086,1074,1083,1102,1074,1072,1085,1072")
        Case "Zakupowa", "Zakupowe": KindLabelFor = UniText("1055,1086,1082,1091,1087,1085,1072")
        Case "Normalia": KindLabelFor = UniText("1057,1090,1072,1085,1076,1072,1088,1090,1085,1080,1081,32,1074,1080,1088,1110,1073")
        Case "Klienta": KindLabelFor = UniText("1044,1072,1074,1072,1083,1100,1085,1080,1094,1100,1082,1072")
        Case Else: KindLabelFor = ""
    End Select
End Function

' English name of a stored kind -- for MsgBox texts, which must stay ASCII.
Private Function KindEnglishFor(ByVal rodzaj As String) As String
    Select Case rodzaj
        Case "Wykonywana", "Wykonywane": KindEnglishFor = "Manufactured"
        Case "Zakupowa", "Zakupowe": KindEnglishFor = "Purchased"
        Case "Normalia": KindEnglishFor = "Standard part"
        Case "Klienta": KindEnglishFor = "Customer-supplied"
        Case Else: KindEnglishFor = rodzaj
    End Select
End Function

' Stored kind for the text found in EPDM_Type: the Ukrainian label, the English name or the
' stored value itself, any letter case. "" = not a kind (or Standard part on an assembly).
Function KindFromText(ByVal rawText As String, ByVal isAssembly As Boolean) As String
    Dim t As String, base As String
    t = LCase(Trim(rawText))
    KindFromText = ""
    If Len(t) = 0 Then Exit Function
    base = ""
    If t = LCase(KindLabelFor("Wykonywana")) Or t = "manufactured" Or t = "wykonywana" Or t = "wykonywane" Then base = "M"
    If t = LCase(KindLabelFor("Zakupowa")) Or t = "purchased" Or t = "zakupowa" Or t = "zakupowe" Then base = "P"
    If t = LCase(KindLabelFor("Normalia")) Or t = "standard" Or t = "standard part" Or t = "normalia" Then base = "S"
    If t = LCase(KindLabelFor("Klienta")) Or t = "customer-supplied" Or t = "client" Or t = "client's" Or t = "klienta" Then base = "C"
    Select Case base
        Case "M": KindFromText = IIf(isAssembly, "Wykonywane", "Wykonywana")
        Case "P": KindFromText = IIf(isAssembly, "Zakupowe", "Zakupowa")
        Case "S": If Not isAssembly Then KindFromText = "Normalia"
        Case "C": KindFromText = "Klienta"
    End Select
End Function

' Canonical category code from the ePDM catalog for the text found in EPDM_category ("met",
' "MET - sheet metal" -> "MET"); "" when the catalog does not know it.
Private Function CategoryCodeFromText(ByVal categories As Object, ByVal rawText As String) As String
    CategoryCodeFromText = ""
    If categories Is Nothing Then Exit Function
    Dim t As String, p As Long
    t = Trim(rawText)
    p = InStr(t, " ")
    If p > 0 Then t = Left(t, p - 1)
    If Len(t) = 0 Then Exit Function
    Dim c As Variant
    For Each c In categories
        If LCase(JsonGetString(c, "code", "")) = LCase(t) Then
            CategoryCodeFromText = JsonGetString(c, "code", "")
            Exit Function
        End If
    Next c
End Function

Private Function ReadFileProp(ByVal mgr As Object, ByVal propName As String) As String
    Dim v As String, r As String
    On Error Resume Next
    mgr.Get4 propName, False, v, r
    On Error GoTo 0
    ReadFileProp = Trim(v)
End Function

Private Sub WriteFileProp(ByVal mgr As Object, ByVal propName As String, ByVal value As String)
    On Error Resume Next
    Err.Clear
    mgr.Add3 propName, SW_CUSTOM_INFO_TEXT, value, SW_CUSTOM_PROPERTY_REPLACE
    If Err.Number <> 0 Then
        LogLine "SyncClassification: could not write " & propName & " (" & Err.Description & ")."
    Else
        LogLine "SyncClassification: " & propName & " written from ePDM."
    End If
    On Error GoTo 0
End Sub

Private Function PatchItemProperty(ByVal itemId As String, ByVal key As String, ByVal value As String) As Boolean
    On Error Resume Next
    Err.Clear
    ApiPatchJson "/items/" & itemId & "/properties", "{" & JsonStr(key) & ":" & JsonStr(value) & "}"
    If Err.Number <> 0 Then
        LogLine "SyncClassification: PATCH " & key & "=" & value & " refused (" & Err.Description & ")."
        PatchItemProperty = False
    Else
        LogLine "SyncClassification: " & key & "=" & value & " saved in ePDM."
        PatchItemProperty = True
    End If
    Err.Clear
    On Error GoTo 0
End Function

Sub SyncClassificationOn(ByVal model As Object, ByVal itemId As String)
    If model Is Nothing Then Exit Sub
    If Len(itemId) = 0 Then Exit Sub
    Dim item As Object, props As Object, categories As Object
    On Error Resume Next
    Err.Clear
    Set item = ApiGet("/items/" & itemId)
    If Err.Number <> 0 Or item Is Nothing Then
        LogLine "SyncClassification: GET /items/" & itemId & " failed (" & Err.Description & ") -- skipped."
        Exit Sub
    End If
    Set props = JsonChild(item, "properties")
    Err.Clear
    Set categories = ApiGet("/item-categories")
    If Err.Number <> 0 Then
        LogLine "SyncClassification: GET /item-categories failed (" & Err.Description & ") -- category skipped."
        Set categories = Nothing
    End If
    Err.Clear
    On Error GoTo 0

    Dim mgr As Object
    Set mgr = GetCustPropMgrOn(model)
    Dim isAssembly As Boolean
    isAssembly = (JsonGetString(item, "itemType", "") = "assembly")

    ' --- category ---------------------------------------------------------
    Dim pdmCat As String, fileCatText As String, fileCat As String
    pdmCat = JsonGetString(props, "category", "")
    fileCatText = ReadFileProp(mgr, CUSTPROP_CATEGORY)
    If Not categories Is Nothing Then
        fileCat = CategoryCodeFromText(categories, fileCatText)
        If Len(fileCatText) > 0 And Len(fileCat) = 0 Then
            LogLine "SyncClassification: " & CUSTPROP_CATEGORY & "=""" & fileCatText & """ is not in the ePDM catalog."
            MsgBoxFront T("CategoryUnknownPrefix") & fileCatText & T("CategoryUnknownSuffix"), vbExclamation, T("AppTitle")
        End If
        If Len(pdmCat) > 0 And Len(fileCat) = 0 Then
            WriteFileProp mgr, CUSTPROP_CATEGORY, pdmCat
        ElseIf Len(pdmCat) = 0 And Len(fileCat) > 0 Then
            If PatchItemProperty(itemId, "category", fileCat) Then WriteFileProp mgr, CUSTPROP_CATEGORY, fileCat
        ElseIf Len(pdmCat) > 0 And LCase(pdmCat) <> LCase(fileCat) Then
            If MsgBoxFront(T("CategoryConflictPrefix") & fileCat & T("ConflictInPdm") & pdmCat & T("ConflictQuestion"), vbYesNo + vbQuestion, T("AppTitle")) = vbYes Then
                If Not PatchItemProperty(itemId, "category", fileCat) Then WriteFileProp mgr, CUSTPROP_CATEGORY, pdmCat
            Else
                WriteFileProp mgr, CUSTPROP_CATEGORY, pdmCat
            End If
        ElseIf Len(pdmCat) > 0 And fileCatText <> pdmCat Then
            ' Same code, other spelling ("met" / "MET - ...") -- normalised to the catalog code.
            WriteFileProp mgr, CUSTPROP_CATEGORY, pdmCat
        End If
    End If

    ' --- kind -------------------------------------------------------------
    Dim pdmKind As String, fileKindText As String, fileKind As String
    pdmKind = JsonGetString(props, "rodzaj", "")
    fileKindText = ReadFileProp(mgr, CUSTPROP_TYPE)
    fileKind = KindFromText(fileKindText, isAssembly)
    If Len(fileKindText) > 0 And Len(fileKind) = 0 Then
        LogLine "SyncClassification: " & CUSTPROP_TYPE & " in the file is not a valid kind here -- ePDM value kept."
    End If
    If Len(pdmKind) > 0 And Len(fileKind) = 0 Then
        WriteFileProp mgr, CUSTPROP_TYPE, KindLabelFor(pdmKind)
    ElseIf Len(pdmKind) = 0 And Len(fileKind) > 0 Then
        If PatchItemProperty(itemId, "rodzaj", fileKind) Then WriteFileProp mgr, CUSTPROP_TYPE, KindLabelFor(fileKind)
    ElseIf Len(pdmKind) > 0 And pdmKind <> fileKind Then
        Dim kindLocked As Boolean
        kindLocked = (LCase(JsonGetString(item, "kindLocked", "False")) = "true") Or (JsonGetString(item, "status", "w_pracy") <> "w_pracy")
        If kindLocked Then
            LogLine "SyncClassification: the kind in ePDM can no longer change -- " & CUSTPROP_TYPE & " set from ePDM."
            WriteFileProp mgr, CUSTPROP_TYPE, KindLabelFor(pdmKind)
        ElseIf MsgBoxFront(T("KindConflictPrefix") & KindEnglishFor(fileKind) & T("ConflictInPdm") & KindEnglishFor(pdmKind) & T("ConflictQuestion"), vbYesNo + vbQuestion, T("AppTitle")) = vbYes Then
            If PatchItemProperty(itemId, "rodzaj", fileKind) Then
                WriteFileProp mgr, CUSTPROP_TYPE, KindLabelFor(fileKind)
            Else
                WriteFileProp mgr, CUSTPROP_TYPE, KindLabelFor(pdmKind)
            End If
        Else
            WriteFileProp mgr, CUSTPROP_TYPE, KindLabelFor(pdmKind)
        End If
    ElseIf Len(pdmKind) > 0 And fileKindText <> KindLabelFor(pdmKind) Then
        ' Same kind, other spelling ("Purchased", "zakupowa") -- normalised to the label.
        WriteFileProp mgr, CUSTPROP_TYPE, KindLabelFor(pdmKind)
    End If
End Sub
