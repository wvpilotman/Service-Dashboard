Unicode true
!include MUI2.nsh
!include LogicLib.nsh
!include FileFunc.nsh
!define SRC "/home/claude/Church Stream Dashboard"
!define KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\GeorgeStreet"
Name "Edify"
OutFile "/home/claude/Edify Setup.exe"
InstallDir "$PROFILE\George Street"
InstallDirRegKey HKCU "Software\Blue Ridge Communications\George Street" "Folder"
RequestExecutionLevel user
SetCompressor /SOLID lzma
ManifestDPIAware true
BrandingText "Edify by Blue Ridge Communications"
VIProductVersion 1.42.2.0
VIAddVersionKey ProductName "Edify"
VIAddVersionKey CompanyName "Blue Ridge Communications LLC"
VIAddVersionKey LegalCopyright "Blue Ridge Communications LLC"
VIAddVersionKey FileDescription "Edify Setup"
VIAddVersionKey Comments "Edify by Blue Ridge Communications"
VIAddVersionKey FileVersion "1.42.2.0"
!define MUI_ICON edify.ico
!define MUI_UNICON edify.ico
!define MUI_WELCOMEFINISHPAGE_BITMAP side.bmp
!define MUI_UNWELCOMEFINISHPAGE_BITMAP side.bmp
!define MUI_HEADERIMAGE
!define MUI_HEADERIMAGE_RIGHT
!define MUI_HEADERIMAGE_BITMAP head.bmp
Var Old
Var Mutex
Var Bad
Var What
Var Done
!define MUI_WELCOMEPAGE_TITLE "Edify 1.42.2"
!define MUI_WELCOMEPAGE_TEXT "$What$\r$\n$\r$\nDo this when no service is running.$\r$\n$\r$\nEdify by Blue Ridge Communications"
!insertmacro MUI_PAGE_WELCOME
; No folder page: the Windows user's own folder is the one place other accounts cannot change.
!insertmacro MUI_PAGE_INSTFILES
!define MUI_FINISHPAGE_TITLE "Edify is $Done"
!define MUI_FINISHPAGE_TEXT "Open it any time with the Edify icon on the desktop."
!define MUI_FINISHPAGE_RUN "$INSTDIR\Service Dashboard.exe"
!define MUI_FINISHPAGE_RUN_TEXT "Open Edify now"
!define MUI_FINISHPAGE_SHOWREADME "$INSTDIR\READ ME FIRST.txt"
!define MUI_FINISHPAGE_SHOWREADME_TEXT "Show the setup steps"
!define MUI_FINISHPAGE_SHOWREADME_NOTCHECKED
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE English

!macro CLOSEAPP
  InitPluginsDir
  File "/oname=$PLUGINSDIR\gs.exe" "${SRC}/Service Dashboard.exe"
  ExecWait '"$PLUGINSDIR\gs.exe" /running' $0
  ${If} $0 = 0
    ExecWait '"$PLUGINSDIR\gs.exe" /live "$INSTDIR"' $0
    ${If} $0 = 1
      MessageBox MB_OK|MB_ICONSTOP "The church is live right now, so nothing was changed. End the stream, then run this again." /SD IDOK
      Abort
    ${EndIf}
    MessageBox MB_OKCANCEL|MB_ICONEXCLAMATION "Edify is open. Setup needs to close it.$\r$\n$\r$\nIf a service is running, press Cancel and do this later." /SD IDOK IDOK +2
    Abort
    ExecWait '"$PLUGINSDIR\gs.exe" /stop "$INSTDIR"' $0
    ${If} $0 <> 0
      MessageBox MB_OK|MB_ICONSTOP "Edify did not close. Close its black window, then run this again." /SD IDOK
      Abort
    ${EndIf}
  ${Else}
    ; the preacher's TV can still be up on its own while a slide show runs
    ExecWait '"$PLUGINSDIR\gs.exe" /stop "$INSTDIR"' $0
  ${EndIf}
!macroend

; The program can take a moment to let go of its own file after it closes.
!macro FREEEXE
  StrCpy $1 0
  ${Do}
    ${IfNot} ${FileExists} "$INSTDIR\Service Dashboard.exe"
      ${ExitDo}
    ${EndIf}
    ClearErrors
    Delete "$INSTDIR\Service Dashboard.exe"
    ${IfNot} ${Errors}
      ${ExitDo}
    ${EndIf}
    Sleep 300
    IntOp $1 $1 + 1
  ${LoopUntil} $1 > 40
  ${If} ${FileExists} "$INSTDIR\Service Dashboard.exe"
    Delete "$INSTDIR\old.exe"
    Rename "$INSTDIR\Service Dashboard.exe" "$INSTDIR\old.exe"
    Delete /REBOOTOK "$INSTDIR\old.exe"
  ${EndIf}
!macroend

Function .onInit
  ; one setup at a time; the program looks for this too, so it does not start half way through
  System::Call 'kernel32::CreateMutex(p 0, i 0, t "ServiceDashboardSetup") p .r1 ?e'
  Pop $0
  StrCpy $Mutex $1
  ${If} $0 = 183
    MessageBox MB_OK|MB_ICONEXCLAMATION "Edify is already being installed or updated. Give it a minute." /SD IDOK
    Abort
  ${EndIf}
  StrCpy $What "This installs Edify for George Street Church of Christ. Stream, the app that runs the service, is included."
  StrCpy $Done "installed"
  ReadRegStr $Old HKCU "${KEY}" "DisplayVersion"
  ${If} $Old != ""
    StrCpy $What "This updates version $Old to Edify 1.42.2. Edify is the new name of Service Dashboard.$\r$\n$\r$\nNothing is reset. Your service plans, settings, slides, songs, pamphlets, signs and YouTube sign-in all stay."
    StrCpy $Done "updated"
  ${EndIf}
FunctionEnd

!macro LETGO
  ${If} $Mutex <> 0
    System::Call 'kernel32::CloseHandle(p $Mutex)'
    StrCpy $Mutex 0
  ${EndIf}
!macroend

; Started by the Update button with /OPEN, so it opens the dashboard again, also if it could not finish.
Function REOPEN
  ${GetParameters} $R0
  ClearErrors
  ${GetOptions} $R0 "/OPEN" $R1
  ${IfNot} ${Errors}
    ExecWait '"$PLUGINSDIR\gs.exe" /running' $0
    ${If} $0 <> 0
      Exec '"$INSTDIR\Service Dashboard.exe"'
    ${EndIf}
  ${EndIf}
FunctionEnd
Function .onInstSuccess
  Call REOPEN
FunctionEnd
Function .onInstFailed
  !insertmacro LETGO
  Call REOPEN
FunctionEnd

Section
  !insertmacro CLOSEAPP
  ; a safety copy of the plans, and the version that was here, so the app can show what is new
  ${If} ${FileExists} "$INSTDIR\app\service.json"
    CopyFiles /SILENT "$INSTDIR\app\service.json" "$INSTDIR\app\service before update.json"
    ${If} $Old != ""
    ${AndIfNot} ${FileExists} "$INSTDIR\app\seen.txt"
      FileOpen $1 "$INSTDIR\app\seen.txt" w
      FileWrite $1 $Old
      FileClose $1
    ${EndIf}
  ${EndIf}
  ; this setup file is kept, so the app can go back to this version later
  CreateDirectory "$INSTDIR\Updates"
  ${If} $EXEPATH != "$INSTDIR\Updates\Service Dashboard Setup 1.42.2.exe"
    CopyFiles /SILENT "$EXEPATH" "$INSTDIR\Updates\Service Dashboard Setup 1.42.2.exe"
  ${EndIf}
  ; if the power goes out from here on, the program finds this and offers to finish the job
  CreateDirectory "$INSTDIR\app"
  FileOpen $1 "$INSTDIR\app\updating.txt" w
  FileWriteUTF16LE $1 "$INSTDIR\Updates\Service Dashboard Setup 1.42.2.exe"
  FileClose $1
  StrCpy $Bad 0
  ClearErrors
  SetOutPath "$INSTDIR"
  File "${SRC}/Start Dashboard.bat"
  File "${SRC}/READ ME FIRST.txt"
  File "${SRC}/Version history.txt"
  File "${SRC}/Desk sheet.pdf"
  File "${SRC}/Feedback form.pdf"
  File "/home/claude/George Street dashboard guide.pdf"
  SetOutPath "$INSTDIR\app"
  File "${SRC}/app/server.ps1"
  File "${SRC}/app/earlier.json"
  File "${SRC}/app/song-index.csv"
  File "${SRC}/app/home.html"
  File "${SRC}/app/index.html"
  File "${SRC}/app/pamphlet.html"
  File "${SRC}/app/signs.html"
  File "${SRC}/app/mixer.html"
  File "${SRC}/app/present.html"
  File "${SRC}/app/dvd.html"
  File "${SRC}/app/songs.html"
  File "${SRC}/app/bible-kjv.txt"
  File "${SRC}/app/bible-bsb.txt"
  File "${SRC}/app/bible-ylt.txt"
  File "${SRC}/app/bible-nheb.txt"
  File "${SRC}/app/bible-web.txt"
  File "${SRC}/app/bible-asv.txt"
  File "${SRC}/app/youtube.ps1"
  File "${SRC}/app/camera.html"
  File "${SRC}/app/welcome-start.jpg"
  SetOutPath "$INSTDIR\Media"
  File "${SRC}/Media/*.png"
  SetOutPath "$INSTDIR\Stream Deck buttons"
  File "${SRC}/Stream Deck buttons/*.png"
  ${If} ${Errors}
    StrCpy $Bad 1
  ${EndIf}
  ; the program itself goes last, so an old one is there to say so if this is cut short
  SetOutPath "$INSTDIR"
  ClearErrors
  File "/oname=new.exe" "${SRC}/Service Dashboard.exe"
  ${IfNot} ${Errors}
    !insertmacro FREEEXE
    ClearErrors
    Rename "$INSTDIR\new.exe" "$INSTDIR\Service Dashboard.exe"
  ${EndIf}
  ${If} ${Errors}
    StrCpy $Bad 1
  ${EndIf}
  CreateDirectory "$INSTDIR\Slides"
  CreateDirectory "$INSTDIR\Songs"
  CreateDirectory "$INSTDIR\Apps"
  SetOutPath "$INSTDIR"
  WriteUninstaller "$INSTDIR\Uninstall.exe"
  ; earlier versions were called George Street
  Delete "$INSTDIR\George Street.exe"
  Delete "$DESKTOP\George Street.lnk"
  Delete "$SMPROGRAMS\George Street\George Street.lnk"
  ; then Service Dashboard, until 1.42.0. The program file keeps that name inside, so startup, taskbar pins and older versions still find it
  Delete "$DESKTOP\Service Dashboard.lnk"
  Delete "$SMPROGRAMS\George Street\Service Dashboard.lnk"
  CreateShortcut "$DESKTOP\Edify.lnk" "$INSTDIR\Service Dashboard.exe" "" "$INSTDIR\Service Dashboard.exe" 0 SW_SHOWNORMAL "" "Edify by Blue Ridge Communications"
  CreateDirectory "$SMPROGRAMS\George Street"
  CreateShortcut "$SMPROGRAMS\George Street\Edify.lnk" "$INSTDIR\Service Dashboard.exe" "" "$INSTDIR\Service Dashboard.exe" 0 SW_SHOWNORMAL "" "Edify by Blue Ridge Communications"
  CreateShortcut "$SMPROGRAMS\George Street\George Street folder.lnk" "$INSTDIR"
  CreateShortcut "$SMPROGRAMS\George Street\Desk sheet.lnk" "$INSTDIR\Desk sheet.pdf"
  CreateShortcut "$SMPROGRAMS\George Street\Feedback form.lnk" "$INSTDIR\Feedback form.pdf"
  WriteRegStr HKCU "Software\Blue Ridge Communications\George Street" "Folder" "$INSTDIR"
  WriteRegStr HKCU "${KEY}" "DisplayName" "Edify"
  WriteRegStr HKCU "${KEY}" "DisplayVersion" "1.42.2"
  WriteRegStr HKCU "${KEY}" "Publisher" "Blue Ridge Communications LLC"
  WriteRegStr HKCU "${KEY}" "Comments" "Edify by Blue Ridge Communications"
  WriteRegStr HKCU "${KEY}" "URLInfoAbout" "https://blueridgecom.com"
  WriteRegStr HKCU "${KEY}" "DisplayIcon" "$INSTDIR\Service Dashboard.exe"
  WriteRegStr HKCU "${KEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "${KEY}" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegDWORD HKCU "${KEY}" "NoModify" 1
  WriteRegDWORD HKCU "${KEY}" "NoRepair" 1
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)' ; the new icon shows right away
  ${If} $Bad = 0
    Delete "$INSTDIR\app\updating.txt"
  ${Else}
    SetErrorLevel 3
    MessageBox MB_OK|MB_ICONSTOP "Some files could not be replaced. Restart the PC, then open Edify and let it finish." /SD IDOK
  ${EndIf}
  !insertmacro LETGO
SectionEnd

; Removes only the files setup put there. Plans, settings, slides, songs and added apps stay.
Section Uninstall
  !insertmacro CLOSEAPP
  !insertmacro FREEEXE
  Delete "$INSTDIR\Start Dashboard.bat"
  Delete "$INSTDIR\READ ME FIRST.txt"
  Delete "$INSTDIR\Version history.txt"
  Delete "$INSTDIR\Desk sheet.pdf"
  Delete "$INSTDIR\Feedback form.pdf"
  Delete "$INSTDIR\George Street dashboard guide.pdf"
  Delete "$INSTDIR\app\earlier.json"
  Delete "$INSTDIR\app\song-index.csv"
  Delete "$INSTDIR\app\server.ps1"
  Delete "$INSTDIR\app\home.html"
  Delete "$INSTDIR\app\index.html"
  Delete "$INSTDIR\app\pamphlet.html"
  Delete "$INSTDIR\app\signs.html"
  Delete "$INSTDIR\app\mixer.html"
  Delete "$INSTDIR\app\present.html"
  Delete "$INSTDIR\app\dvd.html"
  Delete "$INSTDIR\app\songs.html"
  Delete "$INSTDIR\app\bible-kjv.txt"
  Delete "$INSTDIR\app\bible-bsb.txt"
  Delete "$INSTDIR\app\bible-ylt.txt"
  Delete "$INSTDIR\app\bible-nheb.txt"
  Delete "$INSTDIR\app\bible-web.txt"
  Delete "$INSTDIR\app\bible-asv.txt"
  Delete "$INSTDIR\app\session.key"
  Delete "$INSTDIR\app\updating.txt"
  Delete "$INSTDIR\app\youtube.ps1"
  Delete "$INSTDIR\app\camera.html"
  Delete "$INSTDIR\app\welcome-start.jpg"
  Delete "$INSTDIR\Uninstall.exe"
  RMDir /r "$INSTDIR\Updates"
  RMDir /r "$INSTDIR\app\cards"
  RMDir "$INSTDIR\app"
  RMDir "$INSTDIR\Slides"
  RMDir "$INSTDIR\Songs"
  RMDir "$INSTDIR\Apps"
  RMDir "$INSTDIR"
  Delete "$DESKTOP\Edify.lnk"
  Delete "$SMPROGRAMS\George Street\Edify.lnk"
  Delete "$DESKTOP\Service Dashboard.lnk"
  Delete "$SMPROGRAMS\George Street\Service Dashboard.lnk"
  Delete "$SMPROGRAMS\George Street\George Street folder.lnk"
  Delete "$SMPROGRAMS\George Street\Desk sheet.lnk"
  Delete "$SMPROGRAMS\George Street\Feedback form.lnk"
  RMDir "$SMPROGRAMS\George Street"
  DeleteRegKey HKCU "${KEY}"
  DeleteRegKey HKCU "Software\Blue Ridge Communications\George Street"
  DeleteRegValue HKCU "Software\Microsoft\Windows\CurrentVersion\Run" "Service Dashboard"
  DeleteRegValue HKCU "Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run" "Service Dashboard"
  IfFileExists "$INSTDIR\*.*" 0 +2
    MessageBox MB_OK "Your plans, settings, slides and pictures were left in:$\r$\n$INSTDIR$\r$\n$\r$\nDelete that folder if you no longer need them." /SD IDOK
SectionEnd
