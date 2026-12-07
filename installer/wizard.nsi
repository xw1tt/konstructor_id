; Мастер установки «Конструктора ИД» (0.52.13): приветствие → папка → установка → «Готово», как у установщиков
; Tauri (NSIS). Саму установку (сертификат, надстройка Excel, автозапуск сервера, ярлыки, удаление) делает установщик на
; Go — он лежит внутри и запускается с ключами /wizard /dir=<папка>.
;
;   makensis -DVERSION=0.52.13 -DENGINE=<setup-engine.exe> -DICON=<app.ico> -DOUTFILE=<KonstruktorID-Setup.exe> wizard.nsi

Unicode true
ManifestDPIAware true
RequestExecutionLevel user
SetCompressor /SOLID lzma

!include "MUI2.nsh"
!include "LogicLib.nsh"

!define APP "Конструктор ИД"
!define UNINST_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\KonstruktorID"

Name "${APP} ${VERSION}"
Caption "Установка — ${APP} ${VERSION}"
BrandingText "${APP} ${VERSION}"
OutFile "${OUTFILE}"
InstallDir "$LOCALAPPDATA\Programs\KonstruktorID"
InstallDirRegKey HKCU "${UNINST_KEY}" "InstallLocation"
ShowInstDetails nevershow

VIProductVersion "${VERSION}.0"
VIAddVersionKey /LANG=1049 "ProductName" "${APP}"
VIAddVersionKey /LANG=1049 "FileDescription" "Установка — ${APP}"
VIAddVersionKey /LANG=1049 "FileVersion" "${VERSION}"
VIAddVersionKey /LANG=1049 "ProductVersion" "${VERSION}"
VIAddVersionKey /LANG=1049 "LegalCopyright" "${APP}"

!define MUI_ICON "${ICON}"
!define MUI_ABORTWARNING
!define MUI_ABORTWARNING_TEXT "Прервать установку «${APP}»?"

!define MUI_WELCOMEPAGE_TITLE "Установка «${APP}» ${VERSION}"
!define MUI_WELCOMEPAGE_TEXT "Мастер установит «${APP}» — надстройку Excel и окно программы для исполнительной документации.$\r$\n$\r$\nПеред установкой закройте Excel.$\r$\n$\r$\nПрава администратора не нужны. Если программа уже установлена, она обновится: книги Excel и данные (сканы, шаблоны, справочник) не изменятся.$\r$\n$\r$\nНажмите «Далее»."
!insertmacro MUI_PAGE_WELCOME

!define MUI_DIRECTORYPAGE_TEXT_TOP "Программа будет установлена в указанную папку. Чтобы выбрать другую, нажмите «Обзор…».$\r$\n$\r$\nВыбирайте папку в своём профиле или на диске D: — в «Program Files» без прав администратора установить нельзя. Данные программы всегда хранятся в %LOCALAPPDATA%\KonstruktorID."
!insertmacro MUI_PAGE_DIRECTORY

!insertmacro MUI_PAGE_INSTFILES

!define MUI_FINISHPAGE_TITLE "«${APP}» ${VERSION} установлен"
!define MUI_FINISHPAGE_TEXT "Что дальше:$\r$\n$\r$\n1. Закройте Excel, если он открыт, и откройте снова.$\r$\n2. На вкладке «Главная» нажмите «${APP}» — справа откроется панель.$\r$\n3. Большое окно программы — ярлык «${APP}» на рабочем столе.$\r$\n$\r$\nСервер программы запускается сам при входе в Windows. Удалить программу — «Пуск» → «${APP}» → «Удалить» или «Установка и удаление программ»."
!define MUI_FINISHPAGE_RUN "$INSTDIR\KonstruktorID.exe"
!define MUI_FINISHPAGE_RUN_TEXT "Открыть окно программы"
!define MUI_FINISHPAGE_NOREBOOTSUPPORT
!insertmacro MUI_PAGE_FINISH

!insertmacro MUI_LANGUAGE "Russian"

Section "Install"
  SetDetailsPrint textonly
  DetailPrint "Установка «${APP}» ${VERSION}… Если Windows спросит про сертификат «Konstruktor ID Local CA», нажмите «Да»."
  SetDetailsPrint none
  InitPluginsDir
  SetOutPath "$PLUGINSDIR"
  File "/oname=setup-engine.exe" "${ENGINE}"
  SetOutPath "$TEMP"
  ExecWait '"$PLUGINSDIR\setup-engine.exe" /wizard "/dir=$INSTDIR"' $0
  Delete "$PLUGINSDIR\setup-engine.exe"
  SetDetailsPrint textonly
  ${If} $0 == 2
    DetailPrint "Установка отменена."
    Abort "Установка отменена."
  ${ElseIf} $0 != 0
    DetailPrint "Установка не завершена (код $0)."
    MessageBox MB_ICONSTOP "Установка не завершена. Закройте Excel и запустите установщик ещё раз. Если ошибка повторится — пришлите разработчику текст предыдущего сообщения."
    Abort "Установка не завершена."
  ${EndIf}
  ; Папку могли уточнить (чужая непустая папка → подпапка KonstruktorID) — берём ту, куда установлено.
  ReadRegStr $1 HKCU "${UNINST_KEY}" "InstallLocation"
  ${If} $1 != ""
    StrCpy $INSTDIR $1
  ${EndIf}
  DetailPrint "Готово."
SectionEnd
