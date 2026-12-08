//go:build windows

// Установщик «Конструктора ИД» для Windows: без прав администратора, в профиль пользователя.
// Внутри (payload.zip): Node.js, сервер одним файлом, панель Excel, скрипты запуска.
//
//	KonstruktorID-Setup.exe             — установка или обновление
//	KonstruktorID-Setup.exe /uninstall  — удаление (так его вызывает «Установка и удаление программ»)
//	setup-engine.exe /wizard /dir=<папка> — из мастера установки (0.52.13, installer/wizard.nsi): без своих вопросов
//	                                      и окна «Готово»; код выхода 0 — установлено, 1 — ошибка, 2 — отменено
package main

import (
	"archive/zip"
	"bytes"
	"crypto/sha1"
	"crypto/tls"
	"crypto/x509"
	_ "embed"
	"encoding/base64"
	"encoding/hex"
	"encoding/pem"
	"fmt"
	"io"
	"net/http"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"syscall"
	"time"
	"unicode/utf16"
	"unsafe"
)

//go:embed payload.zip
var payload []byte

var version = "dev"

var opts options

const (
	appName   = "Конструктор ИД"
	windowExe = "KonstruktorID.exe" // окно программы (0.36)
	regUninst = `HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\KonstruktorID`
	regRun    = `HKCU\Software\Microsoft\Windows\CurrentVersion\Run`
	// Каталог надстроек в общей папке — для корпоративного Office (LTSC 2019/2021/2024), который не подхватывает
	// надстройки из WEF\Developer.
	catalogID    = "{6C3E1D2A-4B7F-4E21-9A0D-1D5B7C2E9F41}"
	regCatalog   = `HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\` + catalogID
	catalogShare = "KonstruktorID"
	regAddins    = `HKCU\Software\Microsoft\Office\16.0\WEF\Developer`
	serverURL    = "https://localhost:3443/addin/index.html"
	mbOK         = 0x00000000
	mbYesNo      = 0x00000004
	mbIconInfo   = 0x00000040
	mbIconWarn   = 0x00000030
	mbIconErr    = 0x00000010
	mbIconQ      = 0x00000020
	mbDefBtn2    = 0x00000100
	idYes        = 6
)

var (
	user32      = syscall.NewLazyDLL("user32.dll")
	messageBoxW = user32.NewProc("MessageBoxW")
)

func msg(text string, flags uintptr) int {
	if opts.wizard {
		flags |= 0x00040000 | 0x00010000 // MB_TOPMOST | MB_SETFOREGROUND — поверх окна мастера
	}
	t, _ := syscall.UTF16PtrFromString(text)
	c, _ := syscall.UTF16PtrFromString(appName)
	r, _, _ := messageBoxW.Call(0, uintptr(unsafe.Pointer(t)), uintptr(unsafe.Pointer(c)), flags)
	return int(r)
}

func fail(step string, err error) {
	msg(fmt.Sprintf("Не удалось: %s.\n\n%v\n\nЗакройте Excel и запустите установщик ещё раз. Если ошибка повторится — пришлите этот текст разработчику.", step, err), mbOK|mbIconErr)
	os.Exit(1)
}

// hidden — команда без окна консоли.
func hidden(name string, args ...string) *exec.Cmd {
	c := exec.Command(name, args...)
	c.SysProcAttr = &syscall.SysProcAttr{HideWindow: true, CreationFlags: 0x08000000}
	return c
}

// ps выполняет скрипт PowerShell (передаётся в UTF-16 — пути с кириллицей не портятся).
func ps(script string) (string, error) {
	u := utf16.Encode([]rune(script))
	b := make([]byte, len(u)*2)
	for i, v := range u {
		b[2*i], b[2*i+1] = byte(v), byte(v>>8)
	}
	out, err := hidden("powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
		"-EncodedCommand", base64.StdEncoding.EncodeToString(b)).CombinedOutput()
	return strings.TrimSpace(string(out)), err
}

// interactive — без окна консоли, но с видимыми окнами Windows (вопрос о сертификате): HideWindow скрыл бы и его.
func interactive(name string, args ...string) *exec.Cmd {
	c := exec.Command(name, args...)
	c.SysProcAttr = &syscall.SysProcAttr{CreationFlags: 0x08000000}
	return c
}

func psq(s string) string { return "'" + strings.ReplaceAll(s, "'", "''") + "'" }

type dirs struct{ install, data, startup, menu string }

func paths() dirs {
	local, roaming := os.Getenv("LOCALAPPDATA"), os.Getenv("APPDATA")
	install := filepath.Join(local, "Programs", "KonstruktorID")
	// 0.52.13: папку можно выбрать в мастере — она записана в «Установке и удалении программ».
	if l := regValue(regUninst, "InstallLocation"); l != "" && hasVersion(l) {
		install = l
	}
	return dirs{
		install: install,
		data:    filepath.Join(local, "KonstruktorID"),
		startup: filepath.Join(roaming, `Microsoft\Windows\Start Menu\Programs\Startup`),
		menu:    filepath.Join(roaming, `Microsoft\Windows\Start Menu\Programs`, appName),
	}
}

func stopServer(d dirs) {
	// 0.36: окно программы держит KonstruktorID.exe — без закрытия его не перезаписать.
	_ = hidden("taskkill.exe", "/F", "/IM", windowExe).Run()
	script := filepath.Join(d.install, "stop-server.ps1")
	if _, err := os.Stat(script); err == nil {
		_ = hidden("powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script).Run()
		return
	}
	// Сервер, запущенный прежней версией из исходников (npm start).
	_, _ = ps(`Get-CimInstance Win32_Process -Filter "Name='node.exe'" | Where-Object { $_.CommandLine -like '*packages*server*src*main.ts*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }; Start-Sleep -Milliseconds 500`)
}

func unzip(dst string) error {
	r, err := zip.NewReader(bytes.NewReader(payload), int64(len(payload)))
	if err != nil {
		return err
	}
	for _, f := range r.File {
		p := filepath.Join(dst, filepath.FromSlash(f.Name))
		if !strings.HasPrefix(p, filepath.Clean(dst)+string(os.PathSeparator)) {
			return fmt.Errorf("неверный путь в архиве: %s", f.Name)
		}
		if f.FileInfo().IsDir() {
			if err := os.MkdirAll(p, 0o755); err != nil {
				return err
			}
			continue
		}
		if err := os.MkdirAll(filepath.Dir(p), 0o755); err != nil {
			return err
		}
		src, err := f.Open()
		if err != nil {
			return err
		}
		out, err := os.Create(p)
		if err != nil {
			src.Close()
			return err
		}
		_, err = io.Copy(out, src)
		src.Close()
		if cerr := out.Close(); err == nil {
			err = cerr
		}
		if err != nil {
			return err
		}
	}
	return nil
}

func thumbprint(pemPath string) (string, error) {
	b, err := os.ReadFile(pemPath)
	if err != nil {
		return "", err
	}
	blk, _ := pem.Decode(b)
	if blk == nil {
		return "", fmt.Errorf("нет сертификата в %s", pemPath)
	}
	if _, err := x509.ParseCertificate(blk.Bytes); err != nil {
		return "", err
	}
	s := sha1.Sum(blk.Bytes)
	return strings.ToUpper(hex.EncodeToString(s[:])), nil
}

func certTrusted(thumb string) bool {
	out, _ := ps(`Test-Path ` + psq(`Cert:\CurrentUser\Root\`+thumb))
	return strings.EqualFold(out, "True")
}

func shortcut(link, target, args, dir, desc string) error {
	return iconShortcut(link, target, args, dir, desc, "")
}

// iconShortcut — ярлык со своей иконкой (окно программы, 0.36).
func iconShortcut(link, target, args, dir, desc, icon string) error {
	_ = os.MkdirAll(filepath.Dir(link), 0o755)
	setIcon := ""
	if icon != "" {
		setIcon = "$s.IconLocation = " + psq(icon+",0") + "; "
	}
	out, err := ps(fmt.Sprintf(`[Console]::OutputEncoding = [Text.Encoding]::UTF8; $ErrorActionPreference = 'Stop'; $s = (New-Object -ComObject WScript.Shell).CreateShortcut(%s); $s.TargetPath = %s; $s.Arguments = %s; $s.WorkingDirectory = %s; $s.Description = %s; %s$s.Save()`,
		psq(link), psq(target), psq(args), psq(dir), psq(desc), setIcon))
	if err != nil && out != "" {
		return fmt.Errorf("%v: %s", err, out)
	}
	return err
}

// desktop — папка «Рабочий стол» (бывает перенесена в OneDrive — берётся у Windows).
func desktop() string {
	out, err := ps(`[Console]::OutputEncoding = [Text.Encoding]::UTF8; [Environment]::GetFolderPath('Desktop')`)
	if err != nil || out == "" {
		return filepath.Join(os.Getenv("USERPROFILE"), "Desktop")
	}
	return out
}

func reg(args ...string) error {
	out, err := hidden("reg.exe", args...).CombinedOutput()
	if err != nil {
		return fmt.Errorf("%v: %s", err, strings.TrimSpace(string(out)))
	}
	return nil
}

func waitServer() bool {
	// Проверка своего сервера на этом компьютере: сертификат может быть ещё не доверенным.
	c := &http.Client{Timeout: 3 * time.Second, Transport: &http.Transport{TLSClientConfig: &tls.Config{InsecureSkipVerify: true}}}
	for i := 0; i < 30; i++ {
		if r, err := c.Get(serverURL); err == nil {
			r.Body.Close()
			if r.StatusCode == 200 {
				return true
			}
		}
		time.Sleep(time.Second)
	}
	return false
}

// hasVersion — в папке стоит Конструктор ИД: файл VERSION и сервер app\server.mjs (их кладёт установщик).
// 0.52.14: одного VERSION мало — по нему удаление могло стереть чужую папку, где случайно лежит такой файл.
func hasVersion(dir string) bool {
	for _, f := range []string{"VERSION", filepath.Join("app", "server.mjs")} {
		if _, err := os.Stat(filepath.Join(dir, f)); err != nil {
			return false
		}
	}
	return true
}

// restoreOld — вернуть отложенную прежнюю версию (app.old → app …) после неудачной распаковки.
func restoreOld(dir string, subs []string) {
	for _, sub := range subs {
		p := filepath.Join(dir, sub)
		if _, err := os.Stat(p + ".old"); err != nil {
			continue
		}
		_ = os.RemoveAll(p)
		_ = os.Rename(p+".old", p)
	}
}

func emptyDir(dir string) bool {
	e, err := os.ReadDir(dir)
	return err != nil || len(e) == 0
}

func install() {
	d := paths()
	prev := d
	if opts.dir != "" {
		d.install = chooseInstallDir(opts.dir, emptyDir, hasVersion)
	}
	_, err := os.Stat(filepath.Join(prev.install, "app", "server.mjs"))
	upgrade := err == nil
	q := fmt.Sprintf("Установить «%s» %s?\n\nПрограмма будет установлена в\n%s\n\nДанные (сканы, справочник нормативов) остаются в\n%s", appName, version, d.install, d.data)
	flags := uintptr(mbYesNo | mbIconQ)
	downgrade := false
	if upgrade {
		q = fmt.Sprintf("Обновить «%s» до версии %s?\n\nКниги Excel и данные не изменятся. Если Excel открыт — после обновления закройте его и откройте снова.", appName, version)
		// Поверх более новой версии — предупреждение; по умолчанию кнопка «Нет».
		if b, err := os.ReadFile(filepath.Join(prev.install, "VERSION")); err == nil {
			have := strings.TrimSpace(string(b))
			switch c := compareVersions(version, have); {
			case c < 0:
				q = fmt.Sprintf("Внимание: установлена более новая версия «%s» — %s.\n\nЭтот установщик — старая версия %s. Если продолжить, программа вернётся к версии %s (книги и данные не изменятся).\n\nУстановить старую версию %s?", appName, have, version, version, version)
				flags = mbYesNo | mbIconWarn | mbDefBtn2
				downgrade = true
			case c == 0:
				q = fmt.Sprintf("Версия %s «%s» уже установлена.\n\nПереустановить её?", version, appName)
			}
		}
	}
	// Мастер уже спросил про установку и папку; переспрашивает только про откат на старую версию.
	if (!opts.wizard || downgrade) && msg(q, flags) != idYes {
		os.Exit(2)
	}

	stopServer(prev)
	// 0.52.14: прежняя версия не стирается, а откладывается в *.old: если распаковка не удалась (мало места, антивирус),
	// она возвращается на место и программа продолжает работать.
	subs := []string{"app", "addin", "node"}
	for _, sub := range subs {
		p := filepath.Join(d.install, sub)
		_ = os.RemoveAll(p + ".old")
		if _, err := os.Stat(p); err != nil {
			continue
		}
		if err := os.Rename(p, p+".old"); err != nil {
			restoreOld(d.install, subs)
			fail("убрать прежнюю версию (возможно, сервер ещё работает — перезагрузите компьютер)", err)
		}
	}
	if err := os.MkdirAll(d.install, 0o755); err != nil {
		restoreOld(d.install, subs)
		fail("создать папку программы", err)
	}
	if err := unzip(d.install); err != nil {
		restoreOld(d.install, subs)
		fail("распаковать программу (прежняя версия оставлена)", err)
	}
	for _, sub := range subs {
		_ = os.RemoveAll(filepath.Join(d.install, sub+".old"))
	}
	// Программа переезжает в другую папку (выбрана в мастере): прежняя папка и её надстройка убираются — после
	// успешной распаковки в новую.
	if prev.install != d.install && hasVersion(prev.install) {
		_ = reg("delete", regAddins, "/v", filepath.Join(prev.install, "addin", "manifest.xml"), "/f")
		_ = os.RemoveAll(prev.install)
	}
	self, _ := os.Executable()
	if b, err := os.ReadFile(self); err == nil {
		_ = os.WriteFile(filepath.Join(d.install, "uninstall.exe"), b, 0o755)
	}

	// Сертификат сервера (https://localhost) — в доверенные корневые текущего пользователя.
	node, server := filepath.Join(d.install, "node", "node.exe"), filepath.Join(d.install, "app", "server.mjs")
	out, err := hidden(node, server, "--setup").Output()
	if err != nil {
		fail("подготовить сертификат сервера", err)
	}
	lines := strings.Split(strings.TrimSpace(string(out)), "\n")
	ca := strings.TrimSpace(lines[len(lines)-1])
	thumb, err := thumbprint(ca)
	if err != nil {
		fail("прочитать сертификат сервера", err)
	}
	if !certTrusted(thumb) {
		msg("Сейчас Windows спросит, установить ли сертификат «Konstruktor ID Local CA».\n\nНажмите «Да» — без него панель в Excel не откроется. Сертификат действует только для адресов этого компьютера (localhost).", mbOK|mbIconInfo)
		_ = interactive("certutil.exe", "-user", "-addstore", "Root", ca).Run()
		if !certTrusted(thumb) {
			msg("Сертификат не установлен — панель в Excel не откроется.\n\nЗапустите установщик ещё раз и в окне Windows нажмите «Да».", mbOK|mbIconWarn)
		}
	}

	// Надстройка Excel: регистрация манифеста (кнопка «Конструктор ИД» появится сама).
	manifest := filepath.Join(d.install, "addin", "manifest.xml")
	if err := reg("add", regAddins, "/v", manifest, "/t", "REG_SZ", "/d", manifest, "/f"); err != nil {
		fail("подключить надстройку к Excel", err)
	}

	office := detectOffice()
	wv := webView2()
	report := []string{
		fmt.Sprintf("Office: %s, версия %s, %s", orNone(office.ids), orNone(office.version), orNone(office.platform)),
		"WebView2: " + orNone(wv),
	}
	catalogNote, catRep := catalog(d, manifest, office)
	report = append(report, catRep...)

	// Автозапуск сервера, ярлыки в меню «Пуск», запись в «Установке и удалении программ».
	wscript := filepath.Join(os.Getenv("WINDIR"), "System32", "wscript.exe")
	start := filepath.Join(d.install, "start-server.vbs")
	// Автозагрузка: ярлык в папке «Автозагрузка»; не вышло (папка перенесена, PowerShell или COM запрещены политикой,
	// антивирус) — запись в HKCU\...\Run; не вышло и это — предупреждение, установка продолжается.
	_ = os.Remove(filepath.Join(d.startup, appName+".lnk"))
	_ = reg("delete", regRun, "/v", appName, "/f")
	autostartWarn := ""
	if err := shortcut(filepath.Join(d.startup, appName+".lnk"), wscript, `"`+start+`"`, d.install, "Запуск сервера Конструктора ИД"); err != nil {
		if err2 := reg("add", regRun, "/v", appName, "/t", "REG_SZ", "/d", `"`+wscript+`" "`+start+`"`, "/f"); err2 != nil {
			autostartWarn = fmt.Sprintf("\n\nНе удалось добавить сервер в автозагрузку (%v; %v). После перезагрузки компьютера запускайте его вручную: «Пуск» → «%s» → «Перезапустить сервер».", err, err2, appName)
		}
	}
	_ = os.MkdirAll(d.menu, 0o755)
	_ = shortcut(filepath.Join(d.menu, "Перезапустить сервер.lnk"), wscript, `"`+filepath.Join(d.install, "restart-server.vbs")+`"`, d.install, "Перезапуск сервера Конструктора ИД")
	_ = shortcut(filepath.Join(d.menu, "Папка данных.lnk"), d.data, "", d.data, "Сканы, справочник, резервные копии, журнал сервера")
	// 0.36: окно программы — ярлыки в меню «Пуск» и на рабочем столе.
	win, ico := filepath.Join(d.install, windowExe), filepath.Join(d.install, "app.ico")
	_ = iconShortcut(filepath.Join(d.menu, appName+".lnk"), win, "", d.install, "Окно программы: книга, печать и сдача, помощник, шаблоны", ico)
	_ = iconShortcut(filepath.Join(desktop(), appName+".lnk"), win, "", d.install, "Окно программы: книга, печать и сдача, помощник, шаблоны", ico)
	_ = shortcut(filepath.Join(d.menu, "Удалить Конструктор ИД.lnk"), filepath.Join(d.install, "uninstall.exe"), "/uninstall", d.install, "Удаление программы")
	for k, v := range map[string]string{
		"DisplayName": appName, "DisplayVersion": version, "Publisher": appName, "InstallLocation": d.install,
		"UninstallString": `"` + filepath.Join(d.install, "uninstall.exe") + `" /uninstall`,
		"DisplayIcon":     filepath.Join(d.install, "uninstall.exe"),
	} {
		_ = reg("add", regUninst, "/v", k, "/t", "REG_SZ", "/d", v, "/f")
	}
	for _, k := range []string{"NoModify", "NoRepair"} {
		_ = reg("add", regUninst, "/v", k, "/t", "REG_DWORD", "/d", "1", "/f")
	}

	report = append(report, "Сертификат: "+map[bool]string{true: "принят", false: "НЕ принят"}[certTrusted(thumb)])
	if autostartWarn != "" {
		report = append(report, "Автозагрузка: НЕ настроена"+strings.ReplaceAll(autostartWarn, "\n", " "))
	}
	if wv == "" && office.ids != "" {
		autostartWarn += "\n\nНе найден Microsoft Edge WebView2 — без него панель в Office 2021/LTSC может не открыться. Установите «Microsoft Edge WebView2 Runtime» с сайта Microsoft (или попросите IT)."
	}

	// Запуск сервера сейчас.
	_ = hidden(wscript, start).Start()
	ok := waitServer()
	report = append(report, "Сервер: "+map[bool]string{true: "отвечает", false: "НЕ ответил за 30 с"}[ok])
	writeInstallReport(d, report)
	if !ok {
		msg(fmt.Sprintf("Программа установлена, но сервер не ответил за 30 секунд.\n\nПерезагрузите компьютер или выберите в меню «Пуск» → «%s» → «Перезапустить сервер». Журнал сервера: %s%s", appName, filepath.Join(d.data, "server.log"), autostartWarn), mbOK|mbIconWarn)
		return
	}
	steps := "1. Закройте Excel, если он открыт, и откройте снова.\n2. На вкладке «Главная» нажмите кнопку «Конструктор ИД» — справа откроется панель.\n3. Большое окно программы — ярлык «Конструктор ИД» на рабочем столе или кнопка «Открыть в окне» в панели."
	if catalogNote != "" {
		steps = catalogNote
	}
	// В мастере обычные шаги — на его последней странице; окно — только если есть что сделать особо.
	if opts.wizard && catalogNote == "" && autostartWarn == "" {
		return
	}
	msg(fmt.Sprintf("Готово! «%s» %s установлен.\n\n%s\n\nСервер запускается сам при входе в Windows.", appName, version, steps)+autostartWarn, map[bool]uintptr{true: mbOK | mbIconInfo, false: mbOK | mbIconWarn}[autostartWarn == ""])
}

func uninstall() {
	d := paths()
	if msg(fmt.Sprintf("Удалить «%s»?\n\nКниги Excel и папка данных\n%s\nостанутся на месте.", appName, d.data), mbYesNo|mbIconQ) != idYes {
		return
	}
	stopServer(d)
	manifest := filepath.Join(d.install, "addin", "manifest.xml")
	_ = reg("delete", regAddins, "/v", manifest, "/f")
	_ = reg("delete", regCatalog, "/f")
	_ = hidden("net.exe", "share", catalogShare, "/delete", "/y").Run()
	_ = reg("delete", regUninst, "/f")
	_ = os.Remove(filepath.Join(d.startup, appName+".lnk"))
	_ = reg("delete", regRun, "/v", appName, "/f")
	_ = os.RemoveAll(d.menu)
	_ = os.Remove(filepath.Join(desktop(), appName+".lnk"))
	if thumb, err := thumbprint(filepath.Join(d.data, "tls", "ca.pem")); err == nil && certTrusted(thumb) {
		if msg("Удалить и сертификат «Konstruktor ID Local CA»? Windows попросит подтвердить.", mbYesNo|mbIconQ) == idYes {
			_ = interactive("certutil.exe", "-user", "-delstore", "Root", thumb).Run()
		}
	}
	// Сам uninstall.exe лежит в папке программы — папку удаляет cmd после выхода (только папку с программой).
	if !hasVersion(d.install) {
		msg(fmt.Sprintf("«%s» удалён. Папку программы %s удалите вручную.", appName, d.install), mbOK|mbIconInfo)
		return
	}
	_ = hidden("cmd.exe", "/c", "ping 127.0.0.1 -n 3 > nul & rmdir /s /q \""+d.install+"\"").Start()
	msg(fmt.Sprintf("«%s» удалён. Папка данных: %s", appName, d.data), mbOK|mbIconInfo)
}

func main() {
	opts = parseArgs(os.Args[1:])
	if opts.uninstall {
		uninstall()
		return
	}
	install()
}

// ---------- 0.32: сведения о компьютере ----------

// officeInfo — Office «нажми и работай»: продукты, версия, разрядность (пусто — не найден).
type officeInfo struct{ ids, version, platform string }

func regValue(key, name string) string {
	out, err := hidden("reg.exe", "query", key, "/v", name).Output()
	if err != nil {
		return ""
	}
	return parseRegValue(string(out), name)
}

func detectOffice() officeInfo {
	k := `HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration`
	return officeInfo{ids: regValue(k, "ProductReleaseIds"), version: regValue(k, "VersionToReport"), platform: regValue(k, "Platform")}
}

// volume — Office по лицензии на объём или бессрочный (LTSC/2019/2021/2024): надстройки из WEF\Developer он может не
// показывать — подключение через доверенный каталог в общей папке (так рекомендует Microsoft для Windows).
func (o officeInfo) volume() bool { return perpetualOffice(o.ids) }

// webView2 — версия движка Edge WebView2 (в нём Office 2021+ показывает панель); "" — не установлен.
func webView2() string {
	const id = `{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}`
	for _, k := range []string{`HKLM\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\` + id, `HKLM\SOFTWARE\Microsoft\EdgeUpdate\Clients\` + id, `HKCU\Software\Microsoft\EdgeUpdate\Clients\` + id} {
		if v := regValue(k, "pv"); v != "" && v != "0.0.0.0" {
			return v
		}
	}
	return ""
}

func orNone(s string) string {
	if s == "" {
		return "не найден"
	}
	return s
}

func shareExists() bool { return hidden("net.exe", "share", catalogShare).Run() == nil }

// catalogKeys — доверенные каталоги Excel: подраздел → адрес.
func catalogKeys() map[string]string {
	out, err := hidden("reg.exe", "query", `HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs`, "/s").Output()
	if err != nil {
		return map[string]string{}
	}
	return parseCatalogs(string(out))
}

// catalogRegistered — каталог с этим адресом есть в настройках Excel.
func catalogRegistered(url string) bool {
	for _, u := range catalogKeys() {
		if strings.EqualFold(strings.TrimRight(u, `\`), url) {
			return true
		}
	}
	return false
}

// catalog — для бессрочного Office: манифест в папку данных, общий доступ к ней (один раз, с разрешением Windows)
// и доверенный каталог Excel (как его записывает сам Excel: Id, Url, Flags=1). Возвращает шаги для окна «Готово»
// ("" — каталог не нужен) и строки отчёта.
func catalog(d dirs, manifest string, o officeInfo) (string, []string) {
	if !o.volume() {
		return "", []string{"Подключение: реестр WEF\\Developer (Office по подписке)"}
	}
	rep := []string{"Подключение: доверенный каталог в общей папке (бессрочный Office)"}
	dir := filepath.Join(d.data, "catalog")
	_ = os.MkdirAll(dir, 0o755)
	if b, err := os.ReadFile(manifest); err == nil {
		_ = os.WriteFile(filepath.Join(dir, "manifest.xml"), b, 0o644)
	}
	if !shareExists() {
		msg("На этом компьютере бессрочный Office (LTSC/2021) — надстройка подключается через общую папку.\n\nСейчас Windows попросит разрешение на изменения — нажмите «Да». Если попросит пароль администратора, а его у вас нет, нажмите «Нет»: установка продолжится, а общую папку откроет IT.", mbOK|mbIconInfo)
		user := os.Getenv("USERNAME")
		if dom := os.Getenv("USERDOMAIN"); dom != "" {
			user = dom + `\` + user
		}
		args := fmt.Sprintf(`share %s="%s" /GRANT:"%s",READ`, catalogShare, dir, user)
		_, _ = ps(fmt.Sprintf(`Start-Process -FilePath 'net.exe' -ArgumentList %s -Verb RunAs -WindowStyle Hidden -Wait`, psq(args)))
	}
	share := shareExists()
	rep = append(rep, fmt.Sprintf("Общая папка %s: %v (%s)", catalogShare, share, dir))
	url := `\\` + os.Getenv("COMPUTERNAME") + `\` + catalogShare
	if !catalogRegistered(url) {
		_ = reg("add", regCatalog, "/v", "Id", "/t", "REG_SZ", "/d", catalogID, "/f")
		_ = reg("add", regCatalog, "/v", "Url", "/t", "REG_SZ", "/d", url, "/f")
		_ = reg("add", regCatalog, "/v", "Flags", "/t", "REG_DWORD", "/d", "1", "/f")
		if !catalogRegistered(url) {
			// Запасной путь — через PowerShell.
			_, _ = ps(fmt.Sprintf(`$k = 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\%s'; New-Item -Path $k -Force | Out-Null; New-ItemProperty -Path $k -Name Id -Value '%s' -PropertyType String -Force | Out-Null; New-ItemProperty -Path $k -Name Url -Value %s -PropertyType String -Force | Out-Null; New-ItemProperty -Path $k -Name Flags -Value 1 -PropertyType DWord -Force | Out-Null`, catalogID, catalogID, psq(url)))
		}
	}
	registered := catalogRegistered(url)
	rep = append(rep, fmt.Sprintf("Каталог Excel %s: %v", url, registered))
	add := "1. Закройте Excel, если он открыт, и откройте снова.\n2. «Вставка» → «Мои надстройки» → вкладка «Общая папка» → «Конструктор ИД» → «Добавить» (только первый раз).\n3. На вкладке «Главная» появится кнопка «Конструктор ИД»."
	if !share {
		return add + fmt.Sprintf("\n\nВнимание: общая папка не создана (нет прав администратора). Попросите IT открыть общий доступ на чтение к папке\n%s\nпод именем «%s» для пользователя %s\\%s — после этого выполните шаги 1–3.", dir, catalogShare, os.Getenv("USERDOMAIN"), os.Getenv("USERNAME")), rep
	}
	if !registered {
		return add + fmt.Sprintf("\n\nВнимание: каталог не записался в настройки Excel. Добавьте его вручную: «Файл» → «Параметры» → «Центр управления безопасностью» → «Параметры центра…» → «Доверенные каталоги надстроек» → адрес %s → «Добавить каталог», галочка «Показать в меню» → «ОК».", url), rep
	}
	return add, rep
}

// writeInstallReport — отчёт о компьютере и установке: <данные>/install-report.txt (попадает в «Сообщить о проблеме»).
func writeInstallReport(d dirs, lines []string) {
	head := []string{
		"Конструктор ИД " + version + " — установка " + time.Now().Format("02.01.2006 15:04"),
		"Компьютер: " + os.Getenv("COMPUTERNAME") + ", пользователь: " + os.Getenv("USERDOMAIN") + `\` + os.Getenv("USERNAME"),
		"Windows: " + regValue(`HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion`, "ProductName") + " сборка " + regValue(`HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion`, "CurrentBuild"),
	}
	_ = os.MkdirAll(d.data, 0o755)
	_ = os.WriteFile(filepath.Join(d.data, "install-report.txt"), []byte(strings.Join(append(head, lines...), "\r\n")+"\r\n"), 0o644)
}
