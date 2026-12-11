// VbaCode Add-in 설치 프로그램
// 더블클릭하면 C:\excel\ 에 애드인을 복사하고, 엑셀 추가 기능 등록·신뢰할 수 있는 위치·리본 메뉴까지 적용한다.
// 이미 설치되어 있으면 업데이트 / 제거를 고를 수 있다.
package main

import (
	_ "embed"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"regexp"
	"sort"
	"strings"
	"syscall"
	"time"
	"unsafe"
)

const (
	appName    = "VbaCode Add-in v1.1"
	installDir = `C:\excel`
	xlamName   = "vbacode.xlam"
	trustDesc  = "VbaCode Add-in"
)

//go:embed files/vbacode.xlam
var xlamData []byte

//go:embed files/ribbon.officeUI
var ribbonData []byte

var (
	user32      = syscall.NewLazyDLL("user32.dll")
	messageBoxW = user32.NewProc("MessageBoxW")
)

const (
	mbOK          = 0x0
	mbOKCancel    = 0x1
	mbYesNoCancel = 0x3
	mbYesNo       = 0x4
	mbRetryCancel = 0x5
	mbIconError   = 0x10
	mbIconQuest   = 0x20
	mbIconWarn    = 0x30
	mbIconInfo    = 0x40
	idOK          = 1
	idRetry       = 4
	idYes         = 6
	idNo          = 7
)

func msg(text string, flags uintptr) int {
	t, _ := syscall.UTF16PtrFromString(text)
	c, _ := syscall.UTF16PtrFromString(appName)
	r, _, _ := messageBoxW.Call(0, uintptr(unsafe.Pointer(t)), uintptr(unsafe.Pointer(c)), flags|0x10000) // MB_SETFOREGROUND
	return int(r)
}

// 콘솔 창 없이 명령 실행
func run(name string, args ...string) (string, error) {
	cmd := exec.Command(name, args...)
	cmd.SysProcAttr = &syscall.SysProcAttr{HideWindow: true, CreationFlags: 0x08000000} // CREATE_NO_WINDOW
	out, err := cmd.CombinedOutput()
	return string(out), err
}

func xlamPath() string { return filepath.Join(installDir, xlamName) }

func officeUIPath() string {
	return filepath.Join(os.Getenv("LOCALAPPDATA"), "Microsoft", "Office", "Excel.officeUI")
}

// ---------- 레지스트리 (reg.exe 사용) ----------

type regValue struct{ name, typ, data string }

var valueLine = regexp.MustCompile(`^\s{4}(\S.*?)\s{4}(REG_\w+)\s{4}(.*)$`)

func regValues(key string) []regValue {
	out, err := run("reg", "query", key)
	if err != nil {
		return nil
	}
	var vals []regValue
	for _, line := range strings.Split(strings.ReplaceAll(out, "\r", ""), "\n") {
		if m := valueLine.FindStringSubmatch(line); m != nil {
			vals = append(vals, regValue{m[1], m[2], m[3]})
		}
	}
	return vals
}

func regSubkeys(key string) []string {
	out, err := run("reg", "query", key)
	if err != nil {
		return nil
	}
	var keys []string
	// reg.exe는 HKCU를 HKEY_CURRENT_USER로 풀어서 출력한다
	prefix := strings.ToUpper(strings.Replace(key, `HKCU\`, `HKEY_CURRENT_USER\`, 1)) + `\`
	for _, line := range strings.Split(strings.ReplaceAll(out, "\r", ""), "\n") {
		if strings.HasPrefix(strings.ToUpper(line), prefix) {
			keys = append(keys, line[len(prefix):])
		}
	}
	return keys
}

// 설치된 오피스 버전 (예: 16.0). Excel 키가 있는 버전만, 없으면 16.0
func officeVersions() []string {
	var vers []string
	for _, k := range regSubkeys(`HKCU\Software\Microsoft\Office`) {
		if regexp.MustCompile(`^\d+\.0$`).MatchString(k) {
			if _, err := run("reg", "query", `HKCU\Software\Microsoft\Office\`+k+`\Excel`); err == nil {
				vers = append(vers, k)
			}
		}
	}
	if len(vers) == 0 {
		vers = []string{"16.0"}
	}
	return vers
}

func optionsKey(v string) string { return `HKCU\Software\Microsoft\Office\` + v + `\Excel\Options` }
func trustKey(v string) string {
	return `HKCU\Software\Microsoft\Office\` + v + `\Excel\Security\Trusted Locations`
}

func isOurOpen(r regValue) bool {
	return regexp.MustCompile(`^OPEN\d*$`).MatchString(strings.ToUpper(r.name)) &&
		strings.Contains(strings.ToLower(r.data), strings.ToLower(xlamName))
}

func registerAddin(v string) error {
	vals := regValues(optionsKey(v))
	used := map[string]bool{}
	for _, r := range vals {
		if isOurOpen(r) {
			return nil // 이미 등록됨
		}
		used[strings.ToUpper(r.name)] = true
	}
	name := "OPEN"
	for i := 1; used[name]; i++ {
		name = fmt.Sprintf("OPEN%d", i)
	}
	_, err := run("reg", "add", optionsKey(v), "/v", name, "/t", "REG_SZ", "/d", `"`+xlamPath()+`"`, "/f")
	return err
}

func unregisterAddin(v string) {
	for _, r := range regValues(optionsKey(v)) {
		if isOurOpen(r) {
			run("reg", "delete", optionsKey(v), "/v", r.name, "/f")
		}
	}
}

func ourTrustKeys(v string) []string {
	var keys []string
	for _, k := range regSubkeys(trustKey(v)) {
		for _, r := range regValues(trustKey(v) + `\` + k) {
			if strings.EqualFold(r.name, "Path") &&
				strings.EqualFold(strings.TrimRight(r.data, `\`), installDir) {
				keys = append(keys, k)
			}
		}
	}
	return keys
}

func addTrustedLocation(v string) error {
	if len(ourTrustKeys(v)) > 0 {
		return nil
	}
	existing := map[string]bool{}
	for _, k := range regSubkeys(trustKey(v)) {
		existing[strings.ToLower(k)] = true
	}
	name := ""
	for i := 0; ; i++ {
		name = fmt.Sprintf("Location%d", i)
		if !existing[strings.ToLower(name)] {
			break
		}
	}
	key := trustKey(v) + `\` + name
	if _, err := run("reg", "add", key, "/v", "Path", "/t", "REG_SZ", "/d", installDir+`\`, "/f"); err != nil {
		return err
	}
	run("reg", "add", key, "/v", "AllowSubfolders", "/t", "REG_DWORD", "/d", "1", "/f")
	run("reg", "add", key, "/v", "Description", "/t", "REG_SZ", "/d", trustDesc, "/f")
	return nil
}

func removeTrustedLocation(v string) {
	for _, k := range ourTrustKeys(v) {
		// 우리가 만든 항목만 지운다 (Description 확인)
		for _, r := range regValues(trustKey(v) + `\` + k) {
			if strings.EqualFold(r.name, "Description") && r.data == trustDesc {
				run("reg", "delete", trustKey(v)+`\`+k, "/f")
			}
		}
	}
}

// ---------- 엑셀 실행 여부 ----------

func excelRunning() bool {
	out, _ := run("tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/NH")
	return strings.Contains(strings.ToUpper(out), "EXCEL.EXE")
}

func waitExcelClosed() bool {
	for excelRunning() {
		if msg("엑셀이 실행 중입니다.\n\n열려 있는 엑셀 창을 모두 저장하고 닫은 뒤 [다시 시도]를 눌러 주세요.", mbRetryCancel|mbIconWarn) != idRetry {
			return false
		}
		time.Sleep(500 * time.Millisecond)
	}
	return true
}

// ---------- 리본 ----------

func backupName(p string) string {
	return p + ".backup-" + time.Now().Format("20060102-150405")
}

func applyRibbon() (backup string, err error) {
	p := officeUIPath()
	if err = os.MkdirAll(filepath.Dir(p), 0755); err != nil {
		return
	}
	if old, e := os.ReadFile(p); e == nil && string(old) != string(ribbonData) {
		backup = backupName(p)
		if err = os.WriteFile(backup, old, 0644); err != nil {
			return
		}
	}
	err = os.WriteFile(p, ribbonData, 0644)
	return
}

func removeRibbon() string {
	p := officeUIPath()
	cur, err := os.ReadFile(p)
	if err != nil || string(cur) != string(ribbonData) {
		return "" // 사용자가 바꾼 리본이면 건드리지 않음
	}
	backups, _ := filepath.Glob(p + ".backup-*")
	sort.Strings(backups)
	if len(backups) > 0 {
		last := backups[len(backups)-1]
		if data, e := os.ReadFile(last); e == nil && os.WriteFile(p, data, 0644) == nil {
			return "이전 리본 설정을 복원했습니다."
		}
	}
	os.Remove(p)
	return "CustomFunction 리본 탭을 제거했습니다."
}

// ---------- 설치 / 제거 ----------

func install() {
	if err := os.MkdirAll(installDir, 0755); err != nil {
		fail("C:\\excel 폴더를 만들 수 없습니다.", err)
		return
	}
	if err := os.WriteFile(xlamPath(), xlamData, 0644); err != nil {
		fail("애드인 파일을 복사할 수 없습니다.", err)
		return
	}
	for _, v := range officeVersions() {
		if err := registerAddin(v); err != nil {
			fail("엑셀 추가 기능을 등록할 수 없습니다.", err)
			return
		}
		if err := addTrustedLocation(v); err != nil {
			fail("신뢰할 수 있는 위치를 추가할 수 없습니다.", err)
			return
		}
	}
	backup, err := applyRibbon()
	if err != nil {
		fail("리본 메뉴를 적용할 수 없습니다.", err)
		return
	}
	text := "설치가 끝났습니다.\n\n엑셀을 실행하면 리본에 [CustomFunction] 탭이 보입니다."
	if backup != "" {
		text += "\n\n기존 리본 설정은 아래에 백업했습니다.\n" + backup
	}
	msg(text, mbOK|mbIconInfo)
}

func uninstall() {
	for _, v := range officeVersions() {
		unregisterAddin(v)
		removeTrustedLocation(v)
	}
	ribbonMsg := removeRibbon()
	os.Remove(xlamPath())
	text := "제거가 끝났습니다."
	if ribbonMsg != "" {
		text += "\n" + ribbonMsg
	}
	msg(text, mbOK|mbIconInfo)
}

func fail(what string, err error) {
	msg(what+"\n\n"+err.Error(), mbOK|mbIconError)
}

func installed() bool {
	if _, err := os.Stat(xlamPath()); err == nil {
		return true
	}
	for _, v := range officeVersions() {
		for _, r := range regValues(optionsKey(v)) {
			if isOurOpen(r) {
				return true
			}
		}
	}
	return false
}

func main() {
	if installed() {
		r := msg("VbaCode Add-in이 이미 설치되어 있습니다.\n\n[예] 최신 버전으로 업데이트\n[아니요] 제거\n[취소] 닫기", mbYesNoCancel|mbIconQuest)
		switch r {
		case idYes:
			if waitExcelClosed() {
				install()
			}
		case idNo:
			if msg("VbaCode Add-in을 제거할까요?", mbYesNo|mbIconWarn) == idYes && waitExcelClosed() {
				uninstall()
			}
		}
		return
	}
	if msg("VbaCode Add-in을 설치합니다.\n\n"+
		"• C:\\excel\\vbacode.xlam 복사\n"+
		"• 엑셀 추가 기능 자동 등록\n"+
		"• C:\\excel 폴더를 신뢰할 수 있는 위치로 추가 (매크로 경고 없음)\n"+
		"• 리본에 [CustomFunction] 탭 추가 (기존 리본 설정은 백업)\n\n"+
		"계속할까요?", mbOKCancel|mbIconQuest) != idOK {
		return
	}
	if waitExcelClosed() {
		install()
	}
}
