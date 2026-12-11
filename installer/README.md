# 설치 프로그램 소스

`VbaCode_Setup_v1.1.exe`의 소스입니다. 외부 라이브러리 없이 Go 표준 라이브러리만 씁니다.

## 빌드

애드인이나 리본을 바꾼 뒤 아래처럼 다시 빌드합니다. (Go 1.21 이상)

```
cp ../vbacode.xlam files/vbacode.xlam
cp "../Excel Customizations.exportedUI" files/ribbon.officeUI
GOOS=windows GOARCH=amd64 CGO_ENABLED=0 go build -trimpath -ldflags "-s -w -H windowsgui" -o ../VbaCode_Setup_v1.1.exe .
```

Windows PowerShell에서는 `$env:GOOS="windows"; $env:GOARCH="amd64"` 후 같은 `go build`를 실행합니다.

`files/`의 두 파일은 빌드할 때 exe 안에 들어가므로 저장소에는 올리지 않습니다.
