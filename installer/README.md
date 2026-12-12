# 설치 프로그램 소스

`VbaCode_Setup_v1.1.exe`의 소스입니다. C# WinForms 프로그램이고, 윈도우 10/11에 기본으로 들어 있는 .NET Framework 4로 실행됩니다. 외부 라이브러리는 쓰지 않습니다.

- `Setup.cs` : 화면과 설치·제거 로직
- `app.ico` : 프로그램 아이콘
- `logo/` : 배지 로고 원본(`badge.png`)과 생성 스크립트(`badge.py`, cairo)
- `files/` : 빌드할 때 exe 안에 넣을 파일 (저장소에는 올리지 않음)
  - `vbacode.xlam`, `ribbon.officeUI`, `logo.png`(헤더 로고, `python3 logo/badge.py x logo.png small` 결과를 256px로 줄인 것)

## 빌드

애드인이나 리본을 바꾼 뒤 `files/`에 최신 파일을 넣고 다시 빌드합니다.

```
mkdir files
copy ..\vbacode.xlam files\vbacode.xlam
copy "..\Excel Customizations.exportedUI" files\ribbon.officeUI
```

윈도우 (별도 설치 없이 .NET Framework에 들어 있는 컴파일러 사용):

```
C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe /target:winexe /optimize+ /out:..\VbaCode_Setup_v1.1.exe /win32icon:app.ico /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Core.dll /resource:files\vbacode.xlam,vbacode.xlam /resource:files\ribbon.officeUI,ribbon.officeUI /resource:files\logo.png,logo.png Setup.cs
```

리눅스 (mono, `mono-devel` 필요). 윈도우에 없는 함수를 쓰지 않도록 반드시 .NET Framework 4.5 참조 어셈블리로 빌드합니다:

```
A=/usr/lib/mono/4.5-api
mcs -codepage:utf8 -target:winexe -optimize+ -nostdlib -noconfig -lib:$A -r:mscorlib.dll -r:System.dll -r:System.Core.dll -r:System.Windows.Forms.dll -r:System.Drawing.dll -out:../VbaCode_Setup_v1.1.exe -win32icon:app.ico -resource:files/vbacode.xlam,vbacode.xlam -resource:files/ribbon.officeUI,ribbon.officeUI -resource:files/logo.png,logo.png Setup.cs
```

## 화면 미리보기

환경 변수 `VBACODE_PREVIEW`에 `welcome`, `manage`, `confirm`, `wait`, `progress`, `done`, `removed`, `error` 중 하나를 넣고 실행하면 실제로 설치하지 않고 그 화면만 띄웁니다.
