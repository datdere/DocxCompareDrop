# DocxCompareDrop: 프로젝트 가이드 (Claude Code용)

두 Word `.docx`(원본, 수정본)를 드래그 앤 드롭하면 **Word의 CompareDocuments**로 변경내역(redline)
문서를 자동 생성하고 저장하는 Windows 데스크톱 앱. .NET 10 WinForms + Word COM(늦은 바인딩).

원래 컴파일된 바이너리만 있었고, 디컴파일로 소스를 복원한 뒤 버그 수정과 리디자인을 적용했다.
**이 GitHub 저장소가 정본이다.** 예전 OneDrive 작업 폴더의 `src/`는 더 이상 고치지 않는다.

---

## 저장소 구성

- **`src/`**: 정본 소스. 여기서 빌드한다.
  - `Form1.cs`: 전체 UI와 로직(핵심 파일)
  - `Program.cs`, `ApplicationConfiguration.cs`, `DocxCompareDrop.csproj`
  - `app.ico`: 앱 아이콘(파란 그라데이션 + 겹친 문서, 16~256 멀티사이즈)
- `_backup_original_1.0.0/original_source_decompiled/`: 원본 1.0.0 디컴파일 소스(참고용, 수정 전).
- `_backup_original_1.0.0/fixed_source/`: 1.0.1 무렵 소스 백업(참고용).
- `.github/workflows/build.yml`: Windows 러너에서 빌드하고, `v*` 태그를 올리면 단일 exe를 Releases에 첨부.
- 코드는 전부 `dynamic` 늦은 바인딩이라 Word Interop 어셈블리 없이도 컴파일과 실행이 된다.

## 작업 방식 (클라우드 세션 기준)

- Claude Code 클라우드(Linux)에서는 **컴파일 확인까지만** 할 수 있다. csproj의
  `EnableWindowsTargeting=true` 덕분에 Linux에서도 `dotnet build src/DocxCompareDrop.csproj -c Release`가 된다.
  Word가 없으므로 비교 기능과 UI 실행 확인은 할 수 없다. 이 사실을 작업 보고에 적는다.
- Word로 실제 동작을 확인해야 하는 변경(COM 호출, 저장 경로, 대화상자)은 사용자의 Windows PC에서 확인한다.
  변경 내용과 확인 방법(어떤 파일 두 개로 무엇을 보면 되는지)을 보고에 적는다.
- 브랜치에서 작업하고 PR로 올린다. PR과 main push마다 Actions가 Windows에서 빌드하고
  단일 exe를 아티팩트(`DocxCompareDrop-win-x64`)로 올린다. 사용자는 이 아티팩트로 시험할 수 있다.
- **릴리스**: `src/DocxCompareDrop.csproj`의 `Version`, `FileVersion`, `AssemblyVersion`을 올리고,
  `CHANGELOG_수정내역.md`와 아래 버전 이력을 고친 뒤, 같은 번호의 태그(`v1.0.9` 등)를 push하면
  Actions가 Release를 만들고 단일 exe를 첨부한다. 태그 번호와 csproj 버전을 반드시 맞춘다.

## 산출물

- Releases의 `DocxCompareDrop.exe`: 자체 포함형 단일 exe(약 50MB). .NET 런타임 설치 불필요, MS Word만 있으면 된다.
- 로컬 빌드의 프레임워크 의존형(`dotnet build` 출력)은 .NET 10 Desktop Runtime이 필요하다.

## 로컬 Windows 빌드 (참고)

```powershell
dotnet build src/DocxCompareDrop.csproj -c Release -o out
dotnet publish src/DocxCompareDrop.csproj -c Release -r win-x64 --self-contained true `
  -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true `
  -p:EnableCompressionInSingleFile=true -o publish_single
```

- 사용자 PC는 SDK를 `%USERPROFILE%\.dotnet\`에 설치했다. 그 dotnet을 PATH 맨 앞에 두고
  `DOTNET_MULTILEVEL_LOOKUP=0`으로 빌드한다. `DOTNET_ROOT`는 설정하지 않는다(설정하면 SDK 해석이 깨졌다).
- PowerShell에서 경로에 대괄호가 있으면 `Copy-Item` 등이 와일드카드로 읽는다. `-LiteralPath`나
  `[System.IO.File]::Copy()`를 쓴다.
- UI 캡처 확인은 `PrintWindow(h, hdc, 2)`(PW_RENDERFULLCONTENT)를 쓴다. `CopyFromScreen`은 앞 창이 가리면 다른 화면을 찍는다.

---

## 핵심 구현 결정 / 주의점

- **Normal.dotm 초기화 버그 수정(v1.0.1)**: `CompareWithWordDynamic`의 종료부에서 `Quit()` 직전
  `((dynamic)wordApp).NormalTemplate.Saved = true;` 후 `Quit(false)`. CompareFormatting이
  전역 템플릿을 dirty로 만들고 DisplayAlerts=0라 조용히 Normal.dotm을 덮어쓰던 문제. **절대 되돌리지 말 것.**
- **완료 알림창 z-order(v1.0.2)**: `MessageBox.Show(this, ...)`(owner 지정) + `BringSelfToFront()`.
- **버튼은 owner-draw(v1.0.6)**: Region 클리핑은 안티앨리어싱이 안 돼 모서리가 깨진다.
  `Button_Paint`에서 부모 배경으로 지운 뒤 AA 둥근 사각형을 직접 그림. **버튼에 Region 쓰지 말 것.**
  (카드 패널은 Region 라운딩 유지해도 무방.)
- **DPI**: `AutoScaleMode.Dpi`, 좌표는 논리 px. Region/그리기 반경은 `Scale(logical)`로 환산.
- **앱 아이콘**: `ApplicationIcon`(exe 파일 아이콘) + 폼 타이틀바용으로 `app.ico`를
  **EmbeddedResource(LogicalName `DocxCompareDrop.app.ico`)** 로 넣고 생성자 `LoadAppIcon()`에서
  `this.Icon = new Icon(stream)`. ApplicationIcon만으로는 타이틀바에 안 나온다.
- **팔레트(목업 픽셀 대조 확정)**: 강조 블루 `#3072C1`(ColorAccent, 버튼·아이콘), 배경 `#FBFCFE`,
  카드 안쪽 `#F6F9FF`, 초기화 버튼 흰색+테두리 `#D5DAE7`. 변경 시 이 값 유지.
- **결과 저장 경로(v1.0.7)**: Word `SaveAs2`는 255자 넘는 경로를 거부한다("문자열이 255문자를 넘었습니다.").
  결과는 `tempResult`(%TEMP%)에 저장 → Close → `File.Move`로 최종 위치. 최종 이름은 `BuildResultPath`가
  218자 이내로 줄인다. **결과를 원본 폴더에 Word로 직접 저장하는 방식으로 되돌리지 말 것.**
- **비교 경고창(v1.0.8)**: `CompareDocuments(..., IgnoreAllComparisonWarnings: true)`. 빼면 변경내역이 있는
  입력에서 숨은 Word가 확인창을 띄워 앱이 무한 대기한다(`DisplayAlerts=0`으로는 안 꺼짐). **되돌리지 말 것.**
- **숨은 Word 대화상자 진단**: 멈추면 `/Automation` WINWORD의 창을 UI Automation으로 열거하면
  `NUIDialog` 창과 문구가 보인다. 테스트로 띄운 Word는 `/Automation` 명령줄로 골라 종료할 것(사용자 Word 보호).
- **테스트 주의**: 결과 파일명도 "원본_…"으로 시작하므로 `-Filter "원본_*"`로 입력을 고르면 이전 결과(변경내역 포함)가
  잡혀 숨은 Word 확인창에서 멈춘다. 입력은 정확한 파일명으로 지정할 것.
- **아이콘 캐시**: exe 아이콘 바꾼 뒤 탐색기에 반영 안 되면 `ie4uinit.exe -show` +
  `%LOCALAPPDATA%\Microsoft\Windows\Explorer\iconcache_*.db` 삭제 + explorer 재시작.

## 기능 (현재)

드래그&드롭 또는 **카드 클릭→파일 탐색기**로 원본/수정본 선택 → **비교 실행**(Enter) → Word로 비교 →
원본 폴더에 `..._COMPARE_yyyyMMdd_HHmmss.docx` 저장 → **"결과 열기" 예/아니오**. **Esc**=초기화.
동일 파일 선택 시 경고. RevisedAuthor는 수정본의 LastModifiedBy에서 추출.

## 보안 / 라이선스

- **로컬 전용**: 네트워크/텔레메트리 코드 없음. 파일 쓰기는 결과 docx + 삭제되는 %TEMP% 임시본뿐.
- 의존성은 **Microsoft 공식**(Office Interop) + **.NET 런타임(MIT)** 뿐 → 카피레프트 의무 없음.
- **각 사용자는 본인 정품 MS Word 필요**(이 앱은 Word 엔진을 자동화만 함). 대화형 데스크톱 용도로만 사용
  (서버 무인 자동화는 Microsoft 비권장). 미서명 exe라 타 PC에서 SmartScreen 경고는 정상(악성 아님).

## 버전 이력

v1.0.0 원본 → 1.0.1 Normal.dotm 수정 → 1.0.2 UI 리디자인+완료창 → 1.0.3 컴팩트+기능개선
→ 1.0.4 색상/아이콘 1차 → 1.0.5 색상정합+겹친문서 아이콘 → 1.0.6 버튼 테두리 수정
→ 1.0.7 긴 경로 저장 실패 수정(결과 경로 218자 이내로 이름 단축 + Word는 %TEMP%에 저장 후 이동)
→ **1.0.8(현재) 변경내역 포함 문서 입력 시 숨은 확인창 대기 수정**(`IgnoreAllComparisonWarnings: true`).
상세는 `CHANGELOG_수정내역.md`.
