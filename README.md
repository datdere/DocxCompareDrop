# DocxCompareDrop

두 Word 문서(.docx)를 끌어다 놓으면 Microsoft Word의 문서 비교 기능으로 변경내역(redline) 문서를 만들어
원본 폴더에 저장하는 Windows 데스크톱 앱입니다.

## 사용법

1. [Releases](../../releases)에서 `DocxCompareDrop.exe`를 받아 실행합니다(설치 불필요).
2. 왼쪽 카드에 원본, 오른쪽 카드에 수정본 `.docx`를 끌어다 놓거나 카드를 눌러 파일을 고릅니다.
3. **비교 실행**(Enter)을 누르면 원본 폴더에 `원본_vs_수정본_COMPARE_yyyyMMdd_HHmmss.docx`가 저장됩니다.
   Esc는 초기화입니다.

- 입력 문서에 남아 있는 변경내역은 모두 수락한 상태로 비교합니다.
- 결과 파일의 전체 경로가 218자를 넘으면 파일 이름을 줄여 저장합니다.

## 요구 사항

- Windows 10 이상, 정품 Microsoft Word(2010 이상). 앱은 설치된 Word를 자동화할 뿐입니다.
- 네트워크를 사용하지 않습니다. 결과 문서 외에는 삭제되는 임시 파일만 씁니다.
- 서명되지 않은 exe라 처음 실행할 때 SmartScreen 경고가 나올 수 있습니다.

## 빌드

```
dotnet build src/DocxCompareDrop.csproj -c Release
```

.NET 10 SDK가 필요합니다. 변경 내역은 [CHANGELOG_수정내역.md](CHANGELOG_수정내역.md)에 있습니다.
