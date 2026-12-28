# ING Viewer — 잉뷰어 데스크톱 앱 (Windows · macOS)

로그인 없이 바로 여는 통합 문서 뷰어 **잉뷰어(ING Viewer)** 의 Electron 데스크톱 앱입니다.
한글(.hwpx) · 엑셀(.xlsx/.xls/.csv) · 파워포인트(.pptx) · 워드(.docx) · PDF · 이미지(.png/.jpg/.jpeg/.webp/.gif/.bmp)를
**100% 오프라인**으로 열고, 문서 위에 서명을 얹어 PDF/PNG로 저장할 수 있습니다.

## 주요 기능

- `ing-viewer/` 웹 버전 전체를 `renderer/`에 내장 — 모든 라이브러리·폰트가 앱 안에 포함(외부 통신 없음)
- 탐색기/파인더에서 문서를 **더블클릭하면 잉뷰어 탭으로 바로 열림** (파일 연결 등록)
- 이미 창이 열려 있을 때 다른 문서를 더블클릭하면 **기존 창의 새 탭**으로 추가 (`requestSingleInstanceLock` + `second-instance`)
- macOS `open-file` 이벤트, Windows `process.argv` 파일 경로 모두 처리
- 창 크기 1280×860 (최소 900×640), 메뉴바 자동 숨김

## 빌드 (GitHub Actions)

`.github/workflows/build.yml` 이 push 시 자동으로 두 OS 설치 파일을 만듭니다.

| Job | Runner | 산출물 | Artifact |
| --- | --- | --- | --- |
| `build-windows` | `windows-latest` | `dist/ING-Viewer-Setup-1.0.0.exe` (NSIS, x64) | `ing-viewer-windows` |
| `build-mac` | `macos-latest` | `dist/ING-Viewer-1.0.0-universal.dmg` (universal) | `ing-viewer-mac` |

- macOS 빌드는 `mac.identity: null` 로 서명 없이 빌드됩니다(첫 실행 시 “확인되지 않은 개발자” 안내 → 우클릭 → 열기).
- Windows 설치 파일은 서명이 없어 SmartScreen 경고가 뜰 수 있습니다(추가 정보 → 실행).

## 로컬에서 실행/빌드

```bash
npm install
npm start            # 개발 실행
npm run dist:win     # Windows 설치 파일 (Windows에서)
npm run dist:mac     # macOS DMG (macOS에서)
```

## 아이콘

`scripts/generate_icon.py` (Python Pillow)로 생성합니다.
- `build/icon.png` — 512×512 (밝은 스노우 화이트 둥근 사각 배경 + 잉! 로고 + 아래 `viewer` 네이비 텍스트)
- `build/icon.ico` — 16/32/48/64/128/256 멀티사이즈

## 폴더 구조

```
main.js            Electron 메인 프로세스 (단일 인스턴스 · 파일 연결 · ing:// 프로토콜 서빙)
preload.js         contextBridge로 window.ingDesktop 브릿지 노출
renderer/          ing-viewer 웹 앱 전체 (index.html, js/, vendor/, ing-logo.png)
build/             icon.png, icon.ico
scripts/           generate_icon.py
.github/workflows/ build.yml
```
