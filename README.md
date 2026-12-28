# 잉뷰어(문서뷰어) — Tauri v2 초경량 데스크톱 앱

`ing-viewer/`(정적 웹 패키지)를 기반으로 만든 **Tauri v2**(Rust + 시스템 WebView) 데스크톱 앱입니다.
Electron 버전 대비 설치 파일이 수 MB대로 매우 가볍습니다.

- 앱 이름(productName): **잉뷰어(문서뷰어)**
- 식별자: `kr.cydori.ingviewer` · 버전 `1.0.0`
- 아이콘: `src-tauri/icons/icon-source.png` (네이비 `#0B3568` + 흰색 잉 마크) → PNG·ICO·ICNS 세트 생성
- 창: 1280×860 (최소 900×640)

## 구조

```
ing-viewer-tauri/
├─ frontend/                 ing-viewer 전체 복사 (오프라인 100% 동작) + Tauri 브릿지
│  └─ js/app.js              window.__TAURI__ 감지 시: 인앱 배너 차단, take_pending_files, listen('ing-open-file')
├─ src-tauri/
│  ├─ Cargo.toml             tauri 2, tauri-plugin-single-instance 2, base64, serde, serde_json
│  ├─ tauri.conf.json        productName/identifier/frontendDist/fileAssociations/nsis/macOS
│  ├─ capabilities/default.json   core:default (이벤트 listen)
│  ├─ icons/                 icon.ico(멀티사이즈 16~256), icon.icns(PNG 엔트리), PNG 세트
│  └─ src/lib.rs, main.rs    단일 인스턴스 · 파일 전달 · macOS RunEvent::Opened
├─ package.json              @tauri-apps/cli v2 (devDependency)
└─ .github/workflows/build.yml   windows-latest(NSIS .exe) + macos-latest(universal .dmg)
```

## 파일 열기 흐름

1. **앱 시작 시 더블클릭(첫 인스턴스)** — Windows/Linux: `std::env::args()`, macOS: `RunEvent::Opened { urls }`
   → Rust가 파일을 읽어 `{ name, data_base64, path }` 로 대기열에 저장
   → 프론트가 `invoke('take_pending_files')` 로 받아 `Uint8Array → new File() → openFile()`.
2. **이미 창이 열린 상태에서 더블클릭(두 번째 인스턴스)** — `tauri-plugin-single-instance` 가 argv 를 기존 인스턴스로 전달
   → 기존 창 포커스 + `emit('ing-open-file', payload)` → 프론트가 `listen('ing-open-file')` 으로 받아 새 탭으로 열기.
3. **인앱 브라우저 안내(카카오톡 등)** — `detectInAppKind()` 가 Tauri 환경에서 항상 `null` 을 반환하므로
   카카오톡 인앱 배너·`kakaotalk://` 리다이렉트는 절대 실행되지 않음.
4. **외부 링크(https://cydori.kr 등)** — `invoke('open_external', { url })` 로 기본 브라우저에서 열기.

## 파일 연결(fileAssociations)

`.xlsx .xls .csv .docx .pptx .pdf .hwpx .png .jpg .jpeg .webp .gif .bmp`
— Windows NSIS 설치 시 레지스트리 등록, macOS 번들 Info.plist(CFBundleDocumentTypes) 등록.

## 로컬 빌드 (Rust·Node 설치 환경)

```bash
npm install
npm run build:win     # Windows: npx tauri build --bundles nsis
npm run build:mac     # macOS(universal): npx tauri build --target universal-apple-darwin --bundles dmg
```

## GitHub Actions 빌드

`main` 브랜치 push 또는 Actions 탭의 **workflow_dispatch** 로 실행:
- `ing-viewer-tauri-windows` 아티팩트: NSIS `.exe` 설치 파일
- `ing-viewer-tauri-mac` 아티팩트: universal `.dmg`

## 아이콘 재생성

`src-tauri/icons/icon-source.png` (512×512) 를 바꾼 뒤 Pillow 스크립트로 `32x32.png`, `128x128.png`, `128x128@2x.png`, `icon.png`, `icon.ico`, `icon.icns` 를 다시 생성하면 됩니다.
