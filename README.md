# 잉뷰어(문서뷰어) — Tauri v2 초경량 데스크톱 앱

`ing-viewer/`(정적 웹 패키지)를 기반으로 만든 **Tauri v2**(Rust + 시스템 WebView) 데스크톱 앱입니다.
Electron 버전 대비 설치 파일이 수 MB대로 매우 가볍습니다.

- 앱 이름(productName): **잉뷰어(문서뷰어)**
- 식별자: `kr.cydori.ingviewer` · 버전 `1.0.0`
- 아이콘: `src-tauri/icons/icon-source.png` (네이비 `#0B3568` + 흰색 잉 마크) → PNG·ICO·ICNS 세트
- 창: 1280×860 (최소 900×640)

## 화면 로딩 방식 — 원격 우선 + 오프라인 자동 폴백

1. 앱이 시작되면 `https://viewer.cydori.kr`(최신 ing-viewer 배포본)에 TCP(443) 접속이 되는지 확인합니다.
2. 접속 가능하면 메인 창이 **`https://viewer.cydori.kr`** 을 그대로 불러옵니다. (서버 화면을 고치면 앱은 재설치 없이 최신 화면으로 동작)
3. 접속 불가(오프라인·네트워크 오류)면 앱에 내장된 **로컬 `frontend/index.html`** 로 자동 폴백해 오프라인에서도 열립니다.

```
src-tauri/src/lib.rs   REMOTE_URL = "https://viewer.cydori.kr"
                       remote_is_reachable()  → false 이면 WebviewUrl::App("index.html")
                       WebviewWindowBuilder::new(app, "main", url).initialization_script(REMOTE_BRIDGE_JS)
```

## 원격 페이지 권한 (Tauri v2 ACL)

`src-tauri/capabilities/default.json`

```json
{
  "local": true,
  "remote": { "urls": ["https://viewer.cydori.kr/*"] },
  "windows": ["main"],
  "permissions": ["core:default", "allow-take-pending-files", "allow-open-external"]
}
```

- `remote.urls` 로 원격 페이지에서도 `window.__TAURI__` (`core.invoke`, `event.listen`) 허용
- 앱 커스텀 커맨드는 `build.rs` 의 `AppManifest::new().commands(&["take_pending_files", "open_external"])`
  로 `allow-*` 권한을 자동 생성해 위 capability 에서 허용
- `tauri.conf.json` → `"app": { "withGlobalTauri": true }` 유지

## 더블클릭 파일 열기 (원격 서버 app.js 수정 없이 동작)

Rust `REMOTE_BRIDGE_JS` 가 `initialization_script` 로 원격 페이지에 주입됩니다.

1. `DOMContentLoaded` + `#fileInput` 존재 확인 후
   `__TAURI__.event.listen('ing-open-file', …)` 등록 → `core.invoke('take_pending_files')` 호출
2. 받은 `{ name, data_base64 }` → `Uint8Array` → `new File()` →
   `new DataTransfer()` 에 담아 `#fileInput.files = dt.files` →
   `#fileInput.dispatchEvent(new Event('change', { bubbles: true }))`
   → 원격 페이지의 기존 `openFile()` 이 그대로 타면서 **새 탭으로 열림**
   (구형 WebKit 등 `files` 대입이 막히면 `window.INGApp.handleFiles([file])` 로 폴백)
3. 여러 파일은 직렬 큐로 하나씩(이전 파일 로딩 완료 대기 후) 전달
4. 다른 사이트 외부 링크는 `invoke('open_external', { url })` 로 기본 브라우저에서 열기

오프라인 폴백용 `frontend/js/app.js` 에도 같은 브릿지(`take_pending_files`, `listen('ing-open-file')`,
`openFile`)가 들어 있으며, 데스크톱 앱에서는 `detectInAppKind()` 가 항상 `null` 을 반환해
카카오톡 인앱 배너·`kakaotalk://` 리다이렉트가 절대 실행되지 않습니다.

## 파일 열기 흐름 (Rust)

1. **앱 시작 시 더블클릭(첫 인스턴스)** — Windows/Linux: `std::env::args()`, macOS: `RunEvent::Opened { urls }`
   → 파일을 읽어 `{ name, data_base64, path }` 로 대기열에 저장 → 프론트가 `take_pending_files` 로 수신
2. **이미 창이 열린 상태에서 더블클릭(두 번째 인스턴스)** — `tauri-plugin-single-instance` 가 argv 를 기존 인스턴스로 전달
   → 기존 창 포커스 + `emit('ing-open-file', payload)` → 프론트가 받아 새 탭으로 열기

## 파일 연결(fileAssociations)

`.xlsx .xls .csv .docx .pptx .pdf .hwpx .png .jpg .jpeg .webp .gif .bmp`
— Windows NSIS 설치 시 레지스트리 등록, macOS 번들 Info.plist(CFBundleDocumentTypes) 등록.

## 구조

```
ing-viewer-tauri/
├─ frontend/                 ing-viewer 전체 복사 (오프라인 폴백 + Tauri 브릿지)
├─ src-tauri/
│  ├─ Cargo.toml             tauri 2, tauri-plugin-single-instance 2, base64, serde, serde_json
│  ├─ build.rs               AppManifest::commands(["take_pending_files", "open_external"])
│  ├─ tauri.conf.json        productName/identifier/frontendDist/fileAssociations/nsis/macOS
│  ├─ capabilities/default.json   local + remote(viewer.cydori.kr) + core:default + allow-* 2개
│  ├─ icons/                 icon.ico(16~256), icon.icns(PNG 엔트리), PNG 세트, icon-source.png
│  └─ src/lib.rs, main.rs    원격 우선 창 생성·오프라인 폴백·주입 브릿지·단일 인스턴스·파일 전달
├─ package.json              @tauri-apps/cli v2
└─ .github/workflows/build.yml   windows-latest(NSIS .exe) + macos-latest(universal .dmg)
```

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
