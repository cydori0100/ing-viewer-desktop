/* =====================================================================
 * 잉뷰어(문서뷰어) — Tauri v2 백엔드
 *  - 메인 창: https://viewer.cydori.kr 을 우선 로드 (최신 ing-viewer 가 배포되는 곳)
 *    · 앱 시작 시 TCP(443) 접속 확인 → 실패(오프라인/장애) 시 내장 로컬 frontend/index.html 로 자동 폴백
 *    · 원격 페이지에는 initialization_script 로 브릿지를 주입해, 서버 app.js 수정 없이도
 *      더블클릭 파일 열기(#fileInput DataTransfer → change 이벤트) 가 동작하게 함
 *  - 단일 인스턴스: 창이 이미 열려 있으면 두 번째 실행의 파일 경로를
 *    기존 창으로 emit('ing-open-file', FilePayload) 전송 + 창 포커스
 *  - 첫 실행 인자(argv) 및 macOS RunEvent::Opened{urls} 로 들어온 파일은
 *    대기열(Mutex<Vec<FilePayload>>)에 보관 → 프론트가 take_pending_files 호출 시 반환
 *  - 파일은 { name, data_base64, path } 로 전달
 * ===================================================================== */
use base64::engine::general_purpose::STANDARD as BASE64;
use base64::Engine as _;
use serde::Serialize;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;
use tauri::{AppHandle, Emitter, Manager, State, WebviewUrl, WebviewWindowBuilder};

/// 원격 우선 로드 주소 (최신 ing-viewer 배포본)
const REMOTE_URL: &str = "https://viewer.cydori.kr";
const REMOTE_HOST: &str = "viewer.cydori.kr";
const REMOTE_PORT: u16 = 443;
/// 메인 창 라벨 (capabilities/default.json 의 windows 와 일치해야 함)
const MAIN_WINDOW: &str = "main";

/// 파일 연결(fileAssociations)과 동일한 지원 확장자
const SUPPORTED_EXTS: &[&str] = &[
    "xlsx", "xls", "csv", "docx", "pptx", "pdf", "hwpx", "png", "jpg", "jpeg", "webp", "gif", "bmp",
];

const OPEN_EVENT: &str = "ing-open-file";

/* ---------------------------------------------------------------------
 * 원격 페이지(viewer.cydori.kr) 주입용 브릿지 스크립트
 *  - 원격 페이지의 기존 js/app.js 는 그대로 두고, #fileInput change 흐름으로 파일을 전달
 *  - DOMContentLoaded + #fileInput 존재 확인 후 listen('ing-open-file') 등록 → take_pending_files
 *  - 로컬 오프라인 폴백 페이지(frontend/js/app.js 자체 브릿지)에서는 hostname 이 달라 동작하지 않음
 * --------------------------------------------------------------------- */
const REMOTE_BRIDGE_JS: &str = r##"
(function () {
  'use strict';
  // viewer.cydori.kr 원격 페이지에서만 동작 (로컬 오프라인 폴백 페이지는 자체 브릿지가 처리)
  if (location.hostname !== 'viewer.cydori.kr') return;

  function tauriCore() { return (window.__TAURI__ && window.__TAURI__.core) || null; }
  function tauriEvent() { return (window.__TAURI__ && window.__TAURI__.event) || null; }

  function b64ToBytes(b64) {
    var bin = atob(String(b64 || ''));
    var len = bin.length, out = new Uint8Array(len);
    for (var i = 0; i < len; i++) out[i] = bin.charCodeAt(i);
    return out;
  }
  function toFile(p) {
    if (!p || !p.name || typeof p.data_base64 !== 'string') return null;
    try {
      return new File([b64ToBytes(p.data_base64)], p.name, { lastModified: Date.now() });
    } catch (e) { return null; }
  }
  function loadingVisible() {
    var el = document.getElementById('loadingState');
    return !!(el && !el.classList.contains('hidden'));
  }
  function wait(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  async function waitUntilIdle(maxMs) {
    var start = Date.now();
    await wait(40);
    while (loadingVisible() && Date.now() - start < (maxMs || 20000)) await wait(100);
    await wait(40);
  }

  // 파일 1개를 기존 페이지의 #fileInput change 흐름으로 전달 → 기존 openFile() 이 그대로 실행되어 새 탭으로 열림
  function deliverOne(file) {
    var input = document.getElementById('fileInput');
    if (input) {
      try {
        var dt = new DataTransfer();
        dt.items.add(file);
        input.files = dt.files;
        input.dispatchEvent(new Event('change', { bubbles: true }));
        return true;
      } catch (e) { /* 구형 WebKit 등에서 files 대입 불가 시 아래 INGApp 직접 호출로 폴백 */ }
    }
    try {
      if (window.INGApp && typeof window.INGApp.handleFiles === 'function') {
        window.INGApp.handleFiles([file]);
        return true;
      }
      if (window.INGApp && typeof window.INGApp.openFile === 'function') {
        window.INGApp.openFile(file);
        return true;
      }
    } catch (e2) { console.warn('[잉뷰어] 파일 전달 실패:', e2); }
    return false;
  }

  // 여러 파일이 한꺼번에 와도 이전 파일 로딩이 끝난 뒤 순서대로 새 탭으로 열리도록 직렬 처리
  var chain = Promise.resolve();
  function enqueue(payloads) {
    var list = Array.isArray(payloads) ? payloads : (payloads ? [payloads] : []);
    list.forEach(function (p) {
      chain = chain.then(async function () {
        var file = toFile(p);
        if (!file) return;
        await waitUntilIdle();
        deliverOne(file);
        await waitUntilIdle();
      }).catch(function (e) { console.warn('[잉뷰어] 앱 파일 열기 실패:', e); });
    });
  }

  function start() {
    if (window.__ING_TAURI_REMOTE_BRIDGE__) return;
    var core = tauriCore(), ev = tauriEvent();
    if (!core || typeof core.invoke !== 'function') return; // Tauri IPC 가 없으면 아무것도 하지 않음
    window.__ING_TAURI_REMOTE_BRIDGE__ = true;

    // 다른 사이트의 외부 링크는 앱 안이 아니라 기본 브라우저로 열기
    document.addEventListener('click', function (e) {
      var t = e.target;
      var a = t && t.closest ? t.closest('a[href]') : null;
      if (!a) return;
      var href = a.getAttribute('href') || '';
      if (!/^https?:\/\//i.test(href)) return;
      try {
        var u = new URL(href, location.href);
        if (u.hostname === location.hostname) return; // 같은 사이트 안 이동은 앱 안에서
      } catch (err) { /* ignore */ }
      e.preventDefault();
      core.invoke('open_external', { url: href }).catch(function () {});
    }, true);

    var takePending = function () {
      core.invoke('take_pending_files').then(function (list) {
        if (list && list.length) enqueue(list);
      }).catch(function () {});
    };
    var begin = function () {
      if (ev && typeof ev.listen === 'function') {
        ev.listen('ing-open-file', function (event) {
          var payload = event && event.payload !== undefined ? event.payload : event;
          if (payload) enqueue(payload);
        }).then(takePending).catch(takePending);
      } else {
        takePending();
      }
    };

    // 페이지 스크립트(app.js)가 #fileInput 리스너를 붙일 때까지 기다렸다가 시작
    var tries = 0;
    (function waitForInput() {
      if (document.getElementById('fileInput') || tries++ > 200) { begin(); return; }
      setTimeout(waitForInput, 50);
    })();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start);
  else start();
  window.addEventListener('load', function () { setTimeout(start, 80); });
})();
"##;

#[derive(Clone, Serialize)]
pub struct FilePayload {
    pub name: String,
    pub data_base64: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub path: Option<String>,
}

#[derive(Default)]
struct AppState {
    pending: Mutex<Vec<FilePayload>>,
    ready: AtomicBool,
}

fn is_supported_file(path: &Path) -> bool {
    if !path.is_file() {
        return false;
    }
    match path.extension().and_then(|e| e.to_str()) {
        Some(ext) => {
            let ext = ext.to_ascii_lowercase();
            SUPPORTED_EXTS.iter().any(|s| *s == ext)
        }
        None => false,
    }
}

fn read_payload(path: &Path) -> Option<FilePayload> {
    let abs = std::fs::canonicalize(path).unwrap_or_else(|_| path.to_path_buf());
    if !is_supported_file(&abs) {
        return None;
    }
    let bytes = std::fs::read(&abs).ok()?;
    let name = abs.file_name()?.to_string_lossy().to_string();
    Some(FilePayload {
        name,
        data_base64: BASE64.encode(bytes),
        path: Some(abs.to_string_lossy().to_string()),
    })
}

/// argv 에서 지원 확장자의 실제 파일 경로만 추출 (플래그·URL 제외)
fn files_from_args<I: IntoIterator<Item = String>>(args: I, cwd: Option<&Path>) -> Vec<PathBuf> {
    let mut out = Vec::new();
    for arg in args {
        if arg.is_empty() || arg.starts_with('-') {
            continue;
        }
        let lower = arg.to_ascii_lowercase();
        if lower.starts_with("http://") || lower.starts_with("https://") {
            continue;
        }
        let candidate: PathBuf = if lower.starts_with("file://") {
            match tauri::Url::parse(&arg).ok().and_then(|u| u.to_file_path().ok()) {
                Some(p) => p,
                None => continue,
            }
        } else {
            let p = PathBuf::from(&arg);
            if p.is_absolute() {
                p
            } else if let Some(dir) = cwd {
                dir.join(&arg)
            } else {
                p
            }
        };
        if is_supported_file(&candidate) {
            out.push(candidate);
        }
    }
    out
}

/// https://viewer.cydori.kr:443 에 TCP 접속이 되는지 확인 (DNS 포함 최대 4초)
///  - 온라인: 즉시 true → 원격 페이지 로드
///  - 오프라인/네트워크 오류: false → 내장 로컬 frontend 로 폴백
fn remote_is_reachable() -> bool {
    use std::net::{TcpStream, ToSocketAddrs};
    use std::time::Duration;

    let (tx, rx) = std::sync::mpsc::channel::<bool>();
    std::thread::spawn(move || {
        let ok = (|| -> bool {
            let addrs = match (REMOTE_HOST, REMOTE_PORT).to_socket_addrs() {
                Ok(a) => a,
                Err(_) => return false,
            };
            for addr in addrs {
                if TcpStream::connect_timeout(&addr, Duration::from_secs(3)).is_ok() {
                    return true;
                }
            }
            false
        })();
        let _ = tx.send(ok);
    });
    rx.recv_timeout(Duration::from_secs(4)).unwrap_or(false)
}

fn focus_main(app: &AppHandle) {
    if let Some(win) = app.get_webview_window(MAIN_WINDOW) {
        let _ = win.unminimize();
        let _ = win.show();
        let _ = win.set_focus();
    }
}

/// 파일들을 프론트엔드로 전달.
/// - 프론트가 준비(ready)됐으면 곧바로 'ing-open-file' 이벤트로 emit
/// - 아직 준비 전이면 대기열에 넣어 두고 take_pending_files 호출 시 반환
fn deliver(app: &AppHandle, paths: &[PathBuf], focus: bool) {
    if focus {
        focus_main(app);
    }
    let state = app.state::<AppState>();
    let ready = state.ready.load(Ordering::SeqCst);
    for p in paths {
        if let Some(payload) = read_payload(p) {
            if ready {
                let _ = app.emit(OPEN_EVENT, &payload);
            } else if let Ok(mut q) = state.pending.lock() {
                q.push(payload);
            }
        }
    }
}

/// 앱 시작 시 프론트엔드가 호출 → 대기 중이던 초기 파일 목록 반환
#[tauri::command]
fn take_pending_files(state: State<AppState>) -> Vec<FilePayload> {
    state.ready.store(true, Ordering::SeqCst);
    match state.pending.lock() {
        Ok(mut q) => std::mem::take(&mut *q),
        Err(_) => Vec::new(),
    }
}

/// 외부 링크(http/https)를 기본 브라우저로 열기
#[tauri::command]
fn open_external(url: String) -> Result<(), String> {
    if !(url.starts_with("https://") || url.starts_with("http://")) {
        return Err("http/https 주소만 열 수 있습니다.".to_string());
    }
    #[cfg(target_os = "macos")]
    {
        std::process::Command::new("open")
            .arg(&url)
            .spawn()
            .map_err(|e| e.to_string())?;
    }
    #[cfg(target_os = "windows")]
    {
        std::process::Command::new("rundll32")
            .args(["url.dll,FileProtocolHandler", &url])
            .spawn()
            .map_err(|e| e.to_string())?;
    }
    #[cfg(target_os = "linux")]
    {
        std::process::Command::new("xdg-open")
            .arg(&url)
            .spawn()
            .map_err(|e| e.to_string())?;
    }
    Ok(())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let mut builder = tauri::Builder::default();

    // 단일 인스턴스: 두 번째 실행 시 기존 창 포커스 + argv 의 파일을 기존 창 새 탭으로
    #[cfg(desktop)]
    {
        builder = builder.plugin(tauri_plugin_single_instance::init(|app, argv, cwd| {
            let paths = files_from_args(argv, Some(Path::new(&cwd)));
            deliver(app, &paths, true);
        }));
    }

    builder
        .manage(AppState::default())
        .invoke_handler(tauri::generate_handler![take_pending_files, open_external])
        .setup(|app| {
            // 1) 첫 실행 인자(Windows 탐색기 더블클릭 등) — 대기열에만 넣는다
            let args: Vec<String> = std::env::args().collect();
            let cwd = std::env::current_dir().ok();
            let paths = files_from_args(args, cwd.as_deref());
            if !paths.is_empty() {
                deliver(app.handle(), &paths, false);
            }

            // 2) 메인 창: https://viewer.cydori.kr 우선 로드, 네트워크 불가 시 내장 로컬(index.html) 오프라인 폴백
            let initial_url = if remote_is_reachable() {
                WebviewUrl::External(
                    REMOTE_URL
                        .parse::<tauri::Url>()
                        .expect("원격 URL 형식이 올바르지 않습니다"),
                )
            } else {
                WebviewUrl::App("index.html".into())
            };
            WebviewWindowBuilder::new(app, MAIN_WINDOW, initial_url)
                .title("잉뷰어(문서뷰어)")
                .inner_size(1280.0, 860.0)
                .min_inner_size(900.0, 640.0)
                .center()
                .resizable(true)
                .initialization_script(REMOTE_BRIDGE_JS)
                .build()?;
            Ok(())
        })
        .build(tauri::generate_context!())
        .expect("잉뷰어 앱을 초기화하지 못했습니다")
        .run(|app_handle, event| {
            // macOS: 파인더에서 문서를 더블클릭하면 RunEvent::Opened 로 파일 URL 전달
            #[cfg(target_os = "macos")]
            {
                if let tauri::RunEvent::Opened { urls } = event {
                    let paths: Vec<PathBuf> = urls
                        .into_iter()
                        .filter_map(|u| u.to_file_path().ok())
                        .collect();
                    deliver(app_handle, &paths, true);
                }
            }
            #[cfg(not(target_os = "macos"))]
            {
                let _ = (app_handle, event);
            }
        });
}
