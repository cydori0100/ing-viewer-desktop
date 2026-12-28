/* =====================================================================
 * 잉뷰어(문서뷰어) — Tauri v2 백엔드
 *  - 단일 인스턴스: 창이 이미 열려 있으면 두 번째 실행의 파일 경로를
 *    기존 창으로 emit('ing-open-file', FilePayload) 전송 + 창 포커스
 *  - 첫 실행 인자(argv) 및 macOS RunEvent::Opened{urls} 로 들어온 파일은
 *    대기열(Mutex<Vec<FilePayload>>)에 보관 → 프론트가 take_pending_files 호출 시 반환
 *  - 파일은 { name, data_base64, path } 로 전달 (프론트에서 File 로 복원해 openFile)
 * ===================================================================== */
use base64::engine::general_purpose::STANDARD as BASE64;
use base64::Engine as _;
use serde::Serialize;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;
use tauri::{AppHandle, Emitter, Manager, State};

/// 파일 연결(fileAssociations)과 동일한 지원 확장자
const SUPPORTED_EXTS: &[&str] = &[
    "xlsx", "xls", "csv", "docx", "pptx", "pdf", "hwpx", "png", "jpg", "jpeg", "webp", "gif", "bmp",
];

const OPEN_EVENT: &str = "ing-open-file";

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

fn focus_main(app: &AppHandle) {
    if let Some(win) = app.get_webview_window("main") {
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
            // 첫 실행 인자(Windows 탐색기 더블클릭 등) — 대기열에만 넣는다
            let args: Vec<String> = std::env::args().collect();
            let cwd = std::env::current_dir().ok();
            let paths = files_from_args(args, cwd.as_deref());
            if !paths.is_empty() {
                deliver(app.handle(), &paths, false);
            }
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
