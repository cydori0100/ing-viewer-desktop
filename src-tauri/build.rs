fn main() {
    // 앱 커스텀 커맨드도 ACL(권한) 검사를 받도록 allow-<command>/deny-<command> 권한을 자동 생성.
    // → capabilities/default.json 에서 로컬 + 원격(https://viewer.cydori.kr) 모두 허용.
    let attributes = tauri_build::Attributes::new().app_manifest(
        tauri_build::AppManifest::new().commands(&["take_pending_files", "open_external"]),
    );
    tauri_build::try_build(attributes).expect("failed to run tauri-build");
}
