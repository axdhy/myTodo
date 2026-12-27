use tauri::Manager;

fn read_client_id(dir: &std::path::Path) -> Option<String> {
    let raw = std::fs::read_to_string(dir.join("microsoft-client-id.txt")).ok()?;
    let id = raw.trim();
    (id.len() == 36
        && id.bytes().enumerate().all(|(i, b)| match i {
            8 | 13 | 18 | 23 => b == b'-',
            _ => b.is_ascii_hexdigit(),
        }))
    .then(|| id.to_owned())
}

#[tauri::command]
pub fn microsoft_client_id(app: tauri::AppHandle) -> Option<String> {
    read_client_id(&app.path().app_data_dir().ok()?)
}
