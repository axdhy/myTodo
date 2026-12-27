#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]
mod browser_login;
mod graph;
mod placement;
mod vault;
use placement::Placement;
use rust_desktop::{
    autostart,
    logger::{FileLogger, LevelFilter},
    CompactWindow, Desktop, DesktopConfig,
};
use std::sync::atomic::Ordering;
use tauri::{Manager, WebviewUrl};

rust_desktop::desktop_main!(start);

fn desktop_config(title: String) -> DesktopConfig {
    DesktopConfig {
        title,
        size: [1150, 780],
        remember_size: true,
        tray: true,
        close_to_tray: true,
        ..Default::default()
    }
}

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
fn microsoft_client_id(app: tauri::AppHandle) -> Option<String> {
    read_client_id(&app.path().app_data_dir().ok()?)
}

fn start() {
    let context = tauri::generate_context!();
    let config = desktop_config(context.package_info().name.clone());
    // A settings command must not wake the running instance or open the webview.
    let wanted = match std::env::args().nth(1).as_deref() {
        Some("--enable-autostart") => Some(true),
        Some("--disable-autostart") => Some(false),
        _ => None,
    };
    if let Some(enabled) = wanted {
        let settings = autostart::register(tauri::Builder::default(), Some(&config.hidden_arg))
            .build(context)
            .expect("Cannot initialize startup control");
        let handle = settings.handle();
        if autostart::set_enabled(handle, enabled).is_err()
            || autostart::enabled(handle).ok() != Some(enabled)
        {
            std::process::exit(1);
        }
        return;
    }
    let desktop = Desktop::new(config).with_startup_control(true);
    // The single-instance plugin and the window must agree on tray/hidden behavior.
    desktop
        .builder()
        .expect("Invalid myTodo desktop configuration")
        .manage(graph::Graph::new())
        .manage(browser_login::Pending::default())
        .invoke_handler(tauri::generate_handler![
            browser_login::browser_login,
            browser_login::cancel_login,
            browser_login::microsoft_token,
            graph::graph_read,
            vault::session_secret,
            microsoft_client_id
        ])
        .plugin(tauri_plugin_http::init())
        .setup(move |app| setup(app, desktop.config()))
        .build(context)
        .expect("Failed to start myTodo")
        .run(|app, event| match event {
            tauri::RunEvent::ExitRequested { .. } => {
                placement::save_main(app);
                log::info!("Exiting myTodo");
            }
            tauri::RunEvent::WindowEvent {
                label,
                event: tauri::WindowEvent::CloseRequested { .. },
                ..
            } if label == "main" => placement::save_main(app),
            _ => {}
        });
}

fn setup(app: &mut tauri::App, runtime: &DesktopConfig) -> Result<(), Box<dyn std::error::Error>> {
    let dir = app.path().app_data_dir()?;
    match FileLogger::for_exe(LevelFilter::Info) {
        Ok(logger) => {
            let _ = logger.install();
        }
        Err(e) => eprintln!("Cannot initialize log: {e}"),
    }
    log::info!("Starting myTodo {}", env!("CARGO_PKG_VERSION"));
    app.manage(Placement::new(dir.join("window-placement.json")));

    let handle = app.handle().clone();
    let label = runtime.label.clone();
    let compact = CompactWindow::default();
    let size = runtime.compact_size();
    let window = runtime
        .window(app, WebviewUrl::App("index.html".into()))
        // Keep HTML drag events in the webview for list and task moves.
        .disable_drag_drop_handler()
        .on_navigation(move |next| {
            if !matches!(
                (next.scheme(), next.host_str()),
                ("http" | "https", Some("tauri.localhost")) | ("tauri", Some("localhost"))
            ) {
                return false;
            }
            let mini = match next.path() {
                "/_desktop/float" => true,
                "/_desktop/restore" => false,
                _ => return true,
            };
            if let Some(window) = handle.get_webview_window(&label) {
                if compact.set(&window, mini, size).is_ok() {
                    window
                        .state::<Placement>()
                        .compact
                        .store(mini, Ordering::Relaxed);
                    let _ = window.eval(format!(
                        "window.dispatchEvent(new CustomEvent('mytodo-compact',{{detail:{mini}}}))"
                    ));
                }
            }
            false
        })
        .build()?;
    if let Err(e) = app.state::<Placement>().restore(&window) {
        log::warn!("Cannot restore display placement: {e}");
    }
    runtime.install_tray(app)?;
    log::info!("Tray initialized, visible={:?}", window.is_visible().ok());
    Ok(())
}

#[test]
fn main_window_uses_shared_runtime_features() {
    let config = desktop_config("myTodo".into());
    config.validate().unwrap();
    assert!(config.single_instance && config.tray && config.close_to_tray);
    assert!(config.remember_size);
    assert_eq!(config.label, "main");
    assert_eq!(config.hidden_arg, "--hidden");
    assert_eq!(config.size, [1150, 780]);
    assert_ne!(config.size, config.compact_size);
}
