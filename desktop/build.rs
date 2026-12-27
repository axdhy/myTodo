fn main() {
    println!("cargo:rustc-check-cfg=cfg(desktop_debug)");
    if std::env::var("PROFILE").as_deref() == Ok("debug") {
        println!("cargo:rustc-cfg=desktop_debug");
    }
    let icon = desktop_updater::WindowsIcon {
        debug_corner: !cfg!(feature = "hide-debug-corner"),
    }
    .prepare("icons/icon.ico")
    .expect("prepare Windows icon");
    let windows = tauri_build::WindowsAttributes::new().window_icon_path(icon);
    tauri_build::try_build(tauri_build::Attributes::new().windows_attributes(windows))
        .expect("build Tauri resources");
}
