use rust_desktop::{config, visible_position};
use std::{
    path::PathBuf,
    sync::atomic::{AtomicBool, Ordering},
};
use tauri::{Manager, PhysicalPosition, WebviewWindow};

type Saved = (String, [i32; 2]);

pub struct Placement {
    path: PathBuf,
    pub compact: AtomicBool,
}

impl Placement {
    pub fn new(path: PathBuf) -> Self {
        Self {
            path,
            compact: AtomicBool::new(false),
        }
    }

    pub fn save(&self, window: &WebviewWindow) {
        if self.compact.load(Ordering::Relaxed) || window.is_minimized().unwrap_or(true) {
            return;
        }
        if let (Ok(Some(screen)), Ok(pos)) = (window.current_monitor(), window.outer_position()) {
            let saved = (screen.name().cloned().unwrap_or_default(), [pos.x, pos.y]);
            if let Err(e) = config::save(&self.path, 1, &saved) {
                log::warn!("Cannot save display placement: {e}");
            }
        }
    }

    pub fn restore(&self, window: &WebviewWindow) -> tauri::Result<()> {
        let Some((name, point)) = config::load::<Option<Saved>>(&self.path, 1).unwrap_or_default()
        else {
            return Ok(());
        };
        let monitors = window.available_monitors()?;
        let primary = window.primary_monitor()?;
        let Some(screen) = monitors
            .iter()
            .find(|m| m.name() == Some(&name))
            .or(primary.as_ref())
            .or(monitors.first())
        else {
            return Ok(());
        };
        let area = screen.work_area();
        let maximized = window.is_maximized()?;
        if maximized {
            window.unmaximize()?;
        }
        let result = (|| {
            let size = window.outer_size()?;
            let [x, y] = visible_position(
                point,
                [size.width, size.height],
                [area.position.x, area.position.y],
                [area.size.width, area.size.height],
            );
            window.set_position(PhysicalPosition::new(x, y))
        })();
        if maximized {
            window.maximize()?;
        }
        result
    }
}

pub fn save_main(app: &tauri::AppHandle) {
    if let (Some(state), Some(window)) =
        (app.try_state::<Placement>(), app.get_webview_window("main"))
    {
        state.save(&window);
    }
}
