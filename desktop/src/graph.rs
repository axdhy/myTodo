use std::time::Duration;
use tauri::Url;
use tauri_plugin_http::reqwest::{redirect, Client};

pub struct Graph(Client);

impl Graph {
    pub fn new() -> Self {
        Self(
            Client::builder()
                .redirect(redirect::Policy::none())
                .connect_timeout(Duration::from_secs(15))
                .timeout(Duration::from_secs(30))
                .build()
                .expect("Graph HTTP client"),
        )
    }
}

fn destination(raw: &str) -> Result<Url, String> {
    let url = Url::parse(raw).map_err(|_| "无效的微软任务地址")?;
    if url.origin().ascii_serialization() != "https://graph.microsoft.com"
        || !url.username().is_empty()
        || url.password().is_some()
        || !url.path().starts_with("/v1.0/me/todo/")
    {
        return Err("无效的微软任务地址".into());
    }
    Ok(url)
}

// Share TLS connections across reads. Credentials are scoped to each request.
#[tauri::command]
pub async fn graph_read(
    graph: tauri::State<'_, Graph>,
    url: String,
    token: String,
) -> Result<(u16, String, Option<String>), String> {
    let url = destination(&url)?;
    for attempt in 0..3 {
        let result = async {
            let response = graph
                .0
                .get(url.clone())
                .bearer_auth(&token)
                .header("Prefer", r#"outlook.timezone="China Standard Time""#)
                .send()
                .await?;
            let retry = response
                .headers()
                .get("retry-after")
                .and_then(|v| v.to_str().ok())
                .map(String::from);
            let status = response.status().as_u16();
            Ok::<_, tauri_plugin_http::reqwest::Error>((status, response.text().await?, retry))
        }
        .await;
        match result {
            Ok(reply) => return Ok(reply),
            Err(_) if attempt < 2 => {
                tokio::time::sleep(Duration::from_millis(500 << attempt)).await
            }
            Err(_) => return Err("读取微软任务时网络中断，已重试两次，请稍后仅拉取。".into()),
        }
    }
    unreachable!()
}

#[test]
fn restrict_graph_reads() {
    assert!(destination("https://graph.microsoft.com/v1.0/me/todo/lists").is_ok());
    for url in [
        "https://graph.microsoft.com.evil.test/v1.0/me/todo/lists",
        "https://graph.microsoft.com/v1.0/me/todo/../mail",
        "http://graph.microsoft.com/v1.0/me/todo/lists",
    ] {
        assert!(destination(url).is_err());
    }
}
