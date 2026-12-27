use std::{sync::Mutex, time::Duration};
use tauri::{Manager, Url};
use tokio::{
    io::{AsyncReadExt, AsyncWriteExt},
    net::{TcpListener, TcpStream},
    sync::oneshot,
    time::timeout,
};

#[derive(Default)]
pub struct Pending(Mutex<Option<(String, oneshot::Sender<()>)>>);

#[tauri::command]
pub fn cancel_login(pending: tauri::State<'_, Pending>, nonce: String) {
    let mut slot = pending.0.lock().unwrap();
    if slot.as_ref().is_some_and(|(key, _)| key == &nonce) {
        slot.take();
    }
}

#[tauri::command]
pub async fn browser_login(
    app: tauri::AppHandle,
    challenge: String,
    nonce: String,
) -> Result<(String, String), String> {
    let client = super::microsoft_client_id(app.clone()).ok_or("无法读取登录配置")?;
    let (tx, rx) = oneshot::channel();
    *app.state::<Pending>().0.lock().unwrap() = Some((nonce.clone(), tx));
    let result = tokio::select! {
    _=rx=>Err("已取消登录".into()),
    r=timeout(Duration::from_secs(300),authorize(&client,&challenge,&nonce))=>r.unwrap_or_else(|_|Err("登录超时，请重试。".into())),
    };
    cancel_login(app.state(), nonce);
    if result.is_ok() {
        if let Some(window) = app.get_webview_window("main") {
            let _ = window.show();
            let _ = window.unminimize();
            let _ = window.set_focus();
        }
    }
    result
}

async fn authorize(client: &str, challenge: &str, nonce: &str) -> Result<(String, String), String> {
    let listener = TcpListener::bind(("127.0.0.1", 0))
        .await
        .map_err(|_| "无法启动本机登录回调")?;
    let host = format!(
        "localhost:{}",
        listener
            .local_addr()
            .map_err(|_| "无法读取回调端口")?
            .port()
    );
    let redirect = format!("http://{host}");
    let mut url =
        Url::parse("https://login.microsoftonline.com/common/oauth2/v2.0/authorize").unwrap();
    url.query_pairs_mut().extend_pairs([
 ("client_id",client),("response_type","code"),("redirect_uri",redirect.as_str()),
 ("scope","https://graph.microsoft.com/User.Read https://graph.microsoft.com/Tasks.ReadWrite offline_access"),
 ("response_mode","query"),("state",nonce),("code_challenge",challenge),("code_challenge_method","S256"),("prompt","select_account")]);
    open::that_detached(url.as_str()).map_err(|_| "无法打开默认浏览器")?;
    loop {
        let (stream, _) = listener.accept().await.map_err(|_| "无法接收登录回调")?;
        if let Ok(Some(code)) = timeout(Duration::from_secs(3), receive(stream, &host, nonce)).await
        {
            return code.map(|code| (code, redirect));
        }
    }
}

async fn receive(mut stream: TcpStream, host: &str, nonce: &str) -> Option<Result<String, String>> {
    let mut buf = [0u8; 16384];
    let mut n = 0;
    loop {
        let count = stream.read(&mut buf[n..]).await.ok()?;
        if count == 0 {
            return None;
        }
        n += count;
        if buf[..n].windows(4).any(|s| s == b"\r\n\r\n") {
            break;
        }
    }
    let result = parse(std::str::from_utf8(&buf[..n]).ok()?, host, nonce)?;
    let body="HTTP/1.1 200 OK\r\nContent-Type: text/html; charset=utf-8\r\nConnection: close\r\nCache-Control: no-store\r\nReferrer-Policy: no-referrer\r\nContent-Security-Policy: default-src 'none'\r\n\r\n<!doctype html><title>myTodo</title><h2>myTodo</h2>已收到微软回复，请返回 myTodo 查看登录结果。可以关闭此页面。";
    let _ = stream.write_all(body.as_bytes()).await;
    Some(result)
}

fn parse(request: &str, host: &str, nonce: &str) -> Option<Result<String, String>> {
    let mut lines = request.lines();
    let query = lines
        .next()?
        .strip_prefix("GET /?")?
        .split_once(" HTTP/")?
        .0;
    let mut hosts = lines
        .take_while(|s| !s.is_empty())
        .filter_map(|line| line.split_once(':'))
        .filter(|(k, _)| k.eq_ignore_ascii_case("host"));
    if hosts.next()?.1.trim() != host || hosts.next().is_some() {
        return None;
    }
    let url = Url::parse(&format!("http://{host}/?{query}")).ok()?;
    let values = |key: &str| {
        url.query_pairs()
            .filter(|(k, _)| k == key)
            .map(|(_, v)| v.into_owned())
            .collect::<Vec<_>>()
    };
    if values("state") != [nonce] {
        return None;
    }
    match (&values("code")[..], &values("error")[..]) {
        ([code], []) if !code.is_empty() => Some(Ok(code.clone())),
        ([], [_]) => Some(Err("微软未完成授权，请重试。".into())),
        _ => None,
    }
}

#[test]
fn validates_callback() {
    let check = |q: &str| {
        parse(
            &format!("GET /?{q} HTTP/1.1\r\nHost: localhost:1234\r\n\r\n"),
            "localhost:1234",
            "abc",
        )
    };
    assert_eq!(check("code=a%2Bb&state=abc"), Some(Ok("a+b".into())));
    assert!(check("state=wrong&code=x").is_none());
    assert!(check("state=abc&code=x&code=y").is_none());
    assert!(check("state=abc&error=access_denied").unwrap().is_err());
    assert!(parse(
        "GET /?state=abc&code=x HTTP/1.1\r\nHost: bad\r\n",
        "localhost:1234",
        "abc"
    )
    .is_none());
}

use tauri_plugin_http::reqwest::{self, Client, Request};

fn token_request(body: String) -> Result<(Client, Request), reqwest::Error> {
    // The WebView HTTP plugin adds Origin, which identifies a browser redemption.
    let client = Client::builder()
        .redirect(reqwest::redirect::Policy::none())
        .timeout(Duration::from_secs(30))
        .build()?;
    let request = client
        .post("https://login.microsoftonline.com/common/oauth2/v2.0/token")
        .header("Content-Type", "application/x-www-form-urlencoded")
        .body(body)
        .build()?;
    Ok((client, request))
}

#[tauri::command]
pub async fn microsoft_token(body: String) -> Result<(u16, String), String> {
    let (client, request) = token_request(body).map_err(|_| "无法初始化微软授权请求")?;
    let response = client.execute(request).await.map_err(|err| {
        if err.is_timeout() {
            "连接微软登录服务超时，请重试。"
        } else {
            "无法连接微软登录服务，请检查网络或代理。"
        }
    })?;
    let status = response.status().as_u16();
    let text = response.text().await.map_err(|_| "无法读取微软授权结果")?;
    Ok((status, text))
}

#[test]
fn token_exchange_is_native() {
    let (_, request) = token_request("code=a%2Bb".into()).unwrap();
    assert_eq!(
        request.url().as_str(),
        "https://login.microsoftonline.com/common/oauth2/v2.0/token"
    );
    assert!(!request.headers().contains_key("origin"));
    assert_eq!(request.body().unwrap().as_bytes().unwrap(), b"code=a%2Bb");
}
