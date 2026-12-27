#[tauri::command]
pub fn session_secret(
    app: tauri::AppHandle,
    client: String,
    account: String,
    action: String,
    secret: Option<String>,
) -> Result<Option<String>, String> {
    if client.len() != 36 || !client.bytes().all(|b| b.is_ascii_hexdigit() || b == b'-') {
        return Err("应用标识无效".into());
    }
    if action != "delete" && super::microsoft_client_id(app).as_deref() != Some(client.as_str()) {
        return Err("微软应用配置已更改，请重新登录。".into());
    }
    let target = target(&client, &account)?;
    access(&target, &action, secret)
}
fn target(client: &str, account: &str) -> Result<String, String> {
    if account.is_empty()
        || account.len() > 256
        || !account
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || b"-_.".contains(&b))
    {
        return Err("微软账号标识无效".into());
    }
    Ok(format!("org.mytodo.local/{client}/{account}"))
}
#[cfg(not(windows))]
fn access(_: &str, _: &str, _: Option<String>) -> Result<Option<String>, String> {
    Err("此平台暂不支持保存登录".into())
}

#[cfg(windows)]
fn access(target: &str, action: &str, secret: Option<String>) -> Result<Option<String>, String> {
    use windows_sys::Win32::{
        Foundation::{GetLastError, ERROR_NOT_FOUND},
        Security::Credentials::*,
    };
    let mut name: Vec<u16> = target.encode_utf16().chain([0]).collect();
    let failed = "无法访问 Windows 凭据管理器";
    // The name and blob live through the synchronous Win32 calls. Copy the
    // returned blob before freeing the single allocation owned by CredReadW.
    unsafe {
        match action {
            "save" => {
                let mut data = secret.ok_or(failed)?.into_bytes();
                if data.is_empty() || data.len() > CRED_MAX_CREDENTIAL_BLOB_SIZE as usize {
                    return Err("凭据长度不受支持".into());
                }
                let record = CREDENTIALW {
                    Type: CRED_TYPE_GENERIC,
                    TargetName: name.as_mut_ptr(),
                    Persist: CRED_PERSIST_LOCAL_MACHINE,
                    CredentialBlobSize: data.len() as u32,
                    CredentialBlob: data.as_mut_ptr(),
                    ..Default::default()
                };
                if CredWriteW(&record, 0) == 0 {
                    return Err(failed.into());
                }
                Ok(None)
            }
            "load" => {
                let mut ptr = std::ptr::null_mut();
                if CredReadW(name.as_ptr(), CRED_TYPE_GENERIC, 0, &mut ptr) == 0 {
                    return if GetLastError() == ERROR_NOT_FOUND {
                        Ok(None)
                    } else {
                        Err(failed.into())
                    };
                }
                let entry = &*ptr;
                let result = if entry.CredentialBlob.is_null() || entry.CredentialBlobSize == 0 {
                    Err(failed.into())
                } else {
                    String::from_utf8(
                        std::slice::from_raw_parts(
                            entry.CredentialBlob,
                            entry.CredentialBlobSize as usize,
                        )
                        .to_vec(),
                    )
                    .map(Some)
                    .map_err(|_| failed.to_string())
                };
                CredFree(ptr.cast());
                result
            }
            "delete" => {
                if CredDeleteW(name.as_ptr(), CRED_TYPE_GENERIC, 0) == 0
                    && GetLastError() != ERROR_NOT_FOUND
                {
                    return Err(failed.into());
                }
                Ok(None)
            }
            _ => Err(failed.into()),
        }
    }
}

#[cfg(all(test, windows))]
#[test]
fn isolated_credentials_rotate_and_delete() {
    let key = target(
        "test",
        &format!(
            "test-{}-{}",
            std::process::id(),
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ),
    )
    .unwrap();
    assert!(target("test", "../other").is_err());
    for value in ["sample-a", "sample-b"] {
        access(&key, "save", Some(value.into())).unwrap();
        assert_eq!(access(&key, "load", None).unwrap().as_deref(), Some(value));
    }
    access(&key, "delete", None).unwrap();
    assert!(access(&key, "load", None).unwrap().is_none());
}
