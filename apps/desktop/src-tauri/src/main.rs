#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use std::fs;
use std::path::PathBuf;
use tauri::{AppHandle, Manager};

fn kv_root(app: &AppHandle) -> Result<PathBuf, String> {
    let dir = app
        .path()
        .app_data_dir()
        .map_err(|e| format!("Failed to resolve app_data_dir: {e}"))?
        .join("workspaces-kv");
    fs::create_dir_all(&dir).map_err(|e| format!("Failed to create kv directory: {e}"))?;
    Ok(dir)
}

fn encode_key(key: &str) -> String {
    let mut out = String::with_capacity(key.len() * 2);
    for b in key.as_bytes() {
        out.push_str(&format!("{:02x}", b));
    }
    out
}

fn decode_key(hex: &str) -> Option<String> {
    if hex.len() % 2 != 0 {
        return None;
    }
    let mut bytes = Vec::with_capacity(hex.len() / 2);
    for i in (0..hex.len()).step_by(2) {
        let byte = u8::from_str_radix(&hex[i..i + 2], 16).ok()?;
        bytes.push(byte);
    }
    String::from_utf8(bytes).ok()
}

#[tauri::command]
fn office_kv_get(app: AppHandle, key: String) -> Result<Option<String>, String> {
    let file = kv_root(&app)?.join(format!("{}.json", encode_key(&key)));
    if !file.exists() {
        return Ok(None);
    }
    fs::read_to_string(&file)
        .map(Some)
        .map_err(|e| format!("Failed to read key: {e}"))
}

#[tauri::command]
fn office_kv_set(app: AppHandle, key: String, value: String) -> Result<(), String> {
    let file = kv_root(&app)?.join(format!("{}.json", encode_key(&key)));
    fs::write(&file, value).map_err(|e| format!("Failed to write key: {e}"))
}

#[tauri::command]
fn office_kv_delete(app: AppHandle, key: String) -> Result<(), String> {
    let file = kv_root(&app)?.join(format!("{}.json", encode_key(&key)));
    if file.exists() {
        fs::remove_file(&file).map_err(|e| format!("Failed to delete key: {e}"))?;
    }
    Ok(())
}

#[tauri::command]
fn office_kv_list_keys(app: AppHandle, prefix: String) -> Result<Vec<String>, String> {
    let dir = kv_root(&app)?;
    let mut keys = Vec::new();
    for entry in fs::read_dir(&dir).map_err(|e| format!("Failed to list kv directory: {e}"))? {
        let entry = entry.map_err(|e| format!("Failed to read dir entry: {e}"))?;
        let name = entry.file_name();
        let Some(name_str) = name.to_str() else {
            continue;
        };
        if let Some(stem) = name_str.strip_suffix(".json") {
            if let Some(decoded) = decode_key(stem) {
                if decoded.starts_with(&prefix) {
                    keys.push(decoded);
                }
            }
        }
    }
    keys.sort();
    Ok(keys)
}

fn main() {
    tauri::Builder::default()
        .invoke_handler(tauri::generate_handler![
            office_kv_get,
            office_kv_set,
            office_kv_delete,
            office_kv_list_keys
        ])
        .run(tauri::generate_context!())
        .expect("error while running BaroCSS Office desktop application");
}
