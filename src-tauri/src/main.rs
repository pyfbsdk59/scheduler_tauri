#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

fn main() {
    // 修正：將 scheduler_tauri_lib 改為 scheduler_tauri
    scheduler_tauri::run();
}