mod comparator;

use comparator::{compare, CompareRequest, CompareSummary};

#[tauri::command]
fn compare_business_units(request: CompareRequest) -> Result<CompareSummary, String> {
    compare(request).map_err(|error| error.to_string())
}

pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .invoke_handler(tauri::generate_handler![compare_business_units])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
