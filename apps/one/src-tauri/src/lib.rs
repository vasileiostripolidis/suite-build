use tauri::ipc::{InvokeBody, Request, Response};
use tauri::{Emitter, Manager};

/// Αποκωδικοποίηση %XX (η διαδρομή έρχεται κωδικοποιημένη σε header, ώστε να περνούν ελληνικά ονόματα).
fn percent_decode(s: &str) -> String {
    let b = s.as_bytes();
    let mut out = Vec::with_capacity(b.len());
    let mut i = 0;
    while i < b.len() {
        if b[i] == b'%' && i + 2 < b.len() {
            if let Ok(v) = u8::from_str_radix(std::str::from_utf8(&b[i + 1..i + 3]).unwrap_or(""), 16) {
                out.push(v);
                i += 3;
                continue;
            }
        }
        out.push(b[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// Διαβάζει αρχείο ως bytes (ArrayBuffer στη JS).
#[tauri::command]
fn read_file(path: String) -> Result<Response, String> {
    std::fs::read(&path).map(Response::new).map_err(|e| format!("Δεν ήταν δυνατή η ανάγνωση: {e}"))
}

/// Γράφει bytes σε αρχείο (διαδρομή στο header `x-path`). Ατομική εγγραφή: προσωρινό αρχείο και μετονομασία,
/// ώστε μια διακοπή (π.χ. πτώση ρεύματος) να μην αφήνει μισό σημειωματάριο.
#[tauri::command]
fn write_file(request: Request<'_>) -> Result<(), String> {
    let path = request.headers().get("x-path").and_then(|v| v.to_str().ok()).map(percent_decode).ok_or("Λείπει η διαδρομή αρχείου")?;
    let InvokeBody::Raw(data) = request.body() else { return Err("Μη έγκυρα δεδομένα".into()) };
    if let Some(dir) = std::path::Path::new(&path).parent() {
        let _ = std::fs::create_dir_all(dir);
    }
    let tmp = format!("{path}.one-tmp");
    std::fs::write(&tmp, data).map_err(|e| format!("Δεν ήταν δυνατή η αποθήκευση: {e}"))?;
    std::fs::rename(&tmp, &path)
        .or_else(|_| {
            let r = std::fs::write(&path, data);
            let _ = std::fs::remove_file(&tmp);
            r
        })
        .map_err(|e| format!("Δεν ήταν δυνατή η αποθήκευση: {e}"))
}

/// Ο φάκελος των σημειωματαρίων: Έγγραφα\ONE (δημιουργείται αν λείπει).
#[tauri::command]
fn notebooks_dir() -> Result<String, String> {
    let base = std::env::var("USERPROFILE").or_else(|_| std::env::var("HOME")).map_err(|_| "Δεν βρέθηκε ο φάκελος του χρήστη")?;
    let docs = std::path::Path::new(&base).join("Documents");
    let dir = if docs.is_dir() { docs.join("ONE") } else { std::path::Path::new(&base).join("ONE") };
    std::fs::create_dir_all(&dir).map_err(|e| format!("Δεν ήταν δυνατή η δημιουργία του φακέλου: {e}"))?;
    Ok(dir.to_string_lossy().into_owned())
}

/// Τα σημειωματάρια (.onb) ενός φακέλου.
#[tauri::command]
fn list_notebooks(dir: String) -> Vec<String> {
    let Ok(rd) = std::fs::read_dir(&dir) else { return vec![] };
    let mut v: Vec<String> = rd
        .filter_map(|e| e.ok())
        .map(|e| e.path())
        .filter(|p| p.is_file() && p.extension().is_some_and(|x| x.eq_ignore_ascii_case("onb")))
        .map(|p| p.to_string_lossy().into_owned())
        .collect();
    v.sort();
    v
}

/// Το πρώτο όρισμα της γραμμής εντολών που είναι υπαρκτό αρχείο.
fn file_arg<I: IntoIterator<Item = String>>(args: I) -> Option<String> {
    args.into_iter().skip(1).find(|a| !a.starts_with('-') && std::path::Path::new(a).is_file())
}

/// Το αρχείο με το οποίο ανοίχτηκε η εφαρμογή (διπλό κλικ σε .onb).
#[tauri::command]
fn startup_file() -> Option<String> {
    file_arg(std::env::args())
}

/// Οι άλλες εφαρμογές της σουίτας που είναι εγκατεστημένες και έχουν νεότερη έκδοση.
#[tauri::command]
async fn suite_siblings() -> Vec<suite_update::Sibling> {
    tauri::async_runtime::spawn_blocking(|| suite_update::outdated_siblings("one")).await.unwrap_or_default()
}

/// Κατεβάζει, ελέγχει (υπογραφή) και προγραμματίζει την ενημέρωση των άλλων εφαρμογών της σουίτας.
#[tauri::command]
async fn suite_update_siblings(app: tauri::AppHandle, ids: Vec<String>) -> Result<Vec<String>, String> {
    let pubkey = app
        .config()
        .plugins
        .0
        .get("updater")
        .and_then(|u| u.get("pubkey"))
        .and_then(|v| v.as_str())
        .map(str::to_string)
        .ok_or("Λείπει το δημόσιο κλειδί ενημερώσεων")?;
    tauri::async_runtime::spawn_blocking(move || suite_update::update(&ids, &pubkey)).await.map_err(|e| e.to_string())?
}

/// Κοινό μυστικό της σουίτας (π.χ. κλειδί API του Claude): μία σύνδεση για όλες τις εφαρμογές.
#[tauri::command]
fn suite_secret_get(name: String) -> Option<String> {
    suite_update::secret::get(&name)
}
#[tauri::command]
fn suite_secret_set(name: String, value: String) -> Result<(), String> {
    suite_update::secret::set(&name, &value)
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        // ένα μόνο παράθυρο: δεύτερη εκκίνηση → εστίαση στο υπάρχον (και άνοιγμα του σημειωματαρίου που ζητήθηκε)
        .plugin(tauri_plugin_single_instance::init(|app, args, _cwd| {
            if let Some(file) = file_arg(args) {
                let _ = app.emit("open-file", file);
            }
            if let Some(w) = app.get_webview_window("main") {
                let _ = w.unminimize();
                let _ = w.set_focus();
            }
        }))
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_updater::Builder::new().build())
        .plugin(tauri_plugin_process::init())
        .plugin(tauri_plugin_opener::init())
        .invoke_handler(tauri::generate_handler![suite_secret_get, suite_secret_set, suite_siblings, suite_update_siblings, read_file, write_file, notebooks_dir, list_notebooks, startup_file])
        .run(tauri::generate_context!())
        .expect("σφάλμα κατά την εκκίνηση του ONE");
}
