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
/// ώστε μια διακοπή (π.χ. πτώση ρεύματος) να μην αφήνει μισό αρχείο.
#[tauri::command]
fn write_file(request: Request<'_>) -> Result<(), String> {
    let path = request.headers().get("x-path").and_then(|v| v.to_str().ok()).map(percent_decode).ok_or("Λείπει η διαδρομή αρχείου")?;
    let InvokeBody::Raw(data) = request.body() else { return Err("Μη έγκυρα δεδομένα".into()) };
    let tmp = format!("{path}.xls-tmp");
    std::fs::write(&tmp, data).map_err(|e| format!("Δεν ήταν δυνατή η αποθήκευση: {e}"))?;
    std::fs::rename(&tmp, &path)
        .or_else(|_| {
            let r = std::fs::write(&path, data);
            let _ = std::fs::remove_file(&tmp);
            r
        })
        .map_err(|e| format!("Δεν ήταν δυνατή η αποθήκευση: {e}"))
}

/// Ορθογραφία με τα λεξικά των Windows (τα ίδια που χρησιμοποιεί η υπογράμμιση λαθών).
/// Επιστρέφει (σωστή, προτάσεις).
#[tauri::command]
fn spell_check(word: String, lang: String) -> Result<(bool, Vec<String>), String> {
    #[cfg(windows)]
    {
        unsafe { win_spell::check(&word, &lang).map_err(|e| e.to_string()) }
    }
    #[cfg(not(windows))]
    {
        let _ = (word, lang);
        Err("not supported".into())
    }
}

/// Προσθήκη λέξης στο λεξικό χρήστη των Windows.
#[tauri::command]
fn spell_add(word: String, lang: String) -> Result<(), String> {
    #[cfg(windows)]
    {
        unsafe { win_spell::checker(&lang).and_then(|c| c.Add(&windows::core::HSTRING::from(word.as_str()))).map_err(|e| e.to_string()) }
    }
    #[cfg(not(windows))]
    {
        let _ = (word, lang);
        Err("not supported".into())
    }
}

#[cfg(windows)]
mod win_spell {
    use windows::core::{Error, IUnknown, HRESULT, HSTRING, PWSTR};
    use windows::Win32::Globalization::{ISpellChecker, ISpellCheckerFactory, ISpellingError, SpellCheckerFactory};
    use windows::Win32::System::Com::{CoCreateInstance, CoInitializeEx, CoTaskMemFree, CLSCTX_INPROC_SERVER, COINIT_MULTITHREADED};

    pub unsafe fn checker(lang: &str) -> windows::core::Result<ISpellChecker> {
        unsafe {
            let _ = CoInitializeEx(None, COINIT_MULTITHREADED);
            let f: ISpellCheckerFactory = CoCreateInstance(&SpellCheckerFactory, None::<&IUnknown>, CLSCTX_INPROC_SERVER)?;
            let tag = HSTRING::from(lang);
            if !f.IsSupported(&tag)?.as_bool() {
                return Err(Error::from_hresult(HRESULT(0x80070057u32 as i32)));
            }
            f.CreateSpellChecker(&tag)
        }
    }

    pub unsafe fn check(word: &str, lang: &str) -> windows::core::Result<(bool, Vec<String>)> {
        unsafe {
            let c = checker(lang)?;
            let w = HSTRING::from(word);
            let errors = c.Check(&w)?;
            let mut e: Option<ISpellingError> = None;
            let hr = errors.Next(&mut e);
            let correct = !(hr.0 == 0 && e.is_some());
            let mut out = Vec::new();
            if !correct {
                let list = c.Suggest(&w)?;
                loop {
                    let mut arr = [PWSTR::null()];
                    let mut n = 0u32;
                    let hr = list.Next(&mut arr, Some(&mut n));
                    if hr.0 != 0 || n == 0 {
                        break;
                    }
                    out.push(arr[0].to_string().unwrap_or_default());
                    CoTaskMemFree(Some(arr[0].0 as *const core::ffi::c_void));
                    if out.len() >= 8 {
                        break;
                    }
                }
            }
            Ok((correct, out))
        }
    }
}

/// Γραμματοσειρά του συστήματος (για ενσωμάτωση σε PDF). Μόνο όνομα αρχείου (χωρίς διαδρομή) από τους φακέλους
/// γραμματοσειρών των Windows: %WINDIR%\Fonts και %LOCALAPPDATA%\Microsoft\Windows\Fonts.
#[tauri::command]
fn system_font(name: String) -> Result<Response, String> {
    if name.is_empty() || name.contains(['/', '\\', ':']) || name.contains("..") {
        return Err("Μη έγκυρο όνομα γραμματοσειράς".into());
    }
    let mut dirs: Vec<std::path::PathBuf> = Vec::new();
    if let Ok(w) = std::env::var("WINDIR") { dirs.push(std::path::Path::new(&w).join("Fonts")); }
    if let Ok(l) = std::env::var("LOCALAPPDATA") { dirs.push(std::path::Path::new(&l).join("Microsoft").join("Windows").join("Fonts")); }
    dirs.push("/usr/share/fonts/truetype".into());
    for d in dirs {
        let p = d.join(&name);
        if let Ok(b) = std::fs::read(&p) { return Ok(Response::new(b)); }
    }
    Err("Δεν βρέθηκε".into())
}

/// Όνομα χρήστη των Windows (προεπιλεγμένος συντάκτης σχολίων).
#[tauri::command]
fn user_name() -> String {
    std::env::var("USERNAME").or_else(|_| std::env::var("USER")).unwrap_or_default()
}

/// Το πρώτο όρισμα της γραμμής εντολών που είναι υπαρκτό αρχείο.
fn file_arg<I: IntoIterator<Item = String>>(args: I) -> Option<String> {
    args.into_iter().skip(1).find(|a| !a.starts_with('-') && std::path::Path::new(a).is_file())
}

/// Το αρχείο με το οποίο ανοίχτηκε η εφαρμογή (διπλό κλικ σε .xlsx).
#[tauri::command]
fn startup_file() -> Option<String> {
    file_arg(std::env::args())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        // ένα μόνο παράθυρο: δεύτερη εκκίνηση → εστίαση στο υπάρχον (και άνοιγμα του αρχείου που ζητήθηκε)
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
        .invoke_handler(tauri::generate_handler![read_file, write_file, startup_file, system_font, user_name, spell_check, spell_add])
        .run(tauri::generate_context!())
        .expect("σφάλμα κατά την εκκίνηση του XLS");
}
