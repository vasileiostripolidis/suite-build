use tauri::ipc::{InvokeBody, Request, Response};
use tauri::{Emitter, Manager};

/// Αποκωδικοποίηση %XX (το path έρχεται URL-encoded μέσω header για να υποστηρίζονται ελληνικά ονόματα).
fn percent_decode(s: &str) -> String {
    let bytes = s.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' && i + 2 < bytes.len() {
            let hex = std::str::from_utf8(&bytes[i + 1..i + 3]).unwrap_or("");
            if let Ok(v) = u8::from_str_radix(hex, 16) {
                out.push(v);
                i += 3;
                continue;
            }
        }
        out.push(bytes[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// Διαβάζει ένα αρχείο και το επιστρέφει ως raw bytes (ArrayBuffer στη JS).
#[tauri::command]
fn read_file(path: String) -> Result<Response, String> {
    std::fs::read(&path)
        .map(Response::new)
        .map_err(|e| format!("Δεν ήταν δυνατή η ανάγνωση: {e}"))
}

/// Γράφει raw bytes σε αρχείο. Το path δίνεται στο header `x-path`.
#[tauri::command]
fn write_file(request: Request<'_>) -> Result<(), String> {
    let path = request
        .headers()
        .get("x-path")
        .and_then(|v| v.to_str().ok())
        .map(percent_decode)
        .ok_or("Λείπει η διαδρομή αρχείου")?;
    let InvokeBody::Raw(data) = request.body() else {
        return Err("Μη έγκυρα δεδομένα".into());
    };
    // ασφαλής εγγραφή: πρώτα σε προσωρινό αρχείο και μετά μετονομασία
    let tmp = format!("{path}.grafida-tmp");
    std::fs::write(&tmp, data).map_err(|e| format!("Δεν ήταν δυνατή η αποθήκευση: {e}"))?;
    std::fs::rename(&tmp, &path).or_else(|_| {
        let r = std::fs::write(&path, data);
        let _ = std::fs::remove_file(&tmp);
        r
    })
    .map_err(|e| format!("Δεν ήταν δυνατή η αποθήκευση: {e}"))
}

/// Όλες οι γραμματοσειρές που είναι εγκατεστημένες στον υπολογιστή.
#[tauri::command]
async fn list_fonts() -> Vec<String> {
    let mut db = fontdb::Database::new();
    db.load_system_fonts();
    let mut names: Vec<String> = db
        .faces()
        .filter_map(|f| f.families.iter().find(|(_, lang)| lang.primary_language() == "English").or(f.families.first()).map(|(n, _)| n.clone()))
        .filter(|n| !n.starts_with('@') && !n.is_empty())
        .collect();
    names.sort_by_key(|n| n.to_lowercase());
    names.dedup();
    names
}

/// Ξεκινά την υπαγόρευση των Windows (Win+H) στο σημείο του κέρσορα.
#[tauri::command]
fn start_dictation() -> Result<(), String> {
    #[cfg(windows)]
    {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
            SendInput, INPUT, INPUT_0, INPUT_KEYBOARD, KEYBDINPUT, KEYEVENTF_KEYUP, VK_LWIN,
        };
        let key = |vk: u16, up: bool| INPUT {
            r#type: INPUT_KEYBOARD,
            Anonymous: INPUT_0 {
                ki: KEYBDINPUT { wVk: vk, wScan: 0, dwFlags: if up { KEYEVENTF_KEYUP } else { 0 }, time: 0, dwExtraInfo: 0 },
            },
        };
        let inputs = [key(VK_LWIN, false), key(0x48, false), key(0x48, true), key(VK_LWIN, true)];
        let sent = unsafe { SendInput(inputs.len() as u32, inputs.as_ptr(), std::mem::size_of::<INPUT>() as i32) };
        if sent == 0 {
            return Err("Δεν ήταν δυνατή η έναρξη της υπαγόρευσης.".into());
        }
        Ok(())
    }
    #[cfg(not(windows))]
    {
        Err("Η υπαγόρευση υποστηρίζεται μόνο στα Windows.".into())
    }
}

/// Ανοίγει το παράθυρο εκτύπωσης των Windows (επιλογή εκτυπωτή, αντίγραφα, σελίδες).
#[tauri::command]
fn print_system(window: tauri::WebviewWindow) -> Result<(), String> {
    #[cfg(windows)]
    {
        window
            .with_webview(|wv| unsafe {
                use webview2_com::Microsoft::Web::WebView2::Win32::{ICoreWebView2_16, COREWEBVIEW2_PRINT_DIALOG_KIND_SYSTEM};
                use windows::core::Interface;
                if let Ok(core) = wv.controller().CoreWebView2() {
                    if let Ok(w) = core.cast::<ICoreWebView2_16>() {
                        let _ = w.ShowPrintUI(COREWEBVIEW2_PRINT_DIALOG_KIND_SYSTEM);
                    }
                }
            })
            .map_err(|e| e.to_string())
    }
    #[cfg(not(windows))]
    {
        let _ = window;
        Err("not supported".into())
    }
}

/// Αποθηκεύει το έγγραφο ως PDF (ίδια εμφάνιση με την εκτύπωση), χωρίς παράθυρο εκτύπωσης.
#[tauri::command]
async fn print_to_pdf(window: tauri::WebviewWindow, path: String) -> Result<(), String> {
    #[cfg(windows)]
    {
        let (tx, rx) = std::sync::mpsc::channel::<Result<(), String>>();
        let tx_err = tx.clone();
        window
            .with_webview(move |wv| unsafe {
                use webview2_com::Microsoft::Web::WebView2::Win32::{ICoreWebView2PrintSettings, ICoreWebView2_7};
                use webview2_com::PrintToPdfCompletedHandler;
                use windows::core::{Interface, PCWSTR};
                let run = || -> windows::core::Result<()> {
                    let core = wv.controller().CoreWebView2()?;
                    let w7: ICoreWebView2_7 = core.cast()?;
                    let handler = PrintToPdfCompletedHandler::create(Box::new(move |res: windows::core::Result<()>, ok: bool| {
                        let _ = tx.send(match res {
                            Ok(()) if ok => Ok(()),
                            Ok(()) => Err("Δεν ήταν δυνατή η δημιουργία του PDF.".into()),
                            Err(e) => Err(e.to_string()),
                        });
                        Ok(())
                    }));
                    let wide: Vec<u16> = path.encode_utf16().chain(std::iter::once(0)).collect();
                    w7.PrintToPdf(PCWSTR(wide.as_ptr()), None::<&ICoreWebView2PrintSettings>, &handler)
                };
                if let Err(e) = run() {
                    let _ = tx_err.send(Err(e.to_string()));
                }
            })
            .map_err(|e| e.to_string())?;
        tauri::async_runtime::spawn_blocking(move || {
            rx.recv_timeout(std::time::Duration::from_secs(180)).map_err(|e| e.to_string())?
        })
        .await
        .map_err(|e| e.to_string())?
    }
    #[cfg(not(windows))]
    {
        let _ = (window, path);
        Err("not supported".into())
    }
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

/// Το πρώτο όρισμα της γραμμής εντολών που είναι υπαρκτό αρχείο.
fn file_arg<I: IntoIterator<Item = String>>(args: I) -> Option<String> {
    args.into_iter().skip(1).find(|a| !a.starts_with('-') && std::path::Path::new(a).is_file())
}

/// Το αρχείο με το οποίο ανοίχτηκε η εφαρμογή (διπλό κλικ σε .docx).
#[tauri::command]
fn startup_file() -> Option<String> {
    file_arg(std::env::args())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_single_instance::init(|app, args, _cwd| {
            // Αν ο χρήστης άνοιξε άλλο αρχείο ενώ η εφαρμογή τρέχει, το στέλνουμε στο ίδιο παράθυρο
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
        .invoke_handler(tauri::generate_handler![read_file, write_file, startup_file, list_fonts, start_dictation, print_system, print_to_pdf, spell_check, spell_add])
        .run(tauri::generate_context!())
        .expect("error while running DOC");
}
