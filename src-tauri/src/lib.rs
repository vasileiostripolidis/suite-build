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
    let tmp = format!("{path}.doc-tmp");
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

/// Μετασχηματισμός XSLT με το MSXML 6 των Windows (ο ίδιος μηχανισμός με το Word για τα στυλ βιβλιογραφίας).
/// Τα script μέσα στο XSL και η συνάρτηση document() είναι απενεργοποιημένα από προεπιλογή στο MSXML 6.
#[tauri::command]
async fn xslt_transform(xsl: String, xmls: Vec<String>) -> Result<Vec<String>, String> {
    #[cfg(windows)]
    {
        unsafe { win_xslt::run(&xsl, &xmls).map_err(|e| e.to_string()) }
    }
    #[cfg(not(windows))]
    {
        let _ = (xsl, xmls);
        Err("not supported".into())
    }
}

#[cfg(windows)]
mod win_xslt {
    use windows::core::BSTR;
    use windows::Win32::Data::Xml::MsXml::{DOMDocument60, IXMLDOMDocument};
    use windows::Win32::Foundation::{VARIANT_FALSE, VARIANT_TRUE};
    use windows::Win32::System::Com::{CoCreateInstance, CoInitializeEx, CLSCTX_INPROC_SERVER, COINIT_MULTITHREADED};

    unsafe fn load(text: &str) -> windows::core::Result<IXMLDOMDocument> {
        let d: IXMLDOMDocument = CoCreateInstance(&DOMDocument60, None, CLSCTX_INPROC_SERVER)?;
        d.Setasync(VARIANT_FALSE)?;
        d.SetresolveExternals(VARIANT_FALSE)?;
        let ok = d.loadXML(&BSTR::from(text))?;
        if ok != VARIANT_TRUE {
            return Err(windows::core::Error::new(windows::core::HRESULT(0x8000_4005u32 as i32), "invalid XML"));
        }
        Ok(d)
    }
    pub unsafe fn run(xsl: &str, xmls: &[String]) -> windows::core::Result<Vec<String>> {
        let _ = CoInitializeEx(None, COINIT_MULTITHREADED);
        let style = load(xsl)?;
        let mut out = Vec::with_capacity(xmls.len());
        for x in xmls {
            let r = match load(x) { Ok(doc) => doc.transformNode(&style).map(|b| b.to_string()).unwrap_or_default(), Err(_) => String::new() };
            out.push(r);
        }
        Ok(out)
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

/// Μετονομασία/μετακίνηση αρχείου.
#[tauri::command]
fn rename_file(from: String, to: String) -> Result<(), String> {
    if std::path::Path::new(&to).exists() {
        return Err("Υπάρχει ήδη αρχείο με αυτό το όνομα.".into());
    }
    std::fs::rename(&from, &to).or_else(|_| std::fs::copy(&from, &to).and_then(|_| std::fs::remove_file(&from))).map_err(|e| format!("Δεν ήταν δυνατή η μετονομασία: {e}"))
}

/// Αντίγραφο ασφαλείας πριν από την αποθήκευση: «Αντίγραφο ασφαλείας του <όνομα>.wbk» στον ίδιο φάκελο.
#[tauri::command]
fn backup_file(path: String) -> Result<Option<String>, String> {
    let p = std::path::Path::new(&path);
    if !p.is_file() {
        return Ok(None);
    }
    let stem = p.file_stem().map(|s| s.to_string_lossy().into_owned()).unwrap_or_default();
    let target = p.with_file_name(format!("Αντίγραφο ασφαλείας του {stem}.wbk"));
    std::fs::copy(p, &target).map_err(|e| e.to_string())?;
    Ok(Some(target.to_string_lossy().into_owned()))
}

/// Πληροφορίες αρχείου: (μέγεθος, δημιουργία, τροποποίηση, πρόσβαση) σε ms από το 1970.
#[tauri::command]
fn file_info(path: String) -> Result<(u64, u64, u64, u64), String> {
    let m = std::fs::metadata(&path).map_err(|e| e.to_string())?;
    let ms = |t: std::io::Result<std::time::SystemTime>| t.ok().and_then(|t| t.duration_since(std::time::UNIX_EPOCH).ok()).map(|d| d.as_millis() as u64).unwrap_or(0);
    Ok((m.len(), ms(m.created()), ms(m.modified()), ms(m.accessed())))
}

/// Μετατροπή εικόνων EMF/WMF σε PNG με το GDI+ των Windows (μέσω PowerShell/.NET System.Drawing):
/// το WebView δεν εμφανίζει μετα-αρχεία. Δέχεται ζεύγη (είσοδος, έξοδος) και κλίμακα.
#[tauri::command]
async fn metafiles_to_png(files: Vec<(String, String)>, scale: f64) -> Result<(), String> {
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        let q = |s: &str| s.replace('\'', "''");
        let mut script = String::from("$ErrorActionPreference='Stop';Add-Type -AssemblyName System.Drawing;");
        for (src, dst) in &files {
            script.push_str(&format!(
                "try{{$m=[System.Drawing.Imaging.Metafile]::new('{}');$w=[int][Math]::Max(1,$m.Width*{s});$h=[int][Math]::Max(1,$m.Height*{s});if($w*$h -gt 40000000){{$k=[Math]::Sqrt(40000000/($w*$h));$w=[int]($w*$k);$h=[int]($h*$k)}};$b=New-Object System.Drawing.Bitmap $w,$h;$g=[System.Drawing.Graphics]::FromImage($b);$g.Clear([System.Drawing.Color]::Transparent);$g.SmoothingMode='AntiAlias';$g.DrawImage($m,0,0,$w,$h);$b.Save('{}',[System.Drawing.Imaging.ImageFormat]::Png);$g.Dispose();$b.Dispose();$m.Dispose()}}catch{{}};",
                q(src), q(dst), s = scale
            ));
        }
        let out = std::process::Command::new("powershell")
            .args(["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", &script])
            .creation_flags(0x0800_0000)
            .output()
            .map_err(|e| e.to_string())?;
        if !out.status.success() { return Err(String::from_utf8_lossy(&out.stderr).to_string()); }
        Ok(())
    }
    #[cfg(not(windows))]
    {
        let _ = (files, scale);
        Err("not supported".into())
    }
}

/// Επιλογή πιστοποιητικού υπογραφής από τα Windows: «αποτύπωμα|πιστοποιητικό base64|όνομα» (ή NOCERT/CANCEL).
#[tauri::command]
async fn cert_pick() -> Result<String, String> {
    #[cfg(windows)]
    {
        tauri::async_runtime::spawn_blocking(|| run_ps(r#"$ErrorActionPreference='Stop'; Add-Type -AssemblyName System.Security
$store = New-Object System.Security.Cryptography.X509Certificates.X509Store('My','CurrentUser'); $store.Open('ReadOnly')
$col = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2Collection
foreach($c in ($store.Certificates.Find('FindByTimeValid',[DateTime]::Now,$false) | Where-Object { $_.HasPrivateKey })){ [void]$col.Add($c) }
if ($col.Count -eq 0) { 'NOCERT'; exit 0 }
$sel = [System.Security.Cryptography.X509Certificates.X509Certificate2UI]::SelectFromCollection($col,'DOC','Επιλέξτε πιστοποιητικό για την ψηφιακή υπογραφή',0)
if ($sel.Count -eq 0) { 'CANCEL'; exit 0 }
$c = $sel[0]; $c.Thumbprint + '|' + [Convert]::ToBase64String($c.RawData) + '|' + $c.GetNameInfo('SimpleName',$false)"#, &[])).await.map_err(|e| e.to_string())?
    }
    #[cfg(not(windows))]
    { Err("not supported".into()) }
}
/// Υπογραφή δεδομένων (SHA-256) με το ιδιωτικό κλειδί του πιστοποιητικού· RSA PKCS#1 ή ECDSA (IEEE P1363).
#[tauri::command]
async fn cert_sign(thumbprint: String, data: String) -> Result<String, String> {
    #[cfg(windows)]
    {
        tauri::async_runtime::spawn_blocking(move || run_ps(r#"$ErrorActionPreference='Stop'; Add-Type -AssemblyName System.Security
$store = New-Object System.Security.Cryptography.X509Certificates.X509Store('My','CurrentUser'); $store.Open('ReadOnly')
$c = $store.Certificates | Where-Object { $_.Thumbprint -eq $env:DOC_THUMB } | Select-Object -First 1
if (-not $c) { throw 'Δεν βρέθηκε το πιστοποιητικό.' }
$bytes = [Convert]::FromBase64String($env:DOC_DATA)
$rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($c)
if ($rsa) { $sig = $rsa.SignData($bytes, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1) }
else { $ecd = [System.Security.Cryptography.X509Certificates.ECDsaCertificateExtensions]::GetECDsaPrivateKey($c); $sig = $ecd.SignData($bytes, [System.Security.Cryptography.HashAlgorithmName]::SHA256) }
[Convert]::ToBase64String($sig)"#, &[("DOC_THUMB", thumbprint.as_str()), ("DOC_DATA", data.as_str())])).await.map_err(|e| e.to_string())?
    }
    #[cfg(not(windows))]
    { let _ = (thumbprint, data); Err("not supported".into()) }
}
mod collab;
/// Συνεργασία στο τοπικό δίκτυο: έναρξη του αναμεταδότη· επιστρέφει θύρα, διακριτικό και διευθύνσεις IP.
#[tauri::command]
async fn collab_start() -> Result<serde_json::Value, String> {
    let (port, token, ips) = tauri::async_runtime::spawn_blocking(collab::start).await.map_err(|e| e.to_string())??;
    Ok(serde_json::json!({ "port": port, "token": token, "ips": ips }))
}
#[tauri::command]
fn collab_stop() { collab::stop(); }

/// Εκτέλεση σταθερού σεναρίου PowerShell (κρυφό παράθυρο) με παραμέτρους ως μεταβλητές περιβάλλοντος.
#[cfg(windows)]
fn run_ps(script: &str, env: &[(&str, &str)]) -> Result<String, String> {
    use std::os::windows::process::CommandExt;
    let mut cmd = std::process::Command::new("powershell");
    cmd.args(["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", &format!("[Console]::OutputEncoding=[Text.Encoding]::UTF8;{script}")]).creation_flags(0x0800_0000);
    for (k, v) in env { cmd.env(k, v); }
    let out = cmd.output().map_err(|e| e.to_string())?;
    if !out.status.success() { return Err(String::from_utf8_lossy(&out.stderr).trim().to_string()); }
    Ok(String::from_utf8_lossy(&out.stdout).trim().to_string())
}

/// Επαφές του Outlook (κλασικό Outlook, μέσω COM) ως JSON: [{name, email, company, title, phone, city, address}].
#[tauri::command]
async fn outlook_contacts() -> Result<String, String> {
    #[cfg(windows)]
    {
        tauri::async_runtime::spawn_blocking(|| run_ps(r#"$ErrorActionPreference='Stop'
$o = New-Object -ComObject Outlook.Application; $ns = $o.GetNamespace('MAPI'); $f = $ns.GetDefaultFolder(10)
$list = @(); foreach ($c in $f.Items) { if ($c.Class -eq 40) { $list += [pscustomobject]@{ name = $c.FullName; first = $c.FirstName; last = $c.LastName; email = $c.Email1Address; company = $c.CompanyName; title = $c.JobTitle; phone = $c.BusinessTelephoneNumber; mobile = $c.MobileTelephoneNumber; address = $c.BusinessAddressStreet; city = $c.BusinessAddressCity; zip = $c.BusinessAddressPostalCode; country = $c.BusinessAddressCountry } } }
ConvertTo-Json -InputObject $list -Compress"#, &[])).await.map_err(|e| e.to_string())?
    }
    #[cfg(not(windows))]
    { Err("not supported".into()) }
}

/// Πρόχειρο μήνυμα στο Outlook (COM) με σώμα HTML από αρχείο και προαιρετικά συνημμένα· εμφανίζεται για έλεγχο.
#[tauri::command]
async fn outlook_draft(to: String, subject: String, html_path: String, attachments: Vec<String>) -> Result<(), String> {
    #[cfg(windows)]
    {
        let att = attachments.join("|");
        tauri::async_runtime::spawn_blocking(move || run_ps(r#"$ErrorActionPreference='Stop'
$o = New-Object -ComObject Outlook.Application; $m = $o.CreateItem(0)
$m.To = $env:DOC_TO; $m.Subject = $env:DOC_SUBJECT
$m.HTMLBody = [IO.File]::ReadAllText($env:DOC_HTML, [Text.Encoding]::UTF8)
if ($env:DOC_ATT) { foreach ($a in $env:DOC_ATT.Split('|')) { if ($a) { [void]$m.Attachments.Add($a) } } }
$m.Display()"#, &[("DOC_TO", to.as_str()), ("DOC_SUBJECT", subject.as_str()), ("DOC_HTML", html_path.as_str()), ("DOC_ATT", att.as_str())]).map(|_| ())).await.map_err(|e| e.to_string())?
    }
    #[cfg(not(windows))]
    { let _ = (to, subject, html_path, attachments); Err("not supported".into()) }
}

/// Αντιγραφή αρχείου στο πρόχειρο των Windows (για επικόλληση σε Teams/Outlook/Εξερεύνηση).
#[tauri::command]
async fn clipboard_file(path: String) -> Result<(), String> {
    #[cfg(windows)]
    {
        tauri::async_runtime::spawn_blocking(move || run_ps("$ErrorActionPreference='Stop';Add-Type -AssemblyName System.Windows.Forms;$c=New-Object System.Collections.Specialized.StringCollection;[void]$c.Add($env:DOC_FILE);[System.Windows.Forms.Clipboard]::SetFileDropList($c)", &[("DOC_FILE", path.as_str())]).map(|_| ())).await.map_err(|e| e.to_string())?
    }
    #[cfg(not(windows))]
    { let _ = path; Err("not supported".into()) }
}

/// Ψηφιακή υπογραφή .docx με πιστοποιητικό των Windows (πρότυπο OPC, System.IO.Packaging του .NET):
/// εμφανίζει τον επιλογέα πιστοποιητικών των Windows και υπογράφει όλα τα μέρη του πακέτου.
#[tauri::command]
async fn opc_sign(path: String, purpose: String) -> Result<String, String> {
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        let script = r#"$ErrorActionPreference='Stop'
Add-Type -AssemblyName WindowsBase; Add-Type -AssemblyName System.Security
$store = New-Object System.Security.Cryptography.X509Certificates.X509Store('My','CurrentUser'); $store.Open('ReadOnly')
$certs = $store.Certificates.Find('FindByTimeValid',[DateTime]::Now,$false) | Where-Object { $_.HasPrivateKey }
$col = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2Collection; foreach($c in $certs){ [void]$col.Add($c) }
if ($col.Count -eq 0) { Write-Output 'NOCERT'; exit 0 }
$sel = [System.Security.Cryptography.X509Certificates.X509Certificate2UI]::SelectFromCollection($col,'DOC','Επιλέξτε πιστοποιητικό για την ψηφιακή υπογραφή',0)
if ($sel.Count -eq 0) { Write-Output 'CANCEL'; exit 0 }
$cert = $sel[0]
$pkg = [System.IO.Packaging.Package]::Open($env:DOC_SIGN_PATH,'Open','ReadWrite')
try {
  $dsm = New-Object System.IO.Packaging.PackageDigitalSignatureManager($pkg)
  $dsm.CertificateOption = 'InSignaturePart'; $dsm.HashAlgorithm = 'http://www.w3.org/2001/04/xmlenc#sha256'
  $parts = New-Object 'System.Collections.Generic.List[System.Uri]'
  foreach($p in $pkg.GetParts()){ if ($p.Uri.OriginalString -notlike '/_xmlsignatures*' -and $p.Uri.OriginalString -notlike '*/_rels/*' -and $p.ContentType -notlike '*digital-signature*') { $parts.Add($p.Uri) } }
  $sels = New-Object 'System.Collections.Generic.List[System.IO.Packaging.PackageRelationshipSelector]'; $seen = @{}
  $addSel = { param($src, $rels) foreach($r in $rels){ $k = $src.OriginalString + '|' + $r.RelationshipType; if (-not $seen.ContainsKey($k) -and $r.RelationshipType -notlike '*digital-signature*') { $seen[$k] = 1; $sels.Add((New-Object System.IO.Packaging.PackageRelationshipSelector($src, [System.IO.Packaging.PackageRelationshipSelectorType]::Type, $r.RelationshipType))) } } }
  & $addSel ([System.IO.Packaging.PackUriHelper]::PackageRootUri) $pkg.GetRelationships()
  foreach($p in $pkg.GetParts()){ if ($p.Uri.OriginalString -notlike '/_xmlsignatures*' -and $p.Uri.OriginalString -notlike '*/_rels/*') { & $addSel $p.Uri $p.GetRelationships() } }
  [void]$dsm.Sign($parts,$cert,$sels)
  Write-Output ('OK|' + $cert.GetNameInfo('SimpleName',$false) + '|' + $cert.Thumbprint)
} finally { $pkg.Close() }
"#;
        let out = std::process::Command::new("powershell")
            .args(["-NoProfile", "-NonInteractive", "-STA", "-ExecutionPolicy", "Bypass", "-Command", script])
            .env("DOC_SIGN_PATH", &path).env("DOC_SIGN_PURPOSE", &purpose)
            .creation_flags(0x0800_0000)
            .output().map_err(|e| e.to_string())?;
        let text = String::from_utf8_lossy(&out.stdout).trim().to_string();
        if !out.status.success() && text.is_empty() { return Err(String::from_utf8_lossy(&out.stderr).to_string()); }
        Ok(text)
    }
    #[cfg(not(windows))]
    { let _ = (path, purpose); Err("not supported".into()) }
}

/// Έλεγχος των υπογραφών OPC ενός .docx: επιστρέφει γραμμές «κατάσταση|υπογράφων|ημερομηνία|αποτύπωμα».
#[tauri::command]
async fn opc_verify(path: String) -> Result<String, String> {
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        let script = r#"$ErrorActionPreference='Stop'
Add-Type -AssemblyName WindowsBase
$pkg = [System.IO.Packaging.Package]::Open($env:DOC_SIGN_PATH,'Open','Read')
try {
  $dsm = New-Object System.IO.Packaging.PackageDigitalSignatureManager($pkg)
  foreach($s in $dsm.Signatures){ $v = $s.Verify(); $c = $s.Signer; $n = ''; $t = ''; if ($c) { $c2 = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($c); $n = $c2.GetNameInfo('SimpleName',$false); $t = $c2.Thumbprint; $ok = $c2.Verify() } else { $ok = $false }
    Write-Output ("$v|$n|$($s.SigningTime.ToString('o'))|$t|$ok") }
} finally { $pkg.Close() }
"#;
        let out = std::process::Command::new("powershell")
            .args(["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", script])
            .env("DOC_SIGN_PATH", &path)
            .creation_flags(0x0800_0000)
            .output().map_err(|e| e.to_string())?;
        Ok(String::from_utf8_lossy(&out.stdout).trim().to_string())
    }
    #[cfg(not(windows))]
    { let _ = path; Err("not supported".into()) }
}

/// Πολιτικές διαχειριστή: %ProgramData%\DOC\policies.json (ή /etc/doc/policies.json) και, στα Windows,
/// τιμές του μητρώου HKLM/HKCU\SOFTWARE\Policies\DOC (το HKLM υπερισχύει). Επιστρέφει JSON αντικείμενο.
#[tauri::command]
fn read_policies() -> String {
    let mut map = serde_json::Map::new();
    let file = if cfg!(windows) {
        std::env::var("ProgramData").map(|d| std::path::Path::new(&d).join("DOC").join("policies.json")).ok()
    } else {
        Some(std::path::PathBuf::from("/etc/doc/policies.json"))
    };
    if let Some(f) = file {
        if let Ok(txt) = std::fs::read_to_string(&f) {
            if let Ok(serde_json::Value::Object(o)) = serde_json::from_str::<serde_json::Value>(txt.trim_start_matches('\u{feff}')) {
                for (k, v) in o { map.insert(k, v); }
            }
        }
    }
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        for hive in ["HKCU", "HKLM"] {
            let out = std::process::Command::new("reg")
                .args(["query", &format!("{}\\SOFTWARE\\Policies\\DOC", hive)])
                .creation_flags(0x0800_0000)
                .output();
            if let Ok(o) = out {
                if !o.status.success() { continue; }
                let text = String::from_utf8_lossy(&o.stdout).to_string();
                for line in text.lines() {
                    let parts: Vec<&str> = line.trim().splitn(3, "    ").collect();
                    if parts.len() < 3 { continue; }
                    let (name, kind, val) = (parts[0].trim(), parts[1].trim(), parts[2].trim());
                    let v = match kind {
                        "REG_DWORD" | "REG_QWORD" => {
                            let n = u64::from_str_radix(val.trim_start_matches("0x"), 16).unwrap_or(0);
                            serde_json::Value::from(n)
                        }
                        _ => serde_json::Value::from(val.to_string()),
                    };
                    map.insert(name.to_string(), v);
                }
            }
        }
    }
    serde_json::Value::Object(map).to_string()
}

/// Φάκελος προσωρινών αρχείων.
#[tauri::command]
fn temp_dir() -> String {
    let d = std::env::temp_dir().join("DOC");
    let _ = std::fs::create_dir_all(&d);
    d.to_string_lossy().into_owned()
}

/// Σύνδεσμοι γρήγορης πρόσβασης: φάκελοι συγχρονισμού cloud που υπάρχουν στον υπολογιστή (OneDrive κ.ά.).
#[tauri::command]
fn cloud_folders() -> Vec<(String, String)> {
    let mut out = Vec::new();
    for (var, name) in [("OneDrive", "OneDrive"), ("OneDriveCommercial", "OneDrive (εργασία)")] {
        if let Ok(p) = std::env::var(var) {
            if std::path::Path::new(&p).is_dir() && !out.iter().any(|(_, q): &(String, String)| q == &p) {
                out.push((name.to_string(), p));
            }
        }
    }
    if let Ok(home) = std::env::var("USERPROFILE").or_else(|_| std::env::var("HOME")) {
        for (sub, name) in [("Dropbox", "Dropbox"), ("Google Drive", "Google Drive"), ("iCloudDrive", "iCloud Drive"), ("Documents", "Έγγραφα"), ("Desktop", "Επιφάνεια εργασίας")] {
            let p = std::path::Path::new(&home).join(sub);
            if p.is_dir() {
                out.push((name.to_string(), p.to_string_lossy().into_owned()));
            }
        }
    }
    out
}

/// Αποστολή αρχείου ως συνημμένου με το πρόγραμμα email του υπολογιστή (Simple MAPI: Outlook, Thunderbird κ.ά.).
#[tauri::command]
async fn send_mail(path: String, subject: String) -> Result<(), String> {
    #[cfg(windows)]
    {
        tauri::async_runtime::spawn_blocking(move || unsafe { win_mail::send(&path, &subject) }).await.map_err(|e| e.to_string())?
    }
    #[cfg(not(windows))]
    {
        let _ = (path, subject);
        Err("not supported".into())
    }
}

/// Αποστολή μηνύματος σε παραλήπτη (συγχώνευση email) μέσω του προεπιλεγμένου προγράμματος email (Simple MAPI).
#[tauri::command]
async fn send_mail_to(to: String, subject: String, body: String, attachment: Option<String>, show: bool) -> Result<(), String> {
    #[cfg(windows)]
    {
        tauri::async_runtime::spawn_blocking(move || unsafe { win_mail::send_to(&to, &subject, &body, attachment.as_deref(), show) }).await.map_err(|e| e.to_string())?
    }
    #[cfg(not(windows))]
    {
        let _ = (to, subject, body, attachment, show);
        Err("not supported".into())
    }
}

#[cfg(windows)]
mod win_mail {
    use windows::core::{s, w, PWSTR};
    use windows::Win32::System::LibraryLoader::{GetProcAddress, LoadLibraryW};
    use windows::Win32::System::Mapi::{MapiFileDescW, MapiMessageW, MapiRecipDescW, MAPI_DIALOG, MAPI_LOGON_UI};

    type SendMailW = unsafe extern "system" fn(usize, usize, *const MapiMessageW, u32, u32) -> u32;

    pub unsafe fn send(path: &str, subject: &str) -> Result<(), String> {
        unsafe {
            let lib = LoadLibraryW(w!("mapi32.dll")).map_err(|_| "Δεν βρέθηκε πρόγραμμα email.".to_string())?;
            let f = GetProcAddress(lib, s!("MAPISendMailW")).ok_or("Δεν βρέθηκε πρόγραμμα email.")?;
            let send: SendMailW = std::mem::transmute(f);
            let mut wpath: Vec<u16> = path.encode_utf16().chain(std::iter::once(0)).collect();
            let name = std::path::Path::new(path).file_name().map(|s| s.to_string_lossy().into_owned()).unwrap_or_default();
            let mut wname: Vec<u16> = name.encode_utf16().chain(std::iter::once(0)).collect();
            let mut wsubj: Vec<u16> = subject.encode_utf16().chain(std::iter::once(0)).collect();
            let mut file = MapiFileDescW { nPosition: u32::MAX, lpszPathName: PWSTR(wpath.as_mut_ptr()), lpszFileName: PWSTR(wname.as_mut_ptr()), ..Default::default() };
            let msg = MapiMessageW { lpszSubject: PWSTR(wsubj.as_mut_ptr()), nFileCount: 1, lpFiles: &mut file, ..Default::default() };
            let r = send(0, 0, &msg, MAPI_DIALOG | MAPI_LOGON_UI, 0);
            if r == 0 || r == 1 {
                Ok(()) // 1 = ο χρήστης ακύρωσε
            } else {
                Err(format!("Το πρόγραμμα email δεν απάντησε (κωδικός {r})."))
            }
        }
    }

    pub unsafe fn send_to(to: &str, subject: &str, body: &str, attachment: Option<&str>, show: bool) -> Result<(), String> {
        unsafe {
            let lib = LoadLibraryW(w!("mapi32.dll")).map_err(|_| "Δεν βρέθηκε πρόγραμμα email.".to_string())?;
            let f = GetProcAddress(lib, s!("MAPISendMailW")).ok_or("Δεν βρέθηκε πρόγραμμα email.")?;
            let send: SendMailW = std::mem::transmute(f);
            let wide = |t: &str| -> Vec<u16> { t.encode_utf16().chain(std::iter::once(0)).collect() };
            let mut wto = wide(to);
            let mut waddr = wide(&format!("SMTP:{to}"));
            let mut wsubj = wide(subject);
            let mut wbody = wide(body);
            let mut recip = MapiRecipDescW { ulRecipClass: 1, lpszName: PWSTR(wto.as_mut_ptr()), lpszAddress: PWSTR(waddr.as_mut_ptr()), ..Default::default() };
            let mut wpath = wide(attachment.unwrap_or(""));
            let name = attachment.and_then(|p| std::path::Path::new(p).file_name().map(|s| s.to_string_lossy().into_owned())).unwrap_or_default();
            let mut wname = wide(&name);
            let mut file = MapiFileDescW { nPosition: u32::MAX, lpszPathName: PWSTR(wpath.as_mut_ptr()), lpszFileName: PWSTR(wname.as_mut_ptr()), ..Default::default() };
            let msg = MapiMessageW {
                lpszSubject: PWSTR(wsubj.as_mut_ptr()),
                lpszNoteText: PWSTR(wbody.as_mut_ptr()),
                nRecipCount: 1,
                lpRecips: &mut recip,
                nFileCount: if attachment.is_some() { 1 } else { 0 },
                lpFiles: if attachment.is_some() { &mut file as *mut MapiFileDescW } else { std::ptr::null_mut() },
                ..Default::default()
            };
            let flags = if show { MAPI_DIALOG | MAPI_LOGON_UI } else { MAPI_LOGON_UI };
            let r = send(0, 0, &msg, flags, 0);
            if r == 0 || r == 1 { Ok(()) } else { Err(format!("Το πρόγραμμα email δεν απάντησε (κωδικός {r}).")) }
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
/// Μετάβαση από το παλιό αναγνωριστικό της εφαρμογής: οι φάκελοι δεδομένων (ρυθμίσεις, προσωρινή μνήμη
/// του WebView2 με τις ρυθμίσεις του χρήστη) μεταφέρονται στο νέο αναγνωριστικό πριν ανοίξει το παράθυρο.
fn migrate_app_data() {
    const OLD_ID: &str = "net.grafida.editor";
    const NEW_ID: &str = "net.doc.editor";
    for var in ["LOCALAPPDATA", "APPDATA"] {
        let Ok(base) = std::env::var(var) else { continue };
        let old = std::path::Path::new(&base).join(OLD_ID);
        let new = std::path::Path::new(&base).join(NEW_ID);
        if !old.exists() || new.exists() { continue; }
        if std::fs::rename(&old, &new).is_err() { let _ = copy_dir(&old, &new); }
    }
}
fn copy_dir(from: &std::path::Path, to: &std::path::Path) -> std::io::Result<()> {
    std::fs::create_dir_all(to)?;
    for e in std::fs::read_dir(from)? {
        let e = e?; let p = e.path(); let t = to.join(e.file_name());
        if p.is_dir() { copy_dir(&p, &t)?; } else { let _ = std::fs::copy(&p, &t); }
    }
    Ok(())
}

pub fn run() {
    migrate_app_data();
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
        .invoke_handler(tauri::generate_handler![read_file, write_file, startup_file, list_fonts, start_dictation, print_system, print_to_pdf, spell_check, spell_add, rename_file, backup_file, file_info, temp_dir, cloud_folders, send_mail, send_mail_to, read_policies, xslt_transform, metafiles_to_png, opc_sign, opc_verify, outlook_contacts, outlook_draft, clipboard_file, collab_start, collab_stop, cert_pick, cert_sign])
        .run(tauri::generate_context!())
        .expect("error while running DOC");
}
