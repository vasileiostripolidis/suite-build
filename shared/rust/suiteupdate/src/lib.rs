//! Κοινή ενημέρωση της σουίτας.
//!
//! Κάθε εφαρμογή (DOC, XLS, PPT, ONE) ενημερώνει τον εαυτό της με το Tauri updater. Αυτό το crate προσθέτει τις
//! «αδελφές» εφαρμογές: βρίσκει όσες είναι εγκατεστημένες και παλιές, κατεβάζει το πρόγραμμα εγκατάστασής τους,
//! ελέγχει την υπογραφή του με το ίδιο δημόσιο κλειδί που χρησιμοποιεί ο updater, και το εγκαθιστά σιωπηλά
//! μόλις κλείσει η αντίστοιχη εφαρμογή (ώστε να μη χαθεί ποτέ μη αποθηκευμένη δουλειά).
//!
//! Οι λήψεις γίνονται με το PowerShell των Windows (TLS του συστήματος), όπως και στο Suite_Setup.

pub mod secret;
use base64::Engine;
use serde::{Deserialize, Serialize};

const BASE: &str = "https://github.com/vasileiostripolidis/suite-releases/releases/latest/download/";

/// Οι εφαρμογές της σουίτας: (id, όνομα προϊόντος = κλειδί απεγκατάστασης = όνομα εκτελέσιμου).
pub const APPS: &[(&str, &str)] = &[("doc", "DOC"), ("xls", "XLS"), ("ppt", "PPT"), ("one", "ONE")];

#[derive(Serialize, Clone, Debug)]
pub struct Sibling {
    pub id: String,
    pub name: String,
    pub installed: String,
    pub latest: String,
    pub running: bool,
}

#[derive(Deserialize)]
struct Manifest {
    version: String,
    platforms: std::collections::HashMap<String, Platform>,
}
#[derive(Deserialize)]
struct Platform {
    url: String,
    signature: String,
}

/// Σύγκριση εκδόσεων «1.21.3» (αριθμητικά ανά τμήμα· ό,τι δεν είναι αριθμός μετρά ως 0).
pub fn newer(a: &str, b: &str) -> bool {
    let p = |s: &str| s.trim_start_matches('v').split(['.', '-', '+']).take(3).map(|x| x.parse::<u64>().unwrap_or(0)).collect::<Vec<_>>();
    let (x, y) = (p(a), p(b));
    for i in 0..3 {
        let (u, v) = (*x.get(i).unwrap_or(&0), *y.get(i).unwrap_or(&0));
        if u != v {
            return u > v;
        }
    }
    false
}

#[cfg(windows)]
fn hidden(cmd: &mut std::process::Command) -> &mut std::process::Command {
    use std::os::windows::process::CommandExt;
    cmd.creation_flags(0x0800_0000) // CREATE_NO_WINDOW
}
#[cfg(not(windows))]
fn hidden(cmd: &mut std::process::Command) -> &mut std::process::Command {
    cmd
}

fn powershell(script: &str) -> Result<String, String> {
    let out = hidden(std::process::Command::new("powershell.exe").args(["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", script]))
        .output()
        .map_err(|e| format!("PowerShell: {e}"))?;
    if !out.status.success() {
        return Err(String::from_utf8_lossy(&out.stdout).trim().to_string());
    }
    Ok(String::from_utf8_lossy(&out.stdout).trim().to_string())
}

fn ps_quote(s: &str) -> String {
    format!("'{}'", s.replace('\'', "''"))
}

/// Η εγκατεστημένη έκδοση μιας εφαρμογής (από την καταχώριση απεγκατάστασης του τρέχοντος χρήστη).
pub fn installed_version(name: &str) -> Option<String> {
    let key = format!(r"HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\{name}");
    let out = hidden(std::process::Command::new("reg").args(["query", &key, "/v", "DisplayVersion"])).output().ok()?;
    if !out.status.success() {
        return None;
    }
    let text = String::from_utf8_lossy(&out.stdout);
    text.lines().find(|l| l.contains("DisplayVersion")).and_then(|l| l.split_whitespace().last()).map(str::to_string)
}

/// Τρέχει αυτή τη στιγμή η εφαρμογή;
pub fn is_running(name: &str) -> bool {
    hidden(std::process::Command::new("tasklist").args(["/FI", &format!("IMAGENAME eq {name}.exe"), "/NH", "/FO", "CSV"]))
        .output()
        .map(|o| String::from_utf8_lossy(&o.stdout).to_ascii_lowercase().contains(&format!("\"{}.exe\"", name.to_ascii_lowercase())))
        .unwrap_or(false)
}

fn manifest(id: &str) -> Result<Manifest, String> {
    let url = format!("{BASE}{id}.json");
    let script = format!(
        "$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue'; try {{ [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12 }} catch {{}}; try {{ (Invoke-WebRequest -UseBasicParsing -Uri {}).Content }} catch {{ Write-Output $_.Exception.Message; exit 1 }}",
        ps_quote(&url)
    );
    let text = powershell(&script)?;
    serde_json::from_str(&text).map_err(|e| format!("{id}.json: {e}"))
}

/// Οι άλλες εφαρμογές της σουίτας που είναι εγκατεστημένες και έχουν νεότερη έκδοση.
pub fn outdated_siblings(me: &str) -> Vec<Sibling> {
    let mut list = Vec::new();
    for (id, name) in APPS {
        if *id == me {
            continue;
        }
        let Some(installed) = installed_version(name) else { continue };
        let Ok(m) = manifest(id) else { continue };
        if newer(&m.version, &installed) {
            list.push(Sibling { id: id.to_string(), name: name.to_string(), installed, latest: m.version, running: is_running(name) });
        }
    }
    list
}

fn verify(data: &[u8], signature_b64: &str, pubkey_b64: &str, version: &str) -> Result<(), String> {
    let dec = |s: &str| -> Result<String, String> {
        let b = base64::engine::general_purpose::STANDARD.decode(s.trim()).map_err(|e| e.to_string())?;
        String::from_utf8(b).map_err(|e| e.to_string())
    };
    let pk = minisign_verify::PublicKey::decode(&dec(pubkey_b64)?).map_err(|e| format!("κλειδί: {e}"))?;
    let sig = minisign_verify::Signature::decode(&dec(signature_b64)?).map_err(|e| format!("υπογραφή: {e}"))?;
    pk.verify(data, &sig, true).map_err(|_| "η υπογραφή δεν είναι έγκυρη".to_string())?;
    // όπως ο Tauri updater: η υπογεγραμμένη έκδοση πρέπει να συμφωνεί με αυτή που ανακοινώθηκε
    let tc = sig.trusted_comment();
    if tc.contains("file:") && !tc.contains(&format!("_{version}_")) {
        return Err("η υπογεγραμμένη έκδοση δεν συμφωνεί".into());
    }
    Ok(())
}

/// Κατεβάζει, ελέγχει και προγραμματίζει την ενημέρωση των εφαρμογών `ids`.
/// Η εγκατάσταση κάθε εφαρμογής γίνεται σιωπηλά από μια κρυφή διεργασία, μόλις η εφαρμογή δεν τρέχει.
/// Επιστρέφει τα ονόματα όσων προγραμματίστηκαν.
pub fn update(ids: &[String], pubkey_b64: &str) -> Result<Vec<String>, String> {
    let dir = std::env::temp_dir().join("suite-update");
    std::fs::create_dir_all(&dir).map_err(|e| e.to_string())?;
    let mut done = Vec::new();
    let mut errors = Vec::new();
    for id in ids {
        let Some((_, name)) = APPS.iter().find(|(i, _)| i == id) else { continue };
        let r = (|| -> Result<(), String> {
            let m = manifest(id)?;
            let p = m.platforms.get("windows-x86_64").ok_or("δεν υπάρχει έκδοση για Windows")?;
            let file = dir.join(format!("{name}_{}_setup.exe", m.version));
            let script = format!(
                "$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue'; try {{ [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12 }} catch {{}}; try {{ Invoke-WebRequest -UseBasicParsing -Uri {} -OutFile {} }} catch {{ Write-Output $_.Exception.Message; exit 1 }}",
                ps_quote(&p.url),
                ps_quote(&file.to_string_lossy())
            );
            powershell(&script)?;
            let data = std::fs::read(&file).map_err(|e| e.to_string())?;
            if let Err(e) = verify(&data, &p.signature, pubkey_b64, &m.version) {
                let _ = std::fs::remove_file(&file);
                return Err(e);
            }
            schedule(name, &m.version, &file)
        })();
        match r {
            Ok(()) => done.push(name.to_string()),
            Err(e) => errors.push(format!("{name}: {e}")),
        }
    }
    if done.is_empty() && !errors.is_empty() {
        return Err(errors.join("; "));
    }
    Ok(done)
}

/// Κρυφή διεργασία που περιμένει να κλείσει η εφαρμογή (έως 7 ημέρες), ξαναελέγχει την εγκατεστημένη έκδοση
/// (μπορεί να ενημερώθηκε στο μεταξύ μόνη της) και τρέχει το πρόγραμμα εγκατάστασης σιωπηλά.
fn schedule(name: &str, version: &str, file: &std::path::Path) -> Result<(), String> {
    let key = format!(r"HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\{name}");
    let script = format!(
        r#"$n={n}; $v={v}; $f={f}; $k={k}
$end=(Get-Date).AddDays(7)
function Busy {{ [bool](Get-Process -Name $n -ErrorAction SilentlyContinue) -or [bool](Get-Process -Name ($n+'_*setup*') -ErrorAction SilentlyContinue) }}
while ((Get-Date) -lt $end) {{
  if (-not (Busy)) {{ Start-Sleep -Seconds 15; if (-not (Busy)) {{ break }} }}
  Start-Sleep -Seconds 10
}}
if (Busy) {{ exit 0 }}
$cur=(Get-ItemProperty -Path $k -ErrorAction SilentlyContinue).DisplayVersion
function V($s) {{ $p=($s -replace '^v','').Split('.-+'); [int[]]@($p[0],$p[1],$p[2] | ForEach-Object {{ if ($_ -match '^\d+$') {{ [int]$_ }} else {{ 0 }} }}) }}
$a=V $v; $b=V "$cur"; $go=$true
if ($cur) {{ $go=$false; for ($i=0; $i -lt 3; $i++) {{ if ($a[$i] -ne $b[$i]) {{ $go=($a[$i] -gt $b[$i]); break }} }} }}
if ($go) {{ Start-Process -FilePath $f -ArgumentList '/S' -Wait -WindowStyle Hidden }}
Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue
"#,
        n = ps_quote(name),
        v = ps_quote(version),
        f = ps_quote(&file.to_string_lossy()),
        k = ps_quote(&key)
    );
    // -EncodedCommand: UTF-16LE σε base64 (χωρίς προβλήματα με εισαγωγικά και ελληνικές διαδρομές)
    let utf16: Vec<u8> = script.encode_utf16().flat_map(|u| u.to_le_bytes()).collect();
    let enc = base64::engine::general_purpose::STANDARD.encode(utf16);
    let mut cmd = std::process::Command::new("powershell.exe");
    cmd.args(["-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden", "-ExecutionPolicy", "Bypass", "-EncodedCommand", &enc]);
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        // CREATE_NO_WINDOW | DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP | CREATE_BREAKAWAY_FROM_JOB:
        // συνεχίζει να τρέχει όταν η εφαρμογή κλείσει για τη δική της ενημέρωση
        cmd.creation_flags(0x0800_0000 | 0x0000_0008 | 0x0000_0200 | 0x0100_0000);
    }
    cmd.stdin(std::process::Stdio::null()).stdout(std::process::Stdio::null()).stderr(std::process::Stdio::null());
    match cmd.spawn() {
        Ok(_) => Ok(()),
        Err(_) => {
            // χωρίς breakaway (αν η διεργασία ανήκει σε job που δεν το επιτρέπει)
            #[cfg(windows)]
            {
                use std::os::windows::process::CommandExt;
                cmd.creation_flags(0x0800_0000 | 0x0000_0008 | 0x0000_0200);
            }
            cmd.spawn().map(|_| ()).map_err(|e| e.to_string())
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn versions() {
        assert!(newer("1.21.4", "1.21.3"));
        assert!(newer("0.15.0", "0.14.9"));
        assert!(!newer("1.2.0", "1.2.0"));
        assert!(!newer("1.2.0", "1.10.0"));
        assert!(newer("v2.0.0", "1.99.99"));
    }
}

#[cfg(test)]
mod sig_tests {
    /// Ελέγχει μια πραγματική έκδοση όταν δοθούν αρχεία (SUITE_TEST_JSON, SUITE_TEST_EXE, SUITE_TEST_PUB).
    #[test]
    fn real_signature() {
        let (Ok(j), Ok(e), Ok(p)) = (std::env::var("SUITE_TEST_JSON"), std::env::var("SUITE_TEST_EXE"), std::env::var("SUITE_TEST_PUB")) else { return };
        let m: super::Manifest = serde_json::from_str(&std::fs::read_to_string(j).unwrap()).unwrap();
        let pl = &m.platforms["windows-x86_64"];
        let data = std::fs::read(e).unwrap();
        let pk = std::fs::read_to_string(p).unwrap();
        super::verify(&data, &pl.signature, &pk, &m.version).expect("έγκυρη υπογραφή");
        let mut bad = data.clone();
        bad[1000] ^= 1;
        assert!(super::verify(&bad, &pl.signature, &pk, &m.version).is_err());
        assert!(super::verify(&data, &pl.signature, &pk, "9.9.9").is_err());
    }
}
