//! Κοινά μυστικά της σουίτας (π.χ. το κλειδί API του Claude): ένα αρχείο ανά όνομα στο %LOCALAPPDATA%\Suite,
//! ώστε η σύνδεση που γίνεται σε μία εφαρμογή να ισχύει αμέσως και στις άλλες.
//! Στα Windows το περιεχόμενο κρυπτογραφείται με DPAPI (CryptProtectData): το διαβάζει μόνο ο ίδιος χρήστης στον ίδιο υπολογιστή.

use std::path::PathBuf;

fn valid_name(name: &str) -> bool {
    !name.is_empty() && name.len() <= 32 && name.bytes().all(|b| b.is_ascii_lowercase() || b.is_ascii_digit() || b == b'-')
}

fn dir() -> Option<PathBuf> {
    #[cfg(windows)]
    let base = std::env::var_os("LOCALAPPDATA").map(PathBuf::from);
    #[cfg(not(windows))]
    let base = std::env::var_os("XDG_CONFIG_HOME").map(PathBuf::from).or_else(|| std::env::var_os("HOME").map(|h| PathBuf::from(h).join(".config")));
    base.map(|b| b.join("Suite"))
}

fn path(name: &str) -> Result<PathBuf, String> {
    if !valid_name(name) {
        return Err("Μη έγκυρο όνομα".into());
    }
    dir().map(|d| d.join(format!("{name}.secret"))).ok_or_else(|| "Δεν βρέθηκε ο φάκελος ρυθμίσεων".into())
}

/// Το αποθηκευμένο μυστικό (ή None αν δεν υπάρχει / δεν αποκρυπτογραφείται).
pub fn get(name: &str) -> Option<String> {
    let data = std::fs::read(path(name).ok()?).ok()?;
    let plain = unprotect(&data)?;
    String::from_utf8(plain).ok().filter(|s| !s.is_empty())
}

/// Αποθήκευση (κενή τιμή = διαγραφή).
pub fn set(name: &str, value: &str) -> Result<(), String> {
    let p = path(name)?;
    if value.is_empty() {
        return delete(name);
    }
    if let Some(d) = p.parent() {
        std::fs::create_dir_all(d).map_err(|e| format!("Δεν ήταν δυνατή η αποθήκευση: {e}"))?;
    }
    let data = protect(value.as_bytes()).ok_or("Δεν ήταν δυνατή η κρυπτογράφηση")?;
    let tmp = p.with_extension("tmp");
    std::fs::write(&tmp, &data).map_err(|e| format!("Δεν ήταν δυνατή η αποθήκευση: {e}"))?;
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        let _ = std::fs::set_permissions(&tmp, std::fs::Permissions::from_mode(0o600));
    }
    std::fs::rename(&tmp, &p).map_err(|e| format!("Δεν ήταν δυνατή η αποθήκευση: {e}"))
}

pub fn delete(name: &str) -> Result<(), String> {
    match std::fs::remove_file(path(name)?) {
        Ok(()) => Ok(()),
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => Ok(()),
        Err(e) => Err(format!("Δεν ήταν δυνατή η διαγραφή: {e}")),
    }
}

#[cfg(any(windows, suite_check))]
mod dpapi {
    use std::ffi::c_void;
    #[repr(C)]
    #[allow(non_snake_case)]
    pub struct DataBlob {
        pub cbData: u32,
        pub pbData: *mut u8,
    }
    #[cfg_attr(windows, link(name = "crypt32"))]
    extern "system" {
        pub fn CryptProtectData(input: *const DataBlob, descr: *const u16, entropy: *const DataBlob, reserved: *const c_void, prompt: *const c_void, flags: u32, out: *mut DataBlob) -> i32;
        pub fn CryptUnprotectData(input: *const DataBlob, descr: *mut *mut u16, entropy: *const DataBlob, reserved: *const c_void, prompt: *const c_void, flags: u32, out: *mut DataBlob) -> i32;
    }
    #[cfg_attr(windows, link(name = "kernel32"))]
    extern "system" {
        pub fn LocalFree(mem: *mut c_void) -> *mut c_void;
    }
    pub const UI_FORBIDDEN: u32 = 0x1;
    const ENTROPY: &[u8] = b"Suite/claude-key/v1";

    fn run(data: &[u8], encrypt: bool) -> Option<Vec<u8>> {
        let input = DataBlob { cbData: u32::try_from(data.len()).ok()?, pbData: data.as_ptr() as *mut u8 };
        let entropy = DataBlob { cbData: ENTROPY.len() as u32, pbData: ENTROPY.as_ptr() as *mut u8 };
        let mut out = DataBlob { cbData: 0, pbData: std::ptr::null_mut() };
        // SAFETY: δείκτες σε έγκυρα buffers για όλη τη διάρκεια της κλήσης· το αποτέλεσμα αποδεσμεύεται με LocalFree.
        unsafe {
            let ok = if encrypt {
                CryptProtectData(&input, std::ptr::null(), &entropy, std::ptr::null(), std::ptr::null(), UI_FORBIDDEN, &mut out)
            } else {
                CryptUnprotectData(&input, std::ptr::null_mut(), &entropy, std::ptr::null(), std::ptr::null(), UI_FORBIDDEN, &mut out)
            };
            if ok == 0 || out.pbData.is_null() {
                return None;
            }
            let v = std::slice::from_raw_parts(out.pbData, out.cbData as usize).to_vec();
            LocalFree(out.pbData as *mut c_void);
            Some(v)
        }
    }
    pub fn protect(data: &[u8]) -> Option<Vec<u8>> {
        run(data, true)
    }
    pub fn unprotect(data: &[u8]) -> Option<Vec<u8>> {
        run(data, false)
    }
}

#[cfg(windows)]
use dpapi::{protect, unprotect};
#[cfg(not(windows))]
fn protect(data: &[u8]) -> Option<Vec<u8>> {
    Some(data.to_vec()) // εκτός Windows: αρχείο με δικαιώματα μόνο για τον χρήστη (0600)
}
#[cfg(not(windows))]
fn unprotect(data: &[u8]) -> Option<Vec<u8>> {
    Some(data.to_vec())
}

#[cfg(test)]
mod tests {
    #[test]
    fn roundtrip_and_names() {
        let tmp = std::env::temp_dir().join(format!("suite-secret-test-{}", std::process::id()));
        std::env::set_var("XDG_CONFIG_HOME", &tmp);
        assert!(super::set("../x", "a").is_err());
        assert_eq!(super::get("claude-test"), None);
        super::set("claude-test", "sk-ant-123").unwrap();
        assert_eq!(super::get("claude-test").as_deref(), Some("sk-ant-123"));
        super::set("claude-test", "").unwrap();
        assert_eq!(super::get("claude-test"), None);
        let _ = std::fs::remove_dir_all(tmp);
    }
}
