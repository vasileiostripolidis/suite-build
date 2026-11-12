//! Ορθογραφικός έλεγχος με τα λεξικά των Windows (τα ίδια με τον έλεγχο του Office και της υπογράμμισης λαθών).
//! Κοινός για όλες τις εφαρμογές της σουίτας· σε άλλα λειτουργικά επιστρέφει «not supported».

/// Έλεγχος λέξης: (σωστή, προτάσεις έως 8).
pub fn check(word: &str, lang: &str) -> Result<(bool, Vec<String>), String> {
    #[cfg(windows)]
    {
        unsafe { win::check(word, lang).map_err(|e| e.to_string()) }
    }
    #[cfg(not(windows))]
    {
        let _ = (word, lang);
        Err("not supported".into())
    }
}

/// Προσθήκη λέξης στο λεξικό χρήστη των Windows.
pub fn add(word: &str, lang: &str) -> Result<(), String> {
    #[cfg(windows)]
    {
        unsafe { win::checker(lang).and_then(|c| c.Add(&windows::core::HSTRING::from(word))).map_err(|e| e.to_string()) }
    }
    #[cfg(not(windows))]
    {
        let _ = (word, lang);
        Err("not supported".into())
    }
}

#[cfg(windows)]
mod win {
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
