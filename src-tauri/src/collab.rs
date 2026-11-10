//! Διακομιστής συνεργασίας στο τοπικό δίκτυο: μικρός αναμεταδότης WebSocket (μόνο std, χωρίς εξαρτήσεις).
//! Κάθε μήνυμα ενός πελάτη προωθείται σε όλους τους άλλους. Δεν αποθηκεύει τίποτα· η συγχώνευση γίνεται
//! στους πελάτες (Yjs). Πρόσβαση μόνο με το τυχαίο διακριτικό της πρόσκλησης.
use std::io::{Read, Write};
use std::net::{TcpListener, TcpStream, UdpSocket};
use std::sync::atomic::{AtomicBool, AtomicU64, Ordering};
use std::sync::{Arc, Mutex};

type Clients = Arc<Mutex<Vec<(u64, TcpStream)>>>;
pub struct Server { stop: Arc<AtomicBool>, port: u16 }
static SERVER: Mutex<Option<Server>> = Mutex::new(None);
static NEXT_ID: AtomicU64 = AtomicU64::new(1);

fn sha1(data: &[u8]) -> [u8; 20] {
    let mut h: [u32; 5] = [0x67452301, 0xEFCDAB89, 0x98BADCFE, 0x10325476, 0xC3D2E1F0];
    let mut msg = data.to_vec();
    let bits = (data.len() as u64).wrapping_mul(8);
    msg.push(0x80);
    while msg.len() % 64 != 56 { msg.push(0); }
    msg.extend_from_slice(&bits.to_be_bytes());
    for chunk in msg.chunks(64) {
        let mut w = [0u32; 80];
        for i in 0..16 { w[i] = u32::from_be_bytes([chunk[i * 4], chunk[i * 4 + 1], chunk[i * 4 + 2], chunk[i * 4 + 3]]); }
        for i in 16..80 { w[i] = (w[i - 3] ^ w[i - 8] ^ w[i - 14] ^ w[i - 16]).rotate_left(1); }
        let (mut a, mut b, mut c, mut d, mut e) = (h[0], h[1], h[2], h[3], h[4]);
        for (i, wi) in w.iter().enumerate() {
            let (f, k) = match i { 0..=19 => ((b & c) | (!b & d), 0x5A827999), 20..=39 => (b ^ c ^ d, 0x6ED9EBA1), 40..=59 => ((b & c) | (b & d) | (c & d), 0x8F1BBCDC), _ => (b ^ c ^ d, 0xCA62C1D6) };
            let t = a.rotate_left(5).wrapping_add(f).wrapping_add(e).wrapping_add(k).wrapping_add(*wi);
            e = d; d = c; c = b.rotate_left(30); b = a; a = t;
        }
        h[0] = h[0].wrapping_add(a); h[1] = h[1].wrapping_add(b); h[2] = h[2].wrapping_add(c); h[3] = h[3].wrapping_add(d); h[4] = h[4].wrapping_add(e);
    }
    let mut out = [0u8; 20];
    for i in 0..5 { out[i * 4..i * 4 + 4].copy_from_slice(&h[i].to_be_bytes()); }
    out
}
fn base64(data: &[u8]) -> String {
    const T: &[u8] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut s = String::new();
    for c in data.chunks(3) {
        let b = [c[0], *c.get(1).unwrap_or(&0), *c.get(2).unwrap_or(&0)];
        let n = ((b[0] as u32) << 16) | ((b[1] as u32) << 8) | b[2] as u32;
        s.push(T[(n >> 18) as usize & 63] as char); s.push(T[(n >> 12) as usize & 63] as char);
        s.push(if c.len() > 1 { T[(n >> 6) as usize & 63] as char } else { '=' });
        s.push(if c.len() > 2 { T[n as usize & 63] as char } else { '=' });
    }
    s
}
pub fn accept_key(key: &str) -> String { base64(&sha1(format!("{key}258EAFA5-E914-47DA-95CA-C5AB0DC85B11").as_bytes())) }

fn frame(payload: &[u8], opcode: u8) -> Vec<u8> {
    let mut f = vec![0x80 | opcode];
    let n = payload.len();
    if n < 126 { f.push(n as u8); } else if n < 65536 { f.push(126); f.extend_from_slice(&(n as u16).to_be_bytes()); } else { f.push(127); f.extend_from_slice(&(n as u64).to_be_bytes()); }
    f.extend_from_slice(payload);
    f
}
/// Ανάγνωση ενός πλήρους μηνύματος (με συνένωση τμημάτων). Επιστρέφει (opcode, δεδομένα).
fn read_message(s: &mut TcpStream) -> std::io::Result<(u8, Vec<u8>)> {
    let mut data = Vec::new(); let mut op0 = 0u8;
    loop {
        let mut h = [0u8; 2]; s.read_exact(&mut h)?;
        let fin = h[0] & 0x80 != 0; let op = h[0] & 0x0f; let masked = h[1] & 0x80 != 0;
        let mut len = (h[1] & 0x7f) as u64;
        if len == 126 { let mut b = [0u8; 2]; s.read_exact(&mut b)?; len = u16::from_be_bytes(b) as u64; } else if len == 127 { let mut b = [0u8; 8]; s.read_exact(&mut b)?; len = u64::from_be_bytes(b); }
        if len > 64 * 1024 * 1024 { return Err(std::io::Error::other("too large")); }
        let mut mask = [0u8; 4]; if masked { s.read_exact(&mut mask)?; }
        let mut p = vec![0u8; len as usize]; s.read_exact(&mut p)?;
        if masked { for (i, b) in p.iter_mut().enumerate() { *b ^= mask[i % 4]; } }
        if op >= 8 { return Ok((op, p)); } // έλεγχος (close/ping/pong)
        if op != 0 { op0 = op; }
        data.extend_from_slice(&p);
        if fin { return Ok((op0, data)); }
    }
}
fn handshake(s: &mut TcpStream, token: &str) -> bool {
    let mut buf = Vec::new(); let mut b = [0u8; 1];
    while !buf.ends_with(b"\r\n\r\n") { if s.read_exact(&mut b).is_err() || buf.len() > 8192 { return false; } buf.push(b[0]); }
    let req = String::from_utf8_lossy(&buf);
    let path = req.lines().next().and_then(|l| l.split_whitespace().nth(1)).unwrap_or("");
    let key = req.lines().find_map(|l| { let (k, v) = l.split_once(':')?; if k.trim().eq_ignore_ascii_case("sec-websocket-key") { Some(v.trim().to_string()) } else { None } });
    let ok = path.trim_start_matches('/') == token && key.is_some();
    if !ok { let _ = s.write_all(b"HTTP/1.1 403 Forbidden\r\nContent-Length: 0\r\n\r\n"); return false; }
    let resp = format!("HTTP/1.1 101 Switching Protocols\r\nUpgrade: websocket\r\nConnection: Upgrade\r\nSec-WebSocket-Accept: {}\r\n\r\n", accept_key(&key.unwrap()));
    s.write_all(resp.as_bytes()).is_ok()
}
fn client(mut s: TcpStream, clients: Clients, token: String, stop: Arc<AtomicBool>) {
    if !handshake(&mut s, &token) { return; }
    let id = NEXT_ID.fetch_add(1, Ordering::SeqCst);
    let Ok(w) = s.try_clone() else { return; };
    clients.lock().unwrap().push((id, w));
    while !stop.load(Ordering::SeqCst) {
        match read_message(&mut s) {
            Ok((8, _)) | Err(_) => break,
            Ok((9, p)) => { let _ = s.write_all(&frame(&p, 10)); }
            Ok((10, _)) => {}
            Ok((op, p)) => {
                let f = frame(&p, if op == 1 { 1 } else { 2 });
                let mut list = clients.lock().unwrap();
                list.retain_mut(|(cid, c)| *cid == id || c.write_all(&f).is_ok());
            }
        }
    }
    clients.lock().unwrap().retain(|(cid, _)| *cid != id);
    let _ = s.shutdown(std::net::Shutdown::Both);
}
fn local_ips() -> Vec<String> {
    let mut v = Vec::new();
    // χωρίς αποστολή πακέτων: η «σύνδεση» UDP επιλέγει μόνο τη διεπαφή εξόδου
    for target in ["10.255.255.255:1", "192.168.255.255:1", "172.31.255.255:1"] {
        if let Ok(sock) = UdpSocket::bind("0.0.0.0:0") { if sock.connect(target).is_ok() { if let Ok(a) = sock.local_addr() { let ip = a.ip().to_string(); if !ip.starts_with("0.") && !v.contains(&ip) { v.push(ip); } } } }
    }
    v
}
fn token() -> String {
    let mut seed = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d| d.as_nanos()).unwrap_or(1) as u64 ^ (std::process::id() as u64) << 20;
    let addr = &seed as *const u64 as u64; seed ^= addr.rotate_left(17);
    let mut s = String::new();
    for _ in 0..16 { seed ^= seed << 13; seed ^= seed >> 7; seed ^= seed << 17; s.push(b"abcdefghjkmnpqrstuvwxyz23456789"[(seed % 31) as usize] as char); }
    s
}

pub fn start() -> Result<(u16, String, Vec<String>), String> {
    let mut g = SERVER.lock().unwrap();
    if let Some(sv) = g.take() { sv.stop.store(true, Ordering::SeqCst); let _ = TcpStream::connect(("127.0.0.1", sv.port)); }
    let listener = TcpListener::bind("0.0.0.0:0").map_err(|e| e.to_string())?;
    let port = listener.local_addr().map_err(|e| e.to_string())?.port();
    let tok = token(); let stop = Arc::new(AtomicBool::new(false)); let clients: Clients = Arc::new(Mutex::new(Vec::new()));
    let (t2, s2) = (tok.clone(), stop.clone());
    std::thread::spawn(move || {
        for conn in listener.incoming() {
            if s2.load(Ordering::SeqCst) { break; }
            if let Ok(c) = conn { let _ = c.set_nodelay(true); let (cl, tk, st) = (clients.clone(), t2.clone(), s2.clone()); std::thread::spawn(move || client(c, cl, tk, st)); }
        }
        for (_, c) in clients.lock().unwrap().iter() { let _ = c.shutdown(std::net::Shutdown::Both); }
    });
    *g = Some(Server { stop, port });
    Ok((port, tok, local_ips()))
}
pub fn stop() {
    if let Some(sv) = SERVER.lock().unwrap().take() { sv.stop.store(true, Ordering::SeqCst); let _ = TcpStream::connect(("127.0.0.1", sv.port)); }
}

#[cfg(test)]
mod tests {
    #[test]
    #[test]
    #[ignore]
    fn serve() { let (p, t, ips) = super::start().unwrap(); println!("SERVE {p} {t} {ips:?}"); std::thread::sleep(std::time::Duration::from_secs(90)); }
    #[test]
    fn accept() { assert_eq!(super::accept_key("dGhlIHNhbXBsZSBub25jZQ=="), "s3pPLMBiTxaQ9kYGzzhZRbK+xOo="); }
}
