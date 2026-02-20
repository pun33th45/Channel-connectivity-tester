#![windows_subsystem = "windows"]
// Proxim Wireless Telnet Device Manager
// Login: generic two-phase flow (auth → detect → channels)
// Supports: NGP (Tsunami MP), SX1, SX3, and other Proxim devices

use eframe::egui;
use std::net::TcpStream;
use std::io::{Read, Write};
use std::time::{Duration, SystemTime, UNIX_EPOCH};
use std::sync::{Arc, Mutex};
use std::thread;
use rust_xlsxwriter::{Workbook, Format, Color};
use rfd::FileDialog;


// ══════════════════════════════════════════════════════════════
// DEVICE TYPE
// ══════════════════════════════════════════════════════════════

#[derive(Clone, Debug, PartialEq)]
enum DeviceType {
    Unknown,
    ProximNGP,      // Tsunami MP-10150 / MP-10x (NGP) family
    ProximSX1,      // ORiNOCO SX-1
    ProximSX3,      // ORiNOCO SX-3
    ProximGeneric,  // Other Proxim / ORiNOCO device
}

impl DeviceType {
    fn label(&self) -> &'static str {
        match self {
            DeviceType::ProximNGP     => "Proxim Tsunami MP (NGP)",
            DeviceType::ProximSX1     => "Proxim ORiNOCO SX-1",
            DeviceType::ProximSX3     => "Proxim ORiNOCO SX-3",
            DeviceType::ProximGeneric => "Proxim Wireless Device",
            DeviceType::Unknown       => "Unknown Device",
        }
    }
}

// ══════════════════════════════════════════════════════════════
// PROMPT / RESPONSE DETECTION
// ══════════════════════════════════════════════════════════════

/// Strip any leftover ANSI/VT escape remnants from a string.
/// After the byte-level stripper removes ESC, sequences like `[32m` or `[0m`
/// may remain as literal ASCII text.  Remove them here before prompt detection.
fn strip_ansi_remnants(s: &str) -> String {
    // Remove patterns: '[' followed by digits/semicolons/spaces followed by a letter
    let mut out = String::with_capacity(s.len());
    let bytes = s.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'[' {
            // Check if this looks like a stranded CSI: [digits/;/<space> + letter]
            let mut j = i + 1;
            while j < bytes.len() && (bytes[j].is_ascii_digit() || bytes[j] == b';' || bytes[j] == b' ') {
                j += 1;
            }
            if j < bytes.len() && bytes[j].is_ascii_alphabetic() && j > i + 1 {
                // skip from i through j (the final letter)
                i = j + 1;
                continue;
            }
        }
        out.push(bytes[i] as char);
        i += 1;
    }
    out
}

/// True if the last non-empty line looks like a CLI command prompt.
/// Intentionally generic: any line ending # > $ % is accepted.
fn is_prompt(data: &str) -> bool {
    if data.trim().is_empty() { return false; }
    for line in data.lines().rev() {
        let t = line.trim();
        if t.is_empty() { continue; }
        // Strip any leftover ANSI remnants before checking the prompt character
        let clean = strip_ansi_remnants(t);
        let c = clean.trim();
        if c.ends_with('#') || c.ends_with('>') || c.ends_with('$') || c.ends_with('%') {
            return true;
        }
        break;
    }
    false
}

/// True if the data ends at any kind of input-waiting point:
/// command prompts OR authentication prompts (Username:, Password:, Login:).
fn is_any_stopping_point(data: &str) -> bool {
    if is_prompt(data) { return true; }
    if data.trim().is_empty() { return false; }
    for line in data.lines().rev() {
        let t = line.trim();
        if t.is_empty() { continue; }
        let tl = t.to_lowercase();
        // Auth prompts end with ':' and contain known keywords
        if tl.ends_with(':') && (
            tl.contains("user") || tl.contains("login") ||
            tl.contains("password") || tl.contains("pass")
        ) { return true; }
        // Some devices show "username: " (colon+space on same line)
        if (tl.contains("username") || tl.contains("login:") || tl.contains("password:"))
            && t.len() < 40
        { return true; }
        break;
    }
    false
}

/// True if the response clearly indicates a credential failure.
fn is_auth_failure(data: &str) -> bool {
    let l = data.to_lowercase();
    l.contains("login incorrect") || l.contains("authentication fail")
        || l.contains("access denied")  || l.contains("invalid password")
        || l.contains("bad password")   || l.contains("login failed")
        || l.contains("permission denied") || l.contains("invalid credentials")
        || l.contains("incorrect password")
}

fn is_commit_done(data: &str) -> bool {
    let l = data.to_lowercase();
    // NGP: "Configuration Applied Successfully", "Commit successful", "Applied Successfully"
    // SX / generic: "done", "ok", "success", "saved", "complete"
    l.contains("configuration applied")
        || l.contains("commit successful")
        || l.contains("applied successfully")
        || l.contains("successfully applied")
        || l.contains("configuration saved")
        || l.contains("config saved")
        || l.contains("settings saved")
        || l.contains("channel changed")
        || l.contains("change successful")
}

fn is_error_response(data: &str) -> bool {
    let l = data.to_lowercase();
    // Use specific multi-word patterns only — single words like "error" or "invalid"
    // appear in legitimate SX device output and must not trigger false failures.
    l.contains("unknown command")
        || l.contains("bad command")
        || l.contains("command not found")
        || l.contains("syntax error")
        || l.contains("invalid command")
        || l.contains("invalid syntax")
        || l.contains("not recognized")
        || l.contains("no such command")
}

// ══════════════════════════════════════════════════════════════
// ENUMS / STRUCTS
// ══════════════════════════════════════════════════════════════

#[derive(PartialEq, Clone, Copy)]
enum Screen { Dashboard, Logs }

#[derive(PartialEq)]
enum AppState { Login, Connected }

#[derive(PartialEq)]
enum LoginState { Idle, Connecting }

#[derive(Clone, Debug)]
enum ChannelSetStatus {
    Idle,
    InProgress(String),
    Success(u32, u32),
    Failed(String),
}

#[derive(PartialEq, Clone, Copy)]
enum ChannelSelectionMode { All, Custom }

#[derive(Clone, Debug)]
struct MultiDiagResult {
    channel: u32,
    freq:    u32,
    passed:  bool,  // true = Link UP, false = Link DOWN
}

#[derive(Clone, Debug)]
enum MultiDiagStatus {
    Idle,
    Running { index: usize, channel: u32, freq: u32, step: String },
    Completed,
    Stopped,
}

#[derive(PartialEq, Clone, Debug)]
enum SuWindowPhase {
    InputForm,
    Checking,
    LinkOk,
    LinkFailed(String),
}

// ══════════════════════════════════════════════════════════════
// RUN GUARD — resets the running flag on thread exit or panic
// ══════════════════════════════════════════════════════════════

struct RunGuard(Arc<Mutex<bool>>);
impl Drop for RunGuard {
    fn drop(&mut self) {
        if let Ok(mut g) = self.0.lock() { *g = false; }
    }
}

// ══════════════════════════════════════════════════════════════
// LOGIN RESULT (background thread → UI thread)
// ══════════════════════════════════════════════════════════════

struct LoginSuccess {
    stream:      TcpStream,
    channels:    Vec<(u32, u32)>,
    device_type: DeviceType,
}

unsafe impl Send for LoginSuccess {}

type LoginResult = Option<Result<LoginSuccess, String>>;

// ══════════════════════════════════════════════════════════════
// APP STRUCT
// ══════════════════════════════════════════════════════════════

struct TelnetApp {
    state:            AppState,
    ip_address:       String,
    username:         String,
    password:         String,
    login_error:      String,
    login_state:      LoginState,
    login_result:     Arc<Mutex<LoginResult>>,
    telnet_stream:    Option<TcpStream>,
    connected_ip:     String,
    connection_time:  Option<SystemTime>,
    device_type:      DeviceType,
    current_screen:   Screen,
    session_logs:     Vec<String>,
    log_filter:       String,
    show_channel_dialog:    bool,
    selected_channel:       usize,
    channel_set_status:     Arc<Mutex<ChannelSetStatus>>,
    channel_selection_mode: ChannelSelectionMode,
    ping_buffer:        Arc<Mutex<String>>,
    is_ping_running:    Arc<Mutex<bool>>,
    show_ping_dialog:   bool,
    ping_target:        String,
    ping_output:        String,
    ping_duration_secs: u32,
    available_channels:          Vec<(u32, u32)>,
    selected_channels_for_diag: Vec<bool>,
    // ── Multi-device diagnostic ──────────────────────────────────────────
    su_ip:                   String,
    su_username:             String,
    su_password:             String,
    show_su_window:          bool,
    su_window_phase:         SuWindowPhase,
    su_link_result:          Arc<Mutex<Option<Result<(), String>>>>,
    is_multi_diag_running:   Arc<Mutex<bool>>,
    multi_stop_requested:    Arc<Mutex<bool>>,
    multi_diag_status:       Arc<Mutex<MultiDiagStatus>>,
    multi_diag_results:      Arc<Mutex<Vec<MultiDiagResult>>>,
    show_multi_results:      bool,
    multi_export_message:    String,
}

impl Default for TelnetApp {
    fn default() -> Self {
        Self {
            state:           AppState::Login,
            ip_address:      "169.254.128.132".into(),
            username:        "admin".into(),
            password:        "public".into(),
            login_error:     String::new(),
            login_state:     LoginState::Idle,
            login_result:    Arc::new(Mutex::new(None)),
            telnet_stream:   None,
            connected_ip:    String::new(),
            connection_time: None,
            device_type:     DeviceType::Unknown,
            current_screen:  Screen::Dashboard,
            session_logs:    Vec::new(),
            log_filter:      String::new(),
            show_channel_dialog: false,
            selected_channel:    0,
            channel_set_status:  Arc::new(Mutex::new(ChannelSetStatus::Idle)),
            channel_selection_mode: ChannelSelectionMode::All,
            ping_buffer:        Arc::new(Mutex::new(String::new())),
            is_ping_running:    Arc::new(Mutex::new(false)),
            show_ping_dialog:   false,
            ping_target:        String::new(),
            ping_output:        String::new(),
            ping_duration_secs: 10,
            available_channels:          Vec::new(),
            selected_channels_for_diag: Vec::new(),
            su_ip:                   String::new(),
            su_username:             "admin".into(),
            su_password:             String::new(),
            show_su_window:          false,
            su_window_phase:         SuWindowPhase::InputForm,
            su_link_result:          Arc::new(Mutex::new(None)),
            is_multi_diag_running:   Arc::new(Mutex::new(false)),
            multi_stop_requested:    Arc::new(Mutex::new(false)),
            multi_diag_status:       Arc::new(Mutex::new(MultiDiagStatus::Idle)),
            multi_diag_results:      Arc::new(Mutex::new(Vec::new())),
            show_multi_results:      false,
            multi_export_message:    String::new(),
        }
    }
}

// ══════════════════════════════════════════════════════════════
// UTILITIES
// ══════════════════════════════════════════════════════════════

fn get_timestamp() -> String {
    match SystemTime::now().duration_since(UNIX_EPOCH) {
        Ok(d) => { let s = d.as_secs(); format!("{:02}:{:02}:{:02}", (s/3600)%24, (s/60)%60, s%60) }
        Err(_) => "00:00:00".into(),
    }
}

fn get_file_timestamp() -> String {
    match SystemTime::now().duration_since(UNIX_EPOCH) {
        Ok(duration) => {
            let ts = duration.as_secs();
            let d  = ts / 86400;
            let y  = 1970 + d / 365;
            let rd = d % 365;
            let mo = rd / 30 + 1;
            let da = rd % 30 + 1;
            let st = ts % 86400;
            format!("{:04}{:02}{:02}_{:02}{:02}{:02}", y, mo, da, st/3600, (st%3600)/60, st%60)
        }
        Err(_) => "20260101_000000".to_string(),
    }
}

fn format_session_duration(start: SystemTime) -> String {
    match SystemTime::now().duration_since(start) {
        Ok(d) => { let s = d.as_secs(); format!("{:02}:{:02}:{:02}", s/3600, (s%3600)/60, s%60) }
        Err(_) => "00:00:00".into(),
    }
}

// ══════════════════════════════════════════════════════════════
// TELNET IAC STRIPPING
// ══════════════════════════════════════════════════════════════

fn strip_telnet_codes(data: &[u8]) -> Vec<u8> {
    let mut result = Vec::new();
    let mut i = 0;
    while i < data.len() {
        if data[i] == 0xFF {
            if i + 1 < data.len() {
                match data[i + 1] {
                    0xFA => { i += 2; while i < data.len() && data[i] != 0xF0 { i += 1; } i += 1; }
                    0xFB | 0xFC | 0xFD | 0xFE => { i += 3; }
                    _ => { i += 2; }
                }
            } else { i += 1; }
        } else { result.push(data[i]); i += 1; }
    }
    result
}

// ══════════════════════════════════════════════════════════════
// READ FUNCTIONS
// ══════════════════════════════════════════════════════════════

/// Returns true if the accumulated output ends with a "-- More --" style
/// pagination prompt.  Used to auto-continue paginated CLI output.
fn is_more_prompt(data: &str) -> bool {
    let t = data.trim_end();
    if t.is_empty() { return false; }
    let last = t.lines().last().unwrap_or("").trim().to_lowercase();
    last.contains("--more--") || last.contains("-- more --")
        || last.contains("press any key") || last.contains("<more>")
        || last == "more" || last.ends_with("--more")
}

/// Read until a CLI command prompt is detected (#, >, $, %).
/// Used after the auth phase when we know we have a shell.
/// Automatically sends space to continue past "-- More --" pagination.
fn read_until_prompt(stream: &mut TcpStream, timeout_ms: u64) -> Result<String, String> {
    let mut acc = String::new();
    let mut buf = [0u8; 4096];
    let start   = std::time::Instant::now();
    let timeout = Duration::from_millis(timeout_ms);
    let mut wb  = 0u32;
    // ANSI escape sequence state (persists across buffer chunks)
    let mut in_esc = false;
    let mut in_csi = false;

    loop {
        if start.elapsed() >= timeout {
            return if acc.is_empty() { Err(format!("Timeout {}ms", timeout_ms)) } else { Ok(acc) };
        }
        match stream.read(&mut buf) {
            Ok(0) => return if acc.is_empty() { Err("Connection closed".into()) } else { Ok(acc) },
            Ok(n) => {
                wb = 0;
                let clean = strip_telnet_codes(&buf[..n]);
                for &b in &clean {
                    if in_csi {
                        // CSI final byte is 0x40–0x7E; skip everything until then
                        if b >= 0x40 && b <= 0x7E { in_csi = false; in_esc = false; }
                    } else if in_esc {
                        if b == b'[' { in_csi = true; }
                        else { in_esc = false; }  // two-byte ESC sequence — skip & resume
                    } else if b == 0x1B {
                        in_esc = true;
                    } else if b == b'\n' {
                        acc.push('\n');
                    } else if b == b'\r' {
                        // skip carriage return
                    } else if b >= 0x20 && b < 0x7F {
                        acc.push(b as char);
                    }
                }
                // Auto-continue past "-- More --" pagination prompts
                if is_more_prompt(&acc) {
                    // Remove the "-- More --" line from accumulated output
                    if let Some(last_nl) = acc.rfind('\n') {
                        acc.truncate(last_nl + 1);
                    }
                    let _ = stream.write_all(b" "); // space to continue
                    let _ = stream.flush();
                    continue;
                }
                if is_prompt(&acc)      { return Ok(acc); }
                if is_commit_done(&acc) {
                    thread::sleep(Duration::from_millis(300));
                    let _ = stream.read(&mut buf);
                    return Ok(acc);
                }
            }
            Err(ref e) if e.kind() == std::io::ErrorKind::WouldBlock
                       || e.kind() == std::io::ErrorKind::TimedOut =>
            {
                wb += 1;
                // Check for "-- More --" during silence too (some devices send it as the last chunk)
                if wb > 3 && is_more_prompt(&acc) {
                    if let Some(last_nl) = acc.rfind('\n') {
                        acc.truncate(last_nl + 1);
                    }
                    let _ = stream.write_all(b" ");
                    let _ = stream.flush();
                    wb = 0;
                    continue;
                }
                if wb > 5  && !acc.is_empty() && (is_prompt(&acc) || is_commit_done(&acc)) { return Ok(acc); }
                // 3 s of silence after the last received byte before giving up.
                if wb > 60 && !acc.is_empty() { return Ok(acc); }
                thread::sleep(Duration::from_millis(50));
            }
            Err(e) => return Err(format!("Read error: {}", e)),
        }
    }
}

// ══════════════════════════════════════════════════════════════
// CORE TELNET: send_cmd
// ══════════════════════════════════════════════════════════════

fn send_cmd(stream: &mut TcpStream, cmd: &str, timeout_ms: u64) -> Result<String, String> {
    stream.write_all(format!("{}\r\n", cmd.trim()).as_bytes())
        .map_err(|e| format!("Write '{}' failed: {}", cmd, e))?;
    stream.flush().map_err(|e| format!("Flush failed: {}", e))?;
    thread::sleep(Duration::from_millis(100));
    read_until_prompt(stream, timeout_ms)
}

// ══════════════════════════════════════════════════════════════
// TELNET NEGOTIATION
// ══════════════════════════════════════════════════════════════

fn handle_telnet_negotiation(stream: &mut TcpStream) -> Result<(), String> {
    let mut buf = [0u8; 1024];
    stream.set_read_timeout(Some(Duration::from_millis(300)))
        .map_err(|e| format!("set timeout: {}", e))?;

    // Read up to 10 rounds of negotiation — respond properly to every IAC sequence
    for _ in 0..10 {
        match stream.read(&mut buf) {
            Ok(0) => break,
            Ok(n) => {
                let data = &buf[..n];
                let mut i = 0;
                while i < data.len() {
                    if data[i] == 0xFF && i + 1 < data.len() {
                        match data[i + 1] {
                            // IAC DO x  → respond IAC WONT x (refuse)
                            0xFD if i + 2 < data.len() => {
                                let opt = data[i + 2];
                                let _ = stream.write_all(&[0xFF, 0xFC, opt]); // WONT
                                i += 3;
                            }
                            // IAC DONT x → respond IAC WONT x (acknowledge)
                            0xFE if i + 2 < data.len() => {
                                let opt = data[i + 2];
                                let _ = stream.write_all(&[0xFF, 0xFC, opt]); // WONT
                                i += 3;
                            }
                            // IAC WILL x → respond IAC DONT x (refuse)
                            0xFB if i + 2 < data.len() => {
                                let opt = data[i + 2];
                                let _ = stream.write_all(&[0xFF, 0xFE, opt]); // DONT
                                i += 3;
                            }
                            // IAC WONT x → respond IAC DONT x (acknowledge)
                            0xFC if i + 2 < data.len() => {
                                let opt = data[i + 2];
                                let _ = stream.write_all(&[0xFF, 0xFE, opt]); // DONT
                                i += 3;
                            }
                            // IAC SB ... IAC SE (sub-negotiation) — skip
                            0xFA => {
                                i += 2;
                                while i < data.len() && data[i] != 0xF0 { i += 1; }
                                if i < data.len() { i += 1; } // skip SE
                            }
                            // IAC IAC (escaped 0xFF) or other
                            _ => { i += 2; }
                        }
                    } else if data[i] == 0xFF {
                        i += 1; // lone 0xFF at end
                    } else {
                        i += 1; // non-IAC byte — will be read by read_any_response
                    }
                }
                let _ = stream.flush();
                thread::sleep(Duration::from_millis(50));
            }
            Err(ref e) if e.kind() == std::io::ErrorKind::WouldBlock
                       || e.kind() == std::io::ErrorKind::TimedOut => break,
            Err(_) => break,
        }
    }
    stream.set_read_timeout(Some(Duration::from_millis(500)))
        .map_err(|e| format!("reset timeout: {}", e))?;
    Ok(())
}

// ══════════════════════════════════════════════════════════════
// PHASE 1: GENERIC AUTHENTICATION
// ══════════════════════════════════════════════════════════════

/// Read bytes until 1 s of silence, a known stopping point, or timeout.
/// Returns whatever was received — caller decides if it's enough.
fn read_any_response(stream: &mut TcpStream, timeout_ms: u64) -> String {
    let mut acc = String::new();
    let mut buf = [0u8; 4096];
    let start   = std::time::Instant::now();
    let timeout = Duration::from_millis(timeout_ms);
    let mut wb  = 0u32;
    let mut in_esc = false;
    let mut in_csi = false;

    loop {
        if start.elapsed() >= timeout { break; }
        match stream.read(&mut buf) {
            Ok(0) => break,
            Ok(n) => {
                wb = 0;
                let clean = strip_telnet_codes(&buf[..n]);
                for &b in &clean {
                    if in_csi {
                        if b >= 0x40 && b <= 0x7E { in_csi = false; in_esc = false; }
                    } else if in_esc {
                        if b == b'[' { in_csi = true; }
                        else { in_esc = false; }
                    } else if b == 0x1B {
                        in_esc = true;
                    } else if b == b'\n' {
                        acc.push('\n');
                    } else if b == b'\r' {
                    } else if b >= 0x20 && b < 0x7F {
                        acc.push(b as char);
                    }
                }
                // Stop early at any well-known stopping point
                if is_any_stopping_point(&acc) || is_commit_done(&acc) { break; }
            }
            Err(ref e) if e.kind() == std::io::ErrorKind::WouldBlock
                       || e.kind() == std::io::ErrorKind::TimedOut =>
            {
                wb += 1;
                // 1.5 s of silence with data → done waiting
                // (raised from 1 s for slower devices like SX3)
                if wb > 30 && !acc.is_empty() { break; }
                thread::sleep(Duration::from_millis(50));
            }
            Err(_) => break,
        }
    }
    acc
}

fn establish_session(ip: &str, user: &str, pass: &str) -> Result<TcpStream, String> {
    let addr: std::net::SocketAddr = format!("{}:23", ip)
        .parse().map_err(|e| format!("Invalid IP: {}", e))?;

    let mut stream = TcpStream::connect_timeout(&addr, Duration::from_secs(10))
        .map_err(|e| format!("TCP connect failed: {}", e))?;

    stream.set_read_timeout(Some(Duration::from_millis(500)))
        .map_err(|e| format!("set_read_timeout: {}", e))?;
    stream.set_write_timeout(Some(Duration::from_secs(5)))
        .map_err(|e| format!("set_write_timeout: {}", e))?;
    stream.set_nodelay(true)
        .map_err(|e| format!("set_nodelay: {}", e))?;

    // Give device time to send initial IAC negotiation
    thread::sleep(Duration::from_millis(300));
    handle_telnet_negotiation(&mut stream)?;

    // Some devices (SX3) need extra time after negotiation before sending banner
    thread::sleep(Duration::from_millis(500));

    // ── Read banner / initial prompt (generous timeout) ──────────────────
    let initial = read_any_response(&mut stream, 10000);

    if is_auth_failure(&initial) {
        return Err("Device rejected connection before credentials".into());
    }

    // ── Send credentials unless device already gave a shell ────────────────
    if !is_prompt(&initial) {
        // If banner is empty, device might still be waking up — nudge it
        if initial.trim().is_empty() {
            stream.write_all(b"\r\n").ok();
            stream.flush().ok();
            let nudge = read_any_response(&mut stream, 5000);
            if is_auth_failure(&nudge) {
                return Err("Device rejected connection".into());
            }
            // If nudge gave us a prompt, we're already in a shell
            if is_prompt(&nudge) {
                let _ = send_cmd(&mut stream, "enable", 3000);
                return Ok(stream);
            }
            // If nudge still shows a login prompt, fall through to send credentials
        }

        stream.write_all(format!("{}\r\n", user).as_bytes())
            .map_err(|e| format!("Write username: {}", e))?;
        stream.flush().ok();

        let after_user = read_any_response(&mut stream, 8000);

        if is_auth_failure(&after_user) {
            return Err("Invalid username or pre-authentication failure".into());
        }

        if !is_prompt(&after_user) {
            stream.write_all(format!("{}\r\n", pass).as_bytes())
                .map_err(|e| format!("Write password: {}", e))?;
            stream.flush().ok();
        }
    }

    // ── Verify session: read post-auth response ──────────────────────────
    let r1 = read_any_response(&mut stream, 10000);

    if is_auth_failure(&r1) {
        return Err("Invalid credentials — authentication failed".into());
    }

    if !r1.trim().is_empty() {
        let _ = send_cmd(&mut stream, "enable", 3000);
        disable_paging(&mut stream);
        return Ok(stream);
    }

    // No spontaneous response — send Enter to elicit the prompt
    stream.write_all(b"\r\n").ok();
    stream.flush().ok();

    let r2 = read_any_response(&mut stream, 8000);

    if is_auth_failure(&r2) {
        return Err("Invalid credentials — authentication failed".into());
    }

    if !r2.trim().is_empty() {
        let _ = send_cmd(&mut stream, "enable", 3000);
        disable_paging(&mut stream);
        return Ok(stream);
    }

    // Last resort — try one more Enter after a longer wait
    thread::sleep(Duration::from_millis(1000));
    stream.write_all(b"\r\n").ok();
    stream.flush().ok();

    let r3 = read_any_response(&mut stream, 8000);

    if is_auth_failure(&r3) {
        return Err("Invalid credentials — authentication failed".into());
    }

    if !r3.trim().is_empty() {
        let _ = send_cmd(&mut stream, "enable", 3000);
        disable_paging(&mut stream);
        return Ok(stream);
    }

    Err("Login failed — device sent no response after credentials. \
         Verify Telnet is enabled on the device.".into())
}

// ══════════════════════════════════════════════════════════════
// PHASE 2: DEVICE DETECTION (post-login, device-specific)
// ══════════════════════════════════════════════════════════════

fn detect_device_type(stream: &mut TcpStream) -> DeviceType {
    // "show version" is supported by most Proxim CLI devices
    let version_out = send_cmd(stream, "show version", 5000).unwrap_or_default();
    let vl = version_out.to_lowercase();

    if vl.contains("tsunami") || vl.contains("mp-10150") || vl.contains("ngp")
        || vl.contains("mp-10x") || vl.contains("proxim mp")
    {
        return DeviceType::ProximNGP;
    }
    if vl.contains("sx-1") || vl.contains("sx1") {
        return DeviceType::ProximSX1;
    }
    if vl.contains("sx-3") || vl.contains("sx3") {
        return DeviceType::ProximSX3;
    }
    if vl.contains("proxim") || vl.contains("orinoco") || vl.contains("harmony") {
        return DeviceType::ProximGeneric;
    }

    // Fallback: try "show system"
    let sys_out = send_cmd(stream, "show system", 3000).unwrap_or_default();
    let sl = sys_out.to_lowercase();

    if sl.contains("tsunami") || sl.contains("ngp")  { return DeviceType::ProximNGP; }
    if sl.contains("sx1") || sl.contains("sx-1")      { return DeviceType::ProximSX1; }
    if sl.contains("sx3") || sl.contains("sx-3")      { return DeviceType::ProximSX3; }
    if sl.contains("proxim") || sl.contains("orinoco") { return DeviceType::ProximGeneric; }

    DeviceType::Unknown
}

// ══════════════════════════════════════════════════════════════
// PHASE 3: CHANNEL DISCOVERY (device-specific commands)
// ══════════════════════════════════════════════════════════════

fn parse_channel_list(output: &str) -> Vec<(u32, u32)> {
    let mut channels: Vec<(u32, u32)> = Vec::new();
    let mut seen = std::collections::HashSet::new();

    // ── Strategy 1: Parse "Supported Channels : 211 (6055 MHz), 215 (6075 MHz), ..."
    //    This is the standard Proxim format across NGP, SX1, SX3, etc.
    //    Collect ALL text after "Supported Channels :" until the next field label.
    let lower = output.to_lowercase();
    if let Some(sc_pos) = lower.find("supported channel") {
        // Find the colon after "Supported Channels"
        let rest = &output[sc_pos..];
        if let Some(colon_pos) = rest.find(':') {
            // Grab everything after the colon until we hit the next field label.
            // A "field label" is a line that starts with a letter and contains ':'.
            // Empty lines are INCLUDED (channel data can wrap with blank lines).
            // We stop ONLY at a new field label or end of output.
            let after_colon = &rest[colon_pos + 1..];
            let mut channel_lines: Vec<&str> = Vec::new();
            let mut first_line = true;
            for line in after_colon.lines() {
                let t = line.trim();
                if first_line {
                    // The first "line" is the rest of the Supported Channels line itself
                    first_line = false;
                    channel_lines.push(line);
                    continue;
                }
                // Stop at a new field label: line starts with letter and contains ':'
                // e.g. "Current Active Channel          : 211"
                if !t.is_empty() {
                    if let Some(first_ch) = t.chars().next() {
                        if first_ch.is_alphabetic() && t.contains(':') { break; }
                    }
                }
                // Also stop at a CLI prompt
                if is_prompt(t) { break; }
                // Include everything else (blank lines, continuation data, etc.)
                channel_lines.push(line);
            }
            let channel_text: String = channel_lines.join(" ");

            // Parse "211 (6055 MHz)" patterns: number followed by (number MHz)
            // Also handles "211(6055MHz)" with no spaces
            let bytes = channel_text.as_bytes();
            let mut i = 0;
            while i < bytes.len() {
                // Skip non-digit
                if !bytes[i].is_ascii_digit() { i += 1; continue; }
                // Read channel number
                let ch_start = i;
                while i < bytes.len() && bytes[i].is_ascii_digit() { i += 1; }
                let ch_str = &channel_text[ch_start..i];
                if let Ok(ch) = ch_str.parse::<u32>() {
                    // Look for '(' then freq number then "MHz" then ')'
                    // Skip whitespace
                    while i < bytes.len() && bytes[i] == b' ' { i += 1; }
                    if i < bytes.len() && bytes[i] == b'(' {
                        i += 1; // skip '('
                        while i < bytes.len() && bytes[i] == b' ' { i += 1; }
                        let freq_start = i;
                        while i < bytes.len() && bytes[i].is_ascii_digit() { i += 1; }
                        let freq_str = &channel_text[freq_start..i];
                        if let Ok(freq) = freq_str.parse::<u32>() {
                            // Channel number must be positive and less than its frequency.
                            // No upper bound on channel number — 6 GHz devices use values > 300.
                            if freq >= 2400 && freq <= 8000 && ch >= 1 && ch < freq {
                                if seen.insert(ch) { channels.push((ch, freq)); }
                            }
                        }
                    }
                }
            }
        }
    }

    if !channels.is_empty() {
        channels.sort_by_key(|&(ch, _)| ch);
        return channels;
    }

    // ── Strategy 2: Generic number-pair extraction (fallback)
    //    Look for any pair (channel, freq) where channel ∈ [1,300] and freq ∈ [2400,8000]
    for line in output.lines() {
        let line = line.trim();
        if line.is_empty() || is_prompt(line) { continue; }

        let cleaned: String = line.chars()
            .map(|c| if c.is_alphanumeric() || c == ' ' { c } else { ' ' })
            .collect();

        let nums: Vec<u32> = cleaned.split_whitespace()
            .filter_map(|tok| tok.parse::<u32>().ok())
            .collect();

        let mut i = 0;
        while i + 1 < nums.len() {
            let a = nums[i];
            let b = nums[i + 1];
            // Channel number is always less than its frequency (freq >= 2400 MHz).
            // No upper bound on channel — 6 GHz proprietary numbering exceeds 300.
            if a >= 1 && a < b && b >= 2400 && b <= 8000 {
                if seen.insert(a) { channels.push((a, b)); }
                i += 2;
            } else {
                i += 1;
            }
        }
    }

    channels.sort_by_key(|&(ch, _)| ch);
    channels
}

/// Read all output for a command, aggressively continuing past ANY paging prompt.
///
/// Unlike `read_until_prompt` (which relies on recognising the exact paging text),
/// this function sends a space every 400 ms of silence if the CLI prompt has not
/// yet appeared.  That flushes through EVERY pagination format without needing to
/// know what it looks like.  It stops only when the device shows the shell prompt
/// or the total wall-clock deadline is reached.
fn read_full_output(stream: &mut TcpStream, timeout_ms: u64) -> String {
    let mut acc   = String::new();
    let mut raw   = [0u8; 4096];
    let deadline  = std::time::Instant::now() + Duration::from_millis(timeout_ms);
    let mut wb    = 0u32; // consecutive silence ticks (50 ms each)
    let mut in_esc = false;
    let mut in_csi = false;

    loop {
        if std::time::Instant::now() >= deadline { break; }

        match stream.read(&mut raw) {
            Ok(0) => break,
            Ok(n) => {
                wb = 0;
                let clean = strip_telnet_codes(&raw[..n]);
                for &b in &clean {
                    if in_csi {
                        if b >= 0x40 && b <= 0x7E { in_csi = false; in_esc = false; }
                    } else if in_esc {
                        if b == b'[' { in_csi = true; } else { in_esc = false; }
                    } else if b == 0x1B {
                        in_esc = true;
                    } else if b == b'\n' {
                        acc.push('\n');
                    } else if b == b'\r' {
                        // skip
                    } else if b >= 0x20 && b < 0x7F {
                        acc.push(b as char);
                    }
                }
                // Done once we see the shell prompt
                if is_prompt(&acc) { break; }
            }
            Err(ref e) if e.kind() == std::io::ErrorKind::WouldBlock
                       || e.kind() == std::io::ErrorKind::TimedOut =>
            {
                wb += 1;
                if wb > 8 && !acc.is_empty() {
                    // 400 ms of silence with no shell prompt → press Space.
                    // This continues past ANY paging prompt without needing to
                    // recognise its text.  The space is harmless at a real prompt too.
                    let _ = stream.write_all(b" ");
                    let _ = stream.flush();
                    wb = 0;
                }
                thread::sleep(Duration::from_millis(50));
            }
            Err(_) => break,
        }
    }
    acc
}

/// Fetch the supported channel list from the device CLI.
/// Sends "show wireless properties" and reads the COMPLETE output,
/// continuing past any CLI pagination automatically.
/// Returns (channel_number, frequency_mhz) pairs sorted by channel number.
fn fetch_supported_channels(stream: &mut TcpStream) -> Vec<(u32, u32)> {
    // Send command directly (no read_until_prompt — use read_full_output instead)
    let ok = stream.write_all(b"show wireless properties\r\n").is_ok()
          && stream.flush().is_ok();
    if !ok { return Vec::new(); }

    thread::sleep(Duration::from_millis(150));

    // Read EVERYTHING the device sends, pressing Space on every 400 ms pause
    let output = read_full_output(stream, 60_000);

    let channels = parse_channel_list(&output);

    // If primary command returned no channels, try fallback commands
    // (uses the same aggressive reader for each)
    if channels.is_empty() {
        let fallbacks: &[&str] = &[
            "show wireless channel-list",
            "show wireless supported-channels",
            "show wireless radio 1 supported-channels",
            "show radio channels",
            "show wireless channels",
        ];
        for &cmd in fallbacks {
            let ok2 = stream.write_all(format!("{}\r\n", cmd).as_bytes()).is_ok()
                   && stream.flush().is_ok();
            if !ok2 { continue; }
            thread::sleep(Duration::from_millis(150));
            let out2 = read_full_output(stream, 20_000);
            if is_error_response(&out2) { continue; }
            let ch2 = parse_channel_list(&out2);
            if !ch2.is_empty() { return ch2; }
        }
        // Log raw output so the problem is visible in the session log
        eprintln!("[channel-discovery] No channels parsed. Raw output from 'show wireless properties':\n{}", output);
        return Vec::new();
    }

    channels
}

// ══════════════════════════════════════════════════════════════
// PARSE ACTIVE CHANNEL
// ══════════════════════════════════════════════════════════════

fn parse_active_channel(output: &str) -> Option<u32> {
    for line in output.lines() {
        if line.to_lowercase().contains("current active channel") {
            if let Some(pos) = line.find(':') {
                for tok in line[pos+1..].split_whitespace() {
                    if let Ok(n) = tok.parse::<u32>() { return Some(n); }
                }
            }
        }
    }
    None
}

// ══════════════════════════════════════════════════════════════
// APPLY AND VERIFY CHANNEL
// ══════════════════════════════════════════════════════════════

fn apply_and_verify_channel(
    ip: &str, user: &str, pass: &str,
    ch: u32,
    status_cb: &dyn Fn(&str),
    stop_flag: &Arc<Mutex<bool>>,
) -> Result<(), String> {

    if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) { return Err("Stopped by user".into()); }

    // ── Connect — retry once on transient failure ────────────────────────
    status_cb(&format!("Connecting for ch {}...", ch));
    let mut s = match establish_session(ip, user, pass) {
        Ok(s)  => s,
        Err(e) => {
            status_cb(&format!("Connect failed, retrying in 5s... ({})", e));
            thread::sleep(Duration::from_secs(5));
            if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) { return Err("Stopped by user".into()); }
            establish_session(ip, user, pass)?
        }
    };

    status_cb("configure");
    let r = send_cmd(&mut s, "configure", 6000)?;
    if is_error_response(&r) { drop(s); return Err(format!("'configure': {}", r.trim())); }

    if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) { drop(s); return Err("Stopped by user".into()); }

    status_cb("wireless");
    let r = send_cmd(&mut s, "wireless", 6000)?;
    if is_error_response(&r) { drop(s); return Err(format!("'wireless': {}", r.trim())); }

    status_cb("properties");
    let r = send_cmd(&mut s, "properties", 6000)?;
    if is_error_response(&r) { drop(s); return Err(format!("'properties': {}", r.trim())); }

    if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) { drop(s); return Err("Stopped by user".into()); }

    status_cb(&format!("radio 1 configured-channel {}", ch));
    let r = send_cmd(&mut s, &format!("radio 1 configured-channel {}", ch), 6000)?;
    if is_error_response(&r) {
        drop(s);
        return Err(format!("configured-channel {} rejected: {}", ch, r.trim()));
    }

    let _ = send_cmd(&mut s, "exit", 4000);
    let _ = send_cmd(&mut s, "exit", 4000);

    if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) { drop(s); return Err("Stopped by user".into()); }

    status_cb("Committing — waiting for device confirmation (up to 60s)...");
    stream_write_line(&mut s, "commit 1")?;

    let commit_start = std::time::Instant::now();
    let mut commit_buf = String::with_capacity(1024);
    let mut raw = [0u8; 4096];
    let mut committed = false;

    'commit: while commit_start.elapsed() < Duration::from_secs(60) {
        match s.read(&mut raw) {
            Ok(0) => break,
            Ok(n) => {
                let cleaned = strip_telnet_codes(&raw[..n]);
                if let Ok(t) = std::str::from_utf8(&cleaned) {
                    if commit_buf.len() < 65536 { commit_buf.push_str(t); }
                }
                // Success: explicit message OR the device returned to a shell prompt
                // (some SX devices just go back to the prompt without a success message)
                if is_commit_done(&commit_buf) || is_prompt(&commit_buf) {
                    committed = true;
                    thread::sleep(Duration::from_millis(400));
                    let _ = s.read(&mut raw);
                    break 'commit;
                }
                if is_error_response(&commit_buf)
                    && !commit_buf.to_lowercase().contains("in progress")
                    && !commit_buf.to_lowercase().contains("please wait")
                {
                    drop(s);
                    return Err(format!("Commit error on ch {}: {}",
                        ch, &commit_buf[..commit_buf.len().min(200)]));
                }
            }
            Err(ref e) if e.kind() == std::io::ErrorKind::WouldBlock
                       || e.kind() == std::io::ErrorKind::TimedOut =>
            { thread::sleep(Duration::from_millis(100)); }
            Err(_) => break,
        }
    }
    drop(commit_buf);

    if !committed {
        drop(s);
        return Err(format!("Channel {} commit timed out — no confirmation from device", ch));
    }

    let _ = send_cmd(&mut s, "exit", 4000);
    drop(s);

    if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) { return Err("Stopped by user".into()); }

    // ── Verify: reconnect and read active channel (up to 3 attempts) ─────
    // Uses read_full_output so paginated "show wireless properties" is read completely.
    // "Current Active Channel" appears AFTER the Supported Channels list, so a
    // truncated read would miss it — hence the full-output reader is required here.
    thread::sleep(Duration::from_millis(1500));

    status_cb(&format!("Verifying ch {} — reconnecting...", ch));
    let mut vs = match establish_session(ip, user, pass) {
        Ok(s)  => s,
        Err(e) => {
            status_cb(&format!("Verify connect failed, retrying 5s... ({})", e));
            thread::sleep(Duration::from_secs(5));
            if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) { return Err("Stopped by user".into()); }
            establish_session(ip, user, pass)?
        }
    };

    let mut verified   = false;
    let mut last_active: Option<u32> = None;

    for attempt in 1u32..=3 {
        if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) { drop(vs); return Err("Stopped by user".into()); }
        status_cb(&format!("Reading active channel — attempt {}/3...", attempt));

        // Write command directly, read with full-output reader to handle pagination
        let write_ok = vs.write_all(b"show wireless properties\r\n").is_ok()
                    && vs.flush().is_ok();
        if !write_ok {
            if attempt < 3 { thread::sleep(Duration::from_secs(3)); continue; }
            break;
        }
        thread::sleep(Duration::from_millis(150));
        let out = read_full_output(&mut vs, 30_000);

        match parse_active_channel(&out) {
            Some(active) => {
                last_active = Some(active);
                if active == ch {
                    verified = true;
                    break;
                }
                if attempt < 3 {
                    status_cb(&format!("Active ch {} ≠ requested ch {} — retry in 3s...", active, ch));
                    thread::sleep(Duration::from_secs(3));
                }
            }
            None => {
                if attempt < 3 {
                    status_cb(&format!("Could not read active channel — retry in 3s..."));
                    thread::sleep(Duration::from_secs(3));
                }
            }
        }
    }
    let _ = send_cmd(&mut vs, "exit", 3000);
    drop(vs);

    if verified {
        Ok(())
    } else {
        match last_active {
            Some(a) => Err(format!(
                "Channel {} set failed — device reports active channel {} after 3 checks", ch, a)),
            None    => Err(format!(
                "Channel {} set failed — could not read active channel from device", ch)),
        }
    }
}

/// Disable CLI output paging so all commands return full output without
/// pausing at "-- More --".  Tries several common Proxim/CLI variants;
/// errors are silently ignored (some devices don't support all forms).
fn disable_paging(stream: &mut TcpStream) {
    // These are the most common commands across Proxim families.
    // We try all of them — unsupported ones will simply return an error prompt
    // which we discard.
    for cmd in &[
        "terminal length 0",
        "terminal page-break disable",
        "set terminal length 0",
        "no paging",
    ] {
        let _ = send_cmd(stream, cmd, 3000);
    }
}

fn stream_write_line(s: &mut TcpStream, cmd: &str) -> Result<(), String> {
    s.write_all(format!("{}\r\n", cmd).as_bytes())
        .map_err(|e| format!("Write '{}': {}", cmd, e))?;
    s.flush().map_err(|e| format!("Flush: {}", e))
}

// ══════════════════════════════════════════════════════════════
// PING
// ══════════════════════════════════════════════════════════════

/// Run a ping from the device CLI using an existing or newly-established Telnet session.
/// Never opens cmd.exe or any OS process. All traffic goes over the existing TCP socket.
/// Runs continuously for `duration_secs` — every ICMP packet is real and Wireshark-visible.
/// Ctrl+C terminates the ping loop; the stream is then dropped so auto-reconnect can fire.
fn execute_device_ping(
    pre_auth: Option<TcpStream>,
    ip: &str, user: &str, pass: &str,
    target: &str,
    duration_secs: u64,
    buf_arc: &Arc<Mutex<String>>,
) -> Result<(), String> {
    // Reuse the handed-off session; only open a new one if none exists.
    let mut s = match pre_auth {
        Some(stream) => stream,
        None => {
            thread::sleep(Duration::from_secs(2)); // let device release previous session
            establish_session(ip, user, pass)?
        }
    };

    // Send `ping <target>` — device sends ICMP continuously until Ctrl+C.
    // All packets are real and visible in Wireshark on the device's network interface.
    let cmd = format!("ping {}\r\n", target);
    s.write_all(cmd.as_bytes()).map_err(|e| format!("write: {}", e))?;
    s.flush().ok();

    // Stream output for the full user-defined duration.
    // Never stop early on success — let all packets run so Wireshark can verify traffic.
    let deadline = std::time::Instant::now() + Duration::from_secs(duration_secs.max(5));
    let mut raw  = [0u8; 4096];
    let mut full = String::new();

    while std::time::Instant::now() < deadline {
        match s.read(&mut raw) {
            Ok(0) => break,
            Ok(n) => {
                let cleaned = strip_telnet_codes(&raw[..n]);
                if let Ok(t) = std::str::from_utf8(&cleaned) {
                    full.push_str(t);
                    if let Ok(mut b) = buf_arc.lock() { b.push_str(t); }
                }
                // Only stop early on hard unrecoverable errors — not on success
                let fl = full.to_lowercase();
                if fl.contains("network unreachable") || fl.contains("no route to host") {
                    break;
                }
                if is_prompt(&full) { break; } // ping ended by itself (device-limited)
            }
            Err(ref e) if e.kind() == std::io::ErrorKind::WouldBlock
                       || e.kind() == std::io::ErrorKind::TimedOut =>
            { thread::sleep(Duration::from_millis(100)); }
            Err(_) => break,
        }
    }

    // Ctrl+C — stops the infinite-ping loop on the device and returns to shell prompt.
    let _ = s.write_all(&[3]);
    let _ = s.flush();
    thread::sleep(Duration::from_millis(600));
    let drain_end = std::time::Instant::now() + Duration::from_secs(4);
    let mut drain_buf = [0u8; 4096];
    while std::time::Instant::now() < drain_end {
        match s.read(&mut drain_buf) {
            Ok(n) if n > 0 => {
                let c = strip_telnet_codes(&drain_buf[..n]);
                if let Ok(t) = std::str::from_utf8(&c) { full.push_str(t); }
                if is_prompt(&full) { break; }
            }
            _ => { thread::sleep(Duration::from_millis(100)); }
        }
    }
    drop(s); // session released — auto-reconnect in update() will restore main session

    // Determine PASS / FAIL from the full accumulated output
    let fl = full.to_lowercase();
    let passed = fl.contains("bytes from") || fl.contains("reply from")
        || fl.contains("icmp_seq") || fl.contains("64 bytes")
        || fl.contains("bytes=")   || fl.contains("ttl=")
        || fl.contains("time<")    || fl.contains("time=");
    let failed = fl.contains("100% packet loss") || fl.contains("host unreachable")
        || fl.contains("request timed out") || fl.contains("destination host unreachable")
        || fl.contains("network unreachable") || fl.contains("no route to host");

    let verdict = if passed {
        format!("\n\n✔  PASS — {} is reachable from {}\n", target, ip)
    } else if failed {
        format!("\n\n✘  FAIL — {} is NOT reachable from {}\n", target, ip)
    } else {
        format!("\n\n⚠  INCONCLUSIVE — check output above\n")
    };

    if let Ok(mut b) = buf_arc.lock() { b.push_str(&verdict); }
    Ok(())
}

// ══════════════════════════════════════════════════════════════
// EXCEL EXPORT
// ══════════════════════════════════════════════════════════════

// ══════════════════════════════════════════════════════════════
// MULTI-DEVICE BACKEND
// ══════════════════════════════════════════════════════════════

/// Ping the target IP from the BSU CLI via the existing Telnet session.
/// No OS-level process or CMD window is opened — all traffic is over the existing socket.
///
/// Stops early on first success or definitive failure.
/// Sends Ctrl+C after to terminate any infinite-ping loop and restore shell prompt.
/// Returns true if BSU reports at least one successful ICMP reply.
fn bsu_cli_ping(stream: &mut TcpStream, target_ip: &str) -> bool {
    let cmd = format!("ping {}\r\n", target_ip);
    if stream.write_all(cmd.as_bytes()).is_err() { return false; }
    if stream.flush().is_err() { return false; }

    // 60s deadline — conservative enough for SX1/SX3 which may take longer to respond
    // after a channel change while the SU is still completing its scan/association.
    let deadline = std::time::Instant::now() + Duration::from_secs(60);
    let mut raw  = [0u8; 4096];
    let mut acc  = String::new();
    let mut success = false;

    'read: while std::time::Instant::now() < deadline {
        match stream.read(&mut raw) {
            Ok(0) => break,
            Ok(n) => {
                let cleaned = strip_telnet_codes(&raw[..n]);
                if let Ok(t) = std::str::from_utf8(&cleaned) { acc.push_str(t); }
                let lower = acc.to_lowercase();
                // Definitive success: at least one reply received
                if lower.contains("bytes from") || lower.contains("reply from")
                    || lower.contains("icmp_seq")      || lower.contains("64 bytes")
                    || lower.contains("bytes=")        || lower.contains("ttl=")
                    || lower.contains("time<")         || lower.contains("time=")
                    || lower.contains("0% packet loss") // ping stats — all packets replied
                    || lower.contains("rtt min")        // Linux ping stats line
                {
                    success = true;
                    break 'read;
                }
                // Definitive failure — routing-level, not just slow
                if lower.contains("network unreachable") || lower.contains("no route to host")
                    || lower.contains("host unreachable")
                    || lower.contains("100% packet loss")
                {
                    break 'read;
                }
                // Ping returned to shell prompt (device-limited count)
                if is_prompt(&acc) { break 'read; }
            }
            Err(ref e) if e.kind() == std::io::ErrorKind::WouldBlock
                       || e.kind() == std::io::ErrorKind::TimedOut =>
            { thread::sleep(Duration::from_millis(100)); }
            Err(_) => break,
        }
    }

    // Ctrl+C — stop any ongoing infinite ping and return device to shell prompt.
    let _ = stream.write_all(&[3]);
    let _ = stream.flush();
    thread::sleep(Duration::from_millis(800));
    // Drain output until shell prompt or 5s (SX devices may be slow to echo the prompt)
    let drain_end = std::time::Instant::now() + Duration::from_secs(5);
    let mut drain_buf = [0u8; 4096];
    while std::time::Instant::now() < drain_end {
        match stream.read(&mut drain_buf) {
            Ok(n) if n > 0 => {
                let c = strip_telnet_codes(&drain_buf[..n]);
                if let Ok(t) = std::str::from_utf8(&c) { acc.push_str(t); }
                if is_prompt(&acc) { break; }
            }
            _ => { thread::sleep(Duration::from_millis(100)); }
        }
    }

    // Final parse over entire accumulated output including any ping summary/stats line
    if !success {
        let lower = acc.to_lowercase();
        success = lower.contains("bytes from") || lower.contains("reply from")
            || lower.contains("icmp_seq")       || lower.contains("64 bytes")
            || lower.contains("bytes=")         || lower.contains("ttl=")
            || lower.contains("time<")          || lower.contains("time=")
            || lower.contains("0% packet loss") || lower.contains("rtt min");
    }
    success
}

/// Ping SU from BSU via telnet CLI. Returns Ok(true) if SU responds.
/// Query BSU wireless status via CLI — authoritative link check.
/// Succeeds if login works and device does NOT explicitly report link down.
/// Ping is NOT used here; it is unreliable as a gate and not a valid indicator of link state.
fn bsu_link_check(bsu_ip: &str, user: &str, pass: &str) -> Result<(), String> {
    let mut s = establish_session(bsu_ip, user, pass)?;
    s.write_all(b"show wireless properties\r\n").map_err(|e| format!("write: {}", e))?;
    s.flush().ok();
    thread::sleep(Duration::from_millis(150));
    let out = read_full_output(&mut s, 30_000);
    drop(s);

    let lower = out.to_lowercase();

    // Device explicitly reports link down — only block on unambiguous "down" state.
    let link_explicitly_down =
        (lower.contains("link status") && (lower.contains(": down") || lower.contains(":down")))
        || (lower.contains("link state") && lower.contains("down"))
        || (lower.contains("operational state") && lower.contains("down"));

    if link_explicitly_down {
        return Err("BSU reports link is down (show wireless properties)".into());
    }

    // Any other outcome (link up, associated, unknown field names) — allow diagnostics.
    // The per-channel tests will determine actual pass/fail.
    Ok(())
}

/// Configure a channel on BSU using an already-authenticated persistent stream.
/// Never opens or closes the TCP connection — caller owns the session lifetime.
/// Returns to shell prompt on success so the same stream can be reused for the next channel.
fn configure_channel_on_stream(
    s: &mut TcpStream,
    ch: u32,
    status_cb: &dyn Fn(&str),
    stop_flag: &Arc<Mutex<bool>>,
) -> Result<(), String> {
    // Helper: try to escape back to shell prompt on error so the stream stays usable.
    let escape = |s: &mut TcpStream| {
        let _ = send_cmd(s, "exit", 2000);
        let _ = send_cmd(s, "exit", 2000);
        let _ = send_cmd(s, "exit", 2000);
    };

    if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) { return Err("Stopped".into()); }

    status_cb("configure");
    let r = send_cmd(s, "configure", 5000)?;
    if is_error_response(&r) { return Err(format!("'configure': {}", r.trim())); }

    if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) {
        let _ = send_cmd(s, "exit", 2000);
        return Err("Stopped".into());
    }

    status_cb("wireless");
    let r = send_cmd(s, "wireless", 5000)?;
    if is_error_response(&r) {
        let _ = send_cmd(s, "exit", 2000); // exit configure
        return Err(format!("'wireless': {}", r.trim()));
    }

    status_cb("properties");
    let r = send_cmd(s, "properties", 5000)?;
    if is_error_response(&r) {
        let _ = send_cmd(s, "exit", 2000); // exit wireless
        let _ = send_cmd(s, "exit", 2000); // exit configure
        return Err(format!("'properties': {}", r.trim()));
    }

    if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) {
        escape(s);
        return Err("Stopped".into());
    }

    status_cb(&format!("radio 1 configured-channel {}", ch));
    let r = send_cmd(s, &format!("radio 1 configured-channel {}", ch), 5000)?;
    if is_error_response(&r) {
        escape(s);
        return Err(format!("configured-channel {}: {}", ch, r.trim()));
    }

    let _ = send_cmd(s, "exit", 3000); // exit properties → wireless
    let _ = send_cmd(s, "exit", 3000); // exit wireless → configure

    if *stop_flag.lock().unwrap_or_else(|e| e.into_inner()) {
        let _ = send_cmd(s, "exit", 2000); // exit configure → shell
        return Err("Stopped".into());
    }

    status_cb("Committing — waiting for device confirmation (up to 60s)...");
    stream_write_line(s, "commit 1")?;

    let commit_start = std::time::Instant::now();
    let mut commit_buf = String::with_capacity(1024);
    let mut raw = [0u8; 4096];
    let mut committed = false;

    while commit_start.elapsed() < Duration::from_secs(60) {
        match s.read(&mut raw) {
            Ok(0) => break,
            Ok(n) => {
                let cleaned = strip_telnet_codes(&raw[..n]);
                if let Ok(t) = std::str::from_utf8(&cleaned) {
                    if commit_buf.len() < 65536 { commit_buf.push_str(t); }
                }
                if is_commit_done(&commit_buf) || is_prompt(&commit_buf) {
                    committed = true;
                    thread::sleep(Duration::from_millis(400));
                    let _ = s.read(&mut raw);
                    break;
                }
                if is_error_response(&commit_buf)
                    && !commit_buf.to_lowercase().contains("in progress")
                    && !commit_buf.to_lowercase().contains("please wait")
                {
                    drop(commit_buf);
                    let _ = send_cmd(s, "exit", 2000); // try to recover to shell
                    return Err(format!("Commit error for ch {}", ch));
                }
            }
            Err(ref e) if e.kind() == std::io::ErrorKind::WouldBlock
                       || e.kind() == std::io::ErrorKind::TimedOut =>
            { thread::sleep(Duration::from_millis(100)); }
            Err(_) => break,
        }
    }
    drop(commit_buf);

    if !committed {
        let _ = send_cmd(s, "exit", 2000); // try to recover to shell
        return Err(format!("Commit timed out for ch {}", ch));
    }

    // Return to shell prompt so the session can be reused for the next channel.
    status_cb("Committed — returning to shell...");
    let _ = send_cmd(s, "exit", 3000); // exit configure → shell prompt
    let _ = read_full_output(s, 4000); // drain any trailing output
    Ok(())
}

/// Fetch the currently active channel from an SU device.
fn fetch_su_channel(ip: &str, user: &str, pass: &str) -> Result<u32, String> {
    let mut s = establish_session(ip, user, pass)?;
    // Use full-output reader so paginated responses are handled
    s.write_all(b"show wireless properties\r\n").map_err(|e| format!("write: {}", e))?;
    s.flush().ok();
    thread::sleep(Duration::from_millis(150));
    let out = read_full_output(&mut s, 30_000);
    drop(s);
    parse_active_channel(&out).ok_or_else(|| {
        format!("Cannot parse active channel from SU. Got: {}", &out[..out.len().min(300)])
    })
}

/// Export multi-device diagnostic results (4 columns) to XLSX bytes.
fn export_multi_report_to_bytes(results: &[MultiDiagResult]) -> Result<Vec<u8>, String> {
    if results.is_empty() { return Err("No results to export".into()); }
    let mut wb = Workbook::new();
    let ws = wb.add_worksheet();
    let hdr      = Format::new().set_bold();
    let pass_fmt = Format::new().set_font_color(Color::Green);
    let fail_fmt = Format::new().set_font_color(Color::Red);
    ws.write_string_with_format(0, 0, "S.No",        &hdr).map_err(|e| format!("{:?}", e))?;
    ws.write_string_with_format(0, 1, "Channel Name", &hdr).map_err(|e| format!("{:?}", e))?;
    ws.write_string_with_format(0, 2, "Result",       &hdr).map_err(|e| format!("{:?}", e))?;
    ws.write_string_with_format(0, 3, "Link Status",  &hdr).map_err(|e| format!("{:?}", e))?;
    for (i, r) in results.iter().enumerate() {
        let row = (i + 1) as u32;
        ws.write_number(row, 0, (i + 1) as f64).map_err(|e| format!("{:?}", e))?;
        ws.write_string(row, 1, &format!("Channel {}", r.channel)).map_err(|e| format!("{:?}", e))?;
        if r.passed {
            ws.write_string_with_format(row, 2, "Pass", &pass_fmt).map_err(|e| format!("{:?}", e))?;
            ws.write_string_with_format(row, 3, "UP",   &pass_fmt).map_err(|e| format!("{:?}", e))?;
        } else {
            ws.write_string_with_format(row, 2, "Fail", &fail_fmt).map_err(|e| format!("{:?}", e))?;
            ws.write_string_with_format(row, 3, "DOWN", &fail_fmt).map_err(|e| format!("{:?}", e))?;
        }
    }
    ws.set_column_width(0, 8.0).map_err(|e| format!("{:?}", e))?;
    ws.set_column_width(1, 15.0).map_err(|e| format!("{:?}", e))?;
    ws.set_column_width(2, 10.0).map_err(|e| format!("{:?}", e))?;
    ws.set_column_width(3, 12.0).map_err(|e| format!("{:?}", e))?;
    wb.save_to_buffer().map_err(|e| format!("{:?}", e))
}

// ══════════════════════════════════════════════════════════════
// MAIN
// ══════════════════════════════════════════════════════════════

fn main() {
    let options = eframe::NativeOptions {
        viewport: egui::ViewportBuilder::default()
            .with_inner_size([1200.0, 800.0])
            .with_title("Proxim Wireless Telnet Device Manager"),
        ..Default::default()
    };
    let _ = eframe::run_native(
        "Proxim Wireless Telnet Device Manager",
        options,
        Box::new(|_cc| Box::new(TelnetApp::default())),
    );
}

// ══════════════════════════════════════════════════════════════
// eframe::App
// ══════════════════════════════════════════════════════════════

impl eframe::App for TelnetApp {
    fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
        // Poll background login result — this is what keeps the UI responsive.
        if self.login_state == LoginState::Connecting {
            let maybe = self.login_result.lock().unwrap().take();
            if let Some(result) = maybe {
                self.login_state = LoginState::Idle;
                match result {
                    Ok(success) => {
                        let n = success.channels.len();
                        self.available_channels         = success.channels;
                        self.selected_channels_for_diag = vec![true; n];
                        self.device_type     = success.device_type;
                        self.telnet_stream   = Some(success.stream);
                        self.connected_ip    = self.ip_address.clone();
                        self.connection_time = Some(SystemTime::now());
                        self.state = AppState::Connected;
                        self.session_logs.push(format!(
                            "[{}] Connected to {} ({}) — {} channels discovered",
                            get_timestamp(), self.connected_ip,
                            self.device_type.label(), n
                        ));
                        if n == 0 {
                            self.session_logs.push(format!(
                                "[{}] WARNING: channel discovery returned no results (device: {})",
                                get_timestamp(), self.device_type.label()
                            ));
                        }
                    }
                    Err(e) => {
                        self.login_error = format!("Connection failed: {}", e);
                        self.session_logs.push(format!(
                            "[{}] FAIL {}: {}", get_timestamp(), self.ip_address, e
                        ));
                    }
                }
            }
        }

        // Auto-reconnect: start_channel_set, start_su_link_check, and start_multi_diagnostic
        // all drop self.telnet_stream before spawning (device allows only one concurrent session).
        // Reconnect once all background operations are idle.
        let need_reconnect = self.state == AppState::Connected
            && self.telnet_stream.is_none()
            && self.login_state == LoginState::Idle
            && {
                // Snapshot all operation states — MutexGuards dropped immediately.
                let ch_idle = self.channel_set_status.try_lock()
                    .map(|cs| !matches!(&*cs, ChannelSetStatus::InProgress(_)))
                    .unwrap_or(false);
                let diag_idle = self.is_multi_diag_running.try_lock()
                    .map(|r| !*r)
                    .unwrap_or(false);
                let link_idle = self.su_window_phase != SuWindowPhase::Checking;
                // Do not reconnect while SU dialog is open — user may be about to start
                // diagnostics and we don't want a reconnect racing with that session.
                let su_dialog_closed = !self.show_su_window;
                // Do not reconnect while ping is running — ping owns the stream.
                let ping_idle = self.is_ping_running.try_lock()
                    .map(|r| !*r)
                    .unwrap_or(false);
                ch_idle && diag_idle && link_idle && su_dialog_closed && ping_idle
            };
        if need_reconnect {
            self.session_logs.push(format!(
                "[{}] Reconnecting...", get_timestamp()
            ));
            self.attempt_login();
        }

        // Drain ping output into the display buffer for the ping dialog
        if let Ok(mut b) = self.ping_buffer.lock() {
            if !b.is_empty() { self.ping_output.push_str(&b); b.clear(); }
        }

        // Poll SU link-check result (multi-device pre-check)
        if self.su_window_phase == SuWindowPhase::Checking {
            let r = self.su_link_result.lock().unwrap().take();
            if let Some(result) = r {
                match result {
                    Ok(_)  => { self.su_window_phase = SuWindowPhase::LinkOk; }
                    Err(e) => { self.su_window_phase = SuWindowPhase::LinkFailed(e); }
                }
            }
        }

        match self.state {
            AppState::Login     => self.render_login(ctx),
            AppState::Connected => {
                self.render_main(ctx);
                self.render_channel_dialog(ctx);
                self.render_ping_dialog(ctx);
                self.render_su_dialog(ctx);
            }
        }
        ctx.request_repaint_after(Duration::from_millis(150));
    }
}

// ══════════════════════════════════════════════════════════════
// UI
// ══════════════════════════════════════════════════════════════

impl TelnetApp {

    fn render_login(&mut self, ctx: &egui::Context) {
        let connecting = self.login_state == LoginState::Connecting;

        egui::CentralPanel::default().show(ctx, |ui| {
            let avail = ui.available_size();
            ui.allocate_ui_at_rect(
                egui::Rect::from_center_size(
                    egui::pos2(avail.x / 2.0, avail.y / 2.0),
                    egui::vec2(420.0, 340.0),
                ),
                |ui| {
                    ui.vertical_centered(|ui| {
                        ui.add_space(10.0);
                        ui.heading("Proxim Wireless Device Manager");
                        ui.add_space(6.0);
                        ui.label("Enter the IP, username and password for any Proxim wireless device");
                        ui.add_space(30.0);

                        egui::Grid::new("login_grid")
                            .num_columns(2)
                            .spacing([16.0, 14.0])
                            .min_col_width(90.0)
                            .show(ui, |ui| {
                                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center),
                                    |ui| { ui.label("IP Address:"); });
                                ui.add_enabled(!connecting,
                                    egui::TextEdit::singleline(&mut self.ip_address)
                                        .desired_width(260.0));
                                ui.end_row();

                                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center),
                                    |ui| { ui.label("Username:"); });
                                ui.add_enabled(!connecting,
                                    egui::TextEdit::singleline(&mut self.username)
                                        .desired_width(260.0));
                                ui.end_row();

                                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center),
                                    |ui| { ui.label("Password:"); });
                                ui.add_enabled(!connecting,
                                    egui::TextEdit::singleline(&mut self.password)
                                        .password(true).desired_width(260.0));
                                ui.end_row();
                            });

                        ui.add_space(24.0);

                        if connecting {
                            ui.horizontal(|ui| {
                                ui.add_space(120.0);
                                ui.spinner();
                                ui.add_space(8.0);
                                ui.label("Connecting to device…");
                            });
                        } else {
                            if ui.add(egui::Button::new("Connect")
                                .min_size(egui::vec2(120.0, 30.0))).clicked()
                            {
                                self.attempt_login();
                            }
                        }

                        ui.add_space(12.0);
                        if !self.login_error.is_empty() {
                            ui.colored_label(egui::Color32::from_rgb(220, 53, 69), &self.login_error);
                        }
                    });
                },
            );
        });
    }

    /// Spawns a background thread for the full login sequence and returns instantly.
    /// Thread order: TCP connect → auth → device detect → channel fetch.
    /// The UI thread is never blocked.
    fn attempt_login(&mut self) {
        if self.login_state == LoginState::Connecting { return; }
        self.login_error.clear();
        self.login_state = LoginState::Connecting;

        let ip         = self.ip_address.clone();
        let user       = self.username.clone();
        let pass       = self.password.clone();
        let result_arc = Arc::clone(&self.login_result);

        thread::spawn(move || {
            let result = establish_session(&ip, &user, &pass).map(|mut stream| {
                let device_type = detect_device_type(&mut stream);
                let channels    = fetch_supported_channels(&mut stream);
                LoginSuccess { stream, channels, device_type }
            });
            *result_arc.lock().unwrap() = Some(result);
        });
    }

    fn disconnect(&mut self) {
        self.telnet_stream   = None;
        self.state           = AppState::Login;
        self.login_state     = LoginState::Idle;
        self.connection_time = None;
        self.device_type     = DeviceType::Unknown;
        self.available_channels.clear();
        self.selected_channels_for_diag.clear();
        if let Ok(mut g) = self.multi_stop_requested.lock() { *g = true; }
        if let Ok(mut g) = self.multi_diag_status.lock()   { *g = MultiDiagStatus::Idle; }
        if let Ok(mut g) = self.multi_diag_results.lock()  { g.clear(); }
        self.show_ping_dialog = false;
        self.ping_target.clear();
        self.ping_output.clear();
        self.show_su_window       = false;
        self.su_window_phase      = SuWindowPhase::InputForm;
        self.show_multi_results   = false;
        self.multi_export_message.clear();
        self.channel_selection_mode = ChannelSelectionMode::All;
        self.session_logs.push(format!(
            "[{}] Disconnected from {}", get_timestamp(), self.connected_ip
        ));
    }

    fn render_main(&mut self, ctx: &egui::Context) {
        egui::TopBottomPanel::top("top").show(ctx, |ui| {
            ui.add_space(6.0);
            ui.horizontal(|ui| {
                ui.add_space(10.0);
                ui.heading("Proxim Device Manager");
                ui.add_space(24.0);
                for (label, screen) in [
                    (" Dashboard ", Screen::Dashboard),
                    (" Logs ",      Screen::Logs),
                ] {
                    if ui.selectable_label(self.current_screen == screen, label).clicked() {
                        self.current_screen = screen;
                    }
                }
                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                    ui.add_space(10.0);
                    if ui.button("Disconnect").clicked() { self.disconnect(); }
                    ui.add_space(10.0);
                    if let Some(t) = self.connection_time {
                        ui.colored_label(egui::Color32::from_rgb(108, 117, 125),
                            format!("⏱ {}", format_session_duration(t)));
                        ui.add_space(10.0);
                    }
                    ui.colored_label(egui::Color32::from_rgb(40, 167, 69),
                        format!("● {}", self.connected_ip));
                    ui.add_space(10.0);
                });
            });
            ui.add_space(6.0);
        });

        egui::CentralPanel::default().show(ctx, |ui| {
            ui.add_space(10.0);
            match self.current_screen {
                Screen::Dashboard => self.render_dashboard(ui),
                Screen::Logs      => self.render_logs(ui),
            }
        });
    }

    fn render_dashboard(&mut self, ui: &mut egui::Ui) {
        ui.heading("Device Dashboard");
        ui.separator();
        ui.add_space(12.0);

        let n_ch = self.available_channels.len();

        ui.columns(2, |cols| {
            cols[0].group(|ui| {
                ui.set_min_height(140.0);
                ui.strong("Device Information");
                ui.separator();
                ui.add_space(6.0);
                ui.label(format!("Model:  {}", self.device_type.label()));
                ui.label(format!("IP:     {}", self.connected_ip));
                ui.label("Status: ● Connected");
                if n_ch > 0 {
                    ui.label(format!("Channels discovered: {}", n_ch));
                } else {
                    ui.colored_label(egui::Color32::from_rgb(255, 165, 0), "Channels: none discovered");
                }
            });

            cols[1].group(|ui| {
                ui.set_min_height(140.0);
                ui.strong("Quick Actions");
                ui.separator();
                ui.add_space(6.0);
                if ui.button("🔧  Set Channel").clicked()   { self.show_channel_dialog = true; }
                ui.add_space(4.0);
                if ui.button("📡  Run Ping Test").clicked() { self.show_ping_dialog = true; }
            });
        });

        ui.add_space(16.0);

        let multi_running = *self.is_multi_diag_running.lock().unwrap();

        ui.group(|ui| {
            ui.strong("Full Channel Diagnostic");
            ui.separator();
            ui.add_space(8.0);

            // ── No channels warning ────────────────────────────────────────
            if n_ch == 0 && !multi_running {
                ui.colored_label(
                    egui::Color32::from_rgb(255, 165, 0),
                    "⚠  No channels available — channel discovery returned no results.",
                );
                ui.add_space(8.0);
            }

            // ── Channel selection (shared between both modes) ──────────────
            if !multi_running && n_ch > 0 {
                ui.horizontal(|ui| {
                    ui.label("Select channels:");
                    ui.add_space(8.0);
                    if ui.selectable_label(
                        self.channel_selection_mode == ChannelSelectionMode::All,
                        format!("All Channels ({})", n_ch),
                    ).clicked() {
                        self.channel_selection_mode = ChannelSelectionMode::All;
                        for s in self.selected_channels_for_diag.iter_mut() { *s = true; }
                    }
                    ui.add_space(8.0);
                    if ui.selectable_label(
                        self.channel_selection_mode == ChannelSelectionMode::Custom,
                        "Custom Selection",
                    ).clicked() {
                        self.channel_selection_mode = ChannelSelectionMode::Custom;
                    }
                });

                if self.channel_selection_mode == ChannelSelectionMode::Custom {
                    ui.add_space(8.0);
                    ui.separator();
                    ui.add_space(6.0);
                    ui.horizontal(|ui| {
                        if ui.button("Select All").clicked() {
                            for s in self.selected_channels_for_diag.iter_mut() { *s = true; }
                        }
                        ui.add_space(4.0);
                        if ui.button("Clear All").clicked() {
                            for s in self.selected_channels_for_diag.iter_mut() { *s = false; }
                        }
                        ui.add_space(10.0);
                        let cnt = self.selected_channels_for_diag.iter().filter(|&&x| x).count();
                        ui.label(format!("Selected: {} channels", cnt));
                    });
                    ui.add_space(6.0);
                    if self.selected_channels_for_diag.len() != n_ch {
                        self.selected_channels_for_diag.resize(n_ch, true);
                    }
                    egui::ScrollArea::vertical().max_height(160.0).id_source("ch_sel_scroll").show(ui, |ui| {
                        egui::Grid::new("ch_sel_grid").num_columns(10).spacing([8.0, 6.0]).show(ui, |ui| {
                            for (idx, &(ch, _)) in self.available_channels.iter().enumerate() {
                                ui.checkbox(&mut self.selected_channels_for_diag[idx], format!("{}", ch));
                                if (idx + 1) % 10 == 0 { ui.end_row(); }
                            }
                        });
                    });
                    ui.add_space(8.0);
                    ui.separator();
                }
                ui.add_space(8.0);
            }

            // ── Run / Stop controls ────────────────────────────────────────
            let sel = self.selected_channels_for_diag.iter().filter(|&&x| x).count();

            ui.horizontal(|ui| {
                let can_run = !multi_running && sel > 0;
                if ui.add_enabled(can_run, egui::Button::new("▶  Run Diagnostic")).clicked() {
                    self.su_window_phase = SuWindowPhase::InputForm;
                    self.show_su_window  = true;
                }
                if !can_run && !multi_running && sel == 0 && n_ch > 0 {
                    ui.colored_label(egui::Color32::from_rgb(255, 165, 0), "⚠ Select at least one channel");
                }
                ui.add_space(12.0);
                if ui.add_enabled(multi_running, egui::Button::new("⏹  Stop")).clicked() {
                    *self.multi_stop_requested.lock().unwrap() = true;
                }
            });

            if multi_running {
                ui.add_space(8.0);
                ui.horizontal(|ui| {
                    ui.spinner();
                    if let Ok(st) = self.multi_diag_status.lock() {
                        match &*st {
                            MultiDiagStatus::Running { index, channel, freq, step } => {
                                let total = self.selected_channels_for_diag.iter().filter(|&&x| x).count();
                                ui.label(format!("  [{}/{}]  Ch {} ({} MHz)  —  {}", index+1, total, channel, freq, step));
                            }
                            _ => { ui.label("  Running..."); }
                        }
                    }
                });
            }

            if !multi_running {
                if let Ok(st) = self.multi_diag_status.lock() {
                    match &*st {
                        MultiDiagStatus::Completed => {
                            ui.add_space(4.0);
                            ui.colored_label(egui::Color32::from_rgb(40,167,69),
                                egui::RichText::new("✓  Diagnostic completed — see results below").strong());
                        }
                        MultiDiagStatus::Stopped => {
                            ui.add_space(4.0);
                            ui.colored_label(egui::Color32::from_rgb(200,130,0),
                                egui::RichText::new("⏹  Diagnostic stopped — partial results below").strong());
                        }
                        _ => {}
                    }
                }
            }
        });

        ui.add_space(12.0);

        if self.show_multi_results { self.render_multi_results(ui); }
    }

    fn render_logs(&mut self, ui: &mut egui::Ui) {
        ui.heading("Session Logs");
        ui.separator();
        ui.add_space(8.0);
        ui.horizontal(|ui| {
            ui.label("Filter:");
            ui.add_space(6.0);
            ui.text_edit_singleline(&mut self.log_filter);
            ui.add_space(10.0);
            if ui.button("Clear Logs").clicked() { self.session_logs.clear(); }
        });
        ui.add_space(6.0); ui.separator(); ui.add_space(6.0);
        egui::ScrollArea::vertical()
            .auto_shrink([false; 2])
            .stick_to_bottom(true)
            .show(ui, |ui| {
                for log in &self.session_logs {
                    if self.log_filter.is_empty() || log.contains(&self.log_filter) {
                        ui.label(log);
                    }
                }
            });
    }

    fn render_channel_dialog(&mut self, ctx: &egui::Context) {
        if !self.show_channel_dialog { return; }
        egui::Window::new("Set Channel").collapsible(false).resizable(false)
            .anchor(egui::Align2::CENTER_CENTER, [0.0, 0.0])
            .show(ctx, |ui| {
                ui.add_space(6.0);
                ui.heading("Configure Radio Channel");
                ui.separator();
                ui.add_space(8.0);

                if self.available_channels.is_empty() {
                    ui.colored_label(egui::Color32::from_rgb(255,165,0),
                        "No channels available — discovery returned no results.");
                } else {
                    ui.label("Select channel for Radio 1:");
                    ui.add_space(8.0);
                    egui::ScrollArea::vertical().max_height(260.0).show(ui, |ui| {
                        for (idx, &(ch, freq)) in self.available_channels.iter().enumerate() {
                            if ui.selectable_label(self.selected_channel == idx,
                                format!("Ch {:3}  —  {} MHz", ch, freq)).clicked() {
                                self.selected_channel = idx;
                            }
                        }
                    });
                }

                ui.add_space(10.0);
                if let Ok(st) = self.channel_set_status.lock() {
                    match &*st {
                        ChannelSetStatus::InProgress(msg) =>
                            { ui.horizontal(|ui| { ui.spinner(); ui.label(msg); }); }
                        ChannelSetStatus::Success(ch, freq) =>
                            { ui.colored_label(egui::Color32::from_rgb(40,167,69),
                                format!("✔  Channel set to {} ({} MHz) — verified active on device", ch, freq)); }
                        ChannelSetStatus::Failed(e) =>
                            { ui.colored_label(egui::Color32::from_rgb(220,53,69),
                                format!("✘  Failed: {}", e)); }
                        ChannelSetStatus::Idle => {}
                    }
                }

                ui.add_space(10.0); ui.separator(); ui.add_space(6.0);
                ui.horizontal(|ui| {
                    if ui.button("Cancel").clicked() {
                        self.show_channel_dialog = false;
                        *self.channel_set_status.lock().unwrap() = ChannelSetStatus::Idle;
                    }
                    ui.add_space(8.0);
                    let status_snap = self.channel_set_status.lock().unwrap().clone();
                    let busy = matches!(status_snap, ChannelSetStatus::InProgress(_));
                    let done_ready = matches!(status_snap, ChannelSetStatus::Success(..) | ChannelSetStatus::Failed(_));
                    let has  = !self.available_channels.is_empty();
                    if ui.add_enabled(!busy && has, egui::Button::new("Apply")).clicked() {
                        if let Some(&(ch, freq)) = self.available_channels.get(self.selected_channel) {
                            self.start_channel_set(ch, freq);
                        }
                    }
                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        if ui.add_enabled(done_ready, egui::Button::new("Done")).clicked() {
                            self.show_channel_dialog = false;
                            *self.channel_set_status.lock().unwrap() = ChannelSetStatus::Idle;
                        }
                    });
                });
                ui.add_space(6.0);
            });
    }

    fn start_channel_set(&mut self, ch: u32, freq: u32) {
        // Close the main session first — device only allows one concurrent Telnet session.
        // The background thread will open its own session without conflict.
        if let Some(mut s) = self.telnet_stream.take() {
            let _ = s.write_all(b"exit\r\n");
            let _ = s.flush();
            // TcpStream drops here, TCP connection closes cleanly
        }
        let ip   = self.connected_ip.clone();
        let user = self.username.clone();
        let pass = self.password.clone();
        let sa   = Arc::clone(&self.channel_set_status);
        let stop = Arc::new(Mutex::new(false));
        *sa.lock().unwrap() = ChannelSetStatus::InProgress("Starting...".into());
        self.session_logs.push(format!("[{}] Set ch {} ({} MHz)", get_timestamp(), ch, freq));
        thread::spawn(move || {
            let cb = { let sa2 = Arc::clone(&sa); move |msg: &str| {
                if let Ok(mut s) = sa2.lock() { *s = ChannelSetStatus::InProgress(msg.into()); }
            }};
            match apply_and_verify_channel(&ip, &user, &pass, ch, &cb, &stop) {
                Ok(_)  => { *sa.lock().unwrap() = ChannelSetStatus::Success(ch, freq); }
                Err(e) => { *sa.lock().unwrap() = ChannelSetStatus::Failed(e); }
            }
        });
    }

    // ── Ping dialog ───────────────────────────────────────────────────────

    fn render_ping_dialog(&mut self, ctx: &egui::Context) {
        if !self.show_ping_dialog { return; }
        let ping_running = *self.is_ping_running.lock().unwrap();
        let done_ready   = !ping_running && !self.ping_output.is_empty();

        // Fixed-size window — never grows regardless of output volume or duration.
        egui::Window::new("Ping Test")
            .collapsible(false)
            .resizable(false)
            .anchor(egui::Align2::CENTER_CENTER, [0.0, 0.0])
            .min_size([480.0, 440.0])
            .max_size([480.0, 440.0])
            .show(ctx, |ui| {
                // ── Header ────────────────────────────────────────────────────
                ui.add_space(6.0);
                ui.heading("Run Ping from Device");
                ui.separator();
                ui.add_space(6.0);
                ui.label(format!("Device: {}", self.connected_ip));
                ui.add_space(6.0);

                // ── Input fields (locked while running) ───────────────────────
                ui.add_enabled_ui(!ping_running, |ui| {
                    egui::Grid::new("ping_inputs")
                        .num_columns(2)
                        .spacing([8.0, 6.0])
                        .show(ui, |ui: &mut egui::Ui| {
                            ui.label("Target IP:");
                            ui.add_sized(
                                [280.0, 20.0],
                                egui::TextEdit::singleline(&mut self.ping_target),
                            );
                            ui.end_row();
                            ui.label("Duration (s):");
                            ui.horizontal(|ui| {
                                ui.add(
                                    egui::DragValue::new(&mut self.ping_duration_secs)
                                        .clamp_range(5u32..=300u32)
                                        .speed(1.0),
                                );
                                ui.label(egui::RichText::new("  (5 – 300 s)").weak().size(11.0));
                            });
                            ui.end_row();
                        });
                });

                ui.add_space(8.0);
                ui.separator();
                ui.add_space(4.0);

                // ── Output area — always present, fixed height, internally scrollable ──
                // max_height caps the scroll area so the window never grows.
                // auto_shrink(false) keeps the frame at its minimum size even when empty.
                egui::Frame::none()
                    .fill(egui::Color32::from_rgb(20, 20, 20))
                    .rounding(egui::Rounding::same(4.0))
                    .inner_margin(egui::Margin::same(8.0))
                    .show(ui, |ui| {
                        ui.set_min_size(egui::vec2(ui.available_width() - 16.0, 260.0));
                        egui::ScrollArea::vertical()
                            .id_source("ping_output_scroll")
                            .max_height(260.0)
                            .auto_shrink([false, false])
                            .stick_to_bottom(true)
                            .show(ui, |ui: &mut egui::Ui| {
                                if self.ping_output.is_empty() {
                                    ui.add_space(4.0);
                                    ui.label(
                                        egui::RichText::new("Output will appear here once ping starts…")
                                            .monospace()
                                            .color(egui::Color32::DARK_GRAY)
                                            .size(12.0),
                                    );
                                } else {
                                    ui.add(
                                        egui::Label::new(
                                            egui::RichText::new(&self.ping_output)
                                                .monospace()
                                                .color(egui::Color32::from_rgb(204, 255, 204))
                                                .size(12.0),
                                        ).wrap(true),
                                    );
                                }
                            });
                    });

                ui.add_space(6.0);

                // ── Completion status line ─────────────────────────────────────
                if done_ready {
                    let passed = self.ping_output.contains('✔');
                    let (msg, col) = if passed {
                        ("Ping test completed successfully.",
                         egui::Color32::from_rgb(100, 220, 100))
                    } else {
                        ("Ping test completed — see output for details.",
                         egui::Color32::from_rgb(230, 180, 60))
                    };
                    ui.label(egui::RichText::new(msg).color(col).strong().size(12.0));
                } else if ping_running {
                    ui.horizontal(|ui| {
                        ui.spinner();
                        ui.add_space(4.0);
                        ui.label(egui::RichText::new("Pinging…").italics().size(12.0));
                    });
                } else {
                    ui.label(egui::RichText::new("Ready.").weak().size(12.0));
                }

                ui.add_space(4.0);
                ui.separator();
                ui.add_space(6.0);

                // ── Button row ────────────────────────────────────────────────
                ui.horizontal(|ui| {
                    let can_run = !ping_running && !self.ping_target.trim().is_empty();
                    if ui.add_enabled(can_run, egui::Button::new("Run Ping")).clicked() {
                        self.ping_output.clear();
                        let t = self.ping_target.clone();
                        self.start_ping(&t);
                    }

                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        if ui.add_enabled(done_ready, egui::Button::new("Done")).clicked() {
                            self.show_ping_dialog = false;
                            self.ping_target.clear();
                            self.ping_output.clear();
                        }
                        ui.add_space(6.0);
                        if ui.button("Close").clicked() {
                            self.show_ping_dialog = false;
                            self.ping_target.clear();
                            self.ping_output.clear();
                        }
                    });
                });
                ui.add_space(4.0);
            });
    }

    fn start_ping(&mut self, target: &str) {
        if *self.is_ping_running.lock().unwrap() { return; }
        let target = target.trim().to_string();
        if target.is_empty() { return; }
        *self.is_ping_running.lock().unwrap() = true;
        let buf_arc  = Arc::clone(&self.ping_buffer);
        let run_arc  = Arc::clone(&self.is_ping_running);
        let ip       = self.connected_ip.clone();
        let user     = self.username.clone();
        let pass     = self.password.clone();
        // Hand off the existing authenticated session — no new Telnet connection opened.
        // This prevents the second-session conflict that causes device login failures.
        let pre_auth  = self.telnet_stream.take();
        let duration  = self.ping_duration_secs as u64;
        self.ping_output.push_str(&format!(
            "▶  Ping {} from {} for {}s...\n\n", target, ip, duration
        ));
        self.session_logs.push(format!("[{}] Ping {} from {} ({}s)", get_timestamp(), target, ip, duration));
        thread::spawn(move || {
            if let Err(e) = execute_device_ping(pre_auth, &ip, &user, &pass, &target, duration, &buf_arc) {
                if let Ok(mut b) = buf_arc.lock() {
                    b.push_str(&format!("\n✘  Ping failed: {}\n", e));
                }
            }
            *run_arc.lock().unwrap() = false;
        });
    }

    // ── SU dialog ─────────────────────────────────────────────────────────

    fn render_su_dialog(&mut self, ctx: &egui::Context) {
        if !self.show_su_window { return; }
        let phase   = self.su_window_phase.clone();
        let busy    = phase == SuWindowPhase::Checking;

        let mut close_window = false;
        let mut validate     = false;
        let mut start_diag   = false;

        egui::Window::new("Subscribe Unit (SU) Configuration")
            .collapsible(false).resizable(false)
            .anchor(egui::Align2::CENTER_CENTER, [0.0, 0.0])
            .show(ctx, |ui| {
                ui.add_space(6.0);
                ui.label("BSU credentials are taken from the login page.");
                ui.label("Enter the SU credentials below.");
                ui.add_space(10.0);

                egui::Grid::new("su_cred_grid")
                    .num_columns(2).spacing([12.0, 10.0]).min_col_width(90.0)
                    .show(ui, |ui| {
                        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center),
                            |ui| { ui.label("SU IP:"); });
                        ui.add_enabled(!busy,
                            egui::TextEdit::singleline(&mut self.su_ip).desired_width(220.0));
                        ui.end_row();

                        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center),
                            |ui| { ui.label("Username:"); });
                        ui.add_enabled(!busy,
                            egui::TextEdit::singleline(&mut self.su_username).desired_width(220.0));
                        ui.end_row();

                        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center),
                            |ui| { ui.label("Password:"); });
                        ui.add_enabled(!busy,
                            egui::TextEdit::singleline(&mut self.su_password)
                                .password(true).desired_width(220.0));
                        ui.end_row();
                    });

                ui.add_space(12.0);

                match &phase {
                    SuWindowPhase::Checking => {
                        ui.horizontal(|ui| {
                            ui.spinner();
                            ui.label("  Checking BSU → SU link...");
                        });
                    }
                    SuWindowPhase::LinkOk => {
                        ui.colored_label(egui::Color32::from_rgb(40, 167, 69),
                            "✓  Link confirmed — BSU can reach SU");
                    }
                    SuWindowPhase::LinkFailed(msg) => {
                        ui.colored_label(egui::Color32::from_rgb(220, 53, 69),
                            "⚠  BSU link check returned a warning — see detail below.");
                        ui.add_space(4.0);
                        ui.colored_label(egui::Color32::from_rgb(220, 53, 69),
                            format!("   {}", msg));
                        ui.add_space(4.0);
                        ui.colored_label(egui::Color32::from_rgb(108, 117, 125),
                            "   You may still start diagnostics; per-channel results will show PASS/FAIL.");
                    }
                    SuWindowPhase::InputForm => {}
                }

                ui.add_space(10.0);
                ui.separator();
                ui.add_space(6.0);

                ui.horizontal(|ui| {
                    if ui.button("Cancel").clicked() { close_window = true; }
                    ui.add_space(8.0);

                    match &phase {
                        SuWindowPhase::InputForm => {
                            let ok = !self.su_ip.trim().is_empty();
                            if ui.add_enabled(ok, egui::Button::new("Validate Link")).clicked() {
                                validate = true;
                            }
                        }
                        SuWindowPhase::LinkFailed(_) => {
                            let ok = !self.su_ip.trim().is_empty();
                            if ui.add_enabled(ok, egui::Button::new("Retry Validate")).clicked() {
                                validate = true;
                            }
                            ui.add_space(4.0);
                            // Allow proceeding — per-channel tests determine actual pass/fail.
                            if ui.button("Start Diagnostic Anyway").clicked() {
                                start_diag = true;
                            }
                        }
                        SuWindowPhase::LinkOk => {
                            if ui.button("Start Diagnostic").clicked() {
                                start_diag = true;
                            }
                        }
                        SuWindowPhase::Checking => {}
                    }
                });
                ui.add_space(6.0);
            });

        if close_window {
            self.show_su_window  = false;
            self.su_window_phase = SuWindowPhase::InputForm;
        }
        if validate  { self.start_su_link_check(); }
        if start_diag {
            self.show_su_window  = false;
            self.su_window_phase = SuWindowPhase::InputForm;
            self.start_multi_diagnostic();
        }
    }

    fn start_su_link_check(&mut self) {
        let result_arc = Arc::clone(&self.su_link_result);
        self.su_window_phase = SuWindowPhase::Checking;

        if let Some(mut existing) = self.telnet_stream.take() {
            // Reuse the existing authenticated session — no new Telnet connection opened.
            // This eliminates the session-conflict login failure entirely.
            thread::spawn(move || {
                let _ = existing.write_all(b"show wireless properties\r\n");
                let _ = existing.flush();
                thread::sleep(Duration::from_millis(150));
                let out = read_full_output(&mut existing, 15_000);
                drop(existing); // session released after check

                let lower = out.to_lowercase();
                let link_down =
                    (lower.contains("link status") && (lower.contains(": down") || lower.contains(":down")))
                    || (lower.contains("link state") && lower.contains("down"))
                    || (lower.contains("operational state") && lower.contains("down"));

                let result = if link_down {
                    Err("BSU reports link is down (show wireless properties)".into())
                } else {
                    Ok(())
                };
                *result_arc.lock().unwrap() = Some(result);
            });
        } else {
            // No existing session — open a new one (rare: means app somehow has no session).
            let bsu_ip   = self.connected_ip.clone();
            let bsu_user = self.username.clone();
            let bsu_pass = self.password.clone();
            thread::spawn(move || {
                let result = bsu_link_check(&bsu_ip, &bsu_user, &bsu_pass);
                *result_arc.lock().unwrap() = Some(result);
            });
        }
    }

    // ── Multi-device diagnostic ────────────────────────────────────────────

    fn start_multi_diagnostic(&mut self) {
        if *self.is_multi_diag_running.lock().unwrap() { return; }
        let selected_indices: Vec<usize> = self.selected_channels_for_diag
            .iter().enumerate()
            .filter_map(|(i, &s)| if s { Some(i) } else { None })
            .collect();
        if selected_indices.is_empty() { return; }
        self.multi_diag_results.lock().unwrap().clear();
        self.launch_diagnostic_run(selected_indices);
    }

    /// Re-run diagnostics for only the channels currently marked FAIL.
    /// PASS results from the previous run are preserved in place.
    /// Can be called repeatedly — each time it targets the remaining failures.
    fn start_recheck_failed(&mut self) {
        if *self.is_multi_diag_running.lock().unwrap() { return; }
        let failed: Vec<(u32, u32)> = {
            let r = self.multi_diag_results.lock().unwrap();
            r.iter().filter(|r| !r.passed).map(|r| (r.channel, r.freq)).collect()
        };
        if failed.is_empty() { return; }
        let selected_indices: Vec<usize> = failed.iter()
            .filter_map(|(ch, _)| self.available_channels.iter().position(|(c, _)| c == ch))
            .collect();
        if selected_indices.is_empty() { return; }
        // Drop FAIL entries — they will be re-appended by the thread with fresh results.
        // PASS entries are kept so the full picture remains visible during recheck.
        self.multi_diag_results.lock().unwrap().retain(|r| r.passed);
        self.launch_diagnostic_run(selected_indices);
    }

    /// Common thread-spawn entry point used by both start_multi_diagnostic and
    /// start_recheck_failed.  Callers own result pre-processing before calling this.
    fn launch_diagnostic_run(&mut self, selected_indices: Vec<usize>) {
        // Hand the existing authenticated session to the diagnostic thread.
        let pre_auth_stream = self.telnet_stream.take();

        let channels_snapshot = self.available_channels.clone();

        *self.is_multi_diag_running.lock().unwrap() = true;
        *self.multi_stop_requested.lock().unwrap()  = false;

        let fi = selected_indices[0];
        *self.multi_diag_status.lock().unwrap() = MultiDiagStatus::Running {
            index: 0, channel: channels_snapshot[fi].0, freq: channels_snapshot[fi].1,
            step: "Starting...".into(),
        };

        self.show_multi_results      = true;
        self.multi_export_message.clear();

        let bsu_ip   = self.connected_ip.clone();
        let bsu_user = self.username.clone();
        let bsu_pass = self.password.clone();
        let su_ip    = self.su_ip.clone();
        let su_user  = self.su_username.clone();
        let su_pass  = self.su_password.clone();

        let running_arc = Arc::clone(&self.is_multi_diag_running);
        let stop_arc    = Arc::clone(&self.multi_stop_requested);
        let status_arc  = Arc::clone(&self.multi_diag_status);
        let results_arc = Arc::clone(&self.multi_diag_results);

        self.session_logs.push(format!(
            "[{}] Diagnostic run — {} channels, SU: {}",
            get_timestamp(), selected_indices.len(), su_ip
        ));

        thread::spawn(move || {
            // RunGuard: ensures is_multi_diag_running is reset even if this thread panics.
            let _guard = RunGuard(Arc::clone(&running_arc));

            let is_stopped = |arc: &Arc<Mutex<bool>>| -> bool {
                arc.lock().unwrap_or_else(|e| e.into_inner()).clone()
            };

            // ── Acquire ONE BSU session for the entire diagnostic run ──────────
            // Prefer the pre-authenticated stream passed in from the UI thread.
            // Establishing a new session is used only as a fallback (e.g. if the
            // app was in a disconnected state when Start Diagnostic was clicked).
            let mut bsu_stream = match pre_auth_stream {
                Some(s) => {
                    // Already authenticated — use directly, no re-login needed.
                    if let Ok(mut st) = status_arc.lock() {
                        *st = MultiDiagStatus::Running {
                            index: 0, channel: 0, freq: 0,
                            step: "Session ready — starting diagnostics...".into(),
                        };
                    }
                    s
                }
                None => {
                    // No existing session — establish one (fallback path).
                    // Brief delay to allow the device to release the previous session's TCP slot
                    // before we open a new one. Eliminates "no response after credentials" on
                    // slow devices (SX3, SX1) that hold sessions open briefly after TCP close.
                    if let Ok(mut st) = status_arc.lock() {
                        *st = MultiDiagStatus::Running {
                            index: 0, channel: 0, freq: 0,
                            step: "Connecting to BSU...".into(),
                        };
                    }
                    thread::sleep(Duration::from_secs(3));
                    match establish_session(&bsu_ip, &bsu_user, &bsu_pass) {
                        Ok(s) => s,
                        Err(e) => {
                            if let Ok(mut st) = status_arc.lock() {
                                *st = MultiDiagStatus::Running {
                                    index: 0, channel: 0, freq: 0,
                                    step: format!("Cannot connect to BSU: {} — diagnostics aborted.", e),
                                };
                            }
                            return;
                        }
                    }
                }
            };

            'channels: for (test_num, &ch_idx) in selected_indices.iter().enumerate() {
                let (ch, freq) = channels_snapshot[ch_idx];

                if is_stopped(&stop_arc) {
                    if let Ok(mut s) = status_arc.lock() { *s = MultiDiagStatus::Stopped; }
                    break 'channels;
                }

                // Closure captures only the Arc — rebuilt each iteration so `move` is valid.
                let sa2 = Arc::clone(&status_arc);
                let set_status = move |step: &str| {
                    if let Ok(mut st) = sa2.lock() {
                        *st = MultiDiagStatus::Running {
                            index: test_num, channel: ch, freq,
                            step: step.to_string(),
                        };
                    }
                };

                // ── Session health probe ───────────────────────────────────────
                // Before every channel: send Enter and confirm we get a shell prompt.
                // Uses generous timeouts — SX devices respond to CLI more slowly than NGP.
                // Retries reconnect up to 3 times before giving up on a channel.
                {
                    let _ = bsu_stream.write_all(b"\r\n");
                    let _ = bsu_stream.flush();
                    thread::sleep(Duration::from_millis(500));
                    let probe = read_full_output(&mut bsu_stream, 4000);
                    if !is_prompt(&probe) {
                        let _ = bsu_stream.write_all(&[3]); // Ctrl+C
                        let _ = bsu_stream.flush();
                        thread::sleep(Duration::from_millis(800));
                        let _ = read_full_output(&mut bsu_stream, 4000);
                        let _ = bsu_stream.write_all(b"\r\n");
                        let _ = bsu_stream.flush();
                        let recheck = read_full_output(&mut bsu_stream, 4000);
                        if !is_prompt(&recheck) {
                            // Retry reconnect up to 3 times — BSU may still be finishing
                            // radio restart from previous channel, especially on SX devices.
                            let mut reconnected = false;
                            for attempt in 1u8..=3 {
                                set_status(&format!("Ch {}: reconnecting ({}/3)...", ch, attempt));
                                thread::sleep(Duration::from_secs(5));
                                if let Ok(s) = establish_session(&bsu_ip, &bsu_user, &bsu_pass) {
                                    bsu_stream = s;
                                    reconnected = true;
                                    break;
                                }
                            }
                            if !reconnected {
                                set_status(&format!("Ch {}: session unrecoverable — marking FAIL.", ch));
                                if let Ok(mut r) = results_arc.lock() {
                                    r.push(MultiDiagResult { channel: ch, freq, passed: false });
                                }
                                continue 'channels;
                            }
                        }
                    }
                }

                // ── Step 1: Configure BSU channel on the persistent session ───
                // Never opens a new Telnet session here — reuses bsu_stream.
                set_status(&format!("Setting ch {} ({} MHz)...", ch, freq));
                match configure_channel_on_stream(&mut bsu_stream, ch, &set_status, &stop_arc) {
                    Err(ref e) if e == "Stopped" => {
                        if let Ok(mut s) = status_arc.lock() { *s = MultiDiagStatus::Stopped; }
                        break 'channels;
                    }
                    Err(e) => {
                        // Configure failed — mark FAIL, recover session for next channel.
                        set_status(&format!("Ch {}: configure failed — marking FAIL.", ch));
                        if let Ok(mut r) = results_arc.lock() {
                            r.push(MultiDiagResult { channel: ch, freq, passed: false });
                        }
                        eprintln!("[diag] ch {} configure error: {}", ch, e);
                        // Retry reconnect up to 3 times — SX devices may need extra
                        // recovery time after a failed or interrupted configure sequence.
                        let mut recovered = false;
                        for attempt in 1u8..=3 {
                            set_status(&format!("Ch {}: session recovery ({}/3)...", ch, attempt));
                            thread::sleep(Duration::from_secs(5));
                            if let Ok(s) = establish_session(&bsu_ip, &bsu_user, &bsu_pass) {
                                bsu_stream = s;
                                recovered = true;
                                break;
                            }
                        }
                        if !recovered {
                            // Cannot recover — stop diagnostics cleanly
                            if let Ok(mut st) = status_arc.lock() { *st = MultiDiagStatus::Stopped; }
                            break 'channels;
                        }
                        continue 'channels;
                    }
                    Ok(_) => {}
                }

                if is_stopped(&stop_arc) {
                    if let Ok(mut s) = status_arc.lock() { *s = MultiDiagStatus::Stopped; }
                    break 'channels;
                }

                // ── Step 2a: Radio restart grace (15 s) ────────────────────────
                // After BSU commits the channel change, its radio hardware restarts.
                // On SX1/SX3, this hardware restart takes longer than on NGP.
                // We wait here — before the SU stabilization timer — so that the BSU
                // radio is fully operational when the SU begins scanning the new channel.
                // (15s radio restart + 25s SU stabilization = 40s total per channel)
                for remaining in (1u64..=15).rev() {
                    if is_stopped(&stop_arc) {
                        if let Ok(mut s) = status_arc.lock() { *s = MultiDiagStatus::Stopped; }
                        break 'channels;
                    }
                    set_status(&format!("Radio restart: {}s...", remaining));
                    thread::sleep(Duration::from_secs(1));
                }

                if is_stopped(&stop_arc) {
                    if let Ok(mut s) = status_arc.lock() { *s = MultiDiagStatus::Stopped; }
                    break 'channels;
                }

                // ── Step 2b: SU stabilization wait (25 s) ─────────────────────
                // Gives the SU time to scan, detect the new BSU channel, and re-associate.
                // 25s is conservative enough for SX devices which scan more slowly than NGP.
                for remaining in (1u64..=25).rev() {
                    if is_stopped(&stop_arc) {
                        if let Ok(mut s) = status_arc.lock() { *s = MultiDiagStatus::Stopped; }
                        break 'channels;
                    }
                    set_status(&format!("Stabilizing: {}s remaining...", remaining));
                    thread::sleep(Duration::from_secs(1));
                }

                if is_stopped(&stop_arc) {
                    if let Ok(mut s) = status_arc.lock() { *s = MultiDiagStatus::Stopped; }
                    break 'channels;
                }

                // ── Step 3: Ping SU from BSU CLI (up to 7 attempts) ───────────
                // PASS = at least one attempt receives a reply.
                // 7 attempts × 60s ping timeout × 12s retry wait gives SX devices
                // up to ~10 minutes of convergence time before declaring FAIL.
                // This matches what a human tester would observe manually.
                // Never aborts diagnostics — a failed channel continues to the next.
                let mut ping_ok = false;
                for attempt in 1u8..=7 {
                    if is_stopped(&stop_arc) {
                        if let Ok(mut s) = status_arc.lock() { *s = MultiDiagStatus::Stopped; }
                        break 'channels;
                    }
                    set_status(&format!("Ch {}: ping attempt {}/7...", ch, attempt));
                    if bsu_cli_ping(&mut bsu_stream, &su_ip) {
                        ping_ok = true;
                        break;
                    }
                    if attempt < 7 {
                        // Wait before retry — SU may still be scanning / re-associating
                        for s in (1u64..=12).rev() {
                            if is_stopped(&stop_arc) { break; }
                            set_status(&format!("Ch {}: retry in {}s...", ch, s));
                            thread::sleep(Duration::from_secs(1));
                        }
                    }
                }

                if let Ok(mut r) = results_arc.lock() {
                    r.push(MultiDiagResult { channel: ch, freq, passed: ping_ok });
                }
                if !ping_ok {
                    set_status(&format!("Ch {}: all ping attempts failed — marked FAIL.", ch));
                } else {
                    set_status(&format!("Ch {}: PASS", ch));
                }

                // ── Inter-channel cooldown ─────────────────────────────────────
                if !is_stopped(&stop_arc) {
                    set_status("Cooldown (3s)...");
                    thread::sleep(Duration::from_secs(3));
                }
            }

            // Clean logout from the persistent BSU session.
            let _ = bsu_stream.write_all(b"exit\r\n");
            let _ = bsu_stream.flush();
            drop(bsu_stream);

            if let Ok(st) = status_arc.lock() {
                if !matches!(*st, MultiDiagStatus::Stopped) {
                    drop(st);
                    if let Ok(mut st2) = status_arc.lock() {
                        *st2 = MultiDiagStatus::Completed;
                    }
                }
            }
            // running flag reset by RunGuard drop
        });
    }

    fn render_multi_results(&mut self, ui: &mut egui::Ui) {
        let results = self.multi_diag_results.lock().unwrap().clone();
        let status  = self.multi_diag_status.lock().unwrap().clone();

        // Flag set inside the ui.group closure; action taken after the closure returns.
        let mut do_recheck = false;

        ui.group(|ui| {
            // ── Header row with top-level download button ──────────────────
            ui.horizontal(|ui| {
                ui.strong("Multi-Device Diagnostic Results");
                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                    let has_data = !results.is_empty();
                    if ui.add_enabled(has_data, egui::Button::new("⬇  Download (.xlsx)")).clicked() {
                        self.multi_export_message.clear();
                        let fname = format!("multi_diagnostic_{}.xlsx", get_file_timestamp());
                        if let Some(path) = FileDialog::new()
                            .set_file_name(&fname).add_filter("Excel Files", &["xlsx"]).save_file()
                        {
                            match export_multi_report_to_bytes(&results) {
                                Ok(bytes) => match std::fs::write(&path, bytes) {
                                    Ok(_) => {
                                        let n = path.file_name().and_then(|n| n.to_str()).unwrap_or("report.xlsx");
                                        self.multi_export_message = format!("✓  Saved: {}", n);
                                        self.session_logs.push(format!("[{}] Multi Excel: {:?}", get_timestamp(), path));
                                    }
                                    Err(e) => { self.multi_export_message = format!("✗  {}", e); }
                                },
                                Err(e) => { self.multi_export_message = format!("✗  {}", e); }
                            }
                        } else {
                            self.multi_export_message = "Cancelled".into();
                        }
                    }
                    if !self.multi_export_message.is_empty() {
                        ui.add_space(6.0);
                        let color = if self.multi_export_message.starts_with('✓') { egui::Color32::from_rgb(40,167,69) }
                                    else if self.multi_export_message.starts_with('✗') { egui::Color32::from_rgb(220,53,69) }
                                    else { egui::Color32::from_rgb(108,117,125) };
                        ui.colored_label(color, &self.multi_export_message);
                    }
                });
            });
            ui.separator();
            ui.add_space(6.0);

            // ── Status line ────────────────────────────────────────────────
            match &status {
                MultiDiagStatus::Idle => { ui.label("No diagnostic run yet."); return; }
                MultiDiagStatus::Running { index, channel, freq, step } => {
                    let total = self.selected_channels_for_diag.iter().filter(|&&x| x).count();
                    ui.horizontal(|ui| {
                        ui.spinner();
                        ui.label(format!("  [{}/{}]  Ch {} ({} MHz) — {}", index+1, total, channel, freq, step));
                    });
                    ui.add_space(4.0);
                }
                MultiDiagStatus::Completed => {
                    ui.colored_label(egui::Color32::from_rgb(40,167,69), "✓  Diagnostic completed");
                    ui.add_space(4.0);
                }
                MultiDiagStatus::Stopped => {
                    ui.colored_label(egui::Color32::from_rgb(255,165,0), "⏹  Stopped — partial results below");
                    ui.add_space(4.0);
                }
            }

            if results.is_empty() {
                ui.label("No results yet.");
                return;
            }

            // ── Summary ────────────────────────────────────────────────────
            let pass_n = results.iter().filter(|r| r.passed).count();
            let fail_n = results.len() - pass_n;
            ui.horizontal(|ui| {
                ui.label(format!("Tested: {}    ", results.len()));
                ui.colored_label(egui::Color32::from_rgb(40,167,69), format!("Link UP: {}    ", pass_n));
                ui.colored_label(egui::Color32::from_rgb(220,53,69), format!("Link DOWN: {}", fail_n));
            });
            ui.add_space(6.0);

            // ── Completion banner (only when run has finished) ─────────────
            let is_done = matches!(status, MultiDiagStatus::Completed | MultiDiagStatus::Stopped);
            if is_done && !results.is_empty() {
                let (banner_bg, banner_fg, banner_text) = if fail_n == 0 {
                    (
                        egui::Color32::from_rgb(212, 237, 218),
                        egui::Color32::from_rgb(21, 87, 36),
                        format!("Test Completed Successfully — All {} channels passed (Link UP)", pass_n),
                    )
                } else if pass_n == 0 {
                    (
                        egui::Color32::from_rgb(248, 215, 218),
                        egui::Color32::from_rgb(114, 28, 36),
                        format!("Test Completed — All {} channels failed (Link DOWN)", fail_n),
                    )
                } else {
                    (
                        egui::Color32::from_rgb(255, 243, 205),
                        egui::Color32::from_rgb(133, 77, 14),
                        format!("Test Completed with Failures — {} Link UP  /  {} Link DOWN", pass_n, fail_n),
                    )
                };
                egui::Frame::none()
                    .fill(banner_bg)
                    .rounding(egui::Rounding::same(6.0))
                    .inner_margin(egui::Margin::symmetric(12.0, 8.0))
                    .show(ui, |ui| {
                        ui.set_min_width(ui.available_width());
                        ui.colored_label(banner_fg, egui::RichText::new(&banner_text).strong().size(14.0));
                    });

                // Recheck button — only shown when there are failures and no run is active.
                if fail_n > 0 {
                    ui.add_space(4.0);
                    ui.horizontal(|ui| {
                        let label = format!(
                            "🔁  Recheck {} Failed Channel{}",
                            fail_n, if fail_n == 1 { "" } else { "s" }
                        );
                        if ui.button(label).clicked() {
                            do_recheck = true;
                        }
                        ui.add_space(6.0);
                        ui.label(
                            egui::RichText::new("Re-runs diagnostics only for failed channels. Passed channels are kept.")
                                .weak().size(11.0),
                        );
                    });
                }
                ui.add_space(6.0);
            }

            // ── Responsive card grid ────────────────────────────────────────
            // horizontal_wrapped doesn't report its wrapped height to the
            // ScrollArea in egui 0.24, causing only the first row to be visible.
            // Use Grid with pre-calculated columns instead — Grid reports the
            // full height of all rows so the ScrollArea scrolls correctly.
            let card_w   = 148.0_f32;
            let spacing  = 6.0_f32;
            let avail_w  = ui.available_width();
            let cols     = ((avail_w + spacing) / (card_w + spacing)).floor().max(1.0) as usize;

            egui::ScrollArea::vertical()
                .auto_shrink([false, false])
                .id_source("multi_diag_scroll")
                .show(ui, |ui: &mut egui::Ui| {
                    egui::Grid::new("multi_diag_grid")
                        .num_columns(cols)
                        .spacing([spacing, spacing])
                        .show(ui, |ui: &mut egui::Ui| {
                            for (i, r) in results.iter().enumerate() {
                                let (bg, fg) = if r.passed {
                                    (egui::Color32::from_rgb(212, 237, 218), egui::Color32::from_rgb(21, 87, 36))
                                } else {
                                    (egui::Color32::from_rgb(248, 215, 218), egui::Color32::from_rgb(114, 28, 36))
                                };
                                egui::Frame::none()
                                    .fill(bg)
                                    .rounding(egui::Rounding::same(5.0))
                                    .inner_margin(egui::Margin::same(7.0))
                                    .show(ui, |ui| {
                                        ui.set_min_width(card_w - 14.0);
                                        ui.set_max_width(card_w);
                                        ui.vertical(|ui| {
                                            ui.colored_label(fg, format!("#{}", i + 1));
                                            ui.colored_label(fg, format!("Ch {}", r.channel));
                                            ui.colored_label(fg, format!("{} MHz", r.freq));
                                            ui.add_space(3.0);
                                            ui.colored_label(fg, if r.passed { "✓ PASS" } else { "✗ FAIL" });
                                            ui.colored_label(fg, if r.passed { "Link UP" } else { "Link DOWN" });
                                        });
                                    });
                                // End the row after every `cols` cards
                                if (i + 1) % cols == 0 {
                                    ui.end_row();
                                }
                            }
                            // Close any incomplete final row
                            if !results.is_empty() && results.len() % cols != 0 {
                                ui.end_row();
                            }
                        });
                });
        });

        // Act on flag set inside the closure — cannot call &mut self methods inside ui.group.
        if do_recheck { self.start_recheck_failed(); }
    }
}
