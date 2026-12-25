//! The browser's side of `onenote auth login` (`interactiveFlow` in
//! src/auth.ts): opens the address to sign in at, and waits until the browser
//! comes back to `http://localhost:<port>`, or until the user pastes the
//! address it was sent to (the command may run on another machine than the
//! browser).
//!
//! Only this machine can reach the port, but any program and any web page on
//! it can. So a redirect counts only with the `state` that went out with the
//! address, a random one for each sign-in; and the code in it can be traded
//! only with the verifier, which never leaves this process (PKCE).
//!
//! bun listens on one of the two addresses of `localhost`, whichever the
//! system names first; here it is both, where the machine has both.

use std::io::{self, Read, Write};
use std::net::{Ipv4Addr, Ipv6Addr, TcpListener, TcpStream};
use std::sync::mpsc::{self, Receiver, Sender};
use std::time::Duration;

use crate::json::js_trim;

/// What came back from the sign-in, in the browser or by hand.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Redirect {
    pub code: Option<String>,
    pub state: Option<String>,
    /// The error and its description, as they are printed.
    pub error: Option<String>,
}

impl Redirect {
    /// Whether the sign-in came to an end with it, well or not.
    fn ends(&self) -> bool {
        self.code.is_some() || self.error.is_some()
    }
}

/// One value of a query, as `URLSearchParams` reads it.
fn decode(text: &str) -> String {
    let hex = |b: u8| (b as char).to_digit(16);
    let bytes = text.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut at = 0;
    while at < bytes.len() {
        let escaped = match bytes[at..] {
            [b'%', a, b, ..] => hex(a).zip(hex(b)).map(|(a, b)| (a * 16 + b) as u8),
            _ => None,
        };
        match escaped {
            Some(byte) => {
                out.push(byte);
                at += 3;
            }
            None => {
                out.push(if bytes[at] == b'+' { b' ' } else { bytes[at] });
                at += 1;
            }
        }
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// `parseRedirectInput(input)`: an address, or only its query. An empty code
/// or error is none.
fn parse(input: &str) -> Redirect {
    let text = js_trim(input);
    if !text.contains("code=") && !text.contains("error=") {
        return Redirect::default();
    }
    let query = text.split_once('?').map_or(text, |(_, query)| query);
    let query = query.split('#').next().unwrap_or("");
    // (`new URLSearchParams` takes one more question mark off.)
    let query = query.strip_prefix('?').unwrap_or(query);
    let get = |wanted: &str| query.split('&').map(|pair| pair.split_once('=').unwrap_or((pair, ""))).find(|(name, _)| decode(name) == wanted).map(|(_, value)| decode(value));
    let state = get("state");
    match get("error").filter(|error| !error.is_empty()) {
        Some(error) => Redirect { code: None, state, error: Some(js_trim(&format!("{error}: {}", get("error_description").unwrap_or_default())).to_string()) },
        None => Redirect { code: get("code").filter(|code| !code.is_empty()), state, error: None },
    }
}

pub struct Loopback {
    listeners: Vec<TcpListener>,
    pub port: u16,
    sender: Sender<Redirect>,
    receiver: Receiver<Redirect>,
}

impl Loopback {
    /// Listens on a free port of `localhost`.
    pub fn bind() -> io::Result<Loopback> {
        let (sender, receiver) = mpsc::channel();
        let made = |listeners, port| Loopback { listeners, port, sender, receiver };
        for _ in 0..20 {
            let Ok(four) = TcpListener::bind((Ipv4Addr::LOCALHOST, 0)) else { break };
            let port = four.local_addr()?.port();
            match TcpListener::bind((Ipv6Addr::LOCALHOST, port)) {
                Ok(six) => return Ok(made(vec![four, six], port)),
                // Another program has the same port there: the browser might
                // end up with that one.
                Err(error) if error.kind() == io::ErrorKind::AddrInUse => {}
                Err(_) => return Ok(made(vec![four], port)),
            }
        }
        let six = TcpListener::bind((Ipv6Addr::LOCALHOST, 0))?;
        let port = six.local_addr()?.port();
        Ok(made(vec![six], port))
    }

    /// Answers the browser from now on. `state`: the one that went out.
    pub fn serve(&mut self, state: &str) {
        for listener in self.listeners.drain(..) {
            let (state, sender) = (state.to_string(), self.sender.clone());
            std::thread::spawn(move || {
                for stream in listener.incoming() {
                    let Ok(stream) = stream else {
                        // Too many open files, say: that may pass.
                        std::thread::sleep(Duration::from_millis(50));
                        continue;
                    };
                    let (state, sender) = (state.clone(), sender.clone());
                    // A browser opens connections it then does not use, so
                    // none may keep the next one waiting.
                    let _ = std::thread::Builder::new().spawn(move || {
                        if let Some(redirect) = answer(stream, &state) {
                            let _ = sender.send(redirect);
                        }
                    });
                }
            });
        }
    }

    /// Reads what the user pastes from now on; `complain` is called for
    /// every line that has no code in it.
    pub fn read_input(&self, complain: impl Fn() + Send + 'static) {
        let sender = self.sender.clone();
        std::thread::spawn(move || {
            let mut input = io::stdin().lock();
            let (mut buffer, mut line) = (vec![0; 64 * 1024], Vec::new());
            loop {
                let read = match input.read(&mut buffer) {
                    Err(error) if error.kind() == io::ErrorKind::Interrupted => continue,
                    read => read.unwrap_or(0),
                };
                let mut found = None;
                let mut take = |line: &mut Vec<u8>| {
                    let text = String::from_utf8_lossy(line).into_owned();
                    line.clear();
                    let redirect = parse(&text);
                    if redirect.ends() {
                        found.get_or_insert(redirect);
                    } else if !js_trim(&text).is_empty() {
                        complain();
                    }
                };
                for &byte in &buffer[..read] {
                    match byte {
                        b'\n' | b'\r' => take(&mut line),
                        _ => line.push(byte),
                    }
                }
                if read == 0 {
                    take(&mut line);
                }
                if let Some(redirect) = found {
                    let _ = sender.send(redirect);
                }
                if read == 0 {
                    return;
                }
            }
        });
    }

    /// The first redirect that comes, in whichever way.
    pub fn wait(&self) -> Redirect {
        // (There is always a sender: `self` has one.)
        self.receiver.recv().unwrap_or_default()
    }
}

/// The longest request that is read.
const MAX_REQUEST: usize = 256 * 1024;

/// Reads one request, answers it, and gives the redirect that was in it. Each
/// connection takes one.
fn answer(mut stream: TcpStream, state: &str) -> Option<Redirect> {
    let _ = stream.set_read_timeout(Some(Duration::from_secs(120)));
    let _ = stream.set_write_timeout(Some(Duration::from_secs(10)));
    let mut request = Vec::new();
    let mut buffer = [0; 8 * 1024];
    let end = loop {
        if let Some(at) = request.windows(4).position(|four| four == b"\r\n\r\n") {
            break at;
        }
        match stream.read(&mut buffer) {
            Ok(read) if read > 0 && request.len() < MAX_REQUEST => request.extend_from_slice(&buffer[..read]),
            _ => return None,
        }
    };
    let head = String::from_utf8_lossy(&request[..end]).into_owned();
    let mut words = head.lines().next().unwrap_or("").split(' ');
    let (method, target) = (words.next().unwrap_or(""), words.next().unwrap_or(""));
    let (path, query) = target.split_once('?').map_or((target, ""), |(path, query)| (path, query));
    let redirect = parse(&format!("?{query}"));
    let page = |title: &str, text: &str| format!("<html><body style='font-family:system-ui;padding:40px;text-align:center'><h2>{title}</h2><p>{text}</p></body></html>");
    let (status, kind, body) = if path != "/" {
        ("404 Not Found", "text/plain;charset=utf-8", "Not found".to_string())
    } else if !redirect.ends() {
        ("200 OK", "text/plain;charset=utf-8", "Waiting for sign-in...".to_string())
    } else if redirect.code.is_some() && redirect.state.as_deref() == Some(state) {
        ("200 OK", "text/html; charset=utf-8", page("Signed in successfully", "You can close this tab and return to the terminal."))
    } else {
        ("200 OK", "text/html; charset=utf-8", page("Sign-in failed", "Please return to the terminal and try again."))
    };
    let mut answer = format!("HTTP/1.1 {status}\r\nContent-Type: {kind}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n", body.len());
    if method != "HEAD" {
        answer.push_str(&body);
    }
    let written = stream.write_all(answer.as_bytes()).and_then(|()| stream.flush());
    // The browser has the page before the command goes on, and perhaps ends.
    if written.is_ok() {
        let _ = stream.shutdown(std::net::Shutdown::Write);
        let _ = stream.set_read_timeout(Some(Duration::from_millis(500)));
        while matches!(stream.read(&mut buffer), Ok(read) if read > 0) {}
    }
    (path == "/" && redirect.ends()).then_some(redirect)
}

/// Opens the address in the browser, if there is a program that does. As in
/// the TypeScript, nothing is said when there is none: the address is printed.
/// (On Windows it starts `start`, which is no program but a word of cmd.exe's,
/// so no browser opens there; nor does it here.)
pub fn open_browser(address: &str) {
    use std::process::{Command, Stdio};
    let program = if cfg!(target_os = "macos") {
        "open"
    } else if cfg!(windows) {
        "start"
    } else {
        "xdg-open"
    };
    let mut command = Command::new(program);
    command.arg(address).stdin(Stdio::null()).stdout(Stdio::null()).stderr(Stdio::null());
    // `detached`: Ctrl-C here does not reach the browser.
    #[cfg(unix)]
    // SAFETY: setsid may be called between fork and exec.
    unsafe {
        std::os::unix::process::CommandExt::pre_exec(&mut command, || {
            libc::setsid();
            Ok(())
        });
    }
    if let Ok(mut child) = command.spawn() {
        std::thread::spawn(move || child.wait());
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn redirects_as_parse_redirect_input_reads_them() {
        let is = |input: &str, code: Option<&str>, state: Option<&str>, error: Option<&str>| {
            let own = |text: Option<&str>| text.map(str::to_string);
            assert_eq!(parse(input), Redirect { code: own(code), state: own(state), error: own(error) }, "{input}");
        };
        is("http://localhost:1/?code=a&state=b", Some("a"), Some("b"), None);
        is(" code=a%2Bb+c&state=b#code=x\n", Some("a+b c"), Some("b"), None);
        is("?state=b&code=a&code=c", Some("a"), Some("b"), None);
        is("??code=a", Some("a"), None, None);
        is("?code=%zz%4", Some("%zz%4"), None, None);
        is("?code=%E3%81%82%FF", Some("\u{3042}\u{fffd}"), None, None);
        is("?code=&state=b", None, Some("b"), None);
        is("?xcode=a&state=b", None, Some("b"), None);
        is("?error=no&error_description=not+now&code=a&state=b", None, Some("b"), Some("no: not now"));
        is("?error=no", None, None, Some("no:"));
        is("?error=&code=a", Some("a"), None, None);
        is("hello", None, None, None);
        is("?state=b", None, None, None);
        is("", None, None, None);
    }
}
