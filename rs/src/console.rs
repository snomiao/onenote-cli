//! `console.log` and `console.error` as bun writes them, and what the
//! commands print with them.
//!
//! bun colours what `console.error` writes to a terminal red. Which stream
//! has to be the terminal changed between its versions (1.4.0 looked at
//! stdout, 1.4.5 and 1.5.0 look at the stream itself), and FORCE_COLOR and
//! NO_COLOR have a say, so an error text is written here only where they all
//! agree; elsewhere it is left to the JavaScript.

use std::io::{IsTerminal, Write};

use crate::json::{self, Json};
use crate::HandBack;

/// How `console.error` looks here.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Errors {
    Plain,
    Red,
}

/// `Err` where the versions of bun differ or a variable decides.
pub fn errors() -> Result<Errors, HandBack> {
    let set = |name: &str| std::env::var_os(name).is_some();
    if set("FORCE_COLOR") {
        return Err(HandBack);
    }
    match (std::io::stdout().is_terminal(), std::io::stderr().is_terminal()) {
        (false, false) => Ok(Errors::Plain),
        // A Windows console was never compared.
        _ if cfg!(windows) || set("NO_COLOR") => Err(HandBack),
        (true, true) => Ok(Errors::Red),
        _ => Err(HandBack),
    }
}

/// What `console.error(text)` writes.
pub fn error_text(errors: Errors, text: &str) -> String {
    match errors {
        Errors::Plain => format!("{text}\n"),
        Errors::Red => format!("\x1b[0m\x1b[31m{text}\x1b[0m\n"),
    }
}

/// Whether yargs wraps its help at 80 columns, as the texts in help/ are: no
/// terminal, one that says nothing of its width, or one that is wide enough.
#[cfg(unix)]
pub fn wide() -> bool {
    !std::io::stdout().is_terminal() || size().is_some_and(|columns| columns == 0 || columns >= 80)
}

/// The width the terminal says it has: 0 when it does not know.
#[cfg(unix)]
fn size() -> Option<u16> {
    let mut size = libc::winsize { ws_row: 0, ws_col: 0, ws_xpixel: 0, ws_ypixel: 0 };
    // SAFETY: TIOCGWINSZ writes one winsize to the address given.
    let read = unsafe { libc::ioctl(libc::STDOUT_FILENO, libc::TIOCGWINSZ, &mut size) };
    (read == 0).then_some(size.ws_col)
}

/// `process.stdout.columns`
#[cfg(unix)]
#[cfg_attr(not(any(target_os = "linux", target_os = "macos")), allow(dead_code))]
pub fn columns() -> Option<usize> {
    size().filter(|columns| *columns > 0).map(usize::from)
}

#[cfg(not(unix))]
pub fn wide() -> bool {
    !std::io::stdout().is_terminal()
}

/// What a command prints, in order. Kept back until the command is through,
/// so that it can still be handed to the JavaScript; `live` prints what
/// there is and then everything as it comes, for a command that has made a
/// change and cannot be handed back any more.
pub struct Console {
    errors: Option<Errors>,
    /// `process.stdout.isTTY`
    pub terminal: bool,
    parts: Vec<(bool, String)>,
    live: bool,
}

impl Console {
    pub fn new(terminal: bool, errors: Option<Errors>) -> Console {
        Console { errors, terminal, parts: Vec::new(), live: false }
    }

    /// `console.log(text)`
    pub fn log(&mut self, text: &str) {
        self.write(false, format!("{text}\n"));
    }

    /// Text for stdout, as it is.
    pub fn out(&mut self, text: String) {
        self.write(false, text);
    }

    /// `console.log(label, value)`: text as it is, other values as bun shows
    /// them. A list or an object, which Graph never sends for these, is
    /// written as JSON: this is printed after a change, so it cannot be left
    /// to the JavaScript.
    pub fn log_value(&mut self, label: &str, value: Option<&Json>) {
        let paint = |color: &str, text: String| if self.terminal { format!("\x1b[0m\x1b[{color}m{text}\x1b[0m") } else { text };
        let shown = match value {
            Some(Json::Num(n)) if *n == 0.0 && n.is_sign_negative() => paint("33", "-0".into()),
            None => paint("2", "undefined".into()),
            Some(Json::Str(text)) => text.clone(),
            Some(value @ (Json::Null | Json::Bool(_) | Json::Num(_))) => paint("33", value.to_text()),
            Some(value) => value.compact(),
        };
        self.log(&format!("{label} {shown}"));
    }

    /// `console.error(text)`
    pub fn error(&mut self, text: &str) -> Result<(), HandBack> {
        let text = error_text(self.errors.ok_or(HandBack)?, text);
        self.write(true, text);
        Ok(())
    }

    fn style(&self, code: &str, text: &str) -> String {
        if self.terminal {
            format!("\x1b[{code}m{text}\x1b[0m")
        } else {
            text.to_string()
        }
    }
    pub fn dim(&self, text: &str) -> String {
        self.style("2", text)
    }
    pub fn green(&self, text: &str) -> String {
        self.style("32", text)
    }
    pub fn yellow(&self, text: &str) -> String {
        self.style("33", text)
    }

    /// The title of something read, and the line under it.
    pub fn heading(&mut self, title: &str, breadcrumb: Option<&str>) {
        let bold = self.style("1", &self.style("36", title));
        self.log(&bold);
        if let Some(breadcrumb) = breadcrumb {
            self.log(&self.dim(breadcrumb));
        }
        self.log(&self.dim(&"\u{2500}".repeat((json::js_len(title) + 10).min(60))));
    }

    fn write(&mut self, error: bool, text: String) {
        self.parts.push((error, text));
        if self.live {
            self.flush();
        }
    }

    pub fn live(&mut self) {
        self.live = true;
        self.flush();
    }

    /// Prints what is waiting. A reader that has gone away (`| head`) is not
    /// an error.
    pub fn flush(&mut self) {
        for (error, text) in self.parts.drain(..) {
            if error {
                let mut stream = std::io::stderr().lock();
                let _ = stream.write_all(text.as_bytes()).and_then(|()| stream.flush());
            } else {
                let mut stream = std::io::stdout().lock();
                let _ = stream.write_all(text.as_bytes()).and_then(|()| stream.flush());
            }
        }
    }
}
