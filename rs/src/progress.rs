//! What a sync shows while it works: src/sync-ui.tsx, and the lines
//! `syncCache` in src/cache.ts prints where a search starts it.
//!
//! Off a terminal the lines are the TypeScript's to the letter. On one it
//! draws a frame with ink and draws it anew at every event; here the frame
//! has the same lines, and only the escape sequences between two of them are
//! this file's own. The cursor stays visible: a sync that is stopped with
//! Ctrl-C has nothing to put right.

use std::io::Write;
use std::time::Instant;

pub enum Event<'a> {
    Account { email: &'a str, index: usize, total: usize },
    Total { total: usize, notebooks: usize },
    Section { index: usize, notebook: &'a str, section: &'a str, size: Option<&'a str> },
    Retag { index: usize, notebook: &'a str, section: &'a str },
    Tags { count: usize },
    Hint { text: &'a str },
    Done { notebook: &'a str, section: &'a str, pages: usize, status: Status },
    Complete { downloaded: usize, retagged: usize, skipped: usize },
}

#[derive(Clone, Copy, PartialEq)]
pub enum Status {
    Ok,
    Failed,
    Skipped,
}

pub enum Progress {
    /// `onenote sync`, not on a terminal.
    Plain { start: Instant, total: usize, done: usize },
    /// `onenote sync` on a terminal.
    Screen(Box<Screen>),
    /// The sync of a first search: what `syncCache` logs.
    Log,
}

impl Progress {
    pub fn new(terminal: bool) -> Progress {
        if terminal {
            let mut screen = Screen::new();
            screen.draw();
            Progress::Screen(Box::new(screen))
        } else {
            Progress::Plain { start: Instant::now(), total: 0, done: 0 }
        }
    }

    /// `log(text)`: nothing in `onenote sync`.
    pub fn log(&mut self, text: &str) {
        if let Progress::Log = self {
            put(&format!("{text}\n"));
        }
    }

    pub fn emit(&mut self, event: Event) {
        match self {
            Progress::Log => {}
            Progress::Plain { start, total, done } => plain(&event, start, total, done),
            Progress::Screen(screen) => {
                screen.take(&event);
                screen.draw();
            }
        }
    }
}

/// A reader that has gone away (`| head`) is not an error.
fn put(text: &str) {
    let mut stdout = std::io::stdout().lock();
    let _ = stdout.write_all(text.as_bytes()).and_then(|()| stdout.flush());
}

/// `fmtTime(ms)`
fn time(ms: f64) -> String {
    let seconds = crate::json::js_round(ms / 1000.0);
    if seconds < 60.0 {
        format!("{seconds}s")
    } else {
        format!("{}m{}s", (seconds / 60.0).floor(), seconds % 60.0)
    }
}

/// `Date.now() - start`
fn since(start: &Instant) -> f64 {
    start.elapsed().as_millis() as f64
}

/// `Math.round(ratio * 100)`
fn percent(done: usize, total: usize) -> f64 {
    crate::json::js_round(done as f64 / total as f64 * 100.0)
}

fn plain(event: &Event, start: &mut Instant, all: &mut usize, finished: &mut usize) {
    match event {
        Event::Account { email, index, total } => {
            (*start, *finished, *all) = (Instant::now(), 0, 0);
            put(&format!("\n=== [{index}/{total}] {email} ===\n"));
        }
        Event::Total { total, notebooks } => {
            *all = *total;
            put(&format!("{total} sections across {notebooks} notebooks\n"));
        }
        Event::Section { index, notebook, section, size } => {
            let size = size.map(|size| format!(" ({size})")).unwrap_or_default();
            put(&format!("  [{index}] {notebook}/{section}{size}\n"));
        }
        Event::Retag { index, notebook, section } => put(&format!("  [{index}] {notebook}/{section} (retag only)\n")),
        Event::Tags { .. } => {}
        Event::Hint { text } => put(&format!("  tip: {text}\n")),
        Event::Done { section, pages, status, .. } => {
            *finished += 1;
            match status {
                Status::Ok => put(&format!("    [ok] {section} ({pages} pages)\n")),
                Status::Failed => put(&format!("    [failed] {section}\n")),
                Status::Skipped => {}
            }
            if *all > 0 {
                let elapsed = since(start);
                let speed = *finished as f64 / (elapsed / 1000.0);
                let remaining = all.saturating_sub(*finished) as f64;
                let eta = if speed > 0.0 && remaining > 0.0 { remaining / speed } else { 0.0 };
                let eta = if eta > 0.0 { format!("  ETA: {}", time(eta * 1000.0)) } else { String::new() };
                put(&format!("  [{finished}/{all}] {}%  elapsed: {}{eta}\n", percent(*finished, *all), time(elapsed)));
            }
        }
        Event::Complete { downloaded, retagged, skipped } => put(&format!("Sync complete. {downloaded} downloaded, {retagged} retagged, {skipped} up-to-date.\n")),
    }
}

const BAR_WIDTH: usize = 24;

/// A piece of a line, with the codes of its colours.
type Span = (&'static str, String);

struct Current {
    notebook: String,
    section: String,
    size: Option<String>,
    retag: bool,
}

/// The state of `SyncUI`, and how much of it is on the screen.
pub struct Screen {
    start: Instant,
    total: usize,
    done: usize,
    account: Option<(String, usize, usize)>,
    current: Option<Current>,
    log: Vec<String>,
    complete: Option<(usize, usize, usize)>,
    /// How many rows the last frame took.
    rows: usize,
    colours: bool,
    /// Whether a frame can be drawn over: as with ink, not in CI, where only
    /// the last one is printed.
    redraws: bool,
}

/// `isInCi`, by which ink decides.
fn in_ci() -> bool {
    let set = |name: &str| std::env::var_os(name).is_some_and(|value| value != "0" && value != "false");
    set("CI") || set("CONTINUOUS_INTEGRATION")
}

impl Screen {
    fn new() -> Screen {
        let set = |name: &str| std::env::var_os(name).is_some();
        let dumb = std::env::var_os("TERM").is_none_or(|term| term == "dumb");
        Screen { start: Instant::now(), total: 0, done: 0, account: None, current: None, log: Vec::new(), complete: None, rows: 0, colours: !set("NO_COLOR") && !dumb, redraws: !in_ci() && !dumb }
    }

    fn note(&mut self, line: String) {
        self.log.push(line);
        let extra = self.log.len().saturating_sub(6);
        self.log.drain(..extra);
    }

    fn take(&mut self, event: &Event) {
        match event {
            Event::Account { email, index, total } => {
                self.account = Some((email.to_string(), *index, *total));
                (self.total, self.done) = (0, 0);
            }
            Event::Total { total, .. } => self.total = *total,
            Event::Section { notebook, section, size, .. } => self.current = Some(Current { notebook: notebook.to_string(), section: section.to_string(), size: size.map(str::to_string), retag: false }),
            Event::Retag { notebook, section, .. } => self.current = Some(Current { notebook: notebook.to_string(), section: section.to_string(), size: None, retag: true }),
            Event::Tags { count } => {
                if self.log.last().is_some_and(|last| last.starts_with("  tags: ")) {
                    self.log.pop();
                }
                self.note(format!("  tags: {count} pages tagged"));
            }
            Event::Done { notebook, section, pages, status } => {
                let icon = match status {
                    Status::Ok => "\u{2713}",
                    Status::Failed => "\u{2717}",
                    Status::Skipped => "\u{2013}",
                };
                self.note(format!("{icon} {notebook}/{section} ({pages} pages)"));
                self.done += 1;
                self.current = None;
            }
            Event::Hint { text } => self.note(format!("\u{1f4a1} {text}")),
            Event::Complete { downloaded, retagged, skipped } => self.complete = Some((*downloaded, *retagged, *skipped)),
        }
    }

    /// The lines of the frame.
    fn frame(&self, elapsed: f64) -> Vec<Vec<Span>> {
        const GRAY: &str = "90";
        let ratio = if self.total > 0 { self.done as f64 / self.total as f64 } else { 0.0 };
        let speed = if self.done > 0 { self.done as f64 / (elapsed / 1000.0) } else { 0.0 };
        let eta = if speed > 0.0 && self.complete.is_none() { (self.total as f64 - self.done as f64) / speed } else { 0.0 };
        let mut lines: Vec<Vec<Span>> = vec![vec![]];
        if let Some((email, index, total)) = &self.account {
            lines.push(vec![("1;35", format!("Account [{index}/{total}]: ")), ("", email.clone())]);
        }
        let filled = (crate::json::js_round(ratio * BAR_WIDTH as f64) as usize).min(BAR_WIDTH);
        lines.push(vec![
            ("1;36", "Syncing OneNote  ".into()),
            ("32", "\u{2588}".repeat(filled) + &"\u{2591}".repeat(BAR_WIDTH - filled)),
            ("", "  ".into()),
            ("1", format!("{}/{}", self.done, self.total)),
            (GRAY, format!("  {}%", crate::json::js_round(ratio * 100.0))),
        ]);
        lines.push(vec![]);
        if let Some(current) = &self.current {
            let mut line = vec![("33", "  \u{27f3} ".into()), ("", format!("{}/", current.notebook)), ("1", current.section.clone())];
            line.extend(current.size.as_ref().map(|size| (GRAY, format!("  {size}"))));
            line.extend(current.retag.then(|| ("34", "  (retag)".into())));
            lines.push(line);
        }
        let mut line = vec![
            (GRAY, "  speed: ".into()),
            ("", if speed > 0.0 { format!("{speed:.1} sec/s") } else { "\u{2013}".into() }),
            (GRAY, "  elapsed: ".into()),
            ("", time(elapsed)),
        ];
        if eta > 0.0 {
            line.extend([(GRAY, "  ETA: ".into()), ("33", time(eta * 1000.0))]);
        }
        lines.push(line);
        lines.push(vec![]);
        for line in &self.log {
            let colour = match line.chars().next() {
                Some('\u{2717}') => "31",
                Some('\u{2713}') => "32",
                Some('\u{1f4a1}') => "36",
                _ => GRAY,
            };
            lines.push(vec![(colour, format!("  {line}"))]);
        }
        if let Some((downloaded, retagged, skipped)) = self.complete {
            lines.push(vec![]);
            lines.push(vec![("1;32", "\u{2713} Sync complete  ".into()), (GRAY, format!("{downloaded} downloaded  {retagged} retagged  {skipped} up-to-date  in {}", time(elapsed)))]);
        }
        lines
    }

    fn draw(&mut self) {
        if !self.redraws {
            return;
        }
        let (text, rows) = self.text(&self.frame(since(&self.start)));
        // To the start of the last frame, and everything from there on away.
        let back = if self.rows > 0 { format!("\x1b[{}A\r\x1b[J", self.rows) } else { String::new() };
        put(&(back + &text));
        self.rows = rows;
    }

    /// The lines as they are printed, and the rows they take. A line that is
    /// too long is broken here, so that the rows are known.
    fn text(&self, lines: &[Vec<Span>]) -> (String, usize) {
        let columns = crate::console::columns().unwrap_or(80).max(2);
        let (mut out, mut rows) = (String::new(), 0);
        for line in lines {
            let mut at = 0;
            for (colour, content) in line {
                let painted = self.colours && !colour.is_empty();
                if painted {
                    out.push_str(&format!("\x1b[{colour}m"));
                }
                for c in content.chars().map(|c| if c.is_control() { ' ' } else { c }) {
                    let width = width(c);
                    if at + width > columns {
                        out.push('\n');
                        (at, rows) = (0, rows + 1);
                    }
                    out.push(c);
                    at += width;
                }
                if painted {
                    out.push_str("\x1b[0m");
                }
            }
            out.push('\n');
            rows += 1;
        }
        (out, rows)
    }
}

/// The end of the sync, whichever way: in CI this is where the frame is
/// printed.
impl Drop for Screen {
    fn drop(&mut self) {
        if !self.redraws {
            put(&self.text(&self.frame(since(&self.start))).0);
        }
    }
}

/// How many columns a character takes on a terminal, as far as names of
/// notebooks go: two for East Asian letters and emoji, none for a mark that
/// is put on the letter before it.
fn width(c: char) -> usize {
    match c as u32 {
        0x300..=0x36f | 0x200b..=0x200f | 0xfe00..=0xfe0f | 0x20d0..=0x20ff => 0,
        0x1100..=0x115f | 0x2e80..=0x303e | 0x3041..=0xa4cf | 0xac00..=0xd7a3 | 0xf900..=0xfaff | 0xfe30..=0xfe6f | 0xff00..=0xff60 | 0xffe0..=0xffe6 | 0x1f300..=0x1f64f | 0x1f680..=0x1f6ff | 0x1f900..=0x1faff | 0x20000..=0x3fffd => 2,
        _ => 1,
    }
}

/// `prettyBytes(bytes, { binary: true })`
pub fn pretty_bytes(bytes: u64) -> String {
    const UNITS: [&str; 7] = ["B", "KiB", "MiB", "GiB", "TiB", "PiB", "EiB"];
    // `Math.floor(Math.log(n) / Math.log(1024))`
    let exponent = if bytes == 0 { 0 } else { (((bytes as f64).ln() / 1024f64.ln()).floor() as usize).min(UNITS.len() - 1) };
    let unit = 1u128 << (10 * exponent);
    let whole = bytes as u128 / unit;
    // Three digits in all, or the whole part: rounded half up, exactly.
    let decimals = 3usize.saturating_sub(whole.to_string().len()) as u32;
    let scale = 10u128.pow(decimals);
    let scaled = (2 * bytes as u128 * scale + unit) / (2 * unit);
    let mut text = format!("{}.{:0width$}", scaled / scale, scaled % scale, width = decimals as usize);
    while text.ends_with('0') {
        text.pop();
    }
    format!("{} {}", text.trim_end_matches('.'), UNITS[exponent])
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sizes_are_pretty_bytes() {
        for (bytes, text) in [(0, "0 B"), (1, "1 B"), (999, "999 B"), (1023, "1023 B"), (1024, "1 KiB"), (1536, "1.5 KiB"), (12_345, "12.1 KiB"), (1_047_552, "1023 KiB"), (1_048_575, "1024 KiB"), (1_048_576, "1 MiB"), (5_500_000, "5.25 MiB"), (1_073_741_824, "1 GiB")] {
            assert_eq!(pretty_bytes(bytes), text, "{bytes}");
        }
    }

    #[test]
    fn times_are_rounded() {
        assert_eq!([time(499.0), time(500.0), time(59_499.0), time(59_500.0), time(125_000.0)], ["0s", "1s", "59s", "1m0s", "2m5s"]);
    }

    #[test]
    fn a_long_line_is_broken_where_it_is_counted() {
        let mut screen = Screen::new();
        screen.colours = false;
        let columns = crate::console::columns().unwrap_or(80);
        let (text, rows) = screen.text(&[vec![("", "x".repeat(columns - 1)), ("1", "\u{65e5}\u{672c}".into())], vec![]]);
        assert_eq!((rows, text.lines().count()), (3, 3));
    }
}
