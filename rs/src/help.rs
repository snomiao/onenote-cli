//! What yargs prints for src/index.ts: the help of every command and its
//! sentences about a wrong command line, in every language yargs has
//! (rs/src/help/, written by rs/help.gen.mjs from the TypeScript's yargs).
//!
//! yargs writes for the width of the terminal, at most 80 columns; the texts
//! are the ones for 80, so a narrower terminal is left to it.

use std::sync::OnceLock;

use crate::args::Wrong;
use crate::HandBack;

const LINES: &str = include_str!("help/lines.txt");
const INDEX: &str = include_str!("help/index.txt");
const SAYS: &str = include_str!("help/says.txt");

/// The languages, by the names of yargs's files.
fn languages() -> &'static [&'static str] {
    static LANGUAGES: OnceLock<Vec<&str>> = OnceLock::new();
    LANGUAGES.get_or_init(|| {
        let mut all: Vec<&str> = INDEX.lines().filter_map(|line| line.split('\t').next()).collect();
        all.dedup();
        all
    })
}

/// The language yargs answers in, from the variables it reads
/// (`guessLocale`, and y18n's search for the file of that name).
pub fn language() -> Result<&'static str, HandBack> {
    // Set to anything, this stops yargs wrapping its lines.
    if std::env::var_os("YARGS_DISABLE_WRAP").is_some_and(|value| !value.is_empty()) {
        return Err(HandBack);
    }
    for name in ["LC_ALL", "LC_MESSAGES", "LANG", "LANGUAGE"] {
        match std::env::var(name) {
            Err(std::env::VarError::NotPresent) => {}
            Err(std::env::VarError::NotUnicode(_)) => return Err(HandBack),
            Ok(value) if value.is_empty() => {}
            Ok(value) => return language_of(&value),
        }
    }
    Ok("en")
}

fn language_of(value: &str) -> Result<&'static str, HandBack> {
    // .replace(/[.:].*/, "")
    let name = value.split(['.', ':']).next().unwrap_or("");
    // The name becomes part of a file's name: only plain ones are taken.
    if !name.bytes().all(|b| b.is_ascii_alphanumeric() || matches!(b, b'_' | b'-' | b'@')) {
        return Err(HandBack);
    }
    let file = |name: &str| -> Result<Option<&'static str>, HandBack> {
        match languages().iter().find(|language| language.eq_ignore_ascii_case(name)) {
            Some(language) if *language == name => Ok(Some(language)),
            // There, where the file system does not tell the cases apart.
            Some(_) => Err(HandBack),
            None => Ok(None),
        }
    };
    if let Some(language) = file(name)? {
        return Ok(language);
    }
    match name.split_once('_') {
        Some((language, _)) => Ok(file(language)?.unwrap_or("en")),
        None => Ok("en"),
    }
}

/// The help of a command (args.rs names them).
pub fn help(language: &str, command: &str) -> String {
    static LINE: OnceLock<Vec<&str>> = OnceLock::new();
    let lines = LINE.get_or_init(|| LINES.lines().collect());
    let numbers = INDEX
        .lines()
        .find_map(|line| line.strip_prefix(language)?.strip_prefix('\t')?.strip_prefix(command)?.strip_prefix('\t'))
        .unwrap_or_else(|| panic!("no help for {command} in {language}"));
    let mut out: Vec<&str> = Vec::new();
    for range in numbers.split(' ') {
        let (from, to) = range.split_once('-').unwrap_or((range, range));
        let (from, to): (usize, usize) = (from.parse().expect("a number"), to.parse().expect("a number"));
        out.extend(&lines[from..=to]);
    }
    out.join("\n")
}

fn sentence(language: &str, which: &str) -> String {
    let text = SAYS.lines().find_map(|line| line.strip_prefix(language)?.strip_prefix('\t')?.strip_prefix(which)?.strip_prefix('\t'));
    text.unwrap_or_else(|| panic!("no {which} in {language}")).replace("\\n", "\n")
}

/// The line `.fail()` in src/index.ts prints after the help.
pub fn wrong(language: &str, wrong: &Wrong) -> String {
    let names = |which: &str, names: Vec<String>| sentence(language, &format!("{which}-{}", names.len().min(2))).replace("{names}", &names.join(", "));
    let text = match wrong {
        Wrong::NotEnough { got, need } => sentence(language, if *got == 1 { "not-enough-1" } else { "not-enough-0" }).replace("{got}", &got.to_string()).replace("{need}", &need.to_string()),
        Wrong::Missing(missing) => names("missing", missing.iter().map(|name| name.to_string()).collect()),
        // An empty name, or one of blanks, is put in quotes.
        Wrong::Unknown(unknown) => names("unknown", unknown.iter().map(|name| if crate::json::js_trim(name).is_empty() { format!("\"{name}\"") } else { name.clone() }).collect()),
        Wrong::Choices(invalid) => {
            let quoted = |text: &str| crate::json::string(text).compact();
            // The first line, and one for each option.
            let text = sentence(language, "choices");
            let (first, each) = text.split_once('\n').expect("two lines");
            let mut out = first.to_string();
            for (name, given, choices) in invalid {
                let choices = choices.iter().map(|choice| quoted(choice)).collect::<Vec<_>>().join(", ");
                out.push('\n');
                // What was given goes in last: it could hold a placeholder.
                out.push_str(&each.replace("{name}", name).replace("{choices}", &choices).replace("{given}", &quoted(given)));
            }
            out
        }
        Wrong::Check(message) => return format!("\nError: {message}"),
    };
    format!("\n{text}")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn languages_as_y18n_finds_them() {
        for (value, found) in [
            ("C", "en"),
            ("C.UTF-8", "en"),
            ("POSIX", "en"),
            ("en_US.UTF-8", "en"),
            ("de_DE.UTF-8", "de"),
            ("de", "de"),
            ("de_DE@euro", "de"),
            ("de@euro", "en"),
            ("ja_JP.eucJP", "ja"),
            ("zh_CN.UTF-8", "zh_CN"),
            ("zh_TW", "zh_TW"),
            ("zh_HK", "en"),
            ("zh", "en"),
            ("pt_BR", "pt_BR"),
            ("pt_PT", "pt"),
            ("uk_UA", "uk_UA"),
            ("uk", "en"),
            ("nb_NO", "nb"),
            ("no_NO", "en"),
            ("fr:de", "fr"),
            ("xx_YY", "en"),
            ("sv_SE.UTF-8", "en"),
            (".UTF-8", "en"),
        ] {
            assert_eq!(language_of(value), Ok(found), "{value}");
        }
        for value in ["DE", "EN_us", "zh_cn", "a/b", "de DE", "\u{e9}"] {
            assert_eq!(language_of(value), Err(HandBack), "{value}");
        }
    }
}
