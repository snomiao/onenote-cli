//! Command lines, read as yargs 17 (yargs-parser 21) reads them for the
//! commands of src/index.ts: which command is meant and with what values,
//! whether help or the version is asked for, or what is wrong with it.
//!
//! yargs parses the whole line again at every level (`onenote`, `onenote
//! pages`, `onenote pages create`), each time knowing only that level's
//! options; an option it does not know takes the next word as its value. So
//! `onenote --json ls` has no command at all. `read` below does the same,
//! level by level, and stops where yargs stops.
//!
//! Taken are words, `--name`, `--name=value` and `-n`. Everything else is
//! `Line::Yargs`, for the JavaScript: `--no-x`, `-abc`, `-n5`, `-n=x`, `--`,
//! a lone `-`, anything that looks like a negative number or starts with a
//! dash and is no option, dots and capitals in an option's name, an option
//! given twice, `--json=true`.
//!
//! The test at the end of this file runs tens of thousands of command lines
//! through the TypeScript's own yargs (rs/parity/yargs.ts) and compares.

use std::collections::BTreeMap;

#[derive(Clone, Copy, PartialEq, Debug)]
enum Kind {
    Text,
    Flag,
    Number,
}

struct Opt {
    /// The name the program reads it by, then yargs's aliases for it.
    names: &'static [&'static str],
    kind: Kind,
    required: bool,
    choices: &'static [&'static str],
}

const fn text(names: &'static [&'static str]) -> Opt {
    Opt { names, kind: Kind::Text, required: false, choices: &[] }
}
const fn needed(names: &'static [&'static str]) -> Opt {
    Opt { names, kind: Kind::Text, required: true, choices: &[] }
}
const fn flag(names: &'static [&'static str]) -> Opt {
    Opt { names, kind: Kind::Flag, required: false, choices: &[] }
}
const fn number(names: &'static [&'static str]) -> Opt {
    Opt { names, kind: Kind::Number, required: false, choices: &[] }
}

pub struct Command {
    /// `notebooks list`: the command as help/index.txt and the match in
    /// commands.rs name it.
    pub id: &'static str,
    /// The words that name it at its level (`list`, `ls`).
    words: &'static [&'static str],
    /// Commands below it; then it does nothing by itself.
    below: &'static [Command],
    /// Its positional arguments, the required ones first.
    positionals: &'static [&'static str],
    required: usize,
    options: &'static [Opt],
}

const fn command(id: &'static str, words: &'static [&'static str], positionals: &'static [&'static str], required: usize, options: &'static [Opt]) -> Command {
    Command { id, words, below: &[], positionals, required, options }
}
const fn group(id: &'static str, words: &'static [&'static str], below: &'static [Command]) -> Command {
    Command { id, words, below, positionals: &[], required: 0, options: &[] }
}

const JSON: Opt = flag(&["json"]);
const LIMIT: Opt = number(&["limit"]);
const NOTEBOOK: Opt = text(&["notebook", "n", "notebook-id"]);
const MD: Opt = flag(&["md"]);
const SHA: Opt = text(&["sha"]);

/// `yargs(...)` in src/index.ts.
pub static ONENOTE: Command = group(
    "onenote",
    &[],
    &[
        command("ls", &["ls", "list"], &["path"], 0, &[]),
        group(
            "notebooks",
            &["notebooks"],
            &[
                command("notebooks list", &["list", "ls"], &[], 0, &[JSON, LIMIT]),
                command("notebooks get", &["get"], &["ref"], 1, &[]),
                command("notebooks create", &["create"], &["name"], 1, &[]),
                command("notebooks rename", &["rename"], &["ref", "name"], 2, &[]),
            ],
        ),
        group(
            "sections",
            &["sections"],
            &[
                command("sections list", &["list", "ls"], &["ref"], 0, &[NOTEBOOK, JSON, LIMIT]),
                command("sections get", &["get"], &["ref"], 1, &[]),
                command("sections create", &["create"], &[], 0, &[needed(&["notebook", "n", "notebook-id"]), needed(&["name"])]),
                command("sections rename", &["rename"], &["ref", "name"], 2, &[]),
            ],
        ),
        group("section-groups", &["section-groups"], &[command("section-groups list", &["list", "ls"], &["ref"], 0, &[NOTEBOOK, JSON, LIMIT])]),
        group(
            "pages",
            &["pages"],
            &[
                command("pages list", &["list", "ls"], &["ref"], 0, &[text(&["section", "s", "section-id"]), JSON, LIMIT]),
                command("pages get", &["get"], &["ref"], 1, &[]),
                command("pages content", &["content"], &["ref"], 1, &[]),
                command("pages create", &["create"], &[], 0, &[needed(&["section", "s", "section-id"]), needed(&["title", "t"]), text(&["body", "b"]), MD]),
                command("pages delete", &["delete"], &["ref"], 1, &[SHA]),
                command("pages rename", &["rename"], &["ref", "title"], 2, &[]),
                command("pages append", &["append"], &["ref"], 1, &[needed(&["content", "c"]), MD]),
                command(
                    "pages update",
                    &["update"],
                    &["ref"],
                    1,
                    &[
                        needed(&["target", "t"]),
                        Opt { names: &["action", "a"], kind: Kind::Text, required: true, choices: &["append", "insert", "prepend", "replace"] },
                        Opt { names: &["position", "p"], kind: Kind::Text, required: false, choices: &["before", "after"] },
                        needed(&["content", "c"]),
                        MD,
                        SHA,
                    ],
                ),
            ],
        ),
        command("rm", &["rm", "delete"], &["ref"], 1, &[SHA]),
        command("cp", &["cp"], &["src", "dst"], 2, &[]),
        command("rename", &["rename"], &["ref", "name"], 2, &[]),
        command("open", &["open"], &["ref"], 1, &[]),
        command("read", &["read"], &["url"], 1, &[flag(&["html"])]),
        command("export", &["export"], &["ref", "output"], 2, &[text(&["assets-dir"]), Opt { names: &["format"], kind: Kind::Text, required: false, choices: &["md", "html"] }]),
        command("sync", &["sync"], &[], 0, &[text(&["account", "a"]), text(&["notebook", "n"]), text(&["section", "s"])]),
        command("reindex", &["reindex"], &[], 0, &[]),
        command(
            "search",
            &["search"],
            &["query"],
            1,
            &[
                flag(&["online", "o"]),
                text(&["notebook", "n"]),
                text(&["section", "s"]),
                number(&["limit", "l"]),
                number(&["offset", "p"]),
                text(&["account", "a"]),
                flag(&["group", "g"]),
                flag(&["compact", "c"]),
                number(&["max-lines", "m"]),
                text(&["since"]),
            ],
        ),
        command("init", &["init"], &[], 0, &[]),
        group(
            "auth",
            &["auth"],
            &[
                command("auth login", &["login"], &[], 0, &[]),
                command("auth logout", &["logout"], &["email"], 0, &[flag(&["all"])]),
                command("auth list", &["list", "ls"], &[], 0, &[]),
                command("auth whoami", &["whoami"], &[], 0, &[]),
                command("auth setup", &["setup"], &[], 0, &[]),
            ],
        ),
        command("upgrade", &["upgrade"], &[], 0, &[flag(&["check"]), text(&["to"])]),
    ],
);

/// What yargs finds wrong with a command line; the words are the language's
/// (help.rs).
#[derive(Clone, Debug, PartialEq)]
pub enum Wrong {
    NotEnough { got: usize, need: usize },
    Missing(Vec<&'static str>),
    Unknown(Vec<String>),
    /// An option's value that is none of its choices.
    Choices(Vec<(&'static str, String, &'static [&'static str])>),
    /// Thrown by the command's own `.check()`: printed after `Error:`.
    Check(&'static str),
}

#[derive(Clone, Debug, PartialEq)]
pub enum Value {
    Text(String),
    Flag(bool),
    /// A number as it was typed: decimal digits.
    Number(usize),
}

/// A command and the values given to it, by the names the program reads.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Values(BTreeMap<&'static str, Value>);

impl Values {
    pub fn text(&self, name: &str) -> Option<&str> {
        match self.0.get(name) {
            Some(Value::Text(text)) => Some(text),
            _ => None,
        }
    }
    pub fn flag(&self, name: &str) -> bool {
        matches!(self.0.get(name), Some(Value::Flag(true)))
    }
    pub fn number(&self, name: &str) -> Option<usize> {
        match self.0.get(name) {
            Some(Value::Number(number)) => Some(*number),
            _ => None,
        }
    }
}

#[derive(Clone, Debug, PartialEq)]
pub enum Line {
    Run(&'static str, Values),
    /// The help of a command, asked for.
    Help(&'static str),
    Version,
    /// The help of a command, and what is wrong.
    Wrong(&'static str, Wrong),
    /// Not read here.
    Yargs,
}

/// One word of the command line that is taken here.
enum Word<'a> {
    Plain(&'a str),
    Option { name: &'a str, attached: Option<&'a str> },
}

fn word(arg: &str) -> Option<Word<'_>> {
    if !arg.starts_with('-') {
        return Some(Word::Plain(arg));
    }
    let (name, attached) = match arg.strip_prefix("--") {
        Some(long) => match long.split_once('=') {
            Some((name, value)) => (name, Some(value)),
            None => (long, None),
        },
        None => (&arg[1..], None),
    };
    let long = arg.starts_with("--");
    let plain = name.bytes().next().is_some_and(|b| b.is_ascii_lowercase()) && name.bytes().all(|b| b.is_ascii_lowercase() || b == b'-');
    // `constructor` is found in every JavaScript object.
    (plain && long == (name.len() > 1) && !name.starts_with("no-") && !name.ends_with('-') && !name.contains("--") && name != "constructor").then_some(Word::Option { name, attached })
}

/// One reading of the whole line, with the options one level knows.
struct Read<'a> {
    words: Vec<&'a str>,
    /// Options it knows, by their first name.
    known: BTreeMap<&'static str, Value>,
    unknown: Vec<String>,
    help: bool,
    version: bool,
}

fn read_level<'a>(args: &'a [String], options: &'static [Opt]) -> Option<Read<'a>> {
    let mut out = Read { words: Vec::new(), known: BTreeMap::new(), unknown: Vec::new(), help: false, version: false };
    let mut at = 0;
    while at < args.len() {
        let read = word(&args[at])?;
        at += 1;
        let (name, attached) = match read {
            Word::Plain(text) => {
                out.words.push(text);
                continue;
            }
            Word::Option { name, attached } => (name, attached),
        };
        let next = args.get(at).map(String::as_str);
        let truth = next.filter(|next| matches!(*next, "true" | "false"));
        if matches!(name, "help" | "h" | "version" | "v") {
            // Twice, or with a value, is left to yargs.
            let set = if matches!(name, "help" | "h") { &mut out.help } else { &mut out.version };
            if *set || attached.is_some() || truth.is_some() {
                return None;
            }
            *set = true;
            continue;
        }
        let Some(option) = options.iter().find(|option| option.names.contains(&name)) else {
            if attached.is_none() && next.is_some_and(|next| !next.starts_with('-')) {
                at += 1;
            }
            if !out.unknown.iter().any(|known| known == name) {
                out.unknown.push(name.to_string());
                // `--foo-bar` is fooBar as well, and yargs names both.
                if name.contains('-') {
                    out.unknown.push(camel_case(name));
                }
            }
            continue;
        };
        let value = match option.kind {
            Kind::Flag => {
                if attached.is_some() {
                    return None;
                }
                if truth.is_some() {
                    at += 1;
                }
                Value::Flag(truth != Some("false"))
            }
            Kind::Text => Value::Text(match (attached, next) {
                // `--name=value` loses a pair of quotes around the value.
                (Some(value), _) => unquoted(value).to_string(),
                (None, Some(next)) if !next.starts_with('-') => {
                    at += 1;
                    next.to_string()
                }
                (None, _) => String::new(),
            }),
            Kind::Number => {
                let digits = attached.or_else(|| {
                    at += 1;
                    next
                })?;
                if digits.is_empty() || digits.len() > 9 || !digits.bytes().all(|b| b.is_ascii_digit()) || (digits.len() > 1 && digits.starts_with('0')) {
                    return None;
                }
                Value::Number(digits.parse().ok()?)
            }
        };
        if out.known.insert(option.names[0], value).is_some() {
            return None;
        }
    }
    // `help` as the last word asks for help, too.
    if out.words.last() == Some(&"help") {
        out.words.pop();
        out.help = true;
    }
    Some(out)
}

/// yargs-parser's `stripQuotes`: a single quote sign stays.
fn unquoted(value: &str) -> &str {
    let within = |quote: char| value.strip_prefix(quote)?.strip_suffix(quote);
    within('"').or_else(|| within('\'')).unwrap_or(value)
}

/// yargs-parser's `camelCase`, for a name of small letters and single dashes.
fn camel_case(name: &str) -> String {
    let mut parts = name.split('-');
    let mut out = parts.next().unwrap_or("").to_string();
    for part in parts {
        let (first, rest) = part.split_at(1);
        out.push_str(&first.to_ascii_uppercase());
        out.push_str(rest);
    }
    out
}

/// `yargs(args)…parse()`
pub fn read(args: &[String]) -> Line {
    walk(args, &ONENOTE, 0).unwrap_or(Line::Yargs)
}

fn walk(args: &[String], command: &'static Command, depth: usize) -> Option<Line> {
    let level = read_level(args, command.options)?;
    if let Some(word) = level.words.get(depth) {
        if let Some(below) = command.below.iter().find(|below| below.words.contains(word)) {
            return walk(args, below, depth + 1);
        }
    }
    if level.help {
        return Some(Line::Help(command.id));
    }
    if level.version {
        return Some(Line::Version);
    }
    let wrong = |wrong: Wrong| Some(Line::Wrong(command.id, wrong));
    let words = &level.words[depth.min(level.words.len())..];
    let need = if command.below.is_empty() { command.required } else { 1 };
    if words.len() < need {
        return wrong(Wrong::NotEnough { got: words.len(), need });
    }
    let mut values = level.known;
    // `--ref x` beside a positional `ref`: yargs makes a list of them.
    if level.unknown.iter().any(|name| command.positionals.contains(&name.as_str())) {
        return None;
    }
    for (name, word) in command.positionals.iter().zip(words) {
        values.insert(name, Value::Text(word.to_string()));
    }
    let missing: Vec<&str> = command.options.iter().filter(|option| option.required && !values.contains_key(option.names[0])).map(|option| option.names[0]).collect();
    if !missing.is_empty() {
        return wrong(Wrong::Missing(missing));
    }
    let known_below = |word: &&&str| !command.below.iter().any(|below| below.words.contains(*word));
    let unknown: Vec<String> = level.unknown.iter().cloned().chain(words.iter().skip(command.positionals.len()).filter(known_below).map(|word| word.to_string())).collect();
    if !unknown.is_empty() {
        return wrong(Wrong::Unknown(unknown));
    }
    if !command.below.is_empty() {
        // Every word names a command, but none stands where one is looked for.
        return None;
    }
    let chosen = |option: &'static Opt| match values.get(option.names[0]) {
        Some(Value::Text(value)) if !option.choices.is_empty() && !option.choices.contains(&value.as_str()) => Some((option.names[0], value.clone(), option.choices)),
        _ => None,
    };
    let invalid: Vec<_> = command.options.iter().filter_map(chosen).collect();
    match invalid.len() {
        0 => {}
        1 => return wrong(Wrong::Choices(invalid)),
        // In the order they were given.
        _ => return None,
    }
    let values = Values(values);
    if command.id == "pages update" {
        let insert = values.text("action") == Some("insert");
        let position = values.text("position").is_some_and(|position| !position.is_empty());
        if insert && !position {
            return wrong(Wrong::Check("--position is required when --action=insert."));
        }
        if !insert && position {
            return wrong(Wrong::Check("--position can only be used when --action=insert."));
        }
        if values.flag("md") && values.text("target") == Some("title") {
            return wrong(Wrong::Check("--md cannot be used with --target=title (titles are plain text)."));
        }
    }
    Some(Line::Run(command.id, values))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::json::{self, Json};

    fn find(id: &str) -> &'static Command {
        fn below(command: &'static Command, id: &str) -> Option<&'static Command> {
            if command.id == id {
                return Some(command);
            }
            command.below.iter().find_map(|command| below(command, id))
        }
        below(&ONENOTE, id).unwrap()
    }

    /// The words that led to a command, as its first names.
    fn id_of(words: &[String]) -> &'static str {
        let mut at = &ONENOTE;
        for word in words {
            at = at.below.iter().find(|below| below.words.contains(&word.as_str())).unwrap();
        }
        at.id
    }

    fn strings(list: &Json) -> Vec<String> {
        let Json::Arr(items) = list else { panic!("{list:?}") };
        items.iter().map(|item| item.as_str().unwrap().to_string()).collect()
    }

    /// Whether `line` is what yargs made of the command line.
    fn same(line: &Line, outcome: &Json) -> bool {
        let Json::Arr(outcome) = outcome else { panic!("{outcome:?}") };
        let help = |id: &str| Json::Str(crate::help::help("en", id));
        match (line, outcome[0].as_str().unwrap()) {
            (Line::Version, "version") => true,
            (Line::Help(id), "help") => outcome[1] == help(id),
            (Line::Wrong(id, wrong), "fail") => outcome[1] == help(id) && outcome[2] == Json::Str(crate::help::wrong("en", wrong)),
            (Line::Run(id, values), "run") => {
                // The options under all of their names, as yargs fills them in.
                let command = find(id);
                let mut expected = BTreeMap::new();
                for (name, value) in &values.0 {
                    let value = match value {
                        Value::Text(text) => Json::Str(text.clone()),
                        Value::Flag(flag) => Json::Bool(*flag),
                        Value::Number(number) => Json::Num(*number as f64),
                    };
                    let names = command.options.iter().find(|option| option.names[0] == *name).map_or(vec![*name], |option| option.names.to_vec());
                    for name in names.into_iter().filter(|name| name.len() > 1) {
                        expected.insert(name.to_string(), value.clone());
                    }
                }
                if *id == "search" {
                    // Its options have defaults.
                    for (name, value) in [("limit", 100.0), ("offset", 0.0), ("max-lines", 5.0)] {
                        expected.entry(name.to_string()).or_insert(Json::Num(value));
                    }
                }
                let Json::Obj(given) = &outcome[2] else { panic!() };
                let given: BTreeMap<String, Json> = given.entries().map(|(name, value)| (name, value.clone())).collect();
                id_of(&strings(&outcome[1])) == *id && given == expected
            }
            _ => false,
        }
    }

    #[test]
    fn command_lines_are_read_as_yargs_reads_them() {
        let file = std::env::temp_dir().join(format!("onenote-cli-yargs-{}.txt", std::process::id()));
        let script = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("parity").join("yargs.ts");
        let [count, seed] = [("ONENOTE_FUZZ", "20000"), ("ONENOTE_FUZZ_SEED", "1")].map(|(name, value)| std::env::var(name).unwrap_or(value.into()));
        let status = std::process::Command::new("bun").arg(&script).arg("fuzz").arg(&file).args([&count, &seed]).status().expect("bun, to run yargs");
        assert!(status.success(), "{status}");
        let lines = std::fs::read_to_string(&file).unwrap();
        let _ = std::fs::remove_file(&file);
        let (mut taken, mut left, mut different) = (BTreeMap::new(), 0, Vec::new());
        for line in lines.lines() {
            let (args, outcome) = line.split_once('\t').unwrap();
            let read = read(&strings(&json::parse(args).unwrap()));
            if read == Line::Yargs {
                left += 1;
            } else if same(&read, &json::parse(outcome).unwrap()) {
                let kind = match read {
                    Line::Run(..) => "run",
                    Line::Help(_) => "help",
                    Line::Wrong(..) => "wrong",
                    _ => "version",
                };
                *taken.entry(kind).or_insert(0) += 1;
            } else {
                different.push(format!("{args}\n  here  {read:?}\n  yargs {outcome}"));
            }
        }
        println!("command lines: {taken:?} read as yargs reads them, {left} left to it");
        assert!(different.is_empty(), "{} command lines are read differently:\n{}", different.len(), different[..different.len().min(20)].join("\n"));
        for kind in ["run", "help", "wrong", "version"] {
            assert!(taken.get(kind).is_some_and(|n| *n > 50), "too few: {taken:?}");
        }
    }
}
