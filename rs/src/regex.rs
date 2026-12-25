//! JavaScript's regular expressions: `re!(r"<pattern>", "<flags>")` is the
//! TypeScript's `/<pattern>/<flags>`, compiled once.

use std::cell::RefCell;
use std::collections::HashMap;
use std::rc::Rc;

pub struct Regex(regress::Regex);

/// One match: the text of every group, `None` for one that took no part.
pub struct Match<'t> {
    pub start: usize,
    pub end: usize,
    pub groups: Vec<Option<&'t str>>,
}

impl<'t> Match<'t> {
    /// `match[n] ?? ""`
    pub fn group(&self, n: usize) -> &'t str {
        self.groups.get(n).copied().flatten().unwrap_or("")
    }
}

thread_local! {
    static COMPILED: RefCell<HashMap<(String, &'static str), Rc<Regex>>> = RefCell::new(HashMap::new());
}

/// `new RegExp(pattern, flags)`. `g` says nothing here: the methods do.
pub fn regex(pattern: &str, flags: &'static str) -> Rc<Regex> {
    COMPILED.with(|compiled| {
        let key = (pattern.to_string(), flags);
        if let Some(regex) = compiled.borrow().get(&key) {
            return regex.clone();
        }
        let plain: String = flags.chars().filter(|flag| *flag != 'g').collect();
        let regex = Rc::new(Regex(regress::Regex::with_flags(pattern, plain.as_str()).unwrap_or_else(|err| panic!("/{pattern}/{flags}: {err}"))));
        compiled.borrow_mut().insert(key, regex.clone());
        regex
    })
}

macro_rules! re {
    ($pattern:expr, $flags:expr) => {
        $crate::regex::regex($pattern, $flags)
    };
}
pub(crate) use re;

fn taken<'t>(text: &'t str, found: &regress::Match) -> Match<'t> {
    Match { start: found.start(), end: found.end(), groups: found.groups().map(|group| group.map(|range| &text[range])).collect() }
}

impl Regex {
    /// `text.match(regex)` without `g`.
    pub fn find<'t>(&self, text: &'t str) -> Option<Match<'t>> {
        self.0.find(text).map(|found| taken(text, &found))
    }

    /// `[...text.matchAll(regex)]`
    pub fn all<'t>(&self, text: &'t str) -> Vec<Match<'t>> {
        self.0.find_iter(text).map(|found| taken(text, &found)).collect()
    }

    pub fn test(&self, text: &str) -> bool {
        self.0.find(text).is_some()
    }

    /// `text.replace(regex, with)`, for a regex with `g`.
    pub fn replace_all(&self, text: &str, mut with: impl FnMut(&Match) -> String) -> String {
        let mut out = String::with_capacity(text.len());
        let mut at = 0;
        for found in self.0.find_iter(text) {
            out.push_str(&text[at..found.start()]);
            out.push_str(&with(&taken(text, &found)));
            at = found.end();
        }
        out.push_str(&text[at..]);
        out
    }

    /// `text.replace(regex, with)`, for a regex with `g` and plain text.
    pub fn put(&self, text: &str, with: &str) -> String {
        self.replace_all(text, |_| with.to_string())
    }

    /// `text.replace(regex, with)`, for a regex without `g`.
    pub fn replace_first(&self, text: &str, with: impl FnOnce(&Match) -> String) -> String {
        match self.find(text) {
            None => text.to_string(),
            Some(found) => format!("{}{}{}", &text[..found.start], with(&found), &text[found.end..]),
        }
    }
}

/// The text up to and with the last of these end tags (in any case), and the
/// rest. A pattern that ends with one of them matches nothing beyond it, so
/// that only the first part has to be searched: a page full of tags that are
/// never closed is otherwise read to its end again for each of them.
pub fn to_last<'t>(text: &'t str, ends: &[&str]) -> (&'t str, &'t str) {
    let bytes = text.as_bytes();
    let at = (0..bytes.len()).rev().filter(|at| bytes[*at] == b'<').find_map(|at| {
        ends.iter().find(|end| bytes.get(at..at + end.len()).is_some_and(|tag| tag.eq_ignore_ascii_case(end.as_bytes()))).map(|end| at + end.len())
    });
    text.split_at(at.unwrap_or(0))
}

/// `text.replace(regex, with)`, for a regex with `g` that ends with one of
/// `ends`.
pub fn replace_closed(regex: &Regex, text: &str, ends: &[&str], with: impl FnMut(&Match) -> String) -> String {
    let (head, tail) = to_last(text, ends);
    regex.replace_all(head, with) + tail
}

/// What `String.replace` makes of a replacement text that was not meant as a
/// pattern: `$$`, `$&`, `` $` `` and `$'` stand for something, without groups
/// in the pattern `$1` does not.
pub fn expand(template: &str, text: &str, start: usize, end: usize) -> String {
    let mut out = String::new();
    let mut rest = template;
    while let Some(at) = rest.find('$') {
        out.push_str(&rest[..at]);
        let (put, taken) = match rest.as_bytes().get(at + 1) {
            Some(b'$') => ("$", 2),
            Some(b'&') => (&text[start..end], 2),
            Some(b'`') => (&text[..start], 2),
            Some(b'\'') => (&text[end..], 2),
            _ => ("$", 1),
        };
        out.push_str(put);
        rest = &rest[at + taken..];
    }
    out.push_str(rest);
    out
}

/// `text.replace(pattern, template)` for a pattern that is text.
pub fn replace_text(text: &str, pattern: &str, template: &str) -> String {
    match text.find(pattern) {
        None => text.to_string(),
        Some(start) => {
            let end = start + pattern.len();
            format!("{}{}{}", &text[..start], expand(template, text, start, end), &text[end..])
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dollar_signs_in_a_replacement() {
        assert_eq!(replace_text("a-b-c", "b", "[$$|$&|$`|$'|$1|$]"), "a-[$|b|a-|-c|$1|$]-c");
        assert_eq!(replace_text("a", "x", "y"), "a");
    }

    #[test]
    fn a_text_is_cut_after_its_last_end_tag() {
        assert_eq!(to_last("é<b>x</B>y</i>é</b", &["</b>"]), ("é<b>x</B>", "y</i>é</b"));
        assert_eq!(to_last("<b></i></b>c", &["</b>", "</i>"]), ("<b></i></b>", "c"));
        assert_eq!(to_last("<b>", &["</b>"]), ("", "<b>"));
        assert_eq!(replace_closed(&re!("<b>(.*?)</b>", "gi"), "<b><b>1</b><b>2</B>3<b>4", &["</b>"], |m| format!("[{}]", m.group(1))), "[<b>1][2]3<b>4");
    }

    #[test]
    fn patterns_match_as_in_javascript() {
        assert_eq!(re!(r#"src=(["'])(.*?)\1"#, "i").find(r#"<img SRC='a"b' x="c">"#).unwrap().group(2), "a\"b");
        // `.` stops at a line's end, `\s` takes a no-break space and a BOM.
        assert!(!re!("a.b", "").test("a\u{2028}b"));
        assert_eq!(re!(r"\s+", "g").put("a\u{a0}\u{feff}\u{3000}b", " "), "a b");
        assert_eq!(re!(r"<(?:s|strike|del)\b[^>]*>([\s\S]*?)<\/(?:s|strike|del)>", "gi").replace_all("<S x>1</s><span>2<del>3\n</DEL>", |m| format!("~~{}~~", m.group(1))), "~~1~~<span>2~~3\n~~");
    }
}
