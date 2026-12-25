//! The text, the pages and the checkboxes in a `.one` section file, found the
//! way src/cache.ts finds them.
//!
//! Nothing here reads the file format as Microsoft describes it. The
//! TypeScript looks for runs of readable characters and for page GUIDs behind
//! a size marker, and what it finds is what the search index holds; so this
//! is its code again, step by step, with its quirks. Text is kept in UTF-16
//! code units, as JavaScript counts and cuts it (js.rs).

use std::collections::{HashMap, HashSet};

use crate::js::{index_of, is_space, slice, squeeze, trim, units};

/// `BINARY_BODY_LIMIT`: characters taken from the file for one page.
pub const BODY_LIMIT: usize = 50_000;

/// A run of readable characters. `offset` counts bytes for UTF-16 text and
/// characters for UTF-8 text, as in the TypeScript.
struct Block {
    offset: usize,
    text: Vec<u16>,
}

/// Where a page's GUID is, with the title in front of it.
#[derive(Clone, Debug, PartialEq)]
pub struct Anchor {
    pub offset: usize,
    pub guid: String,
    pub title: Vec<u16>,
}

/// A page as `extractPages` gives it.
#[derive(Clone, Debug, PartialEq)]
pub struct Page {
    pub title: Vec<u16>,
    pub body: Vec<u16>,
    pub guid: Option<String>,
}

/// `isReadableChar(code)`
fn is_readable(unit: u16) -> bool {
    matches!(
        unit,
        0x20..=0x7e | 0x0a | 0x0d | 0x09 // ASCII, white space
        | 0xa0..=0x024f // Latin Extended
        | 0x0370..=0x058f // Greek, Cyrillic, Armenian
        | 0x0600..=0x06ff // Arabic
        | 0x0900..=0x097f // Devanagari
        | 0x0e00..=0x0e7f // Thai
        | 0x1100..=0x11ff // Hangul Jamo
        | 0x2000..=0x206f // General Punctuation
        | 0x2100..=0x214f // Letterlike Symbols
        | 0x2190..=0x21ff // Arrows
        | 0x2200..=0x22ff // Mathematical Operators
        | 0x2500..=0x257f // Box Drawing
        | 0x3000..=0x303f // CJK Symbols and Punctuation
        | 0x3040..=0x309f // Hiragana
        | 0x30a0..=0x30ff // Katakana
        | 0x3100..=0x312f // Bopomofo
        | 0x3400..=0x4dbf // CJK Extension A
        | 0x4e00..=0x9fff // CJK Unified Ideographs
        | 0xac00..=0xd7af // Hangul Syllables
        | 0xf900..=0xfaff // CJK Compatibility Ideographs
        | 0xfe30..=0xfe4f // CJK Compatibility Forms
        | 0xff00..=0xffef // Fullwidth Forms
    )
}

/// The characters `/[^a-zA-Z0-9…]/g` leaves, by which text is told from
/// noise.
fn is_common(unit: u16) -> bool {
    is_space(unit)
        || match u8::try_from(unit) {
            Ok(byte) => byte.is_ascii_alphanumeric() || br##".,;:!?@#-_()[]{}'"/\"##.contains(&byte),
            Err(_) => matches!(unit, 0x3040..=0x30ff | 0x4e00..=0x9fff | 0x3000..=0x303f | 0xff00..=0xffef),
        }
}

fn common(text: &[u16]) -> usize {
    text.iter().filter(|&&unit| is_common(unit)).count()
}

/// The units of `buf.toString("utf-8")`: what is not UTF-8 is U+FFFD.
fn utf8_units(bytes: &[u8]) -> impl Iterator<Item = u16> + '_ {
    bytes.utf8_chunks().flat_map(|chunk| chunk.valid().encode_utf16().chain((!chunk.invalid().is_empty()).then_some(0xFFFD)))
}

/// The units of `buf.toString("utf16le")`: half a unit at the end is left
/// out.
fn utf16_units(bytes: &[u8]) -> Vec<u16> {
    bytes.chunks_exact(2).map(|pair| u16::from_le_bytes([pair[0], pair[1]])).collect()
}

/// Collects the readable runs of one reading of the file.
struct Runs<'b> {
    blocks: &'b mut Vec<Block>,
    least: usize,
    start: usize,
    chars: Vec<u16>,
}

impl Runs<'_> {
    fn take(&mut self, offset: usize, unit: u16) {
        if is_readable(unit) {
            if self.chars.is_empty() {
                self.start = offset;
            }
            self.chars.push(unit);
        } else if !self.chars.is_empty() {
            self.end();
        }
    }
    fn end(&mut self) {
        let text = trim(&self.chars);
        if text.len() >= self.least {
            self.blocks.push(Block { offset: self.start, text: text.to_vec() });
        }
        self.chars.clear();
    }
}

/// `extractTextBlocks(buf)`
fn text_blocks(buf: &[u8]) -> Vec<Block> {
    let mut blocks = Vec::new();
    let mut runs = Runs { blocks: &mut blocks, least: 6, start: 0, chars: Vec::new() };
    for (at, unit) in utf8_units(buf).enumerate() {
        runs.take(at, unit);
    }
    runs.end();
    // UTF-16 text can start at an even or an odd byte.
    runs.least = 4;
    for start in [0, 1] {
        for (at, pair) in buf.get(start..).unwrap_or_default().chunks_exact(2).enumerate() {
            runs.take(start + at * 2, u16::from_le_bytes([pair[0], pair[1]]));
        }
        runs.end();
    }
    blocks.sort_by_key(|block| block.offset);
    blocks.retain(|block| {
        let length = block.text.len() as f64;
        if common(&block.text) as f64 / length <= 0.6 || block.text.len() < 4 {
            return false;
        }
        // ASCII read one byte off looks like this.
        let shifted = block.text.iter().filter(|&&unit| unit & 0xff == 0 && (0x2000..=0x7f00).contains(&unit)).count();
        !(shifted > 3 && shifted as f64 / length > 0.5)
    });
    blocks
}

/// The title and the body of a group of blocks, if it is worth a page.
fn page_of(group: &[Block]) -> Option<Page> {
    let body = join(group.iter().map(|block| block.text.as_slice()));
    if body.len() <= 10 {
        return None;
    }
    let title = body.split(|&unit| unit == 0x0a).find(|line| !trim(line).is_empty()).map(|line| slice(line, 0, 200).to_vec());
    Some(Page { title: title.unwrap_or_else(|| units("(untitled)")), body, guid: None })
}

/// `texts.join("\n")`
fn join<'t>(texts: impl Iterator<Item = &'t [u16]>) -> Vec<u16> {
    let mut out = Vec::new();
    for (at, text) in texts.enumerate() {
        if at > 0 {
            out.push(0x0a);
        }
        out.extend_from_slice(text);
    }
    out
}

/// `groupIntoPages(blocks)`: for a file without page GUIDs.
fn group_into_pages(blocks: Vec<Block>) -> Vec<Page> {
    let mut pages = Vec::new();
    let mut group: Vec<Block> = Vec::new();
    for block in blocks {
        if group.last().is_some_and(|last| block.offset > last.offset + last.text.len() * 2 + 500) {
            pages.extend(page_of(&group));
            group.clear();
        }
        group.push(block);
    }
    if !group.is_empty() {
        pages.extend(page_of(&group));
    }
    pages
}

/// `bufToGuid(buf, offset)`
fn guid_text(bytes: &[u8]) -> String {
    let hex = |of: &[u8]| of.iter().map(|byte| format!("{byte:02x}")).collect::<String>();
    let turned = |of: &[u8]| of.iter().rev().map(|byte| format!("{byte:02x}")).collect::<String>();
    format!("{}-{}-{}-{}-{}", turned(&bytes[..4]), turned(&bytes[4..6]), turned(&bytes[6..8]), hex(&bytes[8..10]), hex(&bytes[10..16]))
}

/// `guidToBuf(guid)`, for a GUID as `guid_text` writes it (in any case).
fn guid_bytes(guid: &str) -> Option<[u8; 16]> {
    let digits: Vec<u8> = guid.bytes().filter(|&b| b != b'-').map(|b| (b as char).to_digit(16).map(|digit| digit as u8)).collect::<Option<_>>()?;
    let mut bytes: [u8; 16] = digits.chunks_exact(2).map(|pair| pair[0] << 4 | pair[1]).collect::<Vec<_>>().try_into().ok()?;
    if digits.len() != 32 {
        return None;
    }
    bytes[..4].reverse();
    bytes[4..6].reverse();
    bytes[6..8].reverse();
    Some(bytes)
}

/// What comes before a GUID: its length, 16.
const SIZE_MARKER: [u8; 4] = [0x10, 0, 0, 0];

/// `buf.indexOf(needle, from)`
fn find(buf: &[u8], needle: &[u8], from: usize) -> Option<usize> {
    let rest = buf.get(from..)?;
    let (first, others) = needle.split_first()?;
    let mut at = 0;
    while let Some(found) = memchr(*first, &rest[at..]) {
        at += found;
        if rest[at + 1..].starts_with(others) {
            return Some(from + at);
        }
        at += 1;
    }
    None
}

fn memchr(byte: u8, within: &[u8]) -> Option<usize> {
    within.iter().position(|&b| b == byte)
}

/// Every place where `needle` is, starting the next look `step` bytes on.
pub fn find_all(buf: &[u8], needle: &[u8], step: usize) -> Vec<usize> {
    let mut found = Vec::new();
    let mut from = 0;
    while let Some(at) = find(buf, needle, from) {
        found.push(at);
        from = at + step;
    }
    found
}

/// `extractPageGuids(buf)`: `[UTF-16 title] 00 00 [10 00 00 00] [GUID]`, the
/// first place of each GUID that has a title in front of it. In the order of
/// the file.
pub fn page_guids(buf: &[u8]) -> Vec<Anchor> {
    let mut results = Vec::new();
    let mut seen: HashSet<[u8; 16]> = HashSet::new();
    let end = buf.len().saturating_sub(20);
    let mut from = 0;
    while let Some(i) = find(buf, &SIZE_MARKER, from).filter(|&i| i < end) {
        from = i + 1;
        let guid: [u8; 16] = buf[i + 4..i + 20].try_into().expect("sixteen bytes");
        // Version 4, variant 8 to b.
        if guid[7] >> 4 != 4 || !(8..=0xb).contains(&(guid[8] >> 4)) || seen.contains(&guid) {
            continue;
        }
        // Back from the marker: the end of the text, then the title.
        let mut at = i;
        if at >= 2 && buf[at - 2] == 0 && buf[at - 1] == 0 {
            at -= 2;
        }
        let mut title: Vec<u16> = Vec::new();
        while at >= 2 && title.len() < 200 {
            let unit = u16::from_le_bytes([buf[at - 2], buf[at - 1]]);
            if !matches!(unit, 0x20..=0x7e | 0xa0..=0xffef) {
                break;
            }
            title.push(unit);
            at -= 2;
        }
        title.reverse();
        if title.len() < 3 || title.len() >= 200 {
            continue;
        }
        let length = title.len() as f64;
        if (common(&title) as f64) / length < 0.7 {
            continue;
        }
        // `for (const ch of chars)`: a pair of surrogates is one, and its
        // first half is looked at.
        let shifted = char::decode_utf16(title.iter().copied())
            .map(|point| point.map_or_else(|lone| lone.unpaired_surrogate(), |c| c.encode_utf16(&mut [0; 2])[0]))
            .filter(|&unit| unit & 0xff == 0 && unit >= 0x2000)
            .count();
        if shifted > 2 && shifted as f64 / length > 0.3 {
            continue;
        }
        // An attachment: `.jpg`.
        let trimmed = trim(&title);
        if (3..=6).contains(&trimmed.len()) && trimmed[0] == u16::from(b'.') && trimmed[1..].iter().all(|&unit| u8::try_from(unit).is_ok_and(|b| b.is_ascii_alphanumeric())) {
            continue;
        }
        seen.insert(guid);
        results.push(Anchor { offset: i, guid: guid_text(&guid), title: trimmed.to_vec() });
    }
    results
}

/// `extractPages(buf)`; `anchors` is what `page_guids` finds there.
pub fn pages(buf: &[u8], anchors: &[Anchor]) -> Vec<Page> {
    let blocks = text_blocks(buf);
    if anchors.is_empty() {
        return group_into_pages(blocks);
    }
    // Title to page, the last page of a title; tried from the longest title.
    let mut titles: Vec<(&[u16], usize)> = Vec::new();
    let mut place: HashMap<&[u16], usize> = HashMap::new();
    for (page, anchor) in anchors.iter().enumerate().filter(|(_, anchor)| anchor.title.len() >= 4) {
        match place.get(anchor.title.as_slice()) {
            Some(&at) => titles[at].1 = page,
            None => {
                place.insert(&anchor.title, titles.len());
                titles.push((&anchor.title, page));
            }
        }
    }
    titles.sort_by_key(|(title, _)| std::cmp::Reverse(title.len()));
    let mut bodies: Vec<Vec<&[u16]>> = vec![Vec::new(); anchors.len()];
    let mut next = 0;
    let mut current = None;
    for block in &blocks {
        // A block that begins with a title is where that page begins.
        if let Some((_, page)) = titles.iter().find(|(title, _)| block.text.starts_with(title)) {
            current = Some(*page);
            continue;
        }
        while anchors.get(next).is_some_and(|anchor| anchor.offset <= block.offset) {
            current = Some(next);
            next += 1;
        }
        if let Some(page) = current {
            bodies[page].push(&block.text);
        }
    }
    let mut pages = Vec::new();
    for (anchor, body) in anchors.iter().zip(bodies) {
        let body = join(body.into_iter());
        if body.len() < 5 && anchor.title.len() < 3 {
            continue;
        }
        pages.push(Page {
            title: if anchor.title.is_empty() { units("(untitled)") } else { anchor.title.clone() },
            body: if body.is_empty() { anchor.title.clone() } else { body },
            guid: Some(anchor.guid.clone()),
        });
    }
    pages
}

/// The NoteTags property, and ActionItemStatus.
const NOTE_TAGS: [u8; 4] = [0x89, 0x34, 0x00, 0x40];
const ACTION_ITEM_STATUS: [u8; 4] = [0x70, 0x34, 0x00, 0x10];

/// The pages that have a box to tick, and those that have a ticked one.
#[derive(Debug, Default, PartialEq)]
pub struct Boxes {
    pub todo: HashSet<String>,
    pub done: HashSet<String>,
}

/// `extractTodoPageGuids(buf, anchors)`
pub fn boxes(buf: &[u8], guids: &[&str]) -> Boxes {
    // `expandAnchorsToAllOccurrences`: every place of the GUIDs.
    let known: HashMap<[u8; 16], &str> = guids.iter().filter_map(|guid| Some((guid_bytes(guid)?, *guid))).collect();
    let mut places: Vec<(usize, &str)> = Vec::new();
    let mut from = 0;
    let end = buf.len().saturating_sub(20);
    while from < end {
        let Some(at) = find(buf, &SIZE_MARKER, from) else { break };
        if let Some(guid) = buf.get(at + 4..at + 20).and_then(|bytes| known.get(bytes)) {
            places.push((at, guid));
        }
        from = at + 1;
    }
    let mut boxes = Boxes::default();
    for at in find_all(buf, &NOTE_TAGS, 1) {
        let window = &buf[at..buf.len().min(at + 300)];
        let Some(status) = find(window, &ACTION_ITEM_STATUS, 0).and_then(|status| buf.get(at + status + 12..at + status + 14)) else { continue };
        let ticked = match status {
            [0, 0] => false,
            [1, 0] => true,
            _ => continue,
        };
        // The page before it, or the one after it if that is close.
        let after = places.partition_point(|(offset, _)| *offset <= at);
        let nearest = places.get(after).filter(|(offset, _)| offset - at < 1000).or_else(|| after.checked_sub(1).map(|before| &places[before]));
        if let Some((_, guid)) = nearest {
            if ticked { &mut boxes.done } else { &mut boxes.todo }.insert(guid.to_string());
        }
    }
    boxes
}

/// `asciiRatio(s)`
pub fn ascii_ratio(line: &[u16]) -> f64 {
    if line.is_empty() {
        return 0.0;
    }
    line.iter().filter(|&&u| (0x20..=0x7E).contains(&u)).count() as f64 / line.len() as f64
}

/// `s.replace(/[\x00-\x1F\x7F\uFFFD]/g, " ").replace(/\s+/g, " ").trim()`
fn clean(units: impl Iterator<Item = u16>) -> Vec<u16> {
    let spaced: Vec<u16> = units.map(|unit| if matches!(unit, 0..=0x1f | 0x7f | 0xfffd) { 0x20 } else { unit }).collect();
    squeeze(&spaced)
}

/// `extractBinaryPageText(buf, start, end)`
pub fn page_text(buf: &[u8], start: usize, end: usize) -> Vec<u16> {
    let segment = buf.get(start..end.min(start + BODY_LIMIT * 3).min(buf.len())).unwrap_or_default();
    let (utf8, utf16) = (clean(utf8_units(segment)), clean(utf16_units(segment).into_iter()));
    let mut best = if ascii_ratio(&utf8) >= ascii_ratio(&utf16) { utf8 } else { utf16 };
    best.truncate(BODY_LIMIT);
    best
}

/// `cleanBodyForIndex(body)`: the lines that are not mostly noise.
pub fn clean_body(body: &[u16]) -> Vec<u16> {
    let spaced: Vec<u16> = body.iter().map(|&unit| if matches!(unit, 0..=0x09 | 0x0b..=0x1f | 0x7f) { 0x20 } else { unit }).collect();
    let lines: Vec<Vec<u16>> = crate::js::lines(&spaced)
        .map(squeeze)
        .filter(|line| {
            if line.len() < 2 {
                return false;
            }
            let cjk = || line.iter().filter(|&&unit| matches!(unit, 0x3000..=0x9FFF | 0xAC00..=0xD7AF)).count() as f64;
            ascii_ratio(line) >= 0.3 || cjk() / line.len() as f64 >= 0.2
        })
        .collect();
    join(lines.iter().map(Vec::as_slice))
}

/// `findAllInBinary(buf, needle)`
pub fn find_text(buf: &[u8], needle: &[u16]) -> Vec<usize> {
    let mut found = find_all(buf, String::from_utf16_lossy(needle).as_bytes(), 1);
    found.extend(find_all(buf, &utf16_bytes(needle), 2));
    found
}

fn utf16_bytes(text: &[u16]) -> Vec<u8> {
    text.iter().flat_map(|unit| unit.to_le_bytes()).collect()
}

/// `findOwnerPage(buf, anchors, pos)`: the page whose title is near, else the
/// one before it. `anchors` are offsets, and titles.
pub fn owner(buf: &[u8], anchors: &[Anchor], at: usize) -> Option<usize> {
    let around = &buf[at.saturating_sub(10_000)..buf.len().min(at + 10_000)];
    let (utf8, utf16): (Vec<u16>, Vec<u16>) = (utf8_units(around).collect(), utf16_units(around));
    let mut best: Option<(usize, usize)> = None;
    for (page, anchor) in anchors.iter().enumerate() {
        let title = trim(&anchor.title);
        if title.len() < 4 {
            continue;
        }
        let probe = slice(title, 0, 30);
        if best.is_none_or(|(_, length)| probe.len() > length) && (index_of(&utf8, probe).is_some() || index_of(&utf16, probe).is_some()) {
            best = Some((page, probe.len()));
        }
    }
    // `getNearestPrecedingAnchor`: the list is in order.
    best.map(|(page, _)| page).or_else(|| anchors.iter().take_while(|anchor| anchor.offset <= at).count().checked_sub(1))
}

/// `extractContextFromBinary(buf, pos, query)`
pub fn context(buf: &[u8], at: usize, query: &[u16]) -> Vec<u16> {
    let length = String::from_utf16_lossy(query).len().max(query.len() * 2);
    let segment = &buf[at.saturating_sub(200)..buf.len().min(at + length + 200)];
    let utf8 = clean(utf8_units(segment));
    if index_of(&utf8, query).is_some() {
        return utf8;
    }
    let utf16 = clean(utf16_units(segment).into_iter());
    if index_of(&utf16, query).is_some() {
        return utf16;
    }
    if segment.len() > 1 {
        let shifted = clean(utf16_units(&segment[1..]).into_iter());
        if index_of(&shifted, query).is_some() {
            return shifted;
        }
    }
    if utf8.is_empty() {
        utf16
    } else {
        utf8
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::js::text;

    fn utf16(text: &str) -> Vec<u8> {
        utf16_bytes(&units(text))
    }

    /// `[title] 00 00 [10 00 00 00] [GUID]`
    fn anchor(title: &str, n: u8) -> Vec<u8> {
        let guid = [n, 1, 2, 3, 4, 5, 6, 0x47, 0x88, 9, 10, 11, 12, 13, 14, 15];
        [vec![0xff, 0xfe, 1, 0], utf16(title), vec![0, 0], SIZE_MARKER.to_vec(), guid.to_vec()].concat()
    }

    // rs/parity/sync.mjs holds whole files against the TypeScript; these pin
    // the pieces.
    #[test]
    fn pages_are_found_by_their_guid() {
        let mut buf = anchor("Weekly sync", 1);
        buf.extend(utf16("\u{1}Discussed the plan\u{1}"));
        buf.extend(anchor("Retro \u{4f1a}\u{8b70}", 2));
        buf.extend(utf16("\u{1}What went well\u{1}"));
        buf.extend(anchor(".jpg", 3));
        buf.extend(anchor("Weekly sync", 1));
        buf.extend([0; 4]);
        let anchors = page_guids(&buf);
        assert_eq!(anchors.iter().map(|a| (text(&a.title), a.guid.as_str())).collect::<Vec<_>>(), [("Weekly sync".into(), "03020101-0504-4706-8809-0a0b0c0d0e0f"), ("Retro \u{4f1a}\u{8b70}".into(), "03020102-0504-4706-8809-0a0b0c0d0e0f")]);
        let pages = pages(&buf, &anchors);
        assert_eq!(pages.len(), 2);
        assert!(text(&pages[0].body).contains("Discussed the plan"));
        assert!(text(&pages[1].body).contains("What went well"));
        assert_eq!(guid_text(&guid_bytes(&anchors[0].guid).unwrap()), anchors[0].guid);
        assert_eq!(guid_bytes("03020101-0504-4706-8809-0a0b0c0d0e"), None);
        assert_eq!(guid_bytes("not a guid"), None);
    }

    #[test]
    fn boxes_belong_to_the_nearest_page() {
        let tag = |status: u8| [NOTE_TAGS.to_vec(), vec![0; 5], ACTION_ITEM_STATUS.to_vec(), vec![9; 8], vec![status, 0]].concat();
        let mut buf = anchor("First page", 1);
        buf.extend(tag(0));
        buf.extend(vec![7; 1100]);
        buf.extend(tag(1));
        buf.extend(anchor("Second page", 2));
        buf.extend(tag(5));
        buf.extend([0; 24]);
        let anchors = page_guids(&buf);
        let guids: Vec<&str> = anchors.iter().map(|a| a.guid.as_str()).collect();
        let boxes = boxes(&buf, &guids);
        assert_eq!(boxes.todo, HashSet::from([guids[0].to_string()]));
        assert_eq!(boxes.done, HashSet::from([guids[1].to_string()]));
    }

    #[test]
    fn a_file_without_guids_is_cut_at_gaps() {
        // The second begins at an odd byte, and its first text is what
        // UTF-16 makes of it, as in the TypeScript.
        let mut buf = b"the first words of it".to_vec();
        buf.extend(vec![0; 700]);
        buf.extend(b"another page here");
        let pages = pages(&buf, &[]);
        assert_eq!(pages.iter().map(|p| text(&p.title)).collect::<Vec<_>>(), ["the first words of it", "\u{6100}\u{6f6e}\u{6874}\u{7265}\u{7020}\u{6761}\u{2065}\u{6568}\u{6572}"]);
        assert!(text(&pages[1].body).contains("another page here"));
        assert!(page_guids(&[]).is_empty() && super::pages(&[0x10], &[]).is_empty());
    }

    #[test]
    fn noise_is_not_indexed() {
        assert_eq!(text(&clean_body(&units("a plan\t here\n\n\u{100}\u{101}\u{102}\nx\n\u{4f1a}\u{8b70}\u{100}"))), "a plan here\n\u{4f1a}\u{8b70}\u{100}");
    }
}
