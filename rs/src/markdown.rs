//! `markdownToHtml` (src/markdown.ts), for `--md`.

use crate::json::js_trim;
use crate::regex::re;

fn escape_html(text: &str) -> String {
    text.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;").replace('\'', "&#39;")
}

fn format_inline(markdown: &str) -> String {
    let mut code_spans: Vec<String> = Vec::new();
    let text = re!(r"`([^`]+)`", "g").replace_all(markdown, |m| {
        code_spans.push(format!("<code>{}</code>", escape_html(m.group(1))));
        format!("\0CODE{}\0", code_spans.len() - 1)
    });
    let text = escape_html(&text);
    let text = re!(r"\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)", "g").replace_all(&text, |m| format!("<a href=\"{}\">{}</a>", m.group(2), m.group(1)));
    let text = re!(r"\*\*([^*]+)\*\*", "g").replace_all(&text, |m| format!("<strong>{}</strong>", m.group(1)));
    let text = re!(r"__([^_]+)__", "g").replace_all(&text, |m| format!("<strong>{}</strong>", m.group(1)));
    let text = re!(r"(^|[^\w])\*([^*\n]+)\*(?!\w)", "g").replace_all(&text, |m| format!("{}<em>{}</em>", m.group(1), m.group(2)));
    let text = re!(r"(^|[^\w])_([^_\n]+)_(?!\w)", "g").replace_all(&text, |m| format!("{}<em>{}</em>", m.group(1), m.group(2)));
    re!(r"\0CODE(\d+)\0", "g").replace_all(&text, |m| m.group(1).parse::<usize>().ok().and_then(|index| code_spans.get(index).cloned()).unwrap_or_default())
}

fn flush_paragraph(lines: &mut Vec<String>, out: &mut Vec<String>) {
    if !lines.is_empty() {
        let lines: Vec<String> = lines.drain(..).map(|line| format_inline(&line)).collect();
        out.push(format!("<p>{}</p>", lines.join("<br />")));
    }
}

fn close_list(open: &mut Option<&'static str>, out: &mut Vec<String>) {
    if let Some(list) = open.take() {
        out.push(format!("</{list}>"));
    }
}

pub fn markdown_to_html(markdown: &str) -> String {
    let normalized = markdown.replace("\r\n", "\n");
    let normalized = js_trim(&normalized);
    if normalized.is_empty() {
        return "<p></p>".into();
    }
    let mut out: Vec<String> = Vec::new();
    let lines: Vec<&str> = normalized.split('\n').collect();
    let mut paragraph: Vec<String> = Vec::new();
    let mut open: Option<&'static str> = None;
    let mut i = 0;
    while i < lines.len() {
        let trimmed = js_trim(lines[i]);
        i += 1;
        if trimmed.is_empty() {
            flush_paragraph(&mut paragraph, &mut out);
            close_list(&mut open, &mut out);
        } else if let Some(fence) = re!(r"^```([\w-]+)?$", "").find(trimmed) {
            flush_paragraph(&mut paragraph, &mut out);
            close_list(&mut open, &mut out);
            let from = i;
            while i < lines.len() && !js_trim(lines[i]).starts_with("```") {
                i += 1;
            }
            let language = match fence.group(1) {
                "" => String::new(),
                name => format!(" class=\"language-{}\"", escape_html(name)),
            };
            out.push(format!("<pre><code{language}>{}</code></pre>", escape_html(&lines[from..i].join("\n"))));
            i += 1;
        } else if let Some(heading) = re!(r"^(#{1,6})\s+(.+)$", "").find(trimmed) {
            flush_paragraph(&mut paragraph, &mut out);
            close_list(&mut open, &mut out);
            let level = heading.group(1).len();
            out.push(format!("<h{level}>{}</h{level}>", format_inline(js_trim(heading.group(2)))));
        } else if re!(r"^([-*_])(?:\s*\1){2,}$", "").test(trimmed) {
            flush_paragraph(&mut paragraph, &mut out);
            close_list(&mut open, &mut out);
            out.push("<hr />".into());
        } else if let Some((list, item)) = re!(r"^[-*+]\s+(.+)$", "").find(trimmed).map(|m| ("ul", m.group(1))).or_else(|| re!(r"^\d+\.\s+(.+)$", "").find(trimmed).map(|m| ("ol", m.group(1)))) {
            flush_paragraph(&mut paragraph, &mut out);
            if open != Some(list) {
                close_list(&mut open, &mut out);
                out.push(format!("<{list}>"));
                open = Some(list);
            }
            out.push(format!("<li>{}</li>", format_inline(item)));
        } else if trimmed.starts_with('>') {
            flush_paragraph(&mut paragraph, &mut out);
            close_list(&mut open, &mut out);
            let quoted = re!(r"^>\s?", "").replace_first(trimmed, |_| String::new());
            out.push(format!("<blockquote><p>{}</p></blockquote>", format_inline(&quoted)));
        } else {
            paragraph.push(trimmed.to_string());
        }
    }
    flush_paragraph(&mut paragraph, &mut out);
    close_list(&mut open, &mut out);
    out.join("\n")
}
