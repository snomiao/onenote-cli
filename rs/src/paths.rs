//! `node:path` for POSIX paths: `join`, `resolve`, `relative`, `dirname`,
//! `extname`, as far as the export and the downloaded media use them.
//! Callers keep Windows out.

use crate::HandBack;

/// `normalizeString`: the segments with `.` and `..` worked out.
fn segments(path: &str, absolute: bool) -> Vec<&str> {
    let mut out: Vec<&str> = Vec::new();
    for segment in path.split('/') {
        match segment {
            "" | "." => {}
            ".." if out.last().is_some_and(|last| *last != "..") => {
                out.pop();
            }
            ".." if absolute => {}
            segment => out.push(segment),
        }
    }
    out
}

/// `path.join(a, b)`
pub fn join(a: &str, b: &str) -> String {
    let joined = [a, b].into_iter().filter(|part| !part.is_empty()).collect::<Vec<_>>().join("/");
    let absolute = joined.starts_with('/');
    let mut path = segments(&joined, absolute).join("/");
    if path.is_empty() && !absolute {
        path.push('.');
    }
    if joined.ends_with('/') && !path.is_empty() {
        path.push('/');
    }
    if absolute {
        format!("/{path}")
    } else {
        path
    }
}

/// `path.resolve(path)`
pub fn resolve(path: &str) -> Result<String, HandBack> {
    let whole = if path.starts_with('/') {
        path.to_string()
    } else {
        let cwd = std::env::current_dir().map_err(|_| HandBack)?;
        format!("{}/{path}", cwd.to_str().ok_or(HandBack)?)
    };
    Ok(format!("/{}", segments(&whole, true).join("/")))
}

/// `path.relative(from, to)`
pub fn relative(from: &str, to: &str) -> Result<String, HandBack> {
    let (from, to) = (resolve(from)?, resolve(to)?);
    let split = |path: &str| -> Vec<String> { path.split('/').filter(|s| !s.is_empty()).map(str::to_string).collect() };
    let (from, to) = (split(&from), split(&to));
    let same = from.iter().zip(&to).take_while(|(a, b)| a == b).count();
    let mut out = vec!["..".to_string(); from.len() - same];
    out.extend(to[same..].iter().cloned());
    Ok(out.join("/"))
}

/// `path.dirname(path)` of an absolute path without a slash at its end.
pub fn dirname(path: &str) -> &str {
    match path.rfind('/') {
        None => ".",
        Some(0) => "/",
        Some(at) => &path[..at],
    }
}

/// `path.extname(path)` of such a path.
pub fn extname(path: &str) -> &str {
    let name = path.rsplit('/').next().unwrap_or(path);
    match name.rfind('.') {
        Some(at) if at > 0 && name != ".." => &name[at..],
        _ => "",
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn as_node_works_them_out() {
        for (a, b, joined) in [("/a", "b", "/a/b"), ("/a/", "../b.x", "/b.x"), ("x/./y", "z", "x/y/z"), ("..", "b", "../b"), ("a", "..", "."), ("/", "..", "/"), ("a", "b/", "a/b/"), ("", "", "."), ("a", "../../b", "../b")] {
            assert_eq!(join(a, b), joined, "{a} {b}");
        }
        for (from, to, relative_path) in [("/a/b", "/a/b/c", "c"), ("/a/b", "/a/x/y", "../x/y"), ("/a", "/a", ""), ("/", "/a", "a"), ("/a/b", "/", "../..")] {
            assert_eq!(relative(from, to).unwrap(), relative_path, "{from} {to}");
        }
        for (path, ext) in [("/a/b.md", ".md"), ("/a/.md", ""), ("/a/b.", "."), ("/a.b/c", ""), ("/a/b.tar.gz", ".gz"), ("/", ""), ("/a/..x", ".x")] {
            assert_eq!(extname(path), ext, "{path}");
        }
        assert_eq!((dirname("/a/b"), dirname("/a"), dirname("/")), ("/a", "/", "/"));
        assert_eq!(resolve("/a/../../b/./c/").unwrap(), "/b/c");
    }
}
