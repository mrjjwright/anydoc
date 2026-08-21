//! Shared text normalization.

/// Drop control characters and layout-only invisibles, convert NBSP to a
/// regular space, strip soft hyphens. Line breaks become single spaces; a
/// CRLF pair is one break. U+200C (ZWNJ) and U+200D (ZWJ) are **preserved**:
/// they carry meaning in Arabic/Indic shaping and emoji sequences.
pub fn clean_text(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    clean_text_into(text, &mut out);
    out
}

/// [`clean_text`] appending into an existing buffer, so a caller accumulating
/// a run of text pays no allocation per piece.
pub fn clean_text_into(text: &str, out: &mut String) {
    out.reserve(text.len());
    let mut chars = text.chars().peekable();
    while let Some(c) = chars.next() {
        match c {
            '\u{a0}' => out.push(' '),
            '\u{ad}' | '\u{200b}' | '\u{feff}' => {}
            '\t' => out.push('\t'),
            '\r' => {
                if chars.peek() == Some(&'\n') {
                    chars.next();
                }
                out.push(' ');
            }
            '\n' => out.push(' '),
            c if c.is_control() => {}
            c => out.push(c),
        }
    }
}

/// [`clean_text`] for a single character, for callers pushing one character at
/// a time: `None` when the character is dropped. A lone CR is a break, so it
/// normalizes to a space exactly as `clean_text` does at the end of a piece.
pub fn clean_char(c: char) -> Option<char> {
    match c {
        '\u{a0}' | '\r' | '\n' => Some(' '),
        '\u{ad}' | '\u{200b}' | '\u{feff}' => None,
        '\t' => Some('\t'),
        c if c.is_control() => None,
        c => Some(c),
    }
}

/// XML whitespace, the S production of XML 1.0: the only characters an
/// `xml:space` contract governs. Everything else, a no-break space included,
/// is character data.
pub fn is_xml_space(c: char) -> bool {
    matches!(c, ' ' | '\t' | '\r' | '\n')
}

/// Collapse whitespace runs to single spaces.
pub fn collapse_ws(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut prev_space = false;
    for c in text.chars() {
        if c.is_whitespace() {
            if !prev_space {
                out.push(' ');
            }
            prev_space = true;
        } else {
            out.push(c);
            prev_space = false;
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::clean_text;

    #[test]
    fn join_controls_preserved() {
        assert_eq!(clean_text("می\u{200c}خواهم"), "می\u{200c}خواهم");
        assert_eq!(clean_text("👨\u{200d}👩\u{200d}👧"), "👨\u{200d}👩\u{200d}👧");
    }

    #[test]
    fn layout_invisibles_stripped() {
        assert_eq!(clean_text("a\u{ad}b\u{200b}c\u{feff}d\u{a0}e"), "abcd e");
    }
}
