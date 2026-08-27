//! WordprocessingML style table.
//!
//! Bold/italic/strike are *toggle properties* (ECMA-376 §17.7.3): within the
//! style hierarchy a `true` specification toggles the inherited value and a
//! `false` specification leaves it unchanged, so the style layers contribute
//! a true-count *parity* XORed over the `docDefaults` base. Direct run
//! formatting is absolute on/off.

use crate::error::ConvertError;
use crate::model::Style;
use crate::package::xml::{Element, ns};
use crate::shared::blockstyle::{self, BlockStyle};
use crate::shared::chain::StyleChains;
use crate::shared::delta::StyleDelta;
use std::cell::RefCell;
use std::collections::HashMap;

/// Per-property parity of `true` toggle specifications in a style chain.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Toggles {
    pub bold: bool,
    pub italic: bool,
    pub strike: bool,
}

impl Toggles {
    pub fn xor(self, other: Toggles) -> Toggles {
        Toggles {
            bold: self.bold ^ other.bold,
            italic: self.italic ^ other.italic,
            strike: self.strike ^ other.strike,
        }
    }

    pub fn apply_over(self, base: Style) -> Style {
        Style {
            bold: base.bold ^ self.bold,
            italic: base.italic ^ self.italic,
            strike: base.strike ^ self.strike,
            underline: base.underline,
            code: base.code,
        }
    }
}

/// Everything a style's `basedOn` chain decides, resolved in one walk and
/// cached per style id: every paragraph and run asks the same questions of
/// the same handful of styles.
#[derive(Clone, Copy, Default)]
struct Facts {
    /// Parity of `true` toggle specifications over the whole chain.
    toggles: Toggles,
    /// Nearest heading specification; the inner `None` is the explicit off
    /// value (`outlineLvl` 9), which stops inheritance.
    heading: Option<Option<u8>>,
    /// Nearest block container named by a style name.
    block: Option<BlockStyle>,
    /// Nearest `numPr`/`numId`.
    num_id: Option<u64>,
}

pub struct Styles<'a> {
    chains: StyleChains<'a, Element>,
    /// Resolved chain facts per style id, keyed by the interned id.
    facts: RefCell<HashMap<&'a str, Facts>>,
    /// docDefaults as absolute values (the base the toggles flip over).
    pub doc_defaults: Style,
}

impl<'a> Styles<'a> {
    pub fn parse_opt(root: Option<&'a Element>) -> Styles<'a> {
        match root {
            Some(root) => Styles::parse(root),
            None => Styles {
                chains: StyleChains::default(),
                facts: RefCell::new(HashMap::new()),
                doc_defaults: Style::PLAIN,
            },
        }
    }

    pub fn parse(root: &'a Element) -> Styles<'a> {
        let mut chains = StyleChains::default();
        for style in root.find_all(ns::W, "style") {
            if let Some(id) = style.attr(ns::W, "styleId") {
                let parent = style.find(ns::W, "basedOn").and_then(|e| e.attr(ns::W, "val"));
                chains.insert(id, style, parent);
            }
        }
        let doc_defaults = root
            .find(ns::W, "docDefaults")
            .and_then(|d| d.find(ns::W, "rPrDefault"))
            .and_then(|d| d.find(ns::W, "rPr"))
            .map(|rpr| rpr_delta(rpr).resolve())
            .unwrap_or(Style::PLAIN);
        Styles { chains, facts: RefCell::new(HashMap::new()), doc_defaults }
    }

    /// Everything a style's chain decides, resolved once per style id. The
    /// chain is walked whole (the toggle parity needs every layer), so one
    /// walk answers every question and the memo makes repeat asks a lookup.
    fn facts(&self, id: &str) -> Result<Facts, ConvertError> {
        let Some(key) = self.chains.key(id) else {
            return Ok(Facts::default());
        };
        if let Some(hit) = self.facts.borrow().get(key) {
            return Ok(*hit);
        }
        let mut facts = Facts::default();
        self.chains.walk::<()>(key, |style| {
            let name = style.find(ns::W, "name").and_then(|e| e.attr(ns::W, "val"));
            if let Some(rpr) = style.find(ns::W, "rPr") {
                facts.toggles = facts.toggles.xor(Toggles {
                    bold: on_off(rpr, "b") == Some(true),
                    italic: on_off(rpr, "i") == Some(true),
                    strike: on_off(rpr, "strike") == Some(true)
                        || on_off(rpr, "dstrike") == Some(true),
                });
            }
            if facts.heading.is_none() {
                facts.heading = heading_from(style, name.unwrap_or(""));
            }
            if facts.block.is_none() {
                facts.block = name.and_then(blockstyle::from_style_name);
            }
            if facts.num_id.is_none() {
                facts.num_id = style
                    .find(ns::W, "pPr")
                    .and_then(|ppr| ppr.find(ns::W, "numPr"))
                    .and_then(|numpr| numpr.find(ns::W, "numId"))
                    .and_then(|e| e.attr(ns::W, "val"))
                    .and_then(|v| v.parse().ok());
            }
            None
        })?;
        self.facts.borrow_mut().insert(key, facts);
        Ok(facts)
    }

    /// The parity of `true` toggle specifications along a style's `basedOn`
    /// chain. A `false` in a style leaves the inherited value unchanged.
    pub fn run_toggles(&self, id: &str) -> Result<Toggles, ConvertError> {
        Ok(self.facts(id)?.toggles)
    }

    /// Heading level a paragraph style resolves to, from its name
    /// (`heading N`, `Title`) or an `outlineLvl`, inherited through
    /// `basedOn`. Tri-state: `Some(None)` when the nearest specification is
    /// the explicit off value (`outlineLvl` 9), which stops inheritance.
    pub fn heading_level(&self, id: &str) -> Result<Option<Option<u8>>, ConvertError> {
        Ok(self.facts(id)?.heading)
    }

    /// The block container a paragraph style names, inherited through
    /// `basedOn` (Word's `Quote`, Pandoc's `Source Code`, ...).
    pub fn block_style(&self, id: &str) -> Result<Option<BlockStyle>, ConvertError> {
        Ok(self.facts(id)?.block)
    }

    /// The `numId` a paragraph style contributes, inherited through
    /// `basedOn`. An `ilvl` inside a style's `numPr` is ignored per ECMA-376
    /// §17.3.1.19 - the effective level comes from the abstract levels'
    /// `w:pStyle` bindings ([`Styles::style_numbering_level`]).
    pub fn style_num_pr(&self, id: &str) -> Result<Option<u64>, ConvertError> {
        Ok(self.facts(id)?.num_id)
    }

    /// The numbering level a paragraph style binds to: the first style along
    /// the `basedOn` chain (child first) that one of the instance's abstract
    /// levels references via `w:pStyle`.
    pub fn style_numbering_level(
        &self,
        id: &str,
        instance: &crate::formats::docx::numbering::Instance,
    ) -> Result<Option<usize>, ConvertError> {
        self.chains.walk(id, |style| {
            let style_id = style.attr(ns::W, "styleId")?;
            instance.style_level(style_id)
        })
    }

    /// The `numId` referenced by a numbering style's own `numPr`
    /// (`numStyleLink` contract), without inheritance.
    pub fn direct_num_id(&self, id: &str) -> Option<u64> {
        let style = self.chains.definition(id)?;
        style
            .find(ns::W, "pPr")?
            .find(ns::W, "numPr")?
            .find(ns::W, "numId")?
            .attr(ns::W, "val")?
            .parse()
            .ok()
    }
}

/// One style's own heading specification: its name (`heading N`, `Title`,
/// matched case-insensitively without allocating) or its `outlineLvl`.
fn heading_from(style: &Element, name: &str) -> Option<Option<u8>> {
    if let Some(prefix) = name.get(..8)
        && prefix.eq_ignore_ascii_case("heading ")
        && let Ok(level) = name[8..].trim().parse::<u8>()
    {
        return Some(Some(level));
    }
    if name.eq_ignore_ascii_case("title") {
        return Some(Some(1));
    }
    let level = style
        .find(ns::W, "pPr")?
        .find(ns::W, "outlineLvl")?
        .attr(ns::W, "val")?
        .parse::<u8>()
        .ok()?;
    Some(if level < 9 { Some(level + 1) } else { None })
}

/// A `w:rPr` element as a tri-state delta - used only for *direct* run
/// formatting, where specifications are absolute on/off.
pub fn rpr_delta(rpr: &Element) -> StyleDelta {
    let (s, d) = (on_off(rpr, "strike"), on_off(rpr, "dstrike"));
    StyleDelta {
        bold: on_off(rpr, "b"),
        italic: on_off(rpr, "i"),
        strike: if s.is_some() || d.is_some() {
            Some(s.unwrap_or(false) || d.unwrap_or(false))
        } else {
            None
        },
        underline: rpr
            .find(ns::W, "u")
            .map(|underline| underline.attr(ns::W, "val") != Some("none")),
        code: None,
    }
}

/// ST_OnOff: `1`/`true`/`on` (or no value) are true; `0`/`false`/`off` are
/// false; an absent element is unspecified.
pub fn on_off(parent: &Element, name: &str) -> Option<bool> {
    let elem = parent.find(ns::W, name)?;
    Some(!matches!(elem.attr(ns::W, "val"), Some("0" | "false" | "off" | "none")))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::package::xml::parse_xml;

    // parse_xml returns a synthetic root wrapping the document element.
    fn parse(doc: &str) -> Element {
        parse_xml(doc.as_bytes()).unwrap()
    }

    #[test]
    fn on_off_covers_the_full_value_space() {
        for (xml, expect) in [
            (r#"<w:b/>"#, Some(true)),
            (r#"<w:b w:val="1"/>"#, Some(true)),
            (r#"<w:b w:val="true"/>"#, Some(true)),
            (r#"<w:b w:val="on"/>"#, Some(true)),
            (r#"<w:b w:val="0"/>"#, Some(false)),
            (r#"<w:b w:val="false"/>"#, Some(false)),
            (r#"<w:b w:val="off"/>"#, Some(false)),
            ("", None),
        ] {
            let root = parse(&format!(
                r#"<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{xml}</w:rPr>"#
            ));
            let rpr = root.find(ns::W, "rPr").unwrap();
            assert_eq!(on_off(rpr, "b"), expect, "for {xml:?}");
        }
    }

    #[test]
    fn toggles_flip_the_base_and_double_flips_cancel() {
        let base = Style { bold: true, ..Style::PLAIN };
        let flip = Toggles { bold: true, ..Default::default() };
        assert!(!flip.apply_over(base).bold);
        assert!(flip.xor(flip).apply_over(base).bold);
    }

    #[test]
    fn style_false_contributes_nothing_to_parity() {
        let styles_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="character" w:styleId="NotBold"><w:rPr><w:b w:val="0"/></w:rPr></w:style>
            <w:style w:type="character" w:styleId="Flip"><w:basedOn w:val="NotBold"/><w:rPr><w:b/></w:rPr></w:style>
        </w:styles>"#;
        let root = parse(styles_xml);
        let styles = Styles::parse(root.find(ns::W, "styles").unwrap());
        assert_eq!(styles.run_toggles("NotBold").unwrap(), Toggles::default());
        assert!(styles.run_toggles("Flip").unwrap().bold);
    }
}
