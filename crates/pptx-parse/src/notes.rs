//! Speaker notes parsing and write-back.

use crate::PptxError;
use crate::relationships::{Relationship, relationship_types};
use crate::xml::{ParseBudget, XmlElement, XmlNode, parse_xml, serialize_xml};

pub(crate) const CT_NOTES_SLIDE: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";

const NS_A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NS_P: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";

pub(crate) fn slide_notes_part(relationships: &[Relationship]) -> Option<String> {
    relationships
        .iter()
        .find(|relationship| relationship.is_type(relationship_types::NOTES_SLIDE))
        .and_then(|relationship| relationship.resolved_target.clone())
}

/// Reads speaker notes as plain text.
#[cfg(test)]
pub(crate) fn parse_notes_text(
    bytes: &[u8],
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<String, PptxError> {
    Ok(notes_text(&parse_xml(bytes, part, budget)?))
}

/// A parsed notes page's speaker notes as plain text.
pub(crate) fn notes_text(root: &XmlElement) -> String {
    let Some(tree) = root.child("cSld").and_then(|common| common.child("spTree")) else {
        return String::new();
    };
    let Some(body) = notes_body_shape(tree).and_then(|shape| shape.child("txBody")) else {
        return String::new();
    };
    body.children_named("p")
        .map(|paragraph| {
            paragraph
                .children
                .iter()
                .filter_map(|node| match node {
                    XmlNode::Element(element) => match element.local_name() {
                        "r" | "fld" => Some(
                            element
                                .children_named("t")
                                .map(XmlElement::text_content)
                                .collect::<String>(),
                        ),
                        "br" => Some("\n".to_owned()),
                        _ => None,
                    },
                    _ => None,
                })
                .collect::<String>()
        })
        .collect::<Vec<_>>()
        .join("\n")
}

fn notes_body_shape(tree: &XmlElement) -> Option<&XmlElement> {
    tree.children_named("sp").find(|shape| is_notes_body(shape))
}

fn is_notes_body(shape: &XmlElement) -> bool {
    shape
        .child("nvSpPr")
        .and_then(|nv| nv.child("nvPr"))
        .and_then(|nv_pr| nv_pr.child("ph"))
        .is_some_and(|ph| ph.attribute("type") == Some("body"))
}

/// Replaces notes text while preserving other notes-page content.
pub(crate) fn patch_notes_xml(
    bytes: &[u8],
    part: &str,
    text: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<Vec<u8>, PptxError> {
    let mut root = parse_xml(bytes, part, budget)?;
    let tree = match root
        .child_mut("cSld")
        .and_then(|common| common.child_mut("spTree"))
    {
        Some(tree) => tree,
        None => {
            return Err(PptxError::Write {
                part: part.to_owned(),
                message: "notes slide has no shape tree".to_owned(),
            });
        }
    };
    let shape_id = next_shape_id(tree);
    let existing = tree.children.iter_mut().find_map(|child| match child {
        XmlNode::Element(element) if element.local_name() == "sp" && is_notes_body(element) => {
            Some(element)
        }
        _ => None,
    });
    match existing {
        Some(shape) => {
            let body = match shape.child_mut("txBody") {
                Some(body) => body,
                None => {
                    shape.children.push(XmlNode::Element(notes_text_body("")));
                    shape.child_mut("txBody").expect("just inserted")
                }
            };
            let paragraphs: Vec<_> = body.children_named("p").cloned().collect();
            body.children.retain(
                |child| !matches!(child, XmlNode::Element(element) if element.local_name() == "p"),
            );
            let rewritten = edited_paragraphs(&paragraphs, text).unwrap_or_else(|| {
                text.split('\n')
                    .enumerate()
                    .map(|(index, line)| {
                        match paragraphs.get(index).or_else(|| paragraphs.last()) {
                            Some(paragraph) => replace_notes_paragraph(paragraph.clone(), line),
                            None => notes_paragraph(line),
                        }
                    })
                    .collect()
            });
            body.children
                .extend(rewritten.into_iter().map(XmlNode::Element));
        }
        None => tree
            .children
            .push(XmlNode::Element(notes_body_shape_xml(text, shape_id))),
    }
    Ok(serialize_xml(&root))
}

/// Mints a minimal notes slide.
pub(crate) fn notes_slide_xml(text: &str) -> Vec<u8> {
    let tree = XmlElement::new("p:spTree")
        .with_child(
            XmlElement::new("p:nvGrpSpPr")
                .with_child(
                    XmlElement::new("p:cNvPr")
                        .with_attribute("id", "1")
                        .with_attribute("name", ""),
                )
                .with_child(XmlElement::new("p:cNvGrpSpPr"))
                .with_child(XmlElement::new("p:nvPr")),
        )
        .with_child(XmlElement::new("p:grpSpPr"))
        .with_child(notes_body_shape_xml(text, 2));
    let root = XmlElement::new("p:notes")
        .with_attribute("xmlns:a", NS_A)
        .with_attribute("xmlns:p", NS_P)
        .with_child(XmlElement::new("p:cSld").with_child(tree));
    serialize_xml(&root)
}

/// A `<p:sp>` body placeholder shape carrying `text` as its paragraphs.
fn notes_body_shape_xml(text: &str, id: u64) -> XmlElement {
    XmlElement::new("p:sp")
        .with_attribute("xmlns:p", NS_P)
        .with_attribute("xmlns:a", NS_A)
        .with_child(
            XmlElement::new("p:nvSpPr")
                .with_child(
                    XmlElement::new("p:cNvPr")
                        .with_attribute("id", id.to_string())
                        .with_attribute("name", "Notes Placeholder"),
                )
                .with_child(
                    XmlElement::new("p:cNvSpPr")
                        .with_child(XmlElement::new("a:spLocks").with_attribute("noGrp", "1")),
                )
                .with_child(
                    XmlElement::new("p:nvPr").with_child(
                        XmlElement::new("p:ph")
                            .with_attribute("type", "body")
                            .with_attribute("idx", "1"),
                    ),
                ),
        )
        .with_child(
            XmlElement::new("p:spPr").with_child(
                XmlElement::new("a:xfrm")
                    .with_child(
                        XmlElement::new("a:off")
                            .with_attribute("x", "685800")
                            .with_attribute("y", "4351338"),
                    )
                    .with_child(
                        XmlElement::new("a:ext")
                            .with_attribute("cx", "5486400")
                            .with_attribute("cy", "3200400"),
                    ),
            ),
        )
        .with_child(notes_text_body(text))
}

fn next_shape_id(element: &XmlElement) -> u64 {
    element
        .children
        .iter()
        .filter_map(|node| match node {
            XmlNode::Element(child) => Some(next_shape_id(child)),
            _ => None,
        })
        .chain(
            (element.local_name() == "cNvPr")
                .then(|| {
                    element
                        .attribute("id")
                        .and_then(|id| id.parse::<u32>().ok())
                        .map(|id| u64::from(id) + 1)
                })
                .flatten(),
        )
        .max()
        .unwrap_or(1)
}

fn notes_text_body(text: &str) -> XmlElement {
    let mut body = XmlElement::new("p:txBody")
        .with_attribute("xmlns:p", NS_P)
        .with_attribute("xmlns:a", NS_A)
        .with_child(XmlElement::new("a:bodyPr"))
        .with_child(XmlElement::new("a:lstStyle"));
    for line in text.split('\n') {
        body = body.with_child(notes_paragraph(line));
    }
    body
}

fn notes_paragraph(text: &str) -> XmlElement {
    XmlElement::new("a:p")
        .with_attribute("xmlns:a", NS_A)
        .with_child(
            XmlElement::new("a:r").with_child(XmlElement::new("a:t").with_text(text.to_owned())),
        )
}

/// Edits a notes text diff keeps apart at most; past it the text is laid over the runs as is.
const MAX_NOTES_EDITS: usize = 2048;

/// Where a character of the notes' text comes from.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Origin {
    /// A run's or field's character, or a soft break: the paragraph's child at `child`.
    Child { paragraph: usize, child: usize },
    /// The break after paragraph `paragraph`.
    End(usize),
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Edit {
    Keep,
    Delete,
    Insert,
}

/// The paragraphs `text` makes from `paragraphs`, each kept character in the run, field or break
/// it came from and new text in the run of the text it replaces or follows; `None` when the text
/// changed too much to tell.
fn edited_paragraphs(paragraphs: &[XmlElement], text: &str) -> Option<Vec<XmlElement>> {
    let mut old = Vec::new();
    for (index, paragraph) in paragraphs.iter().enumerate() {
        if index > 0 {
            old.push(('\n', Origin::End(index - 1)));
        }
        for (child, node) in paragraph.children.iter().enumerate() {
            let XmlNode::Element(element) = node else {
                continue;
            };
            let origin = Origin::Child {
                paragraph: index,
                child,
            };
            match element.local_name() {
                "r" | "fld" => old.extend(run_text(element).chars().map(|ch| (ch, origin))),
                "br" => old.push(('\n', origin)),
                _ => {}
            }
        }
    }
    if paragraphs.is_empty() {
        return None;
    }
    let new: Vec<char> = text.chars().collect();
    let characters: Vec<char> = old.iter().map(|(ch, _)| *ch).collect();
    let script = edit_script(&characters, &new, MAX_NOTES_EDITS)?;
    let mut writer = NotesWriter {
        paragraphs,
        done: Vec::new(),
        template: 0,
        pieces: Vec::new(),
        style: None,
    };
    let (mut from, mut to) = (0, 0);
    for edit in script {
        match edit {
            Edit::Keep | Edit::Delete => {
                let (ch, origin) = old[from];
                from += 1;
                let kept = edit == Edit::Keep;
                if kept {
                    to += 1;
                }
                match origin {
                    Origin::End(paragraph) if kept => writer.next_paragraph(paragraph + 1),
                    Origin::End(_) => {}
                    Origin::Child { paragraph, child } => {
                        let element = child_element(&paragraphs[paragraph], child);
                        if element.local_name() == "br" {
                            if kept {
                                writer.pieces.push(Piece::Element(element.clone()));
                            }
                        } else {
                            writer.style = Some((paragraph, child));
                            if kept {
                                writer.push(ch, (paragraph, child));
                            } else {
                                writer.broken(paragraph, child);
                            }
                        }
                    }
                }
            }
            Edit::Insert => {
                let ch = new[to];
                to += 1;
                if ch == '\n' {
                    let style = writer.style;
                    writer.next_paragraph(writer.template);
                    writer.style = style;
                    continue;
                }
                match writer
                    .style
                    .or_else(|| first_run(&paragraphs[writer.template], writer.template))
                {
                    Some(origin) => {
                        writer.broken(origin.0, origin.1);
                        writer.push(ch, origin);
                    }
                    None => writer.push_bare(ch),
                }
            }
        }
    }
    writer.finish_paragraph();
    Some(writer.done)
}

fn run_text(element: &XmlElement) -> String {
    element
        .children_named("t")
        .map(XmlElement::text_content)
        .collect()
}

fn child_element(paragraph: &XmlElement, child: usize) -> &XmlElement {
    match &paragraph.children[child] {
        XmlNode::Element(element) => element,
        XmlNode::Text(_) => unreachable!("origins name elements"),
    }
}

fn first_run(paragraph: &XmlElement, index: usize) -> Option<(usize, usize)> {
    paragraph.children.iter().position(|node| {
        matches!(node, XmlNode::Element(element) if matches!(element.local_name(), "r" | "fld"))
    }).map(|child| (index, child))
}

enum Piece {
    /// Text kept in, or written into, the run or field at `origin`; `whole` while a field
    /// keeps every character and nothing new.
    Text {
        origin: (usize, usize),
        text: String,
        whole: bool,
    },
    Bare(String),
    Element(XmlElement),
}

struct NotesWriter<'a> {
    paragraphs: &'a [XmlElement],
    done: Vec<XmlElement>,
    template: usize,
    pieces: Vec<Piece>,
    style: Option<(usize, usize)>,
}

impl NotesWriter<'_> {
    fn push(&mut self, ch: char, origin: (usize, usize)) {
        if let Some(Piece::Text {
            origin: last, text, ..
        }) = self.pieces.last_mut()
            && *last == origin
        {
            text.push(ch);
            return;
        }
        let whole = !self.pieces.iter().any(
            |piece| matches!(piece, Piece::Text { origin: earlier, .. } if *earlier == origin),
        );
        self.pieces.push(Piece::Text {
            origin,
            text: ch.to_string(),
            whole,
        });
    }

    fn push_bare(&mut self, ch: char) {
        if let Some(Piece::Bare(text)) = self.pieces.last_mut() {
            text.push(ch);
        } else {
            self.pieces.push(Piece::Bare(ch.to_string()));
        }
    }

    /// Marks the field at `paragraph`, `child` as no longer whole.
    fn broken(&mut self, paragraph: usize, child: usize) {
        for piece in &mut self.pieces {
            if let Piece::Text { origin, whole, .. } = piece
                && *origin == (paragraph, child)
            {
                *whole = false;
            }
        }
        if !self.pieces.iter().any(
            |piece| matches!(piece, Piece::Text { origin, .. } if *origin == (paragraph, child)),
        ) {
            self.pieces.push(Piece::Text {
                origin: (paragraph, child),
                text: String::new(),
                whole: false,
            });
        }
    }

    fn next_paragraph(&mut self, template: usize) {
        self.finish_paragraph();
        self.template = template.min(self.paragraphs.len() - 1);
        self.style = None;
    }

    fn finish_paragraph(&mut self) {
        let mut paragraph = self.paragraphs[self.template].clone();
        paragraph.children.retain(|child| {
            !matches!(child, XmlNode::Element(element) if matches!(element.local_name(), "r" | "fld" | "br"))
        });
        let mut nodes = Vec::new();
        for piece in std::mem::take(&mut self.pieces) {
            let element = match piece {
                Piece::Element(element) => element,
                Piece::Bare(text) => XmlElement::new("a:r")
                    .with_attribute("xmlns:a", NS_A)
                    .with_child(
                        XmlElement::new("a:t")
                            .with_attribute("xmlns:a", NS_A)
                            .with_text(text),
                    ),
                Piece::Text { text, .. } if text.is_empty() => continue,
                Piece::Text {
                    origin: (index, child),
                    text,
                    whole,
                } => {
                    let source = child_element(&self.paragraphs[index], child);
                    if source.local_name() == "fld" && whole && text == run_text(source) {
                        source.clone()
                    } else {
                        retexted_run(source, text)
                    }
                }
            };
            nodes.push(XmlNode::Element(element));
        }
        let position = paragraph
            .children
            .iter()
            .position(|child| {
                matches!(child, XmlNode::Element(element) if element.local_name() == "endParaRPr")
            })
            .unwrap_or(paragraph.children.len());
        paragraph.children.splice(position..position, nodes);
        self.done.push(paragraph);
    }
}

/// A copy of the run or field `source` as a run holding `text`.
fn retexted_run(source: &XmlElement, text: String) -> XmlElement {
    let mut run = source.clone();
    if source.local_name() == "fld" {
        let prefix = source.name.strip_suffix("fld").unwrap_or("a:");
        run = XmlElement::new(format!("{prefix}r"));
        run.children = source
            .children
            .iter()
            .filter(
                |child| matches!(child, XmlNode::Element(element) if element.local_name() == "rPr"),
            )
            .cloned()
            .collect();
        let mut t = XmlElement::new(format!("{prefix}t"));
        t.children.push(XmlNode::Text(text));
        run.children.push(XmlNode::Element(t));
        return run;
    }
    let mut placed = false;
    run.children.retain_mut(|child| match child {
        XmlNode::Element(element) if element.local_name() == "t" => {
            if placed {
                return false;
            }
            element.children = vec![XmlNode::Text(text.clone())];
            placed = true;
            true
        }
        _ => true,
    });
    if !placed {
        run.children.push(XmlNode::Element(
            XmlElement::new("a:t")
                .with_attribute("xmlns:a", NS_A)
                .with_text(text),
        ));
    }
    run
}

/// The shortest edits from `old` to `new` that keep characters, delete them or insert them, or
/// `None` past `max_edits`.
fn edit_script(old: &[char], new: &[char], max_edits: usize) -> Option<Vec<Edit>> {
    let prefix = old.iter().zip(new).take_while(|(a, b)| a == b).count();
    let suffix = old[prefix..]
        .iter()
        .rev()
        .zip(new[prefix..].iter().rev())
        .take_while(|(a, b)| a == b)
        .count();
    let (a, b) = (
        &old[prefix..old.len() - suffix],
        &new[prefix..new.len() - suffix],
    );
    let mut script = vec![Edit::Keep; prefix];
    script.extend(myers(a, b, max_edits)?);
    script.extend(std::iter::repeat_n(Edit::Keep, suffix));
    Some(script)
}

fn myers(a: &[char], b: &[char], max_edits: usize) -> Option<Vec<Edit>> {
    let (n, m) = (i32::try_from(a.len()).ok()?, i32::try_from(b.len()).ok()?);
    let limit = n.saturating_add(m).min(i32::try_from(max_edits).ok()?);
    let offset = limit + 1;
    let mut v = vec![0i32; (2 * offset + 1) as usize];
    let mut trace: Vec<Vec<i32>> = Vec::new();
    let at = |k: i32| (k + offset) as usize;
    for d in 0..=limit {
        trace.push(v[at(-d - 1)..=at(d + 1)].to_vec());
        let mut k = -d;
        while k <= d {
            let mut x = if k == -d || (k != d && v[at(k - 1)] < v[at(k + 1)]) {
                v[at(k + 1)]
            } else {
                v[at(k - 1)] + 1
            };
            let mut y = x - k;
            while x < n && y < m && a[x as usize] == b[y as usize] {
                x += 1;
                y += 1;
            }
            v[at(k)] = x;
            if x >= n && y >= m {
                return Some(backtrack(&trace, n, m));
            }
            k += 2;
        }
    }
    None
}

fn backtrack(trace: &[Vec<i32>], n: i32, m: i32) -> Vec<Edit> {
    let mut script = Vec::new();
    let (mut x, mut y) = (n, m);
    for (d, v) in trace.iter().enumerate().rev() {
        let d = d as i32;
        let get = |k: i32| v[(k + d + 1) as usize];
        let k = x - y;
        let previous = if k == -d || (k != d && get(k - 1) < get(k + 1)) {
            k + 1
        } else {
            k - 1
        };
        let previous_x = get(previous);
        let previous_y = previous_x - previous;
        while x > previous_x && y > previous_y {
            script.push(Edit::Keep);
            x -= 1;
            y -= 1;
        }
        if d > 0 {
            script.push(if x == previous_x {
                Edit::Insert
            } else {
                Edit::Delete
            });
        }
        x = previous_x;
        y = previous_y;
    }
    script.reverse();
    script
}

fn replace_notes_paragraph(mut paragraph: XmlElement, text: &str) -> XmlElement {
    let mut runs: Vec<_> = paragraph.children_named("r").cloned().collect();
    if runs.is_empty() {
        runs.push(XmlElement::new("a:r").with_attribute("xmlns:a", NS_A));
    }
    paragraph.children.retain(|child| {
        !matches!(child, XmlNode::Element(element) if matches!(element.local_name(), "r" | "fld" | "br"))
    });
    let run_count = runs.len();
    let mut remaining = text.chars().peekable();
    let mut replacements = Vec::with_capacity(run_count);
    for (index, mut run) in runs.into_iter().enumerate() {
        let count = if index + 1 == run_count {
            usize::MAX
        } else {
            run.children_named("t")
                .map(|text| text.text_content().chars().count())
                .sum()
        };
        let text: String = remaining.by_ref().take(count).collect();
        run.children.retain(
            |child| !matches!(child, XmlNode::Element(element) if element.local_name() == "t"),
        );
        run.children.push(XmlNode::Element(
            XmlElement::new("a:t")
                .with_attribute("xmlns:a", NS_A)
                .with_text(text),
        ));
        replacements.push(XmlNode::Element(run));
    }
    let position = paragraph.children.iter().position(|child| {
        matches!(child, XmlNode::Element(element) if element.local_name() == "endParaRPr")
    }).unwrap_or(paragraph.children.len());
    paragraph.children.splice(position..position, replacements);
    paragraph
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xml::ParseLimits;

    fn budget(limits: &ParseLimits) -> ParseBudget<'_> {
        ParseBudget::new(limits)
    }

    const EXISTING: &[u8] = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="3" name="Slide Image Placeholder"/><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old line</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>"#;

    #[test]
    fn parses_body_placeholder_text() {
        let limits = ParseLimits::default();
        let mut budget = budget(&limits);
        let text = parse_notes_text(EXISTING, "ppt/notesSlides/notesSlide1.xml", &mut budget)
            .expect("parse");
        assert_eq!(text, "Old line");
    }

    #[test]
    fn parses_multi_paragraph_text() {
        let bytes = br#"<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Line one</a:t></a:r></a:p><a:p><a:r><a:t>Line two</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>"#;
        let limits = ParseLimits::default();
        let mut budget = budget(&limits);
        let text =
            parse_notes_text(bytes, "ppt/notesSlides/notesSlide1.xml", &mut budget).expect("parse");
        assert_eq!(text, "Line one\nLine two");
    }

    #[test]
    fn missing_body_placeholder_is_empty() {
        let bytes = br#"<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld></p:notes>"#;
        let limits = ParseLimits::default();
        let mut budget = budget(&limits);
        let text =
            parse_notes_text(bytes, "ppt/notesSlides/notesSlide1.xml", &mut budget).expect("parse");
        assert_eq!(text, "");
    }

    #[test]
    fn patch_preserves_other_shapes_and_replaces_text() {
        let limits = ParseLimits::default();
        let mut budget = budget(&limits);
        let patched = patch_notes_xml(
            EXISTING,
            "ppt/notesSlides/notesSlide1.xml",
            "New line one\nNew line two",
            &mut budget,
        )
        .expect("patch");
        let mut budget = ParseBudget::new(&limits);
        let text = parse_notes_text(&patched, "ppt/notesSlides/notesSlide1.xml", &mut budget)
            .expect("parse patched");
        assert_eq!(text, "New line one\nNew line two");
        let patched_str = String::from_utf8(patched).expect("utf8");
        assert!(patched_str.contains("Slide Image Placeholder"));
        assert!(!patched_str.contains("Old line"));
    }

    #[test]
    fn patch_preserves_paragraph_and_run_properties_for_each_line() {
        let properties = r#"<a:pPr algn="r" lvl="2" marL="3000" indent="-1000"><a:spcBef><a:spcPts val="500"/></a:spcBef><a:buNone/></a:pPr>"#;
        let end = r#"<a:endParaRPr lang="de-DE" sz="1700"/>"#;
        let source = String::from_utf8(EXISTING.to_vec()).unwrap().replace(
            "<a:p><a:r><a:t>Old line</a:t></a:r></a:p>",
            &format!("<a:p>{properties}<a:r><a:rPr b=\"1\"/><a:t>Old </a:t></a:r><a:r><a:rPr i=\"1\"/><a:t>line</a:t></a:r>{end}</a:p>"),
        );
        let limits = ParseLimits::default();
        let patched = patch_notes_xml(
            source.as_bytes(),
            "notes.xml",
            "New 😀 text\nExtra line",
            &mut budget(&limits),
        )
        .unwrap();
        assert_eq!(
            parse_notes_text(&patched, "notes.xml", &mut budget(&limits)).unwrap(),
            "New 😀 text\nExtra line"
        );
        let xml = String::from_utf8(patched).unwrap();
        for markup in [
            "algn=\"r\"",
            "lvl=\"2\"",
            "marL=\"3000\"",
            "indent=\"-1000\"",
            "<a:buNone/>",
            end,
            "<a:rPr b=\"1\"/>",
        ] {
            assert_eq!(xml.matches(markup).count(), 2, "{markup}");
        }
        assert!(xml.contains("<a:rPr i=\"1\"/><a:t>line</a:t>"), "{xml}");
    }

    #[test]
    fn a_changed_word_keeps_the_runs_breaks_and_fields_around_it() {
        let paragraphs = concat!(
            r#"<a:p><a:pPr algn="ctr"/><a:r><a:rPr b="1"/><a:t>Bold cat</a:t></a:r>"#,
            r#"<a:r><a:rPr i="1"/><a:t> and italic cat</a:t></a:r><a:endParaRPr sz="1200"/></a:p>"#,
            r#"<a:p><a:r><a:rPr u="sng"/><a:t>cat</a:t></a:r><a:br><a:rPr/></a:br>"#,
            r#"<a:fld id="{F}" type="slidenum"><a:rPr/><a:t>3</a:t></a:fld>"#,
            r#"<a:r><a:rPr sz="900"/><a:t> last cat</a:t></a:r></a:p>"#,
        );
        let source = String::from_utf8(EXISTING.to_vec())
            .unwrap()
            .replace("<a:p><a:r><a:t>Old line</a:t></a:r></a:p>", paragraphs);
        let limits = ParseLimits::default();
        let before =
            parse_notes_text(source.as_bytes(), "notes.xml", &mut budget(&limits)).unwrap();
        assert_eq!(before, "Bold cat and italic cat\ncat\n3 last cat");
        let after = before.replace("cat", "elephant");
        let patched =
            patch_notes_xml(source.as_bytes(), "notes.xml", &after, &mut budget(&limits)).unwrap();
        assert_eq!(
            parse_notes_text(&patched, "notes.xml", &mut budget(&limits)).unwrap(),
            after
        );
        let xml = String::from_utf8(patched).unwrap();
        for markup in [
            r#"<a:pPr algn="ctr"/><a:r><a:rPr b="1"/><a:t>Bold elephant</a:t></a:r>"#,
            r#"<a:r><a:rPr i="1"/><a:t> and italic elephant</a:t></a:r><a:endParaRPr sz="1200"/>"#,
            r#"<a:r><a:rPr u="sng"/><a:t>elephant</a:t></a:r><a:br><a:rPr/></a:br>"#,
            r#"<a:fld id="{F}" type="slidenum"><a:rPr/><a:t>3</a:t></a:fld>"#,
            r#"<a:r><a:rPr sz="900"/><a:t> last elephant</a:t></a:r></a:p>"#,
        ] {
            assert!(xml.contains(markup), "{markup} in {xml}");
        }
        assert_eq!(xml.matches("<a:p>").count(), 2, "{xml}");
    }

    #[test]
    fn patch_inserts_a_body_placeholder_when_the_part_has_none() {
        let bytes = br#"<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:notes>"#;
        let limits = ParseLimits::default();
        let mut budget = budget(&limits);
        let patched = patch_notes_xml(
            bytes,
            "ppt/notesSlides/notesSlide1.xml",
            "Fresh text",
            &mut budget,
        )
        .expect("patch");
        let mut budget = ParseBudget::new(&limits);
        let text = parse_notes_text(&patched, "ppt/notesSlides/notesSlide1.xml", &mut budget)
            .expect("parse patched");
        assert_eq!(text, "Fresh text");
    }

    #[test]
    fn mints_minimal_valid_part() {
        let bytes = notes_slide_xml("Fresh notes");
        let limits = ParseLimits::default();
        let mut budget = budget(&limits);
        let text = parse_notes_text(&bytes, "ppt/notesSlides/notesSlide1.xml", &mut budget)
            .expect("parse minted");
        assert_eq!(text, "Fresh notes");
    }
    #[test]
    fn reads_soft_breaks_and_fields_without_extension_text() {
        let xml = String::from_utf8(EXISTING.to_vec()).unwrap().replace(
            "<a:r><a:t>Old line</a:t></a:r>",
            "<a:r><a:t>First</a:t></a:r><a:br/><a:fld id=\"field\"><a:t>Second</a:t></a:fld><a:extLst><a:ext>Hidden</a:ext></a:extLst>",
        );
        let limits = ParseLimits::default();
        assert_eq!(
            parse_notes_text(xml.as_bytes(), "notes.xml", &mut budget(&limits)).unwrap(),
            "First\nSecond"
        );
    }

    #[test]
    fn inserting_notes_avoids_shape_id_collisions_and_declares_namespaces() {
        let xml = String::from_utf8(EXISTING.to_vec())
            .unwrap()
            .replace("type=\"body\"", "type=\"sldNum\"")
            .replace("xmlns:p=", "xmlns:ppt=")
            .replace("p:", "ppt:")
            .replace("xmlns:a=", "xmlns:d=")
            .replace("a:", "d:");
        let limits = ParseLimits::default();
        let patched = patch_notes_xml(
            xml.as_bytes(),
            "notes.xml",
            "New notes",
            &mut budget(&limits),
        )
        .unwrap();
        let root = parse_xml(&patched, "notes.xml", &mut budget(&limits)).unwrap();
        let tree = root.child("cSld").unwrap().child("spTree").unwrap();
        let body = notes_body_shape(tree).unwrap();
        assert_eq!(body.attribute("xmlns:p"), Some(NS_P));
        assert_eq!(body.attribute("xmlns:a"), Some(NS_A));
        assert_eq!(
            body.child("nvSpPr")
                .unwrap()
                .child("cNvPr")
                .unwrap()
                .attribute("id"),
            Some("4")
        );
        assert_eq!(
            parse_notes_text(&patched, "notes.xml", &mut budget(&limits)).unwrap(),
            "New notes"
        );
    }

    #[test]
    fn patching_a_placeholder_without_text_adds_required_body_properties() {
        let xml = String::from_utf8(EXISTING.to_vec()).unwrap();
        let start = xml.find("<p:txBody>").unwrap();
        let end = xml.find("</p:txBody>").unwrap() + "</p:txBody>".len();
        let xml = format!("{}{}", &xml[..start], &xml[end..]);
        let limits = ParseLimits::default();
        let patched = patch_notes_xml(
            xml.as_bytes(),
            "notes.xml",
            "New notes",
            &mut budget(&limits),
        )
        .unwrap();
        let root = parse_xml(&patched, "notes.xml", &mut budget(&limits)).unwrap();
        let body = notes_body_shape(root.child("cSld").unwrap().child("spTree").unwrap())
            .unwrap()
            .child("txBody")
            .unwrap();
        assert!(body.child("bodyPr").is_some());
        assert_eq!(body.children_named("p").count(), 1);
    }
}
