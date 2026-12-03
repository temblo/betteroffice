use std::sync::Arc;

use pptx_parse::{Bullet, BulletFont, LineSpacing};
use yrs::types::Attrs;
use yrs::types::text::{Diff, YChange};
use yrs::{Any, Map, Out, Text, Transact};

use crate::model::validate_xml_text;
use crate::paragraph::{ParagraphCascade, effective_paragraph};
use crate::story::{
    BULLET_FONT, INDENT, LINE_SPACING, LINK, MARGIN_LEFT, SPACE_AFTER, SPACE_BEFORE,
    check_text_bounds, out_len, paragraph_projections, paragraph_text_segments, selects_paragraph,
    text_in_range,
};
use crate::{
    DeckSession, EditCtx, EditError, EditResult, HyperlinkTarget, LineSpacingValue,
    ParagraphPropertiesPatch, ParagraphSnapshot, RunLink, StorySnapshot, TextReceipt,
};

pub(crate) const MAX_LIST_LEVEL: u32 = 8;
const MAX_POINTS: f64 = 1_584.0;
const MAX_MULTIPLE: f64 = 132.0;
const MAX_START_AT: u32 = 32_767;
const MAX_HREF_UNITS: usize = 2_048;
const MAX_FONT_CHARS: usize = 128;
/// The hanging indent PowerPoint gives a bulleted paragraph that had none.
const BULLET_HANG_EMU: i64 = 285_750;
/// The hanging indent PowerPoint gives a numbered paragraph that had none.
const NUMBER_HANG_EMU: i64 = 342_900;
/// The step between list levels in PowerPoint's default text styles.
const LEVEL_STEP_EMU: i64 = 457_200;
const MAX_MARGIN_EMU: i64 = 51_206_400;
/// PowerPoint's numbered lists draw their numbers in the theme's heading font.
const NUMBER_FONT: &str = "+mj-lt";

/// `ST_TextAutonumberScheme`.
pub const AUTONUMBER_SCHEMES: [&str; 41] = [
    "alphaLcParenBoth",
    "alphaUcParenBoth",
    "alphaLcParenR",
    "alphaUcParenR",
    "alphaLcPeriod",
    "alphaUcPeriod",
    "arabicParenBoth",
    "arabicParenR",
    "arabicPeriod",
    "arabicPlain",
    "romanLcParenBoth",
    "romanUcParenBoth",
    "romanLcParenR",
    "romanUcParenR",
    "romanLcPeriod",
    "romanUcPeriod",
    "circleNumDbPlain",
    "circleNumWdBlackPlain",
    "circleNumWdWhitePlain",
    "arabicDbPeriod",
    "arabicDbPlain",
    "ea1ChsPeriod",
    "ea1ChsPlain",
    "ea1ChtPeriod",
    "ea1ChtPlain",
    "ea1JpnChsDbPeriod",
    "ea1JpnKorPlain",
    "ea1JpnKorPeriod",
    "arabic1Minus",
    "arabic2Minus",
    "hebrew2Minus",
    "thaiAlphaPeriod",
    "thaiAlphaParenR",
    "thaiAlphaParenBoth",
    "thaiNumPeriod",
    "thaiNumParenR",
    "thaiNumParenBoth",
    "hindiAlphaPeriod",
    "hindiNumPeriod",
    "hindiNumParenR",
    "hindiAlpha1Period",
];

fn invalid(message: impl Into<String>) -> EditError {
    EditError::InvalidText(message.into())
}

fn points(name: &str, value: f64) -> EditResult<()> {
    if value.is_finite() && (0.0..=MAX_POINTS).contains(&value) {
        Ok(())
    } else {
        Err(invalid(format!("{name} must be 0 to {MAX_POINTS} points")))
    }
}

fn validate_font(font: &str) -> EditResult<()> {
    if font.trim().is_empty() || font.chars().count() > MAX_FONT_CHARS {
        return Err(invalid(format!(
            "a bullet font is 1 to {MAX_FONT_CHARS} characters"
        )));
    }
    validate_xml_text(font)
}

pub(crate) fn validate_paragraph_patch(patch: &ParagraphPropertiesPatch) -> EditResult<()> {
    if patch.bullet.is_some() && patch.numbering.is_some() {
        return Err(invalid("set either bullet or numbering, not both"));
    }
    if let Some(Some(bullet)) = &patch.bullet {
        let mut characters = bullet.character.chars();
        let valid = characters
            .next()
            .is_some_and(|character| !character.is_control() && !character.is_whitespace())
            && characters.next().is_none();
        if !valid {
            return Err(invalid("a bullet is one visible character"));
        }
        validate_xml_text(&bullet.character)?;
        if let Some(font) = &bullet.font {
            validate_font(font)?;
        }
    }
    if let Some(Some(numbering)) = &patch.numbering {
        if !AUTONUMBER_SCHEMES.contains(&numbering.scheme.as_str()) {
            return Err(invalid(format!(
                "unrecognized numbering scheme {:?}",
                numbering.scheme
            )));
        }
        if numbering
            .start_at
            .is_some_and(|start| !(1..=MAX_START_AT).contains(&start))
        {
            return Err(invalid(format!("numbering starts at 1 to {MAX_START_AT}")));
        }
    }
    if patch.level.is_some() && patch.level_delta.is_some() {
        return Err(invalid("set either level or levelDelta, not both"));
    }
    if patch.level.is_some_and(|level| level > MAX_LIST_LEVEL) {
        return Err(invalid(format!("a list level is 0 to {MAX_LIST_LEVEL}")));
    }
    let span = MAX_LIST_LEVEL as i32;
    if patch
        .level_delta
        .is_some_and(|delta| !(-span..=span).contains(&delta))
    {
        return Err(invalid(format!("levelDelta is -{span} to {span}")));
    }
    match patch.line_spacing {
        Some(LineSpacingValue::Multiple(multiple))
            if !multiple.is_finite() || multiple <= 0.0 || multiple > MAX_MULTIPLE =>
        {
            return Err(invalid(format!(
                "a line spacing multiple is above 0 and at most {MAX_MULTIPLE}"
            )));
        }
        Some(LineSpacingValue::Points(value)) if value <= 0.0 => {
            return Err(invalid("exact line spacing is above 0 points"));
        }
        Some(LineSpacingValue::Points(value)) => points("line spacing", value)?,
        _ => {}
    }
    if let Some(value) = patch.space_before_pt {
        points("space before", value)?;
    }
    if let Some(value) = patch.space_after_pt {
        points("space after", value)?;
    }
    Ok(())
}

/// What a paragraph's list marker becomes.
enum ListChange {
    Remove,
    Set {
        bullet: Bullet,
        font: BulletFont,
        hang: i64,
    },
}

fn list_change(patch: &ParagraphPropertiesPatch) -> Option<ListChange> {
    match (&patch.bullet, &patch.numbering) {
        (Some(Some(bullet)), _) => Some(ListChange::Set {
            bullet: Bullet::Character {
                value: bullet.character.clone(),
            },
            font: bullet
                .font
                .clone()
                .map_or(BulletFont::FollowText, BulletFont::Typeface),
            hang: BULLET_HANG_EMU,
        }),
        (_, Some(Some(numbering))) => Some(ListChange::Set {
            bullet: Bullet::AutoNumber {
                scheme: numbering.scheme.clone(),
                start_at: numbering.start_at.unwrap_or(1),
                restart: false,
            },
            font: BulletFont::Typeface(NUMBER_FONT.to_owned()),
            hang: NUMBER_HANG_EMU,
        }),
        (Some(None), _) | (_, Some(None)) => Some(ListChange::Remove),
        (None, None) => None,
    }
}

fn json<T: serde::Serialize>(value: &T) -> EditResult<Any> {
    serde_json::to_string(value)
        .map(Any::from)
        .map_err(|error| EditError::Json(error.to_string()))
}

/// One paragraph key a property edit writes; `None` removes it.
type KeyWrite = (usize, &'static str, Option<Any>);

/// The paragraph's own values after `patch`, as pilcrow keys that change.
fn paragraph_writes(
    cascade: &ParagraphCascade<'_>,
    index: usize,
    paragraph: &ParagraphSnapshot,
    patch: &ParagraphPropertiesPatch,
) -> EditResult<Vec<KeyWrite>> {
    let mut next = paragraph.clone();
    let level = match (patch.level, patch.level_delta) {
        (Some(level), _) => level,
        (_, Some(delta)) => (paragraph.level as i32 + delta).clamp(0, MAX_LIST_LEVEL as i32) as u32,
        _ => paragraph.level,
    };
    if level != paragraph.level {
        let before = effective_paragraph(cascade, index, paragraph);
        next.level = level;
        let own_margin = paragraph.margin_left.is_some()
            || cascade
                .primary
                .and_then(|body| body.paragraphs.get(index))
                .is_some_and(|source| source.properties.margin_left.is_some());
        if own_margin {
            let shift = LEVEL_STEP_EMU * (i64::from(level) - i64::from(paragraph.level));
            next.margin_left =
                Some((before.margin_left.unwrap_or_default() + shift).clamp(0, MAX_MARGIN_EMU));
            next.indent = Some(before.indent.unwrap_or_default());
        }
    }
    if let Some(change) = list_change(patch) {
        let current = effective_paragraph(cascade, index, &next);
        let margin = current.margin_left.unwrap_or_default();
        let indent = current.indent.unwrap_or_default();
        match change {
            ListChange::Set { bullet, font, hang } => {
                next.bullet_json = Some(
                    serde_json::to_string(&bullet)
                        .map_err(|error| EditError::Json(error.to_string()))?,
                );
                next.bullet_font = Some(font);
                if indent >= 0 {
                    next.margin_left = Some((margin + hang).clamp(0, MAX_MARGIN_EMU));
                    next.indent = Some(-hang);
                }
            }
            ListChange::Remove => {
                next.bullet_json = Some(
                    serde_json::to_string(&Bullet::None)
                        .map_err(|error| EditError::Json(error.to_string()))?,
                );
                next.bullet_font = None;
                if indent < 0 {
                    next.margin_left = Some((margin + indent).clamp(0, MAX_MARGIN_EMU));
                    next.indent = Some(0);
                }
            }
        }
    }
    if let Some(spacing) = patch.line_spacing {
        next.line_spacing = Some(match spacing {
            LineSpacingValue::Multiple(value) => LineSpacing::Percent { value },
            LineSpacingValue::Points(value) => LineSpacing::Points { value },
        });
    }
    if let Some(value) = patch.space_before_pt {
        next.space_before = Some(LineSpacing::Points { value });
    }
    if let Some(value) = patch.space_after_pt {
        next.space_after = Some(LineSpacing::Points { value });
    }
    let mut writes = Vec::new();
    if next.level != paragraph.level {
        writes.push((index, "level", Some(Any::Number(f64::from(next.level)))));
    }
    if next.bullet_json != paragraph.bullet_json {
        writes.push((index, "bulletJson", next.bullet_json.clone().map(Any::from)));
    }
    if next.bullet_font != paragraph.bullet_font {
        writes.push((
            index,
            BULLET_FONT,
            next.bullet_font.as_ref().map(json).transpose()?,
        ));
    }
    for (key, before, after) in [
        (MARGIN_LEFT, paragraph.margin_left, next.margin_left),
        (INDENT, paragraph.indent, next.indent),
    ] {
        if before != after {
            writes.push((index, key, after.map(|value| Any::Number(value as f64))));
        }
    }
    for (key, before, after) in [
        (LINE_SPACING, paragraph.line_spacing, next.line_spacing),
        (SPACE_BEFORE, paragraph.space_before, next.space_before),
        (SPACE_AFTER, paragraph.space_after, next.space_after),
    ] {
        if before != after {
            writes.push((index, key, after.as_ref().map(json).transpose()?));
        }
    }
    Ok(writes)
}

/// The indices of the paragraphs a range touches, as `selects_paragraph` decides.
pub(crate) fn touched_paragraphs(story: &StorySnapshot, start: u32, end: u32) -> Vec<usize> {
    let start = start.min(story.length.saturating_sub(1));
    let mut paragraph_start = 0;
    let mut touched = Vec::new();
    for (index, paragraph) in story.paragraphs.iter().enumerate() {
        let pilcrow = paragraph_start
            + paragraph
                .runs
                .iter()
                .map(|run| run.text.encode_utf16().count() as u32)
                .sum::<u32>();
        if selects_paragraph(start, end, paragraph_start, pilcrow) {
            touched.push(index);
        }
        paragraph_start = pilcrow + 1;
    }
    touched
}

impl DeckSession {
    fn story_owner(&self, story_id: &str) -> EditResult<(String, String)> {
        let txn = self.doc.transact();
        self.story_owners
            .owner(&txn, story_id)?
            .ok_or_else(|| EditError::StoryNotFound(story_id.to_owned()))
    }

    /// The pilcrow keys [`Self::set_paragraph_properties`] would change.
    pub(crate) fn paragraph_property_writes(
        &self,
        story_id: &str,
        start: u32,
        end: u32,
        patch: &ParagraphPropertiesPatch,
    ) -> EditResult<Vec<KeyWrite>> {
        validate_paragraph_patch(patch)?;
        let story = self.story(story_id)?;
        if start > end || end >= story.length {
            return Err(EditError::OutOfBounds {
                index: end,
                length: story.length.saturating_sub(1),
            });
        }
        let (slide_id, shape_id) = self.story_owner(story_id)?;
        self.with_story_cascade(&slide_id, &shape_id, story_id, |cascade, _| {
            let mut writes = Vec::new();
            for index in touched_paragraphs(&story, start, end) {
                writes.extend(paragraph_writes(
                    cascade,
                    index,
                    &story.paragraphs[index],
                    patch,
                )?);
            }
            Ok(writes)
        })
    }

    /// Sets list markers, list levels and spacing on every paragraph the range
    /// touches. Turning a list on gives a paragraph without a hanging indent
    /// one, and turning it off moves the text to where the marker was, as
    /// PowerPoint does; a paragraph with its own left margin keeps its offset
    /// from the level's margin when its level changes.
    pub fn set_paragraph_properties(
        &self,
        context: &EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
        patch: &ParagraphPropertiesPatch,
    ) -> EditResult<TextReceipt> {
        let writes = self.paragraph_property_writes(story_id, start, end, patch)?;
        let mut txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        check_text_bounds(&story, &txn, start, end)?;
        let text = text_in_range(&story, &txn, start, end);
        let maps = paragraph_projections(&story, &txn, story_id);
        for (index, key, value) in writes {
            let map = &maps[index].1;
            match value {
                Some(value) => {
                    map.insert(&mut txn, key, value);
                }
                None => {
                    map.remove(&mut txn, key);
                }
            }
        }
        Ok(TextReceipt {
            story_id: story_id.to_owned(),
            start,
            end,
            text,
        })
    }

    /// Links the text of the range to an address or a slide of the deck, or
    /// with `None` removes every link from it, including links the source
    /// file declares.
    pub fn set_text_link(
        &self,
        context: &EditCtx,
        story_id: &str,
        start: u32,
        end: u32,
        target: Option<&HyperlinkTarget>,
    ) -> EditResult<TextReceipt> {
        if let Some(target) = target {
            validate_link_target(target)?;
            if let HyperlinkTarget::Slide { slide_id } = target {
                let txn = self.doc.transact();
                crate::deck::slide_ref(&txn, slide_id)?;
            }
        }
        if start >= end {
            return Err(invalid("a link covers at least one character"));
        }
        let value = link_any(&target.cloned().map_or(RunLink::None, RunLink::from));
        let mut txn = self.transact_for(context);
        let story = self.story_mut(&txn, story_id)?;
        check_text_bounds(&story, &txn, start, end)?;
        let text = text_in_range(&story, &txn, start, end);
        for (_, segment_start, segment_end) in paragraph_text_segments(&story, &txn, start, end) {
            story.format(
                &mut txn,
                segment_start,
                segment_end - segment_start,
                Attrs::from([(Arc::from(LINK), value.clone())]),
            );
        }
        Ok(TextReceipt {
            story_id: story_id.to_owned(),
            start,
            end,
            text,
        })
    }
}

fn scheme(href: &str) -> Option<&str> {
    let (scheme, _) = href.split_once(':')?;
    let mut characters = scheme.chars();
    (characters.next()?.is_ascii_alphabetic()
        && characters.all(|character| {
            character.is_ascii_alphanumeric() || matches!(character, '+' | '-' | '.')
        }))
    .then_some(scheme)
}

/// An absolute address of a scheme a slide may open.
pub(crate) fn validate_link_target(target: &HyperlinkTarget) -> EditResult<()> {
    match target {
        HyperlinkTarget::Url { href } => {
            let units = href.encode_utf16().count();
            if units == 0 || units > MAX_HREF_UNITS {
                return Err(invalid(format!(
                    "a link address is 1 to {MAX_HREF_UNITS} characters"
                )));
            }
            if href
                .chars()
                .any(|character| character.is_control() || character.is_whitespace())
            {
                return Err(invalid(
                    "a link address holds no spaces or control characters",
                ));
            }
            validate_xml_text(href)?;
            match scheme(href).map(str::to_ascii_lowercase).as_deref() {
                None => Err(invalid(
                    "a link address starts with its scheme, such as https:",
                )),
                Some("javascript" | "vbscript" | "data" | "file") => Err(invalid(
                    "links to scripts, data and local files are refused",
                )),
                Some(_) => Ok(()),
            }
        }
        HyperlinkTarget::Slide { slide_id } => {
            if slide_id.is_empty() || slide_id.len() > 256 {
                return Err(invalid("a slide id is 1 to 256 bytes"));
            }
            Ok(())
        }
    }
}

pub(crate) fn link_any(link: &RunLink) -> Any {
    Any::from(match link {
        RunLink::Url { href } => format!("url:{href}"),
        RunLink::Slide { slide_id } => format!("slide:{slide_id}"),
        RunLink::None => "none".to_owned(),
    })
}

pub(crate) fn link_from_any(value: Option<&Any>) -> Option<RunLink> {
    let Some(Any::String(value)) = value else {
        return None;
    };
    if &**value == "none" {
        return Some(RunLink::None);
    }
    if let Some(href) = value.strip_prefix("url:") {
        return Some(RunLink::Url {
            href: href.to_owned(),
        });
    }
    value.strip_prefix("slide:").map(|slide_id| RunLink::Slide {
        slide_id: slide_id.to_owned(),
    })
}

/// Whether a `link` run attribute from a peer is one an edit could have written.
pub(crate) fn valid_link_attribute(value: &Any) -> bool {
    match value {
        Any::Null => true,
        Any::String(_) => match link_from_any(Some(value)) {
            Some(RunLink::None) => true,
            Some(RunLink::Url { href }) => {
                validate_link_target(&HyperlinkTarget::Url { href }).is_ok()
            }
            Some(RunLink::Slide { slide_id }) => {
                validate_link_target(&HyperlinkTarget::Slide { slide_id }).is_ok()
            }
            None => false,
        },
        _ => false,
    }
}

/// Whether a paragraph key from a peer holds a value an edit could have written.
pub(crate) fn valid_paragraph_key(key: &str, value: &Any) -> bool {
    let text = |value: &Any| match value {
        Any::String(text) => Some(text.to_string()),
        _ => None,
    };
    match key {
        BULLET_FONT => text(value)
            .and_then(|json| serde_json::from_str::<BulletFont>(&json).ok())
            .is_some_and(|font| match font {
                BulletFont::FollowText => true,
                BulletFont::Typeface(font) => validate_font(&font).is_ok(),
            }),
        MARGIN_LEFT | INDENT => matches!(value, Any::Number(number)
            if number.is_finite() && number.fract() == 0.0 && number.abs() <= MAX_MARGIN_EMU as f64),
        LINE_SPACING | SPACE_BEFORE | SPACE_AFTER => text(value)
            .and_then(|json| serde_json::from_str::<LineSpacing>(&json).ok())
            .is_some_and(|spacing| match spacing {
                LineSpacing::Percent { value } => {
                    value.is_finite() && (0.0..=MAX_MULTIPLE).contains(&value)
                }
                LineSpacing::Points { value } => {
                    value.is_finite() && (0.0..=MAX_POINTS).contains(&value)
                }
            }),
        _ => true,
    }
}

/// The `link` attribute of the text unit at `index`; `None` for a paragraph end
/// or past the story, `Any::Null` for text without one.
fn text_link_at(diffs: &[Diff<YChange>], index: u32) -> Option<Any> {
    let mut offset = 0;
    for diff in diffs {
        let length = out_len(&diff.insert);
        if index < offset + length {
            return match diff.insert {
                Out::Any(Any::String(_)) => Some(
                    diff.attributes
                        .as_deref()
                        .and_then(|attrs| attrs.get(LINK))
                        .cloned()
                        .unwrap_or(Any::Null),
                ),
                _ => None,
            };
        }
        offset += length;
    }
    None
}

/// The link text typed at `index` takes: the link on both sides of it, so typing
/// inside a link extends it and typing at its edge does not.
pub(crate) fn inserted_link(diffs: &[Diff<YChange>], index: u32) -> Any {
    let Some(before) = index
        .checked_sub(1)
        .and_then(|previous| text_link_at(diffs, previous))
    else {
        return Any::Null;
    };
    match text_link_at(diffs, index) {
        Some(after) if after == before => before,
        _ => Any::Null,
    }
}

/// The one link every character of the range carries, which text replacing it keeps.
pub(crate) fn range_link(diffs: &[Diff<YChange>], start: u32, end: u32) -> Option<Any> {
    let mut offset = 0;
    let mut found: Option<Any> = None;
    for diff in diffs {
        let length = out_len(&diff.insert);
        if offset + length > start && offset < end {
            let link = match diff.insert {
                Out::Any(Any::String(_)) => diff
                    .attributes
                    .as_deref()
                    .and_then(|attrs| attrs.get(LINK))
                    .cloned()
                    .unwrap_or(Any::Null),
                _ => return None,
            };
            if link == Any::Null || found.as_ref().is_some_and(|previous| *previous != link) {
                return None;
            }
            found = Some(link);
        }
        offset += length;
        if offset >= end {
            break;
        }
    }
    found
}
