//! Find and replace across every slide's text, tables and notes.

use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

use crate::batch::{EditFailureCode, EditRefusal, StoryReplacements, failure, refusal};
use crate::search::Needle;
use crate::target::{Deck, StoryTarget};
use crate::{DeckSession, EditResult, EditSource};

/// Characters of the paragraph a match shows on each side.
const CONTEXT_CHARS: usize = 32;
/// Matches one search returns at most.
pub const MAX_TEXT_MATCHES: usize = 10_000;
/// Matches one replace changes at most; a replace finding more is refused.
pub const MAX_REPLACED_MATCHES: usize = 200_000;

/// What a find or a replace looks for.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextQuery {
    pub text: String,
    /// Compares letters with their case. False when omitted, so `a` finds `A`; `find_text` and a
    /// `search` target instead match case unless `match_case` is false.
    #[serde(default)]
    pub match_case: bool,
    /// Only occurrences no letter, digit or underscore touches.
    #[serde(default)]
    pub whole_word: bool,
    /// Looks in speaker notes too; true when omitted.
    #[serde(default = "included")]
    pub include_notes: bool,
}

fn included() -> bool {
    true
}

/// One occurrence, in slide order and then in the order a slide's text reads.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TextQueryMatch {
    pub slide_index: usize,
    pub slide_id: String,
    /// The shape and story holding it; both absent in the slide's notes.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shape_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub story_id: Option<String>,
    /// UTF-16 offsets in the story, as a `range` target takes them, or in the notes.
    pub start: u32,
    pub end: u32,
    pub text: String,
    /// The paragraph's text just before and after it.
    pub before: String,
    pub after: String,
    /// False inside a field, such as a slide number, which a replacement leaves alone.
    pub replaceable: bool,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TextQueryResult {
    pub matches: Vec<TextQueryMatch>,
    /// More matches exist than were returned; a replace still changes every one.
    pub truncated: bool,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReplaceAllReceipt {
    pub replaced: u32,
    /// Matches left alone because they are in a field.
    pub skipped: u32,
    pub changed_slides: Vec<String>,
    pub changed_stories: Vec<String>,
}

pub type ReplaceAllOutcome = Result<ReplaceAllReceipt, EditRefusal>;

fn context(content: &str, from: usize, to: usize) -> (String, String) {
    let before: Vec<char> = content[..from].chars().rev().take(CONTEXT_CHARS).collect();
    (
        before.into_iter().rev().collect(),
        content[to..].chars().take(CONTEXT_CHARS).collect(),
    )
}

/// Byte ranges of `query` in one paragraph of plain text, never overlapping.
fn paragraph_hits(needle: &Needle, query: &TextQuery, content: &str) -> Vec<(usize, usize)> {
    needle
        .occurrences(content, false, query.whole_word)
        .collect()
}

/// One occurrence as a scan reports it: in a story with its paragraph's text, or in the notes.
struct Hit<'a> {
    slide_index: usize,
    story: Option<&'a crate::target::StoryView<'a>>,
    start: u32,
    end: u32,
    content: &'a str,
    from: usize,
    to: usize,
    replaceable: bool,
}

/// Visits every occurrence in slide order until `visit` returns false.
fn scan(
    snapshot: &crate::DeckSnapshot,
    deck: &Deck<'_>,
    query: &TextQuery,
    mut visit: impl FnMut(Hit<'_>) -> bool,
) -> EditResult<()> {
    if query.text.is_empty() || query.text.contains(['\n', '\r']) {
        return Ok(());
    }
    let needle = Needle::new(&query.text, query.match_case);
    for (slide_index, slide) in snapshot.slides.iter().enumerate() {
        let views = deck
            .scope(Some(&crate::FindScope {
                slide_id: slide.id.clone(),
                shape_id: None,
                story_id: None,
            }))
            .map_err(|failure| crate::EditError::InvalidState(failure.message))?;
        for view in &views {
            for paragraph in &view.paragraphs {
                let content = view.slice(paragraph.start, paragraph.end);
                let mut position = paragraph.start;
                let mut byte = 0;
                for (from, to) in paragraph_hits(&needle, query, &content) {
                    position += content[byte..from].encode_utf16().count() as u32;
                    byte = from;
                    let end = position + content[from..to].encode_utf16().count() as u32;
                    let in_field = paragraph
                        .fields
                        .iter()
                        .any(|field| field.start < end && position < field.end);
                    let hit = Hit {
                        slide_index,
                        story: Some(view),
                        start: position,
                        end,
                        content: &content,
                        from,
                        to,
                        replaceable: paragraph.editable && !in_field,
                    };
                    if !visit(hit) {
                        return Ok(());
                    }
                }
            }
        }
        if !query.include_notes {
            continue;
        }
        let mut offset = 0;
        for line in slide.notes.split('\n') {
            let mut position = offset;
            let mut byte = 0;
            for (from, to) in paragraph_hits(&needle, query, line) {
                position += line[byte..from].encode_utf16().count() as u32;
                byte = from;
                let hit = Hit {
                    slide_index,
                    story: None,
                    start: position,
                    end: position + line[from..to].encode_utf16().count() as u32,
                    content: line,
                    from,
                    to,
                    replaceable: true,
                };
                if !visit(hit) {
                    return Ok(());
                }
            }
            offset += line.encode_utf16().count() as u32 + 1;
        }
    }
    Ok(())
}

impl DeckSession {
    /// Every occurrence of `query` in the slides' text, tables and, unless left out, notes;
    /// at most `limit`, or [`MAX_TEXT_MATCHES`].
    pub fn find_all_text(
        &self,
        query: &TextQuery,
        limit: Option<usize>,
    ) -> EditResult<TextQueryResult> {
        let limit = limit.unwrap_or(MAX_TEXT_MATCHES).min(MAX_TEXT_MATCHES);
        let mut matches = Vec::new();
        let mut truncated = false;
        if limit == 0 {
            return Ok(TextQueryResult { matches, truncated });
        }
        let snapshot = self.snapshot()?;
        let deck = Deck::new(&snapshot, &self.package);
        scan(&snapshot, &deck, query, |hit| {
            if matches.len() == limit {
                truncated = true;
                return false;
            }
            let (before, after) = context(hit.content, hit.from, hit.to);
            let slide = &snapshot.slides[hit.slide_index];
            matches.push(TextQueryMatch {
                slide_index: hit.slide_index,
                slide_id: slide.id.clone(),
                shape_id: hit.story.map(|view| view.shape.id.clone()),
                story_id: hit.story.map(|view| view.story.id.clone()),
                start: hit.start,
                end: hit.end,
                text: hit.content[hit.from..hit.to].to_owned(),
                before,
                after,
                replaceable: hit.replaceable,
            });
            true
        })?;
        Ok(TextQueryResult { matches, truncated })
    }

    /// Replaces every replaceable occurrence of `query` with `replacement`, as one change and one
    /// undo step; nothing changes when none is found. Refused past [`MAX_REPLACED_MATCHES`].
    pub fn replace_all_text(
        &self,
        query: &TextQuery,
        replacement: &str,
        source: EditSource,
    ) -> EditResult<ReplaceAllOutcome> {
        let version = self.version();
        let snapshot = self.snapshot()?;
        let deck = Deck::new(&snapshot, &self.package);
        let mut stories: Vec<StoryReplacements> = Vec::new();
        let mut notes: BTreeMap<usize, Vec<(u32, u32)>> = BTreeMap::new();
        let mut replaced = 0usize;
        let mut skipped = 0u32;
        scan(&snapshot, &deck, query, |hit| {
            if !hit.replaceable {
                skipped += 1;
                return true;
            }
            replaced += 1;
            if replaced > MAX_REPLACED_MATCHES {
                return false;
            }
            let Some(view) = hit.story else {
                notes
                    .entry(hit.slide_index)
                    .or_default()
                    .push((hit.start, hit.end));
                return true;
            };
            if stories
                .last()
                .is_none_or(|last| last.target.story_id != view.story.id)
            {
                stories.push(StoryReplacements {
                    target: StoryTarget {
                        slide_id: view.slide.id.clone(),
                        shape_id: view.shape.id.clone(),
                        story_id: view.story.id.clone(),
                    },
                    ranges: Vec::new(),
                });
            }
            if let Some(story) = stories.last_mut() {
                story
                    .ranges
                    .push((hit.start, hit.end, hit.content[hit.from..hit.to].to_owned()));
            }
            true
        })?;
        if replaced > MAX_REPLACED_MATCHES {
            return Ok(Err(refusal(
                version,
                failure(
                    EditFailureCode::LimitExceeded,
                    format!(
                        "a replace changes at most {MAX_REPLACED_MATCHES} matches; this one finds more"
                    ),
                    None,
                ),
            )));
        }
        let notes: Vec<(String, String, String)> = notes
            .into_iter()
            .map(|(slide_index, ranges)| {
                let slide = &snapshot.slides[slide_index];
                let mut units: Vec<u16> = slide.notes.encode_utf16().collect();
                for (start, end) in ranges.iter().rev() {
                    units.splice(*start as usize..*end as usize, replacement.encode_utf16());
                }
                (
                    slide.id.clone(),
                    String::from_utf16_lossy(&units),
                    slide.notes.clone(),
                )
            })
            .collect();
        if stories.is_empty() && notes.is_empty() {
            return Ok(Ok(ReplaceAllReceipt {
                replaced: 0,
                skipped,
                changed_slides: Vec::new(),
                changed_stories: Vec::new(),
            }));
        }
        drop(snapshot);
        Ok(self
            .apply_replacements(&version, &stories, &notes, replacement, source)?
            .map(|application| ReplaceAllReceipt {
                replaced: replaced as u32,
                skipped,
                changed_slides: application.changed_slides,
                changed_stories: application.changed_stories,
            }))
    }
}
