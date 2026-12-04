//! Find and replace across every slide's text, tables and notes.

use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

use crate::batch::{EditRefusal, EditStep, SlideTarget, TextGuard};
use crate::search::{Needle, whole_word};
use crate::target::{Deck, TextTarget};
use crate::{DeckSession, EditHistory, EditRequest, EditResult, EditSource};

/// Characters of the paragraph a match shows on each side.
const CONTEXT_CHARS: usize = 32;
/// Matches one search returns at most.
pub const MAX_TEXT_MATCHES: usize = 10_000;

/// What a find or a replace looks for.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextQuery {
    pub text: String,
    /// Compares letters with their case; without it `a` finds `A`.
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
    /// More matches exist than were returned.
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

/// Byte ranges of `query` in one paragraph of plain text.
fn paragraph_hits(needle: &Needle, query: &TextQuery, content: &str) -> Vec<(usize, usize)> {
    needle
        .matches(content, false)
        .filter(|(from, to)| !query.whole_word || whole_word(content, *from, *to))
        .collect()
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
        if query.text.is_empty() || query.text.contains(['\n', '\r']) || limit == 0 {
            return Ok(TextQueryResult {
                matches,
                truncated: false,
            });
        }
        let snapshot = self.snapshot()?;
        let deck = Deck::new(&snapshot, &self.package);
        let needle = Needle::new(&query.text, query.match_case);
        let mut truncated = false;
        'slides: for (slide_index, slide) in snapshot.slides.iter().enumerate() {
            let views = deck
                .scope(Some(&crate::FindScope {
                    slide_id: slide.id.clone(),
                    shape_id: None,
                    story_id: None,
                }))
                .map_err(|failure| crate::EditError::InvalidState(failure.message))?;
            for view in views {
                for paragraph in &view.paragraphs {
                    let content = view.slice(paragraph.start, paragraph.end);
                    let mut position = paragraph.start;
                    let mut byte = 0;
                    for (from, to) in paragraph_hits(&needle, query, &content) {
                        if matches.len() == limit {
                            truncated = true;
                            break 'slides;
                        }
                        position += content[byte..from].encode_utf16().count() as u32;
                        byte = from;
                        let end = position + content[from..to].encode_utf16().count() as u32;
                        let in_field = paragraph
                            .fields
                            .iter()
                            .any(|field| field.start < end && position < field.end);
                        let (before, after) = context(&content, from, to);
                        matches.push(TextQueryMatch {
                            slide_index,
                            slide_id: slide.id.clone(),
                            shape_id: Some(view.shape.id.clone()),
                            story_id: Some(view.story.id.clone()),
                            start: position,
                            end,
                            text: content[from..to].to_owned(),
                            before,
                            after,
                            replaceable: paragraph.editable && !in_field,
                        });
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
                    if matches.len() == limit {
                        truncated = true;
                        break 'slides;
                    }
                    position += line[byte..from].encode_utf16().count() as u32;
                    byte = from;
                    let (before, after) = context(line, from, to);
                    matches.push(TextQueryMatch {
                        slide_index,
                        slide_id: slide.id.clone(),
                        shape_id: None,
                        story_id: None,
                        start: position,
                        end: position + line[from..to].encode_utf16().count() as u32,
                        text: line[from..to].to_owned(),
                        before,
                        after,
                        replaceable: true,
                    });
                }
                offset += line.encode_utf16().count() as u32 + 1;
            }
        }
        Ok(TextQueryResult { matches, truncated })
    }

    /// Replaces every replaceable occurrence of `query` with `replacement`, as one change and one
    /// undo step; nothing changes when none is found.
    pub fn replace_all_text(
        &self,
        query: &TextQuery,
        replacement: &str,
        source: EditSource,
    ) -> EditResult<ReplaceAllOutcome> {
        let found = self.find_all_text(query, Some(MAX_TEXT_MATCHES))?;
        let mut steps = Vec::new();
        let mut notes: BTreeMap<String, Vec<(u32, u32)>> = BTreeMap::new();
        let mut replaced = 0;
        let mut skipped = 0;
        for hit in &found.matches {
            if !hit.replaceable {
                skipped += 1;
                continue;
            }
            replaced += 1;
            let (Some(shape_id), Some(story_id)) = (&hit.shape_id, &hit.story_id) else {
                notes
                    .entry(hit.slide_id.clone())
                    .or_default()
                    .push((hit.start, hit.end));
                continue;
            };
            let target = TextTarget::Range(crate::TextRange {
                slide_id: hit.slide_id.clone(),
                shape_id: shape_id.clone(),
                story_id: story_id.clone(),
                start: hit.start,
                end: hit.end,
            });
            let expect = Some(TextGuard {
                text: hit.text.clone(),
            });
            steps.push(if replacement.is_empty() {
                EditStep::DeleteText { target, expect }
            } else {
                EditStep::ReplaceText {
                    target,
                    text: replacement.to_owned(),
                    expect,
                }
            });
        }
        if !notes.is_empty() {
            let snapshot = self.snapshot()?;
            for slide in &snapshot.slides {
                let Some(ranges) = notes.get(&slide.id) else {
                    continue;
                };
                let mut units: Vec<u16> = slide.notes.encode_utf16().collect();
                for (start, end) in ranges.iter().rev() {
                    units.splice(*start as usize..*end as usize, replacement.encode_utf16());
                }
                steps.push(EditStep::SetSlideNotes {
                    target: SlideTarget {
                        slide_id: slide.id.clone(),
                    },
                    text: String::from_utf16_lossy(&units),
                    expect: Some(TextGuard {
                        text: slide.notes.clone(),
                    }),
                });
            }
        }
        let version = self.version();
        if steps.is_empty() {
            return Ok(Ok(ReplaceAllReceipt {
                replaced: 0,
                skipped,
                changed_slides: Vec::new(),
                changed_stories: Vec::new(),
            }));
        }
        let request = EditRequest {
            expect_version: version,
            source,
            history: EditHistory::Separate,
            steps,
        };
        Ok(self
            .apply_edits_within(&request, MAX_TEXT_MATCHES + crate::batch::MAX_STEPS)?
            .map(|application| ReplaceAllReceipt {
                replaced,
                skipped,
                changed_slides: application.changed_slides,
                changed_stories: application.changed_stories,
            }))
    }
}
