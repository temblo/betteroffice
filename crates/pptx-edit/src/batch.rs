//! Version-checked, all-or-nothing host edit batches.
//!
//! A batch resolves every step against one captured state and returns policy failures as data.
//! The plan then runs on a private stage that shares this session's client id; its update is
//! rehearsed against an untouched copy of the base and adopted as one transaction.

use std::cmp::Reverse;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt;
use std::sync::atomic::{AtomicU64, Ordering};

use ooxml_drawingml::{ShapeFill, ShapeOutline};
use serde::{Deserialize, Deserializer, Serialize};
use serde_json::Value;
use yrs::{ReadTxn, Transact, Update};

use crate::deck::{
    normalized_background, shape_fill, stroked_outline, validate_adjustments, validate_background,
    validate_rect,
};
use crate::model::validate_xml_text;
use crate::proposals::inherited_style;
use crate::staging::Adoption;
use crate::story::{validate_alignment, validate_style_values};
use crate::target::{
    Deck, ParagraphView, Selection, ShapeTarget, StoryTarget, TextRange, TextTarget, keeps_fields,
};
use crate::{
    AltTextDraft, PictureCropFractions, PictureMedia, TableAxis, TableBorderDraft, TableCellRange,
    TableColumnWidth, TableDraft, TableEdit, TableInsertPosition, TableStyleOptions,
};
use crate::{
    ArrangeMode, ArrangeRelative, DeckSession, DeckSnapshot, EditCtx, EditError, EditResult,
    HyperlinkTarget, LineDraft, MAX_UPDATE_BYTES, ParagraphPropertiesPatch, RunLink, ShapeKind,
    ShapeRect, ShapeSnapshot, ShapeStroke, ShapeTransformEntry, StorySnapshot, TextStyle,
    TextStylePatch, ZOrder,
};

const MAX_STEPS: usize = 128;
const MAX_INSERTED_UNITS: usize = 1_048_576;
const MAX_STAGING_BYTES: usize = 256 * 1024 * 1024;
/// Largest request a read, search or batch accepts, measured as JSON.
pub const MAX_REQUEST_BYTES: usize = 16 * 1024 * 1024;

/// Charges serialized JSON sizes against a byte allowance.
pub(crate) struct ByteBudget {
    remaining: usize,
}

impl ByteBudget {
    pub fn new(limit: usize) -> Self {
        Self { remaining: limit }
    }

    /// Takes `value`'s JSON size from the allowance; false once it would run out.
    pub fn charge(&mut self, value: &impl Serialize) -> bool {
        struct Counter(usize);
        impl std::io::Write for Counter {
            fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
                self.0 = self.0.checked_sub(bytes.len()).ok_or_else(|| {
                    std::io::Error::new(std::io::ErrorKind::OutOfMemory, "over budget")
                })?;
                Ok(bytes.len())
            }

            fn flush(&mut self) -> std::io::Result<()> {
                Ok(())
            }
        }
        let mut counter = Counter(self.remaining);
        let fits = serde_json::to_writer(&mut counter, value).is_ok();
        if fits {
            self.remaining = counter.0;
        }
        fits
    }
}

/// An opaque, session-scoped optimistic-concurrency token. Compare for equality only.
#[derive(Clone, Debug, Deserialize, Eq, Hash, PartialEq, Serialize)]
#[serde(transparent)]
pub struct DocumentVersion(String);

impl DocumentVersion {
    pub fn as_str(&self) -> &str {
        &self.0
    }
}

impl From<String> for DocumentVersion {
    fn from(token: String) -> Self {
        Self(token)
    }
}

impl From<&str> for DocumentVersion {
    fn from(token: &str) -> Self {
        Self(token.to_owned())
    }
}

impl fmt::Display for DocumentVersion {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.0)
    }
}

pub(crate) fn version_token(nonce: u64, epoch: u64) -> DocumentVersion {
    DocumentVersion(format!("{nonce:016x}-{epoch}"))
}

static NONCE_SEQUENCE: AtomicU64 = AtomicU64::new(0);

fn clock_entropy() -> u64 {
    #[cfg(not(all(target_family = "wasm", target_os = "unknown")))]
    {
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map(|elapsed| elapsed.as_nanos() as u64)
            .unwrap_or_default()
    }
    #[cfg(all(target_family = "wasm", target_os = "unknown"))]
    {
        0
    }
}

fn splitmix64(mut value: u64) -> u64 {
    value = value.wrapping_add(0x9e37_79b9_7f4a_7c15);
    value = (value ^ (value >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
    value = (value ^ (value >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
    value ^ (value >> 31)
}

pub(crate) fn mint_nonce(client_id: u64, entropy: u64) -> u64 {
    let sequence = NONCE_SEQUENCE.fetch_add(1, Ordering::Relaxed);
    splitmix64(
        splitmix64(sequence ^ client_id.rotate_left(32))
            ^ splitmix64(entropy)
            ^ splitmix64(clock_entropy()),
    )
}

/// Who asked for a batch. Provenance only: it selects neither permissions nor history.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum EditSource {
    #[default]
    Host,
    Agent,
}

/// How an applied batch enters local undo history.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum EditHistory {
    /// Exactly one undo step, whatever the capture mode.
    #[default]
    Separate,
    /// Outside undo history; existing undo and redo entries stay.
    None,
}

/// Which end of a target an insertion goes to.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TargetEdge {
    Start,
    End,
}

/// A required field that may be `null`.
pub(crate) fn nullable<'de, D: Deserializer<'de>, T: Deserialize<'de>>(
    deserializer: D,
) -> Result<Option<T>, D::Error> {
    Option::deserialize(deserializer)
}

/// Refuses a step unless its target currently reads exactly `text`.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextGuard {
    pub text: String,
}

/// Refuses a step unless the shape's rectangle is exactly `rect`.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RectGuard {
    pub rect: ShapeRect,
}

/// Refuses a step unless the shape's authored fill is exactly `fill`; `None` is no fill of its
/// own.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct FillGuard {
    #[serde(deserialize_with = "nullable")]
    pub fill: Option<Box<ShapeFill>>,
}

/// Refuses a step unless the shape's authored outline is exactly `outline`.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct OutlineGuard {
    #[serde(deserialize_with = "nullable")]
    pub outline: Option<Box<ShapeOutline>>,
}

/// Refuses a step unless the slide's effective background is exactly
/// `background`; `null` is no background of its own.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct BackgroundGuard {
    #[serde(deserialize_with = "nullable")]
    pub background: Option<Box<ShapeFill>>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SlideTarget {
    pub slide_id: String,
}

/// One batch step. Text steps stay inside one paragraph, except `formatText`,
/// `setParagraphAlignment`, `setParagraphProperties` and `setTextLink`, which may span
/// paragraphs of one story.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(
    tag = "op",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
#[non_exhaustive]
pub enum EditStep {
    InsertText {
        target: TextTarget,
        at: TargetEdge,
        text: String,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<TextGuard>,
    },
    ReplaceText {
        target: TextTarget,
        text: String,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<TextGuard>,
    },
    DeleteText {
        target: TextTarget,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<TextGuard>,
    },
    FormatText {
        target: TextTarget,
        patch: TextStylePatch,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<TextGuard>,
    },
    /// `None` restores the inherited alignment.
    SetParagraphAlignment {
        target: TextTarget,
        #[serde(deserialize_with = "nullable")]
        alignment: Option<String>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<TextGuard>,
    },
    /// Sets list markers, list levels and spacing on every paragraph the target touches.
    SetParagraphProperties {
        target: TextTarget,
        properties: ParagraphPropertiesPatch,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<TextGuard>,
    },
    /// Links the target's text to an address or a slide; `None` removes its links.
    SetTextLink {
        target: TextTarget,
        #[serde(deserialize_with = "nullable")]
        link: Option<HyperlinkTarget>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<TextGuard>,
    },
    /// Replaces the slide's speaker notes; empty text clears them.
    SetSlideNotes {
        target: SlideTarget,
        text: String,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<TextGuard>,
    },
    /// Replaces the slide's background; `null` clears the declaration.
    SetSlideBackground {
        target: SlideTarget,
        #[serde(deserialize_with = "nullable")]
        background: Option<Box<ShapeFill>>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<BackgroundGuard>,
    },
    SetShapeRect {
        target: ShapeTarget,
        rect: ShapeRect,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<RectGuard>,
    },
    /// A solid `#RRGGBB` fill; `None` removes the fill.
    SetShapeFill {
        target: ShapeTarget,
        #[serde(deserialize_with = "nullable")]
        color: Option<String>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<FillGuard>,
    },
    SetShapeStroke {
        target: ShapeTarget,
        stroke: ShapeStroke,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        expect: Option<OutlineGuard>,
    },
    SetShapeAdjust {
        target: ShapeTarget,
        adjustments: BTreeMap<String, f64>,
    },
    /// Rotation in degrees and flips; absent fields stay.
    SetShapeTransform {
        target: ShapeTarget,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        rotation_deg: Option<f64>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        flip_h: Option<bool>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        flip_v: Option<bool>,
    },
    /// Aligns or distributes top-level shapes, against the slide for one shape and against
    /// their own bounds for several unless `relative` says otherwise.
    ArrangeShapes {
        target: SlideTarget,
        shape_ids: Vec<String>,
        mode: ArrangeMode,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        relative: Option<ArrangeRelative>,
    },
    /// Groups two or more top-level shapes; the receipt names the group.
    GroupShapes {
        target: SlideTarget,
        shape_ids: Vec<String>,
    },
    /// Replaces top-level groups by their children; the receipt names them.
    UngroupShapes {
        target: SlideTarget,
        shape_ids: Vec<String>,
    },
    /// Copies top-level shapes on top of the slide, moved by `dx`, `dy` EMU; the receipt names
    /// the copies.
    DuplicateShapes {
        target: SlideTarget,
        shape_ids: Vec<String>,
        #[serde(default)]
        dx: i64,
        #[serde(default)]
        dy: i64,
    },
    RemoveShapes {
        target: SlideTarget,
        shape_ids: Vec<String>,
    },
    /// Moves top-level shapes in the slide's paint order together.
    ReorderShapes {
        target: SlideTarget,
        shape_ids: Vec<String>,
        order: ZOrder,
    },
    /// Draws a line on top of the slide; the receipt names it.
    AddLine {
        target: SlideTarget,
        line: LineDraft,
    },
    /// Crops a picture by fractions of its image at each edge, keeping the image in place.
    CropPicture {
        target: ShapeTarget,
        crop: PictureCropFractions,
    },
    /// Puts a new image in a picture's frame, cropped around its center to fill it.
    ReplacePicture {
        target: ShapeTarget,
        picture: PictureMedia,
    },
    /// Shows a picture's whole image again; `size` also gives it its own size.
    ResetPicture {
        target: ShapeTarget,
        #[serde(default)]
        size: bool,
    },
    /// Sets a shape's alternative text; absent fields stay and empty strings clear them.
    SetAltText {
        target: ShapeTarget,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        title: Option<String>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        description: Option<String>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        decorative: Option<bool>,
    },
    /// Adds a table on top of the slide; the receipt names it.
    AddTable {
        target: SlideTarget,
        table: TableDraft,
    },
    /// Inserts a row before or after row `index`, copying its formatting.
    InsertTableRow {
        target: ShapeTarget,
        index: u32,
        position: TableInsertPosition,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        cells: Vec<String>,
    },
    DeleteTableRow {
        target: ShapeTarget,
        index: u32,
    },
    /// Inserts a column before or after column `index`, splitting its width by default.
    InsertTableColumn {
        target: ShapeTarget,
        index: u32,
        position: TableInsertPosition,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        cells: Vec<String>,
        #[serde(default)]
        width: TableColumnWidth,
    },
    DeleteTableColumn {
        target: ShapeTarget,
        index: u32,
    },
    /// A solid `#RRGGBB` fill on the range's cells; `None` removes their fill.
    SetTableCellFill {
        target: ShapeTarget,
        range: TableCellRange,
        #[serde(deserialize_with = "nullable")]
        color: Option<String>,
    },
    SetTableCellBorders {
        target: ShapeTarget,
        range: TableCellRange,
        border: TableBorderDraft,
    },
    /// Merges the range, grown to whole merges, moving its text into the first cell.
    MergeTableCells {
        target: ShapeTarget,
        range: TableCellRange,
    },
    /// Splits the merged cell that covers `row`, `column` back into its cells.
    SplitTableCell {
        target: ShapeTarget,
        row: u32,
        column: u32,
    },
    /// Gives the rows or columns of `range`, or the whole table, the same size.
    DistributeTable {
        target: ShapeTarget,
        axis: TableAxis,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        range: Option<TableCellRange>,
    },
    SetTableStyleOptions {
        target: ShapeTarget,
        options: TableStyleOptions,
    },
}

fn units(text: &str) -> usize {
    text.encode_utf16().count()
}

impl EditStep {
    /// UTF-16 units the step writes.
    fn inserted_units(&self) -> usize {
        match self {
            Self::InsertText { text, .. }
            | Self::ReplaceText { text, .. }
            | Self::SetSlideNotes { text, .. } => units(text),
            Self::InsertTableRow { cells, .. } | Self::InsertTableColumn { cells, .. } => {
                cells.iter().map(|text| units(text)).sum()
            }
            Self::AddTable { table, .. } => {
                table.cells.iter().flatten().map(|text| units(text)).sum()
            }
            _ => 0,
        }
    }
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct EditRequest {
    /// The version the targets were read at.
    pub expect_version: DocumentVersion,
    #[serde(default)]
    pub source: EditSource,
    #[serde(default)]
    pub history: EditHistory,
    pub steps: Vec<EditStep>,
}

#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "kebab-case")]
#[non_exhaustive]
pub enum EditFailureCode {
    StaleVersion,
    MissingTarget,
    AmbiguousTarget,
    ContentMismatch,
    OverlappingSteps,
    Unsupported,
    InvalidStep,
    LimitExceeded,
}

/// What a failure, preview or receipt refers to.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum EditTarget {
    Range(TextRange),
    Search { within: StoryTarget, text: String },
    Story(StoryTarget),
    Shape(ShapeTarget),
    Slide(SlideTarget),
}

impl From<TextTarget> for EditTarget {
    fn from(target: TextTarget) -> Self {
        match target {
            TextTarget::Range(range) => Self::Range(range),
            TextTarget::Search { within, text } => Self::Search { within, text },
        }
    }
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditFailure {
    pub code: EditFailureCode,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub step_index: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub conflicting_step_index: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub target: Option<Box<EditTarget>>,
    pub message: String,
}

impl EditFailure {
    fn at(mut self, step_index: u32) -> Self {
        self.step_index = Some(step_index);
        self
    }
}

/// A policy refusal; the deck is untouched at `version`.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditRefusal {
    pub version: DocumentVersion,
    pub failure: EditFailure,
}

/// Characters a failure message keeps.
const MAX_MESSAGE_CHARS: usize = 512;
/// JSON bytes of a target a failure still echoes.
const MAX_ECHOED_TARGET_BYTES: usize = 64 * 1024;

/// A failure small enough to return whatever text caused it: long messages are cut, and a
/// target too large to echo is left out.
pub(crate) fn failure(
    code: EditFailureCode,
    message: impl Into<String>,
    target: Option<&EditTarget>,
) -> EditFailure {
    let mut message = message.into();
    if let Some((cut, _)) = message.char_indices().nth(MAX_MESSAGE_CHARS) {
        message.truncate(cut);
        message.push('…');
    }
    EditFailure {
        code,
        step_index: None,
        conflicting_step_index: None,
        target: target
            .filter(|target| ByteBudget::new(MAX_ECHOED_TARGET_BYTES).charge(target))
            .cloned()
            .map(Box::new),
        message,
    }
}

/// `text` quoted for a diagnostic, cut to its first 64 characters so a refusal stays small.
pub(crate) fn quoted(text: &str) -> String {
    match text.char_indices().nth(64) {
        Some((cut, _)) => format!("{:?}…", &text[..cut]),
        None => format!("{text:?}"),
    }
}

pub(crate) fn refusal(version: DocumentVersion, failure: EditFailure) -> EditRefusal {
    EditRefusal { version, failure }
}

/// The refusal for a JSON request longer than [`MAX_REQUEST_BYTES`], before decoding it.
pub fn oversized_request(version: DocumentVersion) -> EditRefusal {
    refusal(version, request_limit())
}

pub(crate) fn request_limit() -> EditFailure {
    failure(
        EditFailureCode::LimitExceeded,
        format!("a request holds at most {MAX_REQUEST_BYTES} bytes of JSON"),
        None,
    )
}

/// What one step did. Text targets describe the final state; a deletion reports its collapsed
/// boundary.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditReceipt {
    pub step_index: u32,
    pub changed: bool,
    pub target: EditTarget,
    /// The shapes a structural step made: a group, ungrouped children, copies or a line.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub shape_ids: Vec<String>,
}

/// What one step would do at its resolved pre-batch target. It reserves nothing.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditPreview {
    pub step_index: u32,
    pub target: EditTarget,
    pub would_change: bool,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditValidation {
    pub base_version: DocumentVersion,
    pub would_apply: bool,
    pub previews: Vec<EditPreview>,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EditApplication {
    pub base_version: DocumentVersion,
    pub version: DocumentVersion,
    /// False when every step was a no-op: no history, update or version change.
    pub applied: bool,
    pub source: EditSource,
    pub changed_slides: Vec<String>,
    pub changed_stories: Vec<String>,
    /// One per request step, in request order.
    pub receipts: Vec<EditReceipt>,
}

pub type ValidationOutcome = Result<EditValidation, EditRefusal>;
pub type EditOutcome = Result<EditApplication, EditRefusal>;

/// JSON of a policy outcome: the success body or the refusal, tagged with `ok`.
pub fn outcome_json<T: Serialize>(
    outcome: &Result<T, EditRefusal>,
) -> Result<String, serde_json::Error> {
    let mut value = match outcome {
        Ok(body) => serde_json::to_value(body)?,
        Err(refusal) => serde_json::to_value(refusal)?,
    };
    if let Value::Object(object) = &mut value {
        object.insert("ok".to_owned(), Value::Bool(outcome.is_ok()));
    }
    serde_json::to_string(&value)
}

/// A text range or boundary a step writes, in the captured state.
#[derive(Clone, Copy)]
enum Claim {
    Span(u32, u32),
    Point(u32),
}

impl Claim {
    fn conflicts(self, other: Self) -> bool {
        match (self, other) {
            (Self::Span(a, b), Self::Span(c, d)) => a < d && c < b,
            (Self::Point(p), Self::Point(q)) => p == q,
            (Self::Point(p), Self::Span(a, b)) | (Self::Span(a, b), Self::Point(p)) => {
                a <= p && p <= b
            }
        }
    }
}

/// A slide or shape property a step replaces whole.
#[derive(Clone, Copy, Eq, PartialEq)]
enum Property {
    Notes,
    Background,
    Rect,
    Fill,
    Stroke,
    Adjust,
    Orientation,
    AltText,
}

enum Effect {
    Insert {
        at: u32,
        text: String,
        style: TextStyle,
    },
    Replace {
        start: u32,
        end: u32,
        text: String,
        style: TextStyle,
    },
    Delete {
        start: u32,
        end: u32,
    },
    Format {
        start: u32,
        end: u32,
        patch: TextStylePatch,
    },
    Align {
        start: u32,
        end: u32,
        alignment: Option<String>,
    },
    Paragraphs {
        start: u32,
        end: u32,
        patch: ParagraphPropertiesPatch,
    },
    Link {
        start: u32,
        end: u32,
        link: Option<HyperlinkTarget>,
    },
    Notes(String),
    Background(Option<ShapeFill>),
    Rect(ShapeRect),
    Fill(Option<String>),
    Stroke(ShapeStroke),
    Adjust(BTreeMap<String, f64>),
    Orientation(ShapeTransformEntry),
    Arrange(Vec<String>, ArrangeMode, Option<ArrangeRelative>),
    Group(Vec<String>),
    Ungroup(Vec<String>),
    Duplicate(Vec<String>, i64, i64),
    Remove(Vec<String>),
    Reorder(Vec<String>, ZOrder),
    Line(LineDraft),
    Crop(PictureCropFractions),
    Picture(PictureMedia),
    ResetPicture(bool),
    AltText(AltTextDraft),
    Table(TableDraft),
    TableLine(
        TableEdit,
        u32,
        TableInsertPosition,
        Vec<String>,
        TableColumnWidth,
    ),
    CellFill(TableCellRange, Option<String>),
    CellBorders(TableCellRange, TableBorderDraft),
    Merge(TableCellRange),
    Split(u32, u32),
    Distribute(TableAxis, Option<TableCellRange>),
    TableStyle(TableStyleOptions),
}

impl Effect {
    /// Where the effect starts and how much it grows its story, for effects that move text.
    fn shift(&self) -> Option<(u32, i64)> {
        match self {
            Self::Insert { at, text, .. } => Some((*at, units(text) as i64)),
            Self::Replace {
                start, end, text, ..
            } => Some((*start, units(text) as i64 - i64::from(end - start))),
            Self::Delete { start, end } => Some((*start, -i64::from(end - start))),
            _ => None,
        }
    }
}

/// Where a receipt finds a step's result in the final state.
enum Location {
    /// `len` units from `start`, which moves with earlier edits.
    Grown { start: u32, len: u32 },
    /// The resolved range, both ends moving with earlier edits.
    Kept,
    /// The step's slide or shape.
    Target,
}

struct Planned {
    index: u32,
    /// The resolved pre-batch target.
    target: EditTarget,
    slide_id: String,
    shape_id: Option<String>,
    story_id: Option<String>,
    claims: Vec<Claim>,
    paragraphs: Vec<String>,
    /// Conflicts with every other write to its paragraphs.
    exclusive: bool,
    property: Option<Property>,
    effect: Option<Effect>,
    location: Location,
    /// Every shape a step over several shapes reads or writes; it conflicts with any other
    /// step on one of them.
    shapes: Vec<String>,
}

impl Planned {
    fn text(
        index: u32,
        selection: &Selection<'_>,
        claims: Vec<Claim>,
        paragraphs: Vec<String>,
        exclusive: bool,
        effect: Option<Effect>,
        location: Location,
    ) -> Self {
        Self {
            index,
            target: EditTarget::Range(selection.range()),
            slide_id: selection.view.slide.id.clone(),
            shape_id: Some(selection.view.shape.id.clone()),
            story_id: Some(selection.view.story.id.clone()),
            claims,
            paragraphs,
            exclusive,
            property: None,
            effect,
            location,
            shapes: Vec::new(),
        }
    }

    fn property(
        index: u32,
        target: EditTarget,
        slide_id: &str,
        shape_id: Option<&str>,
        property: Property,
        effect: Option<Effect>,
    ) -> Self {
        Self {
            index,
            target,
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.map(str::to_owned),
            story_id: None,
            claims: Vec::new(),
            paragraphs: Vec::new(),
            exclusive: false,
            property: Some(property),
            effect,
            location: Location::Target,
            shapes: Vec::new(),
        }
    }

    /// A step over a whole shape, which conflicts with any other step on it.
    fn whole_shape(index: u32, target: &ShapeTarget, effect: Option<Effect>) -> Self {
        Self {
            index,
            target: EditTarget::Shape(target.clone()),
            slide_id: target.slide_id.clone(),
            shape_id: Some(target.shape_id.clone()),
            story_id: None,
            claims: Vec::new(),
            paragraphs: Vec::new(),
            exclusive: false,
            property: None,
            effect,
            location: Location::Target,
            shapes: vec![target.shape_id.clone()],
        }
    }

    /// A step that formats a table's cells, which conflicts only with steps over the whole
    /// table.
    fn table_format(index: u32, target: &ShapeTarget, effect: Option<Effect>) -> Self {
        Self {
            shapes: Vec::new(),
            ..Self::whole_shape(index, target, effect)
        }
    }

    fn structural(
        index: u32,
        target: &SlideTarget,
        shapes: Vec<String>,
        effect: Option<Effect>,
    ) -> Self {
        Self {
            index,
            target: EditTarget::Slide(target.clone()),
            slide_id: target.slide_id.clone(),
            shape_id: None,
            story_id: None,
            claims: Vec::new(),
            paragraphs: Vec::new(),
            exclusive: false,
            property: None,
            effect,
            location: Location::Target,
            shapes,
        }
    }

    fn touches(&self, other: &Self) -> bool {
        !self.shapes.is_empty()
            && (other
                .shape_id
                .as_ref()
                .is_some_and(|id| self.shapes.contains(id))
                || other.shapes.iter().any(|id| self.shapes.contains(id)))
    }

    fn owned_property(&self) -> Option<(&str, Property)> {
        let property = self.property?;
        let owner = match property {
            Property::Notes | Property::Background => self.slide_id.as_str(),
            _ => self.shape_id.as_deref()?,
        };
        Some((owner, property))
    }

    fn shift(&self) -> Option<(u32, i64)> {
        self.effect.as_ref()?.shift()
    }

    fn conflicts(&self, other: &Self) -> bool {
        if self.touches(other) || other.touches(self) {
            return true;
        }
        if self.property.is_some() && self.owned_property() == other.owned_property() {
            return true;
        }
        if self.story_id.is_none() || self.story_id != other.story_id {
            return false;
        }
        let shared = |owner: &Self, other: &Self| {
            owner.exclusive
                && owner
                    .paragraphs
                    .iter()
                    .any(|id| other.paragraphs.contains(id))
        };
        shared(self, other)
            || shared(other, self)
            || self
                .claims
                .iter()
                .any(|mine| other.claims.iter().any(|theirs| mine.conflicts(*theirs)))
    }
}

struct Plan {
    base_version: DocumentVersion,
    nonce: u64,
    epoch: u64,
    id_counter: u64,
    source: EditSource,
    before: DeckSnapshot,
    steps: Vec<Planned>,
}

impl Plan {
    fn would_apply(&self) -> bool {
        self.steps.iter().any(|planned| planned.effect.is_some())
    }

    fn application(
        self,
        applied: bool,
        version: DocumentVersion,
        created: &BTreeMap<u32, Vec<String>>,
    ) -> EditApplication {
        let changed = |id: fn(&Planned) -> Option<&String>| -> Vec<String> {
            self.steps
                .iter()
                .filter(|planned| applied && planned.effect.is_some())
                .filter_map(id)
                .cloned()
                .collect::<BTreeSet<_>>()
                .into_iter()
                .collect()
        };
        EditApplication {
            changed_slides: changed(|planned| Some(&planned.slide_id)),
            changed_stories: changed(|planned| planned.story_id.as_ref()),
            receipts: receipts(&self.steps, applied, created),
            base_version: self.base_version,
            version,
            applied,
            source: self.source,
        }
    }
}

/// A plan executed on a private stage, with the update that adopts it.
struct Staged {
    stage: DeckSession,
    update: Update,
    created: BTreeMap<u32, Vec<String>>,
}

fn unsupported(message: impl Into<String>, target: &EditTarget) -> EditFailure {
    failure(EditFailureCode::Unsupported, message, Some(target))
}

fn invalid(error: impl fmt::Display, target: &EditTarget) -> EditFailure {
    failure(
        EditFailureCode::InvalidStep,
        error.to_string(),
        Some(target),
    )
}

fn mismatch(message: impl Into<String>, target: &EditTarget) -> EditFailure {
    failure(EditFailureCode::ContentMismatch, message, Some(target))
}

fn pending_failure() -> EditFailure {
    failure(
        EditFailureCode::Unsupported,
        "the deck holds updates that are not integrated yet",
        None,
    )
}

fn check_budget(request: &EditRequest) -> Result<(), EditFailure> {
    let limit = |message: String| failure(EditFailureCode::LimitExceeded, message, None);
    if request.steps.len() > MAX_STEPS {
        return Err(limit(format!("a batch holds at most {MAX_STEPS} steps")));
    }
    if !ByteBudget::new(MAX_REQUEST_BYTES).charge(request) {
        return Err(request_limit());
    }
    let inserted: usize = request.steps.iter().map(EditStep::inserted_units).sum();
    if inserted > MAX_INSERTED_UNITS {
        return Err(limit(format!(
            "a batch inserts at most {MAX_INSERTED_UNITS} UTF-16 units"
        )));
    }
    Ok(())
}

fn check_text(
    expect: Option<&TextGuard>,
    actual: &str,
    target: &EditTarget,
) -> Result<(), EditFailure> {
    match expect {
        Some(expected) if expected.text != actual => Err(mismatch(
            format!(
                "the target reads {}, not the expected {}",
                quoted(actual),
                quoted(&expected.text)
            ),
            target,
        )),
        _ => Ok(()),
    }
}

fn check_inserted(text: &str, target: &EditTarget) -> Result<(), EditFailure> {
    if text.contains(['\n', '\r', '\u{b}', '\u{2028}', '\u{2029}']) {
        return Err(invalid(
            "inserted text may not contain paragraph or line breaks",
            target,
        ));
    }
    validate_xml_text(text).map_err(|error| invalid(error, target))
}

fn check_editable(paragraph: &ParagraphView, target: &EditTarget) -> Result<(), EditFailure> {
    if paragraph.editable {
        Ok(())
    } else {
        Err(unsupported(
            format!(
                "saving could not keep the fields of paragraph {} once it changes",
                quoted(&paragraph.id)
            ),
            target,
        ))
    }
}

fn check_point(paragraph: &ParagraphView, at: u32, target: &EditTarget) -> Result<(), EditFailure> {
    if paragraph
        .fields
        .iter()
        .any(|field| field.start < at && at < field.end)
    {
        return Err(unsupported(
            "text cannot be inserted inside a field",
            target,
        ));
    }
    Ok(())
}

fn check_span(
    paragraph: &ParagraphView,
    start: u32,
    end: u32,
    target: &EditTarget,
) -> Result<(), EditFailure> {
    if paragraph
        .line_breaks
        .iter()
        .any(|at| start <= *at && *at < end)
    {
        return Err(unsupported(
            "replacing or deleting line breaks is not supported",
            target,
        ));
    }
    if paragraph
        .fields
        .iter()
        .any(|field| start < field.end && field.start < end)
    {
        return Err(unsupported(
            "text steps cannot change a field's text",
            target,
        ));
    }
    Ok(())
}

/// The formatting new text at `at` takes, when the deck can store it.
fn writable_style(
    story: &StorySnapshot,
    at: u32,
    target: &EditTarget,
) -> Result<TextStyle, EditFailure> {
    let style = inherited_style(story, at);
    validate_style_values(
        style.font_family.as_deref(),
        style.underline.as_deref(),
        style.strike.as_deref(),
        style.color.as_deref(),
        style.font_size_pt,
        style.spacing_pt,
        style.baseline_pct,
        style.kern_pt,
    )
    .map_err(|error| {
        unsupported(
            format!("the surrounding formatting cannot be written: {error}"),
            target,
        )
    })?;
    Ok(style)
}

/// Whether applying `patch` changes any text in `start..end`.
fn patch_changes(
    story: &StorySnapshot,
    start: u32,
    end: u32,
    patch: &TextStylePatch,
    inherited_strikes: &[bool],
) -> bool {
    fn differs<T: PartialEq>(current: &Option<T>, patched: &Option<T>) -> bool {
        patched
            .as_ref()
            .is_some_and(|value| current.as_ref() != Some(value))
    }
    let mut offset = 0;
    for (index, paragraph) in story.paragraphs.iter().enumerate() {
        for run in &paragraph.runs {
            let (from, to) = (offset, offset + units(&run.text) as u32);
            offset = to;
            let style = &run.style;
            let strike_changed = match patch.strike.as_deref() {
                Some("noStrike") if !inherited_strikes[index] => style.strike.is_some(),
                _ => differs(&style.strike, &patch.strike),
            };
            if from < end
                && start < to
                && (differs(&style.bold, &patch.bold)
                    || differs(&style.italic, &patch.italic)
                    || differs(&style.font_size_pt, &patch.font_size_pt)
                    || differs(&style.color, &patch.color)
                    || differs(&style.font_family, &patch.font_family)
                    || (patch.font_family.is_some()
                        && crate::story::uses_east_asian_slot(&run.text))
                    || differs(&style.underline, &patch.underline)
                    || strike_changed
                    || differs(&style.spacing_pt, &patch.spacing_pt)
                    || differs(&style.baseline_pct, &patch.baseline_pct)
                    || patch.highlight.as_ref().is_some_and(|highlight| {
                        match (highlight.as_deref(), style.highlight.as_deref()) {
                            (Some(patched), Some(current)) => {
                                !patched.eq_ignore_ascii_case(current)
                            }
                            (patched, current) => patched != current,
                        }
                    }))
            {
                return true;
            }
        }
        offset += 1;
    }
    false
}

enum TextWrite<'s> {
    Insert(TargetEdge, &'s str),
    Replace(&'s str),
    Delete,
}

/// Insertion, replacement and deletion: plain text inside one paragraph.
fn plan_text_write(
    deck: &Deck<'_>,
    index: u32,
    target: &TextTarget,
    expect: Option<&TextGuard>,
    write: TextWrite<'_>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::from(target.clone());
    let selection = deck.text(target)?;
    let selected = selection.text();
    check_text(expect, &selected, &requested)?;
    let Some(paragraph) = selection.paragraph() else {
        return Err(unsupported(
            "a text range must stay within one paragraph",
            &requested,
        ));
    };
    check_editable(paragraph, &requested)?;
    let story = selection.view.story;
    let (start, end) = (selection.start, selection.end);
    let (claim, effect, location) = match write {
        TextWrite::Insert(edge, text) => {
            check_inserted(text, &requested)?;
            let at = if edge == TargetEdge::Start {
                start
            } else {
                end
            };
            check_point(paragraph, at, &requested)?;
            let effect = if text.is_empty() {
                None
            } else {
                Some(Effect::Insert {
                    at,
                    text: text.to_owned(),
                    style: writable_style(story, at, &requested)?,
                })
            };
            let len = if effect.is_some() { units(text) } else { 0 };
            (
                Claim::Point(at),
                effect,
                Location::Grown {
                    start: at,
                    len: len as u32,
                },
            )
        }
        TextWrite::Replace(text) => {
            check_inserted(text, &requested)?;
            let claim = if start == end {
                check_point(paragraph, start, &requested)?;
                Claim::Point(start)
            } else {
                check_span(paragraph, start, end, &requested)?;
                Claim::Span(start, end)
            };
            let effect = if selected == text {
                None
            } else {
                Some(Effect::Replace {
                    start,
                    end,
                    text: text.to_owned(),
                    style: writable_style(story, start, &requested)?,
                })
            };
            let len = if effect.is_some() {
                units(text) as u32
            } else {
                end - start
            };
            (claim, effect, Location::Grown { start, len })
        }
        TextWrite::Delete if start == end => {
            (Claim::Point(start), None, Location::Grown { start, len: 0 })
        }
        TextWrite::Delete => {
            check_span(paragraph, start, end, &requested)?;
            (
                Claim::Span(start, end),
                Some(Effect::Delete { start, end }),
                Location::Grown { start, len: 0 },
            )
        }
    };
    let paragraphs = vec![paragraph.id.clone()];
    Ok(Planned::text(
        index,
        &selection,
        vec![claim],
        paragraphs,
        false,
        effect,
        location,
    ))
}

fn plan_format(
    deck: &Deck<'_>,
    index: u32,
    target: &TextTarget,
    patch: &TextStylePatch,
    expect: Option<&TextGuard>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::from(target.clone());
    let selection = deck.text(target)?;
    check_text(expect, &selection.text(), &requested)?;
    validate_style_values(
        patch.font_family.as_deref(),
        patch.underline.as_deref(),
        patch.strike.as_deref(),
        patch.color.as_deref(),
        patch.font_size_pt,
        patch.spacing_pt,
        patch.baseline_pct,
        None,
    )
    .map_err(|error| invalid(error, &requested))?;
    crate::story::validate_hex_color(patch.highlight.as_ref().and_then(Option::as_deref))
        .map_err(|error| invalid(error, &requested))?;
    let (start, end) = (selection.start, selection.end);
    let selected = selection.selected();
    for paragraph in &selected {
        check_editable(paragraph, &requested)?;
        if paragraph.fields.iter().any(|field| {
            (field.start < start && start < field.end) || (field.start < end && end < field.end)
        }) {
            return Err(unsupported(
                "formatting part of a field would unbind it",
                &requested,
            ));
        }
    }
    let inherited_strikes = if patch.strike.as_deref() == Some("noStrike") {
        deck.inherited_strikes(&selection.view)
    } else {
        Vec::new()
    };
    let effect = (start < end
        && patch_changes(selection.view.story, start, end, patch, &inherited_strikes))
    .then(|| Effect::Format {
        start,
        end,
        patch: patch.clone(),
    });
    let claim = if start == end {
        Claim::Point(start)
    } else {
        Claim::Span(start, end)
    };
    let paragraphs = selected
        .iter()
        .map(|paragraph| paragraph.id.clone())
        .collect();
    Ok(Planned::text(
        index,
        &selection,
        vec![claim],
        paragraphs,
        false,
        effect,
        Location::Kept,
    ))
}

fn plan_alignment(
    deck: &Deck<'_>,
    index: u32,
    target: &TextTarget,
    alignment: &Option<String>,
    expect: Option<&TextGuard>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::from(target.clone());
    let selection = deck.text(target)?;
    check_text(expect, &selection.text(), &requested)?;
    validate_alignment(alignment.as_deref()).map_err(|error| invalid(error, &requested))?;
    let selected = selection.selected();
    let effect = selected
        .iter()
        .any(|paragraph| paragraph.alignment != *alignment)
        .then(|| Effect::Align {
            start: selection.start,
            end: selection.end,
            alignment: alignment.clone(),
        });
    let paragraphs = selected
        .iter()
        .map(|paragraph| paragraph.id.clone())
        .collect();
    Ok(Planned::text(
        index,
        &selection,
        Vec::new(),
        paragraphs,
        true,
        effect,
        Location::Kept,
    ))
}

fn plan_paragraph_properties(
    session: &DeckSession,
    deck: &Deck<'_>,
    index: u32,
    target: &TextTarget,
    patch: &ParagraphPropertiesPatch,
    expect: Option<&TextGuard>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::from(target.clone());
    let selection = deck.text(target)?;
    check_text(expect, &selection.text(), &requested)?;
    let writes = session
        .paragraph_property_writes(
            &selection.view.story.id,
            selection.start,
            selection.end,
            patch,
        )
        .map_err(|error| invalid(error, &requested))?;
    let effect = (!writes.is_empty()).then(|| Effect::Paragraphs {
        start: selection.start,
        end: selection.end,
        patch: patch.clone(),
    });
    let paragraphs = selection
        .selected()
        .iter()
        .map(|paragraph| paragraph.id.clone())
        .collect();
    Ok(Planned::text(
        index,
        &selection,
        Vec::new(),
        paragraphs,
        true,
        effect,
        Location::Kept,
    ))
}

fn plan_link(
    session: &DeckSession,
    deck: &Deck<'_>,
    index: u32,
    target: &TextTarget,
    link: &Option<HyperlinkTarget>,
    expect: Option<&TextGuard>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::from(target.clone());
    let selection = deck.text(target)?;
    check_text(expect, &selection.text(), &requested)?;
    let (start, end) = (selection.start, selection.end);
    if start == end {
        return Err(invalid("a link covers at least one character", &requested));
    }
    if let Some(link) = link {
        crate::paragraph_properties::validate_link_target(link)
            .map_err(|error| invalid(error, &requested))?;
        if let HyperlinkTarget::Slide { slide_id } = link {
            deck.slide(slide_id, &requested)?;
        }
    }
    let changes = match link {
        Some(link) => {
            let wanted = RunLink::from(link.clone());
            let mut offset = 0;
            let mut changes = false;
            for paragraph in &selection.view.story.paragraphs {
                for run in &paragraph.runs {
                    let (from, to) = (offset, offset + units(&run.text) as u32);
                    offset = to;
                    if from < end && start < to && run.link.as_ref() != Some(&wanted) {
                        changes = true;
                    }
                }
                offset += 1;
            }
            changes
        }
        None => !session
            .linked_segments(&selection.view.story.id, start, end)
            .map_err(|error| invalid(error, &requested))?
            .is_empty(),
    };
    let effect = changes.then(|| Effect::Link {
        start,
        end,
        link: link.clone(),
    });
    let paragraphs = selection
        .selected()
        .iter()
        .map(|paragraph| paragraph.id.clone())
        .collect();
    Ok(Planned::text(
        index,
        &selection,
        vec![Claim::Span(start, end)],
        paragraphs,
        false,
        effect,
        Location::Kept,
    ))
}

fn plan_notes(
    deck: &Deck<'_>,
    index: u32,
    target: &SlideTarget,
    text: &str,
    expect: Option<&TextGuard>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::Slide(target.clone());
    let slide = deck.slide(&target.slide_id, &requested)?;
    check_text(expect, &slide.notes, &requested)?;
    validate_xml_text(text).map_err(|error| invalid(error, &requested))?;
    let effect = (slide.notes != text).then(|| Effect::Notes(text.to_owned()));
    Ok(Planned::property(
        index,
        requested,
        &slide.id,
        None,
        Property::Notes,
        effect,
    ))
}

fn plan_background(
    deck: &Deck<'_>,
    index: u32,
    target: &SlideTarget,
    background: &Option<Box<ShapeFill>>,
    expect: Option<&BackgroundGuard>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::Slide(target.clone());
    let slide = deck.slide(&target.slide_id, &requested)?;
    if let Some(guard) = expect
        && guard.background.as_deref() != slide.background.as_ref()
    {
        return Err(mismatch(
            "the slide's background differs from the expected background",
            &requested,
        ));
    }
    if let Some(fill) = background {
        validate_background(fill).map_err(|error| invalid(error, &requested))?;
    }
    let fill = background.as_deref().map(normalized_background);
    let changes = match &fill {
        Some(_) => slide.background.as_ref().map(normalized_background) != fill,
        None => {
            slide.background.is_some()
                || (!slide.background_edited && deck.declares_source_background(slide))
        }
    };
    let effect = changes.then_some(Effect::Background(fill));
    Ok(Planned::property(
        index,
        requested,
        &slide.id,
        None,
        Property::Background,
        effect,
    ))
}

/// A shape of the slide, at its top or inside a group, that fill, outline and adjustment
/// steps may address.
fn slide_shape<'a>(
    deck: &Deck<'a>,
    target: &ShapeTarget,
    requested: &EditTarget,
) -> Result<&'a ShapeSnapshot, EditFailure> {
    Ok(deck.shape(target, requested)?.1)
}

/// A shape that geometry steps may address.
fn top_level_shape<'a>(
    deck: &Deck<'a>,
    target: &ShapeTarget,
    requested: &EditTarget,
) -> Result<&'a ShapeSnapshot, EditFailure> {
    let (_, shape, top_level) = deck.shape(target, requested)?;
    if !top_level {
        return Err(unsupported(
            "geometry steps address shapes at the top of a slide",
            requested,
        ));
    }
    Ok(shape)
}

fn require_preset(shape: &ShapeSnapshot, target: &EditTarget) -> Result<(), EditFailure> {
    if shape.kind == ShapeKind::Shape {
        Ok(())
    } else {
        Err(unsupported(
            "only preset shapes support shape styling",
            target,
        ))
    }
}

fn plan_rect(
    deck: &Deck<'_>,
    index: u32,
    target: &ShapeTarget,
    rect: ShapeRect,
    expect: Option<&RectGuard>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::Shape(target.clone());
    let shape = top_level_shape(deck, target, &requested)?;
    let current = ShapeRect {
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
    };
    if let Some(guard) = expect
        && guard.rect != current
    {
        return Err(mismatch(
            format!(
                "the shape's rectangle is {current:?}, not the expected {:?}",
                guard.rect
            ),
            &requested,
        ));
    }
    validate_rect(rect).map_err(|error| invalid(error, &requested))?;
    let effect = (current != rect).then_some(Effect::Rect(rect));
    Ok(Planned::property(
        index,
        requested,
        &target.slide_id,
        Some(&shape.id),
        Property::Rect,
        effect,
    ))
}

fn plan_fill(
    deck: &Deck<'_>,
    index: u32,
    target: &ShapeTarget,
    color: &Option<String>,
    expect: Option<&FillGuard>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::Shape(target.clone());
    let shape = slide_shape(deck, target, &requested)?;
    if let Some(guard) = expect
        && guard.fill.as_deref() != shape.fill.as_ref()
    {
        return Err(mismatch(
            "the shape's fill differs from the expected fill",
            &requested,
        ));
    }
    require_preset(shape, &requested)?;
    let fill = shape_fill(color.as_deref()).map_err(|error| invalid(error, &requested))?;
    let effect = (shape.fill.as_ref() != Some(&fill)).then(|| Effect::Fill(color.clone()));
    Ok(Planned::property(
        index,
        requested,
        &target.slide_id,
        Some(&shape.id),
        Property::Fill,
        effect,
    ))
}

fn plan_stroke(
    deck: &Deck<'_>,
    index: u32,
    target: &ShapeTarget,
    stroke: &ShapeStroke,
    expect: Option<&OutlineGuard>,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::Shape(target.clone());
    let shape = slide_shape(deck, target, &requested)?;
    if let Some(guard) = expect
        && guard.outline.as_deref() != shape.outline.as_ref()
    {
        return Err(mismatch(
            "the shape's outline differs from the expected outline",
            &requested,
        ));
    }
    require_preset(shape, &requested)?;
    let outline = stroked_outline(shape.outline.clone(), stroke)
        .map_err(|error| invalid(error, &requested))?;
    let effect = (shape.outline.as_ref() != Some(&outline)).then(|| Effect::Stroke(stroke.clone()));
    Ok(Planned::property(
        index,
        requested,
        &target.slide_id,
        Some(&shape.id),
        Property::Stroke,
        effect,
    ))
}

fn plan_orientation(
    deck: &Deck<'_>,
    index: u32,
    target: &ShapeTarget,
    entry: ShapeTransformEntry,
) -> Result<Planned, EditFailure> {
    let requested = EditTarget::Shape(target.clone());
    let (_, shape, _) = deck.shape(target, &requested)?;
    let rotation = entry
        .rotation_deg
        .map(crate::arrange::normalized_rotation)
        .transpose()
        .map_err(|error| invalid(error, &requested))?;
    let changes = rotation.is_some_and(|rotation| rotation != shape.rotation_deg)
        || entry.flip_h.is_some_and(|flip| flip != shape.flip_h)
        || entry.flip_v.is_some_and(|flip| flip != shape.flip_v);
    Ok(Planned::property(
        index,
        requested,
        &target.slide_id,
        Some(&shape.id),
        Property::Orientation,
        changes.then_some(Effect::Orientation(ShapeTransformEntry {
            shape_id: shape.id.clone(),
            ..entry
        })),
    ))
}

/// The listed shapes, each at the top of the slide and named once.
fn top_level_list<'a>(
    deck: &Deck<'a>,
    target: &SlideTarget,
    ids: &[String],
    requested: &EditTarget,
) -> Result<Vec<&'a ShapeSnapshot>, EditFailure> {
    if ids.is_empty() {
        return Err(invalid("the step names no shapes", requested));
    }
    if ids.len() > crate::MAX_ARRANGED_SHAPES {
        return Err(failure(
            EditFailureCode::LimitExceeded,
            format!("a step names at most {} shapes", crate::MAX_ARRANGED_SHAPES),
            Some(requested),
        ));
    }
    let mut seen = BTreeSet::new();
    ids.iter()
        .map(|id| {
            if !seen.insert(id) {
                return Err(invalid(
                    format!("shape {} is named twice", quoted(id)),
                    requested,
                ));
            }
            let (_, shape, top_level) = deck.shape(
                &ShapeTarget {
                    slide_id: target.slide_id.clone(),
                    shape_id: id.clone(),
                },
                requested,
            )?;
            if !top_level {
                return Err(unsupported(
                    format!("shape {} is inside a group", quoted(id)),
                    requested,
                ));
            }
            Ok(shape)
        })
        .collect()
}

/// A shape's ids and its descendants'.
fn subtree_ids(shape: &ShapeSnapshot, out: &mut Vec<String>) {
    out.push(shape.id.clone());
    for child in &shape.children {
        subtree_ids(child, out);
    }
}

fn subtrees(shapes: &[&ShapeSnapshot]) -> Vec<String> {
    let mut out = Vec::new();
    for shape in shapes {
        subtree_ids(shape, &mut out);
    }
    out
}

fn drawn_geometry(shape: &ShapeSnapshot) -> (ShapeRect, f64) {
    match shape
        .inherited
        .filter(|_| shape.width <= 0 || shape.height <= 0)
    {
        Some(inherited) => (
            ShapeRect {
                x: inherited.x,
                y: inherited.y,
                width: inherited.width,
                height: inherited.height,
            },
            inherited.rotation_deg,
        ),
        None => (
            ShapeRect {
                x: shape.x,
                y: shape.y,
                width: shape.width,
                height: shape.height,
            },
            shape.rotation_deg,
        ),
    }
}

fn plan_structure(deck: &Deck<'_>, index: u32, step: &EditStep) -> Result<Planned, EditFailure> {
    let structural = |target: &SlideTarget, shapes: Vec<String>, effect: Effect| {
        Ok(Planned::structural(index, target, shapes, Some(effect)))
    };
    match step {
        EditStep::ArrangeShapes {
            target,
            shape_ids,
            mode,
            relative,
        } => {
            let requested = EditTarget::Slide(target.clone());
            let shapes = top_level_list(deck, target, shape_ids, &requested)?;
            let bounds: Vec<[f64; 4]> = shapes
                .iter()
                .map(|shape| {
                    let (rect, rotation) = drawn_geometry(shape);
                    crate::arrange::visual_bounds(rect, rotation)
                })
                .collect();
            let relative = relative.unwrap_or(if shapes.len() == 1 {
                ArrangeRelative::Slide
            } else {
                ArrangeRelative::Selection
            });
            let moves = crate::arrange::arrange_offsets(&bounds, deck.size(), *mode, relative)
                .map_err(|error| invalid(error, &requested))?;
            let effect = (!moves.is_empty())
                .then(|| Effect::Arrange(shape_ids.clone(), *mode, Some(relative)));
            Ok(Planned::structural(
                index,
                target,
                subtrees(&shapes),
                effect,
            ))
        }
        EditStep::ReorderShapes {
            target,
            shape_ids,
            order,
        } => {
            let requested = EditTarget::Slide(target.clone());
            let shapes = top_level_list(deck, target, shape_ids, &requested)?;
            let top: Vec<String> = deck
                .slide(&target.slide_id, &requested)?
                .shapes
                .iter()
                .map(|shape| shape.id.clone())
                .collect();
            let moved = shapes.iter().map(|shape| shape.id.as_str()).collect();
            let effect = (crate::arrange::reordered(&top, &moved, *order) != top)
                .then(|| Effect::Reorder(shape_ids.clone(), *order));
            Ok(Planned::structural(
                index,
                target,
                subtrees(&shapes),
                effect,
            ))
        }
        EditStep::GroupShapes { target, shape_ids } => {
            let requested = EditTarget::Slide(target.clone());
            let shapes = top_level_list(deck, target, shape_ids, &requested)?;
            if shapes.len() < 2 {
                return Err(invalid("a group needs at least two shapes", &requested));
            }
            for shape in &shapes {
                if shape.placeholder.is_some()
                    || matches!(shape.graphic, Some(pptx_parse::GraphicFrameData::Table(_)))
                {
                    return Err(unsupported(
                        format!("shape {} cannot be grouped", quoted(&shape.id)),
                        &requested,
                    ));
                }
            }
            structural(target, subtrees(&shapes), Effect::Group(shape_ids.clone()))
        }
        EditStep::UngroupShapes { target, shape_ids } => {
            let requested = EditTarget::Slide(target.clone());
            let shapes = top_level_list(deck, target, shape_ids, &requested)?;
            if let Some(shape) = shapes.iter().find(|shape| shape.kind != ShapeKind::Group) {
                return Err(invalid(
                    format!("shape {} is not a group", quoted(&shape.id)),
                    &requested,
                ));
            }
            structural(
                target,
                subtrees(&shapes),
                Effect::Ungroup(shape_ids.clone()),
            )
        }
        EditStep::DuplicateShapes {
            target,
            shape_ids,
            dx,
            dy,
        } => {
            let requested = EditTarget::Slide(target.clone());
            let shapes = top_level_list(deck, target, shape_ids, &requested)?;
            for value in [*dx, *dy] {
                crate::deck::validate_coordinate(value)
                    .map_err(|error| invalid(error, &requested))?;
            }
            structural(
                target,
                subtrees(&shapes),
                Effect::Duplicate(shape_ids.clone(), *dx, *dy),
            )
        }
        EditStep::RemoveShapes { target, shape_ids } => {
            let requested = EditTarget::Slide(target.clone());
            if shape_ids.is_empty() {
                return Err(invalid("the step names no shapes", &requested));
            }
            let mut touched = Vec::new();
            let mut seen = BTreeSet::new();
            for id in shape_ids {
                if !seen.insert(id) {
                    return Err(invalid(
                        format!("shape {} is named twice", quoted(id)),
                        &requested,
                    ));
                }
                let (_, shape, _) = deck.shape(
                    &ShapeTarget {
                        slide_id: target.slide_id.clone(),
                        shape_id: id.clone(),
                    },
                    &requested,
                )?;
                subtree_ids(shape, &mut touched);
            }
            structural(target, touched, Effect::Remove(shape_ids.clone()))
        }
        EditStep::AddLine { target, line } => {
            let requested = EditTarget::Slide(target.clone());
            deck.slide(&target.slide_id, &requested)?;
            crate::model::validate_xml_text(&line.name)
                .map_err(|error| invalid(error, &requested))?;
            for value in [line.start.x, line.start.y, line.end.x, line.end.y] {
                crate::deck::validate_coordinate(value)
                    .map_err(|error| invalid(error, &requested))?;
            }
            if line.start == line.end {
                return Err(invalid("a line needs two different ends", &requested));
            }
            stroked_outline(None, &line.stroke).map_err(|error| invalid(error, &requested))?;
            Ok(Planned::structural(
                index,
                target,
                Vec::new(),
                Some(Effect::Line(line.clone())),
            ))
        }
        _ => unreachable!("only structural steps"),
    }
}

fn plan_step(
    session: &DeckSession,
    deck: &Deck<'_>,
    index: u32,
    step: &EditStep,
) -> Result<Planned, EditFailure> {
    match step {
        EditStep::InsertText {
            target,
            at,
            text,
            expect,
        } => plan_text_write(
            deck,
            index,
            target,
            expect.as_ref(),
            TextWrite::Insert(*at, text),
        ),
        EditStep::ReplaceText {
            target,
            text,
            expect,
        } => plan_text_write(
            deck,
            index,
            target,
            expect.as_ref(),
            TextWrite::Replace(text),
        ),
        EditStep::DeleteText { target, expect } => {
            plan_text_write(deck, index, target, expect.as_ref(), TextWrite::Delete)
        }
        EditStep::FormatText {
            target,
            patch,
            expect,
        } => plan_format(deck, index, target, patch, expect.as_ref()),
        EditStep::SetParagraphAlignment {
            target,
            alignment,
            expect,
        } => plan_alignment(deck, index, target, alignment, expect.as_ref()),
        EditStep::SetParagraphProperties {
            target,
            properties,
            expect,
        } => plan_paragraph_properties(session, deck, index, target, properties, expect.as_ref()),
        EditStep::SetTextLink {
            target,
            link,
            expect,
        } => plan_link(session, deck, index, target, link, expect.as_ref()),
        EditStep::SetSlideNotes {
            target,
            text,
            expect,
        } => plan_notes(deck, index, target, text, expect.as_ref()),
        EditStep::SetSlideBackground {
            target,
            background,
            expect,
        } => plan_background(deck, index, target, background, expect.as_ref()),
        EditStep::SetShapeRect {
            target,
            rect,
            expect,
        } => plan_rect(deck, index, target, *rect, expect.as_ref()),
        EditStep::SetShapeFill {
            target,
            color,
            expect,
        } => plan_fill(deck, index, target, color, expect.as_ref()),
        EditStep::SetShapeStroke {
            target,
            stroke,
            expect,
        } => plan_stroke(deck, index, target, stroke, expect.as_ref()),
        EditStep::SetShapeAdjust {
            target,
            adjustments,
        } => {
            let requested = EditTarget::Shape(target.clone());
            let shape = slide_shape(deck, target, &requested)?;
            require_preset(shape, &requested)?;
            if shape.geometry == "custom" {
                return Err(unsupported(
                    "custom geometry does not support adjustments",
                    &requested,
                ));
            }
            validate_adjustments(adjustments).map_err(|error| invalid(error, &requested))?;
            let adjusted: BTreeMap<_, _> = adjustments
                .iter()
                .map(|(name, value)| {
                    let maximum = if shape.geometry == "roundRect" && name == "adj" {
                        0.5
                    } else {
                        1.0
                    };
                    (name.clone(), value.clamp(0.0, maximum))
                })
                .collect();
            let effect = (shape.adjust_values != adjusted).then_some(Effect::Adjust(adjusted));
            Ok(Planned::property(
                index,
                requested,
                &target.slide_id,
                Some(&shape.id),
                Property::Adjust,
                effect,
            ))
        }
        EditStep::SetShapeTransform {
            target,
            rotation_deg,
            flip_h,
            flip_v,
        } => plan_orientation(
            deck,
            index,
            target,
            ShapeTransformEntry {
                shape_id: target.shape_id.clone(),
                rotation_deg: *rotation_deg,
                flip_h: *flip_h,
                flip_v: *flip_v,
                ..Default::default()
            },
        ),
        EditStep::ArrangeShapes { .. }
        | EditStep::GroupShapes { .. }
        | EditStep::UngroupShapes { .. }
        | EditStep::DuplicateShapes { .. }
        | EditStep::RemoveShapes { .. }
        | EditStep::ReorderShapes { .. }
        | EditStep::AddLine { .. } => plan_structure(deck, index, step),
        EditStep::CropPicture { .. }
        | EditStep::ReplacePicture { .. }
        | EditStep::ResetPicture { .. }
        | EditStep::SetAltText { .. } => plan_picture(deck, index, step),
        EditStep::AddTable { .. }
        | EditStep::InsertTableRow { .. }
        | EditStep::DeleteTableRow { .. }
        | EditStep::InsertTableColumn { .. }
        | EditStep::DeleteTableColumn { .. }
        | EditStep::SetTableCellFill { .. }
        | EditStep::SetTableCellBorders { .. }
        | EditStep::MergeTableCells { .. }
        | EditStep::SplitTableCell { .. }
        | EditStep::DistributeTable { .. }
        | EditStep::SetTableStyleOptions { .. } => plan_table(session, deck, index, step),
    }
}

fn plan_picture(deck: &Deck<'_>, index: u32, step: &EditStep) -> Result<Planned, EditFailure> {
    let (target, effect, property) = match step {
        EditStep::CropPicture { target, crop } => (target, Effect::Crop(*crop), Property::Rect),
        EditStep::ReplacePicture { target, picture } => {
            (target, Effect::Picture(picture.clone()), Property::Rect)
        }
        EditStep::ResetPicture { target, size } => {
            (target, Effect::ResetPicture(*size), Property::Rect)
        }
        EditStep::SetAltText {
            target,
            title,
            description,
            decorative,
        } => (
            target,
            Effect::AltText(AltTextDraft {
                title: title.clone(),
                description: description.clone(),
                decorative: *decorative,
            }),
            Property::AltText,
        ),
        _ => unreachable!("only picture steps"),
    };
    let requested = EditTarget::Shape(target.clone());
    let shape = slide_shape(deck, target, &requested)?;
    match &effect {
        Effect::AltText(draft) => {
            for text in [&draft.title, &draft.description].into_iter().flatten() {
                validate_xml_text(text).map_err(|error| invalid(error, &requested))?;
            }
        }
        effect => {
            if shape.kind != ShapeKind::Picture {
                return Err(unsupported(
                    format!("shape {} is not a picture", quoted(&shape.id)),
                    &requested,
                ));
            }
            if let Effect::Crop(crop) = effect {
                crop.validate()
                    .map_err(|error| invalid(error, &requested))?;
            }
            if let Effect::Picture(picture) = effect
                && (picture.media_bytes.is_empty()
                    || !pptx_parse::is_supported_image_content_type(&picture.content_type))
            {
                return Err(invalid(
                    "a picture needs a PNG, JPEG, GIF, BMP, TIFF, WebP or SVG image",
                    &requested,
                ));
            }
        }
    }
    Ok(Planned::property(
        index,
        requested,
        &target.slide_id,
        Some(&shape.id),
        property,
        Some(effect),
    ))
}

fn plan_table(
    session: &DeckSession,
    deck: &Deck<'_>,
    index: u32,
    step: &EditStep,
) -> Result<Planned, EditFailure> {
    if let EditStep::AddTable { target, table } = step {
        let requested = EditTarget::Slide(target.clone());
        deck.slide(&target.slide_id, &requested)?;
        if table.rows == 0 || table.columns == 0 || table.rows > 75 || table.columns > 75 {
            return Err(invalid(
                "a new table has 1 to 75 rows and columns",
                &requested,
            ));
        }
        if let Some(rect) = table.rect {
            validate_rect(rect).map_err(|error| invalid(error, &requested))?;
        }
        if table.cells.len() > table.rows as usize
            || table
                .cells
                .iter()
                .any(|row| row.len() > table.columns as usize)
        {
            return Err(invalid(
                "cells must fit the table's rows and columns",
                &requested,
            ));
        }
        return Ok(Planned::structural(
            index,
            target,
            Vec::new(),
            Some(Effect::Table(table.clone())),
        ));
    }
    let (target, effect) = match step {
        EditStep::InsertTableRow {
            target,
            index,
            position,
            cells,
        } => (
            target,
            Effect::TableLine(
                TableEdit::InsertRow,
                *index,
                *position,
                cells.clone(),
                TableColumnWidth::Split,
            ),
        ),
        EditStep::DeleteTableRow { target, index } => (
            target,
            Effect::TableLine(
                TableEdit::DeleteRow,
                *index,
                TableInsertPosition::After,
                Vec::new(),
                TableColumnWidth::Split,
            ),
        ),
        EditStep::InsertTableColumn {
            target,
            index,
            position,
            cells,
            width,
        } => (
            target,
            Effect::TableLine(
                TableEdit::InsertColumn,
                *index,
                *position,
                cells.clone(),
                *width,
            ),
        ),
        EditStep::DeleteTableColumn { target, index } => (
            target,
            Effect::TableLine(
                TableEdit::DeleteColumn,
                *index,
                TableInsertPosition::After,
                Vec::new(),
                TableColumnWidth::Split,
            ),
        ),
        EditStep::SetTableCellFill {
            target,
            range,
            color,
        } => (target, Effect::CellFill(*range, color.clone())),
        EditStep::SetTableCellBorders {
            target,
            range,
            border,
        } => (target, Effect::CellBorders(*range, border.clone())),
        EditStep::MergeTableCells { target, range } => (target, Effect::Merge(*range)),
        EditStep::SplitTableCell {
            target,
            row,
            column,
        } => (target, Effect::Split(*row, *column)),
        EditStep::DistributeTable {
            target,
            axis,
            range,
        } => (target, Effect::Distribute(*axis, *range)),
        EditStep::SetTableStyleOptions { target, options } => {
            (target, Effect::TableStyle(*options))
        }
        _ => unreachable!("only table steps"),
    };
    let requested = EditTarget::Shape(target.clone());
    let shape = slide_shape(deck, target, &requested)?;
    let Some(pptx_parse::GraphicFrameData::Table(table)) = shape
        .graphic
        .as_ref()
        .filter(|_| shape.table_structure.is_some())
    else {
        return Err(unsupported(
            format!("shape {} is not an editable table", quoted(&shape.id)),
            &requested,
        ));
    };
    let (rows, columns) = (table.rows.len() as u32, table.grid.len() as u32);
    let in_range = |range: &TableCellRange| {
        range.first_row.max(range.last_row) < rows
            && range.first_column.max(range.last_column) < columns
    };
    match &effect {
        Effect::TableLine(edit, line, position, cells, width) => session
            .check_table_edit_with_width(
                *edit,
                &target.slide_id,
                &target.shape_id,
                *line,
                *position,
                cells,
                *width,
            )
            .map_err(|error| invalid(error, &requested))?,
        Effect::CellFill(range, color) => {
            if !in_range(range) {
                return Err(invalid("the cell range is outside the table", &requested));
            }
            shape_fill(color.as_deref()).map_err(|error| invalid(error, &requested))?;
        }
        Effect::CellBorders(range, border) => {
            if !in_range(range) {
                return Err(invalid("the cell range is outside the table", &requested));
            }
            if let Some(color) = &border.color {
                crate::deck::color_value(color).map_err(|error| invalid(error, &requested))?;
            }
            if border
                .width_pt
                .is_some_and(|width| !width.is_finite() || !(0.0..=1_000.0).contains(&width))
            {
                return Err(invalid(
                    "the border width is outside 0 to 1000 points",
                    &requested,
                ));
            }
        }
        Effect::Merge(range) | Effect::Distribute(_, Some(range)) if !in_range(range) => {
            return Err(invalid("the cell range is outside the table", &requested));
        }
        Effect::Split(row, column) if *row >= rows || *column >= columns => {
            return Err(invalid("the cell is outside the table", &requested));
        }
        _ => {}
    }
    Ok(match effect {
        Effect::TableLine(..) | Effect::Merge(_) | Effect::Split(..) => {
            Planned::whole_shape(index, target, Some(effect))
        }
        effect => Planned::table_format(index, target, Some(effect)),
    })
}

/// Runs the plan on `stage`: effects that keep offsets first, then text changes from the end
/// of each story backwards, so every captured offset stays valid when its step runs.
fn execute(stage: &DeckSession, steps: &[Planned]) -> EditResult<BTreeMap<u32, Vec<String>>> {
    let context = EditCtx::local("batch");
    let run = |planned: &Planned| -> EditResult<Vec<String>> {
        let slide = planned.slide_id.as_str();
        let shape = planned.shape_id.as_deref().unwrap_or_default();
        let story = planned.story_id.as_deref().unwrap_or_default();
        match &planned.effect {
            None => {}
            Some(Effect::Insert { at, text, style }) => {
                stage.insert_text(&context, story, *at, text, style)?;
            }
            Some(Effect::Replace {
                start,
                end,
                text,
                style,
            }) => {
                stage.replace_text(&context, story, *start, *end, text, style)?;
            }
            Some(Effect::Delete { start, end }) => {
                stage.delete_text(&context, story, *start, *end)?;
            }
            Some(Effect::Format { start, end, patch }) => {
                stage.format_text(&context, story, *start, *end, patch)?;
            }
            Some(Effect::Align {
                start,
                end,
                alignment,
            }) => {
                stage.set_paragraph_alignment(
                    &context,
                    story,
                    *start,
                    *end,
                    alignment.as_deref(),
                )?;
            }
            Some(Effect::Paragraphs { start, end, patch }) => {
                stage.set_paragraph_properties(&context, story, *start, *end, patch)?;
            }
            Some(Effect::Link { start, end, link }) => {
                stage.set_text_link(&context, story, *start, *end, link.as_ref())?;
            }
            Some(Effect::Notes(text)) => stage.set_slide_notes(&context, slide, text)?,
            Some(Effect::Background(background)) => {
                stage.set_slide_background(&context, slide, background.as_ref())?;
            }
            Some(Effect::Rect(rect)) => {
                stage.set_shape_rect(&context, slide, shape, *rect)?;
            }
            Some(Effect::Fill(color)) => {
                stage.set_shape_fill(&context, slide, shape, color.as_deref())?;
            }
            Some(Effect::Stroke(stroke)) => {
                stage.set_shape_stroke(&context, slide, shape, stroke)?;
            }
            Some(Effect::Adjust(adjustments)) => {
                stage.set_shape_adjust(&context, slide, shape, adjustments)?;
            }
            Some(Effect::Orientation(entry)) => {
                stage.set_shape_transforms(&context, slide, std::slice::from_ref(entry))?;
            }
            Some(Effect::Arrange(ids, mode, relative)) => {
                stage.arrange_shapes(&context, slide, ids, *mode, *relative)?;
            }
            Some(Effect::Group(ids)) => {
                return Ok(vec![stage.group_shapes(&context, slide, ids)?.shape_id]);
            }
            Some(Effect::Ungroup(ids)) => {
                return Ok(stage.ungroup_shapes(&context, slide, ids)?.shape_ids);
            }
            Some(Effect::Duplicate(ids, dx, dy)) => {
                return Ok(stage
                    .duplicate_shapes(&context, slide, ids, *dx, *dy)?
                    .shape_ids);
            }
            Some(Effect::Remove(ids)) => {
                stage.remove_shapes(&context, slide, ids)?;
            }
            Some(Effect::Reorder(ids, order)) => {
                stage.reorder_shapes(&context, slide, ids, *order)?;
            }
            Some(Effect::Line(line)) => {
                return Ok(vec![stage.add_line(&context, slide, line)?.shape_id]);
            }
            Some(Effect::Crop(crop)) => {
                stage.set_picture_crop(&context, slide, shape, crop)?;
            }
            Some(Effect::Picture(media)) => {
                stage.replace_picture(&context, slide, shape, media)?;
            }
            Some(Effect::ResetPicture(size)) => {
                stage.reset_picture(&context, slide, shape, *size)?;
            }
            Some(Effect::AltText(draft)) => {
                stage.set_shape_alt_text(&context, slide, shape, draft)?;
            }
            Some(Effect::Table(draft)) => {
                return Ok(vec![stage.add_table(&context, slide, draft)?.shape_id]);
            }
            Some(Effect::TableLine(edit, line, position, cells, width)) => {
                match edit {
                    TableEdit::InsertRow => {
                        stage.insert_table_row(&context, slide, shape, *line, *position, cells)?
                    }
                    TableEdit::DeleteRow => {
                        stage.delete_table_row(&context, slide, shape, *line)?
                    }
                    TableEdit::InsertColumn => stage.insert_table_column_with_width(
                        &context, slide, shape, *line, *position, cells, *width,
                    )?,
                    TableEdit::DeleteColumn => {
                        stage.delete_table_column(&context, slide, shape, *line)?
                    }
                };
            }
            Some(Effect::CellFill(range, color)) => {
                stage.set_table_cell_fill(&context, slide, shape, *range, color.as_deref())?;
            }
            Some(Effect::CellBorders(range, border)) => {
                stage.set_table_cell_borders(&context, slide, shape, *range, border)?;
            }
            Some(Effect::Merge(range)) => {
                stage.merge_table_cells(&context, slide, shape, *range)?;
            }
            Some(Effect::Split(row, column)) => {
                stage.split_table_cell(&context, slide, shape, *row, *column)?;
            }
            Some(Effect::Distribute(axis, range)) => {
                stage.distribute_table(&context, slide, shape, *axis, *range)?;
            }
            Some(Effect::TableStyle(options)) => {
                stage.set_table_style_options(&context, slide, shape, options)?;
            }
        }
        Ok(Vec::new())
    };
    let (mut moving, fixed): (Vec<&Planned>, Vec<&Planned>) = steps
        .iter()
        .filter(|planned| planned.effect.is_some())
        .partition(|planned| planned.shift().is_some());
    moving.sort_by_key(|planned| Reverse(planned.shift().map(|(start, _)| start)));
    let mut created = BTreeMap::new();
    for planned in fixed.into_iter().chain(moving) {
        let ids = run(planned).map_err(|error| {
            EditError::InvalidState(format!("staged step {} failed: {error}", planned.index))
        })?;
        if !ids.is_empty() {
            created.insert(planned.index, ids);
        }
    }
    Ok(created)
}

/// Receipts in request order; unapplied receipts keep their pre-batch targets.
fn receipts(
    steps: &[Planned],
    applied: bool,
    created: &BTreeMap<u32, Vec<String>>,
) -> Vec<EditReceipt> {
    let shifted = |story: Option<&str>, raw: u32| -> u32 {
        if !applied {
            return raw;
        }
        let delta: i64 = steps
            .iter()
            .filter(|planned| planned.story_id.as_deref() == story)
            .filter_map(Planned::shift)
            .filter(|(start, _)| *start < raw)
            .map(|(_, delta)| delta)
            .sum();
        (i64::from(raw) + delta).max(0) as u32
    };
    steps
        .iter()
        .map(|planned| {
            let story = planned.story_id.as_deref();
            let target = match (&planned.location, &planned.target) {
                (Location::Grown { start, len }, EditTarget::Range(range)) => {
                    let start = shifted(story, *start);
                    EditTarget::Range(TextRange {
                        start,
                        end: start + len,
                        ..range.clone()
                    })
                }
                (Location::Kept, EditTarget::Range(range)) => EditTarget::Range(TextRange {
                    start: shifted(story, range.start),
                    end: shifted(story, range.end),
                    ..range.clone()
                }),
                _ => planned.target.clone(),
            };
            EditReceipt {
                step_index: planned.index,
                changed: applied && planned.effect.is_some(),
                target,
                shape_ids: created.get(&planned.index).cloned().unwrap_or_default(),
            }
        })
        .collect()
}

impl DeckSession {
    fn plan(&self, request: &EditRequest) -> EditResult<Result<Plan, EditRefusal>> {
        let nonce = self.version_nonce.load(Ordering::Relaxed);
        let epoch = self.epoch();
        let version = version_token(nonce, epoch);
        let refuse = |failure: EditFailure| -> EditResult<Result<Plan, EditRefusal>> {
            Ok(Err(refusal(version.clone(), failure)))
        };
        if let Err(failure) = check_budget(request) {
            return refuse(failure);
        }
        if request.expect_version != version {
            return refuse(failure(
                EditFailureCode::StaleVersion,
                "the deck changed since the expected version was read",
                None,
            ));
        }
        if self.has_pending_updates() {
            return refuse(pending_failure());
        }
        let before = self.snapshot()?;
        let mut steps: Vec<Planned> = Vec::with_capacity(request.steps.len());
        {
            let deck = Deck::new(&before, &self.package);
            for (index, step) in request.steps.iter().enumerate() {
                let index = index as u32;
                let planned = match plan_step(self, &deck, index, step) {
                    Ok(planned) => planned,
                    Err(failure) => return refuse(failure.at(index)),
                };
                if let Some(earlier) = steps.iter().find(|earlier| earlier.conflicts(&planned)) {
                    let mut conflict = failure(
                        EditFailureCode::OverlappingSteps,
                        format!("step {index} conflicts with step {}", earlier.index),
                        Some(&planned.target),
                    )
                    .at(index);
                    conflict.conflicting_step_index = Some(earlier.index);
                    return refuse(conflict);
                }
                steps.push(planned);
            }
        }
        Ok(Ok(Plan {
            base_version: version,
            nonce,
            epoch,
            id_counter: self.id_counter.load(Ordering::Relaxed),
            source: request.source,
            before,
            steps,
        }))
    }

    /// Executes a plan on a private stage and rehearses its adoption. `None` when the staged
    /// deck equals the captured one.
    fn stage_plan(&self, plan: &Plan) -> EditResult<Result<Option<Staged>, EditRefusal>> {
        let refuse = |code: EditFailureCode, message: String| {
            Ok(Err(refusal(
                plan.base_version.clone(),
                failure(code, message, None),
            )))
        };
        let base = self.state_update_v1();
        if base.len() > MAX_STAGING_BYTES {
            return refuse(
                EditFailureCode::LimitExceeded,
                format!("batches stage decks of at most {MAX_STAGING_BYTES} bytes"),
            );
        }
        let base_state = self.doc.transact().state_vector();
        let stage = self.stage()?;
        let created = execute(&stage, &plan.steps)?;
        let staged = match stage.validated_snapshot() {
            Ok(staged) => staged,
            Err(error) => {
                return refuse(
                    EditFailureCode::Unsupported,
                    format!("the batch would leave the deck invalid: {error}"),
                );
            }
        };
        if staged == plan.before
            && crate::save::collect_east_asian_fonts(&stage.doc, &staged)?
                == crate::save::collect_east_asian_fonts(&self.doc, &plan.before)?
        {
            return Ok(Ok(None));
        }
        for planned in plan.steps.iter().filter(|planned| planned.effect.is_some()) {
            let Some(story) = &planned.story_id else {
                continue;
            };
            if let Some(paragraph) = planned
                .paragraphs
                .iter()
                .find(|paragraph| !keeps_fields(&self.package, &staged, story, paragraph))
            {
                let failure = unsupported(
                    format!(
                        "saving would turn a field of paragraph {} into plain text",
                        quoted(paragraph)
                    ),
                    &planned.target,
                )
                .at(planned.index);
                return Ok(Err(refusal(plan.base_version.clone(), failure)));
            }
        }
        let (bytes, update) = stage.staged_update(&base_state)?;
        if bytes.len() > MAX_UPDATE_BYTES {
            return refuse(
                EditFailureCode::LimitExceeded,
                format!("a batch's update may not exceed {MAX_UPDATE_BYTES} bytes"),
            );
        }
        self.rehearse(&base, &bytes, &stage, &staged)?;
        Ok(Ok(Some(Staged {
            stage,
            update,
            created,
        })))
    }

    fn check_commit(&self, plan: &Plan) -> Result<(), EditRefusal> {
        if self.version_nonce.load(Ordering::Relaxed) != plan.nonce
            || self.epoch() != plan.epoch
            || self.id_counter.load(Ordering::Relaxed) != plan.id_counter
        {
            return Err(refusal(
                self.version(),
                failure(
                    EditFailureCode::StaleVersion,
                    "the deck changed while the batch was staged",
                    None,
                ),
            ));
        }
        if self.has_pending_updates() {
            return Err(refusal(self.version(), pending_failure()));
        }
        Ok(())
    }

    /// Resolves, stages and rehearses a batch like [`DeckSession::apply_edits`], then discards
    /// it: nothing changes and no ids are reserved. `Err` means an internal failure.
    pub fn validate_edits(&self, request: &EditRequest) -> EditResult<ValidationOutcome> {
        let plan = match self.plan(request)? {
            Ok(plan) => plan,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let would_apply = plan.would_apply()
            && match self.stage_plan(&plan)? {
                Ok(staged) => staged.is_some(),
                Err(refusal) => return Ok(Err(refusal)),
            };
        Ok(Ok(EditValidation {
            previews: plan
                .steps
                .iter()
                .map(|planned| EditPreview {
                    step_index: planned.index,
                    target: planned.target.clone(),
                    would_change: would_apply && planned.effect.is_some(),
                })
                .collect(),
            base_version: plan.base_version,
            would_apply,
        }))
    }

    /// Applies every step or none, resolving all targets against `expect_version`. Policy
    /// failures come back as an [`EditRefusal`] with the deck, history and id allocation
    /// untouched; `Err` means an internal failure. An applied batch commits one transaction.
    pub fn apply_edits(&self, request: &EditRequest) -> EditResult<EditOutcome> {
        let plan = match self.plan(request)? {
            Ok(plan) => plan,
            Err(refusal) => return Ok(Err(refusal)),
        };
        let staged = if plan.would_apply() {
            match self.stage_plan(&plan)? {
                Ok(staged) => staged,
                Err(refusal) => return Ok(Err(refusal)),
            }
        } else {
            None
        };
        let Some(staged) = staged else {
            let version = plan.base_version.clone();
            return Ok(Ok(plan.application(false, version, &BTreeMap::new())));
        };
        if let Err(refusal) = self.check_commit(&plan) {
            return Ok(Err(refusal));
        }
        let adoption = match request.history {
            EditHistory::Separate => Adoption::Tracked,
            EditHistory::None => Adoption::Untracked,
        };
        self.adopt(&staged.stage, staged.update, adoption)?;
        Ok(Ok(plan.application(true, self.version(), &staged.created)))
    }
}
