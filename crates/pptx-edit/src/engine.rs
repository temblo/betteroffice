use std::collections::{BTreeMap, VecDeque};
use std::fmt;
use std::sync::{Arc, Mutex};

use base64::Engine as _;
use serde::{Deserialize, Serialize};
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::Encode;
use yrs::{StickyIndex, Subscription};

use crate::structured::{PptxExportOptions, export_outcome_json};
use crate::{
    CaretAnchor, CommentFlavor, DeckSession, DeckSnapshot, EditCtx, EditRequest, FindRequest,
    MAX_REQUEST_BYTES, PictureDraft, PresetShapeDraft, ReadRequest, ShapeDraft, ShapeReceipt,
    ShapeRect, ShapeStroke, SlideReceipt, TextReceipt, TextStyle, TextStylePatch, TransformReceipt,
    UpdateEvent, UpdateOrigin, outcome_json, oversized_request,
};

pub fn parse_pptx_json(data: &[u8]) -> Result<String, EngineError> {
    let package =
        pptx_parse::parse_pptx(data).map_err(|error| EngineError::message(error.to_string()))?;
    serde_json::to_string(&package).map_err(|error| EngineError::message(error.to_string()))
}

pub fn parse_pptx_json_without_media(data: &[u8]) -> Result<String, EngineError> {
    let package =
        pptx_parse::parse_pptx(data).map_err(|error| EngineError::message(error.to_string()))?;
    let metadata = PptxPackageWithoutMedia {
        presentation: &package.presentation,
        slides: &package.slides,
        layouts: &package.layouts,
        masters: &package.masters,
        themes: &package.themes,
        charts: &package.charts,
        diagram_drawings: &package.diagram_drawings,
        media: package
            .media
            .iter()
            .map(|part| MediaSummary {
                part_path: &part.part_path,
                content_type: &part.content_type,
                byte_length: part.bytes.len(),
            })
            .collect(),
        table_styles: &package.table_styles,
        comment_authors: &package.comment_authors,
        comments: &package.comments,
        comment_flavor: &package.comment_flavor,
        relationships: &package.relationships,
        shape_elements: package.models_connectors().then_some("withConnectors"),
    };
    serde_json::to_string(&metadata).map_err(|error| EngineError::message(error.to_string()))
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct PptxPackageWithoutMedia<'a> {
    presentation: &'a pptx_parse::Presentation,
    slides: &'a [pptx_parse::Slide],
    layouts: &'a [pptx_parse::SlideLayout],
    masters: &'a [pptx_parse::SlideMaster],
    themes: &'a [pptx_parse::ThemePart],
    charts: &'a [pptx_parse::ChartPart],
    #[serde(skip_serializing_if = "Vec::is_empty")]
    diagram_drawings: &'a Vec<pptx_parse::DiagramDrawing>,
    media: Vec<MediaSummary<'a>>,
    #[serde(skip_serializing_if = "ooxml_drawingml::TableStyleList::is_empty")]
    table_styles: &'a ooxml_drawingml::TableStyleList,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    comment_authors: &'a Vec<pptx_parse::CommentAuthor>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    comments: &'a Vec<pptx_parse::Comment>,
    #[serde(skip_serializing_if = "Option::is_none")]
    comment_flavor: &'a Option<pptx_parse::CommentFlavor>,
    relationships: &'a BTreeMap<String, Vec<pptx_parse::Relationship>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    shape_elements: Option<&'static str>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct MediaSummary<'a> {
    part_path: &'a str,
    content_type: &'a str,
    byte_length: usize,
}

pub fn version() -> &'static str {
    env!("CARGO_PKG_VERSION")
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct EngineError {
    pub kind: ErrorKind,
    pub message: String,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub enum ErrorKind {
    /// thrown as a plain string (today: JsValue::from_str)
    Message,
    /// thrown as an Error named "PresentationPeerError" with a string `code` property (today: peer_error)
    Peer { code: String },
    /// thrown as an Error named "PptxEditDecodeError" (today: validateEditsJson decode failure)
    Decode,
    /// thrown as an Error named "PptxResourceLimitError" (a font, image or text budget refused)
    ResourceLimit,
}

impl EngineError {
    pub fn message(message: impl Into<String>) -> Self {
        Self {
            kind: ErrorKind::Message,
            message: message.into(),
        }
    }

    pub fn peer(code: String, message: String) -> Self {
        Self {
            kind: ErrorKind::Peer { code },
            message,
        }
    }

    pub fn decode(message: String) -> Self {
        Self {
            kind: ErrorKind::Decode,
            message,
        }
    }

    pub fn resource_limit(message: String) -> Self {
        Self {
            kind: ErrorKind::ResourceLimit,
            message,
        }
    }
}

impl fmt::Display for EngineError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.message)
    }
}

impl std::error::Error for EngineError {}

#[derive(Clone, Copy)]
pub struct Host {
    pub entropy: fn() -> u64,
    pub timer_ms: fn() -> f64,
}

pub struct Document {
    session: DeckSession,
    update_observer: Option<UpdateObserver>,
    host: Host,
}

struct UpdateObserver {
    pending: Arc<Mutex<VecDeque<UpdateEvent>>>,
    _subscription: Subscription,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SearchTextArgs {
    query: String,
    #[serde(default)]
    case_sensitive: bool,
    limit: Option<u32>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct FindAllTextArgs {
    query: crate::TextQuery,
    #[serde(default)]
    limit: Option<u32>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ReplaceAllTextArgs {
    query: crate::TextQuery,
    replacement: String,
    #[serde(default)]
    source: crate::EditSource,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct StoryArgs {
    story_id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct StoryFormattingArgs {
    slide_id: String,
    shape_id: String,
    story_id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct AnchorCaretArgs {
    story_id: String,
    index: u32,
}

/// A caret anchor across the JSON boundary: the story and its base64 v1-encoded sticky index.
#[derive(Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
struct CaretAnchorJson {
    story_id: String,
    position: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct InsertTextArgs {
    story_id: String,
    index: u32,
    text: String,
    #[serde(default)]
    style: TextStyle,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct DeleteTextArgs {
    story_id: String,
    start: u32,
    end: u32,
    #[serde(default)]
    allow_paragraph_join: bool,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct FormatTextArgs {
    story_id: String,
    start: u32,
    end: u32,
    #[serde(default)]
    patch: TextStylePatch,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SetParagraphAlignmentArgs {
    story_id: String,
    start: u32,
    end: u32,
    #[serde(default)]
    alignment: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SetParagraphPropertiesArgs {
    story_id: String,
    start: u32,
    end: u32,
    properties: crate::ParagraphPropertiesPatch,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SetTextLinkArgs {
    story_id: String,
    start: u32,
    end: u32,
    #[serde(deserialize_with = "crate::batch::nullable")]
    link: Option<crate::HyperlinkTarget>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct AddCommentArgs {
    slide_id: String,
    #[serde(flatten)]
    draft: crate::CommentDraft,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct CommentTextArgs {
    comment_id: String,
    text: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct ReplyCommentArgs {
    comment_id: String,
    author: String,
    #[serde(default)]
    initials: String,
    text: String,
    created: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct CommentPositionArgs {
    comment_id: String,
    x_emu: i64,
    y_emu: i64,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct CommentStatusArgs {
    comment_id: String,
    resolved: bool,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct CommentIdArgs {
    comment_id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct CommentFlavorArgs {
    flavor: CommentFlavor,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct ParagraphBreakArgs {
    story_id: String,
    index: u32,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct InsertSlideArgs {
    index: u32,
    layout_part_path: Option<String>,
    #[serde(default)]
    instantiate_placeholders: bool,
    #[serde(default)]
    section_id: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SlideArgs {
    slide_id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SetSlideNotesArgs {
    slide_id: String,
    text: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SetSlideLayoutArgs {
    slide_id: String,
    layout_part_path: String,
    #[serde(default)]
    mapping: Vec<(String, u32)>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct MoveSlideArgs {
    slide_id: String,
    to_index: u32,
    #[serde(default)]
    section_id: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SlideLayoutMappingArgs {
    slide_id: String,
    layout_part_path: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SlideTransitionArgs {
    slide_id: String,
    transition: crate::TransitionPatch,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct AddAnimationArgs {
    slide_id: String,
    animation: crate::AnimationDraft,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SetAnimationArgs {
    slide_id: String,
    animation_id: String,
    patch: crate::AnimationPatch,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct AnimationArgs {
    slide_id: String,
    animation_id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct MoveAnimationArgs {
    slide_id: String,
    animation_id: String,
    to_index: u32,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SlideHiddenArgs {
    slide_id: String,
    hidden: bool,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SlideBackgroundArgs {
    slide_id: String,
    background: crate::SlideBackgroundDraft,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct AddSectionArgs {
    before_slide_id: String,
    name: String,
    #[serde(default)]
    first_name: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct RenameSectionArgs {
    section_id: String,
    name: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SectionArgs {
    section_id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct MoveSectionArgs {
    section_id: String,
    to_index: u32,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SlideSizeArgs {
    size: crate::SlideSize,
    #[serde(default)]
    mode: crate::SlideSizeMode,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SetStoryParagraphsArgs {
    story_id: String,
    paragraphs: Vec<crate::TextParagraphDraft>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct AddTextBoxArgs {
    slide_id: String,
    draft: ShapeDraft,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct AddShapeArgs {
    slide_id: String,
    draft: PresetShapeDraft,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct AddPictureArgs {
    slide_id: String,
    name: String,
    rect: ShapeRect,
    content_type: String,
    /// The image bytes, base64-encoded: JSON has no binary payload of its own.
    media_base64: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct PictureCropArgs {
    slide_id: String,
    shape_id: String,
    crop: crate::PictureCropFractions,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ReplacePictureArgs {
    slide_id: String,
    shape_id: String,
    media: crate::PictureMedia,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ResetPictureArgs {
    slide_id: String,
    shape_id: String,
    #[serde(default)]
    size: bool,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct AddMediaArgs {
    slide_id: String,
    media: crate::MediaDraft,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct MediaOptionsArgs {
    slide_id: String,
    shape_id: String,
    options: crate::MediaOptionsPatch,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct MediaFileArgs {
    asset: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ThemeArgs {
    theme: crate::ThemeDefinition,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct BuiltinThemeArgs {
    id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ThemeColorArgs {
    slot: String,
    color: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ThemeFontArgs {
    slot: crate::ThemeFontSlot,
    typeface: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ChartDataArgs {
    slide_id: String,
    shape_id: String,
    table: crate::ChartTable,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct AltTextArgs {
    slide_id: String,
    shape_id: String,
    alt_text: crate::AltTextDraft,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct AddTableArgs {
    slide_id: String,
    draft: crate::TableDraft,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct TableFillArgs {
    slide_id: String,
    shape_id: String,
    range: crate::TableCellRange,
    color: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct TableBordersArgs {
    slide_id: String,
    shape_id: String,
    range: crate::TableCellRange,
    border: crate::TableBorderDraft,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct TableRangeArgs {
    slide_id: String,
    shape_id: String,
    range: crate::TableCellRange,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct TableCellArgs {
    slide_id: String,
    shape_id: String,
    row: u32,
    column: u32,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct DistributeTableArgs {
    slide_id: String,
    shape_id: String,
    axis: crate::TableAxis,
    #[serde(default)]
    range: Option<crate::TableCellRange>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct TableStyleArgs {
    slide_id: String,
    shape_id: String,
    options: crate::TableStyleOptions,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct TableCheckArgs {
    edit: crate::TableEdit,
    slide_id: String,
    shape_id: String,
    index: u32,
    #[serde(default)]
    position: Option<crate::TableInsertPosition>,
    #[serde(default)]
    cells: Vec<String>,
    #[serde(default)]
    width: crate::TableColumnWidth,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct TableArgs {
    slide_id: String,
    shape_id: String,
    index: u32,
    #[serde(default)]
    position: Option<crate::TableInsertPosition>,
    #[serde(default)]
    cells: Vec<String>,
    #[serde(default)]
    width: crate::TableColumnWidth,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct ShapeArgs {
    slide_id: String,
    shape_id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct MoveShapeArgs {
    slide_id: String,
    shape_id: String,
    x: i64,
    y: i64,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct ResizeShapeArgs {
    slide_id: String,
    shape_id: String,
    width: i64,
    height: i64,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SetShapeRectArgs {
    slide_id: String,
    shape_id: String,
    rect: ShapeRect,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SetShapeFillArgs {
    slide_id: String,
    shape_id: String,
    color: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SetShapeStrokeArgs {
    slide_id: String,
    shape_id: String,
    #[serde(default)]
    stroke: ShapeStroke,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SetShapeTransformsArgs {
    slide_id: String,
    entries: Vec<crate::ShapeTransformEntry>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ArrangeShapesArgs {
    slide_id: String,
    shape_ids: Vec<String>,
    mode: crate::ArrangeMode,
    #[serde(default)]
    relative: Option<crate::ArrangeRelative>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ShapeListArgs {
    slide_id: String,
    shape_ids: Vec<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct DuplicateShapesArgs {
    slide_id: String,
    shape_ids: Vec<String>,
    #[serde(default)]
    dx: i64,
    #[serde(default)]
    dy: i64,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct AddLineArgs {
    slide_id: String,
    draft: crate::LineDraft,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct SetShapeAdjustArgs {
    slide_id: String,
    shape_id: String,
    adjustments: BTreeMap<String, f64>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct HistoryResult {
    applied: bool,
    snapshot: DeckSnapshot,
}

/// boundary stage latencies of one profiled edit, in milliseconds.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct EditProfile {
    parse_ms: f64,
    apply_ms: f64,
    serialize_ms: f64,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct HistoryProfile {
    undo_ms: f64,
    snapshot_ms: f64,
    serialize_ms: f64,
}

#[derive(Deserialize)]
struct ProposalIdArgs {
    id: String,
    #[serde(default)]
    force: bool,
}

impl Document {
    pub fn open_replay_baseline(
        source: &[u8],
        client_id: Option<f64>,
        initial_update: Option<Vec<u8>>,
        host: Host,
    ) -> Result<Document, EngineError> {
        let client_id = client_id
            .map(|id| {
                if !id.is_finite()
                    || id.fract() != 0.0
                    || id < 1.0
                    || id > crate::MAX_SAFE_CLIENT_ID as f64
                {
                    return Err(peer_error(crate::peer::PeerError::new(
                        "clientId",
                        "client id must be a positive safe integer below Number.MAX_SAFE_INTEGER",
                    )));
                }
                Ok(id as u64)
            })
            .transpose()?;
        DeckSession::open_replay_baseline(source, client_id, initial_update.as_deref())
            .map(|session| Self::opened(session, host))
            .map_err(peer_error)
    }

    pub fn peer_hydration_json(&self, fonts_json: &str) -> Result<String, EngineError> {
        let fonts = serde_json::from_str(fonts_json).map_err(|error| peer_error(error.into()))?;
        self.session.peer_identity(fonts).map_err(peer_error)
    }

    pub fn open_peer_deck_json(
        source: &[u8],
        identity_json: &str,
        initial_update: Option<Vec<u8>>,
        host: Host,
    ) -> Result<Document, EngineError> {
        DeckSession::open_peer_deck(source, identity_json, initial_update.as_deref())
            .map(|session| Self {
                session,
                update_observer: None,
                host,
            })
            .map_err(peer_error)
    }

    pub fn register_peer_fonts_json(&self, fonts_json: &str) -> Result<(), EngineError> {
        let fonts = serde_json::from_str(fonts_json).map_err(|error| peer_error(error.into()))?;
        self.session.register_peer_fonts(fonts).map_err(peer_error)
    }

    pub fn adopt_peer_identity(&self) -> Result<(), EngineError> {
        self.session.adopt_peer_identity().map_err(peer_error)
    }

    pub fn replay_json(&self, envelope: &str) -> Result<String, EngineError> {
        self.session.replay_json(envelope).map_err(peer_error)
    }

    pub fn validate_proposal_json(&self, args: &str) -> Result<String, EngineError> {
        let preview = self.session.stage().map_err(message_error)?;
        json(preview.propose(parse_args(args)?).map_err(proposal_error)?)
    }

    pub fn propose_json(&self, args: &str) -> Result<String, EngineError> {
        json(
            self.session
                .propose(parse_args(args)?)
                .map_err(proposal_error)?,
        )
    }

    pub fn list_proposals_json(&self) -> Result<String, EngineError> {
        json(self.session.proposals().map_err(proposal_error)?)
    }

    pub fn proposal_slide_strip_json(&self, id: &str) -> Result<String, EngineError> {
        json(
            self.session
                .proposal_slide_strip(id)
                .map_err(proposal_error)?,
        )
    }

    pub fn preview_proposal_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ProposalIdArgs = parse_args(args)?;
        json(
            self.session
                .preview_proposal(&args.id)
                .map_err(proposal_error)?,
        )
    }

    pub fn accept_proposal_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ProposalIdArgs = parse_args(args)?;
        json(
            self.session
                .accept_proposal(&args.id, args.force)
                .map_err(proposal_error)?,
        )
    }

    pub fn reject_proposal_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ProposalIdArgs = parse_args(args)?;
        json(self.session.reject_proposal(&args.id))
    }

    /// Opens a session that can exchange updates. It is not marked collaborative until
    /// `setCollaborative` is called.
    pub fn open_collaborative(
        bytes: &[u8],
        client_id: f64,
        host: Host,
    ) -> Result<Document, EngineError> {
        let client_id = parse_client_id(client_id)?;
        DeckSession::open(bytes, client_id)
            .map(|session| Self::opened(session, host))
            .map_err(message_error)
    }

    /// `source` is the file the update was seeded from; when it matches the
    /// recorded fingerprint the session keeps its part bytes and can save, and
    /// failing to reattach it throws.
    /// Any other bytes fall back to the bare update session, whose `saveBytes`
    /// fails — joining a room must not depend on carrying the right file.
    pub fn open_collaborative_from_update(
        update: &[u8],
        client_id: f64,
        source: Option<Vec<u8>>,
        host: Host,
    ) -> Result<Document, EngineError> {
        let client_id = parse_client_id(client_id)?;
        let session = DeckSession::open_from_update(update, client_id).map_err(message_error)?;
        let session = match source {
            Some(source) if session.seeded_from(&source).map_err(message_error)? => {
                session.attach_source_owned(source).map_err(message_error)?
            }
            _ => session,
        };
        Ok(Self::opened(session, host))
    }

    pub fn client_id(&self) -> f64 {
        self.session.client_id() as f64
    }

    pub fn snapshot_json(&self) -> Result<String, EngineError> {
        json(self.session.view_snapshot().map_err(message_error)?)
    }

    pub fn session_metadata_json(&self) -> Result<String, EngineError> {
        json(self.session.session_metadata().map_err(message_error)?)
    }

    // Version-checked host edits. Requests and results are JSON; policy outcomes come back as
    // `{"ok":true,...}` or `{"ok":false,"version","failure":{"code","message","stepIndex"?,
    // "conflictingStepIndex"?,"target"?}}`, while malformed requests throw.

    /// The session-scoped version token of the committed deck state.
    pub fn document_version(&self) -> String {
        self.session.version().to_string()
    }

    /// `{"slideIds"?}` -> `{"ok":true,"version","slides","stories"}`.
    pub fn read_content_json(&self, request: &str) -> Result<String, EngineError> {
        if request.len() > MAX_REQUEST_BYTES {
            return self.oversized();
        }
        let request: ReadRequest = parse_args(request)?;
        outcome_json(&self.session.read_content(&request).map_err(message_error)?)
            .map_err(message_error)
    }

    pub fn read_command_content_json(&self, request: &str) -> Result<String, EngineError> {
        if request.len() > MAX_REQUEST_BYTES {
            return self.oversized();
        }
        let request: ReadRequest = parse_args(request)?;
        outcome_json(
            &self
                .session
                .read_command_content(&request)
                .map_err(message_error)?,
        )
        .map_err(message_error)
    }

    /// `{"text","within"?,"limit"?}` -> `{"ok":true,"version","matches","truncated"}`.
    pub fn find_text_json(&self, request: &str) -> Result<String, EngineError> {
        if request.len() > MAX_REQUEST_BYTES {
            return self.oversized();
        }
        let request: FindRequest = parse_args(request)?;
        outcome_json(&self.session.find_text(&request).map_err(message_error)?)
            .map_err(message_error)
    }

    /// Runs every check of `applyEditsJson`, staging included, without changing anything:
    /// `{"ok":true,"baseVersion","wouldApply","previews"}`.
    pub fn validate_edits_json(&self, request: &str) -> Result<String, EngineError> {
        if request.len() > MAX_REQUEST_BYTES {
            return self.oversized();
        }
        let request: EditRequest = serde_json::from_str(request)
            .map_err(|error| EngineError::decode(error.to_string()))?;
        outcome_json(
            &self
                .session
                .validate_edits(&request)
                .map_err(message_error)?,
        )
        .map_err(message_error)
    }

    /// Applies a batch all-or-nothing: `{"ok":true,"baseVersion","version","applied","source",
    /// "changedSlides","changedStories","receipts"}`.
    pub fn apply_edits_json(&self, request: &str) -> Result<String, EngineError> {
        if request.len() > MAX_REQUEST_BYTES {
            return self.oversized();
        }
        let request: EditRequest = parse_args(request)?;
        outcome_json(&self.session.apply_edits(&request).map_err(message_error)?)
            .map_err(message_error)
    }

    /// Structured export of the committed deck: `{"includeHiddenSlides"?,"includeHiddenShapes"?,
    /// "includeNotes"?,"includeComments"?,"includeFormatting"?,"maxBlocks"?,"maxBytes"?}` ->
    /// `{"ok":true,"version","content"}` or `{"ok":false,"version","failure"}`. Nothing changes.
    pub fn export_structured_json(&self, options: &str) -> Result<String, EngineError> {
        let options: PptxExportOptions = parse_args(options)?;
        export_outcome_json(
            &self
                .session
                .export_structured(&options)
                .map_err(message_error)?,
        )
        .map_err(message_error)
    }

    /// `exportStructuredJson` rendered as Markdown from the same read:
    /// `{"ok":true,"version","content":{"markdown","anchors","diagnostics","truncated"}}`.
    pub fn export_markdown_json(&self, options: &str) -> Result<String, EngineError> {
        let options: PptxExportOptions = parse_args(options)?;
        export_outcome_json(
            &self
                .session
                .export_markdown(&options)
                .map_err(message_error)?,
        )
        .map_err(message_error)
    }

    pub fn search_text_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SearchTextArgs = parse_args(args)?;
        json(
            self.session
                .search_text(
                    &args.query,
                    args.case_sensitive,
                    args.limit.map(|value| value as usize),
                )
                .map_err(message_error)?,
        )
    }

    /// Every occurrence of a query in the slides' text, tables and notes:
    /// `{"query":{"text","matchCase"?,"wholeWord"?,"includeNotes"?},"limit"?}` ->
    /// `{"matches","truncated"}`. Nothing changes.
    pub fn find_all_text_json(&self, args: &str) -> Result<String, EngineError> {
        let args: FindAllTextArgs = parse_args(args)?;
        json(
            self.session
                .find_all_text(&args.query, args.limit.map(|value| value as usize))
                .map_err(message_error)?,
        )
    }

    /// Replaces every replaceable occurrence as one change:
    /// `{"query","replacement","source"?}` -> `{"ok":true,"replaced","skipped",...}` or a refusal.
    pub fn replace_all_text_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ReplaceAllTextArgs = parse_args(args)?;
        outcome_json(
            &self
                .session
                .replace_all_text(&args.query, &args.replacement, args.source)
                .map_err(message_error)?,
        )
        .map_err(message_error)
    }

    pub fn story_json(&self, args: &str) -> Result<String, EngineError> {
        let args: StoryArgs = parse_args(args)?;
        json(self.session.story(&args.story_id).map_err(message_error)?)
    }

    pub fn story_formatting_json(&self, args: &str) -> Result<String, EngineError> {
        let args: StoryFormattingArgs = parse_args(args)?;
        json(
            self.session
                .story_formatting(&args.slide_id, &args.shape_id, &args.story_id)
                .map_err(message_error)?,
        )
    }

    /// Anchors a caret offset so that later edits, undo and remote updates move it.
    pub fn anchor_caret_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AnchorCaretArgs = parse_args(args)?;
        let anchor = self
            .session
            .anchor_caret(&args.story_id, args.index)
            .map_err(message_error)?;
        json(CaretAnchorJson {
            position: base64::engine::general_purpose::STANDARD.encode(anchor.position.encode_v1()),
            story_id: anchor.story_id,
        })
    }

    /// The current offset of an anchor from `anchorCaretJson`, or `null` once its story is gone.
    pub fn resolve_caret_anchor_json(&self, args: &str) -> Result<String, EngineError> {
        let args: CaretAnchorJson = parse_args(args)?;
        let bytes = base64::engine::general_purpose::STANDARD
            .decode(args.position)
            .map_err(message_error)?;
        let position = StickyIndex::decode_v1(&bytes).map_err(message_error)?;
        json(self.session.resolve_caret_anchor(&CaretAnchor {
            story_id: args.story_id,
            position,
        }))
    }

    pub fn media_bytes(&self, part_path: &str) -> Result<Vec<u8>, EngineError> {
        self.session.media_bytes(part_path).map_err(message_error)
    }

    /// Serializes the deck back to `.pptx` bytes, edits included.
    pub fn save_bytes(&self) -> Result<Vec<u8>, EngineError> {
        self.session.save().map_err(message_error)
    }

    pub fn encode_state_vector(&self) -> Vec<u8> {
        self.session.encode_state_vector_v1()
    }

    pub fn encode_state_as_update(&self) -> Vec<u8> {
        self.session.encode_state_as_update_v1()
    }

    pub fn encode_diff(&self, remote_state_vector: &[u8]) -> Result<Vec<u8>, EngineError> {
        self.session
            .encode_diff_v1(remote_state_vector)
            .map_err(message_error)
    }

    pub fn set_collaborative(&self) -> Result<(), EngineError> {
        self.session.set_collaborative().map_err(message_error)
    }

    pub fn apply_update_json(&self, update: &[u8]) -> Result<String, EngineError> {
        json(
            self.session
                .apply_update_v1(update)
                .map_err(message_error)?,
        )
    }

    pub fn start_update_observation(&mut self) -> Result<(), EngineError> {
        if self.update_observer.is_some() {
            return Ok(());
        }
        let pending = Arc::new(Mutex::new(VecDeque::new()));
        let observed = Arc::clone(&pending);
        let subscription = self
            .session
            .observe_update_v1(move |event| {
                observed
                    .lock()
                    .unwrap_or_else(|poisoned| poisoned.into_inner())
                    .push_back(event);
            })
            .map_err(message_error)?;
        self.update_observer = Some(UpdateObserver {
            pending,
            _subscription: subscription,
        });
        Ok(())
    }

    pub fn clear_update_observation(&mut self) {
        self.update_observer = None;
    }

    pub fn drain_update_event(&self) -> Vec<u8> {
        let Some(observer) = &self.update_observer else {
            return Vec::new();
        };
        let event = observer
            .pending
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .pop_front();
        let Some(event) = event else {
            return Vec::new();
        };
        let mut encoded = Vec::with_capacity(event.update.len() + 1);
        encoded.push(match event.origin {
            UpdateOrigin::Local => 0,
            UpdateOrigin::Remote => 1,
        });
        encoded.extend_from_slice(&event.update);
        encoded
    }

    pub fn insert_text_json(&self, args: &str) -> Result<String, EngineError> {
        json(self.insert_text(parse_args(args)?)?)
    }

    pub fn insert_text_profiled_json(&self, args: &str) -> Result<String, EngineError> {
        let mut timer = self.host.timer_ms;
        profiled(args, &mut timer, |args| self.insert_text(args))
    }

    pub fn delete_text_json(&self, args: &str) -> Result<String, EngineError> {
        json(self.delete_text(parse_args(args)?)?)
    }

    pub fn delete_text_profiled_json(&self, args: &str) -> Result<String, EngineError> {
        let mut timer = self.host.timer_ms;
        profiled(args, &mut timer, |args| self.delete_text(args))
    }

    pub fn format_text_json(&self, args: &str) -> Result<String, EngineError> {
        let args: FormatTextArgs = parse_args(args)?;
        json(
            self.session
                .format_text(
                    &local_context(),
                    &args.story_id,
                    args.start,
                    args.end,
                    &args.patch,
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_paragraph_alignment_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetParagraphAlignmentArgs = parse_args(args)?;
        json(
            self.session
                .set_paragraph_alignment(
                    &local_context(),
                    &args.story_id,
                    args.start,
                    args.end,
                    args.alignment.as_deref(),
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_paragraph_properties_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetParagraphPropertiesArgs = parse_args(args)?;
        json(
            self.session
                .set_paragraph_properties(
                    &local_context(),
                    &args.story_id,
                    args.start,
                    args.end,
                    &args.properties,
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_text_link_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetTextLinkArgs = parse_args(args)?;
        json(
            self.session
                .set_text_link(
                    &local_context(),
                    &args.story_id,
                    args.start,
                    args.end,
                    args.link.as_ref(),
                )
                .map_err(message_error)?,
        )
    }

    pub fn add_comment_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AddCommentArgs = parse_args(args)?;
        json(
            self.session
                .add_comment_draft(&local_context(), &args.slide_id, &args.draft)
                .map_err(message_error)?,
        )
    }

    pub fn set_comment_text_json(&self, args: &str) -> Result<String, EngineError> {
        let args: CommentTextArgs = parse_args(args)?;
        json(
            self.session
                .set_comment_text(&local_context(), &args.comment_id, &args.text)
                .map_err(message_error)?,
        )
    }

    pub fn reply_to_comment_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ReplyCommentArgs = parse_args(args)?;
        json(
            self.session
                .reply_to_comment(
                    &local_context(),
                    &args.comment_id,
                    &args.author,
                    &args.initials,
                    &args.text,
                    &args.created,
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_comment_position_json(&self, args: &str) -> Result<String, EngineError> {
        let args: CommentPositionArgs = parse_args(args)?;
        json(
            self.session
                .set_comment_position(&local_context(), &args.comment_id, args.x_emu, args.y_emu)
                .map_err(message_error)?,
        )
    }

    pub fn set_comment_status_json(&self, args: &str) -> Result<String, EngineError> {
        let args: CommentStatusArgs = parse_args(args)?;
        json(
            self.session
                .set_comment_status(&local_context(), &args.comment_id, args.resolved)
                .map_err(message_error)?,
        )
    }

    pub fn remove_comment_json(&self, args: &str) -> Result<String, EngineError> {
        let args: CommentIdArgs = parse_args(args)?;
        json(
            self.session
                .remove_comment(&local_context(), &args.comment_id)
                .map_err(message_error)?,
        )
    }

    pub fn set_comment_flavor_json(&self, args: &str) -> Result<String, EngineError> {
        let args: CommentFlavorArgs = parse_args(args)?;
        json(
            self.session
                .set_comment_flavor(&local_context(), args.flavor)
                .map_err(message_error)?,
        )
    }

    pub fn comments_json(&self) -> Result<String, EngineError> {
        json(self.session.comments().map_err(message_error)?)
    }

    /// `"legacy"` or `"modern"`: only modern comments can be resolved.
    pub fn comment_flavor_json(&self) -> Result<String, EngineError> {
        json(self.session.comment_flavor().map_err(message_error)?)
    }

    pub fn insert_paragraph_break_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ParagraphBreakArgs = parse_args(args)?;
        json(
            self.session
                .insert_paragraph_break(&local_context(), &args.story_id, args.index)
                .map_err(message_error)?,
        )
    }

    pub fn set_story_paragraphs_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetStoryParagraphsArgs = parse_args(args)?;
        json(
            self.session
                .set_story_paragraphs(&local_context(), &args.story_id, &args.paragraphs)
                .map_err(message_error)?,
        )
    }

    pub fn insert_table_row_json(&self, args: &str) -> Result<String, EngineError> {
        let args: TableArgs = parse_args(args)?;
        json(
            self.session
                .insert_table_row(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    args.index,
                    args.position
                        .ok_or_else(|| message_error("position must be before or after"))?,
                    &args.cells,
                )
                .map_err(message_error)?,
        )
    }

    pub fn check_table_edit_json(&self, args: &str) -> Result<(), EngineError> {
        let args: TableCheckArgs = parse_args(args)?;
        let insert = matches!(
            args.edit,
            crate::TableEdit::InsertRow | crate::TableEdit::InsertColumn
        );
        let position = match args.position {
            Some(position) => position,
            None if insert => return Err(message_error("position must be before or after")),
            None => crate::TableInsertPosition::After,
        };
        self.session
            .check_table_edit_with_width(
                args.edit,
                &args.slide_id,
                &args.shape_id,
                args.index,
                position,
                &args.cells,
                args.width,
            )
            .map_err(message_error)
    }

    pub fn delete_table_row_json(&self, args: &str) -> Result<String, EngineError> {
        let args: TableArgs = parse_args(args)?;
        json(
            self.session
                .delete_table_row(&local_context(), &args.slide_id, &args.shape_id, args.index)
                .map_err(message_error)?,
        )
    }

    pub fn insert_table_column_json(&self, args: &str) -> Result<String, EngineError> {
        let args: TableArgs = parse_args(args)?;
        json(
            self.session
                .insert_table_column_with_width(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    args.index,
                    args.position
                        .ok_or_else(|| message_error("position must be before or after"))?,
                    &args.cells,
                    args.width,
                )
                .map_err(message_error)?,
        )
    }

    pub fn delete_table_column_json(&self, args: &str) -> Result<String, EngineError> {
        let args: TableArgs = parse_args(args)?;
        json(
            self.session
                .delete_table_column(&local_context(), &args.slide_id, &args.shape_id, args.index)
                .map_err(message_error)?,
        )
    }

    pub fn insert_slide_json(&self, args: &str) -> Result<String, EngineError> {
        json(self.insert_slide(parse_args(args)?)?)
    }

    pub fn duplicate_slide_json(&self, args: &str) -> Result<String, EngineError> {
        let args: MoveSlideArgs = parse_args(args)?;
        if args.section_id.is_some() {
            return Err(message_error("duplicateSlide takes no sectionId"));
        }
        json(
            self.session
                .duplicate_slide(&local_context(), &args.slide_id, args.to_index)
                .map_err(message_error)?,
        )
    }

    pub fn insert_slide_profiled_json(&self, args: &str) -> Result<String, EngineError> {
        let mut timer = self.host.timer_ms;
        profiled(args, &mut timer, |args| self.insert_slide(args))
    }

    pub fn delete_slide_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SlideArgs = parse_args(args)?;
        json(
            self.session
                .delete_slide(&local_context(), &args.slide_id)
                .map_err(message_error)?,
        )
    }

    pub fn set_slide_layout_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetSlideLayoutArgs = parse_args(args)?;
        self.session
            .set_slide_layout(
                &local_context(),
                &args.slide_id,
                &args.layout_part_path,
                &args.mapping,
            )
            .map_err(message_error)?;
        json(())
    }

    pub fn set_slide_notes_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetSlideNotesArgs = parse_args(args)?;
        self.session
            .set_slide_notes(&local_context(), &args.slide_id, &args.text)
            .map_err(message_error)?;
        json(())
    }

    pub fn slide_layout_mapping_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SlideLayoutMappingArgs = parse_args(args)?;
        json(
            self.session
                .slide_layout_mapping(&args.slide_id, &args.layout_part_path)
                .map_err(message_error)?,
        )
    }

    pub fn set_slide_hidden_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SlideHiddenArgs = parse_args(args)?;
        json(
            self.session
                .set_slide_hidden(&local_context(), &args.slide_id, args.hidden)
                .map_err(message_error)?,
        )
    }

    pub fn slide_motion_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SlideArgs = parse_args(args)?;
        json(
            self.session
                .slide_motion(&args.slide_id)
                .map_err(message_error)?,
        )
    }

    pub fn set_slide_transition_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SlideTransitionArgs = parse_args(args)?;
        json(
            self.session
                .set_slide_transition(&local_context(), &args.slide_id, &args.transition)
                .map_err(message_error)?,
        )
    }

    pub fn add_animation_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AddAnimationArgs = parse_args(args)?;
        json(
            self.session
                .add_animation(&local_context(), &args.slide_id, &args.animation)
                .map_err(message_error)?,
        )
    }

    pub fn set_animation_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetAnimationArgs = parse_args(args)?;
        json(
            self.session
                .set_animation(
                    &local_context(),
                    &args.slide_id,
                    &args.animation_id,
                    &args.patch,
                )
                .map_err(message_error)?,
        )
    }

    pub fn remove_animation_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AnimationArgs = parse_args(args)?;
        json(
            self.session
                .remove_animation(&local_context(), &args.slide_id, &args.animation_id)
                .map_err(message_error)?,
        )
    }

    pub fn move_animation_json(&self, args: &str) -> Result<String, EngineError> {
        let args: MoveAnimationArgs = parse_args(args)?;
        json(
            self.session
                .move_animation(
                    &local_context(),
                    &args.slide_id,
                    &args.animation_id,
                    args.to_index,
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_slide_background_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SlideBackgroundArgs = parse_args(args)?;
        json(
            self.session
                .set_slide_background_draft(&local_context(), &args.slide_id, &args.background)
                .map_err(message_error)?,
        )
    }

    pub fn add_section_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AddSectionArgs = parse_args(args)?;
        json(
            self.session
                .add_section(
                    &local_context(),
                    &args.before_slide_id,
                    &args.name,
                    args.first_name.as_deref(),
                )
                .map_err(message_error)?,
        )
    }

    pub fn rename_section_json(&self, args: &str) -> Result<String, EngineError> {
        let args: RenameSectionArgs = parse_args(args)?;
        json(
            self.session
                .rename_section(&local_context(), &args.section_id, &args.name)
                .map_err(message_error)?,
        )
    }

    pub fn remove_section_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SectionArgs = parse_args(args)?;
        json(
            self.session
                .remove_section(&local_context(), &args.section_id)
                .map_err(message_error)?,
        )
    }

    pub fn move_section_json(&self, args: &str) -> Result<String, EngineError> {
        let args: MoveSectionArgs = parse_args(args)?;
        json(
            self.session
                .move_section(&local_context(), &args.section_id, args.to_index)
                .map_err(message_error)?,
        )
    }

    pub fn set_slide_size_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SlideSizeArgs = parse_args(args)?;
        json(
            self.session
                .set_slide_size(&local_context(), &args.size, args.mode)
                .map_err(message_error)?,
        )
    }

    pub fn materialize_masters_json(&self) -> Result<String, EngineError> {
        json(self.session.materialize_masters().map_err(message_error)?)
    }

    pub fn set_master_view(&self, on: bool) {
        self.session.set_master_view(on);
    }

    pub fn master_view(&self) -> bool {
        self.session.master_view()
    }

    pub fn move_slide_json(&self, args: &str) -> Result<String, EngineError> {
        let args: MoveSlideArgs = parse_args(args)?;
        json(
            match &args.section_id {
                Some(section) => self.session.move_slide_in_section(
                    &local_context(),
                    &args.slide_id,
                    args.to_index,
                    section,
                ),
                None => self
                    .session
                    .move_slide(&local_context(), &args.slide_id, args.to_index),
            }
            .map_err(message_error)?,
        )
    }

    pub fn add_text_box_json(&self, args: &str) -> Result<String, EngineError> {
        json(self.add_text_box(parse_args(args)?)?)
    }

    pub fn add_text_box_profiled_json(&self, args: &str) -> Result<String, EngineError> {
        let mut timer = self.host.timer_ms;
        profiled(args, &mut timer, |args| self.add_text_box(args))
    }

    pub fn add_shape_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AddShapeArgs = parse_args(args)?;
        json(
            self.session
                .add_shape(&local_context(), &args.slide_id, &args.draft)
                .map_err(message_error)?,
        )
    }

    pub fn add_picture_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AddPictureArgs = parse_args(args)?;
        crate::picture::check_encoded_picture(&args.media_base64).map_err(message_error)?;
        let media_bytes = base64::engine::general_purpose::STANDARD
            .decode(&args.media_base64)
            .map_err(|error| message_error(format!("invalid image data: {error}")))?;
        let draft = PictureDraft {
            name: args.name,
            rect: args.rect,
            content_type: args.content_type,
            media_bytes,
        };
        json(
            self.session
                .add_picture(&local_context(), &args.slide_id, &draft)
                .map_err(message_error)?,
        )
    }

    pub fn set_picture_crop_json(&self, args: &str) -> Result<String, EngineError> {
        let args: PictureCropArgs = parse_args(args)?;
        json(
            self.session
                .set_picture_crop(&local_context(), &args.slide_id, &args.shape_id, &args.crop)
                .map_err(message_error)?,
        )
    }

    pub fn replace_picture_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ReplacePictureArgs = parse_args(args)?;
        json(
            self.session
                .replace_picture(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    &args.media,
                )
                .map_err(message_error)?,
        )
    }

    pub fn reset_picture_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ResetPictureArgs = parse_args(args)?;
        json(
            self.session
                .reset_picture(&local_context(), &args.slide_id, &args.shape_id, args.size)
                .map_err(message_error)?,
        )
    }

    pub fn add_media_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AddMediaArgs = parse_args(args)?;
        json(
            self.session
                .add_media(&local_context(), &args.slide_id, &args.media)
                .map_err(message_error)?,
        )
    }

    pub fn set_media_options_json(&self, args: &str) -> Result<String, EngineError> {
        let args: MediaOptionsArgs = parse_args(args)?;
        json(
            self.session
                .set_media_options(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    &args.options,
                )
                .map_err(message_error)?,
        )
    }

    pub fn shape_media_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ShapeArgs = parse_args(args)?;
        json(
            self.session
                .shape_media(&args.slide_id, &args.shape_id)
                .map_err(message_error)?,
        )
    }

    /// The bytes of a media shape's asset.
    pub fn media_file_bytes(&self, args: &str) -> Result<Vec<u8>, EngineError> {
        let args: MediaFileArgs = parse_args(args)?;
        Ok(self
            .session
            .media_file(&args.asset)
            .map_err(message_error)?
            .1)
    }

    pub fn theme_json(&self) -> Result<String, EngineError> {
        json(self.session.theme().map_err(message_error)?)
    }

    pub fn builtin_themes_json(&self) -> Result<String, EngineError> {
        json(crate::builtin_themes())
    }

    /// The theme of the first master of a deck or template, from its bytes.
    pub fn theme_from_file_json(&self, bytes: &[u8]) -> Result<String, EngineError> {
        json(crate::theme_from_file(bytes).map_err(message_error)?)
    }

    pub fn apply_theme_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ThemeArgs = parse_args(args)?;
        json(
            self.session
                .apply_theme(&local_context(), &args.theme)
                .map_err(message_error)?,
        )
    }

    pub fn apply_builtin_theme_json(&self, args: &str) -> Result<String, EngineError> {
        let args: BuiltinThemeArgs = parse_args(args)?;
        json(
            self.session
                .apply_builtin_theme(&local_context(), &args.id)
                .map_err(message_error)?,
        )
    }

    pub fn set_theme_color_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ThemeColorArgs = parse_args(args)?;
        json(
            self.session
                .set_theme_color(&local_context(), &args.slot, &args.color)
                .map_err(message_error)?,
        )
    }

    pub fn set_theme_font_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ThemeFontArgs = parse_args(args)?;
        json(
            self.session
                .set_theme_font(&local_context(), args.slot, &args.typeface)
                .map_err(message_error)?,
        )
    }

    pub fn chart_data_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ShapeArgs = parse_args(args)?;
        json(
            self.session
                .chart_data(&args.slide_id, &args.shape_id)
                .map_err(message_error)?,
        )
    }

    pub fn set_chart_data_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ChartDataArgs = parse_args(args)?;
        json(
            self.session
                .set_chart_data(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    &args.table,
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_shape_alt_text_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AltTextArgs = parse_args(args)?;
        json(
            self.session
                .set_shape_alt_text(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    &args.alt_text,
                )
                .map_err(message_error)?,
        )
    }

    pub fn add_table_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AddTableArgs = parse_args(args)?;
        json(
            self.session
                .add_table(&local_context(), &args.slide_id, &args.draft)
                .map_err(message_error)?,
        )
    }

    pub fn set_table_cell_fill_json(&self, args: &str) -> Result<String, EngineError> {
        let args: TableFillArgs = parse_args(args)?;
        json(
            self.session
                .set_table_cell_fill(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    args.range,
                    args.color.as_deref(),
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_table_cell_borders_json(&self, args: &str) -> Result<String, EngineError> {
        let args: TableBordersArgs = parse_args(args)?;
        json(
            self.session
                .set_table_cell_borders(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    args.range,
                    &args.border,
                )
                .map_err(message_error)?,
        )
    }

    pub fn merge_table_cells_json(&self, args: &str) -> Result<String, EngineError> {
        let args: TableRangeArgs = parse_args(args)?;
        json(
            self.session
                .merge_table_cells(&local_context(), &args.slide_id, &args.shape_id, args.range)
                .map_err(message_error)?,
        )
    }

    pub fn split_table_cell_json(&self, args: &str) -> Result<String, EngineError> {
        let args: TableCellArgs = parse_args(args)?;
        json(
            self.session
                .split_table_cell(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    args.row,
                    args.column,
                )
                .map_err(message_error)?,
        )
    }

    pub fn distribute_table_json(&self, args: &str) -> Result<String, EngineError> {
        let args: DistributeTableArgs = parse_args(args)?;
        json(
            self.session
                .distribute_table(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    args.axis,
                    args.range,
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_table_style_options_json(&self, args: &str) -> Result<String, EngineError> {
        let args: TableStyleArgs = parse_args(args)?;
        json(
            self.session
                .set_table_style_options(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    &args.options,
                )
                .map_err(message_error)?,
        )
    }

    pub fn remove_shape_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ShapeArgs = parse_args(args)?;
        json(
            self.session
                .remove_shape(&local_context(), &args.slide_id, &args.shape_id)
                .map_err(message_error)?,
        )
    }

    pub fn bring_shape_to_front_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ShapeArgs = parse_args(args)?;
        json(
            self.session
                .bring_to_front(&local_context(), &args.slide_id, &args.shape_id)
                .map_err(message_error)?,
        )
    }

    pub fn send_shape_to_back_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ShapeArgs = parse_args(args)?;
        json(
            self.session
                .send_to_back(&local_context(), &args.slide_id, &args.shape_id)
                .map_err(message_error)?,
        )
    }

    pub fn bring_shape_forward_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ShapeArgs = parse_args(args)?;
        json(
            self.session
                .bring_forward(&local_context(), &args.slide_id, &args.shape_id)
                .map_err(message_error)?,
        )
    }

    pub fn send_shape_backward_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ShapeArgs = parse_args(args)?;
        json(
            self.session
                .send_backward(&local_context(), &args.slide_id, &args.shape_id)
                .map_err(message_error)?,
        )
    }

    pub fn move_shape_json(&self, args: &str) -> Result<String, EngineError> {
        json(self.move_shape(parse_args(args)?)?)
    }

    pub fn move_shape_profiled_json(&self, args: &str) -> Result<String, EngineError> {
        let mut timer = self.host.timer_ms;
        profiled(args, &mut timer, |args| self.move_shape(args))
    }

    pub fn resize_shape_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ResizeShapeArgs = parse_args(args)?;
        json(
            self.session
                .resize_shape(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    args.width,
                    args.height,
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_shape_rect_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetShapeRectArgs = parse_args(args)?;
        json(
            self.session
                .set_shape_rect(&local_context(), &args.slide_id, &args.shape_id, args.rect)
                .map_err(message_error)?,
        )
    }

    pub fn set_shape_fill_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetShapeFillArgs = parse_args(args)?;
        json(
            self.session
                .set_shape_fill(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    args.color.as_deref(),
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_shape_stroke_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetShapeStrokeArgs = parse_args(args)?;
        json(
            self.session
                .set_shape_stroke(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    &args.stroke,
                )
                .map_err(message_error)?,
        )
    }

    pub fn set_shape_transforms_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetShapeTransformsArgs = parse_args(args)?;
        json(
            self.session
                .set_shape_transforms(&local_context(), &args.slide_id, &args.entries)
                .map_err(message_error)?,
        )
    }

    pub fn arrange_shapes_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ArrangeShapesArgs = parse_args(args)?;
        json(
            self.session
                .arrange_shapes(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_ids,
                    args.mode,
                    args.relative,
                )
                .map_err(message_error)?,
        )
    }

    pub fn group_shapes_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ShapeListArgs = parse_args(args)?;
        json(
            self.session
                .group_shapes(&local_context(), &args.slide_id, &args.shape_ids)
                .map_err(message_error)?,
        )
    }

    pub fn ungroup_shapes_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ShapeListArgs = parse_args(args)?;
        json(
            self.session
                .ungroup_shapes(&local_context(), &args.slide_id, &args.shape_ids)
                .map_err(message_error)?,
        )
    }

    pub fn remove_shapes_json(&self, args: &str) -> Result<String, EngineError> {
        let args: ShapeListArgs = parse_args(args)?;
        json(
            self.session
                .remove_shapes(&local_context(), &args.slide_id, &args.shape_ids)
                .map_err(message_error)?,
        )
    }

    pub fn duplicate_shapes_json(&self, args: &str) -> Result<String, EngineError> {
        let args: DuplicateShapesArgs = parse_args(args)?;
        json(
            self.session
                .duplicate_shapes(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_ids,
                    args.dx,
                    args.dy,
                )
                .map_err(message_error)?,
        )
    }

    pub fn add_line_json(&self, args: &str) -> Result<String, EngineError> {
        let args: AddLineArgs = parse_args(args)?;
        json(
            self.session
                .add_line(&local_context(), &args.slide_id, &args.draft)
                .map_err(message_error)?,
        )
    }

    pub fn set_shape_adjust_json(&self, args: &str) -> Result<String, EngineError> {
        let args: SetShapeAdjustArgs = parse_args(args)?;
        json(
            self.session
                .set_shape_adjust(
                    &local_context(),
                    &args.slide_id,
                    &args.shape_id,
                    &args.adjustments,
                )
                .map_err(message_error)?,
        )
    }

    pub fn undo_capture_mode(&self) -> String {
        match self.session.undo_capture_mode() {
            crate::UndoCaptureMode::Auto => "auto",
            crate::UndoCaptureMode::Manual => "manual",
        }
        .to_owned()
    }

    pub fn set_undo_capture_mode(&self, mode: &str) -> Result<(), EngineError> {
        let mode = match mode {
            "auto" => crate::UndoCaptureMode::Auto,
            "manual" => crate::UndoCaptureMode::Manual,
            _ => return Err(message_error("undo capture mode must be auto or manual")),
        };
        self.session.set_undo_capture_mode(mode);
        Ok(())
    }

    pub fn add_undo_boundary(&self) {
        self.session.add_undo_barrier();
    }

    pub fn undo_json(&self) -> Result<String, EngineError> {
        json(HistoryResult {
            applied: self.session.undo(),
            snapshot: self.session.snapshot().map_err(message_error)?,
        })
    }

    pub fn undo_receipt_json(&self) -> Result<String, EngineError> {
        json(self.session.history_step(false).map_err(message_error)?)
    }

    pub fn redo_receipt_json(&self) -> Result<String, EngineError> {
        json(self.session.history_step(true).map_err(message_error)?)
    }

    /// `undoJson` timed at its undo, snapshot and serialize boundaries, as
    /// `{"receipt": ..., "profile": {"undoMs", "snapshotMs", "serializeMs"}}`.
    pub fn undo_profiled_json(&self) -> Result<String, EngineError> {
        let started = (self.host.timer_ms)();
        let applied = self.session.undo();
        let undone = (self.host.timer_ms)();
        let snapshot = self.session.snapshot().map_err(message_error)?;
        let snapshotted = (self.host.timer_ms)();
        let receipt = json(HistoryResult { applied, snapshot })?;
        let serialized = (self.host.timer_ms)();
        let profile = json(HistoryProfile {
            undo_ms: undone - started,
            snapshot_ms: snapshotted - undone,
            serialize_ms: serialized - snapshotted,
        })?;
        Ok(format!("{{\"receipt\":{receipt},\"profile\":{profile}}}"))
    }

    pub fn redo_json(&self) -> Result<String, EngineError> {
        json(HistoryResult {
            applied: self.session.redo(),
            snapshot: self.session.snapshot().map_err(message_error)?,
        })
    }

    pub fn can_undo(&self) -> bool {
        self.session.can_undo()
    }

    pub fn can_redo(&self) -> bool {
        self.session.can_redo()
    }
}

impl Document {
    fn oversized(&self) -> Result<String, EngineError> {
        outcome_json::<()>(&Err(oversized_request(self.session.version()))).map_err(message_error)
    }

    fn opened(session: DeckSession, host: Host) -> Self {
        session.rotate_version((host.entropy)());
        Self {
            session,
            update_observer: None,
            host,
        }
    }

    pub fn session(&self) -> &DeckSession {
        &self.session
    }

    fn insert_text(&self, args: InsertTextArgs) -> Result<TextReceipt, EngineError> {
        self.session
            .insert_text(
                &local_context(),
                &args.story_id,
                args.index,
                &args.text,
                &args.style,
            )
            .map_err(message_error)
    }

    fn delete_text(&self, args: DeleteTextArgs) -> Result<TextReceipt, EngineError> {
        if args.allow_paragraph_join {
            return self
                .session
                .delete_text_joining_paragraphs(
                    &local_context(),
                    &args.story_id,
                    args.start,
                    args.end,
                )
                .map_err(message_error);
        }
        self.session
            .delete_text(&local_context(), &args.story_id, args.start, args.end)
            .map_err(message_error)
    }

    fn insert_slide(&self, args: InsertSlideArgs) -> Result<SlideReceipt, EngineError> {
        if let Some(section) = &args.section_id {
            self.session.insert_slide_in_section(
                &local_context(),
                args.index,
                section,
                args.layout_part_path.as_deref(),
                args.instantiate_placeholders,
            )
        } else if args.instantiate_placeholders {
            self.session.insert_slide_with_placeholders(
                &local_context(),
                args.index,
                args.layout_part_path.as_deref(),
            )
        } else {
            self.session.insert_slide(
                &local_context(),
                args.index,
                args.layout_part_path.as_deref(),
            )
        }
        .map_err(message_error)
    }

    fn add_text_box(&self, args: AddTextBoxArgs) -> Result<ShapeReceipt, EngineError> {
        self.session
            .add_text_box(&local_context(), &args.slide_id, &args.draft)
            .map_err(message_error)
    }

    fn move_shape(&self, args: MoveShapeArgs) -> Result<TransformReceipt, EngineError> {
        self.session
            .move_shape(
                &local_context(),
                &args.slide_id,
                &args.shape_id,
                args.x,
                args.y,
            )
            .map_err(message_error)
    }
}

/// one edit timed by `now` at its parse, apply and serialize boundaries, as
/// `{"receipt": <the usual json>, "profile": {"parseMs", "applyMs", "serializeMs"}}`.
fn profiled<A: serde::de::DeserializeOwned, R: Serialize>(
    args: &str,
    now: &mut impl FnMut() -> f64,
    apply: impl FnOnce(A) -> Result<R, EngineError>,
) -> Result<String, EngineError> {
    let started = now();
    let args = parse_args(args)?;
    let parsed = now();
    let receipt = apply(args)?;
    let applied = now();
    let receipt = json(receipt)?;
    let serialized = now();
    let profile = json(EditProfile {
        parse_ms: parsed - started,
        apply_ms: applied - parsed,
        serialize_ms: serialized - applied,
    })?;
    Ok(format!("{{\"receipt\":{receipt},\"profile\":{profile}}}"))
}

fn local_context() -> EditCtx {
    EditCtx::local("wasm")
}

fn parse_args<T: serde::de::DeserializeOwned>(args: &str) -> Result<T, EngineError> {
    serde_json::from_str(args).map_err(message_error)
}

fn json(value: impl Serialize) -> Result<String, EngineError> {
    serde_json::to_string(&value).map_err(message_error)
}

fn parse_client_id(client_id: f64) -> Result<u64, EngineError> {
    if !client_id.is_finite()
        || client_id.fract() != 0.0
        || client_id < 1.0
        || client_id > super::MAX_SAFE_CLIENT_ID as f64
    {
        return Err(message_error(
            "client ID must be a positive safe integer below Number.MAX_SAFE_INTEGER",
        ));
    }
    Ok(client_id as u64)
}

fn message_error(error: impl fmt::Display) -> EngineError {
    EngineError::message(error.to_string())
}

fn peer_error(error: crate::peer::PeerError) -> EngineError {
    EngineError::peer(error.code, error.message)
}

fn proposal_error(error: crate::ProposalError) -> EngineError {
    match error {
        crate::ProposalError::Stale(targets) => EngineError::message(
            serde_json::json!({
                "code": "staleProposal", "targets": targets,
            })
            .to_string(),
        ),
        crate::ProposalError::PictureMediaTooLarge { total_bytes, limit_bytes } => EngineError::message(
            serde_json::json!({
                "code": "proposalPictureMediaTooLarge", "totalBytes": total_bytes, "limitBytes": limit_bytes,
            }).to_string(),
        ),
        other => message_error(other),
    }
}

#[cfg(test)]
mod tests {
    use serde_json::{Value, json};

    use super::{Document, Host};

    const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

    fn test_entropy() -> u64 {
        0
    }

    fn test_timer() -> f64 {
        0.0
    }

    const TEST_HOST: Host = Host {
        entropy: test_entropy,
        timer_ms: test_timer,
    };

    fn envelope(json: &str) -> Value {
        serde_json::from_str(json).unwrap()
    }

    #[test]
    fn text_box_json_rejects_unknown_inset_fields() {
        let document = Document::open_collaborative(DECK, 91.0, TEST_HOST).unwrap();
        let slide_id = &document.session().slide_ids().unwrap()[0];
        let draft = json!({
            "name": "Box",
            "rect": {"x": 0, "y": 0, "width": 1_000_000, "height": 500_000},
            "text": "Hi",
            "style": {},
            "textInsets": {"left": 0, "lIns": 0},
        });
        let insertion = json!({"slideId": slide_id, "draft": draft}).to_string();
        let proposal = json!({
            "agentId": "test",
            "edits": [{"type": "addTextBox", "slideId": slide_id, "draft": draft}],
        })
        .to_string();
        for result in [
            document.add_text_box_json(&insertion),
            document.validate_proposal_json(&proposal),
            document.propose_json(&proposal),
        ] {
            assert!(matches!(result, Err(error) if error.message.contains("unknown field `lIns`")));
        }
    }

    #[test]
    fn a_slide_summary_stamps_its_effects_so_a_trigger_change_shows() {
        let document = Document::open_collaborative(DECK, 92.0, TEST_HOST).unwrap();
        let session = document.session();
        let slide_id = session.slide_ids().unwrap()[0].clone();
        let shape_id = session.snapshot().unwrap().slides[0].shapes[0].id.clone();
        let context = crate::EditCtx::local("test");
        let stamp = || {
            let metadata = envelope(&document.session_metadata_json().unwrap());
            let slide = metadata["slides"]
                .as_array()
                .unwrap()
                .iter()
                .find(|slide| slide["id"] == slide_id.as_str())
                .unwrap()
                .clone();
            (
                slide["animations"].clone(),
                slide["animationsStamp"].clone(),
            )
        };
        let before = stamp();
        let effect = session
            .add_animation(
                &context,
                &slide_id,
                &crate::AnimationDraft {
                    shape_id,
                    class: crate::AnimationClass::Entrance,
                    effect: "fade".to_owned(),
                    direction: None,
                    amount: None,
                    trigger: None,
                    delay_ms: None,
                    duration_ms: None,
                    by_paragraph: None,
                    index: None,
                },
            )
            .unwrap()
            .animation_id;
        let added = stamp();
        assert_ne!(added.1, before.1);
        assert!(added.1.is_string());
        for patch in [
            crate::AnimationPatch {
                trigger: Some(crate::AnimationTrigger::AfterPrevious),
                ..crate::AnimationPatch::default()
            },
            crate::AnimationPatch {
                delay_ms: Some(250),
                ..crate::AnimationPatch::default()
            },
        ] {
            let earlier = stamp();
            session
                .set_animation(&context, &slide_id, &effect, &patch)
                .unwrap();
            let later = stamp();
            assert_eq!(later.0, earlier.0, "the count stays");
            assert_ne!(later.1, earlier.1, "{patch:?} changes the stamp");
        }
    }

    #[test]
    fn a_link_call_names_its_link_or_null() {
        let document = Document::open_collaborative(DECK, 91.0, TEST_HOST).unwrap();
        let read = envelope(&document.read_content_json("{}").unwrap());
        let story = read["stories"][0]["storyId"].as_str().unwrap().to_owned();
        let missing = json!({"storyId": story, "start": 0, "end": 1}).to_string();
        assert!(
            matches!(document.set_text_link_json(&missing), Err(error) if error.message.contains("missing field `link`"))
        );
        let removed = json!({"storyId": story, "start": 0, "end": 1, "link": null}).to_string();
        assert!(document.set_text_link_json(&removed).is_ok());
    }

    #[test]
    fn batch_envelopes_default_and_refuse_as_data() {
        let document = Document::open_collaborative(DECK, 91.0, TEST_HOST).unwrap();
        let version = document.document_version();
        let read = envelope(&document.read_content_json("{}").unwrap());
        assert_eq!(read["ok"], true);
        assert_eq!(read["version"], version.as_str());
        let story = &read["stories"][0];
        let target = json!({
            "kind": "range", "slideId": story["slideId"], "shapeId": story["shapeId"],
            "storyId": story["storyId"], "start": 0, "end": 0,
        });
        let request = json!({
            "expectVersion": version,
            "steps": [{"op": "insertText", "target": target, "at": "start", "text": "Draft: "}],
        })
        .to_string();

        let validated = envelope(&document.validate_edits_json(&request).unwrap());
        assert_eq!(validated["ok"], true);
        assert_eq!(validated["wouldApply"], true);
        assert_eq!(document.document_version(), version);

        let applied = envelope(&document.apply_edits_json(&request).unwrap());
        assert_eq!(applied["ok"], true);
        assert_eq!(applied["applied"], true);
        assert_eq!(applied["source"], "host");
        assert_eq!(applied["baseVersion"], version.as_str());
        assert_eq!(applied["version"], document.document_version().as_str());
        assert_eq!(applied["receipts"][0]["target"]["end"], 7);

        let stale = envelope(&document.apply_edits_json(&request).unwrap());
        assert_eq!(stale["ok"], false);
        assert_eq!(stale["failure"]["code"], "stale-version");
        assert_eq!(stale["version"], document.document_version().as_str());
        assert!(document.can_undo());

        let found = envelope(
            &document
                .find_text_json(r#"{"text":"Draft: ","limit":1}"#)
                .unwrap(),
        );
        assert_eq!(found["ok"], true);
        assert_eq!(found["matches"][0]["range"]["start"], 0);
        let empty = envelope(&document.find_text_json(r#"{"text":""}"#).unwrap());
        assert_eq!(empty["failure"]["code"], "invalid-step");
        let oversized = " ".repeat(crate::MAX_REQUEST_BYTES + 1);
        let refused = envelope(&document.apply_edits_json(&oversized).unwrap());
        assert_eq!(refused["ok"], false);
        assert_eq!(refused["failure"]["code"], "limit-exceeded");
        assert_eq!(refused["version"], document.document_version().as_str());
    }

    #[test]
    fn export_envelopes_carry_the_version_or_a_refusal() {
        let document = Document::open_collaborative(DECK, 94.0, TEST_HOST).unwrap();
        let version = document.document_version();
        let read = envelope(&document.export_structured_json("{}").unwrap());
        assert_eq!(read["ok"], true);
        assert_eq!(read["version"], version.as_str());
        assert_eq!(read["content"]["schemaVersion"], 1);
        assert_eq!(read["content"]["anchorScope"], "session");
        assert_eq!(read["content"]["readingOrder"], "shapeTree");
        let markdown = envelope(&document.export_markdown_json("{}").unwrap());
        assert_eq!(markdown["ok"], true);
        assert!(
            markdown["content"]["markdown"]
                .as_str()
                .unwrap()
                .starts_with("<!-- pptx-export:0 -->")
        );
        let refused = envelope(
            &document
                .export_structured_json(r#"{"maxBytes":8}"#)
                .unwrap(),
        );
        assert_eq!(refused["ok"], false);
        assert_eq!(refused["version"], version.as_str());
        assert_eq!(refused["failure"]["code"], "invalid-options");
        assert!(
            refused["failure"]
                .as_object()
                .unwrap()
                .get("target")
                .is_some_and(Value::is_null)
        );
        assert_eq!(document.document_version(), version);
    }

    #[test]
    fn documents_opened_from_the_same_bytes_never_share_versions() {
        let first = Document::open_collaborative(DECK, 92.0, TEST_HOST).unwrap();
        let second = Document::open_collaborative(DECK, 92.0, TEST_HOST).unwrap();
        assert_ne!(first.document_version(), second.document_version());
        let joined = Document::open_collaborative_from_update(
            &first.encode_state_as_update(),
            93.0,
            None,
            TEST_HOST,
        )
        .unwrap();
        assert_ne!(joined.document_version(), first.document_version());
    }
}
