use std::collections::{BTreeMap, BTreeSet};
use std::sync::atomic::Ordering;

use base64::Engine as _;
use serde::{Deserialize, Serialize, de::DeserializeOwned};
use serde_json::{Value, json};

use crate::peer::{PeerError, PeerOpening};
use crate::{
    ArrangeMode, ArrangeRelative, CommentFlavor, DeckSession, EditCtx, EditRequest,
    HyperlinkTarget, LineDraft, ParagraphPropertiesPatch, PictureDraft, PresetShapeDraft,
    ProposalEdit, ProposalRequest, ShapeDraft, ShapeRect, ShapeStroke, ShapeTransformEntry,
    TextStyle, TextStylePatch,
};

const MAX_SAFE_INTEGER: u64 = (1_u64 << 53) - 1;

#[derive(Default)]
pub(crate) struct ReplayState {
    pub ready: bool,
    pub opening: Option<PeerOpening>,
    pub sequence: u64,
    revision: u64,
    failed: bool,
    applying: bool,
}

impl ReplayState {
    pub(crate) fn can_capture(&self) -> bool {
        self.opening.is_none() && self.sequence == 0 && !self.failed && !self.applying
    }
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Envelope {
    sequence: u64,
    base_version: String,
    op: WireOp,
    #[serde(default)]
    expected_outcome: Option<Value>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct WireOp {
    method: String,
    args: Vec<Value>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Reply {
    sequence: u64,
    revision: u64,
    version: String,
    engine_version: String,
    consumed: bool,
    outcome: Value,
}

enum Op {
    InsertText(String, u32, String, TextStyle),
    DeleteText(String, u32, u32),
    FormatText(String, u32, u32, TextStylePatch),
    InsertParagraphBreak(String, u32),
    SetParagraphAlignment(String, u32, u32, Option<String>),
    SetParagraphProperties(String, u32, u32, ParagraphPropertiesPatch),
    SetTextLink(String, u32, u32, Option<HyperlinkTarget>),
    SetStoryParagraphs(String, Vec<crate::TextParagraphDraft>),
    InsertTableRow(String, String, u32, crate::TableInsertPosition, Vec<String>),
    DeleteTableRow(String, String, u32),
    InsertTableColumn(
        String,
        String,
        u32,
        crate::TableInsertPosition,
        Vec<String>,
        crate::TableColumnWidth,
    ),
    DeleteTableColumn(String, String, u32),
    InsertSlide(u32, Option<String>, bool),
    DuplicateSlide(String, u32),
    DeleteSlide(String),
    MoveSlide(String, u32, Option<String>),
    SetSlideNotes(String, String),
    SetSlideLayout(String, String, Vec<(String, u32)>),
    SetSlideHidden(String, bool),
    SetSlideBackground(String, crate::SlideBackgroundDraft),
    AddSection(String, String, Option<String>),
    RenameSection(String, String),
    RemoveSection(String),
    MoveSection(String, u32),
    SetSlideSize(crate::SlideSize, crate::SlideSizeMode),
    MaterializeMasters,
    SetSlideTransition(String, crate::TransitionPatch),
    AddAnimation(String, crate::AnimationDraft),
    SetAnimation(String, String, crate::AnimationPatch),
    RemoveAnimation(String, String),
    MoveAnimation(String, String, u32),
    AddTextBox(String, ShapeDraft),
    AddShape(String, PresetShapeDraft),
    AddPicture(String, PictureDraft),
    RemoveShape(String, String),
    MoveShape(String, String, i64, i64),
    ResizeShape(String, String, i64, i64),
    SetShapeRect(String, String, ShapeRect),
    SetShapeFill(String, String, Option<String>),
    SetShapeStroke(String, String, ShapeStroke),
    SetShapeAdjust(String, String, BTreeMap<String, f64>),
    SetShapeTransforms(String, Vec<ShapeTransformEntry>),
    ArrangeShapes(String, Vec<String>, ArrangeMode, Option<ArrangeRelative>),
    GroupShapes(String, Vec<String>),
    UngroupShapes(String, Vec<String>),
    RemoveShapes(String, Vec<String>),
    DuplicateShapes(String, Vec<String>, i64, i64),
    AddLine(String, LineDraft),
    SetPictureCrop(String, String, crate::PictureCropFractions),
    ReplacePicture(String, String, crate::PictureMedia),
    ResetPicture(String, String, bool),
    SetShapeAltText(String, String, crate::AltTextDraft),
    SetChartData(String, String, crate::ChartTable),
    AddMedia(String, crate::MediaDraft),
    SetMediaOptions(String, String, crate::MediaOptionsPatch),
    ApplyTheme(crate::ThemeDefinition),
    ApplyBuiltinTheme(String),
    SetThemeColor(String, String),
    SetThemeFont(crate::ThemeFontSlot, String),
    AddTable(String, crate::TableDraft),
    SetTableCellFill(String, String, crate::TableCellRange, Option<String>),
    SetTableCellBorders(
        String,
        String,
        crate::TableCellRange,
        crate::TableBorderDraft,
    ),
    MergeTableCells(String, String, crate::TableCellRange),
    SplitTableCell(String, String, u32, u32),
    DistributeTable(
        String,
        String,
        crate::TableAxis,
        Option<crate::TableCellRange>,
    ),
    SetTableStyleOptions(String, String, crate::TableStyleOptions),
    BringShapeToFront(String, String),
    SendShapeToBack(String, String),
    BringShapeForward(String, String),
    SendShapeBackward(String, String),
    AddComment(String, CommentDraft),
    ReplyToComment(String, ReplyDraft),
    SetCommentStatus(String, bool),
    SetCommentText(String, String),
    SetCommentPosition(String, Position),
    RemoveComment(String),
    SetCommentFlavor(CommentFlavor),
    Propose(ProposalRequest),
    AcceptProposal(String, bool),
    RejectProposal(String),
    ApplyEdits(EditRequest),
    ReplaceAllText(crate::TextQuery, String),
    AddUndoBoundary,
    Undo,
    Redo,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct CommentDraft {
    author: String,
    #[serde(default)]
    initials: String,
    text: String,
    created: String,
    #[serde(default)]
    x_emu: Option<i64>,
    #[serde(default)]
    y_emu: Option<i64>,
    #[serde(default)]
    shape_id: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ReplyDraft {
    author: String,
    #[serde(default)]
    initials: String,
    text: String,
    created: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Position {
    x_emu: i64,
    y_emu: i64,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct PictureJson {
    name: String,
    rect: ShapeRect,
    content_type: String,
    media_base64: String,
}

#[derive(Default, Deserialize)]
#[serde(deny_unknown_fields)]
struct AcceptOptions {
    #[serde(default)]
    force: bool,
}

#[derive(Default, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct InsertSlideOptions {
    #[serde(default)]
    instantiate_placeholders: bool,
}

fn tuple<T: DeserializeOwned>(args: Vec<Value>, min: usize, max: usize) -> Result<T, PeerError> {
    if args.len() < min || args.len() > max {
        return Err(PeerError::new("arguments", "wrong argument tuple length"));
    }
    let mut args = args;
    args.resize(max, Value::Null);
    Ok(serde_json::from_value(Value::Array(args))?)
}

fn validate_numbers(value: &Value, field: &str) -> Result<(), PeerError> {
    match value {
        Value::Number(number) => {
            let finite = number.as_f64().is_some_and(f64::is_finite);
            let integer_field = matches!(field, "x" | "y" | "width" | "height" | "xEmu" | "yEmu");
            if !finite
                || (integer_field
                    && !number
                        .as_i64()
                        .is_some_and(|n| n.unsigned_abs() <= MAX_SAFE_INTEGER))
            {
                return Err(PeerError::new(
                    "arguments",
                    format!("invalid numeric {field}"),
                ));
            }
        }
        Value::Array(array) => {
            for value in array {
                validate_numbers(value, field)?;
            }
        }
        Value::Object(object) => {
            for (field, value) in object {
                validate_numbers(value, field)?;
            }
        }
        _ => {}
    }
    Ok(())
}

fn canonical_numbers(value: &mut Value) {
    match value {
        Value::Number(number) if number.is_f64() => {
            let float = number.as_f64().unwrap_or(f64::NAN);
            if float.fract() == 0.0 && float >= -(2_f64.powi(63)) && float < 2_f64.powi(63) {
                *value = Value::from(float as i64);
            } else if float.fract() == 0.0 && float >= 0.0 && float < 2_f64.powi(64) {
                *value = Value::from(float as u64);
            }
        }
        Value::Array(items) => items.iter_mut().for_each(canonical_numbers),
        Value::Object(object) => object.values_mut().for_each(canonical_numbers),
        _ => {}
    }
}

fn fields(value: &Value, allowed: &[&str]) -> Result<(), PeerError> {
    let object = value
        .as_object()
        .ok_or_else(|| PeerError::new("arguments", "expected an object"))?;
    if object
        .keys()
        .any(|field| !allowed.contains(&field.as_str()))
    {
        return Err(PeerError::new("arguments", "unknown nested argument field"));
    }
    Ok(())
}

fn validate_nested(value: &Value) -> Result<(), PeerError> {
    match value {
        Value::Array(values) => {
            for value in values {
                validate_nested(value)?;
            }
        }
        Value::Object(object) => {
            for (key, value) in object {
                if !value.is_null() {
                    match key.as_str() {
                        "style" => fields(
                            value,
                            &[
                                "bold",
                                "italic",
                                "fontSizePt",
                                "color",
                                "fontFamily",
                                "underline",
                                "strike",
                                "spacingPt",
                                "baselinePct",
                                "caps",
                                "highlight",
                            ],
                        )?,
                        "patch" => fields(
                            value,
                            &[
                                "bold",
                                "italic",
                                "fontSizePt",
                                "color",
                                "fontFamily",
                                "underline",
                                "strike",
                                "spacingPt",
                                "baselinePct",
                                "highlight",
                            ],
                        )?,
                        "rect" => fields(value, &["x", "y", "width", "height"])?,
                        "stroke" => {
                            fields(value, &["color", "widthPt", "dash", "headEnd", "tailEnd"])?
                        }
                        "textInsets" => fields(value, &["left", "top", "right", "bottom"])?,
                        _ => {}
                    }
                }
                validate_nested(value)?;
            }
        }
        _ => {}
    }
    Ok(())
}

impl WireOp {
    fn parse(self) -> Result<Op, PeerError> {
        validate_numbers(&Value::Array(self.args.clone()), "")?;
        validate_nested(&Value::Array(self.args.clone()))?;
        match self.method.as_str() {
            "insertText" if self.args.get(3).is_some_and(|value| !value.is_null()) => fields(
                &self.args[3],
                &[
                    "bold",
                    "italic",
                    "fontSizePt",
                    "color",
                    "fontFamily",
                    "underline",
                    "strike",
                    "spacingPt",
                    "baselinePct",
                    "caps",
                    "highlight",
                ],
            )?,
            "formatText" if self.args.len() >= 4 => fields(
                &self.args[3],
                &[
                    "bold",
                    "italic",
                    "fontSizePt",
                    "color",
                    "fontFamily",
                    "underline",
                    "strike",
                    "spacingPt",
                    "baselinePct",
                    "highlight",
                ],
            )?,
            "addTextBox" if self.args.len() >= 2 => fields(
                &self.args[1],
                &["name", "rect", "text", "style", "autofit", "textInsets"],
            )?,
            "addShape" if self.args.len() >= 2 => {
                fields(&self.args[1], &["name", "geometry", "rect", "fill", "text"])?
            }
            "setShapeRect" if self.args.len() >= 3 => {
                fields(&self.args[2], &["x", "y", "width", "height"])?
            }
            "setShapeStroke" if self.args.len() >= 3 => fields(
                &self.args[2],
                &["color", "widthPt", "dash", "headEnd", "tailEnd"],
            )?,
            "insertSlide" if self.args.get(2).is_some_and(|value| !value.is_null()) => {
                fields(&self.args[2], &["instantiatePlaceholders"])?
            }
            _ => {}
        }
        let a = self.args;
        Ok(match self.method.as_str() {
            "insertText" => {
                let (id, at, text, style): (String, u32, String, Option<TextStyle>) =
                    tuple(a, 3, 4)?;
                Op::InsertText(id, at, text, style.unwrap_or_default())
            }
            "deleteText" => {
                let (id, start, end) = tuple(a, 3, 3)?;
                Op::DeleteText(id, start, end)
            }
            "formatText" => {
                let (id, start, end, patch) = tuple(a, 4, 4)?;
                Op::FormatText(id, start, end, patch)
            }
            "insertParagraphBreak" => {
                let (id, at) = tuple(a, 2, 2)?;
                Op::InsertParagraphBreak(id, at)
            }
            "setParagraphAlignment" => {
                let (id, start, end, align) = tuple(a, 4, 4)?;
                Op::SetParagraphAlignment(id, start, end, align)
            }
            "setParagraphProperties" => {
                let (id, start, end, patch) = tuple(a, 4, 4)?;
                Op::SetParagraphProperties(id, start, end, patch)
            }
            "setTextLink" => {
                let (id, start, end, link) = tuple(a, 4, 4)?;
                Op::SetTextLink(id, start, end, link)
            }
            "setStoryParagraphs" => {
                let (id, paragraphs) = tuple(a, 2, 2)?;
                Op::SetStoryParagraphs(id, paragraphs)
            }
            "insertTableRow" => {
                let (slide, shape, index, position, cells): (
                    String,
                    String,
                    u32,
                    crate::TableInsertPosition,
                    Option<Vec<String>>,
                ) = tuple(a, 4, 5)?;
                Op::InsertTableRow(slide, shape, index, position, cells.unwrap_or_default())
            }
            "deleteTableRow" => {
                let (slide, shape, index) = tuple(a, 3, 3)?;
                Op::DeleteTableRow(slide, shape, index)
            }
            "insertTableColumn" => {
                let (slide, shape, index, position, cells, width): (
                    String,
                    String,
                    u32,
                    crate::TableInsertPosition,
                    Option<Vec<String>>,
                    Option<crate::TableColumnWidth>,
                ) = tuple(a, 4, 6)?;
                Op::InsertTableColumn(
                    slide,
                    shape,
                    index,
                    position,
                    cells.unwrap_or_default(),
                    width.unwrap_or_default(),
                )
            }
            "deleteTableColumn" => {
                let (slide, shape, index) = tuple(a, 3, 3)?;
                Op::DeleteTableColumn(slide, shape, index)
            }
            "insertSlide" => {
                let (index, layout, options): (u32, Option<String>, Option<InsertSlideOptions>) =
                    tuple(a, 1, 3)?;
                Op::InsertSlide(
                    index,
                    layout,
                    options.unwrap_or_default().instantiate_placeholders,
                )
            }
            "duplicateSlide" => {
                let (id, index) = tuple(a, 2, 2)?;
                Op::DuplicateSlide(id, index)
            }
            "deleteSlide" => {
                let (id,) = tuple(a, 1, 1)?;
                Op::DeleteSlide(id)
            }
            "moveSlide" => {
                let (id, index, section) = tuple(a, 2, 3)?;
                Op::MoveSlide(id, index, section)
            }
            "setSlideLayout" => {
                let (id, layout, mapping): (String, String, Option<Vec<(String, String)>>) =
                    tuple(a, 2, 3)?;
                let mapping = mapping
                    .unwrap_or_default()
                    .into_iter()
                    .map(|(shape, target)| {
                        if target.is_empty() || !target.bytes().all(|byte| byte.is_ascii_digit()) {
                            return Err(PeerError::new(
                                "arguments",
                                "invalid layout placeholder ID",
                            ));
                        }
                        target
                            .parse::<u32>()
                            .map(|id| (shape, id))
                            .map_err(|error| PeerError::new("arguments", error))
                    })
                    .collect::<Result<Vec<_>, _>>()?;
                Op::SetSlideLayout(id, layout, mapping)
            }
            "setSlideNotes" => {
                let (id, text) = tuple(a, 2, 2)?;
                Op::SetSlideNotes(id, text)
            }
            "setSlideHidden" => {
                let (id, hidden) = tuple(a, 2, 2)?;
                Op::SetSlideHidden(id, hidden)
            }
            "setSlideBackground" => {
                let (id, background) = tuple(a, 2, 2)?;
                Op::SetSlideBackground(id, background)
            }
            "addSection" => {
                let (before, name, first) = tuple(a, 2, 3)?;
                Op::AddSection(before, name, first)
            }
            "renameSection" => {
                let (id, name) = tuple(a, 2, 2)?;
                Op::RenameSection(id, name)
            }
            "removeSection" => {
                let (id,) = tuple(a, 1, 1)?;
                Op::RemoveSection(id)
            }
            "moveSection" => {
                let (id, index) = tuple(a, 2, 2)?;
                Op::MoveSection(id, index)
            }
            "setSlideSize" => {
                let (size, mode): (crate::SlideSize, Option<crate::SlideSizeMode>) =
                    tuple(a, 1, 2)?;
                Op::SetSlideSize(size, mode.unwrap_or_default())
            }
            "setSlideTransition" => {
                let (id, patch) = tuple(a, 2, 2)?;
                Op::SetSlideTransition(id, patch)
            }
            "addAnimation" => {
                let (id, draft) = tuple(a, 2, 2)?;
                Op::AddAnimation(id, draft)
            }
            "setAnimation" => {
                let (slide, id, patch) = tuple(a, 3, 3)?;
                Op::SetAnimation(slide, id, patch)
            }
            "removeAnimation" => {
                let (slide, id) = tuple(a, 2, 2)?;
                Op::RemoveAnimation(slide, id)
            }
            "moveAnimation" => {
                let (slide, id, index) = tuple(a, 3, 3)?;
                Op::MoveAnimation(slide, id, index)
            }
            "materializeMasters" => {
                if !a.is_empty() {
                    return Err(PeerError::new("arguments", "wrong argument tuple length"));
                }
                Op::MaterializeMasters
            }
            "addTextBox" => {
                let (id, draft) = tuple(a, 2, 2)?;
                Op::AddTextBox(id, draft)
            }
            "addShape" => {
                let (id, draft) = tuple(a, 2, 2)?;
                Op::AddShape(id, draft)
            }
            "addPicture" => {
                let (id, draft): (String, PictureJson) = tuple(a, 2, 2)?;
                let media_bytes = base64::engine::general_purpose::STANDARD
                    .decode(&draft.media_base64)
                    .map_err(|error| PeerError::new("arguments", error))?;
                if media_bytes.len() > 8 * 1024 * 1024 {
                    return Err(PeerError::new("arguments", "image exceeds engine limit"));
                }
                Op::AddPicture(
                    id,
                    PictureDraft {
                        name: draft.name,
                        rect: draft.rect,
                        content_type: draft.content_type,
                        media_bytes,
                    },
                )
            }
            "removeShape" => {
                let (slide, shape) = tuple(a, 2, 2)?;
                Op::RemoveShape(slide, shape)
            }
            "moveShape" => {
                let (slide, shape, x, y) = tuple(a, 4, 4)?;
                Op::MoveShape(slide, shape, x, y)
            }
            "resizeShape" => {
                let (slide, shape, w, h) = tuple(a, 4, 4)?;
                Op::ResizeShape(slide, shape, w, h)
            }
            "setShapeRect" => {
                let (slide, shape, rect) = tuple(a, 3, 3)?;
                Op::SetShapeRect(slide, shape, rect)
            }
            "setShapeFill" => {
                let (slide, shape, color) = tuple(a, 3, 3)?;
                Op::SetShapeFill(slide, shape, color)
            }
            "setShapeStroke" => {
                let (slide, shape, stroke) = tuple(a, 3, 3)?;
                Op::SetShapeStroke(slide, shape, stroke)
            }
            "setShapeAdjust" => {
                let (slide, shape, adj) = tuple(a, 3, 3)?;
                Op::SetShapeAdjust(slide, shape, adj)
            }
            "setShapeTransforms" => {
                let (slide, entries) = tuple(a, 2, 2)?;
                Op::SetShapeTransforms(slide, entries)
            }
            "arrangeShapes" => {
                let (slide, shapes, mode, relative) = tuple(a, 3, 4)?;
                Op::ArrangeShapes(slide, shapes, mode, relative)
            }
            "groupShapes" => {
                let (slide, shapes) = tuple(a, 2, 2)?;
                Op::GroupShapes(slide, shapes)
            }
            "ungroupShapes" => {
                let (slide, shapes) = tuple(a, 2, 2)?;
                Op::UngroupShapes(slide, shapes)
            }
            "removeShapes" => {
                let (slide, shapes) = tuple(a, 2, 2)?;
                Op::RemoveShapes(slide, shapes)
            }
            "duplicateShapes" => {
                let (slide, shapes, dx, dy) = tuple(a, 4, 4)?;
                Op::DuplicateShapes(slide, shapes, dx, dy)
            }
            "addLine" => {
                let (slide, draft) = tuple(a, 2, 2)?;
                Op::AddLine(slide, draft)
            }
            "setPictureCrop" => {
                let (slide, shape, crop) = tuple(a, 3, 3)?;
                Op::SetPictureCrop(slide, shape, crop)
            }
            "replacePicture" => {
                let (slide, shape, media) = tuple(a, 3, 3)?;
                Op::ReplacePicture(slide, shape, media)
            }
            "resetPicture" => {
                let (slide, shape, size): (String, String, Option<bool>) = tuple(a, 2, 3)?;
                Op::ResetPicture(slide, shape, size.unwrap_or_default())
            }
            "setShapeAltText" => {
                let (slide, shape, alt) = tuple(a, 3, 3)?;
                Op::SetShapeAltText(slide, shape, alt)
            }
            "setChartData" => {
                let (slide, shape, table) = tuple(a, 3, 3)?;
                Op::SetChartData(slide, shape, table)
            }
            "addMedia" => {
                let (slide, draft) = tuple(a, 2, 2)?;
                Op::AddMedia(slide, draft)
            }
            "setMediaOptions" => {
                let (slide, shape, options) = tuple(a, 3, 3)?;
                Op::SetMediaOptions(slide, shape, options)
            }
            "applyTheme" => {
                let (theme,) = tuple(a, 1, 1)?;
                Op::ApplyTheme(theme)
            }
            "applyBuiltinTheme" => {
                let (id,) = tuple(a, 1, 1)?;
                Op::ApplyBuiltinTheme(id)
            }
            "setThemeColor" => {
                let (slot, color) = tuple(a, 2, 2)?;
                Op::SetThemeColor(slot, color)
            }
            "setThemeFont" => {
                let (slot, typeface) = tuple(a, 2, 2)?;
                Op::SetThemeFont(slot, typeface)
            }
            "addTable" => {
                let (slide, draft) = tuple(a, 2, 2)?;
                Op::AddTable(slide, draft)
            }
            "setTableCellFill" => {
                let (slide, shape, range, color) = tuple(a, 4, 4)?;
                Op::SetTableCellFill(slide, shape, range, color)
            }
            "setTableCellBorders" => {
                let (slide, shape, range, border) = tuple(a, 4, 4)?;
                Op::SetTableCellBorders(slide, shape, range, border)
            }
            "mergeTableCells" => {
                let (slide, shape, range) = tuple(a, 3, 3)?;
                Op::MergeTableCells(slide, shape, range)
            }
            "splitTableCell" => {
                let (slide, shape, row, column) = tuple(a, 4, 4)?;
                Op::SplitTableCell(slide, shape, row, column)
            }
            "distributeTable" => {
                let (slide, shape, axis, range) = tuple(a, 3, 4)?;
                Op::DistributeTable(slide, shape, axis, range)
            }
            "setTableStyleOptions" => {
                let (slide, shape, options) = tuple(a, 3, 3)?;
                Op::SetTableStyleOptions(slide, shape, options)
            }
            "bringShapeToFront" => {
                let (slide, shape) = tuple(a, 2, 2)?;
                Op::BringShapeToFront(slide, shape)
            }
            "sendShapeToBack" => {
                let (slide, shape) = tuple(a, 2, 2)?;
                Op::SendShapeToBack(slide, shape)
            }
            "bringShapeForward" => {
                let (slide, shape) = tuple(a, 2, 2)?;
                Op::BringShapeForward(slide, shape)
            }
            "sendShapeBackward" => {
                let (slide, shape) = tuple(a, 2, 2)?;
                Op::SendShapeBackward(slide, shape)
            }
            "addComment" => {
                let (slide, draft) = tuple(a, 2, 2)?;
                Op::AddComment(slide, draft)
            }
            "replyToComment" => {
                let (id, draft) = tuple(a, 2, 2)?;
                Op::ReplyToComment(id, draft)
            }
            "setCommentStatus" => {
                let (id, resolved) = tuple(a, 2, 2)?;
                Op::SetCommentStatus(id, resolved)
            }
            "setCommentText" => {
                let (id, text) = tuple(a, 2, 2)?;
                Op::SetCommentText(id, text)
            }
            "setCommentPosition" => {
                let (id, pos) = tuple(a, 2, 2)?;
                Op::SetCommentPosition(id, pos)
            }
            "removeComment" => {
                let (id,) = tuple(a, 1, 1)?;
                Op::RemoveComment(id)
            }
            "setCommentFlavor" => {
                let (flavor,) = tuple(a, 1, 1)?;
                Op::SetCommentFlavor(flavor)
            }
            "replaceAllText" => {
                let (query, replacement) = tuple(a, 2, 2)?;
                Op::ReplaceAllText(query, replacement)
            }
            "propose" => {
                let (agent_id, note, edits): (String, Option<String>, Vec<ProposalEdit>) =
                    tuple(a, 3, 3)?;
                Op::Propose(ProposalRequest {
                    agent_id,
                    note,
                    edits,
                })
            }
            "acceptProposal" => {
                let (id, options): (String, Option<AcceptOptions>) = tuple(a, 1, 2)?;
                Op::AcceptProposal(id, options.unwrap_or_default().force)
            }
            "rejectProposal" => {
                let (id,) = tuple(a, 1, 1)?;
                Op::RejectProposal(id)
            }
            "applyEdits" => {
                let (request,) = tuple(a, 1, 1)?;
                Op::ApplyEdits(request)
            }
            "addUndoBoundary" | "undo" | "redo" => {
                if !a.is_empty() {
                    return Err(PeerError::new("arguments", "history takes no arguments"));
                }
                match self.method.as_str() {
                    "undo" => Op::Undo,
                    "redo" => Op::Redo,
                    _ => Op::AddUndoBoundary,
                }
            }
            _ => return Err(PeerError::new("method", "unsupported replay method")),
        })
    }
}

fn value<T: Serialize>(receipt: T) -> Result<Value, PeerError> {
    Ok(serde_json::to_value(receipt)?)
}

impl Op {
    fn dispatch(&self, session: &DeckSession) -> Result<Value, PeerError> {
        let ctx = EditCtx::local("host");
        match self {
            Self::InsertText(id, at, text, style) => {
                value(session.insert_text(&ctx, id, *at, text, style)?)
            }
            Self::DeleteText(id, start, end) => value(session.delete_text(&ctx, id, *start, *end)?),
            Self::FormatText(id, start, end, patch) => {
                value(session.format_text(&ctx, id, *start, *end, patch)?)
            }
            Self::InsertParagraphBreak(id, at) => {
                value(session.insert_paragraph_break(&ctx, id, *at)?)
            }
            Self::SetParagraphAlignment(id, start, end, align) => {
                value(session.set_paragraph_alignment(&ctx, id, *start, *end, align.as_deref())?)
            }
            Self::SetParagraphProperties(id, start, end, patch) => {
                value(session.set_paragraph_properties(&ctx, id, *start, *end, patch)?)
            }
            Self::SetTextLink(id, start, end, link) => {
                value(session.set_text_link(&ctx, id, *start, *end, link.as_ref())?)
            }
            Self::SetStoryParagraphs(id, paragraphs) => {
                value(session.set_story_paragraphs(&ctx, id, paragraphs)?)
            }
            Self::InsertTableRow(slide, shape, index, position, cells) => {
                value(session.insert_table_row(&ctx, slide, shape, *index, *position, cells)?)
            }
            Self::DeleteTableRow(slide, shape, index) => {
                value(session.delete_table_row(&ctx, slide, shape, *index)?)
            }
            Self::InsertTableColumn(slide, shape, index, position, cells, width) => {
                value(session.insert_table_column_with_width(
                    &ctx, slide, shape, *index, *position, cells, *width,
                )?)
            }
            Self::DeleteTableColumn(slide, shape, index) => {
                value(session.delete_table_column(&ctx, slide, shape, *index)?)
            }
            Self::InsertSlide(at, layout, instantiate_placeholders) => {
                if *instantiate_placeholders {
                    value(session.insert_slide_with_placeholders(&ctx, *at, layout.as_deref())?)
                } else {
                    value(session.insert_slide(&ctx, *at, layout.as_deref())?)
                }
            }
            Self::DuplicateSlide(id, at) => value(session.duplicate_slide(&ctx, id, *at)?),
            Self::DeleteSlide(id) => value(session.delete_slide(&ctx, id)?),
            Self::MoveSlide(id, at, None) => value(session.move_slide(&ctx, id, *at)?),
            Self::MoveSlide(id, at, Some(section)) => {
                value(session.move_slide_in_section(&ctx, id, *at, section)?)
            }
            Self::SetSlideLayout(id, layout, mapping) => {
                session.set_slide_layout(&ctx, id, layout, mapping)?;
                Ok(Value::Null)
            }
            Self::SetSlideNotes(id, text) => {
                session.set_slide_notes(&ctx, id, text)?;
                Ok(Value::Null)
            }
            Self::SetSlideHidden(id, hidden) => value(session.set_slide_hidden(&ctx, id, *hidden)?),
            Self::SetSlideBackground(id, background) => {
                value(session.set_slide_background_draft(&ctx, id, background)?)
            }
            Self::AddSection(before, name, first) => {
                value(session.add_section(&ctx, before, name, first.as_deref())?)
            }
            Self::RenameSection(id, name) => value(session.rename_section(&ctx, id, name)?),
            Self::RemoveSection(id) => value(session.remove_section(&ctx, id)?),
            Self::MoveSection(id, index) => value(session.move_section(&ctx, id, *index)?),
            Self::SetSlideSize(size, mode) => value(session.set_slide_size(&ctx, size, *mode)?),
            Self::MaterializeMasters => value(session.materialize_masters()?),
            Self::SetSlideTransition(id, patch) => {
                value(session.set_slide_transition(&ctx, id, patch)?)
            }
            Self::AddAnimation(id, draft) => value(session.add_animation(&ctx, id, draft)?),
            Self::SetAnimation(slide, id, patch) => {
                value(session.set_animation(&ctx, slide, id, patch)?)
            }
            Self::RemoveAnimation(slide, id) => value(session.remove_animation(&ctx, slide, id)?),
            Self::MoveAnimation(slide, id, index) => {
                value(session.move_animation(&ctx, slide, id, *index)?)
            }
            Self::AddTextBox(id, draft) => value(session.add_text_box(&ctx, id, draft)?),
            Self::AddShape(id, draft) => value(session.add_shape(&ctx, id, draft)?),
            Self::AddPicture(id, draft) => value(session.add_picture(&ctx, id, draft)?),
            Self::RemoveShape(slide, shape) => value(session.remove_shape(&ctx, slide, shape)?),
            Self::MoveShape(slide, shape, x, y) => {
                value(session.move_shape(&ctx, slide, shape, *x, *y)?)
            }
            Self::ResizeShape(slide, shape, w, h) => {
                value(session.resize_shape(&ctx, slide, shape, *w, *h)?)
            }
            Self::SetShapeRect(slide, shape, rect) => {
                value(session.set_shape_rect(&ctx, slide, shape, *rect)?)
            }
            Self::SetShapeFill(slide, shape, color) => {
                value(session.set_shape_fill(&ctx, slide, shape, color.as_deref())?)
            }
            Self::SetShapeStroke(slide, shape, stroke) => {
                value(session.set_shape_stroke(&ctx, slide, shape, stroke)?)
            }
            Self::SetShapeAdjust(slide, shape, adj) => {
                value(session.set_shape_adjust(&ctx, slide, shape, adj)?)
            }
            Self::SetShapeTransforms(slide, entries) => {
                value(session.set_shape_transforms(&ctx, slide, entries)?)
            }
            Self::ArrangeShapes(slide, shapes, mode, relative) => {
                value(session.arrange_shapes(&ctx, slide, shapes, *mode, *relative)?)
            }
            Self::GroupShapes(slide, shapes) => value(session.group_shapes(&ctx, slide, shapes)?),
            Self::UngroupShapes(slide, shapes) => {
                value(session.ungroup_shapes(&ctx, slide, shapes)?)
            }
            Self::RemoveShapes(slide, shapes) => value(session.remove_shapes(&ctx, slide, shapes)?),
            Self::DuplicateShapes(slide, shapes, dx, dy) => {
                value(session.duplicate_shapes(&ctx, slide, shapes, *dx, *dy)?)
            }
            Self::AddLine(slide, draft) => value(session.add_line(&ctx, slide, draft)?),
            Self::SetPictureCrop(slide, shape, crop) => {
                value(session.set_picture_crop(&ctx, slide, shape, crop)?)
            }
            Self::ReplacePicture(slide, shape, media) => {
                value(session.replace_picture(&ctx, slide, shape, media)?)
            }
            Self::ResetPicture(slide, shape, size) => {
                value(session.reset_picture(&ctx, slide, shape, *size)?)
            }
            Self::SetShapeAltText(slide, shape, alt) => {
                value(session.set_shape_alt_text(&ctx, slide, shape, alt)?)
            }
            Self::SetChartData(slide, shape, table) => {
                value(session.set_chart_data(&ctx, slide, shape, table)?)
            }
            Self::AddMedia(slide, draft) => value(session.add_media(&ctx, slide, draft)?),
            Self::SetMediaOptions(slide, shape, options) => {
                value(session.set_media_options(&ctx, slide, shape, options)?)
            }
            Self::ApplyTheme(theme) => value(session.apply_theme(&ctx, theme)?),
            Self::ApplyBuiltinTheme(id) => value(session.apply_builtin_theme(&ctx, id)?),
            Self::SetThemeColor(slot, color) => value(session.set_theme_color(&ctx, slot, color)?),
            Self::SetThemeFont(slot, typeface) => {
                value(session.set_theme_font(&ctx, *slot, typeface)?)
            }
            Self::AddTable(slide, draft) => value(session.add_table(&ctx, slide, draft)?),
            Self::SetTableCellFill(slide, shape, range, color) => {
                value(session.set_table_cell_fill(&ctx, slide, shape, *range, color.as_deref())?)
            }
            Self::SetTableCellBorders(slide, shape, range, border) => {
                value(session.set_table_cell_borders(&ctx, slide, shape, *range, border)?)
            }
            Self::MergeTableCells(slide, shape, range) => {
                value(session.merge_table_cells(&ctx, slide, shape, *range)?)
            }
            Self::SplitTableCell(slide, shape, row, column) => {
                value(session.split_table_cell(&ctx, slide, shape, *row, *column)?)
            }
            Self::DistributeTable(slide, shape, axis, range) => {
                value(session.distribute_table(&ctx, slide, shape, *axis, *range)?)
            }
            Self::SetTableStyleOptions(slide, shape, options) => {
                value(session.set_table_style_options(&ctx, slide, shape, options)?)
            }
            Self::BringShapeToFront(slide, shape) => {
                value(session.bring_to_front(&ctx, slide, shape)?)
            }
            Self::SendShapeToBack(slide, shape) => value(session.send_to_back(&ctx, slide, shape)?),
            Self::BringShapeForward(slide, shape) => {
                value(session.bring_forward(&ctx, slide, shape)?)
            }
            Self::SendShapeBackward(slide, shape) => {
                value(session.send_backward(&ctx, slide, shape)?)
            }
            Self::AddComment(slide, d) => value(session.add_comment_draft(
                &ctx,
                slide,
                &crate::CommentDraft {
                    author: d.author.clone(),
                    initials: d.initials.clone(),
                    text: d.text.clone(),
                    created: d.created.clone(),
                    x_emu: d.x_emu,
                    y_emu: d.y_emu,
                    shape_id: d.shape_id.clone(),
                },
            )?),
            Self::SetCommentText(id, text) => value(session.set_comment_text(&ctx, id, text)?),
            Self::ReplyToComment(id, d) => value(session.reply_to_comment(
                &ctx,
                id,
                &d.author,
                &d.initials,
                &d.text,
                &d.created,
            )?),
            Self::SetCommentStatus(id, status) => {
                value(session.set_comment_status(&ctx, id, *status)?)
            }
            Self::SetCommentPosition(id, p) => {
                value(session.set_comment_position(&ctx, id, p.x_emu, p.y_emu)?)
            }
            Self::RemoveComment(id) => value(session.remove_comment(&ctx, id)?),
            Self::SetCommentFlavor(flavor) => value(session.set_comment_flavor(&ctx, *flavor)?),
            Self::Propose(request) => {
                let proposal = session.propose(request.clone())?;
                Ok(
                    json!({ "proposalId": proposal.id, "changedTargets": proposal.changes.iter().map(|change| change.key()).collect::<BTreeSet<_>>() }),
                )
            }
            Self::AcceptProposal(id, force) => value(session.accept_proposal_compact(id, *force)?),
            Self::RejectProposal(id) => {
                Ok(json!({ "proposalId": id, "rejected": session.reject_proposal(id) }))
            }
            Self::ApplyEdits(request) => Ok(serde_json::from_str(&crate::outcome_json(
                &session.apply_edits(request)?,
            )?)?),
            Self::ReplaceAllText(query, replacement) => {
                Ok(serde_json::from_str(&crate::outcome_json(
                    &session.replace_all_text(query, replacement, crate::EditSource::Host)?,
                )?)?)
            }
            Self::AddUndoBoundary => {
                session.add_undo_barrier();
                Ok(Value::Null)
            }
            Self::Undo => Ok(json!({ "applied": session.undo() })),
            Self::Redo => Ok(json!({ "applied": session.redo() })),
        }
    }

    fn targets(&self, result: &Value, applied: bool) -> BTreeSet<String> {
        let mut targets = BTreeSet::new();
        if !applied {
            return targets;
        }
        for key in ["slideId", "shapeId", "storyId", "commentId"] {
            if let Some(id) = result.get(key).and_then(Value::as_str) {
                targets.insert(id.to_owned());
            }
        }
        for key in [
            "changedTargets",
            "changedSlides",
            "changedStories",
            "shapeIds",
        ] {
            if let Some(ids) = result.get(key).and_then(Value::as_array) {
                targets.extend(ids.iter().filter_map(Value::as_str).map(str::to_owned));
            }
        }
        match self {
            Self::SetSlideNotes(id, _)
            | Self::SetSlideLayout(id, _, _)
            | Self::SetSlideHidden(id, _)
            | Self::SetSlideBackground(id, _)
            | Self::SetSlideTransition(id, _)
            | Self::AddAnimation(id, _)
            | Self::SetAnimation(id, _, _)
            | Self::RemoveAnimation(id, _)
            | Self::MoveAnimation(id, _, _)
            | Self::SetChartData(id, _, _)
            | Self::AddMedia(id, _)
            | Self::SetMediaOptions(id, _, _)
            | Self::SetStoryParagraphs(id, _) => {
                targets.insert(id.clone());
            }
            Self::Undo
            | Self::Redo
            | Self::SetCommentFlavor(_)
            | Self::AddSection(..)
            | Self::RenameSection(..)
            | Self::RemoveSection(_)
            | Self::MoveSection(..)
            | Self::SetSlideSize(..)
            | Self::ApplyTheme(_)
            | Self::ApplyBuiltinTheme(_)
            | Self::SetThemeColor(..)
            | Self::SetThemeFont(..)
            | Self::MaterializeMasters => {
                targets.insert("deck".into());
            }
            _ => {}
        }
        targets
    }
}

impl DeckSession {
    fn replay_diagnostics(&self) -> (u64, u64, (u64, usize), (usize, usize)) {
        (
            self.epoch(),
            self.id_counter.load(Ordering::Relaxed),
            self.proposals.borrow().counters(),
            self.undo.borrow().diagnostics(),
        )
    }

    #[doc(hidden)]
    pub fn replay_json(&self, input: &str) -> Result<String, PeerError> {
        if input.len() > crate::MAX_REQUEST_BYTES {
            return Err(PeerError::new("arguments", "envelope exceeds engine limit"));
        }
        let mut envelope: Envelope = serde_json::from_str(input)?;
        if let Some(expected) = envelope.expected_outcome.as_mut() {
            canonical_numbers(expected);
            fields(
                expected,
                &["result", "applied", "changedTargets", "canUndo", "canRedo"],
            )?;
            if expected.get("result").is_none()
                || ["applied", "canUndo", "canRedo"]
                    .iter()
                    .any(|key| !expected.get(*key).is_some_and(Value::is_boolean))
                || !expected
                    .get("changedTargets")
                    .and_then(Value::as_array)
                    .is_some_and(|targets| targets.iter().all(Value::is_string))
            {
                return Err(PeerError::new("arguments", "malformed expected outcome"));
            }
        }
        let op = envelope.op.parse()?;
        self.undo.borrow().assert_replay_capture()?;
        {
            let state = self.replay_state.borrow();
            if !state.ready || state.failed || state.applying || state.opening.is_some() {
                return Err(PeerError::new("stage", "replay lane is not ready"));
            }
            if envelope.sequence > MAX_SAFE_INTEGER
                || state.sequence.checked_add(1) != Some(envelope.sequence)
            {
                return Err(PeerError::new(
                    "sequence",
                    "replay sequence is not the next safe integer",
                ));
            }
            if envelope.base_version != self.version().as_str() {
                return Err(PeerError::new("version", "replay base version differs"));
            }
        }
        let before = self.replay_diagnostics();
        self.replay_state.borrow_mut().applying = true;
        let dispatched = op.dispatch(self);
        self.replay_state.borrow_mut().applying = false;
        let result = match dispatched {
            Ok(result) => result,
            Err(error) => {
                if self.replay_diagnostics() != before {
                    self.replay_state.borrow_mut().failed = true;
                }
                return Err(error);
            }
        };
        let refused = result.get("ok") == Some(&Value::Bool(false));
        let applied = self.epoch() != before.0;
        let mut outcome = json!({
            "result": result,
            "applied": applied,
            "changedTargets": op.targets(&result, applied),
            "canUndo": self.can_undo(),
            "canRedo": self.can_redo(),
        });
        canonical_numbers(&mut outcome);
        let mut state = self.replay_state.borrow_mut();
        if !refused {
            state.sequence = envelope.sequence;
            state.revision += 1;
        }
        if envelope
            .expected_outcome
            .as_ref()
            .is_some_and(|expected| expected != &outcome)
        {
            state.failed = true;
            return Err(PeerError::new(
                "outcomeMismatch",
                "canonical replay outcome differs; retain peer for recovery",
            ));
        }
        Ok(serde_json::to_string(&Reply {
            sequence: state.sequence,
            revision: state.revision,
            version: self.version().to_string(),
            engine_version: self.version().to_string(),
            consumed: !refused,
            outcome,
        })?)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::peer::tests::{apply_pair, pair, replay, source};
    use crate::{ProposalEdit, ProposalRequest};

    #[test]
    fn arrangement_replays_identically_on_a_peer() {
        let (worker, peer) = pair();
        let slide_id = worker.snapshot().unwrap().slides[0].id.clone();
        let line = json!({"name":"Line","start":{"x":0,"y":0},"end":{"x":900000,"y":300000},"stroke":{"tailEnd":"triangle"}});
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"addLine","args":[slide_id,line]}),
        );
        let slide = worker.snapshot().unwrap().slides[0].clone();
        let ids: Vec<String> = slide
            .shapes
            .iter()
            .rev()
            .take(2)
            .map(|shape| shape.id.clone())
            .collect();
        let entry = json!({"shapeId": ids[0], "rotationDeg": 30, "flipH": true});
        let reply = apply_pair(
            &worker,
            &peer,
            &json!({"method":"setShapeTransforms","args":[slide.id,[entry]]}),
        );
        assert_eq!(reply["outcome"]["applied"], true);
        let reply = apply_pair(
            &worker,
            &peer,
            &json!({"method":"arrangeShapes","args":[slide.id,ids,"alignLeft"]}),
        );
        assert_eq!(reply["outcome"]["result"]["slideId"], slide.id);
        let reply = apply_pair(
            &worker,
            &peer,
            &json!({"method":"groupShapes","args":[slide.id,ids]}),
        );
        let group = reply["outcome"]["result"]["shapeId"]
            .as_str()
            .unwrap()
            .to_owned();
        assert!(
            reply["outcome"]["changedTargets"]
                .as_array()
                .unwrap()
                .contains(&json!(group))
        );
        let reply = apply_pair(
            &worker,
            &peer,
            &json!({"method":"duplicateShapes","args":[slide.id,[group],100,100]}),
        );
        let copy = reply["outcome"]["result"]["shapeIds"][0]
            .as_str()
            .unwrap()
            .to_owned();
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"ungroupShapes","args":[slide.id,[copy]]}),
        );
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"removeShapes","args":[slide.id,[group]]}),
        );
        assert_eq!(worker.snapshot().unwrap(), peer.snapshot().unwrap());
        assert_eq!(worker.save().unwrap(), peer.save().unwrap());
    }

    #[test]
    fn pictures_and_tables_replay_identically_on_a_peer() {
        let (worker, peer) = pair();
        let slide = worker.snapshot().unwrap().slides[0].id.clone();
        let rect = json!({"x":100,"y":200,"width":400000,"height":200000});
        let pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a1ioAAAAASUVORK5CYII=";
        let reply = apply_pair(
            &worker,
            &peer,
            &json!({"method":"addPicture","args":[slide,{"name":"Image","rect":rect,"contentType":"image/png","mediaBase64":pixel}]}),
        );
        let picture = reply["outcome"]["result"]["shapeId"]
            .as_str()
            .unwrap()
            .to_owned();
        for op in [
            json!({"method":"setPictureCrop","args":[slide,picture,{"left":0.25,"top":0,"right":0,"bottom":0.1}]}),
            json!({"method":"setShapeAltText","args":[slide,picture,{"title":"Pixel","decorative":true}]}),
            json!({"method":"replacePicture","args":[slide,picture,{"contentType":"image/png","mediaBase64":pixel}]}),
            json!({"method":"resetPicture","args":[slide,picture,true]}),
        ] {
            let reply = apply_pair(&worker, &peer, &op);
            assert_eq!(reply["consumed"], true, "{op}");
        }
        let reply = apply_pair(
            &worker,
            &peer,
            &json!({"method":"addTable","args":[slide,{"rows":2,"columns":3,"cells":[["a","b","c"]]}]}),
        );
        let table = reply["outcome"]["result"]["shapeId"]
            .as_str()
            .unwrap()
            .to_owned();
        let all = json!({"firstRow":0,"firstColumn":0,"lastRow":1,"lastColumn":2});
        for op in [
            json!({"method":"insertTableRow","args":[slide,table,0,"after",["x"]]}),
            json!({"method":"setTableCellFill","args":[slide,table,all,"#FFEEDD"]}),
            json!({"method":"setTableCellBorders","args":[slide,table,all,{"edges":"outside","color":"#112233","widthPt":2}]}),
            json!({"method":"mergeTableCells","args":[slide,table,{"firstRow":0,"firstColumn":0,"lastRow":0,"lastColumn":1}]}),
            json!({"method":"splitTableCell","args":[slide,table,0,1]}),
            json!({"method":"distributeTable","args":[slide,table,"rows"]}),
            json!({"method":"setTableStyleOptions","args":[slide,table,{"bandRow":false,"firstCol":true}]}),
            json!({"method":"setTableCellFill","args":[slide,table,all,null]}),
            json!({"method":"deleteTableColumn","args":[slide,table,1]}),
        ] {
            let reply = apply_pair(&worker, &peer, &op);
            assert_eq!(reply["consumed"], true, "{op}");
            assert_eq!(worker.snapshot().unwrap(), peer.snapshot().unwrap(), "{op}");
        }
        assert_eq!(worker.save().unwrap(), peer.save().unwrap());
        history_paths(&worker, &peer, "pictures and tables");
    }

    #[test]
    fn slide_and_shape_steps_replay_identically_on_a_peer() {
        let (worker, peer) = pair();
        let slide = worker.snapshot().unwrap().slides[0].id.clone();
        let rect = json!({"x":100,"y":200,"width":400000,"height":200000});
        let pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a1ioAAAAASUVORK5CYII=";
        let batch = |worker: &DeckSession, steps: Value| json!({"method":"applyEdits","args":[{"expectVersion":worker.version(),"steps":steps}]});
        let reply = apply_pair(
            &worker,
            &peer,
            &batch(
                &worker,
                json!([
                    {"op":"insertSlide","index":0},
                    {"op":"duplicateSlide","target":{"slideId":slide}},
                ]),
            ),
        );
        assert_eq!(reply["outcome"]["result"]["ok"], true, "{reply}");
        let inserted = reply["outcome"]["result"]["receipts"][0]["slideIds"][0]
            .as_str()
            .unwrap()
            .to_owned();
        for steps in [
            json!([
                {"op":"addTextBox","target":{"slideId":slide},"rect":rect,"text":"One\nTwo","style":{"bold":true}},
                {"op":"addShape","target":{"slideId":slide},"geometry":"ellipse","rect":rect,"fill":"#4472C4","stroke":{"widthPt":2},"text":"Hi"},
                {"op":"addPicture","target":{"slideId":slide},"rect":rect,"picture":{"contentType":"image/png","mediaBase64":pixel}},
                {"op":"moveSlide","target":{"slideId":inserted},"index":2},
            ]),
            json!([{"op":"deleteSlide","target":{"slideId":inserted}}]),
        ] {
            let reply = apply_pair(&worker, &peer, &batch(&worker, steps.clone()));
            assert_eq!(reply["outcome"]["result"]["ok"], true, "{steps}: {reply}");
            assert_eq!(
                worker.snapshot().unwrap(),
                peer.snapshot().unwrap(),
                "{steps}"
            );
        }
        let reply = apply_pair(
            &worker,
            &peer,
            &json!({"method":"addShape","args":[slide,{"name":"Badge","geometry":"rect","rect":rect,"fill":null,"text":{"text":"Badge","style":{"italic":true}}}]}),
        );
        assert_eq!(reply["consumed"], true, "{reply}");
        assert_eq!(worker.snapshot().unwrap(), peer.snapshot().unwrap());
        assert_eq!(worker.save().unwrap(), peer.save().unwrap());
        history_paths(&worker, &peer, "slide and shape steps");
    }

    #[test]
    fn arrangement_replay_refuses_unknown_fields() {
        let (worker, _peer) = pair();
        let slide = worker.snapshot().unwrap().slides[0].id.clone();
        let op = json!({"method":"addLine","args":[slide,{"name":"L","start":{"x":0,"y":0},"end":{"x":1,"y":1},"bend":1}]});
        let sequence = worker.replay_state.borrow().sequence + 1;
        let refused = worker.replay_json(
            &json!({"sequence": sequence, "baseVersion": worker.version(), "op": op}).to_string(),
        );
        assert!(refused.is_err());
    }

    #[test]
    fn story_replacement_and_duplicate_replay_report_changed_targets() {
        let (worker, peer) = pair();
        let slide = worker.snapshot().unwrap().slides[0].clone();
        let story = &slide.shapes[0].text_stories[0].id;
        let reply = apply_pair(
            &worker,
            &peer,
            &json!({"method":"setStoryParagraphs","args":[story,[{"runs":[{"text":"Replacement","style":{}}]}]]}),
        );
        assert_eq!(reply["outcome"]["applied"], true);
        assert_eq!(reply["outcome"]["changedTargets"], json!([story]));
        let reply = apply_pair(
            &worker,
            &peer,
            &json!({"method":"duplicateSlide","args":[slide.id,1]}),
        );
        assert_eq!(reply["outcome"]["applied"], true);
        let copied = reply["outcome"]["result"]["slideId"].as_str().unwrap();
        assert_ne!(copied, slide.id);
        assert_eq!(reply["outcome"]["changedTargets"], json!([copied]));
    }

    #[test]
    fn insert_slide_with_placeholders_replays_identically_and_rejects_unknown_options() {
        let (worker, peer) = pair();
        let reply = apply_pair(
            &worker,
            &peer,
            &json!({"method":"insertSlide","args":[1, null, {"instantiatePlaceholders": true}]}),
        );
        assert_eq!(reply["outcome"]["applied"], true);
        assert_observable(&worker, &peer, "insertSlide with instantiatePlaceholders");

        let bad = worker
            .replay_json(
                &json!({
                    "sequence": 2,
                    "baseVersion": worker.version().as_str(),
                    "op": {"method": "insertSlide", "args": [1, null, {"unknown": true}]}
                })
                .to_string(),
            )
            .unwrap_err();
        assert_eq!(bad.code, "arguments");
    }

    fn assert_observable(worker: &DeckSession, peer: &DeckSession, prefix: &str) {
        let snapshot = worker.snapshot().unwrap();
        assert_eq!(
            worker.save().unwrap(),
            peer.save().unwrap(),
            "save bytes at {prefix}"
        );
        assert_eq!(
            snapshot,
            peer.snapshot().unwrap(),
            "stories and paragraph ids at {prefix}"
        );
        assert_eq!(
            worker.proposals().unwrap(),
            peer.proposals().unwrap(),
            "full proposals at {prefix}"
        );
        assert_eq!(
            worker.replay_diagnostics(),
            peer.replay_diagnostics(),
            "counters and history at {prefix}"
        );
        assert_eq!(
            worker.undo.borrow().stack_clock_counts(),
            peer.undo.borrow().stack_clock_counts(),
            "history entry clock counts at {prefix}"
        );
        assert_eq!(worker.version(), peer.version(), "versions at {prefix}");
        for slide in &snapshot.slides {
            for shape in &slide.shapes {
                for story in &shape.text_stories {
                    for index in 0..story.length {
                        let worker_anchor = worker.anchor_caret(&story.id, index).unwrap();
                        let peer_anchor = peer.anchor_caret(&story.id, index).unwrap();
                        assert_eq!(
                            worker.resolve_caret_anchor(&worker_anchor),
                            Some(index),
                            "worker caret at {prefix}/{index}"
                        );
                        assert_eq!(
                            peer.resolve_caret_anchor(&peer_anchor),
                            Some(index),
                            "peer caret at {prefix}/{index}"
                        );
                    }
                }
            }
        }
    }

    fn assert_ordered_history(worker: &DeckSession, peer: &DeckSession, prefix: &str) {
        assert_eq!(
            worker.undo.borrow().stack_diagnostics(),
            peer.undo.borrow().stack_diagnostics(),
            "history ids before restoration at {prefix}"
        );
        for slide in worker.snapshot().unwrap().slides {
            for shape in slide.shapes {
                for story in shape.text_stories {
                    for index in 0..story.length {
                        let anchor = worker.anchor_caret(&story.id, index).unwrap();
                        assert_eq!(
                            anchor,
                            peer.anchor_caret(&story.id, index).unwrap(),
                            "caret ids before restoration at {prefix}/{index}"
                        );
                        assert_eq!(
                            peer.resolve_caret_anchor(&anchor),
                            Some(index),
                            "shared caret before restoration at {prefix}/{index}"
                        );
                    }
                }
            }
        }
    }

    fn history_paths(worker: &DeckSession, peer: &DeckSession, prefix: &str) {
        let final_state = worker.snapshot().unwrap();
        let final_bytes = worker.save().unwrap();
        let mut undos = 0;
        while worker.can_undo() {
            assert!(undos < 256, "undo failed to terminate at {prefix}");
            let result = apply_pair(worker, peer, &json!({"method":"undo", "args":[]}));
            assert_eq!(
                result["outcome"]["result"]["applied"], true,
                "undo at {prefix}/{undos}"
            );
            assert_observable(worker, peer, &format!("{prefix}/undo/{undos}"));
            undos += 1;
        }
        let result = apply_pair(worker, peer, &json!({"method":"undo", "args":[]}));
        assert_eq!(
            result["outcome"]["result"]["applied"], false,
            "exhausted undo at {prefix}"
        );
        let mut redos = 0;
        while worker.can_redo() {
            assert!(redos < 256, "redo failed to terminate at {prefix}");
            let result = apply_pair(worker, peer, &json!({"method":"redo", "args":[]}));
            assert_eq!(
                result["outcome"]["result"]["applied"], true,
                "redo at {prefix}/{redos}"
            );
            assert_observable(worker, peer, &format!("{prefix}/redo/{redos}"));
            redos += 1;
        }
        assert_eq!(undos, redos, "history path lengths at {prefix}");
        let result = apply_pair(worker, peer, &json!({"method":"redo", "args":[]}));
        assert_eq!(
            result["outcome"]["result"]["applied"], false,
            "exhausted redo at {prefix}"
        );
        assert_eq!(
            worker.snapshot().unwrap(),
            final_state,
            "redo restores content at {prefix}"
        );
        assert_eq!(
            worker.save().unwrap(),
            final_bytes,
            "redo restores bytes at {prefix}"
        );
    }

    fn operations(session: &DeckSession) -> Vec<Value> {
        let snapshot = session.snapshot().unwrap();
        let slide = &snapshot.slides[0].id;
        let shape = &snapshot.slides[0].shapes[0].id;
        let story = &snapshot.slides[0].shapes[0].text_stories[0].id;
        let rect = json!({"x":100,"y":200,"width":300000,"height":400000});
        let client = session.client_id();
        let textbox = format!("shape:{client}:1");
        let new_slide = format!("slide:{client}:0");
        let comment = format!("comment:{client}:6");
        vec![
            json!({"method":"applyEdits","args":[{"expectVersion":session.version(),"history":"separate","steps":[{"op":"setSlideNotes","target":{"slideId":slide},"text":"batch notes"}]}]}),
            json!({"method":"insertSlide","args":[1]}),
            json!({"method":"moveSlide","args":[new_slide,0]}),
            json!({"method":"addUndoBoundary","args":[]}),
            json!({"method":"setSlideNotes","args":[slide,"speaker notes"]}),
            json!({"method":"addTextBox","args":[slide,{"name":"New text","rect":rect,"text":"Box","style":{}}]}),
            json!({"method":"addShape","args":[slide,{"name":"Rectangle","geometry":"rect","rect":rect,"fill":"#123456"}]}),
            json!({"method":"addPicture","args":[slide,{"name":"Image","rect":rect,"contentType":"image/png","mediaBase64":"iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a1ioAAAAASUVORK5CYII="}]}),
            json!({"method":"insertText","args":[story,0,"🙂",{"bold":true,"italic":true,"fontSizePt":18,"color":"#ABCDEF","fontFamily":"A","underline":"sng","strike":"dblStrike","spacingPt":2,"baselinePct":5}]}),
            json!({"method":"deleteText","args":[story,0,2]}),
            json!({"method":"formatText","args":[story,0,3,{"bold":false,"italic":true,"fontSizePt":20,"color":"#FF0000","strike":"noStrike","spacingPt":1,"baselinePct":0}]}),
            json!({"method":"insertParagraphBreak","args":[story,2]}),
            json!({"method":"setParagraphAlignment","args":[story,0,3,"ctr"]}),
            json!({"method":"setParagraphProperties","args":[story,0,3,{"bullet":{"char":"•","font":"Arial"},"lineSpacing":{"multiple":1.5},"spaceBeforePt":6,"spaceAfterPt":3}]}),
            json!({"method":"setParagraphProperties","args":[story,0,3,{"levelDelta":1}]}),
            json!({"method":"setParagraphProperties","args":[story,0,0,{"numbering":{"scheme":"romanUcPeriod","startAt":3},"lineSpacing":{"points":20}}]}),
            json!({"method":"formatText","args":[story,0,3,{"highlight":"#FFFF00"}]}),
            json!({"method":"setTextLink","args":[story,0,2,{"kind":"url","href":"https://example.com/a"}]}),
            json!({"method":"setTextLink","args":[story,1,3,{"kind":"slide","slideId":slide}]}),
            json!({"method":"setTextLink","args":[story,0,1,null]}),
            json!({"method":"moveShape","args":[slide,shape,500,600]}),
            json!({"method":"resizeShape","args":[slide,shape,500000,600000]}),
            json!({"method":"setShapeRect","args":[slide,shape,rect]}),
            json!({"method":"setShapeFill","args":[slide,shape,"#112233"]}),
            json!({"method":"setShapeStroke","args":[slide,shape,{"color":"#332211","widthPt":2}]}),
            json!({"method":"setShapeAdjust","args":[slide,shape,{"adj":12000,"adj1":100}]}),
            json!({"method":"bringShapeToFront","args":[slide,shape]}),
            json!({"method":"sendShapeToBack","args":[slide,shape]}),
            json!({"method":"bringShapeForward","args":[slide,shape]}),
            json!({"method":"sendShapeBackward","args":[slide,shape]}),
            json!({"method":"removeShape","args":[slide,textbox]}),
            json!({"method":"setCommentFlavor","args":["modern"]}),
            json!({"method":"addComment","args":[slide,{"author":"Human","initials":"H","text":"Comment","created":"2026-10-05T11:22:33.456Z","xEmu":123,"yEmu":456}]}),
            json!({"method":"replyToComment","args":[comment,{"author":"Peer","text":"Reply","created":"2026-10-05T11:22:33.456Z"}]}),
            json!({"method":"setCommentPosition","args":[comment,{"xEmu":789,"yEmu":123}]}),
            json!({"method":"setCommentStatus","args":[comment,true]}),
            json!({"method":"removeComment","args":[comment]}),
            json!({"method":"propose","args":["agent",null,[{"type":"setSlideNotes","slideId":slide,"text":"Proposed notes"}]]}),
            json!({"method":"acceptProposal","args":["p1",{"force":false}]}),
            json!({"method":"propose","args":["agent","reject this",[{"type":"setShapeFill","slideId":slide,"shapeId":shape,"color":"#FFFFFF"}]]}),
            json!({"method":"rejectProposal","args":["p2"]}),
            json!({"method":"rejectProposal","args":["absent"]}),
            json!({"method":"deleteSlide","args":[new_slide]}),
            json!({"method":"addUndoBoundary","args":[]}),
        ]
    }

    #[test]
    fn every_replay_prefix_has_equal_observable_state() {
        let (base, _) = pair();
        let ops = operations(&base);
        for end in 0..=ops.len() {
            let (worker, peer) = pair();
            let ops = operations(&worker);
            for (index, op) in ops[..end].iter().enumerate() {
                apply_pair(&worker, &peer, op);
                assert_observable(
                    &worker,
                    &peer,
                    &format!("prefix {end}, operation {index}: {op}"),
                );
                assert_ordered_history(&worker, &peer, &format!("prefix {end}, operation {index}"));
            }
            let label = format!(
                "prefix {end}: {}",
                end.checked_sub(1)
                    .map(|index| ops[index].to_string())
                    .unwrap_or_else(|| "baseline".into())
            );
            history_paths(&worker, &peer, &label);
        }
    }

    #[test]
    fn full_undo_and_redo_paths_match() {
        let (worker, peer) = pair();
        for op in operations(&worker) {
            apply_pair(&worker, &peer, &op);
            assert_observable(&worker, &peer, &format!("full replay: {op}"));
            assert_ordered_history(&worker, &peer, &format!("full replay: {op}"));
        }
        history_paths(&worker, &peer, "full replay");
    }

    #[test]
    fn history_is_independent_of_dispatch_delay() {
        let (worker, peer) = pair();
        let slide = worker.slide_ids().unwrap()[0].clone();
        for (index, text) in ["one", "two", "three"].iter().enumerate() {
            let op = json!({"method":"setSlideNotes","args":[slide,text]});
            let result = replay(&worker, &op, None);
            std::thread::sleep(std::time::Duration::from_millis(550));
            assert_eq!(result, replay(&peer, &op, Some(result["outcome"].clone())));
            assert_eq!(
                worker.undo.borrow().diagnostics(),
                (1, 0),
                "manual group {index}"
            );
        }
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"addUndoBoundary","args":[]}),
        );
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"setSlideNotes","args":[slide,"next group"]}),
        );
        assert_eq!(worker.undo.borrow().diagnostics(), (2, 0));
        history_paths(&worker, &peer, "delayed dispatch");
    }

    #[test]
    fn proposal_preview_accept_reject_preserve_identity() {
        let (worker, peer) = pair();
        let slide = worker.slide_ids().unwrap()[0].clone();
        let before = worker.replay_diagnostics();
        let propose = json!({"method":"propose","args":["agent",null,[{"type":"setSlideNotes","slideId":slide,"text":"proposal"}]]});
        apply_pair(&worker, &peer, &propose);
        let live_update = worker.encode_state_as_update_v1();
        assert_eq!(
            worker.preview_proposal("p1").unwrap(),
            peer.preview_proposal("p1").unwrap()
        );
        assert_eq!(worker.encode_state_as_update_v1(), live_update);
        assert_eq!(worker.replay_diagnostics().1, before.1);
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"acceptProposal","args":["p1"]}),
        );
        assert!(worker.proposals().unwrap().is_empty());
        apply_pair(&worker, &peer, &propose);
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"rejectProposal","args":["p2"]}),
        );
        assert_observable(&worker, &peer, "proposal preview/accept/reject");
        let baseline = DeckSession::open_replay_baseline(&source(), Some(71), None).unwrap();
        let proposal = baseline
            .propose(ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEdit::SetSlideNotes {
                    slide_id: slide,
                    text: "discard".into(),
                }],
            })
            .unwrap();
        assert!(baseline.reject_proposal(&proposal.id));
        let identity = baseline.peer_identity(Vec::new()).unwrap();
        let hydrated = DeckSession::open_peer_deck(&source(), &identity, None).unwrap();
        hydrated.register_peer_fonts(Vec::new()).unwrap();
        hydrated.adopt_peer_identity().unwrap();
        assert_eq!(
            baseline.proposals.borrow().counters(),
            hydrated.proposals.borrow().counters()
        );
        assert_eq!(
            replay(&baseline, &propose, None),
            replay(&hydrated, &propose, None)
        );
    }

    #[test]
    fn stale_proposal_acceptance_is_atomic() {
        let (worker, peer) = pair();
        let slide = worker.slide_ids().unwrap()[0].clone();
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"propose","args":["agent",null,[{"type":"setSlideNotes","slideId":slide,"text":"proposal"}]]}),
        );
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"setSlideNotes","args":[slide,"human change"]}),
        );
        let before = worker.replay_diagnostics();
        let proposals = worker.proposals().unwrap();
        let bytes = worker.save().unwrap();
        let sequence = worker.replay_state.borrow().sequence;
        let envelope = json!({"sequence":sequence+1,"baseVersion":worker.version(),"op":{"method":"acceptProposal","args":["p1"]}}).to_string();
        assert!(matches!(worker.replay_json(&envelope), Err(error) if error.code == "proposal"));
        assert!(peer.replay_json(&envelope).is_err());
        assert_eq!(worker.replay_diagnostics(), before);
        assert_eq!(worker.proposals().unwrap(), proposals);
        assert_eq!(worker.save().unwrap(), bytes);
        assert_eq!(worker.replay_state.borrow().sequence, sequence);
        assert_observable(&worker, &peer, "stale acceptance refusal");
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"acceptProposal","args":["p1",{"force":true}]}),
        );
        assert!(worker.proposals().unwrap().is_empty());
        assert_observable(&worker, &peer, "forced acceptance");
    }

    #[test]
    fn media_and_comment_timestamps_match() {
        let (worker, peer) = pair();
        let slide = worker.slide_ids().unwrap()[0].clone();
        let picture = operations(&worker)
            .into_iter()
            .find(|op| op["method"] == "addPicture")
            .unwrap();
        apply_pair(&worker, &peer, &picture);
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"setCommentFlavor","args":["modern"]}),
        );
        let created = "2026-10-05T11:22:33.456Z";
        let comment = apply_pair(
            &worker,
            &peer,
            &json!({"method":"addComment","args":[slide,{"author":"Human","text":"Comment","created":created,"xEmu":100,"yEmu":200}]}),
        );
        let id = comment["outcome"]["result"]["commentId"].as_str().unwrap();
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"replyToComment","args":[id,{"author":"Peer","text":"Reply","created":created}]}),
        );
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"setCommentPosition","args":[id,{"xEmu":300,"yEmu":400}]}),
        );
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"setCommentStatus","args":[id,true]}),
        );
        assert_eq!(worker.comments().unwrap().len(), 2);
        assert!(
            worker
                .comments()
                .unwrap()
                .iter()
                .all(|comment| comment.created.as_deref() == Some(created))
        );
        let snapshot = worker.snapshot().unwrap();
        let media = snapshot.slides[0]
            .shapes
            .iter()
            .find_map(|shape| shape.pending_media.as_ref())
            .unwrap();
        assert_eq!(media.content_type, "image/png");
        assert_eq!(
            media.base64,
            picture["args"][1]["mediaBase64"].as_str().unwrap()
        );
        assert_observable(&worker, &peer, "media and timestamps");
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"removeComment","args":[id]}),
        );
        assert!(worker.comments().unwrap().is_empty());
        history_paths(&worker, &peer, "comment removal with replies");
    }

    #[test]
    fn shape_comments_and_text_edits_replay_alike() {
        let (worker, peer) = pair();
        let snapshot = worker.snapshot().unwrap();
        let slide = snapshot.slides[0].id.clone();
        let shape = snapshot.slides[0].shapes[0].id.clone();
        let created = "2026-12-04T10:00:00.000Z";
        let comment = apply_pair(
            &worker,
            &peer,
            &json!({"method":"addComment","args":[slide,{"author":"Ana","text":"On a shape","created":created,"shapeId":shape}]}),
        );
        let id = comment["outcome"]["result"]["commentId"].as_str().unwrap();
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"setCommentText","args":[id,"Edited"]}),
        );
        let comments = worker.comments().unwrap();
        assert_eq!(comments[0].text, "Edited");
        assert_eq!(comments[0].shape_id.as_deref(), Some(shape.as_str()));
        assert_observable(&worker, &peer, "shape comment and text edit");
        history_paths(&worker, &peer, "shape comment and text edit");
    }

    #[test]
    fn replace_all_replays_alike() {
        let (worker, peer) = pair();
        let snapshot = worker.snapshot().unwrap();
        let slide = snapshot.slides[0].id.clone();
        apply_pair(
            &worker,
            &peer,
            &json!({"method":"setSlideNotes","args":[slide,"Notes say a and A"]}),
        );
        let replaced = apply_pair(
            &worker,
            &peer,
            &json!({"method":"replaceAllText","args":[{"text":"a","wholeWord":true},"the"]}),
        );
        assert_eq!(replaced["outcome"]["result"]["ok"], true);
        assert!(replaced["outcome"]["result"]["replaced"].as_u64().unwrap() >= 2);
        assert_eq!(
            worker.snapshot().unwrap().slides[0].notes,
            "Notes say the and the"
        );
        assert_observable(&worker, &peer, "replace all");
        history_paths(&worker, &peer, "replace all");
    }

    #[test]
    fn rejected_creators_preserve_allocator_and_history() {
        let (worker, peer) = pair();
        let before = worker.replay_diagnostics();
        for op in [
            json!({"method":"insertSlide","args":[99]}),
            json!({"method":"addTextBox","args":["missing",{"name":"Box","rect":{"x":0,"y":0,"width":1,"height":1},"text":"text","style":{}}]}),
            json!({"method":"addComment","args":["missing",{"author":"Human","text":"text","created":"2026-10-05T00:00:00Z"}]}),
            json!({"method":"replyToComment","args":["missing",{"author":"Human","text":"text","created":"2026-10-05T00:00:00Z"}]}),
        ] {
            for session in [&worker, &peer] {
                let input =
                    json!({"sequence":1,"baseVersion":session.version(),"op":op}).to_string();
                assert!(session.replay_json(&input).is_err(), "must refuse {op}");
                assert_eq!(
                    session.replay_diagnostics(),
                    before,
                    "refused creator changed counters/history: {op}"
                );
                assert_eq!(
                    session.replay_state.borrow().sequence,
                    0,
                    "refused sequence: {op}"
                );
            }
        }
        apply_pair(&worker, &peer, &json!({"method":"insertSlide","args":[1]}));
        assert_observable(&worker, &peer, "valid creation after refused creators");
    }

    #[test]
    fn batch_history_and_refusals_preserve_replay_state() {
        let (worker, peer) = pair();
        let slide = worker.slide_ids().unwrap()[0].clone();
        let request = |version: String, history: &str, text: &str| {
            json!({
                "method": "applyEdits", "args": [{
                    "expectVersion": version, "history": history,
                    "steps": [{"op":"setSlideNotes","target":{"slideId":slide},"text":text}],
                }],
            })
        };
        let op = request(worker.version().to_string(), "separate", "tracked");
        let result = apply_pair(&worker, &peer, &op);
        assert_eq!(result["outcome"]["result"]["ok"], true);
        assert_eq!(worker.undo.borrow().diagnostics(), (1, 0));
        let sequence = worker.replay_state.borrow().sequence;
        let refused = apply_pair(&worker, &peer, &op);
        assert_eq!(refused["outcome"]["result"]["ok"], false);
        assert_eq!(refused["consumed"], false);
        assert_eq!(worker.replay_state.borrow().sequence, sequence);
        apply_pair(
            &worker,
            &peer,
            &request(worker.version().to_string(), "none", "untracked"),
        );
        assert_eq!(worker.undo.borrow().diagnostics(), (1, 0));
        assert_observable(&worker, &peer, "untracked batch");
        apply_pair(&worker, &peer, &json!({"method":"undo","args":[]}));
        assert_observable(&worker, &peer, "undo after untracked batch");
        apply_pair(&worker, &peer, &json!({"method":"redo","args":[]}));
        assert_observable(&worker, &peer, "redo after untracked batch");
    }

    #[test]
    fn outcome_mismatch_keeps_recovery_content_and_fails_replay() {
        let (worker, _) = pair();
        let slide = worker.slide_ids().unwrap()[0].clone();
        let input = json!({"sequence":1,"baseVersion":worker.version(),
            "op":{"method":"setSlideNotes","args":[slide,"recover me"]},
            "expectedOutcome":{"result":null,"applied":false,"changedTargets":[],"canUndo":false,"canRedo":false}})
        .to_string();
        assert!(
            matches!(worker.replay_json(&input), Err(error) if error.code == "outcomeMismatch")
        );
        let bytes = worker.save().unwrap();
        assert_eq!(
            DeckSession::open(&bytes, 72)
                .unwrap()
                .snapshot()
                .unwrap()
                .slides[0]
                .notes,
            "recover me"
        );
        assert!(worker.replay_state.borrow().failed);
        assert!(worker.replay_json(&json!({"sequence":2,"baseVersion":worker.version(),"op":{"method":"undo","args":[]}}).to_string()).is_err());
    }

    #[test]
    fn replay_refuses_auto_capture_and_reentrant_dispatch() {
        let (worker, _) = pair();
        let input =
            json!({"sequence":1,"baseVersion":worker.version(),"op":{"method":"undo","args":[]}})
                .to_string();
        worker.set_undo_capture_mode(crate::UndoCaptureMode::Auto);
        assert!(matches!(worker.replay_json(&input), Err(error) if error.code == "capturePolicy"));
        assert_eq!(worker.replay_state.borrow().sequence, 0);
        worker.set_undo_capture_mode(crate::UndoCaptureMode::Manual);
        let worker = std::rc::Rc::new(worker);
        let observed = std::rc::Rc::clone(&worker);
        let refused = std::rc::Rc::new(std::cell::Cell::new(false));
        let refusal = std::rc::Rc::clone(&refused);
        let subscription = worker.observe_update_v1(move |_| {
            let input = json!({"sequence":1,"baseVersion":observed.version(),"op":{"method":"undo","args":[]}}).to_string();
            refusal.set(matches!(observed.replay_json(&input), Err(error) if error.code == "stage"));
        }).unwrap();
        let slide = worker.slide_ids().unwrap()[0].clone();
        replay(
            &worker,
            &json!({"method":"setSlideNotes","args":[slide,"outer"]}),
            None,
        );
        assert!(refused.get());
        assert_eq!(worker.replay_state.borrow().sequence, 1);
        assert_eq!(worker.snapshot().unwrap().slides[0].notes, "outer");
        drop(subscription);
    }

    #[test]
    fn malformed_envelopes_and_successful_noops_preserve_order() {
        let (worker, peer) = pair();
        let before = worker.replay_diagnostics();
        for op in [
            json!({"method":"undo","args":[1]}),
            json!({"method":"applyUpdate","args":[]}),
            json!({"method":"insertSlide","args":[1.5]}),
            json!({"method":"setCommentPosition","args":["missing",{"xEmu":9007199254740992_u64,"yEmu":0}]}),
            json!({"method":"propose","args":["agent",null,[{"type":"unknown"}]]}),
        ] {
            assert!(
                worker
                    .replay_json(
                        &json!({"sequence":1,"baseVersion":worker.version(),"op":op}).to_string()
                    )
                    .is_err(),
                "malformed {op}"
            );
            assert_eq!(
                worker.replay_diagnostics(),
                before,
                "malformed mutation {op}"
            );
        }
        for sequence in [0, 2, MAX_SAFE_INTEGER + 1] {
            assert!(worker.replay_json(&json!({"sequence":sequence,"baseVersion":worker.version(),"op":{"method":"undo","args":[]}}).to_string()).is_err());
        }
        for (index, method) in ["undo", "redo", "rejectProposal"].into_iter().enumerate() {
            let args = if method == "rejectProposal" {
                json!(["absent"])
            } else {
                json!([])
            };
            let result = apply_pair(&worker, &peer, &json!({"method":method,"args":args}));
            assert_eq!(result["sequence"], json!(index + 1));
            assert_eq!(result["consumed"], true);
            assert_eq!(result["outcome"]["applied"], false);
        }
        assert_eq!(worker.replay_diagnostics(), before);
    }

    #[test]
    fn proposal_replay_rejects_unknown_text_inset_fields() {
        let (worker, _) = pair();
        let slide = &worker.slide_ids().unwrap()[0];
        let input = json!({
            "sequence": 1,
            "baseVersion": worker.version(),
            "op": {
                "method": "propose",
                "args": ["agent", null, [{
                    "type": "addTextBox",
                    "slideId": slide,
                    "draft": {
                        "name": "Box",
                        "rect": {"x": 0, "y": 0, "width": 1_000_000, "height": 500_000},
                        "text": "Hi",
                        "style": {},
                        "textInsets": {"left": 0, "lIns": 0},
                    }
                }]]
            }
        });
        assert!(
            matches!(worker.replay_json(&input.to_string()), Err(error) if error.code == "arguments")
        );
    }

    #[test]
    fn add_text_box_replay_accepts_autofit_and_insets_and_rejects_unknown_inset_fields() {
        let (worker, peer) = pair();
        let slide = worker.snapshot().unwrap().slides[0].id.clone();
        let rect = json!({"x": 100, "y": 200, "width": 300_000, "height": 400_000});
        let bad = json!({
            "sequence": 1,
            "baseVersion": worker.version(),
            "op": {
                "method": "addTextBox",
                "args": [slide, {
                    "name": "Bad",
                    "rect": rect,
                    "text": "Box",
                    "style": {},
                    "textInsets": {"left": 0, "unknown": 1}
                }]
            }
        });
        assert!(worker.replay_json(&bad.to_string()).is_err());

        let result = apply_pair(
            &worker,
            &peer,
            &json!({
                "method": "addTextBox",
                "args": [slide, {
                    "name": "Fitted",
                    "rect": rect,
                    "text": "Box",
                    "style": {},
                    "autofit": "normal",
                    "textInsets": {"left": 0, "top": 0, "right": 0, "bottom": 0}
                }]
            }),
        );
        let shape_id = result["outcome"]["result"]["shapeId"].as_str().unwrap();
        let shape = worker.snapshot().unwrap().slides[0]
            .shapes
            .iter()
            .find(|shape| shape.id == shape_id)
            .cloned()
            .unwrap();
        assert_eq!(shape.autofit, Some(crate::TextAutofitMode::Normal));
        assert_eq!(
            shape.text_insets,
            Some(crate::TextInsets {
                left: Some(0),
                top: Some(0),
                right: Some(0),
                bottom: Some(0),
            })
        );
    }
}
