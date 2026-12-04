use std::collections::BTreeMap;

use ooxml_drawingml::{ShapeFill, ShapeOutline};
use pptx_parse::{BlipEffect, BulletFont, GraphicFrameData, LineSpacing, Placeholder};

pub use pptx_parse::{CommentFlavor, TextCaps};
use serde::{Deserialize, Serialize};
use thiserror::Error;

#[derive(Clone, Copy, Debug, Default, Eq, Hash, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum EditOrigin {
    #[default]
    Local,
    Agent,
    Remote,
    System,
}

#[derive(Clone, Debug, Default, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct EditCtx {
    pub origin: EditOrigin,
    pub author: String,
}

impl EditCtx {
    pub fn local(author: impl Into<String>) -> Self {
        Self {
            origin: EditOrigin::Local,
            author: author.into(),
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TextStyle {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub font_size_pt: Option<f64>,
    pub color: Option<String>,
    pub font_family: Option<String>,
    pub underline: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub strike: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub spacing_pt: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub baseline_pct: Option<f64>,
    /// `a:rPr@kern`: the smallest size, in points, the run is kerned at.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub kern_pt: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub caps: Option<TextCaps>,
    /// `a:rPr/a:highlight` as `#RRGGBB`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub highlight: Option<String>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TextStylePatch {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub font_size_pt: Option<f64>,
    pub color: Option<String>,
    pub font_family: Option<String>,
    pub underline: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub strike: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub spacing_pt: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub baseline_pct: Option<f64>,
    /// `#RRGGBB`; `null` removes the highlight.
    #[serde(
        default,
        deserialize_with = "present",
        skip_serializing_if = "Option::is_none"
    )]
    pub highlight: Option<Option<String>>,
}

/// A field that may be absent, `null` or a value: `Some(None)` is `null`.
pub(crate) fn present<'de, D, T>(deserializer: D) -> Result<Option<Option<T>>, D::Error>
where
    D: serde::Deserializer<'de>,
    T: Deserialize<'de>,
{
    Option::<T>::deserialize(deserializer).map(Some)
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TextRunSnapshot {
    pub text: String,
    pub style: TextStyle,
    /// The run's own hyperlink; absent keeps what the source file declares.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub link: Option<RunLink>,
}

/// A hyperlink edited onto a run: an address, a slide of the deck, or none,
/// which removes the link the source file declares.
#[derive(Clone, Debug, Eq, Hash, PartialEq, Serialize, Deserialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
pub enum RunLink {
    Url { href: String },
    Slide { slide_id: String },
    None,
}

/// The target a link edit sets.
#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
pub enum HyperlinkTarget {
    Url { href: String },
    Slide { slide_id: String },
}

impl From<HyperlinkTarget> for RunLink {
    fn from(target: HyperlinkTarget) -> Self {
        match target {
            HyperlinkTarget::Url { href } => Self::Url { href },
            HyperlinkTarget::Slide { slide_id } => Self::Slide { slide_id },
        }
    }
}

/// A character list marker and the typeface it is drawn in; without one it
/// follows the text's font.
#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ListBullet {
    #[serde(rename = "char")]
    pub character: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font: Option<String>,
}

/// An automatically numbered list: an `a:buAutoNum` scheme and its first number.
#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ListNumbering {
    pub scheme: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub start_at: Option<u32>,
}

/// Line spacing as a multiple of single spacing, or exactly so many points.
#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub enum LineSpacingValue {
    Multiple(f64),
    Points(f64),
}

/// Paragraph properties set on every paragraph a range touches; absent fields
/// stay as they are. `bullet` and `numbering` both set the list marker, so at
/// most one of them is given, and `null` removes it.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ParagraphPropertiesPatch {
    #[serde(
        default,
        deserialize_with = "present",
        skip_serializing_if = "Option::is_none"
    )]
    pub bullet: Option<Option<ListBullet>>,
    #[serde(
        default,
        deserialize_with = "present",
        skip_serializing_if = "Option::is_none"
    )]
    pub numbering: Option<Option<ListNumbering>>,
    /// The list level, 0 to 8.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub level: Option<u32>,
    /// Moves each paragraph this many levels, staying within 0 to 8.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub level_delta: Option<i32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line_spacing: Option<LineSpacingValue>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub space_before_pt: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub space_after_pt: Option<f64>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphSnapshot {
    pub id: String,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub source_paragraphs: Vec<ParagraphSource>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub preserved_xml: Option<String>,
    pub alignment: Option<String>,
    pub level: u32,
    pub bullet_json: Option<String>,
    /// The typeface the list marker is drawn in, when an edit set it.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bullet_font: Option<BulletFont>,
    /// `a:pPr@marL` in EMU, when an edit set it.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub margin_left: Option<i64>,
    /// `a:pPr@indent` in EMU, when an edit set it.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub indent: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line_spacing: Option<LineSpacing>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub space_before: Option<LineSpacing>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub space_after: Option<LineSpacing>,
    pub runs: Vec<TextRunSnapshot>,
}

impl ParagraphSnapshot {
    /// What edits set on the paragraph over the inherited properties.
    pub fn overrides(&self) -> ParagraphOverrides {
        ParagraphOverrides {
            bullet_font: self.bullet_font.clone(),
            margin_left: self.margin_left,
            indent: self.indent,
            line_spacing: self.line_spacing,
            space_before: self.space_before,
            space_after: self.space_after,
        }
    }
}

/// Paragraph properties an edit set, laid over the cascade and the source file.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ParagraphOverrides {
    pub bullet_font: Option<BulletFont>,
    pub margin_left: Option<i64>,
    pub indent: Option<i64>,
    pub line_spacing: Option<LineSpacing>,
    pub space_before: Option<LineSpacing>,
    pub space_after: Option<LineSpacing>,
}

impl ParagraphOverrides {
    pub fn apply(&self, properties: &mut pptx_parse::ParagraphProperties) {
        if self.bullet_font.is_some() {
            properties.bullet_font.clone_from(&self.bullet_font);
        }
        if self.margin_left.is_some() {
            properties.margin_left = self.margin_left;
        }
        if self.indent.is_some() {
            properties.indent = self.indent;
        }
        if self.line_spacing.is_some() {
            properties.line_spacing = self.line_spacing;
        }
        if self.space_before.is_some() {
            properties.space_before = self.space_before;
        }
        if self.space_after.is_some() {
            properties.space_after = self.space_after;
        }
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
pub struct ParagraphSource {
    pub id: String,
    pub xml: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct StorySnapshot {
    pub id: String,
    pub length: u32,
    pub paragraphs: Vec<ParagraphSnapshot>,
}

impl StorySnapshot {
    pub fn plain_text(&self) -> String {
        self.paragraphs
            .iter()
            .map(|paragraph| {
                paragraph
                    .runs
                    .iter()
                    .map(|run| run.text.as_str())
                    .collect::<String>()
            })
            .collect::<Vec<_>>()
            .join("\n")
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeSnapshot {
    pub id: String,
    pub source_id: u32,
    pub kind: ShapeKind,
    pub name: String,
    /// `cNvPr/@title`, the alternative-text title.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub title: Option<String>,
    /// `cNvPr/@descr`, the alternative-text description.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub description: Option<String>,
    /// True when `cNvPr` carries the a16 decorative extension.
    #[serde(default, skip_serializing_if = "is_false")]
    pub decorative: bool,
    /// True once an edit set the alternative text, which save then writes.
    #[serde(default, skip_serializing_if = "is_false")]
    pub alt_text_edited: bool,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation_deg: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    /// The geometry the shape draws at, present only while it has none of
    /// its own.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub inherited: Option<InheritedGeometry>,
    /// Hides this shape and its descendants.
    #[serde(default, skip_serializing_if = "is_false")]
    pub hidden: bool,
    #[serde(default, skip_serializing_if = "is_false")]
    pub text_box: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub autofit: Option<TextAutofitMode>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text_insets: Option<TextInsets>,
    #[serde(default, skip_serializing_if = "is_false")]
    pub aspect_ratio_locked: bool,
    pub geometry: String,
    pub adjust_values: BTreeMap<String, f64>,
    pub placeholder: Option<Placeholder>,
    pub fill: Option<ShapeFill>,
    pub resolved_fill_color: Option<String>,
    pub outline: Option<ShapeOutline>,
    pub resolved_outline_color: Option<String>,
    pub media_part_path: Option<String>,
    /// Image data added to this session, retained across saves.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub pending_media: Option<PendingMedia>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub blip_effects: Vec<BlipEffect>,
    /// A picture's `a:srcRect` an edit set, in thousandths of a percent of the image per edge;
    /// absent keeps the file's own.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub crop: Option<pptx_parse::PictureCrop>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub table_structure: Option<pptx_parse::TableStructure>,
    pub graphic: Option<GraphicFrameData>,
    pub text_stories: Vec<StorySnapshot>,
    pub children: Vec<ShapeSnapshot>,
    /// A group's child coordinate space (`a:chOff`, `a:chExt`).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub child_rect: Option<ShapeRect>,
    /// The source path of the shape a duplicate was copied from.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub copy_of: Option<String>,
    /// The video or audio a picture plays.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub media: Option<crate::MediaSnapshot>,
}

/// The transform a placeholder takes from its layout or master.
#[derive(Clone, Copy, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct InheritedGeometry {
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation_deg: f64,
    pub flip_h: bool,
    pub flip_v: bool,
}

/// Image data shared by editing peers.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PendingMedia {
    pub content_type: String,
    pub base64: String,
}

fn is_false(value: &bool) -> bool {
    !value
}

#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ShapeKind {
    Shape,
    Picture,
    GraphicFrame,
    Group,
}

pub use pptx_parse::HeaderFooterSettings;

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideHeaderFooterText {
    pub shape_id: String,
    pub text: String,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideDateText {
    pub shape_id: String,
    pub text: String,
    pub field: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideHeaderFooter {
    pub footer: Option<SlideHeaderFooterText>,
    pub slide_number: Option<SlideHeaderFooterText>,
    pub date: Option<SlideDateText>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideLayoutSnapshot {
    #[serde(default)]
    pub header_footer: Option<HeaderFooterSettings>,
    pub name: Option<String>,
    pub r#type: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideSnapshot {
    #[serde(default)]
    pub header_footer: Option<SlideHeaderFooter>,
    #[serde(default)]
    pub title: Option<String>,
    #[serde(default)]
    pub hidden: Option<bool>,
    #[serde(default)]
    pub layout: Option<SlideLayoutSnapshot>,
    pub id: String,
    pub source_part_path: Option<String>,
    pub layout_part_path: Option<String>,
    pub name: Option<String>,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub notes: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background: Option<ShapeFill>,
    /// An edit changed the background from what the source part declares, so
    /// `background` stands for the slide whatever `p:bg` that part holds.
    #[serde(default, skip_serializing_if = "is_false")]
    pub background_edited: bool,
    /// An image an edit stretched over the slide as its background.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background_picture: Option<Box<pptx_parse::PictureFill>>,
    pub shapes: Vec<ShapeSnapshot>,
    /// How the slideshow brings the slide in and moves past it; absent without a transition.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub transition: Option<pptx_parse::SlideTransition>,
    /// The effects of the slide's main sequence, in the order they play.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub animations: Vec<crate::AnimationSnapshot>,
}

/// One slide's snapshot plus deck geometry — the slide-scoped render input.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideScope {
    /// The slide's position in deck order.
    pub index: usize,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub slide_part_paths: Vec<Option<String>>,
    pub slide: SlideSnapshot,
    pub width_emu: i64,
    pub height_emu: i64,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DeckSnapshot {
    pub width_emu: i64,
    pub height_emu: i64,
    pub slides: Vec<SlideSnapshot>,
    #[serde(default, skip_serializing_if = "legacy_comment_flavor")]
    pub comment_flavor: CommentFlavor,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub comments: Vec<CommentSnapshot>,
    /// Named runs of slides in deck order; every slide is in one when any exists.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub sections: Vec<SectionSnapshot>,
}

/// A named run of slides.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SectionSnapshot {
    pub id: String,
    pub name: String,
    pub slide_ids: Vec<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SectionReceipt {
    pub section_id: String,
    /// The section's place among the sections after the edit; `None` once removed.
    pub index: Option<u32>,
}

/// Whether a new slide size scales what the slides, layouts and masters hold.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SlideSizeMode {
    /// Everything shrinks or grows by one factor to fit, centred on the new slide.
    #[default]
    Scale,
    /// Shapes keep their positions and sizes.
    Keep,
}

/// A slide size: its extent in EMU and `p:sldSz/@type`, `None` for a custom size.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SlideSize {
    pub width_emu: i64,
    pub height_emu: i64,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub size_type: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideSizeReceipt {
    pub before: SlideSize,
    pub after: SlideSize,
    /// The factor shapes were scaled by, 1 when they kept their size.
    pub scale: f64,
}

/// A slide background: a fill, an image stretched over the slide, or nothing so the layout's
/// or master's shows.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum SlideBackgroundDraft {
    Fill { fill: Box<ShapeFill> },
    Picture { picture: crate::PictureMedia },
    Inherit,
}

fn legacy_comment_flavor(flavor: &CommentFlavor) -> bool {
    *flavor == CommentFlavor::Legacy
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentSnapshot {
    pub id: String,
    pub slide_id: String,
    pub author: String,
    pub initials: String,
    pub text: String,
    pub created: Option<String>,
    pub x_emu: i64,
    pub y_emu: i64,
    pub parent_id: Option<String>,
    pub resolved: bool,
    /// The shape a root comment is anchored to while it exists; its pin follows the shape.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shape_id: Option<String>,
}

/// A new root comment: a point of its slide in EMU, or a shape of it.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentDraft {
    pub author: String,
    #[serde(default)]
    pub initials: String,
    pub text: String,
    pub created: String,
    /// Without a point, a shape's comment sits at the top right of the shape's top-level box.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub x_emu: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub y_emu: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shape_id: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentReceipt {
    pub comment_id: String,
    pub slide_id: String,
    pub parent_id: Option<String>,
    pub resolved: bool,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideReceipt {
    pub slide_id: String,
    pub from_index: Option<u32>,
    pub to_index: Option<u32>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub index: u32,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeZOrderReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub from_index: u32,
    pub to_index: u32,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TransformReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub before: ShapeRect,
    pub after: ShapeRect,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct ShapeRect {
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TextReceipt {
    pub story_id: String,
    pub start: u32,
    pub end: u32,
    pub text: String,
}

/// Text autofit mode (`a:normAutofit` or `a:noAutofit`) for an added text box.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum TextAutofitMode {
    Normal,
    None,
}

impl TextAutofitMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Normal => "normal",
            Self::None => "none",
        }
    }
}

/// Text body margins (`a:bodyPr/@lIns`, `tIns`, `rIns`, `bIns`), in EMU.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextInsets {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub left: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub top: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub right: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bottom: Option<i64>,
}

impl TextInsets {
    pub fn is_empty(&self) -> bool {
        self.left.is_none() && self.top.is_none() && self.right.is_none() && self.bottom.is_none()
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeDraft {
    pub name: String,
    pub rect: ShapeRect,
    pub text: String,
    pub style: TextStyle,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub autofit: Option<TextAutofitMode>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text_insets: Option<TextInsets>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PresetShapeDraft {
    pub name: String,
    pub geometry: String,
    pub rect: ShapeRect,
    pub fill: Option<String>,
    /// Text the shape holds, centred.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text: Option<ShapeText>,
}

/// Text for a new shape: its paragraphs separated by `\n`, every run in `style`.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ShapeText {
    pub text: String,
    #[serde(default)]
    pub style: TextStyle,
}

/// Puts a slide's placeholder shape on the layout's placeholder shape `layout_shape_id`.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PlaceholderMapping {
    pub shape_id: String,
    pub layout_shape_id: u32,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PictureDraft {
    pub name: String,
    pub rect: ShapeRect,
    pub content_type: String,
    #[serde(rename = "mediaBase64", with = "picture_media_base64")]
    pub media_bytes: Vec<u8>,
}

pub(crate) mod picture_media_base64 {
    use base64::Engine as _;
    use serde::{Deserialize, Deserializer, Serializer};

    pub fn serialize<S: Serializer>(bytes: &[u8], serializer: S) -> Result<S::Ok, S::Error> {
        serializer.serialize_str(&base64::engine::general_purpose::STANDARD.encode(bytes))
    }

    pub fn deserialize<'de, D: Deserializer<'de>>(deserializer: D) -> Result<Vec<u8>, D::Error> {
        let encoded = String::deserialize(deserializer)?;
        crate::picture::check_encoded_picture(&encoded).map_err(serde::de::Error::custom)?;
        base64::engine::general_purpose::STANDARD
            .decode(encoded)
            .map_err(serde::de::Error::custom)
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeStroke {
    pub color: Option<String>,
    pub width_pt: Option<f64>,
    /// An `a:prstDash` value; `solid` removes the dash.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub dash: Option<String>,
    /// An `a:headEnd` type; `none` removes the arrow head.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub head_end: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub tail_end: Option<String>,
}

impl ShapeStroke {
    pub(crate) fn is_clear(&self) -> bool {
        self.color.is_none()
            && self.width_pt.is_none()
            && self.dash.is_none()
            && self.head_end.is_none()
            && self.tail_end.is_none()
    }
}

/// New geometry for one shape; absent fields stay as they are.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ShapeTransformEntry {
    pub shape_id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub rect: Option<ShapeRect>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub rotation_deg: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub flip_h: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub flip_v: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub aspect_ratio_locked: Option<bool>,
}

/// A shape's rectangle, rotation, flips and aspect lock.
#[derive(Clone, Copy, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeGeometry {
    pub rect: ShapeRect,
    pub rotation_deg: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    pub aspect_ratio_locked: bool,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeGeometryChange {
    pub shape_id: String,
    pub before: ShapeGeometry,
    pub after: ShapeGeometry,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeTransformReceipt {
    pub slide_id: String,
    pub changes: Vec<ShapeGeometryChange>,
}

/// How `arrange_shapes` lines shapes up.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ArrangeMode {
    AlignLeft,
    AlignCenter,
    AlignRight,
    AlignTop,
    AlignMiddle,
    AlignBottom,
    DistributeHorizontally,
    DistributeVertically,
}

/// Where `reorder_shapes` moves shapes in their slide's paint order.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ZOrder {
    /// On top of every other shape, keeping their own order.
    Front,
    /// Each one step above the next shape that does not move.
    Forward,
    /// Each one step below the next shape that does not move.
    Backward,
    /// Under every other shape, keeping their own order.
    Back,
}

/// What shapes align or distribute against.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ArrangeRelative {
    Slide,
    Selection,
}

/// The shapes a structural operation produced, in paint order.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapesReceipt {
    pub slide_id: String,
    pub shape_ids: Vec<String>,
}

/// A straight line from `start` to `end`, in EMU.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct LineDraft {
    pub name: String,
    pub start: LinePoint,
    pub end: LinePoint,
    #[serde(default)]
    pub stroke: ShapeStroke,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct LinePoint {
    pub x: i64,
    pub y: i64,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeFillReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub before: Option<String>,
    pub after: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideBackgroundReceipt {
    pub slide_id: String,
    pub before: Option<ShapeFill>,
    pub after: Option<ShapeFill>,
    /// The slide shows an image an edit set.
    #[serde(default, skip_serializing_if = "is_false")]
    pub picture: bool,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeStrokeReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub before: Option<ShapeStroke>,
    pub after: Option<ShapeStroke>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeAdjustReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub before: BTreeMap<String, f64>,
    pub after: BTreeMap<String, f64>,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum UpdateOrigin {
    Local,
    Remote,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct UpdateEvent {
    pub update: Vec<u8>,
    pub origin: UpdateOrigin,
}

#[derive(Debug, Error)]
pub enum EditError {
    #[error("invalid client ID {0}")]
    InvalidClientId(u64),
    #[error("could not parse PPTX: {0}")]
    Parse(String),
    #[error("invalid deck state: {0}")]
    InvalidState(String),
    #[error("invalid yrs update: {0}")]
    InvalidUpdate(String),
    #[error("invalid yrs state vector: {0}")]
    InvalidStateVector(String),
    #[error("slide {0:?} was not found")]
    SlideNotFound(String),
    #[error("shape {0:?} was not found")]
    ShapeNotFound(String),
    #[error("story {0:?} was not found")]
    StoryNotFound(String),
    #[error("comment {0:?} was not found")]
    CommentNotFound(String),
    #[error("invalid comment: {0}")]
    InvalidComment(String),
    #[error("index {index} is outside length {length}")]
    OutOfBounds { index: u32, length: u32 },
    #[error("text range {start}..{end} crosses a paragraph boundary")]
    ParagraphBoundary { start: u32, end: u32 },
    #[error("invalid shape geometry: {0}")]
    InvalidGeometry(String),
    #[error("invalid fill: {0}")]
    InvalidFill(String),
    #[error("invalid shape adjustment: {0}")]
    InvalidAdjustment(String),
    #[error("invalid table: {0}")]
    InvalidTable(String),
    #[error("invalid text: {0}")]
    InvalidText(String),
    #[error("update observer failed: {0}")]
    Observer(String),
    #[error("JSON boundary error: {0}")]
    Json(String),
    #[error("could not write PPTX: {0}")]
    Write(String),
    #[error("invalid animation: {0}")]
    InvalidAnimation(String),
    #[error("invalid chart data: {0}")]
    InvalidChart(String),
    #[error("invalid theme: {0}")]
    InvalidTheme(String),
    #[error("invalid media: {0}")]
    InvalidMedia(String),
}

pub type EditResult<T> = Result<T, EditError>;

/// Rejects characters XML 1.0 cannot carry, so a bad edit fails loudly
/// instead of producing an unopenable file at save time.
pub(crate) fn validate_xml_text(value: &str) -> EditResult<()> {
    match value
        .chars()
        .find(|character| !legal_xml_character(*character))
    {
        Some(character) => Err(EditError::InvalidText(format!(
            "character U+{:04X} cannot be stored in a PPTX file",
            character as u32
        ))),
        None => Ok(()),
    }
}

fn legal_xml_character(character: char) -> bool {
    matches!(character, '\u{9}' | '\u{a}' | '\u{d}')
        || ('\u{20}'..='\u{d7ff}').contains(&character)
        || ('\u{e000}'..='\u{fffd}').contains(&character)
        || ('\u{10000}'..='\u{10ffff}').contains(&character)
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextParagraphDraft {
    pub alignment: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bullet: Option<bool>,
    pub runs: Vec<TextRunDraft>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextRunDraft {
    pub text: String,
    #[serde(default)]
    pub style: TextStyle,
}
