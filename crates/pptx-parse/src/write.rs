//! Edit-driven package writes. Parts the deck did not change are copied
//! through byte for byte; edited slides are patched at the XML level so
//! unmodeled markup survives.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::Range;

use ooxml_drawingml::{
    ColorValue, GradientFill, ShapeFill, ShapeOutline, Theme, resolve_color_value_to_hex_with_theme,
};

use crate::PptxError;
use crate::comments::{CommentFlavor, CommentSlide, CommentsWrite, authors_xml, comments_xml};
use crate::drawing::parse_run_properties;
use crate::model::{
    Bullet, BulletFont, LineSpacing, PptxPackage, RunProperties, ShapeElements, SlideReference,
    TextAutofit,
};
use crate::timing::{TimingWrite, TransitionWrite};
use crate::xml::{
    DRAWINGML_NS, PRESENTATIONML_NS, ParseBudget, ParseLimits, XmlElement, XmlNode,
    alternate_content_branch_index, parse_xml, serialize_xml, serialize_xml_fragment,
};

const OFFICE_RELATIONSHIPS_NS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SLIDE_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
const SLIDE_LAYOUT_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
const STRICT_SLIDE_LAYOUT_RELATIONSHIP_TYPE: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/slideLayout";
const SLIDE_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
const IMAGE_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const HYPERLINK_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const SLIDE_JUMP_ACTION: &str = "ppaction://hlinksldjump";
const MIN_SLIDE_ID: u32 = 256;
const MAX_SLIDE_ID: u32 = 2_147_483_647;

/// The desired final deck, expressed against the parsed source package.
#[derive(Default)]
pub struct DeckWrite {
    pub slides: Vec<SlideWrite>,
    pub comments: Option<CommentsWrite>,
    pub notes: Option<NotesWrite>,
    /// A new `p:sldSz`.
    pub size: Option<SlideSizeWrite>,
    /// The sections over the final slides; an empty list removes `p14:sectionLst`.
    pub sections: Option<Vec<SectionWrite>>,
    /// Masters and layouts whose shapes an edit changed.
    pub parents: Vec<ParentWrite>,
    /// Charts whose data an edit set.
    pub charts: Vec<ChartWrite>,
    /// Theme parts whose colours, fonts or name an edit set.
    pub themes: Vec<ThemeWrite>,
}

/// A theme part's name, colours and fonts an edit set; what is absent keeps the part's.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ThemeWrite {
    pub part_path: String,
    pub name: Option<String>,
    /// `RRGGBB` by `a:clrScheme` slot.
    pub colors: BTreeMap<String, String>,
    /// The headings' latin typeface.
    pub major: Option<String>,
    /// The body's latin typeface.
    pub minor: Option<String>,
}

/// A chart part's new data, written to its caches and its embedded workbook.
pub struct ChartWrite {
    pub part_path: String,
    pub table: crate::ChartTable,
}

/// `p:sldSz`: its extent in EMU and `type`, absent for a custom size.
#[derive(Clone, Debug, PartialEq)]
pub struct SlideSizeWrite {
    pub width_emu: i64,
    pub height_emu: i64,
    pub size_type: Option<String>,
}

/// A `p14:section` over slides given by their index in [`DeckWrite::slides`].
#[derive(Clone, Debug, PartialEq)]
pub struct SectionWrite {
    pub name: String,
    /// The section's `{GUID}`.
    pub id: String,
    pub slides: Vec<usize>,
}

/// A slide master or layout part whose shape tree is patched like a slide's.
pub struct ParentWrite {
    pub part_path: String,
    pub shapes: Vec<ShapeWrite>,
    /// A new `p:bg`; `None` keeps the part's.
    pub background: Option<BackgroundWrite>,
}

/// Changed speaker notes; empty text clears the body placeholder.
pub struct NotesWrite {
    pub per_slide: Vec<(CommentSlide, String)>,
}

const NOTES_SLIDE_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";

pub enum SlideWrite {
    /// Copy the source part through untouched.
    Keep { part_path: String },
    /// Patch the source part; `shapes` is the full top-level list in final order.
    Patch {
        part_path: String,
        shapes: Vec<ShapeWrite>,
        background: Option<BackgroundWrite>,
        layout_part_path: Option<String>,
        /// A new `@show`: `Some(true)` hides the slide.
        hidden: Option<bool>,
        /// A new `p:transition`.
        transition: Option<TransitionWrite>,
        /// A new main sequence in `p:timing`.
        timing: Option<TimingWrite>,
    },
    Clone {
        part_path: String,
        shapes: Vec<ShapeWrite>,
        background: Option<BackgroundWrite>,
        layout_part_path: Option<String>,
        hidden: Option<bool>,
        transition: Option<TransitionWrite>,
        timing: Option<TimingWrite>,
    },
    /// Mint a new slide part. `shapes` holds only new shapes and groups.
    Add {
        name: Option<String>,
        layout_part_path: Option<String>,
        shapes: Vec<ShapeWrite>,
        background: Option<BackgroundWrite>,
        hidden: bool,
        transition: Option<TransitionWrite>,
        timing: Option<TimingWrite>,
    },
}

/// A slide background write: `Set` replaces the slide's `p:bg`, `Picture`
/// replaces it with an image stretched over the slide, and `Clear` removes it
/// so the layout or master background shows.
#[derive(Clone, Debug, PartialEq)]
pub enum BackgroundWrite {
    Set(Box<ShapeFill>),
    Picture(Box<PictureAdd>),
    Clear,
}

pub enum ShapeWrite {
    /// Keep the source shape element untouched. `source_index` counts shape
    /// elements at the same nesting level, in document order.
    Keep {
        source_index: usize,
    },
    Patch {
        source_index: usize,
        patch: Box<ShapePatch>,
    },
    Add(Box<ShapeAdd>),
    /// A new group around `children`, which address this level's source shapes.
    Group {
        group: Box<GroupAdd>,
        children: Vec<ShapeWrite>,
    },
    /// A shape of source group `source_index` drawn at this level instead; `child` addresses
    /// that group's children.
    Lift {
        source_index: usize,
        child: Box<ShapeWrite>,
    },
    /// A copy of the source shape at `path` below this level, with fresh shape ids.
    Copy {
        path: Vec<usize>,
        patch: Box<ShapePatch>,
    },
}

/// A `p:grpSp` with its transform and child space.
pub struct GroupAdd {
    pub name: String,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub child_x: i64,
    pub child_y: i64,
    pub child_width: i64,
    pub child_height: i64,
    pub rotation_deg: f64,
    pub flip_h: bool,
    pub flip_v: bool,
}

#[derive(Default)]
pub struct ShapePatch {
    pub placeholder: Option<crate::Placeholder>,
    /// The halves the edit changed. Transform pieces the source already
    /// spells out and the edit did not touch are left as they are.
    pub offset: Option<(i64, i64)>,
    pub extent: Option<(i64, i64)>,
    pub rotation_deg: Option<f64>,
    pub flips: Option<(bool, bool)>,
    /// `noChangeAspect` on the shape's locks.
    pub aspect_locked: Option<bool>,
    /// Fills in transform pieces the source never spelled out.
    pub inherited: Option<InheritedTransform>,
    /// The source spells out no transform of its own, so `inherited` also
    /// sets the rotation and flips of an `a:xfrm` it already has.
    pub materializes: bool,
    pub fill: Option<ShapeFill>,
    /// A default outline clears the stroke.
    pub outline: Option<ShapeOutline>,
    pub adjust_values: Option<BTreeMap<String, f64>>,
    pub table_structure: Option<TableStructure>,
    /// `a:srcRect` of a picture's `p:blipFill`.
    pub picture_crop: Option<crate::PictureCrop>,
    /// A new image for a picture, in a media part of its own.
    pub picture: Option<PictureAdd>,
    /// A media picture's `p14:trim`, start and end in milliseconds; `(None, None)` removes it.
    pub media_trim: Option<(Option<f64>, Option<f64>)>,
    pub alt_text: Option<AltTextWrite>,
    pub texts: Vec<TextWrite>,
    /// Non-empty only when a group's child list must be rebuilt.
    pub children: Vec<ShapeWrite>,
}

/// The transform a shape inherits from its layout or master placeholder.
#[derive(Clone, Copy)]
pub struct InheritedTransform {
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation_deg: f64,
    pub flip_horizontal: bool,
    pub flip_vertical: bool,
}

/// A table's rows, columns and cells as save writes them, against its source `a:tbl`.
#[derive(Clone, Debug, PartialEq, serde::Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableStructure {
    /// Where each cell's text is kept, in row-major order, when not under its own id.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub story_keys: Vec<String>,
    pub grid: Vec<i64>,
    /// The source `a:gridCol` each column clones; `None` for a table an edit made.
    pub columns: Vec<Option<usize>>,
    pub copied_columns: Vec<bool>,
    pub rows: Vec<TableRowSource>,
    /// `a:tblPr` flags an edit set.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub properties: Option<crate::TableProperties>,
}

#[derive(Clone, Debug, PartialEq, serde::Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableRowSource {
    pub source_row: Option<usize>,
    pub copied: bool,
    pub height: i64,
    pub cells: Vec<TableCellWrite>,
}

/// A cell's merge attributes, fill and borders; each one set is written, the rest keep the
/// source cell's.
#[derive(Clone, Debug, Default, PartialEq, serde::Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableCellWrite {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub grid_span: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub row_span: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub h_merge: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub v_merge: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub fill: Option<ShapeFill>,
    #[serde(default, skip_serializing_if = "crate::TableCellBorders::is_empty")]
    pub borders: crate::TableCellBorders,
    /// Sides whose border element is removed: left, top, right and bottom.
    #[serde(default, skip_serializing_if = "no_cleared_borders")]
    pub clear_borders: [bool; 4],
}

fn no_cleared_borders(sides: &[bool; 4]) -> bool {
    !sides.contains(&true)
}

/// A new `a:tbl`: its structure, `a:tblPr`, and each cell's paragraphs in row-major order.
pub struct TableAdd {
    pub structure: TableStructure,
    pub properties: crate::TableProperties,
    pub cells: Vec<Vec<ParagraphWrite>>,
}

/// `cNvPr` alternative text.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct AltTextWrite {
    pub title: Option<String>,
    pub description: Option<String>,
    pub decorative: bool,
}

pub struct TextWrite {
    pub target: TextTarget,
    pub autofit: Option<TextAutofit>,
    pub paragraphs: Vec<ParagraphWrite>,
}

pub enum TextTarget {
    Body,
    TableCell { row: usize, cell: usize },
}

pub struct ParagraphWrite {
    /// Index of the paragraph in the source text body, when it survives.
    pub source_index: Option<usize>,
    pub source_paragraphs: Vec<Option<String>>,
    pub preserved_xml: Option<String>,
    /// `false` keeps the source paragraph verbatim.
    pub rebuild: bool,
    pub properties_changed: bool,
    pub alignment: Option<String>,
    pub level: u32,
    pub bullet: Option<Bullet>,
    /// The fields below are written only when set; unset keeps the source.
    pub bullet_font: Option<BulletFont>,
    pub margin_left: Option<i64>,
    pub indent: Option<i64>,
    pub line_spacing: Option<LineSpacing>,
    pub space_before: Option<LineSpacing>,
    pub space_after: Option<LineSpacing>,
    pub runs: Vec<RunWrite>,
}

pub struct RunWrite {
    pub text: String,
    pub properties: RunProperties,
    /// The run's link; `None` keeps whatever link the source run carries.
    pub link: Option<LinkWrite>,
}

/// A hyperlink a run is written with.
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
pub enum LinkWrite {
    /// An external address.
    Url(String),
    /// The slide at this index of [`DeckWrite::slides`].
    Slide(usize),
    /// No link, even where the source run has one.
    Remove,
}

pub struct ShapeAdd {
    pub name: String,
    pub geometry: String,
    pub text_box: bool,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation_deg: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    pub adjust_values: BTreeMap<String, f64>,
    pub fill: Option<ShapeFill>,
    pub outline: Option<ShapeOutline>,
    pub placeholder: Option<crate::Placeholder>,
    pub autofit: Option<TextAutofit>,
    pub inset_left: Option<i64>,
    pub inset_top: Option<i64>,
    pub inset_right: Option<i64>,
    pub inset_bottom: Option<i64>,
    pub paragraphs: Option<Vec<ParagraphWrite>>,
    /// A picture instead of an autoshape; mints its own media part and relationship.
    pub picture: Option<PictureAdd>,
    /// A table in a `p:graphicFrame` instead of an autoshape.
    pub table: Option<TableAdd>,
    /// Written as a `p:cxnSp`.
    pub connector: bool,
    pub alt_text: AltTextWrite,
}

#[derive(Clone, Debug, PartialEq)]
pub struct PictureAdd {
    pub media_bytes: Vec<u8>,
    pub content_type: String,
    pub crop: crate::PictureCrop,
    /// The video or audio the picture is the poster frame of, in a media part of its own.
    pub media: Option<Box<MediaAdd>>,
}

/// A video or audio file a new picture plays.
#[derive(Clone, Debug, PartialEq)]
pub struct MediaAdd {
    pub kind: crate::MediaFileKind,
    pub content_type: String,
    pub bytes: Vec<u8>,
    pub trim_start_ms: Option<f64>,
    pub trim_end_ms: Option<f64>,
}

/// Writes the package with `deck` applied. Slides marked [`SlideWrite::Keep`]
/// and every non-slide part keep their exact source bytes.
pub fn write_pptx_with_edits(
    package: &PptxPackage,
    deck: &DeckWrite,
) -> Result<Vec<u8>, PptxError> {
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);

    let final_paths: HashSet<&str> = deck
        .slides
        .iter()
        .filter_map(|slide| match slide {
            SlideWrite::Keep { part_path } | SlideWrite::Patch { part_path, .. } => {
                Some(part_path.as_str())
            }
            SlideWrite::Add { .. } | SlideWrite::Clone { .. } => None,
        })
        .collect();
    let removed: Vec<&SlideReference> = package
        .presentation
        .slides
        .iter()
        .filter(|reference| !final_paths.contains(reference.part_path.as_str()))
        .collect();

    let mut replacements: HashMap<String, Vec<u8>> = HashMap::new();
    let mut new_parts: Vec<(String, Vec<u8>)> = Vec::new();

    let mut minted = Vec::new();
    let mut next_slide_number = next_slide_number(package);
    let mut minted_slide_id: Option<u32> = None;
    let mut next_relationship = next_relationship_number(package);
    let slide_paths = final_slide_paths(package, deck);
    let mut structural = false;
    let mut final_order: Vec<FinalSlide<'_>> = Vec::new();
    let mut minted_by_slide: HashMap<usize, usize> = HashMap::new();
    let mut cloned_dependencies = Vec::new();
    {
        let mut sink = PartSink {
            package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };

        for slide in &deck.slides {
            if let SlideWrite::Patch {
                part_path,
                shapes,
                background,
                layout_part_path,
                hidden,
                transition,
                timing,
            } = slide
            {
                let bytes = package
                    .part_bytes(part_path)
                    .ok_or_else(|| PptxError::MissingPart(part_path.clone()))?;
                let mut root = parse_xml(bytes, part_path, &mut budget)?;
                let original_root = root.clone();
                let theme =
                    crate::slide_theme(package, Some(part_path), layout_part_path.as_deref());
                patch_linked_slide(
                    &mut root,
                    shapes,
                    background.as_ref(),
                    Some(&theme),
                    part_path,
                    package.shape_elements,
                    &slide_paths,
                    &mut sink,
                    &mut budget,
                )?;
                if (layout_part_path.is_some() || has_placeholder_patch(shapes))
                    && background.is_none()
                    && only_placeholder_edits(shapes)
                {
                    root.attributes.clone_from(&original_root.attributes);
                }
                if let Some(hidden) = hidden {
                    set_slide_hidden(&mut root, *hidden);
                }
                patch_motion(
                    &mut root,
                    transition.as_ref(),
                    timing.as_ref(),
                    package.shape_elements,
                );
                if root != original_root {
                    let attributes_only = hidden.is_some()
                        && transition.is_none()
                        && timing.is_none()
                        && background.is_none()
                        && shapes
                            .iter()
                            .all(|shape| matches!(shape, ShapeWrite::Keep { .. }));
                    let xml = if attributes_only
                        || layout_part_path.is_some()
                        || has_placeholder_patch(shapes)
                    {
                        crate::attribute_patch::patch_attributes(bytes, &original_root, &root)
                            .or_else(|| {
                                crate::slide_splice::splice_slide(bytes, &original_root, &root)
                            })
                            .unwrap_or_else(|| serialize_xml(&root))
                    } else {
                        crate::slide_splice::splice_slide(bytes, &original_root, &root)
                            .unwrap_or_else(|| serialize_xml(&root))
                    };
                    sink.store(part_path, xml);
                }
                if let Some(layout) = layout_part_path {
                    patch_layout_relationship(&mut sink, part_path, layout, &mut budget)?;
                }
            }
        }

        for (slide_index, slide) in deck.slides.iter().enumerate() {
            match slide {
                SlideWrite::Keep { part_path } | SlideWrite::Patch { part_path, .. } => {
                    let reference = package
                        .presentation
                        .slides
                        .iter()
                        .find(|reference| &reference.part_path == part_path)
                        .ok_or_else(|| write_error(part_path, "not a slide of this deck"))?;
                    final_order.push(FinalSlide::Existing(reference));
                }
                SlideWrite::Add { .. } | SlideWrite::Clone { .. } => {
                    structural = true;
                    let part_path = format!("ppt/slides/slide{next_slide_number}.xml");
                    next_slide_number += 1;
                    let relationship_id = format!("rId{next_relationship}");
                    next_relationship += 1;
                    let slide_id = match minted_slide_id {
                        None => next_slide_id(package)?,
                        Some(previous) => previous
                            .checked_add(1)
                            .filter(|id| *id <= MAX_SLIDE_ID)
                            .ok_or_else(|| {
                                write_error(
                                    &package.presentation.part_path,
                                    "the slide id space is exhausted",
                                )
                            })?,
                    };
                    minted_slide_id = Some(slide_id);
                    match slide {
                        SlideWrite::Clone {
                            part_path: source,
                            shapes,
                            background,
                            layout_part_path,
                            hidden,
                            transition,
                            timing,
                        } => {
                            let bytes = package
                                .part_bytes(source)
                                .ok_or_else(|| PptxError::MissingPart(source.clone()))?;
                            let mut root = parse_xml(bytes, source, &mut budget)?;
                            let source_rels = slide_relationships_path(source);
                            if let Some(bytes) = package.part_bytes(&source_rels) {
                                let mut rels = parse_xml(bytes, &source_rels, &mut budget)?;
                                rels.children.retain(|child| match child {
                                    XmlNode::Element(element) => {
                                        element.attribute("Type").is_none_or(|kind| {
                                            !kind.ends_with("/comments")
                                                && !kind.ends_with("/comment")
                                        })
                                    }
                                    _ => true,
                                });
                                sink.store(
                                    &slide_relationships_path(&part_path),
                                    serialize_xml(&rels),
                                );
                            }
                            cloned_dependencies.extend(
                                package
                                    .relationships
                                    .get(source)
                                    .into_iter()
                                    .flatten()
                                    .filter(|relationship| {
                                        !relationship.has_type("/notesSlide")
                                            && !relationship.has_type("/comments")
                                            && !relationship.has_type("/comment")
                                    })
                                    .filter_map(|relationship| {
                                        relationship.resolved_target.clone()
                                    }),
                            );
                            cloned_dependencies.extend(clone_notes_part(
                                &mut sink,
                                source,
                                &part_path,
                                &mut budget,
                            )?);
                            if let Some(layout) = layout_part_path {
                                patch_layout_relationship(
                                    &mut sink,
                                    &part_path,
                                    layout,
                                    &mut budget,
                                )?;
                            }
                            let theme = crate::slide_theme(
                                package,
                                Some(source),
                                layout_part_path.as_deref(),
                            );
                            patch_linked_slide(
                                &mut root,
                                shapes,
                                background.as_ref(),
                                Some(&theme),
                                &part_path,
                                package.shape_elements,
                                &slide_paths,
                                &mut sink,
                                &mut budget,
                            )?;
                            if let Some(hidden) = hidden {
                                set_slide_hidden(&mut root, *hidden);
                            }
                            patch_motion(
                                &mut root,
                                transition.as_ref(),
                                timing.as_ref(),
                                package.shape_elements,
                            );
                            sink.store(&part_path, serialize_xml(&root));
                        }
                        SlideWrite::Add {
                            name,
                            layout_part_path,
                            shapes,
                            background,
                            hidden,
                            transition,
                            timing,
                        } => {
                            let layout = layout_part_path
                                .clone()
                                .filter(|path| {
                                    package
                                        .layouts
                                        .iter()
                                        .any(|layout| &layout.part_path == path)
                                })
                                .or_else(|| {
                                    package
                                        .layouts
                                        .first()
                                        .map(|layout| layout.part_path.clone())
                                });
                            if let Some(layout) = &layout {
                                sink.store(
                                    &slide_relationships_path(&part_path),
                                    slide_relationships_xml(&part_path, layout),
                                );
                            }
                            let mut xml = slide_xml(
                                name.as_deref(),
                                shapes,
                                background.as_ref(),
                                *hidden,
                                &part_path,
                                &slide_paths,
                                &mut sink,
                                &mut budget,
                            )?;
                            if transition.is_some() || timing.is_some() {
                                let mut root = parse_xml(&xml, &part_path, &mut budget)?;
                                patch_motion(
                                    &mut root,
                                    transition.as_ref(),
                                    timing.as_ref(),
                                    ShapeElements::WithConnectors,
                                );
                                xml = serialize_xml(&root);
                            }
                            sink.store(&part_path, xml);
                        }
                        _ => unreachable!(),
                    }
                    minted.push(MintedSlide {
                        part_path,
                        relationship_id,
                        slide_id,
                    });
                    minted_by_slide.insert(slide_index, minted.len() - 1);
                    final_order.push(FinalSlide::Added(minted.len() - 1));
                }
            }
        }
    }
    let original_paths: Vec<&str> = package
        .presentation
        .slides
        .iter()
        .map(|reference| reference.part_path.as_str())
        .collect();
    let kept_paths: Vec<&str> = final_order
        .iter()
        .filter_map(|slide| match slide {
            FinalSlide::Existing(reference) => Some(reference.part_path.as_str()),
            FinalSlide::Added(_) => None,
        })
        .collect();
    structural = structural || kept_paths != original_paths;

    let mut removed_paths = HashSet::new();
    for reference in &removed {
        removed_paths.insert(reference.part_path.clone());
        removed_paths.insert(slide_relationships_path(&reference.part_path));
    }
    let orphans = orphaned_parts(package, &removed, &cloned_dependencies);
    for orphan in &orphans {
        removed_paths.insert(orphan.clone());
        removed_paths.insert(slide_relationships_path(orphan));
    }

    if structural {
        patch_structure(
            package,
            &final_order,
            &minted,
            &removed,
            &orphans,
            &mut replacements,
            &mut budget,
        )?;
    }
    if deck.size.is_some() || deck.sections.is_some() {
        patch_presentation_properties(
            package,
            deck,
            &final_order,
            &minted,
            &mut replacements,
            &mut budget,
        )?;
    }
    if !deck.parents.is_empty() {
        let mut sink = PartSink {
            package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_parent_parts(package, &deck.parents, &slide_paths, &mut sink, &mut budget)?;
    }
    if let Some(comments) = &deck.comments {
        patch_comment_parts(
            package,
            comments,
            &deck.slides,
            &MintedSlides {
                slides: &minted,
                by_slide_index: &minted_by_slide,
            },
            &mut replacements,
            &mut new_parts,
            &mut removed_paths,
            &mut budget,
        )?;
    }
    if let Some(notes) = &deck.notes {
        patch_notes_parts(
            package,
            notes,
            &MintedSlides {
                slides: &minted,
                by_slide_index: &minted_by_slide,
            },
            &mut replacements,
            &mut new_parts,
            &mut removed_paths,
            &mut budget,
        )?;
    }
    {
        let mut sink = PartSink {
            package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        for slide in &deck.slides {
            if let SlideWrite::Patch {
                part_path,
                layout_part_path: Some(_),
                ..
            } = slide
            {
                let path = slide_relationships_path(part_path);
                if let (Some(source), Some(current)) =
                    (package.part_bytes(&path), sink.current(&path))
                {
                    let before = parse_xml(source, &path, &mut budget)?;
                    let after = parse_xml(&current, &path, &mut budget)?;
                    if after.children.len() >= before.children.len() {
                        let mut retained = after.clone();
                        retained.children.truncate(before.children.len());
                        if let Some(bytes) =
                            crate::attribute_patch::patch_attributes(source, &before, &retained)
                                .and_then(|bytes| {
                                    append_relationships(
                                        bytes,
                                        &after.children[before.children.len()..],
                                    )
                                })
                        {
                            sink.store(&path, bytes);
                        }
                    }
                }
            }
        }
    }
    if !deck.themes.is_empty() {
        let mut sink = PartSink {
            package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        for theme in &deck.themes {
            let Some(bytes) = sink.current(&theme.part_path) else {
                continue;
            };
            let mut root = parse_xml(&bytes, &theme.part_path, &mut budget)?;
            crate::theme::patch_theme(&mut root, theme);
            sink.store(&theme.part_path, serialize_xml(&root));
        }
    }
    if !deck.charts.is_empty() {
        let mut sink = PartSink {
            package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        for chart in &deck.charts {
            if removed_paths.contains(&chart.part_path) {
                continue;
            }
            let writes = crate::chart_data::chart_writes(
                package,
                &|path| sink.current(path),
                &chart.part_path,
                &chart.table,
            )?;
            for (path, bytes) in writes {
                sink.store(&path, bytes);
            }
        }
    }
    keep_referenced_media(&replacements, &new_parts, &mut removed_paths, &mut budget)?;
    prune_unused_media(
        package,
        &mut replacements,
        &mut new_parts,
        &mut removed_paths,
        &mut budget,
    )?;
    let mut parts = Vec::with_capacity(package.parts.len() + new_parts.len());
    for part in &package.parts {
        if removed_paths.contains(&part.path) {
            continue;
        }
        match replacements.remove(&part.path) {
            Some(bytes) => parts.push((part.path.clone(), bytes)),
            None => parts.push((part.path.clone(), part.bytes.clone())),
        }
    }
    parts.extend(new_parts);
    ooxml_opc::rezip_parts_preserving(&parts, package.source_container.as_bytes())
        .map_err(PptxError::Container)
}

/// The part a relationship part belongs to: `dir/_rels/name.rels` to `dir/name`.
fn relationships_source(path: &str) -> Option<String> {
    let (directory, name) = path.rsplit_once("_rels/")?;
    Some(format!("{directory}{}", name.strip_suffix(".rels")?))
}

fn attribute_values(element: &XmlElement, values: &mut HashSet<String>) {
    values.extend(element.attributes.values().cloned());
    for child in &element.children {
        if let XmlNode::Element(child) = child {
            attribute_values(child, values);
        }
    }
}

/// Keeps the source media a relationship this save wrote still names, such as an image a new
/// picture reuses, among the parts that only removed slides reached.
fn keep_referenced_media(
    replacements: &HashMap<String, Vec<u8>>,
    new_parts: &[(String, Vec<u8>)],
    removed_paths: &mut HashSet<String>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    if !removed_paths
        .iter()
        .any(|path| path.starts_with("ppt/media/"))
    {
        return Ok(());
    }
    for (path, bytes) in replacements
        .iter()
        .chain(new_parts.iter().map(|(path, bytes)| (path, bytes)))
    {
        let Some(source) = relationships_source(path) else {
            continue;
        };
        if removed_paths.contains(path) {
            continue;
        }
        let root = parse_xml(bytes, path, budget)?;
        for element in root.children.iter().filter_map(|child| match child {
            XmlNode::Element(element) => Some(element),
            _ => None,
        }) {
            if element.attribute("Type") == Some(IMAGE_RELATIONSHIP_TYPE)
                && element.attribute("TargetMode") != Some("External")
                && let Some(target) = element.attribute("Target")
                && let Ok(resolved) = crate::relationships::resolve_target(&source, target)
            {
                removed_paths.remove(&resolved);
            }
        }
    }
    Ok(())
}

/// Drops the image relationships of slides this save rewrote that their XML no longer names,
/// and the media parts no relationship left in the package reaches.
fn prune_unused_media(
    package: &PptxPackage,
    replacements: &mut HashMap<String, Vec<u8>>,
    new_parts: &mut Vec<(String, Vec<u8>)>,
    removed_paths: &mut HashSet<String>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let is_slide = |path: &str| {
        path.strip_prefix("ppt/slides/")
            .is_some_and(|name| !name.contains('/') && name.ends_with(".xml"))
    };
    let mut slides: Vec<String> = replacements
        .keys()
        .chain(new_parts.iter().map(|(path, _)| path))
        .filter(|path| is_slide(path) && !removed_paths.contains(*path))
        .cloned()
        .collect();
    slides.sort();
    let mut sink = PartSink {
        package,
        replacements,
        new_parts,
    };
    let mut candidates = HashSet::new();
    for slide in slides {
        let relationships_path = slide_relationships_path(&slide);
        let (Some(xml), Some(relationships)) =
            (sink.current(&slide), sink.current(&relationships_path))
        else {
            continue;
        };
        let mut used = HashSet::new();
        attribute_values(&parse_xml(&xml, &slide, budget)?, &mut used);
        let mut root = parse_xml(&relationships, &relationships_path, budget)?;
        let before = root.children.len();
        root.children.retain(|child| {
            let XmlNode::Element(element) = child else {
                return true;
            };
            let unused = element.local_name() == "Relationship"
                && element.attribute("Type") == Some(IMAGE_RELATIONSHIP_TYPE)
                && element.attribute("TargetMode") != Some("External")
                && element.attribute("Id").is_some_and(|id| !used.contains(id));
            if unused
                && let Some(target) = element.attribute("Target")
                && let Ok(resolved) = crate::relationships::resolve_target(&slide, target)
            {
                candidates.insert(resolved);
            }
            !unused
        });
        if root.children.len() != before {
            sink.store(&relationships_path, serialize_xml(&root));
        }
    }
    if candidates.is_empty() {
        return Ok(());
    }
    let mut relationship_parts: Vec<String> = package
        .parts
        .iter()
        .map(|part| part.path.clone())
        .chain(sink.new_parts.iter().map(|(path, _)| path.clone()))
        .filter(|path| path.ends_with(".rels") && !removed_paths.contains(path))
        .collect();
    relationship_parts.sort();
    relationship_parts.dedup();
    for path in relationship_parts {
        let (Some(source), Some(bytes)) = (relationships_source(&path), sink.current(&path)) else {
            continue;
        };
        let root = parse_xml(&bytes, &path, budget)?;
        for element in root.children_named("Relationship") {
            if element.attribute("TargetMode") == Some("External") {
                continue;
            }
            if let Some(target) = element.attribute("Target")
                && let Ok(resolved) = crate::relationships::resolve_target(&source, target)
            {
                candidates.remove(&resolved);
            }
        }
        if candidates.is_empty() {
            return Ok(());
        }
    }
    let content_types_path = "[Content_Types].xml";
    if let Some(bytes) = sink.current(content_types_path) {
        let mut root = parse_xml(&bytes, content_types_path, budget)?;
        let before = root.children.len();
        root.children.retain(|child| match child {
            XmlNode::Element(element) if element.local_name() == "Override" => element
                .attribute("PartName")
                .and_then(|name| name.strip_prefix('/'))
                .is_none_or(|name| !candidates.contains(name)),
            _ => true,
        });
        if root.children.len() != before {
            sink.store(content_types_path, serialize_xml(&root));
        }
    }
    for media in candidates {
        sink.forget(&media);
        removed_paths.insert(media);
    }
    Ok(())
}

struct MintedSlide {
    part_path: String,
    relationship_id: String,
    slide_id: u32,
}

enum FinalSlide<'a> {
    Existing(&'a SlideReference),
    Added(usize),
}

fn write_error(part: &str, message: impl Into<String>) -> PptxError {
    PptxError::Write {
        part: part.to_owned(),
        message: message.into(),
    }
}

fn next_slide_number(package: &PptxPackage) -> usize {
    let paths: HashSet<&str> = package
        .parts
        .iter()
        .map(|part| part.path.as_str())
        .collect();
    let mut number = package
        .parts
        .iter()
        .filter_map(|part| {
            part.path
                .strip_prefix("ppt/slides/slide")?
                .strip_suffix(".xml")?
                .parse::<usize>()
                .ok()
        })
        .max()
        .unwrap_or(0)
        + 1;
    while paths.contains(format!("ppt/slides/slide{number}.xml").as_str())
        || paths.contains(format!("ppt/slides/_rels/slide{number}.xml.rels").as_str())
    {
        number += 1;
    }
    number
}

fn next_slide_id(package: &PptxPackage) -> Result<u32, PptxError> {
    let next = package
        .presentation
        .slides
        .iter()
        .map(|reference| reference.id)
        .max()
        .unwrap_or(0)
        .max(MIN_SLIDE_ID - 1)
        .checked_add(1)
        .filter(|id| *id <= MAX_SLIDE_ID);
    next.ok_or_else(|| {
        write_error(
            &package.presentation.part_path,
            "the slide id space is exhausted",
        )
    })
}

fn next_relationship_number(package: &PptxPackage) -> usize {
    package
        .relationships
        .get(&package.presentation.part_path)
        .into_iter()
        .flatten()
        .filter_map(|relationship| relationship.id.strip_prefix("rId")?.parse::<usize>().ok())
        .max()
        .unwrap_or(0)
        + 1
}

fn slide_relationships_path(part_path: &str) -> String {
    match part_path.rsplit_once('/') {
        Some((directory, name)) => format!("{directory}/_rels/{name}.rels"),
        None => format!("_rels/{part_path}.rels"),
    }
}

/// Parts that were reachable from the package root only through the removed
/// slides (notes slides, media used nowhere else, ...), transitively.
fn orphaned_parts(
    package: &PptxPackage,
    removed: &[&SlideReference],
    cloned_dependencies: &[String],
) -> Vec<String> {
    if removed.is_empty() {
        return Vec::new();
    }
    let excluded: HashSet<&str> = removed
        .iter()
        .map(|reference| reference.part_path.as_str())
        .collect();
    let before = reachable_parts(package, &HashSet::new(), &[]);
    let after = reachable_parts(package, &excluded, cloned_dependencies);
    before
        .into_iter()
        .filter(|part| !after.contains(part) && !excluded.contains(part.as_str()))
        .collect()
}

fn reachable_parts(
    package: &PptxPackage,
    excluded: &HashSet<&str>,
    roots: &[String],
) -> HashSet<String> {
    let mut reachable: HashSet<String> = roots
        .iter()
        .filter(|part| !excluded.contains(part.as_str()))
        .cloned()
        .collect();
    let mut queue: Vec<String> = reachable.iter().cloned().collect();
    queue.push(String::new());
    while let Some(source) = queue.pop() {
        for relationship in package.relationships.get(&source).into_iter().flatten() {
            let Some(target) = &relationship.resolved_target else {
                continue;
            };
            if excluded.contains(target.as_str()) {
                continue;
            }
            if reachable.insert(target.clone()) {
                queue.push(target.clone());
            }
        }
    }
    reachable
}

fn relative_target(from_part: &str, to_part: &str) -> String {
    let from: Vec<&str> = from_part.split('/').collect();
    let to: Vec<&str> = to_part.split('/').collect();
    let from_directory = &from[..from.len().saturating_sub(1)];
    let to_directory = &to[..to.len().saturating_sub(1)];
    let shared = from_directory
        .iter()
        .zip(to_directory)
        .take_while(|(a, b)| a == b)
        .count();
    let mut segments: Vec<String> = vec!["..".to_owned(); from_directory.len() - shared];
    segments.extend(to[shared..].iter().map(|segment| (*segment).to_owned()));
    segments.join("/")
}

// --- structural parts -------------------------------------------------------

fn patch_structure(
    package: &PptxPackage,
    final_order: &[FinalSlide<'_>],
    minted: &[MintedSlide],
    removed: &[&SlideReference],
    orphans: &[String],
    replacements: &mut HashMap<String, Vec<u8>>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let presentation_path = package.presentation.part_path.as_str();
    let bytes = package
        .part_bytes(presentation_path)
        .ok_or_else(|| PptxError::MissingPart(presentation_path.to_owned()))?;
    let mut root = parse_xml(bytes, presentation_path, budget)?;
    patch_slide_id_list(&mut root, final_order, minted, presentation_path)?;
    prune_slide_references(&mut root, removed);
    replacements.insert(presentation_path.to_owned(), serialize_xml(&root));

    let relationships_path = slide_relationships_path(presentation_path);
    let bytes = package
        .part_bytes(&relationships_path)
        .ok_or_else(|| PptxError::MissingPart(relationships_path.clone()))?;
    let mut root = parse_xml(bytes, &relationships_path, budget)?;
    let removed_ids: HashSet<&str> = removed
        .iter()
        .map(|reference| reference.relationship_id.as_str())
        .collect();
    root.children.retain(|child| match child {
        XmlNode::Element(element) if element.local_name() == "Relationship" => element
            .attribute("Id")
            .is_none_or(|id| !removed_ids.contains(id)),
        _ => true,
    });
    for slide in minted {
        root.children.push(XmlNode::Element(
            XmlElement::new("Relationship")
                .with_attribute("Id", slide.relationship_id.clone())
                .with_attribute("Type", SLIDE_RELATIONSHIP_TYPE)
                .with_attribute(
                    "Target",
                    relative_target(presentation_path, &slide.part_path),
                ),
        ));
    }
    replacements.insert(relationships_path, serialize_xml(&root));

    let content_types_path = "[Content_Types].xml";
    let bytes = match replacements.get(content_types_path) {
        Some(bytes) => bytes.clone(),
        None => package
            .part_bytes(content_types_path)
            .ok_or_else(|| PptxError::MissingPart(content_types_path.to_owned()))?
            .to_vec(),
    };
    let mut root = parse_xml(&bytes, content_types_path, budget)?;
    let removed_names: HashSet<String> = removed
        .iter()
        .map(|reference| format!("/{}", reference.part_path))
        .chain(orphans.iter().map(|orphan| format!("/{orphan}")))
        .collect();
    root.children.retain(|child| match child {
        XmlNode::Element(element) if element.local_name() == "Override" => element
            .attribute("PartName")
            .is_none_or(|name| !removed_names.contains(name)),
        _ => true,
    });
    for slide in minted {
        root.children.push(XmlNode::Element(
            XmlElement::new("Override")
                .with_attribute("PartName", format!("/{}", slide.part_path))
                .with_attribute("ContentType", SLIDE_CONTENT_TYPE),
        ));
    }
    replacements.insert(content_types_path.to_owned(), serialize_xml(&root));
    Ok(())
}

const PACKAGE_RELATIONSHIPS_NS: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships";

struct MintedSlides<'a> {
    slides: &'a [MintedSlide],
    by_slide_index: &'a HashMap<usize, usize>,
}

impl MintedSlides<'_> {
    fn get(&self, slide_index: usize) -> Option<&MintedSlide> {
        self.by_slide_index
            .get(&slide_index)
            .and_then(|at| self.slides.get(*at))
    }
}

#[allow(clippy::too_many_arguments)]
fn patch_comment_parts(
    package: &PptxPackage,
    write: &CommentsWrite,
    slides: &[SlideWrite],
    minted: &MintedSlides<'_>,
    replacements: &mut HashMap<String, Vec<u8>>,
    new_parts: &mut Vec<(String, Vec<u8>)>,
    removed_paths: &mut HashSet<String>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let mut taken: HashSet<String> = package
        .parts
        .iter()
        .map(|part| part.path.clone())
        .chain(
            package
                .relationships
                .values()
                .flatten()
                .filter(|relationship| relationship.is_type(write.comments_relationship_type()))
                .filter_map(|relationship| relationship.resolved_target.clone()),
        )
        .collect();

    let mut sink = PartSink {
        package,
        replacements,
        new_parts,
    };
    for (slide, comments) in &write.per_slide {
        let (slide_part_path, slide_id) = match slide {
            CommentSlide::Existing(part_path) => {
                let reference = package
                    .presentation
                    .slides
                    .iter()
                    .find(|reference| &reference.part_path == part_path)
                    .ok_or_else(|| write_error(part_path, "not a slide of this deck"))?;
                (part_path.clone(), reference.id)
            }
            CommentSlide::Added(index) => {
                let Some(slide) = minted.get(*index) else {
                    continue;
                };
                (slide.part_path.clone(), slide.slide_id)
            }
        };
        let relationships_path = slide_relationships_path(&slide_part_path);
        let existing = existing_comment_part(package, &slide_part_path, write);

        if comments.is_empty() {
            if let Some(part_path) = existing {
                removed_paths.insert(part_path.clone());
                sink.forget(&part_path);
                remove_content_type_override(&mut sink, &part_path, budget)?;
                remove_relationship(
                    &mut sink,
                    &relationships_path,
                    write.comments_relationship_type(),
                    budget,
                )?;
            }
            continue;
        }

        let is_existing = existing.is_some();
        let part_path = match existing {
            Some(part_path) => part_path,
            None => mint_comment_part_path(write, &slide_part_path, &mut taken),
        };
        removed_paths.remove(&part_path);
        let template = comments
            .iter()
            .filter_map(|comment| comment.source.as_ref())
            .find_map(|(slide, _)| {
                let path = existing_comment_part(package, slide, write)?;
                package.part_bytes(&path)
            });
        let shapes = match (write.flavor, sink.current(&slide_part_path)) {
            (CommentFlavor::Modern, Some(slide_bytes)) => {
                let elements = match slide {
                    CommentSlide::Added(index)
                        if matches!(slides.get(*index), Some(SlideWrite::Add { .. })) =>
                    {
                        ShapeElements::WithConnectors
                    }
                    _ => package.shape_elements,
                };
                comment_shapes(&slide_bytes, &slide_part_path, comments, elements, budget)?
            }
            _ => crate::comments::SlideShapes::default(),
        };
        let bytes = match (sink.current(&part_path), template) {
            (Some(bytes), _) => crate::comment_patch::patch_comments_xml(
                &bytes, &part_path, write, comments, slide_id, false, &shapes, budget,
            )?,
            (None, Some(bytes)) => crate::comment_patch::patch_comments_xml(
                bytes, &part_path, write, comments, slide_id, true, &shapes, budget,
            )?,
            (None, None) => comments_xml(write, comments, slide_id, &shapes),
        };
        sink.store(&part_path, bytes);
        if !is_existing {
            set_content_type_override(
                &mut sink,
                &part_path,
                write.comments_content_type(),
                budget,
            )?;
            set_relationship(
                &mut sink,
                &relationships_path,
                write.comments_relationship_type(),
                &relative_target(&slide_part_path, &part_path),
                budget,
            )?;
        }
    }

    let presentation_relationships = slide_relationships_path(&package.presentation.part_path);
    let authors_path = existing_authors_part(package, write)
        .unwrap_or_else(|| write.authors_part_path().to_owned());
    if write.authors.is_empty() {
        removed_paths.insert(authors_path.clone());
        sink.forget(&authors_path);
        remove_content_type_override(&mut sink, &authors_path, budget)?;
        remove_relationship(
            &mut sink,
            &presentation_relationships,
            write.authors_relationship_type(),
            budget,
        )?;
    } else {
        removed_paths.remove(&authors_path);
        let existing = sink.current(&authors_path);
        let bytes = match &existing {
            Some(bytes) => {
                crate::comment_patch::patch_authors_xml(bytes, &authors_path, write, budget)?
            }
            None => authors_xml(write),
        };
        sink.store(&authors_path, bytes);
        if existing.is_none() {
            set_content_type_override(
                &mut sink,
                &authors_path,
                write.authors_content_type(),
                budget,
            )?;
            set_relationship(
                &mut sink,
                &presentation_relationships,
                write.authors_relationship_type(),
                &relative_target(&package.presentation.part_path, &authors_path),
                budget,
            )?;
        }
    }

    if package.comment_flavor != Some(write.flavor) {
        drop_other_flavor(package, write, &mut sink, removed_paths, budget)?;
    }
    Ok(())
}

fn clone_notes_part(
    sink: &mut PartSink<'_>,
    source_slide: &str,
    copy_slide: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<Vec<String>, PptxError> {
    let Some(source_notes) = existing_notes_part(sink.package, source_slide) else {
        return Ok(Vec::new());
    };
    let mut taken = sink
        .package
        .parts
        .iter()
        .map(|part| part.path.clone())
        .chain(sink.new_parts.iter().map(|(path, _)| path.clone()))
        .chain(
            sink.package
                .relationships
                .values()
                .flatten()
                .filter_map(|relationship| relationship.resolved_target.clone()),
        )
        .collect();
    let copy_notes = mint_notes_part_path(copy_slide, &mut taken);
    let bytes = sink
        .package
        .part_bytes(&source_notes)
        .ok_or_else(|| PptxError::MissingPart(source_notes.clone()))?
        .to_vec();
    sink.store(&copy_notes, bytes);
    set_content_type_override(sink, &copy_notes, crate::notes::CT_NOTES_SLIDE, budget)?;
    set_relationship(
        sink,
        &slide_relationships_path(copy_slide),
        NOTES_SLIDE_RELATIONSHIP_TYPE,
        &relative_target(copy_slide, &copy_notes),
        budget,
    )?;
    let source_rels = slide_relationships_path(&source_notes);
    let copy_rels = slide_relationships_path(&copy_notes);
    let mut dependencies = Vec::new();
    if let Some(bytes) = sink.package.part_bytes(&source_rels) {
        let mut root = parse_xml(bytes, &source_rels, budget)?;
        root.children.retain(|child| match child {
            XmlNode::Element(element) => element
                .attribute("Type")
                .is_none_or(|kind| !kind.ends_with("/comments") && !kind.ends_with("/comment")),
            _ => true,
        });
        for child in &mut root.children {
            let XmlNode::Element(element) = child else {
                continue;
            };
            if element.local_name() != "Relationship"
                || element.attribute("TargetMode") == Some("External")
            {
                continue;
            }
            let target = if element
                .attribute("Type")
                .is_some_and(|kind| kind.ends_with("/slide"))
            {
                copy_slide.to_owned()
            } else if let Some(target) = element.attribute("Target") {
                let target = crate::relationships::resolve_target(&source_notes, target)?;
                dependencies.push(target.clone());
                target
            } else {
                continue;
            };
            element.set_attribute("Target", relative_target(&copy_notes, &target));
        }
        sink.store(&copy_rels, serialize_xml(&root));
    }
    set_relationship(
        sink,
        &copy_rels,
        SLIDE_RELATIONSHIP_TYPE,
        &relative_target(&copy_notes, copy_slide),
        budget,
    )?;
    Ok(dependencies)
}

fn patch_notes_parts(
    package: &PptxPackage,
    write: &NotesWrite,
    minted: &MintedSlides<'_>,
    replacements: &mut HashMap<String, Vec<u8>>,
    new_parts: &mut Vec<(String, Vec<u8>)>,
    removed_paths: &mut HashSet<String>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let mut taken: HashSet<String> = package
        .parts
        .iter()
        .map(|part| part.path.clone())
        .chain(new_parts.iter().map(|(path, _)| path.clone()))
        .chain(
            package
                .relationships
                .values()
                .flatten()
                .filter(|relationship| relationship.is_type(NOTES_SLIDE_RELATIONSHIP_TYPE))
                .filter_map(|relationship| relationship.resolved_target.clone()),
        )
        .collect();

    let mut sink = PartSink {
        package,
        replacements,
        new_parts,
    };
    for (slide, text) in &write.per_slide {
        let slide_part_path = match slide {
            CommentSlide::Existing(part_path) => part_path.clone(),
            CommentSlide::Added(index) => {
                let Some(slide) = minted.get(*index) else {
                    continue;
                };
                slide.part_path.clone()
            }
        };
        let relationships_path = slide_relationships_path(&slide_part_path);
        let existing = sink
            .current(&relationships_path)
            .map(|bytes| {
                crate::relationships::parse_relationships(
                    &bytes,
                    &relationships_path,
                    &slide_part_path,
                    budget,
                )
            })
            .transpose()?
            .and_then(|relationships| crate::notes::slide_notes_part(&relationships));

        if text.is_empty() && existing.is_none() {
            continue;
        }

        let is_existing = existing.is_some();
        let part_path = match existing {
            Some(part_path) => part_path,
            None => mint_notes_part_path(&slide_part_path, &mut taken),
        };
        removed_paths.remove(&part_path);
        let bytes = match sink.current(&part_path) {
            Some(bytes) => crate::notes::patch_notes_xml(&bytes, &part_path, text, budget)?,
            None => crate::notes::notes_slide_xml(text),
        };
        sink.store(&part_path, bytes);
        if !is_existing {
            set_content_type_override(&mut sink, &part_path, crate::notes::CT_NOTES_SLIDE, budget)?;
            set_relationship(
                &mut sink,
                &relationships_path,
                NOTES_SLIDE_RELATIONSHIP_TYPE,
                &relative_target(&slide_part_path, &part_path),
                budget,
            )?;
            let notes_relationships = slide_relationships_path(&part_path);
            set_relationship(
                &mut sink,
                &notes_relationships,
                SLIDE_RELATIONSHIP_TYPE,
                &relative_target(&part_path, &slide_part_path),
                budget,
            )?;
            if let Some(master) = package
                .relationships
                .get(&package.presentation.part_path)
                .into_iter()
                .flatten()
                .find(|relationship| relationship.has_type("/notesMaster"))
                .and_then(|relationship| relationship.resolved_target.as_deref())
            {
                set_relationship(
                    &mut sink,
                    &notes_relationships,
                    &format!("{OFFICE_RELATIONSHIPS_NS}/notesMaster"),
                    &relative_target(&part_path, master),
                    budget,
                )?;
            }
        }
    }
    Ok(())
}

fn existing_notes_part(package: &PptxPackage, slide_part_path: &str) -> Option<String> {
    package
        .relationships
        .get(slide_part_path)?
        .iter()
        .find(|relationship| relationship.is_type(NOTES_SLIDE_RELATIONSHIP_TYPE))
        .and_then(|relationship| relationship.resolved_target.clone())
}

fn mint_notes_part_path(slide_part_path: &str, taken: &mut HashSet<String>) -> String {
    let preferred = slide_number(slide_part_path);
    let mut number = preferred;
    loop {
        let candidate = format!("ppt/notesSlides/notesSlide{number}.xml");
        if taken.insert(candidate.clone()) {
            return candidate;
        }
        number += 1;
    }
}

fn mint_comment_part_path(
    write: &CommentsWrite,
    slide_part_path: &str,
    taken: &mut HashSet<String>,
) -> String {
    let preferred = slide_number(slide_part_path);
    let mut number = preferred;
    loop {
        let candidate = write.comments_part_path(number);
        if taken.insert(candidate.clone()) {
            return candidate;
        }
        number += 1;
    }
}

fn drop_other_flavor(
    package: &PptxPackage,
    write: &CommentsWrite,
    sink: &mut PartSink<'_>,
    removed_paths: &mut HashSet<String>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let other = CommentsWrite {
        flavor: match write.flavor {
            CommentFlavor::Legacy => CommentFlavor::Modern,
            CommentFlavor::Modern => CommentFlavor::Legacy,
        },
        authors: Vec::new(),
        per_slide: Vec::new(),
    };
    for reference in &package.presentation.slides {
        let Some(part_path) = existing_comment_part(package, &reference.part_path, &other) else {
            continue;
        };
        removed_paths.insert(part_path.clone());
        sink.forget(&part_path);
        remove_content_type_override(sink, &part_path, budget)?;
        remove_relationship(
            sink,
            &slide_relationships_path(&reference.part_path),
            other.comments_relationship_type(),
            budget,
        )?;
    }
    let authors_path = existing_authors_part(package, &other)
        .unwrap_or_else(|| other.authors_part_path().to_owned());
    if package.part_bytes(&authors_path).is_some() {
        removed_paths.insert(authors_path.clone());
        sink.forget(&authors_path);
        remove_content_type_override(sink, &authors_path, budget)?;
        remove_relationship(
            sink,
            &slide_relationships_path(&package.presentation.part_path),
            other.authors_relationship_type(),
            budget,
        )?;
    }
    Ok(())
}

fn existing_authors_part(package: &PptxPackage, write: &CommentsWrite) -> Option<String> {
    package
        .relationships
        .get(&package.presentation.part_path)?
        .iter()
        .find(|relationship| relationship.is_type(write.authors_relationship_type()))
        .and_then(|relationship| relationship.resolved_target.clone())
}

fn existing_comment_part(
    package: &PptxPackage,
    slide_part_path: &str,
    write: &CommentsWrite,
) -> Option<String> {
    package
        .relationships
        .get(slide_part_path)?
        .iter()
        .find(|relationship| relationship.is_type(write.comments_relationship_type()))
        .and_then(|relationship| relationship.resolved_target.clone())
}

fn slide_number(slide_part_path: &str) -> usize {
    slide_part_path
        .rsplit_once("/slide")
        .and_then(|(_, tail)| tail.strip_suffix(".xml"))
        .and_then(|digits| digits.parse().ok())
        .unwrap_or(1)
}

struct PartSink<'a> {
    package: &'a PptxPackage,
    replacements: &'a mut HashMap<String, Vec<u8>>,
    new_parts: &'a mut Vec<(String, Vec<u8>)>,
}

impl PartSink<'_> {
    fn current(&self, path: &str) -> Option<Vec<u8>> {
        if let Some(bytes) = self.replacements.get(path) {
            return Some(bytes.clone());
        }
        if let Some((_, bytes)) = self.new_parts.iter().find(|(name, _)| name == path) {
            return Some(bytes.clone());
        }
        self.package.part_bytes(path).map(<[u8]>::to_vec)
    }

    fn store(&mut self, path: &str, bytes: Vec<u8>) {
        if self.package.part_bytes(path).is_some() {
            self.replacements.insert(path.to_owned(), bytes);
            return;
        }
        match self.new_parts.iter_mut().find(|(name, _)| name == path) {
            Some((_, existing)) => *existing = bytes,
            None => self.new_parts.push((path.to_owned(), bytes)),
        }
    }

    fn forget(&mut self, path: &str) {
        self.replacements.remove(path);
        self.new_parts.retain(|(name, _)| name != path);
    }
}

fn append_relationships(bytes: Vec<u8>, children: &[XmlNode]) -> Option<Vec<u8>> {
    if children.is_empty() {
        return Some(bytes);
    }
    let mut additions = Vec::new();
    for child in children {
        let XmlNode::Element(child) = child else {
            return None;
        };
        additions.extend(serialize_xml_fragment(child));
    }
    let bom = if bytes.starts_with(b"\xEF\xBB\xBF") {
        3
    } else {
        0
    };
    let mut reader = quick_xml::Reader::from_reader(&bytes[bom..]);
    let mut depth = 0;
    loop {
        let start = bom + reader.buffer_position() as usize;
        match reader.read_event().ok()? {
            quick_xml::events::Event::Start(_) => depth += 1,
            quick_xml::events::Event::End(_) => {
                depth -= 1;
                if depth == 0 {
                    let mut output = bytes[..start].to_vec();
                    output.extend(additions);
                    output.extend_from_slice(&bytes[start..]);
                    return Some(output);
                }
            }
            quick_xml::events::Event::Eof => return None,
            _ => {}
        }
    }
}

fn only_placeholder_edits(shapes: &[ShapeWrite]) -> bool {
    shapes.iter().all(|shape| match shape {
        ShapeWrite::Keep { .. } => true,
        ShapeWrite::Patch { patch, .. } => {
            patch.offset.is_none()
                && patch.extent.is_none()
                && patch.rotation_deg.is_none()
                && patch.flips.is_none()
                && patch.aspect_locked.is_none()
                && patch.inherited.is_none()
                && !patch.materializes
                && patch.fill.is_none()
                && patch.outline.is_none()
                && patch.adjust_values.is_none()
                && patch.table_structure.is_none()
                && patch.texts.is_empty()
                && only_placeholder_edits(&patch.children)
        }
        ShapeWrite::Add(_)
        | ShapeWrite::Group { .. }
        | ShapeWrite::Lift { .. }
        | ShapeWrite::Copy { .. } => false,
    })
}

fn has_placeholder_patch(shapes: &[ShapeWrite]) -> bool {
    shapes.iter().any(|shape| match shape {
        ShapeWrite::Patch { patch, .. } | ShapeWrite::Copy { patch, .. } => {
            patch.placeholder.is_some() || has_placeholder_patch(&patch.children)
        }
        ShapeWrite::Group { children, .. } => has_placeholder_patch(children),
        ShapeWrite::Lift { child, .. } => has_placeholder_patch(std::slice::from_ref(child)),
        ShapeWrite::Keep { .. } | ShapeWrite::Add(_) => false,
    })
}

fn is_slide_layout_relationship(element: &XmlElement) -> bool {
    element.local_name() == "Relationship"
        && matches!(
            element.attribute("Type"),
            Some(SLIDE_LAYOUT_RELATIONSHIP_TYPE | STRICT_SLIDE_LAYOUT_RELATIONSHIP_TYPE)
        )
}

fn patch_layout_relationship(
    sink: &mut PartSink<'_>,
    slide: &str,
    layout: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let path = slide_relationships_path(slide);
    let bytes = sink
        .current(&path)
        .ok_or_else(|| PptxError::InvalidSlideLayoutRelationships {
            part: slide.to_owned(),
            count: 0,
        })?;
    let mut root = parse_xml(&bytes, &path, budget)?;
    let before = root.clone();
    let count = root
        .child_elements()
        .filter(|element| is_slide_layout_relationship(element))
        .count();
    if count != 1 {
        return Err(PptxError::InvalidSlideLayoutRelationships {
            part: slide.to_owned(),
            count,
        });
    }
    for child in &mut root.children {
        if let XmlNode::Element(element) = child
            && is_slide_layout_relationship(element)
        {
            element.set_attribute("Target", relative_target(slide, layout));
        }
    }
    let output = crate::attribute_patch::patch_attributes(&bytes, &before, &root)
        .ok_or_else(|| write_error(&path, "could not patch slide layout relationship"))?;
    sink.store(&path, output);
    Ok(())
}

fn set_relationship(
    sink: &mut PartSink<'_>,
    relationships_path: &str,
    relationship_type: &str,
    target: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let mut root = match sink.current(relationships_path) {
        Some(bytes) => parse_xml(&bytes, relationships_path, budget)?,
        None => XmlElement::new("Relationships").with_attribute("xmlns", PACKAGE_RELATIONSHIPS_NS),
    };
    let existing = root.children.iter_mut().find_map(|child| match child {
        XmlNode::Element(element)
            if element.local_name() == "Relationship"
                && element.attribute("Type") == Some(relationship_type) =>
        {
            Some(element)
        }
        _ => None,
    });
    match existing {
        Some(element) => element.set_attribute("Target", target),
        None => {
            let id = format!("rId{}", max_relationship_id(&root) + 1);
            root.children.push(XmlNode::Element(
                XmlElement::new("Relationship")
                    .with_attribute("Id", id)
                    .with_attribute("Type", relationship_type)
                    .with_attribute("Target", target),
            ));
        }
    }
    sink.store(relationships_path, serialize_xml(&root));
    Ok(())
}

fn remove_relationship(
    sink: &mut PartSink<'_>,
    relationships_path: &str,
    relationship_type: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let Some(bytes) = sink.current(relationships_path) else {
        return Ok(());
    };
    let mut root = parse_xml(&bytes, relationships_path, budget)?;
    root.children.retain(|child| match child {
        XmlNode::Element(element) if element.local_name() == "Relationship" => {
            element.attribute("Type") != Some(relationship_type)
        }
        _ => true,
    });
    sink.store(relationships_path, serialize_xml(&root));
    Ok(())
}

fn max_relationship_id(root: &XmlElement) -> usize {
    root.children_named("Relationship")
        .filter_map(|element| element.attribute("Id"))
        .filter_map(|id| id.strip_prefix("rId"))
        .filter_map(|number| number.parse::<usize>().ok())
        .max()
        .unwrap_or(0)
}

fn set_content_type_override(
    sink: &mut PartSink<'_>,
    part_path: &str,
    content_type: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let path = "[Content_Types].xml";
    let bytes = sink
        .current(path)
        .ok_or_else(|| PptxError::MissingPart(path.to_owned()))?;
    let mut root = parse_xml(&bytes, path, budget)?;
    let prefix = root.name.rsplit_once(':').map_or("", |(prefix, _)| prefix);
    let override_name = qualified(prefix, "Override");
    let name = format!("/{part_path}");
    let existing = root.children.iter_mut().find_map(|child| match child {
        XmlNode::Element(element)
            if element.local_name() == "Override"
                && element.attribute("PartName") == Some(name.as_str()) =>
        {
            Some(element)
        }
        _ => None,
    });
    match existing {
        Some(element) => element.set_attribute("ContentType", content_type),
        None => root.children.push(XmlNode::Element(
            XmlElement::new(override_name)
                .with_attribute("PartName", name)
                .with_attribute("ContentType", content_type),
        )),
    }
    sink.store(path, serialize_xml(&root));
    Ok(())
}

fn remove_content_type_override(
    sink: &mut PartSink<'_>,
    part_path: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let path = "[Content_Types].xml";
    let Some(bytes) = sink.current(path) else {
        return Ok(());
    };
    let mut root = parse_xml(&bytes, path, budget)?;
    let name = format!("/{part_path}");
    root.children.retain(|child| match child {
        XmlNode::Element(element) if element.local_name() == "Override" => {
            element.attribute("PartName") != Some(name.as_str())
        }
        _ => true,
    });
    sink.store(path, serialize_xml(&root));
    Ok(())
}

/// Drops references to removed slides from custom shows (`r:id`) and
/// section lists (`p14:sldId` inside `extLst`).
fn prune_slide_references(root: &mut XmlElement, removed: &[&SlideReference]) {
    if removed.is_empty() {
        return;
    }
    let removed_relationship_ids: HashSet<&str> = removed
        .iter()
        .map(|reference| reference.relationship_id.as_str())
        .collect();
    let removed_slide_ids: HashSet<String> = removed
        .iter()
        .map(|reference| reference.id.to_string())
        .collect();
    for child in root.children.iter_mut() {
        let XmlNode::Element(element) = child else {
            continue;
        };
        match element.local_name() {
            "custShowLst" => remove_matching_descendants(element, &|candidate| {
                candidate.local_name() == "sld"
                    && candidate.attributes.iter().any(|(key, value)| {
                        key.ends_with(":id") && removed_relationship_ids.contains(value.as_str())
                    })
            }),
            "extLst" => remove_matching_descendants(element, &|candidate| {
                candidate.local_name() == "sldId"
                    && candidate
                        .attribute("id")
                        .is_some_and(|id| removed_slide_ids.contains(id))
            }),
            _ => {}
        }
    }
}

fn remove_matching_descendants(element: &mut XmlElement, matches: &dyn Fn(&XmlElement) -> bool) {
    element.children.retain(|child| match child {
        XmlNode::Element(candidate) => !matches(candidate),
        _ => true,
    });
    for child in element.children.iter_mut() {
        if let XmlNode::Element(child) = child {
            remove_matching_descendants(child, matches);
        }
    }
}

fn patch_slide_id_list(
    root: &mut XmlElement,
    final_order: &[FinalSlide<'_>],
    minted: &[MintedSlide],
    part: &str,
) -> Result<(), PptxError> {
    let presentation_prefix = resolve_prefix(root, PRESENTATIONML_NS, "p");
    let relationship_prefix = resolve_prefix(root, OFFICE_RELATIONSHIPS_NS, "r");
    let list_name = qualified(&presentation_prefix, "sldIdLst");
    if root.child_mut("sldIdLst").is_none() {
        let position = root
            .children
            .iter()
            .position(|child| {
                matches!(child, XmlNode::Element(element) if element.local_name() == "sldMasterIdLst")
            })
            .map(|index| index + 1)
            .unwrap_or(0);
        root.children.insert(
            position,
            XmlNode::Element(XmlElement::new(list_name.clone())),
        );
    }
    let relationship_attribute = qualified(&relationship_prefix, "id");
    let list = root
        .child_mut("sldIdLst")
        .ok_or_else(|| write_error(part, "missing slide id list"))?;
    let mut existing: HashMap<String, XmlElement> = HashMap::new();
    for child in std::mem::take(&mut list.children) {
        if let XmlNode::Element(element) = child
            && element.local_name() == "sldId"
        {
            let relationship_id = element.attribute(&relationship_attribute).or_else(|| {
                element
                    .attributes
                    .iter()
                    .find(|(key, _)| key.ends_with(":id"))
                    .map(|(_, value)| value.as_str())
            });
            if let Some(id) = relationship_id {
                existing.insert(id.to_owned(), element);
            }
        }
    }
    let entry_name = qualified(&presentation_prefix, "sldId");
    for slide in final_order {
        let element = match slide {
            FinalSlide::Existing(reference) => existing
                .remove(&reference.relationship_id)
                .unwrap_or_else(|| {
                    XmlElement::new(entry_name.clone())
                        .with_attribute("id", reference.id.to_string())
                        .with_attribute(
                            relationship_attribute.clone(),
                            reference.relationship_id.clone(),
                        )
                }),
            FinalSlide::Added(index) => {
                let slide = &minted[*index];
                XmlElement::new(entry_name.clone())
                    .with_attribute("id", slide.slide_id.to_string())
                    .with_attribute(
                        relationship_attribute.clone(),
                        slide.relationship_id.clone(),
                    )
            }
        };
        list.children.push(XmlNode::Element(element));
    }
    Ok(())
}

// --- namespace prefixes -----------------------------------------------------

fn find_prefix(root: &XmlElement, namespace: &str) -> Option<String> {
    root.attributes.iter().find_map(|(key, value)| {
        if value != namespace {
            return None;
        }
        if key == "xmlns" {
            Some(String::new())
        } else {
            key.strip_prefix("xmlns:").map(str::to_owned)
        }
    })
}

fn resolve_prefix(root: &mut XmlElement, namespace: &str, fallback: &str) -> String {
    if let Some(prefix) = find_prefix(root, namespace) {
        return prefix;
    }
    root.set_attribute(format!("xmlns:{fallback}"), namespace);
    fallback.to_owned()
}

fn qualified(prefix: &str, local: &str) -> String {
    if prefix.is_empty() {
        local.to_owned()
    } else {
        format!("{prefix}:{local}")
    }
}

struct Prefixes {
    drawing: String,
    presentation: String,
    relationship: String,
    /// The relationship id the part reaches each link target through.
    links: HashMap<LinkWrite, String>,
}

impl Prefixes {
    fn from_root(root: &mut XmlElement) -> Self {
        Self {
            drawing: resolve_prefix(root, DRAWINGML_NS, "a"),
            presentation: resolve_prefix(root, PRESENTATIONML_NS, "p"),
            relationship: resolve_prefix(root, OFFICE_RELATIONSHIPS_NS, "r"),
            links: HashMap::new(),
        }
    }

    fn drawing(&self, local: &str) -> String {
        qualified(&self.drawing, local)
    }

    fn presentation(&self, local: &str) -> String {
        qualified(&self.presentation, local)
    }

    fn relationship(&self, local: &str) -> String {
        qualified(&self.relationship, local)
    }
}

// --- slide patching ---------------------------------------------------------

/// The part path each slide of `deck` is written to, in deck order, minting
/// the paths of new slides as the writer does.
fn final_slide_paths(package: &PptxPackage, deck: &DeckWrite) -> Vec<String> {
    let mut number = next_slide_number(package);
    deck.slides
        .iter()
        .map(|slide| match slide {
            SlideWrite::Keep { part_path } | SlideWrite::Patch { part_path, .. } => {
                part_path.clone()
            }
            SlideWrite::Add { .. } | SlideWrite::Clone { .. } => {
                let path = format!("ppt/slides/slide{number}.xml");
                number += 1;
                path
            }
        })
        .collect()
}

fn paragraph_links(paragraphs: &[ParagraphWrite]) -> impl Iterator<Item = &LinkWrite> {
    paragraphs
        .iter()
        .flat_map(|paragraph| &paragraph.runs)
        .filter_map(|run| run.link.as_ref())
}

fn shape_add_links(shape: &ShapeAdd) -> impl Iterator<Item = &LinkWrite> {
    shape
        .paragraphs
        .iter()
        .flat_map(|paragraphs| paragraph_links(paragraphs))
}

fn shape_write_links<'a>(shapes: &'a [ShapeWrite], links: &mut Vec<&'a LinkWrite>) {
    for shape in shapes {
        match shape {
            ShapeWrite::Keep { .. } => {}
            ShapeWrite::Patch { patch, .. } | ShapeWrite::Copy { patch, .. } => {
                for text in &patch.texts {
                    links.extend(paragraph_links(&text.paragraphs));
                }
                shape_write_links(&patch.children, links);
            }
            ShapeWrite::Add(add) => links.extend(shape_add_links(add)),
            ShapeWrite::Group { children, .. } => shape_write_links(children, links),
            ShapeWrite::Lift { child, .. } => shape_write_links(std::slice::from_ref(child), links),
        }
    }
}

/// The relationship of `part` each link target goes through, reusing one the
/// part already has and adding the rest.
fn link_relationships<'a>(
    links: impl Iterator<Item = &'a LinkWrite>,
    part: &str,
    slide_paths: &[String],
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<HashMap<LinkWrite, String>, PptxError> {
    let mut ids = HashMap::new();
    let relationships_path = slide_relationships_path(part);
    for link in links {
        if ids.contains_key(link) {
            continue;
        }
        let (kind, target, external) = match link {
            LinkWrite::Url(href) => (HYPERLINK_RELATIONSHIP_TYPE, href.clone(), true),
            LinkWrite::Slide(index) => match slide_paths.get(*index) {
                Some(path) => (SLIDE_RELATIONSHIP_TYPE, relative_target(part, path), false),
                None => continue,
            },
            LinkWrite::Remove => continue,
        };
        let id = link_relationship(sink, &relationships_path, kind, &target, external, budget)?;
        ids.insert(link.clone(), id);
    }
    Ok(ids)
}

fn link_relationship(
    sink: &mut PartSink<'_>,
    relationships_path: &str,
    relationship_type: &str,
    target: &str,
    external: bool,
    budget: &mut ParseBudget<'_>,
) -> Result<String, PptxError> {
    if let Some(bytes) = sink.current(relationships_path) {
        let root = parse_xml(&bytes, relationships_path, budget)?;
        let existing = root
            .children_named("Relationship")
            .find(|element| {
                element.attribute("Type") == Some(relationship_type)
                    && element.attribute("Target") == Some(target)
                    && (element.attribute("TargetMode") == Some("External")) == external
            })
            .and_then(|element| element.attribute("Id"));
        if let Some(id) = existing {
            return Ok(id.to_owned());
        }
    }
    let id = add_relationship(sink, relationships_path, relationship_type, target, budget)?;
    if external {
        let bytes = sink.current(relationships_path).unwrap_or_default();
        let mut root = parse_xml(&bytes, relationships_path, budget)?;
        for child in &mut root.children {
            if let XmlNode::Element(element) = child
                && element.attribute("Id") == Some(id.as_str())
            {
                element.set_attribute("TargetMode", "External");
            }
        }
        sink.store(relationships_path, serialize_xml(&root));
    }
    Ok(id)
}

/// Resolves source ordinals with the original parser filter.
#[cfg(test)]
#[allow(clippy::too_many_arguments)]
fn patch_slide(
    root: &mut XmlElement,
    shapes: &[ShapeWrite],
    background: Option<&BackgroundWrite>,
    theme: Option<&Theme>,
    part: &str,
    elements: ShapeElements,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    patch_linked_slide(
        root,
        shapes,
        background,
        theme,
        part,
        elements,
        &[],
        sink,
        budget,
    )
}

#[allow(clippy::too_many_arguments)]
fn patch_linked_slide(
    root: &mut XmlElement,
    shapes: &[ShapeWrite],
    background: Option<&BackgroundWrite>,
    theme: Option<&Theme>,
    part: &str,
    elements: ShapeElements,
    slide_paths: &[String],
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let mut prefixes = Prefixes::from_root(root);
    let mut links = Vec::new();
    shape_write_links(shapes, &mut links);
    let writes_links = !links.is_empty();
    prefixes.links = link_relationships(links.into_iter(), part, slide_paths, sink, budget)?;
    if let Some(background) = background {
        let element = background_write_element(background, &prefixes, part, sink, budget)?;
        let common = root
            .child_mut("cSld")
            .ok_or_else(|| write_error(part, "slide has no common slide data"))?;
        patch_background(common, element);
    }
    let mut next_shape_id = max_shape_id(root).checked_add(1);
    let tree = root
        .child_mut("cSld")
        .and_then(|common| common.child_mut("spTree"))
        .ok_or_else(|| write_error(part, "slide has no shape tree"))?;
    patch_shape_children(
        tree,
        shapes,
        &mut next_shape_id,
        theme,
        &prefixes,
        part,
        elements,
        sink,
        budget,
    )?;
    drop_dangling_connections(tree);
    if writes_links {
        drop_unused_link_relationships(root, &prefixes, part, sink, budget)?;
    }
    Ok(())
}

/// Inserts, replaces or removes the slide's `p:bg` declaration.
fn patch_background(common: &mut XmlElement, element: Option<XmlElement>) {
    common.children.retain(|child| match child {
        XmlNode::Element(element) => element.local_name() != "bg",
        _ => true,
    });
    if let Some(element) = element {
        common.children.insert(0, XmlNode::Element(element));
    }
}

/// The `p:bg` a background write declares, minting a picture's media part; `None` clears it.
fn background_write_element(
    background: &BackgroundWrite,
    prefixes: &Prefixes,
    part: &str,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<Option<XmlElement>, PptxError> {
    Ok(match background {
        BackgroundWrite::Set(fill) => Some(background_element(fill, prefixes, part)?),
        BackgroundWrite::Picture(picture) => {
            let relationship_id = add_picture_media(picture, part, sink, budget)?;
            let mut fill = XmlElement::new(prefixes.drawing("blipFill"))
                .with_attribute("dpi", "0")
                .with_attribute("rotWithShape", "1")
                .with_child(
                    XmlElement::new(prefixes.drawing("blip"))
                        .with_attribute(prefixes.relationship("embed"), relationship_id),
                )
                .with_child(XmlElement::new(prefixes.drawing("srcRect")));
            if !picture.crop.is_whole() {
                fill.children.pop();
                fill = fill.with_child(crop_element(&picture.crop, prefixes));
            }
            let fill = fill.with_child(
                XmlElement::new(prefixes.drawing("stretch"))
                    .with_child(XmlElement::new(prefixes.drawing("fillRect"))),
            );
            Some(
                XmlElement::new(prefixes.presentation("bg")).with_child(
                    XmlElement::new(prefixes.presentation("bgPr"))
                        .with_child(fill)
                        .with_child(XmlElement::new(prefixes.drawing("effectLst"))),
                ),
            )
        }
        BackgroundWrite::Clear => None,
    })
}

/// Writes a slide's transition and main sequence, effects finding their shapes in the tree as
/// it was written.
fn patch_motion(
    root: &mut XmlElement,
    transition: Option<&TransitionWrite>,
    timing: Option<&TimingWrite>,
    elements: ShapeElements,
) {
    if transition.is_none() && timing.is_none() {
        return;
    }
    let prefix = resolve_prefix(root, PRESENTATIONML_NS, "p");
    if let Some(transition) = transition {
        crate::timing::patch_transition(root, transition, &prefix);
    }
    let Some(timing) = timing else {
        return;
    };
    let tree = root
        .child("cSld")
        .and_then(|common| common.child("spTree"))
        .cloned();
    let live: BTreeSet<u32> = tree
        .as_ref()
        .map(|tree| {
            tree.descendants_named("cNvPr")
                .into_iter()
                .filter_map(|properties| properties.attribute("id")?.parse().ok())
                .collect()
        })
        .unwrap_or_default();
    let resolve = |path: &[usize]| {
        tree.as_ref()
            .and_then(|tree| written_shape_id(tree, path, elements))
    };
    if !timing.keep_main_sequence {
        crate::timing::patch_timing(root, timing, &prefix, &resolve, &live);
    }
    crate::media_timing::patch_media_timing(root, &timing.media, &prefix, &resolve);
}

/// The shape elements directly under `parent` as the model counts them, `mc:AlternateContent`
/// giving the shapes of the branch it reads.
fn written_shapes(parent: &XmlElement, elements: ShapeElements) -> Vec<&XmlElement> {
    let mut shapes = Vec::new();
    for child in parent.child_elements() {
        if elements.contains(child.local_name()) {
            shapes.push(child);
        } else if child.local_name() == "AlternateContent"
            && let Some(branch) = crate::xml::alternate_content_branch(child)
        {
            shapes.extend(written_shapes(branch, elements));
        }
    }
    shapes
}

/// `p:cNvPr/@id` of the shape at `path` in a written shape tree.
fn written_shape_id(parent: &XmlElement, path: &[usize], elements: ShapeElements) -> Option<u32> {
    written_shape(parent, path, elements)?
        .descendants_named("cNvPr")
        .first()?
        .attribute("id")?
        .parse()
        .ok()
}

/// The shape element at `path` in a written shape tree.
fn written_shape<'a>(
    parent: &'a XmlElement,
    path: &[usize],
    elements: ShapeElements,
) -> Option<&'a XmlElement> {
    let (first, rest) = path.split_first()?;
    let shape = *written_shapes(parent, elements).get(*first)?;
    if rest.is_empty() {
        return Some(shape);
    }
    (shape.local_name() == "grpSp")
        .then(|| written_shape(shape, rest, elements))
        .flatten()
}

/// The shapes of a written slide that its modern comments are anchored to, and every shape id
/// it holds.
fn comment_shapes(
    slide: &[u8],
    part: &str,
    comments: &[crate::comments::CommentWrite],
    elements: ShapeElements,
    budget: &mut ParseBudget<'_>,
) -> Result<crate::comments::SlideShapes, PptxError> {
    let root = parse_xml(slide, part, budget)?;
    let mut shapes = crate::comments::SlideShapes::default();
    let Some(tree) = root.child("cSld").and_then(|common| common.child("spTree")) else {
        return Ok(shapes);
    };
    shapes.ids = tree
        .descendants_named("cNvPr")
        .into_iter()
        .filter_map(|properties| properties.attribute("id")?.parse().ok())
        .collect();
    for comment in comments {
        let Some(anchor) = &comment.shape else {
            continue;
        };
        if let Some(resolved) =
            written_shape(tree, &anchor.path, elements).and_then(crate::comments::ResolvedShape::of)
        {
            shapes.anchors.insert(comment.id.clone(), resolved);
        }
    }
    Ok(shapes)
}

/// `p:sld/@show`: absent for a shown slide, `0` for a hidden one.
fn set_slide_hidden(root: &mut XmlElement, hidden: bool) {
    if hidden {
        root.set_attribute("show", "0");
    } else {
        root.attributes.remove("show");
    }
}

const PRESENTATION_2010_NS: &str = "http://schemas.microsoft.com/office/powerpoint/2010/main";

/// Writes `p:sldSz` and `p14:sectionLst` into the presentation part.
fn patch_presentation_properties(
    package: &PptxPackage,
    deck: &DeckWrite,
    final_order: &[FinalSlide<'_>],
    minted: &[MintedSlide],
    replacements: &mut HashMap<String, Vec<u8>>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let path = package.presentation.part_path.as_str();
    let bytes = match replacements.get(path) {
        Some(bytes) => bytes.clone(),
        None => package
            .part_bytes(path)
            .ok_or_else(|| PptxError::MissingPart(path.to_owned()))?
            .to_vec(),
    };
    let original = parse_xml(&bytes, path, budget)?;
    let mut root = original.clone();
    let presentation_prefix = resolve_prefix(&mut root, PRESENTATIONML_NS, "p");
    if let Some(size) = &deck.size {
        if root.child_mut("sldSz").is_none() {
            let position = root
                .children
                .iter()
                .position(|child| {
                    matches!(child, XmlNode::Element(element) if element.local_name() == "notesSz")
                })
                .unwrap_or(root.children.len());
            root.children.insert(
                position,
                XmlNode::Element(XmlElement::new(qualified(&presentation_prefix, "sldSz"))),
            );
        }
        let element = root
            .child_mut("sldSz")
            .ok_or_else(|| write_error(path, "missing slide size"))?;
        element.set_attribute("cx", size.width_emu.to_string());
        element.set_attribute("cy", size.height_emu.to_string());
        match &size.size_type {
            Some(kind) => element.set_attribute("type", kind.clone()),
            None => {
                element.attributes.remove("type");
            }
        }
    }
    if let Some(sections) = &deck.sections {
        let slide_ids: Vec<u32> = final_order
            .iter()
            .map(|slide| match slide {
                FinalSlide::Existing(reference) => reference.id,
                FinalSlide::Added(index) => minted[*index].slide_id,
            })
            .collect();
        write_section_list(&mut root, sections, &slide_ids, &presentation_prefix, path)?;
    }
    if root != original {
        let xml = crate::attribute_patch::patch_attributes(&bytes, &original, &root)
            .unwrap_or_else(|| serialize_xml(&root));
        replacements.insert(path.to_owned(), xml);
    }
    Ok(())
}

fn write_section_list(
    root: &mut XmlElement,
    sections: &[SectionWrite],
    slide_ids: &[u32],
    presentation_prefix: &str,
    part: &str,
) -> Result<(), PptxError> {
    let list = (!sections.is_empty())
        .then(|| -> Result<XmlElement, PptxError> {
            let mut list =
                XmlElement::new("p14:sectionLst").with_attribute("xmlns:p14", PRESENTATION_2010_NS);
            for section in sections {
                let mut ids = XmlElement::new("p14:sldIdLst");
                for index in &section.slides {
                    let id = slide_ids
                        .get(*index)
                        .ok_or_else(|| write_error(part, "a section names a missing slide"))?;
                    ids = ids.with_child(
                        XmlElement::new("p14:sldId").with_attribute("id", id.to_string()),
                    );
                }
                list = list.with_child(
                    XmlElement::new("p14:section")
                        .with_attribute("name", section.name.clone())
                        .with_attribute("id", section.id.clone())
                        .with_child(ids),
                );
            }
            Ok(list)
        })
        .transpose()?;
    let ext_position = root.children.iter().position(
        |child| matches!(child, XmlNode::Element(element) if element.local_name() == "extLst"),
    );
    let Some(ext_position) = ext_position else {
        if let Some(list) = list {
            root.children.push(XmlNode::Element(
                XmlElement::new(qualified(presentation_prefix, "extLst")).with_child(
                    XmlElement::new(qualified(presentation_prefix, "ext"))
                        .with_attribute("uri", crate::package::SECTION_LIST_URI)
                        .with_child(list),
                ),
            ));
        }
        return Ok(());
    };
    let XmlNode::Element(extensions) = &mut root.children[ext_position] else {
        unreachable!();
    };
    let existing = extensions.children.iter().position(|child| {
        matches!(child, XmlNode::Element(element)
            if element.local_name() == "ext"
                && element.attribute("uri") == Some(crate::package::SECTION_LIST_URI))
    });
    match (existing, list) {
        (Some(index), Some(list)) => {
            let XmlNode::Element(ext) = &mut extensions.children[index] else {
                unreachable!();
            };
            ext.children = vec![XmlNode::Element(list)];
        }
        (Some(index), None) => {
            extensions.children.remove(index);
            if !extensions
                .children
                .iter()
                .any(|child| matches!(child, XmlNode::Element(_)))
            {
                root.children.remove(ext_position);
            }
        }
        (None, Some(list)) => {
            extensions.children.insert(
                0,
                XmlNode::Element(
                    XmlElement::new(qualified(presentation_prefix, "ext"))
                        .with_attribute("uri", crate::package::SECTION_LIST_URI)
                        .with_child(list),
                ),
            );
        }
        (None, None) => {}
    }
    Ok(())
}

/// Patches master and layout shape trees as slides' are patched.
fn patch_parent_parts(
    package: &PptxPackage,
    parents: &[ParentWrite],
    slide_paths: &[String],
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    for parent in parents {
        let bytes = package
            .part_bytes(&parent.part_path)
            .ok_or_else(|| PptxError::MissingPart(parent.part_path.clone()))?;
        let mut root = parse_xml(bytes, &parent.part_path, budget)?;
        let original_root = root.clone();
        let theme = parent_theme(package, &parent.part_path);
        patch_linked_slide(
            &mut root,
            &parent.shapes,
            parent.background.as_ref(),
            Some(&theme),
            &parent.part_path,
            package.shape_elements,
            slide_paths,
            sink,
            budget,
        )?;
        if root != original_root {
            let xml = crate::slide_splice::splice_slide(bytes, &original_root, &root)
                .unwrap_or_else(|| serialize_xml(&root));
            sink.store(&parent.part_path, xml);
        }
    }
    Ok(())
}

/// Parts a write replaces, by path, and parts it adds.
pub(crate) type PartEdits = (HashMap<String, Vec<u8>>, Vec<(String, Vec<u8>)>);

/// The parts a write of `parents` alone replaces and adds, for a package that draws them.
pub(crate) fn parent_part_edits(
    package: &PptxPackage,
    parents: &[ParentWrite],
) -> Result<PartEdits, PptxError> {
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let mut replacements = HashMap::new();
    let mut new_parts = Vec::new();
    let slide_paths: Vec<String> = package
        .presentation
        .slides
        .iter()
        .map(|reference| reference.part_path.clone())
        .collect();
    let mut sink = PartSink {
        package,
        replacements: &mut replacements,
        new_parts: &mut new_parts,
    };
    patch_parent_parts(package, parents, &slide_paths, &mut sink, &mut budget)?;
    Ok((replacements, new_parts))
}

/// The theme a master or layout part draws with.
pub(crate) fn parent_theme(package: &PptxPackage, part_path: &str) -> Theme {
    if package
        .layouts
        .iter()
        .any(|layout| layout.part_path == part_path)
    {
        return crate::slide_theme(package, None, Some(part_path));
    }
    let layout = package
        .layouts
        .iter()
        .find(|layout| layout.master_part_path.as_deref() == Some(part_path));
    crate::slide_theme(
        package,
        None,
        layout.map(|layout| layout.part_path.as_str()),
    )
}

/// `<p:bg><p:bgPr>…fill…<a:effectLst/></p:bgPr></p:bg>`, the first `cSld` child.
fn background_element(
    fill: &ShapeFill,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    Ok(XmlElement::new(prefixes.presentation("bg")).with_child(
        XmlElement::new(prefixes.presentation("bgPr"))
            .with_child(fill_element(fill, prefixes, part)?)
            .with_child(XmlElement::new(prefixes.drawing("effectLst"))),
    ))
}

fn max_shape_id(root: &XmlElement) -> u32 {
    root.descendants_named("cNvPr")
        .iter()
        .filter_map(|element| element.attribute("id")?.parse::<u32>().ok())
        .max()
        .unwrap_or(1)
}

fn alloc_shape_id(next_shape_id: &mut Option<u32>, part: &str) -> Result<u32, PptxError> {
    let shape_id =
        next_shape_id.ok_or_else(|| write_error(part, "the shape id space is exhausted"))?;
    if shape_id == 0 {
        return Err(write_error(part, "the shape id space is exhausted"));
    }
    *next_shape_id = shape_id.checked_add(1);
    Ok(shape_id)
}

/// A parsed shape's source element: a direct child of the tree, or one the
/// `mc:AlternateContent` at `position` contributes through `path`.
struct ShapeSlot {
    position: usize,
    path: Vec<usize>,
}

/// Rebuilds the shape run in place: non-shape siblings keep their slots
/// relative to the shape that follows them, and elements trailing the last
/// shape (`p:extLst` in particular) stay last.
#[allow(clippy::too_many_arguments)]
fn patch_shape_children(
    parent: &mut XmlElement,
    writes: &[ShapeWrite],
    next_shape_id: &mut Option<u32>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
    part: &str,
    elements: ShapeElements,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let mut slots: Vec<Option<XmlNode>> = std::mem::take(&mut parent.children)
        .into_iter()
        .map(Some)
        .collect();
    let mut shape_slots = shape_slots(&slots, elements);
    let mut wanted = Vec::new();
    for write in writes {
        detached_paths(write, &[], false, &mut wanted);
    }
    let mut detached: HashMap<Vec<usize>, XmlElement> = HashMap::new();
    for path in wanted {
        if detached.contains_key(&path) {
            continue;
        }
        let element = source_element_at(&slots, &shape_slots, &path, elements)
            .ok_or_else(|| write_error(part, format!("source shape {path:?} is not available")))?;
        detached.insert(path, element);
    }
    let mut kept = vec![false; shape_slots.len()];
    for write in writes {
        if let ShapeWrite::Keep { source_index } | ShapeWrite::Patch { source_index, .. } = write
            && let Some(flag) = kept.get_mut(*source_index)
        {
            *flag = true;
        }
    }
    // A wrapper is not a shape element, so the sibling flush carries it through whatever became of
    // the shapes inside it: a deleted one leaves the branch, an emptied wrapper leaves the file.
    let mut nested: BTreeMap<usize, (usize, Vec<Vec<usize>>)> = BTreeMap::new();
    for (slot, kept) in shape_slots.iter().zip(&kept) {
        if slot.path.is_empty() {
            continue;
        }
        let entry = nested.entry(slot.position).or_default();
        entry.0 += 1;
        if !kept {
            entry.1.push(slot.path.clone());
        }
    }
    for (position, (total, mut paths)) in nested {
        if paths.len() == total && branch_holds_only(&slots[position], &paths) {
            slots[position] = None;
            continue;
        }
        paths.sort();
        for path in paths.iter().rev() {
            let Some(node) = slots[position].as_mut() else {
                continue;
            };
            remove_at_path(node, path);
            for slot in shape_slots
                .iter_mut()
                .filter(|slot| slot.position == position)
            {
                shift_path(&mut slot.path, path);
            }
        }
    }
    let mut children = Vec::with_capacity(slots.len());
    let mut hosts: BTreeMap<usize, usize> = BTreeMap::new();
    let first_ext_list = |slots: &[Option<XmlNode>]| {
        slots
            .iter()
            .position(|slot| {
                matches!(slot, Some(XmlNode::Element(element)) if element.local_name() == "extLst")
            })
            .unwrap_or(slots.len())
    };
    let prologue_end = shape_slots
        .first()
        .map(|slot| slot.position)
        .unwrap_or_else(|| first_ext_list(&slots));
    emit_sibling_slots(&mut slots, &mut children, prologue_end, elements);
    let last_kept = writes
        .iter()
        .rposition(|write| !matches!(write, ShapeWrite::Add(_)));
    for (index, write) in writes.iter().enumerate() {
        match write {
            ShapeWrite::Keep { source_index } | ShapeWrite::Patch { source_index, .. } => {
                let slot = shape_slots.get(*source_index).ok_or_else(|| {
                    write_error(part, format!("shape index {source_index} is not available"))
                })?;
                emit_sibling_slots(&mut slots, &mut children, slot.position, elements);
                let target = emit_source_element(&mut slots, &mut children, &mut hosts, slot)
                    .ok_or_else(|| {
                        write_error(
                            part,
                            format!("shape index {source_index} was already written"),
                        )
                    })?;
                if let ShapeWrite::Patch { patch, .. } = write {
                    let element =
                        element_at_path(&mut children[target], &slot.path).ok_or_else(|| {
                            write_error(
                                part,
                                format!("shape index {source_index} is not available"),
                            )
                        })?;
                    patch_shape(
                        element,
                        patch,
                        next_shape_id,
                        theme,
                        prefixes,
                        part,
                        elements,
                        sink,
                        budget,
                    )?;
                }
            }
            ShapeWrite::Add(_)
            | ShapeWrite::Group { .. }
            | ShapeWrite::Lift { .. }
            | ShapeWrite::Copy { .. } => {
                // A trailing add goes on top: after every remaining sibling
                // except a final extLst.
                if last_kept.is_none_or(|kept| index > kept) {
                    let flush_end = first_ext_list(&slots);
                    emit_sibling_slots(&mut slots, &mut children, flush_end, elements);
                }
                let mut writer = DetachedWriter {
                    detached: &detached,
                    next_shape_id,
                    theme,
                    prefixes,
                    part,
                    elements,
                    sink,
                    budget,
                };
                children.push(XmlNode::Element(writer.element(write, &[])?));
            }
        }
    }
    for slot in slots.into_iter().flatten() {
        if !matches!(&slot, XmlNode::Element(element) if elements.contains(element.local_name())) {
            children.push(slot);
        }
    }
    parent.children = children;
    Ok(())
}

/// The source paths below this level that `write` takes elements from, other than the shapes
/// it keeps in place.
fn detached_paths(write: &ShapeWrite, base: &[usize], nested: bool, out: &mut Vec<Vec<usize>>) {
    let at = |index: &[usize]| [base, index].concat();
    match write {
        ShapeWrite::Keep { source_index } | ShapeWrite::Patch { source_index, .. } => {
            if nested {
                out.push(at(&[*source_index]));
            }
        }
        ShapeWrite::Add(_) => {}
        ShapeWrite::Group { children, .. } => {
            for child in children {
                detached_paths(child, base, true, out);
            }
        }
        ShapeWrite::Lift { .. } => {
            if let Some(path) = lift_path(write) {
                out.push(at(&path));
            }
        }
        ShapeWrite::Copy { path, .. } => out.push(at(path)),
    }
}

/// The path a chain of lifts reads its shape from, and the write that ends it.
fn lift_path(write: &ShapeWrite) -> Option<Vec<usize>> {
    match write {
        ShapeWrite::Lift {
            source_index,
            child,
        } => {
            let mut path = vec![*source_index];
            path.extend(lift_path(child)?);
            Some(path)
        }
        ShapeWrite::Keep { source_index } | ShapeWrite::Patch { source_index, .. } => {
            Some(vec![*source_index])
        }
        _ => None,
    }
}

fn lift_end(write: &ShapeWrite) -> &ShapeWrite {
    match write {
        ShapeWrite::Lift { child, .. } => lift_end(child),
        other => other,
    }
}

/// A copy of the source shape element at `path`, the first step among `shape_slots`.
fn source_element_at(
    slots: &[Option<XmlNode>],
    ordinals: &[ShapeSlot],
    path: &[usize],
    elements: ShapeElements,
) -> Option<XmlElement> {
    let (first, rest) = path.split_first()?;
    let slot = ordinals.get(*first)?;
    let XmlNode::Element(host) = slots.get(slot.position)?.as_ref()? else {
        return None;
    };
    let mut current = host;
    for index in &slot.path {
        match current.children.get(*index)? {
            XmlNode::Element(child) => current = child,
            XmlNode::Text(_) => return None,
        }
    }
    if rest.is_empty() {
        return Some(current.clone());
    }
    let children: Vec<Option<XmlNode>> = current.children.iter().cloned().map(Some).collect();
    let nested = shape_slots(&children, elements);
    source_element_at(&children, &nested, rest, elements)
}

/// Builds the elements of writes that do not patch a source shape in place.
struct DetachedWriter<'w, 's, 'b> {
    detached: &'w HashMap<Vec<usize>, XmlElement>,
    next_shape_id: &'w mut Option<u32>,
    theme: Option<&'w Theme>,
    prefixes: &'w Prefixes,
    part: &'w str,
    elements: ShapeElements,
    sink: &'w mut PartSink<'s>,
    budget: &'w mut ParseBudget<'b>,
}

impl DetachedWriter<'_, '_, '_> {
    fn taken(&self, path: Vec<usize>) -> Result<XmlElement, PptxError> {
        self.detached.get(&path).cloned().ok_or_else(|| {
            write_error(self.part, format!("source shape {path:?} is not available"))
        })
    }

    fn patch(&mut self, element: &mut XmlElement, patch: &ShapePatch) -> Result<(), PptxError> {
        patch_shape(
            element,
            patch,
            self.next_shape_id,
            self.theme,
            self.prefixes,
            self.part,
            self.elements,
            self.sink,
            self.budget,
        )
    }

    fn element(&mut self, write: &ShapeWrite, base: &[usize]) -> Result<XmlElement, PptxError> {
        let at = |index: &[usize]| [base, index].concat();
        match write {
            ShapeWrite::Keep { source_index } => self.taken(at(&[*source_index])),
            ShapeWrite::Patch {
                source_index,
                patch,
            } => {
                let mut element = self.taken(at(&[*source_index]))?;
                self.patch(&mut element, patch)?;
                Ok(element)
            }
            ShapeWrite::Add(add) => add_shape_element(
                add,
                self.next_shape_id,
                self.prefixes,
                self.part,
                self.sink,
                self.budget,
            ),
            ShapeWrite::Group { group, children } => {
                let mut element =
                    group_element(group, self.next_shape_id, self.prefixes, self.part)?;
                for child in children {
                    let child = self.element(child, base)?;
                    element.children.push(XmlNode::Element(child));
                }
                Ok(element)
            }
            ShapeWrite::Lift { .. } => {
                let path = lift_path(write).ok_or_else(|| {
                    write_error(self.part, "a lifted shape must end in a source shape")
                })?;
                let mut element = self.taken(at(&path))?;
                if let ShapeWrite::Patch { patch, .. } = lift_end(write) {
                    self.patch(&mut element, patch)?;
                }
                Ok(element)
            }
            ShapeWrite::Copy { path, patch } => {
                let mut element = self.taken(at(path))?;
                let mut renumbered = HashMap::new();
                renumber_shapes(&mut element, self.next_shape_id, self.part, &mut renumbered)?;
                retain_connections(&mut element, &mut |id| {
                    renumbered.get(id).map(u32::to_string)
                });
                self.patch(&mut element, patch)?;
                Ok(element)
            }
        }
    }
}

/// Gives every shape in `element` a fresh `cNvPr` id, noting each old id's new one.
fn renumber_shapes(
    element: &mut XmlElement,
    next_shape_id: &mut Option<u32>,
    part: &str,
    renumbered: &mut HashMap<String, u32>,
) -> Result<(), PptxError> {
    if element.local_name() == "cNvPr" {
        let id = alloc_shape_id(next_shape_id, part)?;
        if let Some(old) = element.attribute("id") {
            renumbered.insert(old.to_owned(), id);
        }
        element.set_attribute("id", id.to_string());
    }
    for child in &mut element.children {
        if let XmlNode::Element(child) = child {
            renumber_shapes(child, next_shape_id, part, renumbered)?;
        }
    }
    Ok(())
}

/// Points each connector end in `element` at the shape `target` gives for its id, and drops
/// the ends `target` has no shape for.
fn retain_connections(element: &mut XmlElement, target: &mut impl FnMut(&str) -> Option<String>) {
    element.children.retain_mut(|child| {
        let XmlNode::Element(child) = child else {
            return true;
        };
        if matches!(child.local_name(), "stCxn" | "endCxn") {
            return match child.attribute("id").and_then(&mut *target) {
                Some(id) => {
                    child.set_attribute("id", id);
                    true
                }
                None => false,
            };
        }
        retain_connections(child, target);
        true
    });
}

/// Drops connector ends that name a shape the slide no longer has.
fn drop_dangling_connections(tree: &mut XmlElement) {
    let ids: HashSet<String> = tree
        .descendants_named("cNvPr")
        .into_iter()
        .filter_map(|element| element.attribute("id").map(str::to_owned))
        .collect();
    retain_connections(tree, &mut |id| ids.contains(id).then(|| id.to_owned()));
}

/// Removes the slide's hyperlink and slide relationships that nothing in it names any more.
fn drop_unused_link_relationships(
    root: &XmlElement,
    prefixes: &Prefixes,
    part: &str,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    if prefixes.relationship.is_empty() {
        return Ok(());
    }
    let relationships_path = slide_relationships_path(part);
    let Some(bytes) = sink.current(&relationships_path) else {
        return Ok(());
    };
    fn collect(element: &XmlElement, prefix: &str, out: &mut HashSet<String>) {
        for (name, value) in &element.attributes {
            if name
                .strip_prefix(prefix)
                .is_some_and(|rest| rest.starts_with(':'))
            {
                out.insert(value.clone());
            }
        }
        for child in element.child_elements() {
            collect(child, prefix, out);
        }
    }
    let mut referenced = HashSet::new();
    collect(root, &prefixes.relationship, &mut referenced);
    let mut relationships = parse_xml(&bytes, &relationships_path, budget)?;
    let count = relationships.children.len();
    relationships.children.retain(|child| match child {
        XmlNode::Element(element) if element.local_name() == "Relationship" => {
            !matches!(
                element.attribute("Type"),
                Some(HYPERLINK_RELATIONSHIP_TYPE | SLIDE_RELATIONSHIP_TYPE)
            ) || element
                .attribute("Id")
                .is_some_and(|id| referenced.contains(id))
        }
        _ => true,
    });
    if relationships.children.len() != count {
        sink.store(&relationships_path, serialize_xml(&relationships));
    }
    Ok(())
}

fn group_element(
    group: &GroupAdd,
    next_shape_id: &mut Option<u32>,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    let shape_id = alloc_shape_id(next_shape_id, part)?;
    let non_visual = XmlElement::new(prefixes.presentation("nvGrpSpPr"))
        .with_child(
            XmlElement::new(prefixes.presentation("cNvPr"))
                .with_attribute("id", shape_id.to_string())
                .with_attribute("name", group.name.clone()),
        )
        .with_child(XmlElement::new(prefixes.presentation("cNvGrpSpPr")))
        .with_child(XmlElement::new(prefixes.presentation("nvPr")));
    let point = |name: &str, x: i64, y: i64, keys: (&str, &str)| {
        XmlElement::new(prefixes.drawing(name))
            .with_attribute(keys.0, x.to_string())
            .with_attribute(keys.1, y.to_string())
    };
    let mut transform = XmlElement::new(prefixes.drawing("xfrm"))
        .with_child(point("off", group.x, group.y, ("x", "y")))
        .with_child(point("ext", group.width, group.height, ("cx", "cy")))
        .with_child(point("chOff", group.child_x, group.child_y, ("x", "y")))
        .with_child(point(
            "chExt",
            group.child_width,
            group.child_height,
            ("cx", "cy"),
        ));
    if group.rotation_deg != 0.0 {
        transform.set_attribute("rot", format_fixed(group.rotation_deg * 60_000.0));
    }
    if group.flip_h {
        transform.set_attribute("flipH", "1");
    }
    if group.flip_v {
        transform.set_attribute("flipV", "1");
    }
    Ok(XmlElement::new(prefixes.presentation("grpSp"))
        .with_child(non_visual)
        .with_child(XmlElement::new(prefixes.presentation("grpSpPr")).with_child(transform)))
}

/// Source ordinals in the order [`common_slide_data`] parses them.
fn shape_slots(slots: &[Option<XmlNode>], elements: ShapeElements) -> Vec<ShapeSlot> {
    let mut found = Vec::new();
    for (position, slot) in slots.iter().enumerate() {
        let Some(XmlNode::Element(element)) = slot else {
            continue;
        };
        if elements.contains(element.local_name()) {
            found.push(ShapeSlot {
                position,
                path: Vec::new(),
            });
        } else if element.local_name() == "AlternateContent" {
            collect_branch_slots(element, position, &mut Vec::new(), elements, &mut found);
        }
    }
    found
}

fn collect_branch_slots(
    alternate: &XmlElement,
    position: usize,
    path: &mut Vec<usize>,
    elements: ShapeElements,
    found: &mut Vec<ShapeSlot>,
) {
    let Some(index) = alternate_content_branch_index(alternate) else {
        return;
    };
    let XmlNode::Element(branch) = &alternate.children[index] else {
        return;
    };
    path.push(index);
    for (index, child) in branch.children.iter().enumerate() {
        let XmlNode::Element(child) = child else {
            continue;
        };
        path.push(index);
        if elements.contains(child.local_name()) {
            found.push(ShapeSlot {
                position,
                path: path.clone(),
            });
        } else if child.local_name() == "AlternateContent" {
            collect_branch_slots(child, position, path, elements, found);
        }
        path.pop();
    }
    path.pop();
}

/// Moves a shape's source element into `children`, or reuses the
/// `mc:AlternateContent` already moved there for an earlier nested shape.
fn emit_source_element(
    slots: &mut [Option<XmlNode>],
    children: &mut Vec<XmlNode>,
    hosts: &mut BTreeMap<usize, usize>,
    slot: &ShapeSlot,
) -> Option<usize> {
    if let Some(host) = hosts.get(&slot.position) {
        return Some(*host);
    }
    let XmlNode::Element(element) = slots[slot.position].take()? else {
        return None;
    };
    children.push(XmlNode::Element(element));
    if !slot.path.is_empty() {
        hosts.insert(slot.position, children.len() - 1);
    }
    Some(children.len() - 1)
}

/// Whether the branch `slot` reads holds nothing but the elements at `paths`.
fn branch_holds_only(slot: &Option<XmlNode>, paths: &[Vec<usize>]) -> bool {
    let Some(XmlNode::Element(alternate)) = slot else {
        return true;
    };
    let Some(index) = alternate_content_branch_index(alternate) else {
        return true;
    };
    let XmlNode::Element(branch) = &alternate.children[index] else {
        return true;
    };
    branch.children.iter().enumerate().all(|(child, node)| {
        !matches!(node, XmlNode::Element(_)) || paths.iter().any(|path| path == &[index, child])
    })
}

fn remove_at_path(node: &mut XmlNode, path: &[usize]) {
    let Some((last, parents)) = path.split_last() else {
        return;
    };
    if let Some(parent) = element_at_path(node, parents)
        && *last < parent.children.len()
    {
        parent.children.remove(*last);
    }
}

/// Closes the gap [`remove_at_path`] leaves in the paths of its later siblings.
fn shift_path(path: &mut [usize], removed: &[usize]) {
    let Some((last, parents)) = removed.split_last() else {
        return;
    };
    if path.len() > parents.len() && path.starts_with(parents) && path[parents.len()] > *last {
        path[parents.len()] -= 1;
    }
}

fn element_at_path<'a>(node: &'a mut XmlNode, path: &[usize]) -> Option<&'a mut XmlElement> {
    let XmlNode::Element(element) = node else {
        return None;
    };
    let mut current = element;
    for index in path {
        match current.children.get_mut(*index)? {
            XmlNode::Element(child) => current = child,
            XmlNode::Text(_) => return None,
        }
    }
    Some(current)
}

/// Emits the not-yet-written non-shape nodes that precede `position`.
fn emit_sibling_slots(
    slots: &mut [Option<XmlNode>],
    children: &mut Vec<XmlNode>,
    position: usize,
    elements: ShapeElements,
) {
    for slot in slots.iter_mut().take(position) {
        let is_other = !matches!(
            slot,
            Some(XmlNode::Element(element)) if elements.contains(element.local_name())
        );
        if is_other && let Some(node) = slot.take() {
            children.push(node);
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn patch_shape(
    element: &mut XmlElement,
    patch: &ShapePatch,
    next_shape_id: &mut Option<u32>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
    part: &str,
    elements: ShapeElements,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    if let Some(placeholder) = &patch.placeholder {
        let non_visual = element
            .children
            .iter_mut()
            .find_map(|child| match child {
                XmlNode::Element(child)
                    if matches!(
                        child.local_name(),
                        "nvSpPr" | "nvPicPr" | "nvGraphicFramePr" | "nvGrpSpPr" | "nvCxnSpPr"
                    ) =>
                {
                    Some(child)
                }
                _ => None,
            })
            .and_then(|child| child.child_mut("nvPr"))
            .and_then(|child| child.child_mut("ph"))
            .ok_or_else(|| write_error(part, "mapped shape has no placeholder element"))?;
        non_visual
            .attributes
            .retain(|name, _| name == "xmlns" || name.starts_with("xmlns:"));
        for (name, value) in [
            ("type", placeholder.placeholder_type.clone()),
            ("idx", placeholder.index.map(|index| index.to_string())),
            ("orient", placeholder.orientation.clone()),
            ("sz", placeholder.size.clone()),
        ] {
            if let Some(value) = value {
                non_visual.set_attribute(name, value);
            }
        }
    }
    if patch.offset.is_some()
        || patch.extent.is_some()
        || patch.rotation_deg.is_some()
        || patch.flips.is_some()
    {
        patch_transform(element, patch, prefixes, part)?;
    }
    if let Some(locked) = patch.aspect_locked {
        set_aspect_lock(element, locked, prefixes);
    }
    if let Some(fill) = &patch.fill {
        let properties = shape_properties_mut(element, part)?;
        set_fill(properties, fill, prefixes, part)?;
    }
    if let Some(outline) = &patch.outline {
        let properties = shape_properties_mut(element, part)?;
        set_outline(properties, outline, prefixes);
    }
    if let Some(adjust_values) = &patch.adjust_values {
        let properties = shape_properties_mut(element, part)?;
        set_adjust_values(properties, adjust_values, prefixes, part)?;
    }
    if let Some(structure) = &patch.table_structure {
        patch_table(element, structure, prefixes, part)?;
    }
    if let Some(crop) = &patch.picture_crop {
        set_picture_crop(element, crop, prefixes, part)?;
    }
    if let Some(picture) = &patch.picture {
        replace_picture_media(element, picture, prefixes, part, sink, budget)?;
    }
    if let Some((start, end)) = patch.media_trim {
        set_media_trim(element, start, end);
    }
    if let Some(alt) = &patch.alt_text {
        let name = non_visual_name_mut(element)
            .ok_or_else(|| write_error(part, "shape has no non-visual properties"))?;
        apply_alt_text(name, alt, prefixes);
    }
    for text in &patch.texts {
        let empty_runs = if patch
            .table_structure
            .as_ref()
            .is_some_and(TableStructure::has_copies)
        {
            empty_table_runs(element, text, theme, prefixes)
        } else {
            Vec::new()
        };
        patch_text(element, text, theme, prefixes, part)?;
        if let TextTarget::TableCell { row, cell } = text.target {
            for (paragraph, run) in empty_runs {
                let body = table_cell_mut(element, row, cell)
                    .and_then(|cell| cell.child_mut("txBody"))
                    .ok_or_else(|| write_error(part, "table cell has no text body"))?;
                let paragraph = nth_child_mut(body, "p", paragraph)
                    .ok_or_else(|| write_error(part, "table cell paragraph is missing"))?;
                let at = paragraph.children.iter().position(|node| matches!(node, XmlNode::Element(element) if element.local_name() == "endParaRPr")).unwrap_or(paragraph.children.len());
                paragraph.children.insert(at, XmlNode::Element(run));
            }
        }
    }
    if !patch.children.is_empty() {
        patch_shape_children(
            element,
            &patch.children,
            next_shape_id,
            theme,
            prefixes,
            part,
            elements,
            sink,
            budget,
        )?;
    }
    Ok(())
}

fn shape_properties_mut<'a>(
    element: &'a mut XmlElement,
    part: &str,
) -> Result<&'a mut XmlElement, PptxError> {
    let container = match element.local_name() {
        "grpSp" => "grpSpPr",
        _ => "spPr",
    };
    element
        .child_mut(container)
        .ok_or_else(|| write_error(part, "shape has no properties element"))
}

/// Writes the edited transform halves. Pieces the source spells out and the
/// edit did not change are left untouched; pieces the source lacks come from
/// the inherited transform, and so do the rotation and flips when the
/// `a:xfrm` is new or the patch materializes it.
fn patch_transform(
    element: &mut XmlElement,
    patch: &ShapePatch,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    let offset = patch
        .offset
        .or(patch.inherited.map(|inherited| (inherited.x, inherited.y)));
    let extent = patch.extent.or(patch
        .inherited
        .map(|inherited| (inherited.width, inherited.height)));
    let (container, transform_name) = match element.local_name() {
        "graphicFrame" => (None, prefixes.presentation("xfrm")),
        "grpSp" => (Some("grpSpPr"), prefixes.drawing("xfrm")),
        _ => (Some("spPr"), prefixes.drawing("xfrm")),
    };
    let parent = match container {
        Some(name) => element
            .child_mut(name)
            .ok_or_else(|| write_error(part, "shape has no properties element"))?,
        None => element,
    };
    let created = parent.child_mut("xfrm").is_none();
    if created {
        if offset.is_none() || extent.is_none() {
            return Err(write_error(
                part,
                "cannot write half a transform onto a shape without one",
            ));
        }
        let position = parent
            .children
            .iter()
            .position(|child| {
                matches!(child, XmlNode::Element(element) if element.local_name() != "nvGraphicFramePr")
            })
            .unwrap_or(parent.children.len());
        parent
            .children
            .insert(position, XmlNode::Element(XmlElement::new(transform_name)));
    }
    let transform = parent.child_mut("xfrm").expect("transform ensured above");
    if let Some(rotation) = patch.rotation_deg {
        if rotation == 0.0 {
            transform.attributes.remove("rot");
        } else {
            transform.set_attribute("rot", format_fixed(rotation * 60_000.0));
        }
    }
    if let Some((flip_h, flip_v)) = patch.flips {
        for (name, on) in [("flipH", flip_h), ("flipV", flip_v)] {
            if on {
                transform.set_attribute(name, "1");
            } else {
                transform.attributes.remove(name);
            }
        }
    }
    if (created || patch.materializes)
        && patch.rotation_deg.is_none()
        && patch.flips.is_none()
        && let Some(inherited) = patch.inherited
    {
        if inherited.rotation_deg != 0.0 {
            transform.set_attribute("rot", format_fixed(inherited.rotation_deg * 60_000.0));
        }
        if inherited.flip_horizontal {
            transform.set_attribute("flipH", "1");
        }
        if inherited.flip_vertical {
            transform.set_attribute("flipV", "1");
        }
    }
    if let Some((x, y)) = offset
        && (patch.offset.is_some() || transform.child_mut("off").is_none())
    {
        if transform.child_mut("off").is_none() {
            transform.children.insert(
                0,
                XmlNode::Element(XmlElement::new(prefixes.drawing("off"))),
            );
        }
        let element = transform.child_mut("off").expect("offset ensured above");
        element.set_attribute("x", x.to_string());
        element.set_attribute("y", y.to_string());
    }
    if let Some((width, height)) = extent
        && (patch.extent.is_some() || transform.child_mut("ext").is_none())
    {
        if transform.child_mut("ext").is_none() {
            let position = transform
                .children
                .iter()
                .position(
                    |child| matches!(child, XmlNode::Element(element) if element.local_name() == "off"),
                )
                .map(|index| index + 1)
                .unwrap_or(transform.children.len());
            transform.children.insert(
                position,
                XmlNode::Element(XmlElement::new(prefixes.drawing("ext"))),
            );
        }
        let element = transform.child_mut("ext").expect("extent ensured above");
        element.set_attribute("cx", width.to_string());
        element.set_attribute("cy", height.to_string());
    }
    Ok(())
}

/// Sets or clears `noChangeAspect` on the shape's `a:spLocks` or `a:picLocks`.
fn set_aspect_lock(element: &mut XmlElement, locked: bool, prefixes: &Prefixes) {
    let (non_visual, properties, locks) = match element.local_name() {
        "pic" => ("nvPicPr", "cNvPicPr", "picLocks"),
        "sp" => ("nvSpPr", "cNvSpPr", "spLocks"),
        "cxnSp" => ("nvCxnSpPr", "cNvCxnSpPr", "cxnSpLocks"),
        "grpSp" => ("nvGrpSpPr", "cNvGrpSpPr", "grpSpLocks"),
        "graphicFrame" => ("nvGraphicFramePr", "cNvGraphicFramePr", "graphicFrameLocks"),
        _ => return,
    };
    let Some(container) = element
        .child_mut(non_visual)
        .and_then(|child| child.child_mut(properties))
    else {
        return;
    };
    if container.child_mut(locks).is_none() {
        if !locked {
            return;
        }
        container.children.insert(
            0,
            XmlNode::Element(XmlElement::new(prefixes.drawing(locks))),
        );
    }
    let lock = container.child_mut(locks).expect("locks ensured above");
    if locked {
        lock.set_attribute("noChangeAspect", "1");
    } else {
        lock.attributes.remove("noChangeAspect");
    }
}

const FILL_ELEMENTS: [&str; 6] = [
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
];
const POST_FILL_ELEMENTS: [&str; 6] = ["ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"];

fn set_fill(
    properties: &mut XmlElement,
    fill: &ShapeFill,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    let element = fill_element(fill, prefixes, part)?;
    let existing = properties.children.iter().position(|child| {
        matches!(child, XmlNode::Element(element) if FILL_ELEMENTS.contains(&element.local_name()))
    });
    match existing {
        Some(index) => properties.children[index] = XmlNode::Element(element),
        None => {
            let position = properties
                .children
                .iter()
                .position(|child| {
                    matches!(
                        child,
                        XmlNode::Element(element)
                            if POST_FILL_ELEMENTS.contains(&element.local_name())
                    )
                })
                .unwrap_or(properties.children.len());
            properties
                .children
                .insert(position, XmlNode::Element(element));
        }
    }
    Ok(())
}

fn fill_element(
    fill: &ShapeFill,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    match fill.fill_type.as_str() {
        "none" => Ok(XmlElement::new(prefixes.drawing("noFill"))),
        "solid" => {
            let color = fill
                .color
                .as_ref()
                .and_then(|color| color_element(color, prefixes))
                .ok_or_else(|| write_error(part, "solid fill without a serializable color"))?;
            Ok(XmlElement::new(prefixes.drawing("solidFill")).with_child(color))
        }
        "gradient" => {
            let gradient = fill
                .gradient
                .as_ref()
                .ok_or_else(|| write_error(part, "gradient fill without stops"))?;
            gradient_element(gradient, prefixes)
                .ok_or_else(|| write_error(part, "gradient stop without a color"))
        }
        other => Err(write_error(
            part,
            format!("unsupported fill type {other:?}"),
        )),
    }
}

fn gradient_element(gradient: &GradientFill, prefixes: &Prefixes) -> Option<XmlElement> {
    let mut stops = XmlElement::new(prefixes.drawing("gsLst"));
    for stop in &gradient.stops {
        stops = stops.with_child(
            XmlElement::new(prefixes.drawing("gs"))
                .with_attribute("pos", format_fixed(stop.position))
                .with_child(color_element(&stop.color, prefixes)?),
        );
    }
    let mut element = XmlElement::new(prefixes.drawing("gradFill")).with_child(stops);
    match gradient.gradient_type.as_str() {
        "linear" => {
            element = element.with_child(
                XmlElement::new(prefixes.drawing("lin"))
                    .with_attribute(
                        "ang",
                        format_fixed(gradient.angle.unwrap_or_default() * 60_000.0),
                    )
                    .with_attribute("scaled", "1"),
            );
        }
        kind => {
            let path = match kind {
                "radial" => "circle",
                "rectangular" => "rect",
                _ => "shape",
            };
            element = element
                .with_child(XmlElement::new(prefixes.drawing("path")).with_attribute("path", path));
        }
    }
    Some(element)
}

fn color_element(color: &ColorValue, prefixes: &Prefixes) -> Option<XmlElement> {
    let mut element = if let Some(rgb) = &color.rgb {
        XmlElement::new(prefixes.drawing("srgbClr")).with_attribute("val", rgb.clone())
    } else if let Some(theme) = &color.theme_color {
        XmlElement::new(prefixes.drawing("schemeClr"))
            .with_attribute("val", denormalize_scheme_color(theme))
    } else {
        return None;
    };
    if !color.transforms.is_empty() {
        for transform in color.drawingml_transforms() {
            let mut child = XmlElement::new(prefixes.drawing(transform.xml_name()));
            if let Some(value) = transform.xml_value() {
                child = child.with_attribute("val", value);
            }
            element = element.with_child(child);
        }
        return Some(element);
    }
    let fractions = [
        ("alpha", color.alpha),
        ("lumMod", color.luminance_modulation),
        ("lumOff", color.luminance_offset),
        ("satMod", color.saturation_modulation),
    ];
    for (name, value) in fractions {
        if let Some(value) = value {
            element = element.with_child(
                XmlElement::new(prefixes.drawing(name))
                    .with_attribute("val", format_fixed(value * 100_000.0)),
            );
        }
    }
    let modifiers = [("tint", &color.theme_tint), ("shade", &color.theme_shade)];
    for (name, value) in modifiers {
        if let Some(byte) = value
            .as_deref()
            .and_then(|value| u8::from_str_radix(value, 16).ok())
        {
            element = element.with_child(
                XmlElement::new(prefixes.drawing(name))
                    .with_attribute("val", format_fixed(f64::from(byte) / 255.0 * 100_000.0)),
            );
        }
    }
    Some(element)
}

fn denormalize_scheme_color(value: &str) -> String {
    match value {
        "text1" => "tx1",
        "text2" => "tx2",
        "background1" => "bg1",
        "background2" => "bg2",
        value => value,
    }
    .to_owned()
}

fn format_fixed(value: f64) -> String {
    (value.round() as i64).to_string()
}

fn set_outline(properties: &mut XmlElement, outline: &ShapeOutline, prefixes: &Prefixes) {
    if let Some(line) = properties.child_mut("ln")
        && let Some(mut original) = crate::drawing::parse_outline_element(line)
    {
        original.width = outline.width;
        if original == *outline {
            if let Some(width) = outline.width {
                line.set_attribute("w", format_fixed(width));
            } else {
                line.attributes.remove("w");
            }
            return;
        }
    }
    let element = outline_element(outline, prefixes);
    let existing = properties.children.iter().position(
        |child| matches!(child, XmlNode::Element(element) if element.local_name() == "ln"),
    );
    match existing {
        Some(index) => properties.children[index] = XmlNode::Element(element),
        None => {
            let position = properties
                .children
                .iter()
                .position(|child| {
                    matches!(
                        child,
                        XmlNode::Element(element)
                            if POST_FILL_ELEMENTS[1..].contains(&element.local_name())
                    )
                })
                .unwrap_or(properties.children.len());
            properties
                .children
                .insert(position, XmlNode::Element(element));
        }
    }
}

fn outline_element(outline: &ShapeOutline, prefixes: &Prefixes) -> XmlElement {
    let mut element = XmlElement::new(prefixes.drawing("ln"));
    if *outline == ShapeOutline::default() {
        return element.with_child(XmlElement::new(prefixes.drawing("noFill")));
    }
    if let Some(width) = outline.width {
        element.set_attribute("w", format_fixed(width));
    }
    if let Some(cap) = &outline.cap {
        element.set_attribute("cap", cap.clone());
    }
    if let Some(color) = outline
        .color
        .as_ref()
        .and_then(|color| color_element(color, prefixes))
    {
        element =
            element.with_child(XmlElement::new(prefixes.drawing("solidFill")).with_child(color));
    } else if let Some(gradient) = outline
        .gradient
        .as_ref()
        .and_then(|gradient| gradient_element(gradient, prefixes))
    {
        element = element.with_child(gradient);
    }
    if let Some(style) = &outline.style {
        element = element.with_child(
            XmlElement::new(prefixes.drawing("prstDash")).with_attribute("val", style.clone()),
        );
    }
    if let Some(join) = &outline.join {
        element = element.with_child(XmlElement::new(prefixes.drawing(join)));
    }
    let ends = [
        ("headEnd", &outline.head_end),
        ("tailEnd", &outline.tail_end),
    ];
    for (name, end) in ends {
        if let Some(end) = end {
            let mut end_element = XmlElement::new(prefixes.drawing(name))
                .with_attribute("type", end.end_type.clone());
            if let Some(width) = &end.width {
                end_element.set_attribute("w", width.clone());
            }
            if let Some(length) = &end.length {
                end_element.set_attribute("len", length.clone());
            }
            element = element.with_child(end_element);
        }
    }
    element
}

fn set_adjust_values(
    properties: &mut XmlElement,
    adjust_values: &BTreeMap<String, f64>,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    let Some(geometry) = properties.child_mut("prstGeom") else {
        return Err(write_error(
            part,
            "cannot write adjustments onto a shape without preset geometry",
        ));
    };
    let list_name = prefixes.drawing("avLst");
    if geometry.child_mut("avLst").is_none() {
        geometry
            .children
            .insert(0, XmlNode::Element(XmlElement::new(list_name)));
    }
    let list = geometry.child_mut("avLst").expect("list ensured above");
    // Guides absent from the model (unevaluated formulas) are kept as-is.
    for (name, value) in adjust_values {
        let formula = format!("val {}", format_fixed(value * 100_000.0));
        let existing = list.children.iter_mut().find_map(|child| match child {
            XmlNode::Element(element)
                if element.local_name() == "gd" && element.attribute("name") == Some(name) =>
            {
                Some(element)
            }
            _ => None,
        });
        match existing {
            Some(guide) => guide.set_attribute("fmla", formula),
            None => list.children.push(XmlNode::Element(
                XmlElement::new(prefixes.drawing("gd"))
                    .with_attribute("name", name.clone())
                    .with_attribute("fmla", formula),
            )),
        }
    }
    Ok(())
}

// --- text -------------------------------------------------------------------

/// Copies paragraph markup for a source text body.
pub fn text_paragraph_xml(
    package: &PptxPackage,
    part: &str,
    shape_path: &[usize],
    target: &TextTarget,
) -> Result<Vec<String>, PptxError> {
    let Some(bytes) = package.part_bytes(part) else {
        return Ok(Vec::new());
    };
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let mut root = parse_xml(bytes, part, &mut budget)?;
    let mut element = root
        .child_mut("cSld")
        .and_then(|data| data.child_mut("spTree"))
        .ok_or_else(|| write_error(part, "missing shape tree"))?
        .clone();
    for &index in shape_path {
        let mut slots: Vec<_> = element.children.into_iter().map(Some).collect();
        let paths = shape_slots(&slots, package.shape_elements);
        let slot = paths
            .get(index)
            .ok_or_else(|| write_error(part, "missing source shape"))?;
        element = element_at_path(slots[slot.position].as_mut().unwrap(), &slot.path)
            .ok_or_else(|| write_error(part, "missing source shape"))?
            .clone();
    }
    let body = match target {
        TextTarget::Body => element.child_mut("txBody"),
        TextTarget::TableCell { row, cell } => element
            .child_mut("graphic")
            .and_then(|graphic| graphic.child_mut("graphicData"))
            .and_then(|data| data.child_mut("tbl"))
            .and_then(|table| nth_child_mut(table, "tr", *row))
            .and_then(|row| nth_child_mut(row, "tc", *cell))
            .and_then(|cell| cell.child_mut("txBody")),
    };
    Ok(body
        .into_iter()
        .flat_map(|body| body.children_named("p"))
        .map(|paragraph| String::from_utf8(serialize_xml_fragment(paragraph)).unwrap())
        .collect())
}

/// A paragraph's markup with only its properties (`a:pPr`) kept: a template that gives a new
/// paragraph the source's paragraph properties but none of its runs, so new text takes no run
/// properties (language, links) from text it never held.
///
/// Shared with the PPTX edit crate; internal, not a stable API.
#[doc(hidden)]
pub fn paragraph_properties_template(xml: &str) -> Result<String, PptxError> {
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let mut paragraph = parse_xml(xml.as_bytes(), "paragraph", &mut budget)?;
    paragraph.children.retain(
        |child| matches!(child, XmlNode::Element(element) if element.local_name() == "pPr"),
    );
    Ok(String::from_utf8(serialize_xml_fragment(&paragraph)).unwrap())
}

fn table_cell_mut(element: &mut XmlElement, row: usize, cell: usize) -> Option<&mut XmlElement> {
    element
        .child_mut("graphic")
        .and_then(|graphic| graphic.child_mut("graphicData"))
        .and_then(|data| data.child_mut("tbl"))
        .and_then(|table| nth_child_mut(table, "tr", row))
        .and_then(|row| nth_child_mut(row, "tc", cell))
}

fn empty_table_runs(
    element: &mut XmlElement,
    text: &TextWrite,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> Vec<(usize, XmlElement)> {
    let TextTarget::TableCell { row, cell } = text.target else {
        return Vec::new();
    };
    let Some(body) = table_cell_mut(element, row, cell).and_then(|cell| cell.child_mut("txBody"))
    else {
        return Vec::new();
    };
    text.paragraphs
        .iter()
        .enumerate()
        .filter_map(|(index, paragraph)| {
            if !paragraph.rebuild || paragraph.runs.iter().any(|run| !run.text.is_empty()) {
                return None;
            }
            let source = body.children_named("p").nth(paragraph.source_index?)?;
            let mut run = source.children_named("r").next()?.clone();
            run.children.retain(
                |child| matches!(child, XmlNode::Element(element) if element.local_name() == "rPr"),
            );
            if let Some(style) = paragraph.runs.first() {
                if run.child("rPr").is_none() {
                    run.children.insert(
                        0,
                        XmlNode::Element(XmlElement::new(prefixes.drawing("rPr"))),
                    );
                }
                apply_run_properties(
                    run.child_mut("rPr").unwrap(),
                    &style.properties,
                    theme,
                    prefixes,
                );
            }
            let name = source.children_named("r").next()?.child("t")?.name.clone();
            run.children.push(XmlNode::Element(XmlElement::new(name)));
            Some((index, run))
        })
        .collect()
}

fn patch_table(
    element: &mut XmlElement,
    structure: &TableStructure,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    validate_table_structure(structure, part)?;
    let table = element
        .child_mut("graphic")
        .and_then(|graphic| graphic.child_mut("graphicData"))
        .and_then(|data| data.child_mut("tbl"))
        .ok_or_else(|| write_error(part, "table structure target is not a table"))?;
    let mut used: HashSet<String> = table
        .descendants_named("rowId")
        .into_iter()
        .chain(table.descendants_named("colId"))
        .chain(table.descendants_named("creationId"))
        .flat_map(|element| element.attributes.values())
        .cloned()
        .collect();
    let mut next_id = used
        .iter()
        .filter_map(|value| value.parse::<u64>().ok())
        .max()
        .unwrap_or(0);
    if let Some(properties) = &structure.properties {
        set_table_properties(table, properties, prefixes);
    }
    let original_rows: Vec<_> = table.children_named("tr").cloned().collect();
    let grid = table
        .child_mut("tblGrid")
        .ok_or_else(|| write_error(part, "table has no grid"))?;
    let originals: Vec<_> = grid.children_named("gridCol").cloned().collect();
    let source_columns = structure
        .columns
        .iter()
        .map(|column| column.ok_or_else(|| write_error(part, "table column has no source")))
        .collect::<Result<Vec<_>, _>>()?;
    let columns = structure
        .grid
        .iter()
        .zip(&source_columns)
        .zip(&structure.copied_columns)
        .map(|((width, source), copied)| {
            let mut column = originals
                .get(*source)
                .or(originals.last())
                .cloned()
                .ok_or_else(|| write_error(part, "table source grid column is out of range"))?;
            set_integer_attribute(&mut column, "w", *width);
            if *copied || *source >= originals.len() {
                fresh_table_ids(&mut column, &mut next_id, &mut used, part)?;
            }
            Ok(XmlNode::Element(column))
        })
        .collect::<Result<Vec<_>, PptxError>>()?;
    replace_children(grid, "gridCol", columns);
    let rows = structure
        .rows
        .iter()
        .map(|source| {
            let source_row = source
                .source_row
                .ok_or_else(|| write_error(part, "table row has no source"))?;
            let original = original_rows
                .get(source_row)
                .or(original_rows.last())
                .ok_or_else(|| write_error(part, "table source row is out of range"))?;
            let beyond = source_row >= original_rows.len();
            let mut row = original.clone();
            set_integer_attribute(&mut row, "h", source.height);
            let cells = source
                .cells
                .iter()
                .zip(&source_columns)
                .zip(&structure.copied_columns)
                .map(|((write, column), copied)| {
                    let mut cell = original
                        .children_named("tc")
                        .nth(*column)
                        .or(original.children_named("tc").last())
                        .cloned()
                        .ok_or_else(|| write_error(part, "table source cell is out of range"))?;
                    if (*copied || *column >= originals.len()) && !source.copied && !beyond {
                        fresh_table_ids(&mut cell, &mut next_id, &mut used, part)?;
                    }
                    apply_cell_write(&mut cell, write, prefixes, part)?;
                    Ok(XmlNode::Element(cell))
                })
                .collect::<Result<Vec<_>, PptxError>>()?;
            replace_children(&mut row, "tc", cells);
            if source.copied || beyond {
                fresh_table_ids(&mut row, &mut next_id, &mut used, part)?;
            }
            Ok(XmlNode::Element(row))
        })
        .collect::<Result<Vec<_>, PptxError>>()?;
    replace_children(table, "tr", rows);
    Ok(())
}

fn validate_table_structure(structure: &TableStructure, part: &str) -> Result<(), PptxError> {
    if structure.grid.is_empty()
        || structure.rows.is_empty()
        || structure.grid.len() != structure.columns.len()
        || structure.grid.len() != structure.copied_columns.len()
        || structure
            .rows
            .iter()
            .any(|row| row.cells.len() != structure.grid.len())
    {
        return Err(write_error(
            part,
            "table structure grid and cell counts must agree",
        ));
    }
    Ok(())
}

impl TableStructure {
    /// Whether any row or column copies another, so its cells' empty runs keep their formatting.
    pub fn has_copies(&self) -> bool {
        self.copied_columns.iter().any(|copied| *copied) || self.rows.iter().any(|row| row.copied)
    }
}

fn set_integer_attribute(element: &mut XmlElement, name: &str, value: i64) {
    if element
        .attribute(name)
        .and_then(|current| current.parse::<i64>().ok())
        != Some(value)
    {
        element.set_attribute(name, value.to_string());
    }
}

fn set_span_attribute(cell: &mut XmlElement, name: &str, value: u32) {
    let current = cell
        .attribute(name)
        .and_then(|value| value.parse::<u32>().ok())
        .unwrap_or(1);
    if current == value.max(1) {
        return;
    }
    if value <= 1 {
        cell.attributes.remove(name);
    } else {
        cell.set_attribute(name, value.to_string());
    }
}

fn set_flag_attribute(cell: &mut XmlElement, name: &str, value: bool) {
    let current = cell
        .attribute(name)
        .is_some_and(|value| matches!(value, "1" | "true"));
    if current == value {
        return;
    }
    if value {
        cell.set_attribute(name, "1");
    } else {
        cell.attributes.remove(name);
    }
}

const CELL_PROPERTY_ORDER: [&str; 15] = [
    "lnL",
    "lnR",
    "lnT",
    "lnB",
    "lnTlToBr",
    "lnBlToTr",
    "cell3D",
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
    "headers",
    "extLst",
];

fn insert_cell_property(properties: &mut XmlElement, element: XmlElement) {
    let rank = |name: &str| CELL_PROPERTY_ORDER.iter().position(|value| *value == name);
    let own = rank(element.local_name()).unwrap_or(CELL_PROPERTY_ORDER.len());
    let position = properties
        .children
        .iter()
        .position(|child| {
            matches!(child, XmlNode::Element(child)
                if rank(child.local_name()).is_some_and(|other| other > own))
        })
        .unwrap_or(properties.children.len());
    properties
        .children
        .insert(position, XmlNode::Element(element));
}

fn cell_properties_mut<'a>(cell: &'a mut XmlElement, prefixes: &Prefixes) -> &'a mut XmlElement {
    if cell.child("tcPr").is_none() {
        let at = cell
            .children
            .iter()
            .position(
                |child| matches!(child, XmlNode::Element(child) if child.local_name() == "extLst"),
            )
            .unwrap_or(cell.children.len());
        cell.children.insert(
            at,
            XmlNode::Element(XmlElement::new(prefixes.drawing("tcPr"))),
        );
    }
    cell.child_mut("tcPr").expect("tcPr ensured above")
}

fn apply_cell_write(
    cell: &mut XmlElement,
    write: &TableCellWrite,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    if let Some(span) = write.grid_span {
        set_span_attribute(cell, "gridSpan", span);
    }
    if let Some(span) = write.row_span {
        set_span_attribute(cell, "rowSpan", span);
    }
    if let Some(merged) = write.h_merge {
        set_flag_attribute(cell, "hMerge", merged);
    }
    if let Some(merged) = write.v_merge {
        set_flag_attribute(cell, "vMerge", merged);
    }
    let borders = [
        ("lnL", &write.borders.left),
        ("lnR", &write.borders.right),
        ("lnT", &write.borders.top),
        ("lnB", &write.borders.bottom),
    ];
    if let Some(properties) = cell.child_mut("tcPr") {
        for (name, cleared) in ["lnL", "lnT", "lnR", "lnB"].iter().zip(write.clear_borders) {
            if cleared {
                properties.children.retain(
                    |child| !matches!(child, XmlNode::Element(child) if child.local_name() == *name),
                );
            }
        }
    }
    if write.fill.is_none() && borders.iter().all(|(_, border)| border.is_none()) {
        return Ok(());
    }
    let properties = cell_properties_mut(cell, prefixes);
    for (name, border) in borders {
        let Some(border) = border else {
            continue;
        };
        let mut element = outline_element(border, prefixes);
        element.name = prefixes.drawing(name);
        properties.children.retain(
            |child| !matches!(child, XmlNode::Element(child) if child.local_name() == name),
        );
        insert_cell_property(properties, element);
    }
    if let Some(fill) = &write.fill {
        let element = fill_element(fill, prefixes, part)?;
        properties.children.retain(|child| {
            !matches!(child, XmlNode::Element(child) if FILL_ELEMENTS.contains(&child.local_name()))
        });
        insert_cell_property(properties, element);
    }
    Ok(())
}

fn set_table_properties(
    table: &mut XmlElement,
    properties: &crate::TableProperties,
    prefixes: &Prefixes,
) {
    if table.child("tblPr").is_none() {
        table.children.insert(
            0,
            XmlNode::Element(XmlElement::new(prefixes.drawing("tblPr"))),
        );
    }
    set_table_properties_on(
        table.child_mut("tblPr").expect("tblPr ensured above"),
        properties,
    );
}

fn table_add_element(
    add: &ShapeAdd,
    table: &TableAdd,
    next_shape_id: &mut Option<u32>,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    let structure = &table.structure;
    validate_table_structure(structure, part)?;
    if table.cells.len() != structure.rows.len() * structure.grid.len() {
        return Err(write_error(part, "table cells and grid must agree"));
    }
    let shape_id = alloc_shape_id(next_shape_id, part)?;
    let mut name = XmlElement::new(prefixes.presentation("cNvPr"))
        .with_attribute("id", shape_id.to_string())
        .with_attribute("name", add.name.clone());
    apply_alt_text(&mut name, &add.alt_text, prefixes);
    let non_visual = XmlElement::new(prefixes.presentation("nvGraphicFramePr"))
        .with_child(name)
        .with_child(
            XmlElement::new(prefixes.presentation("cNvGraphicFramePr")).with_child(
                XmlElement::new(prefixes.drawing("graphicFrameLocks")).with_attribute("noGrp", "1"),
            ),
        )
        .with_child(XmlElement::new(prefixes.presentation("nvPr")));
    let transform = XmlElement::new(prefixes.presentation("xfrm"))
        .with_child(
            XmlElement::new(prefixes.drawing("off"))
                .with_attribute("x", add.x.to_string())
                .with_attribute("y", add.y.to_string()),
        )
        .with_child(
            XmlElement::new(prefixes.drawing("ext"))
                .with_attribute("cx", add.width.to_string())
                .with_attribute("cy", add.height.to_string()),
        );
    let mut properties = XmlElement::new(prefixes.drawing("tblPr"));
    set_table_properties_on(&mut properties, &table.properties);
    if let Some(style) = &table.properties.style_id {
        properties = properties
            .with_child(XmlElement::new(prefixes.drawing("tableStyleId")).with_text(style.clone()));
    }
    let mut grid = XmlElement::new(prefixes.drawing("tblGrid"));
    for width in &structure.grid {
        grid = grid.with_child(
            XmlElement::new(prefixes.drawing("gridCol")).with_attribute("w", width.to_string()),
        );
    }
    let mut element = XmlElement::new(prefixes.drawing("tbl"))
        .with_child(properties)
        .with_child(grid);
    let columns = structure.grid.len();
    for (row_index, row) in structure.rows.iter().enumerate() {
        let mut row_element =
            XmlElement::new(prefixes.drawing("tr")).with_attribute("h", row.height.to_string());
        for (column, write) in row.cells.iter().enumerate() {
            let mut body = XmlElement::new(prefixes.drawing("txBody"))
                .with_child(XmlElement::new(prefixes.drawing("bodyPr")))
                .with_child(XmlElement::new(prefixes.drawing("lstStyle")));
            let paragraphs = &table.cells[row_index * columns + column];
            for paragraph in paragraphs {
                body = body.with_child(build_paragraph(paragraph, None, None, prefixes));
            }
            if paragraphs.is_empty() {
                body = body.with_child(XmlElement::new(prefixes.drawing("p")));
            }
            let mut cell = XmlElement::new(prefixes.drawing("tc"))
                .with_child(body)
                .with_child(XmlElement::new(prefixes.drawing("tcPr")));
            apply_cell_write(&mut cell, write, prefixes, part)?;
            row_element = row_element.with_child(cell);
        }
        element = element.with_child(row_element);
    }
    let graphic = XmlElement::new(prefixes.drawing("graphic")).with_child(
        XmlElement::new(prefixes.drawing("graphicData"))
            .with_attribute(
                "uri",
                "http://schemas.openxmlformats.org/drawingml/2006/table",
            )
            .with_child(element),
    );
    Ok(XmlElement::new(prefixes.presentation("graphicFrame"))
        .with_child(non_visual)
        .with_child(transform)
        .with_child(graphic))
}

fn set_table_properties_on(element: &mut XmlElement, properties: &crate::TableProperties) {
    for (name, value) in [
        ("firstRow", properties.first_row),
        ("lastRow", properties.last_row),
        ("firstCol", properties.first_col),
        ("lastCol", properties.last_col),
        ("bandRow", properties.band_row),
        ("bandCol", properties.band_col),
    ] {
        set_flag_attribute(element, name, value);
    }
}

const DECORATIVE_URI: &str = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";
const DECORATIVE_NS: &str = "http://schemas.microsoft.com/office/drawing/2017/decorative";

fn apply_alt_text(name: &mut XmlElement, alt: &AltTextWrite, prefixes: &Prefixes) {
    for (attribute, value) in [("title", &alt.title), ("descr", &alt.description)] {
        match value.as_deref().filter(|value| !value.is_empty()) {
            Some(value) => {
                if name.attribute(attribute) != Some(value) {
                    name.set_attribute(attribute, value.to_owned());
                }
            }
            None => {
                name.attributes.remove(attribute);
            }
        }
    }
    let marked = name.child("extLst").is_some_and(|list| {
        list.children_named("ext").any(|ext| {
            ext.attribute("uri") == Some(DECORATIVE_URI)
                && ext
                    .children_named("decorative")
                    .any(|value| matches!(value.attribute("val"), Some("1" | "true")))
        })
    });
    if marked == alt.decorative {
        return;
    }
    if let Some(list) = name.child_mut("extLst") {
        list.children.retain(|child| {
            !matches!(child, XmlNode::Element(ext)
                if ext.local_name() == "ext" && ext.attribute("uri") == Some(DECORATIVE_URI))
        });
        if !list
            .children
            .iter()
            .any(|child| matches!(child, XmlNode::Element(_)))
        {
            name.children.retain(
                |child| !matches!(child, XmlNode::Element(child) if child.local_name() == "extLst"),
            );
        }
    }
    if alt.decorative {
        let ext = XmlElement::new(prefixes.drawing("ext"))
            .with_attribute("uri", DECORATIVE_URI)
            .with_child(
                XmlElement::new("adec:decorative")
                    .with_attribute("xmlns:adec", DECORATIVE_NS)
                    .with_attribute("val", "1"),
            );
        match name.child_mut("extLst") {
            Some(list) => list.children.push(XmlNode::Element(ext)),
            None => name.children.push(XmlNode::Element(
                XmlElement::new(prefixes.drawing("extLst")).with_child(ext),
            )),
        }
    }
}

fn non_visual_name_mut(element: &mut XmlElement) -> Option<&mut XmlElement> {
    element
        .children
        .iter_mut()
        .find_map(|child| match child {
            XmlNode::Element(child)
                if matches!(
                    child.local_name(),
                    "nvSpPr" | "nvPicPr" | "nvGraphicFramePr" | "nvGrpSpPr" | "nvCxnSpPr"
                ) =>
            {
                Some(child)
            }
            _ => None,
        })
        .and_then(|child| child.child_mut("cNvPr"))
}

fn crop_element(crop: &crate::PictureCrop, prefixes: &Prefixes) -> XmlElement {
    let mut element = XmlElement::new(prefixes.drawing("srcRect"));
    for (name, value) in [
        ("l", crop.left),
        ("t", crop.top),
        ("r", crop.right),
        ("b", crop.bottom),
    ] {
        if value != 0 {
            element.set_attribute(name, value.to_string());
        }
    }
    element
}

fn set_picture_crop(
    element: &mut XmlElement,
    crop: &crate::PictureCrop,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    let fill = element
        .child_mut("blipFill")
        .ok_or_else(|| write_error(part, "picture has no blip fill"))?;
    let existing = fill.children.iter().position(
        |child| matches!(child, XmlNode::Element(child) if child.local_name() == "srcRect"),
    );
    if crop.is_whole() {
        if let Some(index) = existing {
            fill.children.remove(index);
        }
        return Ok(());
    }
    let replacement = XmlNode::Element(crop_element(crop, prefixes));
    match existing {
        Some(index) => fill.children[index] = replacement,
        None => {
            let at = fill
                .children
                .iter()
                .position(|child| {
                    matches!(child, XmlNode::Element(child) if matches!(child.local_name(), "tile" | "stretch"))
                })
                .unwrap_or(fill.children.len());
            fill.children.insert(at, replacement);
        }
    }
    Ok(())
}

fn add_picture_media(
    picture: &PictureAdd,
    slide_part_path: &str,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<String, PptxError> {
    let extension = image_extension(&picture.content_type)?;
    let written = sink
        .new_parts
        .iter()
        .find(|(path, bytes)| path.starts_with("ppt/media/") && *bytes == picture.media_bytes)
        .map(|(path, _)| path.clone())
        .or_else(|| {
            sink.package
                .media
                .iter()
                .find(|media| {
                    media.part_path.starts_with("ppt/media/")
                        && media.bytes == picture.media_bytes
                        && sink.package.part_bytes(&media.part_path).is_some()
                })
                .map(|media| media.part_path.clone())
        });
    let media_part_path = match written {
        Some(path) => path,
        None => {
            let path = next_media_part_path(sink.package, sink.new_parts.as_slice(), extension);
            sink.store(&path, picture.media_bytes.clone());
            ensure_media_content_type(sink, extension, &path, &picture.content_type, budget)?;
            path
        }
    };
    let relationships_path = slide_relationships_path(slide_part_path);
    let target = relative_target(slide_part_path, &media_part_path);
    add_relationship(
        sink,
        &relationships_path,
        IMAGE_RELATIONSHIP_TYPE,
        &target,
        budget,
    )
}

const VIDEO_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/video";
const AUDIO_RELATIONSHIP_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio";
const MEDIA_RELATIONSHIP_TYPE: &str =
    "http://schemas.microsoft.com/office/2007/relationships/media";
const P14_NAMESPACE: &str = "http://schemas.microsoft.com/office/powerpoint/2010/main";

/// The part name extension PowerPoint gives a video or audio type.
pub fn media_content_type_extension(content_type: &str) -> Option<&'static str> {
    match content_type {
        "video/mp4" => Some("mp4"),
        "video/webm" => Some("webm"),
        "video/x-m4v" => Some("m4v"),
        "video/quicktime" => Some("mov"),
        "audio/mpeg" => Some("mp3"),
        "audio/mp4" | "audio/x-m4a" => Some("m4a"),
        "audio/wav" | "audio/x-wav" => Some("wav"),
        "audio/ogg" => Some("ogg"),
        _ => None,
    }
}

fn p14_trim(start: Option<f64>, end: Option<f64>) -> Option<XmlElement> {
    let milliseconds = |value: f64| format!("{}", value.max(0.0).round() as u64);
    let start = start.filter(|value| *value > 0.0);
    let end = end.filter(|value| *value > 0.0);
    if start.is_none() && end.is_none() {
        return None;
    }
    let mut trim = XmlElement::new("p14:trim");
    if let Some(start) = start {
        trim.set_attribute("st", milliseconds(start));
    }
    if let Some(end) = end {
        trim.set_attribute("end", milliseconds(end));
    }
    Some(trim)
}

/// `p:nvPr` of a new media picture: its file element and `p14:media`, with the media part and
/// the relationships they name.
fn media_properties(
    media: &MediaAdd,
    slide_part_path: &str,
    prefixes: &Prefixes,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<XmlElement, PptxError> {
    let extension = media_content_type_extension(&media.content_type).ok_or_else(|| {
        write_error(
            "media",
            format!("unsupported media type {:?}", media.content_type),
        )
    })?;
    let existing: HashSet<String> = sink
        .package
        .parts
        .iter()
        .map(|part| part.path.clone())
        .chain(sink.new_parts.iter().map(|(path, _)| path.clone()))
        .collect();
    let written = sink
        .new_parts
        .iter()
        .find(|(path, bytes)| path.starts_with("ppt/media/media") && *bytes == media.bytes)
        .map(|(path, _)| path.clone());
    let part_path = match written {
        Some(path) => path,
        None => {
            let mut number = 1_u64;
            while existing.contains(&format!("ppt/media/media{number}.{extension}")) {
                number += 1;
            }
            let path = format!("ppt/media/media{number}.{extension}");
            sink.store(&path, media.bytes.clone());
            ensure_media_content_type(sink, extension, &path, &media.content_type, budget)?;
            path
        }
    };
    let relationships_path = slide_relationships_path(slide_part_path);
    let target = relative_target(slide_part_path, &part_path);
    let (file, file_type) = match media.kind {
        crate::MediaFileKind::Video => ("videoFile", VIDEO_RELATIONSHIP_TYPE),
        crate::MediaFileKind::Audio => ("audioFile", AUDIO_RELATIONSHIP_TYPE),
    };
    let link = add_relationship(sink, &relationships_path, file_type, &target, budget)?;
    let embed = add_relationship(
        sink,
        &relationships_path,
        MEDIA_RELATIONSHIP_TYPE,
        &target,
        budget,
    )?;
    let mut extension_media = XmlElement::new("p14:media")
        .with_attribute("xmlns:p14", P14_NAMESPACE)
        .with_attribute(prefixes.relationship("embed"), embed);
    if let Some(trim) = p14_trim(media.trim_start_ms, media.trim_end_ms) {
        extension_media = extension_media.with_child(trim);
    }
    Ok(XmlElement::new(prefixes.presentation("nvPr"))
        .with_child(
            XmlElement::new(prefixes.drawing(file))
                .with_attribute(prefixes.relationship("link"), link),
        )
        .with_child(
            XmlElement::new(prefixes.presentation("extLst")).with_child(
                XmlElement::new(prefixes.presentation("ext"))
                    .with_attribute("uri", crate::drawing::MEDIA_EXTENSION_URI)
                    .with_child(extension_media),
            ),
        ))
}

/// Sets or removes `p14:trim` on a media picture's `p14:media`.
fn set_media_trim(element: &mut XmlElement, start: Option<f64>, end: Option<f64>) {
    let Some(media) = element
        .child_mut("nvPicPr")
        .and_then(|names| names.child_mut("nvPr"))
        .and_then(|properties| properties.child_mut("extLst"))
        .and_then(|list| {
            list.children.iter_mut().find_map(|child| match child {
                XmlNode::Element(ext)
                    if ext.local_name() == "ext"
                        && ext.attribute("uri") == Some(crate::drawing::MEDIA_EXTENSION_URI) =>
                {
                    ext.child_mut("media")
                }
                _ => None,
            })
        })
    else {
        return;
    };
    let prefix = media
        .name
        .rsplit_once(':')
        .map_or(String::new(), |(prefix, _)| prefix.to_owned());
    media
        .children
        .retain(|child| !matches!(child, XmlNode::Element(child) if child.local_name() == "trim"));
    if let Some(mut trim) = p14_trim(start, end) {
        trim.name = qualified(&prefix, "trim");
        media.children.insert(0, XmlNode::Element(trim));
    }
}

fn replace_picture_media(
    element: &mut XmlElement,
    picture: &PictureAdd,
    prefixes: &Prefixes,
    part: &str,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let relationship_id = add_picture_media(picture, part, sink, budget)?;
    let blip = element
        .child_mut("blipFill")
        .and_then(|fill| fill.child_mut("blip"))
        .ok_or_else(|| write_error(part, "picture has no blip"))?;
    blip.attributes
        .retain(|name, _| !matches!(name.rsplit(':').next(), Some("embed" | "link")));
    blip.set_attribute(prefixes.relationship("embed"), relationship_id);
    blip.children.retain(
        |child| !matches!(child, XmlNode::Element(child) if child.local_name() == "extLst"),
    );
    Ok(())
}

fn fresh_table_ids(
    element: &mut XmlElement,
    next: &mut u64,
    used: &mut HashSet<String>,
    part: &str,
) -> Result<(), PptxError> {
    if matches!(element.local_name(), "rowId" | "colId" | "creationId") {
        for (key, value) in &mut element.attributes {
            if matches!(key.rsplit(':').next(), Some("val" | "id")) {
                loop {
                    *next = next
                        .checked_add(1)
                        .filter(|id| *id <= u64::from(u32::MAX))
                        .ok_or_else(|| write_error(part, "table identifier range exhausted"))?;
                    let candidate = if value.parse::<u64>().is_ok() {
                        next.to_string()
                    } else {
                        format!("{{FFFFFFFF-FFFF-4FFF-8FFF-{:012X}}}", *next)
                    };
                    if used.insert(candidate.clone()) {
                        *value = candidate;
                        break;
                    }
                }
            }
        }
    }
    for child in &mut element.children {
        if let XmlNode::Element(child) = child {
            fresh_table_ids(child, next, used, part)?;
        }
    }
    Ok(())
}

fn replace_children(parent: &mut XmlElement, local: &str, replacements: Vec<XmlNode>) {
    let at = parent
        .children
        .iter()
        .position(
            |child| matches!(child, XmlNode::Element(element) if element.local_name() == local),
        )
        .unwrap_or(parent.children.len());
    parent.children.retain(
        |child| !matches!(child, XmlNode::Element(element) if element.local_name() == local),
    );
    parent.children.splice(at..at, replacements);
}

fn patch_text(
    element: &mut XmlElement,
    text: &TextWrite,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
    part: &str,
) -> Result<(), PptxError> {
    let body = match &text.target {
        TextTarget::Body => element.child_mut("txBody"),
        TextTarget::TableCell { row, cell } => element
            .child_mut("graphic")
            .and_then(|graphic| graphic.child_mut("graphicData"))
            .and_then(|data| data.child_mut("tbl"))
            .and_then(|table| nth_child_mut(table, "tr", *row))
            .and_then(|table_row| nth_child_mut(table_row, "tc", *cell))
            .and_then(|table_cell| table_cell.child_mut("txBody")),
    };
    let body = body.ok_or_else(|| write_error(part, "text target has no body"))?;
    if let Some(TextAutofit::Normal {
        font_scale,
        line_space_reduction,
    }) = &text.autofit
    {
        if body.child("bodyPr").is_none() {
            body.children.insert(
                0,
                XmlNode::Element(XmlElement::new(prefixes.drawing("bodyPr"))),
            );
        }
        let properties = body.child_mut("bodyPr").unwrap();
        if properties.child("normAutofit").is_none() {
            let position = properties.children.iter().position(|child| {
                matches!(child, XmlNode::Element(element) if matches!(element.local_name(), "scene3d" | "sp3d" | "flatTx" | "extLst"))
            }).unwrap_or(properties.children.len());
            properties.children.insert(
                position,
                XmlNode::Element(XmlElement::new(prefixes.drawing("normAutofit"))),
            );
        }
        let autofit = properties.child_mut("normAutofit").unwrap();
        if let Some(scale) = font_scale {
            autofit.set_attribute("fontScale", format_fixed(scale * 100_000.0));
        }
        if let Some(reduction) = line_space_reduction {
            autofit.set_attribute("lnSpcReduction", format_fixed(reduction * 100_000.0));
        }
    }
    rebuild_paragraphs(body, &text.paragraphs, theme, prefixes)?;
    Ok(())
}

fn nth_child_mut<'a>(
    parent: &'a mut XmlElement,
    local: &str,
    index: usize,
) -> Option<&'a mut XmlElement> {
    parent
        .children
        .iter_mut()
        .filter_map(|child| match child {
            XmlNode::Element(element) if element.local_name() == local => Some(element),
            _ => None,
        })
        .nth(index)
}

fn rebuild_paragraphs(
    body: &mut XmlElement,
    paragraphs: &[ParagraphWrite],
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> Result<(), PptxError> {
    let mut preamble = Vec::new();
    let mut originals: Vec<XmlElement> = Vec::new();
    for child in std::mem::take(&mut body.children) {
        match child {
            XmlNode::Element(element) if element.local_name() == "p" => {
                originals.push(element);
            }
            XmlNode::Text(text) if text.trim().is_empty() => {}
            other => preamble.push(other),
        }
    }
    let mut children = preamble;
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    for paragraph in paragraphs {
        let source = if let Some(first) = paragraph.source_paragraphs.first() {
            first
                .as_ref()
                .map(|xml| parse_xml(xml.as_bytes(), "paragraph", &mut budget))
                .transpose()?
        } else if let Some(xml) = &paragraph.preserved_xml {
            Some(parse_xml(xml.as_bytes(), "paragraph", &mut budget)?)
        } else {
            paragraph
                .source_index
                .and_then(|index| originals.get(index).cloned())
        };
        let mut source = source;
        for xml in paragraph.source_paragraphs.iter().skip(1) {
            let source = source.get_or_insert_with(|| XmlElement::new(prefixes.drawing("p")));
            if let Some(xml) = xml {
                let next = parse_xml(xml.as_bytes(), "paragraph", &mut budget)?;
                if next.child("endParaRPr").is_some() {
                    source.children.retain(|child| {
                        !matches!(child, XmlNode::Element(element) if element.local_name() == "endParaRPr")
                    });
                }
                source.children.extend(
                    next.child_elements()
                        .filter(|child| {
                            is_run_element(child.local_name()) || child.local_name() == "endParaRPr"
                        })
                        .cloned()
                        .map(XmlNode::Element),
                );
            }
        }
        let element = match source {
            Some(element) if !paragraph.rebuild => element,
            source => build_paragraph(paragraph, source, theme, prefixes),
        };
        children.push(XmlNode::Element(element));
    }
    if children
        .iter()
        .all(|child| !matches!(child, XmlNode::Element(element) if element.local_name() == "p"))
    {
        children.push(XmlNode::Element(XmlElement::new(prefixes.drawing("p"))));
    }
    body.children = children;
    Ok(())
}

fn is_run_element(local: &str) -> bool {
    matches!(local, "r" | "br" | "fld")
}

/// One piece of the paragraph's target text: a line break or a styled span.
struct RunSegment<'a> {
    line_break: bool,
    text: &'a str,
    properties: &'a RunProperties,
    link: Option<&'a LinkWrite>,
}

fn run_segments(runs: &[RunWrite]) -> Vec<RunSegment<'_>> {
    let mut segments = Vec::new();
    for run in runs {
        for (index, piece) in run.text.split('\n').enumerate() {
            if index > 0 {
                segments.push(RunSegment {
                    line_break: true,
                    text: "",
                    properties: &run.properties,
                    link: None,
                });
            }
            if !piece.is_empty() {
                segments.push(RunSegment {
                    line_break: false,
                    text: piece,
                    properties: &run.properties,
                    link: run.link.as_ref(),
                });
            }
        }
    }
    segments
}

/// Whether the source run properties already carry the link the segment asks for.
fn link_matches(
    source: Option<&XmlElement>,
    link: Option<&LinkWrite>,
    prefixes: &Prefixes,
) -> bool {
    let current = source.and_then(|properties| properties.child("hlinkClick"));
    match link {
        None => true,
        Some(LinkWrite::Remove) => current.is_none(),
        Some(link) => {
            let slide = matches!(link, LinkWrite::Slide(_));
            current
                .zip(prefixes.links.get(link))
                .is_some_and(|(element, id)| {
                    element.attribute(&prefixes.relationship("id")) == Some(id.as_str())
                        && (element.attribute("action") == Some(SLIDE_JUMP_ACTION)) == slide
                })
        }
    }
}

/// Writes the segment's link onto run properties; a target the part cannot
/// reach removes the link.
fn apply_link(base: &mut XmlElement, link: Option<&LinkWrite>, prefixes: &Prefixes) {
    let Some(link) = link else {
        return;
    };
    let position = base.children.iter().position(
        |child| matches!(child, XmlNode::Element(element) if element.local_name() == "hlinkClick"),
    );
    let mut previous = None;
    base.children.retain_mut(|child| match child {
        XmlNode::Element(element) if element.local_name() == "hlinkClick" => {
            previous.get_or_insert_with(|| std::mem::replace(element, XmlElement::new("")));
            false
        }
        _ => true,
    });
    let Some(id) = prefixes.links.get(link) else {
        return;
    };
    let mut element = previous.unwrap_or_else(|| XmlElement::new(prefixes.drawing("hlinkClick")));
    element.set_attribute(prefixes.relationship("id"), id.clone());
    if matches!(link, LinkWrite::Slide(_)) {
        element.set_attribute("action", SLIDE_JUMP_ACTION);
    } else {
        element.attributes.remove("action");
    }
    let position = position.unwrap_or_else(|| {
        base.children
            .iter()
            .position(|child| {
                matches!(child, XmlNode::Element(element)
                    if matches!(element.local_name(), "hlinkMouseOver" | "rtl" | "extLst"))
            })
            .unwrap_or(base.children.len())
    });
    base.children
        .insert(position.min(base.children.len()), XmlNode::Element(element));
}

/// Matches text and modeled styling against a source run.
fn segment_matches(
    element: &XmlElement,
    segment: &RunSegment<'_>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> bool {
    if element.local_name() == "br" {
        return segment.line_break;
    }
    if segment.line_break {
        return false;
    }
    let text = element
        .child("t")
        .map(XmlElement::text_content)
        .unwrap_or_default();
    if text != segment.text {
        return false;
    }
    let source = parse_run_properties(element.child("rPr"));
    let target = segment.properties;
    source.baseline_pct == target.baseline_pct
        && source.bold == target.bold
        && source.italic == target.italic
        && source.font_size_pt == target.font_size_pt
        && source.spacing_pt == target.spacing_pt
        && source.kern_pt == target.kern_pt
        && source.underline == target.underline
        && source.strike == target.strike
        && source.caps == target.caps
        && source.font_family == target.font_family
        && target
            .east_asian_font_family
            .as_ref()
            .is_none_or(|ea| source.east_asian_font_family.as_ref() == Some(ea))
        && resolve_color_value_to_hex_with_theme(source.color.as_ref(), theme)
            == resolve_color_value_to_hex_with_theme(target.color.as_ref(), theme)
        && resolve_color_value_to_hex_with_theme(source.highlight.as_ref(), theme)
            == resolve_color_value_to_hex_with_theme(target.highlight.as_ref(), theme)
        && link_matches(element.child("rPr"), segment.link, prefixes)
}

fn build_paragraph(
    write: &ParagraphWrite,
    source: Option<XmlElement>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> XmlElement {
    let (mut paragraph, source_runs) = match source {
        Some(mut element) => {
            let mut runs = Vec::new();
            let mut kept = Vec::new();
            for child in std::mem::take(&mut element.children) {
                match child {
                    XmlNode::Element(child) if is_run_element(child.local_name()) => {
                        runs.push(child);
                    }
                    XmlNode::Text(text) if text.trim().is_empty() => {}
                    other => kept.push(other),
                }
            }
            element.children = kept;
            (element, runs)
        }
        None => (XmlElement::new(prefixes.drawing("p")), Vec::new()),
    };
    let fresh = write.source_index.is_none();
    if write.properties_changed || fresh {
        apply_paragraph_properties(&mut paragraph, write, prefixes);
    }
    let segments = run_segments(&write.runs);
    let mut front = 0;
    let mut back = 0;
    while front < source_runs.len()
        && front < segments.len()
        && segment_matches(&source_runs[front], &segments[front], theme, prefixes)
    {
        let steals = front + 1 < source_runs.len() - back
            && segment_matches(&source_runs[front + 1], &segments[front], theme, prefixes)
            && source_span_len(&source_runs, front + 1..source_runs.len() - back)
                > target_span_len(&segments, front + 1..segments.len() - back);
        if steals {
            break;
        }
        front += 1;
    }
    while back < source_runs.len() - front
        && back < segments.len() - front
        && segment_matches(
            &source_runs[source_runs.len() - 1 - back],
            &segments[segments.len() - 1 - back],
            theme,
            prefixes,
        )
    {
        let src = source_runs.len() - 1 - back;
        let seg = segments.len() - 1 - back;
        let steals = src > front
            && segment_matches(&source_runs[src - 1], &segments[seg], theme, prefixes)
            && source_span_len(&source_runs, front..src) > target_span_len(&segments, front..seg);
        if steals {
            break;
        }
        back += 1;
    }
    let tail_start = source_runs.len() - back;
    let rebuilt = span_elements(
        &segments[front..segments.len() - back],
        &source_runs,
        front..tail_start,
        theme,
        prefixes,
    );
    let mut runs: Vec<XmlNode> = Vec::with_capacity(segments.len());
    let mut source_runs = source_runs.into_iter();
    for element in source_runs.by_ref().take(front) {
        runs.push(XmlNode::Element(element));
    }
    runs.extend(rebuilt);
    for element in source_runs.skip(tail_start - front) {
        runs.push(XmlNode::Element(element));
    }
    let position = paragraph
        .children
        .iter()
        .position(|child| {
            matches!(child, XmlNode::Element(element) if element.local_name() == "endParaRPr")
        })
        .unwrap_or(paragraph.children.len());
    paragraph.children.splice(position..position, runs);
    paragraph
}

/// Target slice rebuilt onto one source run.
struct TargetRange {
    end: usize,
    source: usize,
    /// Source text kept unchanged, in order.
    verbatim: bool,
    /// Intact `a:fld` kept as a field.
    field: bool,
}

/// Rebuilds the span onto source runs, preserving unmodeled markup.
fn span_elements(
    segments: &[RunSegment<'_>],
    source_runs: &[XmlElement],
    span: Range<usize>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> Vec<XmlNode> {
    if source_runs.is_empty() {
        return segments
            .iter()
            .map(|segment| XmlNode::Element(segment_element(segment, None, theme, prefixes)))
            .collect();
    }
    let ranges = align_span(segments, source_runs, span);
    let mut output = Vec::new();
    let mut last_source = None;
    let mut offset = 0;
    let mut range_index = 0;
    let mut range_start = 0;
    for segment in segments {
        let mut remaining = segment.text;
        loop {
            while ranges[range_index].end <= offset {
                range_start = ranges[range_index].end;
                range_index += 1;
            }
            let range = &ranges[range_index];
            let source = &source_runs[range.source];
            if segment.line_break {
                let template = if source.local_name() == "br"
                    || source
                        .child("rPr")
                        .is_some_and(|properties| properties.child("gradFill").is_some())
                {
                    source.child("rPr")
                } else {
                    None
                };
                output.push(XmlNode::Element(segment_element(
                    segment, template, theme, prefixes,
                )));
                last_source = None;
                offset += 1;
                break;
            }
            let length = remaining.len().min(range.end - offset);
            let piece = RunSegment {
                text: &remaining[..length],
                ..*segment
            };
            let element = if range.field && offset == range_start && offset + length == range.end {
                field_element(source, &piece, theme, prefixes)
            } else {
                segment_element(&piece, source.child("rPr"), theme, prefixes)
            };
            let previous = output.last_mut().and_then(|node| match node {
                XmlNode::Element(previous)
                    if last_source == Some(range.source)
                        && previous.local_name() == "r"
                        && element.local_name() == "r"
                        && previous.child("rPr") == element.child("rPr") =>
                {
                    previous.child_mut("t")
                }
                _ => None,
            });
            if let Some(previous) = previous {
                previous.children.push(XmlNode::Text(piece.text.to_owned()));
            } else {
                output.push(XmlNode::Element(element));
            }
            last_source = Some(range.source);
            offset += length;
            remaining = &remaining[length..];
            if remaining.is_empty() {
                break;
            }
        }
    }
    output
}

fn run_text(run: &XmlElement) -> String {
    if run.local_name() == "br" {
        return "\n".to_owned();
    }
    run.child("t")
        .map(XmlElement::text_content)
        .unwrap_or_default()
}

fn segment_text<'a>(segment: &RunSegment<'a>) -> &'a str {
    if segment.line_break {
        "\n"
    } else {
        segment.text
    }
}

fn source_span_len(runs: &[XmlElement], span: Range<usize>) -> usize {
    runs[span].iter().map(|run| run_text(run).len()).sum()
}

fn target_span_len(segments: &[RunSegment<'_>], span: Range<usize>) -> usize {
    segments[span]
        .iter()
        .map(|segment| segment_text(segment).len())
        .sum()
}

fn push_range(ranges: &mut Vec<TargetRange>, end: usize, source: usize, verbatim: bool) {
    if end <= ranges.last().map_or(0, |last| last.end) {
        return;
    }
    match ranges.last_mut() {
        Some(last) if last.source == source && last.verbatim == verbatim => last.end = end,
        _ => ranges.push(TargetRange {
            end,
            source,
            verbatim,
            field: false,
        }),
    }
}

fn align_span(
    segments: &[RunSegment<'_>],
    source_runs: &[XmlElement],
    span: Range<usize>,
) -> Vec<TargetRange> {
    let runs = &source_runs[span.clone()];
    let mut source_text = String::new();
    let mut source_ends = Vec::with_capacity(runs.len());
    for run in runs {
        source_text.push_str(&run_text(run));
        source_ends.push(source_text.len());
    }
    let target_text: String = segments.iter().map(segment_text).collect();
    let run_at = |offset: usize| {
        span.start
            + source_ends
                .iter()
                .position(|&end| end > offset)
                .unwrap_or(source_ends.len().saturating_sub(1))
    };
    let prefix: usize = source_text
        .chars()
        .zip(target_text.chars())
        .take_while(|(left, right)| left == right)
        .map(|(value, _)| value.len_utf8())
        .sum();
    let suffix: usize = source_text[prefix..]
        .chars()
        .rev()
        .zip(target_text[prefix..].chars().rev())
        .take_while(|(left, right)| left == right)
        .map(|(value, _)| value.len_utf8())
        .sum();
    let source_end = source_text.len() - suffix;
    let target_end = target_text.len() - suffix;

    let mut ranges: Vec<TargetRange> = Vec::new();
    for (index, &end) in source_ends.iter().enumerate() {
        push_range(&mut ranges, end.min(prefix), span.start + index, true);
    }
    let seed = span.start.saturating_sub(1);
    let (mut source_offset, mut target_offset) = (prefix, prefix);
    let mut replaced: Option<usize> = None;
    for op in char_diff(
        &source_text[prefix..source_end],
        &target_text[prefix..target_end],
    ) {
        match op {
            DiffOp::Match(length) => {
                let mut done = 0;
                while done < length {
                    let run = run_at(source_offset + done);
                    let piece =
                        (source_ends[run - span.start] - (source_offset + done)).min(length - done);
                    push_range(&mut ranges, target_offset + done + piece, run, true);
                    done += piece;
                }
                source_offset += length;
                target_offset += length;
                replaced = None;
            }
            DiffOp::Delete(length) => {
                if replaced.is_none() {
                    replaced = Some(run_at(source_offset));
                }
                source_offset += length;
            }
            DiffOp::Insert(length) => {
                let source = replaced
                    .take()
                    .or_else(|| ranges.last().map(|range| range.source))
                    .unwrap_or(seed);
                push_range(&mut ranges, target_offset + length, source, false);
                target_offset += length;
            }
        }
    }
    for (index, &end) in source_ends.iter().enumerate() {
        if end > source_end {
            push_range(
                &mut ranges,
                target_end + end - source_end,
                span.start + index,
                true,
            );
        }
    }
    let mut kept = vec![false; runs.len()];
    for range in &ranges {
        if range.verbatim {
            kept[range.source - span.start] = true;
        }
    }
    for field_idx in 0..runs.len() {
        if runs[field_idx].local_name() != "fld" || kept[field_idx] {
            continue;
        }
        let field_text = run_text(&runs[field_idx]);
        if field_text.is_empty() {
            continue;
        }
        let mut donor: Option<usize> = None;
        for candidate in [
            field_idx.checked_sub(1),
            field_idx.checked_add(1).filter(|next| *next < runs.len()),
        ]
        .into_iter()
        .flatten()
        {
            if runs[candidate].local_name() == "r"
                && kept[candidate]
                && run_text(&runs[candidate]) == field_text
            {
                donor = Some(candidate);
                break;
            }
        }
        if let Some(donor) = donor {
            for range in &mut ranges {
                if range.verbatim && range.source == span.start + donor {
                    range.source = span.start + field_idx;
                }
            }
            kept[donor] = false;
            kept[field_idx] = true;
        }
    }

    let mut verbatim_ranges = vec![0usize; runs.len()];
    for range in ranges.iter().filter(|range| range.verbatim) {
        verbatim_ranges[range.source - span.start] += 1;
    }
    let mut merged: Vec<TargetRange> = Vec::with_capacity(ranges.len());
    let mut start = 0;
    for mut range in ranges {
        range.field = range.verbatim && {
            let relative = range.source - span.start;
            let run_start = relative
                .checked_sub(1)
                .map_or(0, |previous| source_ends[previous]);
            runs[relative].local_name() == "fld"
                && verbatim_ranges[relative] == 1
                && range.end - start == source_ends[relative] - run_start
        };
        start = range.end;
        match merged.last_mut() {
            Some(last) if last.source == range.source && !last.field && !range.field => {
                last.end = range.end
            }
            _ => merged.push(range),
        }
    }
    merged
}

/// Diff step in bytes.
enum DiffOp {
    Match(usize),
    Delete(usize),
    Insert(usize),
}

const DIFF_CELL_LIMIT: usize = 1 << 20;

fn push_op(ops: &mut Vec<DiffOp>, op: DiffOp) {
    match (ops.last_mut(), op) {
        (Some(DiffOp::Match(last)), DiffOp::Match(length))
        | (Some(DiffOp::Delete(last)), DiffOp::Delete(length))
        | (Some(DiffOp::Insert(last)), DiffOp::Insert(length)) => *last += length,
        (_, op) => ops.push(op),
    }
}

/// LCS alignment; ties delete first, oversized counts as replacement.
fn char_diff(source: &str, target: &str) -> Vec<DiffOp> {
    let source_chars: Vec<char> = source.chars().collect();
    let target_chars: Vec<char> = target.chars().collect();
    let (rows, columns) = (source_chars.len(), target_chars.len());
    let mut ops = Vec::new();
    if rows == 0 || columns == 0 || rows.saturating_mul(columns) > DIFF_CELL_LIMIT {
        if rows > 0 {
            push_op(&mut ops, DiffOp::Delete(source.len()));
        }
        if columns > 0 {
            push_op(&mut ops, DiffOp::Insert(target.len()));
        }
        return ops;
    }
    let width = columns + 1;
    let mut table = vec![0u16; (rows + 1) * width];
    for row in (0..rows).rev() {
        for column in (0..columns).rev() {
            table[row * width + column] = if source_chars[row] == target_chars[column] {
                table[(row + 1) * width + column + 1] + 1
            } else {
                table[(row + 1) * width + column].max(table[row * width + column + 1])
            };
        }
    }
    let (mut row, mut column) = (0, 0);
    while row < rows && column < columns {
        if source_chars[row] == target_chars[column] {
            push_op(&mut ops, DiffOp::Match(source_chars[row].len_utf8()));
            row += 1;
            column += 1;
        } else if table[(row + 1) * width + column] >= table[row * width + column + 1] {
            push_op(&mut ops, DiffOp::Delete(source_chars[row].len_utf8()));
            row += 1;
        } else {
            push_op(&mut ops, DiffOp::Insert(target_chars[column].len_utf8()));
            column += 1;
        }
    }
    for value in &source_chars[row..] {
        push_op(&mut ops, DiffOp::Delete(value.len_utf8()));
    }
    for value in &target_chars[column..] {
        push_op(&mut ops, DiffOp::Insert(value.len_utf8()));
    }
    ops
}

fn segment_properties(
    segment: &RunSegment<'_>,
    template: Option<&XmlElement>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> Option<XmlElement> {
    match template {
        Some(template) => {
            let mut base = template.clone();
            apply_run_properties(&mut base, segment.properties, theme, prefixes);
            apply_link(&mut base, segment.link, prefixes);
            Some(base)
        }
        None => {
            let base = run_properties_element(segment.properties, prefixes);
            match segment
                .link
                .filter(|link| prefixes.links.contains_key(*link))
            {
                Some(link) => {
                    let mut base = base.unwrap_or_else(|| XmlElement::new(prefixes.drawing("rPr")));
                    apply_link(&mut base, Some(link), prefixes);
                    Some(base)
                }
                None => base,
            }
        }
    }
}

fn segment_element(
    segment: &RunSegment<'_>,
    template: Option<&XmlElement>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> XmlElement {
    let mut element =
        XmlElement::new(prefixes.drawing(if segment.line_break { "br" } else { "r" }));
    if let Some(properties) = segment_properties(segment, template, theme, prefixes) {
        element = element.with_child(properties);
    }
    if segment.line_break {
        element
    } else {
        element.with_child(XmlElement::new(prefixes.drawing("t")).with_text(segment.text))
    }
}

/// Intact `a:fld` keeps its binding.
fn field_element(
    source: &XmlElement,
    segment: &RunSegment<'_>,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) -> XmlElement {
    let mut element = XmlElement::new(source.name.clone());
    element.attributes = source.attributes.clone();
    if let Some(properties) = segment_properties(segment, source.child("rPr"), theme, prefixes) {
        element.children.push(XmlNode::Element(properties));
    }
    element.children.extend(
        source
            .child_elements()
            .filter(|child| !matches!(child.local_name(), "rPr" | "t"))
            .cloned()
            .map(XmlNode::Element),
    );
    element.children.push(XmlNode::Element(
        XmlElement::new(prefixes.drawing("t")).with_text(segment.text),
    ));
    element
}

/// What follows `a:highlight` in `a:rPr`.
const POST_HIGHLIGHT_ELEMENTS: [&str; 12] = [
    "uLnTx",
    "uLn",
    "uFillTx",
    "uFill",
    "latin",
    "ea",
    "cs",
    "sym",
    "hlinkClick",
    "hlinkMouseOver",
    "rtl",
    "extLst",
];

fn highlight_element(color: Option<&ColorValue>, prefixes: &Prefixes) -> Option<XmlElement> {
    color
        .and_then(|color| color_element(color, prefixes))
        .map(|color| XmlElement::new(prefixes.drawing("highlight")).with_child(color))
}

const POST_LATIN_ELEMENTS: [&str; 7] = [
    "ea",
    "cs",
    "sym",
    "hlinkClick",
    "hlinkMouseOver",
    "rtl",
    "extLst",
];

fn is_flattened_colour_snapshot(
    authored: Option<&ColorValue>,
    requested: Option<&ColorValue>,
    theme: Option<&Theme>,
) -> bool {
    let (Some(authored), Some(requested)) = (authored, requested) else {
        return false;
    };
    if !requested.transforms.is_empty()
        || requested.theme_color.is_some()
        || requested.theme_tint.is_some()
        || requested.theme_shade.is_some()
        || requested.auto.is_some()
        || requested.luminance_modulation.is_some()
        || requested.luminance_offset.is_some()
        || requested.saturation_modulation.is_some()
    {
        return false;
    }
    if requested.alpha.is_some()
        && ooxml_drawingml::resolve_color_value_alpha(requested)
            != ooxml_drawingml::resolve_color_value_alpha(authored)
    {
        return false;
    }
    resolve_color_value_to_hex_with_theme(Some(authored), theme)
        .zip(requested.rgb.as_deref())
        .is_some_and(|(hex, rgb)| rgb.eq_ignore_ascii_case(&hex[1..]))
}

/// Updates modeled styling while preserving unmodeled XML.
fn apply_run_properties(
    base: &mut XmlElement,
    properties: &RunProperties,
    theme: Option<&Theme>,
    prefixes: &Prefixes,
) {
    match properties.font_size_pt {
        Some(size) => base.set_attribute("sz", format_fixed(size * 100.0)),
        None => {
            base.attributes.remove("sz");
        }
    }
    match properties.spacing_pt {
        Some(spacing) => base.set_attribute("spc", format_fixed(spacing * 100.0)),
        None => {
            base.attributes.remove("spc");
        }
    }
    match properties.kern_pt {
        Some(kern) => base.set_attribute("kern", format_fixed(kern * 100.0)),
        None => {
            base.attributes.remove("kern");
        }
    }
    match properties.baseline_pct {
        Some(baseline) => base.set_attribute("baseline", format_fixed(baseline * 1000.0)),
        None => {
            base.attributes.remove("baseline");
        }
    }
    match properties.caps {
        Some(caps) => base.set_attribute("cap", caps.as_attribute()),
        None => {
            base.attributes.remove("cap");
        }
    }
    let toggles = [("b", properties.bold), ("i", properties.italic)];
    for (name, value) in toggles {
        match value {
            Some(value) => base.set_attribute(name, if value { "1" } else { "0" }),
            None => {
                base.attributes.remove(name);
            }
        }
    }
    match &properties.underline {
        Some(underline) => base.set_attribute("u", underline.clone()),
        None => {
            base.attributes.remove("u");
        }
    }
    match &properties.strike {
        Some(strike) => base.set_attribute("strike", strike.clone()),
        None => {
            base.attributes.remove("strike");
        }
    }
    let authored = parse_run_properties(Some(base)).color;
    let keeps_fill = authored == properties.color
        || is_flattened_colour_snapshot(authored.as_ref(), properties.color.as_ref(), theme);
    // A colour write replaces the whole fill choice; clearing the colour only
    // drops an explicit solidFill so an unmodeled noFill/gradFill survives.
    let removed_fills: &[&str] = if keeps_fill {
        &[]
    } else if properties.color.is_some() {
        &FILL_ELEMENTS
    } else {
        &["solidFill"]
    };
    base.children.retain(|child| {
        !matches!(
            child,
            XmlNode::Element(element) if removed_fills.contains(&element.local_name())
        )
    });
    if let Some(color) = properties
        .color
        .as_ref()
        .filter(|_| !keeps_fill)
        .and_then(|color| color_element(color, prefixes))
    {
        let position = base
            .children
            .iter()
            .position(
                |child| !matches!(child, XmlNode::Element(element) if element.local_name() == "ln"),
            )
            .unwrap_or(base.children.len());
        base.children.insert(
            position,
            XmlNode::Element(XmlElement::new(prefixes.drawing("solidFill")).with_child(color)),
        );
    }
    let authored_highlight = parse_run_properties(Some(base)).highlight;
    let keeps_highlight = authored_highlight == properties.highlight
        || is_flattened_colour_snapshot(
            authored_highlight.as_ref(),
            properties.highlight.as_ref(),
            theme,
        );
    if !keeps_highlight {
        base.children.retain(|child| {
            !matches!(child, XmlNode::Element(element) if element.local_name() == "highlight")
        });
        if let Some(element) = highlight_element(properties.highlight.as_ref(), prefixes) {
            let position = base
                .children
                .iter()
                .position(|child| {
                    matches!(child, XmlNode::Element(element)
                        if POST_HIGHLIGHT_ELEMENTS.contains(&element.local_name()))
                })
                .unwrap_or(base.children.len());
            base.children.insert(position, XmlNode::Element(element));
        }
    }
    if let Some(family) = &properties.font_family {
        set_typeface_child(base, "latin", family, &POST_LATIN_ELEMENTS, prefixes);
    } else {
        base.children.retain(|child| {
            !matches!(
                child,
                XmlNode::Element(element) if element.local_name() == "latin"
            )
        });
    }
    if let Some(family) = &properties.east_asian_font_family {
        set_typeface_child(base, "ea", family, &POST_LATIN_ELEMENTS[1..], prefixes);
    }
}

fn set_typeface_child(
    base: &mut XmlElement,
    local_name: &str,
    family: &str,
    post_elements: &[&str],
    prefixes: &Prefixes,
) {
    if let Some(existing) = base.child_mut(local_name) {
        if existing.attribute("typeface") != Some(family) {
            // panose, pitchFamily and charset describe the old face.
            existing
                .attributes
                .retain(|name, _| name == "xmlns" || name.starts_with("xmlns:"));
            existing.set_attribute("typeface", family.to_owned());
        }
    } else {
        let position = base
            .children
            .iter()
            .position(|child| {
                matches!(
                    child,
                    XmlNode::Element(element) if post_elements.contains(&element.local_name())
                )
            })
            .unwrap_or(base.children.len());
        base.children.insert(
            position,
            XmlNode::Element(
                XmlElement::new(prefixes.drawing(local_name))
                    .with_attribute("typeface", family.to_owned()),
            ),
        );
    }
}

fn apply_paragraph_properties(
    paragraph: &mut XmlElement,
    write: &ParagraphWrite,
    prefixes: &Prefixes,
) {
    let needs_properties = write.alignment.is_some()
        || write.level > 0
        || write.bullet.is_some()
        || write.bullet_font.is_some()
        || write.margin_left.is_some()
        || write.indent.is_some()
        || write.line_spacing.is_some()
        || write.space_before.is_some()
        || write.space_after.is_some();
    if paragraph.child_mut("pPr").is_none() {
        if !needs_properties {
            return;
        }
        paragraph.children.insert(
            0,
            XmlNode::Element(XmlElement::new(prefixes.drawing("pPr"))),
        );
    }
    let properties = paragraph.child_mut("pPr").expect("ensured above");
    match &write.alignment {
        Some(alignment) => properties.set_attribute("algn", alignment.clone()),
        None => {
            properties.attributes.remove("algn");
        }
    }
    if write.level > 0 {
        properties.set_attribute("lvl", write.level.to_string());
    } else {
        properties.attributes.remove("lvl");
    }
    if let Some(margin) = write.margin_left {
        properties.set_attribute("marL", margin.to_string());
    }
    if let Some(indent) = write.indent {
        properties.set_attribute("indent", indent.to_string());
    }
    for (name, spacing) in [
        ("lnSpc", write.line_spacing),
        ("spcBef", write.space_before),
        ("spcAft", write.space_after),
    ] {
        if let Some(spacing) = spacing {
            let value = match spacing {
                LineSpacing::Percent { value } => XmlElement::new(prefixes.drawing("spcPct"))
                    .with_attribute("val", format!("{}", (value * 100_000.0).round() as i64)),
                LineSpacing::Points { value } => XmlElement::new(prefixes.drawing("spcPts"))
                    .with_attribute("val", format!("{}", (value * 100.0).round() as i64)),
            };
            set_paragraph_child(
                properties,
                &[name],
                XmlElement::new(prefixes.drawing(name)).with_child(value),
            );
        }
    }
    if let Some(font) = &write.bullet_font {
        let element = match font {
            BulletFont::FollowText => XmlElement::new(prefixes.drawing("buFontTx")),
            BulletFont::Typeface(typeface) => XmlElement::new(prefixes.drawing("buFont"))
                .with_attribute("typeface", typeface.clone()),
        };
        set_paragraph_child(properties, &["buFontTx", "buFont"], element);
    }
    let markers: &[&str] = if write.bullet.is_some() {
        &["buNone", "buChar", "buAutoNum", "buBlip"]
    } else {
        &["buNone", "buChar", "buAutoNum"]
    };
    properties.children.retain(|child| {
        !matches!(
            child,
            XmlNode::Element(element) if markers.contains(&element.local_name())
        )
    });
    let bullet = match &write.bullet {
        Some(Bullet::Character { value }) => {
            Some(XmlElement::new(prefixes.drawing("buChar")).with_attribute("char", value.clone()))
        }
        Some(Bullet::AutoNumber {
            scheme,
            start_at,
            restart,
        }) => {
            let mut element = XmlElement::new(prefixes.drawing("buAutoNum"))
                .with_attribute("type", scheme.clone());
            if *restart || *start_at != 1 {
                element.set_attribute("startAt", start_at.to_string());
            }
            Some(element)
        }
        Some(Bullet::None) => Some(XmlElement::new(prefixes.drawing("buNone"))),
        None => None,
    };
    if let Some(bullet) = bullet {
        let position = properties
            .children
            .iter()
            .position(|child| {
                matches!(
                    child,
                    XmlNode::Element(element)
                        if matches!(element.local_name(), "tabLst" | "defRPr" | "extLst")
                )
            })
            .unwrap_or(properties.children.len());
        properties
            .children
            .insert(position, XmlNode::Element(bullet));
    }
}

/// `a:pPr` children in schema order.
const PARAGRAPH_CHILDREN: [&str; 17] = [
    "lnSpc",
    "spcBef",
    "spcAft",
    "buClrTx",
    "buClr",
    "buSzTx",
    "buSzPct",
    "buSzPts",
    "buFontTx",
    "buFont",
    "buNone",
    "buAutoNum",
    "buChar",
    "buBlip",
    "tabLst",
    "defRPr",
    "extLst",
];

/// Replaces the `a:pPr` children named `names` with `element`, in schema order.
fn set_paragraph_child(properties: &mut XmlElement, names: &[&str], element: XmlElement) {
    properties.children.retain(|child| {
        !matches!(child, XmlNode::Element(existing) if names.contains(&existing.local_name()))
    });
    let rank = |name: &str| {
        PARAGRAPH_CHILDREN
            .iter()
            .position(|candidate| *candidate == name)
    };
    let own = rank(element.local_name()).unwrap_or(PARAGRAPH_CHILDREN.len());
    let position = properties
        .children
        .iter()
        .position(|child| {
            matches!(child, XmlNode::Element(existing)
                if rank(existing.local_name()).is_none_or(|other| other > own))
        })
        .unwrap_or(properties.children.len());
    properties
        .children
        .insert(position, XmlNode::Element(element));
}

fn run_properties_element(properties: &RunProperties, prefixes: &Prefixes) -> Option<XmlElement> {
    let mut element = XmlElement::new(prefixes.drawing("rPr"));
    let mut present = false;
    if let Some(language) = &properties.language {
        element.set_attribute("lang", language.clone());
        present = true;
    }
    if let Some(size) = properties.font_size_pt {
        element.set_attribute("sz", format_fixed(size * 100.0));
        present = true;
    }
    if let Some(spacing) = properties.spacing_pt {
        element.set_attribute("spc", format_fixed(spacing * 100.0));
        present = true;
    }
    if let Some(kern) = properties.kern_pt {
        element.set_attribute("kern", format_fixed(kern * 100.0));
        present = true;
    }
    if let Some(baseline) = properties.baseline_pct {
        element.set_attribute("baseline", format_fixed(baseline * 1000.0));
        present = true;
    }
    if let Some(bold) = properties.bold {
        element.set_attribute("b", if bold { "1" } else { "0" });
        present = true;
    }
    if let Some(italic) = properties.italic {
        element.set_attribute("i", if italic { "1" } else { "0" });
        present = true;
    }
    if let Some(underline) = &properties.underline {
        element.set_attribute("u", underline.clone());
        present = true;
    }
    if let Some(strike) = &properties.strike {
        element.set_attribute("strike", strike.clone());
        present = true;
    }
    if let Some(caps) = properties.caps {
        element.set_attribute("cap", caps.as_attribute());
        present = true;
    }
    if let Some(color) = properties
        .color
        .as_ref()
        .and_then(|color| color_element(color, prefixes))
    {
        element =
            element.with_child(XmlElement::new(prefixes.drawing("solidFill")).with_child(color));
        present = true;
    }
    if let Some(highlight) = highlight_element(properties.highlight.as_ref(), prefixes) {
        element = element.with_child(highlight);
        present = true;
    }
    if let Some(family) = &properties.font_family {
        element = element.with_child(
            XmlElement::new(prefixes.drawing("latin")).with_attribute("typeface", family.clone()),
        );
        present = true;
    }
    if let Some(family) = &properties.east_asian_font_family {
        element = element.with_child(
            XmlElement::new(prefixes.drawing("ea")).with_attribute("typeface", family.clone()),
        );
        present = true;
    }
    present.then_some(element)
}

// --- new shapes and slides --------------------------------------------------

fn shape_element(
    add: &ShapeAdd,
    next_shape_id: &mut Option<u32>,
    prefixes: &Prefixes,
    part: &str,
) -> Result<XmlElement, PptxError> {
    if matches!(add.geometry.as_str(), "custom" | "group") {
        return Err(write_error(
            part,
            format!("unsupported geometry {:?} for a new shape", add.geometry),
        ));
    }
    let shape_id = alloc_shape_id(next_shape_id, part)?;
    let (shape_name, non_visual_name, properties_name) = if add.connector {
        ("cxnSp", "nvCxnSpPr", "cNvCxnSpPr")
    } else {
        ("sp", "nvSpPr", "cNvSpPr")
    };
    let mut non_visual_properties = XmlElement::new(prefixes.presentation(properties_name));
    if add.text_box {
        non_visual_properties.set_attribute("txBox", "1");
    }
    let mut nv_pr = XmlElement::new(prefixes.presentation("nvPr"));
    if let Some(placeholder) = &add.placeholder {
        let mut ph = XmlElement::new(prefixes.presentation("ph"));
        if let Some(kind) = &placeholder.placeholder_type {
            ph.set_attribute("type", kind.clone());
        }
        if let Some(index) = placeholder.index {
            ph.set_attribute("idx", index.to_string());
        }
        if let Some(orientation) = &placeholder.orientation {
            ph.set_attribute("orient", orientation.clone());
        }
        if let Some(size) = &placeholder.size {
            ph.set_attribute("sz", size.clone());
        }
        nv_pr = nv_pr.with_child(ph);
    }
    let mut name = XmlElement::new(prefixes.presentation("cNvPr"))
        .with_attribute("id", shape_id.to_string())
        .with_attribute("name", add.name.clone());
    apply_alt_text(&mut name, &add.alt_text, prefixes);
    let non_visual = XmlElement::new(prefixes.presentation(non_visual_name))
        .with_child(name)
        .with_child(non_visual_properties)
        .with_child(nv_pr);
    let mut properties = XmlElement::new(prefixes.presentation("spPr"));
    if add.placeholder.is_none() || !add.geometry.is_empty() {
        let mut adjust_list = XmlElement::new(prefixes.drawing("avLst"));
        for (name, value) in &add.adjust_values {
            adjust_list = adjust_list.with_child(
                XmlElement::new(prefixes.drawing("gd"))
                    .with_attribute("name", name.clone())
                    .with_attribute("fmla", format!("val {}", format_fixed(value * 100_000.0))),
            );
        }
        let geometry = XmlElement::new(prefixes.drawing("prstGeom"))
            .with_attribute("prst", add.geometry.clone())
            .with_child(adjust_list);
        properties = properties
            .with_child(shape_add_transform(add, prefixes))
            .with_child(geometry);
    }
    if let Some(fill) = &add.fill {
        properties = properties.with_child(fill_element(fill, prefixes, part)?);
    }
    if let Some(outline) = &add.outline {
        properties = properties.with_child(outline_element(outline, prefixes));
    }
    let mut shape = XmlElement::new(prefixes.presentation(shape_name))
        .with_child(non_visual)
        .with_child(properties);
    if let Some(paragraphs) = add.paragraphs.as_ref().filter(|_| !add.connector) {
        let mut body_properties = XmlElement::new(prefixes.drawing("bodyPr"));
        if let Some(left) = add.inset_left {
            body_properties.set_attribute("lIns", left.to_string());
        }
        if let Some(top) = add.inset_top {
            body_properties.set_attribute("tIns", top.to_string());
        }
        if let Some(right) = add.inset_right {
            body_properties.set_attribute("rIns", right.to_string());
        }
        if let Some(bottom) = add.inset_bottom {
            body_properties.set_attribute("bIns", bottom.to_string());
        }
        match &add.autofit {
            Some(TextAutofit::Normal {
                font_scale,
                line_space_reduction,
            }) => {
                let mut autofit = XmlElement::new(prefixes.drawing("normAutofit"));
                if let Some(scale) = font_scale {
                    autofit.set_attribute("fontScale", format_fixed(scale * 100_000.0));
                }
                if let Some(reduction) = line_space_reduction {
                    autofit.set_attribute("lnSpcReduction", format_fixed(reduction * 100_000.0));
                }
                body_properties = body_properties.with_child(autofit);
            }
            Some(TextAutofit::None) => {
                body_properties =
                    body_properties.with_child(XmlElement::new(prefixes.drawing("noAutofit")));
            }
            Some(TextAutofit::Shape) => {
                body_properties =
                    body_properties.with_child(XmlElement::new(prefixes.drawing("spAutoFit")));
            }
            None => {}
        }
        let mut body = XmlElement::new(prefixes.presentation("txBody"))
            .with_child(body_properties)
            .with_child(XmlElement::new(prefixes.drawing("lstStyle")));
        for paragraph in paragraphs {
            body = body.with_child(build_paragraph(paragraph, None, None, prefixes));
        }
        if paragraphs.is_empty() {
            body = body.with_child(XmlElement::new(prefixes.drawing("p")));
        }
        shape = shape.with_child(body);
    }
    Ok(shape)
}

/// A new shape, or a picture that also needs a media part and relationship.
fn shape_add_transform(add: &ShapeAdd, prefixes: &Prefixes) -> XmlElement {
    let mut transform = XmlElement::new(prefixes.drawing("xfrm"))
        .with_child(
            XmlElement::new(prefixes.drawing("off"))
                .with_attribute("x", add.x.to_string())
                .with_attribute("y", add.y.to_string()),
        )
        .with_child(
            XmlElement::new(prefixes.drawing("ext"))
                .with_attribute("cx", add.width.to_string())
                .with_attribute("cy", add.height.to_string()),
        );
    if add.rotation_deg != 0.0 {
        transform.set_attribute("rot", format_fixed(add.rotation_deg * 60_000.0));
    }
    if add.flip_h {
        transform.set_attribute("flipH", "1");
    }
    if add.flip_v {
        transform.set_attribute("flipV", "1");
    }
    transform
}

fn add_shape_element(
    add: &ShapeAdd,
    next_shape_id: &mut Option<u32>,
    prefixes: &Prefixes,
    part: &str,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<XmlElement, PptxError> {
    if let Some(table) = &add.table {
        return table_add_element(add, table, next_shape_id, prefixes, part);
    }
    match &add.picture {
        Some(picture) => {
            picture_shape_element(add, picture, next_shape_id, prefixes, part, sink, budget)
        }
        None => shape_element(add, next_shape_id, prefixes, part),
    }
}

fn image_content_type_extension(content_type: &str) -> Option<&'static str> {
    match content_type {
        "image/png" => Some("png"),
        "image/jpeg" | "image/jpg" => Some("jpeg"),
        "image/gif" => Some("gif"),
        "image/bmp" => Some("bmp"),
        "image/tiff" => Some("tiff"),
        "image/webp" => Some("webp"),
        "image/svg+xml" => Some("svg"),
        _ => None,
    }
}

fn image_extension(content_type: &str) -> Result<&'static str, PptxError> {
    image_content_type_extension(content_type)
        .ok_or_else(|| write_error("media", format!("unsupported image type {content_type:?}")))
}

/// Whether [`write_pptx_with_edits`] can mint a media part for this MIME type.
pub fn is_supported_image_content_type(content_type: &str) -> bool {
    image_content_type_extension(content_type).is_some()
}

fn next_media_part_path(
    package: &PptxPackage,
    new_parts: &[(String, Vec<u8>)],
    extension: &str,
) -> String {
    let existing: HashSet<&str> = package
        .parts
        .iter()
        .map(|part| part.path.as_str())
        .chain(new_parts.iter().map(|(path, _)| path.as_str()))
        .collect();
    let mut number = 1_u64;
    while existing.contains(format!("ppt/media/image{number}.{extension}").as_str()) {
        number += 1;
    }
    format!("ppt/media/image{number}.{extension}")
}

/// Registers the extension as a package-wide default, unless already declared.
fn ensure_media_content_type(
    sink: &mut PartSink<'_>,
    extension: &str,
    part_path: &str,
    content_type: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), PptxError> {
    let path = "[Content_Types].xml";
    let bytes = sink
        .current(path)
        .ok_or_else(|| PptxError::MissingPart(path.to_owned()))?;
    let mut root = parse_xml(&bytes, path, budget)?;
    let default = root.children.iter().find_map(|child| match child {
        XmlNode::Element(element)
            if element.local_name() == "Default"
                && element
                    .attribute("Extension")
                    .is_some_and(|value| value.eq_ignore_ascii_case(extension)) =>
        {
            Some(element)
        }
        _ => None,
    });
    if let Some(default) = default {
        if default.attribute("ContentType") != Some(content_type) {
            set_content_type_override(sink, part_path, content_type, budget)?;
        }
    } else {
        let prefix = root.name.rsplit_once(':').map_or("", |(prefix, _)| prefix);
        root.children.push(XmlNode::Element(
            XmlElement::new(qualified(prefix, "Default"))
                .with_attribute("Extension", extension)
                .with_attribute("ContentType", content_type),
        ));
        sink.store(path, serialize_xml(&root));
    }
    Ok(())
}

/// Unlike [`set_relationship`], always mints a fresh one rather than
/// replacing an existing match, since a slide can carry many images.
fn add_relationship(
    sink: &mut PartSink<'_>,
    relationships_path: &str,
    relationship_type: &str,
    target: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<String, PptxError> {
    let mut root = match sink.current(relationships_path) {
        Some(bytes) => parse_xml(&bytes, relationships_path, budget)?,
        None => XmlElement::new("Relationships").with_attribute("xmlns", PACKAGE_RELATIONSHIPS_NS),
    };
    let used: HashSet<&str> = root
        .children_named("Relationship")
        .filter_map(|element| element.attribute("Id"))
        .collect();
    let mut number = 1_u64;
    while used.contains(format!("rId{number}").as_str()) {
        number += 1;
    }
    let id = format!("rId{number}");
    let prefix = root.name.rsplit_once(':').map_or("", |(prefix, _)| prefix);
    root.children.push(XmlNode::Element(
        XmlElement::new(qualified(prefix, "Relationship"))
            .with_attribute("Id", id.clone())
            .with_attribute("Type", relationship_type)
            .with_attribute("Target", target),
    ));
    sink.store(relationships_path, serialize_xml(&root));
    Ok(id)
}

fn picture_shape_element(
    add: &ShapeAdd,
    picture: &PictureAdd,
    next_shape_id: &mut Option<u32>,
    prefixes: &Prefixes,
    slide_part_path: &str,
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<XmlElement, PptxError> {
    let relationship_id = add_picture_media(picture, slide_part_path, sink, budget)?;
    let shape_id = alloc_shape_id(next_shape_id, slide_part_path)?;
    let mut name = XmlElement::new(prefixes.presentation("cNvPr"))
        .with_attribute("id", shape_id.to_string())
        .with_attribute("name", add.name.clone());
    let properties = match &picture.media {
        Some(media) => {
            name = name.with_child(
                XmlElement::new(prefixes.drawing("hlinkClick"))
                    .with_attribute(prefixes.relationship("id"), "")
                    .with_attribute("action", "ppaction://media"),
            );
            media_properties(media, slide_part_path, prefixes, sink, budget)?
        }
        None => XmlElement::new(prefixes.presentation("nvPr")),
    };
    apply_alt_text(&mut name, &add.alt_text, prefixes);
    let non_visual = XmlElement::new(prefixes.presentation("nvPicPr"))
        .with_child(name)
        .with_child(
            XmlElement::new(prefixes.presentation("cNvPicPr")).with_child(
                XmlElement::new(prefixes.drawing("picLocks")).with_attribute("noChangeAspect", "1"),
            ),
        )
        .with_child(properties);
    let mut blip_fill = XmlElement::new(prefixes.presentation("blipFill")).with_child(
        XmlElement::new(prefixes.drawing("blip"))
            .with_attribute(prefixes.relationship("embed"), relationship_id),
    );
    if !picture.crop.is_whole() {
        blip_fill = blip_fill.with_child(crop_element(&picture.crop, prefixes));
    }
    let blip_fill = blip_fill.with_child(
        XmlElement::new(prefixes.drawing("stretch"))
            .with_child(XmlElement::new(prefixes.drawing("fillRect"))),
    );
    let transform = shape_add_transform(add, prefixes);
    let geometry = XmlElement::new(prefixes.drawing("prstGeom"))
        .with_attribute("prst", "rect")
        .with_child(XmlElement::new(prefixes.drawing("avLst")));
    let properties = XmlElement::new(prefixes.presentation("spPr"))
        .with_child(transform)
        .with_child(geometry);
    Ok(XmlElement::new(prefixes.presentation("pic"))
        .with_child(non_visual)
        .with_child(blip_fill)
        .with_child(properties))
}

#[allow(clippy::too_many_arguments)]
fn slide_xml(
    name: Option<&str>,
    shapes: &[ShapeWrite],
    background: Option<&BackgroundWrite>,
    hidden: bool,
    part: &str,
    slide_paths: &[String],
    sink: &mut PartSink<'_>,
    budget: &mut ParseBudget<'_>,
) -> Result<Vec<u8>, PptxError> {
    let mut root = XmlElement::new("p:sld")
        .with_attribute("xmlns:a", DRAWINGML_NS)
        .with_attribute("xmlns:r", OFFICE_RELATIONSHIPS_NS)
        .with_attribute("xmlns:p", PRESENTATIONML_NS);
    let mut prefixes = Prefixes {
        drawing: "a".to_owned(),
        presentation: "p".to_owned(),
        relationship: "r".to_owned(),
        links: HashMap::new(),
    };
    let mut links = Vec::new();
    shape_write_links(shapes, &mut links);
    prefixes.links = link_relationships(links.into_iter(), part, slide_paths, sink, budget)?;
    let group_transform = XmlElement::new(prefixes.drawing("xfrm"))
        .with_child(
            XmlElement::new(prefixes.drawing("off"))
                .with_attribute("x", "0")
                .with_attribute("y", "0"),
        )
        .with_child(
            XmlElement::new(prefixes.drawing("ext"))
                .with_attribute("cx", "0")
                .with_attribute("cy", "0"),
        )
        .with_child(
            XmlElement::new(prefixes.drawing("chOff"))
                .with_attribute("x", "0")
                .with_attribute("y", "0"),
        )
        .with_child(
            XmlElement::new(prefixes.drawing("chExt"))
                .with_attribute("cx", "0")
                .with_attribute("cy", "0"),
        );
    let mut tree = XmlElement::new(prefixes.presentation("spTree"))
        .with_child(
            XmlElement::new(prefixes.presentation("nvGrpSpPr"))
                .with_child(
                    XmlElement::new(prefixes.presentation("cNvPr"))
                        .with_attribute("id", "1")
                        .with_attribute("name", ""),
                )
                .with_child(XmlElement::new(prefixes.presentation("cNvGrpSpPr")))
                .with_child(XmlElement::new(prefixes.presentation("nvPr"))),
        )
        .with_child(XmlElement::new(prefixes.presentation("grpSpPr")).with_child(group_transform));
    let mut next_shape_id = Some(2);
    let detached = HashMap::new();
    for shape in shapes {
        let mut writer = DetachedWriter {
            detached: &detached,
            next_shape_id: &mut next_shape_id,
            theme: None,
            prefixes: &prefixes,
            part,
            elements: ShapeElements::WithConnectors,
            sink,
            budget,
        };
        tree = tree.with_child(writer.element(shape, &[])?);
    }
    let mut common = XmlElement::new(prefixes.presentation("cSld"));
    if let Some(name) = name {
        common.set_attribute("name", name);
    }
    if let Some(background) = background
        && let Some(element) = background_write_element(background, &prefixes, part, sink, budget)?
    {
        common = common.with_child(element);
    }
    if hidden {
        root.set_attribute("show", "0");
    }
    root = root.with_child(common.with_child(tree)).with_child(
        XmlElement::new(prefixes.presentation("clrMapOvr"))
            .with_child(XmlElement::new(prefixes.drawing("masterClrMapping"))),
    );
    Ok(serialize_xml(&root))
}

fn slide_relationships_xml(part_path: &str, layout_part_path: &str) -> Vec<u8> {
    let root = XmlElement::new("Relationships")
        .with_attribute(
            "xmlns",
            "http://schemas.openxmlformats.org/package/2006/relationships",
        )
        .with_child(
            XmlElement::new("Relationship")
                .with_attribute("Id", "rId1")
                .with_attribute("Type", SLIDE_LAYOUT_RELATIONSHIP_TYPE)
                .with_attribute("Target", relative_target(part_path, layout_part_path)),
        );
    serialize_xml(&root)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::ParseLimits;
    use crate::drawing::parse_run_properties;
    use crate::model::ShapeElements;
    use crate::xml::{ParseBudget, parse_xml};

    #[test]
    fn a_labelled_ellipse_is_not_written_as_a_text_box() {
        let add = ShapeAdd {
            name: "Labelled ellipse".to_owned(),
            geometry: "ellipse".to_owned(),
            text_box: false,
            x: 0,
            y: 0,
            width: 1_000_000,
            height: 500_000,
            rotation_deg: 0.0,
            flip_h: false,
            flip_v: false,
            adjust_values: BTreeMap::new(),
            fill: None,
            outline: None,
            placeholder: None,
            autofit: None,
            inset_left: None,
            inset_top: None,
            inset_right: None,
            inset_bottom: None,
            paragraphs: Some(vec![ParagraphWrite {
                bullet_font: None,
                margin_left: None,
                indent: None,
                line_spacing: None,
                space_before: None,
                space_after: None,
                source_paragraphs: Vec::new(),
                source_index: None,
                preserved_xml: None,
                rebuild: true,
                properties_changed: true,
                alignment: None,
                level: 0,
                bullet: None,
                runs: vec![RunWrite {
                    link: None,
                    text: "Ellipse label".to_owned(),
                    properties: RunProperties::default(),
                }],
            }]),
            picture: None,
            table: None,
            connector: false,
            alt_text: AltTextWrite::default(),
        };
        let mut root = XmlElement::new("p:sld");
        let prefixes = Prefixes::from_root(&mut root);
        let shape = shape_element(&add, &mut Some(2), &prefixes, "ppt/slides/slide1.xml").unwrap();
        assert!(shape.child("txBody").unwrap().child("p").is_some());
        assert_eq!(
            shape
                .child("spPr")
                .unwrap()
                .child("prstGeom")
                .unwrap()
                .attribute("prst"),
            Some("ellipse")
        );
        assert_eq!(
            shape
                .child("nvSpPr")
                .unwrap()
                .child("cNvSpPr")
                .unwrap()
                .attribute("txBox"),
            None
        );
    }

    #[test]
    fn changing_outline_width_preserves_unchanged_color_source() {
        let limits = ParseLimits::default();
        let mut properties = parse_xml(
            br#"<p:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="accent1"><a:tint val="50%"/><a:lumMod val="60000"/><a:extLst/></a:schemeClr></a:solidFill></a:ln></p:spPr>"#,
            "shape.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap();
        let original_color = properties
            .child("ln")
            .unwrap()
            .child("solidFill")
            .unwrap()
            .clone();
        let mut outline =
            crate::drawing::parse_outline_element(properties.child("ln").unwrap()).unwrap();
        outline.width = Some(19050.0);
        let prefixes = Prefixes::from_root(&mut properties);
        set_outline(&mut properties, &outline, &prefixes);
        let line = properties.child("ln").unwrap();
        assert_eq!(line.attribute("w"), Some("19050"));
        assert_eq!(line.child("solidFill"), Some(&original_color));
    }

    #[test]
    fn rebuilt_color_preserves_transform_order_and_exact_percentages() {
        let limits = ParseLimits::default();
        let source = parse_xml(
            br#"<a:solidFill><a:srgbClr val="4472C4"><a:tint val="50000"/><a:lumMod val="75000"/><a:shade val="12345"/><a:shade val="60000"/><a:hueOff val="-5400000"/><a:comp/><a:alpha val="50000"/></a:srgbClr></a:solidFill>"#,
            "color.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap();
        let color = crate::drawing::parse_color_container(&source).unwrap();
        let mut properties = XmlElement::new("p:spPr");
        let prefixes = Prefixes::from_root(&mut properties);
        let written = color_element(&color, &prefixes).unwrap();
        assert_eq!(
            written
                .child_elements()
                .map(|child| (child.local_name(), child.attribute("val")))
                .collect::<Vec<_>>(),
            vec![
                ("tint", Some("50000")),
                ("lumMod", Some("75000")),
                ("shade", Some("12345")),
                ("shade", Some("60000")),
                ("hueOff", Some("-5400000")),
                ("comp", None),
                ("alpha", Some("50000")),
            ]
        );
        assert_eq!(
            crate::drawing::parse_color_container(
                &XmlElement::new("a:solidFill").with_child(written)
            ),
            Some(color)
        );
    }

    #[test]
    fn mixed_color_alpha_survives_serialization() {
        use ooxml_drawingml::{ColorTransform, resolve_color_value_to_rgba_hex};

        for step in [None, Some(ColorTransform::AlphaMod(0.5))] {
            let color = ColorValue {
                rgb: Some("112233".to_owned()),
                theme_tint: Some("00".to_owned()),
                alpha: Some(0.25),
                transforms: std::iter::once(ColorTransform::Tint(1.0))
                    .chain(step)
                    .collect(),
                ..Default::default()
            };
            let mut properties = XmlElement::new("p:spPr");
            let prefixes = Prefixes::from_root(&mut properties);
            let written = color_element(&color, &prefixes).unwrap();
            assert_eq!(written.child("alpha").is_some(), step.is_none());
            assert_eq!(written.child_elements().count(), 2);
            let reopened = crate::drawing::parse_color_container(
                &XmlElement::new("a:solidFill").with_child(written),
            )
            .unwrap();
            let expected = if step.is_none() {
                "#11223340"
            } else {
                "#11223380"
            };
            assert_eq!(
                resolve_color_value_to_rgba_hex(Some(&reopened), None).as_deref(),
                Some(expected)
            );
        }
    }

    #[test]
    fn a_new_gradient_outline_writes_its_stops_and_angle() {
        let package =
            crate::parse_pptx(include_bytes!("../tests/fixtures/gradient-outline.pptx")).unwrap();
        let crate::ShapeNode::Shape(shape) = &package.slides[0].shapes[0] else {
            panic!("shape")
        };
        let outline = shape.outline.as_ref().unwrap();
        let mut properties = XmlElement::new("p:spPr");
        let prefixes = Prefixes::from_root(&mut properties);
        set_outline(&mut properties, outline, &prefixes);
        let line = properties.child("ln").unwrap();
        assert_eq!(line.attribute("w"), Some("76200"));
        let gradient = line.child("gradFill").unwrap();
        assert_eq!(gradient.child("gsLst").unwrap().child_elements().count(), 3);
        assert_eq!(gradient.child("lin").unwrap().attribute("ang"), Some("0"));
        assert!(line.child("solidFill").is_none());
        assert_eq!(
            crate::drawing::parse_outline_element(line).as_ref(),
            Some(outline)
        );
    }

    #[test]
    fn source_ordinals_cover_the_shapes_an_alternate_content_contributes() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr></p:sp><mc:AlternateContent><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:sp><p:nvSpPr><p:cNvPr id="3" name="choice"/></p:nvSpPr></p:sp></mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="4" name="two"/></p:nvSpPr></p:sp><p:pic><p:nvPicPr><p:cNvPr id="5" name="three"/></p:nvPicPr></p:pic></mc:Fallback></mc:AlternateContent><p:sp><p:nvSpPr><p:cNvPr id="6" name="four"/></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();
        let parsed = crate::drawing::common_slide_data(
            &root,
            &[],
            part,
            &mut budget,
            ShapeElements::WithConnectors,
        )
        .unwrap();
        let tree = root
            .child_mut("cSld")
            .and_then(|common| common.child_mut("spTree"))
            .unwrap();
        let slots: Vec<Option<XmlNode>> = std::mem::take(&mut tree.children)
            .into_iter()
            .map(Some)
            .collect();

        let found = shape_slots(&slots, ShapeElements::WithConnectors);

        assert_eq!(found.len(), parsed.shapes.len());
        let names: Vec<String> = found
            .iter()
            .map(|slot| {
                let mut node = slots[slot.position].clone().unwrap();
                let element = element_at_path(&mut node, &slot.path).unwrap();
                element.descendants_named("cNvPr")[0]
                    .attribute("name")
                    .unwrap()
                    .to_owned()
            })
            .collect();
        assert_eq!(names, ["one", "two", "three", "four"]);
    }

    #[test]
    fn deleting_one_of_the_shapes_a_branch_holds_leaves_the_others_in_place() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr><p:spPr/></p:sp><mc:AlternateContent><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="3" name="two"/></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="4" name="three"/></p:nvSpPr><p:spPr/></p:sp></mc:Fallback></mc:AlternateContent></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();

        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide(
            &mut root,
            &[
                ShapeWrite::Keep { source_index: 0 },
                ShapeWrite::Patch {
                    source_index: 2,
                    patch: Box::new(ShapePatch {
                        fill: Some(ShapeFill {
                            color: Some(ColorValue::from_attribute("DC2626")),
                            ..ShapeFill::named("solid")
                        }),
                        ..ShapePatch::default()
                    }),
                },
            ],
            None,
            None,
            part,
            ShapeElements::WithConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap();

        let xml = String::from_utf8(serialize_xml(&root)).unwrap();
        assert!(xml.contains(r#"name="one""#));
        assert!(!xml.contains(r#"name="two""#), "{xml}");
        let survivor = xml.split(r#"name="three""#).nth(1).unwrap();
        assert!(survivor.contains(r#"<a:srgbClr val="DC2626"/>"#), "{xml}");
    }

    fn patch_background_fixture(xml: &[u8], background: Option<&BackgroundWrite>) -> String {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(xml, part, &mut budget).unwrap();
        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide(
            &mut root,
            &[ShapeWrite::Keep { source_index: 0 }],
            background,
            None,
            part,
            ShapeElements::WithConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap();
        String::from_utf8(serialize_xml(&root)).unwrap()
    }

    #[test]
    fn a_new_background_precedes_the_shape_tree() {
        let xml = patch_background_fixture(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            Some(&BackgroundWrite::Set(Box::new(ShapeFill {
                color: Some(ColorValue::from_attribute("0F1720")),
                ..ShapeFill::named("solid")
            }))),
        );
        let common = xml.find("<p:cSld>").unwrap();
        let bg = xml.find("<p:bg>").unwrap();
        let effects = xml.find("<a:effectLst/>").unwrap();
        let tree = xml.find("<p:spTree>").unwrap();
        assert!(common < bg && bg < effects && effects < tree, "{xml}");
        assert!(xml.contains(r#"<a:srgbClr val="0F1720"/>"#), "{xml}");
    }

    #[test]
    fn clearing_a_background_removes_only_the_declaration() {
        let xml = patch_background_fixture(
            br#"<p:sld><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="0F1720"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            Some(&BackgroundWrite::Clear),
        );
        assert!(!xml.contains("<p:bg>"), "{xml}");
        assert!(xml.contains(r#"name="one""#), "{xml}");
    }

    #[test]
    fn an_untouched_background_survives_a_shape_patch() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="0F1720"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();
        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide(
            &mut root,
            &[ShapeWrite::Patch {
                source_index: 0,
                patch: Box::new(ShapePatch {
                    fill: Some(ShapeFill {
                        color: Some(ColorValue::from_attribute("DC2626")),
                        ..ShapeFill::named("solid")
                    }),
                    ..ShapePatch::default()
                }),
            }],
            None,
            None,
            part,
            ShapeElements::WithConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap();

        let xml = String::from_utf8(serialize_xml(&root)).unwrap();
        assert!(xml.contains(r#"<a:srgbClr val="0F1720"/>"#), "{xml}");
        assert!(xml.contains(r#"<a:srgbClr val="DC2626"/>"#), "{xml}");
    }

    #[test]
    fn a_patched_use_bg_fill_shape_keeps_the_attribute() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp useBgFill="1"><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();
        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide(
            &mut root,
            &[ShapeWrite::Patch {
                source_index: 0,
                patch: Box::new(ShapePatch {
                    fill: Some(ShapeFill {
                        color: Some(ColorValue::from_attribute("DC2626")),
                        ..ShapeFill::named("solid")
                    }),
                    ..ShapePatch::default()
                }),
            }],
            None,
            None,
            part,
            ShapeElements::WithConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap();

        let xml = String::from_utf8(serialize_xml(&root)).unwrap();
        assert!(xml.contains(r#"useBgFill="1""#), "{xml}");
        assert!(xml.contains(r#"<a:srgbClr val="DC2626"/>"#), "{xml}");
    }

    #[test]
    fn an_added_slide_background_precedes_the_shape_tree() {
        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let fill = ShapeFill {
            color: Some(ColorValue::from_attribute("F8FAFC")),
            ..ShapeFill::named("solid")
        };
        let xml = slide_xml(
            None,
            &[],
            Some(&BackgroundWrite::Set(Box::new(fill))),
            false,
            "ppt/slides/slide9.xml",
            &[],
            &mut sink,
            &mut budget,
        )
        .unwrap();
        let xml = String::from_utf8(xml).unwrap();
        let common = xml.find("<p:cSld>").unwrap();
        let bg = xml.find("<p:bg>").unwrap();
        let tree = xml.find("<p:spTree>").unwrap();
        assert!(common < bg && bg < tree, "{xml}");
        assert!(xml.contains(r#"<a:srgbClr val="F8FAFC"/>"#), "{xml}");
    }

    #[test]
    fn a_branch_that_still_holds_unmodeled_markup_outlives_its_only_shape() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><mc:AlternateContent><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="2" name="one"/></p:nvSpPr></p:sp><p:cxnSp><p:nvCxnSpPr><p:cNvPr id="3" name="two"/></p:nvCxnSpPr></p:cxnSp></mc:Fallback></mc:AlternateContent></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();

        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        patch_slide(
            &mut root,
            &[],
            None,
            None,
            part,
            ShapeElements::WithoutConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap();

        let xml = String::from_utf8(serialize_xml(&root)).unwrap();
        assert!(!xml.contains(r#"name="one""#), "{xml}");
        assert!(xml.contains(r#"name="two""#), "{xml}");
    }

    fn run_properties(xml: &[u8]) -> (XmlElement, Prefixes, RunProperties) {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let mut root = parse_xml(xml, "ppt/slides/slide1.xml", &mut budget).unwrap();
        let prefixes = Prefixes::from_root(&mut root);
        let properties = parse_run_properties(Some(&root));
        (root, prefixes, properties)
    }

    #[test]
    fn an_unedited_gradient_fill_survives_a_rewrite() {
        let (mut element, prefixes, properties) = run_properties(
            br#"<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" lang="en"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill></a:rPr>"#,
        );
        assert!(
            properties.color.is_some(),
            "the gradient should flatten to a colour"
        );
        let gradient = element.child("gradFill").unwrap().clone();
        apply_run_properties(&mut element, &properties, None, &prefixes);
        assert_eq!(element.child("gradFill"), Some(&gradient));
        let serialized = String::from_utf8(serialize_xml(&element)).unwrap();
        assert!(
            serialized.contains("gradFill"),
            "the authored gradient must be left alone"
        );
        assert!(
            !serialized.contains("solidFill"),
            "it must not be rewritten as a solid fill"
        );
    }

    #[test]
    fn a_lowercase_flattened_colour_keeps_the_gradient() {
        let (mut element, prefixes, mut properties) = run_properties(
            br#"<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" lang="en"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill></a:rPr>"#,
        );
        properties.color = Some(ColorValue {
            rgb: Some("ff0000".to_owned()),
            ..ColorValue::default()
        });
        let gradient = element.child("gradFill").unwrap().clone();
        apply_run_properties(&mut element, &properties, None, &prefixes);
        assert_eq!(element.child("gradFill"), Some(&gradient));
    }

    #[test]
    fn an_edited_colour_replaces_the_gradient() {
        let (mut element, prefixes, mut properties) = run_properties(
            br#"<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" lang="en"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill></a:rPr>"#,
        );
        properties.color = Some(ColorValue {
            rgb: Some("FF0000".to_owned()),
            ..ColorValue::default()
        });
        apply_run_properties(&mut element, &properties, None, &prefixes);
        let serialized = String::from_utf8(serialize_xml(&element)).unwrap();
        assert!(!serialized.contains("gradFill"));
        assert!(serialized.contains("solidFill"));
        assert_eq!(parse_run_properties(Some(&element)).color, properties.color);
    }

    #[test]
    fn the_writer_recognises_exactly_what_the_parser_reads() {
        for local in ["sp", "cxnSp", "pic", "graphicFrame", "grpSp"] {
            assert!(
                ShapeElements::WithConnectors.contains(local),
                "{local} is parsed as a shape but not recognised here"
            );
        }
        for local in ["txBody", "nvGrpSpPr", "extLst"] {
            assert!(
                !ShapeElements::WithConnectors.contains(local),
                "{local} is not a shape element"
            );
        }
    }

    #[test]
    fn the_pre_connector_set_leaves_out_only_connectors() {
        assert!(!ShapeElements::WithoutConnectors.contains("cxnSp"));
        for local in ["sp", "pic", "graphicFrame", "grpSp"] {
            assert!(ShapeElements::WithoutConnectors.contains(local));
        }
    }

    const LINKED_PARAGRAPH: &[u8] = br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:r><a:rPr lang="en-US" dirty="0"/><a:t>See </a:t></a:r><a:r><a:rPr lang="en-US" strike="sngStrike"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>the docs</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> today</a:t></a:r></a:p>"#;
    const LINK_PROPERTIES: &str =
        r#"<a:rPr lang="en-US" strike="sngStrike"><a:hlinkClick r:id="rId2"/></a:rPr>"#;
    const FIELD_PARAGRAPH: &[u8] = br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld><a:r><a:rPr lang="en-US"/><a:t> of </a:t></a:r><a:fld id="{B}" type="datetime1"><a:rPr lang="en-US"/><a:t>2024</a:t></a:fld></a:p>"#;

    fn rebuilt_paragraph(xml: &[u8], runs: &[(&str, RunProperties)]) -> String {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let mut root = parse_xml(xml, "ppt/slides/slide1.xml", &mut budget).unwrap();
        let prefixes = Prefixes::from_root(&mut root);
        let write = ParagraphWrite {
            bullet_font: None,
            margin_left: None,
            indent: None,
            line_spacing: None,
            space_before: None,
            space_after: None,
            source_paragraphs: Vec::new(),
            source_index: Some(0),
            preserved_xml: None,
            rebuild: true,
            properties_changed: false,
            alignment: None,
            level: 0,
            bullet: None,
            runs: runs
                .iter()
                .map(|(text, properties)| RunWrite {
                    link: None,
                    text: (*text).to_owned(),
                    properties: properties.clone(),
                })
                .collect(),
        };
        let paragraph = build_paragraph(&write, Some(root), None, &prefixes);
        String::from_utf8(serialize_xml(&paragraph)).unwrap()
    }

    #[test]
    fn a_rebuilt_run_writes_its_literal_strike() {
        for authored in [None, Some("noStrike"), Some("sngStrike"), Some("dblStrike")] {
            for strike in [None, Some("noStrike"), Some("sngStrike"), Some("dblStrike")] {
                let attribute = authored
                    .map(|strike| format!(r#" strike="{strike}""#))
                    .unwrap_or_default();
                let source = format!(
                    r#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"{attribute}><a:ea typeface="Yu Gothic"/></a:rPr><a:t>text</a:t></a:r></a:p>"#
                );
                for text in ["text", "edited"] {
                    let xml = rebuilt_paragraph(
                        source.as_bytes(),
                        &[(
                            text,
                            RunProperties {
                                strike: strike.map(str::to_owned),
                                ..RunProperties::default()
                            },
                        )],
                    );
                    if let Some(strike) = strike {
                        assert!(xml.contains(&format!(r#"strike="{strike}""#)), "{xml}");
                    } else {
                        assert!(!xml.contains("strike="), "{xml}");
                    }
                    assert!(xml.contains(r#"lang="en-US""#), "{xml}");
                    assert!(xml.contains(r#"<a:ea typeface="Yu Gothic"/>"#), "{xml}");
                }
            }
        }
    }

    #[test]
    fn a_strike_clear_preserves_a_matched_styled_line_break() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:t>First</a:t></a:r><a:br><a:rPr lang="en-US" strike="dblStrike"/></a:br><a:r><a:t>Second</a:t></a:r></a:p>"#,
            &[("First\nSecond", RunProperties::default())],
        );
        assert!(
            xml.contains(r#"<a:br><a:rPr lang="en-US" strike="dblStrike"/></a:br>"#),
            "{xml}"
        );
    }

    #[test]
    fn an_edit_spanning_several_runs_keeps_each_survivor_on_its_source_run() {
        let xml = rebuilt_paragraph(
            LINKED_PARAGRAPH,
            &[
                ("See", RunProperties::default()),
                (
                    "the doc",
                    RunProperties {
                        strike: Some("sngStrike".to_owned()),
                        ..RunProperties::default()
                    },
                ),
                (" now", RunProperties::default()),
            ],
        );
        assert!(
            xml.contains(r#"<a:r><a:rPr dirty="0" lang="en-US"/><a:t>See</a:t></a:r>"#),
            "{xml}"
        );
        assert!(
            xml.contains(&format!("<a:r>{LINK_PROPERTIES}<a:t>the doc</a:t></a:r>")),
            "{xml}"
        );
        assert!(
            xml.contains(r#"<a:r><a:rPr lang="en-US"/><a:t> now</a:t></a:r>"#),
            "{xml}"
        );
        assert_eq!(xml.matches("<a:r>").count(), 3, "{xml}");
    }

    #[test]
    fn a_line_break_inside_the_span_keeps_the_runs_around_it_aligned() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:r><a:rPr lang="en-US"/><a:t>First</a:t></a:r><a:br/><a:r><a:rPr><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Second</a:t></a:r></a:p>"#,
            &[("Firs\nSecond!", RunProperties::default())],
        );
        assert!(
            xml.contains(
                r#"<a:r><a:rPr lang="en-US"/><a:t>Firs</a:t></a:r><a:br/><a:r><a:rPr><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Second!</a:t></a:r>"#
            ),
            "{xml}"
        );
    }

    const FONT_PARAGRAPH: &str = r#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US"><a:highlight><a:srgbClr val="FFFF00"/></a:highlight><a:latin charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial" vendorHint="1"/><a:cs charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial"/></a:rPr><a:t>38.8%</a:t></a:r><a:r><a:rPr b="1" lang="en-US"><a:latin charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial"/></a:rPr><a:t> of cases</a:t></a:r></a:p>"#;
    const ARIAL_LATIN: &str = r#"<a:latin charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial" vendorHint="1"/>"#;

    fn font_runs(family: &str) -> [(&'static str, RunProperties); 2] {
        let arial = RunProperties {
            font_family: Some("Arial".to_owned()),
            ..RunProperties::default()
        };
        [
            (
                "39.8%",
                RunProperties {
                    font_family: Some(family.to_owned()),
                    highlight: Some(ColorValue {
                        rgb: Some("FFFF00".to_owned()),
                        ..ColorValue::default()
                    }),
                    ..RunProperties::default()
                },
            ),
            (
                " of cases",
                RunProperties {
                    bold: Some(true),
                    ..arial
                },
            ),
        ]
    }

    fn edited_font_body(latin: &str) -> String {
        let (_, body) = FONT_PARAGRAPH.split_once('>').unwrap();
        let edited = body.replace("38.8%", "39.8%");
        edited.replacen(ARIAL_LATIN, latin, 1)
    }

    #[test]
    fn a_text_edit_keeps_the_latin_font_element_whole() {
        let xml = rebuilt_paragraph(FONT_PARAGRAPH.as_bytes(), &font_runs("Arial"));
        assert!(xml.ends_with(&edited_font_body(ARIAL_LATIN)), "{xml}");
    }

    #[test]
    fn a_new_font_family_drops_the_old_face_metrics_in_place() {
        let xml = rebuilt_paragraph(FONT_PARAGRAPH.as_bytes(), &font_runs("Calibri"));
        let calibri = edited_font_body(r#"<a:latin typeface="Calibri"/>"#);
        assert!(xml.ends_with(&calibri), "{xml}");
    }

    const FILL_PARAGRAPH: &str = r#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent6"><a:lumMod val="75000"/></a:schemeClr></a:solidFill></a:rPr><a:t>amongst</a:t></a:r><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:rPr><a:t> them</a:t></a:r></a:p>"#;

    /// Each run's colour flattened to hex, as the editor snapshot hands it back.
    fn hex_runs() -> Vec<(&'static str, RunProperties)> {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let path = "ppt/slides/slide1.xml";
        let root = parse_xml(FILL_PARAGRAPH.as_bytes(), path, &mut budget).unwrap();
        root.child_elements()
            .zip(["among", " then"])
            .map(|(run, text)| {
                let color = parse_run_properties(run.child("rPr")).color;
                let hex = resolve_color_value_to_hex_with_theme(color.as_ref(), None);
                let color = ColorValue {
                    rgb: hex.map(|hex| hex[1..].to_owned()),
                    ..ColorValue::default()
                };
                let properties = RunProperties {
                    color: Some(color),
                    ..RunProperties::default()
                };
                (text, properties)
            })
            .collect()
    }

    #[test]
    fn a_text_edit_keeps_theme_colours_and_their_transforms() {
        let xml = rebuilt_paragraph(FILL_PARAGRAPH.as_bytes(), &hex_runs());
        let (_, body) = FILL_PARAGRAPH.split_once('>').unwrap();
        let edited = body.replace("amongst", "among").replace(" them", " then");
        assert!(xml.ends_with(&edited), "{xml}");
    }

    #[test]
    fn an_explicit_colour_edit_replaces_the_theme_fill() {
        let mut runs = hex_runs();
        runs[0].1.color = Some(ColorValue {
            rgb: Some("FF0000".to_owned()),
            ..ColorValue::default()
        });
        let xml = rebuilt_paragraph(FILL_PARAGRAPH.as_bytes(), &runs);
        let red = r#"<a:rPr lang="en-US"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>among</a:t>"#;
        assert!(xml.contains(red), "{xml}");
        assert!(xml.contains(r#"<a:schemeClr val="tx1"/>"#), "{xml}");
    }

    #[test]
    fn an_alpha_change_on_an_unchanged_theme_colour_is_written() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="tx1"><a:alpha val="50000"/></a:schemeClr></a:solidFill></a:rPr><a:t>amongst</a:t></a:r></a:p>"#,
            &[(
                "among",
                RunProperties {
                    color: Some(ColorValue {
                        theme_color: Some("text1".to_owned()),
                        alpha: Some(1.0),
                        ..ColorValue::default()
                    }),
                    ..RunProperties::default()
                },
            )],
        );
        assert!(
            xml.contains(r#"<a:schemeClr val="tx1"><a:alpha val="100000"/></a:schemeClr>"#),
            "{xml}"
        );
        assert!(!xml.contains(r#"val="50000""#), "{xml}");
    }

    #[test]
    fn switching_theme_slots_with_the_same_rgb_writes_the_new_slot() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:rPr><a:t>amongst</a:t></a:r></a:p>"#,
            &[(
                "among",
                RunProperties {
                    color: Some(ColorValue {
                        theme_color: Some("dk1".to_owned()),
                        ..ColorValue::default()
                    }),
                    ..RunProperties::default()
                },
            )],
        );
        assert!(xml.contains(r#"<a:schemeClr val="dk1"/>"#), "{xml}");
        assert!(!xml.contains(r#"<a:schemeClr val="tx1"/>"#), "{xml}");
    }

    #[test]
    fn an_unchanged_transformed_theme_colour_survives_byte_identical() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill></a:rPr><a:t>amongst</a:t></a:r></a:p>"#,
            &[(
                "among",
                RunProperties {
                    color: Some(ColorValue {
                        rgb: Some("8FAADC".to_owned()),
                        ..ColorValue::default()
                    }),
                    ..RunProperties::default()
                },
            )],
        );
        assert!(
            xml.contains(
                r#"<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill>"#
            ),
            "{xml}"
        );
        assert!(!xml.contains("8FAADC"), "{xml}");
    }

    #[test]
    fn an_edit_spanning_a_styled_line_break_keeps_the_break_properties() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"/><a:t>First line</a:t></a:r><a:br><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill><a:latin charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial"/><a:ea typeface="MS Gothic"/><a:cs typeface="Arial"/></a:rPr></a:br><a:r><a:rPr lang="en-US"/><a:t>Second line</a:t></a:r></a:p>"#,
            &[(
                "First line changed\nSecond line changed",
                RunProperties {
                    color: Some(ColorValue {
                        rgb: Some("8FAADC".to_owned()),
                        ..ColorValue::default()
                    }),
                    font_family: Some("Arial".to_owned()),
                    ..RunProperties::default()
                },
            )],
        );
        assert!(
            xml.contains(
                r#"<a:br><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill><a:latin charset="0" panose="020B0604020202020204" pitchFamily="34" typeface="Arial"/><a:ea typeface="MS Gothic"/><a:cs typeface="Arial"/></a:rPr></a:br>"#
            ),
            "{xml}"
        );
    }

    #[test]
    fn an_inserted_line_break_does_not_inherit_a_neighbouring_run_properties() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:r><a:rPr lang="en-US" strike="sngStrike"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:hlinkClick r:id="rId2"/></a:rPr><a:t>HelloWorld</a:t></a:r></a:p>"#,
            &[("Hello\nWorld", RunProperties::default())],
        );
        assert!(xml.contains("<a:br/>"), "{xml}");
    }

    #[test]
    fn a_field_survives_an_edit_around_it_and_degrades_once_its_text_changes() {
        let xml = rebuilt_paragraph(
            FIELD_PARAGRAPH,
            &[("1 out of 2025", RunProperties::default())],
        );
        assert!(
            xml.contains(
                r#"<a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld><a:r><a:rPr lang="en-US"/><a:t> out of </a:t></a:r><a:r><a:rPr lang="en-US"/><a:t>2025</a:t></a:r>"#
            ),
            "{xml}"
        );
        assert!(!xml.contains("datetime1"), "{xml}");

        let xml = rebuilt_paragraph(FIELD_PARAGRAPH, &[("1X of 2024", RunProperties::default())]);
        assert!(
            xml.contains(
                r#"<a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld><a:r><a:rPr lang="en-US"/><a:t>X</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> of </a:t></a:r><a:fld id="{B}" type="datetime1"><a:rPr lang="en-US"/><a:t>2024</a:t></a:fld>"#
            ),
            "{xml}"
        );
    }

    #[test]
    fn text_typed_at_the_end_of_a_link_stays_inside_it() {
        let xml = rebuilt_paragraph(
            LINKED_PARAGRAPH,
            &[
                ("See ", RunProperties::default()),
                (
                    "the docsX",
                    RunProperties {
                        strike: Some("sngStrike".to_owned()),
                        ..RunProperties::default()
                    },
                ),
                (" today", RunProperties::default()),
            ],
        );
        assert!(
            xml.contains(&format!("<a:r>{LINK_PROPERTIES}<a:t>the docsX</a:t></a:r>")),
            "{xml}"
        );

        let bold = RunProperties {
            bold: Some(true),
            strike: Some("sngStrike".to_owned()),
            ..RunProperties::default()
        };
        let xml = rebuilt_paragraph(
            LINKED_PARAGRAPH,
            &[
                ("See ", RunProperties::default()),
                (
                    "the docs",
                    RunProperties {
                        strike: Some("sngStrike".to_owned()),
                        ..RunProperties::default()
                    },
                ),
                ("X", bold),
                (" today", RunProperties::default()),
            ],
        );
        assert!(
            xml.contains(&format!(
                r#"<a:r>{LINK_PROPERTIES}<a:t>the docs</a:t></a:r><a:r><a:rPr b="1" lang="en-US" strike="sngStrike"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>X</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> today</a:t></a:r>"#
            )),
            "{xml}"
        );
    }

    #[test]
    fn deleting_a_linked_run_drops_its_link() {
        let xml = rebuilt_paragraph(
            LINKED_PARAGRAPH,
            &[("See  today", RunProperties::default())],
        );
        assert!(!xml.contains("hlinkClick"), "{xml}");
        assert!(
            xml.contains(
                r#"<a:r><a:rPr dirty="0" lang="en-US"/><a:t>See </a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> today</a:t></a:r>"#
            ),
            "{xml}"
        );
    }

    #[test]
    fn a_plain_duplicate_at_the_front_does_not_steal_the_field() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"/><a:t>1</a:t></a:r><a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld></a:p>"#,
            &[("1", RunProperties::default())],
        );
        assert!(
            xml.contains(
                r#"<a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld>"#
            ),
            "{xml}"
        );
        assert_eq!(xml.matches("<a:r>").count(), 0, "{xml}");
    }

    #[test]
    fn a_plain_duplicate_at_the_back_does_not_steal_the_field() {
        let xml = rebuilt_paragraph(
            br#"<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:rPr lang="en-US"/><a:t>X</a:t></a:r><a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld><a:r><a:rPr lang="en-US"/><a:t>1</a:t></a:r></a:p>"#,
            &[
                ("X", RunProperties::default()),
                ("1", RunProperties::default()),
            ],
        );
        assert!(
            xml.contains(
                r#"<a:fld id="{A}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld>"#
            ),
            "{xml}"
        );
        assert_eq!(xml.matches("<a:r>").count(), 1, "{xml}");
        assert!(
            !xml.contains(r#"<a:r><a:rPr lang="en-US"/><a:t>1</a:t></a:r>"#),
            "{xml}"
        );
    }

    #[test]
    fn adjustments_without_preset_geometry_error_instead_of_no_opting() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let part = "ppt/slides/slide1.xml";
        let mut root = parse_xml(
            br#"<p:sld><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="custom"/></p:nvSpPr><p:spPr><a:custGeom><a:pathLst><a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:close/></a:path></a:pathLst></a:custGeom></p:spPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            part,
            &mut budget,
        )
        .unwrap();

        let package = PptxPackage::default();
        let mut replacements = HashMap::new();
        let mut new_parts = Vec::new();
        let mut sink = PartSink {
            package: &package,
            replacements: &mut replacements,
            new_parts: &mut new_parts,
        };
        let error = patch_slide(
            &mut root,
            &[ShapeWrite::Patch {
                source_index: 0,
                patch: Box::new(ShapePatch {
                    adjust_values: Some(BTreeMap::from([("adj".to_owned(), 0.25)])),
                    ..ShapePatch::default()
                }),
            }],
            None,
            None,
            part,
            ShapeElements::WithConnectors,
            &mut sink,
            &mut budget,
        )
        .unwrap_err();
        assert!(
            matches!(error, crate::PptxError::Write { ref message, .. } if message.contains("preset geometry")),
            "{error:?}"
        );
    }
}
