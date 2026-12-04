//! Bounded PresentationML parsing and part-preserving package writes.

mod attribute_patch;
mod builtin_table_styles;
mod chart;
mod chart_data;
mod comment_patch;
mod comments;
mod custom_geometry;
mod drawing;
mod error;
mod fmath;
mod inventory;
mod media_timing;
mod model;
mod notes;
mod package;
mod relationships;
mod slide_splice;
mod table_style;
#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub mod test_counters;
mod theme;
mod timing;
mod write;
mod xml;

pub use builtin_table_styles::builtin_table_style;
pub use chart_data::{
    ChartDataRead, ChartDataRefusal, ChartTable, ChartTableSeries, ChartWorkbook,
    MAX_CHART_LABEL_UNITS, MAX_CHART_SERIES, MAX_CHART_TABLE_CELLS, chart_data, chart_with_table,
    patch_chart_xml,
};
pub use comments::{
    Comment, CommentAuthor, CommentAuthorWrite, CommentFlavor, CommentShapeWrite, CommentSlide,
    CommentWrite, CommentsWrite,
};
pub use drawing::text_paragraph_properties;
pub use error::PptxError;
pub use inventory::{
    MediaKind, NotesSource, OmittedElement, OmittedInline, SlideSource, SourceShape,
};
pub use media_timing::MediaTimingWrite;
pub use model::*;
pub use package::{
    effective_color_map, master_for_layout, parse_pptx, parse_pptx_with_limits,
    parse_pptx_without_connectors, slide_theme, with_parent_edits, write_pptx,
};
pub use relationships::{Relationship, TargetMode, relationship_types};
pub use timing::{
    AnimationClass, AnimationEffect, AnimationTrigger, EMPHASIS_EFFECTS, ENTRANCE_EFFECTS,
    EffectTarget, EffectWrite, SlideTransition, TRANSITION_KINDS, TimingWrite, TransitionWrite,
    animation_default_amount, animation_directions, animation_effects, transition_directions,
    transition_takes_black,
};
pub use write::{
    AltTextWrite, BackgroundWrite, ChartWrite, DeckWrite, GroupAdd, InheritedTransform, LinkWrite,
    MediaAdd, NotesWrite, ParagraphWrite, ParentWrite, PictureAdd, RunWrite, SectionWrite,
    ShapeAdd, ShapePatch, ShapeWrite, SlideSizeWrite, SlideWrite, TableAdd, TableCellWrite,
    TableRowSource, TableStructure, TextTarget, TextWrite, ThemeWrite,
    is_supported_image_content_type, media_content_type_extension, text_paragraph_xml,
    write_pptx_with_edits,
};
pub use xml::ParseLimits;

#[doc(hidden)]
pub use write::paragraph_properties_template;
