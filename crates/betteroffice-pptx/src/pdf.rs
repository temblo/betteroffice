//! Vector PDF export of a deck's slides, drawn from the same display lists as the raster.

use std::collections::HashMap;
use std::ops::Range;
use std::sync::Arc;

use krilla::Document;
use krilla::action::{Action, LinkAction};
use krilla::annotation::{Annotation, LinkAnnotation, Target};
use krilla::color::rgb;
use krilla::destination::{Destination, XyzDestination};
use krilla::error::KrillaError;
use krilla::geom::{Path, PathBuilder, Point, Rect, Size, Transform};
use krilla::image::Image;
use krilla::num::NormalizedF32;
use krilla::page::PageSettings;
use krilla::paint::{
    Fill, FillRule, LineJoin, LinearGradient, Paint, RadialGradient, SpreadMethod, Stop, Stroke,
    StrokeDash,
};
use krilla::surface::{Location, Surface};
use krilla::text::{Font, Glyph, GlyphId};
use ooxml_drawingml::GeometryPathCommand;
use ooxml_text::{FontId, FontStore};
use pptx_raster::ImageCache;
use pptx_render::{
    GradientType, ImageCrop, ImageDestination, Paint as SlidePaint, PositionedTextLine,
    PositionedTextRun, Primitive, RenderError, SlideRenderer, Stroke as SlideStroke, StrokeEnd,
    SurfaceDisplayList, TextLinkTarget, Transform as SlideTransform,
};

use crate::{Error, Presentation, Result};

const EMU_PER_POINT: f32 = 12_700.0;
const HIGHLIGHT_ASCENT: f32 = 0.95;
const HIGHLIGHT_DESCENT: f32 = 0.3;
/// Decoded picture pixels one export keeps at most, as RGBA bytes; pictures past it are skipped.
const MAX_DECODED_BYTES: usize = 512 * 1024 * 1024;

/// What to export.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct PdfOptions {
    /// The slides to export, in deck order whatever order they are named in; every slide when
    /// `None`. Named slides export even when hidden.
    pub slide_ids: Option<Vec<String>>,
    /// With no slides named, also exports the slides the slideshow skips.
    pub include_hidden: bool,
}

/// A deck exported as PDF.
#[derive(Clone, Debug, PartialEq)]
pub struct PdfExport {
    pub bytes: Vec<u8>,
    /// The slide each page shows, in page order.
    pub slide_ids: Vec<String>,
    /// Pictures the export could not draw: unreadable or over the decode limits.
    pub skipped_images: usize,
    /// Shadows the export leaves out; the raster draws them.
    pub skipped_shadows: usize,
    /// Runs whose face the export could not embed, drawn as nothing.
    pub skipped_runs: usize,
    /// Link areas, one per line a link covers, left out because their address is not `http`,
    /// `https`, `mailto` or `tel`.
    pub skipped_links: usize,
}

impl Presentation {
    /// Exports slides as a vector PDF, one page per slide at the slide's size: text as text in
    /// the faces it was laid out with, embedded and subset; shapes as paths with their fills,
    /// gradients and outlines; pictures as images; and links as PDF links, a slide's to its
    /// page when that slide is exported. Shadows are left out.
    pub fn export_pdf(&self, options: &PdfOptions) -> Result<PdfExport> {
        let written = match self.write_pdf(options, true, MAX_DECODED_BYTES)? {
            Err(KrillaError::Image(..) | KrillaError::SixteenBitImage(..)) => {
                self.write_pdf(options, false, MAX_DECODED_BYTES)?
            }
            written => written,
        };
        written.map_err(|error| Error::Pdf(error.to_string()))
    }

    /// The export, embedding PNG, JPEG, GIF and WebP pictures as they are with `native_images`,
    /// whose bytes the writer reads only once the document finishes, and keeping at most
    /// `decode_budget` bytes of decoded pictures.
    fn write_pdf(
        &self,
        options: &PdfOptions,
        native_images: bool,
        decode_budget: usize,
    ) -> Result<std::result::Result<PdfExport, KrillaError>> {
        let visibility = self.slide_visibility()?;
        let pages: Vec<(usize, String)> = match &options.slide_ids {
            Some(ids) => {
                if let Some(unknown) = ids
                    .iter()
                    .find(|id| !visibility.iter().any(|(slide, _)| slide == *id))
                {
                    return Err(Error::Pdf(format!("slide {unknown} is not in the deck")));
                }
                visibility
                    .iter()
                    .enumerate()
                    .filter(|(_, (id, _))| ids.contains(id))
                    .map(|(index, (id, _))| (index, id.clone()))
                    .collect()
            }
            None => visibility
                .iter()
                .enumerate()
                .filter(|(_, (_, hidden))| options.include_hidden || !hidden)
                .map(|(index, (id, _))| (index, id.clone()))
                .collect(),
        };
        if pages.is_empty() {
            return Err(Error::Pdf("there is no slide to export".to_owned()));
        }
        let size = self.slide_size()?;
        let page_width = size.width_emu as f32 / EMU_PER_POINT;
        let page_height = size.height_emu as f32 / EMU_PER_POINT;
        let settings = PageSettings::from_wh(page_width, page_height)
            .ok_or_else(|| Error::Pdf("the slide size cannot be a PDF page".to_owned()))?;
        let page_of_slide: HashMap<usize, usize> = pages
            .iter()
            .enumerate()
            .map(|(page, (slide, _))| (*slide, page))
            .collect();
        let page_of_id: HashMap<&str, usize> = pages
            .iter()
            .enumerate()
            .map(|(page, (_, id))| (id.as_str(), page))
            .collect();
        let deck_len = visibility.len();
        let mut document = Document::new();
        let mut skipped_links = 0;
        let mut state = ExportState {
            native_images,
            decode_budget,
            ..ExportState::default()
        };
        for (slide_index, _) in &pages {
            let rendered = self.slide_for_pdf(*slide_index)?;
            let list = &rendered.list;
            let scale = if list.width > 0.0 {
                page_width / list.width
            } else {
                1.0
            };
            let mut links = Vec::new();
            let mut page = document.start_page_with(settings.clone());
            {
                let mut surface = page.surface();
                surface.push_transform(&Transform::from_scale(scale, scale));
                let mut painter = Painter {
                    surface: &mut surface,
                    fonts: rendered.renderer.fonts(),
                    state: &mut state,
                    images: &rendered.images,
                    links: &mut links,
                };
                painter.paint_list(list);
                surface.pop();
                surface.finish();
            }
            for link in links {
                let target = match &link.target {
                    TextLinkTarget::Url { href } if exported_scheme(href) => {
                        Some(Target::Action(Action::Link(LinkAction::new(href.clone()))))
                    }
                    TextLinkTarget::Url { .. } => {
                        skipped_links += 1;
                        None
                    }
                    TextLinkTarget::Slide { index } => {
                        page_of_slide.get(&(*index as usize)).copied().map(goto)
                    }
                    TextLinkTarget::SlideId { slide_id } => {
                        page_of_id.get(slide_id.as_str()).copied().map(goto)
                    }
                    TextLinkTarget::Jump { jump } => {
                        jump_target(jump, *slide_index, deck_len, &page_of_slide).map(goto)
                    }
                };
                let rect = Rect::from_xywh(
                    link.x * scale,
                    link.y * scale,
                    link.width * scale,
                    link.height * scale,
                );
                if let (Some(target), Some(rect)) = (target, rect) {
                    page.add_annotation(Annotation::new_link(
                        LinkAnnotation::new(rect, target),
                        None,
                    ));
                }
            }
            page.finish();
        }
        Ok(document.finish().map(|bytes| PdfExport {
            bytes,
            slide_ids: pages.into_iter().map(|(_, id)| id).collect(),
            skipped_images: state.skipped_images,
            skipped_shadows: state.skipped_shadows,
            skipped_runs: state.skipped_runs,
            skipped_links,
        }))
    }

    fn slide_for_pdf(&self, slide_index: usize) -> Result<RenderedForPdf<'_>> {
        let scope = self.prepare_slide(slide_index)?;
        let package = self.session_render_package();
        let rendered = {
            let renderer = self.renderer();
            renderer
                .layout_scoped_slide(&package, &scope)
                .map_err(Error::from)
                .and_then(|rendered| Self::with_fonts(&renderer, rendered))
        };
        let (rendered, renderer) = match rendered {
            Err(Error::Render(RenderError::NoFont)) => {
                let fallback = crate::render::backstop_renderer()?.ok_or(RenderError::NoFont)?;
                let rendered = fallback.layout_scoped_slide(&package, &scope)?;
                (rendered, PdfRenderer::Owned(Box::new(fallback)))
            }
            rendered => (rendered?, PdfRenderer::Shared(self.renderer())),
        };
        let mut images: HashMap<String, Arc<Vec<u8>>> = HashMap::new();
        collect_assets(&rendered.display_list.primitives, &mut |asset_id| {
            if images.contains_key(asset_id) {
                return;
            }
            let bytes =
                if asset_id.starts_with("pending-media:") || asset_id.starts_with("live-media:") {
                    self.media_bytes(asset_id).ok()
                } else {
                    package
                        .media
                        .iter()
                        .find(|part| part.part_path == asset_id)
                        .map(|part| part.bytes.clone())
                };
            if let Some(bytes) = bytes {
                images.insert(asset_id.to_owned(), Arc::new(bytes));
            }
        });
        Ok(RenderedForPdf {
            list: rendered.display_list,
            renderer,
            images,
        })
    }
}

enum PdfRenderer<'a> {
    Shared(std::sync::MutexGuard<'a, SlideRenderer>),
    Owned(Box<SlideRenderer>),
}

impl PdfRenderer<'_> {
    fn fonts(&self) -> &FontStore {
        match self {
            Self::Shared(renderer) => renderer.fonts(),
            Self::Owned(renderer) => renderer.fonts(),
        }
    }
}

struct RenderedForPdf<'a> {
    list: SurfaceDisplayList,
    renderer: PdfRenderer<'a>,
    images: HashMap<String, Arc<Vec<u8>>>,
}

fn collect_assets(primitives: &[Primitive], visit: &mut dyn FnMut(&str)) {
    for primitive in primitives {
        match primitive {
            Primitive::Image {
                asset_id: Some(id), ..
            } => visit(id),
            Primitive::Chart { primitives, .. } | Primitive::Table { primitives, .. } => {
                collect_assets(primitives, visit)
            }
            _ => {}
        }
    }
}

/// Whether a link address is `http`, `https`, `mailto` or `tel`, the schemes a PDF keeps.
fn exported_scheme(href: &str) -> bool {
    href.split_once(':').is_some_and(|(scheme, _)| {
        ["http", "https", "mailto", "tel"]
            .iter()
            .any(|kept| scheme.eq_ignore_ascii_case(kept))
    })
}

fn goto(page: usize) -> Target {
    Target::Destination(Destination::Xyz(XyzDestination::new(
        page,
        Point::from_xy(0.0, 0.0),
    )))
}

/// The page a `ppaction://hlinkshowjump` link on `slide` goes to, when that slide is exported.
fn jump_target(
    jump: &str,
    slide: usize,
    deck_len: usize,
    pages: &HashMap<usize, usize>,
) -> Option<usize> {
    let jump = jump.rsplit('=').next().unwrap_or(jump).to_ascii_lowercase();
    let target = match jump.as_str() {
        "firstslide" => 0,
        "lastslide" => deck_len.checked_sub(1)?,
        "nextslide" => slide + 1,
        "previousslide" => slide.checked_sub(1)?,
        _ => return None,
    };
    pages.get(&target).copied()
}

#[derive(Default)]
struct ExportState {
    fonts: HashMap<(u64, u32), Option<Font>>,
    images: HashMap<String, Option<Image>>,
    decoder: ImageCache,
    native_images: bool,
    decoded_bytes: usize,
    decode_budget: usize,
    skipped_images: usize,
    skipped_shadows: usize,
    skipped_runs: usize,
}

/// Where a link's text sits, in slide pixels.
struct LinkArea {
    x: f32,
    y: f32,
    width: f32,
    height: f32,
    target: TextLinkTarget,
}

struct Painter<'s, 'p> {
    surface: &'s mut Surface<'p>,
    fonts: &'s FontStore,
    state: &'s mut ExportState,
    images: &'s HashMap<String, Arc<Vec<u8>>>,
    links: &'s mut Vec<LinkArea>,
}

/// A laid-out glyph as krilla places it, its metrics as fractions of the font size.
struct PlacedGlyph {
    id: GlyphId,
    range: Range<usize>,
    advance: f32,
    x_offset: f32,
    y_offset: f32,
}

impl Glyph for PlacedGlyph {
    fn glyph_id(&self) -> GlyphId {
        self.id
    }

    fn text_range(&self) -> Range<usize> {
        self.range.clone()
    }

    fn x_advance(&self, size: f32) -> f32 {
        self.advance * size
    }

    fn x_offset(&self, size: f32) -> f32 {
        self.x_offset * size
    }

    fn y_offset(&self, size: f32) -> f32 {
        self.y_offset * size
    }

    fn y_advance(&self, _size: f32) -> f32 {
        0.0
    }

    fn location(&self) -> Option<Location> {
        None
    }
}

fn normalized(value: f32) -> NormalizedF32 {
    NormalizedF32::new(value.clamp(0.0, 1.0)).unwrap_or(NormalizedF32::ONE)
}

/// An `#rrggbb` or `#rrggbbaa` color and its opacity.
fn color(value: &str) -> Option<(rgb::Color, f32)> {
    if value.eq_ignore_ascii_case("transparent") {
        return Some((rgb::Color::new(0, 0, 0), 0.0));
    }
    let [red, green, blue, alpha] = ooxml_raster::parse_hex_rgba(value.strip_prefix('#')?)?;
    Some((rgb::Color::new(red, green, blue), f32::from(alpha) / 255.0))
}

fn frame_point(x: f32, y: f32, w: f32, h: f32) -> impl Fn(f64, f64) -> (f32, f32) {
    move |px, py| (x + px as f32 * w, y + py as f32 * h)
}

fn geometry_path(commands: &[GeometryPathCommand], x: f32, y: f32, w: f32, h: f32) -> Option<Path> {
    let at = frame_point(x, y, w, h);
    let mut builder = PathBuilder::new();
    for command in commands {
        match *command {
            GeometryPathCommand::Move { x, y } => {
                let (x, y) = at(x, y);
                builder.move_to(x, y);
            }
            GeometryPathCommand::Line { x, y } => {
                let (x, y) = at(x, y);
                builder.line_to(x, y);
            }
            GeometryPathCommand::Quad { cpx, cpy, x, y } => {
                let (cpx, cpy) = at(cpx, cpy);
                let (x, y) = at(x, y);
                builder.quad_to(cpx, cpy, x, y);
            }
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => {
                let (cp1x, cp1y) = at(cp1x, cp1y);
                let (cp2x, cp2y) = at(cp2x, cp2y);
                let (x, y) = at(x, y);
                builder.cubic_to(cp1x, cp1y, cp2x, cp2y, x, y);
            }
            GeometryPathCommand::Close => builder.close(),
        }
    }
    builder.finish()
}

/// Whether `inner` lies inside `outer`, both as `(x, y, width, height)`.
fn within(inner: (f32, f32, f32, f32), outer: (f32, f32, f32, f32)) -> bool {
    const SLACK: f32 = 0.01;
    inner.0 >= outer.0 - SLACK
        && inner.1 >= outer.1 - SLACK
        && inner.0 + inner.2 <= outer.0 + outer.2 + SLACK
        && inner.1 + inner.3 <= outer.1 + outer.3 + SLACK
}

fn rect_path(x: f32, y: f32, w: f32, h: f32) -> Option<Path> {
    let mut builder = PathBuilder::new();
    builder.push_rect(Rect::from_xywh(x, y, w, h)?);
    builder.finish()
}

/// The points a path passes through, as the raster finds a line's ends.
fn path_points(
    commands: &[GeometryPathCommand],
    x: f32,
    y: f32,
    w: f32,
    h: f32,
) -> Vec<(f32, f32)> {
    let at = frame_point(x, y, w, h);
    let mut points: Vec<(f32, f32)> = Vec::new();
    for command in commands {
        let visited: &[(f64, f64)] = match command {
            GeometryPathCommand::Move { x, y } | GeometryPathCommand::Line { x, y } => &[(*x, *y)],
            GeometryPathCommand::Quad { cpx, cpy, x, y } => &[(*cpx, *cpy), (*x, *y)],
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => &[(*cp1x, *cp1y), (*cp2x, *cp2y), (*x, *y)],
            GeometryPathCommand::Close => &[],
        };
        for (px, py) in visited {
            let point = at(*px, *py);
            if points.last() != Some(&point) {
                points.push(point);
            }
        }
    }
    points
}

/// One line end's outline at `tip`, pointing along `(ux, uy)`, and whether it is filled.
fn line_end_path(end: &StrokeEnd, (tx, ty): (f32, f32), ux: f32, uy: f32) -> Option<(Path, bool)> {
    let half = end.width / 2.0;
    let (nx, ny) = (-uy * half, ux * half);
    let (bx, by) = (tx - ux * end.length, ty - uy * end.length);
    let mut builder = PathBuilder::new();
    let filled = match end.kind.as_str() {
        "triangle" => {
            builder.move_to(tx, ty);
            builder.line_to(bx + nx, by + ny);
            builder.line_to(bx - nx, by - ny);
            builder.close();
            true
        }
        "stealth" => {
            builder.move_to(tx, ty);
            builder.line_to(bx + nx, by + ny);
            builder.line_to(tx - ux * end.length * 0.6, ty - uy * end.length * 0.6);
            builder.line_to(bx - nx, by - ny);
            builder.close();
            true
        }
        "arrow" => {
            builder.move_to(bx + nx, by + ny);
            builder.line_to(tx, ty);
            builder.line_to(bx - nx, by - ny);
            false
        }
        "diamond" => {
            let (ax, ay) = (ux * end.length / 2.0, uy * end.length / 2.0);
            builder.move_to(tx + ax, ty + ay);
            builder.line_to(tx + nx, ty + ny);
            builder.line_to(tx - ax, ty - ay);
            builder.line_to(tx - nx, ty - ny);
            builder.close();
            true
        }
        "oval" => {
            let (rx, ry) = (end.length / 2.0, half);
            for step in 0..=32 {
                let angle = step as f32 / 32.0 * std::f32::consts::TAU;
                let (ex, ey) = (rx * angle.cos(), ry * angle.sin());
                let point = (tx + ex * ux - ey * uy, ty + ex * uy + ey * ux);
                if step == 0 {
                    builder.move_to(point.0, point.1);
                } else {
                    builder.line_to(point.0, point.1);
                }
            }
            builder.close();
            true
        }
        _ => return None,
    };
    builder.finish().map(|path| (path, filled))
}

/// The paint and opacity a display-list paint fills `x, y, w, h` with, as the raster places it.
fn paint_of(paint: &SlidePaint, x: f32, y: f32, w: f32, h: f32) -> Option<(Paint, f32)> {
    match paint {
        SlidePaint::Solid { color: value } => {
            let (color, opacity) = color(value)?;
            Some((color.into(), opacity))
        }
        SlidePaint::Gradient {
            gradient_type,
            angle_deg,
            stops,
        } => {
            let mut sorted: Vec<(f32, rgb::Color, f32)> = stops
                .iter()
                .filter_map(|stop| {
                    let (value, opacity) = color(&stop.color)?;
                    Some((stop.position.clamp(0.0, 1.0), value, opacity))
                })
                .collect();
            sorted.sort_by(|left, right| left.0.total_cmp(&right.0));
            let (_, first, first_opacity) = *sorted.first()?;
            if sorted.len() == 1 {
                return Some((first.into(), first_opacity));
            }
            let stops: Vec<Stop> = sorted
                .into_iter()
                .map(|(position, value, opacity)| Stop {
                    offset: normalized(position),
                    color: value.into(),
                    opacity: normalized(opacity),
                })
                .collect();
            let center_x = x + w / 2.0;
            let center_y = y + h / 2.0;
            let radius = w.hypot(h) / 2.0;
            let paint: Paint = match gradient_type {
                GradientType::Linear => {
                    let radians = angle_deg.unwrap_or(0.0).to_radians();
                    LinearGradient {
                        x1: center_x - radians.cos() * radius,
                        y1: center_y - radians.sin() * radius,
                        x2: center_x + radians.cos() * radius,
                        y2: center_y + radians.sin() * radius,
                        transform: Transform::identity(),
                        spread_method: SpreadMethod::Pad,
                        stops,
                        anti_alias: true,
                    }
                    .into()
                }
                GradientType::Radial | GradientType::Rectangular | GradientType::Path => {
                    RadialGradient {
                        fx: center_x,
                        fy: center_y,
                        fr: 0.0,
                        cx: center_x,
                        cy: center_y,
                        cr: radius,
                        transform: Transform::identity(),
                        spread_method: SpreadMethod::Pad,
                        stops,
                        anti_alias: true,
                    }
                    .into()
                }
            };
            Some((paint, 1.0))
        }
    }
}

fn stroke_of(stroke: &SlideStroke, frame: [f32; 4]) -> Option<Stroke> {
    if !stroke.width.is_finite() || stroke.width <= 0.0 {
        return None;
    }
    let [x, y, w, h] = frame;
    let (paint, opacity) = match &stroke.paint {
        Some(paint) => paint_of(paint, x, y, w, h)?,
        None => {
            let (value, opacity) = color(&stroke.color)?;
            (value.into(), opacity)
        }
    };
    Some(Stroke {
        paint,
        width: stroke.width,
        opacity: normalized(opacity),
        line_join: match stroke.join.as_deref() {
            Some("round") => LineJoin::Round,
            Some("bevel") => LineJoin::Bevel,
            _ => LineJoin::Miter,
        },
        dash: stroke.dashed.then(|| StrokeDash {
            array: vec![3.0_f32.max(stroke.width * 2.0), 2.0_f32.max(stroke.width)],
            offset: 0.0,
        }),
        ..Stroke::default()
    })
}

/// The rotate-and-flip a primitive applies about its centre, as the raster does.
fn local_transform(
    x: f32,
    y: f32,
    w: f32,
    h: f32,
    transform: &SlideTransform,
) -> Option<Transform> {
    if transform.is_identity() {
        return None;
    }
    let (cx, cy) = (x + w / 2.0, y + h / 2.0);
    let radians = transform.rotation_deg.to_radians();
    let (sin, cos) = radians.sin_cos();
    let sx = if transform.flip_h { -1.0 } else { 1.0 };
    let sy = if transform.flip_v { -1.0 } else { 1.0 };
    let (a, b, c, d) = (cos * sx, sin * sx, -sin * sy, cos * sy);
    Some(Transform::from_row(
        a,
        b,
        c,
        d,
        cx - a * cx - c * cy,
        cy - b * cx - d * cy,
    ))
}

fn frame_of(primitive: &Primitive) -> (f32, f32, f32, f32, &SlideTransform) {
    match primitive {
        Primitive::Shape {
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Image {
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::TextBox {
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Placeholder {
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Chart {
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Table {
            x,
            y,
            w,
            h,
            transform,
            ..
        } => (*x, *y, *w, *h, transform),
    }
}

/// Byte offsets in `text` of each UTF-16 unit, and its length at the end.
fn utf16_bytes(text: &str) -> Vec<usize> {
    let mut offsets = Vec::with_capacity(text.len() + 1);
    for (byte, ch) in text.char_indices() {
        for _ in 0..ch.len_utf16() {
            offsets.push(byte);
        }
    }
    offsets.push(text.len());
    offsets
}

impl Painter<'_, '_> {
    fn paint_list(&mut self, list: &SurfaceDisplayList) {
        if let Some(background) = &list.background
            && let (Some((paint, opacity)), Some(path)) = (
                paint_of(background, 0.0, 0.0, list.width, list.height),
                rect_path(0.0, 0.0, list.width, list.height),
            )
        {
            self.fill(&path, paint, opacity, FillRule::NonZero);
        }
        for primitive in &list.primitives {
            self.paint(primitive, true);
        }
    }

    fn fill(&mut self, path: &Path, paint: Paint, opacity: f32, rule: FillRule) {
        self.surface.set_stroke(None);
        self.surface.set_fill(Some(Fill {
            paint,
            opacity: normalized(opacity),
            rule,
        }));
        self.surface.draw_path(path);
    }

    fn stroke(&mut self, path: &Path, stroke: Stroke) {
        self.surface.set_fill(None);
        self.surface.set_stroke(Some(stroke));
        self.surface.draw_path(path);
    }

    fn paint(&mut self, primitive: &Primitive, linkable: bool) {
        let (x, y, w, h, transform) = frame_of(primitive);
        let local = local_transform(x, y, w, h, transform);
        if let Some(local) = &local {
            self.surface.push_transform(local);
        }
        match primitive {
            Primitive::Shape {
                path,
                fill,
                stroke,
                clip,
                even_odd,
                shadow,
                ..
            } => {
                self.state.skipped_shadows += usize::from(shadow.is_some());
                self.paint_shape(
                    [x, y, w, h],
                    path,
                    fill.as_ref(),
                    stroke.as_ref(),
                    clip.as_deref(),
                    *even_odd,
                );
            }
            Primitive::Image {
                asset_id,
                effects,
                crop,
                destination,
                path,
                stroke,
                shadow,
                ..
            } => {
                self.state.skipped_shadows += usize::from(shadow.is_some());
                self.paint_image(
                    [x, y, w, h],
                    asset_id.as_deref(),
                    effects,
                    *crop,
                    *destination,
                    path.as_deref(),
                    stroke.as_ref(),
                );
            }
            Primitive::TextBox {
                lines,
                paragraphs,
                overflow,
                text_shadow,
                ..
            } => {
                self.state.skipped_shadows += usize::from(text_shadow.is_some());
                if !lines.is_empty() {
                    let clipped = !*overflow
                        && rect_path(x, y, w, h)
                            .map(|path| self.surface.push_clip_path(&path, &FillRule::NonZero))
                            .is_some();
                    self.paint_lines(lines);
                    if clipped {
                        self.surface.pop();
                    }
                    if linkable && local.is_none() {
                        self.collect_links(paragraphs, lines);
                    }
                }
            }
            Primitive::Placeholder { .. } => {}
            Primitive::Chart { primitives, .. } | Primitive::Table { primitives, .. } => {
                if let Some(path) = rect_path(x, y, w, h) {
                    self.surface.push_clip_path(&path, &FillRule::NonZero);
                    for child in primitives {
                        self.paint(child, linkable && local.is_none());
                    }
                    self.surface.pop();
                }
            }
        }
        if local.is_some() {
            self.surface.pop();
        }
    }

    fn paint_shape(
        &mut self,
        frame: [f32; 4],
        commands: &[GeometryPathCommand],
        fill: Option<&SlidePaint>,
        stroke: Option<&SlideStroke>,
        clip: Option<&[GeometryPathCommand]>,
        even_odd: bool,
    ) {
        let [x, y, w, h] = frame;
        let Some(path) = geometry_path(commands, x, y, w, h) else {
            return;
        };
        let clipped = clip
            .and_then(|commands| geometry_path(commands, x, y, w, h))
            .map(|clip| self.surface.push_clip_path(&clip, &FillRule::NonZero))
            .is_some();
        if let Some((paint, opacity)) = fill.and_then(|fill| paint_of(fill, x, y, w, h)) {
            let rule = if even_odd {
                FillRule::EvenOdd
            } else {
                FillRule::NonZero
            };
            self.fill(&path, paint, opacity, rule);
        }
        if let Some(slide_stroke) = stroke
            && let Some(line) = stroke_of(slide_stroke, frame)
        {
            self.stroke(&path, line.clone());
            self.paint_line_ends(commands, frame, slide_stroke, line);
        }
        if clipped {
            self.surface.pop();
        }
    }

    fn paint_line_ends(
        &mut self,
        commands: &[GeometryPathCommand],
        [x, y, w, h]: [f32; 4],
        stroke: &SlideStroke,
        mut line: Stroke,
    ) {
        if stroke.head_end.is_none() && stroke.tail_end.is_none() {
            return;
        }
        let points = path_points(commands, x, y, w, h);
        let count = points.len();
        if count < 2 {
            return;
        }
        line.dash = None;
        line.line_join = LineJoin::Miter;
        for (end, (from, tip)) in [
            (&stroke.head_end, (points[1], points[0])),
            (&stroke.tail_end, (points[count - 2], points[count - 1])),
        ] {
            let Some(end) = end else {
                continue;
            };
            let (dx, dy) = (tip.0 - from.0, tip.1 - from.1);
            let distance = dx.hypot(dy);
            if !distance.is_finite() || distance < 1e-6 {
                continue;
            }
            let Some((path, filled)) = line_end_path(end, tip, dx / distance, dy / distance) else {
                continue;
            };
            if filled {
                let opacity = line.opacity.get();
                self.fill(&path, line.paint.clone(), opacity, FillRule::NonZero);
            } else {
                self.stroke(&path, line.clone());
            }
        }
    }

    /// The picture for `asset_id` with `effects`, embedded once: PNG, JPEG, GIF and WebP as they
    /// are, anything else decoded as the raster decodes it.
    fn image(&mut self, asset_id: &str, effects: &[pptx_render::ImageEffect]) -> Option<Image> {
        let key = format!("{asset_id}\u{0}{effects:?}");
        if let Some(cached) = self.state.images.get(&key) {
            return cached.clone();
        }
        let bytes = self.images.get(asset_id)?.clone();
        let native = if effects.is_empty() && self.state.native_images {
            let data: krilla::Data = Arc::clone(&bytes).into();
            if bytes.starts_with(b"\x89PNG") {
                Image::from_png(data, true).ok()
            } else if bytes.starts_with(&[0xFF, 0xD8, 0xFF]) {
                Image::from_jpeg(data, true).ok()
            } else if bytes.starts_with(b"GIF8") {
                Image::from_gif(data, true).ok()
            } else if bytes.len() > 12 && &bytes[0..4] == b"RIFF" && &bytes[8..12] == b"WEBP" {
                Image::from_webp(data, true).ok()
            } else {
                None
            }
        } else {
            None
        };
        let image = native.or_else(|| {
            let picture = self
                .state
                .decoder
                .decode_picture(asset_id, &bytes, effects, self.fonts)?;
            let decoded = self.state.decoded_bytes.checked_add(picture.rgba.len())?;
            if decoded > self.state.decode_budget {
                return None;
            }
            self.state.decoded_bytes = decoded;
            Some(Image::from_rgba8(
                picture.rgba,
                picture.width,
                picture.height,
            ))
        });
        self.state.images.insert(key, image.clone());
        image
    }

    #[allow(clippy::too_many_arguments)]
    fn paint_image(
        &mut self,
        frame: [f32; 4],
        asset_id: Option<&str>,
        effects: &[pptx_render::ImageEffect],
        crop: ImageCrop,
        destination: Option<ImageDestination>,
        commands: Option<&[GeometryPathCommand]>,
        stroke: Option<&SlideStroke>,
    ) {
        let [x, y, w, h] = frame;
        let outline = match commands {
            Some(commands) => geometry_path(commands, x, y, w, h),
            None => rect_path(x, y, w, h),
        };
        let Some(outline) = outline else {
            return;
        };
        let (kept_x, kept_y) = crop.kept();
        let target = destination.map_or((x, y, w, h), |rect| (rect.x, rect.y, rect.w, rect.h));
        if kept_x > 0.0 && kept_y > 0.0 && target.2 > 0.0 && target.3 > 0.0 {
            match asset_id.and_then(|asset_id| self.image(asset_id, effects)) {
                Some(image) => {
                    let bounded =
                        !crop.is_whole() || commands.is_some() || !within(target, (x, y, w, h));
                    if bounded {
                        self.surface.push_clip_path(&outline, &FillRule::NonZero);
                    }
                    let (dx, dy, dw, dh) = target;
                    let width = dw / kept_x;
                    let height = dh / kept_y;
                    self.surface.push_transform(&Transform::from_translate(
                        dx - crop.left * width,
                        dy - crop.top * height,
                    ));
                    if let Some(size) = Size::from_wh(width, height) {
                        self.surface.draw_image(image, size);
                    }
                    self.surface.pop();
                    if bounded {
                        self.surface.pop();
                    }
                }
                None => self.state.skipped_images += 1,
            }
        }
        if let Some(line) = stroke.and_then(|stroke| stroke_of(stroke, frame)) {
            self.stroke(&outline, line);
        }
    }

    fn font(&mut self, id: u32) -> Option<Font> {
        let key = (self.fonts.id(), id);
        if let Some(font) = self.state.fonts.get(&key) {
            return font.clone();
        }
        let font = self
            .fonts
            .font_bytes(FontId::from_u32(id))
            .ok()
            .and_then(|bytes| Font::new(bytes.to_vec().into(), 0));
        self.state.fonts.insert(key, font.clone());
        font
    }

    fn paint_lines(&mut self, lines: &[PositionedTextLine]) {
        for line in lines {
            for run in &line.runs {
                self.paint_highlight(run, line.baseline);
            }
            for run in &line.runs {
                self.paint_run(run, line.baseline);
            }
        }
    }

    fn rect(&mut self, x: f32, y: f32, w: f32, h: f32, value: &str) {
        if let (Some((paint, opacity)), Some(path)) = (color(value), rect_path(x, y, w, h)) {
            self.fill(&path, paint.into(), opacity, FillRule::NonZero);
        }
    }

    fn paint_highlight(&mut self, run: &PositionedTextRun, baseline: f32) {
        let Some(highlight) = &run.highlight else {
            return;
        };
        let baseline = baseline - run.baseline_offset_px;
        self.rect(
            run.x,
            baseline - run.font_size_px * HIGHLIGHT_ASCENT,
            run.width,
            run.font_size_px * (HIGHLIGHT_ASCENT + HIGHLIGHT_DESCENT),
            highlight,
        );
    }

    fn paint_run(&mut self, run: &PositionedTextRun, baseline: f32) {
        let size = run.font_size_px;
        if !size.is_finite() || size <= 0.0 {
            return;
        }
        let baseline = baseline - run.baseline_offset_px;
        if !run.glyphs.is_empty() {
            match (self.font(run.font_id), color(&run.color)) {
                (Some(font), Some((paint, opacity))) => {
                    let units = utf16_bytes(&run.text);
                    let byte = |cluster: u32| {
                        let index = cluster.saturating_sub(run.start) as usize;
                        units[index.min(units.len() - 1)]
                    };
                    let mut clusters: Vec<u32> =
                        run.glyphs.iter().map(|glyph| glyph.cluster).collect();
                    clusters.sort_unstable();
                    clusters.dedup();
                    let glyphs: Vec<PlacedGlyph> = run
                        .glyphs
                        .iter()
                        .enumerate()
                        .map(|(index, glyph)| {
                            let start = byte(glyph.cluster);
                            let end = clusters
                                .iter()
                                .find(|cluster| **cluster > glyph.cluster)
                                .map_or(run.text.len(), |next| byte(*next))
                                .max(start);
                            let advance = run
                                .glyphs
                                .get(index + 1)
                                .map_or(glyph.advance, |next| next.x - glyph.x);
                            PlacedGlyph {
                                id: GlyphId::new(glyph.glyph_id),
                                range: start..end,
                                advance: advance / size,
                                x_offset: glyph.x_offset / size,
                                y_offset: (baseline - glyph.y_offset) / size,
                            }
                        })
                        .collect();
                    self.surface.set_stroke(None);
                    self.surface.set_fill(Some(Fill {
                        paint: paint.into(),
                        opacity: normalized(opacity),
                        rule: FillRule::NonZero,
                    }));
                    self.surface.draw_glyphs(
                        Point::from_xy(run.glyphs[0].x, baseline),
                        &glyphs,
                        font,
                        &run.text,
                        size,
                        false,
                    );
                }
                _ => self.state.skipped_runs += 1,
            }
        }
        let thickness = 1.0_f32.max(size * 0.05);
        if run.underline {
            self.rect(
                run.x,
                baseline + size * 0.08,
                run.width,
                thickness,
                &run.color,
            );
        }
        let strike_y = baseline - size * 0.3;
        let offsets: &[f32] = match run.strike.as_deref() {
            Some("sngStrike") => &[0.0],
            Some("dblStrike") => &[-thickness, thickness],
            _ => &[],
        };
        for offset in offsets {
            self.rect(run.x, strike_y + offset, run.width, thickness, &run.color);
        }
    }

    /// Each linked span's area on every line it covers, as the slideshow finds it.
    fn collect_links(
        &mut self,
        paragraphs: &[pptx_render::TextParagraph],
        lines: &[PositionedTextLine],
    ) {
        let x_at = |line: &PositionedTextLine, position: u32, fallback: f32| {
            line.caret_stops
                .iter()
                .find(|stop| stop.position == position)
                .map_or(fallback, |stop| stop.x)
        };
        let mut offset = 0u32;
        for paragraph in paragraphs {
            let start = offset;
            offset += paragraph
                .runs
                .iter()
                .map(|run| run.text.encode_utf16().count() as u32)
                .sum::<u32>()
                + 1;
            for link in &paragraph.links {
                let (from, to) = (start + link.start, start + link.end);
                for line in lines {
                    let mut left = f32::INFINITY;
                    let mut right = f32::NEG_INFINITY;
                    for run in &line.runs {
                        let begin = run.start.max(from);
                        let end = run.end.min(to);
                        if begin >= end {
                            continue;
                        }
                        left = left.min(x_at(line, begin, run.x));
                        right = right.max(x_at(line, end, run.x + run.width));
                    }
                    if right > left {
                        self.links.push(LinkArea {
                            x: left,
                            y: line.y,
                            width: right - left,
                            height: line.height,
                            target: link.target.clone(),
                        });
                    }
                }
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn blue_png() -> Vec<u8> {
        let mut bytes = Vec::new();
        let mut encoder = png::Encoder::new(&mut bytes, 4, 4);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header().unwrap();
        writer
            .write_image_data(&[0, 0, 255, 255].repeat(16))
            .unwrap();
        writer.finish().unwrap();
        bytes
    }

    fn clip_operators(destination: ImageDestination) -> usize {
        let mut document = Document::new();
        let mut page = document.start_page_with(PageSettings::from_wh(200.0, 200.0).unwrap());
        let fonts = FontStore::new();
        let mut state = ExportState {
            native_images: true,
            decode_budget: MAX_DECODED_BYTES,
            ..ExportState::default()
        };
        let images = HashMap::from([("photo".to_owned(), Arc::new(blue_png()))]);
        let mut links = Vec::new();
        {
            let mut surface = page.surface();
            let mut painter = Painter {
                surface: &mut surface,
                fonts: &fonts,
                state: &mut state,
                images: &images,
                links: &mut links,
            };
            painter.paint_image(
                [20.0, 20.0, 100.0, 100.0],
                Some("photo"),
                &[],
                ImageCrop::default(),
                Some(destination),
                None,
                None,
            );
            surface.finish();
        }
        page.finish();
        let bytes = document.finish().unwrap();
        let pdf = lopdf::Document::load_mem(&bytes).unwrap();
        let page = pdf.get_pages()[&1];
        let content = pdf.get_page_content(page).unwrap();
        lopdf::content::Content::decode(&content)
            .unwrap()
            .operations
            .iter()
            .filter(|operation| operation.operator == "W" || operation.operator == "W*")
            .count()
    }

    #[test]
    fn a_picture_placed_past_its_frame_is_clipped_to_the_frame() {
        let inside = clip_operators(ImageDestination {
            x: 30.0,
            y: 30.0,
            w: 80.0,
            h: 80.0,
        });
        assert_eq!(inside, 0);
        let past = clip_operators(ImageDestination {
            x: 0.0,
            y: 0.0,
            w: 200.0,
            h: 200.0,
        });
        assert_eq!(past, 1);
    }

    #[test]
    fn decoded_pictures_past_the_export_budget_are_skipped() {
        let mut presentation = Presentation::open(include_bytes!(
            "../../../apps/demo/public/betteroffice-demo.pptx"
        ))
        .unwrap();
        presentation
            .register_font(
                "Arial",
                false,
                false,
                include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"),
            )
            .unwrap();
        let options = PdfOptions::default();
        let decoded = presentation
            .write_pdf(&options, false, MAX_DECODED_BYTES)
            .unwrap()
            .unwrap();
        assert_eq!(decoded.skipped_images, 0);
        let bounded = presentation.write_pdf(&options, false, 0).unwrap().unwrap();
        assert!(bounded.skipped_images > 0);
        assert_eq!(bounded.slide_ids, decoded.slide_ids);
    }
}
