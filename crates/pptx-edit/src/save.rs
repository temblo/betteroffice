//! Baseline-diff write-back: the live CRDT state is compared against the
//! package's seeded baseline snapshot and only differences are written.

use std::collections::{BTreeMap, HashMap, HashSet};

use base64::Engine as _;
use ooxml_drawingml::{ColorValue, ShapeFill};
use pptx_parse::{
    AltTextWrite, BackgroundWrite, Bullet, CommentAuthorWrite, CommentFlavor, CommentSlide,
    CommentWrite, CommentsWrite, DeckWrite, EffectTarget, EffectWrite, GroupAdd,
    InheritedTransform, LinkWrite, MediaTimingWrite, NotesWrite, ParagraphWrite, ParentWrite,
    PictureAdd, PictureCrop, PptxPackage, RunProperties, RunWrite, SectionWrite, ShapeAdd,
    ShapeNode, ShapePatch, ShapeWrite, SlideSizeWrite, SlideWrite, TableAdd, TextAutofit,
    TextTarget, TextWrite, TimingWrite, TransitionWrite,
};
use yrs::Transact;

use crate::comments::{comment_copy_origins, copied_comment_id, derived_guid, seeded_comment_id};
use crate::deck::baseline_snapshot;
use crate::inherit::{SlideContext, layout_geometry, layout_transform};
use crate::paragraph::find_placeholder;
use crate::{
    CommentSnapshot, DeckSession, DeckSnapshot, EditError, EditResult, ParagraphSnapshot, RunLink,
    ShapeKind, ShapeSnapshot, SlideSnapshot, StorySnapshot, TextRunSnapshot,
};

impl DeckSession {
    /// Serializes the deck with all edits applied. Untouched slides keep their
    /// exact source part bytes; edited slides are patched at the XML level.
    pub fn save(&self) -> EditResult<Vec<u8>> {
        self.save_with_autofit(&HashMap::new())
    }

    #[doc(hidden)]
    pub fn save_with_autofit(&self, autofit: &HashMap<String, TextAutofit>) -> EditResult<Vec<u8>> {
        self.save_with_autofit_resolver(|_, _| Ok(autofit.clone()))
    }

    #[doc(hidden)]
    pub fn save_with_autofit_resolver(
        &self,
        resolve: impl FnOnce(&DeckSnapshot, &DeckSnapshot) -> EditResult<HashMap<String, TextAutofit>>,
    ) -> EditResult<Vec<u8>> {
        if !self.package.has_parts() {
            return Err(EditError::Write(
                "this session carries no source file bytes; open it from the \
                 file, or from the update plus the source file, to save"
                    .to_owned(),
            ));
        }
        let themes = crate::themes::live_overrides(&self.doc.transact());
        let themed;
        let package = if themes.is_empty() {
            self.package.as_ref()
        } else {
            let mut package = self.package.as_ref().clone();
            crate::themes::apply_overrides(&mut package, &themes);
            themed = package;
            &themed
        };
        let current = crate::deck::snapshot_doc(&self.doc, package)?;
        if let Some(attribute) =
            crate::source_run_properties::unrecovered_attribute(&self.doc, &current)
        {
            return Err(EditError::Write(format!(
                "run {attribute} could not be recovered from the source file for some \
                 restored text, and saving now would drop it"
            )));
        }
        let baseline = baseline_snapshot(package)?;
        let east_asian_fonts = collect_east_asian_fonts(&self.doc, &current)?;
        let masters = if self.masters_materialized() {
            self.master_snapshots(&self.package)?
        } else {
            Vec::new()
        };
        let size = size_write(self)?;
        let sections = sections_write(self, &current, &baseline)?;
        let charts = crate::chart::chart_writes(&self.doc.transact(), &self.package);
        if current == baseline
            && charts.is_empty()
            && themes.is_empty()
            && east_asian_fonts.is_empty()
            && size.is_none()
            && sections.is_none()
            && parent_writes(self, &masters, &HashMap::new())?.is_empty()
        {
            return pptx_parse::write_pptx(&self.package)
                .map_err(|error| EditError::Write(error.to_string()));
        }
        let autofit = resolve(&current, &baseline)?;
        let copy_origins = comment_copy_origins(&self.doc.transact())?;
        let mut deck = deck_write(
            &current,
            &baseline,
            self,
            &autofit,
            &copy_origins,
            &east_asian_fonts,
        )?;
        deck.size = size;
        deck.sections = sections;
        deck.parents = parent_writes(self, &masters, &autofit)?;
        deck.charts = charts;
        deck.themes = crate::themes::theme_writes(&themes);
        pptx_parse::write_pptx_with_edits(package, &deck)
            .map_err(|error| EditError::Write(error.to_string()))
    }
}

pub(crate) type EastAsianFonts = HashMap<String, Vec<Vec<Option<String>>>>;

pub(crate) fn collect_east_asian_fonts(
    doc: &yrs::Doc,
    snapshot: &DeckSnapshot,
) -> EditResult<EastAsianFonts> {
    let txn = doc.transact();
    let mut fonts = HashMap::new();
    for slide in &snapshot.slides {
        collect_shape_east_asian_fonts(&txn, &slide.shapes, &mut fonts)?;
    }
    Ok(fonts)
}

fn collect_shape_east_asian_fonts(
    txn: &yrs::Transaction<'_>,
    shapes: &[ShapeSnapshot],
    fonts: &mut EastAsianFonts,
) -> EditResult<()> {
    for shape in shapes {
        for story in &shape.text_stories {
            let story_fonts = crate::story::story_east_asian_fonts_by_id(txn, &story.id)?;
            if story_fonts
                .iter()
                .any(|paragraph| paragraph.iter().any(Option::is_some))
            {
                fonts.insert(story.id.clone(), story_fonts);
            }
        }
        collect_shape_east_asian_fonts(txn, &shape.children, fonts)?;
    }
    Ok(())
}

fn shape_has_east_asian_fonts(shape: &ShapeSnapshot, fonts: &EastAsianFonts) -> bool {
    shape
        .text_stories
        .iter()
        .any(|story| fonts.contains_key(&story.id))
        || shape
            .children
            .iter()
            .any(|child| shape_has_east_asian_fonts(child, fonts))
}

fn slide_has_east_asian_fonts(slide: &SlideSnapshot, fonts: &EastAsianFonts) -> bool {
    slide
        .shapes
        .iter()
        .any(|shape| shape_has_east_asian_fonts(shape, fonts))
}

fn deck_write(
    current: &DeckSnapshot,
    baseline: &DeckSnapshot,
    session: &DeckSession,
    autofit: &HashMap<String, TextAutofit>,
    copy_origins: &HashMap<String, String>,
    east_asian_fonts: &EastAsianFonts,
) -> EditResult<DeckWrite> {
    let package = session.package();
    let unlocked = session.unlocked_shapes()?;
    let baseline_slides: HashMap<&str, &SlideSnapshot> = baseline
        .slides
        .iter()
        .map(|slide| (slide.id.as_str(), slide))
        .collect();
    let slide_indices: HashMap<String, usize> = current
        .slides
        .iter()
        .enumerate()
        .map(|(index, slide)| (slide.id.clone(), index))
        .collect();
    let mut assets = Vec::new();
    for slide in &current.slides {
        crate::media::live_media_keys(&slide.shapes, &mut assets);
    }
    let media: HashMap<String, (String, Vec<u8>)> = assets
        .into_iter()
        .map(|asset| session.media_file(&asset).map(|file| (asset, file)))
        .collect::<EditResult<_>>()?;
    let mut slides = Vec::with_capacity(current.slides.len());
    for slide in &current.slides {
        let mut context = SlideContext::new(
            package,
            slide.source_part_path.as_deref(),
            slide.layout_part_path.as_deref(),
        );
        context.slide_indices = Some(&slide_indices);
        context.media = Some(&media);
        let write = match baseline_slides.get(slide.id.as_str()) {
            Some(base)
                if *base == slide && !slide_has_east_asian_fonts(slide, east_asian_fonts) =>
            {
                SlideWrite::Keep {
                    part_path: source_part_path(slide)?,
                }
            }
            Some(base) => SlideWrite::Patch {
                part_path: source_part_path(slide)?,
                shapes: Writes::new(&unlocked, &base.shapes, autofit, &context, east_asian_fonts)
                    .slide(&slide.shapes)?,
                background: background_write(session, slide, base)?,
                layout_part_path: changed_layout(slide, base),
                hidden: (slide.hidden != base.hidden).then(|| slide.hidden.unwrap_or(false)),
                transition: transition_write(slide, base),
                timing: with_media(
                    timing_changed(slide, base).then(|| timing_write(slide, Some(base))),
                    slide,
                ),
            },
            None if slide.source_part_path.is_some() => {
                let mut base = baseline
                    .slides
                    .iter()
                    .find(|base| base.source_part_path == slide.source_part_path)
                    .ok_or_else(|| EditError::Write("duplicate source slide is missing".into()))?
                    .clone();
                let old_id = base.id.clone();
                for shape in &mut base.shapes {
                    rename_duplicate_shape(shape, &old_id, &slide.id);
                }
                crate::motion::rename_duplicate_animations(
                    &mut base.animations,
                    &old_id,
                    &slide.id,
                );
                SlideWrite::Clone {
                    part_path: source_part_path(slide)?,
                    shapes: Writes::new(
                        &unlocked,
                        &base.shapes,
                        autofit,
                        &context,
                        east_asian_fonts,
                    )
                    .slide(&slide.shapes)?,
                    background: background_write(session, slide, &base)?,
                    layout_part_path: changed_layout(slide, &base),
                    hidden: (slide.hidden != base.hidden).then(|| slide.hidden.unwrap_or(false)),
                    transition: transition_write(slide, &base),
                    timing: with_media(
                        timing_changed(slide, &base).then(|| timing_write(slide, Some(&base))),
                        slide,
                    ),
                }
            }
            None => SlideWrite::Add {
                name: slide.name.clone(),
                layout_part_path: slide.layout_part_path.clone(),
                shapes: Writes::new(&unlocked, &[], autofit, &context, east_asian_fonts)
                    .slide(&slide.shapes)?,
                background: match &slide.background_picture {
                    Some(picture) => Some(picture_background(session, picture)?),
                    None => slide
                        .background
                        .clone()
                        .map(|fill| BackgroundWrite::Set(Box::new(fill))),
                },
                hidden: slide.hidden == Some(true),
                transition: slide.transition.clone().map(TransitionWrite::Set),
                timing: with_media(
                    (!slide.animations.is_empty()).then(|| timing_write(slide, None)),
                    slide,
                ),
            },
        };
        slides.push(write);
    }
    Ok(DeckWrite {
        slides,
        comments: comments_write(current, baseline, package, copy_origins),
        notes: notes_write(current, baseline),
        ..DeckWrite::default()
    })
}

/// `timing` with the playback of the slide's media shapes an edit added or set; a slide whose
/// effects stayed keeps its main sequence.
fn with_media(timing: Option<TimingWrite>, slide: &SlideSnapshot) -> Option<TimingWrite> {
    fn collect(shapes: &[ShapeSnapshot], path: &mut Vec<usize>, found: &mut Vec<MediaTimingWrite>) {
        for (position, shape) in shapes.iter().enumerate() {
            path.push(position);
            if let Some(media) = shape.media.as_ref().filter(|media| media.edited) {
                found.push(MediaTimingWrite {
                    target: EffectTarget::Path(path.clone()),
                    kind: media.kind,
                    auto_play: media.options.play == crate::MediaPlay::Auto,
                    loops: media.options.loops,
                    hide_when_stopped: media.options.hide_when_stopped,
                    volume: media.options.volume,
                    muted: media.options.muted,
                    duration_ms: media.duration_ms,
                });
            }
            collect(&shape.children, path, found);
            path.pop();
        }
    }
    let mut media = Vec::new();
    collect(&slide.shapes, &mut Vec::new(), &mut media);
    if media.is_empty() {
        return timing;
    }
    let mut timing = timing.unwrap_or(TimingWrite {
        keep_main_sequence: true,
        ..TimingWrite::default()
    });
    timing.media = media;
    Some(timing)
}

/// The transition to write when an edit changed it.
fn transition_write(current: &SlideSnapshot, baseline: &SlideSnapshot) -> Option<TransitionWrite> {
    (current.transition != baseline.transition).then(|| match &current.transition {
        Some(transition) => TransitionWrite::Set(transition.clone()),
        None => TransitionWrite::Clear,
    })
}

/// The paragraph ranges an effect on text plays: each group of a by-paragraph build, or the
/// range of an effect on part of the text, kept within the text.
fn played_ranges(effect: &crate::AnimationSnapshot, shape: &ShapeSnapshot) -> Vec<[u32; 2]> {
    if effect.by_paragraph {
        let groups = crate::motion::paragraph_groups(shape);
        return if groups.is_empty() {
            vec![[0, 0]]
        } else {
            groups
        };
    }
    let last = shape
        .text_stories
        .first()
        .map_or(0, |story| story.paragraphs.len().saturating_sub(1) as u32);
    effect
        .paragraphs
        .map(|[start, end]| [start.min(last), end.min(last)])
        .into_iter()
        .collect()
}

/// The ranges a kept effect's nodes are written with when the text moved under them since the
/// file; `None` while they still fit.
fn moved_ranges(
    effect: &crate::AnimationSnapshot,
    shape: &ShapeSnapshot,
    base: Option<&SlideSnapshot>,
) -> Option<Vec<[u32; 2]>> {
    if !effect.by_paragraph && effect.paragraphs.is_none() {
        return None;
    }
    let ranges = played_ranges(effect, shape);
    let before = base
        .and_then(|base| crate::motion::find_shape(&base.shapes, &shape.id))
        .map(|(shape, _)| played_ranges(effect, shape));
    let read = if effect.by_paragraph {
        before
    } else {
        effect.paragraphs.map(|range| vec![range])
    };
    (read.as_ref() != Some(&ranges)).then_some(ranges)
}

/// Whether the slide's main sequence is written again: its effects changed, or text moved under
/// an effect that plays by paragraph or on part of the text.
fn timing_changed(slide: &SlideSnapshot, base: &SlideSnapshot) -> bool {
    slide.animations != base.animations
        || slide.animations.iter().any(|effect| {
            !effect.source_nodes.is_empty()
                && effect
                    .shape_id
                    .as_deref()
                    .and_then(|id| crate::motion::find_shape(&slide.shapes, id))
                    .is_some_and(|(shape, _)| moved_ranges(effect, shape, Some(base)).is_some())
        })
}

/// The slide's main sequence, each effect finding its shape by its place in the written tree.
fn timing_write(slide: &SlideSnapshot, base: Option<&SlideSnapshot>) -> TimingWrite {
    fn index(
        shapes: &[ShapeSnapshot],
        path: &mut Vec<usize>,
        paths: &mut HashMap<String, Vec<usize>>,
    ) {
        for (position, shape) in shapes.iter().enumerate() {
            path.push(position);
            paths.insert(shape.id.clone(), path.clone());
            index(&shape.children, path, paths);
            path.pop();
        }
    }
    let mut paths = HashMap::new();
    index(&slide.shapes, &mut Vec::new(), &mut paths);
    let effects = slide
        .animations
        .iter()
        .filter_map(|effect| {
            let shape = effect
                .shape_id
                .as_deref()
                .and_then(|id| crate::motion::find_shape(&slide.shapes, id))
                .map(|(shape, _)| shape);
            let target = match (&effect.shape_id, effect.source_shape) {
                (Some(id), _) => EffectTarget::Path(paths.get(id)?.clone()),
                (None, Some(spid)) => EffectTarget::Source(spid),
                (None, None) => EffectTarget::None,
            };
            Some(EffectWrite {
                source_nodes: effect.source_nodes.clone(),
                target,
                class: effect.class,
                effect: effect.effect.clone(),
                direction: effect.direction.clone(),
                amount: effect.amount,
                trigger: effect.trigger,
                delay_ms: effect.delay_ms,
                duration_ms: effect.duration_ms,
                paragraphs: match shape {
                    Some(shape) if !effect.source_nodes.is_empty() => {
                        moved_ranges(effect, shape, base).unwrap_or_default()
                    }
                    Some(shape) => played_ranges(effect, shape),
                    None => effect.paragraphs.into_iter().collect(),
                },
                by_paragraph: effect.by_paragraph,
                group_id: effect.group_id,
                text: shape.is_some_and(crate::motion::holds_text),
            })
        })
        .collect();
    TimingWrite {
        effects,
        ..TimingWrite::default()
    }
}

/// `p:sldSz` when an edit changed the slide size or its type.
fn size_write(session: &DeckSession) -> EditResult<Option<SlideSizeWrite>> {
    let size = session.slide_size()?;
    let presentation = &session.package().presentation;
    let changed = size.width_emu != presentation.width_emu
        || size.height_emu != presentation.height_emu
        || size.size_type != presentation.size_type;
    Ok(changed.then_some(SlideSizeWrite {
        width_emu: size.width_emu,
        height_emu: size.height_emu,
        size_type: size.size_type,
    }))
}

/// The sections to write when they differ from the file's, over the slides in `current` order.
fn sections_write(
    session: &DeckSession,
    current: &DeckSnapshot,
    baseline: &DeckSnapshot,
) -> EditResult<Option<Vec<SectionWrite>>> {
    let live = crate::design::live_sections(&session.doc.transact())?;
    let guids = crate::design::baseline_section_guids(session.package());
    let unchanged = current.sections == baseline.sections
        && live
            .iter()
            .all(|section| guids.get(&section.id) == Some(&section.guid));
    if unchanged {
        return Ok(None);
    }
    let index: HashMap<&str, usize> = current
        .slides
        .iter()
        .enumerate()
        .map(|(index, slide)| (slide.id.as_str(), index))
        .collect();
    Ok(Some(
        live.into_iter()
            .map(|section| SectionWrite {
                slides: section
                    .slides
                    .iter()
                    .filter_map(|(_, id)| index.get(id.as_str()).copied())
                    .collect(),
                name: section.name,
                id: section.guid,
            })
            .collect(),
    ))
}

/// Shape writes for every materialized master and layout an edit changed.
pub(crate) fn parent_writes(
    session: &DeckSession,
    current: &[SlideSnapshot],
    autofit: &HashMap<String, TextAutofit>,
) -> EditResult<Vec<ParentWrite>> {
    if current.is_empty() {
        return Ok(Vec::new());
    }
    let package = session.package();
    let unlocked = session.unlocked_shapes()?;
    let fonts_deck = DeckSnapshot {
        width_emu: 0,
        height_emu: 0,
        slides: current.to_vec(),
        comment_flavor: CommentFlavor::default(),
        comments: Vec::new(),
        sections: Vec::new(),
    };
    let east_asian_fonts = collect_east_asian_fonts(&session.doc, &fonts_deck)?;
    let mut writes = Vec::new();
    for ((summary, layout), live) in crate::masters::master_view(package).iter().zip(current) {
        let base = crate::masters::baseline_parent(package, summary, layout.as_deref())?;
        if &base == live && !slide_has_east_asian_fonts(live, &east_asian_fonts) {
            continue;
        }
        let context = SlideContext::new(package, Some(&summary.part_path), layout.as_deref());
        writes.push(ParentWrite {
            background: background_write(session, live, &base)?,
            part_path: summary.part_path.clone(),
            shapes: Writes::new(
                &unlocked,
                &base.shapes,
                autofit,
                &context,
                &east_asian_fonts,
            )
            .slide(&live.shapes)?,
        });
    }
    Ok(writes)
}

fn picture_background(
    session: &DeckSession,
    picture: &pptx_parse::PictureFill,
) -> EditResult<BackgroundWrite> {
    let asset = picture
        .media_part_path
        .as_deref()
        .ok_or_else(|| EditError::Write("a background image has no media".into()))?;
    let (content_type, media_bytes) = crate::design::live_media(&session.doc.transact(), asset)
        .ok_or_else(|| EditError::Write("a background image's media is missing".into()))?;
    Ok(BackgroundWrite::Picture(Box::new(PictureAdd {
        media_bytes,
        content_type,
        crop: PictureCrop::default(),
        media: None,
    })))
}

fn changed_layout(current: &SlideSnapshot, baseline: &SlideSnapshot) -> Option<String> {
    (current.layout_part_path != baseline.layout_part_path)
        .then(|| current.layout_part_path.clone())
        .flatten()
}

fn rename_duplicate_shape(shape: &mut ShapeSnapshot, old_slide: &str, new_slide: &str) {
    shape.id = shape.id.replacen(old_slide, new_slide, 1);
    for story in &mut shape.text_stories {
        let old_prefix = format!("para:{}:", story.id);
        story.id = story.id.replacen(old_slide, new_slide, 1);
        for paragraph in &mut story.paragraphs {
            if let Some(index) = paragraph.id.strip_prefix(&old_prefix) {
                paragraph.id = format!("para:{}:{index}", story.id);
            }
        }
    }
    for child in &mut shape.children {
        rename_duplicate_shape(child, old_slide, new_slide);
    }
}

/// The background write a slide's snapshot change needs; `None` keeps the
/// source declaration untouched.
fn background_write(
    session: &DeckSession,
    current: &SlideSnapshot,
    baseline: &SlideSnapshot,
) -> EditResult<Option<BackgroundWrite>> {
    if let Some(picture) = &current.background_picture {
        return picture_background(session, picture).map(Some);
    }
    Ok(match &current.background {
        Some(fill) if current.background != baseline.background => {
            Some(BackgroundWrite::Set(Box::new(fill.clone())))
        }
        None if current.background_edited || baseline.background.is_some() => {
            Some(BackgroundWrite::Clear)
        }
        _ => None,
    })
}

fn notes_write(current: &DeckSnapshot, baseline: &DeckSnapshot) -> Option<NotesWrite> {
    let baseline_notes: HashMap<&str, &str> = baseline
        .slides
        .iter()
        .map(|slide| (slide.id.as_str(), slide.notes.as_str()))
        .collect();
    let mut per_slide = Vec::new();
    for (index, slide) in current.slides.iter().enumerate() {
        let changed = baseline_notes
            .get(slide.id.as_str())
            .copied()
            .or_else(|| {
                slide.source_part_path.as_ref().and_then(|path| {
                    baseline
                        .slides
                        .iter()
                        .find(|base| base.source_part_path.as_ref() == Some(path))
                        .map(|base| base.notes.as_str())
                })
            })
            .is_none_or(|base| base != slide.notes.as_str());
        if !changed {
            continue;
        }
        let target = match slide
            .source_part_path
            .clone()
            .filter(|_| baseline.slides.iter().any(|base| base.id == slide.id))
        {
            Some(part_path) => CommentSlide::Existing(part_path),
            None => CommentSlide::Added(index),
        };
        per_slide.push((target, slide.notes.clone()));
    }
    (!per_slide.is_empty()).then_some(NotesWrite { per_slide })
}

fn comments_write(
    current: &DeckSnapshot,
    baseline: &DeckSnapshot,
    package: &PptxPackage,
    copy_origins: &HashMap<String, String>,
) -> Option<CommentsWrite> {
    if current.comments == baseline.comments && current.comment_flavor == baseline.comment_flavor {
        return None;
    }
    let baseline_live: Vec<&CommentSnapshot> = baseline
        .comments
        .iter()
        .filter(|comment| {
            current
                .slides
                .iter()
                .any(|slide| slide.id == comment.slide_id)
        })
        .collect();
    if !current.comments.is_empty()
        && current.comments.len() < baseline.comments.len()
        && current.comment_flavor == baseline.comment_flavor
        && current.comments.iter().eq(baseline_live)
    {
        return None;
    }
    let flavor = current.comment_flavor;
    let live: Vec<&CommentSnapshot> = current
        .comments
        .iter()
        .filter(|comment| {
            current
                .slides
                .iter()
                .any(|slide| slide.id == comment.slide_id)
        })
        .collect();

    let source: HashMap<_, _> = package
        .comments
        .iter()
        .enumerate()
        .filter(|(_, comment)| comment.flavor == flavor)
        .map(|(index, comment)| (seeded_comment_id(index, &comment.id), comment))
        .collect();
    let mut copied_sources = source.clone();
    for comment in &live {
        if copied_sources.contains_key(&comment.id) {
            continue;
        }
        if let Some(original) = copy_origins
            .get(&comment.id)
            .and_then(|origin| source.get(origin))
        {
            copied_sources.insert(comment.id.clone(), *original);
        }
    }
    loop {
        let unresolved: Vec<&CommentSnapshot> = live
            .iter()
            .copied()
            .filter(|comment| {
                comment.id.starts_with("comment:copy:") && !copied_sources.contains_key(&comment.id)
            })
            .collect();
        if unresolved.is_empty() {
            break;
        }
        let slides: std::collections::HashSet<&str> = unresolved
            .iter()
            .map(|comment| comment.slide_id.as_str())
            .collect();
        let mut candidates = HashMap::new();
        for slide_id in &slides {
            for (id, original) in &copied_sources {
                candidates.insert(copied_comment_id(slide_id, id), *original);
            }
        }
        let recovered: Vec<_> = unresolved
            .iter()
            .filter_map(|comment| {
                candidates
                    .get(&comment.id)
                    .map(|original| (comment.id.clone(), *original))
            })
            .collect();
        if recovered.is_empty() {
            break;
        }
        copied_sources.extend(recovered);
    }
    let mut authors: Vec<CommentAuthorWrite> = if live.is_empty() || source.is_empty() {
        Vec::new()
    } else {
        package
            .comment_authors
            .iter()
            .map(|author| CommentAuthorWrite {
                id: author.id.clone(),
                name: author.name.clone(),
                initials: author.initials.clone(),
                last_index: author.last_index.unwrap_or_default(),
                color_index: author.color_index.unwrap_or_default(),
                user_id: author.user_id.clone(),
                provider_id: author.provider_id.clone(),
            })
            .collect()
    };
    let mut per_slide: Vec<(CommentSlide, Vec<CommentWrite>)> = current
        .slides
        .iter()
        .enumerate()
        .map(|(index, slide)| {
            let target = match slide
                .source_part_path
                .clone()
                .filter(|_| baseline.slides.iter().any(|base| base.id == slide.id))
            {
                Some(part_path) => CommentSlide::Existing(part_path),
                None => CommentSlide::Added(index),
            };
            (target, Vec::new())
        })
        .collect();

    for comment in live.iter().filter(|comment| comment.parent_id.is_none()) {
        let Some(index) = current
            .slides
            .iter()
            .position(|slide| slide.id == comment.slide_id)
        else {
            continue;
        };
        let mut write = preserved_comment(&mut authors, flavor, comment, &source, &copied_sources);
        if flavor == CommentFlavor::Modern
            && let Some((path, chain)) = comment.shape_id.as_deref().and_then(|shape_id| {
                crate::comments::snapshot_anchor(&current.slides[index].shapes, shape_id)
            })
        {
            let (x, y) = crate::comments::anchor_origin(&chain);
            write.shape = Some(pptx_parse::CommentShapeWrite {
                path,
                x_emu: comment.x_emu.saturating_sub(x),
                y_emu: comment.y_emu.saturating_sub(y),
            });
        }
        for reply in live
            .iter()
            .filter(|reply| reply.parent_id.as_deref() == Some(comment.id.as_str()))
        {
            write.replies.push(preserved_comment(
                &mut authors,
                flavor,
                reply,
                &source,
                &copied_sources,
            ));
        }
        if let Some((_, slide_comments)) = per_slide.get_mut(index) {
            slide_comments.push(write);
        }
    }

    Some(CommentsWrite {
        flavor,
        authors,
        per_slide: per_slide
            .into_iter()
            .enumerate()
            .filter_map(|(index, entry)| {
                let slide_id = &current.slides[index].id;
                let unchanged = flavor == baseline.comment_flavor
                    && current
                        .comments
                        .iter()
                        .filter(|comment| &comment.slide_id == slide_id)
                        .eq(baseline
                            .comments
                            .iter()
                            .filter(|comment| &comment.slide_id == slide_id));
                (!unchanged).then_some(entry)
            })
            .collect(),
    })
}

fn preserved_comment(
    authors: &mut Vec<CommentAuthorWrite>,
    flavor: CommentFlavor,
    comment: &CommentSnapshot,
    source: &HashMap<String, &pptx_parse::Comment>,
    copied_sources: &HashMap<String, &pptx_parse::Comment>,
) -> CommentWrite {
    let Some(original) = source.get(&comment.id) else {
        for author in authors.iter_mut() {
            author.last_index = source
                .values()
                .filter(|item| item.author_id == author.id)
                .filter_map(|item| item.id.rsplit_once(':')?.1.parse::<u32>().ok())
                .fold(author.last_index, u32::max);
        }
        let mut write = charge_author(authors, flavor, comment);
        if let Some(original) = copied_sources.get(&comment.id) {
            write.source = Some((original.slide_part_path.clone(), original.id.clone()));
            write.replace_text = comment.text != original.text;
            if !comment.resolved && original.status.as_deref() == Some("resolved") {
                write.status = Some("active".to_owned());
            }
        }
        return write;
    };
    let index = original
        .id
        .rsplit_once(':')
        .and_then(|(_, index)| index.parse().ok())
        .unwrap_or(0);
    let mut write = comment_write(comment, original.author_id.clone(), index);
    write.id = original.id.clone();
    write.replace_text = comment.text != original.text;
    if comment.resolved == (original.status.as_deref() == Some("resolved")) {
        write.status = original.status.clone();
    } else if !comment.resolved {
        write.status = Some("active".to_owned());
    }
    write
}

fn charge_author(
    authors: &mut Vec<CommentAuthorWrite>,
    flavor: CommentFlavor,
    comment: &CommentSnapshot,
) -> CommentWrite {
    let slot = match authors
        .iter()
        .position(|known| known.name == comment.author && known.initials == comment.initials)
    {
        Some(slot) => slot,
        None => {
            let slot = authors.len();
            let id = match flavor {
                CommentFlavor::Legacy => authors
                    .iter()
                    .filter_map(|author| author.id.parse::<u32>().ok())
                    .max()
                    .map_or(0, |id| id + 1)
                    .to_string(),
                CommentFlavor::Modern => {
                    derived_guid(&format!("author:{}:{}", comment.author, comment.initials))
                }
            };
            authors.push(CommentAuthorWrite {
                id,
                name: comment.author.clone(),
                initials: comment.initials.clone(),
                last_index: 0,
                color_index: slot as u32,
                user_id: None,
                provider_id: None,
            });
            slot
        }
    };
    authors[slot].last_index += 1;
    comment_write(comment, authors[slot].id.clone(), authors[slot].last_index)
}

fn comment_write(comment: &CommentSnapshot, author_id: String, index: u32) -> CommentWrite {
    CommentWrite {
        id: derived_guid(&comment.id),
        author_id,
        index,
        text: comment.text.clone(),
        created: comment.created.clone(),
        x_emu: comment.x_emu,
        y_emu: comment.y_emu,
        status: comment.resolved.then(|| "resolved".to_owned()),
        replies: Vec::new(),
        source: None,
        replace_text: false,
        shape: None,
    }
}

fn source_part_path(slide: &SlideSnapshot) -> EditResult<String> {
    slide
        .source_part_path
        .clone()
        .ok_or_else(|| EditError::Write(format!("slide {} has no source part", slide.id)))
}

/// Where a list of writes sits in the slide's source tree.
struct Level<'a> {
    prefix: Vec<usize>,
    source: &'a [ShapeNode],
    /// Inside a copy: the original's shapes under the copy's ids.
    copied: Option<&'a [ShapeSnapshot]>,
}

/// Turns a slide's live shapes into writes against its source part.
struct Writes<'a> {
    /// Shapes an edit unlocked; older decks never recorded a lock, so `false` alone is no edit.
    unlocked: &'a HashSet<String>,
    baseline: HashMap<&'a str, &'a ShapeSnapshot>,
    by_path: HashMap<Vec<usize>, &'a ShapeSnapshot>,
    autofit: &'a HashMap<String, TextAutofit>,
    context: &'a SlideContext<'a>,
    east_asian_fonts: &'a EastAsianFonts,
}

fn index_baseline<'a>(
    shapes: &'a [ShapeSnapshot],
    baseline: &mut HashMap<&'a str, &'a ShapeSnapshot>,
    by_path: &mut HashMap<Vec<usize>, &'a ShapeSnapshot>,
) {
    for shape in shapes {
        baseline.insert(shape.id.as_str(), shape);
        if let Some(path) = shape_source_path(shape) {
            by_path.insert(path, shape);
        }
        index_baseline(&shape.children, baseline, by_path);
    }
}

fn parse_path(path: &str) -> Option<Vec<usize>> {
    path.split('.')
        .map(|segment| segment.parse().ok())
        .collect()
}

fn shape_source_path(shape: &ShapeSnapshot) -> Option<Vec<usize>> {
    crate::arrange::source_path(&shape.id, shape.source_id).and_then(|path| parse_path(&path))
}

fn source_node_at<'n>(nodes: &'n [ShapeNode], path: &[usize]) -> Option<&'n ShapeNode> {
    let (first, rest) = path.split_first()?;
    let node = nodes.get(*first)?;
    if rest.is_empty() {
        return Some(node);
    }
    match node {
        ShapeNode::Group(group) => source_node_at(&group.children, rest),
        _ => None,
    }
}

/// `base` under the ids of `copy`, so unchanged parts of a copy compare equal.
fn rebase_copy(base: &ShapeSnapshot, copy: &ShapeSnapshot) -> ShapeSnapshot {
    let mut rebased = base.clone();
    rebased.id.clone_from(&copy.id);
    rebased.copy_of.clone_from(&copy.copy_of);
    for (story, renamed) in rebased.text_stories.iter_mut().zip(&copy.text_stories) {
        let old_prefix = format!("para:{}:", story.id);
        story.id.clone_from(&renamed.id);
        for paragraph in &mut story.paragraphs {
            if let Some(index) = paragraph.id.strip_prefix(&old_prefix) {
                paragraph.id = format!("para:{}:{index}", story.id);
            }
        }
    }
    rebased.children = base
        .children
        .iter()
        .map(|child| {
            let path = crate::arrange::source_path(&child.id, child.source_id);
            match copy
                .children
                .iter()
                .find(|candidate| candidate.copy_of.is_some() && candidate.copy_of == path)
            {
                Some(renamed) => rebase_copy(child, renamed),
                None => child.clone(),
            }
        })
        .collect();
    rebased
}

impl<'a> Writes<'a> {
    fn new(
        unlocked: &'a HashSet<String>,
        baseline: &'a [ShapeSnapshot],
        autofit: &'a HashMap<String, TextAutofit>,
        context: &'a SlideContext<'a>,
        east_asian_fonts: &'a EastAsianFonts,
    ) -> Self {
        let mut index = HashMap::new();
        let mut by_path = HashMap::new();
        index_baseline(baseline, &mut index, &mut by_path);
        Self {
            unlocked,
            baseline: index,
            by_path,
            autofit,
            context,
            east_asian_fonts,
        }
    }

    fn slide(&self, current: &[ShapeSnapshot]) -> EditResult<Vec<ShapeWrite>> {
        self.shapes(
            current,
            &Level {
                prefix: Vec::new(),
                source: self.context.source_shapes,
                copied: None,
            },
        )
    }

    fn shapes(&self, current: &[ShapeSnapshot], level: &Level<'_>) -> EditResult<Vec<ShapeWrite>> {
        current
            .iter()
            .map(|shape| self.shape(shape, level))
            .collect()
    }

    fn shape(&self, shape: &ShapeSnapshot, level: &Level<'_>) -> EditResult<ShapeWrite> {
        let child_of_level =
            |path: &[usize]| path.len() > level.prefix.len() && path.starts_with(&level.prefix);
        if let Some(copied) = level.copied {
            let base = copied.iter().find(|base| base.id == shape.id);
            let path = shape.copy_of.as_deref().and_then(parse_path);
            if let (Some(base), Some(path)) = (base, path)
                && path.len() == level.prefix.len() + 1
                && child_of_level(&path)
            {
                return self.in_place(shape, base, path[level.prefix.len()], level);
            }
        } else if let Some(base) = self.baseline.get(shape.id.as_str())
            && let Some(path) = shape_source_path(shape)
            && child_of_level(&path)
        {
            return self.located(shape, base, &path, level);
        }
        if level.copied.is_none()
            && let Some(path) = shape.copy_of.as_deref().and_then(parse_path)
            && child_of_level(&path)
            && let Some(original) = self.by_path.get(&path)
            && let Some(node) = source_node_at(self.context.source_shapes, &path)
            && node.id() == shape.source_id
        {
            let rebased = rebase_copy(original, shape);
            let children = Level {
                prefix: path.clone(),
                source: node_children(node),
                copied: Some(&rebased.children),
            };
            let patch = self.patch(shape, &rebased, node, &children)?;
            return Ok(ShapeWrite::Copy {
                path: path[level.prefix.len()..].to_vec(),
                patch: Box::new(patch),
            });
        }
        if shape.kind == ShapeKind::Group {
            let child = shape.child_rect.unwrap_or(crate::ShapeRect {
                x: shape.x,
                y: shape.y,
                width: shape.width,
                height: shape.height,
            });
            return Ok(ShapeWrite::Group {
                group: Box::new(GroupAdd {
                    name: shape.name.clone(),
                    x: shape.x,
                    y: shape.y,
                    width: shape.width,
                    height: shape.height,
                    child_x: child.x,
                    child_y: child.y,
                    child_width: child.width,
                    child_height: child.height,
                    rotation_deg: shape.rotation_deg,
                    flip_h: shape.flip_h,
                    flip_v: shape.flip_v,
                }),
                children: self.shapes(&shape.children, level)?,
            });
        }
        Ok(ShapeWrite::Add(Box::new(shape_add(
            shape,
            self.autofit,
            self.context,
            self.east_asian_fonts,
        )?)))
    }

    /// A source shape at `path`, at this level or lifted out of a group below it.
    fn located(
        &self,
        shape: &ShapeSnapshot,
        base: &ShapeSnapshot,
        path: &[usize],
        level: &Level<'_>,
    ) -> EditResult<ShapeWrite> {
        let index = path[level.prefix.len()];
        if path.len() == level.prefix.len() + 1 {
            return self.in_place(shape, base, index, level);
        }
        let Some(ShapeNode::Group(group)) = level.source.get(index) else {
            return Err(EditError::Write(format!(
                "shape {} no longer addresses a source group",
                shape.id
            )));
        };
        let inner = Level {
            prefix: path[..=level.prefix.len()].to_vec(),
            source: &group.children,
            copied: None,
        };
        Ok(ShapeWrite::Lift {
            source_index: index,
            child: Box::new(self.located(shape, base, path, &inner)?),
        })
    }

    fn in_place(
        &self,
        shape: &ShapeSnapshot,
        base: &ShapeSnapshot,
        index: usize,
        level: &Level<'_>,
    ) -> EditResult<ShapeWrite> {
        let node = match level.source.get(index) {
            Some(node) if node.id() == shape.source_id => node,
            _ => {
                return Err(EditError::Write(format!(
                    "shape {} no longer addresses source shape {}: this update was seeded by a \
                     different parse of the file and has to be re-seeded from it",
                    shape.id, shape.source_id
                )));
            }
        };
        if base == shape && !shape_has_east_asian_fonts(shape, self.east_asian_fonts) {
            return Ok(ShapeWrite::Keep {
                source_index: index,
            });
        }
        let mut prefix = level.prefix.clone();
        prefix.push(index);
        let children = Level {
            prefix,
            source: node_children(node),
            copied: level.copied.map(|_| base.children.as_slice()),
        };
        Ok(ShapeWrite::Patch {
            source_index: index,
            patch: Box::new(self.patch(shape, base, node, &children)?),
        })
    }

    fn patch(
        &self,
        shape: &ShapeSnapshot,
        base: &ShapeSnapshot,
        node: &ShapeNode,
        children: &Level<'_>,
    ) -> EditResult<ShapePatch> {
        let mut patch = shape_patch(
            shape,
            base,
            node,
            self.autofit,
            self.context,
            self.east_asian_fonts,
        )?;
        if shape.aspect_ratio_locked != base.aspect_ratio_locked
            && (shape.aspect_ratio_locked || self.unlocked.contains(&shape.id))
        {
            patch.aspect_locked = Some(shape.aspect_ratio_locked);
        }
        if shape.children != base.children
            || shape
                .children
                .iter()
                .any(|child| shape_has_east_asian_fonts(child, self.east_asian_fonts))
        {
            patch.children = self.shapes(&shape.children, children)?;
        }
        Ok(patch)
    }
}

fn node_children(node: &ShapeNode) -> &[ShapeNode] {
    match node {
        ShapeNode::Group(group) => &group.children,
        _ => &[],
    }
}

fn shape_patch(
    shape: &ShapeSnapshot,
    base: &ShapeSnapshot,
    source: &ShapeNode,
    autofit: &HashMap<String, TextAutofit>,
    context: &SlideContext<'_>,
    east_asian_fonts: &EastAsianFonts,
) -> EditResult<ShapePatch> {
    let mut patch = ShapePatch::default();
    if shape.placeholder != base.placeholder {
        patch.placeholder = shape.placeholder.clone();
    }
    let source_inherited = base.width <= 0 || base.height <= 0;
    let materialized = source_inherited && shape.width > 0 && shape.height > 0;
    let moved = materialized || (shape.x, shape.y) != (base.x, base.y);
    let resized = (shape.width, shape.height) != (base.width, base.height);
    if moved || resized {
        patch.offset = moved.then_some((shape.x, shape.y));
        patch.extent = resized.then_some((shape.width, shape.height));
        patch.materializes = base.inherited.is_some();
        patch.inherited = source_inherited.then(|| {
            base.inherited
                .filter(|_| !materialized)
                .map(|transform| InheritedTransform {
                    x: transform.x,
                    y: transform.y,
                    width: transform.width,
                    height: transform.height,
                    rotation_deg: transform.rotation_deg,
                    flip_horizontal: transform.flip_h,
                    flip_vertical: transform.flip_v,
                })
                .unwrap_or(InheritedTransform {
                    x: shape.x,
                    y: shape.y,
                    width: shape.width,
                    height: shape.height,
                    rotation_deg: shape.rotation_deg,
                    flip_horizontal: shape.flip_h,
                    flip_vertical: shape.flip_v,
                })
        });
    }
    if shape.rotation_deg != base.rotation_deg {
        patch.rotation_deg = Some(shape.rotation_deg);
    }
    if (shape.flip_h, shape.flip_v) != (base.flip_h, base.flip_v) {
        patch.flips = Some((shape.flip_h, shape.flip_v));
    }
    if shape.fill != base.fill {
        patch.fill = Some(
            shape
                .fill
                .clone()
                .unwrap_or_else(|| ShapeFill::named("none")),
        );
    }
    if shape.outline != base.outline {
        patch.outline = Some(shape.outline.clone().unwrap_or_default());
    }
    if shape.adjust_values != base.adjust_values {
        patch.adjust_values = Some(shape.adjust_values.clone());
    }
    patch.table_structure = shape.table_structure.clone();
    if shape.kind == ShapeKind::Picture {
        if shape.crop != base.crop {
            patch.picture_crop = Some(shape.crop.clone().unwrap_or_default());
        }
        if shape.pending_media != base.pending_media
            && let Some(pending) = &shape.pending_media
        {
            patch.picture = Some(picture_add(pending, PictureCrop::default())?);
        }
        if let (Some(media), Some(before)) = (&shape.media, &base.media) {
            let trim = |media: &crate::MediaSnapshot| {
                (media.options.trim_start_ms, media.options.trim_end_ms)
            };
            if media.edited && trim(media) != trim(before) {
                let positive = |value: f64| (value > 0.0).then_some(value);
                patch.media_trim = Some((
                    positive(media.options.trim_start_ms),
                    positive(media.options.trim_end_ms),
                ));
            }
        }
    }
    if shape.alt_text_edited
        && (&shape.title, &shape.description, shape.decorative)
            != (&base.title, &base.description, base.decorative)
    {
        patch.alt_text = Some(alt_text(shape));
    }
    let baseline_stories: HashMap<&str, &StorySnapshot> = base
        .text_stories
        .iter()
        .map(|story| (story.id.as_str(), story))
        .collect();
    for (index, story) in shape.text_stories.iter().enumerate() {
        let mapped_base = shape.table_structure.as_ref().and_then(|structure| {
            let columns = structure.grid.len();
            let row = structure.rows.get(index / columns)?.source_row?;
            let cell = (*structure.columns.get(index % columns)?)?;
            let old = baseline_stories
                .get(format!("story:{}:table:{row}:{cell}", base.id).as_str())
                .copied()?;
            let mut mapped = old.clone();
            mapped.id.clone_from(&story.id);
            for paragraph in &mut mapped.paragraphs {
                paragraph.id = paragraph.id.replacen(
                    &format!("para:{}:", old.id),
                    &format!("para:{}:", story.id),
                    1,
                );
            }
            Some(mapped)
        });
        let base_story = mapped_base
            .as_ref()
            .or_else(|| baseline_stories.get(story.id.as_str()).copied());
        let story_ea_fonts = east_asian_fonts.get(&story.id).map(Vec::as_slice);
        if base_story == Some(story) && story_ea_fonts.is_none() {
            continue;
        }
        let target = match &shape.table_structure {
            Some(structure) => TextTarget::TableCell {
                row: index / structure.grid.len().max(1),
                cell: index % structure.grid.len().max(1),
            },
            None => text_target(&story.id, &shape.id)?,
        };
        let owned_autofit = node_autofit(source);
        let inherited_autofit = inherited_autofit(shape, context);
        let autofit = autofit
            .get(&story.id)
            .filter(|value| {
                matches!(target, TextTarget::TableCell { .. })
                    || matches!(owned_autofit, Some(TextAutofit::Normal { .. }))
                    || autofit_values(Some(*value)) != autofit_values(inherited_autofit)
            })
            .cloned();
        patch.texts.push(TextWrite {
            target,
            autofit,
            paragraphs: paragraph_writes(story, base_story, story_ea_fonts, context.slide_indices)?,
        });
    }
    Ok(patch)
}

fn node_autofit(node: &ShapeNode) -> Option<&TextAutofit> {
    match node {
        ShapeNode::Shape(shape) => shape.text.as_ref()?.autofit.as_ref(),
        _ => None,
    }
}

fn inherited_autofit<'a>(
    shape: &ShapeSnapshot,
    context: &SlideContext<'a>,
) -> Option<&'a TextAutofit> {
    let placeholder = shape.placeholder.as_ref()?;
    [
        context.layout.map(|layout| layout.shapes.as_slice()),
        context.master.map(|master| master.shapes.as_slice()),
    ]
    .into_iter()
    .flatten()
    .find_map(|nodes| find_placeholder(nodes, placeholder).and_then(node_autofit))
}

fn autofit_values(autofit: Option<&TextAutofit>) -> (f64, f64) {
    match autofit {
        Some(TextAutofit::Normal {
            font_scale,
            line_space_reduction,
        }) => (
            font_scale.unwrap_or(1.0),
            line_space_reduction.unwrap_or(0.0),
        ),
        _ => (1.0, 0.0),
    }
}

pub(crate) fn text_target(story_id: &str, shape_id: &str) -> EditResult<TextTarget> {
    let suffix = story_id
        .strip_prefix("story:")
        .and_then(|rest| rest.strip_prefix(shape_id))
        .and_then(|rest| rest.strip_prefix(':'))
        .ok_or_else(|| EditError::Write(format!("story {story_id} does not match its shape")))?;
    if let Some(cell) = suffix.strip_prefix("table:") {
        let (row, cell) = cell
            .split_once(':')
            .and_then(|(row, cell)| {
                Some((row.parse().ok()?, cell.split(':').next()?.parse().ok()?))
            })
            .ok_or_else(|| EditError::Write(format!("story {story_id} has no table address")))?;
        return Ok(TextTarget::TableCell { row, cell });
    }
    Ok(TextTarget::Body)
}

fn paragraph_writes(
    story: &StorySnapshot,
    baseline: Option<&StorySnapshot>,
    east_asian_fonts: Option<&[Vec<Option<String>>]>,
    slide_indices: Option<&HashMap<String, usize>>,
) -> EditResult<Vec<ParagraphWrite>> {
    let baseline_paragraphs: HashMap<&str, &ParagraphSnapshot> = baseline
        .into_iter()
        .flat_map(|story| &story.paragraphs)
        .map(|paragraph| (paragraph.id.as_str(), paragraph))
        .collect();
    let prefix = format!("para:{}:", story.id);
    let mut writes = Vec::with_capacity(story.paragraphs.len());
    for (paragraph_index, paragraph) in story.paragraphs.iter().enumerate() {
        let source_index = paragraph
            .id
            .strip_prefix(&prefix)
            .and_then(|index| index.parse::<usize>().ok())
            .filter(|_| paragraph.preserved_xml.is_none());
        let paragraph_ea_fonts = east_asian_fonts
            .and_then(|paragraphs| paragraphs.get(paragraph_index))
            .map(Vec::as_slice);
        let has_ea_fonts = paragraph_ea_fonts.is_some_and(|runs| runs.iter().any(Option::is_some));
        let base = baseline_paragraphs.get(paragraph.id.as_str()).copied();
        if base == Some(paragraph) && source_index.is_some() && !has_ea_fonts {
            writes.push(ParagraphWrite {
                source_index,
                source_paragraphs: Vec::new(),
                preserved_xml: None,
                rebuild: false,
                properties_changed: false,
                alignment: None,
                level: 0,
                bullet: None,
                bullet_font: None,
                margin_left: None,
                indent: None,
                line_spacing: None,
                space_before: None,
                space_after: None,
                runs: Vec::new(),
            });
            continue;
        }
        let properties_changed = match base {
            Some(base) => {
                base.alignment != paragraph.alignment
                    || base.level != paragraph.level
                    || base.bullet_json != paragraph.bullet_json
                    || base.overrides() != paragraph.overrides()
            }
            None => true,
        };
        let bullet = paragraph
            .bullet_json
            .as_deref()
            .map(serde_json::from_str::<Bullet>)
            .transpose()
            .map_err(|error| EditError::Json(error.to_string()))?;
        writes.push(ParagraphWrite {
            source_index,
            source_paragraphs: paragraph
                .source_paragraphs
                .iter()
                .map(|source| source.xml.clone())
                .collect(),
            preserved_xml: paragraph.preserved_xml.clone(),
            rebuild: true,
            properties_changed,
            alignment: paragraph.alignment.clone(),
            level: paragraph.level,
            bullet,
            bullet_font: paragraph.bullet_font.clone(),
            margin_left: paragraph.margin_left,
            indent: paragraph.indent,
            line_spacing: paragraph.line_spacing,
            space_before: paragraph.space_before,
            space_after: paragraph.space_after,
            runs: paragraph
                .runs
                .iter()
                .enumerate()
                .map(|(run_index, run)| {
                    let ea = paragraph_ea_fonts
                        .and_then(|runs| runs.get(run_index))
                        .and_then(Clone::clone);
                    run_write(run, ea, slide_indices)
                })
                .collect(),
        });
    }
    Ok(writes)
}

fn run_write(
    run: &TextRunSnapshot,
    east_asian_font_family: Option<String>,
    slide_indices: Option<&HashMap<String, usize>>,
) -> RunWrite {
    RunWrite {
        link: run.link.as_ref().map(|link| match link {
            RunLink::Url { href } => LinkWrite::Url(href.clone()),
            RunLink::Slide { slide_id } => slide_indices
                .and_then(|indices| indices.get(slide_id))
                .map_or(LinkWrite::Remove, |index| LinkWrite::Slide(*index)),
            RunLink::None => LinkWrite::Remove,
        }),
        text: run.text.clone(),
        properties: RunProperties {
            font_size_pt: run.style.font_size_pt,
            spacing_pt: run.style.spacing_pt,
            baseline_pct: run.style.baseline_pct,
            kern_pt: run.style.kern_pt,
            bold: run.style.bold,
            italic: run.style.italic,
            underline: run.style.underline.clone(),
            strike: run.style.strike.clone(),
            caps: run.style.caps,
            font_family: run.style.font_family.clone(),
            east_asian_font_family,
            color: run.style.color.as_deref().map(color_from_hex),
            highlight: run.style.highlight.as_deref().map(color_from_hex),
            language: None,
            hyperlink_relationship_id: None,
            hyperlink_action: None,
            effects: None,
        },
    }
}

fn color_from_hex(color: &str) -> ColorValue {
    ColorValue {
        rgb: Some(
            color
                .strip_prefix('#')
                .unwrap_or(color)
                .to_ascii_uppercase(),
        ),
        ..ColorValue::default()
    }
}

fn inherits_shape_properties(shape: &ShapeSnapshot, context: &SlideContext<'_>) -> bool {
    let Some(placeholder) = shape.placeholder.as_ref().filter(|_| shape.source_id == 0) else {
        return false;
    };
    let same_transform = layout_transform(context, placeholder).is_some_and(|transform| {
        (shape.x, shape.y, shape.width, shape.height)
            == (transform.x, transform.y, transform.width, transform.height)
            && shape.rotation_deg == transform.rotation_deg
            && shape.flip_h == transform.flip_h
            && shape.flip_v == transform.flip_v
    });
    same_transform
        && match layout_geometry(context, placeholder) {
            Some(inherited) => {
                shape.geometry == inherited.geometry
                    && shape.adjust_values == inherited.adjust_values
            }
            None => shape.geometry == "rect" && shape.adjust_values.is_empty(),
        }
}

fn shape_add(
    shape: &ShapeSnapshot,
    autofit: &HashMap<String, TextAutofit>,
    context: &SlideContext<'_>,
    east_asian_fonts: &EastAsianFonts,
) -> EditResult<ShapeAdd> {
    if shape.kind == ShapeKind::Picture {
        return picture_shape_add(shape, context);
    }
    if shape.kind == ShapeKind::GraphicFrame
        && let (Some(structure), Some(pptx_parse::GraphicFrameData::Table(table))) =
            (&shape.table_structure, &shape.graphic)
    {
        return table_shape_add(shape, structure, table, east_asian_fonts, context);
    }
    if shape.kind != ShapeKind::Shape {
        return Err(EditError::Write(format!(
            "shape {} cannot be written as a new shape",
            shape.id
        )));
    }
    let paragraphs = shape
        .text_stories
        .first()
        .map(|story| {
            paragraph_writes(
                story,
                None,
                east_asian_fonts.get(&story.id).map(Vec::as_slice),
                context.slide_indices,
            )
        })
        .transpose()?;
    let story_autofit = shape
        .text_stories
        .first()
        .and_then(|story| autofit.get(&story.id))
        .copied();
    let resolved_autofit = match shape.autofit {
        Some(crate::TextAutofitMode::Normal) => {
            Some(story_autofit.unwrap_or(TextAutofit::Normal {
                font_scale: None,
                line_space_reduction: None,
            }))
        }
        Some(crate::TextAutofitMode::None) => Some(TextAutofit::None),
        None => None,
    };
    Ok(ShapeAdd {
        name: shape.name.clone(),
        geometry: if inherits_shape_properties(shape, context) {
            String::new()
        } else {
            shape.geometry.clone()
        },
        text_box: shape.text_box,
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
        rotation_deg: shape.rotation_deg,
        flip_h: shape.flip_h,
        flip_v: shape.flip_v,
        adjust_values: shape.adjust_values.clone(),
        fill: shape.fill.clone(),
        outline: shape.outline.clone(),
        placeholder: shape.placeholder.clone(),
        autofit: resolved_autofit,
        inset_left: shape.text_insets.and_then(|insets| insets.left),
        inset_top: shape.text_insets.and_then(|insets| insets.top),
        inset_right: shape.text_insets.and_then(|insets| insets.right),
        inset_bottom: shape.text_insets.and_then(|insets| insets.bottom),
        paragraphs,
        picture: None,
        table: None,
        connector: crate::arrange::is_line_geometry(&shape.geometry),
        alt_text: alt_text(shape),
    })
}

fn alt_text(shape: &ShapeSnapshot) -> AltTextWrite {
    AltTextWrite {
        title: shape.title.clone(),
        description: shape.description.clone(),
        decorative: shape.decorative,
    }
}

fn picture_add(pending: &crate::PendingMedia, crop: PictureCrop) -> EditResult<PictureAdd> {
    Ok(PictureAdd {
        media_bytes: base64::engine::general_purpose::STANDARD
            .decode(&pending.base64)
            .map_err(|error| EditError::Write(format!("invalid pending image data: {error}")))?,
        content_type: pending.content_type.clone(),
        crop,
        media: None,
    })
}

fn table_shape_add(
    shape: &ShapeSnapshot,
    structure: &pptx_parse::TableStructure,
    table: &pptx_parse::Table,
    east_asian_fonts: &EastAsianFonts,
    context: &SlideContext<'_>,
) -> EditResult<ShapeAdd> {
    let cells = shape
        .text_stories
        .iter()
        .map(|story| {
            paragraph_writes(
                story,
                None,
                east_asian_fonts.get(&story.id).map(Vec::as_slice),
                context.slide_indices,
            )
        })
        .collect::<EditResult<Vec<_>>>()?;
    Ok(ShapeAdd {
        name: shape.name.clone(),
        geometry: "rect".to_owned(),
        text_box: false,
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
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
        paragraphs: None,
        picture: None,
        table: Some(TableAdd {
            structure: structure.clone(),
            properties: table.properties.clone(),
            cells,
        }),
        connector: false,
        alt_text: alt_text(shape),
    })
}

fn picture_shape_add(shape: &ShapeSnapshot, context: &SlideContext<'_>) -> EditResult<ShapeAdd> {
    let pending = shape.pending_media.as_ref().ok_or_else(|| {
        EditError::Write(format!(
            "shape {} is a picture but carries no pending image data",
            shape.id
        ))
    })?;
    let mut picture = picture_add(pending, shape.crop.clone().unwrap_or_default())?;
    if let Some(media) = &shape.media
        && let Some((content_type, bytes)) = media
            .asset
            .as_ref()
            .and_then(|asset| context.media?.get(asset))
    {
        let positive = |value: f64| (value > 0.0).then_some(value);
        picture.media = Some(Box::new(pptx_parse::MediaAdd {
            kind: media.kind,
            content_type: content_type.clone(),
            bytes: bytes.clone(),
            trim_start_ms: positive(media.options.trim_start_ms),
            trim_end_ms: positive(media.options.trim_end_ms),
        }));
    }
    Ok(ShapeAdd {
        name: shape.name.clone(),
        geometry: "rect".to_owned(),
        text_box: false,
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
        rotation_deg: shape.rotation_deg,
        flip_h: shape.flip_h,
        flip_v: shape.flip_v,
        adjust_values: BTreeMap::new(),
        fill: None,
        outline: None,
        placeholder: None,
        autofit: None,
        inset_left: None,
        inset_top: None,
        inset_right: None,
        inset_bottom: None,
        paragraphs: None,
        picture: Some(picture),
        table: None,
        connector: false,
        alt_text: alt_text(shape),
    })
}
