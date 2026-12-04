//! Slide design: hidden slides, sections, the slide size and slide backgrounds.

use std::collections::{HashMap, HashSet};

use base64::Engine as _;
use pptx_parse::{PictureFill, PptxPackage};
use sha2::{Digest, Sha256};
use yrs::updates::decoder::Decode;
use yrs::{
    Array, ArrayRef, Doc, Map, MapPrelim, MapRef, ReadTxn, StateVector, Text, Transact,
    TransactionMut, Update, WriteTxn,
};

use crate::deck::{
    deck_slide_ref, entry_is_deleted, live_slide_ids, map_bool, map_string, out_string,
    remove_slide_entries, required_i64, required_map, required_order, seeded_slide_id,
    source_slide,
};
use crate::{
    DeckSession, EditCtx, EditError, EditResult, MEDIA, META, MIGRATE_ORIGIN, PictureMedia,
    SECTION_ORDER, SECTIONS, SLIDES, SectionReceipt, SectionSnapshot, SlideBackgroundDraft,
    SlideBackgroundReceipt, SlideSize, SlideSizeMode, SlideSizeReceipt,
};

const SECTION_PREFIX: &str = "section:";
const LIVE_MEDIA_PREFIX: &str = "live-media:";
const DEFAULT_SECTION_NAME: &str = "Default Section";
/// The first section an edit makes in a deck without sections, one id on every replica.
const DEFAULT_SECTION_ID: &str = "section:default";
/// `ST_SlideSizeCoordinate`: one inch to 56 inches.
const MIN_SLIDE_EXTENT: i64 = 914_400;
const MAX_SLIDE_EXTENT: i64 = 51_206_400;
const MAX_SECTION_NAME: usize = 255;
const SLIDE_SIZE_TYPES: [&str; 16] = [
    "screen4x3",
    "letter",
    "A4",
    "35mm",
    "overhead",
    "banner",
    "custom",
    "ledger",
    "A3",
    "B4ISO",
    "B5ISO",
    "B4JIS",
    "B5JIS",
    "hagakiCard",
    "screen16x9",
    "screen16x10",
];

/// Creates the roots later schemas added, so every replica tracks them for undo.
pub(crate) fn ensure_roots(doc: &Doc) {
    let mut txn = doc.transact_mut_with(MIGRATE_ORIGIN);
    txn.get_or_insert_map(SECTIONS);
    txn.get_or_insert_array(SECTION_ORDER);
    txn.get_or_insert_map(crate::MASTERS);
    txn.get_or_insert_array(crate::MASTER_ORDER);
    txn.get_or_insert_map(MEDIA);
    txn.get_or_insert_map(crate::ANIMATIONS);
    txn.get_or_insert_map(crate::CHARTS);
    txn.get_or_insert_map(crate::THEMES);
}

/// A client id derived from `seed`, below the bootstrap client.
pub(crate) fn derived_client(seed: &[u8]) -> u64 {
    let digest = Sha256::digest(seed);
    let mut bytes = [0_u8; 8];
    bytes.copy_from_slice(&digest[..8]);
    (u64::from_le_bytes(bytes) & crate::MAX_SAFE_CLIENT_ID).clamp(1, crate::BOOTSTRAP_CLIENT_ID - 1)
}

/// Writes what `write` does from a client derived from `seed`, so replicas that write the same
/// thing at once write the same items and merge them.
pub(crate) fn write_deterministically(
    doc: &Doc,
    seed: &[u8],
    write: impl FnOnce(&mut TransactionMut<'_>) -> EditResult<()>,
) -> EditResult<()> {
    let scratch = crate::doc_with_client_id(derived_client(seed));
    {
        let state = doc
            .transact()
            .encode_state_as_update_v1(&StateVector::default());
        let update = Update::decode_v1(&state)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        scratch
            .transact_mut_with(MIGRATE_ORIGIN)
            .apply_update(update)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
    }
    ensure_roots(&scratch);
    {
        let mut txn = scratch.transact_mut_with(MIGRATE_ORIGIN);
        write(&mut txn)?;
    }
    let written = scratch
        .transact()
        .encode_state_as_update_v1(&doc.transact().state_vector());
    let update =
        Update::decode_v1(&written).map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
    doc.transact_mut_with(MIGRATE_ORIGIN)
        .apply_update(update)
        .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
    Ok(())
}

/// Whether a slide is hidden: what an edit set, else what its part says; `None` for a slide
/// shown as its part shows it, so hiding and showing it again compares equal to the file.
pub(crate) fn slide_hidden<T: ReadTxn>(
    slide: &MapRef,
    txn: &T,
    package: &PptxPackage,
) -> Option<bool> {
    let source_part_path = map_string(slide, txn, "sourcePartPath");
    let source_hidden = source_slide(package, source_part_path.as_deref())
        .and_then(|source| source.hidden)
        == Some(true);
    match map_bool(slide, txn, "hidden") {
        Some(true) => Some(true),
        Some(false) => source_hidden.then_some(false),
        None => source_hidden.then_some(true),
    }
}

/// The image an edit set as the slide's background.
pub(crate) fn slide_background_picture<T: ReadTxn>(
    slide: &MapRef,
    txn: &T,
) -> Option<Box<PictureFill>> {
    let key = map_string(slide, txn, "backgroundPicture")?;
    let media = txn.get_map(MEDIA)?;
    media.contains_key(txn, &key).then(|| {
        Box::new(PictureFill {
            media_part_path: Some(format!("{LIVE_MEDIA_PREFIX}{key}")),
            ..PictureFill::default()
        })
    })
}

/// A slide's own background as a toolbar shows it.
#[cfg(any(feature = "engine", test))]
#[derive(Clone, Debug, PartialEq, serde::Serialize)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub(crate) enum BackgroundSummary {
    Color {
        #[serde(skip_serializing_if = "Option::is_none")]
        color: Option<String>,
    },
    Gradient,
    Picture,
    None,
}

/// The slide's own background, `None` when it shows its layout's or master's.
#[cfg(any(feature = "engine", test))]
pub(crate) fn background_summary<T: ReadTxn>(
    slide: &MapRef,
    txn: &T,
    package: &PptxPackage,
) -> Option<BackgroundSummary> {
    if slide_background_picture(slide, txn).is_some() {
        return Some(BackgroundSummary::Picture);
    }
    let (fill, edited) = crate::deck::slide_background(slide, txn, package);
    if !edited {
        let source_part_path = map_string(slide, txn, "sourcePartPath");
        if source_slide(package, source_part_path.as_deref())
            .is_some_and(|source| source.background_picture.is_some())
        {
            return Some(BackgroundSummary::Picture);
        }
    }
    fill.map(|fill| fill_summary(&fill))
}

#[cfg(any(feature = "engine", test))]
pub(crate) fn fill_summary(fill: &ooxml_drawingml::ShapeFill) -> BackgroundSummary {
    match fill.fill_type.as_str() {
        "solid" => BackgroundSummary::Color {
            color: fill
                .color
                .as_ref()
                .and_then(|color| color.rgb.as_ref())
                .map(|rgb| format!("#{rgb}")),
        },
        "gradient" => BackgroundSummary::Gradient,
        _ => BackgroundSummary::None,
    }
}

/// An image edits added, by the asset id a display list names it with.
pub(crate) fn live_media<T: ReadTxn>(txn: &T, asset_id: &str) -> Option<(String, Vec<u8>)> {
    let key = asset_id.strip_prefix(LIVE_MEDIA_PREFIX)?;
    let entry = txn.get_map(MEDIA)?.get(txn, key)?.cast::<MapRef>().ok()?;
    let content_type = map_string(&entry, txn, "contentType")?;
    let bytes = base64::engine::general_purpose::STANDARD
        .decode(map_string(&entry, txn, "base64")?)
        .ok()?;
    Some((content_type, bytes))
}

pub(crate) struct LiveSection {
    pub id: String,
    pub name: String,
    pub guid: String,
    /// Its header's raw index in the slide order.
    pub header: u32,
    /// Its slides as `(raw order index, id)`, in deck order.
    pub slides: Vec<(u32, String)>,
}

impl LiveSection {
    pub fn slide_ids(&self) -> Vec<String> {
        self.slides.iter().map(|(_, id)| id.clone()).collect()
    }
}

/// The slides in deck order with their raw order index, and the sections over them.
pub(crate) struct DeckOrder {
    pub slides: Vec<(u32, String)>,
    pub sections: Vec<LiveSection>,
}

/// The deck's order. A slide belongs to the section whose header comes before it in the slide
/// order, the first section for slides before every header, and only an id's first entry counts.
/// Sections show in [`SECTION_ORDER`]'s order, each followed by the sections it does not list
/// whose headers come after its own; the first header's section leads when it is not listed.
pub(crate) fn deck_order<T: ReadTxn>(txn: &T) -> EditResult<DeckOrder> {
    let order = required_order(txn)?;
    let slides = required_map(txn, SLIDES)?;
    let sections = txn.get_map(SECTIONS);
    let mut seen = HashSet::new();
    let mut leading = Vec::new();
    let mut headers: Vec<LiveSection> = Vec::new();
    for (index, value) in order.iter(txn).enumerate() {
        let Some(id) = out_string(&value) else {
            continue;
        };
        let position = index as u32;
        if id.starts_with(SECTION_PREFIX) {
            if let Some(section) = sections
                .as_ref()
                .and_then(|sections| section_entry(sections, txn, &id))
                && seen.insert(id.clone())
            {
                headers.push(LiveSection {
                    name: map_string(&section, txn, "name").unwrap_or_default(),
                    guid: map_string(&section, txn, "guid").unwrap_or_default(),
                    id,
                    header: position,
                    slides: Vec::new(),
                });
            }
            continue;
        }
        if slides.contains_key(txn, &id)
            && !entry_is_deleted(&slides, txn, &id)
            && seen.insert(id.clone())
        {
            match headers.last_mut() {
                Some(section) => section.slides.push((position, id)),
                None => leading.push((position, id)),
            }
        }
    }
    let Some(first) = headers.first_mut() else {
        return Ok(DeckOrder {
            slides: leading,
            sections: Vec::new(),
        });
    };
    leading.append(&mut first.slides);
    first.slides = leading;
    let shown = display_order(txn, &headers);
    let mut slots: Vec<Option<LiveSection>> = headers.into_iter().map(Some).collect();
    let sections: Vec<LiveSection> = shown
        .into_iter()
        .filter_map(|index| slots[index].take())
        .collect();
    Ok(DeckOrder {
        slides: sections
            .iter()
            .flat_map(|section| section.slides.iter().cloned())
            .collect(),
        sections,
    })
}

/// The indices of `headers`, in header order, in the order the deck shows them.
fn display_order<T: ReadTxn>(txn: &T, headers: &[LiveSection]) -> Vec<usize> {
    let index_of: HashMap<&str, usize> = headers
        .iter()
        .enumerate()
        .map(|(index, section)| (section.id.as_str(), index))
        .collect();
    let mut listed = HashSet::new();
    let mut roots: Vec<usize> = txn
        .get_array(SECTION_ORDER)
        .map(|order| {
            order
                .iter(txn)
                .filter_map(|value| out_string(&value))
                .filter_map(|id| index_of.get(id.as_str()).copied())
                .filter(|index| listed.insert(*index))
                .collect()
        })
        .unwrap_or_default();
    if !listed.contains(&0) {
        roots.insert(0, 0);
        listed.insert(0);
    }
    let mut followers: Vec<Vec<usize>> = vec![Vec::new(); headers.len()];
    let mut owner = 0;
    for index in 0..headers.len() {
        if listed.contains(&index) {
            owner = index;
        } else {
            followers[owner].push(index);
        }
    }
    roots
        .into_iter()
        .flat_map(|root| std::iter::once(root).chain(followers[root].iter().copied()))
        .collect()
}

pub(crate) fn live_sections<T: ReadTxn>(txn: &T) -> EditResult<Vec<LiveSection>> {
    Ok(deck_order(txn)?.sections)
}

/// Lists every section in `ids`'s order, so the deck shows them so.
fn write_section_order(txn: &mut TransactionMut<'_>, ids: &[String]) {
    let order = txn.get_or_insert_array(SECTION_ORDER);
    let length = order.len(&*txn);
    if length > 0 {
        order.remove_range(txn, 0, length);
    }
    for (index, id) in ids.iter().enumerate() {
        order.insert(txn, index as u32, id.as_str());
    }
}

/// Where a slide goes: before or after a slide, right after a section's header, or at the end.
pub(crate) enum SlideAnchor {
    Before(String),
    After(String),
    Header(String),
    End,
}

/// Where a slide goes for deck `index`, and the deck's length, `leaving` left out of the deck.
/// In `section_id` when given, `index` lying within it, its start included; otherwise in the
/// section of the slide before `index`, or at the start of the first section for index 0.
pub(crate) fn slide_anchor(
    deck: &DeckOrder,
    leaving: Option<&str>,
    index: u32,
    section_id: Option<&str>,
) -> EditResult<(SlideAnchor, u32)> {
    let kept = |slides: &[(u32, String)]| -> Vec<String> {
        slides
            .iter()
            .filter(|(_, id)| Some(id.as_str()) != leaving)
            .map(|(_, id)| id.clone())
            .collect()
    };
    let slides = kept(&deck.slides);
    let length = slides.len() as u32;
    if index > length {
        return Err(EditError::OutOfBounds { index, length });
    }
    if deck.sections.is_empty() {
        if let Some(section_id) = section_id {
            return Err(EditError::InvalidState(format!(
                "unknown section {section_id}"
            )));
        }
        let anchor = match (slides.get(index as usize), slides.last()) {
            (Some(next), _) => SlideAnchor::Before(next.clone()),
            (None, Some(last)) => SlideAnchor::After(last.clone()),
            (None, None) => SlideAnchor::End,
        };
        return Ok((anchor, length));
    }
    let mut start = 0;
    for section in &deck.sections {
        let members = kept(&section.slides);
        let end = start + members.len() as u32;
        let fits = match section_id {
            Some(id) => section.id == id,
            None if index == 0 => true,
            None => start < index && index <= end,
        };
        if fits {
            let within = index
                .checked_sub(start)
                .filter(|within| *within <= end - start)
                .ok_or_else(|| {
                    EditError::InvalidState(format!(
                        "index {index} is outside section {}, which spans {start} to {end}",
                        section.id
                    ))
                })?;
            let anchor = match (within, members.first()) {
                (0, Some(first)) => SlideAnchor::Before(first.clone()),
                (0, None) => SlideAnchor::Header(section.id.clone()),
                _ => SlideAnchor::After(members[within as usize - 1].clone()),
            };
            return Ok((anchor, length));
        }
        start = end;
    }
    Err(match section_id {
        Some(id) => EditError::InvalidState(format!("unknown section {id}")),
        None => EditError::OutOfBounds { index, length },
    })
}

/// The raw order index `anchor` names in the order as it is now.
pub(crate) fn anchor_position<T: ReadTxn>(txn: &T, anchor: &SlideAnchor) -> EditResult<u32> {
    let deck = deck_order(txn)?;
    let slide = |id: &str| {
        deck.slides
            .iter()
            .find(|(_, slide)| slide == id)
            .map(|(position, _)| *position)
            .ok_or_else(|| EditError::SlideNotFound(id.to_owned()))
    };
    match anchor {
        SlideAnchor::Before(id) => slide(id),
        SlideAnchor::After(id) => Ok(slide(id)? + 1),
        SlideAnchor::Header(id) => deck
            .sections
            .iter()
            .find(|section| &section.id == id)
            .map(|section| section.header + 1)
            .ok_or_else(|| EditError::InvalidState(format!("unknown section {id}"))),
        SlideAnchor::End => Ok(required_order(txn)?.len(txn)),
    }
}

/// The raw order index that puts a new slide at deck `index`, and the deck's length; see
/// [`slide_anchor`].
pub(crate) fn slide_place<T: ReadTxn>(
    txn: &T,
    index: u32,
    section_id: Option<&str>,
) -> EditResult<(u32, u32)> {
    let (anchor, length) = slide_anchor(&deck_order(txn)?, None, index, section_id)?;
    Ok((anchor_position(txn, &anchor)?, length))
}

fn section_entry<T: ReadTxn>(sections: &MapRef, txn: &T, id: &str) -> Option<MapRef> {
    sections.get(txn, id)?.cast::<MapRef>().ok()
}

pub(crate) fn section_snapshots<T: ReadTxn>(txn: &T) -> EditResult<Vec<SectionSnapshot>> {
    Ok(live_sections(txn)?
        .into_iter()
        .map(|section| SectionSnapshot {
            slide_ids: section.slide_ids(),
            id: section.id,
            name: section.name,
        })
        .collect())
}

/// Where each of the package's sections starts, as a slide index, never before the one before it.
fn section_starts(package: &PptxPackage) -> Vec<usize> {
    let index_by_id: HashMap<u32, usize> = package
        .presentation
        .slides
        .iter()
        .enumerate()
        .map(|(index, reference)| (reference.id, index))
        .collect();
    let total = package.slides.len();
    let sections = &package.presentation.sections;
    let mut starts: Vec<Option<usize>> = sections
        .iter()
        .map(|section| {
            section
                .slide_ids
                .iter()
                .find_map(|id| index_by_id.get(id).copied())
        })
        .collect();
    let mut next = total;
    for start in starts.iter_mut().rev() {
        match start {
            Some(index) => next = (*index).min(next),
            None => *start = Some(next),
        }
    }
    let mut previous = 0;
    starts
        .into_iter()
        .enumerate()
        .map(|(index, start)| {
            let start = if index == 0 {
                0
            } else {
                start.unwrap_or(total).max(previous)
            };
            previous = start;
            start
        })
        .collect()
}

fn seeded_section_id(index: usize) -> String {
    format!("{SECTION_PREFIX}{index}")
}

fn package_slide_ids(package: &PptxPackage) -> Vec<String> {
    package
        .presentation
        .slides
        .iter()
        .enumerate()
        .map(|(index, reference)| seeded_slide_id(index, reference.id))
        .collect()
}

/// The package's sections as a fresh seed reads them.
pub(crate) fn baseline_sections(package: &PptxPackage) -> Vec<SectionSnapshot> {
    let starts = section_starts(package);
    let ids = package_slide_ids(package);
    package
        .presentation
        .sections
        .iter()
        .enumerate()
        .map(|(index, section)| {
            let end = starts.get(index + 1).copied().unwrap_or(ids.len());
            SectionSnapshot {
                id: seeded_section_id(index),
                name: section.name.clone(),
                slide_ids: ids[starts[index].min(end)..end].to_vec(),
            }
        })
        .collect()
}

/// The package's section GUIDs by seeded section id.
pub(crate) fn baseline_section_guids(package: &PptxPackage) -> HashMap<String, String> {
    package
        .presentation
        .sections
        .iter()
        .enumerate()
        .map(|(index, section)| (seeded_section_id(index), section.id.clone()))
        .collect()
}

/// Puts the package's section headers into a seeded slide order that lists only slides.
pub(crate) fn seed_sections(
    txn: &mut TransactionMut<'_>,
    order: &ArrayRef,
    package: &PptxPackage,
) -> EditResult<()> {
    let sections = txn.get_or_insert_map(SECTIONS);
    let starts = section_starts(package);
    for (index, section) in package.presentation.sections.iter().enumerate() {
        let id = seeded_section_id(index);
        let entry = sections.insert(txn, id.as_str(), MapPrelim::default());
        entry.insert(txn, "name", section.name.as_str());
        entry.insert(txn, "guid", section.id.as_str());
    }
    for (index, start) in starts.iter().enumerate().rev() {
        let start = (*start).min(order.len(txn) as usize) as u32;
        order.insert(txn, start, seeded_section_id(index));
    }
    Ok(())
}

/// Brings a migrated deck's sections in from its source file once it is attached: each slide
/// the file had keeps its section, a slide an edit added joins the one before it. A source
/// without sections, or a deck that has its own, changes nothing.
pub(crate) fn import_source_sections(doc: &Doc, source: &PptxPackage) -> EditResult<()> {
    let (pending, empty, order) = {
        let txn = doc.transact();
        let meta = required_map(&txn, META)?;
        (
            map_bool(&meta, &txn, "sectionsPendingSource") == Some(true),
            live_sections(&txn)?.is_empty(),
            live_slide_ids(&txn)?,
        )
    };
    if !pending || !empty || source.presentation.sections.is_empty() {
        return Ok(());
    }
    {
        let mut seed = b"pptx-sections-3.0:1".to_vec();
        seed.extend(
            serde_json::to_vec(&source.presentation.sections)
                .map_err(|error| EditError::Json(error.to_string()))?,
        );
        for id in &order {
            seed.extend((id.len() as u64).to_le_bytes());
            seed.extend(id.as_bytes());
        }
        let section_by_slide: HashMap<String, usize> = baseline_sections(source)
            .into_iter()
            .enumerate()
            .flat_map(|(index, section)| section.slide_ids.into_iter().map(move |id| (id, index)))
            .collect();
        write_deterministically(doc, &seed, |txn| {
            let order_ref = required_order(&*txn)?;
            let live = crate::deck::live_slide_order(&*txn)?;
            let count = source.presentation.sections.len();
            let mut headers: Vec<(u32, usize)> = Vec::new();
            let mut next = 0;
            for (position, id) in &live {
                let section = section_by_slide
                    .get(id)
                    .copied()
                    .unwrap_or(next.max(1) - 1)
                    .max(next.max(1) - 1);
                while next <= section && next < count {
                    headers.push((*position, next));
                    next += 1;
                }
            }
            let end = order_ref.len(&*txn);
            while next < count {
                headers.push((end, next));
                next += 1;
            }
            let sections = txn.get_or_insert_map(SECTIONS);
            for (index, section) in source.presentation.sections.iter().enumerate() {
                let id = seeded_section_id(index);
                let entry = sections.insert(txn, id.as_str(), MapPrelim::default());
                entry.insert(txn, "name", section.name.as_str());
                entry.insert(txn, "guid", section.id.as_str());
            }
            for (position, index) in headers.iter().rev() {
                order_ref.insert(txn, *position, seeded_section_id(*index));
            }
            Ok(())
        })?;
    }
    let mut txn = doc.transact_mut_with(MIGRATE_ORIGIN);
    required_map(&txn, META)?.remove(&mut txn, "sectionsPendingSource");
    Ok(())
}

/// A `{GUID}` PowerPoint accepts, derived from the section's id.
fn section_guid(id: &str) -> String {
    let digest = Sha256::digest(id.as_bytes());
    let hex: String = digest.iter().map(|byte| format!("{byte:02X}")).collect();
    format!(
        "{{{}-{}-4{}-8{}-{}}}",
        &hex[0..8],
        &hex[8..12],
        &hex[13..16],
        &hex[17..20],
        &hex[20..32]
    )
}

fn validate_section_name(name: &str) -> EditResult<()> {
    crate::model::validate_xml_text(name)?;
    if name.trim().is_empty() || name.chars().count() > MAX_SECTION_NAME {
        return Err(EditError::InvalidState(format!(
            "a section name has 1 to {MAX_SECTION_NAME} characters"
        )));
    }
    Ok(())
}

fn entry_positions<T: ReadTxn>(order: &ArrayRef, txn: &T, id: &str) -> Vec<u32> {
    order
        .iter(txn)
        .enumerate()
        .filter(|(_, value)| out_string(value).as_deref() == Some(id))
        .map(|(index, _)| index as u32)
        .collect()
}

/// Puts the first header of the slide order before every slide, so no slide sits before it.
fn lead_with_first_section(txn: &mut TransactionMut<'_>, order: &ArrayRef) -> EditResult<()> {
    let sections = live_sections(&*txn)?;
    let Some(first) = sections.iter().min_by_key(|section| section.header) else {
        return Ok(());
    };
    if first
        .slides
        .iter()
        .any(|(position, _)| *position < first.header)
    {
        let id = first.id.clone();
        for position in entry_positions(order, &*txn, &id).iter().rev() {
            order.remove(txn, *position);
        }
        order.insert(txn, 0, id.as_str());
    }
    Ok(())
}

impl DeckSession {
    /// Hides a slide from the slideshow, or shows it again; `false` when it already was so.
    pub fn set_slide_hidden(
        &self,
        context: &EditCtx,
        slide_id: &str,
        hidden: bool,
    ) -> EditResult<bool> {
        let slide = {
            let txn = self.doc.transact();
            let slide = deck_slide_ref(&txn, slide_id)?;
            if slide_hidden(&slide, &txn, &self.package).unwrap_or(false) == hidden {
                return Ok(false);
            }
            slide
        };
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        slide.insert(&mut txn, "hidden", hidden);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(true)
    }

    /// Each slide's id and whether the slideshow skips it, in deck order.
    pub fn slide_visibility(&self) -> EditResult<Vec<(String, bool)>> {
        let txn = self.doc.transact();
        crate::deck::live_slide_ids(&txn)?
            .into_iter()
            .map(|id| {
                let slide = crate::deck::slide_ref(&txn, &id)?;
                let hidden = slide_hidden(&slide, &txn, &self.package).unwrap_or(false);
                Ok((id, hidden))
            })
            .collect()
    }

    /// The deck's sections in order.
    pub fn sections(&self) -> EditResult<Vec<SectionSnapshot>> {
        section_snapshots(&self.doc.transact())
    }

    /// Starts a section at a slide. In a deck without sections the slides before it go to a
    /// first section named `first_name`, `Default Section` when `None`; replicas that make that
    /// first section at once make one.
    pub fn add_section(
        &self,
        context: &EditCtx,
        before_slide_id: &str,
        name: &str,
        first_name: Option<&str>,
    ) -> EditResult<SectionReceipt> {
        validate_section_name(name)?;
        if let Some(first_name) = first_name {
            validate_section_name(first_name)?;
        }
        let (order, sections_map) = {
            let txn = self.doc.transact();
            deck_slide_ref(&txn, before_slide_id)?;
            crate::deck::live_slide_index(&txn, before_slide_id)?;
            (required_order(&txn)?, required_map(&txn, SECTIONS)?)
        };
        let id = self.next_id("section");
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        lead_with_first_section(&mut txn, &order)?;
        let deck = deck_order(&txn)?;
        if deck.sections.is_empty()
            && deck.slides.first().map(|(_, id)| id.as_str()) != Some(before_slide_id)
        {
            let entry = sections_map.insert(&mut txn, DEFAULT_SECTION_ID, MapPrelim::default());
            entry.insert(&mut txn, "name", first_name.unwrap_or(DEFAULT_SECTION_NAME));
            entry.insert(&mut txn, "guid", section_guid(DEFAULT_SECTION_ID));
            order.insert(&mut txn, 0, DEFAULT_SECTION_ID);
        }
        let entry = sections_map.insert(&mut txn, id.as_str(), MapPrelim::default());
        entry.insert(&mut txn, "name", name);
        entry.insert(&mut txn, "guid", section_guid(&id));
        let position = deck_order(&txn)?
            .slides
            .iter()
            .find(|(_, slide)| slide == before_slide_id)
            .map(|(position, _)| *position)
            .ok_or_else(|| EditError::SlideNotFound(before_slide_id.to_owned()))?;
        order.insert(&mut txn, position, id.as_str());
        let index = live_sections(&txn)?
            .iter()
            .position(|section| section.id == id)
            .map(|index| index as u32);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(SectionReceipt {
            section_id: id,
            index,
        })
    }

    pub fn rename_section(
        &self,
        context: &EditCtx,
        section_id: &str,
        name: &str,
    ) -> EditResult<SectionReceipt> {
        validate_section_name(name)?;
        let (entry, index) = self.live_section(section_id)?;
        if map_string(&entry, &self.doc.transact(), "name").as_deref() != Some(name) {
            self.automatic_undo_barrier();
            let mut txn = self.transact_for(context);
            entry.insert(&mut txn, "name", name);
            drop(txn);
            self.automatic_undo_barrier();
        }
        Ok(SectionReceipt {
            section_id: section_id.to_owned(),
            index: Some(index),
        })
    }

    /// Removes a section; its slides join the section before it, or the next for the first.
    pub fn remove_section(
        &self,
        context: &EditCtx,
        section_id: &str,
    ) -> EditResult<SectionReceipt> {
        self.live_section(section_id)?;
        let (order, sections) = {
            let txn = self.doc.transact();
            (required_order(&txn)?, required_map(&txn, SECTIONS)?)
        };
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        lead_with_first_section(&mut txn, &order)?;
        let shown = live_sections(&txn)?;
        let at = shown
            .iter()
            .position(|section| section.id == section_id)
            .ok_or_else(|| EditError::InvalidState(format!("unknown section {section_id}")))?;
        let moving = shown[at].slide_ids();
        let joins = if at > 0 {
            Some((shown[at - 1].id.clone(), false))
        } else {
            shown.get(1).map(|section| (section.id.clone(), true))
        };
        let rest: Vec<String> = shown
            .iter()
            .filter(|section| section.id != section_id)
            .map(|section| section.id.clone())
            .collect();
        write_section_order(&mut txn, &rest);
        remove_slide_entries(&order, &mut txn, section_id);
        sections.remove(&mut txn, section_id);
        if let Some((target, at_start)) = joins {
            let joined = live_sections(&txn)?
                .into_iter()
                .find(|section| section.id == target)
                .map(|section| section.slide_ids())
                .unwrap_or_default();
            let strays: Vec<&String> = moving.iter().filter(|id| !joined.contains(id)).collect();
            if !strays.is_empty() {
                for id in &strays {
                    remove_slide_entries(&order, &mut txn, id);
                }
                let section = live_sections(&txn)?
                    .into_iter()
                    .find(|section| section.id == target)
                    .ok_or_else(|| EditError::InvalidState(format!("unknown section {target}")))?;
                let position = match (at_start, section.slides.first(), section.slides.last()) {
                    (true, Some((first, _)), _) => *first,
                    (false, _, Some((last, _))) => last + 1,
                    _ => section.header + 1,
                };
                for (offset, id) in strays.iter().enumerate() {
                    order.insert(&mut txn, position + offset as u32, id.as_str());
                }
            }
        }
        drop(txn);
        self.automatic_undo_barrier();
        Ok(SectionReceipt {
            section_id: section_id.to_owned(),
            index: None,
        })
    }

    /// Moves a section and its slides so it becomes section `to_index`. Only the order the deck
    /// shows the sections in changes, so slides another replica moves or adds at once keep the
    /// section they were put in.
    pub fn move_section(
        &self,
        context: &EditCtx,
        section_id: &str,
        to_index: u32,
    ) -> EditResult<SectionReceipt> {
        let (_, from_index) = self.live_section(section_id)?;
        let count = live_sections(&self.doc.transact())?.len() as u32;
        if to_index >= count {
            return Err(EditError::OutOfBounds {
                index: to_index,
                length: count,
            });
        }
        if to_index == from_index {
            return Ok(SectionReceipt {
                section_id: section_id.to_owned(),
                index: Some(to_index),
            });
        }
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        let mut shown: Vec<String> = live_sections(&txn)?
            .into_iter()
            .map(|section| section.id)
            .filter(|id| id != section_id)
            .collect();
        shown.insert(to_index as usize, section_id.to_owned());
        write_section_order(&mut txn, &shown);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(SectionReceipt {
            section_id: section_id.to_owned(),
            index: Some(to_index),
        })
    }

    fn live_section(&self, section_id: &str) -> EditResult<(MapRef, u32)> {
        let txn = self.doc.transact();
        let index = live_sections(&txn)?
            .iter()
            .position(|section| section.id == section_id)
            .ok_or_else(|| EditError::InvalidState(format!("unknown section {section_id}")))?;
        let entry = section_entry(&required_map(&txn, SECTIONS)?, &txn, section_id)
            .ok_or_else(|| EditError::InvalidState(format!("unknown section {section_id}")))?;
        Ok((entry, index as u32))
    }

    /// The slide size and its `p:sldSz/@type`.
    pub fn slide_size(&self) -> EditResult<SlideSize> {
        let txn = self.doc.transact();
        let meta = required_map(&txn, META)?;
        if let Some(size) = stored_size(&meta, &txn) {
            return Ok(size);
        }
        Ok(SlideSize {
            width_emu: required_i64(&meta, &txn, "widthEmu")?,
            height_emu: required_i64(&meta, &txn, "heightEmu")?,
            size_type: match map_string(&meta, &txn, "sizeType") {
                Some(kind) => Some(kind).filter(|kind| !kind.is_empty()),
                None => self.package.presentation.size_type.clone(),
            },
        })
    }

    /// Resizes the slides. `Scale` scales what the slides, layouts and masters hold by one factor
    /// so it fits, centred: places and sizes, text sizes, line widths, text insets and comment
    /// places; `Keep` leaves it where it is. One change. Both write the size as one value and
    /// every place, so of two replicas resizing at once one's size and content win together.
    pub fn set_slide_size(
        &self,
        context: &EditCtx,
        size: &SlideSize,
        mode: SlideSizeMode,
    ) -> EditResult<SlideSizeReceipt> {
        validate_slide_size(size)?;
        let before = self.slide_size()?;
        let scale = match mode {
            SlideSizeMode::Keep => 1.0,
            SlideSizeMode::Scale => (size.width_emu as f64 / before.width_emu as f64)
                .min(size.height_emu as f64 / before.height_emu as f64),
        };
        let offset = match mode {
            SlideSizeMode::Keep => (0.0, 0.0),
            SlideSizeMode::Scale => (
                (size.width_emu as f64 - before.width_emu as f64 * scale) / 2.0,
                (size.height_emu as f64 - before.height_emu as f64 * scale) / 2.0,
            ),
        };
        let scaled =
            (scale - 1.0).abs() > f64::EPSILON || offset.0.abs() >= 0.5 || offset.1.abs() >= 0.5;
        self.materialize_masters()?;
        let transform = Rescale {
            scale: if scaled { scale } else { 1.0 },
            offset: if scaled { offset } else { (0.0, 0.0) },
        };
        let (meta, slides, parts, comments) = {
            let txn = self.doc.transact();
            let slides = live_slide_ids(&txn)?;
            let mut parts = slides.clone();
            parts.extend(crate::masters::master_ids(&txn));
            (
                required_map(&txn, META)?,
                slides,
                parts,
                required_map(&txn, crate::COMMENTS)?,
            )
        };
        let mut extents = HashMap::new();
        {
            let txn = self.doc.transact();
            for part in &parts {
                let slide = crate::deck::slide_ref(&txn, part)?;
                for shape_id in crate::deck::live_shape_order(
                    &crate::deck::slide_shape_order(&slide, &txn)?,
                    &txn,
                )? {
                    let shape = crate::deck::shape_ref(&txn, &shape_id)?;
                    if let Some(extent) = self.borrowed_extent(&txn, part, &shape)? {
                        extents.insert(shape_id, extent);
                    }
                }
            }
        }
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        crate::deck::insert_json(&meta, &mut txn, SLIDE_SIZE, Some(size))?;
        let stories = required_map(&txn, crate::STORIES)?;
        let shapes = required_map(&txn, crate::SHAPES)?;
        for part in &parts {
            let slide = crate::deck::slide_ref(&txn, part)?;
            let order = crate::deck::slide_shape_order(&slide, &txn)?;
            let tree = crate::deck::shape_tree(&shapes, &txn, &order)?;
            for shape_id in tree.top.clone() {
                let shape = crate::deck::shape_ref(&txn, &shape_id)?;
                let borrowed = extents.get(&shape_id).copied().filter(|_| scaled);
                transform.place(&shape, &mut txn, borrowed)?;
                for id in tree.subtree(&shape_id) {
                    let shape = crate::deck::shape_ref(&txn, &id)?;
                    transform.restyle(&shape, &stories, &mut txn)?;
                }
            }
        }
        let placed: Vec<MapRef> = comments
            .iter(&txn)
            .filter_map(|(_, value)| value.cast::<MapRef>().ok())
            .filter(|entry| {
                map_string(entry, &txn, "slideId").is_some_and(|slide| slides.contains(&slide))
            })
            .collect();
        for entry in placed {
            for (key, shift) in [("x", transform.offset.0), ("y", transform.offset.1)] {
                let value = crate::deck::map_number(&entry, &txn, key).unwrap_or(0.0);
                entry.insert(&mut txn, key, (value * transform.scale + shift).round());
            }
        }
        drop(txn);
        self.automatic_undo_barrier();
        Ok(SlideSizeReceipt {
            before,
            after: size.clone(),
            scale: transform.scale,
        })
    }

    /// The extent a placeholder with its own place but none of its own takes from its layout or
    /// master, which scaling writes onto it so it keeps its scaled size.
    fn borrowed_extent<T: ReadTxn>(
        &self,
        txn: &T,
        part: &str,
        shape: &MapRef,
    ) -> EditResult<Option<(i64, i64)>> {
        let rect = (
            required_i64(shape, txn, "x")?,
            required_i64(shape, txn, "y")?,
            required_i64(shape, txn, "width")?,
            required_i64(shape, txn, "height")?,
        );
        if !shape.contains_key(txn, "placeholderJson")
            || (rect.2 > 0 && rect.3 > 0)
            || (rect.0 == 0 && rect.1 == 0)
        {
            return Ok(None);
        }
        let geometry = self.effective_geometry(txn, part, shape)?;
        Ok((geometry.rect.width > 0 && geometry.rect.height > 0)
            .then_some((geometry.rect.width, geometry.rect.height)))
    }

    /// Sets a slide's background: a fill, an image, or none so its layout's or master's shows.
    pub fn set_slide_background_draft(
        &self,
        context: &EditCtx,
        slide_id: &str,
        background: &SlideBackgroundDraft,
    ) -> EditResult<SlideBackgroundReceipt> {
        match background {
            SlideBackgroundDraft::Fill { fill } => {
                self.set_slide_background(context, slide_id, Some(fill.as_ref()))
            }
            SlideBackgroundDraft::Inherit => self.set_slide_background(context, slide_id, None),
            SlideBackgroundDraft::Picture { picture } => {
                self.set_slide_background_picture(context, slide_id, picture)
            }
        }
    }

    /// Stretches an image over the slide as its background, checked as a picture's is.
    pub fn set_slide_background_picture(
        &self,
        context: &EditCtx,
        slide_id: &str,
        picture: &PictureMedia,
    ) -> EditResult<SlideBackgroundReceipt> {
        let content_type =
            crate::picture::validate_picture(&picture.content_type, &picture.media_bytes)?;
        let key = format!("sha256:{:x}", Sha256::digest(&picture.media_bytes));
        let (slide, media, before, stored) = {
            let txn = self.doc.transact();
            let slide = crate::deck::slide_ref(&txn, slide_id)?;
            let (before, _) = crate::deck::slide_background(&slide, &txn, &self.package);
            let media = required_map(&txn, MEDIA)?;
            let stored = media.contains_key(&txn, &key);
            (slide, media, before, stored)
        };
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        if !stored {
            let entry = media.insert(&mut txn, key.as_str(), MapPrelim::default());
            entry.insert(&mut txn, "contentType", content_type);
            entry.insert(
                &mut txn,
                "base64",
                base64::engine::general_purpose::STANDARD.encode(&picture.media_bytes),
            );
        }
        slide.remove(&mut txn, "backgroundJson");
        slide.insert(&mut txn, "backgroundPicture", key.as_str());
        drop(txn);
        self.automatic_undo_barrier();
        Ok(SlideBackgroundReceipt {
            slide_id: slide_id.to_owned(),
            before,
            after: None,
            picture: true,
        })
    }
}

/// The one value a slide size is stored as, which outranks the seed's `widthEmu`, `heightEmu`
/// and `sizeType`.
const SLIDE_SIZE: &str = "slideSize";

pub(crate) fn stored_size<T: ReadTxn>(meta: &MapRef, txn: &T) -> Option<SlideSize> {
    map_string(meta, txn, SLIDE_SIZE).and_then(|json| serde_json::from_str(&json).ok())
}

/// The slide extent the deck draws at.
pub(crate) fn deck_extent<T: ReadTxn>(meta: &MapRef, txn: &T) -> EditResult<(i64, i64)> {
    match stored_size(meta, txn) {
        Some(size) => Ok((size.width_emu, size.height_emu)),
        None => Ok((
            required_i64(meta, txn, "widthEmu")?,
            required_i64(meta, txn, "heightEmu")?,
        )),
    }
}

pub(crate) fn validate_slide_size(size: &SlideSize) -> EditResult<()> {
    for extent in [size.width_emu, size.height_emu] {
        if !(MIN_SLIDE_EXTENT..=MAX_SLIDE_EXTENT).contains(&extent) {
            return Err(EditError::InvalidGeometry(format!(
                "a slide is {MIN_SLIDE_EXTENT} to {MAX_SLIDE_EXTENT} EMU a side, not {extent}"
            )));
        }
    }
    if let Some(kind) = &size.size_type
        && !SLIDE_SIZE_TYPES.contains(&kind.as_str())
    {
        return Err(EditError::InvalidState(format!(
            "unknown slide size type {kind:?}"
        )));
    }
    Ok(())
}

/// A slide size change's scale and centring offset.
struct Rescale {
    scale: f64,
    offset: (f64, f64),
}

impl Rescale {
    fn length(&self, value: f64) -> f64 {
        (value * self.scale).round()
    }

    /// Scales and centres a top-level shape's place and size; the size it stores, not the one
    /// a grown table draws, as the table's rows and columns scale with it. A placeholder that
    /// inherits its whole place keeps inheriting it from its scaled layout; one with only its
    /// own place takes `borrowed`, its layout's extent, scaled.
    fn place(
        &self,
        shape: &MapRef,
        txn: &mut TransactionMut<'_>,
        borrowed: Option<(i64, i64)>,
    ) -> EditResult<()> {
        let x = required_i64(shape, &*txn, "x")? as f64;
        let y = required_i64(shape, &*txn, "y")? as f64;
        let mut width = required_i64(shape, &*txn, "width")? as f64;
        let mut height = required_i64(shape, &*txn, "height")? as f64;
        let inherits = shape.contains_key(&*txn, "placeholderJson")
            && (width <= 0.0 || height <= 0.0)
            && x == 0.0
            && y == 0.0;
        if !inherits {
            if let Some((own_width, own_height)) = borrowed {
                width = own_width as f64;
                height = own_height as f64;
            }
            shape.insert(txn, "x", (x * self.scale + self.offset.0).round());
            shape.insert(txn, "y", (y * self.scale + self.offset.1).round());
            shape.insert(txn, "width", self.length(width).max(0.0));
            shape.insert(txn, "height", self.length(height).max(0.0));
        }
        crate::table::scale_live_table(shape, txn, self.scale)?;
        Ok(())
    }

    /// Scales a shape's line width, text insets and the text sizes its stories set.
    fn restyle(
        &self,
        shape: &MapRef,
        stories: &MapRef,
        txn: &mut TransactionMut<'_>,
    ) -> EditResult<()> {
        if let Some(mut outline) = crate::deck::optional_json::<ooxml_drawingml::ShapeOutline, _>(
            shape,
            &*txn,
            "outlineJson",
        )? {
            if let Some(width) = outline.width.as_mut() {
                *width = self.length(*width);
            }
            crate::deck::insert_json(shape, txn, "outlineJson", Some(&outline))?;
        }
        if let Some(mut insets) =
            crate::deck::optional_json::<crate::TextInsets, _>(shape, &*txn, "textInsetsJson")?
        {
            for side in [
                &mut insets.left,
                &mut insets.top,
                &mut insets.right,
                &mut insets.bottom,
            ] {
                if let Some(value) = side.as_mut() {
                    *value = self.length(*value as f64) as i64;
                }
            }
            crate::deck::insert_json(shape, txn, "textInsetsJson", Some(&insets))?;
        }
        if (self.scale - 1.0).abs() <= f64::EPSILON {
            return Ok(());
        }
        for story_id in crate::table::shape_story_ids(shape, &*txn)? {
            let key = crate::table::storage_key(&*txn, &story_id)?;
            let Some(text) = stories
                .get(&*txn, &key)
                .and_then(|value| value.cast::<yrs::TextRef>().ok())
            else {
                continue;
            };
            let mut sized = Vec::new();
            let mut at = 0_u32;
            for chunk in text.diff(&*txn, yrs::types::text::YChange::identity) {
                let length = match &chunk.insert {
                    yrs::Out::Any(yrs::Any::String(value)) => value.encode_utf16().count() as u32,
                    _ => 1,
                };
                if let Some(size) = chunk
                    .attributes
                    .as_ref()
                    .and_then(|attributes| attributes.get("fontSize"))
                    .and_then(|value| match *value {
                        yrs::Any::Number(size) => Some(size),
                        yrs::Any::BigInt(size) => Some(size as f64),
                        _ => None,
                    })
                {
                    sized.push((at, length, size));
                }
                at += length;
            }
            for (start, length, size) in sized {
                let scaled = ((size * self.scale * 100.0).round() / 100.0).max(1.0);
                text.format(
                    txn,
                    start,
                    length,
                    yrs::types::Attrs::from([(
                        std::sync::Arc::from("fontSize"),
                        yrs::Any::Number(scaled),
                    )]),
                );
            }
        }
        Ok(())
    }
}

pub(crate) fn clear_background_picture(slide: &MapRef, txn: &mut TransactionMut<'_>) {
    if slide.contains_key(&*txn, "backgroundPicture") {
        slide.remove(txn, "backgroundPicture");
    }
}
