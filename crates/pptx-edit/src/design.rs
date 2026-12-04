//! Slide design: hidden slides, sections, the slide size and slide backgrounds.

use std::collections::{HashMap, HashSet};

use base64::Engine as _;
use pptx_parse::{PictureFill, PptxPackage};
use sha2::{Digest, Sha256};
use yrs::updates::decoder::Decode;
use yrs::{
    Array, ArrayRef, Doc, Map, MapPrelim, MapRef, ReadTxn, StateVector, Transact, TransactionMut,
    Update, WriteTxn,
};

use crate::deck::{
    deck_slide_ref, entry_is_deleted, live_slide_ids, map_bool, map_string, out_string,
    remove_slide_entries, required_i64, required_map, required_order, seeded_slide_id,
    source_slide,
};
use crate::{
    DeckSession, EditCtx, EditError, EditResult, MEDIA, META, MIGRATE_ORIGIN, PictureMedia,
    SECTIONS, SLIDES, SectionReceipt, SectionSnapshot, SlideBackgroundDraft,
    SlideBackgroundReceipt, SlideSize, SlideSizeMode, SlideSizeReceipt,
};

const SECTION_PREFIX: &str = "section:";
const LIVE_MEDIA_PREFIX: &str = "live-media:";
const DEFAULT_SECTION_NAME: &str = "Default Section";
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
    txn.get_or_insert_map(crate::MASTERS);
    txn.get_or_insert_array(crate::MASTER_ORDER);
    txn.get_or_insert_map(MEDIA);
}

/// Writes what `write` does from a client derived from `seed`, so replicas that write the same
/// thing at once write the same items and merge them.
pub(crate) fn write_deterministically(
    doc: &Doc,
    seed: &[u8],
    write: impl FnOnce(&mut TransactionMut<'_>) -> EditResult<()>,
) -> EditResult<()> {
    let digest = Sha256::digest(seed);
    let mut bytes = [0_u8; 8];
    bytes.copy_from_slice(&digest[..8]);
    let client = (u64::from_le_bytes(bytes) & crate::MAX_SAFE_CLIENT_ID)
        .clamp(1, crate::BOOTSTRAP_CLIENT_ID - 1);
    let scratch = crate::doc_with_client_id(client);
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

/// Whether a slide is hidden: what an edit set, else what its part says; `None` for a shown
/// slide no edit touched.
pub(crate) fn slide_hidden<T: ReadTxn>(
    slide: &MapRef,
    txn: &T,
    package: &PptxPackage,
) -> Option<bool> {
    if let Some(hidden) = map_bool(slide, txn, "hidden") {
        return Some(hidden);
    }
    let source_part_path = map_string(slide, txn, "sourcePartPath");
    source_slide(package, source_part_path.as_deref())
        .and_then(|source| source.hidden)
        .filter(|hidden| *hidden)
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
    let fill = fill?;
    Some(match fill.fill_type.as_str() {
        "solid" => BackgroundSummary::Color {
            color: fill
                .color
                .as_ref()
                .and_then(|color| color.rgb.as_ref())
                .map(|rgb| format!("#{rgb}")),
        },
        "gradient" => BackgroundSummary::Gradient,
        _ => BackgroundSummary::None,
    })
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
    pub slide_ids: Vec<String>,
}

/// Sections over the live slides. A section starts at its header in the slide order; slides
/// before the first header join the first section, and only an id's first entry counts.
pub(crate) fn live_sections<T: ReadTxn>(txn: &T) -> EditResult<Vec<LiveSection>> {
    let Some(sections) = txn.get_map(SECTIONS) else {
        return Ok(Vec::new());
    };
    let order = required_order(txn)?;
    let slides = required_map(txn, SLIDES)?;
    let mut seen = HashSet::new();
    let mut leading = Vec::new();
    let mut output: Vec<LiveSection> = Vec::new();
    for value in order.iter(txn) {
        let Some(id) = out_string(&value) else {
            continue;
        };
        if id.starts_with(SECTION_PREFIX) {
            if let Some(section) = section_entry(&sections, txn, &id)
                && seen.insert(id.clone())
            {
                output.push(LiveSection {
                    name: map_string(&section, txn, "name").unwrap_or_default(),
                    guid: map_string(&section, txn, "guid").unwrap_or_default(),
                    id,
                    slide_ids: Vec::new(),
                });
            }
            continue;
        }
        if slides.contains_key(txn, &id)
            && !entry_is_deleted(&slides, txn, &id)
            && seen.insert(id.clone())
        {
            match output.last_mut() {
                Some(section) => section.slide_ids.push(id),
                None => leading.push(id),
            }
        }
    }
    if let Some(first) = output.first_mut() {
        leading.append(&mut first.slide_ids);
        first.slide_ids = leading;
    }
    Ok(output)
}

fn section_entry<T: ReadTxn>(sections: &MapRef, txn: &T, id: &str) -> Option<MapRef> {
    sections.get(txn, id)?.cast::<MapRef>().ok()
}

pub(crate) fn section_snapshots<T: ReadTxn>(txn: &T) -> EditResult<Vec<SectionSnapshot>> {
    Ok(live_sections(txn)?
        .into_iter()
        .map(|section| SectionSnapshot {
            id: section.id,
            name: section.name,
            slide_ids: section.slide_ids,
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

/// Puts the first header before every slide, so no slide sits before it.
fn lead_with_first_section(txn: &mut TransactionMut<'_>, order: &ArrayRef) -> EditResult<()> {
    let sections = live_sections(&*txn)?;
    let Some(first) = sections.first() else {
        return Ok(());
    };
    let header = entry_positions(order, &*txn, &first.id);
    let first_slide = first
        .slide_ids
        .first()
        .and_then(|id| entry_positions(order, &*txn, id).first().copied());
    if let (Some(first_header), Some(slide)) = (header.first(), first_slide)
        && slide < *first_header
    {
        for position in header.iter().rev() {
            order.remove(txn, *position);
        }
        order.insert(txn, 0, first.id.as_str());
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

    /// The deck's sections in order.
    pub fn sections(&self) -> EditResult<Vec<SectionSnapshot>> {
        section_snapshots(&self.doc.transact())
    }

    /// Starts a section at a slide. In a deck without sections the slides before it go to a
    /// first section, `Default Section`.
    pub fn add_section(
        &self,
        context: &EditCtx,
        before_slide_id: &str,
        name: &str,
    ) -> EditResult<SectionReceipt> {
        validate_section_name(name)?;
        let (order, sections_map, existing, first_slide) = {
            let txn = self.doc.transact();
            deck_slide_ref(&txn, before_slide_id)?;
            crate::deck::live_slide_index(&txn, before_slide_id)?;
            (
                required_order(&txn)?,
                required_map(&txn, SECTIONS)?,
                live_sections(&txn)?,
                live_slide_ids(&txn)?.into_iter().next(),
            )
        };
        let id = self.next_id("section");
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        lead_with_first_section(&mut txn, &order)?;
        if existing.is_empty() && first_slide.as_deref() != Some(before_slide_id) {
            let default_id = self.next_id("section");
            let entry = sections_map.insert(&mut txn, default_id.as_str(), MapPrelim::default());
            entry.insert(&mut txn, "name", DEFAULT_SECTION_NAME);
            entry.insert(&mut txn, "guid", section_guid(&default_id));
            order.insert(&mut txn, 0, default_id.as_str());
        }
        let entry = sections_map.insert(&mut txn, id.as_str(), MapPrelim::default());
        entry.insert(&mut txn, "name", name);
        entry.insert(&mut txn, "guid", section_guid(&id));
        let position = entry_positions(&order, &txn, before_slide_id)
            .first()
            .copied()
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
        remove_slide_entries(&order, &mut txn, section_id);
        sections.remove(&mut txn, section_id);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(SectionReceipt {
            section_id: section_id.to_owned(),
            index: None,
        })
    }

    /// Moves a section and its slides so it becomes section `to_index`.
    pub fn move_section(
        &self,
        context: &EditCtx,
        section_id: &str,
        to_index: u32,
    ) -> EditResult<SectionReceipt> {
        let (_, from_index) = self.live_section(section_id)?;
        let (order, count) = {
            let txn = self.doc.transact();
            (required_order(&txn)?, live_sections(&txn)?.len() as u32)
        };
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
        lead_with_first_section(&mut txn, &order)?;
        let sections = live_sections(&txn)?;
        let moving = sections
            .iter()
            .find(|section| section.id == section_id)
            .ok_or_else(|| EditError::InvalidState(format!("unknown section {section_id}")))?;
        let entries: Vec<String> = std::iter::once(moving.id.clone())
            .chain(moving.slide_ids.iter().cloned())
            .collect();
        for id in &entries {
            remove_slide_entries(&order, &mut txn, id);
        }
        let rest: Vec<&LiveSection> = sections
            .iter()
            .filter(|section| section.id != section_id)
            .collect();
        let position = match rest.get(to_index as usize) {
            Some(section) => entry_positions(&order, &txn, &section.id)
                .first()
                .copied()
                .unwrap_or_else(|| order.len(&txn)),
            None => order.len(&txn),
        };
        for (offset, id) in entries.iter().enumerate() {
            order.insert(&mut txn, position + offset as u32, id.as_str());
        }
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
        Ok(SlideSize {
            width_emu: required_i64(&meta, &txn, "widthEmu")?,
            height_emu: required_i64(&meta, &txn, "heightEmu")?,
            size_type: match map_string(&meta, &txn, "sizeType") {
                Some(kind) => Some(kind).filter(|kind| !kind.is_empty()),
                None => self.package.presentation.size_type.clone(),
            },
        })
    }

    /// Resizes the slides. `Scale` scales every shape on the slides, layouts and masters by one
    /// factor so they fit, centred; `Keep` leaves them where they are. One change.
    pub fn set_slide_size(
        &self,
        context: &EditCtx,
        size: &SlideSize,
        mode: SlideSizeMode,
    ) -> EditResult<SlideSizeReceipt> {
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
        if scaled {
            self.materialize_masters()?;
        }
        let (meta, parts) = {
            let txn = self.doc.transact();
            let mut parts = live_slide_ids(&txn)?;
            parts.extend(crate::masters::master_ids(&txn));
            (required_map(&txn, META)?, parts)
        };
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        meta.insert(&mut txn, "widthEmu", size.width_emu as f64);
        meta.insert(&mut txn, "heightEmu", size.height_emu as f64);
        meta.insert(
            &mut txn,
            "sizeType",
            size.size_type.clone().unwrap_or_default(),
        );
        if scaled {
            for part in &parts {
                let slide = crate::deck::slide_ref(&txn, part)?;
                for shape_id in crate::deck::live_shape_order(
                    &crate::deck::slide_shape_order(&slide, &txn)?,
                    &txn,
                )? {
                    let shape = crate::deck::shape_ref(&txn, &shape_id)?;
                    scale_shape(&shape, &mut txn, scale, offset)?;
                }
            }
        }
        drop(txn);
        self.automatic_undo_barrier();
        Ok(SlideSizeReceipt {
            before,
            after: size.clone(),
            scale: if scaled { scale } else { 1.0 },
        })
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
            let slide = deck_slide_ref(&txn, slide_id)?;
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

fn scale_shape(
    shape: &MapRef,
    txn: &mut TransactionMut<'_>,
    scale: f64,
    offset: (f64, f64),
) -> EditResult<()> {
    let rect = crate::deck::shape_rect(shape, &*txn)?;
    if (rect.width <= 0 || rect.height <= 0) && rect.x == 0 && rect.y == 0 {
        return Ok(());
    }
    let x = (rect.x as f64 * scale + offset.0).round();
    let y = (rect.y as f64 * scale + offset.1).round();
    let width = (rect.width as f64 * scale).round().max(0.0);
    let height = (rect.height as f64 * scale).round().max(0.0);
    shape.insert(txn, "x", x);
    shape.insert(txn, "y", y);
    shape.insert(txn, "width", width);
    shape.insert(txn, "height", height);
    crate::table::scale_live_table(shape, txn, scale)?;
    Ok(())
}

pub(crate) fn clear_background_picture(slide: &MapRef, txn: &mut TransactionMut<'_>) {
    if slide.contains_key(&*txn, "backgroundPicture") {
        slide.remove(txn, "backgroundPicture");
    }
}
