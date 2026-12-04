//! Video and audio: pictures that play a media file, inserted with the file and a poster frame,
//! and how the slideshow plays them.

use std::collections::HashMap;
use std::sync::Arc;

use base64::Engine as _;
use pptx_parse::{MediaFile, MediaFileKind, MediaPlayback, PptxPackage, ShapeNode};
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use yrs::{Any, Array, Map, MapPrelim, MapRef, Out, ReadTxn, Transact, WriteTxn};

use crate::deck::{
    map_bool, map_number, map_string, require_slide_shape, required_map, shape_ref, slide_ref,
    slide_shape_order,
};
use crate::{
    DeckSession, EditCtx, EditError, EditResult, MEDIA, PictureMedia, SHAPES, ShapeKind, ShapeRect,
    ShapeSnapshot,
};

/// The most bytes one video or audio file may hold. Media an edit adds travels in the live
/// session until the deck is saved, and counts toward the file's size after.
pub const MAX_MEDIA_BYTES: usize = 32 * 1024 * 1024;
/// The video and audio types an edit may add.
pub const MEDIA_CONTENT_TYPES: [&str; 10] = [
    "video/mp4",
    "video/webm",
    "video/x-m4v",
    "video/quicktime",
    "audio/mpeg",
    "audio/mp4",
    "audio/x-m4a",
    "audio/wav",
    "audio/x-wav",
    "audio/ogg",
];
const LIVE_MEDIA_PREFIX: &str = "live-media:";
const AUDIO_ICON_EMU: i64 = 457_200;

const KIND: &str = "mediaKind";
const KEY: &str = "mediaKey";
const CONTENT_TYPE: &str = "mediaContentType";
const DURATION: &str = "mediaDuration";
const PLAY: &str = "mediaPlay";
const LOOP: &str = "mediaLoop";
const HIDE: &str = "mediaHide";
const VOLUME: &str = "mediaVolume";
const MUTED: &str = "mediaMuted";
const TRIM_START: &str = "mediaTrimStart";
const TRIM_END: &str = "mediaTrimEnd";

/// When the slideshow starts a media shape: on a click on it, as PowerPoint inserts it, or with
/// the slide.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum MediaPlay {
    #[default]
    OnClick,
    Auto,
}

/// How the slideshow plays a media shape.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MediaOptions {
    pub play: MediaPlay,
    #[serde(rename = "loop")]
    pub loops: bool,
    /// The shape shows only while it plays.
    pub hide_when_stopped: bool,
    /// Fraction of full volume.
    pub volume: f64,
    pub muted: bool,
    /// Milliseconds cut from the start and from the end.
    pub trim_start_ms: f64,
    pub trim_end_ms: f64,
}

impl Default for MediaOptions {
    fn default() -> Self {
        Self {
            play: MediaPlay::OnClick,
            loops: false,
            hide_when_stopped: false,
            volume: 1.0,
            muted: false,
            trim_start_ms: 0.0,
            trim_end_ms: 0.0,
        }
    }
}

/// Media options to change; absent fields stay.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct MediaOptionsPatch {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub play: Option<MediaPlay>,
    #[serde(default, rename = "loop", skip_serializing_if = "Option::is_none")]
    pub loops: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hide_when_stopped: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub volume: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub muted: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub trim_start_ms: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub trim_end_ms: Option<f64>,
}

impl MediaOptionsPatch {
    pub(crate) fn validate(&self) -> EditResult<()> {
        if let Some(volume) = self.volume
            && !(volume.is_finite() && (0.0..=1.0).contains(&volume))
        {
            return Err(media_error("volume is a fraction from 0 to 1"));
        }
        for trim in [self.trim_start_ms, self.trim_end_ms].into_iter().flatten() {
            if !(trim.is_finite() && (0.0..=86_400_000.0).contains(&trim)) {
                return Err(media_error(
                    "a trim is a number of milliseconds, at most a day",
                ));
            }
        }
        Ok(())
    }
}

/// A media shape's file, where its bytes are and how it plays.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MediaSnapshot {
    pub kind: MediaFileKind,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub content_type: Option<String>,
    /// The bytes [`DeckSession::media_file`] reads: a part of the file, or media an edit added;
    /// absent for a file linked outside the package.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub asset: Option<String>,
    /// A linked file's address.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub link: Option<String>,
    pub options: MediaOptions,
    /// How long the file plays, when the editor that added it said.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub duration_ms: Option<f64>,
    /// An edit added the shape or set its options, which save then writes.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub edited: bool,
}

/// A video or audio file to insert, with an optional poster frame.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct MediaDraft {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    /// Centered on the slide, at the poster's proportions for a video, when absent.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub rect: Option<ShapeRect>,
    pub content_type: String,
    #[serde(rename = "mediaBase64", with = "crate::model::picture_media_base64")]
    pub media_bytes: Vec<u8>,
    /// The image the shape shows while it does not play; a neutral frame with a play or sound
    /// glyph when absent.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub poster: Option<PictureMedia>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub options: Option<MediaOptionsPatch>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub duration_ms: Option<f64>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MediaReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub options: MediaOptions,
}

pub(crate) fn media_error(message: impl Into<String>) -> EditError {
    EditError::InvalidMedia(message.into())
}

/// The kind a media type plays as, once its bytes look like it.
pub(crate) fn validate_media(content_type: &str, bytes: &[u8]) -> EditResult<MediaFileKind> {
    let content_type = content_type.to_ascii_lowercase();
    if !MEDIA_CONTENT_TYPES.contains(&content_type.as_str()) {
        return Err(media_error(format!(
            "unsupported media type {content_type:?}; give MP4, WebM, M4V or MOV video, or MP3, M4A, WAV or Ogg audio"
        )));
    }
    if bytes.is_empty() {
        return Err(media_error("media needs its file's bytes"));
    }
    if bytes.len() > MAX_MEDIA_BYTES {
        return Err(media_error(format!(
            "the file is {} bytes, past the {MAX_MEDIA_BYTES}-byte limit",
            bytes.len()
        )));
    }
    let head = |range: std::ops::Range<usize>| bytes.get(range).unwrap_or_default();
    let iso = matches!(
        head(4..8),
        b"ftyp" | b"moov" | b"mdat" | b"wide" | b"free" | b"skip"
    );
    let matches = match content_type.as_str() {
        "video/mp4" | "video/x-m4v" | "video/quicktime" | "audio/mp4" | "audio/x-m4a" => iso,
        "video/webm" => head(0..4) == [0x1A, 0x45, 0xDF, 0xA3],
        "audio/mpeg" => {
            head(0..3) == b"ID3" || (bytes.len() > 1 && bytes[0] == 0xFF && bytes[1] & 0xE0 == 0xE0)
        }
        "audio/wav" | "audio/x-wav" => head(0..4) == b"RIFF" && head(8..12) == b"WAVE",
        "audio/ogg" => head(0..4) == b"OggS",
        _ => false,
    };
    if !matches {
        return Err(media_error(format!("the file is not {content_type}")));
    }
    Ok(if content_type.starts_with("video/") {
        MediaFileKind::Video
    } else {
        MediaFileKind::Audio
    })
}

/// A neutral poster frame: a dark frame with a play triangle for video, a speaker for audio.
pub(crate) fn placeholder_poster(kind: MediaFileKind) -> Vec<u8> {
    let (width, height) = match kind {
        MediaFileKind::Video => (320_u32, 180_u32),
        MediaFileKind::Audio => (96, 96),
    };
    let background = [0x2B_u8, 0x30, 0x38];
    let glyph = [0xF2_u8, 0xF4, 0xF7];
    let mut pixels = Vec::with_capacity((width * height * 3) as usize);
    let (cx, cy) = (width as f64 / 2.0, height as f64 / 2.0);
    let size = height as f64 * 0.42;
    for y in 0..height {
        for x in 0..width {
            let (px, py) = (x as f64 + 0.5 - cx, y as f64 + 0.5 - cy);
            let inside = match kind {
                MediaFileKind::Video => {
                    let left = -size * 0.4;
                    let right = size * 0.55;
                    let half = (right - px) / (right - left) * size * 0.5;
                    px >= left && px <= right && py.abs() <= half
                }
                MediaFileKind::Audio => {
                    let body =
                        (-size * 0.55..=-size * 0.15).contains(&px) && py.abs() <= size * 0.22;
                    let cone = (-size * 0.15..=size * 0.25).contains(&px)
                        && py.abs() <= size * 0.22 + (px + size * 0.15) * 0.9;
                    let distance = (px - size * 0.1).hypot(py);
                    let wave = px > size * 0.3
                        && ((size * 0.42..=size * 0.52).contains(&distance)
                            || (size * 0.62..=size * 0.72).contains(&distance))
                        && py.abs() < (px - size * 0.1) * 1.1;
                    body || cone || wave
                }
            };
            pixels.extend_from_slice(if inside { &glyph } else { &background });
        }
    }
    ooxml_drawingml::png_encode::encode_rgb8(&pixels, width, height).unwrap_or_default()
}

/// What an edit set on a shape's media options.
fn overrides<T: ReadTxn>(shape: &MapRef, txn: &T, options: &mut MediaOptions) -> bool {
    let mut edited = false;
    if let Some(play) = map_string(shape, txn, PLAY) {
        options.play = if play == "auto" {
            MediaPlay::Auto
        } else {
            MediaPlay::OnClick
        };
        edited = true;
    }
    for (key, value) in [
        (LOOP, &mut options.loops),
        (HIDE, &mut options.hide_when_stopped),
        (MUTED, &mut options.muted),
    ] {
        if let Some(flag) = map_bool(shape, txn, key) {
            *value = flag;
            edited = true;
        }
    }
    for (key, value) in [
        (VOLUME, &mut options.volume),
        (TRIM_START, &mut options.trim_start_ms),
        (TRIM_END, &mut options.trim_end_ms),
    ] {
        if let Some(number) = map_number(shape, txn, key) {
            *value = number;
            edited = true;
        }
    }
    options.volume = options.volume.clamp(0.0, 1.0);
    edited
}

/// The media a source picture plays as its slide's timing has it.
fn source_media(
    file: &MediaFile,
    playback: Option<&MediaPlayback>,
    package: &PptxPackage,
) -> MediaSnapshot {
    let options = MediaOptions {
        play: if playback.is_some_and(|playback| playback.auto_play) {
            MediaPlay::Auto
        } else {
            MediaPlay::OnClick
        },
        loops: playback.is_some_and(|playback| playback.loops),
        hide_when_stopped: playback.is_some_and(|playback| playback.hide_when_stopped),
        volume: playback.map_or(1.0, |playback| playback.volume),
        muted: playback.is_some_and(|playback| playback.muted),
        trim_start_ms: file.trim_start_ms.unwrap_or(0.0),
        trim_end_ms: file.trim_end_ms.unwrap_or(0.0),
    };
    MediaSnapshot {
        kind: file.kind,
        content_type: file.part_path.as_deref().and_then(|path| {
            package
                .media
                .iter()
                .find(|media| media.part_path == path)
                .map(|media| media.content_type.clone())
        }),
        asset: file.part_path.clone(),
        link: file.link.clone(),
        options,
        duration_ms: None,
        edited: false,
    }
}

/// The playback settings of the slide whose part is `part_path`, by shape id.
fn playbacks<'a>(
    package: &'a PptxPackage,
    part_path: Option<&str>,
) -> HashMap<u32, &'a MediaPlayback> {
    part_path
        .and_then(|path| package.slides.iter().find(|slide| slide.part_path == path))
        .map(|slide| {
            slide
                .media
                .iter()
                .map(|playback| (playback.shape_id, playback))
                .collect()
        })
        .unwrap_or_default()
}

/// Gives the pictures of a baseline slide the media their source plays.
pub(crate) fn attach_baseline_media(
    shapes: &mut [ShapeSnapshot],
    source_nodes: &HashMap<u32, &ShapeNode>,
    package: &PptxPackage,
    part_path: Option<&str>,
) {
    let playbacks = playbacks(package, part_path);
    let mut pending: Vec<&mut ShapeSnapshot> = shapes.iter_mut().collect();
    while let Some(shape) = pending.pop() {
        if shape.kind == ShapeKind::Picture
            && let Some(ShapeNode::Picture(picture)) = source_nodes.get(&shape.source_id)
            && let Some(file) = &picture.media
        {
            shape.media = Some(source_media(
                file,
                playbacks.get(&shape.source_id).copied(),
                package,
            ));
        }
        pending.extend(shape.children.iter_mut());
    }
}

/// Gives a live slide's pictures their media: what an edit added or set, else their source's.
pub(crate) fn attach_media<T: ReadTxn>(
    shapes: &mut [ShapeSnapshot],
    map: &MapRef,
    txn: &T,
    source_nodes: &HashMap<u32, &ShapeNode>,
    package: &PptxPackage,
    part_path: Option<&str>,
) {
    let playbacks = playbacks(package, part_path);
    let mut pending: Vec<&mut ShapeSnapshot> = shapes.iter_mut().collect();
    while let Some(shape) = pending.pop() {
        if shape.kind == ShapeKind::Picture
            && let Some(entry) = crate::deck::live_entry(map, txn, &shape.id)
        {
            let added = map_string(&entry, txn, KIND).map(|kind| MediaSnapshot {
                kind: if kind == "audio" {
                    MediaFileKind::Audio
                } else {
                    MediaFileKind::Video
                },
                content_type: map_string(&entry, txn, CONTENT_TYPE),
                asset: map_string(&entry, txn, KEY).map(|key| format!("{LIVE_MEDIA_PREFIX}{key}")),
                link: None,
                options: MediaOptions::default(),
                duration_ms: map_number(&entry, txn, DURATION),
                edited: true,
            });
            let source = match source_nodes.get(&shape.source_id) {
                Some(ShapeNode::Picture(picture)) if shape.source_id != 0 => {
                    picture.media.as_ref().map(|file| {
                        source_media(file, playbacks.get(&shape.source_id).copied(), package)
                    })
                }
                _ => None,
            };
            if let Some(mut media) = added.or(source) {
                media.edited |= overrides(&entry, txn, &mut media.options);
                shape.media = Some(media);
            }
        }
        pending.extend(shape.children.iter_mut());
    }
}

fn write_options(txn: &mut yrs::TransactionMut<'_>, shape: &MapRef, patch: &MediaOptionsPatch) {
    if let Some(play) = patch.play {
        shape.insert(
            txn,
            PLAY,
            match play {
                MediaPlay::Auto => "auto",
                MediaPlay::OnClick => "onClick",
            },
        );
    }
    for (key, value) in [
        (LOOP, patch.loops),
        (HIDE, patch.hide_when_stopped),
        (MUTED, patch.muted),
    ] {
        if let Some(value) = value {
            shape.insert(txn, key, value);
        }
    }
    for (key, value) in [
        (VOLUME, patch.volume),
        (TRIM_START, patch.trim_start_ms),
        (TRIM_END, patch.trim_end_ms),
    ] {
        if let Some(value) = value {
            shape.insert(txn, key, value);
        }
    }
}

impl DeckSession {
    /// Inserts a video or audio file on top of the slide as a picture that plays it, with
    /// `draft.poster` or a neutral poster frame, as one change.
    pub fn add_media(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &MediaDraft,
    ) -> EditResult<MediaReceipt> {
        let kind = validate_media(&draft.content_type, &draft.media_bytes)?;
        if let Some(name) = &draft.name {
            crate::model::validate_xml_text(name)?;
        }
        if let Some(rect) = draft.rect {
            crate::deck::validate_rect(rect)?;
        }
        if let Some(options) = &draft.options {
            options.validate()?;
        }
        if let Some(duration) = draft.duration_ms
            && !(duration.is_finite() && duration >= 0.0)
        {
            return Err(media_error("a duration is a number of milliseconds"));
        }
        let (poster_type, poster) = match &draft.poster {
            Some(poster) => (
                crate::picture::validate_picture(&poster.content_type, &poster.media_bytes)?,
                poster.media_bytes.clone(),
            ),
            None => ("image/png", placeholder_poster(kind)),
        };
        let rect = match draft.rect {
            Some(rect) => rect,
            None => {
                let size = self.slide_size()?;
                let (width, height) = match kind {
                    MediaFileKind::Audio => (AUDIO_ICON_EMU, AUDIO_ICON_EMU),
                    MediaFileKind::Video => {
                        let (pixels_wide, pixels_high) =
                            crate::picture::image_size(&poster).unwrap_or((16, 9));
                        let width = size.width_emu as f64 * 0.6;
                        let height =
                            width * f64::from(pixels_high.max(1)) / f64::from(pixels_wide.max(1));
                        let fit = (size.height_emu as f64 * 0.8 / height).min(1.0);
                        ((width * fit) as i64, (height * fit) as i64)
                    }
                };
                ShapeRect {
                    x: (size.width_emu - width) / 2,
                    y: (size.height_emu - height) / 2,
                    width,
                    height,
                }
            }
        };
        let content_type = draft.content_type.to_ascii_lowercase();
        let key = format!("{:x}", Sha256::digest(&draft.media_bytes));
        let name = draft.name.clone().unwrap_or_else(|| {
            match kind {
                MediaFileKind::Video => "Video",
                MediaFileKind::Audio => "Audio",
            }
            .to_owned()
        });
        let (order, shapes) = {
            let txn = self.doc.transact();
            let slide = slide_ref(&txn, slide_id)?;
            (
                slide_shape_order(&slide, &txn)?,
                required_map(&txn, SHAPES)?,
            )
        };
        let shape_id = self.next_id("shape");
        let mut options = MediaOptions::default();
        self.with_undo_capture(|| {
            let mut txn = self.transact_for(context);
            let media = txn.get_or_insert_map(MEDIA);
            if !media.contains_key(&txn, &key) {
                let entry = media.insert(&mut txn, key.as_str(), MapPrelim::default());
                entry.insert(&mut txn, "contentType", content_type.as_str());
                entry.insert(
                    &mut txn,
                    "bytes",
                    Any::Buffer(Arc::from(draft.media_bytes.as_slice())),
                );
            }
            let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
            shape.insert(&mut txn, "id", shape_id.as_str());
            shape.insert(&mut txn, "sourceId", 0_f64);
            shape.insert(&mut txn, "kind", "picture");
            shape.insert(&mut txn, "aspectRatioLocked", true);
            shape.insert(&mut txn, "name", name.as_str());
            shape.insert(&mut txn, "x", rect.x as f64);
            shape.insert(&mut txn, "y", rect.y as f64);
            shape.insert(&mut txn, "width", rect.width as f64);
            shape.insert(&mut txn, "height", rect.height as f64);
            shape.insert(&mut txn, "rotationDeg", 0_f64);
            shape.insert(&mut txn, "flipH", false);
            shape.insert(&mut txn, "flipV", false);
            shape.insert(&mut txn, "geometry", "rect");
            shape.insert(
                &mut txn,
                "pendingMediaBase64",
                base64::engine::general_purpose::STANDARD.encode(&poster),
            );
            shape.insert(&mut txn, "pendingMediaContentType", poster_type);
            shape.insert(&mut txn, "textStories", crate::deck::string_array(&[]));
            shape.insert(&mut txn, "children", crate::deck::string_array(&[]));
            shape.insert(
                &mut txn,
                KIND,
                match kind {
                    MediaFileKind::Video => "video",
                    MediaFileKind::Audio => "audio",
                },
            );
            shape.insert(&mut txn, KEY, key.as_str());
            shape.insert(&mut txn, CONTENT_TYPE, content_type.as_str());
            if let Some(duration) = draft.duration_ms {
                shape.insert(&mut txn, DURATION, duration);
            }
            if let Some(patch) = &draft.options {
                write_options(&mut txn, &shape, patch);
            }
            overrides(&shape, &txn, &mut options);
            order.push_back(&mut txn, shape_id.as_str());
            Ok(())
        })?;
        Ok(MediaReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            options,
        })
    }

    /// The media a shape plays, as a snapshot reads it.
    pub fn shape_media(&self, slide_id: &str, shape_id: &str) -> EditResult<MediaSnapshot> {
        let snapshot = self.snapshot()?;
        let slide = snapshot
            .slides
            .iter()
            .find(|slide| slide.id == slide_id)
            .ok_or_else(|| EditError::SlideNotFound(slide_id.to_owned()))?;
        let mut pending: Vec<&ShapeSnapshot> = slide.shapes.iter().collect();
        while let Some(shape) = pending.pop() {
            if shape.id == shape_id {
                return shape
                    .media
                    .clone()
                    .ok_or_else(|| media_error(format!("shape {shape_id} plays no media")));
            }
            pending.extend(shape.children.iter());
        }
        Err(EditError::ShapeNotFound(shape_id.to_owned()))
    }

    /// Changes how the slideshow plays a media shape, as one change.
    pub fn set_media_options(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        patch: &MediaOptionsPatch,
    ) -> EditResult<MediaReceipt> {
        patch.validate()?;
        let before = self.shape_media(slide_id, shape_id)?;
        self.with_undo_capture(|| {
            let mut txn = self.transact_for(context);
            require_slide_shape(&txn, slide_id, shape_id)?;
            let shape = shape_ref(&txn, shape_id)?;
            write_options(&mut txn, &shape, patch);
            Ok(())
        })?;
        let mut options = before.options;
        let txn = self.doc.transact();
        if let Ok(shape) = shape_ref(&txn, shape_id) {
            overrides(&shape, &txn, &mut options);
        }
        Ok(MediaReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            options,
        })
    }

    /// The bytes and type of a media shape's `asset`: a part of the file, or media an edit added.
    pub fn media_file(&self, asset: &str) -> EditResult<(String, Vec<u8>)> {
        if let Some(key) = asset.strip_prefix(LIVE_MEDIA_PREFIX) {
            let txn = self.doc.transact();
            let entry = txn
                .get_map(MEDIA)
                .and_then(|media| media.get(&txn, key))
                .and_then(|value| value.cast::<MapRef>().ok())
                .ok_or_else(|| media_error(format!("no media is {asset:?}")))?;
            let content_type = map_string(&entry, &txn, "contentType").unwrap_or_default();
            let bytes = match entry.get(&txn, "bytes") {
                Some(Out::Any(Any::Buffer(bytes))) => bytes.to_vec(),
                _ => map_string(&entry, &txn, "base64")
                    .and_then(|encoded| {
                        base64::engine::general_purpose::STANDARD
                            .decode(encoded)
                            .ok()
                    })
                    .ok_or_else(|| media_error(format!("media {asset:?} holds no bytes")))?,
            };
            return Ok((content_type, bytes));
        }
        self.package
            .media
            .iter()
            .find(|media| media.part_path == asset && !media.bytes.is_empty())
            .map(|media| (media.content_type.clone(), media.bytes.clone()))
            .ok_or_else(|| {
                media_error(format!(
                    "media {asset:?} is not in this session; open it with the file to play it"
                ))
            })
    }
}

/// Whether a part holds video or audio, which drawing never reads.
pub(crate) fn is_media_part(content_type: &str, part_path: &str) -> bool {
    content_type.starts_with("video/")
        || content_type.starts_with("audio/")
        || [
            ".mp4", ".m4v", ".mov", ".webm", ".wmv", ".avi", ".mpg", ".mpeg", ".mp3", ".m4a",
            ".wav", ".wma", ".ogg", ".aac", ".mid", ".midi",
        ]
        .iter()
        .any(|extension| part_path.to_ascii_lowercase().ends_with(extension))
}

/// The package as the live doc stores it: video and audio bytes stay in the file.
pub(crate) fn stored_package_json(package: &PptxPackage) -> serde_json::Result<Vec<u8>> {
    if !package.media.iter().any(|media| {
        is_media_part(&media.content_type, &media.part_path) && !media.bytes.is_empty()
    }) {
        return serde_json::to_vec(package);
    }
    let mut stored = package.clone();
    for media in &mut stored.media {
        if is_media_part(&media.content_type, &media.part_path) {
            media.bytes = Vec::new();
        }
    }
    serde_json::to_vec(&stored)
}

pub(crate) fn live_media_keys(shapes: &[ShapeSnapshot], found: &mut Vec<String>) {
    for shape in shapes {
        if let Some(asset) = shape
            .media
            .as_ref()
            .and_then(|media| media.asset.as_deref())
            .filter(|asset| asset.starts_with(LIVE_MEDIA_PREFIX))
        {
            found.push(asset.to_owned());
        }
        live_media_keys(&shape.children, found);
    }
}
