use base64::Engine as _;
use pptx_parse::PictureCrop;
use serde::{Deserialize, Serialize};
use yrs::{Map, MapRef, ReadTxn, Transact};

use crate::deck::{
    map_string, optional_json, require_slide_shape, required_i64, shape_ref, slide_ref,
};
use crate::{DeckSession, EditCtx, EditError, EditResult, ShapeRect};

/// Largest image a picture takes.
pub const MAX_PICTURE_BYTES: usize = 8 * 1024 * 1024;
/// Base64 characters of the largest image.
pub(crate) const MAX_PICTURE_BASE64: usize = MAX_PICTURE_BYTES.div_ceil(3) * 4;
const MAX_PICTURE_SIDE: u32 = 16_384;
const MAX_PICTURE_PIXELS: u64 = 40_000_000;
const MAX_ALT_TEXT_UNITS: usize = 16_000;
const CROP_UNITS: f64 = 100_000.0;
/// The most a centred crop cuts from each edge, leaving the 1% of the image a crop keeps.
const MAX_CENTERED_CUT: f64 = 0.495;
const EMU_PER_PIXEL: f64 = 9_525.0;

/// Fractions of the image cut away at each edge.
#[derive(Clone, Copy, Debug, Default, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PictureCropFractions {
    pub left: f64,
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
}

impl PictureCropFractions {
    fn of(crop: &PictureCrop) -> Self {
        Self {
            left: f64::from(crop.left) / CROP_UNITS,
            top: f64::from(crop.top) / CROP_UNITS,
            right: f64::from(crop.right) / CROP_UNITS,
            bottom: f64::from(crop.bottom) / CROP_UNITS,
        }
    }

    fn units(self) -> PictureCrop {
        let unit = |value: f64| (value * CROP_UNITS).round() as i32;
        PictureCrop {
            left: unit(self.left),
            top: unit(self.top),
            right: unit(self.right),
            bottom: unit(self.bottom),
        }
    }

    pub(crate) fn validate(&self) -> EditResult<()> {
        let values = [self.left, self.top, self.right, self.bottom];
        if values
            .iter()
            .any(|value| !value.is_finite() || !(0.0..1.0).contains(value))
            || self.left + self.right > 0.99
            || self.top + self.bottom > 0.99
        {
            return Err(EditError::InvalidState(
                "crop edges are fractions from 0 that leave at least 1% of the image".into(),
            ));
        }
        Ok(())
    }
}

/// An image for a picture: its MIME type and bytes.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PictureMedia {
    pub content_type: String,
    #[serde(rename = "mediaBase64", with = "crate::model::picture_media_base64")]
    pub media_bytes: Vec<u8>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PictureReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub crop: PictureCropFractions,
    pub rect: ShapeRect,
}

/// Alternative text; an absent field stays and an empty string clears it.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct AltTextDraft {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub title: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub description: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub decorative: Option<bool>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AltTextReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub title: Option<String>,
    pub description: Option<String>,
    pub decorative: bool,
}

/// Refuses image data longer than a picture takes, before it is decoded.
pub(crate) fn check_encoded_picture(encoded: &str) -> EditResult<()> {
    if encoded.len() > MAX_PICTURE_BASE64 {
        return Err(EditError::InvalidState(format!(
            "image data exceeds the {MAX_PICTURE_BYTES}-byte limit"
        )));
    }
    Ok(())
}

/// The MIME type a picture's bytes are, read from their first bytes.
fn sniffed_type(bytes: &[u8]) -> Option<&'static str> {
    if bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
        Some("image/png")
    } else if bytes.starts_with(&[0xFF, 0xD8, 0xFF]) {
        Some("image/jpeg")
    } else if bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a") {
        Some("image/gif")
    } else if bytes.starts_with(b"BM") {
        Some("image/bmp")
    } else if bytes.starts_with(b"II*\0") || bytes.starts_with(b"MM\0*") {
        Some("image/tiff")
    } else if bytes.starts_with(b"RIFF") && bytes.get(8..12) == Some(b"WEBP") {
        Some("image/webp")
    } else {
        None
    }
}

/// Checks an image a picture is given and returns its MIME type as the file stores it: PNG,
/// JPEG, GIF, BMP, TIFF or WebP whose bytes are that type, at most 8 MiB, 16,384 pixels a side
/// and 40 megapixels. SVG is refused: PowerPoint needs a PNG beside it, which the engine cannot
/// draw, and its markup would go into the file unchecked.
pub(crate) fn validate_picture(content_type: &str, bytes: &[u8]) -> EditResult<&'static str> {
    let refuse = |message: String| Err(EditError::InvalidState(message));
    if bytes.is_empty() {
        return refuse("a picture needs image data".into());
    }
    if bytes.len() > MAX_PICTURE_BYTES {
        return refuse(format!(
            "image is {} bytes, exceeds the {MAX_PICTURE_BYTES}-byte limit",
            bytes.len()
        ));
    }
    let declared = match content_type.to_ascii_lowercase().as_str() {
        "image/svg+xml" => {
            return refuse("SVG images are not supported; give a PNG or JPEG instead".into());
        }
        "image/jpg" | "image/jpeg" => "image/jpeg",
        "image/png" => "image/png",
        "image/gif" => "image/gif",
        "image/bmp" => "image/bmp",
        "image/tiff" => "image/tiff",
        "image/webp" => "image/webp",
        other => return refuse(format!("unsupported image type {other:?}")),
    };
    if sniffed_type(bytes) != Some(declared) {
        return refuse(format!("the image data is not {declared}"));
    }
    let Some((width, height)) = image_size(bytes) else {
        return refuse("the image's size cannot be read".into());
    };
    if width > MAX_PICTURE_SIDE
        || height > MAX_PICTURE_SIDE
        || u64::from(width) * u64::from(height) > MAX_PICTURE_PIXELS
    {
        return refuse(format!(
            "the image is {width} by {height} pixels; pictures take at most {MAX_PICTURE_SIDE} \
             a side and {MAX_PICTURE_PIXELS} pixels"
        ));
    }
    Ok(declared)
}

/// Pixel width and height of a PNG, JPEG, GIF, BMP, TIFF or WebP image.
pub(crate) fn image_size(bytes: &[u8]) -> Option<(u32, u32)> {
    let be32 = |at: usize| -> Option<u32> {
        Some(u32::from_be_bytes(bytes.get(at..at + 4)?.try_into().ok()?))
    };
    let le16 = |at: usize| -> Option<u32> {
        Some(u32::from(u16::from_le_bytes(
            bytes.get(at..at + 2)?.try_into().ok()?,
        )))
    };
    let size = if bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
        (be32(16)?, be32(20)?)
    } else if bytes.starts_with(b"GIF8") {
        (le16(6)?, le16(8)?)
    } else if bytes.starts_with(b"BM") {
        let width = i32::from_le_bytes(bytes.get(18..22)?.try_into().ok()?);
        let height = i32::from_le_bytes(bytes.get(22..26)?.try_into().ok()?);
        (width.unsigned_abs(), height.unsigned_abs())
    } else if bytes.starts_with(&[0xFF, 0xD8]) {
        jpeg_size(bytes)?
    } else if bytes.starts_with(b"RIFF") && bytes.get(8..12) == Some(b"WEBP") {
        webp_size(bytes)?
    } else if bytes.starts_with(b"II*\0") || bytes.starts_with(b"MM\0*") {
        tiff_size(bytes)?
    } else {
        return None;
    };
    (size.0 > 0 && size.1 > 0).then_some(size)
}

fn jpeg_size(bytes: &[u8]) -> Option<(u32, u32)> {
    let mut at = 2;
    while at + 9 < bytes.len() {
        if bytes[at] != 0xFF {
            at += 1;
            continue;
        }
        let marker = bytes[at + 1];
        if marker == 0xFF {
            at += 1;
            continue;
        }
        let length = usize::from(u16::from_be_bytes([bytes[at + 2], bytes[at + 3]]));
        if matches!(marker, 0xC0..=0xCF) && !matches!(marker, 0xC4 | 0xC8 | 0xCC) {
            let height = u16::from_be_bytes([bytes[at + 5], bytes[at + 6]]);
            let width = u16::from_be_bytes([bytes[at + 7], bytes[at + 8]]);
            return Some((u32::from(width), u32::from(height)));
        }
        at += 2 + length;
    }
    None
}

/// The first image's width and length tags of a TIFF.
fn tiff_size(bytes: &[u8]) -> Option<(u32, u32)> {
    let little = bytes.starts_with(b"II");
    let u16_at = |at: usize| -> Option<u32> {
        let pair: [u8; 2] = bytes.get(at..at + 2)?.try_into().ok()?;
        Some(u32::from(if little {
            u16::from_le_bytes(pair)
        } else {
            u16::from_be_bytes(pair)
        }))
    };
    let u32_at = |at: usize| -> Option<u32> {
        let quad: [u8; 4] = bytes.get(at..at + 4)?.try_into().ok()?;
        Some(if little {
            u32::from_le_bytes(quad)
        } else {
            u32::from_be_bytes(quad)
        })
    };
    let directory = usize::try_from(u32_at(4)?).ok()?;
    let entries = usize::try_from(u16_at(directory)?).ok()?;
    let (mut width, mut height) = (None, None);
    for index in 0..entries.min(512) {
        let entry = directory + 2 + index * 12;
        let value = match u16_at(entry + 2)? {
            3 => u16_at(entry + 8)?,
            4 => u32_at(entry + 8)?,
            _ => continue,
        };
        match u16_at(entry)? {
            256 => width = Some(value),
            257 => height = Some(value),
            _ => {}
        }
    }
    Some((width?, height?))
}

fn webp_size(bytes: &[u8]) -> Option<(u32, u32)> {
    let le24 = |at: usize| -> Option<u32> {
        let slice = bytes.get(at..at + 3)?;
        Some(u32::from(slice[0]) | u32::from(slice[1]) << 8 | u32::from(slice[2]) << 16)
    };
    match bytes.get(12..16)? {
        b"VP8X" => Some((le24(24)? + 1, le24(27)? + 1)),
        b"VP8L" => {
            let bits = u32::from_le_bytes(bytes.get(21..25)?.try_into().ok()?);
            Some(((bits & 0x3FFF) + 1, ((bits >> 14) & 0x3FFF) + 1))
        }
        b"VP8 " => {
            let width = u16::from_le_bytes(bytes.get(26..28)?.try_into().ok()?) & 0x3FFF;
            let height = u16::from_le_bytes(bytes.get(28..30)?.try_into().ok()?) & 0x3FFF;
            Some((u32::from(width), u32::from(height)))
        }
        _ => None,
    }
}

/// A picture's frame and how it turns, flips and crops its image.
struct Frame {
    rect: ShapeRect,
    rotation_deg: f64,
    flip_h: bool,
    flip_v: bool,
    crop: PictureCropFractions,
}

impl Frame {
    /// The frame that shows `crop` of the same image at the same scale and place.
    fn recropped(&self, crop: PictureCropFractions) -> ShapeRect {
        let old = self.crop;
        let full_width = self.rect.width as f64 / (1.0 - old.left - old.right).max(0.01);
        let full_height = self.rect.height as f64 / (1.0 - old.top - old.bottom).max(0.01);
        let width = full_width * (1.0 - crop.left - crop.right);
        let height = full_height * (1.0 - crop.top - crop.bottom);
        let old_center = (
            full_width * (old.left + (1.0 - old.left - old.right) / 2.0),
            full_height * (old.top + (1.0 - old.top - old.bottom) / 2.0),
        );
        let new_center = (
            full_width * (crop.left + (1.0 - crop.left - crop.right) / 2.0),
            full_height * (crop.top + (1.0 - crop.top - crop.bottom) / 2.0),
        );
        self.moved(
            width,
            height,
            new_center.0 - old_center.0,
            new_center.1 - old_center.1,
        )
    }

    /// A `width` by `height` frame whose center moves by `dx`, `dy` along the image's own axes.
    fn moved(&self, width: f64, height: f64, dx: f64, dy: f64) -> ShapeRect {
        let dx = if self.flip_h { -dx } else { dx };
        let dy = if self.flip_v { -dy } else { dy };
        let (sin, cos) = self.rotation_deg.to_radians().sin_cos();
        let center_x = self.rect.x as f64 + self.rect.width as f64 / 2.0 + dx * cos - dy * sin;
        let center_y = self.rect.y as f64 + self.rect.height as f64 / 2.0 + dx * sin + dy * cos;
        let width = width.round().max(1.0);
        let height = height.round().max(1.0);
        ShapeRect {
            x: (center_x - width / 2.0).round() as i64,
            y: (center_y - height / 2.0).round() as i64,
            width: width as i64,
            height: height as i64,
        }
    }
}

impl DeckSession {
    fn picture_frame<T: ReadTxn>(
        &self,
        txn: &T,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<(MapRef, Frame)> {
        slide_ref(txn, slide_id)?;
        require_slide_shape(txn, slide_id, shape_id)?;
        let shape = shape_ref(txn, shape_id)?;
        if map_string(&shape, txn, "kind").as_deref() != Some("picture") {
            return Err(EditError::InvalidState(format!(
                "shape {shape_id} is not a picture"
            )));
        }
        let crop = match optional_json::<PictureCrop, _>(&shape, txn, "cropJson")? {
            Some(crop) => crop,
            None => self.source_crop(txn, slide_id, &shape),
        };
        Ok((
            shape.clone(),
            Frame {
                rect: crate::deck::shape_rect(&shape, txn)?,
                rotation_deg: crate::deck::map_number(&shape, txn, "rotationDeg")
                    .unwrap_or_default(),
                flip_h: crate::deck::map_bool(&shape, txn, "flipH").unwrap_or_default(),
                flip_v: crate::deck::map_bool(&shape, txn, "flipV").unwrap_or_default(),
                crop: PictureCropFractions::of(&crop),
            },
        ))
    }

    fn source_crop<T: ReadTxn>(&self, txn: &T, slide_id: &str, shape: &MapRef) -> PictureCrop {
        fn find(nodes: &[pptx_parse::ShapeNode], id: u32) -> Option<&pptx_parse::Picture> {
            nodes.iter().find_map(|node| match node {
                pptx_parse::ShapeNode::Picture(picture) if picture.base.id == id => Some(picture),
                pptx_parse::ShapeNode::Group(group) => find(&group.children, id),
                _ => None,
            })
        }
        let source_id = required_i64(shape, txn, "sourceId").unwrap_or_default();
        let path = slide_ref(txn, slide_id)
            .ok()
            .and_then(|slide| map_string(&slide, txn, "sourcePartPath"));
        match (u32::try_from(source_id), path) {
            (Ok(id), Some(path)) if id != 0 => self
                .package()
                .slides
                .iter()
                .find(|slide| slide.part_path == path)
                .and_then(|slide| find(&slide.shapes, id))
                .map(|picture| picture.crop.clone())
                .unwrap_or_default(),
            _ => PictureCrop::default(),
        }
    }

    fn picture_bytes<T: ReadTxn>(&self, txn: &T, shape: &MapRef) -> Option<Vec<u8>> {
        if let Some(base64) = map_string(shape, txn, "pendingMediaBase64") {
            return base64::engine::general_purpose::STANDARD
                .decode(base64)
                .ok();
        }
        let path = map_string(shape, txn, "mediaPartPath")?;
        self.package().part_bytes(&path).map(<[u8]>::to_vec)
    }

    fn write_frame(
        &self,
        context: &EditCtx,
        shape: &MapRef,
        rect: ShapeRect,
        crop: PictureCropFractions,
        media: Option<&PictureMedia>,
    ) -> EditResult<()> {
        crate::deck::validate_rect(rect)?;
        let json = serde_json::to_string(&crop.units())
            .map_err(|error| EditError::Json(error.to_string()))?;
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        if let Some(media) = media {
            shape.insert(
                &mut txn,
                "pendingMediaBase64",
                base64::engine::general_purpose::STANDARD.encode(&media.media_bytes),
            );
            shape.insert(
                &mut txn,
                "pendingMediaContentType",
                media.content_type.as_str(),
            );
            shape.remove(&mut txn, "mediaPartPath");
        }
        shape.insert(&mut txn, "cropJson", json);
        shape.insert(&mut txn, "x", rect.x as f64);
        shape.insert(&mut txn, "y", rect.y as f64);
        shape.insert(&mut txn, "width", rect.width as f64);
        shape.insert(&mut txn, "height", rect.height as f64);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(())
    }

    /// Crops a picture to `crop`, keeping the image where it is: the frame moves and resizes
    /// to the part that stays.
    pub fn set_picture_crop(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        crop: &PictureCropFractions,
    ) -> EditResult<PictureReceipt> {
        crop.validate()?;
        let (shape, frame) = {
            let txn = self.doc.transact();
            self.picture_frame(&txn, slide_id, shape_id)?
        };
        let rect = frame.recropped(*crop);
        self.write_frame(context, &shape, rect, *crop, None)?;
        Ok(PictureReceipt {
            slide_id: slide_id.into(),
            shape_id: shape_id.into(),
            crop: PictureCropFractions::of(&crop.units()),
            rect,
        })
    }

    /// Shows the whole image again at the scale it has; with `size`, at its own size, fitted
    /// to the slide, around the frame's center.
    pub fn reset_picture(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        size: bool,
    ) -> EditResult<PictureReceipt> {
        let (shape, frame, bytes) = {
            let txn = self.doc.transact();
            let (shape, frame) = self.picture_frame(&txn, slide_id, shape_id)?;
            let bytes = self.picture_bytes(&txn, &shape);
            (shape, frame, bytes)
        };
        let whole = PictureCropFractions::default();
        let mut rect = frame.recropped(whole);
        if size && let Some((width, height)) = bytes.as_deref().and_then(image_size) {
            let presentation = &self.package().presentation;
            let mut width = f64::from(width) * EMU_PER_PIXEL;
            let mut height = f64::from(height) * EMU_PER_PIXEL;
            let fit = (presentation.width_emu as f64 / width)
                .min(presentation.height_emu as f64 / height)
                .min(1.0);
            if fit.is_finite() && fit > 0.0 {
                width *= fit;
                height *= fit;
            }
            let reframed = Frame {
                rect,
                crop: whole,
                ..frame
            };
            rect = reframed.moved(width, height, 0.0, 0.0);
        }
        self.write_frame(context, &shape, rect, whole, None)?;
        Ok(PictureReceipt {
            slide_id: slide_id.into(),
            shape_id: shape_id.into(),
            crop: whole,
            rect,
        })
    }

    /// Puts a new image in a picture's frame, cropped around its center to fill the frame.
    pub fn replace_picture(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        media: &PictureMedia,
    ) -> EditResult<PictureReceipt> {
        let content_type = validate_picture(&media.content_type, &media.media_bytes)?;
        let (shape, frame) = {
            let txn = self.doc.transact();
            self.picture_frame(&txn, slide_id, shape_id)?
        };
        let mut crop = PictureCropFractions::default();
        if let Some((width, height)) = image_size(&media.media_bytes) {
            let image = f64::from(width) / f64::from(height);
            let box_ratio = frame.rect.width.max(1) as f64 / frame.rect.height.max(1) as f64;
            let cut = |ratio: f64| ((1.0 - ratio) / 2.0).clamp(0.0, MAX_CENTERED_CUT);
            if image > box_ratio {
                crop.left = cut(box_ratio / image);
                crop.right = crop.left;
            } else if image < box_ratio {
                crop.top = cut(image / box_ratio);
                crop.bottom = crop.top;
            }
        }
        let crop = PictureCropFractions::of(&crop.units());
        crop.validate()?;
        let media = PictureMedia {
            content_type: content_type.to_owned(),
            media_bytes: media.media_bytes.clone(),
        };
        self.write_frame(context, &shape, frame.rect, crop, Some(&media))?;
        Ok(PictureReceipt {
            slide_id: slide_id.into(),
            shape_id: shape_id.into(),
            crop,
            rect: frame.rect,
        })
    }

    pub fn set_shape_alt_text(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        draft: &AltTextDraft,
    ) -> EditResult<AltTextReceipt> {
        for text in [&draft.title, &draft.description].into_iter().flatten() {
            crate::model::validate_xml_text(text)?;
            if text.encode_utf16().count() > MAX_ALT_TEXT_UNITS {
                return Err(EditError::InvalidText(format!(
                    "alternative text exceeds {MAX_ALT_TEXT_UNITS} characters"
                )));
            }
        }
        self.with_undo_capture(|| self.write_alt_text(context, slide_id, shape_id, draft))
    }

    fn write_alt_text(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        draft: &AltTextDraft,
    ) -> EditResult<AltTextReceipt> {
        let mut txn = self.transact_for(context);
        slide_ref(&txn, slide_id)?;
        require_slide_shape(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        for (key, value) in [("title", &draft.title), ("description", &draft.description)] {
            match value.as_deref() {
                Some("") => {
                    shape.remove(&mut txn, key);
                }
                Some(text) => {
                    shape.insert(&mut txn, key, text);
                }
                None => {}
            }
        }
        match draft.decorative {
            Some(true) => {
                shape.insert(&mut txn, "decorative", true);
            }
            Some(false) => {
                shape.remove(&mut txn, "decorative");
            }
            None => {}
        }
        shape.insert(&mut txn, "altTextEdited", true);
        Ok(AltTextReceipt {
            slide_id: slide_id.into(),
            shape_id: shape_id.into(),
            title: map_string(&shape, &txn, "title").filter(|text| !text.is_empty()),
            description: map_string(&shape, &txn, "description").filter(|text| !text.is_empty()),
            decorative: crate::deck::map_bool(&shape, &txn, "decorative").unwrap_or_default(),
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_image_sizes_from_headers() {
        let png = base64::engine::general_purpose::STANDARD
            .decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=")
            .unwrap();
        assert_eq!(image_size(&png), Some((1, 1)));
        let gif = b"GIF89a\x03\x00\x02\x00";
        assert_eq!(image_size(gif), Some((3, 2)));
        let mut jpeg = vec![0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x04, 0x00, 0x00];
        jpeg.extend([0xFF, 0xC0, 0x00, 0x11, 0x08, 0x00, 0x20, 0x00, 0x40, 0x03]);
        assert_eq!(image_size(&jpeg), Some((64, 32)));
        assert_eq!(image_size(b"<svg/>"), None);
    }

    #[test]
    fn recropping_keeps_the_image_in_place() {
        let frame = Frame {
            rect: ShapeRect {
                x: 1000,
                y: 2000,
                width: 10_000,
                height: 5_000,
            },
            rotation_deg: 0.0,
            flip_h: false,
            flip_v: false,
            crop: PictureCropFractions::default(),
        };
        let rect = frame.recropped(PictureCropFractions {
            left: 0.1,
            top: 0.2,
            right: 0.3,
            bottom: 0.0,
        });
        assert_eq!(
            rect,
            ShapeRect {
                x: 2000,
                y: 3000,
                width: 6000,
                height: 4000,
            }
        );
        let back = Frame {
            rect,
            crop: PictureCropFractions {
                left: 0.1,
                top: 0.2,
                right: 0.3,
                bottom: 0.0,
            },
            ..frame
        }
        .recropped(PictureCropFractions::default());
        assert_eq!(back, frame.rect);
    }
}
