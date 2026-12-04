#[path = "common/picture_deck.rs"]
mod picture_deck;

use base64::Engine as _;
use picture_deck::{PICTURE_RECT, deck, part, png, quadrants, slide_xml};
use pptx_edit::{
    AltTextDraft, DeckSession, EditCtx, EditRequest, PictureCropFractions, PictureMedia, ShapeRect,
    ShapeSnapshot, outcome_json,
};
use pptx_parse::{PictureCrop, ShapeNode};
use serde_json::{Value, json};

fn photo(session: &DeckSession) -> ShapeSnapshot {
    session.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| shape.name == "Photo")
        .unwrap()
        .clone()
}

fn ids(session: &DeckSession) -> (String, String) {
    let snapshot = session.snapshot().unwrap();
    let shape = photo(session);
    (snapshot.slides[0].id.clone(), shape.id)
}

fn rect(shape: &ShapeSnapshot) -> ShapeRect {
    ShapeRect {
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
    }
}

fn source_picture(session: &DeckSession) -> pptx_parse::Picture {
    session.package().slides[0]
        .shapes
        .iter()
        .find_map(|node| match node {
            ShapeNode::Picture(picture) if picture.base.name == "Photo" => Some(picture.clone()),
            _ => None,
        })
        .unwrap()
}

fn batch(session: &DeckSession, steps: Value) -> Value {
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": session.version(),
        "source": "agent",
        "steps": steps,
    }))
    .unwrap();
    serde_json::from_str(&outcome_json(&session.apply_edits(&request).unwrap()).unwrap()).unwrap()
}

#[test]
fn cropping_keeps_the_image_in_place_and_saves_its_source_rectangle() {
    let session = DeckSession::open(&deck(), 9_201).unwrap();
    let (slide, shape) = ids(&session);
    let context = EditCtx::local("test");
    let crop = PictureCropFractions {
        left: 0.25,
        top: 0.0,
        right: 0.25,
        bottom: 0.5,
    };
    let receipt = session
        .set_picture_crop(&context, &slide, &shape, &crop)
        .unwrap();
    let cropped = ShapeRect {
        x: 2_000_000,
        y: 1_000_000,
        width: 2_000_000,
        height: 1_000_000,
    };
    assert_eq!(receipt.rect, cropped);
    assert_eq!(receipt.crop, crop);
    let edited = photo(&session);
    assert_eq!(rect(&edited), cropped);
    assert_eq!(
        edited.crop,
        Some(PictureCrop {
            left: 25_000,
            top: 0,
            right: 25_000,
            bottom: 50_000,
        })
    );

    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(
        xml.contains(r#"<a:srcRect b="50000" l="25000" r="25000"/>"#),
        "{xml}"
    );
    let reopened = DeckSession::open(&saved, 9_202).unwrap();
    assert_eq!(rect(&photo(&reopened)), cropped);
    assert_eq!(source_picture(&reopened).crop, edited.crop.clone().unwrap());

    let reset = reopened
        .reset_picture(&context, &slide, &shape, false)
        .unwrap();
    assert_eq!(reset.rect, PICTURE_RECT);
    assert_eq!(reset.crop, PictureCropFractions::default());
    let saved = reopened.save().unwrap();
    assert!(!slide_xml(&saved).contains("l=\"25000\""));
    let whole = DeckSession::open(&saved, 9_203).unwrap();
    assert_eq!(rect(&photo(&whole)), PICTURE_RECT);
    assert!(source_picture(&whole).crop.is_whole());

    assert!(session.undo());
    assert_eq!(rect(&photo(&session)), PICTURE_RECT);
    assert_eq!(photo(&session).crop, None);
}

#[test]
fn recropping_a_cropped_picture_measures_from_its_whole_image() {
    let session = DeckSession::open(&deck(), 9_204).unwrap();
    let (slide, shape) = ids(&session);
    let context = EditCtx::local("test");
    let half = PictureCropFractions {
        left: 0.5,
        ..Default::default()
    };
    session
        .set_picture_crop(&context, &slide, &shape, &half)
        .unwrap();
    let quarter = PictureCropFractions {
        left: 0.25,
        right: 0.25,
        ..Default::default()
    };
    let receipt = session
        .set_picture_crop(&context, &slide, &shape, &quarter)
        .unwrap();
    assert_eq!(
        receipt.rect,
        ShapeRect {
            x: 2_000_000,
            y: 1_000_000,
            width: 2_000_000,
            height: 2_000_000,
        }
    );
    for refused in [
        PictureCropFractions {
            left: 0.6,
            right: 0.6,
            ..Default::default()
        },
        PictureCropFractions {
            top: -0.1,
            ..Default::default()
        },
        PictureCropFractions {
            bottom: f64::NAN,
            ..Default::default()
        },
    ] {
        let before = session.snapshot().unwrap();
        assert!(
            session
                .set_picture_crop(&context, &slide, &shape, &refused)
                .is_err()
        );
        assert_eq!(session.snapshot().unwrap(), before);
    }
}

#[test]
fn replacing_a_picture_keeps_its_frame_and_fills_it() {
    let session = DeckSession::open(&deck(), 9_205).unwrap();
    let (slide, shape) = ids(&session);
    let context = EditCtx::local("test");
    let square = png(100, 100, |_, _| [10, 120, 200]);
    let receipt = session
        .replace_picture(
            &context,
            &slide,
            &shape,
            &PictureMedia {
                content_type: "image/png".into(),
                media_bytes: square.clone(),
            },
        )
        .unwrap();
    assert_eq!(receipt.rect, PICTURE_RECT);
    assert_eq!(
        receipt.crop,
        PictureCropFractions {
            top: 0.25,
            bottom: 0.25,
            ..Default::default()
        }
    );
    let edited = photo(&session);
    assert_eq!(rect(&edited), PICTURE_RECT);
    assert!(edited.pending_media.is_some());

    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(xml.contains(r#"<a:srcRect b="25000" t="25000"/>"#), "{xml}");
    let reopened = DeckSession::open(&saved, 9_206).unwrap();
    let picture = source_picture(&reopened);
    let media = picture.media_part_path.clone().unwrap();
    assert_eq!(part(&saved, &media), square);
    assert_eq!(rect(&photo(&reopened)), PICTURE_RECT);

    let natural = reopened
        .reset_picture(&context, &slide, &shape, true)
        .unwrap();
    assert_eq!(natural.crop, PictureCropFractions::default());
    assert_eq!(
        natural.rect,
        ShapeRect {
            x: 3_000_000 - 476_250,
            y: 2_000_000 - 476_250,
            width: 952_500,
            height: 952_500,
        }
    );
    for refused in [
        PictureMedia {
            content_type: "image/png".into(),
            media_bytes: Vec::new(),
        },
        PictureMedia {
            content_type: "text/plain".into(),
            media_bytes: b"not an image".to_vec(),
        },
    ] {
        assert!(
            reopened
                .replace_picture(&context, &slide, &shape, &refused)
                .is_err()
        );
    }
}

#[test]
fn alternative_text_is_set_cleared_and_saved() {
    let session = DeckSession::open(&deck(), 9_207).unwrap();
    let (slide, shape) = ids(&session);
    let context = EditCtx::local("test");
    let receipt = session
        .set_shape_alt_text(
            &context,
            &slide,
            &shape,
            &AltTextDraft {
                title: Some("Quadrants".into()),
                description: Some("Four colored squares".into()),
                decorative: Some(true),
            },
        )
        .unwrap();
    assert_eq!(receipt.title.as_deref(), Some("Quadrants"));
    assert!(receipt.decorative);
    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(
        xml.contains(r#"title="Quadrants""#) && xml.contains(r#"descr="Four colored squares""#),
        "{xml}"
    );
    assert!(
        xml.contains("decorative") && xml.contains(r#"val="1""#),
        "{xml}"
    );
    let reopened = DeckSession::open(&saved, 9_208).unwrap();
    let read = photo(&reopened);
    assert_eq!(
        (
            read.title.as_deref(),
            read.description.as_deref(),
            read.decorative
        ),
        (Some("Quadrants"), Some("Four colored squares"), true)
    );

    reopened
        .set_shape_alt_text(
            &context,
            &slide,
            &shape,
            &AltTextDraft {
                title: Some(String::new()),
                description: None,
                decorative: Some(false),
            },
        )
        .unwrap();
    let saved = reopened.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(
        !xml.contains("title=") && !xml.contains("decorative"),
        "{xml}"
    );
    assert!(xml.contains(r#"descr="Four colored squares""#));
    assert!(
        session
            .set_shape_alt_text(
                &context,
                &slide,
                &shape,
                &AltTextDraft {
                    title: Some("bad\u{1}".into()),
                    ..Default::default()
                },
            )
            .is_err()
    );
}

#[test]
fn picture_steps_apply_as_one_batch_and_refuse_what_is_not_a_picture() {
    let session = DeckSession::open(&deck(), 9_209).unwrap();
    let (slide, shape) = ids(&session);
    let before = session.snapshot().unwrap();
    let image = base64::engine::general_purpose::STANDARD.encode(quadrants(200, 200));
    let outcome = batch(
        &session,
        json!([
            {"op": "replacePicture", "target": {"slideId": slide, "shapeId": shape}, "picture": {"contentType": "image/png", "mediaBase64": image}},
            {"op": "setAltText", "target": {"slideId": slide, "shapeId": shape}, "description": "A new photo"},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let edited = photo(&session);
    assert_eq!(edited.description.as_deref(), Some("A new photo"));
    assert_eq!(rect(&edited), PICTURE_RECT);
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before, "one undo step");

    let outcome = batch(
        &session,
        json!([{"op": "cropPicture", "target": {"slideId": slide, "shapeId": shape}, "crop": {"left": 0.5, "top": 0, "right": 0, "bottom": 0}}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert_eq!(photo(&session).width, 2_000_000);
    let outcome = batch(
        &session,
        json!([{"op": "resetPicture", "target": {"slideId": slide, "shapeId": shape}}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert_eq!(rect(&photo(&session)), PICTURE_RECT);

    let text = session.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| shape.name != "Photo")
        .unwrap()
        .id
        .clone();
    let before = session.snapshot().unwrap();
    for steps in [
        json!([{"op": "cropPicture", "target": {"slideId": slide, "shapeId": text}, "crop": {"left": 0.1, "top": 0, "right": 0, "bottom": 0}}]),
        json!([{"op": "cropPicture", "target": {"slideId": slide, "shapeId": shape}, "crop": {"left": 0.7, "top": 0, "right": 0.7, "bottom": 0}}]),
        json!([{"op": "replacePicture", "target": {"slideId": slide, "shapeId": shape}, "picture": {"contentType": "image/bmpx", "mediaBase64": "AAAA"}}]),
    ] {
        let outcome = batch(&session, steps.clone());
        assert_eq!(outcome["ok"], false, "{steps}");
    }
    assert!(
        serde_json::from_value::<EditRequest>(json!({
            "expectVersion": session.version(),
            "steps": [{"op": "cropPicture", "target": {"slideId": slide, "shapeId": shape}, "crop": {"left": 0.1, "top": 0, "right": 0, "bottom": 0, "skew": 1}}],
        }))
        .is_err()
    );
    assert_eq!(session.snapshot().unwrap(), before);
}

#[test]
fn concurrent_crop_and_replace_converge_on_every_replica() {
    let bytes = deck();
    let first = DeckSession::open(&bytes, 9_210).unwrap();
    let second = DeckSession::open(&bytes, 9_211).unwrap();
    let (slide, shape) = ids(&first);
    let context = EditCtx::local("test");
    first
        .set_picture_crop(
            &context,
            &slide,
            &shape,
            &PictureCropFractions {
                right: 0.5,
                ..Default::default()
            },
        )
        .unwrap();
    second
        .set_shape_alt_text(
            &context,
            &slide,
            &shape,
            &AltTextDraft {
                title: Some("Peer".into()),
                ..Default::default()
            },
        )
        .unwrap();
    let a = first.encode_state_as_update_v1();
    let b = second.encode_state_as_update_v1();
    first.apply_update_v1(&b).unwrap();
    second.apply_update_v1(&a).unwrap();
    assert_eq!(first.snapshot().unwrap(), second.snapshot().unwrap());
    let merged = photo(&first);
    assert_eq!(merged.title.as_deref(), Some("Peer"));
    assert_eq!(merged.width, 2_000_000);
    assert_eq!(first.save().unwrap(), second.save().unwrap());
}

/// A JPEG header with a baseline frame of `width` by `height`, enough to read its size.
fn jpeg(width: u16, height: u16) -> Vec<u8> {
    let mut bytes = vec![
        0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x04, 0x00, 0x00, 0xFF, 0xC0, 0x00, 0x11, 0x08,
    ];
    bytes.extend(height.to_be_bytes());
    bytes.extend(width.to_be_bytes());
    bytes.extend([
        0x03, 0x01, 0x22, 0x00, 0x02, 0x11, 0x01, 0x03, 0x11, 0x01, 0xFF, 0xD9,
    ]);
    bytes
}

/// A PNG whose header claims `width` by `height` pixels.
fn png_header(width: u32, height: u32) -> Vec<u8> {
    let mut bytes = png(1, 1, |_, _| [0, 0, 0]);
    bytes[16..20].copy_from_slice(&width.to_be_bytes());
    bytes[20..24].copy_from_slice(&height.to_be_bytes());
    bytes
}

fn media_parts(bytes: &[u8]) -> Vec<String> {
    ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .map(|(name, _)| name)
        .filter(|name| name.starts_with("ppt/media/"))
        .collect()
}

fn image_relationships(bytes: &[u8], slide: &str) -> Vec<String> {
    let rels = String::from_utf8(part(
        bytes,
        &slide
            .replace("slides/", "slides/_rels/")
            .replace(".xml", ".xml.rels"),
    ))
    .unwrap();
    rels.split("<Relationship ")
        .skip(1)
        .filter(|relationship| relationship.contains("relationships/image\""))
        .map(|relationship| relationship.to_owned())
        .collect()
}

#[test]
fn svg_images_are_refused_with_a_reason() {
    let session = DeckSession::open(&deck(), 9_260).unwrap();
    let (slide, shape) = ids(&session);
    let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>"#.to_vec();
    let media = PictureMedia {
        content_type: "image/svg+xml".into(),
        media_bytes: svg.clone(),
    };
    let error = session
        .replace_picture(&EditCtx::local("test"), &slide, &shape, &media)
        .unwrap_err()
        .to_string();
    assert!(error.contains("SVG"), "{error}");
    let draft = pptx_edit::PictureDraft {
        name: "Vector".into(),
        rect: PICTURE_RECT,
        content_type: "image/svg+xml".into(),
        media_bytes: svg.clone(),
    };
    assert!(
        session
            .add_picture(&EditCtx::local("test"), &slide, &draft)
            .is_err()
    );
    let outcome = batch(
        &session,
        json!([{"op": "replacePicture", "target": {"slideId": slide, "shapeId": shape},
            "picture": {"contentType": "image/svg+xml",
                "mediaBase64": base64::engine::general_purpose::STANDARD.encode(&svg)}}]),
    );
    assert_eq!(outcome["failure"]["code"], "invalid-step", "{outcome}");
    assert!(
        outcome["failure"]["message"]
            .as_str()
            .unwrap()
            .contains("SVG"),
        "{outcome}"
    );
}

#[test]
fn image_data_is_measured_before_decoding_and_checked_against_its_type_and_size() {
    let too_long = "A".repeat((pptx_edit::MAX_PICTURE_BYTES / 3 + 2) * 4);
    let error = serde_json::from_value::<PictureMedia>(
        json!({"contentType": "image/png", "mediaBase64": too_long}),
    )
    .unwrap_err()
    .to_string();
    assert!(error.contains("limit"), "{error}");

    let session = DeckSession::open(&deck(), 9_261).unwrap();
    let (slide, shape) = ids(&session);
    let encode = |bytes: &[u8]| base64::engine::general_purpose::STANDARD.encode(bytes);
    for (content_type, bytes, reason) in [
        ("image/jpeg", quadrants(4, 4), "is not image/jpeg"),
        ("image/png", png_header(20_000, 10), "pixels"),
        ("image/png", png_header(8_000, 8_000), "pixels"),
        ("image/png", b"\x89PNG\r\n\x1a\n".to_vec(), "size"),
        ("text/html", quadrants(4, 4), "unsupported"),
    ] {
        let outcome = batch(
            &session,
            json!([{"op": "replacePicture", "target": {"slideId": slide, "shapeId": shape},
                "picture": {"contentType": content_type, "mediaBase64": encode(&bytes)}}]),
        );
        assert_eq!(
            outcome["failure"]["code"], "invalid-step",
            "{content_type}: {outcome}"
        );
        assert!(
            outcome["failure"]["message"]
                .as_str()
                .unwrap()
                .contains(reason),
            "{content_type}: {outcome}"
        );
    }

    let draft = pptx_edit::PictureDraft {
        name: "Shot".into(),
        rect: PICTURE_RECT,
        content_type: "image/jpg".into(),
        media_bytes: jpeg(64, 32),
    };
    session
        .add_picture(&EditCtx::local("test"), &slide, &draft)
        .unwrap();
    let saved = session.save().unwrap();
    let types = String::from_utf8(part(&saved, "[Content_Types].xml")).unwrap();
    assert!(!types.contains("image/jpg\""), "{types}");
    assert!(types.contains("image/jpeg"), "{types}");
}

#[test]
fn an_image_of_any_shape_fits_a_frame_it_replaces_into() {
    let session = DeckSession::open(&deck(), 9_262).unwrap();
    let (slide, shape) = ids(&session);
    for (width, height) in [(1_000, 1), (1, 1_000)] {
        let receipt = session
            .replace_picture(
                &EditCtx::local("test"),
                &slide,
                &shape,
                &PictureMedia {
                    content_type: "image/png".into(),
                    media_bytes: png(width, height, |_, _| [10, 20, 30]),
                },
            )
            .unwrap();
        let cut = receipt.crop.left + receipt.crop.right + receipt.crop.top + receipt.crop.bottom;
        assert!((cut - 0.99).abs() < 1e-9, "{:?}", receipt.crop);
        assert_eq!(receipt.rect, PICTURE_RECT);
    }
}

#[test]
fn a_replaced_image_leaves_the_file_unless_another_slide_or_picture_uses_it() {
    let session = DeckSession::open(&deck(), 9_263).unwrap();
    let (slide, shape) = ids(&session);
    let before = session.save().unwrap();
    assert_eq!(media_parts(&before).len(), 1);
    let replacement = PictureMedia {
        content_type: "image/png".into(),
        media_bytes: png(40, 20, |_, _| [200, 10, 10]),
    };
    session
        .replace_picture(&EditCtx::local("test"), &slide, &shape, &replacement)
        .unwrap();
    let saved = session.save().unwrap();
    assert_eq!(media_parts(&saved).len(), 1, "{:?}", media_parts(&saved));
    assert_ne!(media_parts(&saved), media_parts(&before));
    assert_eq!(image_relationships(&saved, picture_deck::SLIDE).len(), 1);
    let reopened = DeckSession::open(&saved, 9_264).unwrap();
    assert_eq!(
        reopened.media_bytes(&media_parts(&saved)[0]).unwrap(),
        replacement.media_bytes
    );

    let shared = DeckSession::open(&before, 9_265).unwrap();
    let (slide, _) = ids(&shared);
    shared
        .duplicate_slide(&EditCtx::local("test"), &slide, 1)
        .unwrap();
    let duplicated = DeckSession::open(&shared.save().unwrap(), 9_266).unwrap();
    let (slide, shape) = ids(&duplicated);
    duplicated
        .replace_picture(&EditCtx::local("test"), &slide, &shape, &replacement)
        .unwrap();
    let saved = duplicated.save().unwrap();
    assert_eq!(
        media_parts(&saved).len(),
        2,
        "the other slide keeps the first image: {:?}",
        media_parts(&saved)
    );
}
