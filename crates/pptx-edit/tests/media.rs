//! Video and audio: inserted with a poster frame, saved as PowerPoint writes media with the
//! timing that plays it, reopened with their playback options, and merged between replicas.

use std::collections::BTreeMap;

use pptx_edit::{
    DeckSession, EditCtx, EditRequest, MediaDraft, MediaFileKind, MediaOptionsPatch, MediaPlay,
    ShapeSnapshot, outcome_json,
};
use serde_json::{Value, json};

const BASE: &[u8] = include_bytes!("../../pptx-render/tests/fixtures/prstgeom.pptx");
const SLIDE: &str = "ppt/slides/slide1.xml";

fn context() -> EditCtx {
    EditCtx::local("test")
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn text(bytes: &[u8], path: &str) -> String {
    String::from_utf8(parts(bytes)[path].clone()).unwrap()
}

/// An MP4 file's first box, padded to `size` bytes.
fn mp4(size: usize) -> Vec<u8> {
    let mut bytes = b"\0\0\0\x18ftypmp42\0\0\0\0mp42isom".to_vec();
    bytes.resize(size.max(bytes.len()), 7);
    bytes
}

fn mp3() -> Vec<u8> {
    let mut bytes = b"ID3\x03\0\0\0\0\0\0".to_vec();
    bytes.extend([0xFF, 0xFB, 0x90, 0x00]);
    bytes.resize(256, 0);
    bytes
}

fn video(bytes: Vec<u8>) -> MediaDraft {
    MediaDraft {
        name: Some("Clip".into()),
        rect: None,
        content_type: "video/mp4".into(),
        media_bytes: bytes,
        poster: None,
        options: None,
        duration_ms: Some(4_000.0),
    }
}

fn slide_id(session: &DeckSession) -> String {
    session.snapshot().unwrap().slides[0].id.clone()
}

fn named(session: &DeckSession, name: &str) -> ShapeSnapshot {
    session.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| shape.name == name)
        .unwrap_or_else(|| panic!("no shape {name}"))
        .clone()
}

#[test]
fn an_inserted_video_saves_as_powerpoint_writes_media_and_reopens() {
    let session = DeckSession::open(BASE, 61_001).unwrap();
    let slide = slide_id(&session);
    let bytes = mp4(4_096);
    let receipt = session
        .add_media(&context(), &slide, &video(bytes.clone()))
        .unwrap();
    assert_eq!(receipt.options.play, MediaPlay::OnClick);
    let shape = named(&session, "Clip");
    let media = shape.media.clone().unwrap();
    assert_eq!(media.kind, MediaFileKind::Video);
    assert!(media.edited);
    assert!(media.asset.as_deref().unwrap().starts_with("live-media:"));
    assert_eq!(
        shape.pending_media.as_ref().unwrap().content_type,
        "image/png",
        "a neutral poster stands in"
    );
    assert_eq!(
        session.media_file(media.asset.as_deref().unwrap()).unwrap(),
        ("video/mp4".to_owned(), bytes.clone())
    );
    let size = session.slide_size().unwrap();
    assert_eq!(shape.x * 2 + shape.width, size.width_emu, "centered");

    let saved = session.save().unwrap();
    let slide_xml = text(&saved, SLIDE);
    assert!(slide_xml.contains("<a:videoFile r:link="), "{slide_xml}");
    assert!(
        slide_xml.contains("{DAA4B4D4-6D71-4841-9C94-3DA4B1C1F1E0}"),
        "{slide_xml}"
    );
    assert!(slide_xml.contains("<p14:media "), "{slide_xml}");
    assert!(
        slide_xml.contains(r#"action="ppaction://media""#),
        "{slide_xml}"
    );
    assert!(
        slide_xml.contains("<p:video><p:cMediaNode vol=\"100000\">"),
        "{slide_xml}"
    );
    assert!(
        slide_xml.contains(r#"nodeType="interactiveSeq""#),
        "{slide_xml}"
    );
    assert!(slide_xml.contains(r#"cmd="togglePause""#), "{slide_xml}");
    let rels = text(&saved, "ppt/slides/_rels/slide1.xml.rels");
    assert!(rels.contains("relationships/video"), "{rels}");
    assert!(rels.contains("2007/relationships/media"), "{rels}");
    assert_eq!(parts(&saved)["ppt/media/media1.mp4"], bytes);
    let types = text(&saved, "[Content_Types].xml");
    assert!(
        types.contains(r#"<Default ContentType="video/mp4" Extension="mp4"/>"#),
        "{types}"
    );
    for (path, part) in parts(BASE) {
        if !matches!(
            path.as_str(),
            SLIDE | "ppt/slides/_rels/slide1.xml.rels" | "[Content_Types].xml"
        ) {
            assert_eq!(parts(&saved).get(&path), Some(&part), "{path} is untouched");
        }
    }

    let reopened = DeckSession::open(&saved, 61_002).unwrap();
    let media = named(&reopened, "Clip").media.unwrap();
    assert_eq!(media.kind, MediaFileKind::Video);
    assert_eq!(media.asset.as_deref(), Some("ppt/media/media1.mp4"));
    assert_eq!(media.content_type.as_deref(), Some("video/mp4"));
    assert_eq!(media.options.play, MediaPlay::OnClick);
    assert!(!media.edited);
    assert_eq!(
        reopened.media_file("ppt/media/media1.mp4").unwrap().1,
        bytes
    );
    assert_eq!(
        reopened.save().unwrap(),
        saved,
        "an untouched reopen saves the same bytes"
    );
}

#[test]
fn audio_options_save_to_timing_and_trim_and_reopen() {
    let session = DeckSession::open(BASE, 61_010).unwrap();
    let slide = slide_id(&session);
    session
        .add_media(
            &context(),
            &slide,
            &MediaDraft {
                name: Some("Sound".into()),
                content_type: "audio/mpeg".into(),
                media_bytes: mp3(),
                options: Some(MediaOptionsPatch {
                    play: Some(MediaPlay::Auto),
                    loops: Some(true),
                    hide_when_stopped: Some(true),
                    volume: Some(0.5),
                    trim_start_ms: Some(1_500.0),
                    trim_end_ms: Some(250.0),
                    ..MediaOptionsPatch::default()
                }),
                ..video(Vec::new())
            },
        )
        .unwrap();
    let shape = named(&session, "Sound");
    assert_eq!(shape.width, 457_200);
    let saved = session.save().unwrap();
    let slide_xml = text(&saved, SLIDE);
    assert!(slide_xml.contains("<a:audioFile r:link="), "{slide_xml}");
    assert!(
        slide_xml.contains(r#"<p14:trim end="250" st="1500"/>"#),
        "{slide_xml}"
    );
    assert!(
        slide_xml.contains(r#"<p:cMediaNode showWhenStopped="0" vol="50000">"#),
        "{slide_xml}"
    );
    assert!(
        slide_xml.contains(r#"repeatCount="indefinite""#),
        "{slide_xml}"
    );
    assert!(slide_xml.contains(r#"cmd="playFrom(0.0)""#), "{slide_xml}");
    assert!(slide_xml.contains(r#"nodeType="mainSeq""#), "{slide_xml}");
    let reopened = DeckSession::open(&saved, 61_011).unwrap();
    let media = named(&reopened, "Sound").media.unwrap();
    assert_eq!(media.kind, MediaFileKind::Audio);
    assert_eq!(media.options.play, MediaPlay::Auto);
    assert!(media.options.loops);
    assert!(media.options.hide_when_stopped);
    assert_eq!(media.options.volume, 0.5);
    assert_eq!(media.options.trim_start_ms, 1_500.0);
    assert_eq!(media.options.trim_end_ms, 250.0);

    let shape = named(&reopened, "Sound").id;
    let slide = slide_id(&reopened);
    reopened
        .set_media_options(
            &context(),
            &slide,
            &shape,
            &MediaOptionsPatch {
                play: Some(MediaPlay::OnClick),
                loops: Some(false),
                trim_start_ms: Some(0.0),
                ..MediaOptionsPatch::default()
            },
        )
        .unwrap();
    let resaved = reopened.save().unwrap();
    let slide_xml = text(&resaved, SLIDE);
    assert!(!slide_xml.contains("playFrom"), "{slide_xml}");
    assert!(!slide_xml.contains("repeatCount"), "{slide_xml}");
    assert!(
        slide_xml.contains(r#"<p14:trim end="250"/>"#),
        "{slide_xml}"
    );
    let media = named(&DeckSession::open(&resaved, 61_012).unwrap(), "Sound")
        .media
        .unwrap();
    assert_eq!(media.options.play, MediaPlay::OnClick);
    assert!(!media.options.loops);
    assert!(media.options.hide_when_stopped);
    assert!(reopened.undo());
    assert_eq!(
        named(&reopened, "Sound").media.unwrap().options.play,
        MediaPlay::Auto
    );
}

#[test]
fn media_the_editor_cannot_add_is_refused() {
    let session = DeckSession::open(BASE, 61_020).unwrap();
    let slide = slide_id(&session);
    let refused = [
        MediaDraft {
            content_type: "video/x-msvideo".into(),
            ..video(mp4(64))
        },
        MediaDraft {
            content_type: "video/webm".into(),
            ..video(mp4(64))
        },
        video(Vec::new()),
        video(mp4(pptx_edit::MAX_MEDIA_BYTES + 1)),
        MediaDraft {
            options: Some(MediaOptionsPatch {
                volume: Some(1.5),
                ..MediaOptionsPatch::default()
            }),
            ..video(mp4(64))
        },
        MediaDraft {
            poster: Some(pptx_edit::PictureMedia {
                content_type: "image/png".into(),
                media_bytes: b"not a png".to_vec(),
            }),
            ..video(mp4(64))
        },
    ];
    for draft in refused {
        assert!(session.add_media(&context(), &slide, &draft).is_err());
    }
    assert!(!session.can_undo());
    let picture = session.snapshot().unwrap().slides[0].shapes[0].id.clone();
    assert!(
        session
            .set_media_options(&context(), &slide, &picture, &MediaOptionsPatch::default())
            .is_err()
    );
}

fn sync(left: &DeckSession, right: &DeckSession) {
    let a = left.encode_state_as_update_v1();
    let b = right.encode_state_as_update_v1();
    left.apply_update_v1(&b).unwrap();
    right.apply_update_v1(&a).unwrap();
}

#[test]
fn replicas_share_inserted_media_and_its_options() {
    let left = DeckSession::open(BASE, 61_030).unwrap();
    let right =
        DeckSession::open_from_update_with_source(&left.encode_state_as_update_v1(), BASE, 61_031)
            .unwrap();
    let slide = slide_id(&left);
    let bytes = mp4(2_048);
    let shape = left
        .add_media(&context(), &slide, &video(bytes.clone()))
        .unwrap()
        .shape_id;
    sync(&left, &right);
    let asset = named(&right, "Clip").media.unwrap().asset.unwrap();
    assert_eq!(right.media_file(&asset).unwrap().1, bytes);
    right
        .set_media_options(
            &context(),
            &slide,
            &shape,
            &MediaOptionsPatch {
                loops: Some(true),
                ..MediaOptionsPatch::default()
            },
        )
        .unwrap();
    left.set_media_options(
        &context(),
        &slide,
        &shape,
        &MediaOptionsPatch {
            volume: Some(0.25),
            ..MediaOptionsPatch::default()
        },
    )
    .unwrap();
    sync(&left, &right);
    let media = named(&left, "Clip").media.unwrap();
    assert!(media.options.loops);
    assert_eq!(media.options.volume, 0.25);
    assert_eq!(left.snapshot().unwrap(), right.snapshot().unwrap());
    assert_eq!(
        text(&left.save().unwrap(), SLIDE),
        text(&right.save().unwrap(), SLIDE)
    );
}

#[test]
fn the_stored_package_leaves_video_bytes_in_the_file() {
    let session = DeckSession::open(BASE, 61_040).unwrap();
    let slide = slide_id(&session);
    let bytes = mp4(512 * 1024);
    session
        .add_media(&context(), &slide, &video(bytes.clone()))
        .unwrap();
    let saved = session.save().unwrap();
    let reopened = DeckSession::open(&saved, 61_041).unwrap();
    let update = reopened.encode_state_as_update_v1();
    assert!(
        update.len() < bytes.len() / 2,
        "the update holds {} bytes for a {}-byte video",
        update.len(),
        bytes.len()
    );
    let bare = DeckSession::open_from_update(&update, 61_042).unwrap();
    assert!(bare.media_file("ppt/media/media1.mp4").is_err());
    let joined = DeckSession::open_from_update_with_source(&update, &saved, 61_043).unwrap();
    assert_eq!(joined.media_file("ppt/media/media1.mp4").unwrap().1, bytes);
    assert_eq!(joined.snapshot().unwrap(), reopened.snapshot().unwrap());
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
fn batch_steps_add_media_and_set_its_options() {
    let session = DeckSession::open(BASE, 61_050).unwrap();
    let slide = slide_id(&session);
    let outcome = batch(
        &session,
        json!([{"op": "addMedia", "target": {"slideId": slide}, "media": video(mp4(256))}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let shape = outcome["receipts"][0]["shapeIds"][0]
        .as_str()
        .map(str::to_owned)
        .unwrap_or_else(|| named(&session, "Clip").id);
    let outcome = batch(
        &session,
        json!([{"op": "setMediaOptions", "target": {"slideId": slide, "shapeId": shape}, "options": {"play": "auto", "loop": true}}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let media = named(&session, "Clip").media.unwrap();
    assert_eq!(media.options.play, MediaPlay::Auto);
    assert!(media.options.loops);
    let read = session
        .read_content(&pptx_edit::ReadRequest {
            slide_ids: Some(vec![slide.clone()]),
        })
        .unwrap()
        .unwrap();
    assert!(read.slides[0].shapes.iter().any(|shape| {
        shape
            .media
            .as_ref()
            .is_some_and(|media| media.kind == MediaFileKind::Video)
    }));
    let picture = session.snapshot().unwrap().slides[0].shapes[0].id.clone();
    let outcome = batch(
        &session,
        json!([{"op": "setMediaOptions", "target": {"slideId": slide, "shapeId": picture}, "options": {"loop": true}}]),
    );
    assert_eq!(outcome["failure"]["code"], "unsupported", "{outcome}");
    let outcome = batch(
        &session,
        json!([{"op": "addMedia", "target": {"slideId": slide}, "media": MediaDraft { content_type: "video/avi".into(), ..video(mp4(64)) }}]),
    );
    assert_eq!(outcome["failure"]["code"], "invalid-step", "{outcome}");
}
