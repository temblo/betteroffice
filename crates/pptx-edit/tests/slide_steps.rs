//! Batch steps that add, copy, delete, move and relayout slides and add text boxes, shapes and
//! pictures, down to a whole deck built by steps from an empty one.

use base64::Engine as _;
use pptx_edit::{DeckSession, DeckSnapshot, EditRequest, ShapeKind, ShapeSnapshot, outcome_json};
use serde_json::{Value, json};

const BASE: &[u8] = include_bytes!("../../pptx-render/tests/fixtures/prstgeom.pptx");
const TITLE: &str = "ppt/slideLayouts/slideLayout2.xml";
const CONTENT: &str = "ppt/slideLayouts/slideLayout3.xml";
const TITLE_ONLY: &str = "ppt/slideLayouts/slideLayout5.xml";

fn batch(session: &DeckSession, steps: Value) -> Value {
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": session.version(),
        "source": "agent",
        "steps": steps,
    }))
    .unwrap();
    serde_json::from_str(&outcome_json(&session.apply_edits(&request).unwrap()).unwrap()).unwrap()
}

fn applied(session: &DeckSession, steps: Value) -> Value {
    let outcome = batch(session, steps);
    assert_eq!(outcome["ok"], true, "{outcome}");
    outcome
}

fn refused(session: &DeckSession, steps: Value, code: &str) -> Value {
    let before = session.snapshot().unwrap();
    let outcome = batch(session, steps);
    assert_eq!(outcome["ok"], false, "{outcome}");
    assert_eq!(outcome["failure"]["code"], code, "{outcome}");
    assert_eq!(
        session.snapshot().unwrap(),
        before,
        "a refusal changes nothing"
    );
    outcome
}

fn empty_deck(client: u64) -> DeckSession {
    DeckSession::open(&empty_bytes(client), client + 1).unwrap()
}

/// The fixture's master and layouts with one slide that holds nothing, emptied by steps.
fn empty_bytes(client: u64) -> Vec<u8> {
    let session = DeckSession::open(BASE, client).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let ids: Vec<&str> = slide.shapes.iter().map(|shape| shape.id.as_str()).collect();
    applied(
        &session,
        json!([{"op": "removeShapes", "target": {"slideId": slide.id}, "shapeIds": ids}]),
    );
    let bytes = session.save().unwrap();
    let snapshot = DeckSession::open(&bytes, client + 2)
        .unwrap()
        .snapshot()
        .unwrap();
    assert_eq!(snapshot.slides.len(), 1);
    assert!(snapshot.slides[0].shapes.is_empty());
    bytes
}

fn slide_ids(snapshot: &DeckSnapshot) -> Vec<String> {
    snapshot
        .slides
        .iter()
        .map(|slide| slide.id.clone())
        .collect()
}

fn shape<'a>(snapshot: &'a DeckSnapshot, id: &str) -> &'a ShapeSnapshot {
    snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .find(|shape| shape.id == id)
        .unwrap()
}

fn texts(shape: &ShapeSnapshot) -> Vec<String> {
    shape
        .text_stories
        .iter()
        .map(|story| story.plain_text())
        .collect()
}

fn ids(value: &Value) -> Vec<String> {
    value
        .as_array()
        .unwrap()
        .iter()
        .map(|id| id.as_str().unwrap().to_owned())
        .collect()
}

fn png(width: u32, height: u32) -> Vec<u8> {
    let mut raw = Vec::new();
    for y in 0..height {
        raw.push(0);
        for x in 0..width {
            raw.extend([(x * 255 / width) as u8, (y * 255 / height) as u8, 160]);
        }
    }
    let mut zlib = vec![0x78, 0x01, 0x01];
    zlib.extend((raw.len() as u16).to_le_bytes());
    zlib.extend((!(raw.len() as u16)).to_le_bytes());
    zlib.extend(&raw);
    let (mut a, mut b) = (1_u32, 0_u32);
    for byte in &raw {
        a = (a + u32::from(*byte)) % 65_521;
        b = (b + a) % 65_521;
    }
    zlib.extend(((b << 16) | a).to_be_bytes());
    let crc = |bytes: &[u8]| {
        let mut crc = 0xFFFF_FFFF_u32;
        for byte in bytes {
            crc ^= u32::from(*byte);
            for _ in 0..8 {
                crc = if crc & 1 == 1 {
                    (crc >> 1) ^ 0xEDB8_8320
                } else {
                    crc >> 1
                };
            }
        }
        !crc
    };
    let mut out = b"\x89PNG\r\n\x1a\n".to_vec();
    let mut header = width.to_be_bytes().to_vec();
    header.extend(height.to_be_bytes());
    header.extend([8, 2, 0, 0, 0]);
    for (kind, data) in [
        (&b"IHDR"[..], header),
        (&b"IDAT"[..], zlib),
        (&b"IEND"[..], Vec::new()),
    ] {
        out.extend((data.len() as u32).to_be_bytes());
        let start = out.len();
        out.extend(kind);
        out.extend(&data);
        let sum = crc(&out[start..]);
        out.extend(sum.to_be_bytes());
    }
    out
}

fn picture(width: u32, height: u32) -> Value {
    json!({"contentType": "image/png",
        "mediaBase64": base64::engine::general_purpose::STANDARD.encode(png(width, height))})
}

#[test]
fn inserted_slides_land_where_asked_with_their_layouts_placeholders() {
    let session = empty_deck(9_600);
    let first = session.snapshot().unwrap().slides[0].id.clone();
    let outcome = applied(
        &session,
        json!([
            {"op": "insertSlide", "layoutPartPath": TITLE},
            {"op": "insertSlide", "after": first, "layoutPartPath": CONTENT},
            {"op": "insertSlide", "index": 0},
        ]),
    );
    let snapshot = session.snapshot().unwrap();
    let made: Vec<String> = (0..3)
        .map(|step| ids(&outcome["receipts"][step]["slideIds"])[0].clone())
        .collect();
    assert_eq!(
        slide_ids(&snapshot),
        vec![
            made[2].clone(),
            first.clone(),
            made[1].clone(),
            made[0].clone()
        ]
    );
    let title = snapshot
        .slides
        .iter()
        .find(|slide| slide.id == made[0])
        .unwrap();
    assert_eq!(title.layout_part_path.as_deref(), Some(TITLE));
    let placeholders = ids(&outcome["receipts"][0]["shapeIds"]);
    assert_eq!(placeholders.len(), 2, "title and subtitle");
    assert_eq!(
        title
            .shapes
            .iter()
            .map(|shape| shape.id.clone())
            .collect::<Vec<_>>(),
        placeholders
    );
    assert!(title.shapes.iter().all(|shape| shape.placeholder.is_some()));
    assert_eq!(
        outcome["receipts"][0]["target"]["slideId"],
        made[0].as_str()
    );
    let changed = ids(&outcome["changedSlides"]);
    assert!(
        made.iter().all(|slide| changed.contains(slide)),
        "{outcome}"
    );

    for steps in [
        json!([{"op": "insertSlide", "index": 9}]),
        json!([{"op": "insertSlide", "after": first, "index": 0}]),
        json!([{"op": "insertSlide", "layoutPartPath": "ppt/slideLayouts/missing.xml"}]),
    ] {
        refused(&session, steps, "invalid-step");
    }
    refused(
        &session,
        json!([{"op": "insertSlide", "after": "missing"}]),
        "missing-target",
    );
}

#[test]
fn slides_copy_move_and_delete_in_request_order_and_the_last_one_stays() {
    let session = empty_deck(9_602);
    let first = session.snapshot().unwrap().slides[0].id.clone();
    applied(
        &session,
        json!([
            {"op": "addTextBox", "target": {"slideId": first}, "rect": {"x": 100000, "y": 100000, "width": 3000000, "height": 600000}, "text": "Original"},
        ]),
    );
    let outcome = applied(
        &session,
        json!([
            {"op": "duplicateSlide", "target": {"slideId": first}},
            {"op": "insertSlide", "index": 0, "layoutPartPath": TITLE_ONLY},
        ]),
    );
    let copy = ids(&outcome["receipts"][0]["slideIds"])[0].clone();
    let inserted = ids(&outcome["receipts"][1]["slideIds"])[0].clone();
    let copied_shapes = ids(&outcome["receipts"][0]["shapeIds"]);
    let snapshot = session.snapshot().unwrap();
    assert_eq!(
        slide_ids(&snapshot),
        vec![inserted.clone(), first.clone(), copy.clone()]
    );
    assert_eq!(texts(shape(&snapshot, &copied_shapes[0])), ["Original"]);

    applied(
        &session,
        json!([
            {"op": "moveSlide", "target": {"slideId": copy}, "index": 0},
            {"op": "deleteSlide", "target": {"slideId": inserted}},
        ]),
    );
    assert_eq!(
        slide_ids(&session.snapshot().unwrap()),
        vec![copy.clone(), first.clone()]
    );
    let outcome = applied(
        &session,
        json!([{"op": "moveSlide", "target": {"slideId": copy}, "index": 0}]),
    );
    assert_eq!(
        outcome["applied"], false,
        "moving a slide where it is changes nothing"
    );

    refused(
        &session,
        json!([
            {"op": "deleteSlide", "target": {"slideId": copy}},
            {"op": "deleteSlide", "target": {"slideId": first}},
        ]),
        "invalid-step",
    );
    let outcome = refused(
        &session,
        json!([
            {"op": "addShape", "target": {"slideId": first}, "geometry": "rect", "rect": {"x": 0, "y": 0, "width": 100000, "height": 100000}},
            {"op": "deleteSlide", "target": {"slideId": first}},
        ]),
        "overlapping-steps",
    );
    assert_eq!(outcome["failure"]["conflictingStepIndex"], 0);
    refused(
        &session,
        json!([
            {"op": "deleteSlide", "target": {"slideId": first}},
            {"op": "moveSlide", "target": {"slideId": first}, "index": 0},
        ]),
        "missing-target",
    );
    refused(
        &session,
        json!([{"op": "moveSlide", "target": {"slideId": first}, "index": 2}]),
        "invalid-step",
    );
    refused(
        &session,
        json!([
            {"op": "moveSlide", "target": {"slideId": first}, "index": 0},
            {"op": "moveSlide", "target": {"slideId": first}, "index": 1},
        ]),
        "overlapping-steps",
    );
    assert!(session.undo());
    assert_eq!(
        slide_ids(&session.snapshot().unwrap()),
        vec![inserted, first, copy],
        "one batch is one undo step"
    );
}

#[test]
fn a_slide_changes_to_another_layout_of_its_master() {
    let session = empty_deck(9_604);
    let outcome = applied(
        &session,
        json!([{"op": "insertSlide", "layoutPartPath": CONTENT}]),
    );
    let slide = ids(&outcome["receipts"][0]["slideIds"])[0].clone();
    let placeholders = ids(&outcome["receipts"][0]["shapeIds"]);
    applied(
        &session,
        json!([{"op": "setSlideLayout", "target": {"slideId": slide}, "layoutPartPath": TITLE_ONLY}]),
    );
    let snapshot = session.snapshot().unwrap();
    let moved = snapshot
        .slides
        .iter()
        .find(|entry| entry.id == slide)
        .unwrap();
    assert_eq!(moved.layout_part_path.as_deref(), Some(TITLE_ONLY));
    assert_eq!(moved.shapes.len(), placeholders.len(), "its shapes stay");
    let outcome = applied(
        &session,
        json!([{"op": "setSlideLayout", "target": {"slideId": slide}, "layoutPartPath": TITLE_ONLY}]),
    );
    assert_eq!(outcome["applied"], false);
    refused(
        &session,
        json!([{"op": "setSlideLayout", "target": {"slideId": slide}, "layoutPartPath": "ppt/slideLayouts/missing.xml"}]),
        "invalid-step",
    );
    refused(
        &session,
        json!([{"op": "setSlideLayout", "target": {"slideId": slide}, "layoutPartPath": CONTENT,
            "placeholders": [{"shapeId": "missing", "layoutShapeId": 2}]}]),
        "invalid-step",
    );
    let saved = session.save().unwrap();
    let reopened = DeckSession::open(&saved, 9_605).unwrap();
    assert_eq!(
        reopened.snapshot().unwrap().slides[1]
            .layout_part_path
            .as_deref(),
        Some(TITLE_ONLY)
    );
}

#[test]
fn text_boxes_shapes_and_pictures_are_added_with_what_they_hold() {
    let session = empty_deck(9_606);
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    let rect = json!({"x": 500000, "y": 500000, "width": 4000000, "height": 1500000});
    let outcome = applied(
        &session,
        json!([
            {"op": "addTextBox", "target": {"slideId": slide}, "rect": rect, "text": "First\nSecond\n\nFourth",
                "style": {"bold": true, "fontSizePt": 24, "color": "#1F3864"}, "autofit": "normal", "name": "Notes box"},
            {"op": "addShape", "target": {"slideId": slide}, "geometry": "roundRect", "rect": rect, "fill": "#FFC000",
                "stroke": {"color": "#7F6000", "widthPt": 2}, "text": "Label", "style": {"color": "#000000"}},
            {"op": "addPicture", "target": {"slideId": slide}, "rect": rect, "picture": picture(40, 20), "name": "Gradient"},
        ]),
    );
    let made: Vec<String> = (0..3)
        .map(|step| ids(&outcome["receipts"][step]["shapeIds"])[0].clone())
        .collect();
    let snapshot = session.snapshot().unwrap();
    let text_box = shape(&snapshot, &made[0]);
    assert!(text_box.text_box);
    assert_eq!(text_box.name, "Notes box");
    assert_eq!(texts(text_box), ["First\nSecond\n\nFourth"]);
    assert_eq!(text_box.text_stories[0].paragraphs.len(), 4);
    let run = &text_box.text_stories[0].paragraphs[1].runs[0];
    assert_eq!(
        (run.style.bold, run.style.font_size_pt),
        (Some(true), Some(24.0))
    );
    let preset = shape(&snapshot, &made[1]);
    assert_eq!(preset.geometry, "roundRect");
    assert_eq!(texts(preset), ["Label"]);
    assert_eq!(
        preset.text_stories[0].paragraphs[0].alignment.as_deref(),
        Some("ctr")
    );
    assert!(preset.outline.is_some() && preset.fill.is_some());
    let image = shape(&snapshot, &made[2]);
    assert_eq!(image.kind, ShapeKind::Picture);
    assert_eq!(image.name, "Gradient");

    let saved = session.save().unwrap();
    let reopened = DeckSession::open(&saved, 9_607).unwrap();
    let shapes = &reopened.snapshot().unwrap().slides[0].shapes;
    assert_eq!(shapes.len(), 3);
    assert_eq!(texts(&shapes[0]), ["First\nSecond\n\nFourth"]);
    assert_eq!(texts(&shapes[1]), ["Label"]);
    assert_eq!(shapes[2].kind, ShapeKind::Picture);

    let svg = json!({"contentType": "image/svg+xml",
        "mediaBase64": base64::engine::general_purpose::STANDARD.encode("<svg xmlns=\"http://www.w3.org/2000/svg\"/>")});
    let long = vec!["x"; 101].join("\n");
    for step in [
        json!({"op": "addPicture", "target": {"slideId": slide}, "rect": rect, "picture": svg}),
        json!({"op": "addPicture", "target": {"slideId": slide}, "rect": rect,
            "picture": {"contentType": "image/jpeg", "mediaBase64": picture(2, 2)["mediaBase64"]}}),
        json!({"op": "addShape", "target": {"slideId": slide}, "geometry": "notAShape", "rect": rect}),
        json!({"op": "addShape", "target": {"slideId": slide}, "geometry": "rect", "rect": rect, "fill": "red"}),
        json!({"op": "addShape", "target": {"slideId": slide}, "geometry": "rect", "rect": rect, "stroke": {"dash": "wavy"}}),
        json!({"op": "addTextBox", "target": {"slideId": slide}, "rect": {"x": 0, "y": 0, "width": 0, "height": 10}}),
        json!({"op": "addTextBox", "target": {"slideId": slide}, "rect": rect, "text": long}),
        json!({"op": "addTextBox", "target": {"slideId": slide}, "rect": rect, "text": "x", "style": {"fontSizePt": 0}}),
    ] {
        refused(&session, json!([step]), "invalid-step");
    }
    let too_large = "A".repeat((pptx_edit::MAX_PICTURE_BYTES / 3 + 2) * 4);
    let request = serde_json::from_value::<EditRequest>(json!({
        "expectVersion": session.version(),
        "steps": [{"op": "addPicture", "target": {"slideId": slide}, "rect": rect,
            "picture": {"contentType": "image/png", "mediaBase64": too_large}}],
    }));
    assert!(
        request.is_err(),
        "image data over the limit is refused before decoding"
    );
}

#[test]
fn slide_and_shape_steps_replay_identically_on_a_peer() {
    let bytes = empty_bytes(9_608);
    let session = DeckSession::open(&bytes, 9_620).unwrap();
    let peer = DeckSession::open(&bytes, 9_621).unwrap();
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    applied(
        &session,
        json!([
            {"op": "insertSlide", "layoutPartPath": TITLE},
            {"op": "duplicateSlide", "target": {"slideId": slide}},
        ]),
    );
    let steps = json!([
        {"op": "addShape", "target": {"slideId": slide}, "geometry": "ellipse",
            "rect": {"x": 0, "y": 0, "width": 900000, "height": 900000}, "fill": "#4472C4", "text": "Hi"},
        {"op": "addPicture", "target": {"slideId": slide}, "rect": {"x": 1000000, "y": 0, "width": 800000, "height": 400000}, "picture": picture(8, 4)},
        {"op": "addTextBox", "target": {"slideId": slide}, "rect": {"x": 0, "y": 1000000, "width": 3000000, "height": 500000}, "text": "One\nTwo"},
        {"op": "setSlideLayout", "target": {"slideId": slide}, "layoutPartPath": TITLE_ONLY},
    ]);
    applied(&session, steps);
    peer.apply_update_v1(&session.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(peer.snapshot().unwrap(), session.snapshot().unwrap());
    assert_eq!(peer.save().unwrap(), session.save().unwrap());
}

#[test]
fn a_whole_deck_is_built_from_an_empty_one_by_steps_alone() {
    let session = empty_deck(9_612);
    let blank = session.snapshot().unwrap().slides[0].id.clone();
    let outcome = applied(
        &session,
        json!([
            {"op": "insertSlide", "layoutPartPath": TITLE},
            {"op": "insertSlide", "layoutPartPath": CONTENT},
            {"op": "insertSlide", "layoutPartPath": TITLE_ONLY},
            {"op": "deleteSlide", "target": {"slideId": blank}},
        ]),
    );
    let slides: Vec<String> = (0..3)
        .map(|step| ids(&outcome["receipts"][step]["slideIds"])[0].clone())
        .collect();
    let placeholders: Vec<Vec<String>> = (0..3)
        .map(|step| ids(&outcome["receipts"][step]["shapeIds"]))
        .collect();
    let story = |shape: &str| format!("story:{shape}:0");
    let text = |slide: &str, shape: &str, text: &str| {
        json!({"op": "insertText", "target": {"kind": "range", "slideId": slide, "shapeId": shape,
            "storyId": story(shape), "start": 0, "end": 0}, "at": "start", "text": text})
    };
    let outcome = applied(
        &session,
        json!([
            text(&slides[0], &placeholders[0][0], "Quarterly review"),
            text(&slides[0], &placeholders[0][1], "Built by an agent, step by step"),
            text(&slides[1], &placeholders[1][0], "Highlights"),
            text(&slides[1], &placeholders[1][1], "Revenue grew"),
            text(&slides[2], &placeholders[2][0], "Numbers"),
            {"op": "addShape", "target": {"slideId": slides[1]}, "geometry": "rightArrow",
                "rect": {"x": 6000000, "y": 4200000, "width": 2400000, "height": 900000},
                "fill": "#70AD47", "stroke": {"color": "#375623", "widthPt": 1.5}, "text": "Next", "style": {"bold": true, "color": "#FFFFFF"}},
            {"op": "addPicture", "target": {"slideId": slides[1]}, "rect": {"x": 6000000, "y": 1600000, "width": 2400000, "height": 1800000},
                "picture": picture(64, 48), "name": "Chart image"},
            {"op": "addTextBox", "target": {"slideId": slides[2]}, "rect": {"x": 600000, "y": 5600000, "width": 7800000, "height": 600000},
                "text": "Source: internal figures\nUnaudited", "style": {"italic": true, "fontSizePt": 12}},
            {"op": "addTable", "target": {"slideId": slides[2]}, "table": {"name": "Figures", "rows": 3, "columns": 3,
                "rect": {"x": 600000, "y": 1700000, "width": 7800000, "height": 1500000},
                "cells": [["Region", "Q1", "Q2"], ["North", "12", "15"], ["South", "9", "14"]]}},
            {"op": "moveSlide", "target": {"slideId": slides[2]}, "index": 1},
        ]),
    );
    let table = ids(&outcome["receipts"][8]["shapeIds"])[0].clone();
    applied(
        &session,
        json!([
            {"op": "setTableCellFill", "target": {"slideId": slides[2], "shapeId": table},
                "range": {"firstRow": 0, "firstColumn": 0, "lastRow": 0, "lastColumn": 2}, "color": "#D9E1F2"},
            {"op": "duplicateSlide", "target": {"slideId": slides[0]}, "index": 3},
        ]),
    );
    let saved = session.save().unwrap();
    let reopened = DeckSession::open(&saved, 9_614).unwrap();
    let snapshot = reopened.snapshot().unwrap();
    assert_eq!(snapshot.slides.len(), 4);
    let all_text = |slide: usize| -> Vec<String> {
        snapshot.slides[slide]
            .shapes
            .iter()
            .flat_map(texts)
            .filter(|text| !text.is_empty())
            .collect()
    };
    assert_eq!(
        all_text(0),
        ["Quarterly review", "Built by an agent, step by step"]
    );
    assert_eq!(
        all_text(1),
        [
            "Numbers",
            "Source: internal figures\nUnaudited",
            "Region",
            "Q1",
            "Q2",
            "North",
            "12",
            "15",
            "South",
            "9",
            "14"
        ]
    );
    assert_eq!(all_text(2), ["Highlights", "Revenue grew", "Next"]);
    assert_eq!(all_text(3), all_text(0));
    assert_eq!(
        snapshot.slides[2]
            .shapes
            .iter()
            .filter(|shape| shape.kind == ShapeKind::Picture)
            .count(),
        1
    );
    assert_eq!(
        snapshot
            .slides
            .iter()
            .map(|slide| slide.layout_part_path.as_deref())
            .collect::<Vec<_>>(),
        [Some(TITLE), Some(TITLE_ONLY), Some(CONTENT), Some(TITLE)]
    );
}
