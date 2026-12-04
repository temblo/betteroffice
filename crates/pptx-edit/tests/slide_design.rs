//! Hidden slides, sections, the slide size, picture backgrounds and masters and layouts edited
//! as slides: each saved so a fresh parse reads it back, and merging between replicas.

use pptx_edit::{
    DeckSession, EditCtx, PictureMedia, SlideBackgroundDraft, SlideSize, SlideSizeMode, TextStyle,
};

const BASE: &[u8] = include_bytes!("../../pptx-render/tests/fixtures/prstgeom.pptx");
const TITLE: &str = "ppt/slideLayouts/slideLayout2.xml";
const CONTENT: &str = "ppt/slideLayouts/slideLayout3.xml";

fn context() -> EditCtx {
    EditCtx::local("test")
}

/// The fixture with five slides, saved and opened again so every slide has a part.
fn deck(client: u64) -> Vec<u8> {
    let session = DeckSession::open(BASE, client).unwrap();
    for index in 1..5 {
        session
            .insert_slide_with_placeholders(&context(), index, Some(TITLE))
            .unwrap();
    }
    session.save().unwrap()
}

fn ids(session: &DeckSession) -> Vec<String> {
    session.slide_ids().unwrap()
}

fn sync(left: &DeckSession, right: &DeckSession) {
    let a = left.encode_state_as_update_v1();
    let b = right.encode_state_as_update_v1();
    left.apply_update_v1(&b).unwrap();
    right.apply_update_v1(&a).unwrap();
}

fn reopen(session: &DeckSession, client: u64) -> (Vec<u8>, DeckSession) {
    let bytes = session.save().unwrap();
    let reopened = DeckSession::open(&bytes, client).unwrap();
    (bytes, reopened)
}

fn part(bytes: &[u8], path: &str) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    String::from_utf8(
        parts
            .into_iter()
            .find(|(name, _)| name == path)
            .unwrap_or_else(|| panic!("{path} is missing"))
            .1,
    )
    .unwrap()
}

fn section_names(session: &DeckSession) -> Vec<(String, usize)> {
    session
        .sections()
        .unwrap()
        .into_iter()
        .map(|section| (section.name, section.slide_ids.len()))
        .collect()
}

fn png() -> Vec<u8> {
    let mut bytes = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR".to_vec();
    bytes.extend(4_u32.to_be_bytes());
    bytes.extend(2_u32.to_be_bytes());
    bytes.extend([8, 2, 0, 0, 0, 0, 0, 0, 0]);
    bytes
}

#[test]
fn a_hidden_slide_saves_show_zero_and_shows_again() {
    let session = DeckSession::open(&deck(7_001), 7_002).unwrap();
    let slide = ids(&session)[1].clone();
    assert!(session.set_slide_hidden(&context(), &slide, true).unwrap());
    assert!(!session.set_slide_hidden(&context(), &slide, true).unwrap());
    assert_eq!(session.snapshot().unwrap().slides[1].hidden, Some(true));
    let (bytes, reopened) = reopen(&session, 7_003);
    assert!(part(&bytes, "ppt/slides/slide2.xml").contains(r#"show="0""#));
    assert_eq!(reopened.package().slides[1].hidden, Some(true));
    assert_eq!(reopened.snapshot().unwrap().slides[1].hidden, Some(true));
    assert_eq!(reopened.package().slides[0].hidden, Some(false));

    let shown = reopened.slide_ids().unwrap()[1].clone();
    assert!(
        reopened
            .set_slide_hidden(&context(), &shown, false)
            .unwrap()
    );
    let (bytes, again) = reopen(&reopened, 7_004);
    assert!(!part(&bytes, "ppt/slides/slide2.xml").contains("show="));
    assert_eq!(again.package().slides[1].hidden, Some(false));
}

#[test]
fn undo_shows_a_hidden_slide_again() {
    let session = DeckSession::open(&deck(7_011), 7_012).unwrap();
    let slide = ids(&session)[2].clone();
    session.set_slide_hidden(&context(), &slide, true).unwrap();
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap().slides[2].hidden, None);
}

#[test]
fn sections_are_added_renamed_moved_removed_and_saved() {
    let session = DeckSession::open(&deck(7_101), 7_102).unwrap();
    let slides = ids(&session);
    let intro = session
        .add_section(&context(), &slides[2], "Middle")
        .unwrap();
    assert_eq!(intro.index, Some(1));
    assert_eq!(
        section_names(&session),
        [("Default Section".to_owned(), 2), ("Middle".to_owned(), 3)]
    );
    let end = session.add_section(&context(), &slides[4], "End").unwrap();
    session
        .rename_section(&context(), &intro.section_id, "Center")
        .unwrap();
    assert_eq!(
        section_names(&session),
        [
            ("Default Section".to_owned(), 2),
            ("Center".to_owned(), 2),
            ("End".to_owned(), 1)
        ]
    );

    session
        .move_section(&context(), &end.section_id, 0)
        .unwrap();
    assert_eq!(
        section_names(&session),
        [
            ("End".to_owned(), 1),
            ("Default Section".to_owned(), 2),
            ("Center".to_owned(), 2)
        ]
    );
    assert_eq!(
        ids(&session),
        [
            slides[4].clone(),
            slides[0].clone(),
            slides[1].clone(),
            slides[2].clone(),
            slides[3].clone()
        ]
    );

    let (bytes, reopened) = reopen(&session, 7_103);
    let presentation = part(&bytes, "ppt/presentation.xml");
    assert!(presentation.contains("{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"));
    assert!(presentation.contains(r#"name="Center""#));
    let parsed = &reopened.package().presentation.sections;
    assert_eq!(
        parsed
            .iter()
            .map(|section| (section.name.as_str(), section.slide_ids.len()))
            .collect::<Vec<_>>(),
        [("End", 1), ("Default Section", 2), ("Center", 2)]
    );
    let order: Vec<u32> = reopened
        .package()
        .presentation
        .slides
        .iter()
        .map(|slide| slide.id)
        .collect();
    let listed: Vec<u32> = parsed
        .iter()
        .flat_map(|section| section.slide_ids.clone())
        .collect();
    assert_eq!(listed, order, "sections list every slide in deck order");
    assert_eq!(section_names(&reopened), section_names(&session));

    let first = reopened.sections().unwrap()[0].id.clone();
    reopened.remove_section(&context(), &first).unwrap();
    assert_eq!(
        section_names(&reopened),
        [("Default Section".to_owned(), 3), ("Center".to_owned(), 2)],
        "a removed first section's slides join the next"
    );
    assert_eq!(reopened.slide_ids().unwrap().len(), 5);
    let middle = reopened.sections().unwrap()[1].id.clone();
    reopened.remove_section(&context(), &middle).unwrap();
    let last = reopened.sections().unwrap()[0].id.clone();
    reopened.remove_section(&context(), &last).unwrap();
    let (bytes, unsectioned) = reopen(&reopened, 7_104);
    assert!(!part(&bytes, "ppt/presentation.xml").contains("sectionLst"));
    assert!(unsectioned.package().presentation.sections.is_empty());
}

#[test]
fn new_slides_join_the_section_of_the_slide_before_them() {
    let session = DeckSession::open(&deck(7_111), 7_112).unwrap();
    let slides = ids(&session);
    session
        .add_section(&context(), &slides[2], "Second")
        .unwrap();
    session.insert_slide(&context(), 2, Some(CONTENT)).unwrap();
    session.duplicate_slide(&context(), &slides[4], 6).unwrap();
    assert_eq!(
        section_names(&session),
        [("Default Section".to_owned(), 3), ("Second".to_owned(), 4)]
    );
    session.delete_slide(&context(), &slides[0]).unwrap();
    let (_, reopened) = reopen(&session, 7_113);
    assert_eq!(section_names(&reopened), section_names(&session));
}

#[test]
fn concurrent_section_edits_and_slide_moves_converge() {
    let bytes = deck(7_201);
    let left = DeckSession::open(&bytes, 7_202).unwrap();
    let right = DeckSession::open(&bytes, 7_203).unwrap();
    let slides = ids(&left);
    let shared = left.add_section(&context(), &slides[3], "Shared").unwrap();
    sync(&left, &right);

    left.rename_section(&context(), &shared.section_id, "Renamed")
        .unwrap();
    left.add_section(&context(), &slides[1], "Left").unwrap();
    right.move_slide(&context(), &slides[4], 0).unwrap();
    right
        .move_section(&context(), &shared.section_id, 0)
        .unwrap();
    sync(&left, &right);

    assert_eq!(left.snapshot().unwrap(), right.snapshot().unwrap());
    let sections = left.sections().unwrap();
    assert_eq!(sections, right.sections().unwrap());
    let listed: Vec<String> = sections
        .iter()
        .flat_map(|section| section.slide_ids.clone())
        .collect();
    assert_eq!(listed, ids(&left), "every slide sits in one section");
    assert!(sections.iter().any(|section| section.name == "Renamed"));
    assert!(sections.iter().any(|section| section.name == "Left"));
    let saved = left.save().unwrap();
    assert_eq!(saved, right.save().unwrap());
    let reopened = DeckSession::open(&saved, 7_204).unwrap();
    assert_eq!(section_names(&reopened), section_names(&left));
}

#[test]
fn hiding_a_slide_another_replica_deletes_leaves_it_deleted() {
    let bytes = deck(7_301);
    let left = DeckSession::open(&bytes, 7_302).unwrap();
    let right = DeckSession::open(&bytes, 7_303).unwrap();
    let slide = ids(&left)[2].clone();
    left.set_slide_hidden(&context(), &slide, true).unwrap();
    right.delete_slide(&context(), &slide).unwrap();
    sync(&left, &right);
    assert_eq!(left.snapshot().unwrap(), right.snapshot().unwrap());
    assert!(!ids(&left).contains(&slide));
    let saved = left.save().unwrap();
    assert_eq!(saved, right.save().unwrap());
    let reopened = DeckSession::open(&saved, 7_304).unwrap();
    assert_eq!(reopened.slide_ids().unwrap().len(), 4);
}

#[test]
fn a_layout_change_during_a_text_edit_keeps_both() {
    let bytes = deck(7_401);
    let left = DeckSession::open(&bytes, 7_402).unwrap();
    let right = DeckSession::open(&bytes, 7_403).unwrap();
    let snapshot = left.snapshot().unwrap();
    let slide = &snapshot.slides[1];
    let story = slide.shapes[0].text_stories[0].id.clone();
    left.set_slide_layout(&context(), &slide.id, CONTENT, &[])
        .unwrap();
    right
        .insert_text(&context(), &story, 0, "Typed", &TextStyle::default())
        .unwrap();
    sync(&left, &right);
    let merged = left.snapshot().unwrap();
    assert_eq!(merged, right.snapshot().unwrap());
    let slide = &merged.slides[1];
    assert_eq!(slide.layout_part_path.as_deref(), Some(CONTENT));
    assert_eq!(
        slide.shapes[0].text_stories[0].paragraphs[0].runs[0].text,
        "Typed"
    );
    let (_, reopened) = reopen(&left, 7_404);
    let slide = &reopened.snapshot().unwrap().slides[1];
    assert_eq!(slide.layout_part_path.as_deref(), Some(CONTENT));
    assert_eq!(
        slide.shapes[0].text_stories[0].paragraphs[0].runs[0].text,
        "Typed"
    );
}

#[test]
fn a_new_slide_size_scales_slides_layouts_and_masters() {
    let session = DeckSession::open(&deck(7_501), 7_502).unwrap();
    let before = session.snapshot().unwrap();
    let shape = before.slides[0].shapes[0].clone();
    let receipt = session
        .set_slide_size(
            &context(),
            &SlideSize {
                width_emu: 9_144_000,
                height_emu: 6_858_000,
                size_type: Some("screen4x3".into()),
            },
            SlideSizeMode::Scale,
        )
        .unwrap();
    assert_eq!(receipt.before.width_emu, 12_192_000);
    assert!((receipt.scale - 0.75).abs() < 1e-9);
    let after = session.snapshot().unwrap();
    assert_eq!((after.width_emu, after.height_emu), (9_144_000, 6_858_000));
    let scaled = &after.slides[0].shapes[0];
    assert_eq!(scaled.x, (shape.x as f64 * 0.75).round() as i64);
    assert_eq!(scaled.width, (shape.width as f64 * 0.75).round() as i64);
    let offset = ((6_858_000.0 - 6_858_000.0 * 0.75) / 2.0_f64).round() as i64;
    assert_eq!(scaled.y, (shape.y as f64 * 0.75).round() as i64 + offset);
    assert!(session.masters_materialized());

    let inherits = after.slides[1].shapes[0].clone();
    assert_eq!(
        (inherits.x, inherits.y, inherits.width),
        (0, 0, 0),
        "a placeholder that inherits keeps inheriting"
    );
    let placed = inherits.inherited.unwrap();
    assert_eq!(placed.x, (685_800.0_f64 * 0.75).round() as i64);
    let (bytes, reopened) = reopen(&session, 7_503);
    let reread = reopened.snapshot().unwrap().slides[1].shapes[0].clone();
    assert_eq!(reread.inherited.unwrap(), placed);
    assert!(
        part(&bytes, "ppt/presentation.xml")
            .contains(r#"<p:sldSz cx="9144000" cy="6858000" type="screen4x3"/>"#)
    );
    assert_eq!(reopened.package().presentation.width_emu, 9_144_000);
    assert_eq!(
        reopened.package().presentation.size_type.as_deref(),
        Some("screen4x3")
    );
    let layout = reopened
        .package()
        .layouts
        .iter()
        .find(|layout| layout.part_path == TITLE)
        .unwrap();
    let title = pptx_edit_test_base(&layout.shapes[0]);
    assert_eq!(title.x, (685_800.0_f64 * 0.75).round() as i64);
    assert_eq!(title.y, (2_130_425.0_f64 * 0.75).round() as i64 + offset);

    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap().width_emu, 12_192_000);
}

#[test]
fn keeping_content_only_changes_the_size() {
    let session = DeckSession::open(&deck(7_511), 7_512).unwrap();
    let before = session.snapshot().unwrap();
    session
        .set_slide_size(
            &context(),
            &SlideSize {
                width_emu: 9_906_000,
                height_emu: 6_858_000,
                size_type: Some("A4".into()),
            },
            SlideSizeMode::Keep,
        )
        .unwrap();
    let after = session.snapshot().unwrap();
    assert_eq!(after.slides, before.slides);
    assert!(!session.masters_materialized());
    let (_, reopened) = reopen(&session, 7_513);
    assert_eq!(reopened.package().presentation.width_emu, 9_906_000);
    assert!(
        session
            .set_slide_size(
                &context(),
                &SlideSize {
                    width_emu: 100,
                    height_emu: 6_858_000,
                    size_type: None,
                },
                SlideSizeMode::Keep,
            )
            .is_err()
    );
}

#[test]
fn picture_backgrounds_save_one_image_for_every_slide() {
    let session = DeckSession::open(&deck(7_601), 7_602).unwrap();
    let picture = PictureMedia {
        content_type: "image/png".into(),
        media_bytes: png(),
    };
    for slide in ids(&session) {
        session
            .set_slide_background_draft(
                &context(),
                &slide,
                &SlideBackgroundDraft::Picture {
                    picture: picture.clone(),
                },
            )
            .unwrap();
    }
    let snapshot = session.snapshot().unwrap();
    let asset = snapshot.slides[0]
        .background_picture
        .as_ref()
        .unwrap()
        .media_part_path
        .clone()
        .unwrap();
    assert_eq!(session.media_bytes(&asset).unwrap(), png());
    let (bytes, reopened) = reopen(&session, 7_603);
    let media: Vec<String> = ooxml_opc::unzip_parts(&bytes)
        .unwrap()
        .into_iter()
        .map(|(name, _)| name)
        .filter(|name| name.starts_with("ppt/media/"))
        .collect();
    assert_eq!(media.len(), 1, "{media:?}");
    for slide in &reopened.package().slides {
        let picture = slide
            .background_picture
            .as_ref()
            .expect("a picture background");
        assert_eq!(picture.media_part_path.as_deref(), Some(media[0].as_str()));
    }
    let first = reopened.slide_ids().unwrap()[0].clone();
    reopened
        .set_slide_background_draft(&context(), &first, &SlideBackgroundDraft::Inherit)
        .unwrap();
    assert!(
        reopened.snapshot().unwrap().slides[0]
            .background_picture
            .is_none()
    );
    let (_, again) = reopen(&reopened, 7_604);
    assert!(again.package().slides[0].background_picture.is_none());
    assert!(
        session
            .set_slide_background_draft(
                &context(),
                &first,
                &SlideBackgroundDraft::Picture {
                    picture: PictureMedia {
                        content_type: "image/svg+xml".into(),
                        media_bytes: b"<svg/>".to_vec(),
                    },
                },
            )
            .is_err()
    );
}

#[test]
fn an_edited_layout_saves_its_part_and_moves_the_slides_on_it() {
    let session = DeckSession::open(&deck(7_701), 7_702).unwrap();
    assert!(session.materialize_masters().unwrap());
    assert!(!session.materialize_masters().unwrap());
    let masters = session.masters();
    assert_eq!(masters[0].id, "master:0");
    let layout = masters
        .iter()
        .find(|entry| entry.part_path == TITLE)
        .unwrap()
        .clone();
    let shapes = session.master_shape_ids(&layout.id).unwrap();
    let title = shapes[0].clone();
    let slide = session.snapshot().unwrap().slides[1].clone();
    let inherited = slide.shapes[0].inherited.expect("inherits its place");
    assert_eq!(inherited.x, 685_800);
    session
        .move_shape(&context(), &layout.id, &title, 100_000, 200_000)
        .unwrap();
    let moved = session.snapshot().unwrap().slides[1].shapes[0]
        .inherited
        .unwrap();
    assert_eq!((moved.x, moved.y), (100_000, 200_000));
    let (bytes, reopened) = reopen(&session, 7_703);
    let xml = part(&bytes, TITLE);
    assert!(xml.contains(r#"x="100000""#), "{xml}");
    let layout = reopened
        .package()
        .layouts
        .iter()
        .find(|layout| layout.part_path == TITLE)
        .unwrap();
    assert_eq!(pptx_edit_test_base(&layout.shapes[0]).x, 100_000);
    assert_eq!(
        reopened.snapshot().unwrap().slides[1].shapes[0]
            .inherited
            .as_ref()
            .unwrap()
            .x,
        100_000
    );
    assert!(session.undo());
    assert_eq!(
        session.snapshot().unwrap().slides[1].shapes[0]
            .inherited
            .as_ref()
            .unwrap()
            .x,
        685_800
    );
}

#[test]
fn replicas_materializing_masters_at_once_agree() {
    let bytes = deck(7_801);
    let left = DeckSession::open(&bytes, 7_802).unwrap();
    let right = DeckSession::open(&bytes, 7_803).unwrap();
    left.materialize_masters().unwrap();
    right.materialize_masters().unwrap();
    let layout = "layout:1";
    let left_title = left.master_shape_ids(layout).unwrap()[0].clone();
    left.move_shape(&context(), layout, &left_title, 10, 20)
        .unwrap();
    sync(&left, &right);
    assert_eq!(
        left.master_shape_ids(layout).unwrap(),
        right.master_shape_ids(layout).unwrap()
    );
    assert_eq!(
        left.master_scope(2).unwrap(),
        right.master_scope(2).unwrap()
    );
    assert_eq!(left.save().unwrap(), right.save().unwrap());
}

fn pptx_edit_test_base(node: &pptx_parse::ShapeNode) -> pptx_parse::ShapeTransform {
    match node {
        pptx_parse::ShapeNode::Shape(shape) => shape.base.transform.clone(),
        pptx_parse::ShapeNode::Picture(shape) => shape.base.transform.clone(),
        pptx_parse::ShapeNode::GraphicFrame(shape) => shape.base.transform.clone(),
        pptx_parse::ShapeNode::Group(shape) => shape.base.transform.clone(),
    }
}

fn batch(session: &DeckSession, steps: serde_json::Value) -> serde_json::Value {
    let request: pptx_edit::EditRequest = serde_json::from_value(serde_json::json!({
        "expectVersion": session.version(),
        "source": "agent",
        "steps": steps,
    }))
    .unwrap();
    serde_json::from_str(&pptx_edit::outcome_json(&session.apply_edits(&request).unwrap()).unwrap())
        .unwrap()
}

#[test]
fn batch_steps_hide_slides_set_picture_backgrounds_and_resize() {
    use base64::Engine as _;
    let session = DeckSession::open(&deck(7_901), 7_902).unwrap();
    let slides = ids(&session);
    let outcome = batch(
        &session,
        serde_json::json!([
            {"op": "setSlideHidden", "target": {"slideId": slides[1]}, "hidden": true},
            {"op": "setSlideBackgroundPicture", "target": {"slideId": slides[2]},
             "picture": {"contentType": "image/png",
                         "mediaBase64": base64::engine::general_purpose::STANDARD.encode(png())}},
            {"op": "setSlideSize", "size": {"widthEmu": 9_144_000, "heightEmu": 6_858_000,
                                            "sizeType": "screen4x3"}, "mode": "keep"},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let snapshot = session.snapshot().unwrap();
    assert_eq!(snapshot.slides[1].hidden, Some(true));
    assert!(snapshot.slides[2].background_picture.is_some());
    assert_eq!(snapshot.width_emu, 9_144_000);
    assert_eq!(outcome["receipts"][2]["target"]["kind"], "deck");

    let refused = batch(
        &session,
        serde_json::json!([
            {"op": "setSlideSize", "size": {"widthEmu": 10, "heightEmu": 6_858_000}},
        ]),
    );
    assert_eq!(refused["failure"]["code"], "invalid-step", "{refused}");
    let svg = batch(
        &session,
        serde_json::json!([
            {"op": "setSlideBackgroundPicture", "target": {"slideId": slides[0]},
             "picture": {"contentType": "image/svg+xml", "mediaBase64": "PHN2Zy8+"}},
        ]),
    );
    assert_eq!(svg["failure"]["code"], "invalid-step", "{svg}");
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap().slides[1].hidden, None);
}

#[test]
fn batch_steps_add_rename_move_and_remove_sections() {
    let session = DeckSession::open(&deck(7_911), 7_912).unwrap();
    let slides = ids(&session);
    let outcome = batch(
        &session,
        serde_json::json!([
            {"op": "addSection", "before": {"slideId": slides[3]}, "name": "Later"},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let added = outcome["receipts"][0]["sectionIds"][0]
        .as_str()
        .unwrap()
        .to_owned();
    let first = session.sections().unwrap()[0].id.clone();
    let outcome = batch(
        &session,
        serde_json::json!([
            {"op": "renameSection", "target": {"sectionId": added}, "name": "Closing"},
            {"op": "moveSection", "target": {"sectionId": first}, "index": 1},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert_eq!(
        section_names(&session),
        [("Closing".to_owned(), 2), ("Default Section".to_owned(), 3)]
    );
    assert_eq!(ids(&session)[0], slides[3]);
    let conflict = batch(
        &session,
        serde_json::json!([
            {"op": "renameSection", "target": {"sectionId": added}, "name": "A"},
            {"op": "removeSection", "target": {"sectionId": added}},
        ]),
    );
    assert_eq!(
        conflict["failure"]["code"], "overlapping-steps",
        "{conflict}"
    );
    let missing = batch(
        &session,
        serde_json::json!([{"op": "removeSection", "target": {"sectionId": "section:nope"}}]),
    );
    assert_eq!(missing["failure"]["code"], "missing-target", "{missing}");
    let outcome = batch(
        &session,
        serde_json::json!([{"op": "removeSection", "target": {"sectionId": added}}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert_eq!(section_names(&session), [("Default Section".to_owned(), 5)]);
}

#[test]
fn batch_steps_edit_shapes_and_text_on_a_layout() {
    let session = DeckSession::open(&deck(7_921), 7_922).unwrap();
    assert!(!session.masters_materialized());
    let layout = session
        .masters()
        .into_iter()
        .find(|entry| entry.part_path == TITLE)
        .unwrap();
    let title = format!("{}:shape:0", layout.id);
    let story = format!("story:{title}:0");
    let outcome = batch(
        &session,
        serde_json::json!([
            {"op": "setShapeRect", "target": {"slideId": layout.id, "shapeId": title},
             "rect": {"x": 300_000, "y": 400_000, "width": 5_000_000, "height": 1_000_000}},
            {"op": "insertText", "target": {"kind": "range", "slideId": layout.id, "shapeId": title,
                                            "storyId": story, "start": 0, "end": 0},
             "at": "start", "text": "Layout title"},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert!(session.masters_materialized());
    let inherited = session.snapshot().unwrap().slides[1].shapes[0]
        .inherited
        .unwrap();
    assert_eq!((inherited.x, inherited.y), (300_000, 400_000));
    let (bytes, _) = reopen(&session, 7_923);
    let xml = part(&bytes, TITLE);
    assert!(xml.contains(r#"x="300000""#), "{xml}");
    assert!(xml.contains("Layout title"), "{xml}");
    assert!(session.undo());
    assert_eq!(
        session.snapshot().unwrap().slides[1].shapes[0]
            .inherited
            .as_ref()
            .unwrap()
            .x,
        685_800
    );
}

#[test]
fn a_layout_change_maps_titles_to_titles_and_bodies_by_index() {
    let session = DeckSession::open(&deck(7_931), 7_932).unwrap();
    let slide = session.snapshot().unwrap().slides[1].clone();
    let mapping = session.slide_layout_mapping(&slide.id, CONTENT).unwrap();
    assert_eq!(
        mapping,
        [
            (slide.shapes[0].id.clone(), 2),
            (slide.shapes[1].id.clone(), 3)
        ]
    );
    session
        .set_slide_layout(&context(), &slide.id, CONTENT, &mapping)
        .unwrap();
    let moved = &session.snapshot().unwrap().slides[1];
    assert_eq!(moved.layout_part_path.as_deref(), Some(CONTENT));
    let placeholder = moved.shapes[1].placeholder.as_ref().unwrap();
    assert_eq!(placeholder.placeholder_type.as_deref(), Some("body"));
    let (_, reopened) = reopen(&session, 7_933);
    let slide = &reopened.snapshot().unwrap().slides[1];
    assert_eq!(slide.layout_part_path.as_deref(), Some(CONTENT));
    assert!(
        session
            .slide_layout_mapping(&slide.id, "ppt/none.xml")
            .is_err()
    );
}
