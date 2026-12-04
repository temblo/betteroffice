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
        .add_section(&context(), &slides[2], "Middle", None)
        .unwrap();
    assert_eq!(intro.index, Some(1));
    assert_eq!(
        section_names(&session),
        [("Default Section".to_owned(), 2), ("Middle".to_owned(), 3)]
    );
    let end = session
        .add_section(&context(), &slides[4], "End", None)
        .unwrap();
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
        .add_section(&context(), &slides[2], "Second", None)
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
    let shared = left
        .add_section(&context(), &slides[3], "Shared", None)
        .unwrap();
    sync(&left, &right);

    left.rename_section(&context(), &shared.section_id, "Renamed")
        .unwrap();
    left.add_section(&context(), &slides[1], "Left", None)
        .unwrap();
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
fn a_batch_refuses_hiding_every_slide_of_the_show() {
    let session = DeckSession::open(&deck(7_903), 7_904).unwrap();
    let slides = ids(&session);
    assert!(slides.len() >= 3);
    let hide = |id: &str| serde_json::json!({"op": "setSlideHidden", "target": {"slideId": id}, "hidden": true});
    let every: Vec<serde_json::Value> = slides.iter().map(|id| hide(id)).collect();
    let refused = batch(&session, serde_json::Value::Array(every));
    assert_eq!(refused["ok"], false, "{refused}");
    assert_eq!(refused["failure"]["code"], "invalid-step", "{refused}");
    assert_eq!(
        refused["failure"]["stepIndex"],
        slides.len() - 1,
        "{refused}"
    );
    assert!(
        session
            .snapshot()
            .unwrap()
            .slides
            .iter()
            .all(|slide| slide.hidden != Some(true))
    );
    let mut with_new: Vec<serde_json::Value> = slides.iter().map(|id| hide(id)).collect();
    with_new.push(serde_json::json!({"op": "insertSlide", "after": slides[0]}));
    let kept = batch(&session, serde_json::Value::Array(with_new));
    assert_eq!(kept["ok"], true, "a new slide stays shown: {kept}");
    assert!(session.undo());
    assert_eq!(
        batch(&session, serde_json::json!([hide(&slides[0])]))["ok"],
        true
    );
    let mut duplicated =
        vec![serde_json::json!({"op": "duplicateSlide", "target": {"slideId": slides[0]}})];
    duplicated.extend(slides[1..].iter().map(|id| hide(id)));
    let duplicated = batch(&session, serde_json::Value::Array(duplicated));
    assert_eq!(
        duplicated["failure"]["code"], "invalid-step",
        "a copy of a hidden slide is hidden: {duplicated}"
    );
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

const FOUR_THREE: SlideSize = SlideSize {
    width_emu: 9_144_000,
    height_emu: 6_858_000,
    size_type: None,
};

fn shape_by_id(snapshot: &pptx_edit::DeckSnapshot, id: &str) -> pptx_edit::ShapeSnapshot {
    snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .find(|shape| shape.id == id)
        .unwrap_or_else(|| panic!("shape {id} is missing"))
        .clone()
}

#[test]
fn a_grown_table_scales_once_with_the_slide_size() {
    let session = DeckSession::open(&deck(8_001), 8_002).unwrap();
    let slide = ids(&session)[0].clone();
    let table = session
        .add_table(
            &context(),
            &slide,
            &pptx_edit::TableDraft {
                name: Some("Grid".into()),
                rect: None,
                rows: 2,
                columns: 2,
                cells: Vec::new(),
            },
        )
        .unwrap()
        .shape_id;
    session
        .insert_table_row(
            &context(),
            &slide,
            &table,
            1,
            pptx_edit::TableInsertPosition::After,
            &[],
        )
        .unwrap();
    let grown = shape_by_id(&session.snapshot().unwrap(), &table);
    session
        .set_slide_size(&context(), &FOUR_THREE, SlideSizeMode::Scale)
        .unwrap();
    let scaled = shape_by_id(&session.snapshot().unwrap(), &table);
    let expected = (grown.height as f64 * 0.75).round() as i64;
    assert!(
        (scaled.height - expected).abs() <= 2,
        "{} scaled to {}, not {expected}",
        grown.height,
        scaled.height
    );
    assert!((scaled.width - (grown.width as f64 * 0.75).round() as i64).abs() <= 2);
    let (_, reopened) = reopen(&session, 8_003);
    let read = reopened.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| shape.name == "Grid")
        .unwrap()
        .clone();
    assert!(
        (read.height - scaled.height).abs() <= 2,
        "{} vs {}",
        read.height,
        scaled.height
    );
}

#[test]
fn masters_two_replicas_materialize_scale_once() {
    let bytes = deck(8_011);
    let left = DeckSession::open(&bytes, 8_012).unwrap();
    let right =
        DeckSession::open_from_update_with_source(&left.encode_state_as_update_v1(), &bytes, 8_013)
            .unwrap();
    left.materialize_masters().unwrap();
    right.materialize_masters().unwrap();
    sync(&left, &right);
    left.set_slide_size(&context(), &FOUR_THREE, SlideSizeMode::Scale)
        .unwrap();
    sync(&left, &right);
    let saved = left.save().unwrap();
    assert_eq!(saved, right.save().unwrap());
    let reopened = DeckSession::open(&saved, 8_014).unwrap();
    let layout = reopened
        .package()
        .layouts
        .iter()
        .find(|layout| layout.part_path == TITLE)
        .unwrap();
    assert_eq!(
        pptx_edit_test_base(&layout.shapes[0]).x,
        (685_800.0_f64 * 0.75).round() as i64,
        "the layout is scaled once"
    );
}

#[test]
fn masters_from_an_update_without_the_source_do_not_duplicate() {
    let bytes = deck(8_021);
    let left = DeckSession::open(&bytes, 8_022).unwrap();
    let right = DeckSession::open_from_update(&left.encode_state_as_update_v1(), 8_023).unwrap();
    left.materialize_masters().unwrap();
    let _ = right.materialize_masters();
    sync(&left, &right);
    left.set_slide_size(&context(), &FOUR_THREE, SlideSizeMode::Scale)
        .unwrap();
    let saved = left.save().unwrap();
    let reopened = DeckSession::open(&saved, 8_024).unwrap();
    let layout = reopened
        .package()
        .layouts
        .iter()
        .find(|layout| layout.part_path == TITLE)
        .unwrap();
    assert_eq!(
        pptx_edit_test_base(&layout.shapes[0]).x,
        (685_800.0_f64 * 0.75).round() as i64,
        "the layout is scaled once"
    );
}

#[test]
fn master_and_layout_ids_are_refused_where_slides_are_meant() {
    let session = DeckSession::open(&deck(8_031), 8_032).unwrap();
    session.materialize_masters().unwrap();
    let layout = "layout:1";
    assert!(session.duplicate_slide(&context(), layout, 0).is_err());
    assert!(
        session
            .set_slide_notes(&context(), layout, "notes")
            .is_err()
    );
    assert!(
        session
            .set_slide_layout(&context(), layout, CONTENT, &[])
            .is_err()
    );
    assert!(session.set_slide_hidden(&context(), layout, true).is_err());
    assert!(
        session
            .add_comment(&context(), layout, "A", "A", "hi", "", 0, 0)
            .is_err()
    );
    assert_eq!(session.slide_ids().unwrap().len(), 5);
    let notes = batch(
        &session,
        serde_json::json!([{"op": "setSlideNotes", "target": {"slideId": layout}, "text": "x"}]),
    );
    assert_eq!(notes["ok"], false, "{notes}");
    for step in [
        serde_json::json!({"op": "duplicateSlide", "target": {"slideId": layout}}),
        serde_json::json!({"op": "setSlideHidden", "target": {"slideId": layout}, "hidden": true}),
        serde_json::json!({"op": "insertSlide", "after": layout}),
        serde_json::json!({"op": "setSlideLayout", "target": {"slideId": layout},
                           "layoutPartPath": CONTENT}),
    ] {
        let refused = batch(&session, serde_json::json!([step]));
        assert_eq!(refused["ok"], false, "{refused}");
    }
}

#[test]
fn a_layout_background_is_set_through_a_batch_and_saved() {
    let session = DeckSession::open(&deck(8_041), 8_042).unwrap();
    let layout = session
        .masters()
        .into_iter()
        .find(|entry| entry.part_path == TITLE)
        .unwrap();
    let outcome = batch(
        &session,
        serde_json::json!([{"op": "setSlideBackground", "target": {"slideId": layout.id},
                            "background": {"type": "solid", "color": {"rgb": "112233"}}}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let (bytes, _) = reopen(&session, 8_043);
    assert!(
        part(&bytes, TITLE).contains("112233"),
        "{}",
        part(&bytes, TITLE)
    );
}

#[test]
fn two_replicas_adding_the_first_section_make_one_default() {
    let bytes = deck(8_051);
    let left = DeckSession::open(&bytes, 8_052).unwrap();
    let right = DeckSession::open(&bytes, 8_053).unwrap();
    let slides = ids(&left);
    left.add_section(&context(), &slides[2], "Left", None)
        .unwrap();
    right
        .add_section(&context(), &slides[3], "Right", None)
        .unwrap();
    sync(&left, &right);
    assert_eq!(left.sections().unwrap(), right.sections().unwrap());
    assert_eq!(
        section_names(&left),
        [
            ("Default Section".to_owned(), 2),
            ("Left".to_owned(), 1),
            ("Right".to_owned(), 2)
        ]
    );
}

#[test]
fn a_section_move_keeps_a_slide_inserted_into_it_at_once() {
    let bytes = deck(8_061);
    let left = DeckSession::open(&bytes, 8_062).unwrap();
    let right = DeckSession::open(&bytes, 8_063).unwrap();
    let slides = ids(&left);
    let moved = left
        .add_section(&context(), &slides[2], "Moved", None)
        .unwrap();
    sync(&left, &right);
    left.move_section(&context(), &moved.section_id, 0).unwrap();
    let inserted = right.insert_slide(&context(), 3, None).unwrap().slide_id;
    sync(&left, &right);
    assert_eq!(left.sections().unwrap(), right.sections().unwrap());
    let sections = left.sections().unwrap();
    assert_eq!(sections[0].name, "Moved");
    assert_eq!(
        sections[0].slide_ids,
        [
            slides[2].clone(),
            inserted,
            slides[3].clone(),
            slides[4].clone()
        ]
    );
}

#[test]
fn a_section_move_and_a_slide_move_at_once_list_the_slide_once() {
    let bytes = deck(8_071);
    let left = DeckSession::open(&bytes, 8_072).unwrap();
    let right = DeckSession::open(&bytes, 8_073).unwrap();
    let slides = ids(&left);
    let moved = left
        .add_section(&context(), &slides[2], "Moved", None)
        .unwrap();
    sync(&left, &right);
    left.move_section(&context(), &moved.section_id, 1).unwrap();
    left.move_section(&context(), &moved.section_id, 0).unwrap();
    right.move_slide(&context(), &slides[3], 0).unwrap();
    sync(&left, &right);
    assert_eq!(left.snapshot().unwrap(), right.snapshot().unwrap());
    let sections = left.sections().unwrap();
    assert_eq!(
        sections[0].slide_ids,
        [slides[2].clone(), slides[4].clone()]
    );
    assert_eq!(
        sections[1].slide_ids,
        [slides[3].clone(), slides[0].clone(), slides[1].clone()]
    );
}

#[test]
fn a_rule_at_the_origin_scales_and_centres() {
    let session = DeckSession::open(&deck(8_081), 8_082).unwrap();
    let slide = ids(&session)[0].clone();
    let line = session
        .add_line(
            &context(),
            &slide,
            &pptx_edit::LineDraft {
                name: "Rule".into(),
                start: pptx_edit::LinePoint { x: 0, y: 0 },
                end: pptx_edit::LinePoint { x: 4_000_000, y: 0 },
                stroke: pptx_edit::ShapeStroke {
                    color: Some("#000000".into()),
                    width_pt: Some(4.0),
                    dash: None,
                    head_end: None,
                    tail_end: None,
                },
            },
        )
        .unwrap()
        .shape_id;
    session
        .set_slide_size(&context(), &FOUR_THREE, SlideSizeMode::Scale)
        .unwrap();
    let rule = shape_by_id(&session.snapshot().unwrap(), &line);
    assert_eq!(
        (rule.x, rule.y, rule.width, rule.height),
        (0, 857_250, 3_000_000, 0)
    );
    let width = rule.outline.as_ref().unwrap().width.unwrap();
    assert!((width - 3.0 * 12_700.0).abs() < 1.0, "line width {width}");
}

#[test]
fn scaling_scales_text_sizes_insets_and_comments() {
    let session = DeckSession::open(&deck(8_091), 8_092).unwrap();
    let slide = ids(&session)[0].clone();
    let text_box = session
        .add_text_box(
            &context(),
            &slide,
            &pptx_edit::ShapeDraft {
                name: "Box".into(),
                rect: pptx_edit::ShapeRect {
                    x: 1_000_000,
                    y: 1_000_000,
                    width: 4_000_000,
                    height: 1_000_000,
                },
                text: "Sized".into(),
                style: TextStyle {
                    font_size_pt: Some(20.0),
                    ..TextStyle::default()
                },
                autofit: None,
                text_insets: Some(pptx_edit::TextInsets {
                    left: Some(200_000),
                    top: Some(100_000),
                    right: None,
                    bottom: None,
                }),
            },
        )
        .unwrap()
        .shape_id;
    let comment = session
        .add_comment(&context(), &slide, "A", "A", "hi", "", 1_000_000, 2_000_000)
        .unwrap();
    session
        .set_slide_size(&context(), &FOUR_THREE, SlideSizeMode::Scale)
        .unwrap();
    let snapshot = session.snapshot().unwrap();
    let scaled = shape_by_id(&snapshot, &text_box);
    assert_eq!(
        scaled.text_stories[0].paragraphs[0].runs[0]
            .style
            .font_size_pt,
        Some(15.0)
    );
    let insets = scaled.text_insets.unwrap();
    assert_eq!((insets.left, insets.top), (Some(150_000), Some(75_000)));
    let placed = snapshot
        .comments
        .iter()
        .find(|entry| entry.id == comment.comment_id)
        .unwrap();
    assert_eq!((placed.x_emu, placed.y_emu), (750_000, 1_500_000 + 857_250));
}

#[test]
fn two_replicas_resizing_at_once_keep_one_size_and_its_scale() {
    let bytes = deck(8_101);
    let left = DeckSession::open(&bytes, 8_102).unwrap();
    let right = DeckSession::open(&bytes, 8_103).unwrap();
    let shape = left.snapshot().unwrap().slides[0].shapes[0].clone();
    left.set_slide_size(&context(), &FOUR_THREE, SlideSizeMode::Scale)
        .unwrap();
    right
        .set_slide_size(
            &context(),
            &SlideSize {
                width_emu: 12_192_000,
                height_emu: 9_144_000,
                size_type: None,
            },
            SlideSizeMode::Keep,
        )
        .unwrap();
    sync(&left, &right);
    let merged = left.snapshot().unwrap();
    assert_eq!(merged, right.snapshot().unwrap());
    let placed = &merged.slides[0].shapes[0];
    if merged.width_emu == 9_144_000 {
        assert_eq!(merged.height_emu, 6_858_000);
        assert_eq!(placed.width, (shape.width as f64 * 0.75).round() as i64);
    } else {
        assert_eq!(
            (merged.width_emu, merged.height_emu),
            (12_192_000, 9_144_000)
        );
        assert_eq!(placed.width, shape.width, "kept content keeps its size");
    }
}

#[test]
fn batch_slide_size_refuses_unknown_types_and_applies_a_custom_size() {
    let session = DeckSession::open(&deck(8_111), 8_112).unwrap();
    session
        .set_slide_size(
            &context(),
            &SlideSize {
                width_emu: 9_144_000,
                height_emu: 6_858_000,
                size_type: Some("screen4x3".into()),
            },
            SlideSizeMode::Keep,
        )
        .unwrap();
    let custom = batch(
        &session,
        serde_json::json!([{"op": "setSlideSize", "size": {"widthEmu": 9_144_000,
                                                            "heightEmu": 6_858_000}}]),
    );
    assert_eq!(custom["ok"], true, "{custom}");
    assert_eq!(session.slide_size().unwrap().size_type, None);
    let request: pptx_edit::EditRequest = serde_json::from_value(serde_json::json!({
        "expectVersion": session.version(),
        "source": "agent",
        "steps": [{"op": "setSlideSize", "size": {"widthEmu": 9_144_000, "heightEmu": 6_858_000,
                                                  "sizeType": "bogus"}}],
    }))
    .unwrap();
    let outcome = session.apply_edits(&request).expect("refused, not failed");
    let outcome: serde_json::Value =
        serde_json::from_str(&pptx_edit::outcome_json(&outcome).unwrap()).unwrap();
    assert_eq!(outcome["failure"]["code"], "invalid-step", "{outcome}");
}

#[test]
fn a_text_box_named_like_a_layout_does_not_materialize_masters() {
    let session = DeckSession::open(&deck(8_121), 8_122).unwrap();
    let slide = ids(&session)[0].clone();
    let outcome = batch(
        &session,
        serde_json::json!([{"op": "addTextBox", "target": {"slideId": slide},
                            "rect": {"x": 0, "y": 0, "width": 1_000_000, "height": 500_000},
                            "text": "layout:1", "name": "master:0"}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert!(!session.masters_materialized());
}

#[test]
fn hiding_and_showing_a_slide_again_saves_the_source_unchanged() {
    let bytes = deck(8_131);
    let untouched = DeckSession::open(&bytes, 8_132).unwrap().save().unwrap();
    let session = DeckSession::open(&bytes, 8_133).unwrap();
    let slide = ids(&session)[1].clone();
    session.set_slide_hidden(&context(), &slide, true).unwrap();
    session.set_slide_hidden(&context(), &slide, false).unwrap();
    assert_eq!(session.save().unwrap(), untouched);
}

#[test]
fn the_first_section_takes_the_name_the_caller_gives() {
    let session = DeckSession::open(&deck(8_141), 8_142).unwrap();
    let slides = ids(&session);
    session
        .add_section(
            &context(),
            &slides[2],
            "Middle",
            Some("Sección predeterminada"),
        )
        .unwrap();
    assert_eq!(
        section_names(&session),
        [
            ("Sección predeterminada".to_owned(), 2),
            ("Middle".to_owned(), 3)
        ]
    );
    let (bytes, _) = reopen(&session, 8_143);
    assert!(part(&bytes, "ppt/presentation.xml").contains(r#"name="Sección predeterminada""#));
    let outcome = batch(
        &DeckSession::open(&deck(8_144), 8_145).unwrap(),
        serde_json::json!([{"op": "addSection", "before": {"slideId": slides[1]}, "name": "Two",
                            "firstName": "Uno"}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
}

#[test]
fn slides_open_a_later_section_and_fill_an_empty_one() {
    let session = DeckSession::open(&deck(8_151), 8_152).unwrap();
    let slides = ids(&session);
    let second = session
        .add_section(&context(), &slides[3], "Second", None)
        .unwrap()
        .section_id;
    session
        .move_slide_in_section(&context(), &slides[0], 2, &second)
        .unwrap();
    let sections = session.sections().unwrap();
    assert_eq!(
        sections[0].slide_ids,
        [slides[1].clone(), slides[2].clone()]
    );
    assert_eq!(
        sections[1].slide_ids,
        [slides[0].clone(), slides[3].clone(), slides[4].clone()]
    );
    let inserted = session
        .insert_slide_in_section(&context(), 2, &second, None, false)
        .unwrap()
        .slide_id;
    assert_eq!(session.sections().unwrap()[1].slide_ids[0], inserted);
    let last = session
        .add_section(&context(), &slides[4], "Last", None)
        .unwrap()
        .section_id;
    session.move_slide(&context(), &slides[4], 0).unwrap();
    assert!(session.sections().unwrap()[2].slide_ids.is_empty());
    session
        .move_slide_in_section(&context(), &slides[1], 5, &last)
        .unwrap();
    assert_eq!(
        session.sections().unwrap()[2].slide_ids,
        [slides[1].clone()]
    );
    assert!(
        session
            .move_slide_in_section(&context(), &slides[2], 0, &last)
            .is_err(),
        "an index outside the section is refused"
    );
    let (_, reopened) = reopen(&session, 8_153);
    assert_eq!(section_names(&reopened), section_names(&session));
    assert_eq!(reopened.slide_ids().unwrap().len(), 6);

    let outcome = batch(
        &session,
        serde_json::json!([{"op": "moveSlide", "target": {"slideId": slides[1]}, "index": 2,
                            "sectionId": second}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert_eq!(session.sections().unwrap()[1].slide_ids[0], slides[1]);
    let outside = batch(
        &session,
        serde_json::json!([{"op": "moveSlide", "target": {"slideId": slides[1]}, "index": 0,
                            "sectionId": last}]),
    );
    assert_eq!(outside["failure"]["code"], "invalid-step", "{outside}");
}

#[test]
fn undo_in_the_master_view_leaves_slide_edits_alone() {
    let session = DeckSession::open(&deck(8_161), 8_162).unwrap();
    let slide = ids(&session)[0].clone();
    session.set_slide_hidden(&context(), &slide, true).unwrap();
    session.materialize_masters().unwrap();
    session.set_master_view(true);
    assert!(!session.can_undo(), "the slide edit is out of view");
    assert!(!session.undo());
    assert_eq!(session.snapshot().unwrap().slides[0].hidden, Some(true));
    let layout = "layout:1";
    let title = session.master_shape_ids(layout).unwrap()[0].clone();
    session
        .move_shape(&context(), layout, &title, 10, 20)
        .unwrap();
    session.add_undo_barrier();
    assert!(session.can_undo());
    assert!(session.undo());
    assert!(!session.can_undo());
    assert!(session.can_redo());
    assert!(session.redo());
    session.set_master_view(false);
    assert!(session.undo(), "the slides undo the master edit they show");
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap().slides[0].hidden, None);
}

#[cfg(feature = "engine")]
#[test]
fn undoing_a_layout_edit_reports_the_slides_on_it() {
    let session = DeckSession::open(&deck(8_171), 8_172).unwrap();
    session.materialize_masters().unwrap();
    let layout = session
        .masters()
        .into_iter()
        .find(|entry| entry.part_path == TITLE)
        .unwrap();
    let title = session.master_shape_ids(&layout.id).unwrap()[0].clone();
    session
        .move_shape(&context(), &layout.id, &title, 10, 20)
        .unwrap();
    session.add_undo_barrier();
    let snapshot = session.snapshot().unwrap();
    let on_layout: Vec<String> = snapshot
        .slides
        .iter()
        .filter(|slide| slide.layout_part_path.as_deref() == Some(TITLE))
        .map(|slide| slide.id.clone())
        .collect();
    assert!(!on_layout.is_empty());
    let receipt = session.history_step(false).unwrap().changed_slide_ids;
    for slide in &on_layout {
        assert!(
            receipt.contains(slide),
            "{slide} is missing from {receipt:?}"
        );
    }
}

#[test]
fn a_background_image_the_file_holds_is_not_written_twice() {
    let session = DeckSession::open(&deck(8_181), 8_182).unwrap();
    let slide = ids(&session)[0].clone();
    session
        .add_picture(
            &context(),
            &slide,
            &pptx_edit::PictureDraft {
                name: "Image".into(),
                rect: pptx_edit::ShapeRect {
                    x: 0,
                    y: 0,
                    width: 1_000_000,
                    height: 500_000,
                },
                content_type: "image/png".into(),
                media_bytes: png(),
            },
        )
        .unwrap();
    let (_, reopened) = reopen(&session, 8_183);
    let second = reopened.slide_ids().unwrap()[1].clone();
    reopened
        .set_slide_background_draft(
            &context(),
            &second,
            &SlideBackgroundDraft::Picture {
                picture: PictureMedia {
                    content_type: "image/png".into(),
                    media_bytes: png(),
                },
            },
        )
        .unwrap();
    let (bytes, again) = reopen(&reopened, 8_184);
    let media: Vec<String> = ooxml_opc::unzip_parts(&bytes)
        .unwrap()
        .into_iter()
        .map(|(name, _)| name)
        .filter(|name| name.starts_with("ppt/media/"))
        .collect();
    assert_eq!(media.len(), 1, "{media:?}");
    assert_eq!(
        again.package().slides[1]
            .background_picture
            .as_ref()
            .unwrap()
            .media_part_path
            .as_deref(),
        Some(media[0].as_str())
    );
}

#[test]
fn a_placeholder_with_its_own_place_but_no_extent_scales_its_layout_extent() {
    let bytes = deck(8_191);
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let (_, xml) = parts
        .iter_mut()
        .find(|(name, _)| name == "ppt/slides/slide2.xml")
        .unwrap();
    let text = String::from_utf8(xml.clone()).unwrap();
    let placed = text.replacen(
        "<p:spPr/>",
        r#"<p:spPr><a:xfrm><a:off x="100000" y="200000"/><a:ext cx="0" cy="0"/></a:xfrm></p:spPr>"#,
        1,
    );
    assert_ne!(placed, text, "{text}");
    *xml = placed.into_bytes();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let session = DeckSession::open(&bytes, 8_192).unwrap();
    let before = session.snapshot().unwrap().slides[1].shapes[0].clone();
    assert_eq!((before.x, before.y, before.width), (100_000, 200_000, 0));
    let layout = session
        .package()
        .layouts
        .iter()
        .find(|layout| layout.part_path == TITLE)
        .unwrap();
    let extent = pptx_edit_test_base(&layout.shapes[0]);
    session
        .set_slide_size(&context(), &FOUR_THREE, SlideSizeMode::Scale)
        .unwrap();
    let after = session.snapshot().unwrap().slides[1].shapes[0].clone();
    let width = (extent.width as f64 * 0.75).round() as i64;
    assert_eq!(
        (after.x, after.y, after.width),
        (75_000, 150_000 + 857_250, width)
    );
    let (_, reopened) = reopen(&session, 8_193);
    let read = reopened.snapshot().unwrap().slides[1].shapes[0].clone();
    assert_eq!((read.x, read.y, read.width), (after.x, after.y, width));
}
