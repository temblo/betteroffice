use std::collections::BTreeMap;

use pptx_edit::{
    CommentDraft, CommentFlavor, CommentSnapshot, DeckSession, EditCtx, EditFailureCode,
    EditRequest, ReadRequest, ShapeDraft, ShapeKind, ShapeRect, TextStyle,
};
use serde_json::json;
use yrs::{Map, MapRef, ReadTxn, Transact, Update, updates::decoder::Decode};

const DEMO: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const MODERN: &[u8] = include_bytes!("fixtures/modern-comments.pptx");
const NESTED: &[u8] = include_bytes!("fixtures/deck-schema-v2-nested-connectors.pptx");
const CREATED: &str = "2026-12-04T10:00:00.000Z";

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn sync(left: &DeckSession, right: &DeckSession) {
    let a = left.encode_state_as_update_v1();
    let b = right.encode_state_as_update_v1();
    left.apply_update_v1(&b).unwrap();
    right.apply_update_v1(&a).unwrap();
}

fn draft(text: &str, shape_id: Option<&str>) -> CommentDraft {
    CommentDraft {
        author: "Ana".to_owned(),
        initials: "A".to_owned(),
        text: text.to_owned(),
        created: CREATED.to_owned(),
        shape_id: shape_id.map(str::to_owned),
        ..CommentDraft::default()
    }
}

fn request(session: &DeckSession, steps: serde_json::Value) -> EditRequest {
    serde_json::from_value(json!({
        "expectVersion": session.version().to_string(),
        "source": "agent",
        "steps": steps,
    }))
    .unwrap()
}

#[test]
fn a_comment_on_a_shape_starts_at_its_top_right_and_keeps_its_point_when_the_shape_goes() {
    let session = DeckSession::open(DEMO, 7101).unwrap();
    let ctx = EditCtx::local("test");
    let slide = session.snapshot().unwrap().slides[0].clone();
    let shape = slide.shapes[0].clone();
    let receipt = session
        .add_comment_draft(&ctx, &slide.id, &draft("Check this", Some(&shape.id)))
        .unwrap();
    let comment = session.comments().unwrap().remove(0);
    assert_eq!(comment.id, receipt.comment_id);
    assert_eq!(comment.shape_id.as_deref(), Some(shape.id.as_str()));
    assert_eq!(
        (comment.x_emu, comment.y_emu),
        (shape.x + shape.width, shape.y)
    );

    let placed = session
        .add_comment_draft(
            &ctx,
            &slide.id,
            &CommentDraft {
                x_emu: Some(10),
                y_emu: Some(20),
                ..draft("Placed", Some(&shape.id))
            },
        )
        .unwrap();
    let placed = session
        .comments()
        .unwrap()
        .into_iter()
        .find(|comment| comment.id == placed.comment_id)
        .unwrap();
    assert_eq!((placed.x_emu, placed.y_emu), (10, 20));

    session.remove_shape(&ctx, &slide.id, &shape.id).unwrap();
    let after = session.comments().unwrap();
    assert_eq!(after.len(), 2);
    assert!(after.iter().all(|comment| comment.shape_id.is_none()));
    assert_eq!(
        (after[0].x_emu, after[0].y_emu),
        (comment.x_emu, comment.y_emu)
    );
    assert!(session.undo());
    assert_eq!(
        session.comments().unwrap()[0].shape_id.as_deref(),
        Some(shape.id.as_str())
    );
}

#[test]
fn a_comment_on_a_shape_inside_a_group_takes_the_group_box() {
    let session = DeckSession::open(NESTED, 7102).unwrap();
    let ctx = EditCtx::local("test");
    let slide = session.snapshot().unwrap().slides[0].clone();
    let group = slide
        .shapes
        .iter()
        .find(|shape| shape.kind == ShapeKind::Group && !shape.children.is_empty())
        .expect("fixture has a group");
    let child = &group.children[0];
    session
        .add_comment_draft(&ctx, &slide.id, &draft("Inside", Some(&child.id)))
        .unwrap();
    let comment = session.comments().unwrap().remove(0);
    assert_eq!(comment.shape_id.as_deref(), Some(child.id.as_str()));
    assert_eq!(
        (comment.x_emu, comment.y_emu),
        (group.x + group.width, group.y)
    );
}

#[test]
fn comment_drafts_refuse_unknown_shapes_empty_text_and_far_points() {
    let session = DeckSession::open(DEMO, 7103).unwrap();
    let ctx = EditCtx::local("test");
    let slides = session.snapshot().unwrap().slides;
    let other_shape = slides[1].shapes[0].id.clone();
    let before = session.encode_state_as_update_v1();
    assert!(
        session
            .add_comment_draft(&ctx, &slides[0].id, &draft("x", Some(&other_shape)))
            .is_err()
    );
    assert!(
        session
            .add_comment_draft(&ctx, &slides[0].id, &draft("", None))
            .is_err()
    );
    assert!(
        session
            .add_comment_draft(
                &ctx,
                &slides[0].id,
                &CommentDraft {
                    x_emu: Some(1 << 54),
                    ..draft("far", None)
                },
            )
            .is_err()
    );
    assert_eq!(session.encode_state_as_update_v1(), before);
}

#[test]
fn editing_a_modern_source_comment_rewrites_only_its_body() {
    let session = DeckSession::open(MODERN, 7104).unwrap();
    let ctx = EditCtx::local("test");
    let original = parts(&session.save().unwrap());
    let comments = session.comments().unwrap();
    let root = comments
        .iter()
        .find(|comment| comment.text == "Slide two comment.")
        .unwrap();
    let receipt = session
        .set_comment_text(&ctx, &root.id, "Edited & <checked>")
        .unwrap();
    assert_eq!(receipt.comment_id, root.id);
    let reply = comments
        .iter()
        .find(|comment| comment.text == "First reply 😀")
        .unwrap();
    session
        .set_comment_text(&ctx, &reply.id, "Reply\nwith two lines")
        .unwrap();
    let saved = session.save().unwrap();
    let output = parts(&saved);
    let changed: Vec<&String> = original
        .iter()
        .filter(|(path, bytes)| output.get(*path) != Some(bytes))
        .map(|(path, _)| path)
        .collect();
    assert_eq!(
        changed,
        [
            "ppt/comments/modernComment_256_499602D2.xml",
            "ppt/comments/modernComment_257_3ADE68B1.xml"
        ]
    );
    let second = String::from_utf8(output[changed[1]].clone()).unwrap();
    assert!(second.contains("Edited &amp; &lt;checked&gt;"), "{second}");
    assert!(second.contains("<pc:sldMk sldId=\"257\"/>"));
    let first = String::from_utf8(output[changed[0]].clone()).unwrap();
    assert!(first.contains("title=\"Review 😀\""));
    assert!(first.contains("<a:rPr lang=\"en-US\" b=\"1\"/><a:t>Needs a </a:t>"));
    let reopened = DeckSession::open(&saved, 7105).unwrap();
    let texts: Vec<String> = reopened
        .comments()
        .unwrap()
        .into_iter()
        .map(|comment| comment.text)
        .collect();
    assert!(texts.contains(&"Edited & <checked>".to_owned()));
    assert!(texts.contains(&"Reply\nwith two lines".to_owned()));
    assert_eq!(parts(&reopened.save().unwrap()), output);
    assert!(session.undo());
    assert!(session.undo());
    assert_eq!(parts(&session.save().unwrap()), original);
}

#[test]
fn editing_and_anchoring_round_trip_in_both_flavors() {
    for flavor in [CommentFlavor::Legacy, CommentFlavor::Modern] {
        let session = DeckSession::open(DEMO, 7106).unwrap();
        let ctx = EditCtx::local("test");
        session.set_comment_flavor(&ctx, flavor).unwrap();
        let slide = session.snapshot().unwrap().slides[0].clone();
        let shape = slide.shapes[0].clone();
        let root = session
            .add_comment_draft(&ctx, &slide.id, &draft("First", Some(&shape.id)))
            .unwrap();
        session
            .reply_to_comment(&ctx, &root.comment_id, "Ben", "B", "Reply", CREATED)
            .unwrap();
        let saved = session.save().unwrap();
        let reopened = DeckSession::open(&saved, 7107).unwrap();
        let comments = reopened.comments().unwrap();
        assert_eq!(comments.len(), 2, "{flavor:?}");
        let tolerance = if flavor == CommentFlavor::Legacy {
            1588
        } else {
            0
        };
        assert!((comments[0].x_emu - (shape.x + shape.width)).abs() <= tolerance);
        assert!((comments[0].y_emu - shape.y).abs() <= tolerance);
        reopened
            .set_comment_text(&ctx, &comments[0].id, "First, edited")
            .unwrap();
        reopened
            .set_comment_text(&ctx, &comments[1].id, "Reply, edited")
            .unwrap();
        let edited = reopened.save().unwrap();
        let before = parts(&saved);
        let after = parts(&edited);
        for (path, bytes) in &before {
            if !path.starts_with("ppt/comments/") {
                assert_eq!(&after[path], bytes, "{flavor:?} {path}");
            }
        }
        let again = DeckSession::open(&edited, 7108).unwrap();
        let texts: Vec<String> = again
            .comments()
            .unwrap()
            .into_iter()
            .map(|comment| comment.text)
            .collect();
        assert_eq!(texts, ["First, edited", "Reply, edited"], "{flavor:?}");
        assert_eq!(again.comment_flavor().unwrap(), flavor);
    }
}

#[test]
fn comment_edits_converge_on_two_replicas() {
    let left = DeckSession::open(DEMO, 7110).unwrap();
    let right = DeckSession::open(DEMO, 7111).unwrap();
    let ctx = EditCtx::local("test");
    left.set_comment_flavor(&ctx, CommentFlavor::Modern)
        .unwrap();
    sync(&left, &right);
    let slide = left.snapshot().unwrap().slides[0].clone();
    let shape = slide.shapes[0].id.clone();
    let root = left
        .add_comment_draft(&ctx, &slide.id, &draft("Root", Some(&shape)))
        .unwrap()
        .comment_id;
    sync(&left, &right);
    assert_eq!(right.comments().unwrap(), left.comments().unwrap());
    right
        .reply_to_comment(&ctx, &root, "Ben", "B", "From the right", CREATED)
        .unwrap();
    left.set_comment_text(&ctx, &root, "Root, edited on the left")
        .unwrap();
    right.set_comment_status(&ctx, &root, true).unwrap();
    sync(&left, &right);
    let comments = left.comments().unwrap();
    assert_eq!(comments, right.comments().unwrap());
    assert_eq!(comments.len(), 2);
    assert_eq!(comments[0].text, "Root, edited on the left");
    assert!(comments[0].resolved);
    assert_eq!(comments[0].shape_id.as_deref(), Some(shape.as_str()));

    left.set_comment_text(&ctx, &root, "Left wins or loses")
        .unwrap();
    right
        .set_comment_text(&ctx, &root, "Right wins or loses")
        .unwrap();
    sync(&left, &right);
    assert_eq!(left.comments().unwrap(), right.comments().unwrap());
    assert_eq!(left.save().unwrap(), right.save().unwrap());
}

#[test]
fn unchanged_comment_text_is_no_change() {
    let session = DeckSession::open(MODERN, 7112).unwrap();
    let ctx = EditCtx::local("test");
    let root = session.comments().unwrap().remove(0);
    let before = session.encode_state_as_update_v1();
    session
        .set_comment_text(&ctx, &root.id, &root.text)
        .unwrap();
    assert_eq!(session.encode_state_as_update_v1(), before);
    assert!(session.set_comment_text(&ctx, &root.id, "").is_err());
    assert!(session.set_comment_text(&ctx, "missing", "text").is_err());
    assert!(session.set_comment_text(&ctx, &root.id, "\u{1}").is_err());
    assert_eq!(session.encode_state_as_update_v1(), before);
}

#[test]
fn batches_add_comments_and_replies_and_name_them() {
    let session = DeckSession::open(DEMO, 7113).unwrap();
    let slide = session.snapshot().unwrap().slides[0].clone();
    let shape = slide.shapes[0].id.clone();
    let outcome = session
        .apply_edits(&request(
            &session,
            json!([
                {"op": "addComment", "target": {"slideId": slide.id}, "shapeId": shape,
                 "author": "Agent", "initials": "AG", "text": "Tighten this title"},
                {"op": "addComment", "target": {"slideId": slide.id}, "author": "Agent",
                 "text": "A point", "xEmu": 100, "yEmu": 200, "created": CREATED},
            ]),
        ))
        .unwrap()
        .unwrap();
    assert_eq!(outcome.receipts[0].comment_ids.len(), 1);
    let comments = session.comments().unwrap();
    assert_eq!(comments.len(), 2);
    let on_shape = comments
        .iter()
        .find(|comment| comment.id == outcome.receipts[0].comment_ids[0])
        .unwrap();
    assert_eq!(on_shape.shape_id.as_deref(), Some(shape.as_str()));
    assert_eq!(on_shape.author, "Agent");
    assert_eq!(on_shape.initials, "AG");
    let created = on_shape.created.clone().unwrap();
    assert_eq!(created.len(), 24, "{created}");
    assert!(created.ends_with('Z') && created.as_bytes()[10] == b'T');
    let point = comments
        .iter()
        .find(|comment| comment.id == outcome.receipts[1].comment_ids[0])
        .unwrap();
    assert_eq!((point.x_emu, point.y_emu), (100, 200));
    assert_eq!(point.created.as_deref(), Some(CREATED));

    let reply = session
        .apply_edits(&request(
            &session,
            json!([{"op": "replyToComment", "target": {"commentId": on_shape.id},
                    "author": "Agent", "text": "Done", "created": CREATED}]),
        ))
        .unwrap()
        .unwrap();
    let reply_id = reply.receipts[0].comment_ids[0].clone();
    let comments = session.comments().unwrap();
    let made = comments
        .iter()
        .find(|comment| comment.id == reply_id)
        .unwrap();
    assert_eq!(made.parent_id.as_deref(), Some(on_shape.id.as_str()));
    assert!(session.undo());
    assert_eq!(session.comments().unwrap().len(), 2);

    let read = session
        .read_content(&ReadRequest {
            slide_ids: Some(vec![slide.id.clone()]),
        })
        .unwrap()
        .unwrap();
    assert_eq!(read.comments.len(), 2);
    let other = session.snapshot().unwrap().slides[1].id.clone();
    let read = session
        .read_content(&ReadRequest {
            slide_ids: Some(vec![other]),
        })
        .unwrap()
        .unwrap();
    assert!(read.comments.is_empty());
}

#[test]
fn comment_steps_refuse_at_plan_time_and_change_nothing() {
    let session = DeckSession::open(DEMO, 7114).unwrap();
    let ctx = EditCtx::local("test");
    let slides = session.snapshot().unwrap().slides;
    let root = session
        .add_comment_draft(&ctx, &slides[0].id, &draft("Root", None))
        .unwrap()
        .comment_id;
    let reply = session
        .reply_to_comment(&ctx, &root, "Ben", "B", "Reply", CREATED)
        .unwrap()
        .comment_id;
    let before = session.encode_state_as_update_v1();
    let cases = [
        (
            json!({"op": "addComment", "target": {"slideId": "missing"}, "author": "A", "text": "t"}),
            EditFailureCode::MissingTarget,
        ),
        (
            json!({"op": "addComment", "target": {"slideId": slides[0].id}, "shapeId": slides[1].shapes[0].id, "author": "A", "text": "t"}),
            EditFailureCode::InvalidStep,
        ),
        (
            json!({"op": "addComment", "target": {"slideId": slides[0].id}, "author": "A", "text": ""}),
            EditFailureCode::InvalidStep,
        ),
        (
            json!({"op": "addComment", "target": {"slideId": slides[0].id}, "author": " ", "text": "t"}),
            EditFailureCode::InvalidStep,
        ),
        (
            json!({"op": "addComment", "target": {"slideId": slides[0].id}, "author": "A", "text": "t", "xEmu": 9007199254740993_i64}),
            EditFailureCode::InvalidStep,
        ),
        (
            json!({"op": "replyToComment", "target": {"commentId": "missing"}, "author": "A", "text": "t"}),
            EditFailureCode::MissingTarget,
        ),
        (
            json!({"op": "replyToComment", "target": {"commentId": reply}, "author": "A", "text": "t"}),
            EditFailureCode::InvalidStep,
        ),
        (
            json!({"op": "replyToComment", "target": {"commentId": root}, "author": "A", "text": "bad \u{1}"}),
            EditFailureCode::InvalidStep,
        ),
    ];
    for (step, code) in cases {
        let refused = session
            .apply_edits(&request(
                &session,
                json!([
                    {"op": "addComment", "target": {"slideId": slides[0].id}, "author": "A", "text": "first"},
                    step.clone()
                ]),
            ))
            .unwrap()
            .unwrap_err();
        assert_eq!(refused.failure.code, code, "{step}");
        assert_eq!(refused.failure.step_index, Some(1), "{step}");
        assert_eq!(session.encode_state_as_update_v1(), before, "{step}");
    }
}

#[test]
fn a_comment_on_a_shape_the_batch_removes_is_refused_at_plan_time() {
    let session = DeckSession::open(DEMO, 7120).unwrap();
    let slide = session.snapshot().unwrap().slides[0].clone();
    let shape = slide.shapes[0].id.clone();
    let other = slide.shapes[1].id.clone();
    let before = session.encode_state_as_update_v1();
    for steps in [
        json!([
            {"op": "removeShapes", "target": {"slideId": slide.id}, "shapeIds": [shape]},
            {"op": "addComment", "target": {"slideId": slide.id}, "shapeId": shape, "author": "A", "text": "t"},
        ]),
        json!([
            {"op": "addComment", "target": {"slideId": slide.id}, "shapeId": shape, "author": "A", "text": "t"},
            {"op": "removeShapes", "target": {"slideId": slide.id}, "shapeIds": [shape]},
        ]),
    ] {
        let refused = session
            .apply_edits(&request(&session, steps.clone()))
            .unwrap()
            .unwrap_err();
        assert_eq!(
            refused.failure.code,
            EditFailureCode::OverlappingSteps,
            "{steps}"
        );
        assert_eq!(refused.failure.step_index, Some(1), "{steps}");
        assert_eq!(refused.failure.conflicting_step_index, Some(0), "{steps}");
        assert_eq!(session.encode_state_as_update_v1(), before);
    }
    let applied = session
        .apply_edits(&request(
            &session,
            json!([
                {"op": "setShapeFill", "target": {"slideId": slide.id, "shapeId": shape}, "color": "#FF0000"},
                {"op": "addComment", "target": {"slideId": slide.id}, "shapeId": shape, "author": "A", "text": "t"},
                {"op": "removeShapes", "target": {"slideId": slide.id}, "shapeIds": [other]},
            ]),
        ))
        .unwrap()
        .unwrap();
    assert!(applied.applied);
}

#[test]
fn a_deck_whose_comments_are_all_on_deleted_slides_can_change_its_flavor() {
    let session = DeckSession::open(DEMO, 7121).unwrap();
    let ctx = EditCtx::local("test");
    assert_eq!(session.comment_flavor().unwrap(), CommentFlavor::Legacy);
    let slides = session.slide_ids().unwrap();
    session
        .add_comment_draft(&ctx, &slides[1], &draft("On a slide that goes", None))
        .unwrap();
    assert!(
        session
            .set_comment_flavor(&ctx, CommentFlavor::Modern)
            .is_err(),
        "a live comment fixes the flavor"
    );
    session.delete_slide(&ctx, &slides[1]).unwrap();
    assert!(session.comments().unwrap().is_empty());
    session
        .set_comment_flavor(&ctx, CommentFlavor::Modern)
        .unwrap();
    assert_eq!(session.comment_flavor().unwrap(), CommentFlavor::Modern);
    let saved = session.save().unwrap();
    let reopened = DeckSession::open(&saved, 7122).unwrap();
    assert!(reopened.comments().unwrap().is_empty());
}

#[test]
fn a_reply_to_a_thread_deleted_meanwhile_is_hidden_and_never_saved() {
    let left = DeckSession::open(DEMO, 7123).unwrap();
    let right = DeckSession::open(DEMO, 7124).unwrap();
    let ctx = EditCtx::local("test");
    left.set_comment_flavor(&ctx, CommentFlavor::Modern)
        .unwrap();
    let slide = left.slide_ids().unwrap()[0].clone();
    let root = left
        .add_comment_draft(&ctx, &slide, &draft("Root", None))
        .unwrap()
        .comment_id;
    left.reply_to_comment(&ctx, &root, "Ben", "B", "Kept reply", CREATED)
        .unwrap();
    sync(&left, &right);
    let late = right
        .reply_to_comment(&ctx, &root, "Cy", "C", "Late reply", CREATED)
        .unwrap()
        .comment_id;
    left.remove_comment(&ctx, &root).unwrap();
    sync(&left, &right);
    for session in [&left, &right] {
        assert!(
            session.comments().unwrap().is_empty(),
            "{:?}",
            session.comments()
        );
        let saved = session.save().unwrap();
        let reopened = DeckSession::open(&saved, 7125).unwrap();
        assert!(reopened.comments().unwrap().is_empty());
        assert!(
            session
                .set_comment_text(&ctx, &late, "Edited while hidden")
                .is_err()
        );
    }
    assert_eq!(left.save().unwrap(), right.save().unwrap());

    assert!(left.undo());
    sync(&left, &right);
    for session in [&left, &right] {
        let comments = session.comments().unwrap();
        assert_eq!(comments.len(), 3, "{comments:?}");
        assert!(comments.iter().any(
            |comment| comment.id == late && comment.parent_id.as_deref() == Some(root.as_str())
        ));
    }
    assert!(right.undo());
    sync(&left, &right);
    assert_eq!(left.comments().unwrap().len(), 2);
    assert_eq!(left.comments().unwrap(), right.comments().unwrap());
}

fn comment_part(saved: &[u8]) -> String {
    let parts = parts(saved);
    let (_, bytes) = parts
        .iter()
        .find(|(path, _)| path.starts_with("ppt/comments/") && path.contains("modernComment"))
        .expect("a modern comment part");
    String::from_utf8(bytes.clone()).unwrap()
}

fn anchored(comments: &[CommentSnapshot]) -> Vec<(Option<String>, i64, i64, String)> {
    comments
        .iter()
        .map(|comment| {
            (
                comment.shape_id.clone(),
                comment.x_emu,
                comment.y_emu,
                comment.text.clone(),
            )
        })
        .collect()
}

#[test]
fn modern_shape_anchors_save_as_monikers_and_reopen_on_their_shapes() {
    let session = DeckSession::open(DEMO, 7126).unwrap();
    let ctx = EditCtx::local("test");
    session
        .set_comment_flavor(&ctx, CommentFlavor::Modern)
        .unwrap();
    let slide = session.snapshot().unwrap().slides[0].clone();
    let shape = slide.shapes[1].clone();
    let added = session
        .add_text_box(
            &ctx,
            &slide.id,
            &ShapeDraft {
                name: "Added".to_owned(),
                rect: ShapeRect {
                    x: 500_000,
                    y: 600_000,
                    width: 1_000_000,
                    height: 400_000,
                },
                text: "Added".to_owned(),
                style: TextStyle::default(),
                autofit: None,
                text_insets: None,
            },
        )
        .unwrap()
        .shape_id;
    session
        .add_comment_draft(&ctx, &slide.id, &draft("On the shape", Some(&shape.id)))
        .unwrap();
    session
        .add_comment_draft(
            &ctx,
            &slide.id,
            &CommentDraft {
                x_emu: Some(shape.x + 7),
                y_emu: Some(shape.y + 9),
                ..draft("Inside the shape", Some(&shape.id))
            },
        )
        .unwrap();
    session
        .add_comment_draft(&ctx, &slide.id, &draft("On the new box", Some(&added)))
        .unwrap();
    session
        .add_comment_draft(
            &ctx,
            &slide.id,
            &CommentDraft {
                x_emu: Some(11),
                y_emu: Some(22),
                ..draft("On the slide", None)
            },
        )
        .unwrap();
    let before = session.comments().unwrap();
    let saved = session.save().unwrap();
    let xml = comment_part(&saved);
    assert_eq!(xml.matches("<ac:deMkLst").count(), 3, "{xml}");
    assert!(
        xml.contains(&format!(r#"<ac:spMk id="{}"/>"#, shape.source_id)),
        "{xml}"
    );
    assert!(
        xml.contains(&format!(r#"<p188:pos x="{}" y="0"/>"#, shape.width)),
        "{xml}"
    );
    assert!(xml.contains(r#"<p188:pos x="7" y="9"/>"#), "{xml}");
    assert!(xml.contains(r#"<p188:pos x="11" y="22"/>"#), "{xml}");
    assert_eq!(xml.matches("<pc:sldMkLst").count(), 1, "{xml}");

    let reopened = DeckSession::open(&saved, 7127).unwrap();
    let slide_after = reopened.snapshot().unwrap().slides[0].clone();
    let added_after = slide_after
        .shapes
        .iter()
        .find(|candidate| candidate.name == "Added")
        .unwrap()
        .id
        .clone();
    let expected: Vec<_> = anchored(&before)
        .into_iter()
        .map(|(shape_id, x, y, text)| {
            let shape_id = shape_id.map(|id| if id == added { added_after.clone() } else { id });
            (shape_id, x, y, text)
        })
        .collect();
    assert_eq!(anchored(&reopened.comments().unwrap()), expected);
    let again = reopened.save().unwrap();
    assert_eq!(parts(&again), parts(&saved));
}

#[test]
fn a_comment_on_a_grouped_shape_reopens_on_it() {
    let session = DeckSession::open(NESTED, 7128).unwrap();
    let ctx = EditCtx::local("test");
    session
        .set_comment_flavor(&ctx, CommentFlavor::Modern)
        .unwrap();
    let slide = session.snapshot().unwrap().slides[0].clone();
    let group = slide
        .shapes
        .iter()
        .find(|shape| shape.kind == ShapeKind::Group && !shape.children.is_empty())
        .unwrap();
    let child = group.children.last().unwrap();
    session
        .add_comment_draft(&ctx, &slide.id, &draft("Inside", Some(&child.id)))
        .unwrap();
    let before = session.comments().unwrap();
    let saved = session.save().unwrap();
    assert!(comment_part(&saved).contains(&format!(r#"id="{}""#, child.source_id)));
    let reopened = DeckSession::open(&saved, 7129).unwrap();
    assert_eq!(anchored(&reopened.comments().unwrap()), anchored(&before));
}

#[test]
fn a_shape_anchor_whose_shape_is_removed_saves_on_the_slide() {
    let session = DeckSession::open(DEMO, 7130).unwrap();
    let ctx = EditCtx::local("test");
    session
        .set_comment_flavor(&ctx, CommentFlavor::Modern)
        .unwrap();
    let slide = session.snapshot().unwrap().slides[0].clone();
    let shape = slide.shapes[1].clone();
    session
        .add_comment_draft(&ctx, &slide.id, &draft("On the shape", Some(&shape.id)))
        .unwrap();
    let reopened = DeckSession::open(&session.save().unwrap(), 7131).unwrap();
    let point = reopened.comments().unwrap()[0].clone();
    assert!(point.shape_id.is_some());
    reopened
        .remove_shape(&ctx, &slide.id, point.shape_id.as_deref().unwrap())
        .unwrap();
    let saved = reopened.save().unwrap();
    let xml = comment_part(&saved);
    assert!(!xml.contains("deMkLst"), "{xml}");
    assert!(xml.contains("sldMkLst"), "{xml}");
    let last = DeckSession::open(&saved, 7132).unwrap().comments().unwrap();
    assert_eq!(
        (last[0].shape_id.clone(), last[0].x_emu, last[0].y_emu),
        (None, point.x_emu, point.y_emu)
    );
}

#[test]
fn a_duplicated_slide_anchors_its_copied_comments_to_the_copied_shapes() {
    let left = DeckSession::open(DEMO, 7133).unwrap();
    let right = DeckSession::open(DEMO, 7134).unwrap();
    let ctx = EditCtx::local("test");
    left.set_comment_flavor(&ctx, CommentFlavor::Modern)
        .unwrap();
    let slide = left.snapshot().unwrap().slides[0].clone();
    let shape = slide.shapes[1].id.clone();
    left.add_comment_draft(&ctx, &slide.id, &draft("Copied", Some(&shape)))
        .unwrap();
    sync(&left, &right);
    let copy = right.duplicate_slide(&ctx, &slide.id, 1).unwrap().slide_id;
    sync(&left, &right);
    assert_eq!(left.comments().unwrap(), right.comments().unwrap());
    let copied_shape = left
        .snapshot()
        .unwrap()
        .slides
        .iter()
        .find(|candidate| candidate.id == copy)
        .unwrap()
        .shapes[1]
        .id
        .clone();
    let copied = left
        .comments()
        .unwrap()
        .into_iter()
        .find(|comment| comment.slide_id == copy)
        .unwrap();
    assert_eq!(copied.shape_id.as_deref(), Some(copied_shape.as_str()));
    let reopened = DeckSession::open(&left.save().unwrap(), 7135).unwrap();
    let snapshot = reopened.snapshot().unwrap();
    for (index, comment) in reopened.comments().unwrap().iter().enumerate() {
        let on = snapshot
            .slides
            .iter()
            .find(|candidate| candidate.id == comment.slide_id)
            .unwrap();
        assert_eq!(
            comment.shape_id.as_deref(),
            Some(on.shapes[1].id.as_str()),
            "{index}"
        );
    }
    assert_eq!(left.save().unwrap(), right.save().unwrap());
}

#[test]
fn a_comment_naming_a_shape_of_another_slide_reads_as_a_point() {
    let session = DeckSession::open(DEMO, 7136).unwrap();
    let ctx = EditCtx::local("test");
    let slides = session.snapshot().unwrap().slides;
    let comment = session
        .add_comment_draft(
            &ctx,
            &slides[0].id,
            &draft("Here", Some(&slides[0].shapes[1].id)),
        )
        .unwrap()
        .comment_id;
    let doc = yrs::Doc::with_client_id(7137);
    doc.transact_mut()
        .apply_update(Update::decode_v1(&session.encode_state_as_update_v1()).unwrap())
        .unwrap();
    let state = doc.transact().state_vector();
    {
        let mut txn = doc.transact_mut();
        let comments = txn.get_map("pptx:comments").unwrap();
        let entry: MapRef = comments.get(&txn, &comment).unwrap().cast().unwrap();
        entry.insert(&mut txn, "shapeId", slides[1].shapes[0].id.as_str());
    }
    session
        .apply_update_v1(&doc.transact().encode_diff_v1(&state))
        .unwrap();
    let read = session.comments().unwrap();
    assert_eq!(read.len(), 1);
    assert_eq!(read[0].shape_id, None);
}
