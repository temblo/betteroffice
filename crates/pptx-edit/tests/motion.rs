//! Slide transitions and animation effects in the live deck: read from the file, edited, merged
//! between replicas and saved so a fresh parse reads what was saved.

use pptx_edit::{
    AnimationClass, AnimationDraft, AnimationPatch, AnimationTrigger, DeckSession, EditCtx,
    EditError, SlideTransition, TransitionPatch,
};
use yrs::updates::decoder::Decode;
use yrs::{Any, Map, MapRef, Out, ReadTxn, StateVector, Transact, Update, WriteTxn};

const BASE: &[u8] = include_bytes!("../../pptx-render/tests/fixtures/prstgeom.pptx");
const ANIMATED: &str = include_str!("../../pptx-parse/tests/fixtures/animated-slide.xml");
const SLIDE: &str = "ppt/slides/slide1.xml";

fn context() -> EditCtx {
    EditCtx::local("test")
}

/// The fixture deck with its first slide animated, and a second slide saved after it.
fn animated_deck() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(BASE).unwrap();
    for (path, bytes) in &mut parts {
        if path == SLIDE {
            *bytes = ANIMATED.as_bytes().to_vec();
        }
    }
    let single = ooxml_opc::rezip_parts(&parts).unwrap();
    let session = DeckSession::open(&single, 1).unwrap();
    session
        .insert_slide_with_placeholders(&context(), 1, Some("ppt/slideLayouts/slideLayout2.xml"))
        .unwrap();
    session.save().unwrap()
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

fn slide_id(session: &DeckSession, index: usize) -> String {
    session.slide_ids().unwrap()[index].clone()
}

/// The live id of the shape with `p:cNvPr/@id` `source` on the slide.
fn shape(session: &DeckSession, slide: usize, source: u32) -> String {
    session.snapshot().unwrap().slides[slide]
        .shapes
        .iter()
        .find(|shape| shape.source_id == source)
        .unwrap()
        .id
        .clone()
}

fn effects(
    session: &DeckSession,
    slide: usize,
) -> Vec<(Option<String>, Option<String>, AnimationTrigger)> {
    session.snapshot().unwrap().slides[slide]
        .animations
        .iter()
        .map(|effect| {
            (
                effect.shape_id.clone(),
                effect.effect.clone(),
                effect.trigger,
            )
        })
        .collect()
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

fn draft(shape_id: &str, class: AnimationClass, effect: &str) -> AnimationDraft {
    AnimationDraft {
        shape_id: shape_id.to_owned(),
        class,
        effect: effect.to_owned(),
        direction: None,
        amount: None,
        trigger: None,
        delay_ms: None,
        duration_ms: None,
        by_paragraph: None,
        index: None,
    }
}

#[test]
fn a_deck_reads_its_transition_and_effects() {
    let session = DeckSession::open(&animated_deck(), 10).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    assert_eq!(
        slide.transition,
        Some(SlideTransition {
            kind: "reveal".to_owned(),
            direction: Some("right".to_owned()),
            through_black: true,
            duration_ms: 1600,
            advance_on_click: true,
            advance_after_ms: Some(3000),
        })
    );
    let title = shape(&session, 0, 2);
    let content = shape(&session, 0, 3);
    let badge = shape(&session, 0, 4);
    use AnimationTrigger::*;
    assert_eq!(
        effects(&session, 0),
        vec![
            (Some(title.clone()), Some("fade".to_owned()), OnClick),
            (Some(badge.clone()), Some("fly".to_owned()), WithPrevious),
            (
                Some(content.clone()),
                Some("wipe".to_owned()),
                AfterPrevious
            ),
            (Some(badge), Some("spin".to_owned()), OnClick),
            (Some(title.clone()), None, OnClick),
            (Some(title), Some("fade".to_owned()), AfterPrevious),
        ]
    );
    assert!(slide.animations[2].by_paragraph);
    assert_eq!(slide.animations[3].amount, Some(180.0));
    assert_eq!(slide.animations[4].class, AnimationClass::Path);
    assert!(snapshot.slides[1].animations.is_empty());
    assert_eq!(snapshot.slides[1].transition, None);
    let json = serde_json::to_value(&slide.animations[2]).unwrap();
    assert_eq!(json["byParagraph"], true);
    assert!(json.get("sourceNodes").is_none());
}

#[test]
fn an_untouched_deck_saves_its_slides_byte_equal() {
    let bytes = animated_deck();
    let session = DeckSession::open(&bytes, 20).unwrap();
    let other = slide_id(&session, 1);
    session
        .set_slide_notes(&context(), &other, "Speaker notes")
        .unwrap();
    let saved = session.save().unwrap();
    assert_eq!(part(&saved, SLIDE), ANIMATED);
}

#[test]
fn a_transition_edit_saves_and_reads_back() {
    let bytes = animated_deck();
    let session = DeckSession::open(&bytes, 30).unwrap();
    let first = slide_id(&session, 0);
    let second = slide_id(&session, 1);
    let push = TransitionPatch {
        kind: Some("push".to_owned()),
        direction: Some("up".to_owned()),
        duration_ms: Some(1234),
        advance_after_ms: Some(None),
        ..TransitionPatch::default()
    };
    assert!(
        session
            .set_slide_transition(&context(), &first, &push)
            .unwrap()
    );
    assert!(
        !session
            .set_slide_transition(&context(), &first, &push)
            .unwrap()
    );
    let fade = TransitionPatch {
        kind: Some("fade".to_owned()),
        through_black: Some(true),
        advance_on_click: Some(false),
        ..TransitionPatch::default()
    };
    session
        .set_slide_transition(&context(), &second, &fade)
        .unwrap();
    let expected_first = SlideTransition {
        kind: "push".to_owned(),
        direction: Some("up".to_owned()),
        through_black: false,
        duration_ms: 1234,
        advance_on_click: true,
        advance_after_ms: None,
    };
    let expected_second = SlideTransition {
        kind: "fade".to_owned(),
        direction: None,
        through_black: true,
        duration_ms: 700,
        advance_on_click: false,
        advance_after_ms: None,
    };
    assert_eq!(
        session.slide_transition(&first).unwrap(),
        Some(expected_first.clone())
    );
    let (saved, reopened) = reopen(&session, 31);
    assert_eq!(
        reopened.package().slides[0].transition,
        Some(expected_first)
    );
    assert_eq!(
        reopened.package().slides[1].transition,
        Some(expected_second)
    );
    let xml = part(&saved, SLIDE);
    assert!(xml.contains("<p:timing>"), "the effects stay");
    assert_eq!(
        reopened.package().slides[0].animations.len(),
        session.snapshot().unwrap().slides[0].animations.len()
    );
    let none = TransitionPatch {
        kind: Some("none".to_owned()),
        advance_on_click: Some(true),
        ..TransitionPatch::default()
    };
    reopened
        .set_slide_transition(&context(), &slide_id(&reopened, 0), &none)
        .unwrap();
    let (saved, again) = reopen(&reopened, 32);
    let xml = part(&saved, SLIDE);
    assert!(
        !xml.contains("<p:transition") && !xml.contains("AlternateContent"),
        "{xml}"
    );
    assert_eq!(again.package().slides[0].transition, None);
}

#[test]
fn transition_edits_are_checked() {
    let session = DeckSession::open(&animated_deck(), 40).unwrap();
    let first = slide_id(&session, 0);
    for patch in [
        TransitionPatch {
            kind: Some("vortex".to_owned()),
            ..TransitionPatch::default()
        },
        TransitionPatch {
            kind: Some("fade".to_owned()),
            direction: Some("left".to_owned()),
            ..TransitionPatch::default()
        },
        TransitionPatch {
            kind: Some("push".to_owned()),
            through_black: Some(true),
            ..TransitionPatch::default()
        },
        TransitionPatch {
            duration_ms: Some(0),
            ..TransitionPatch::default()
        },
        TransitionPatch {
            advance_after_ms: Some(Some(86_400_001)),
            ..TransitionPatch::default()
        },
    ] {
        assert!(
            matches!(
                session.set_slide_transition(&context(), &first, &patch),
                Err(EditError::InvalidAnimation(_))
            ),
            "{patch:?}"
        );
    }
    let wipe = TransitionPatch {
        kind: Some("wipe".to_owned()),
        ..TransitionPatch::default()
    };
    session
        .set_slide_transition(&context(), &first, &wipe)
        .unwrap();
    let transition = session.slide_transition(&first).unwrap().unwrap();
    assert_eq!(
        transition.direction.as_deref(),
        Some("right"),
        "reveal's direction carries over"
    );
    assert!(!transition.through_black);
}

#[test]
fn effects_are_added_changed_moved_and_removed_and_saved() {
    let session = DeckSession::open(&animated_deck(), 50).unwrap();
    let first = slide_id(&session, 0);
    let content = shape(&session, 0, 3);
    let badge = shape(&session, 0, 4);
    let ids: Vec<String> = session.snapshot().unwrap().slides[0]
        .animations
        .iter()
        .map(|effect| effect.id.clone())
        .collect();
    let receipt = session
        .add_animation(
            &context(),
            &first,
            &AnimationDraft {
                index: Some(0),
                direction: Some("left".to_owned()),
                ..draft(&badge, AnimationClass::Entrance, "wipe")
            },
        )
        .unwrap();
    assert_eq!(receipt.index, 0);
    let pulse = session
        .add_animation(
            &context(),
            &first,
            &AnimationDraft {
                trigger: Some(AnimationTrigger::AfterPrevious),
                delay_ms: Some(300),
                ..draft(&content, AnimationClass::Emphasis, "pulse")
            },
        )
        .unwrap();
    assert!(
        session
            .set_animation(
                &context(),
                &first,
                &ids[3],
                &AnimationPatch {
                    amount: Some(90.0),
                    direction: Some("clockwise".to_owned()),
                    ..AnimationPatch::default()
                },
            )
            .unwrap()
    );
    assert!(
        session
            .set_animation(
                &context(),
                &first,
                &ids[1],
                &AnimationPatch {
                    trigger: Some(AnimationTrigger::AfterPrevious),
                    delay_ms: Some(125),
                    ..AnimationPatch::default()
                },
            )
            .unwrap()
    );
    assert!(
        session
            .remove_animation(&context(), &first, &ids[4])
            .unwrap()
    );
    assert!(
        session
            .move_animation(&context(), &first, &pulse.animation_id, 1)
            .unwrap()
    );
    assert!(
        !session
            .move_animation(&context(), &first, &pulse.animation_id, 1)
            .unwrap()
    );
    let live = session.snapshot().unwrap().slides[0].animations.clone();
    let order: Vec<&str> = live.iter().map(|effect| effect.id.as_str()).collect();
    assert_eq!(
        order,
        [
            receipt.animation_id.as_str(),
            pulse.animation_id.as_str(),
            &ids[0],
            &ids[1],
            &ids[2],
            &ids[3],
            &ids[5],
        ]
    );
    let (saved, reopened) = reopen(&session, 51);
    let read = &reopened.package().slides[0].animations;
    let summary: Vec<(Option<&str>, Option<&str>, AnimationTrigger, u32)> = read
        .iter()
        .map(|effect| {
            (
                effect.effect.as_deref(),
                effect.direction.as_deref(),
                effect.trigger,
                effect.delay_ms,
            )
        })
        .collect();
    use AnimationTrigger::*;
    assert_eq!(
        summary,
        vec![
            (Some("wipe"), Some("left"), OnClick, 0),
            (Some("pulse"), None, AfterPrevious, 300),
            (Some("fade"), None, OnClick, 0),
            (Some("fly"), Some("left"), AfterPrevious, 125),
            (Some("wipe"), Some("bottom"), AfterPrevious, 250),
            (Some("spin"), Some("clockwise"), OnClick, 0),
            (Some("fade"), None, AfterPrevious, 0),
        ]
    );
    assert_eq!(read[5].amount, Some(90.0));
    assert!(read[4].by_paragraph);
    let xml = part(&saved, SLIDE);
    assert!(xml.contains("interactiveSeq"));
    assert!(!xml.contains("animMotion"));
    assert_eq!(
        reopened.snapshot().unwrap().slides[0].transition,
        session.snapshot().unwrap().slides[0].transition
    );
}

#[test]
fn a_by_paragraph_build_on_new_text_writes_one_effect_per_paragraph() {
    let session = DeckSession::open(&animated_deck(), 55).unwrap();
    let second = slide_id(&session, 1);
    let receipt = session
        .add_text_box(
            &context(),
            &second,
            &pptx_edit::ShapeDraft {
                name: "List".to_owned(),
                rect: pptx_edit::ShapeRect {
                    x: 100_000,
                    y: 100_000,
                    width: 4_000_000,
                    height: 2_000_000,
                },
                text: "One\nTwo\nThree".to_owned(),
                style: Default::default(),
                autofit: None,
                text_insets: None,
            },
        )
        .unwrap();
    let story = format!("story:{}:0", receipt.shape_id);
    let paragraphs = session.snapshot().unwrap().slides[1]
        .shapes
        .iter()
        .find(|shape| shape.id == receipt.shape_id)
        .unwrap()
        .text_stories[0]
        .paragraphs
        .len();
    assert!(paragraphs >= 1, "{story}");
    session
        .add_animation(
            &context(),
            &second,
            &AnimationDraft {
                by_paragraph: Some(true),
                direction: Some("top".to_owned()),
                ..draft(&receipt.shape_id, AnimationClass::Entrance, "fly")
            },
        )
        .unwrap();
    let (_, reopened) = reopen(&session, 56);
    let read = &reopened.package().slides[1].animations;
    assert_eq!(read.len(), 1, "{read:?}");
    assert_eq!(read[0].effect.as_deref(), Some("fly"));
    assert_eq!(read[0].direction.as_deref(), Some("top"));
    if paragraphs > 1 {
        assert!(read[0].by_paragraph);
        assert_eq!(read[0].node_ids.len(), paragraphs);
    }
    assert_eq!(
        reopened.snapshot().unwrap().slides[1].animations[0]
            .shape_id
            .as_deref(),
        Some(
            reopened.snapshot().unwrap().slides[1]
                .shapes
                .last()
                .unwrap()
                .id
                .as_str()
        )
    );
}

#[test]
fn effects_are_checked() {
    let session = DeckSession::open(&animated_deck(), 60).unwrap();
    let first = slide_id(&session, 0);
    let badge = shape(&session, 0, 4);
    let title = shape(&session, 0, 2);
    let refused = [
        AnimationDraft {
            by_paragraph: Some(true),
            ..draft(&badge, AnimationClass::Entrance, "fade")
        },
        AnimationDraft {
            direction: Some("up".to_owned()),
            ..draft(&title, AnimationClass::Entrance, "fly")
        },
        AnimationDraft {
            amount: Some(50.0),
            ..draft(&title, AnimationClass::Entrance, "fade")
        },
        AnimationDraft {
            amount: Some(5000.0),
            ..draft(&title, AnimationClass::Emphasis, "spin")
        },
        draft(&title, AnimationClass::Emphasis, "fly"),
        draft(&title, AnimationClass::Path, "appear"),
        AnimationDraft {
            duration_ms: Some(600_001),
            ..draft(&title, AnimationClass::Exit, "fade")
        },
    ];
    for draft in refused {
        assert!(
            matches!(
                session.add_animation(&context(), &first, &draft),
                Err(EditError::InvalidAnimation(_))
            ),
            "{draft:?}"
        );
    }
    assert!(matches!(
        session.add_animation(
            &context(),
            &first,
            &draft("missing", AnimationClass::Entrance, "fade")
        ),
        Err(EditError::ShapeNotFound(_))
    ));
    let path = session.snapshot().unwrap().slides[0].animations[4]
        .id
        .clone();
    assert!(matches!(
        session.set_animation(
            &context(),
            &first,
            &path,
            &AnimationPatch {
                duration_ms: Some(10),
                ..AnimationPatch::default()
            }
        ),
        Err(EditError::InvalidAnimation(_))
    ));
    assert!(
        session
            .set_animation(
                &context(),
                &first,
                &path,
                &AnimationPatch {
                    trigger: Some(AnimationTrigger::WithPrevious),
                    ..AnimationPatch::default()
                }
            )
            .unwrap()
    );
    assert!(matches!(
        session.move_animation(&context(), &first, &path, 6),
        Err(EditError::OutOfBounds { .. })
    ));
}

#[test]
fn undo_restores_a_removed_effect_and_a_transition() {
    let session = DeckSession::open(&animated_deck(), 70).unwrap();
    let first = slide_id(&session, 0);
    let before = session.snapshot().unwrap().slides[0].clone();
    let id = before.animations[0].id.clone();
    session.remove_animation(&context(), &first, &id).unwrap();
    assert_eq!(session.snapshot().unwrap().slides[0].animations.len(), 5);
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap().slides[0], before);
    session
        .set_slide_transition(
            &context(),
            &first,
            &TransitionPatch {
                kind: Some("zoom".to_owned()),
                ..TransitionPatch::default()
            },
        )
        .unwrap();
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap().slides[0], before);
    assert_eq!(part(&session.save().unwrap(), SLIDE), ANIMATED);
}

#[test]
fn deleting_a_shape_removes_its_effects() {
    let session = DeckSession::open(&animated_deck(), 80).unwrap();
    let first = slide_id(&session, 0);
    let badge = shape(&session, 0, 4);
    session.remove_shape(&context(), &first, &badge).unwrap();
    let left = effects(&session, 0);
    assert_eq!(left.len(), 4);
    assert!(
        left.iter()
            .all(|(shape, _, _)| shape.as_deref() != Some(badge.as_str()))
    );
    let (saved, reopened) = reopen(&session, 81);
    let xml = part(&saved, SLIDE);
    assert!(
        !xml.contains("spid=\"4\""),
        "nothing names the removed badge"
    );
    assert_eq!(reopened.package().slides[0].animations.len(), 4);
    assert!(session.undo());
    assert_eq!(effects(&session, 0).len(), 6);
}

#[test]
fn a_duplicated_slide_keeps_its_transition_and_effects() {
    let session = DeckSession::open(&animated_deck(), 90).unwrap();
    let first = slide_id(&session, 0);
    let copy = session
        .duplicate_slide(&context(), &first, 1)
        .unwrap()
        .slide_id;
    let snapshot = session.snapshot().unwrap();
    let copied = &snapshot.slides[1];
    assert_eq!(copied.id, copy);
    assert_eq!(copied.animations.len(), 6);
    assert_eq!(copied.transition, snapshot.slides[0].transition);
    let shapes: Vec<&str> = copied
        .shapes
        .iter()
        .map(|shape| shape.id.as_str())
        .collect();
    assert!(
        copied
            .animations
            .iter()
            .all(|effect| shapes.contains(&effect.shape_id.as_deref().unwrap()))
    );
    session
        .remove_animation(&context(), &copy, &copied.animations[0].id)
        .unwrap();
    assert_eq!(
        effects(&session, 0).len(),
        6,
        "the original keeps its effects"
    );
    let (_, reopened) = reopen(&session, 91);
    assert_eq!(reopened.package().slides[1].animations.len(), 5);
    assert_eq!(reopened.package().slides[0].animations.len(), 6);
    assert_eq!(
        reopened.package().slides[1].transition,
        reopened.package().slides[0].transition
    );
}

#[test]
fn two_replicas_merge_effects_and_transition_fields_on_one_slide() {
    let bytes = animated_deck();
    let left = DeckSession::open(&bytes, 101).unwrap();
    let right = DeckSession::open(&bytes, 102).unwrap();
    let second = slide_id(&left, 1);
    let first = slide_id(&left, 0);
    let shapes = left.snapshot().unwrap().slides[1].shapes.clone();
    assert!(shapes.len() >= 2, "the new slide has two placeholders");
    left.add_animation(
        &context(),
        &second,
        &draft(&shapes[0].id, AnimationClass::Entrance, "fade"),
    )
    .unwrap();
    right
        .add_animation(
            &context(),
            &second,
            &draft(&shapes[1].id, AnimationClass::Entrance, "zoom"),
        )
        .unwrap();
    left.set_slide_transition(
        &context(),
        &second,
        &TransitionPatch {
            kind: Some("cover".to_owned()),
            ..TransitionPatch::default()
        },
    )
    .unwrap();
    right
        .set_slide_transition(
            &context(),
            &second,
            &TransitionPatch {
                duration_ms: Some(2500),
                advance_after_ms: Some(Some(4000)),
                ..TransitionPatch::default()
            },
        )
        .unwrap();
    let moved = left.snapshot().unwrap().slides[0].animations[5].id.clone();
    left.move_animation(&context(), &first, &moved, 0).unwrap();
    right.move_animation(&context(), &first, &moved, 2).unwrap();
    let removed = left.snapshot().unwrap().slides[0].animations[1].id.clone();
    left.remove_animation(&context(), &first, &removed).unwrap();
    right
        .set_animation(
            &context(),
            &first,
            &removed,
            &AnimationPatch {
                delay_ms: Some(900),
                ..AnimationPatch::default()
            },
        )
        .unwrap();
    sync(&left, &right);
    let a = left.snapshot().unwrap();
    let b = right.snapshot().unwrap();
    assert_eq!(a, b);
    let added: Vec<Option<&str>> = a.slides[1]
        .animations
        .iter()
        .map(|effect| effect.effect.as_deref())
        .collect();
    assert_eq!(added.len(), 2);
    assert!(added.contains(&Some("fade")) && added.contains(&Some("zoom")));
    let transition = a.slides[1].transition.clone().unwrap();
    assert_eq!(
        (
            transition.kind.as_str(),
            transition.duration_ms,
            transition.advance_after_ms
        ),
        ("cover", 2500, Some(4000))
    );
    let ids: Vec<&str> = a.slides[0]
        .animations
        .iter()
        .map(|effect| effect.id.as_str())
        .collect();
    assert_eq!(
        ids.len(),
        5,
        "the moved effect shows once and the removed one is gone: {ids:?}"
    );
    assert!(!ids.contains(&removed.as_str()));
    assert_eq!(left.save().unwrap(), right.save().unwrap());
}

#[test]
fn replicas_that_both_start_a_slides_effect_order_keep_every_effect() {
    let bytes = animated_deck();
    let left = DeckSession::open(&bytes, 111).unwrap();
    let right = DeckSession::open(&bytes, 112).unwrap();
    let second = slide_id(&left, 1);
    let shapes = left.snapshot().unwrap().slides[1].shapes.clone();
    for index in 0..2 {
        left.add_animation(
            &context(),
            &second,
            &draft(&shapes[0].id, AnimationClass::Emphasis, "pulse"),
        )
        .unwrap();
        right
            .add_animation(
                &context(),
                &second,
                &AnimationDraft {
                    index: Some(index),
                    ..draft(&shapes[1].id, AnimationClass::Exit, "fade")
                },
            )
            .unwrap();
    }
    sync(&left, &right);
    assert_eq!(left.snapshot().unwrap(), right.snapshot().unwrap());
    assert_eq!(left.snapshot().unwrap().slides[1].animations.len(), 4);
}

#[test]
fn a_stored_3_1_deck_takes_its_effects_from_the_source_file() {
    let bytes = animated_deck();
    let session = DeckSession::open(&bytes, 120).unwrap();
    let update = session.encode_state_as_update_v1();
    let doc = yrs::Doc::new();
    doc.transact_mut()
        .apply_update(Update::decode_v1(&update).unwrap())
        .unwrap();
    {
        let mut txn = doc.transact_mut();
        let meta = txn.get_or_insert_map("pptx:meta");
        let json = match meta.get(&txn, "packageJson") {
            Some(Out::Any(Any::Buffer(bytes))) => bytes.to_vec(),
            _ => panic!("missing packageJson"),
        };
        let mut package: serde_json::Value = serde_json::from_slice(&json).unwrap();
        for slide in package["slides"].as_array_mut().unwrap() {
            let slide = slide.as_object_mut().unwrap();
            slide.remove("animations");
            slide.remove("transition");
        }
        meta.insert(
            &mut txn,
            "packageJson",
            Any::Buffer(serde_json::to_vec(&package).unwrap().into()),
        );
        meta.insert(&mut txn, "schemaVersion", 3.1);
        let animations = txn.get_or_insert_map("pptx:animations");
        let keys: Vec<String> = animations.keys(&txn).map(str::to_owned).collect();
        for key in keys {
            animations.remove(&mut txn, &key);
        }
        let slides = txn.get_or_insert_map("pptx:slides");
        let ids: Vec<String> = slides.keys(&txn).map(str::to_owned).collect();
        for id in ids {
            if let Some(Out::YMap(slide)) = slides.get(&txn, &id) {
                let slide: MapRef = slide;
                slide.remove(&mut txn, "animations");
            }
        }
    }
    let stored = doc
        .transact()
        .encode_state_as_update_v1(&StateVector::default());
    let deferred = DeckSession::open_from_update(&stored, 121).unwrap();
    assert!(deferred.snapshot().unwrap().slides[0].animations.is_empty());
    assert_eq!(deferred.snapshot().unwrap().slides[0].transition, None);
    let attached = DeckSession::open_from_update_with_source(&stored, &bytes, 122).unwrap();
    let other = DeckSession::open_from_update_with_source(&stored, &bytes, 123).unwrap();
    assert_eq!(effects(&attached, 0), effects(&session, 0));
    assert_eq!(
        attached.snapshot().unwrap().slides[0].transition,
        session.snapshot().unwrap().slides[0].transition
    );
    sync(&attached, &other);
    assert_eq!(attached.snapshot().unwrap(), other.snapshot().unwrap());
    assert_eq!(
        effects(&attached, 0).len(),
        6,
        "replicas importing at once agree"
    );
    assert_eq!(part(&attached.save().unwrap(), SLIDE), ANIMATED);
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
fn batch_steps_set_transitions_and_add_change_move_and_remove_effects() {
    let session = DeckSession::open(&animated_deck(), 130).unwrap();
    let first = slide_id(&session, 0);
    let second = slide_id(&session, 1);
    let badge = shape(&session, 0, 4);
    let title = shape(&session, 0, 2);
    let ids: Vec<String> = session.snapshot().unwrap().slides[0]
        .animations
        .iter()
        .map(|effect| effect.id.clone())
        .collect();
    let outcome = batch(
        &session,
        serde_json::json!([
            {"op": "setSlideTransition", "target": {"slideId": second},
             "transition": {"kind": "split", "direction": "verticalIn", "advanceAfterMs": 5000}},
            {"op": "addAnimation", "target": {"slideId": first, "shapeId": badge},
             "class": "exit", "effect": "fly", "direction": "right", "trigger": "afterPrevious"},
            {"op": "addAnimation", "target": {"slideId": first, "shapeId": title},
             "class": "emphasis", "effect": "transparency", "amount": 75, "index": 0},
            {"op": "setAnimation", "target": {"slideId": first, "animationId": ids[0]},
             "patch": {"effect": "zoom", "durationMs": 800}},
            {"op": "moveAnimation", "target": {"slideId": first, "animationId": ids[3]}, "index": 0},
            {"op": "removeAnimation", "target": {"slideId": first, "animationId": ids[5]}},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let made = outcome["receipts"][1]["animationIds"][0]
        .as_str()
        .unwrap()
        .to_owned();
    assert_eq!(outcome["receipts"][1]["target"]["kind"], "shape");
    assert_eq!(outcome["receipts"][3]["target"]["kind"], "animation");
    let snapshot = session.snapshot().unwrap();
    assert_eq!(
        snapshot.slides[1].transition.as_ref().map(|transition| (
            transition.kind.as_str(),
            transition.direction.as_deref(),
            transition.advance_after_ms
        )),
        Some(("split", Some("verticalIn"), Some(5000)))
    );
    let effects = &snapshot.slides[0].animations;
    assert_eq!(effects.len(), 7);
    assert_eq!(effects[0].id, ids[3]);
    assert_eq!(effects.last().unwrap().id, made);
    let zoomed = effects.iter().find(|effect| effect.id == ids[0]).unwrap();
    assert_eq!(
        (zoomed.effect.as_deref(), zoomed.duration_ms),
        (Some("zoom"), 800)
    );
    assert!(effects.iter().all(|effect| effect.id != ids[5]));
    assert!(session.undo());
    assert_eq!(
        session.snapshot().unwrap().slides[0].animations.len(),
        6,
        "one undo step"
    );
}

#[test]
fn batch_steps_refuse_bad_transitions_and_effects_before_applying() {
    let session = DeckSession::open(&animated_deck(), 140).unwrap();
    let first = slide_id(&session, 0);
    let badge = shape(&session, 0, 4);
    let path = session.snapshot().unwrap().slides[0].animations[4]
        .id
        .clone();
    let before = session.snapshot().unwrap();
    for (steps, code) in [
        (
            serde_json::json!([{"op": "setSlideTransition", "target": {"slideId": first},
                                "transition": {"kind": "fade", "direction": "up"}}]),
            "invalid-step",
        ),
        (
            serde_json::json!([{"op": "setSlideTransition", "target": {"slideId": "slide:missing"},
                                "transition": {"kind": "fade"}}]),
            "missing-target",
        ),
        (
            serde_json::json!([{"op": "addAnimation", "target": {"slideId": first, "shapeId": badge},
                                "class": "entrance", "effect": "fade", "byParagraph": true}]),
            "invalid-step",
        ),
        (
            serde_json::json!([{"op": "addAnimation", "target": {"slideId": first, "shapeId": "nope"},
                                "class": "entrance", "effect": "fade"}]),
            "missing-target",
        ),
        (
            serde_json::json!([{"op": "addAnimation", "target": {"slideId": first, "shapeId": badge},
                                "class": "entrance", "effect": "fade", "index": 40}]),
            "invalid-step",
        ),
        (
            serde_json::json!([{"op": "setAnimation", "target": {"slideId": first, "animationId": path},
                                "patch": {"durationMs": 100}}]),
            "invalid-step",
        ),
        (
            serde_json::json!([{"op": "removeAnimation", "target": {"slideId": first, "animationId": "gone"}}]),
            "missing-target",
        ),
        (
            serde_json::json!([{"op": "moveAnimation", "target": {"slideId": first, "animationId": path}, "index": 9}]),
            "invalid-step",
        ),
        (
            serde_json::json!([
                {"op": "setAnimation", "target": {"slideId": first, "animationId": path},
                 "patch": {"trigger": "withPrevious"}},
                {"op": "removeAnimation", "target": {"slideId": first, "animationId": path}},
            ]),
            "overlapping-steps",
        ),
        (
            serde_json::json!([
                {"op": "setSlideTransition", "target": {"slideId": first}, "transition": {"kind": "cut"}},
                {"op": "setSlideTransition", "target": {"slideId": first}, "transition": {"durationMs": 900}},
            ]),
            "overlapping-steps",
        ),
        (
            serde_json::json!([
                {"op": "addAnimation", "target": {"slideId": first, "shapeId": badge},
                 "class": "entrance", "effect": "fade"},
                {"op": "removeShapes", "target": {"slideId": first}, "shapeIds": [badge]},
            ]),
            "overlapping-steps",
        ),
    ] {
        let outcome = batch(&session, steps.clone());
        assert_eq!(outcome["ok"], false, "{steps}");
        assert_eq!(outcome["failure"]["code"], code, "{steps}: {outcome}");
        assert_eq!(session.snapshot().unwrap(), before);
    }
}

#[test]
fn replayed_operations_reach_the_same_deck() {
    use serde_json::{Value, json};
    let bytes = animated_deck();
    let decks: Vec<DeckSession> = [150, 150]
        .into_iter()
        .map(|client| {
            let deck = DeckSession::open_replay_baseline(&bytes, Some(client), None).unwrap();
            deck.peer_identity(Vec::new()).unwrap();
            deck
        })
        .collect();
    let first = slide_id(&decks[0], 0);
    let badge = shape(&decks[0], 0, 4);
    let existing = decks[0].snapshot().unwrap().slides[0].animations[1]
        .id
        .clone();
    let ops = [
        json!({"method": "setSlideTransition", "args": [first, {"kind": "uncover", "direction": "leftDown"}]}),
        json!({"method": "addAnimation", "args": [first, {"shapeId": badge, "class": "emphasis",
            "effect": "growShrink", "amount": 120}]}),
        json!({"method": "setAnimation", "args": [first, existing, {"delayMs": 400}]}),
        json!({"method": "moveAnimation", "args": [first, existing, 0]}),
        json!({"method": "removeAnimation", "args": [first, existing]}),
    ];
    for (sequence, op) in ops.iter().enumerate() {
        let replies: Vec<Value> = decks
            .iter()
            .map(|deck| {
                let input = json!({
                    "sequence": sequence + 1,
                    "baseVersion": deck.version(),
                    "op": op,
                });
                serde_json::from_str(&deck.replay_json(&input.to_string()).unwrap()).unwrap()
            })
            .collect();
        assert_eq!(replies[0]["consumed"], true, "{op}: {}", replies[0]);
        assert_eq!(replies[0]["outcome"], replies[1]["outcome"], "{op}");
    }
    let snapshot = decks[0].snapshot().unwrap();
    assert_eq!(snapshot, decks[1].snapshot().unwrap());
    assert_eq!(
        snapshot.slides[0]
            .transition
            .as_ref()
            .map(|transition| transition.kind.as_str()),
        Some("uncover")
    );
    assert_eq!(snapshot.slides[0].animations.len(), 6);
    assert!(
        snapshot.slides[0]
            .animations
            .iter()
            .all(|effect| effect.id != existing)
    );
    assert_eq!(decks[0].save().unwrap(), decks[1].save().unwrap());
}
