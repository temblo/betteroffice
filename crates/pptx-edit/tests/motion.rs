//! Slide transitions and animation effects in the live deck: read from the file, edited, merged
//! between replicas and saved so a fresh parse reads what was saved.

use pptx_edit::{
    AnimationClass, AnimationDraft, AnimationPatch, AnimationTrigger, DeckSession, EditCtx,
    EditError, SlideTransition, TransitionPatch,
};
use yrs::updates::decoder::Decode;
use yrs::{Map, ReadTxn, StateVector, Transact, Update, WriteTxn};

const BASE: &[u8] = include_bytes!("../../pptx-render/tests/fixtures/prstgeom.pptx");
const ANIMATED: &str = include_str!("../../pptx-parse/tests/fixtures/animated-slide.xml");
const SLIDE: &str = "ppt/slides/slide1.xml";

fn context() -> EditCtx {
    EditCtx::local("test")
}

/// The fixture deck with its first slide animated, and a second slide saved after it.
fn animated_deck() -> Vec<u8> {
    deck_with(ANIMATED)
}

/// The fixture deck with `slide` as its first slide, and a second slide saved after it.
fn deck_with(slide: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(BASE).unwrap();
    for (path, bytes) in &mut parts {
        if path == SLIDE {
            *bytes = slide.as_bytes().to_vec();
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
fn a_long_or_repeating_effect_saves_its_slide_byte_equal() {
    let long = ANIMATED
        .replacen(
            r#"nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/>"#,
            r#"nodeType="clickEffect"><p:stCondLst><p:cond delay="4000000"/>"#,
            1,
        )
        .replacen(
            r#"<p:cTn id="7" dur="500"/>"#,
            r#"<p:cTn id="7" dur="1000" repeatCount="900000"/>"#,
            1,
        );
    assert_ne!(long, ANIMATED);
    let bytes = deck_with(&long);
    let session = DeckSession::open(&bytes, 25).unwrap();
    let first = &session.snapshot().unwrap().slides[0].animations[0];
    assert_eq!((first.delay_ms, first.duration_ms), (4_000_000, 900_000));
    let other = slide_id(&session, 1);
    session
        .set_slide_notes(&context(), &other, "Speaker notes")
        .unwrap();
    assert_eq!(part(&session.save().unwrap(), SLIDE), long);
    let id = first.id.clone();
    session
        .set_animation(
            &context(),
            &slide_id(&session, 0),
            &id,
            &AnimationPatch {
                trigger: Some(AnimationTrigger::WithPrevious),
                ..AnimationPatch::default()
            },
        )
        .unwrap();
    let (saved, reopened) = reopen(&session, 26);
    let kept = &reopened.snapshot().unwrap().slides[0].animations[0];
    assert_eq!(
        (kept.trigger, kept.delay_ms, kept.duration_ms),
        (AnimationTrigger::WithPrevious, 4_000_000, 900_000),
        "{}",
        part(&saved, SLIDE)
    );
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
fn a_kind_that_cannot_pass_through_black_clears_it_for_the_next_kind() {
    let session = DeckSession::open(&animated_deck(), 45).unwrap();
    let second = slide_id(&session, 1);
    let kind = |kind: &str| TransitionPatch {
        kind: Some(kind.to_owned()),
        ..TransitionPatch::default()
    };
    assert!(
        session
            .set_slide_transition(
                &context(),
                &second,
                &TransitionPatch {
                    through_black: Some(true),
                    ..kind("fade")
                },
            )
            .unwrap()
    );
    assert!(
        session
            .slide_transition(&second)
            .unwrap()
            .unwrap()
            .through_black
    );
    session
        .set_slide_transition(&context(), &second, &kind("push"))
        .unwrap();
    assert!(
        session
            .set_slide_transition(&context(), &second, &kind("fade"))
            .unwrap()
    );
    let fade = session.slide_transition(&second).unwrap().unwrap();
    assert_eq!(fade.kind, "fade");
    assert!(!fade.through_black, "push cleared the black pass");
    assert!(
        !session
            .set_slide_transition(&context(), &second, &kind("fade"))
            .unwrap(),
        "the read and the patch agree"
    );
    let first = slide_id(&session, 0);
    assert!(
        session
            .slide_transition(&first)
            .unwrap()
            .unwrap()
            .through_black
    );
    session
        .set_slide_transition(&context(), &first, &kind("cut"))
        .unwrap();
    assert!(
        session
            .slide_transition(&first)
            .unwrap()
            .unwrap()
            .through_black,
        "a cut keeps the file's black pass"
    );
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

/// The `st` and `end` of the `p:pRg` runs in `xml`, each behavior of an effect naming its range.
fn paragraph_ranges(xml: &str) -> Vec<(u32, u32)> {
    let mut ranges: Vec<(u32, u32)> = xml
        .split("<p:pRg ")
        .skip(1)
        .map(|piece| {
            let value = |name: &str| -> u32 {
                let at = piece.find(&format!("{name}=\"")).unwrap() + name.len() + 2;
                piece[at..at + piece[at..].find('"').unwrap()]
                    .parse()
                    .unwrap()
            };
            (value("st"), value("end"))
        })
        .collect();
    ranges.dedup();
    ranges
}

#[test]
fn a_by_paragraph_build_follows_paragraphs_added_and_removed() {
    let bytes = animated_deck();
    assert_eq!(
        paragraph_ranges(ANIMATED),
        vec![(0, 0), (1, 1), (2, 2)],
        "the content's build plays its three paragraphs"
    );
    let session = DeckSession::open(&bytes, 57).unwrap();
    let content = shape(&session, 0, 3);
    let story = session.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| shape.id == content)
        .unwrap()
        .text_stories[0]
        .id
        .clone();
    assert_eq!(
        session.story(&story).unwrap().plain_text(),
        "Revenue grew\nCosts held\nHiring resumes"
    );
    session
        .insert_paragraph_break(&context(), &story, 38)
        .unwrap();
    session
        .insert_text(&context(), &story, 39, "Margins widen", &Default::default())
        .unwrap();
    let (saved, reopened) = reopen(&session, 58);
    let xml = part(&saved, SLIDE);
    assert_eq!(
        paragraph_ranges(&xml),
        vec![(0, 0), (1, 1), (2, 2), (3, 3)],
        "{xml}"
    );
    let build = reopened.package().slides[0]
        .animations
        .iter()
        .find(|effect| effect.by_paragraph)
        .unwrap();
    assert_eq!(
        (build.node_ids.len(), build.effect.as_deref()),
        (4, Some("wipe"))
    );
    let end = session.story(&story).unwrap().length - 1;
    session
        .delete_text_joining_paragraphs(&context(), &story, 12, end)
        .unwrap();
    assert_eq!(session.story(&story).unwrap().plain_text(), "Revenue grew");
    let xml = part(&session.save().unwrap(), SLIDE);
    assert_eq!(paragraph_ranges(&xml), vec![(0, 0)], "{xml}");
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

/// Each effect of the slide as its shape, effect and whether it builds by paragraph.
fn targets(session: &DeckSession, slide: usize) -> Vec<(Option<String>, Option<String>, bool)> {
    session.snapshot().unwrap().slides[slide]
        .animations
        .iter()
        .map(|effect| {
            (
                effect.shape_id.clone(),
                effect.effect.clone(),
                effect.by_paragraph,
            )
        })
        .collect()
}

#[test]
fn grouping_animated_shapes_moves_their_effects_to_the_group_and_undo_moves_them_back() {
    let session = DeckSession::open(&animated_deck(), 75).unwrap();
    let first = slide_id(&session, 0);
    let title = shape(&session, 0, 2);
    let content = shape(&session, 0, 3);
    let badge = shape(&session, 0, 4);
    let before = targets(&session, 0);
    let ids: Vec<String> = session.snapshot().unwrap().slides[0]
        .animations
        .iter()
        .map(|effect| effect.id.clone())
        .collect();
    let group = session
        .group_shapes(&context(), &first, &[content.clone(), badge.clone()])
        .unwrap()
        .shape_id;
    let grouped = targets(&session, 0);
    let expected: Vec<(Option<String>, Option<String>, bool)> = before
        .iter()
        .map(|(shape, effect, _)| {
            if shape.as_deref() == Some(content.as_str())
                || shape.as_deref() == Some(badge.as_str())
            {
                (Some(group.clone()), effect.clone(), false)
            } else {
                (shape.clone(), effect.clone(), false)
            }
        })
        .collect();
    assert_eq!(grouped, expected, "a group does not build by paragraph");
    let order: Vec<String> = session.snapshot().unwrap().slides[0]
        .animations
        .iter()
        .map(|effect| effect.id.clone())
        .collect();
    assert_eq!(order, ids);
    let (saved, reopened) = reopen(&session, 76);
    let xml = part(&saved, SLIDE);
    let group_spid = reopened.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| !shape.children.is_empty())
        .unwrap()
        .source_id;
    let read: Vec<Option<u32>> = reopened.package().slides[0]
        .animations
        .iter()
        .map(|effect| effect.shape_id)
        .collect();
    assert_eq!(
        read,
        vec![
            Some(2),
            Some(group_spid),
            Some(group_spid),
            Some(group_spid),
            Some(2),
            Some(2)
        ],
        "{xml}"
    );
    assert!(session.undo());
    assert_eq!(targets(&session, 0), before);
    assert!(
        session.snapshot().unwrap().slides[0]
            .shapes
            .iter()
            .any(|shape| shape.id == title)
    );
}

#[test]
fn an_unplayed_effect_moves_to_the_group_with_its_own_nodes_and_no_text_build() {
    let session = DeckSession::open(&animated_deck(), 74).unwrap();
    let first = slide_id(&session, 0);
    let title = shape(&session, 0, 2);
    let badge = shape(&session, 0, 4);
    session
        .group_shapes(&context(), &first, &[title, badge])
        .unwrap();
    let (saved, reopened) = reopen(&session, 73);
    let xml = part(&saved, SLIDE);
    let group_spid = reopened.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| !shape.children.is_empty())
        .unwrap()
        .source_id;
    let read = &reopened.package().slides[0].animations;
    assert_eq!(read.len(), 6, "{xml}");
    assert_eq!(read[4].class, AnimationClass::Path);
    assert_eq!(read[4].shape_id, Some(group_spid));
    assert!(
        xml.contains(r#"path="M 0 0 L 0.25 0 E""#),
        "the path keeps its XML"
    );
    assert!(
        !xml.contains(&format!(r#"<p:bldP spid="{group_spid}""#)),
        "a group takes no text build: {xml}"
    );
}

#[test]
fn ungrouping_an_animated_group_gives_each_shape_its_effects() {
    let session = DeckSession::open(&animated_deck(), 77).unwrap();
    let first = slide_id(&session, 0);
    let title = shape(&session, 0, 2);
    let content = shape(&session, 0, 3);
    let badge = shape(&session, 0, 4);
    let group = session
        .group_shapes(&context(), &first, &[content.clone(), badge.clone()])
        .unwrap()
        .shape_id;
    let grouped = session.snapshot().unwrap().slides[0].animations.clone();
    session.add_undo_barrier();
    session
        .ungroup_shapes(&context(), &first, std::slice::from_ref(&group))
        .unwrap();
    let lifted = session.snapshot().unwrap().slides[0].animations.clone();
    let mut expected = Vec::new();
    for effect in &grouped {
        if effect.shape_id.as_deref() == Some(group.as_str()) {
            for (index, child) in [&content, &badge].into_iter().enumerate() {
                expected.push((
                    Some(child.clone()),
                    effect.effect.clone(),
                    if index == 0 {
                        effect.trigger
                    } else {
                        AnimationTrigger::WithPrevious
                    },
                    effect.delay_ms,
                    effect.duration_ms,
                ));
            }
        } else {
            expected.push((
                effect.shape_id.clone(),
                effect.effect.clone(),
                effect.trigger,
                effect.delay_ms,
                effect.duration_ms,
            ));
        }
    }
    let shown: Vec<_> = lifted
        .iter()
        .map(|effect| {
            (
                effect.shape_id.clone(),
                effect.effect.clone(),
                effect.trigger,
                effect.delay_ms,
                effect.duration_ms,
            )
        })
        .collect();
    assert_eq!(shown, expected);
    assert_eq!(
        lifted[1].id, grouped[1].id,
        "the first shape keeps the effect"
    );
    let (saved, reopened) = reopen(&session, 78);
    let read: Vec<Option<u32>> = reopened.package().slides[0]
        .animations
        .iter()
        .map(|effect| effect.shape_id)
        .collect();
    assert_eq!(
        read,
        vec![
            Some(2),
            Some(3),
            Some(4),
            Some(3),
            Some(4),
            Some(3),
            Some(4),
            Some(2),
            Some(2)
        ],
        "{}",
        part(&saved, SLIDE)
    );
    assert!(session.undo());
    assert_eq!(
        session.snapshot().unwrap().slides[0].animations,
        grouped,
        "undo gives the group its effects back"
    );
    assert!(
        session.snapshot().unwrap().slides[0]
            .shapes
            .iter()
            .any(|shape| shape.id == title)
    );
}

#[test]
fn a_group_made_while_another_replica_retimes_an_effect_keeps_both_changes() {
    let bytes = animated_deck();
    let left = DeckSession::open(&bytes, 79).unwrap();
    let right = DeckSession::open(&bytes, 80).unwrap();
    let first = slide_id(&left, 0);
    let content = shape(&left, 0, 3);
    let badge = shape(&left, 0, 4);
    let fly = left.snapshot().unwrap().slides[0].animations[1].id.clone();
    let group = left
        .group_shapes(&context(), &first, &[content, badge])
        .unwrap()
        .shape_id;
    right
        .set_animation(
            &context(),
            &first,
            &fly,
            &AnimationPatch {
                delay_ms: Some(1500),
                ..AnimationPatch::default()
            },
        )
        .unwrap();
    sync(&left, &right);
    assert_eq!(left.snapshot().unwrap(), right.snapshot().unwrap());
    let moved = left.snapshot().unwrap().slides[0].animations[1].clone();
    assert_eq!(
        (moved.shape_id.as_deref(), moved.delay_ms),
        (Some(group.as_str()), 1500)
    );
    assert_eq!(left.save().unwrap(), right.save().unwrap());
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

/// The deck's state as a 3.1 engine stored it: seeded from the file by an engine that did not
/// model transitions or effects, so neither its stored package nor its live model holds them.
fn stored_3_1(bytes: &[u8]) -> Vec<u8> {
    use sha2::Digest;
    let mut parts = ooxml_opc::unzip_parts(bytes).unwrap();
    for (path, data) in &mut parts {
        if path == SLIDE {
            let xml = String::from_utf8(data.clone()).unwrap();
            let start = xml.find("<mc:AlternateContent").unwrap();
            let end = xml.find("</p:timing>").unwrap() + "</p:timing>".len();
            *data = format!("{}{}", &xml[..start], &xml[end..]).into_bytes();
        }
    }
    let still = DeckSession::open(&ooxml_opc::rezip_parts(&parts).unwrap(), 1).unwrap();
    assert!(still.package().slides[0].animations.is_empty());
    assert_eq!(still.package().slides[0].transition, None);
    let doc = yrs::Doc::new();
    doc.transact_mut()
        .apply_update(Update::decode_v1(&still.encode_state_as_update_v1()).unwrap())
        .unwrap();
    {
        let mut txn = doc.transact_mut();
        let meta = txn.get_or_insert_map("pptx:meta");
        meta.insert(&mut txn, "schemaVersion", 3.1);
        meta.insert(
            &mut txn,
            "fingerprint",
            format!("{:x}", sha2::Sha256::digest(bytes)),
        );
    }
    doc.transact()
        .encode_state_as_update_v1(&StateVector::default())
}

#[test]
fn a_stored_3_1_deck_takes_its_effects_from_the_source_file() {
    let bytes = animated_deck();
    let session = DeckSession::open(&bytes, 120).unwrap();
    let stored = stored_3_1(&bytes);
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

fn schema_version(update: &[u8]) -> Option<f64> {
    let doc = yrs::Doc::new();
    doc.transact_mut()
        .apply_update(Update::decode_v1(update).unwrap())
        .unwrap();
    let txn = doc.transact();
    match txn.get_map("pptx:meta")?.get(&txn, "schemaVersion")? {
        yrs::Out::Any(yrs::Any::Number(version)) => Some(version),
        _ => None,
    }
}

#[test]
fn a_3_2_deck_carries_forward_with_its_effects() {
    let bytes = animated_deck();
    let session = DeckSession::open(&bytes, 165).unwrap();
    let update = session.encode_state_as_update_v1();
    assert_eq!(schema_version(&update), Some(3.8));
    let doc = yrs::Doc::new();
    doc.transact_mut()
        .apply_update(Update::decode_v1(&update).unwrap())
        .unwrap();
    {
        let mut txn = doc.transact_mut();
        txn.get_or_insert_map("pptx:meta")
            .insert(&mut txn, "schemaVersion", 3.2);
    }
    let stored = doc
        .transact()
        .encode_state_as_update_v1(&StateVector::default());
    let carried = DeckSession::open_from_update_with_source(&stored, &bytes, 166).unwrap();
    assert_eq!(
        schema_version(&carried.encode_state_as_update_v1()),
        Some(3.8)
    );
    assert_eq!(carried.snapshot().unwrap(), session.snapshot().unwrap());
    assert_eq!(part(&carried.save().unwrap(), SLIDE), ANIMATED);
}

#[test]
fn a_3_1_deck_with_an_effect_added_before_its_source_attaches_keeps_the_files_effects() {
    let bytes = animated_deck();
    let session = DeckSession::open(&bytes, 160).unwrap();
    let stored = stored_3_1(&bytes);
    let deferred = DeckSession::open_from_update(&stored, 161).unwrap();
    let first = slide_id(&deferred, 0);
    let badge = shape(&deferred, 0, 4);
    deferred
        .add_animation(
            &context(),
            &first,
            &draft(&badge, AnimationClass::Emphasis, "pulse"),
        )
        .unwrap();
    let attached = DeckSession::open_from_update_with_source(
        &deferred.encode_state_as_update_v1(),
        &bytes,
        162,
    )
    .unwrap();
    let mut expected = effects(&session, 0);
    expected.push((
        Some(badge.clone()),
        Some("pulse".to_owned()),
        AnimationTrigger::OnClick,
    ));
    assert_eq!(
        effects(&attached, 0),
        expected,
        "the file's effects first, then the one added"
    );
    let (saved, reopened) = reopen(&attached, 163);
    assert_eq!(effects(&reopened, 0).len(), 7, "{}", part(&saved, SLIDE));
    let late = DeckSession::open_from_update_with_source(&stored, &bytes, 164).unwrap();
    sync(&attached, &late);
    assert_eq!(attached.snapshot().unwrap(), late.snapshot().unwrap());
    assert_eq!(effects(&late, 0), expected);
}

#[test]
fn an_effect_removed_after_the_import_stays_removed_when_another_replica_imports_later() {
    let bytes = animated_deck();
    let stored = stored_3_1(&bytes);
    let early = DeckSession::open_from_update_with_source(&stored, &bytes, 171).unwrap();
    let first = slide_id(&early, 0);
    let removed = early.snapshot().unwrap().slides[0].animations[1].id.clone();
    early
        .remove_animation(&context(), &first, &removed)
        .unwrap();
    let offline = DeckSession::open_from_update(&stored, 172).unwrap();
    offline.duplicate_slide(&context(), &first, 1).unwrap();
    let title = shape(&offline, 0, 2);
    offline
        .add_animation(
            &context(),
            &first,
            &draft(&title, AnimationClass::Exit, "fade"),
        )
        .unwrap();
    let late = DeckSession::open_from_update_with_source(
        &offline.encode_state_as_update_v1(),
        &bytes,
        173,
    )
    .unwrap();
    assert_eq!(effects(&late, 0).len(), 7);
    sync(&early, &late);
    let merged = early.snapshot().unwrap();
    assert_eq!(merged, late.snapshot().unwrap());
    let ids: Vec<&str> = merged.slides[0]
        .animations
        .iter()
        .map(|effect| effect.id.as_str())
        .collect();
    assert!(!ids.contains(&removed.as_str()), "{ids:?}");
    assert_eq!(
        ids.len(),
        6,
        "five of the file's and the one added: {ids:?}"
    );
    assert_eq!(
        merged.slides[1].animations.len(),
        6,
        "the copy takes the file's effects"
    );
}

#[test]
fn replicas_that_both_start_a_slides_effect_order_keep_each_ones_order() {
    let bytes = animated_deck();
    let left = DeckSession::open(&bytes, 180).unwrap();
    let right = DeckSession::open(&bytes, 181).unwrap();
    let second = slide_id(&left, 1);
    let shapes = left.snapshot().unwrap().slides[1].shapes.clone();
    let mut made = Vec::new();
    for (session, shape) in [(&left, &shapes[0].id), (&right, &shapes[1].id)] {
        let last = session
            .add_animation(
                &context(),
                &second,
                &draft(shape, AnimationClass::Entrance, "fade"),
            )
            .unwrap()
            .animation_id;
        let first = session
            .add_animation(
                &context(),
                &second,
                &AnimationDraft {
                    index: Some(0),
                    ..draft(shape, AnimationClass::Entrance, "zoom")
                },
            )
            .unwrap()
            .animation_id;
        made.push((first, last));
    }
    sync(&left, &right);
    let merged = left.snapshot().unwrap();
    assert_eq!(merged, right.snapshot().unwrap());
    let ids: Vec<&str> = merged.slides[1]
        .animations
        .iter()
        .map(|effect| effect.id.as_str())
        .collect();
    assert_eq!(ids.len(), 4);
    for (first, last) in &made {
        let at = |id: &str| ids.iter().position(|shown| *shown == id).unwrap();
        assert!(at(first) < at(last), "each replica's order holds: {ids:?}");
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
fn undoing_a_batch_that_started_an_effect_order_keeps_another_replicas_effect() {
    let bytes = animated_deck();
    let left = DeckSession::open(&bytes, 135).unwrap();
    let right = DeckSession::open(&bytes, 136).unwrap();
    let second = slide_id(&left, 1);
    let shapes = left.snapshot().unwrap().slides[1].shapes.clone();
    let outcome = batch(
        &left,
        serde_json::json!([{"op": "addAnimation", "target": {"slideId": second, "shapeId": shapes[0].id},
                            "class": "entrance", "effect": "fade"}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    sync(&left, &right);
    let kept = right
        .add_animation(
            &context(),
            &second,
            &draft(&shapes[1].id, AnimationClass::Exit, "wipe"),
        )
        .unwrap()
        .animation_id;
    assert!(left.undo());
    sync(&left, &right);
    for session in [&left, &right] {
        let ids: Vec<String> = session.snapshot().unwrap().slides[1]
            .animations
            .iter()
            .map(|effect| effect.id.clone())
            .collect();
        assert_eq!(ids, vec![kept.clone()]);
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
    let content = shape(&decks[0], 0, 3);
    let ops = [
        json!({"method": "setSlideTransition", "args": [first, {"kind": "uncover", "direction": "leftDown"}]}),
        json!({"method": "addAnimation", "args": [first, {"shapeId": badge, "class": "emphasis",
            "effect": "growShrink", "amount": 120}]}),
        json!({"method": "setAnimation", "args": [first, existing, {"delayMs": 400}]}),
        json!({"method": "moveAnimation", "args": [first, existing, 0]}),
        json!({"method": "removeAnimation", "args": [first, existing]}),
        json!({"method": "groupShapes", "args": [first, [content, badge]]}),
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
    assert!(
        snapshot.slides[0].animations.iter().all(|effect| {
            effect.shape_id.as_deref() != Some(content.as_str())
                && effect.shape_id.as_deref() != Some(badge.as_str())
        }),
        "the group took its shapes' effects"
    );
    assert_eq!(decks[0].save().unwrap(), decks[1].save().unwrap());
}
