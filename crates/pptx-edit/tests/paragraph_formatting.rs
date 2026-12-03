use pptx_edit::{
    DeckSession, EditCtx, EditError, EditRequest, HyperlinkTarget, LineSpacingValue, ListBullet,
    ListNumbering, ParagraphPropertiesPatch, RunLink, StorySnapshot, TextStylePatch,
};
use pptx_parse::{Bullet, BulletFont, LineSpacing, TargetMode, TextBody};
use serde_json::json;

mod common;

use common::paragraph_deck::{SLIDE, deck};

fn ctx() -> EditCtx {
    EditCtx::local("test")
}

struct Ids {
    slide: String,
    body: String,
    text_box: String,
    links: String,
}

fn ids(session: &DeckSession) -> Ids {
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let story = |name: &str| {
        slide
            .shapes
            .iter()
            .find(|shape| shape.name == name)
            .unwrap()
            .text_stories[0]
            .id
            .clone()
    };
    Ids {
        slide: slide.id.clone(),
        body: story("Inherited bullets"),
        text_box: story("Default list style"),
        links: story("Links"),
    }
}

fn source_body(bytes: &[u8], name: &str) -> TextBody {
    let package = pptx_parse::parse_pptx(bytes).unwrap();
    package.slides[0]
        .shapes
        .iter()
        .find_map(|node| match node {
            pptx_parse::ShapeNode::Shape(shape) if shape.base.name == name => shape.text.clone(),
            _ => None,
        })
        .unwrap()
}

fn bullet(character: &str, font: Option<&str>) -> ParagraphPropertiesPatch {
    ParagraphPropertiesPatch {
        bullet: Some(Some(ListBullet {
            character: character.to_owned(),
            font: font.map(str::to_owned),
        })),
        ..ParagraphPropertiesPatch::default()
    }
}

#[test]
fn a_bullet_on_a_text_box_hangs_its_marker_and_saves() {
    let source = deck();
    let session = DeckSession::open(&source, 501).unwrap();
    let ids = ids(&session);
    session
        .set_paragraph_properties(&ctx(), &ids.links, 0, 0, &bullet("■", Some("Arial")))
        .unwrap();
    let story = session.story(&ids.links).unwrap();
    let first = &story.paragraphs[0];
    assert_eq!(
        serde_json::from_str::<Bullet>(first.bullet_json.as_deref().unwrap()).unwrap(),
        Bullet::Character {
            value: "■".into()
        }
    );
    assert_eq!(
        first.bullet_font,
        Some(BulletFont::Typeface("Arial".into()))
    );
    assert_eq!(
        (first.margin_left, first.indent),
        (Some(285_750), Some(-285_750))
    );
    assert_eq!(story.paragraphs[1].bullet_json, None);

    let saved = session.save().unwrap();
    let body = source_body(&saved, "Links");
    let properties = &body.paragraphs[0].properties;
    assert_eq!(
        properties.bullet,
        Some(Bullet::Character {
            value: "■".into()
        })
    );
    assert_eq!(
        properties.bullet_font,
        Some(BulletFont::Typeface("Arial".into()))
    );
    assert_eq!(
        (properties.margin_left, properties.indent),
        (Some(285_750), Some(-285_750))
    );
    assert_eq!(body.paragraphs[1].properties.bullet, None);
    let reopened = DeckSession::open(&saved, 502).unwrap();
    let formatting = reopened
        .story_formatting(&ids.slide, &shape_of(&reopened, "Links"), &ids.links)
        .unwrap();
    assert!(formatting.paragraphs[0].bullet_json.is_some());
}

fn shape_of(session: &DeckSession, name: &str) -> String {
    session.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| shape.name == name)
        .unwrap()
        .id
        .clone()
}

#[test]
fn turning_off_an_inherited_hanging_bullet_moves_the_text_to_the_marker() {
    let source = deck();
    let session = DeckSession::open(&source, 503).unwrap();
    let ids = ids(&session);
    let patch = ParagraphPropertiesPatch {
        bullet: Some(None),
        ..ParagraphPropertiesPatch::default()
    };
    session
        .set_paragraph_properties(&ctx(), &ids.body, 0, 0, &patch)
        .unwrap();
    let first = &session.story(&ids.body).unwrap().paragraphs[0];
    assert_eq!(first.bullet_json.as_deref(), Some(r#"{"type":"none"}"#));
    assert_eq!((first.margin_left, first.indent), (Some(0), Some(0)));
    let saved = session.save().unwrap();
    let properties = &source_body(&saved, "Inherited bullets").paragraphs[0].properties;
    assert_eq!(properties.bullet, Some(Bullet::None));
    assert_eq!(
        (properties.margin_left, properties.indent),
        (Some(0), Some(0))
    );
}

#[test]
fn numbering_spacing_and_levels_round_trip_through_save() {
    let source = deck();
    let session = DeckSession::open(&source, 504).unwrap();
    let ids = ids(&session);
    let story = session.story(&ids.text_box).unwrap();
    let end = story.length - 1;
    let patch = ParagraphPropertiesPatch {
        numbering: Some(Some(ListNumbering {
            scheme: "alphaLcParenR".into(),
            start_at: Some(3),
        })),
        line_spacing: Some(LineSpacingValue::Multiple(1.5)),
        space_before_pt: Some(6.0),
        space_after_pt: Some(12.0),
        ..ParagraphPropertiesPatch::default()
    };
    session
        .set_paragraph_properties(&ctx(), &ids.text_box, 0, end, &patch)
        .unwrap();
    session
        .set_paragraph_properties(
            &ctx(),
            &ids.text_box,
            end,
            end,
            &ParagraphPropertiesPatch {
                line_spacing: Some(LineSpacingValue::Points(30.0)),
                level_delta: Some(1),
                ..ParagraphPropertiesPatch::default()
            },
        )
        .unwrap();
    let story = session.story(&ids.text_box).unwrap();
    assert_eq!(story.paragraphs[1].level, 1);
    assert_eq!(
        story.paragraphs[1].line_spacing,
        Some(LineSpacing::Points { value: 30.0 })
    );
    let saved = session.save().unwrap();
    let body = source_body(&saved, "Default list style");
    for paragraph in &body.paragraphs {
        assert_eq!(
            paragraph.properties.bullet,
            Some(Bullet::AutoNumber {
                scheme: "alphaLcParenR".into(),
                start_at: 3,
                restart: true,
            })
        );
        assert_eq!(
            paragraph.properties.space_before,
            Some(LineSpacing::Points { value: 6.0 })
        );
        assert_eq!(
            paragraph.properties.space_after,
            Some(LineSpacing::Points { value: 12.0 })
        );
        assert_eq!(
            paragraph.properties.bullet_font,
            Some(BulletFont::Typeface("+mj-lt".into()))
        );
    }
    assert_eq!(
        body.paragraphs[0].properties.line_spacing,
        Some(LineSpacing::Percent { value: 1.5 })
    );
    assert_eq!(body.paragraphs[1].properties.level, 1);
    assert_eq!(
        body.paragraphs[1].properties.line_spacing,
        Some(LineSpacing::Points { value: 30.0 })
    );
}

#[test]
fn levels_stay_within_the_nine_list_levels() {
    let source = deck();
    let session = DeckSession::open(&source, 505).unwrap();
    let ids = ids(&session);
    let step = |delta| ParagraphPropertiesPatch {
        level_delta: Some(delta),
        ..ParagraphPropertiesPatch::default()
    };
    for _ in 0..12 {
        session
            .set_paragraph_properties(&ctx(), &ids.body, 0, 0, &step(1))
            .unwrap();
    }
    assert_eq!(session.story(&ids.body).unwrap().paragraphs[0].level, 8);
    for _ in 0..12 {
        session
            .set_paragraph_properties(&ctx(), &ids.body, 0, 0, &step(-1))
            .unwrap();
    }
    assert_eq!(session.story(&ids.body).unwrap().paragraphs[0].level, 0);
    let too_deep = ParagraphPropertiesPatch {
        level: Some(9),
        ..ParagraphPropertiesPatch::default()
    };
    assert!(matches!(
        session.set_paragraph_properties(&ctx(), &ids.body, 0, 0, &too_deep),
        Err(EditError::InvalidText(_))
    ));
}

#[test]
fn invalid_paragraph_edits_are_refused() {
    let source = deck();
    let session = DeckSession::open(&source, 506).unwrap();
    let ids = ids(&session);
    let refused = |patch: ParagraphPropertiesPatch| {
        matches!(
            session.set_paragraph_properties(&ctx(), &ids.body, 0, 0, &patch),
            Err(EditError::InvalidText(_))
        )
    };
    assert!(refused(ParagraphPropertiesPatch {
        bullet: Some(None),
        numbering: Some(None),
        ..ParagraphPropertiesPatch::default()
    }));
    assert!(refused(ParagraphPropertiesPatch {
        numbering: Some(Some(ListNumbering {
            scheme: "decimal".into(),
            start_at: None,
        })),
        ..ParagraphPropertiesPatch::default()
    }));
    assert!(refused(bullet("ab", None)));
    assert!(refused(ParagraphPropertiesPatch {
        line_spacing: Some(LineSpacingValue::Multiple(0.0)),
        ..ParagraphPropertiesPatch::default()
    }));
    assert!(refused(ParagraphPropertiesPatch {
        space_after_pt: Some(-1.0),
        ..ParagraphPropertiesPatch::default()
    }));
    assert!(refused(ParagraphPropertiesPatch {
        level: Some(1),
        level_delta: Some(1),
        ..ParagraphPropertiesPatch::default()
    }));
}

#[test]
fn highlight_is_seeded_formatted_cleared_and_saved() {
    let source = deck();
    let session = DeckSession::open(&source, 507).unwrap();
    let ids = ids(&session);
    let story = session.story(&ids.links).unwrap();
    let today = story.paragraphs[0]
        .runs
        .iter()
        .find(|run| run.text == " today")
        .unwrap();
    assert_eq!(today.style.highlight.as_deref(), Some("#FFFF00"));
    let patch = |highlight: Option<&str>| TextStylePatch {
        highlight: Some(highlight.map(str::to_owned)),
        ..TextStylePatch::default()
    };
    session
        .format_text(&ctx(), &ids.links, 0, 5, &patch(Some("#00FF00")))
        .unwrap();
    session
        .format_text(&ctx(), &ids.links, 14, 20, &patch(None))
        .unwrap();
    let story = session.story(&ids.links).unwrap();
    assert_eq!(
        story.paragraphs[0].runs[0].style.highlight.as_deref(),
        Some("#00FF00")
    );
    assert!(
        story.paragraphs[0]
            .runs
            .iter()
            .all(|run| run.text != " today" || run.style.highlight.is_none())
    );
    assert!(matches!(
        session.format_text(&ctx(), &ids.links, 0, 5, &patch(Some("yellow"))),
        Err(EditError::InvalidText(_))
    ));
    let saved = session.save().unwrap();
    let body = source_body(&saved, "Links");
    let runs = &body.paragraphs[0].runs;
    assert_eq!(
        runs[0]
            .properties
            .highlight
            .as_ref()
            .and_then(|color| color.rgb.as_deref()),
        Some("00FF00")
    );
    assert!(
        runs.iter()
            .all(|run| run.text != " today" || run.properties.highlight.is_none())
    );
}

fn hyperlink_target(bytes: &[u8], run: &pptx_parse::TextRun) -> Option<(String, bool)> {
    let package = pptx_parse::parse_pptx(bytes).unwrap();
    let id = run.properties.hyperlink_relationship_id.as_deref()?;
    let relationship = package
        .relationships
        .get(SLIDE)?
        .iter()
        .find(|relationship| relationship.id == id)?;
    Some((
        relationship
            .resolved_target
            .clone()
            .unwrap_or_else(|| relationship.target.clone()),
        relationship.target_mode == TargetMode::External,
    ))
}

#[test]
fn links_to_addresses_and_slides_save_with_relationships() {
    let source = deck();
    let session = DeckSession::open(&source, 508).unwrap();
    let ids = ids(&session);
    let copy = session.duplicate_slide(&ctx(), &ids.slide, 1).unwrap();
    session
        .set_text_link(
            &ctx(),
            &ids.links,
            0,
            5,
            Some(&HyperlinkTarget::Url {
                href: "https://example.com/new".into(),
            }),
        )
        .unwrap();
    session
        .set_text_link(
            &ctx(),
            &ids.links,
            21,
            27,
            Some(&HyperlinkTarget::Slide {
                slide_id: copy.slide_id.clone(),
            }),
        )
        .unwrap();
    session
        .set_text_link(&ctx(), &ids.links, 6, 14, None)
        .unwrap();
    let story = session.story(&ids.links).unwrap();
    let links: Vec<_> = story.paragraphs[0]
        .runs
        .iter()
        .map(|run| (run.text.as_str(), run.link.clone()))
        .collect();
    assert_eq!(
        links[0],
        (
            "Visit",
            Some(RunLink::Url {
                href: "https://example.com/new".into()
            })
        )
    );
    assert!(links.contains(&("our site", Some(RunLink::None))));
    assert_eq!(
        story.paragraphs[1].runs[0].link,
        Some(RunLink::Slide {
            slide_id: copy.slide_id.clone()
        })
    );
    assert!(matches!(
        session.set_text_link(
            &ctx(),
            &ids.links,
            0,
            5,
            Some(&HyperlinkTarget::Url {
                href: "javascript:alert(1)".into()
            })
        ),
        Err(EditError::InvalidText(_))
    ));
    assert!(
        session
            .set_text_link(
                &ctx(),
                &ids.links,
                0,
                5,
                Some(&HyperlinkTarget::Slide {
                    slide_id: "slide:missing".into()
                })
            )
            .is_err()
    );

    let saved = session.save().unwrap();
    let body = source_body(&saved, "Links");
    let first = &body.paragraphs[0].runs[0];
    assert_eq!(first.text, "Visit");
    assert_eq!(
        hyperlink_target(&saved, first),
        Some(("https://example.com/new".into(), true))
    );
    assert!(
        body.paragraphs[0]
            .runs
            .iter()
            .filter(|run| run.text.contains("our site"))
            .all(|run| run.properties.hyperlink_relationship_id.is_none())
    );
    let second = &body.paragraphs[1].runs[0];
    assert_eq!(
        second.properties.hyperlink_action.as_deref(),
        Some("ppaction://hlinksldjump")
    );
    let package = pptx_parse::parse_pptx(&saved).unwrap();
    assert_eq!(package.slides.len(), 2);
    let (target, external) = hyperlink_target(&saved, second).unwrap();
    assert!(!external);
    assert_eq!(target, package.slides[1].part_path);

    let reopened = DeckSession::open(&saved, 509).unwrap();
    let reread = reopened.story(&ids.links).unwrap();
    assert_eq!(reread.plain_text(), story.plain_text());
}

#[test]
fn typing_inside_a_link_extends_it_and_at_its_edge_does_not() {
    let source = deck();
    let session = DeckSession::open(&source, 510).unwrap();
    let ids = ids(&session);
    session
        .set_text_link(
            &ctx(),
            &ids.links,
            6,
            14,
            Some(&HyperlinkTarget::Url {
                href: "https://example.com/x".into(),
            }),
        )
        .unwrap();
    let style = pptx_edit::TextStyle::default();
    session
        .insert_text(&ctx(), &ids.links, 10, "!", &style)
        .unwrap();
    session
        .insert_text(&ctx(), &ids.links, 15, "?", &style)
        .unwrap();
    let story = session.story(&ids.links).unwrap();
    let linked: String = story.paragraphs[0]
        .runs
        .iter()
        .filter(|run| matches!(run.link, Some(RunLink::Url { .. })))
        .map(|run| run.text.as_str())
        .collect();
    assert_eq!(linked, "our !site");
}

fn edit_request(session: &DeckSession, steps: serde_json::Value) -> EditRequest {
    serde_json::from_value(json!({
        "expectVersion": session.version(),
        "steps": steps,
    }))
    .unwrap()
}

fn range(ids: &Ids, session: &DeckSession, story: &str, start: u32, end: u32) -> serde_json::Value {
    json!({
        "kind": "range",
        "slideId": ids.slide,
        "shapeId": session.snapshot().unwrap().slides[0]
            .shapes
            .iter()
            .find(|shape| shape.text_stories.iter().any(|candidate| candidate.id == story))
            .unwrap()
            .id,
        "storyId": story,
        "start": start,
        "end": end,
    })
}

#[test]
fn the_batch_steps_match_the_direct_operations() {
    let source = deck();
    let direct = DeckSession::open(&source, 511).unwrap();
    let batched = DeckSession::open(&source, 511).unwrap();
    let ids = ids(&direct);
    let patch = ParagraphPropertiesPatch {
        bullet: Some(Some(ListBullet {
            character: "–".into(),
            font: None,
        })),
        line_spacing: Some(LineSpacingValue::Multiple(1.15)),
        space_after_pt: Some(4.0),
        ..ParagraphPropertiesPatch::default()
    };
    direct
        .set_paragraph_properties(&ctx(), &ids.links, 0, 20, &patch)
        .unwrap();
    direct
        .set_text_link(
            &ctx(),
            &ids.links,
            0,
            5,
            Some(&HyperlinkTarget::Url {
                href: "https://example.com/batch".into(),
            }),
        )
        .unwrap();
    direct
        .format_text(
            &ctx(),
            &ids.text_box,
            0,
            7,
            &TextStylePatch {
                highlight: Some(Some("#FF00FF".into())),
                ..TextStylePatch::default()
            },
        )
        .unwrap();

    let request = edit_request(
        &batched,
        json!([
            {"op": "setParagraphProperties", "target": range(&ids, &batched, &ids.links, 0, 20),
             "properties": {"bullet": {"char": "–"}, "lineSpacing": {"multiple": 1.15}, "spaceAfterPt": 4}},
            {"op": "formatText", "target": range(&ids, &batched, &ids.text_box, 0, 7),
             "patch": {"highlight": "#FF00FF"}},
        ]),
    );
    let application = batched.apply_edits(&request).unwrap().unwrap();
    assert!(application.receipts.iter().all(|receipt| receipt.changed));
    let overlapping = edit_request(
        &batched,
        json!([
            {"op": "setParagraphProperties", "target": range(&ids, &batched, &ids.links, 0, 1),
             "properties": {"spaceAfterPt": 4}},
            {"op": "setTextLink", "target": range(&ids, &batched, &ids.links, 0, 5),
             "link": {"kind": "url", "href": "https://example.com/batch"}},
        ]),
    );
    assert!(batched.apply_edits(&overlapping).unwrap().is_err());
    let link = edit_request(
        &batched,
        json!([{"op": "setTextLink", "target": range(&ids, &batched, &ids.links, 0, 5),
                "link": {"kind": "url", "href": "https://example.com/batch"}}]),
    );
    let application = batched.apply_edits(&link).unwrap().unwrap();
    assert!(application.receipts[0].changed);
    for story in [&ids.links, &ids.text_box] {
        assert_eq!(batched.story(story).unwrap(), direct.story(story).unwrap());
    }

    for step in [
        json!({"op": "setParagraphProperties", "target": range(&ids, &batched, &ids.links, 0, 20),
               "properties": {"bullet": {"char": "–"}, "lineSpacing": {"multiple": 1.15}}}),
        json!({"op": "setTextLink", "target": range(&ids, &batched, &ids.links, 0, 5),
               "link": {"kind": "url", "href": "https://example.com/batch"}}),
    ] {
        let again = edit_request(&batched, json!([step]));
        let application = batched.apply_edits(&again).unwrap().unwrap();
        assert!(!application.applied);
        assert!(!application.receipts[0].changed);
    }

    let invalid = edit_request(
        &batched,
        json!([{"op": "setParagraphProperties", "target": range(&ids, &batched, &ids.links, 0, 1),
                "properties": {"bullet": null, "numbering": null}}]),
    );
    assert!(batched.apply_edits(&invalid).unwrap().is_err());
    let unknown: Result<EditRequest, _> = serde_json::from_value(json!({
        "expectVersion": batched.version(),
        "steps": [{"op": "setParagraphProperties", "target": range(&ids, &batched, &ids.links, 0, 1),
                   "properties": {"bulletChar": "x"}}],
    }));
    assert!(unknown.is_err());
}

#[test]
fn each_operation_is_one_undo_step() {
    let source = deck();
    let session = DeckSession::open(&source, 512).unwrap();
    let ids = ids(&session);
    let before = session.story(&ids.links).unwrap();
    session.add_undo_barrier();
    session
        .set_paragraph_properties(
            &ctx(),
            &ids.links,
            0,
            20,
            &ParagraphPropertiesPatch {
                bullet: Some(Some(ListBullet {
                    character: "•".into(),
                    font: None,
                })),
                level: Some(2),
                space_before_pt: Some(10.0),
                ..ParagraphPropertiesPatch::default()
            },
        )
        .unwrap();
    session.add_undo_barrier();
    let listed = session.story(&ids.links).unwrap();
    session
        .set_text_link(
            &ctx(),
            &ids.links,
            0,
            5,
            Some(&HyperlinkTarget::Url {
                href: "https://example.com/undo".into(),
            }),
        )
        .unwrap();
    session.add_undo_barrier();
    assert!(session.undo());
    assert_eq!(session.story(&ids.links).unwrap(), listed);
    assert!(session.undo());
    assert_eq!(session.story(&ids.links).unwrap(), before);
    assert!(session.redo());
    assert_eq!(session.story(&ids.links).unwrap(), listed);
}

fn sync(from: &DeckSession, to: &DeckSession) {
    let update = from.encode_state_as_update_v1();
    to.apply_update_v1(&update).unwrap();
}

#[test]
fn each_edit_on_one_replica_reaches_the_other() {
    let source = deck();
    let left = DeckSession::open(&source, 601).unwrap();
    left.set_collaborative().unwrap();
    let seed = left.encode_state_as_update_v1();
    let right = DeckSession::open_from_update_with_source(&seed, &source, 602).unwrap();
    right.set_collaborative().unwrap();
    let ids = ids(&left);

    left.set_paragraph_properties(
        &ctx(),
        &ids.body,
        0,
        0,
        &ParagraphPropertiesPatch {
            numbering: Some(Some(ListNumbering {
                scheme: "romanUcPeriod".into(),
                start_at: None,
            })),
            line_spacing: Some(LineSpacingValue::Points(28.0)),
            ..ParagraphPropertiesPatch::default()
        },
    )
    .unwrap();
    sync(&left, &right);
    assert_eq!(
        right.story(&ids.body).unwrap(),
        left.story(&ids.body).unwrap()
    );

    right
        .format_text(
            &ctx(),
            &ids.links,
            0,
            5,
            &TextStylePatch {
                highlight: Some(Some("#00FFFF".into())),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    right
        .set_text_link(
            &ctx(),
            &ids.links,
            6,
            14,
            Some(&HyperlinkTarget::Slide {
                slide_id: ids.slide.clone(),
            }),
        )
        .unwrap();
    sync(&right, &left);
    assert_eq!(
        left.story(&ids.links).unwrap(),
        right.story(&ids.links).unwrap()
    );

    left.set_paragraph_properties(
        &ctx(),
        &ids.text_box,
        0,
        0,
        &ParagraphPropertiesPatch {
            level_delta: Some(1),
            space_after_pt: Some(18.0),
            ..ParagraphPropertiesPatch::default()
        },
    )
    .unwrap();
    right
        .set_paragraph_properties(
            &ctx(),
            &ids.text_box,
            0,
            0,
            &ParagraphPropertiesPatch {
                bullet: Some(Some(ListBullet {
                    character: "✓".into(),
                    font: None,
                })),
                ..ParagraphPropertiesPatch::default()
            },
        )
        .unwrap();
    sync(&left, &right);
    sync(&right, &left);
    let merged: StorySnapshot = left.story(&ids.text_box).unwrap();
    assert_eq!(merged, right.story(&ids.text_box).unwrap());
    let first = &merged.paragraphs[0];
    assert_eq!(first.space_after, Some(LineSpacing::Points { value: 18.0 }));
    assert!(first.bullet_json.as_deref().unwrap().contains('✓'));
    assert_eq!(left.save().unwrap(), right.save().unwrap());
}

#[test]
fn a_peer_update_with_junk_paragraph_values_is_refused() {
    use yrs::updates::decoder::Decode;
    use yrs::{Doc, Map, Out, ReadTxn, Text, Transact, Update};

    let source = deck();
    let session = DeckSession::open(&source, 701).unwrap();
    let ids = ids(&session);
    for (client, link) in [(702, "url:javascript:x"), (703, "url:ms-msdt:/id")] {
        let doc = Doc::with_client_id(client);
        doc.transact_mut()
            .apply_update(Update::decode_v1(&session.encode_state_as_update_v1()).unwrap())
            .unwrap();
        {
            let mut txn = doc.transact_mut();
            let stories = txn.get_map("pptx:stories").unwrap();
            let Some(Out::YText(story)) = stories.get(&txn, &ids.links) else {
                panic!("missing story");
            };
            story.format(
                &mut txn,
                0,
                3,
                yrs::types::Attrs::from([("link".into(), yrs::Any::from(link))]),
            );
        }
        let update = doc
            .transact()
            .encode_state_as_update_v1(&yrs::StateVector::default());
        let before = session.story(&ids.links).unwrap();
        assert!(session.apply_update_v1(&update).is_err(), "{link}");
        assert_eq!(session.story(&ids.links).unwrap(), before);
    }
}

#[test]
fn a_whole_story_range_reaches_every_paragraph() {
    let source = deck();
    let session = DeckSession::open(&source, 513).unwrap();
    let ids = ids(&session);
    let length = session.story(&ids.body).unwrap().length;
    session
        .set_paragraph_properties(
            &ctx(),
            &ids.body,
            0,
            length,
            &ParagraphPropertiesPatch {
                space_after_pt: Some(9.0),
                ..ParagraphPropertiesPatch::default()
            },
        )
        .unwrap();
    assert!(
        session
            .story(&ids.body)
            .unwrap()
            .paragraphs
            .iter()
            .all(|paragraph| paragraph.space_after == Some(LineSpacing::Points { value: 9.0 }))
    );
    assert!(
        session
            .set_paragraph_properties(
                &ctx(),
                &ids.body,
                0,
                length + 1,
                &ParagraphPropertiesPatch::default()
            )
            .is_err()
    );
}

#[test]
fn two_list_steps_on_one_paragraph_are_refused_as_overlapping() {
    let source = deck();
    let session = DeckSession::open(&source, 514).unwrap();
    let ids = ids(&session);
    let before = session.story(&ids.links).unwrap();
    let request = edit_request(
        &session,
        json!([
            {"op": "setParagraphProperties", "target": range(&ids, &session, &ids.links, 0, 1),
             "properties": {"level": 1}},
            {"op": "setParagraphProperties", "target": range(&ids, &session, &ids.links, 0, 20),
             "properties": {"level": 0}},
        ]),
    );
    let refusal = session.apply_edits(&request).unwrap().unwrap_err();
    let failure = serde_json::to_value(&refusal).unwrap();
    assert_eq!(failure["failure"]["code"], "overlapping-steps", "{failure}");
    assert_eq!(session.story(&ids.links).unwrap(), before);
}

#[test]
fn links_only_open_web_mail_and_phone_addresses() {
    let source = deck();
    let session = DeckSession::open(&source, 515).unwrap();
    let ids = ids(&session);
    for href in [
        "https://example.com",
        "HTTP://example.com",
        "mailto:someone@example.com",
        "tel:+15551234",
    ] {
        session
            .set_text_link(
                &ctx(),
                &ids.links,
                0,
                5,
                Some(&HyperlinkTarget::Url { href: href.into() }),
            )
            .unwrap_or_else(|error| panic!("{href}: {error}"));
    }
    for href in [
        "ms-msdt:/id",
        "search-ms:query=x",
        "smb://host/share",
        "javascript:alert(1)",
        "file:///etc/passwd",
        "ftp://example.com",
    ] {
        assert!(
            matches!(
                session.set_text_link(
                    &ctx(),
                    &ids.links,
                    0,
                    5,
                    Some(&HyperlinkTarget::Url { href: href.into() })
                ),
                Err(EditError::InvalidText(_))
            ),
            "{href} is refused"
        );
        let request = edit_request(
            &session,
            json!([{"op": "setTextLink", "target": range(&ids, &session, &ids.links, 0, 5),
                    "link": {"kind": "url", "href": href}}]),
        );
        assert!(session.apply_edits(&request).unwrap().is_err(), "{href}");
    }
}

#[test]
fn a_link_to_a_deleted_slide_reads_and_saves_as_plain_text() {
    let source = deck();
    let session = DeckSession::open(&source, 516).unwrap();
    let ids = ids(&session);
    let copy = session.duplicate_slide(&ctx(), &ids.slide, 1).unwrap();
    session
        .set_text_link(
            &ctx(),
            &ids.links,
            21,
            27,
            Some(&HyperlinkTarget::Slide {
                slide_id: copy.slide_id.clone(),
            }),
        )
        .unwrap();
    let linked = |session: &DeckSession| {
        let snapshot = session.snapshot().unwrap();
        snapshot.slides[0]
            .shapes
            .iter()
            .flat_map(|shape| &shape.text_stories)
            .find(|story| story.id == ids.links)
            .unwrap()
            .paragraphs[1]
            .runs[0]
            .link
            .clone()
    };
    assert!(matches!(linked(&session), Some(RunLink::Slide { .. })));
    session.add_undo_barrier();
    session.delete_slide(&ctx(), &copy.slide_id).unwrap();
    assert_eq!(linked(&session), Some(RunLink::None));
    let saved = session.save().unwrap();
    let body = source_body(&saved, "Links");
    assert!(
        body.paragraphs[1]
            .runs
            .iter()
            .all(|run| run.properties.hyperlink_relationship_id.is_none())
    );
    assert!(session.undo());
    assert!(matches!(linked(&session), Some(RunLink::Slide { .. })));
}

#[test]
fn removing_links_from_text_without_any_changes_nothing() {
    let source = deck();
    let session = DeckSession::open(&source, 517).unwrap();
    let ids = ids(&session);
    let before = session.story(&ids.links).unwrap();
    let length = before.length;
    let request = edit_request(
        &session,
        json!([{"op": "setTextLink", "target": range(&ids, &session, &ids.links, 21, length - 1),
                "link": null}]),
    );
    let application = session.apply_edits(&request).unwrap().unwrap();
    assert!(!application.applied);
    session
        .set_text_link(&ctx(), &ids.links, 21, length - 1, None)
        .unwrap();
    session
        .set_text_link(&ctx(), &ids.links, 0, 5, None)
        .unwrap();
    assert_eq!(session.story(&ids.links).unwrap(), before);
    assert_eq!(
        common::paragraph_deck::slide_xml(&session.save().unwrap()),
        common::paragraph_deck::slide_xml(&source)
    );
    session
        .set_text_link(&ctx(), &ids.links, 0, 14, None)
        .unwrap();
    let story = session.story(&ids.links).unwrap();
    assert!(
        story.paragraphs[0]
            .runs
            .iter()
            .any(|run| run.text.contains("our site") && run.link == Some(RunLink::None))
    );
}

fn hyperlink_targets(bytes: &[u8]) -> Vec<String> {
    let package = pptx_parse::parse_pptx(bytes).unwrap();
    let mut targets: Vec<String> = package
        .relationships
        .get(SLIDE)
        .into_iter()
        .flatten()
        .filter(|relationship| relationship.relationship_type.ends_with("/hyperlink"))
        .map(|relationship| relationship.target.clone())
        .collect();
    targets.sort();
    targets
}

#[test]
fn replaced_and_removed_links_leave_no_relationship_behind() {
    let source = deck();
    assert_eq!(hyperlink_targets(&source), ["https://example.com/source"]);
    let session = DeckSession::open(&source, 518).unwrap();
    let ids = ids(&session);
    session
        .set_text_link(
            &ctx(),
            &ids.links,
            6,
            14,
            Some(&HyperlinkTarget::Url {
                href: "https://example.com/new".into(),
            }),
        )
        .unwrap();
    assert_eq!(
        hyperlink_targets(&session.save().unwrap()),
        ["https://example.com/new"]
    );
    session
        .set_text_link(&ctx(), &ids.links, 0, 20, None)
        .unwrap();
    assert!(hyperlink_targets(&session.save().unwrap()).is_empty());
}

#[test]
fn a_replaced_link_keeps_its_tooltip() {
    let mut parts: std::collections::BTreeMap<String, Vec<u8>> = ooxml_opc::unzip_parts(&deck())
        .unwrap()
        .into_iter()
        .collect();
    let xml = String::from_utf8(parts[SLIDE].clone()).unwrap().replace(
        r#"<a:hlinkClick r:id="rId9"/>"#,
        r#"<a:hlinkClick r:id="rId9" tooltip="Our site"/>"#,
    );
    parts.insert(SLIDE.to_owned(), xml.into_bytes());
    let source = ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap();
    let session = DeckSession::open(&source, 519).unwrap();
    let ids = ids(&session);
    session
        .set_text_link(
            &ctx(),
            &ids.links,
            6,
            14,
            Some(&HyperlinkTarget::Slide {
                slide_id: ids.slide.clone(),
            }),
        )
        .unwrap();
    let saved = common::paragraph_deck::slide_xml(&session.save().unwrap());
    let start = saved.find("<a:hlinkClick").unwrap();
    let element = &saved[start..start + saved[start..].find("/>").unwrap()];
    assert!(element.contains(r#"tooltip="Our site""#), "{element}");
    assert!(
        element.contains(r#"action="ppaction://hlinksldjump""#),
        "{element}"
    );
    assert!(!element.contains("rId9"), "{element}");
}

#[test]
fn a_highlight_in_another_letter_case_is_no_change() {
    let source = deck();
    let session = DeckSession::open(&source, 520).unwrap();
    let ids = ids(&session);
    let request = edit_request(
        &session,
        json!([{"op": "formatText", "target": range(&ids, &session, &ids.links, 14, 20),
                "patch": {"highlight": "#ffff00"}}]),
    );
    let application = session.apply_edits(&request).unwrap().unwrap();
    assert!(!application.applied);
    assert!(!application.receipts[0].changed);
    session
        .format_text(
            &ctx(),
            &ids.links,
            0,
            5,
            &TextStylePatch {
                highlight: Some(Some("#ffff00".into())),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    let story = session.story(&ids.links).unwrap();
    let highlights: Vec<_> = story.paragraphs[0]
        .runs
        .iter()
        .map(|run| run.style.highlight.clone())
        .collect();
    assert_eq!(highlights[0].as_deref(), Some("#FFFF00"));
    assert!(highlights.contains(&Some("#FFFF00".into())));
}

fn list_replicas(left_client: u64, right_client: u64) -> (DeckSession, DeckSession) {
    let source = deck();
    let left = DeckSession::open(&source, left_client).unwrap();
    left.set_collaborative().unwrap();
    let seed = left.encode_state_as_update_v1();
    let right = DeckSession::open_from_update_with_source(&seed, &source, right_client).unwrap();
    right.set_collaborative().unwrap();
    (left, right)
}

/// A visible marker hangs and no marker sits flush, as each list edit leaves a paragraph.
fn assert_consistent_list(session: &DeckSession, story_id: &str) -> pptx_edit::ParagraphSnapshot {
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = slide
        .shapes
        .iter()
        .find(|shape| shape.text_stories.iter().any(|story| story.id == story_id))
        .unwrap();
    let paragraph = session
        .story_formatting(&slide.id, &shape.id, story_id)
        .unwrap()
        .paragraphs
        .remove(0);
    let marker = paragraph
        .bullet_json
        .as_deref()
        .map(|json| serde_json::from_str::<Bullet>(json).unwrap())
        .filter(|bullet| *bullet != Bullet::None);
    let indent = paragraph.indent.unwrap_or_default();
    assert_eq!(
        marker.is_some(),
        indent < 0,
        "marker {marker:?} with margin {:?} and indent {indent}",
        paragraph.margin_left
    );
    paragraph
}

#[test]
fn concurrent_list_edits_leave_each_paragraph_a_consistent_list() {
    for (left_client, right_client) in [(611, 612), (614, 613)] {
        let (left, right) = list_replicas(left_client, right_client);
        let ids = ids(&left);
        left.set_paragraph_properties(&ctx(), &ids.links, 0, 0, &bullet("•", None))
            .unwrap();
        right
            .set_paragraph_properties(
                &ctx(),
                &ids.links,
                0,
                0,
                &ParagraphPropertiesPatch {
                    bullet: Some(None),
                    ..ParagraphPropertiesPatch::default()
                },
            )
            .unwrap();
        sync(&left, &right);
        sync(&right, &left);
        assert_eq!(
            left.story(&ids.links).unwrap(),
            right.story(&ids.links).unwrap()
        );
        assert_consistent_list(&left, &ids.links);

        left.set_paragraph_properties(
            &ctx(),
            &ids.body,
            0,
            0,
            &ParagraphPropertiesPatch {
                bullet: Some(None),
                ..ParagraphPropertiesPatch::default()
            },
        )
        .unwrap();
        right
            .set_paragraph_properties(&ctx(), &ids.body, 0, 0, &bullet("■", None))
            .unwrap();
        sync(&left, &right);
        sync(&right, &left);
        assert_eq!(
            left.story(&ids.body).unwrap(),
            right.story(&ids.body).unwrap()
        );
        assert_consistent_list(&right, &ids.body);
        assert_eq!(left.save().unwrap(), right.save().unwrap());
    }
}

#[test]
fn a_level_step_shifts_an_own_margin_by_the_levels_own_margins() {
    let mut parts: std::collections::BTreeMap<String, Vec<u8>> = ooxml_opc::unzip_parts(&deck())
        .unwrap()
        .into_iter()
        .collect();
    let xml = String::from_utf8(parts[SLIDE].clone()).unwrap().replacen(
        r#"<a:pPr lvl="0" /><a:r><a:rPr /><a:t>First level"#,
        r#"<a:pPr lvl="0" marL="300000" indent="-200000"/><a:r><a:rPr /><a:t>First level"#,
        1,
    );
    parts.insert(SLIDE.to_owned(), xml.into_bytes());
    let source = ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap();
    let session = DeckSession::open(&source, 521).unwrap();
    let ids = ids(&session);
    session
        .set_paragraph_properties(
            &ctx(),
            &ids.body,
            0,
            0,
            &ParagraphPropertiesPatch {
                level_delta: Some(1),
                ..ParagraphPropertiesPatch::default()
            },
        )
        .unwrap();
    let first = &session.story(&ids.body).unwrap().paragraphs[0];
    assert_eq!(first.level, 1);
    assert_eq!(
        (first.margin_left, first.indent),
        (Some(300_000 + 685_800 - 342_900), Some(-200_000)),
        "the layout's levels step by 342900 EMU"
    );
}
