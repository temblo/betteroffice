#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use pptx_edit::{
    DeckSession, EditCtx, EditFailureCode, EditRequest, EditSource, FindRequest, TableDraft,
    TextQuery,
};
use serde_json::json;
use support::{deck, field, placeholder, text};

fn sync(left: &DeckSession, right: &DeckSession) {
    let a = left.encode_state_as_update_v1();
    let b = right.encode_state_as_update_v1();
    left.apply_update_v1(&b).unwrap();
    right.apply_update_v1(&a).unwrap();
}

fn query(text: &str) -> TextQuery {
    TextQuery {
        text: text.to_owned(),
        include_notes: true,
        ..TextQuery::default()
    }
}

/// Two slides: a body with plain text and a paragraph holding a field, and a title.
fn source() -> Vec<u8> {
    let first = placeholder(
        2,
        "body",
        &format!(
            "{}{}<a:p><a:r><a:t>Cat on </a:t></a:r>{}</a:p>",
            text("The cat sat on the Cat mat"),
            text("concatenate CAT_ cat."),
            field("datetime1", "cat day"),
        ),
        false,
    );
    let second = placeholder(3, "title", &text("Another cat"), false);
    deck(&[(&first, false), (&second, false)], "", "", "", None)
}

fn open(client: u64) -> DeckSession {
    let session = DeckSession::open(&source(), client).unwrap();
    let ctx = EditCtx::local("test");
    let slides = session.slide_ids().unwrap();
    session
        .set_slide_notes(&ctx, &slides[1], "Say cat twice\nthen CAT")
        .unwrap();
    session
        .add_table(
            &ctx,
            &slides[1],
            &TableDraft {
                name: None,
                rect: None,
                rows: 1,
                columns: 2,
                cells: vec![vec!["cat cell".to_owned(), "dog".to_owned()]],
            },
        )
        .unwrap();
    session
}

fn texts(session: &DeckSession, needle: &str) -> Vec<String> {
    session
        .find_all_text(&query(needle), None)
        .unwrap()
        .matches
        .into_iter()
        .map(|hit| hit.text)
        .collect()
}

#[test]
fn finds_across_text_tables_and_notes_without_case_by_default() {
    let session = open(8101);
    let slides = session.slide_ids().unwrap();
    let found = session.find_all_text(&query("cat"), None).unwrap();
    assert!(!found.truncated);
    let hits: Vec<(usize, Option<&str>, &str, bool)> = found
        .matches
        .iter()
        .map(|hit| {
            (
                hit.slide_index,
                hit.story_id.as_deref().map(|_| "story"),
                hit.text.as_str(),
                hit.replaceable,
            )
        })
        .collect();
    assert_eq!(
        hits,
        [
            (0, Some("story"), "cat", true),
            (0, Some("story"), "Cat", true),
            (0, Some("story"), "cat", true),
            (0, Some("story"), "CAT", true),
            (0, Some("story"), "cat", true),
            (0, Some("story"), "Cat", true),
            (0, Some("story"), "cat", false),
            (1, Some("story"), "cat", true),
            (1, Some("story"), "cat", true),
            (1, None, "cat", true),
            (1, None, "CAT", true),
        ]
    );
    let first = &found.matches[0];
    assert_eq!((first.start, first.end), (4, 7));
    assert_eq!(first.before, "The ");
    assert_eq!(first.after, " sat on the Cat mat");
    let notes: Vec<(u32, u32)> = found
        .matches
        .iter()
        .filter(|hit| hit.shape_id.is_none())
        .map(|hit| (hit.start, hit.end))
        .collect();
    assert_eq!(notes, [(4, 7), (19, 22)]);
    assert!(
        found
            .matches
            .iter()
            .filter(|hit| hit.shape_id.is_none())
            .all(|hit| hit.slide_id == slides[1])
    );

    let exact = TextQuery {
        match_case: true,
        ..query("Cat")
    };
    assert_eq!(
        session
            .find_all_text(&exact, None)
            .unwrap()
            .matches
            .iter()
            .map(|hit| hit.text.as_str())
            .collect::<Vec<_>>(),
        ["Cat", "Cat"]
    );
    let words = TextQuery {
        whole_word: true,
        ..query("cat")
    };
    let words: Vec<String> = session
        .find_all_text(&words, None)
        .unwrap()
        .matches
        .into_iter()
        .map(|hit| format!("{}|{}", hit.text, hit.after))
        .collect();
    assert!(!words.iter().any(|hit| hit.starts_with("cat|enate")));
    assert!(!words.iter().any(|hit| hit.starts_with("CAT|_")));
    assert!(words.iter().any(|hit| hit == "cat|."));
    let without_notes = TextQuery {
        include_notes: false,
        ..query("cat")
    };
    assert_eq!(
        session
            .find_all_text(&without_notes, None)
            .unwrap()
            .matches
            .len(),
        9
    );
    let limited = session.find_all_text(&query("cat"), Some(2)).unwrap();
    assert_eq!(limited.matches.len(), 2);
    assert!(limited.truncated);
    assert!(texts(&session, "").is_empty());
    assert!(texts(&session, "cat\nsat").is_empty());
}

#[test]
fn replace_all_is_one_change_and_one_undo_step_and_saves() {
    let session = open(8102);
    let before = session.save().unwrap();
    let updates = std::rc::Rc::new(std::cell::Cell::new(0));
    let counter = updates.clone();
    let _subscription = session
        .observe_update_v1(move |_| counter.set(counter.get() + 1))
        .unwrap();
    let receipt = session
        .replace_all_text(&query("cat"), "dog", EditSource::Host)
        .unwrap()
        .unwrap();
    assert_eq!(updates.get(), 1);
    assert_eq!((receipt.replaced, receipt.skipped), (10, 1));
    assert_eq!(receipt.changed_slides.len(), 2);
    assert_eq!(texts(&session, "cat"), ["cat"]);
    assert_eq!(texts(&session, "dog").len(), 11);
    let slides = session.snapshot().unwrap().slides;
    assert_eq!(slides[1].notes, "Say dog twice\nthen dog");

    let saved = session.save().unwrap();
    let reopened = DeckSession::open(&saved, 8103).unwrap();
    assert_eq!(texts(&reopened, "dog").len(), 11);
    assert_eq!(
        reopened.snapshot().unwrap().slides[0].shapes[0].text_stories[0].plain_text(),
        "The dog sat on the dog mat\ncondogenate dog_ dog.\ndog on cat day"
    );

    assert!(session.undo());
    assert_eq!(texts(&session, "dog").len(), 1);
    assert_eq!(session.save().unwrap(), before);

    let nothing = session
        .replace_all_text(&query("zebra"), "x", EditSource::Host)
        .unwrap()
        .unwrap();
    assert_eq!(nothing.replaced, 0);
    let deleted = session
        .replace_all_text(
            &TextQuery {
                whole_word: true,
                ..query("cat")
            },
            "",
            EditSource::Agent,
        )
        .unwrap()
        .unwrap();
    assert!(deleted.replaced > 0);
    assert!(!texts(&session, "concatenate").is_empty());
}

#[test]
fn replace_all_converges_with_a_concurrent_edit() {
    let left = open(8104);
    let right = DeckSession::open_from_update_with_source(
        &left.encode_state_as_update_v1(),
        &source(),
        8105,
    )
    .unwrap();
    let ctx = EditCtx::local("test");
    let slide = left.slide_ids().unwrap()[1].clone();
    right.set_slide_notes(&ctx, &slide, "No pets").unwrap();
    left.replace_all_text(&query("cat"), "fox", EditSource::Host)
        .unwrap()
        .unwrap();
    sync(&left, &right);
    assert_eq!(left.snapshot().unwrap(), right.snapshot().unwrap());
    assert_eq!(texts(&right, "fox").len(), texts(&left, "fox").len());
    assert_eq!(left.save().unwrap(), right.save().unwrap());
}

#[test]
fn search_targets_and_finds_take_case_and_whole_word_flags() {
    let session = open(8107);
    let slide = session.snapshot().unwrap().slides[0].clone();
    let shape = &slide.shapes[0];
    let story = &shape.text_stories[0];
    let within = json!({"slideId": slide.id, "shapeId": shape.id, "storyId": story.id});
    let request = |target: serde_json::Value| -> EditRequest {
        serde_json::from_value(json!({
            "expectVersion": session.version().to_string(),
            "steps": [{"op": "replaceText", "target": target, "text": "MAT"}],
        }))
        .unwrap()
    };
    let refused = session
        .apply_edits(&request(
            json!({"kind": "search", "within": within, "text": "MAT"}),
        ))
        .unwrap()
        .unwrap_err();
    assert_eq!(refused.failure.code, EditFailureCode::MissingTarget);
    session
        .apply_edits(&request(
            json!({"kind": "search", "within": within, "text": "MAT", "matchCase": false}),
        ))
        .unwrap()
        .unwrap();
    let refused = session
        .apply_edits(&request(
            json!({"kind": "search", "within": within, "text": "the", "matchCase": false}),
        ))
        .unwrap()
        .unwrap_err();
    assert_eq!(refused.failure.code, EditFailureCode::AmbiguousTarget);
    session
        .apply_edits(&request(json!({"kind": "search", "within": within,
            "text": "concatenate", "matchCase": false, "wholeWord": true})))
        .unwrap()
        .unwrap();
    assert!(texts(&session, "concatenate").is_empty());

    let found = session
        .find_text(&FindRequest {
            text: "CAT".to_owned(),
            within: None,
            limit: None,
            match_case: Some(false),
            whole_word: Some(true),
        })
        .unwrap()
        .unwrap();
    let words: Vec<&str> = found.matches.iter().map(|hit| hit.text.as_str()).collect();
    assert!(words.contains(&"Cat") && words.contains(&"cat"));
    assert!(!words.iter().any(|word| word.contains('_')));
    let exact = session
        .find_text(&FindRequest {
            text: "CAT".to_owned(),
            within: None,
            limit: None,
            match_case: None,
            whole_word: None,
        })
        .unwrap()
        .unwrap();
    assert!(exact.matches.iter().all(|hit| hit.text == "CAT"));
}

#[test]
fn whole_word_finds_a_word_an_overlapping_candidate_hides() {
    let body = placeholder(2, "body", &text("xa a a"), false);
    let session = DeckSession::open(&deck(&[(&body, false)], "", "", "", None), 8108).unwrap();
    let words = TextQuery {
        whole_word: true,
        ..query("a a")
    };
    let found = session.find_all_text(&words, None).unwrap();
    let ranges: Vec<(u32, u32)> = found
        .matches
        .iter()
        .map(|hit| (hit.start, hit.end))
        .collect();
    assert_eq!(ranges, [(3, 6)]);

    let slide = session.snapshot().unwrap().slides[0].clone();
    let shape = &slide.shapes[0];
    let within = json!({"slideId": slide.id, "shapeId": shape.id,
        "storyId": shape.text_stories[0].id});
    let target = session
        .find_text(&FindRequest {
            text: "a a".to_owned(),
            within: Some(serde_json::from_value(within).unwrap()),
            limit: None,
            match_case: None,
            whole_word: Some(true),
        })
        .unwrap()
        .unwrap();
    let ranges: Vec<(u32, u32)> = target
        .matches
        .iter()
        .map(|hit| (hit.range.start, hit.range.end))
        .collect();
    assert_eq!(ranges, [(3, 6)]);

    let receipt = session
        .replace_all_text(&words, "b", EditSource::Host)
        .unwrap()
        .unwrap();
    assert_eq!(receipt.replaced, 1);
    assert_eq!(
        session.snapshot().unwrap().slides[0].shapes[0].text_stories[0].plain_text(),
        "xa b"
    );
}

#[test]
fn replace_all_replaces_twenty_thousand_matches_in_one_story_quickly() {
    let paragraphs: String = (0..200).map(|_| text(&"cat ".repeat(100))).collect();
    let body = placeholder(2, "body", &paragraphs, false);
    let session = DeckSession::open(&deck(&[(&body, false)], "", "", "", None), 8109).unwrap();
    let found = session.find_all_text(&query("cat"), None).unwrap();
    assert!(found.truncated, "a find lists at most 10,000");
    let started = std::time::Instant::now();
    let receipt = session
        .replace_all_text(&query("cat"), "dog", EditSource::Host)
        .unwrap()
        .unwrap();
    let elapsed = started.elapsed();
    assert_eq!(receipt.replaced, 20_000);
    assert!(texts(&session, "cat").is_empty());
    let limit = std::time::Duration::from_secs(if cfg!(debug_assertions) { 15 } else { 3 });
    assert!(elapsed < limit, "replacing 20,000 matches took {elapsed:?}");
    assert!(session.undo());
    assert_eq!(
        session
            .find_all_text(&query("cat"), Some(usize::MAX))
            .unwrap()
            .matches
            .len(),
        10_000
    );
}

#[test]
fn replacing_in_notes_keeps_their_runs() {
    let body = placeholder(2, "body", &text("Body"), false);
    let session = DeckSession::open(&deck(&[(&body, false)], "", "", "", None), 8110).unwrap();
    let slide = session.slide_ids().unwrap()[0].clone();
    session
        .set_slide_notes(&EditCtx::local("test"), &slide, "Bold cat, plain cat")
        .unwrap();
    let mut parts = ooxml_opc::unzip_parts(&session.save().unwrap()).unwrap();
    let (_, notes) = parts
        .iter_mut()
        .find(|(path, _)| path.starts_with("ppt/notesSlides/") && path.ends_with(".xml"))
        .unwrap();
    let xml = String::from_utf8(notes.clone()).unwrap();
    let run = xml
        .find("<a:r>")
        .map(|start| &xml[start..xml[start..].find("</a:r>").unwrap() + start + 6])
        .unwrap()
        .to_owned();
    *notes = xml
        .replace(
            &run,
            r#"<a:r><a:rPr b="1"/><a:t>Bold cat,</a:t></a:r><a:r><a:rPr i="1"/><a:t> plain cat</a:t></a:r>"#,
        )
        .into_bytes();
    let formatted = ooxml_opc::rezip_parts(&parts).unwrap();
    let session = DeckSession::open(&formatted, 8111).unwrap();
    assert_eq!(
        session.snapshot().unwrap().slides[0].notes,
        "Bold cat, plain cat"
    );
    session
        .replace_all_text(&query("cat"), "elephant", EditSource::Host)
        .unwrap()
        .unwrap();
    let saved = ooxml_opc::unzip_parts(&session.save().unwrap()).unwrap();
    let (_, notes) = saved
        .iter()
        .find(|(path, _)| path.starts_with("ppt/notesSlides/") && path.ends_with(".xml"))
        .unwrap();
    let xml = String::from_utf8(notes.clone()).unwrap();
    assert!(
        xml.contains(r#"<a:rPr b="1"/><a:t>Bold elephant,</a:t>"#),
        "{xml}"
    );
    assert!(
        xml.contains(r#"<a:rPr i="1"/><a:t> plain elephant</a:t>"#),
        "{xml}"
    );
}
