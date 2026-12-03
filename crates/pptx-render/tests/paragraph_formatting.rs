#[path = "../../pptx-edit/tests/common/paragraph_deck.rs"]
mod fixture;

use pptx_edit::{
    DeckSession, EditCtx, HyperlinkTarget, LineSpacingValue, ListBullet, ParagraphPropertiesPatch,
    TextStylePatch,
};
use pptx_render::{PositionedTextLine, Primitive, SlideRenderer, TextLinkTarget, TextParagraph};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn ctx() -> EditCtx {
    EditCtx::local("test")
}

fn story(session: &DeckSession, name: &str) -> (String, String) {
    let snapshot = session.snapshot().unwrap();
    let shape = snapshot.slides[0]
        .shapes
        .iter()
        .find(|shape| shape.name == name)
        .unwrap();
    (shape.id.clone(), shape.text_stories[0].id.clone())
}

fn text_box(
    session: &DeckSession,
    shape_id: &str,
) -> (Vec<TextParagraph>, Vec<PositionedTextLine>) {
    let mut renderer = SlideRenderer::new();
    renderer.register_font("Arial", false, false, FONT).unwrap();
    let layout = renderer
        .layout_slide(session.package(), &session.snapshot().unwrap(), 0)
        .unwrap();
    layout
        .display_list
        .primitives
        .into_iter()
        .find_map(|primitive| match primitive {
            Primitive::TextBox {
                shape_id: Some(id),
                paragraphs,
                lines,
                ..
            } if id == shape_id => Some((paragraphs, lines)),
            _ => None,
        })
        .unwrap()
}

#[test]
fn an_edited_bullet_draws_its_marker_and_hangs_the_text() {
    let session = DeckSession::open(&fixture::deck(), 801).unwrap();
    let (shape, links) = story(&session, "Links");
    let (_, before) = text_box(&session, &shape);
    let text_x = before[0].runs[0].x;
    session
        .set_paragraph_properties(
            &ctx(),
            &links,
            0,
            0,
            &ParagraphPropertiesPatch {
                bullet: Some(Some(ListBullet {
                    character: "•".into(),
                    font: Some("Arial".into()),
                })),
                ..ParagraphPropertiesPatch::default()
            },
        )
        .unwrap();
    let (_, lines) = text_box(&session, &shape);
    let marker = &lines[0].runs[0];
    assert_eq!(marker.text, "•");
    assert!((marker.x - text_x).abs() < 0.5, "{} vs {text_x}", marker.x);
    let first_text = lines[0]
        .runs
        .iter()
        .find(|run| run.text.contains("Visit"))
        .unwrap();
    assert!(first_text.x > marker.x + 20.0, "{}", first_text.x);
    let second = lines
        .iter()
        .find(|line| line.runs.iter().any(|run| run.text.contains("Second")))
        .unwrap();
    assert!(second.runs.iter().all(|run| run.text != "•"));
}

#[test]
fn removing_an_inherited_bullet_hides_its_marker() {
    let session = DeckSession::open(&fixture::deck(), 802).unwrap();
    let (shape, body) = story(&session, "Inherited bullets");
    let (_, before) = text_box(&session, &shape);
    assert_eq!(before[0].runs[0].text, "•");
    session
        .set_paragraph_properties(
            &ctx(),
            &body,
            0,
            0,
            &ParagraphPropertiesPatch {
                bullet: Some(None),
                ..ParagraphPropertiesPatch::default()
            },
        )
        .unwrap();
    let (_, lines) = text_box(&session, &shape);
    assert!(lines[0].runs.iter().all(|run| run.text != "•"));
    assert!(lines[0].runs[0].x < before[0].runs[1].x);
}

#[test]
fn line_and_paragraph_spacing_move_the_lines() {
    let session = DeckSession::open(&fixture::deck(), 803).unwrap();
    let (shape, links) = story(&session, "Links");
    let (_, before) = text_box(&session, &shape);
    let gap = before[1].baseline - before[0].baseline;
    session
        .set_paragraph_properties(
            &ctx(),
            &links,
            0,
            30,
            &ParagraphPropertiesPatch {
                line_spacing: Some(LineSpacingValue::Multiple(2.0)),
                ..ParagraphPropertiesPatch::default()
            },
        )
        .unwrap();
    let (_, doubled) = text_box(&session, &shape);
    let doubled_gap = doubled[1].baseline - doubled[0].baseline;
    assert!(
        (doubled_gap / gap - 2.0).abs() < 0.15,
        "{gap} -> {doubled_gap}"
    );
    session
        .set_paragraph_properties(
            &ctx(),
            &links,
            30,
            30,
            &ParagraphPropertiesPatch {
                space_before_pt: Some(24.0),
                ..ParagraphPropertiesPatch::default()
            },
        )
        .unwrap();
    let (_, spaced) = text_box(&session, &shape);
    let spaced_gap = spaced[1].baseline - spaced[0].baseline;
    assert!(
        (spaced_gap - doubled_gap - 32.0).abs() < 1.0,
        "{doubled_gap} -> {spaced_gap}"
    );
}

#[test]
fn highlights_and_links_reach_the_display_list() {
    let session = DeckSession::open(&fixture::deck(), 804).unwrap();
    let (shape, links) = story(&session, "Links");
    let snapshot = session.snapshot().unwrap();
    let slide_id = snapshot.slides[0].id.clone();
    let (paragraphs, lines) = text_box(&session, &shape);
    assert!(
        lines[0]
            .runs
            .iter()
            .any(|run| run.text == " today" && run.highlight.as_deref() == Some("#FFFF00"))
    );
    assert_eq!(paragraphs[0].links.len(), 1);
    session
        .format_text(
            &ctx(),
            &links,
            0,
            5,
            &TextStylePatch {
                highlight: Some(Some("#00FF00".into())),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    session
        .set_text_link(
            &ctx(),
            &links,
            0,
            5,
            Some(&HyperlinkTarget::Url {
                href: "https://example.com/new".into(),
            }),
        )
        .unwrap();
    session.set_text_link(&ctx(), &links, 6, 14, None).unwrap();
    session
        .set_text_link(
            &ctx(),
            &links,
            21,
            27,
            Some(&HyperlinkTarget::Slide {
                slide_id: slide_id.clone(),
            }),
        )
        .unwrap();
    let (paragraphs, lines) = text_box(&session, &shape);
    let visit = lines[0]
        .runs
        .iter()
        .find(|run| run.text == "Visit")
        .unwrap();
    assert_eq!(visit.highlight.as_deref(), Some("#00FF00"));
    assert!(visit.underline);
    assert_eq!(
        paragraphs[0]
            .links
            .iter()
            .map(|link| (link.start, link.end, link.target.clone()))
            .collect::<Vec<_>>(),
        vec![(
            0,
            5,
            TextLinkTarget::Url {
                href: "https://example.com/new".into()
            }
        )]
    );
    assert_eq!(
        paragraphs[1]
            .links
            .iter()
            .map(|link| (link.start, link.end, link.target.clone()))
            .collect::<Vec<_>>(),
        vec![(0, 6, TextLinkTarget::SlideId { slide_id })]
    );
}
