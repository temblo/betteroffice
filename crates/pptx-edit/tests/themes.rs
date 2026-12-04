//! Themes: applied whole, a colour or a font at a time, followed by shapes and text that take
//! theirs from the theme, saved to the theme part and merged between replicas.

use std::collections::BTreeMap;

use pptx_edit::{
    DeckSession, EditCtx, EditRequest, TextStyle, TextStylePatch, ThemeDefinition, ThemeFontSlot,
    builtin_theme, builtin_themes, outcome_json, theme_from_file,
};
use serde_json::{Value, json};

const BASE: &[u8] = include_bytes!("../../pptx-render/tests/fixtures/prstgeom.pptx");
const SLIDE: &str = "ppt/slides/slide1.xml";
const THEME: &str = "ppt/theme/theme1.xml";
const A: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;

fn context() -> EditCtx {
    EditCtx::local("test")
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn text(bytes: &[u8], path: &str) -> String {
    String::from_utf8(parts(bytes)[path].clone()).unwrap()
}

/// The fixture with a shape filled with accent 1 holding a run in a darker accent 2 in the
/// heading font, then a run in a fixed colour.
fn deck() -> Vec<u8> {
    let mut parts = parts(BASE);
    let slide = String::from_utf8(parts[SLIDE].clone()).unwrap().replace(
        "</p:spTree>",
        &format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="200000" name="Themed"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm {A}><a:off x="0" y="0"/><a:ext cx="2000000" cy="800000"/></a:xfrm><a:prstGeom prst="rect" {A}><a:avLst/></a:prstGeom><a:solidFill {A}><a:schemeClr val="accent1"/></a:solidFill></p:spPr><p:txBody><a:bodyPr {A}/><a:lstStyle {A}/><a:p {A}><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr></a:solidFill><a:latin typeface="+mj-lt"/></a:rPr><a:t>Scheme</a:t></a:r><a:r><a:rPr lang="en-US"><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:rPr><a:t> fixed</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>"#
        ),
    );
    parts.insert(SLIDE.to_owned(), slide.into_bytes());
    let entries: Vec<(String, Vec<u8>)> = parts.into_iter().collect();
    ooxml_opc::rezip_parts(&entries).unwrap()
}

fn themed(session: &DeckSession) -> pptx_edit::ShapeSnapshot {
    session.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| shape.name == "Themed")
        .unwrap()
        .clone()
}

fn run_colors(session: &DeckSession) -> Vec<(String, Option<String>)> {
    themed(session).text_stories[0].paragraphs[0]
        .runs
        .iter()
        .map(|run| (run.text.clone(), run.style.color.clone()))
        .collect()
}

/// `hex` darkened to 75% of its luminance, as the scheme colour's `lumMod` does.
fn darker(hex: &str) -> String {
    let value = ooxml_drawingml::ColorValue {
        rgb: Some(hex.trim_start_matches('#').to_owned()),
        luminance_modulation: Some(0.75),
        ..Default::default()
    };
    ooxml_drawingml::resolve_color_value_to_hex_with_theme(Some(&value), None).unwrap()
}

#[test]
fn eight_builtin_themes_are_valid_and_distinct() {
    let themes = builtin_themes();
    assert_eq!(themes.len(), 8);
    let mut ids: Vec<_> = themes.iter().map(|theme| theme.id).collect();
    ids.dedup();
    assert_eq!(ids.len(), 8);
    for theme in &themes {
        assert_eq!(theme.theme.normalized().unwrap(), theme.theme);
        assert_eq!(theme.preview.len(), 6);
        assert_eq!(theme.preview[2], theme.theme.colors["accent1"]);
    }
    assert!(builtin_theme("nope").is_err());
}

#[test]
fn a_builtin_theme_recolours_shapes_and_scheme_text_and_undoes_as_one_step() {
    let session = DeckSession::open(&deck(), 51_001).unwrap();
    let before = session.theme().unwrap();
    assert_eq!(before.theme.colors["accent1"], "#4472C4");
    assert_eq!(before.theme.fonts.major, "Calibri Light");
    let ocean = builtin_theme("ocean").unwrap();
    let receipt = session.apply_builtin_theme(&context(), "ocean").unwrap();
    assert!(receipt.changed);
    assert_eq!(session.theme().unwrap().theme, ocean);
    assert_eq!(
        themed(&session).resolved_fill_color.as_deref(),
        Some(ocean.colors["accent1"].as_str())
    );
    assert_eq!(
        run_colors(&session),
        vec![
            ("Scheme".to_owned(), Some(darker(&ocean.colors["accent2"]))),
            (" fixed".to_owned(), Some("#123456".to_owned())),
        ]
    );
    let package = session.render_package();
    assert_eq!(
        package.themes[0].theme.font_scheme.major_font.latin,
        "Arial"
    );
    assert_eq!(package.themes[0].theme.name, "Ocean");
    assert!(session.undo());
    assert_eq!(session.theme().unwrap(), before);
    assert_eq!(
        run_colors(&session)[0].1,
        Some(darker("#ED7D31")),
        "undo puts the scheme colour back"
    );
}

#[test]
fn a_saved_theme_reopens_with_its_part_patched_and_scheme_references_kept() {
    let source = deck();
    let session = DeckSession::open(&source, 51_010).unwrap();
    session.apply_builtin_theme(&context(), "forest").unwrap();
    let bytes = session.save().unwrap();
    let theme = text(&bytes, THEME);
    let forest = builtin_theme("forest").unwrap();
    assert!(theme.contains(r#"name="Forest""#), "{theme}");
    assert!(
        theme.contains(&format!(
            r#"<a:accent1><a:srgbClr val="{}"/></a:accent1>"#,
            forest.colors["accent1"].trim_start_matches('#')
        )),
        "{theme}"
    );
    assert!(
        theme.contains(r#"<a:latin typeface="Georgia"/>"#),
        "{theme}"
    );
    assert!(
        theme.contains("<a:fmtScheme"),
        "the format scheme stays: {theme}"
    );
    let slide = text(&bytes, SLIDE);
    assert!(slide.contains(r#"<a:schemeClr val="accent2">"#), "{slide}");
    let before = parts(&source);
    let after = parts(&bytes);
    for (path, part) in &before {
        if path != THEME {
            assert_eq!(after.get(path), Some(part), "{path} is untouched");
        }
    }
    let reopened = DeckSession::open(&bytes, 51_011).unwrap();
    assert_eq!(reopened.theme().unwrap().theme, forest);
    assert_eq!(run_colors(&reopened), run_colors(&session));
    assert_eq!(theme_from_file(&bytes).unwrap(), forest);
}

#[test]
fn one_colour_or_one_font_changes_alone() {
    let session = DeckSession::open(&deck(), 51_020).unwrap();
    let before = session.theme().unwrap().theme;
    session
        .set_theme_color(&context(), "accent2", "#00aa00")
        .unwrap();
    let after = session.theme().unwrap().theme;
    assert_eq!(after.colors["accent2"], "#00AA00");
    assert_eq!(after.colors["accent1"], before.colors["accent1"]);
    assert_eq!(run_colors(&session)[0].1, Some(darker("#00AA00")));
    session
        .set_theme_font(&context(), ThemeFontSlot::Major, "Georgia")
        .unwrap();
    assert_eq!(session.theme().unwrap().theme.fonts.major, "Georgia");
    assert_eq!(session.theme().unwrap().theme.fonts.minor, "Calibri");
    assert!(
        !session
            .set_theme_color(&context(), "accent2", "#00AA00")
            .unwrap()
            .changed
    );
    for result in [
        session.set_theme_color(&context(), "accent9", "#000000"),
        session.set_theme_color(&context(), "accent1", "blue"),
        session.set_theme_font(&context(), ThemeFontSlot::Minor, " "),
    ] {
        assert!(result.is_err());
    }
}

#[test]
fn typed_text_keeps_the_scheme_colour_and_an_explicit_colour_leaves_it() {
    let session = DeckSession::open(&deck(), 51_030).unwrap();
    let shape = themed(&session);
    let story = shape.text_stories[0].id.clone();
    let style = shape.text_stories[0].paragraphs[0].runs[0].style.clone();
    session
        .insert_text(&context(), &story, 6, "!", &style)
        .unwrap();
    session
        .format_text(
            &context(),
            &story,
            0,
            1,
            &TextStylePatch {
                color: Some("#FF0000".into()),
                ..TextStylePatch::default()
            },
        )
        .unwrap();
    session.apply_builtin_theme(&context(), "berry").unwrap();
    let berry = darker(&builtin_theme("berry").unwrap().colors["accent2"]);
    assert_eq!(
        run_colors(&session),
        vec![
            ("S".to_owned(), Some("#FF0000".to_owned())),
            ("cheme!".to_owned(), Some(berry)),
            (" fixed".to_owned(), Some("#123456".to_owned())),
        ]
    );
    let other = TextStyle {
        color: Some("#00FF00".into()),
        ..style
    };
    session
        .insert_text(&context(), &story, 7, "?", &other)
        .unwrap();
    session.apply_builtin_theme(&context(), "paper").unwrap();
    let colors = run_colors(&session);
    assert_eq!(colors[2], ("?".to_owned(), Some("#00FF00".to_owned())));
}

fn sync(left: &DeckSession, right: &DeckSession) {
    let a = left.encode_state_as_update_v1();
    let b = right.encode_state_as_update_v1();
    left.apply_update_v1(&b).unwrap();
    right.apply_update_v1(&a).unwrap();
}

#[test]
fn replicas_changing_the_theme_at_once_converge() {
    let source = deck();
    let left = DeckSession::open(&source, 51_040).unwrap();
    let right = DeckSession::open_from_update_with_source(
        &left.encode_state_as_update_v1(),
        &source,
        51_041,
    )
    .unwrap();
    left.apply_builtin_theme(&context(), "sunset").unwrap();
    right
        .set_theme_font(&context(), ThemeFontSlot::Minor, "Georgia")
        .unwrap();
    sync(&left, &right);
    let theme = left.theme().unwrap();
    assert_eq!(theme, right.theme().unwrap());
    assert_eq!(theme.theme.fonts.minor, "Georgia");
    assert_eq!(theme.theme.colors["accent1"], "#E4572E");
    assert_eq!(left.snapshot().unwrap(), right.snapshot().unwrap());
    assert_eq!(
        text(&left.save().unwrap(), THEME),
        text(&right.save().unwrap(), THEME)
    );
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
fn batch_steps_apply_themes_colours_and_fonts_and_refuse_bad_ones() {
    let session = DeckSession::open(&deck(), 51_050).unwrap();
    let outcome = batch(&session, json!([{"op": "applyTheme", "builtin": "slate"}]));
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert_eq!(session.theme().unwrap().theme.name, "Slate");
    let custom: ThemeDefinition = ThemeDefinition {
        name: "Custom".into(),
        ..builtin_theme("graphite").unwrap()
    };
    let outcome = batch(&session, json!([{"op": "applyTheme", "theme": custom}]));
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert_eq!(session.theme().unwrap().theme, custom);
    let outcome = batch(
        &session,
        json!([{"op": "setThemeColor", "slot": "accent3", "color": "#010203"}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let outcome = batch(
        &session,
        json!([{"op": "setThemeFont", "slot": "minor", "typeface": "Cambria"}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let theme = session.theme().unwrap().theme;
    assert_eq!(theme.colors["accent3"], "#010203");
    assert_eq!(theme.fonts.minor, "Cambria");
    for steps in [
        json!([{"op": "applyTheme", "builtin": "nope"}]),
        json!([{"op": "applyTheme", "builtin": "slate", "theme": custom}]),
        json!([{"op": "applyTheme"}]),
        json!([{"op": "setThemeColor", "slot": "accent7", "color": "#010203"}]),
        json!([{"op": "setThemeColor", "slot": "accent1", "color": "red"}]),
        json!([{"op": "setThemeFont", "slot": "major", "typeface": ""}]),
    ] {
        let outcome = batch(&session, steps.clone());
        assert_eq!(outcome["ok"], false, "{steps}");
        assert_eq!(outcome["failure"]["code"], "invalid-step", "{outcome}");
    }
}
