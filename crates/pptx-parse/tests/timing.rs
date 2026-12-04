//! Slide transitions and the main animation sequence: read from PowerPoint's XML, and written
//! back so a fresh parse reads what was written while the rest of the part stays as it was.

use std::collections::HashSet;

use pptx_parse::{
    AnimationClass, AnimationEffect, AnimationTrigger, DeckWrite, EffectTarget, EffectWrite,
    ShapeWrite, SlideTransition, SlideWrite, TimingWrite, TransitionWrite, parse_pptx,
    write_pptx_with_edits,
};

const ANIMATED: &str = include_str!("fixtures/animated-slide.xml");

const REVEAL: &str = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition spd="slow" p14:dur="1600" advTm="3000"><p14:reveal thruBlk="1" dir="r"/><p:sndAc><p:endSnd/></p:sndAc></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow" advTm="3000"><p:fade/><p:sndAc><p:endSnd/></p:sndAc></p:transition></mc:Fallback></mc:AlternateContent>"#;

fn deck(slide: &str) -> Vec<u8> {
    let parts: Vec<(String, Vec<u8>)> = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#,
        ),
        (
            "ppt/presentation.xml",
            r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>"#,
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#,
        ),
        ("ppt/slides/slide1.xml", slide),
        (
            "ppt/slides/_rels/slide1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#,
        ),
    ]
    .into_iter()
    .map(|(path, body)| (path.to_owned(), body.as_bytes().to_vec()))
    .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The animated fixture with `transition` in place of its reveal and no timing.
fn with_transition(transition: &str) -> String {
    let start = ANIMATED.find("<p:timing>").unwrap();
    let end = ANIMATED.find("</p:timing>").unwrap() + "</p:timing>".len();
    let mut slide = ANIMATED.to_owned();
    slide.replace_range(start..end, "");
    slide.replace(REVEAL, transition)
}

fn slide_part(bytes: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    String::from_utf8(
        parts
            .into_iter()
            .find(|(path, _)| path == "ppt/slides/slide1.xml")
            .unwrap()
            .1,
    )
    .unwrap()
}

fn write(
    bytes: &[u8],
    transition: Option<TransitionWrite>,
    timing: Option<TimingWrite>,
) -> Vec<u8> {
    let package = parse_pptx(bytes).unwrap();
    let shapes = (0..package.slides[0].shapes.len())
        .map(|source_index| ShapeWrite::Keep { source_index })
        .collect();
    write_pptx_with_edits(
        &package,
        &DeckWrite {
            slides: vec![SlideWrite::Patch {
                part_path: "ppt/slides/slide1.xml".to_owned(),
                shapes,
                background: None,
                layout_part_path: None,
                hidden: None,
                transition,
                timing,
            }],
            ..DeckWrite::default()
        },
    )
    .unwrap()
}

fn transition_of(slide: &str) -> Option<SlideTransition> {
    parse_pptx(&deck(slide)).unwrap().slides[0]
        .transition
        .clone()
}

fn transition(kind: &str, direction: Option<&str>, duration_ms: u32) -> SlideTransition {
    SlideTransition {
        kind: kind.to_owned(),
        direction: direction.map(str::to_owned),
        through_black: false,
        duration_ms,
        advance_on_click: true,
        advance_after_ms: None,
    }
}

#[test]
fn transitions_read_their_kind_direction_duration_and_advance() {
    let reveal = transition_of(ANIMATED).unwrap();
    assert_eq!(
        reveal,
        SlideTransition {
            through_black: true,
            advance_after_ms: Some(3000),
            ..transition("reveal", Some("right"), 1600)
        }
    );
    assert_eq!(
        transition_of(&with_transition(
            r#"<p:transition spd="med"><p:push dir="u"/></p:transition>"#
        )),
        Some(transition("push", Some("up"), 750))
    );
    assert_eq!(
        transition_of(&with_transition(
            r#"<p:transition><p:split orient="vert" dir="in"/></p:transition>"#
        )),
        Some(transition("split", Some("verticalIn"), 500))
    );
    assert_eq!(
        transition_of(&with_transition(
            r#"<p:transition spd="fast" advClick="0"><p:cover dir="rd"/><p:sndAc><p:endSnd/></p:sndAc></p:transition>"#
        )),
        Some(SlideTransition {
            advance_on_click: false,
            ..transition("cover", Some("rightDown"), 500)
        })
    );
    assert_eq!(
        transition_of(&with_transition(
            r#"<p:transition spd="slow"><p:pull/></p:transition>"#
        )),
        Some(transition("uncover", Some("left"), 1000))
    );
    assert_eq!(
        transition_of(&with_transition(
            r#"<p:transition><p:fade thruBlk="1"/></p:transition>"#
        )),
        Some(SlideTransition {
            through_black: true,
            ..transition("fade", None, 500)
        })
    );
    assert_eq!(
        transition_of(&with_transition(
            r#"<p:transition spd="slow"><p:zoom dir="out"/></p:transition>"#
        )),
        Some(transition("zoom", Some("out"), 1000))
    );
    assert_eq!(
        transition_of(&with_transition(r#"<p:transition advTm="5000"/>"#)),
        Some(SlideTransition {
            advance_after_ms: Some(5000),
            ..transition("none", None, 0)
        })
    );
    assert_eq!(
        transition_of(&with_transition(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p15"><p:transition spd="slow" p14:dur="1250"><p15:prstTrans prst="curtains"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>"#
        )),
        Some(transition("curtains", None, 1250))
    );
    assert_eq!(
        transition_of(&with_transition(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159"><p:transition spd="slow" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" p14:dur="2000"><p159:morph option="byObject"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>"#
        )),
        Some(transition("fade", None, 1000)),
        "a choice that requires a namespace the reader does not know reads its fallback"
    );
    assert_eq!(transition_of(&with_transition("")), None);
}

fn effect(
    shape: u32,
    class: AnimationClass,
    name: Option<&str>,
    direction: Option<&str>,
    trigger: AnimationTrigger,
) -> AnimationEffect {
    AnimationEffect {
        node_ids: Vec::new(),
        shape_id: Some(shape),
        paragraphs: None,
        by_paragraph: false,
        class,
        effect: name.map(str::to_owned),
        direction: direction.map(str::to_owned),
        amount: None,
        trigger,
        delay_ms: 0,
        duration_ms: 0,
        group_id: None,
    }
}

fn expected_effects() -> Vec<AnimationEffect> {
    use AnimationClass::*;
    use AnimationTrigger::*;
    vec![
        AnimationEffect {
            node_ids: vec![5],
            duration_ms: 500,
            group_id: Some(0),
            ..effect(2, Entrance, Some("fade"), None, OnClick)
        },
        AnimationEffect {
            node_ids: vec![8],
            duration_ms: 750,
            ..effect(4, Entrance, Some("fly"), Some("left"), WithPrevious)
        },
        AnimationEffect {
            node_ids: vec![13, 17, 21],
            by_paragraph: true,
            delay_ms: 250,
            duration_ms: 500,
            group_id: Some(0),
            ..effect(3, Entrance, Some("wipe"), Some("bottom"), AfterPrevious)
        },
        AnimationEffect {
            node_ids: vec![26],
            amount: Some(180.0),
            duration_ms: 2000,
            ..effect(4, Emphasis, Some("spin"), Some("counterClockwise"), OnClick)
        },
        AnimationEffect {
            node_ids: vec![30],
            duration_ms: 2000,
            group_id: Some(1),
            ..effect(2, Path, None, None, OnClick)
        },
        AnimationEffect {
            node_ids: vec![33],
            duration_ms: 500,
            group_id: Some(2),
            ..effect(2, Exit, Some("fade"), None, AfterPrevious)
        },
    ]
}

#[test]
fn the_main_sequence_reads_as_effects_in_play_order() {
    let package = parse_pptx(&deck(ANIMATED)).unwrap();
    assert_eq!(package.slides[0].animations, expected_effects());
}

fn without_nodes(mut effects: Vec<AnimationEffect>) -> Vec<AnimationEffect> {
    for effect in &mut effects {
        effect.node_ids.clear();
    }
    effects
}

fn kept(effect: &AnimationEffect, path: usize) -> EffectWrite {
    EffectWrite {
        source_nodes: effect.node_ids.clone(),
        target: EffectTarget::Path(vec![path]),
        class: effect.class,
        effect: effect.effect.clone(),
        direction: effect.direction.clone(),
        amount: effect.amount,
        trigger: effect.trigger,
        delay_ms: effect.delay_ms,
        duration_ms: effect.duration_ms,
        paragraphs: Vec::new(),
        by_paragraph: effect.by_paragraph,
        group_id: effect.group_id,
        text: true,
    }
}

/// The attributes of every `<p:{name} .../>` tag in `xml`.
fn tags(xml: &str, name: &str) -> Vec<Vec<(String, String)>> {
    let open = format!("<p:{name} ");
    xml.split(open.as_str())
        .skip(1)
        .map(|piece| {
            let tag = &piece[..piece.find('>').unwrap()];
            tag.trim_end_matches('/')
                .split('"')
                .collect::<Vec<_>>()
                .chunks(2)
                .filter(|pair| pair.len() == 2)
                .map(|pair| {
                    (
                        pair[0].trim().trim_end_matches('=').to_owned(),
                        pair[1].to_owned(),
                    )
                })
                .collect()
        })
        .collect()
}

fn has_build(xml: &str, expected: &[(&str, &str)]) -> bool {
    tags(xml, "bldP").into_iter().any(|mut attributes| {
        attributes.sort();
        let mut wanted: Vec<(String, String)> = expected
            .iter()
            .map(|(key, value)| ((*key).to_owned(), (*value).to_owned()))
            .collect();
        wanted.sort();
        attributes == wanted
    })
}

fn path_of(shape: u32) -> usize {
    shape as usize - 2
}

fn time_node_ids(xml: &str) -> Vec<u32> {
    xml.split("<p:cTn ")
        .skip(1)
        .map(|piece| {
            let tag = &piece[..piece.find('>').unwrap()];
            let value = &tag[tag.find("id=\"").unwrap() + 4..];
            value[..value.find('"').unwrap()].parse().unwrap()
        })
        .collect()
}

#[test]
fn kept_effects_write_back_as_they_were_read() {
    let source = deck(ANIMATED);
    let package = parse_pptx(&source).unwrap();
    let writes = package.slides[0]
        .animations
        .iter()
        .map(|effect| kept(effect, path_of(effect.shape_id.unwrap())))
        .collect();
    let saved = write(
        &source,
        None,
        Some(TimingWrite {
            effects: writes,
            ..TimingWrite::default()
        }),
    );
    let reread = parse_pptx(&saved).unwrap();
    assert_eq!(
        without_nodes(reread.slides[0].animations.clone()),
        without_nodes(expected_effects())
    );
    let xml = slide_part(&saved);
    let ids = time_node_ids(&xml);
    assert_eq!(ids.len(), ids.iter().collect::<HashSet<_>>().len());
    assert!(xml.contains("nodeType=\"interactiveSeq\""));
    assert!(has_build(
        &xml,
        &[("spid", "3"), ("grpId", "0"), ("build", "p")]
    ));
    assert_eq!(tags(&xml, "bldP").len(), 5, "{xml}");
    assert!(xml.contains(r#"path="M 0 0 L 0.25 0 E""#));
    assert_eq!(reread.slides[0].transition, package.slides[0].transition);
}

#[test]
fn a_reference_to_a_kept_effect_from_another_sequence_follows_its_new_id() {
    let trigger =
        r#"<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cond>"#;
    let linked = ANIMATED.replacen(
        trigger,
        &format!(r#"{trigger}<p:cond evt="onEnd" delay="0"><p:tn val="5"/></p:cond>"#),
        1,
    );
    assert_ne!(linked, ANIMATED);
    let source = deck(&linked);
    let package = parse_pptx(&source).unwrap();
    let mut writes: Vec<EffectWrite> = package.slides[0]
        .animations
        .iter()
        .map(|effect| kept(effect, path_of(effect.shape_id.unwrap())))
        .collect();
    writes.rotate_left(1);
    let xml = slide_part(&write(
        &source,
        None,
        Some(TimingWrite {
            effects: writes,
            ..TimingWrite::default()
        }),
    ));
    let fade = tags(&xml, "cTn")
        .into_iter()
        .find(|attributes| {
            attributes.contains(&("presetID".to_owned(), "10".to_owned()))
                && attributes.contains(&("presetClass".to_owned(), "entr".to_owned()))
        })
        .and_then(|attributes| {
            attributes
                .into_iter()
                .find(|(key, _)| key == "id")
                .map(|(_, value)| value)
        })
        .unwrap();
    assert_ne!(fade, "5", "the rotated effect takes a new id");
    let references: Vec<String> = tags(&xml, "tn")
        .into_iter()
        .filter_map(|attributes| {
            attributes
                .into_iter()
                .find(|(key, _)| key == "val")
                .map(|(_, value)| value)
        })
        .filter(|value| value != "2")
        .collect();
    assert_eq!(references, vec![fade], "{xml}");
}

#[test]
fn reordered_removed_and_new_effects_rewrite_the_sequence() {
    use AnimationClass::*;
    use AnimationTrigger::*;
    let source = deck(ANIMATED);
    let package = parse_pptx(&source).unwrap();
    let effects = &package.slides[0].animations;
    let new_zoom = EffectWrite {
        source_nodes: Vec::new(),
        target: EffectTarget::Path(vec![path_of(3)]),
        class: Exit,
        effect: Some("zoom".to_owned()),
        direction: Some("object".to_owned()),
        amount: None,
        trigger: AfterPrevious,
        delay_ms: 100,
        duration_ms: 900,
        paragraphs: Vec::new(),
        by_paragraph: false,
        group_id: None,
        text: true,
    };
    let grow = EffectWrite {
        source_nodes: Vec::new(),
        target: EffectTarget::Path(vec![path_of(4)]),
        class: Emphasis,
        effect: Some("growShrink".to_owned()),
        direction: Some("horizontal".to_owned()),
        amount: Some(200.0),
        trigger: OnClick,
        delay_ms: 0,
        duration_ms: 1000,
        paragraphs: Vec::new(),
        by_paragraph: false,
        group_id: None,
        text: false,
    };
    let built = EffectWrite {
        source_nodes: Vec::new(),
        target: EffectTarget::Path(vec![path_of(3)]),
        class: Entrance,
        effect: Some("fly".to_owned()),
        direction: Some("top".to_owned()),
        amount: None,
        trigger: OnClick,
        delay_ms: 0,
        duration_ms: 400,
        paragraphs: vec![[0, 0], [1, 2]],
        by_paragraph: true,
        group_id: None,
        text: true,
    };
    let writes = vec![
        kept(&effects[3], path_of(4)),
        built,
        kept(&effects[0], path_of(2)),
        new_zoom,
        grow,
    ];
    let saved = write(
        &source,
        None,
        Some(TimingWrite {
            effects: writes,
            ..TimingWrite::default()
        }),
    );
    let reread = parse_pptx(&saved).unwrap();
    let read = without_nodes(reread.slides[0].animations.clone());
    assert_eq!(read.len(), 5, "{read:#?}");
    assert_eq!(read[0].effect.as_deref(), Some("spin"));
    assert_eq!(
        (
            read[1].effect.as_deref(),
            read[1].direction.as_deref(),
            read[1].by_paragraph
        ),
        (Some("fly"), Some("top"), true)
    );
    assert_eq!(read[1].duration_ms, 400);
    assert_eq!(read[2].effect.as_deref(), Some("fade"));
    assert_eq!(read[2].trigger, OnClick);
    assert_eq!(
        (
            read[3].class,
            read[3].effect.as_deref(),
            read[3].trigger,
            read[3].delay_ms,
            read[3].duration_ms
        ),
        (Exit, Some("zoom"), AfterPrevious, 100, 900)
    );
    assert_eq!(
        (
            read[4].effect.as_deref(),
            read[4].direction.as_deref(),
            read[4].amount
        ),
        (Some("growShrink"), Some("horizontal"), Some(200.0))
    );
    let xml = slide_part(&saved);
    let ids = time_node_ids(&xml);
    assert_eq!(ids.len(), ids.iter().collect::<HashSet<_>>().len());
    assert!(!xml.contains("animMotion"), "the motion path was removed");
    assert!(
        xml.contains("nodeType=\"interactiveSeq\""),
        "the trigger stays"
    );
    assert!(xml.contains("nodeType=\"tmRoot\""));
    assert!(
        xml.contains("<p:spTgt spid=\"3\"><p:txEl><p:pRg end=\"2\" st=\"1\"/></p:txEl></p:spTgt>")
    );
    assert!(
        has_build(&xml, &[("spid", "3"), ("grpId", "0"), ("build", "p")]),
        "{xml}"
    );
    assert!(
        has_build(&xml, &[("spid", "3"), ("grpId", "2"), ("animBg", "1")]),
        "{xml}"
    );
    assert!(
        has_build(&xml, &[("spid", "3"), ("grpId", "1")]),
        "the trigger's build stays: {xml}"
    );
    assert!(has_build(&xml, &[("spid", "2"), ("grpId", "0")]), "{xml}");
    assert_eq!(tags(&xml, "bldP").len(), 4, "{xml}");
    assert!(
        xml.starts_with("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<p:sld ")
    );
    let before = ANIMATED.find("<p:timing>").unwrap();
    assert_eq!(
        &xml[..before],
        &ANIMATED[..before],
        "what precedes the timing keeps its bytes"
    );
}

#[test]
fn an_effect_on_a_removed_shape_is_dropped_and_an_empty_sequence_removes_the_timing() {
    let source = deck(ANIMATED);
    let saved = write(
        &source,
        None,
        Some(TimingWrite {
            effects: Vec::new(),
            ..TimingWrite::default()
        }),
    );
    let xml = slide_part(&saved);
    assert!(
        xml.contains("<p:timing>"),
        "the trigger sequence keeps the timing"
    );
    assert!(!xml.contains("mainSeq"));
    assert!(parse_pptx(&saved).unwrap().slides[0].animations.is_empty());

    let plain = with_transition(REVEAL);
    let source = deck(&plain);
    let saved = write(
        &source,
        None,
        Some(TimingWrite {
            effects: Vec::new(),
            ..TimingWrite::default()
        }),
    );
    assert!(!slide_part(&saved).contains("timing"));
    let dangling = EffectWrite {
        target: EffectTarget::Path(vec![9]),
        ..kept(&expected_effects()[0], 0)
    };
    let saved = write(
        &source,
        None,
        Some(TimingWrite {
            effects: vec![EffectWrite {
                source_nodes: Vec::new(),
                ..dangling
            }],
            ..TimingWrite::default()
        }),
    );
    assert!(!slide_part(&saved).contains("timing"));
}

#[test]
fn a_new_timing_follows_the_transition() {
    let source = deck(&with_transition(REVEAL));
    let effect = EffectWrite {
        source_nodes: Vec::new(),
        target: EffectTarget::Path(vec![2]),
        class: AnimationClass::Entrance,
        effect: Some("appear".to_owned()),
        direction: None,
        amount: None,
        trigger: AnimationTrigger::WithPrevious,
        delay_ms: 0,
        duration_ms: 1,
        paragraphs: Vec::new(),
        by_paragraph: false,
        group_id: None,
        text: false,
    };
    let saved = write(
        &source,
        None,
        Some(TimingWrite {
            effects: vec![effect],
            ..TimingWrite::default()
        }),
    );
    let xml = slide_part(&saved);
    let transition = xml.find("</mc:AlternateContent>").unwrap();
    let timing = xml.find("<p:timing>").unwrap();
    assert!(transition < timing);
    assert!(
        xml.contains(r#"<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>"#)
            || xml.contains(r#"<p:cond delay="0" evt="onBegin"><p:tn val="2"/></p:cond>"#)
    );
    let read = parse_pptx(&saved).unwrap().slides[0].animations.clone();
    assert_eq!(read.len(), 1);
    assert_eq!(read[0].trigger, AnimationTrigger::WithPrevious);
    assert_eq!(read[0].shape_id, Some(4));
}

#[test]
fn retiming_a_transition_keeps_its_effect_and_sound() {
    let source = deck(&with_transition(REVEAL));
    let reveal = parse_pptx(&source).unwrap().slides[0]
        .transition
        .clone()
        .unwrap();
    let retimed = SlideTransition {
        duration_ms: 2000,
        advance_after_ms: None,
        advance_on_click: false,
        ..reveal.clone()
    };
    let saved = write(&source, Some(TransitionWrite::Set(retimed.clone())), None);
    let xml = slide_part(&saved);
    assert_eq!(
        parse_pptx(&saved).unwrap().slides[0].transition,
        Some(retimed)
    );
    assert_eq!(xml.matches("<p:sndAc><p:endSnd/></p:sndAc>").count(), 2);
    assert!(xml.contains(r#"p14:dur="2000""#));
    let fallback = &xml[xml.find("<mc:Fallback>").unwrap()..];
    assert!(!fallback[..fallback.find("</mc:Fallback>").unwrap()].contains("p14:dur"));
    assert!(!xml.contains("advTm"));
}

#[test]
fn a_new_kind_or_an_exact_duration_writes_the_transition_again() {
    let source = deck(&with_transition(
        r#"<p:transition spd="med"><p:push dir="u"/><p:sndAc><p:endSnd/></p:sndAc></p:transition>"#,
    ));
    let wipe = transition("wipe", Some("down"), 1000);
    let saved = write(&source, Some(TransitionWrite::Set(wipe.clone())), None);
    let xml = slide_part(&saved);
    assert!(xml.contains(r#"<p:transition spd="slow"><p:wipe dir="d"/><p:sndAc><p:endSnd/></p:sndAc></p:transition>"#), "{xml}");
    assert_eq!(parse_pptx(&saved).unwrap().slides[0].transition, Some(wipe));

    let odd = transition("push", Some("up"), 1234);
    let saved = write(&source, Some(TransitionWrite::Set(odd.clone())), None);
    let xml = slide_part(&saved);
    assert!(xml.contains("mc:AlternateContent"));
    assert_eq!(parse_pptx(&saved).unwrap().slides[0].transition, Some(odd));

    let reveal = SlideTransition {
        through_black: true,
        ..transition("reveal", Some("left"), 750)
    };
    let saved = write(&source, Some(TransitionWrite::Set(reveal.clone())), None);
    assert!(slide_part(&saved).contains("<p14:reveal thruBlk=\"1\"/>"));
    assert_eq!(
        parse_pptx(&saved).unwrap().slides[0].transition,
        Some(reveal)
    );

    let saved = write(&source, Some(TransitionWrite::Clear), None);
    assert!(!slide_part(&saved).contains("transition"));
    assert_eq!(parse_pptx(&saved).unwrap().slides[0].transition, None);

    let bare = deck(&with_transition(""));
    let split = transition("split", Some("verticalIn"), 500);
    let saved = write(&bare, Some(TransitionWrite::Set(split.clone())), None);
    let xml = slide_part(&saved);
    let common = xml.find("</p:clrMapOvr>").unwrap();
    assert!(xml.find("<p:transition").unwrap() > common);
    assert_eq!(
        parse_pptx(&saved).unwrap().slides[0].transition,
        Some(split)
    );
}

#[test]
fn an_unplayed_transition_keeps_its_effect_when_retimed() {
    let curtains = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p15"><p:transition spd="slow" p14:dur="1250"><p15:prstTrans prst="curtains"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>"#;
    let source = deck(&with_transition(curtains));
    let retimed = SlideTransition {
        advance_after_ms: Some(8000),
        ..transition("curtains", None, 2500)
    };
    let saved = write(&source, Some(TransitionWrite::Set(retimed.clone())), None);
    let xml = slide_part(&saved);
    assert!(xml.contains(r#"<p15:prstTrans prst="curtains"/>"#));
    assert_eq!(
        parse_pptx(&saved).unwrap().slides[0].transition,
        Some(retimed)
    );
}

#[test]
fn an_untouched_slide_keeps_its_bytes() {
    let source = deck(ANIMATED);
    let saved = write(&source, None, None);
    assert_eq!(slide_part(&saved), ANIMATED);
}
