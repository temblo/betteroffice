#[path = "common/arrange_deck.rs"]
mod arrange_deck;

use pptx_edit::{
    ArrangeMode, ArrangeRelative, DeckSession, EditCtx, LineDraft, LinePoint, ShapeKind, ShapeRect,
    ShapeSnapshot, ShapeStroke, ShapeTransformEntry, SlideSnapshot,
};
use pptx_parse::ShapeNode;

fn open(client: u64) -> (DeckSession, String) {
    let session = DeckSession::open(&arrange_deck::deck(), client).unwrap();
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    (session, slide)
}

fn slide(session: &DeckSession) -> SlideSnapshot {
    session.snapshot().unwrap().slides[0].clone()
}

fn named<'a>(shapes: &'a [ShapeSnapshot], name: &str) -> &'a ShapeSnapshot {
    shapes
        .iter()
        .find(|shape| shape.name == name)
        .unwrap_or_else(|| panic!("no shape named {name}"))
}

fn rect(shape: &ShapeSnapshot) -> ShapeRect {
    ShapeRect {
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
    }
}

fn reparsed(session: &DeckSession) -> Vec<ShapeNode> {
    let bytes = session.save().unwrap();
    pptx_parse::parse_pptx(&bytes).unwrap().slides[0]
        .shapes
        .clone()
}

fn node_named<'a>(nodes: &'a [ShapeNode], name: &str) -> &'a ShapeNode {
    nodes
        .iter()
        .find(|node| node_base(node).name == name)
        .unwrap_or_else(|| panic!("no source shape named {name}"))
}

fn node_base(node: &ShapeNode) -> &pptx_parse::ShapeBase {
    match node {
        ShapeNode::Shape(shape) => &shape.base,
        ShapeNode::Picture(shape) => &shape.base,
        ShapeNode::GraphicFrame(shape) => &shape.base,
        ShapeNode::Group(shape) => &shape.base,
    }
}

fn sync(left: &DeckSession, right: &DeckSession) {
    right
        .apply_update_v1(&left.encode_state_as_update_v1())
        .unwrap();
    left.apply_update_v1(&right.encode_state_as_update_v1())
        .unwrap();
    assert!(left.snapshot().unwrap() == right.snapshot().unwrap());
}

#[test]
fn rotation_and_flips_save_and_undo_as_one_change() {
    let (session, slide_id) = open(801);
    let before = session.snapshot().unwrap();
    let ids: Vec<String> = ["Red box", "Blue ellipse"]
        .iter()
        .map(|name| named(&slide(&session).shapes, name).id.clone())
        .collect();
    let receipt = session
        .set_shape_transforms(
            &EditCtx::local("test"),
            &slide_id,
            &[
                ShapeTransformEntry {
                    shape_id: ids[0].clone(),
                    rotation_deg: Some(-30.0),
                    flip_h: Some(true),
                    ..Default::default()
                },
                ShapeTransformEntry {
                    shape_id: ids[1].clone(),
                    flip_v: Some(true),
                    aspect_ratio_locked: Some(true),
                    ..Default::default()
                },
            ],
        )
        .unwrap();
    assert_eq!(receipt.changes.len(), 2);
    assert_eq!(receipt.changes[0].after.rotation_deg, 330.0);
    let shapes = slide(&session).shapes;
    assert!(named(&shapes, "Red box").flip_h);
    assert!(named(&shapes, "Blue ellipse").flip_v);

    let xml = arrange_deck::slide_xml(&session.save().unwrap());
    assert!(xml.contains(r#"rot="19800000""#) && xml.contains(r#"flipH="1""#));
    assert!(xml.contains(r#"flipV="1""#));
    assert!(xml.contains(r#"<a:spLocks noChangeAspect="1"/>"#));
    let nodes = reparsed(&session);
    let red = &node_base(node_named(&nodes, "Red box")).transform;
    assert_eq!(
        (red.rotation_deg, red.flip_h, red.flip_v),
        (330.0, true, false)
    );

    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
}

#[test]
fn geometry_entries_refuse_bad_values_without_changes() {
    let (session, slide_id) = open(802);
    let before = session.snapshot().unwrap();
    let id = named(&slide(&session).shapes, "Red box").id.clone();
    let context = EditCtx::local("test");
    let bad = [
        ShapeTransformEntry {
            shape_id: id.clone(),
            rotation_deg: Some(f64::NAN),
            ..Default::default()
        },
        ShapeTransformEntry {
            shape_id: id.clone(),
            rect: Some(ShapeRect {
                x: 0,
                y: 0,
                width: 0,
                height: 10,
            }),
            ..Default::default()
        },
        ShapeTransformEntry {
            shape_id: "missing".into(),
            rotation_deg: Some(10.0),
            ..Default::default()
        },
    ];
    for entry in bad {
        assert!(
            session
                .set_shape_transforms(&context, &slide_id, std::slice::from_ref(&entry))
                .is_err()
        );
    }
    assert_eq!(session.snapshot().unwrap(), before);
}

#[test]
fn shapes_align_to_the_selection_and_the_slide_and_distribute() {
    let (session, slide_id) = open(803);
    let context = EditCtx::local("test");
    let shapes = slide(&session).shapes;
    let red = named(&shapes, "Red box").id.clone();
    let blue = named(&shapes, "Blue ellipse").id.clone();
    let pair = named(&shapes, "Pair").id.clone();

    session
        .arrange_shapes(
            &context,
            &slide_id,
            &[red.clone(), blue.clone()],
            ArrangeMode::AlignTop,
            None,
        )
        .unwrap();
    let shapes = slide(&session).shapes;
    assert_eq!(named(&shapes, "Red box").y, 1_000_000);
    assert_eq!(named(&shapes, "Blue ellipse").y, 1_000_000);

    session
        .arrange_shapes(
            &context,
            &slide_id,
            std::slice::from_ref(&red),
            ArrangeMode::AlignRight,
            None,
        )
        .unwrap();
    assert_eq!(
        named(&slide(&session).shapes, "Red box").x,
        12_192_000 - 2_000_000
    );

    session
        .arrange_shapes(
            &context,
            &slide_id,
            &[red.clone(), blue.clone()],
            ArrangeMode::AlignCenter,
            Some(ArrangeRelative::Slide),
        )
        .unwrap();
    let shapes = slide(&session).shapes;
    assert_eq!(named(&shapes, "Red box").x, 6_096_000 - 1_000_000);
    assert_eq!(named(&shapes, "Blue ellipse").x, 6_096_000 - 750_000);

    assert!(
        session
            .arrange_shapes(
                &context,
                &slide_id,
                &[red.clone(), blue.clone()],
                ArrangeMode::DistributeHorizontally,
                None,
            )
            .is_err()
    );
    session
        .set_shape_transforms(
            &context,
            &slide_id,
            &[
                ShapeTransformEntry {
                    shape_id: red.clone(),
                    rect: Some(ShapeRect {
                        x: 0,
                        y: 0,
                        width: 1_000_000,
                        height: 1_000_000,
                    }),
                    ..Default::default()
                },
                ShapeTransformEntry {
                    shape_id: blue.clone(),
                    rect: Some(ShapeRect {
                        x: 1_200_000,
                        y: 0,
                        width: 1_000_000,
                        height: 1_000_000,
                    }),
                    ..Default::default()
                },
            ],
        )
        .unwrap();
    // The pair is turned 90 degrees, so its visual box is 1,000,000 wide and spans
    // 7,500,000..8,500,000 horizontally.
    session
        .arrange_shapes(
            &context,
            &slide_id,
            &[red.clone(), blue.clone(), pair.clone()],
            ArrangeMode::DistributeHorizontally,
            None,
        )
        .unwrap();
    let shapes = slide(&session).shapes;
    assert_eq!(named(&shapes, "Red box").x, 0);
    assert_eq!(named(&shapes, "Blue ellipse").x, 3_750_000);
    assert_eq!(named(&shapes, "Pair").x, 7_000_000);
}

#[test]
fn grouping_keeps_source_shapes_and_saves_a_group() {
    let (session, slide_id) = open(804);
    let context = EditCtx::local("test");
    let shapes = slide(&session).shapes;
    let red = named(&shapes, "Red box").id.clone();
    let blue = named(&shapes, "Blue ellipse").id.clone();
    let receipt = session
        .group_shapes(&context, &slide_id, &[blue.clone(), red.clone()])
        .unwrap();
    let shapes = slide(&session).shapes;
    assert_eq!(shapes.len(), 2, "the pair and the new group");
    let group = shapes
        .iter()
        .find(|shape| shape.id == receipt.shape_id)
        .unwrap();
    assert_eq!(group.kind, ShapeKind::Group);
    assert_eq!(
        receipt.index, 0,
        "the group takes the topmost member's place"
    );
    assert_eq!(
        rect(group),
        ShapeRect {
            x: 1_000_000,
            y: 1_000_000,
            width: 4_500_000,
            height: 2_000_000,
        }
    );
    assert_eq!(group.child_rect, Some(rect(group)));
    assert_eq!(group.children[0].id, red);
    assert_eq!(group.children[1].id, blue);

    let xml = arrange_deck::slide_xml(&session.save().unwrap());
    assert!(
        xml.contains(r#"<a:chOff x="1000000" y="1000000"/><a:chExt cx="4500000" cy="2000000"/>"#)
    );
    let nodes = reparsed(&session);
    assert_eq!(nodes.len(), 2);
    let ShapeNode::Group(saved) = &nodes[0] else {
        panic!("the first shape is the new group");
    };
    let names: Vec<_> = saved
        .children
        .iter()
        .map(|child| node_base(child).name.as_str())
        .collect();
    assert_eq!(names, ["Red box", "Blue ellipse"]);
    let ShapeNode::Shape(ellipse) = &saved.children[1] else {
        panic!("the ellipse is a shape");
    };
    assert_eq!(ellipse.geometry, "ellipse");
    assert!(xml.contains("<a:t>Hello</a:t>"));

    let mover = session
        .set_shape_transforms(
            &context,
            &slide_id,
            &[ShapeTransformEntry {
                shape_id: receipt.shape_id.clone(),
                rect: Some(ShapeRect {
                    x: 2_000_000,
                    y: 2_000_000,
                    width: 4_500_000,
                    height: 2_000_000,
                }),
                ..Default::default()
            }],
        )
        .unwrap();
    assert_eq!(mover.changes.len(), 1);
    let display = pptx_render_free_rect(&session, &red);
    assert_eq!(
        display,
        (1_000_000, 1_000_000),
        "children keep child-space coordinates"
    );
    let xml = arrange_deck::slide_xml(&session.save().unwrap());
    assert!(xml.contains(r#"<a:off x="2000000" y="2000000"/><a:ext cx="4500000" cy="2000000"/><a:chOff x="1000000" y="1000000"/>"#));
}

fn pptx_render_free_rect(session: &DeckSession, id: &str) -> (i64, i64) {
    fn find<'a>(shapes: &'a [ShapeSnapshot], id: &str) -> Option<&'a ShapeSnapshot> {
        shapes.iter().find_map(|shape| {
            (shape.id == id)
                .then_some(shape)
                .or_else(|| find(&shape.children, id))
        })
    }
    let shape = find(&slide(session).shapes, id).unwrap().clone();
    (shape.x, shape.y)
}

#[test]
fn ungrouping_a_turned_scaled_group_keeps_where_children_draw() {
    let (session, slide_id) = open(805);
    let context = EditCtx::local("test");
    let pair = named(&slide(&session).shapes, "Pair").id.clone();
    let lifted = session
        .ungroup_shapes(&context, &slide_id, std::slice::from_ref(&pair))
        .unwrap();
    assert_eq!(lifted.shape_ids.len(), 2);
    let shapes = slide(&session).shapes;
    let names: Vec<_> = shapes.iter().map(|shape| shape.name.as_str()).collect();
    assert_eq!(names, ["Red box", "Blue ellipse", "Left", "Right"]);
    let left = named(&shapes, "Left");
    assert_eq!(
        rect(left),
        ShapeRect {
            x: 7_500_000,
            y: 500_000,
            width: 1_000_000,
            height: 1_000_000,
        }
    );
    assert_eq!(left.rotation_deg, 90.0);
    let right = named(&shapes, "Right");
    assert_eq!((right.x, right.y), (7_500_000, 1_500_000));

    let nodes = reparsed(&session);
    assert_eq!(nodes.len(), 4);
    let saved = node_base(node_named(&nodes, "Left"));
    assert_eq!(
        (
            saved.transform.x,
            saved.transform.y,
            saved.transform.width,
            saved.transform.rotation_deg
        ),
        (7_500_000, 500_000, 1_000_000, 90.0)
    );
    let xml = arrange_deck::slide_xml(&session.save().unwrap());
    assert!(!xml.contains("<p:grpSp>"));
    assert!(xml.contains(r#"<a:srgbClr val="FF8000"/>"#));

    assert!(session.undo());
    assert_eq!(slide(&session).shapes.len(), 3);
}

#[test]
fn duplicates_copy_source_shapes_with_fresh_ids() {
    let (session, slide_id) = open(806);
    let context = EditCtx::local("test");
    let shapes = slide(&session).shapes;
    let blue = named(&shapes, "Blue ellipse").id.clone();
    let pair = named(&shapes, "Pair").id.clone();
    let copies = session
        .duplicate_shapes(
            &context,
            &slide_id,
            &[pair.clone(), blue.clone()],
            100_000,
            200_000,
        )
        .unwrap();
    assert_eq!(copies.shape_ids.len(), 2);
    let shapes = slide(&session).shapes;
    assert_eq!(shapes.len(), 5);
    let copy = shapes
        .iter()
        .find(|shape| shape.id == copies.shape_ids[0])
        .unwrap();
    assert_eq!(copy.name, "Blue ellipse");
    assert_eq!((copy.x, copy.y), (4_100_000, 1_700_000));
    assert_eq!(copy.text_stories[0].plain_text(), "Hello");
    assert_ne!(
        copy.text_stories[0].id,
        named(&shapes, "Blue ellipse").text_stories[0].id
    );
    let group_copy = shapes
        .iter()
        .find(|shape| shape.id == copies.shape_ids[1])
        .unwrap();
    assert_eq!(group_copy.children.len(), 2);
    assert_eq!(group_copy.rotation_deg, 90.0);

    let story = &copy.text_stories[0];
    session
        .insert_text(&context, &story.id, 5, " copy", &Default::default())
        .unwrap();
    let nodes = reparsed(&session);
    assert_eq!(nodes.len(), 5);
    let ids: std::collections::HashSet<u32> = nodes.iter().map(|node| node_base(node).id).collect();
    assert_eq!(ids.len(), 5, "every copy gets its own shape id");
    let ShapeNode::Shape(saved) = &nodes[3] else {
        panic!("the ellipse copy is a shape");
    };
    assert_eq!(saved.base.transform.x, 4_100_000);
    let xml = arrange_deck::slide_xml(&session.save().unwrap());
    assert!(xml.contains("<a:t> copy</a:t>"));
    assert!(xml.contains("<a:t>Hello</a:t>"));
    let ShapeNode::Group(saved_pair) = &nodes[4] else {
        panic!("the group copy is a group");
    };
    assert_eq!(saved_pair.children.len(), 2);
    assert_eq!(saved_pair.base.transform.child_width, Some(4_000_000));
}

#[test]
fn removing_several_shapes_is_one_change() {
    let (session, slide_id) = open(807);
    let context = EditCtx::local("test");
    let before = session.snapshot().unwrap();
    let shapes = slide(&session).shapes;
    let left = named(&named(&shapes, "Pair").children, "Left").id.clone();
    let red = named(&shapes, "Red box").id.clone();
    session
        .remove_shapes(&context, &slide_id, &[red, left])
        .unwrap();
    let shapes = slide(&session).shapes;
    assert_eq!(shapes.len(), 2);
    assert_eq!(named(&shapes, "Pair").children.len(), 1);
    let nodes = reparsed(&session);
    let ShapeNode::Group(pair) = node_named(&nodes, "Pair") else {
        panic!("the pair stays a group");
    };
    assert_eq!(pair.children.len(), 1);
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
}

#[test]
fn lines_save_as_connectors_with_arrow_heads() {
    let (session, slide_id) = open(808);
    let context = EditCtx::local("test");
    let receipt = session
        .add_line(
            &context,
            &slide_id,
            &LineDraft {
                name: "Arrow".into(),
                start: LinePoint {
                    x: 3_000_000,
                    y: 5_000_000,
                },
                end: LinePoint {
                    x: 1_000_000,
                    y: 5_000_000,
                },
                stroke: ShapeStroke {
                    color: Some("#336699".into()),
                    width_pt: Some(2.0),
                    dash: Some("dash".into()),
                    tail_end: Some("triangle".into()),
                    ..Default::default()
                },
            },
        )
        .unwrap();
    let line = named(&slide(&session).shapes, "Arrow").clone();
    assert_eq!(line.id, receipt.shape_id);
    assert_eq!((line.width, line.height, line.flip_h), (2_000_000, 0, true));
    session
        .set_shape_stroke(
            &context,
            &slide_id,
            &line.id,
            &ShapeStroke {
                head_end: Some("oval".into()),
                ..Default::default()
            },
        )
        .unwrap();
    let xml = arrange_deck::slide_xml(&session.save().unwrap());
    assert!(xml.contains("<p:cxnSp>"));
    assert!(xml.contains(r#"<a:prstGeom prst="line">"#));
    assert!(xml.contains(r#"<a:prstDash val="dash"/>"#));
    assert!(xml.contains(r#"<a:headEnd type="oval"/><a:tailEnd type="triangle"/>"#));
    let nodes = reparsed(&session);
    let ShapeNode::Shape(saved) = node_named(&nodes, "Arrow") else {
        panic!("the line reads back as a shape");
    };
    let outline = saved.outline.as_ref().unwrap();
    assert_eq!(outline.style.as_deref(), Some("dash"));
    assert_eq!(outline.tail_end.as_ref().unwrap().end_type, "triangle");
    assert!(saved.base.transform.flip_h);

    assert!(
        session
            .set_shape_transforms(
                &context,
                &slide_id,
                &[ShapeTransformEntry {
                    shape_id: line.id.clone(),
                    rect: Some(ShapeRect {
                        x: 0,
                        y: 0,
                        width: 0,
                        height: 900_000,
                    }),
                    ..Default::default()
                }],
            )
            .is_ok(),
        "a line may be vertical"
    );
}

#[test]
fn arrangement_merges_between_replicas() {
    let (left, slide_id) = open(809);
    let right = DeckSession::open(&arrange_deck::deck(), 810).unwrap();
    let context = EditCtx::local("test");
    let shapes = slide(&left).shapes;
    let red = named(&shapes, "Red box").id.clone();
    let blue = named(&shapes, "Blue ellipse").id.clone();
    let pair = named(&shapes, "Pair").id.clone();
    let group = left
        .group_shapes(&context, &slide_id, &[red.clone(), blue.clone()])
        .unwrap();
    right
        .set_shape_transforms(
            &context,
            &slide_id,
            &[ShapeTransformEntry {
                shape_id: pair.clone(),
                rotation_deg: Some(45.0),
                ..Default::default()
            }],
        )
        .unwrap();
    sync(&left, &right);
    let shapes = slide(&left).shapes;
    assert_eq!(named(&shapes, "Pair").rotation_deg, 45.0);
    assert!(shapes.iter().any(|shape| shape.id == group.shape_id));
    left.duplicate_shapes(
        &context,
        &slide_id,
        std::slice::from_ref(&group.shape_id),
        50_000,
        50_000,
    )
    .unwrap();
    left.ungroup_shapes(&context, &slide_id, std::slice::from_ref(&group.shape_id))
        .unwrap();
    sync(&left, &right);
    assert_eq!(slide(&right).shapes.len(), 4);
    assert_eq!(left.save().unwrap().len(), right.save().unwrap().len());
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
fn batch_steps_arrange_group_and_draw_as_one_change() {
    let (session, slide_id) = open(811);
    let before = session.snapshot().unwrap();
    let shapes = slide(&session).shapes;
    let red = named(&shapes, "Red box").id.clone();
    let blue = named(&shapes, "Blue ellipse").id.clone();
    let pair = named(&shapes, "Pair").id.clone();
    let outcome = batch(
        &session,
        serde_json::json!([
            {"op": "setShapeTransform", "target": {"slideId": slide_id, "shapeId": pair}, "rotationDeg": 180, "flipV": true},
            {"op": "groupShapes", "target": {"slideId": slide_id}, "shapeIds": [red, blue]},
            {"op": "addLine", "target": {"slideId": slide_id}, "line": {"name": "Rule", "start": {"x": 0, "y": 6000000}, "end": {"x": 12192000, "y": 6000000}, "stroke": {"color": "#222222", "dash": "sysDot"}}},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let receipts = outcome["receipts"].as_array().unwrap();
    let group = receipts[1]["shapeIds"][0].as_str().unwrap();
    let line = receipts[2]["shapeIds"][0].as_str().unwrap();
    let shapes = slide(&session).shapes;
    assert_eq!(named(&shapes, "Pair").rotation_deg, 180.0);
    assert!(named(&shapes, "Pair").flip_v);
    assert_eq!(
        shapes
            .iter()
            .find(|shape| shape.id == group)
            .unwrap()
            .children
            .len(),
        2
    );
    assert_eq!(shapes.last().unwrap().id, line);
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before, "one undo step");

    let outcome = batch(
        &session,
        serde_json::json!([
            {"op": "arrangeShapes", "target": {"slideId": slide_id}, "shapeIds": [red, blue], "mode": "alignBottom"},
            {"op": "duplicateShapes", "target": {"slideId": slide_id}, "shapeIds": [pair], "dx": 0, "dy": 500000},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let copy = outcome["receipts"][1]["shapeIds"][0].as_str().unwrap();
    let shapes = slide(&session).shapes;
    assert_eq!(named(&shapes, "Red box").y + 1_000_000, 3_000_000);
    assert_eq!(
        shapes.iter().find(|shape| shape.id == copy).unwrap().y,
        1_500_000
    );

    let outcome = batch(
        &session,
        serde_json::json!([
            {"op": "ungroupShapes", "target": {"slideId": slide_id}, "shapeIds": [pair]},
            {"op": "removeShapes", "target": {"slideId": slide_id}, "shapeIds": [copy]},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert_eq!(
        outcome["receipts"][0]["shapeIds"].as_array().unwrap().len(),
        2
    );
    assert_eq!(slide(&session).shapes.len(), 4);
}

#[test]
fn batch_refuses_steps_on_shapes_a_structural_step_touches() {
    let (session, slide_id) = open(812);
    let before = session.snapshot().unwrap();
    let shapes = slide(&session).shapes;
    let red = named(&shapes, "Red box").id.clone();
    let blue = named(&shapes, "Blue ellipse").id.clone();
    let pair = named(&shapes, "Pair").id.clone();
    let left = named(&named(&shapes, "Pair").children, "Left").id.clone();
    for steps in [
        serde_json::json!([
            {"op": "groupShapes", "target": {"slideId": slide_id}, "shapeIds": [red, blue]},
            {"op": "setShapeFill", "target": {"slideId": slide_id, "shapeId": red}, "color": "#00FF00"},
        ]),
        serde_json::json!([
            {"op": "setShapeTransform", "target": {"slideId": slide_id, "shapeId": left}, "rotationDeg": 10},
            {"op": "ungroupShapes", "target": {"slideId": slide_id}, "shapeIds": [pair]},
        ]),
    ] {
        let outcome = batch(&session, steps);
        assert_eq!(outcome["ok"], false);
        assert_eq!(outcome["failure"]["code"], "overlapping-steps", "{outcome}");
    }
    for steps in [
        serde_json::json!([{"op": "groupShapes", "target": {"slideId": slide_id}, "shapeIds": [red]}]),
        serde_json::json!([{"op": "groupShapes", "target": {"slideId": slide_id}, "shapeIds": [red, left]}]),
        serde_json::json!([{"op": "ungroupShapes", "target": {"slideId": slide_id}, "shapeIds": [red]}]),
        serde_json::json!([{"op": "arrangeShapes", "target": {"slideId": slide_id}, "shapeIds": [red, blue], "mode": "distributeVertically"}]),
        serde_json::json!([{"op": "setShapeTransform", "target": {"slideId": slide_id, "shapeId": red}, "rotationDeg": "a"}]),
    ] {
        let request = serde_json::from_value::<pptx_edit::EditRequest>(serde_json::json!({
            "expectVersion": session.version(), "steps": steps,
        }));
        if let Ok(request) = request {
            assert!(session.apply_edits(&request).unwrap().is_err(), "{steps}");
        }
    }
    assert_eq!(session.snapshot().unwrap(), before);
}
