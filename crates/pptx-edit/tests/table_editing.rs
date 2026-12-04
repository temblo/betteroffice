#[path = "common/table_deck.rs"]
mod table_deck;

use pptx_edit::{
    DeckSession, DeckSnapshot, EditCtx, EditRequest, ShapeRect, ShapeSnapshot, TableAxis,
    TableBorderDraft, TableBorderEdges, TableCellRange, TableDraft, TableStyleOptions,
    outcome_json,
};
use serde_json::{Value, json};
use table_deck::{deck, slide_xml, table, table_of, target, texts};

fn shape(snapshot: &DeckSnapshot, id: &str) -> ShapeSnapshot {
    snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .find(|shape| shape.id == id)
        .unwrap()
        .clone()
}

fn range(first_row: u32, first_column: u32, last_row: u32, last_column: u32) -> TableCellRange {
    TableCellRange {
        first_row,
        first_column,
        last_row,
        last_column,
    }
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

fn color(outline: &Option<ooxml_drawingml::ShapeOutline>) -> Option<String> {
    outline
        .as_ref()
        .and_then(|outline| outline.color.as_ref())
        .and_then(|color| color.rgb.clone())
}

#[test]
fn a_new_table_is_centered_with_its_text_and_saves_as_a_table() {
    let session = DeckSession::open(&deck(), 9_301).unwrap();
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    let context = EditCtx::local("test");
    let receipt = session
        .add_table(
            &context,
            &slide,
            &TableDraft {
                name: Some("Budget".into()),
                rect: None,
                rows: 3,
                columns: 4,
                cells: vec![vec!["Item".into(), "Q1".into()], vec!["Rent".into()]],
            },
        )
        .unwrap();
    let snapshot = session.snapshot().unwrap();
    let added = shape(&snapshot, &receipt.shape_id);
    let width = snapshot_width(&session) * 2 / 3;
    assert_eq!(
        (added.width, added.x),
        (width, (snapshot_width(&session) - width) / 2)
    );
    let grid = table_of(&added);
    assert_eq!((grid.rows.len(), grid.grid.len()), (3, 4));
    assert_eq!(grid.grid.iter().sum::<i64>(), added.width);
    assert!(grid.properties.first_row && grid.properties.band_row);
    assert_eq!(added.text_stories[0].plain_text(), "Item");
    assert_eq!(added.text_stories[4].plain_text(), "Rent");

    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(
        xml.contains(r#"name="Budget""#) && xml.contains("<a:tableStyleId>"),
        "{xml}"
    );
    let reopened = DeckSession::open(&saved, 9_302).unwrap();
    let read = reopened.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| shape.name == "Budget")
        .unwrap()
        .clone();
    let table = table_of(&read);
    assert_eq!((table.rows.len(), table.grid.len()), (3, 4));
    assert_eq!(table.grid, grid.grid);
    assert!(table.properties.first_row && table.properties.band_row);
    assert_eq!(read.text_stories[1].plain_text(), "Q1");
    assert_eq!(read.text_stories[11].plain_text(), "");
    assert_eq!(
        (read.x, read.y, read.width),
        (added.x, added.y, added.width)
    );

    assert!(session.undo());
    assert!(
        session.snapshot().unwrap().slides[0]
            .shapes
            .iter()
            .all(|shape| shape.id != receipt.shape_id)
    );
    for draft in [
        TableDraft {
            name: None,
            rect: None,
            rows: 0,
            columns: 2,
            cells: Vec::new(),
        },
        TableDraft {
            name: None,
            rect: None,
            rows: 2,
            columns: 2,
            cells: vec![vec!["a".into(), "b".into(), "c".into()]],
        },
        TableDraft {
            name: None,
            rect: Some(ShapeRect {
                x: 0,
                y: 0,
                width: 1,
                height: 100,
            }),
            rows: 2,
            columns: 2,
            cells: Vec::new(),
        },
    ] {
        assert!(session.add_table(&context, &slide, &draft).is_err());
    }
}

fn snapshot_width(session: &DeckSession) -> i64 {
    session.package().presentation.width_emu
}

#[test]
fn cell_fills_and_borders_draw_and_save() {
    let session = DeckSession::open(&deck(), 9_303).unwrap();
    let (slide, shape_id) = target(&session);
    let context = EditCtx::local("test");
    session
        .set_table_cell_fill(
            &context,
            &slide,
            &shape_id,
            range(0, 0, 1, 1),
            Some("#FFCC00"),
        )
        .unwrap();
    session
        .set_table_cell_borders(
            &context,
            &slide,
            &shape_id,
            range(0, 0, 1, 1),
            &TableBorderDraft {
                edges: TableBorderEdges::Outside,
                color: Some("#C00000".into()),
                width_pt: Some(3.0),
            },
        )
        .unwrap();
    session
        .set_table_cell_borders(
            &context,
            &slide,
            &shape_id,
            range(0, 0, 1, 1),
            &TableBorderDraft {
                edges: TableBorderEdges::Inside,
                color: Some("#0000FF".into()),
                width_pt: None,
            },
        )
        .unwrap();
    let grid = table(&session);
    let fill = |row: usize, column: usize| {
        grid.rows[row].cells[column]
            .fill
            .as_ref()
            .and_then(|fill| fill.color.as_ref())
            .and_then(|color| color.rgb.clone())
    };
    assert_eq!(fill(0, 0).as_deref(), Some("FFCC00"));
    assert_eq!(fill(1, 1).as_deref(), Some("FFCC00"));
    assert_eq!(fill(2, 2), None);
    let borders = |row: usize, column: usize| grid.rows[row].cells[column].borders.clone();
    assert_eq!(color(&borders(0, 0).left).as_deref(), Some("C00000"));
    assert_eq!(color(&borders(0, 0).top).as_deref(), Some("C00000"));
    assert_eq!(color(&borders(0, 0).right).as_deref(), Some("0000FF"));
    assert_eq!(color(&borders(0, 1).left).as_deref(), Some("0000FF"));
    assert_eq!(color(&borders(1, 1).bottom).as_deref(), Some("C00000"));
    assert_eq!(
        color(&borders(2, 1).top).as_deref(),
        Some("C00000"),
        "the neighbour across an outside edge draws it too"
    );
    assert_eq!(borders(0, 0).left.unwrap().width, Some(3.0 * 12_700.0));

    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(
        xml.contains("FFCC00") && xml.contains("<a:lnL") && xml.contains("C00000"),
        "{xml}"
    );
    let reopened = DeckSession::open(&saved, 9_304).unwrap();
    let read = table(&reopened);
    for row in 0..3 {
        for column in 0..3 {
            assert_eq!(
                read.rows[row].cells[column].fill,
                grid.rows[row].cells[column].fill
            );
            assert_eq!(
                read.rows[row].cells[column].borders, grid.rows[row].cells[column].borders,
                "{row}, {column}"
            );
        }
    }

    session
        .set_table_cell_borders(
            &context,
            &slide,
            &shape_id,
            range(0, 0, 0, 0),
            &TableBorderDraft {
                edges: TableBorderEdges::None,
                color: None,
                width_pt: None,
            },
        )
        .unwrap();
    session
        .set_table_cell_fill(&context, &slide, &shape_id, range(0, 0, 0, 0), None)
        .unwrap();
    let cleared = table(&session);
    let cell = &cleared.rows[0].cells[0];
    assert_eq!(
        cell.fill.as_ref().map(|fill| fill.fill_type.as_str()),
        Some("none")
    );
    assert_eq!(cell.borders.left, Some(Default::default()));
    let xml = slide_xml(&session.save().unwrap());
    assert!(xml.contains("<a:lnL><a:noFill/></a:lnL>"), "{xml}");
    assert!(
        session
            .set_table_cell_fill(
                &context,
                &slide,
                &shape_id,
                range(0, 0, 3, 0),
                Some("#FFFFFF")
            )
            .is_err()
    );
}

#[test]
fn merging_moves_text_into_the_first_cell_and_splitting_undoes_the_spans() {
    let session = DeckSession::open(&deck(), 9_305).unwrap();
    let (slide, shape_id) = target(&session);
    let context = EditCtx::local("test");
    session
        .merge_table_cells(&context, &slide, &shape_id, range(0, 0, 1, 1))
        .unwrap();
    let merged = table(&session);
    let first = &merged.rows[0].cells[0];
    assert_eq!(
        (first.row_span, first.grid_span, first.merged),
        (2, 2, false)
    );
    assert!(merged.rows[0].cells[1].merged && merged.rows[1].cells[0].merged);
    assert!(merged.rows[1].cells[1].merged && !merged.rows[0].cells[2].merged);
    let cells = texts(&session);
    assert_eq!(cells[0][0], "R0C0\nR0C1\nR1C0\nR1C1");
    assert_eq!((cells[0][1].as_str(), cells[1][1].as_str()), ("", ""));

    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(
        xml.contains(r#"gridSpan="2""#) && xml.contains(r#"rowSpan="2""#),
        "{xml}"
    );
    assert!(
        xml.contains(r#"hMerge="1""#) && xml.contains(r#"vMerge="1""#),
        "{xml}"
    );
    let reopened = DeckSession::open(&saved, 9_306).unwrap();
    let read = table(&reopened);
    assert_eq!(
        (
            read.rows[0].cells[0].row_span,
            read.rows[0].cells[0].grid_span
        ),
        (2, 2)
    );
    assert!(read.rows[1].cells[1].merged);
    assert_eq!(texts(&reopened)[0][0], "R0C0\nR0C1\nR1C0\nR1C1");

    reopened
        .merge_table_cells(&context, &slide, &shape_id, range(1, 1, 2, 2))
        .unwrap();
    let grown = table(&reopened);
    assert_eq!(
        (
            grown.rows[0].cells[0].row_span,
            grown.rows[0].cells[0].grid_span
        ),
        (3, 3),
        "a range touching a merge grows to hold it"
    );
    reopened
        .split_table_cell(&context, &slide, &shape_id, 2, 2)
        .unwrap();
    let split = table(&reopened);
    assert!(
        split
            .rows
            .iter()
            .flat_map(|row| &row.cells)
            .all(|cell| !cell.merged && cell.row_span == 1 && cell.grid_span == 1)
    );
    let xml = slide_xml(&reopened.save().unwrap());
    assert!(
        !xml.contains("gridSpan") && !xml.contains("hMerge"),
        "{xml}"
    );
    assert!(
        reopened
            .split_table_cell(&context, &slide, &shape_id, 0, 0)
            .is_err()
    );
    assert!(
        reopened
            .merge_table_cells(&context, &slide, &shape_id, range(1, 1, 1, 1))
            .is_err()
    );
}

#[test]
fn distribute_evens_rows_and_columns_and_style_options_toggle_flags() {
    let session = DeckSession::open(&deck(), 9_307).unwrap();
    let (slide, shape_id) = target(&session);
    let context = EditCtx::local("test");
    session
        .distribute_table(&context, &slide, &shape_id, TableAxis::Columns, None)
        .unwrap();
    assert_eq!(table(&session).grid, vec![2_000_000; 3]);
    session
        .distribute_table(
            &context,
            &slide,
            &shape_id,
            TableAxis::Columns,
            Some(range(0, 1, 0, 2)),
        )
        .unwrap();
    assert_eq!(table(&session).grid, vec![2_000_000; 3]);
    assert!(
        session
            .distribute_table(
                &context,
                &slide,
                &shape_id,
                TableAxis::Rows,
                Some(range(1, 0, 1, 2)),
            )
            .is_err()
    );
    session
        .set_table_style_options(
            &context,
            &slide,
            &shape_id,
            &TableStyleOptions {
                first_row: Some(true),
                band_row: Some(true),
                ..Default::default()
            },
        )
        .unwrap();
    let properties = table(&session).properties;
    assert!(properties.first_row && properties.band_row && !properties.first_col);
    let saved = session.save().unwrap();
    let xml = slide_xml(&saved);
    assert!(
        xml.contains(r#"bandRow="1""#) && xml.contains(r#"firstRow="1""#),
        "{xml}"
    );
    assert!(xml.contains(r#"<a:gridCol w="2000000"/>"#), "{xml}");
    let reopened = DeckSession::open(&saved, 9_308).unwrap();
    assert!(table(&reopened).properties.band_row);
    assert_eq!(
        shape(&reopened.snapshot().unwrap(), &shape_id).width,
        6_000_000
    );
    assert!(
        session
            .set_table_style_options(&context, &slide, &shape_id, &Default::default())
            .is_err()
    );
}

#[test]
fn table_steps_apply_as_one_batch_with_an_undo_each() {
    let session = DeckSession::open(&deck(), 9_309).unwrap();
    let (slide, shape_id) = target(&session);
    let before = session.snapshot().unwrap();
    let outcome = batch(
        &session,
        json!([
            {"op": "addTable", "target": {"slideId": slide}, "table": {"name": "Agenda", "rows": 2, "columns": 2, "cells": [["When", "What"]]}},
            {"op": "insertTableRow", "target": {"slideId": slide, "shapeId": shape_id}, "index": 2, "position": "after", "cells": ["Total"]},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let added = outcome["receipts"][0]["shapeIds"][0]
        .as_str()
        .unwrap()
        .to_owned();
    let snapshot = session.snapshot().unwrap();
    assert_eq!(shape(&snapshot, &added).name, "Agenda");
    assert_eq!(texts(&session)[3][0], "Total");
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before, "one undo step");

    let outcome = batch(
        &session,
        json!([
            {"op": "mergeTableCells", "target": {"slideId": slide, "shapeId": shape_id}, "range": {"firstRow": 0, "firstColumn": 0, "lastRow": 0, "lastColumn": 1}},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let story = table_deck::cell_story(&session, 2, 2);
    let outcome = batch(
        &session,
        json!([
            {"op": "setTableCellBorders", "target": {"slideId": slide, "shapeId": shape_id}, "range": {"firstRow": 0, "firstColumn": 0, "lastRow": 2, "lastColumn": 2}, "border": {"edges": "all", "color": "#333333", "widthPt": 1.5}},
            {"op": "distributeTable", "target": {"slideId": slide, "shapeId": shape_id}, "axis": "columns"},
            {"op": "setTableStyleOptions", "target": {"slideId": slide, "shapeId": shape_id}, "options": {"bandRow": true}},
            {"op": "replaceText", "target": {"kind": "range", "slideId": slide, "shapeId": shape_id, "storyId": story, "start": 0, "end": 4}, "text": "Sum"},
        ]),
    );
    assert_eq!(
        outcome["ok"], true,
        "cell formats and text combine: {outcome}"
    );
    assert_eq!(table(&session).grid, vec![2_000_000; 3]);
    assert_eq!(texts(&session)[2][2], "Sum");
    let outcome = batch(
        &session,
        json!([
            {"op": "setTableCellFill", "target": {"slideId": slide, "shapeId": shape_id}, "range": {"firstRow": 0, "firstColumn": 0, "lastRow": 0, "lastColumn": 0}, "color": "#FFFFFF"},
            {"op": "deleteTableRow", "target": {"slideId": slide, "shapeId": shape_id}, "index": 2},
        ]),
    );
    assert_eq!(
        outcome["ok"], false,
        "a structure step takes the whole table: {outcome}"
    );
    assert_eq!(outcome["failure"]["code"], "overlapping-steps");
    let outcome = batch(
        &session,
        json!([
            {"op": "splitTableCell", "target": {"slideId": slide, "shapeId": shape_id}, "row": 0, "column": 1},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    let outcome = batch(
        &session,
        json!([
            {"op": "deleteTableColumn", "target": {"slideId": slide, "shapeId": shape_id}, "index": 1},
        ]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert_eq!(table(&session).grid.len(), 2);
    for steps in [
        json!([{"op": "setTableCellFill", "target": {"slideId": slide, "shapeId": shape_id}, "range": {"firstRow": 0, "firstColumn": 0, "lastRow": 9, "lastColumn": 0}, "color": "#FFFFFF"}]),
        json!([{"op": "addTable", "target": {"slideId": slide}, "table": {"rows": 0, "columns": 2}}]),
        json!([{"op": "mergeTableCells", "target": {"slideId": slide, "shapeId": slide}, "range": {"firstRow": 0, "firstColumn": 0, "lastRow": 0, "lastColumn": 1}}]),
    ] {
        let outcome = batch(&session, steps.clone());
        assert_eq!(outcome["ok"], false, "{steps}");
    }
}

/// The opening `a:tc` tag of every cell, row by row.
fn cell_tags(xml: &str) -> Vec<Vec<String>> {
    xml.split("<a:tr ")
        .skip(1)
        .map(|row| {
            row.split("<a:tc")
                .skip(1)
                .filter(|cell| cell.starts_with('>') || cell.starts_with(' '))
                .map(|cell| format!("<a:tc{}", &cell[..=cell.find('>').unwrap()]))
                .collect()
        })
        .collect()
}

/// The test deck with its second row's first two cells merged by the file.
fn merged_row_deck() -> Vec<u8> {
    let bytes = deck();
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let (_, slide) = parts
        .iter_mut()
        .find(|(name, _)| name == table_deck::SLIDE)
        .unwrap();
    let mut xml = String::from_utf8(slide.clone()).unwrap();
    for (cell, tag) in [
        ("R1C0", r#"<a:tc gridSpan="2">"#),
        ("R1C1", r#"<a:tc hMerge="1">"#),
    ] {
        let at = xml.find(&format!("<a:t>{cell}</a:t>")).unwrap();
        let open = xml[..at].rfind("<a:tc>").unwrap();
        xml.replace_range(open..open + "<a:tc>".len(), tag);
    }
    *slide = xml.into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn merging_over_a_merge_from_the_file_saves_both_flags_on_every_covered_cell() {
    let session = DeckSession::open(&merged_row_deck(), 9_390).unwrap();
    let (slide, shape_id) = target(&session);
    session
        .merge_table_cells(
            &EditCtx::local("test"),
            &slide,
            &shape_id,
            range(0, 0, 1, 1),
        )
        .unwrap();
    let saved = session.save().unwrap();
    let tags = cell_tags(&slide_xml(&saved));
    assert!(
        tags[0][0].contains(r#"gridSpan="2""#) && tags[0][0].contains(r#"rowSpan="2""#),
        "{tags:?}"
    );
    assert!(tags[0][1].contains(r#"hMerge="1""#), "{tags:?}");
    assert!(tags[1][0].contains(r#"vMerge="1""#), "{tags:?}");
    assert!(!tags[1][0].contains("gridSpan"), "{tags:?}");
    assert!(
        tags[1][1].contains(r#"hMerge="1""#) && tags[1][1].contains(r#"vMerge="1""#),
        "{tags:?}"
    );
    let read = table(&DeckSession::open(&saved, 9_391).unwrap());
    let first = &read.rows[0].cells[0];
    assert_eq!((first.row_span, first.grid_span), (2, 2));
    assert!(read.rows[1].cells[1].merged && !read.rows[1].cells[2].merged);
}

#[test]
fn each_table_command_is_one_undo_step() {
    let session = DeckSession::open(&deck(), 9_392).unwrap();
    let (slide, shape_id) = target(&session);
    let context = EditCtx::local("test");
    session
        .merge_table_cells(&context, &slide, &shape_id, range(0, 0, 0, 1))
        .unwrap();
    let commands: Vec<Box<dyn Fn()>> = vec![
        Box::new(|| {
            session
                .set_table_cell_fill(
                    &context,
                    &slide,
                    &shape_id,
                    range(1, 1, 1, 1),
                    Some("#FF0000"),
                )
                .unwrap();
        }),
        Box::new(|| {
            session
                .set_table_cell_borders(
                    &context,
                    &slide,
                    &shape_id,
                    range(1, 1, 2, 2),
                    &TableBorderDraft {
                        edges: TableBorderEdges::All,
                        color: Some("#00FF00".into()),
                        width_pt: Some(2.0),
                    },
                )
                .unwrap();
        }),
        Box::new(|| {
            session
                .distribute_table(&context, &slide, &shape_id, TableAxis::Columns, None)
                .unwrap();
        }),
        Box::new(|| {
            session
                .set_table_style_options(
                    &context,
                    &slide,
                    &shape_id,
                    &TableStyleOptions {
                        band_col: Some(true),
                        ..Default::default()
                    },
                )
                .unwrap();
        }),
        Box::new(|| {
            session
                .set_shape_alt_text(
                    &context,
                    &slide,
                    &shape_id,
                    &pptx_edit::AltTextDraft {
                        title: Some("Totals".into()),
                        ..Default::default()
                    },
                )
                .unwrap();
        }),
        Box::new(|| {
            session
                .split_table_cell(&context, &slide, &shape_id, 0, 0)
                .unwrap();
        }),
    ];
    let mut states = vec![session.snapshot().unwrap()];
    for command in &commands {
        command();
        states.push(session.snapshot().unwrap());
    }
    for (index, expected) in states.iter().rev().skip(1).enumerate() {
        assert!(session.undo(), "undo {index}");
        assert_eq!(&session.snapshot().unwrap(), expected, "undo {index}");
    }
}

#[test]
fn merging_keeps_every_paragraph_of_every_cell() {
    let session = DeckSession::open(&deck(), 9_393).unwrap();
    let (slide, shape_id) = target(&session);
    let context = EditCtx::local("test");
    let paragraphs = |prefix: &str| -> Vec<pptx_edit::TextParagraphDraft> {
        (0..60)
            .map(|index| pptx_edit::TextParagraphDraft {
                alignment: None,
                bullet: None,
                runs: vec![pptx_edit::TextRunDraft {
                    text: format!("{prefix}{index}"),
                    style: Default::default(),
                }],
            })
            .collect()
    };
    for (column, prefix) in [(0, "a"), (1, "b")] {
        session
            .set_story_paragraphs(
                &context,
                &table_deck::cell_story(&session, 0, column),
                &paragraphs(prefix),
            )
            .unwrap();
    }
    session
        .merge_table_cells(&context, &slide, &shape_id, range(0, 0, 0, 1))
        .unwrap();
    let merged = texts(&session)[0][0].clone();
    assert_eq!(merged.split('\n').count(), 120);
    assert!(merged.ends_with("b59"), "{merged}");
}

#[test]
fn table_steps_are_checked_before_anything_runs() {
    let session = DeckSession::open(&deck(), 9_394).unwrap();
    let (slide, shape_id) = target(&session);
    let table_target = json!({"slideId": slide, "shapeId": shape_id});
    let one_cell = json!({"firstRow": 1, "firstColumn": 1, "lastRow": 1, "lastColumn": 1});
    for step in [
        json!({"op": "splitTableCell", "target": table_target, "row": 0, "column": 0}),
        json!({"op": "mergeTableCells", "target": table_target, "range": one_cell}),
        json!({"op": "distributeTable", "target": table_target, "axis": "rows", "range": one_cell}),
        json!({"op": "setTableStyleOptions", "target": table_target, "options": {}}),
        json!({"op": "insertTableRow", "target": table_target, "index": 7, "position": "after"}),
        json!({"op": "deleteTableColumn", "target": table_target, "index": 3}),
    ] {
        let outcome = batch(&session, json!([step.clone()]));
        assert_eq!(outcome["ok"], false, "{step}");
        assert_eq!(
            outcome["failure"]["code"], "invalid-step",
            "{step}: {outcome}"
        );
        assert_eq!(outcome["failure"]["stepIndex"], 0, "{step}");
    }
}

#[test]
fn an_inserted_column_or_row_keeps_outside_borders_outside() {
    let session = DeckSession::open(&deck(), 9_395).unwrap();
    let (slide, shape_id) = target(&session);
    let context = EditCtx::local("test");
    let whole = range(0, 0, 2, 2);
    for (edges, color, width_pt) in [
        (TableBorderEdges::All, "#000000", 1.0),
        (TableBorderEdges::Outside, "#FF0000", 6.0),
    ] {
        session
            .set_table_cell_borders(
                &context,
                &slide,
                &shape_id,
                whole,
                &TableBorderDraft {
                    edges,
                    color: Some(color.into()),
                    width_pt: Some(width_pt),
                },
            )
            .unwrap();
    }
    session
        .insert_table_column(
            &context,
            &slide,
            &shape_id,
            0,
            pptx_edit::TableInsertPosition::After,
            &[],
        )
        .unwrap();
    session
        .insert_table_column(
            &context,
            &slide,
            &shape_id,
            3,
            pptx_edit::TableInsertPosition::Before,
            &[],
        )
        .unwrap();
    session
        .insert_table_row(
            &context,
            &slide,
            &shape_id,
            0,
            pptx_edit::TableInsertPosition::After,
            &[],
        )
        .unwrap();
    session
        .insert_table_row(
            &context,
            &slide,
            &shape_id,
            3,
            pptx_edit::TableInsertPosition::Before,
            &[],
        )
        .unwrap();
    let check = |table: &pptx_parse::Table| {
        let rows = table.rows.len();
        let columns = table.grid.len();
        assert_eq!((rows, columns), (5, 5));
        for (r, row) in table.rows.iter().enumerate() {
            for (c, cell) in row.cells.iter().enumerate() {
                let edges = [
                    (&cell.borders.left, c == 0),
                    (&cell.borders.top, r == 0),
                    (&cell.borders.right, c + 1 == columns),
                    (&cell.borders.bottom, r + 1 == rows),
                ];
                for (side, (border, outside)) in edges.into_iter().enumerate() {
                    let expected = if outside { "FF0000" } else { "000000" };
                    assert_eq!(
                        color(border).as_deref(),
                        Some(expected),
                        "cell {r},{c} side {side}"
                    );
                }
            }
        }
    };
    check(&table(&session));
    check(&table(
        &DeckSession::open(&session.save().unwrap(), 9_396).unwrap(),
    ));
}
