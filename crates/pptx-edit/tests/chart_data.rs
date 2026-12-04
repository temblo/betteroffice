//! Chart data: read from a chart's caches, set as one change, drawn, saved to the caches and the
//! embedded workbook, and merged between replicas.

use std::collections::BTreeMap;

use pptx_edit::{
    ChartTable, ChartTableSeries, ChartWorkbook, DeckSession, EditCtx, EditRequest, outcome_json,
};
use serde_json::{Value, json};
use xlsx_model::{CellRef, CellValue};

const BASE: &[u8] = include_bytes!("../../pptx-parse/tests/fixtures/chart-deck.pptx");
const CHART: &str = "ppt/charts/chart1.xml";
const WORKBOOK: &str = "ppt/embeddings/Microsoft_Excel_Worksheet.xlsx";

fn context() -> EditCtx {
    EditCtx::local("test")
}

fn zip(parts: &BTreeMap<String, Vec<u8>>) -> Vec<u8> {
    let entries: Vec<(String, Vec<u8>)> = parts.clone().into_iter().collect();
    ooxml_opc::rezip_parts(&entries).unwrap()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn text(bytes: &[u8], path: &str) -> String {
    String::from_utf8(parts(bytes)[path].clone()).unwrap()
}

/// The workbook PowerPoint embeds for the fixture's first chart: names in row 1, quarters in
/// column A, a table over the data, shared strings and a calculation chain.
fn workbook() -> Vec<u8> {
    let mut parts = BTreeMap::new();
    let mut put = |path: &str, xml: &str| {
        parts.insert(path.to_owned(), xml.as_bytes().to_vec());
    };
    put(
        "[Content_Types].xml",
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>"#,
    );
    put(
        "_rels/.rels",
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
    );
    put(
        "xl/workbook.xml",
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
    );
    put(
        "xl/_rels/workbook.xml.rels",
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>"#,
    );
    put(
        "xl/sharedStrings.xml",
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="6" uniqueCount="6"><si><t xml:space="preserve"> </t></si><si><t>North</t></si><si><t>South</t></si><si><t>Q1</t></si><si><t>Q2</t></si><si><t>Q3</t></si><si><t>Keep me</t></si></sst>"#,
    );
    put(
        "xl/worksheets/sheet1.xml",
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1:E6"/><sheetData><row r="1" spans="1:3"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s" s="1"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row><row r="2"><c r="A2" t="s"><v>3</v></c><c r="B2"><v>12</v></c><c r="C2"><v>8</v></c></row><row r="3"><c r="A3" t="s"><v>4</v></c><c r="B3"><v>19</v></c><c r="C3"><v>14</v></c></row><row r="4"><c r="A4" t="s"><v>5</v></c><c r="B4"><v>7</v></c><c r="C4"><f>C2+C3</f><v>22</v></c></row><row r="6"><c r="E6" t="s"><v>6</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>"#,
    );
    put(
        "xl/worksheets/_rels/sheet1.xml.rels",
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#,
    );
    put(
        "xl/tables/table1.xml",
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:C4" totalsRowShown="0"><tableColumns count="3"><tableColumn id="1" name=" "/><tableColumn id="2" name="North"/><tableColumn id="3" name="South"/></tableColumns><tableStyleInfo showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>"#,
    );
    put(
        "xl/calcChain.xml",
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="C4" i="1"/></calcChain>"#,
    );
    zip(&parts)
}

/// The fixture with its first chart's workbook embedded, as PowerPoint saves it.
fn deck() -> Vec<u8> {
    let mut parts = parts(BASE);
    let chart = String::from_utf8(parts[CHART].clone()).unwrap();
    let chart = chart
        .replace(
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">"#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
        )
        .replace(
            "</c:chart>",
            r#"</c:chart><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>"#,
        );
    parts.insert(CHART.to_owned(), chart.into_bytes());
    parts.insert(
        "ppt/charts/_rels/chart1.xml.rels".to_owned(),
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet.xlsx"/></Relationships>"#.to_vec(),
    );
    parts.insert(WORKBOOK.to_owned(), workbook());
    let types = String::from_utf8(parts["[Content_Types].xml"].clone())
        .unwrap()
        .replace(
            r#"<Default Extension="xml" ContentType="application/xml"/>"#,
            r#"<Default Extension="xml" ContentType="application/xml"/><Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>"#,
        );
    parts.insert("[Content_Types].xml".to_owned(), types.into_bytes());
    zip(&parts)
}

fn chart_ids(session: &DeckSession) -> (String, String) {
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = slide
        .shapes
        .iter()
        .find(|shape| shape.name == "Revenue chart")
        .unwrap();
    (slide.id.clone(), shape.id.clone())
}

fn series(name: &str, values: &[Option<f64>], source: Option<usize>) -> ChartTableSeries {
    ChartTableSeries {
        name: name.to_owned(),
        values: values.to_vec(),
        source,
    }
}

fn edited_table() -> ChartTable {
    ChartTable {
        categories: vec!["Q1".into(), "Q2".into(), "Q3".into(), "Q4".into()],
        series: vec![
            series(
                "South",
                &[Some(8.0), Some(14.0), Some(21.0), Some(30.0)],
                Some(1),
            ),
            series("West", &[Some(1.5), None, Some(3.0), Some(4.0)], None),
        ],
    }
}

fn cell(workbook: &xlsx_model::Workbook, at: &str) -> CellValue {
    workbook.sheets[0]
        .cell(CellRef::parse_a1(at).unwrap())
        .map(|cell| cell.value.clone())
        .unwrap_or_default()
}

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn label(value: &str) -> CellValue {
    CellValue::Text {
        value: value.to_owned(),
    }
}

#[test]
fn reads_the_caches_and_where_the_workbook_lives() {
    let session = DeckSession::open(&deck(), 41_001).unwrap();
    let (slide, shape) = chart_ids(&session);
    let data = session.chart_data(&slide, &shape).unwrap();
    assert_eq!(data.workbook, ChartWorkbook::Embedded);
    assert_eq!(data.refusal, None);
    assert_eq!(data.source_series, 2);
    assert_eq!(data.table.categories, vec!["Q1", "Q2", "Q3"]);
    assert_eq!(
        data.table.series,
        vec![
            series("North", &[Some(12.0), Some(19.0), Some(7.0)], Some(0)),
            series("South", &[Some(8.0), Some(14.0), Some(21.0)], Some(1)),
        ]
    );
    let plain = DeckSession::open(BASE, 41_002).unwrap();
    let (slide, shape) = chart_ids(&plain);
    let data = plain.chart_data(&slide, &shape).unwrap();
    assert_eq!(data.workbook, ChartWorkbook::None);
    assert_eq!(data.refusal, Some(pptx_edit::ChartDataRefusal::NoWorkbook));
    assert!(
        plain
            .set_chart_data(&context(), &slide, &shape, &data.table)
            .is_err()
    );
}

#[test]
fn saved_data_reopens_in_the_caches_and_the_embedded_workbook() {
    let source = deck();
    let session = DeckSession::open(&source, 41_010).unwrap();
    let (slide, shape) = chart_ids(&session);
    let receipt = session
        .set_chart_data(&context(), &slide, &shape, &edited_table())
        .unwrap();
    assert!(receipt.changed);
    let bytes = session.save().unwrap();

    let reopened = DeckSession::open(&bytes, 41_011).unwrap();
    let (slide, shape) = chart_ids(&reopened);
    let data = reopened.chart_data(&slide, &shape).unwrap();
    assert_eq!(data.table.categories, edited_table().categories);
    assert_eq!(
        data.table.series,
        vec![
            series(
                "South",
                &[Some(8.0), Some(14.0), Some(21.0), Some(30.0)],
                Some(0)
            ),
            series("West", &[Some(1.5), None, Some(3.0), Some(4.0)], Some(1)),
        ]
    );

    let chart = text(&bytes, CHART);
    assert!(chart.contains("<c:f>Sheet1!$B$1</c:f>"), "{chart}");
    assert!(chart.contains("<c:f>Sheet1!$A$2:$A$5</c:f>"), "{chart}");
    assert!(chart.contains("<c:f>Sheet1!$C$2:$C$5</c:f>"), "{chart}");
    assert!(
        chart.contains("accent2"),
        "South keeps its own fill: {chart}"
    );
    assert!(
        !chart.contains("accent1"),
        "North and its fill are gone: {chart}"
    );
    assert!(
        chart.contains(r#"<c:idx val="1"/>"#),
        "South keeps its index: {chart}"
    );
    assert!(
        chart.contains(r#"<c:idx val="2"/>"#),
        "West takes a new index: {chart}"
    );
    assert!(chart.contains("<c:externalData"), "{chart}");

    let workbook = parts(&bytes)[WORKBOOK].clone();
    let workbook_parts = ooxml_opc::unzip_parts(&workbook).unwrap();
    let read = xlsx_parse::parse_workbook(&workbook_parts).unwrap();
    assert_eq!(cell(&read, "B1"), label("South"));
    assert_eq!(cell(&read, "C1"), label("West"));
    assert_eq!(cell(&read, "A5"), label("Q4"));
    assert_eq!(cell(&read, "B2"), number(8.0));
    assert_eq!(cell(&read, "B5"), number(30.0));
    assert_eq!(cell(&read, "C2"), number(1.5));
    assert_eq!(cell(&read, "C3"), CellValue::Empty);
    assert_eq!(cell(&read, "C5"), number(4.0));
    assert_eq!(cell(&read, "E6"), label("Keep me"), "cells outside stay");
    let table = &read.tables[0];
    assert_eq!(table.columns, vec![" ", "South", "West"]);
    assert_eq!(
        table.range,
        xlsx_model::CellRange::parse_a1("A1:C5").unwrap()
    );
    let sheet = String::from_utf8(
        workbook_parts
            .iter()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap()
            .1
            .clone(),
    )
    .unwrap();
    assert!(
        sheet.contains(r#"<c r="B1" s="1" t="inlineStr">"#),
        "{sheet}"
    );
    assert!(sheet.contains(r#"<dimension ref="A1:E6"/>"#), "{sheet}");
    assert!(
        !workbook_parts
            .iter()
            .any(|(path, _)| path == "xl/calcChain.xml"),
        "the calculation chain is dropped"
    );

    let before = parts(&source);
    let after = parts(&bytes);
    for (path, bytes) in &before {
        if path != CHART && path != WORKBOOK {
            assert_eq!(after.get(path), Some(bytes), "{path} is untouched");
        }
    }
}

#[test]
fn the_drawn_chart_follows_the_table() {
    let session = DeckSession::open(&deck(), 41_020).unwrap();
    let (slide, shape) = chart_ids(&session);
    session
        .set_chart_data(&context(), &slide, &shape, &edited_table())
        .unwrap();
    let package = session.render_package();
    let chart = &package
        .charts
        .iter()
        .find(|chart| chart.part_path == CHART)
        .unwrap()
        .chart;
    let names: Vec<_> = chart
        .series
        .iter()
        .map(|series| series.name.clone().unwrap_or_default())
        .collect();
    assert_eq!(names, vec!["South", "West"]);
    assert_eq!(chart.series[0].categories.len(), 4);
    assert_eq!(chart.series[0].values[3], 30.0);
    assert!(chart.series[1].values[1].is_nan());
    assert!(session.undo());
    let package = session.render_package();
    let chart = &package
        .charts
        .iter()
        .find(|chart| chart.part_path == CHART)
        .unwrap()
        .chart;
    assert_eq!(chart.series.len(), 2);
    assert_eq!(chart.series[0].name.as_deref(), Some("North"));
}

#[test]
fn tables_past_the_limits_or_badly_shaped_are_refused() {
    let session = DeckSession::open(&deck(), 41_030).unwrap();
    let (slide, shape) = chart_ids(&session);
    let mut short = edited_table();
    short.series[0].values.pop();
    let mut twice = edited_table();
    twice.series[1].source = Some(1);
    let mut unknown = edited_table();
    unknown.series[1].source = Some(7);
    let mut endless = edited_table();
    endless.series[0].values[0] = Some(f64::INFINITY);
    let empty = ChartTable {
        categories: vec!["Q1".into()],
        series: Vec::new(),
    };
    let huge = ChartTable {
        categories: (0..5_001).map(|index| index.to_string()).collect(),
        series: vec![
            series("a", &[Some(1.0); 5_001], None),
            series("b", &[Some(1.0); 5_001], None),
        ],
    };
    for table in [short, twice, unknown, endless, empty, huge] {
        assert!(
            session
                .set_chart_data(&context(), &slide, &shape, &table)
                .is_err()
        );
    }
    assert!(!session.can_undo());
}

fn sync(left: &DeckSession, right: &DeckSession) {
    let a = left.encode_state_as_update_v1();
    let b = right.encode_state_as_update_v1();
    left.apply_update_v1(&b).unwrap();
    right.apply_update_v1(&a).unwrap();
}

#[test]
fn replicas_converge_on_the_last_table_and_save_alike() {
    let source = deck();
    let left = DeckSession::open(&source, 41_040).unwrap();
    let update = left.encode_state_as_update_v1();
    let right = DeckSession::open_from_update_with_source(&update, &source, 41_041).unwrap();
    let (slide, shape) = chart_ids(&left);
    left.set_chart_data(&context(), &slide, &shape, &edited_table())
        .unwrap();
    let mut other = edited_table();
    other.series[1].name = "East".into();
    right
        .set_chart_data(&context(), &slide, &shape, &other)
        .unwrap();
    sync(&left, &right);
    let a = left.chart_data(&slide, &shape).unwrap();
    let b = right.chart_data(&slide, &shape).unwrap();
    assert_eq!(a.table, b.table);
    assert_eq!(
        parts(&left.save().unwrap())[CHART],
        parts(&right.save().unwrap())[CHART]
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
fn a_batch_sets_chart_data_and_refuses_charts_it_cannot_edit() {
    let session = DeckSession::open(&deck(), 41_050).unwrap();
    let (slide, shape) = chart_ids(&session);
    let target = json!({"slideId": slide, "shapeId": shape});
    let outcome = batch(
        &session,
        json!([{"op": "setChartData", "target": target, "table": edited_table()}]),
    );
    assert_eq!(outcome["ok"], true, "{outcome}");
    assert_eq!(
        session.chart_data(&slide, &shape).unwrap().table,
        edited_table()
    );
    let mut bad = edited_table();
    bad.series[0].values.pop();
    let outcome = batch(
        &session,
        json!([{"op": "setChartData", "target": target, "table": bad}]),
    );
    assert_eq!(outcome["ok"], false);
    assert_eq!(outcome["failure"]["code"], "invalid-step", "{outcome}");

    let plain = DeckSession::open(BASE, 41_051).unwrap();
    let (slide, shape) = chart_ids(&plain);
    let outcome = batch(
        &plain,
        json!([{"op": "setChartData", "target": {"slideId": slide, "shapeId": shape}, "table": edited_table()}]),
    );
    assert_eq!(outcome["ok"], false);
    assert_eq!(outcome["failure"]["code"], "unsupported", "{outcome}");
}

#[test]
fn read_content_names_each_chart_with_its_data() {
    let session = DeckSession::open(&deck(), 41_060).unwrap();
    let (slide, shape) = chart_ids(&session);
    let read = session
        .read_content(&pptx_edit::ReadRequest {
            slide_ids: Some(vec![slide.clone()]),
        })
        .unwrap()
        .unwrap();
    let chart = read
        .charts
        .iter()
        .find(|chart| chart.shape_id == shape)
        .unwrap();
    assert_eq!(chart.workbook, ChartWorkbook::Embedded);
    assert_eq!(chart.table.series.len(), 2);
}
