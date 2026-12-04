use std::collections::BTreeMap;

use pptx_edit::{DeckSession, ShapeSnapshot};
use pptx_parse::GraphicFrameData;

const BASE: &[u8] = include_bytes!("../../../pptx-render/tests/fixtures/table-basic.pptx");
pub const SLIDE: &str = "ppt/slides/slide1.xml";

/// A deck whose first slide holds a 3 by 3 table, cells `R{row}C{column}`, columns 1, 2 and 3
/// million EMU wide and rows 400,000 high, in a frame of exactly that size.
pub fn deck() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(BASE).unwrap();
    let (_, bytes) = parts.iter_mut().find(|(name, _)| name == SLIDE).unwrap();
    let mut xml = String::from_utf8(bytes.clone()).unwrap();
    let extent = xml.find("<a:ext ").unwrap();
    let end = extent + xml[extent..].find("/>").unwrap() + 2;
    xml.replace_range(extent..end, r#"<a:ext cx="6000000" cy="1200000"/>"#);
    let start = xml.find("<a:tbl>").unwrap();
    let end = start + xml[start..].find("</a:tbl>").unwrap() + 8;
    let mut table = String::from(
        "<a:tbl><a:tblPr/><a:tblGrid><a:gridCol w=\"1000000\"/><a:gridCol w=\"2000000\"/><a:gridCol w=\"3000000\"/></a:tblGrid>",
    );
    for row in 0..3 {
        table.push_str("<a:tr h=\"400000\">");
        for column in 0..3 {
            table.push_str(&format!(r#"<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>R{row}C{column}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>"#));
        }
        table.push_str("</a:tr>");
    }
    table.push_str("</a:tbl>");
    xml.replace_range(start..end, &table);
    *bytes = xml.into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

pub fn target(deck: &DeckSession) -> (String, String) {
    let snapshot = deck.snapshot().unwrap();
    (
        snapshot.slides[0].id.clone(),
        snapshot.slides[0].shapes[0].id.clone(),
    )
}

pub fn table_of(shape: &ShapeSnapshot) -> pptx_parse::Table {
    let Some(GraphicFrameData::Table(table)) = &shape.graphic else {
        panic!("{} is not a table", shape.id)
    };
    table.clone()
}

pub fn table(deck: &DeckSession) -> pptx_parse::Table {
    table_of(&deck.snapshot().unwrap().slides[0].shapes[0])
}

/// Each cell's text, row by row.
pub fn texts(deck: &DeckSession) -> Vec<Vec<String>> {
    let shape = deck.snapshot().unwrap().slides[0].shapes[0].clone();
    let columns = table_of(&shape).grid.len();
    shape
        .text_stories
        .chunks(columns)
        .map(|row| row.iter().map(|story| story.plain_text()).collect())
        .collect()
}

pub fn cell_story(deck: &DeckSession, row: usize, column: usize) -> String {
    let shape = deck.snapshot().unwrap().slides[0].shapes[0].clone();
    let columns = table_of(&shape).grid.len();
    shape.text_stories[row * columns + column].id.clone()
}

pub fn slide_xml(bytes: &[u8]) -> String {
    let parts: BTreeMap<String, Vec<u8>> =
        ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect();
    String::from_utf8(parts[SLIDE].clone()).unwrap()
}
