use betteroffice_pptx::{
    CommandReadResponse, DeckSnapshot, EditCtx, EditError, Error, GraphicFrameData, HistoryReceipt,
    PictureDraft, Presentation, ReadRequest, ShapeRect, TableColumnWidth, TableEdit,
    TableInsertPosition, TableReceipt, TextParagraphDraft, TextRunDraft, TextStyle,
};
use pptx_edit::DeckSession;

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

struct Pair {
    facade: Presentation,
    session: DeckSession,
    context: EditCtx,
}

impl Pair {
    fn open(bytes: &[u8]) -> Self {
        let facade = Presentation::open(bytes).unwrap();
        let pair = Self {
            session: DeckSession::open(bytes, facade.client_id()).unwrap(),
            facade,
            context: EditCtx::local("edit-parity"),
        };
        pair.assert_snapshot();
        pair
    }

    fn demo() -> Self {
        Self::open(FIXTURE)
    }

    fn table() -> Self {
        let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
        let (_, bytes) = parts
            .iter_mut()
            .find(|(name, _)| name == "ppt/slides/slide1.xml")
            .unwrap();
        let mut xml = String::from_utf8(bytes.clone()).unwrap();
        let mut table = String::from(
            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="10000" name="Parity table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="800000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1000000"/><a:gridCol w="1000000"/></a:tblGrid>"#,
        );
        for _ in 0..2 {
            table.push_str(r#"<a:tr h="400000">"#);
            for _ in 0..2 {
                table.push_str(
                    "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Cell</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>",
                );
            }
            table.push_str("</a:tr>");
        }
        table.push_str("</a:tbl></a:graphicData></a:graphic></p:graphicFrame>");
        let index = xml.find("</p:spTree>").unwrap();
        xml.insert_str(index, &table);
        *bytes = xml.into_bytes();
        Self::open(&ooxml_opc::rezip_parts(&parts).unwrap())
    }

    fn snapshot(&self) -> DeckSnapshot {
        self.facade.snapshot().unwrap()
    }

    fn assert_snapshot(&self) {
        assert_eq!(self.snapshot(), self.session.snapshot().unwrap());
    }

    fn table_target(&self) -> (String, String) {
        let snapshot = self.snapshot();
        let slide = &snapshot.slides[0];
        let shape = slide
            .shapes
            .iter()
            .find(|shape| matches!(&shape.graphic, Some(GraphicFrameData::Table(_))))
            .unwrap();
        (slide.id.clone(), shape.id.clone())
    }

    fn assert_refusal<T, U>(
        &self,
        facade: betteroffice_pptx::Result<T>,
        session: Result<U, EditError>,
    ) {
        let Err(Error::Edit(actual)) = facade else {
            panic!("expected a facade edit error");
        };
        let Err(expected) = session else {
            panic!("expected a session edit error");
        };
        assert_eq!(
            std::mem::discriminant(&actual),
            std::mem::discriminant(&expected)
        );
        assert_eq!(actual.to_string(), expected.to_string());
        self.assert_snapshot();
    }
}

fn assert_table_receipt(actual: TableReceipt, expected: TableReceipt) {
    assert_eq!(actual.slide_id, expected.slide_id);
    assert_eq!(actual.shape_id, expected.shape_id);
    assert_eq!(actual.row_count, expected.row_count);
    assert_eq!(actual.column_count, expected.column_count);
    assert_eq!(actual.new_cell_refs, expected.new_cell_refs);
}

fn assert_history_receipt(actual: &HistoryReceipt, expected: &HistoryReceipt) {
    assert_eq!(actual.applied, expected.applied);
    assert_eq!(actual.changed_slide_ids, expected.changed_slide_ids);
    assert_eq!(actual.deck_size_changed, expected.deck_size_changed);
    assert_eq!(actual.slide_order_changed, expected.slide_order_changed);
}

fn assert_command_read(actual: &CommandReadResponse, expected: &CommandReadResponse) {
    assert_eq!(actual.read.slides, expected.read.slides);
    assert_eq!(actual.read.stories, expected.read.stories);
    assert_eq!(actual.sources.len(), expected.sources.len());
    for (actual, expected) in actual.sources.iter().zip(&expected.sources) {
        assert_eq!(actual.story_id, expected.story_id);
        assert_eq!(actual.paragraphs.len(), expected.paragraphs.len());
        for (actual, expected) in actual.paragraphs.iter().zip(&expected.paragraphs) {
            assert_eq!(actual.paragraph_id, expected.paragraph_id);
            assert_eq!(actual.text, expected.text);
            assert_eq!(actual.fields, expected.fields);
            assert_eq!(actual.editable, expected.editable);
        }
    }
}

#[test]
fn duplicate_slide_matches_session() {
    let pair = Pair::demo();
    let before = pair.snapshot();
    let slide_id = &before.slides[0].id;
    assert_eq!(
        pair.facade
            .duplicate_slide(&pair.context, slide_id, 1)
            .unwrap(),
        pair.session
            .duplicate_slide(&pair.context, slide_id, 1)
            .unwrap()
    );
    pair.assert_snapshot();
    assert_eq!(pair.snapshot().slides.len(), before.slides.len() + 1);
    let before = pair.snapshot();
    pair.assert_refusal(
        pair.facade
            .duplicate_slide(&pair.context, "missing-slide", 0),
        pair.session
            .duplicate_slide(&pair.context, "missing-slide", 0),
    );
    assert_eq!(pair.snapshot(), before);
}

#[test]
fn add_picture_matches_session() {
    let pair = Pair::demo();
    let slide_id = pair.snapshot().slides[0].id.clone();
    let mut media_bytes = Vec::new();
    {
        let mut encoder = png::Encoder::new(&mut media_bytes, 1, 1);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        encoder
            .write_header()
            .unwrap()
            .write_image_data(&[255, 0, 0, 255])
            .unwrap();
    }
    let draft = PictureDraft {
        name: "Parity picture".into(),
        rect: ShapeRect {
            x: 0,
            y: 0,
            width: 100_000,
            height: 100_000,
        },
        content_type: "image/png".into(),
        media_bytes,
    };
    assert_eq!(
        pair.facade
            .add_picture(&pair.context, &slide_id, &draft)
            .unwrap(),
        pair.session
            .add_picture(&pair.context, &slide_id, &draft)
            .unwrap()
    );
    pair.assert_snapshot();
    assert_eq!(pair.facade.save().unwrap(), pair.session.save().unwrap());
    let before = pair.snapshot();
    let invalid = PictureDraft {
        media_bytes: Vec::new(),
        ..draft
    };
    pair.assert_refusal(
        pair.facade.add_picture(&pair.context, &slide_id, &invalid),
        pair.session.add_picture(&pair.context, &slide_id, &invalid),
    );
    assert_eq!(pair.snapshot(), before);
}

macro_rules! z_order_test {
    ($name:ident, $facade:ident, $session:ident, $last:expr) => {
        #[test]
        fn $name() {
            let pair = Pair::demo();
            let before = pair.snapshot();
            let slide = &before.slides[0];
            let shape = if $last {
                slide.shapes.last().unwrap()
            } else {
                &slide.shapes[0]
            };
            let actual = pair
                .facade
                .$facade(&pair.context, &slide.id, &shape.id)
                .unwrap();
            let expected = pair
                .session
                .$session(&pair.context, &slide.id, &shape.id)
                .unwrap();
            assert_eq!(actual, expected);
            assert_ne!(actual.from_index, actual.to_index);
            pair.assert_snapshot();
            let before = pair.snapshot();
            pair.assert_refusal(
                pair.facade
                    .$facade(&pair.context, &slide.id, "missing-shape"),
                pair.session
                    .$session(&pair.context, &slide.id, "missing-shape"),
            );
            assert_eq!(pair.snapshot(), before);
        }
    };
}

z_order_test!(
    bring_shape_to_front_matches_session,
    bring_shape_to_front,
    bring_to_front,
    false
);
z_order_test!(
    send_shape_to_back_matches_session,
    send_shape_to_back,
    send_to_back,
    true
);
z_order_test!(
    bring_shape_forward_matches_session,
    bring_shape_forward,
    bring_forward,
    false
);
z_order_test!(
    send_shape_backward_matches_session,
    send_shape_backward,
    send_backward,
    true
);

#[test]
fn set_story_paragraphs_matches_session() {
    let pair = Pair::demo();
    let snapshot = pair.snapshot();
    let story_id = &snapshot.slides[0]
        .shapes
        .iter()
        .flat_map(|shape| &shape.text_stories)
        .next()
        .unwrap()
        .id;
    let paragraphs = [
        TextParagraphDraft {
            alignment: Some("ctr".into()),
            bullet: Some(true),
            runs: vec![TextRunDraft {
                text: "Parity 😀".into(),
                style: TextStyle {
                    bold: Some(true),
                    ..TextStyle::default()
                },
            }],
        },
        TextParagraphDraft {
            alignment: None,
            bullet: Some(false),
            runs: vec![TextRunDraft {
                text: "Second paragraph".into(),
                style: TextStyle::default(),
            }],
        },
    ];
    assert_eq!(
        pair.facade
            .set_story_paragraphs(&pair.context, story_id, &paragraphs)
            .unwrap(),
        pair.session
            .set_story_paragraphs(&pair.context, story_id, &paragraphs)
            .unwrap()
    );
    pair.assert_snapshot();
    let before = pair.snapshot();
    pair.assert_refusal(
        pair.facade
            .set_story_paragraphs(&pair.context, story_id, &[]),
        pair.session
            .set_story_paragraphs(&pair.context, story_id, &[]),
    );
    assert_eq!(pair.snapshot(), before);
}

#[test]
fn set_comment_position_matches_session() {
    let pair = Pair::demo();
    let slide_id = pair.snapshot().slides[0].id.clone();
    let comment = pair
        .facade
        .add_comment(
            &pair.context,
            &slide_id,
            "Parity",
            "P",
            "Position",
            "2026-10-29T00:00:00Z",
            0,
            0,
        )
        .unwrap();
    assert_eq!(
        comment,
        pair.session
            .add_comment(
                &pair.context,
                &slide_id,
                "Parity",
                "P",
                "Position",
                "2026-10-29T00:00:00Z",
                0,
                0,
            )
            .unwrap()
    );
    assert_eq!(
        pair.facade
            .set_comment_position(&pair.context, &comment.comment_id, 123_456, -234_567)
            .unwrap(),
        pair.session
            .set_comment_position(&pair.context, &comment.comment_id, 123_456, -234_567)
            .unwrap()
    );
    pair.assert_snapshot();
    let before = pair.snapshot();
    pair.assert_refusal(
        pair.facade
            .set_comment_position(&pair.context, &comment.comment_id, i64::MAX, 0),
        pair.session
            .set_comment_position(&pair.context, &comment.comment_id, i64::MAX, 0),
    );
    assert_eq!(pair.snapshot(), before);
}

macro_rules! table_edit_test {
    ($name:ident, $method:ident $(, $arg:expr)*) => {
        #[test]
        fn $name() {
            let pair = Pair::table();
            let (slide, shape) = pair.table_target();
            assert_table_receipt(
                pair.facade.$method(&pair.context, &slide, &shape, 0 $(, $arg)*).unwrap(),
                pair.session.$method(&pair.context, &slide, &shape, 0 $(, $arg)*).unwrap(),
            );
            pair.assert_snapshot();
            assert_eq!(pair.facade.save().unwrap(), pair.session.save().unwrap());
            let pair = Pair::demo();
            let before = pair.snapshot();
            let slide = &before.slides[0];
            let shape = &slide.shapes[0];
            pair.assert_refusal(
                pair.facade.$method(&pair.context, &slide.id, &shape.id, 0 $(, $arg)*),
                pair.session.$method(&pair.context, &slide.id, &shape.id, 0 $(, $arg)*),
            );
            assert_eq!(pair.snapshot(), before);
        }
    };
}

table_edit_test!(
    insert_table_row_matches_session,
    insert_table_row,
    TableInsertPosition::After,
    &["A".into(), "B".into()]
);
table_edit_test!(delete_table_row_matches_session, delete_table_row);
table_edit_test!(
    insert_table_column_matches_session,
    insert_table_column,
    TableInsertPosition::Before,
    &["A".into(), "B".into()]
);
table_edit_test!(
    insert_table_column_with_width_matches_session,
    insert_table_column_with_width,
    TableInsertPosition::After,
    &["A".into(), "B".into()],
    TableColumnWidth::Copy
);
table_edit_test!(delete_table_column_matches_session, delete_table_column);

#[test]
fn table_prechecks_match_session_without_edits() {
    for edit in [
        TableEdit::InsertRow,
        TableEdit::DeleteRow,
        TableEdit::InsertColumn,
        TableEdit::DeleteColumn,
    ] {
        for position in [TableInsertPosition::Before, TableInsertPosition::After] {
            let pair = Pair::table();
            let before = pair.snapshot();
            let (slide, shape) = pair.table_target();
            let version = pair.facade.version();
            let session_version = pair.session.version();
            pair.facade
                .check_table_edit(edit, &slide, &shape, 0, position, &[])
                .unwrap();
            pair.session
                .check_table_edit(edit, &slide, &shape, 0, position, &[])
                .unwrap();
            for width in [TableColumnWidth::Split, TableColumnWidth::Copy] {
                pair.facade
                    .check_table_edit_with_width(edit, &slide, &shape, 0, position, &[], width)
                    .unwrap();
                pair.session
                    .check_table_edit_with_width(edit, &slide, &shape, 0, position, &[], width)
                    .unwrap();
            }
            pair.assert_snapshot();
            assert_eq!(pair.snapshot(), before);
            assert_eq!(pair.facade.version(), version);
            assert_eq!(pair.session.version(), session_version);

            let pair = Pair::demo();
            let before = pair.snapshot();
            let slide = &before.slides[0];
            let shape = &slide.shapes[0];
            pair.assert_refusal(
                pair.facade
                    .check_table_edit(edit, &slide.id, &shape.id, 0, position, &[]),
                pair.session
                    .check_table_edit(edit, &slide.id, &shape.id, 0, position, &[]),
            );
            pair.assert_refusal(
                pair.facade.check_table_edit_with_width(
                    edit,
                    &slide.id,
                    &shape.id,
                    0,
                    position,
                    &[],
                    TableColumnWidth::Copy,
                ),
                pair.session.check_table_edit_with_width(
                    edit,
                    &slide.id,
                    &shape.id,
                    0,
                    position,
                    &[],
                    TableColumnWidth::Copy,
                ),
            );
            assert_eq!(pair.snapshot(), before);
        }
    }
}

#[test]
fn history_step_matches_session() {
    let pair = Pair::demo();
    for redo in [false, true] {
        let actual = pair.facade.history_step(redo).unwrap();
        let expected = pair.session.history_step(redo).unwrap();
        assert_history_receipt(&actual, &expected);
        assert!(!actual.applied);
    }
    let before = pair.snapshot();
    let slide_id = &before.slides[0].id;
    pair.facade
        .duplicate_slide(&pair.context, slide_id, 1)
        .unwrap();
    pair.session
        .duplicate_slide(&pair.context, slide_id, 1)
        .unwrap();
    pair.facade.add_undo_barrier();
    pair.session.add_undo_barrier();
    let edited = pair.snapshot();
    for redo in [false, true] {
        let actual = pair.facade.history_step(redo).unwrap();
        let expected = pair.session.history_step(redo).unwrap();
        assert_history_receipt(&actual, &expected);
        assert!(actual.applied);
        assert!(actual.slide_order_changed);
        pair.assert_snapshot();
        assert_eq!(
            pair.snapshot(),
            if redo { edited.clone() } else { before.clone() }
        );
    }
}

#[test]
fn read_command_content_matches_session() {
    let pair = Pair::demo();
    let before = pair.snapshot();
    for slide_ids in [None, Some(vec![before.slides[1].id.clone()])] {
        let request = ReadRequest { slide_ids };
        let actual = pair.facade.read_command_content(&request).unwrap().unwrap();
        let expected = pair
            .session
            .read_command_content(&request)
            .unwrap()
            .unwrap();
        assert_eq!(actual.read.version, pair.facade.version());
        assert_eq!(expected.read.version, pair.session.version());
        assert_command_read(&actual, &expected);
    }
    let request = ReadRequest {
        slide_ids: Some(vec!["x".repeat(betteroffice_pptx::MAX_REQUEST_BYTES + 1)]),
    };
    let Err(actual) = pair.facade.read_command_content(&request).unwrap() else {
        panic!("expected a command read refusal");
    };
    let Err(expected) = pair.session.read_command_content(&request).unwrap() else {
        panic!("expected a session command read refusal");
    };
    assert_eq!(actual.failure, expected.failure);
    assert_eq!(actual.version, pair.facade.version());
    assert_eq!(expected.version, pair.session.version());
    pair.assert_snapshot();
    assert_eq!(pair.snapshot(), before);
}

#[test]
fn arrangement_matches_session() {
    use betteroffice_pptx::{ArrangeMode, LineDraft, LinePoint, ShapeTransformEntry};
    let pair = Pair::demo();
    let slide = pair.snapshot().slides[0].clone();
    let ids: Vec<String> = slide
        .shapes
        .iter()
        .filter(|shape| shape.placeholder.is_none())
        .take(2)
        .map(|shape| shape.id.clone())
        .collect();
    assert_eq!(ids.len(), 2);
    let entries = [ShapeTransformEntry {
        shape_id: ids[0].clone(),
        rotation_deg: Some(15.0),
        flip_v: Some(true),
        ..Default::default()
    }];
    assert_eq!(
        pair.facade
            .set_shape_transforms(&pair.context, &slide.id, &entries)
            .unwrap(),
        pair.session
            .set_shape_transforms(&pair.context, &slide.id, &entries)
            .unwrap()
    );
    pair.assert_snapshot();
    assert_eq!(
        pair.facade
            .arrange_shapes(
                &pair.context,
                &slide.id,
                &ids,
                ArrangeMode::AlignMiddle,
                None
            )
            .unwrap(),
        pair.session
            .arrange_shapes(
                &pair.context,
                &slide.id,
                &ids,
                ArrangeMode::AlignMiddle,
                None
            )
            .unwrap()
    );
    pair.assert_snapshot();
    let line = LineDraft {
        name: "Parity line".into(),
        start: LinePoint { x: 0, y: 0 },
        end: LinePoint {
            x: 400_000,
            y: 800_000,
        },
        stroke: Default::default(),
    };
    assert_eq!(
        pair.facade
            .add_line(&pair.context, &slide.id, &line)
            .unwrap(),
        pair.session
            .add_line(&pair.context, &slide.id, &line)
            .unwrap()
    );
    let group = pair
        .facade
        .group_shapes(&pair.context, &slide.id, &ids)
        .unwrap();
    assert_eq!(
        group,
        pair.session
            .group_shapes(&pair.context, &slide.id, &ids)
            .unwrap()
    );
    let ids = vec![group.shape_id];
    assert_eq!(
        pair.facade
            .duplicate_shapes(&pair.context, &slide.id, &ids, 10, 10)
            .unwrap(),
        pair.session
            .duplicate_shapes(&pair.context, &slide.id, &ids, 10, 10)
            .unwrap()
    );
    assert_eq!(
        pair.facade
            .ungroup_shapes(&pair.context, &slide.id, &ids)
            .unwrap(),
        pair.session
            .ungroup_shapes(&pair.context, &slide.id, &ids)
            .unwrap()
    );
    pair.assert_snapshot();
    let before = pair.snapshot();
    pair.assert_refusal(
        pair.facade.remove_shapes(&pair.context, &slide.id, &ids),
        pair.session.remove_shapes(&pair.context, &slide.id, &ids),
    );
    assert_eq!(pair.snapshot(), before);
    assert_eq!(pair.facade.save().unwrap(), pair.session.save().unwrap());
}

#[test]
fn pictures_and_table_cells_match_session() {
    use betteroffice_pptx::{
        AltTextDraft, PictureCropFractions, PictureMedia, TableAxis, TableBorderDraft,
        TableBorderEdges, TableCellRange, TableDraft, TableStyleOptions,
    };
    const PIXEL: &[u8] = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x04\x00\x00\x00\xb5\x1c\x0c\x02\x00\x00\x00\x0bIDATx\xdacd\xf8\x0f\x00\x01\x05\x01\x01'\x18\xe3f\x00\x00\x00\x00IEND\xaeB`\x82";
    let pair = Pair::table();
    let (slide, table) = pair.table_target();
    let draft = PictureDraft {
        name: "Parity picture".into(),
        rect: ShapeRect {
            x: 0,
            y: 0,
            width: 800_000,
            height: 400_000,
        },
        content_type: "image/png".into(),
        media_bytes: PIXEL.to_vec(),
    };
    let picture = pair
        .facade
        .add_picture(&pair.context, &slide, &draft)
        .unwrap();
    assert_eq!(
        picture,
        pair.session
            .add_picture(&pair.context, &slide, &draft)
            .unwrap()
    );
    let crop = PictureCropFractions {
        left: 0.2,
        ..Default::default()
    };
    assert_eq!(
        pair.facade
            .set_picture_crop(&pair.context, &slide, &picture.shape_id, &crop)
            .unwrap(),
        pair.session
            .set_picture_crop(&pair.context, &slide, &picture.shape_id, &crop)
            .unwrap()
    );
    let media = PictureMedia {
        content_type: "image/png".into(),
        media_bytes: PIXEL.to_vec(),
    };
    assert_eq!(
        pair.facade
            .replace_picture(&pair.context, &slide, &picture.shape_id, &media)
            .unwrap(),
        pair.session
            .replace_picture(&pair.context, &slide, &picture.shape_id, &media)
            .unwrap()
    );
    assert_eq!(
        pair.facade
            .reset_picture(&pair.context, &slide, &picture.shape_id, true)
            .unwrap(),
        pair.session
            .reset_picture(&pair.context, &slide, &picture.shape_id, true)
            .unwrap()
    );
    let alt = AltTextDraft {
        title: Some("Parity".into()),
        description: Some("A pixel".into()),
        decorative: None,
    };
    assert_eq!(
        pair.facade
            .set_shape_alt_text(&pair.context, &slide, &picture.shape_id, &alt)
            .unwrap(),
        pair.session
            .set_shape_alt_text(&pair.context, &slide, &picture.shape_id, &alt)
            .unwrap()
    );
    pair.assert_snapshot();

    let all = TableCellRange {
        first_row: 0,
        first_column: 0,
        last_row: 1,
        last_column: 1,
    };
    let row = TableCellRange { last_row: 0, ..all };
    let border = TableBorderDraft {
        edges: TableBorderEdges::Inside,
        color: Some("#445566".into()),
        width_pt: Some(1.5),
    };
    let options = TableStyleOptions {
        first_col: Some(true),
        ..Default::default()
    };
    assert_eq!(
        pair.facade
            .set_table_cell_fill(&pair.context, &slide, &table, all, Some("#ABCDEF"))
            .unwrap()
            .row_count,
        pair.session
            .set_table_cell_fill(&pair.context, &slide, &table, all, Some("#ABCDEF"))
            .unwrap()
            .row_count
    );
    pair.facade
        .set_table_cell_borders(&pair.context, &slide, &table, all, &border)
        .unwrap();
    pair.session
        .set_table_cell_borders(&pair.context, &slide, &table, all, &border)
        .unwrap();
    pair.facade
        .merge_table_cells(&pair.context, &slide, &table, row)
        .unwrap();
    pair.session
        .merge_table_cells(&pair.context, &slide, &table, row)
        .unwrap();
    pair.assert_snapshot();
    pair.facade
        .split_table_cell(&pair.context, &slide, &table, 0, 1)
        .unwrap();
    pair.session
        .split_table_cell(&pair.context, &slide, &table, 0, 1)
        .unwrap();
    pair.facade
        .distribute_table(&pair.context, &slide, &table, TableAxis::Rows, None)
        .unwrap();
    pair.session
        .distribute_table(&pair.context, &slide, &table, TableAxis::Rows, None)
        .unwrap();
    pair.facade
        .set_table_style_options(&pair.context, &slide, &table, &options)
        .unwrap();
    pair.session
        .set_table_style_options(&pair.context, &slide, &table, &options)
        .unwrap();
    let draft = TableDraft {
        name: Some("Parity new table".into()),
        rect: None,
        rows: 2,
        columns: 2,
        cells: vec![vec!["A".into()]],
    };
    assert_eq!(
        pair.facade
            .add_table(&pair.context, &slide, &draft)
            .unwrap(),
        pair.session
            .add_table(&pair.context, &slide, &draft)
            .unwrap()
    );
    pair.assert_snapshot();
    pair.assert_refusal(
        pair.facade
            .split_table_cell(&pair.context, &slide, &table, 0, 0),
        pair.session
            .split_table_cell(&pair.context, &slide, &table, 0, 0),
    );
    assert_eq!(pair.facade.save().unwrap(), pair.session.save().unwrap());
}

#[test]
fn slide_design_and_masters_match_session() {
    use betteroffice_pptx::{PictureMedia, SlideBackgroundDraft, SlideSize, SlideSizeMode};
    const PIXEL: &[u8] = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x04\x00\x00\x00\xb5\x1c\x0c\x02\x00\x00\x00\x0bIDATx\xdacd\xf8\x0f\x00\x01\x05\x01\x01'\x18\xe3f\x00\x00\x00\x00IEND\xaeB`\x82";
    let pair = Pair::demo();
    let slides = pair.facade.slide_ids().unwrap();
    assert_eq!(
        pair.facade
            .set_slide_hidden(&pair.context, &slides[1], true)
            .unwrap(),
        pair.session
            .set_slide_hidden(&pair.context, &slides[1], true)
            .unwrap()
    );
    assert_eq!(
        pair.facade
            .add_section(&pair.context, &slides[1], "Second", None)
            .unwrap(),
        pair.session
            .add_section(&pair.context, &slides[1], "Second", None)
            .unwrap()
    );
    let background = SlideBackgroundDraft::Picture {
        picture: PictureMedia {
            content_type: "image/png".into(),
            media_bytes: PIXEL.to_vec(),
        },
    };
    assert_eq!(
        pair.facade
            .set_slide_background_draft(&pair.context, &slides[0], &background)
            .unwrap(),
        pair.session
            .set_slide_background_draft(&pair.context, &slides[0], &background)
            .unwrap()
    );
    let size = SlideSize {
        width_emu: 9_144_000,
        height_emu: 6_858_000,
        size_type: Some("screen4x3".into()),
    };
    assert_eq!(
        pair.facade
            .set_slide_size(&pair.context, &size, SlideSizeMode::Scale)
            .unwrap(),
        pair.session
            .set_slide_size(&pair.context, &size, SlideSizeMode::Scale)
            .unwrap()
    );
    assert_eq!(pair.facade.master_entries(), pair.session.masters());
    let (layout, shape) = pair
        .facade
        .master_entries()
        .into_iter()
        .find_map(|entry| {
            let shapes = pair.facade.master_shape_ids(&entry.id).unwrap();
            shapes
                .first()
                .map(|shape| (entry.id.clone(), shape.clone()))
        })
        .expect("a master or layout with a shape");
    pair.facade
        .move_shape(&pair.context, &layout, &shape, 1_000, 2_000)
        .unwrap();
    pair.session
        .move_shape(&pair.context, &layout, &shape, 1_000, 2_000)
        .unwrap();
    pair.assert_snapshot();
    assert_eq!(
        pair.facade.sections().unwrap(),
        pair.session.sections().unwrap()
    );
    assert_eq!(pair.facade.save().unwrap(), pair.session.save().unwrap());
}

#[test]
fn chart_data_matches_session() {
    let pair = Pair::open(include_bytes!(
        "../../pptx-parse/tests/fixtures/chart-deck.pptx"
    ));
    let snapshot = pair.snapshot();
    let slide = &snapshot.slides[0];
    let shape = slide
        .shapes
        .iter()
        .find(|shape| matches!(&shape.graphic, Some(GraphicFrameData::Chart { .. })))
        .unwrap();
    let data = pair.facade.chart_data(&slide.id, &shape.id).unwrap();
    assert_eq!(data, pair.session.chart_data(&slide.id, &shape.id).unwrap());
    pair.assert_refusal(
        pair.facade
            .set_chart_data(&pair.context, &slide.id, &shape.id, &data.table),
        pair.session
            .set_chart_data(&pair.context, &slide.id, &shape.id, &data.table),
    );
}

#[test]
fn themes_match_session() {
    let pair = Pair::demo();
    assert_eq!(pair.facade.theme().unwrap(), pair.session.theme().unwrap());
    assert_eq!(
        pair.facade
            .apply_builtin_theme(&pair.context, "ocean")
            .unwrap(),
        pair.session
            .apply_builtin_theme(&pair.context, "ocean")
            .unwrap()
    );
    assert_eq!(
        pair.facade
            .set_theme_color(&pair.context, "accent1", "#123456")
            .unwrap(),
        pair.session
            .set_theme_color(&pair.context, "accent1", "#123456")
            .unwrap()
    );
    assert_eq!(
        pair.facade
            .set_theme_font(
                &pair.context,
                betteroffice_pptx::ThemeFontSlot::Minor,
                "Georgia"
            )
            .unwrap(),
        pair.session
            .set_theme_font(
                &pair.context,
                betteroffice_pptx::ThemeFontSlot::Minor,
                "Georgia"
            )
            .unwrap()
    );
    let theme = betteroffice_pptx::builtin_themes()[0].theme.clone();
    assert_eq!(
        pair.facade.apply_theme(&pair.context, &theme).unwrap(),
        pair.session.apply_theme(&pair.context, &theme).unwrap()
    );
    pair.assert_snapshot();
    pair.assert_refusal(
        pair.facade
            .set_theme_color(&pair.context, "accent9", "#123456"),
        pair.session
            .set_theme_color(&pair.context, "accent9", "#123456"),
    );
}
