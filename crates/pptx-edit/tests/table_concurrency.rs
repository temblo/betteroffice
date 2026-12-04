//! Two replicas changing one table's structure at once: every replica ends with the same
//! table, and the edits that do not contradict each other all land.

#[path = "common/table_deck.rs"]
mod table_deck;

use pptx_edit::{
    DeckSession, EditCtx, TableBorderDraft, TableBorderEdges, TableCellRange, TableInsertPosition,
    TextStyle,
};
use table_deck::{cell_story, deck, slide_xml, table, target, texts};

fn sync(left: &DeckSession, right: &DeckSession) {
    let a = left.encode_state_as_update_v1();
    let b = right.encode_state_as_update_v1();
    left.apply_update_v1(&b).unwrap();
    right.apply_update_v1(&a).unwrap();
}

fn pair(first: u64) -> (DeckSession, DeckSession, Vec<u8>) {
    let bytes = deck();
    (
        DeckSession::open(&bytes, first).unwrap(),
        DeckSession::open(&bytes, first + 1).unwrap(),
        bytes,
    )
}

fn range(first_row: u32, first_column: u32, last_row: u32, last_column: u32) -> TableCellRange {
    TableCellRange {
        first_row,
        first_column,
        last_row,
        last_column,
    }
}

/// Both replicas show and save the same table, a third replica applying the updates in the
/// other order agrees, and the saved file opens to the same cells.
fn assert_converged(left: &DeckSession, right: &DeckSession, bytes: &[u8], client: u64) {
    assert_eq!(left.snapshot().unwrap(), right.snapshot().unwrap());
    let third = DeckSession::open(bytes, client).unwrap();
    third
        .apply_update_v1(&right.encode_state_as_update_v1())
        .unwrap();
    third
        .apply_update_v1(&left.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(third.snapshot().unwrap(), left.snapshot().unwrap());
    let saved = left.save().unwrap();
    assert_eq!(saved, right.save().unwrap());
    let reopened = DeckSession::open(&saved, client + 1).unwrap();
    assert_eq!(texts(&reopened), texts(left));
    let read = table(&reopened);
    let live = table(left);
    assert_eq!(read.grid, live.grid);
    assert_eq!(
        read.rows.iter().map(|row| row.height).collect::<Vec<_>>(),
        live.rows.iter().map(|row| row.height).collect::<Vec<_>>()
    );
}

#[test]
fn rows_two_peers_insert_at_the_same_place_both_land() {
    let (left, right, bytes) = pair(9_401);
    let (slide, shape) = target(&left);
    let context = EditCtx::local("test");
    left.insert_table_row(
        &context,
        &slide,
        &shape,
        0,
        TableInsertPosition::After,
        &["Left".into()],
    )
    .unwrap();
    right
        .insert_table_row(
            &context,
            &slide,
            &shape,
            0,
            TableInsertPosition::After,
            &["Right".into(), "Peer".into()],
        )
        .unwrap();
    sync(&left, &right);
    let cells = texts(&left);
    assert_eq!(cells.len(), 5);
    let mut inserted: Vec<&str> = cells[1..3].iter().map(|row| row[0].as_str()).collect();
    inserted.sort_unstable();
    assert_eq!(inserted, ["Left", "Right"]);
    assert_eq!(
        (cells[0][0].as_str(), cells[3][0].as_str()),
        ("R0C0", "R1C0")
    );
    let frame = &left.snapshot().unwrap().slides[0].shapes[0];
    assert_eq!(frame.height, 5 * 400_000, "the frame grows by both rows");
    assert_converged(&left, &right, &bytes, 9_403);
    assert!(left.undo());
    assert_eq!(texts(&left).len(), 4, "undo takes back only the local row");
    assert!(texts(&left).iter().any(|row| row[0] == "Right"));
}

#[test]
fn a_column_one_peer_deletes_while_another_types_in_it_goes_on_both() {
    let (left, right, bytes) = pair(9_411);
    let (slide, shape) = target(&left);
    let context = EditCtx::local("test");
    let doomed = cell_story(&right, 0, 1);
    let kept = cell_story(&right, 0, 2);
    left.delete_table_column(&context, &slide, &shape, 1)
        .unwrap();
    right
        .insert_text(&context, &doomed, 4, " typed", &TextStyle::default())
        .unwrap();
    right
        .insert_text(&context, &kept, 0, "Kept ", &TextStyle::default())
        .unwrap();
    sync(&left, &right);
    let cells = texts(&left);
    assert_eq!(
        cells,
        [["R0C0", "Kept R0C2"], ["R1C0", "R1C2"], ["R2C0", "R2C2"],]
    );
    assert_eq!(table(&left).grid, vec![1_000_000, 3_000_000]);
    assert_eq!(
        left.snapshot().unwrap().slides[0].shapes[0].width,
        4_000_000
    );
    assert!(right.story(&doomed).is_err());
    assert!(
        right
            .insert_text(&context, &doomed, 0, "late", &TextStyle::default())
            .is_err()
    );
    assert_converged(&left, &right, &bytes, 9_413);
}

#[test]
fn rows_and_columns_inserted_at_once_leave_their_crossing_cell_editable() {
    let (left, right, bytes) = pair(9_421);
    let (slide, shape) = target(&left);
    let context = EditCtx::local("test");
    left.insert_table_row(&context, &slide, &shape, 2, TableInsertPosition::After, &[])
        .unwrap();
    right
        .insert_table_column(&context, &slide, &shape, 2, TableInsertPosition::After, &[])
        .unwrap();
    sync(&left, &right);
    assert_eq!(texts(&left).len(), 4);
    assert_eq!(texts(&left)[3].len(), 4);
    let crossing = cell_story(&left, 3, 3);
    assert_eq!(left.story(&crossing).unwrap().plain_text(), "");
    left.insert_text(&context, &crossing, 0, "Corner", &TextStyle::default())
        .unwrap();
    sync(&left, &right);
    assert_eq!(texts(&right)[3][3], "Corner");
    assert_converged(&left, &right, &bytes, 9_423);
}

#[test]
fn overlapping_merges_keep_the_first_and_disjoint_merges_both_land() {
    let (left, right, bytes) = pair(9_431);
    let (slide, shape) = target(&left);
    let context = EditCtx::local("test");
    left.merge_table_cells(&context, &slide, &shape, range(0, 0, 0, 1))
        .unwrap();
    right
        .merge_table_cells(&context, &slide, &shape, range(0, 1, 1, 2))
        .unwrap();
    sync(&left, &right);
    let merged = table(&left);
    assert_eq!(
        (
            merged.rows[0].cells[0].row_span,
            merged.rows[0].cells[0].grid_span
        ),
        (1, 2)
    );
    assert!(merged.rows[0].cells[1].merged);
    assert!(!merged.rows[0].cells[2].merged && !merged.rows[1].cells[1].merged);
    assert_converged(&left, &right, &bytes, 9_433);
    let xml = slide_xml(&left.save().unwrap());
    assert_eq!(xml.matches("gridSpan=").count(), 1, "{xml}");

    let (left, right, bytes) = pair(9_435);
    left.merge_table_cells(&context, &slide, &shape, range(0, 0, 0, 1))
        .unwrap();
    right
        .merge_table_cells(&context, &slide, &shape, range(2, 1, 2, 2))
        .unwrap();
    sync(&left, &right);
    let merged = table(&left);
    assert_eq!(merged.rows[0].cells[0].grid_span, 2);
    assert_eq!(merged.rows[2].cells[1].grid_span, 2);
    assert_eq!(texts(&left)[2][1], "R2C1\nR2C2");
    assert_converged(&left, &right, &bytes, 9_437);
}

#[test]
fn a_fill_and_a_border_on_one_cell_at_once_both_stay() {
    let (left, right, bytes) = pair(9_441);
    let (slide, shape) = target(&left);
    let context = EditCtx::local("test");
    left.set_table_cell_fill(&context, &slide, &shape, range(1, 1, 1, 1), Some("#00AA00"))
        .unwrap();
    right
        .set_table_cell_borders(
            &context,
            &slide,
            &shape,
            range(1, 1, 1, 1),
            &TableBorderDraft {
                edges: TableBorderEdges::Bottom,
                color: Some("#AA0000".into()),
                width_pt: Some(2.0),
            },
        )
        .unwrap();
    sync(&left, &right);
    let cell = table(&left).rows[1].cells[1].clone();
    assert!(cell.fill.is_some());
    assert!(cell.borders.bottom.is_some());
    assert_converged(&left, &right, &bytes, 9_443);
}

#[test]
fn a_row_inserted_while_its_template_column_is_deleted_ends_the_same_everywhere() {
    let (left, right, bytes) = pair(9_451);
    let (slide, shape) = target(&left);
    let context = EditCtx::local("test");
    left.delete_table_column(&context, &slide, &shape, 0)
        .unwrap();
    right
        .insert_table_row(
            &context,
            &slide,
            &shape,
            1,
            TableInsertPosition::Before,
            &["A".into(), "B".into(), "C".into()],
        )
        .unwrap();
    sync(&left, &right);
    let cells = texts(&left);
    assert_eq!(cells.len(), 4);
    assert_eq!(cells[1], ["B", "C"]);
    assert_converged(&left, &right, &bytes, 9_453);
}
