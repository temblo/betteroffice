use std::collections::{HashMap, HashSet};

use ooxml_drawingml::{ShapeFill, ShapeOutline};
use pptx_parse::{
    GraphicFrameData, Table, TableCell, TableCellBorders, TableCellWrite, TableProperties,
    TableRow, TableRowSource, TableStructure, TextBody,
};
use serde::{Deserialize, Serialize};
use yrs::types::{AsPrelim, text::YChange};
use yrs::{
    Any, Array, ArrayPrelim, ArrayRef, In, Map, MapPrelim, MapRef, Out, ReadTxn, Text, TextRef,
    Transact, TransactionMut,
};

use crate::deck::{
    map_bool, map_number, map_string, optional_json, require_slide_shape, required_map, shape_ref,
    slide_ref, string_array,
};
use crate::story::{materialize_paragraph_joins, snapshot_story, story_ref};
use crate::{
    DeckSession, EditCtx, EditError, EditResult, PARA_ID, SHAPES, STORIES, ShapeReceipt, ShapeRect,
    ShapeSnapshot, StorySnapshot,
};

pub(crate) const ROW_IDS: &str = "tableRowIds";
pub(crate) const COLUMN_IDS: &str = "tableColumnIds";
pub(crate) const ROWS: &str = "tableRows";
pub(crate) const COLUMNS: &str = "tableColumns";
pub(crate) const CELLS: &str = "tableCells";
const BASE_WIDTH: &str = "tableBaseWidth";
const BASE_HEIGHT: &str = "tableBaseHeight";
const STORY: &str = "story";
const FILL: &str = "fill";
const MERGE: &str = "merge";
const STYLE_KEYS: [&str; 6] = [
    "tableFirstRow",
    "tableLastRow",
    "tableFirstCol",
    "tableLastCol",
    "tableBandRow",
    "tableBandCol",
];
const BORDER_KEYS: [&str; 4] = ["lnL", "lnT", "lnR", "lnB"];
/// A border entry that removes the side's border the cell copies from its template.
const CLEARED_BORDER: &str = "none";
const MAX_TABLE_CELLS: usize = 100_000;
const MAX_NEW_TABLE_SIDE: u32 = 75;
const DEFAULT_ROW_HEIGHT: i64 = 370_840;
const DEFAULT_TABLE_STYLE: &str = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
const EMU_PER_POINT: f64 = 12_700.0;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TableInsertPosition {
    Before,
    After,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TableColumnWidth {
    #[default]
    Split,
    Copy,
}

#[derive(Clone, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub row_count: usize,
    pub column_count: usize,
    pub new_cell_refs: Vec<String>,
}

#[derive(Clone, Copy, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TableEdit {
    InsertRow,
    DeleteRow,
    InsertColumn,
    DeleteColumn,
}

/// Cells from `first_row`, `first_column` to `last_row`, `last_column`, inclusive.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableCellRange {
    pub first_row: u32,
    pub first_column: u32,
    pub last_row: u32,
    pub last_column: u32,
}

/// Which edges of a cell range a border edit draws.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TableBorderEdges {
    All,
    Outside,
    Inside,
    None,
    Top,
    Bottom,
    Left,
    Right,
    InsideHorizontal,
    InsideVertical,
}

/// A border edit: `none` clears the edges; otherwise a `#RRGGBB` line, black by default, of
/// `width_pt`, one point by default.
#[derive(Clone, Debug, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableBorderDraft {
    pub edges: TableBorderEdges,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub width_pt: Option<f64>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TableAxis {
    Rows,
    Columns,
}

/// `a:tblPr` flags; absent ones stay.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableStyleOptions {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub first_row: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub last_row: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub first_col: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub last_col: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub band_row: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub band_col: Option<bool>,
}

impl TableStyleOptions {
    fn values(&self) -> [Option<bool>; 6] {
        [
            self.first_row,
            self.last_row,
            self.first_col,
            self.last_col,
            self.band_row,
            self.band_col,
        ]
    }
}

/// A new table: `rows` by `columns` cells, with optional text per cell, placed at `rect` or
/// centered on the slide.
#[derive(Clone, Debug, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableDraft {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub rect: Option<ShapeRect>,
    pub rows: u32,
    pub columns: u32,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub cells: Vec<Vec<String>>,
}

#[derive(Clone, Debug, PartialEq)]
pub(crate) struct LiveRow {
    pub(crate) id: String,
    pub(crate) height: i64,
    pub(crate) template: usize,
    pub(crate) source: Option<usize>,
    pub(crate) copied: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub(crate) struct LiveColumn {
    pub(crate) id: String,
    pub(crate) width: i64,
    pub(crate) template: usize,
    pub(crate) source: Option<usize>,
    pub(crate) copied: bool,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub(crate) struct LiveCell {
    pub(crate) story: Option<String>,
    pub(crate) fill: Option<ShapeFill>,
    pub(crate) borders: TableCellBorders,
    /// Sides, as `BORDER_KEYS` orders them, whose border is removed.
    pub(crate) cleared: [bool; 4],
    pub(crate) merge_rows: Vec<String>,
    pub(crate) merge_columns: Vec<String>,
    /// The merge copied its cells' text into this cell: the cells it covers draw and save
    /// empty while it holds, and keep their own text when it does not.
    pub(crate) moved: bool,
}

/// A table's rows and columns by stable id, and its cells keyed by row and column id, as the
/// live model keeps them.
#[derive(Clone, Debug, Default, PartialEq)]
pub(crate) struct LiveTable {
    pub(crate) rows: Vec<LiveRow>,
    pub(crate) columns: Vec<LiveColumn>,
    pub(crate) cells: HashMap<(String, String), LiveCell>,
    pub(crate) style: [Option<bool>; 6],
}

/// A row and column for each cell of a table, row by row.
type Grid = Vec<Vec<(usize, usize)>>;

/// What a live table draws and saves.
pub(crate) struct TableView {
    pub(crate) table: Table,
    pub(crate) story_ids: Vec<String>,
    pub(crate) storage_keys: Vec<String>,
    /// Cells a merge that copied their text covers, row by row: they read as empty.
    pub(crate) hidden: Vec<bool>,
    pub(crate) structure: TableStructure,
    /// The cell whose merge covers each position, the position itself when nothing does.
    pub(crate) origins: Grid,
}

impl TableView {
    fn columns(&self) -> usize {
        self.table.grid.len()
    }

    fn rows(&self) -> usize {
        self.table.rows.len()
    }

    fn spans(&self, row: usize, column: usize) -> (usize, usize) {
        let cell = &self.table.rows[row].cells[column];
        if cell.merged {
            (1, 1)
        } else {
            (
                cell.row_span.max(1) as usize,
                cell.grid_span.max(1) as usize,
            )
        }
    }
}

pub(crate) fn story_id(shape_id: &str, row: &str, column: &str) -> String {
    format!("story:{shape_id}:table:{row}:{column}")
}

/// A cell property's key in the cells map. Each property is its own entry, so peers setting
/// different properties of one cell at once keep both.
fn cell_key(row: &str, column: &str, property: &str) -> String {
    format!("{row}/{column}/{property}")
}

/// Whether a parsed table can be edited as a live table: a rectangular grid.
pub(crate) fn is_live_candidate(table: &Table) -> bool {
    !table.grid.is_empty()
        && !table.rows.is_empty()
        && table.grid.len().saturating_mul(table.rows.len()) <= MAX_TABLE_CELLS
        && table
            .rows
            .iter()
            .all(|row| row.cells.len() == table.grid.len())
}

impl LiveTable {
    /// The live table a parsed table seeds: rows and columns named by their index.
    pub(crate) fn seeded(table: &Table) -> Self {
        let rows: Vec<LiveRow> = table
            .rows
            .iter()
            .enumerate()
            .map(|(index, row)| LiveRow {
                id: index.to_string(),
                height: row.height,
                template: index,
                source: Some(index),
                copied: false,
            })
            .collect();
        let columns: Vec<LiveColumn> = table
            .grid
            .iter()
            .enumerate()
            .map(|(index, width)| LiveColumn {
                id: index.to_string(),
                width: *width,
                template: index,
                source: Some(index),
                copied: false,
            })
            .collect();
        let mut live = Self {
            rows,
            columns,
            ..Self::default()
        };
        live.seed_merges(table);
        live
    }

    fn seed_merges(&mut self, template: &Table) {
        for (r, row) in self.rows.iter().enumerate() {
            for (c, column) in self.columns.iter().enumerate() {
                let Some(cell) = template
                    .rows
                    .get(row.template)
                    .and_then(|row| row.cells.get(column.template))
                else {
                    continue;
                };
                if cell.merged || (cell.grid_span <= 1 && cell.row_span <= 1) {
                    continue;
                }
                let last_row = (r + cell.row_span.max(1) as usize).min(self.rows.len());
                let last_column = (c + cell.grid_span.max(1) as usize).min(self.columns.len());
                let entry = self
                    .cells
                    .entry((row.id.clone(), column.id.clone()))
                    .or_default();
                entry.merge_rows = self.rows[r..last_row]
                    .iter()
                    .map(|row| row.id.clone())
                    .collect();
                entry.merge_columns = self.columns[c..last_column]
                    .iter()
                    .map(|column| column.id.clone())
                    .collect();
            }
        }
    }

    fn cell(&self, row: usize, column: usize) -> Option<&LiveCell> {
        self.cells
            .get(&(self.rows[row].id.clone(), self.columns[column].id.clone()))
    }

    /// Merged rectangles, each resolved in row-major order; a merge that overlaps an earlier one
    /// is ignored, so every replica draws the same table from the same state.
    fn origins(&self) -> (Grid, Grid) {
        let rows = self.rows.len();
        let columns = self.columns.len();
        let row_index: HashMap<&str, usize> = self
            .rows
            .iter()
            .enumerate()
            .map(|(index, row)| (row.id.as_str(), index))
            .collect();
        let column_index: HashMap<&str, usize> = self
            .columns
            .iter()
            .enumerate()
            .map(|(index, column)| (column.id.as_str(), index))
            .collect();
        let mut covered: Vec<Vec<Option<(usize, usize)>>> = vec![vec![None; columns]; rows];
        let mut spans = vec![vec![(1, 1); columns]; rows];
        for r in 0..rows {
            for c in 0..columns {
                if covered[r][c].is_some() {
                    continue;
                }
                covered[r][c] = Some((r, c));
                let Some(cell) = self.cell(r, c) else {
                    continue;
                };
                let last_row = cell
                    .merge_rows
                    .iter()
                    .filter_map(|id| row_index.get(id.as_str()).copied())
                    .filter(|index| *index >= r)
                    .max()
                    .unwrap_or(r);
                let last_column = cell
                    .merge_columns
                    .iter()
                    .filter_map(|id| column_index.get(id.as_str()).copied())
                    .filter(|index| *index >= c)
                    .max()
                    .unwrap_or(c);
                if (last_row, last_column) == (r, c) {
                    continue;
                }
                let overlaps = (r..=last_row).any(|rr| {
                    (c..=last_column).any(|cc| (rr, cc) != (r, c) && covered[rr][cc].is_some())
                });
                if overlaps {
                    continue;
                }
                for row in covered.iter_mut().take(last_row + 1).skip(r) {
                    for slot in row.iter_mut().take(last_column + 1).skip(c) {
                        *slot = Some((r, c));
                    }
                }
                spans[r][c] = (last_row - r + 1, last_column - c + 1);
            }
        }
        let origins = covered
            .into_iter()
            .map(|row| {
                row.into_iter()
                    .map(|cell| cell.unwrap_or_default())
                    .collect()
            })
            .collect();
        (origins, spans)
    }

    pub(crate) fn view(&self, shape_id: &str, template: &Table) -> TableView {
        let (origins, spans) = self.origins();
        let mut properties = template.properties.clone();
        let flags = [
            &mut properties.first_row,
            &mut properties.last_row,
            &mut properties.first_col,
            &mut properties.last_col,
            &mut properties.band_row,
            &mut properties.band_col,
        ];
        for (flag, value) in flags.into_iter().zip(self.style) {
            if let Some(value) = value {
                *flag = value;
            }
        }
        let styled = self.style.iter().any(Option::is_some);
        let mut rows = Vec::with_capacity(self.rows.len());
        let mut write_rows = Vec::with_capacity(self.rows.len());
        let mut story_ids = Vec::new();
        let mut storage_keys = Vec::new();
        let mut hidden = Vec::new();
        for (r, row) in self.rows.iter().enumerate() {
            let mut cells = Vec::with_capacity(self.columns.len());
            let mut writes = Vec::with_capacity(self.columns.len());
            for (c, column) in self.columns.iter().enumerate() {
                let base = template
                    .rows
                    .get(row.template)
                    .and_then(|row| row.cells.get(column.template));
                let live = self.cells.get(&(row.id.clone(), column.id.clone()));
                let mut cell = base.cloned().unwrap_or_default();
                let template_merged = base.is_some_and(|cell| cell.merged);
                let origin = origins[r][c];
                let mut write = TableCellWrite::default();
                if origin == (r, c) {
                    let (row_span, grid_span) = spans[r][c];
                    let (row_span, grid_span) = (row_span as u32, grid_span as u32);
                    let template_spans = base
                        .filter(|cell| !cell.merged)
                        .map_or((1, 1), |cell| (cell.row_span.max(1), cell.grid_span.max(1)));
                    if template_merged || template_spans != (row_span, grid_span) {
                        write.row_span = Some(row_span);
                        write.grid_span = Some(grid_span);
                        write.h_merge = Some(false);
                        write.v_merge = Some(false);
                    }
                    cell.row_span = row_span;
                    cell.grid_span = grid_span;
                    cell.merged = false;
                } else {
                    write.h_merge = Some(c > origin.1);
                    write.v_merge = Some(r > origin.0);
                    write.grid_span = Some(1);
                    write.row_span = Some(1);
                    cell.grid_span = 1;
                    cell.row_span = 1;
                    cell.merged = true;
                }
                hidden.push(
                    origin != (r, c)
                        && self.cell(origin.0, origin.1).is_some_and(|cell| cell.moved),
                );
                if let Some(live) = live {
                    if let Some(fill) = &live.fill {
                        cell.fill = Some(fill.clone());
                        write.fill = Some(fill.clone());
                    }
                    let sides = [
                        (
                            &live.borders.left,
                            &mut cell.borders.left,
                            &mut write.borders.left,
                        ),
                        (
                            &live.borders.top,
                            &mut cell.borders.top,
                            &mut write.borders.top,
                        ),
                        (
                            &live.borders.right,
                            &mut cell.borders.right,
                            &mut write.borders.right,
                        ),
                        (
                            &live.borders.bottom,
                            &mut cell.borders.bottom,
                            &mut write.borders.bottom,
                        ),
                    ];
                    for (side, (value, drawn, written)) in sides.into_iter().enumerate() {
                        if live.cleared[side] {
                            *drawn = None;
                            write.clear_borders[side] = true;
                        } else if let Some(value) = value {
                            *drawn = Some(value.clone());
                            *written = Some(value.clone());
                        }
                    }
                }
                let public = story_id(shape_id, &row.id, &column.id);
                storage_keys.push(
                    live.and_then(|cell| cell.story.clone())
                        .unwrap_or_else(|| public.clone()),
                );
                story_ids.push(public);
                cells.push(cell);
                writes.push(write);
            }
            rows.push(TableRow {
                height: row.height,
                cells,
            });
            write_rows.push(TableRowSource {
                source_row: row.source,
                copied: row.copied,
                height: row.height,
                cells: writes,
            });
        }
        let grid: Vec<i64> = self.columns.iter().map(|column| column.width).collect();
        TableView {
            structure: TableStructure {
                story_keys: if storage_keys == story_ids {
                    Vec::new()
                } else {
                    storage_keys.clone()
                },
                grid: grid.clone(),
                columns: self.columns.iter().map(|column| column.source).collect(),
                copied_columns: self.columns.iter().map(|column| column.copied).collect(),
                rows: write_rows,
                properties: styled.then(|| properties.clone()),
            },
            table: Table {
                grid,
                properties,
                rows,
            },
            story_ids,
            storage_keys,
            hidden,
            origins,
        }
    }
}

fn out_string(value: &Out) -> Option<String> {
    match value {
        Out::Any(Any::String(value)) => Some(value.to_string()),
        _ => None,
    }
}

fn index_value(map: &MapRef, txn: &impl ReadTxn, key: &str) -> Option<usize> {
    map_number(map, txn, key)
        .filter(|value| *value >= 0.0 && value.fract() == 0.0 && *value < 1e12)
        .map(|value| value as usize)
}

fn length_value(map: &MapRef, txn: &impl ReadTxn, key: &str) -> i64 {
    map_number(map, txn, key)
        .filter(|value| value.fract() == 0.0 && value.abs() < 1e15)
        .map_or(0, |value| value as i64)
}

fn id_array<T: ReadTxn>(shape: &MapRef, txn: &T, key: &str) -> Option<ArrayRef> {
    shape
        .get(txn, key)
        .and_then(|value| value.cast::<ArrayRef>().ok())
}

fn child_map<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<MapRef> {
    map.get(txn, key)
        .and_then(|value| value.cast::<MapRef>().ok())
}

fn ids<T: ReadTxn>(array: &ArrayRef, txn: &T) -> Vec<String> {
    let mut seen = HashSet::new();
    array
        .iter(txn)
        .filter_map(|value| out_string(&value))
        .filter(|id| seen.insert(id.clone()))
        .collect()
}

/// Drops the cells' own story keys from a copied live table, whose stories live under its ids.
pub(crate) fn strip_story_keys(shape: &mut MapPrelim) {
    if let Some(In::Map(cells)) = shape.get_mut(CELLS) {
        cells.retain(|key, _| !key.ends_with(&format!("/{STORY}")));
    }
}

/// Whether the shape keeps a live table.
pub(crate) fn is_live<T: ReadTxn>(shape: &MapRef, txn: &T) -> bool {
    id_array(shape, txn, ROW_IDS).is_some()
}

fn read_lines<T: ReadTxn>(shape: &MapRef, txn: &T) -> Option<(Vec<LiveRow>, Vec<LiveColumn>)> {
    let row_ids = id_array(shape, txn, ROW_IDS)?;
    let column_ids = id_array(shape, txn, COLUMN_IDS)?;
    let row_maps = child_map(shape, txn, ROWS)?;
    let column_maps = child_map(shape, txn, COLUMNS)?;
    let rows = ids(&row_ids, txn)
        .into_iter()
        .filter_map(|id| {
            let row = child_map(&row_maps, txn, &id)?;
            Some(LiveRow {
                height: length_value(&row, txn, "height").max(0),
                template: index_value(&row, txn, "template").unwrap_or_default(),
                source: index_value(&row, txn, "source"),
                copied: map_bool(&row, txn, "copied").unwrap_or_default(),
                id,
            })
        })
        .collect();
    let columns = ids(&column_ids, txn)
        .into_iter()
        .filter_map(|id| {
            let column = child_map(&column_maps, txn, &id)?;
            Some(LiveColumn {
                width: length_value(&column, txn, "width").max(0),
                template: index_value(&column, txn, "template").unwrap_or_default(),
                source: index_value(&column, txn, "source"),
                copied: map_bool(&column, txn, "copied").unwrap_or_default(),
                id,
            })
        })
        .collect();
    Some((rows, columns))
}

fn merge_lines(value: &Out) -> (Vec<String>, Vec<String>, bool) {
    let Out::Any(Any::Map(map)) = value else {
        return (Vec::new(), Vec::new(), false);
    };
    let strings = |key: &str| match map.get(key) {
        Some(Any::Array(values)) => values
            .iter()
            .filter_map(|value| match value {
                Any::String(value) => Some(value.to_string()),
                _ => None,
            })
            .collect(),
        _ => Vec::new(),
    };
    (
        strings("rows"),
        strings("columns"),
        matches!(map.get("moved"), Some(Any::Bool(true))),
    )
}

pub(crate) fn read_live_table<T: ReadTxn>(shape: &MapRef, txn: &T) -> Option<LiveTable> {
    let (rows, columns) = read_lines(shape, txn)?;
    let mut cells: HashMap<(String, String), LiveCell> = HashMap::new();
    if let Some(cell_maps) = child_map(shape, txn, CELLS) {
        for (key, value) in cell_maps.iter(txn) {
            let Some((address, property)) = key.rsplit_once('/') else {
                continue;
            };
            let Some((row, column)) = address.split_once('/') else {
                continue;
            };
            let json = || out_string(&value);
            let outline = || -> Option<ShapeOutline> {
                json().and_then(|json| serde_json::from_str(&json).ok())
            };
            let cell = cells
                .entry((row.to_owned(), column.to_owned()))
                .or_default();
            match property {
                STORY => cell.story = json(),
                FILL => cell.fill = json().and_then(|json| serde_json::from_str(&json).ok()),
                "lnL" | "lnT" | "lnR" | "lnB" => {
                    let side = BORDER_KEYS.iter().position(|key| *key == property);
                    let side = side.unwrap_or_default();
                    let cleared = json().as_deref() == Some(CLEARED_BORDER);
                    cell.cleared[side] = cleared;
                    *border_side(&mut cell.borders, side) = if cleared { None } else { outline() };
                }
                MERGE => {
                    (cell.merge_rows, cell.merge_columns, cell.moved) = merge_lines(&value);
                }
                _ => {}
            }
        }
    }
    Some(LiveTable {
        rows,
        columns,
        cells,
        style: STYLE_KEYS.map(|key| map_bool(shape, txn, key)),
    })
}

/// How far a live table's rows and columns have grown past the frame the file or the edit that
/// made it gave: the width and height its frame draws are the stored ones plus these.
fn frame_growth<T: ReadTxn>(shape: &MapRef, txn: &T) -> Option<(i64, i64)> {
    let base_width = map_number(shape, txn, BASE_WIDTH)?;
    let base_height = map_number(shape, txn, BASE_HEIGHT)?;
    let (rows, columns) = read_lines(shape, txn)?;
    let width: i64 = columns.iter().map(|column| column.width).sum();
    let height: i64 = rows.iter().map(|row| row.height).sum();
    Some((width - base_width as i64, height - base_height as i64))
}

/// Scales a live table's rows, columns and the frame they grew from by `scale`.
pub(crate) fn scale_live_table(
    shape: &MapRef,
    txn: &mut TransactionMut<'_>,
    scale: f64,
) -> EditResult<()> {
    if !is_live(shape, &*txn) {
        return Ok(());
    }
    for (maps, key) in [(ROWS, "height"), (COLUMNS, "width")] {
        let Some(lines) = child_map(shape, &*txn, maps) else {
            continue;
        };
        let entries: Vec<(String, MapRef)> = lines
            .iter(&*txn)
            .filter_map(|(id, value)| Some((id.to_owned(), value.cast::<MapRef>().ok()?)))
            .collect();
        for (_, line) in entries {
            let length = length_value(&line, &*txn, key).max(0) as f64;
            line.insert(txn, key, (length * scale).round());
        }
    }
    for key in [BASE_WIDTH, BASE_HEIGHT] {
        if let Some(base) = map_number(shape, &*txn, key) {
            shape.insert(txn, key, (base * scale).round());
        }
    }
    Ok(())
}

/// The width and height a shape draws from the ones it stores.
pub(crate) fn framed_size<T: ReadTxn>(
    shape: &MapRef,
    txn: &T,
    width: i64,
    height: i64,
) -> (i64, i64) {
    match frame_growth(shape, txn) {
        Some((grown_width, grown_height)) => (
            width.saturating_add(grown_width).max(1),
            height.saturating_add(grown_height).max(1),
        ),
        None => (width, height),
    }
}

/// The width and height a shape stores so that it draws `width` by `height`.
pub(crate) fn stored_size<T: ReadTxn>(
    shape: &MapRef,
    txn: &T,
    width: i64,
    height: i64,
) -> (i64, i64) {
    match frame_growth(shape, txn) {
        Some((grown_width, grown_height)) => (
            width.saturating_sub(grown_width),
            height.saturating_sub(grown_height),
        ),
        None => (width, height),
    }
}

fn insert_row_map(rows: &MapRef, txn: &mut TransactionMut<'_>, row: &LiveRow) {
    let map = rows.insert(txn, row.id.as_str(), MapPrelim::default());
    map.insert(txn, "height", row.height as f64);
    map.insert(txn, "template", row.template as f64);
    if let Some(source) = row.source {
        map.insert(txn, "source", source as f64);
    }
    if row.copied {
        map.insert(txn, "copied", true);
    }
}

fn insert_column_map(columns: &MapRef, txn: &mut TransactionMut<'_>, column: &LiveColumn) {
    let map = columns.insert(txn, column.id.as_str(), MapPrelim::default());
    map.insert(txn, "width", column.width as f64);
    map.insert(txn, "template", column.template as f64);
    if let Some(source) = column.source {
        map.insert(txn, "source", source as f64);
    }
    if column.copied {
        map.insert(txn, "copied", true);
    }
}

fn set_cell(
    cells: &MapRef,
    txn: &mut TransactionMut<'_>,
    row: &str,
    column: &str,
    property: &str,
    value: impl Into<Any>,
) {
    cells.insert(txn, cell_key(row, column, property), value.into());
}

/// A cell's border on `side`, as `BORDER_KEYS` orders the sides.
fn border_side(borders: &mut TableCellBorders, side: usize) -> &mut Option<ShapeOutline> {
    match side {
        0 => &mut borders.left,
        1 => &mut borders.top,
        2 => &mut borders.right,
        _ => &mut borders.bottom,
    }
}

#[allow(clippy::too_many_arguments)]
fn write_merge(
    cells: &MapRef,
    txn: &mut TransactionMut<'_>,
    row: &str,
    column: &str,
    rows: &[String],
    columns: &[String],
    moved: bool,
) {
    let key = cell_key(row, column, MERGE);
    if rows.len() <= 1 && columns.len() <= 1 {
        if cells.get(txn, &key).is_some() {
            cells.remove(txn, &key);
        }
        return;
    }
    let lines = |ids: &[String]| Any::Array(ids.iter().map(|id| Any::from(id.as_str())).collect());
    let mut entries = HashMap::from([
        ("rows".to_owned(), lines(rows)),
        ("columns".to_owned(), lines(columns)),
    ]);
    if moved {
        entries.insert("moved".to_owned(), Any::Bool(true));
    }
    let value = Any::Map(std::sync::Arc::new(entries));
    cells.insert(txn, key, value);
}

/// Removes every property of the cells in `rows` or `columns`.
fn remove_cells(
    cells: &MapRef,
    txn: &mut TransactionMut<'_>,
    rows: &HashSet<&str>,
    columns: &HashSet<&str>,
) {
    let keys: Vec<String> = cells
        .keys(txn)
        .filter(|key| {
            key.rsplit_once('/')
                .and_then(|(address, _)| address.split_once('/'))
                .is_some_and(|(row, column)| rows.contains(row) || columns.contains(column))
        })
        .map(str::to_owned)
        .collect();
    for key in keys {
        cells.remove(txn, &key);
    }
}

/// Writes a live table into a shape that has none.
pub(crate) fn write_live_table(shape: &MapRef, txn: &mut TransactionMut<'_>, live: &LiveTable) {
    shape.insert(
        txn,
        ROW_IDS,
        ArrayPrelim::from(
            live.rows
                .iter()
                .map(|row| row.id.as_str())
                .collect::<Vec<_>>(),
        ),
    );
    shape.insert(
        txn,
        COLUMN_IDS,
        ArrayPrelim::from(
            live.columns
                .iter()
                .map(|column| column.id.as_str())
                .collect::<Vec<_>>(),
        ),
    );
    let rows = shape.insert(txn, ROWS, MapPrelim::default());
    for row in &live.rows {
        insert_row_map(&rows, txn, row);
    }
    let columns = shape.insert(txn, COLUMNS, MapPrelim::default());
    for column in &live.columns {
        insert_column_map(&columns, txn, column);
    }
    shape.insert(
        txn,
        BASE_WIDTH,
        live.columns.iter().map(|column| column.width).sum::<i64>() as f64,
    );
    shape.insert(
        txn,
        BASE_HEIGHT,
        live.rows.iter().map(|row| row.height).sum::<i64>() as f64,
    );
    let cells = shape.insert(txn, CELLS, MapPrelim::default());
    let mut entries: Vec<_> = live.cells.iter().collect();
    entries.sort_by(|a, b| a.0.cmp(b.0));
    for ((row, column), cell) in entries {
        if let Some(story) = &cell.story {
            set_cell(&cells, txn, row, column, STORY, story.as_str());
        }
        if let Some(fill) = &cell.fill
            && let Ok(json) = serde_json::to_string(fill)
        {
            set_cell(&cells, txn, row, column, FILL, json);
        }
        write_borders(&cells, txn, cell, row, column);
        write_merge(
            &cells,
            txn,
            row,
            column,
            &cell.merge_rows,
            &cell.merge_columns,
            cell.moved,
        );
    }
    for (key, value) in STYLE_KEYS.iter().zip(live.style) {
        if let Some(value) = value {
            shape.insert(txn, *key, value);
        }
    }
}

/// The table a shape's graphic holds, the template its live cells copy.
pub(crate) fn template_table<T: ReadTxn>(shape: &MapRef, txn: &T) -> EditResult<Option<Table>> {
    Ok(
        match optional_json::<GraphicFrameData, _>(shape, txn, "graphicJson")? {
            Some(GraphicFrameData::Table(table)) => Some(table),
            _ => None,
        },
    )
}

/// The live view of a shape's table, if it keeps one.
pub(crate) fn live_view<T: ReadTxn>(
    shape: &MapRef,
    txn: &T,
    shape_id: &str,
) -> EditResult<Option<TableView>> {
    let Some(live) = read_live_table(shape, txn) else {
        return Ok(None);
    };
    let template = template_table(shape, txn)?.unwrap_or_default();
    Ok(Some(live.view(shape_id, &template)))
}

/// The ids of a shape's text stories: its live table's cells in row-major order, or the
/// `textStories` it lists.
pub(crate) fn shape_story_ids<T: ReadTxn>(shape: &MapRef, txn: &T) -> EditResult<Vec<String>> {
    if let Some(live) = read_live_table(shape, txn) {
        let shape_id = map_string(shape, txn, "id").unwrap_or_default();
        let mut ids = Vec::with_capacity(live.rows.len() * live.columns.len());
        for row in &live.rows {
            for column in &live.columns {
                ids.push(story_id(&shape_id, &row.id, &column.id));
            }
        }
        return Ok(ids);
    }
    crate::deck::map_string_array(shape, txn, "textStories")
}

/// Whether `story_id` names a text story of this shape.
pub(crate) fn shape_owns_story<T: ReadTxn>(shape: &MapRef, txn: &T, story_id: &str) -> bool {
    if let Some((owner, row, column)) = parse_cell_story(story_id)
        && is_live(shape, txn)
    {
        return map_string(shape, txn, "id").as_deref() == Some(owner)
            && id_array(shape, txn, ROW_IDS)
                .is_some_and(|rows| ids(&rows, txn).iter().any(|id| id == row))
            && id_array(shape, txn, COLUMN_IDS)
                .is_some_and(|columns| ids(&columns, txn).iter().any(|id| id == column));
    }
    match shape.get(txn, "textStories") {
        Some(Out::Any(Any::Array(values))) => values
            .iter()
            .any(|value| matches!(value, Any::String(entry) if &**entry == story_id)),
        _ => false,
    }
}

/// Shape, row and column ids of a live cell's story id.
pub(crate) fn parse_cell_story(story_id: &str) -> Option<(&str, &str, &str)> {
    let (shape, address) = story_id.strip_prefix("story:")?.split_once(":table:")?;
    let (row, column) = address.split_once(':')?;
    if column.contains(':') || row.is_empty() || column.is_empty() {
        return None;
    }
    Some((shape, row, column))
}

/// The key a story's text lives under: the cell's own key for a live table cell.
pub(crate) fn storage_key<T: ReadTxn>(txn: &T, story_id: &str) -> EditResult<String> {
    let Some((shape_id, _)) = story_id
        .strip_prefix("story:")
        .and_then(|id| id.split_once(":table:"))
    else {
        return Ok(story_id.into());
    };
    let shape = shape_ref(txn, shape_id)?;
    if !is_live(&shape, txn) {
        return Ok(story_id.into());
    }
    let Some((_, row, column)) = parse_cell_story(story_id) else {
        return Err(EditError::StoryNotFound(story_id.into()));
    };
    Ok(child_map(&shape, txn, CELLS)
        .and_then(|cells| cells.get(txn, &cell_key(row, column, STORY)))
        .and_then(|value| out_string(&value))
        .unwrap_or_else(|| story_id.into()))
}

pub(crate) fn project_paragraph_id(id: &str, storage_key: &str, public_id: &str) -> String {
    if storage_key == public_id {
        return id.into();
    }
    match id.strip_prefix(&format!("para:{storage_key}:")) {
        Some(suffix) => format!("para:{public_id}:{suffix}"),
        None => format!("para:{public_id}:id:{id}"),
    }
}

/// An empty story for a live cell no edit has written yet.
pub(crate) fn empty_story(story_id: &str) -> StorySnapshot {
    StorySnapshot {
        id: story_id.to_owned(),
        length: 1,
        paragraphs: vec![crate::ParagraphSnapshot {
            id: format!("para:{story_id}:0"),
            ..crate::ParagraphSnapshot::default()
        }],
    }
}

/// The empty story of a live table cell no edit has written, if `story_id` names one.
pub(crate) fn unwritten_cell<T: ReadTxn>(txn: &T, story_id: &str) -> Option<StorySnapshot> {
    let (shape_id, _, _) = parse_cell_story(story_id)?;
    let shape = shape_ref(txn, shape_id).ok()?;
    shape_owns_story(&shape, txn, story_id).then(|| empty_story(story_id))
}

/// The source cell whose formatting a live table cell's story takes, found by its row and
/// column ids.
pub(crate) fn live_source_cell<T: ReadTxn>(
    shape: &MapRef,
    txn: &T,
    story_id: &str,
) -> Option<[usize; 2]> {
    let (_, row, column) = parse_cell_story(story_id)?;
    let (rows, columns) = read_lines(shape, txn)?;
    let row = rows.iter().find(|line| line.id == row)?;
    let column = columns.iter().find(|line| line.id == column)?;
    Some([row.source?, column.source?])
}

pub(crate) fn source_cell(shape: &ShapeSnapshot, story_id: &str) -> Option<[usize; 2]> {
    let index = shape
        .text_stories
        .iter()
        .position(|story| story.id == story_id)?;
    match &shape.table_structure {
        Some(structure) => {
            let columns = structure.grid.len();
            let row = structure.rows.get(index / columns)?;
            Some([
                row.source_row?,
                structure.columns.get(index % columns).copied()??,
            ])
        }
        None => {
            let pptx_parse::TextTarget::TableCell { row, cell } =
                crate::save::text_target(story_id, &shape.id).ok()?
            else {
                return None;
            };
            Some([row, cell])
        }
    }
}

fn invalid(message: impl Into<String>) -> EditError {
    EditError::InvalidTable(message.into())
}

fn checked_sum(mut values: impl Iterator<Item = i64>) -> EditResult<i64> {
    values
        .try_fold(0_i64, |sum, value| sum.checked_add(value))
        .filter(|sum| *sum > 0 && *sum <= 1_000_000_000_000_000)
        .ok_or_else(|| invalid("table geometry exceeds the supported range"))
}

fn validate_cell_text(text: &str) -> EditResult<()> {
    if text.contains(['\r', '\n']) {
        return Err(invalid(
            "cells text must not contain line breaks; give each cell one line of text",
        ));
    }
    crate::model::validate_xml_text(text)?;
    if text.encode_utf16().count() > 16_000 {
        return Err(invalid("cells text must fit in 16000 UTF-16 units"));
    }
    Ok(())
}

/// A table shape and what it draws, read in one transaction.
struct Located {
    shape: MapRef,
    live: LiveTable,
    template: Table,
    view: TableView,
}

fn locate<T: ReadTxn>(txn: &T, slide_id: &str, shape_id: &str) -> EditResult<Located> {
    slide_ref(txn, slide_id)?;
    require_slide_shape(txn, slide_id, shape_id)?;
    let shape = shape_ref(txn, shape_id)?;
    let live = read_live_table(&shape, txn)
        .ok_or_else(|| invalid("shape must identify an editable table"))?;
    if live.rows.is_empty() || live.columns.is_empty() {
        return Err(invalid("the table has no cells left"));
    }
    let template = template_table(&shape, txn)?.unwrap_or_default();
    let view = live.view(shape_id, &template);
    Ok(Located {
        shape,
        live,
        template,
        view,
    })
}

impl Located {
    fn receipt(&self, slide_id: &str, shape_id: &str) -> TableReceipt {
        TableReceipt {
            slide_id: slide_id.into(),
            shape_id: shape_id.into(),
            row_count: self.live.rows.len(),
            column_count: self.live.columns.len(),
            new_cell_refs: Vec::new(),
        }
    }

    /// `range` grown to hold every merge it touches, after checking it lies in the table.
    fn expand(&self, range: TableCellRange) -> EditResult<(usize, usize, usize, usize)> {
        let rows = self.view.rows();
        let columns = self.view.columns();
        let (r0, c0, r1, c1) = (
            range.first_row.min(range.last_row) as usize,
            range.first_column.min(range.last_column) as usize,
            range.first_row.max(range.last_row) as usize,
            range.first_column.max(range.last_column) as usize,
        );
        if r1 >= rows || c1 >= columns {
            return Err(invalid(format!(
                "cell range is outside the {rows} by {columns} table"
            )));
        }
        let (mut r0, mut c0, mut r1, mut c1) = (r0, c0, r1, c1);
        loop {
            let mut grown = (r0, c0, r1, c1);
            for r in r0..=r1 {
                for c in c0..=c1 {
                    let (or, oc) = self.view.origins[r][c];
                    let (rs, cs) = self.view.spans(or, oc);
                    grown.0 = grown.0.min(or);
                    grown.1 = grown.1.min(oc);
                    grown.2 = grown.2.max(or + rs - 1);
                    grown.3 = grown.3.max(oc + cs - 1);
                }
            }
            if grown == (r0, c0, r1, c1) {
                return Ok(grown);
            }
            (r0, c0, r1, c1) = grown;
        }
    }

    fn cells_map(&self, txn: &mut TransactionMut<'_>) -> MapRef {
        match child_map(&self.shape, txn, CELLS) {
            Some(map) => map,
            None => self.shape.insert(txn, CELLS, MapPrelim::default()),
        }
    }
}

fn index_of<T: ReadTxn>(array: &ArrayRef, txn: &T, id: &str) -> Option<u32> {
    array
        .iter(txn)
        .position(|value| out_string(&value).as_deref() == Some(id))
        .map(|index| index as u32)
}

fn slide_theme_of<T: ReadTxn>(
    session: &DeckSession,
    txn: &T,
    slide_id: &str,
) -> EditResult<ooxml_drawingml::Theme> {
    let slide = slide_ref(txn, slide_id)?;
    let source = map_string(&slide, txn, "sourcePartPath");
    let layout = map_string(&slide, txn, "layoutPartPath");
    Ok(pptx_parse::slide_theme(
        session.package(),
        source.as_deref(),
        layout.as_deref(),
    ))
}

/// The style runs of empty paragraphs take from the template body they were copied from.
fn template_empty_styles(
    snapshot: &mut StorySnapshot,
    body: Option<&TextBody>,
    theme: &ooxml_drawingml::Theme,
) -> EditResult<()> {
    let Some(body) = body else {
        return Ok(());
    };
    if body
        .paragraphs
        .iter()
        .flat_map(|p| &p.runs)
        .any(|run| run.field_id.is_some() || run.field_type.is_some())
    {
        return Err(invalid(
            "cannot copy a template cell containing text fields",
        ));
    }
    for (index, paragraph) in snapshot.paragraphs.iter_mut().enumerate() {
        if paragraph.runs.is_empty()
            && let Some(properties) = body
                .paragraphs
                .get(index)
                .or_else(|| body.paragraphs.last())
                .and_then(|p| {
                    p.runs
                        .first()
                        .map(|run| &run.properties)
                        .or(p.end_properties.as_ref())
                })
        {
            paragraph.runs.push(crate::TextRunSnapshot {
                text: String::new(),
                style: crate::story::style_from_run_properties(properties, Some(theme)),
                link: None,
            });
        }
    }
    Ok(())
}

/// Writes a new cell's story as a copy of `donor`'s formatting holding only `text`, and returns
/// its first paragraph's public id.
fn copy_cell_story(
    txn: &mut TransactionMut<'_>,
    stories: &MapRef,
    donor: &str,
    body: Option<&TextBody>,
    theme: &ooxml_drawingml::Theme,
    public: &str,
    text: &str,
) -> EditResult<String> {
    let Ok(source) = story_ref(txn, donor) else {
        crate::story::seed_plain_story(
            stories,
            txn,
            public,
            &format!("para:{public}:0"),
            text,
            &crate::TextStyle::default(),
        );
        return Ok(format!("para:{public}:0"));
    };
    let donor_key = storage_key(txn, donor)?;
    let mut snapshot = snapshot_story(&source, txn, donor)?;
    template_empty_styles(&mut snapshot, body, theme)?;
    let prelim = In::Text(source.as_prelim(txn));
    let story = stories
        .insert(txn, public, prelim)
        .cast::<TextRef>()
        .map_err(|_| EditError::StoryNotFound(public.into()))?;
    materialize_paragraph_joins(&story, txn, donor)?;
    let prefix = format!("para:{donor_key}:");
    let mut paragraph_index = 0;
    for diff in story.diff(txn, YChange::identity) {
        if let Out::YMap(marker) = diff.insert {
            let old = map_string(&marker, txn, PARA_ID).unwrap_or_default();
            let suffix = old.strip_prefix(&prefix).unwrap_or(&old).to_owned();
            marker.insert(txn, PARA_ID, format!("para:{public}:{suffix}"));
            if let Some(run) = snapshot
                .paragraphs
                .get(paragraph_index)
                .and_then(|paragraph| paragraph.runs.first())
            {
                marker.insert(
                    txn,
                    "emptyStyleJson",
                    serde_json::to_string(&run.style)
                        .map_err(|error| EditError::Json(error.to_string()))?,
                );
            }
            paragraph_index += 1;
        }
    }
    let east_asian = crate::story::story_east_asian_fonts(&story, txn)
        .into_iter()
        .next()
        .and_then(|paragraph| paragraph.into_iter().next())
        .flatten();
    let mut offset = 0;
    let mut strings = Vec::new();
    for diff in story.diff(txn, YChange::identity) {
        match diff.insert {
            Out::Any(Any::String(value)) => {
                let length = value.encode_utf16().count() as u32;
                strings.push((offset, length));
                offset += length;
            }
            _ => offset += 1,
        }
    }
    for (start, length) in strings.into_iter().rev() {
        story.remove_range(txn, start, length);
    }
    let paragraph_count = story.len(txn);
    if paragraph_count > 1 {
        story.remove_range(txn, 1, paragraph_count - 1);
    }
    if !text.is_empty() {
        let style = snapshot
            .paragraphs
            .first()
            .and_then(|paragraph| paragraph.runs.first())
            .map(|run| run.style.clone())
            .unwrap_or_default();
        crate::story::insert_styled_text(
            &story,
            txn,
            0,
            text,
            &style,
            false,
            east_asian.as_deref(),
        );
    }
    let copied = snapshot_story(&story, txn, public)?;
    Ok(copied.paragraphs.first().map_or_else(
        || format!("para:{public}:0"),
        |paragraph| paragraph.id.clone(),
    ))
}

/// Gives a new cell the fill and borders an edit set on the cell it copies.
fn copy_cell_format(
    cells: &MapRef,
    txn: &mut TransactionMut<'_>,
    donor: &LiveCell,
    row: &str,
    column: &str,
) {
    if let Some(fill) = &donor.fill
        && let Ok(json) = serde_json::to_string(fill)
    {
        set_cell(cells, txn, row, column, FILL, json);
    }
    write_borders(cells, txn, donor, row, column);
}

/// Writes the borders `cell` sets or removes onto the cell at `row`, `column`.
fn write_borders(
    cells: &MapRef,
    txn: &mut TransactionMut<'_>,
    cell: &LiveCell,
    row: &str,
    column: &str,
) {
    for (side, (key, border)) in BORDER_KEYS
        .iter()
        .zip([
            &cell.borders.left,
            &cell.borders.top,
            &cell.borders.right,
            &cell.borders.bottom,
        ])
        .enumerate()
    {
        if cell.cleared[side] {
            set_cell(cells, txn, row, column, key, CLEARED_BORDER);
        } else if let Some(border) = border
            && let Ok(json) = serde_json::to_string(border)
        {
            set_cell(cells, txn, row, column, key, json);
        }
    }
}

/// Gives a new cell's side the border an inside edge of its donor has, or none when the donor
/// has no inside edge across that axis, so an outside border is not copied inside the table.
fn write_inside_border(
    cells: &MapRef,
    txn: &mut TransactionMut<'_>,
    border: Option<&ShapeOutline>,
    row: &str,
    column: &str,
    side: usize,
) {
    match border.and_then(|border| serde_json::to_string(border).ok()) {
        Some(json) => set_cell(cells, txn, row, column, BORDER_KEYS[side], json),
        None => set_cell(cells, txn, row, column, BORDER_KEYS[side], CLEARED_BORDER),
    }
}

fn next_table_id(session: &DeckSession, prefix: char) -> String {
    let id = session.next_id("t");
    let mut parts = id.rsplit(':');
    let counter = parts.next().unwrap_or_default();
    let client = parts.next().unwrap_or_default();
    format!("{prefix}{client}-{counter}")
}

impl DeckSession {
    pub fn insert_table_row(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
    ) -> EditResult<TableReceipt> {
        self.structure_edit(
            context,
            slide_id,
            shape_id,
            TableEdit::InsertRow,
            index,
            position,
            cells,
            TableColumnWidth::Split,
            true,
        )
        .map(|receipt| receipt.expect("applied"))
    }

    pub fn delete_table_row(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
    ) -> EditResult<TableReceipt> {
        self.structure_edit(
            context,
            slide_id,
            shape_id,
            TableEdit::DeleteRow,
            index,
            TableInsertPosition::After,
            &[],
            TableColumnWidth::Split,
            true,
        )
        .map(|receipt| receipt.expect("applied"))
    }

    pub fn insert_table_column(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
    ) -> EditResult<TableReceipt> {
        self.insert_table_column_with_width(
            context,
            slide_id,
            shape_id,
            index,
            position,
            cells,
            TableColumnWidth::Split,
        )
    }

    #[allow(clippy::too_many_arguments)]
    pub fn insert_table_column_with_width(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
        width: TableColumnWidth,
    ) -> EditResult<TableReceipt> {
        self.structure_edit(
            context,
            slide_id,
            shape_id,
            TableEdit::InsertColumn,
            index,
            position,
            cells,
            width,
            true,
        )
        .map(|receipt| receipt.expect("applied"))
    }

    pub fn delete_table_column(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        index: u32,
    ) -> EditResult<TableReceipt> {
        self.structure_edit(
            context,
            slide_id,
            shape_id,
            TableEdit::DeleteColumn,
            index,
            TableInsertPosition::After,
            &[],
            TableColumnWidth::Split,
            true,
        )
        .map(|receipt| receipt.expect("applied"))
    }

    /// Runs every check of a table structure edit without changing the deck.
    pub fn check_table_edit(
        &self,
        edit: TableEdit,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
    ) -> EditResult<()> {
        self.check_table_edit_with_width(
            edit,
            slide_id,
            shape_id,
            index,
            position,
            cells,
            TableColumnWidth::Split,
        )
    }

    #[allow(clippy::too_many_arguments)]
    pub fn check_table_edit_with_width(
        &self,
        edit: TableEdit,
        slide_id: &str,
        shape_id: &str,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
        width: TableColumnWidth,
    ) -> EditResult<()> {
        self.structure_edit(
            &EditCtx::local("check"),
            slide_id,
            shape_id,
            edit,
            index,
            position,
            cells,
            width,
            false,
        )
        .map(|_| ())
    }

    #[allow(clippy::too_many_arguments)]
    fn structure_edit(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        edit: TableEdit,
        index: u32,
        position: TableInsertPosition,
        cells: &[String],
        width_mode: TableColumnWidth,
        apply: bool,
    ) -> EditResult<Option<TableReceipt>> {
        let (located, theme) = {
            let txn = self.doc.transact();
            (
                locate(&txn, slide_id, shape_id)?,
                slide_theme_of(self, &txn, slide_id)?,
            )
        };
        let rows = located.live.rows.len();
        let columns = located.live.columns.len();
        let row_axis = matches!(edit, TableEdit::InsertRow | TableEdit::DeleteRow);
        let length = if row_axis { rows } else { columns };
        let field = if row_axis { "row" } else { "column" };
        let index = index as usize;
        if index >= length {
            return Err(invalid(format!(
                "{field} index {index} is out of range; valid range is 0..{}",
                length - 1
            )));
        }
        let inserting = matches!(edit, TableEdit::InsertRow | TableEdit::InsertColumn);
        if inserting {
            let count = if row_axis { columns } else { rows };
            if cells.len() > count {
                return Err(invalid(format!(
                    "cells has {} entries; supply at most {count}",
                    cells.len()
                )));
            }
            for text in cells {
                validate_cell_text(text)?;
            }
            if rows
                .saturating_add(1)
                .saturating_mul(columns.saturating_add(1))
                > MAX_TABLE_CELLS
            {
                return Err(invalid("table would exceed the 100000-cell edit limit"));
            }
            if !row_axis
                && width_mode == TableColumnWidth::Split
                && located.live.columns[index].width < 2
            {
                return Err(invalid("column width must be at least 2 EMU to split it"));
            }
            let donors: Vec<usize> = if row_axis {
                (0..columns).map(|c| index * columns + c).collect()
            } else {
                (0..rows).map(|r| r * columns + index).collect()
            };
            for donor in donors {
                let (r, c) = (donor / columns, donor % columns);
                let template = located
                    .template
                    .rows
                    .get(located.live.rows[r].template)
                    .and_then(|row| row.cells.get(located.live.columns[c].template));
                if template.is_some_and(|cell| {
                    cell.text
                        .paragraphs
                        .iter()
                        .flat_map(|p| &p.runs)
                        .any(|run| run.field_id.is_some() || run.field_type.is_some())
                }) {
                    return Err(invalid(
                        "cannot copy a template cell containing text fields",
                    ));
                }
            }
        } else if length == 1 {
            return Err(invalid(format!("cannot delete the last {field}")));
        }
        if !apply {
            return Ok(None);
        }
        let receipt = self.with_undo_capture(|| {
            let mut txn = self.transact_for(context);
            let stories = required_map(&txn, STORIES)?;
            let receipt = match edit {
                TableEdit::InsertRow => self.insert_row(
                    &mut txn, &stories, &located, slide_id, shape_id, index, position, cells,
                    &theme,
                )?,
                TableEdit::InsertColumn => self.insert_column(
                    &mut txn, &stories, &located, slide_id, shape_id, index, position, cells,
                    width_mode, &theme,
                )?,
                TableEdit::DeleteRow => delete_line(
                    &mut txn, &stories, &located, slide_id, shape_id, index, true,
                )?,
                TableEdit::DeleteColumn => delete_line(
                    &mut txn, &stories, &located, slide_id, shape_id, index, false,
                )?,
            };
            Ok(receipt)
        })?;
        Ok(Some(receipt))
    }

    #[allow(clippy::too_many_arguments)]
    fn insert_row(
        &self,
        txn: &mut TransactionMut<'_>,
        stories: &MapRef,
        located: &Located,
        slide_id: &str,
        shape_id: &str,
        index: usize,
        position: TableInsertPosition,
        cells: &[String],
        theme: &ooxml_drawingml::Theme,
    ) -> EditResult<TableReceipt> {
        let live = &located.live;
        let donor = &live.rows[index];
        let id = next_table_id(self, 'r');
        let row_ids = id_array(&located.shape, txn, ROW_IDS)
            .ok_or_else(|| invalid("table rows are missing"))?;
        let anchor =
            index_of(&row_ids, txn, &donor.id).ok_or_else(|| invalid("table row is missing"))?;
        let at = anchor + u32::from(position == TableInsertPosition::After);
        row_ids.insert(txn, at, id.as_str());
        let row_maps = child_map(&located.shape, txn, ROWS)
            .ok_or_else(|| invalid("table rows are missing"))?;
        insert_row_map(
            &row_maps,
            txn,
            &LiveRow {
                id: id.clone(),
                height: donor.height,
                template: donor.template,
                source: donor.source,
                copied: true,
            },
        );
        let cell_maps = located.cells_map(txn);
        let mut refs = Vec::new();
        for (c, column) in live.columns.iter().enumerate() {
            let donor_story = story_id(shape_id, &donor.id, &column.id);
            let public = story_id(shape_id, &id, &column.id);
            let body = located
                .template
                .rows
                .get(donor.template)
                .and_then(|row| row.cells.get(column.template))
                .map(|cell| &cell.text);
            refs.push(copy_cell_story(
                txn,
                stories,
                &donor_story,
                body,
                theme,
                &public,
                cells.get(c).map_or("", String::as_str),
            )?);
            if let Some(cell) = live.cell(index, c) {
                copy_cell_format(&cell_maps, txn, cell, &id, &column.id);
                if cell.merge_rows.len() <= 1
                    && cell.merge_columns.len() > 1
                    && located.view.origins[index][c] == (index, c)
                {
                    write_merge(
                        &cell_maps,
                        txn,
                        &id,
                        &column.id,
                        std::slice::from_ref(&id),
                        &cell.merge_columns,
                        false,
                    );
                }
            }
            let drawn = &located.view.table.rows[index].cells[c].borders;
            let rows = live.rows.len();
            match position {
                TableInsertPosition::After if index == 0 => {
                    let inside = (rows > 1).then_some(drawn.bottom.as_ref()).flatten();
                    write_inside_border(&cell_maps, txn, inside, &id, &column.id, 1);
                }
                TableInsertPosition::Before if index + 1 == rows => {
                    let inside = (rows > 1).then_some(drawn.top.as_ref()).flatten();
                    write_inside_border(&cell_maps, txn, inside, &id, &column.id, 3);
                }
                _ => {}
            }
        }
        Ok(TableReceipt {
            row_count: live.rows.len() + 1,
            new_cell_refs: refs,
            ..located.receipt(slide_id, shape_id)
        })
    }

    #[allow(clippy::too_many_arguments)]
    fn insert_column(
        &self,
        txn: &mut TransactionMut<'_>,
        stories: &MapRef,
        located: &Located,
        slide_id: &str,
        shape_id: &str,
        index: usize,
        position: TableInsertPosition,
        cells: &[String],
        width_mode: TableColumnWidth,
        theme: &ooxml_drawingml::Theme,
    ) -> EditResult<TableReceipt> {
        let live = &located.live;
        let donor = &live.columns[index];
        let id = next_table_id(self, 'c');
        let column_ids = id_array(&located.shape, txn, COLUMN_IDS)
            .ok_or_else(|| invalid("table columns are missing"))?;
        let anchor = index_of(&column_ids, txn, &donor.id)
            .ok_or_else(|| invalid("table column is missing"))?;
        let at = anchor + u32::from(position == TableInsertPosition::After);
        column_ids.insert(txn, at, id.as_str());
        let column_maps = child_map(&located.shape, txn, COLUMNS)
            .ok_or_else(|| invalid("table columns are missing"))?;
        let width = match width_mode {
            TableColumnWidth::Split => {
                let kept = donor.width - donor.width / 2;
                if let Some(map) = child_map(&column_maps, txn, &donor.id) {
                    map.insert(txn, "width", kept as f64);
                }
                donor.width / 2
            }
            TableColumnWidth::Copy => donor.width,
        };
        insert_column_map(
            &column_maps,
            txn,
            &LiveColumn {
                id: id.clone(),
                width,
                template: donor.template,
                source: donor.source,
                copied: true,
            },
        );
        let cell_maps = located.cells_map(txn);
        let mut refs = Vec::new();
        for (r, row) in live.rows.iter().enumerate() {
            let donor_story = story_id(shape_id, &row.id, &donor.id);
            let public = story_id(shape_id, &row.id, &id);
            let body = located
                .template
                .rows
                .get(row.template)
                .and_then(|row| row.cells.get(donor.template))
                .map(|cell| &cell.text);
            refs.push(copy_cell_story(
                txn,
                stories,
                &donor_story,
                body,
                theme,
                &public,
                cells.get(r).map_or("", String::as_str),
            )?);
            if let Some(cell) = live.cell(r, index) {
                copy_cell_format(&cell_maps, txn, cell, &row.id, &id);
                if cell.merge_columns.len() <= 1
                    && cell.merge_rows.len() > 1
                    && located.view.origins[r][index] == (r, index)
                {
                    write_merge(
                        &cell_maps,
                        txn,
                        &row.id,
                        &id,
                        &cell.merge_rows,
                        std::slice::from_ref(&id),
                        false,
                    );
                }
            }
            let drawn = &located.view.table.rows[r].cells[index].borders;
            let columns = live.columns.len();
            match position {
                TableInsertPosition::After if index == 0 => {
                    let inside = (columns > 1).then_some(drawn.right.as_ref()).flatten();
                    write_inside_border(&cell_maps, txn, inside, &row.id, &id, 0);
                }
                TableInsertPosition::Before if index + 1 == columns => {
                    let inside = (columns > 1).then_some(drawn.left.as_ref()).flatten();
                    write_inside_border(&cell_maps, txn, inside, &row.id, &id, 2);
                }
                _ => {}
            }
        }
        if width_mode == TableColumnWidth::Copy {
            checked_sum(
                live.columns
                    .iter()
                    .map(|column| column.width)
                    .chain([width]),
            )?;
            if let Some(base) = map_number(&located.shape, txn, BASE_WIDTH) {
                located.shape.insert(txn, "width", base);
            }
        }
        Ok(TableReceipt {
            column_count: live.columns.len() + 1,
            new_cell_refs: refs,
            ..located.receipt(slide_id, shape_id)
        })
    }

    pub fn add_table(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &TableDraft,
    ) -> EditResult<ShapeReceipt> {
        if draft.rows == 0
            || draft.columns == 0
            || draft.rows > MAX_NEW_TABLE_SIDE
            || draft.columns > MAX_NEW_TABLE_SIDE
        {
            return Err(invalid(format!(
                "a new table has 1 to {MAX_NEW_TABLE_SIDE} rows and columns"
            )));
        }
        if draft.cells.len() > draft.rows as usize
            || draft
                .cells
                .iter()
                .any(|row| row.len() > draft.columns as usize)
        {
            return Err(invalid("cells must fit the table's rows and columns"));
        }
        for text in draft.cells.iter().flatten() {
            validate_cell_text(text)?;
        }
        let name = draft.name.clone().unwrap_or_else(|| "Table".to_owned());
        crate::model::validate_xml_text(&name)?;
        let (rows, columns) = (draft.rows as usize, draft.columns as usize);
        let rect = match draft.rect {
            Some(rect) => rect,
            None => {
                let size = self.package().presentation.width_emu.max(1);
                let height = self.package().presentation.height_emu.max(1);
                let width = (size * 2 / 3).max(columns as i64 * 2);
                let table_height = DEFAULT_ROW_HEIGHT * rows as i64;
                ShapeRect {
                    x: (size - width) / 2,
                    y: ((height - table_height) / 2).max(0),
                    width,
                    height: table_height,
                }
            }
        };
        crate::deck::validate_rect(rect)?;
        if rect.width < columns as i64 || rect.height < rows as i64 {
            return Err(invalid("the table is too small for its cells"));
        }
        let column_width = rect.width / columns as i64;
        let row_height = rect.height / rows as i64;
        let mut grid = vec![column_width; columns];
        grid[columns - 1] += rect.width - column_width * columns as i64;
        let template = Table {
            grid: grid.clone(),
            properties: TableProperties {
                first_row: true,
                band_row: true,
                style_id: Some(DEFAULT_TABLE_STYLE.to_owned()),
                ..TableProperties::default()
            },
            rows: (0..rows)
                .map(|_| TableRow {
                    height: row_height,
                    cells: vec![TableCell::default(); columns],
                })
                .collect(),
        };
        let live = LiveTable {
            rows: (0..rows)
                .map(|index| LiveRow {
                    id: index.to_string(),
                    height: row_height,
                    template: index,
                    source: None,
                    copied: false,
                })
                .collect(),
            columns: grid
                .iter()
                .enumerate()
                .map(|(index, width)| LiveColumn {
                    id: index.to_string(),
                    width: *width,
                    template: index,
                    source: None,
                    copied: false,
                })
                .collect(),
            ..LiveTable::default()
        };
        let graphic = serde_json::to_string(&GraphicFrameData::Table(template))
            .map_err(|error| EditError::Json(error.to_string()))?;
        let (order, index, shapes, stories) = {
            let txn = self.doc.transact();
            let slide = slide_ref(&txn, slide_id)?;
            let order = crate::deck::slide_shape_order(&slide, &txn)?;
            let index = order.len(&txn);
            (
                order,
                index,
                required_map(&txn, SHAPES)?,
                required_map(&txn, STORIES)?,
            )
        };
        let shape_id = self.next_id("shape");
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
        shape.insert(&mut txn, "id", shape_id.as_str());
        shape.insert(&mut txn, "sourceId", 0_f64);
        shape.insert(&mut txn, "kind", "graphicFrame");
        shape.insert(&mut txn, "name", name.as_str());
        shape.insert(&mut txn, "x", rect.x as f64);
        shape.insert(&mut txn, "y", rect.y as f64);
        shape.insert(&mut txn, "width", rect.width as f64);
        shape.insert(&mut txn, "height", rect.height as f64);
        shape.insert(&mut txn, "rotationDeg", 0_f64);
        shape.insert(&mut txn, "flipH", false);
        shape.insert(&mut txn, "flipV", false);
        shape.insert(&mut txn, "geometry", "rect");
        shape.insert(&mut txn, "graphicJson", graphic);
        shape.insert(&mut txn, "children", string_array(&[]));
        write_live_table(&shape, &mut txn, &live);
        for row in &live.rows {
            for column in &live.columns {
                let public = story_id(&shape_id, &row.id, &column.id);
                let text = draft
                    .cells
                    .get(row.template)
                    .and_then(|cells| cells.get(column.template))
                    .map_or("", String::as_str);
                crate::story::seed_plain_story(
                    &stories,
                    &mut txn,
                    &public,
                    &format!("para:{public}:0"),
                    text,
                    &crate::TextStyle::default(),
                );
            }
        }
        order.push_back(&mut txn, shape_id.as_str());
        drop(txn);
        self.automatic_undo_barrier();
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            index,
        })
    }

    pub fn set_table_cell_fill(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        range: TableCellRange,
        color: Option<&str>,
    ) -> EditResult<TableReceipt> {
        let json = fill_json(color)?;
        self.with_undo_capture(|| {
            let mut txn = self.transact_for(context);
            let located = locate(&txn, slide_id, shape_id)?;
            let (r0, c0, r1, c1) = located.expand(range)?;
            let cells = located.cells_map(&mut txn);
            for r in r0..=r1 {
                for c in c0..=c1 {
                    set_cell(
                        &cells,
                        &mut txn,
                        &located.live.rows[r].id,
                        &located.live.columns[c].id,
                        FILL,
                        json.as_str(),
                    );
                }
            }
            Ok(located.receipt(slide_id, shape_id))
        })
    }

    pub fn set_table_cell_borders(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        range: TableCellRange,
        draft: &TableBorderDraft,
    ) -> EditResult<TableReceipt> {
        let json = serde_json::to_string(&border_outline(draft)?)
            .map_err(|error| EditError::Json(error.to_string()))?;
        self.with_undo_capture(|| {
            let mut txn = self.transact_for(context);
            let located = locate(&txn, slide_id, shape_id)?;
            let (r0, c0, r1, c1) = located.expand(range)?;
            let sides = border_sides(&located, (r0, c0, r1, c1), draft.edges);
            let cells = located.cells_map(&mut txn);
            for (r, c, side) in sides {
                let (or, oc) = located.view.origins[r][c];
                set_cell(
                    &cells,
                    &mut txn,
                    &located.live.rows[or].id,
                    &located.live.columns[oc].id,
                    BORDER_KEYS[side],
                    json.as_str(),
                );
            }
            Ok(located.receipt(slide_id, shape_id))
        })
    }

    /// Merges `range`, grown to whole merges, copying the text of the cells it covers after the
    /// first cell's. Covered cells keep their own text, hidden while the merge holds, so a merge
    /// that a concurrent edit undoes leaves every cell's text where it was.
    pub fn merge_table_cells(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        range: TableCellRange,
    ) -> EditResult<TableReceipt> {
        let located = {
            let txn = self.doc.transact();
            locate(&txn, slide_id, shape_id)?
        };
        let (r0, c0, r1, c1) = merge_bounds(&located, range)?;
        let live = &located.live;
        let columns = located.view.columns();
        let origin_id = located.view.story_ids[r0 * columns + c0].clone();
        self.with_undo_capture(|| {
            let mut moved = Vec::new();
            for r in r0..=r1 {
                for c in c0..=c1 {
                    let index = r * columns + c;
                    if (r, c) == (r0, c0) || located.view.hidden[index] {
                        continue;
                    }
                    let Ok(story) = self.story(&located.view.story_ids[index]) else {
                        continue;
                    };
                    if !story.plain_text().is_empty() {
                        moved.extend(story.paragraphs.iter().map(paragraph_draft));
                    }
                }
            }
            if !moved.is_empty() {
                self.ensure_cell_story(context, &origin_id)?;
                let origin = self.story(&origin_id)?;
                let mut paragraphs: Vec<_> = if origin.plain_text().is_empty() {
                    Vec::new()
                } else {
                    origin.paragraphs.iter().map(paragraph_draft).collect()
                };
                paragraphs.extend(moved);
                self.write_story_paragraphs(context, &origin_id, &paragraphs, false)?;
            }
            let mut txn = self.transact_for(context);
            let cells = located.cells_map(&mut txn);
            for r in r0..=r1 {
                for c in c0..=c1 {
                    if (r, c) != (r0, c0) {
                        write_merge(
                            &cells,
                            &mut txn,
                            &live.rows[r].id,
                            &live.columns[c].id,
                            &[],
                            &[],
                            false,
                        );
                    }
                }
            }
            let rows: Vec<String> = live.rows[r0..=r1]
                .iter()
                .map(|row| row.id.clone())
                .collect();
            let merged: Vec<String> = live.columns[c0..=c1]
                .iter()
                .map(|column| column.id.clone())
                .collect();
            write_merge(
                &cells,
                &mut txn,
                &live.rows[r0].id,
                &live.columns[c0].id,
                &rows,
                &merged,
                true,
            );
            Ok(())
        })?;
        Ok(located.receipt(slide_id, shape_id))
    }

    /// Splits the merge covering `row`, `column`; the cells it covered come back empty, their
    /// text staying in the first cell.
    pub fn split_table_cell(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        row: u32,
        column: u32,
    ) -> EditResult<TableReceipt> {
        let located = {
            let txn = self.doc.transact();
            locate(&txn, slide_id, shape_id)?
        };
        let (or, oc) = split_origin(&located, row, column)?;
        let (row_span, column_span) = located.view.spans(or, oc);
        let columns = located.view.columns();
        self.with_undo_capture(|| {
            for r in or..or + row_span {
                for c in oc..oc + column_span {
                    let index = r * columns + c;
                    if !located.view.hidden[index] {
                        continue;
                    }
                    let id = &located.view.story_ids[index];
                    if self
                        .story(id)
                        .is_ok_and(|story| !story.plain_text().is_empty())
                    {
                        self.write_story_paragraphs(
                            context,
                            id,
                            &[crate::TextParagraphDraft {
                                alignment: None,
                                bullet: None,
                                runs: Vec::new(),
                            }],
                            false,
                        )?;
                    }
                }
            }
            let mut txn = self.transact_for(context);
            let cells = located.cells_map(&mut txn);
            write_merge(
                &cells,
                &mut txn,
                &located.live.rows[or].id,
                &located.live.columns[oc].id,
                &[],
                &[],
                false,
            );
            Ok(located.receipt(slide_id, shape_id))
        })
    }

    pub fn distribute_table(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        axis: TableAxis,
        range: Option<TableCellRange>,
    ) -> EditResult<TableReceipt> {
        self.with_undo_capture(|| {
            let mut txn = self.transact_for(context);
            let located = locate(&txn, slide_id, shape_id)?;
            let (first, last) = distributed_lines(&located, axis, range)?;
            let (key, list, ids, values): (&str, &str, Vec<&str>, Vec<i64>) = match axis {
                TableAxis::Rows => (
                    "height",
                    ROWS,
                    located.live.rows[first..=last]
                        .iter()
                        .map(|row| row.id.as_str())
                        .collect(),
                    located.live.rows[first..=last]
                        .iter()
                        .map(|row| row.height)
                        .collect(),
                ),
                TableAxis::Columns => (
                    "width",
                    COLUMNS,
                    located.live.columns[first..=last]
                        .iter()
                        .map(|column| column.id.as_str())
                        .collect(),
                    located.live.columns[first..=last]
                        .iter()
                        .map(|column| column.width)
                        .collect(),
                ),
            };
            let total = checked_sum(values.into_iter())?;
            let share = total / ids.len() as i64;
            let maps = child_map(&located.shape, &txn, list)
                .ok_or_else(|| invalid("table lines are missing"))?;
            for (index, id) in ids.iter().enumerate() {
                let value = if index + 1 == ids.len() {
                    total - share * (ids.len() as i64 - 1)
                } else {
                    share
                };
                if let Some(map) = child_map(&maps, &txn, id) {
                    map.insert(&mut txn, key, value as f64);
                }
            }
            Ok(located.receipt(slide_id, shape_id))
        })
    }

    pub fn set_table_style_options(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        options: &TableStyleOptions,
    ) -> EditResult<TableReceipt> {
        check_style_options(options)?;
        self.with_undo_capture(|| {
            let mut txn = self.transact_for(context);
            let located = locate(&txn, slide_id, shape_id)?;
            for (key, value) in STYLE_KEYS.iter().zip(options.values()) {
                if let Some(value) = value {
                    located.shape.insert(&mut txn, *key, value);
                }
            }
            Ok(located.receipt(slide_id, shape_id))
        })
    }

    /// Checks a cell step against the table as it stands, as the operation will, without
    /// writing anything.
    pub(crate) fn check_table_cells(
        &self,
        slide_id: &str,
        shape_id: &str,
        check: TableCheck<'_>,
    ) -> EditResult<()> {
        let txn = self.doc.transact();
        let located = locate(&txn, slide_id, shape_id)?;
        match check {
            TableCheck::Fill(range, color) => {
                fill_json(color)?;
                located.expand(range)?;
            }
            TableCheck::Borders(range, draft) => {
                border_outline(draft)?;
                located.expand(range)?;
            }
            TableCheck::Merge(range) => {
                merge_bounds(&located, range)?;
            }
            TableCheck::Split(row, column) => {
                split_origin(&located, row, column)?;
            }
            TableCheck::Distribute(axis, range) => {
                distributed_lines(&located, axis, range)?;
            }
            TableCheck::Style(options) => check_style_options(options)?,
        }
        Ok(())
    }

    /// Writes the empty story of a live cell no edit has written yet, so text can go in it.
    pub(crate) fn ensure_cell_story(&self, context: &EditCtx, story_id: &str) -> EditResult<()> {
        let Some((shape_id, _, _)) = parse_cell_story(story_id) else {
            return Ok(());
        };
        let (stories, key) = {
            let txn = self.doc.transact();
            let Ok(shape) = shape_ref(&txn, shape_id) else {
                return Ok(());
            };
            if !shape_owns_story(&shape, &txn, story_id) || story_ref(&txn, story_id).is_ok() {
                return Ok(());
            }
            (required_map(&txn, STORIES)?, storage_key(&txn, story_id)?)
        };
        let mut txn = self.transact_for(context);
        crate::story::seed_plain_story(
            &stories,
            &mut txn,
            &key,
            &format!("para:{key}:0"),
            "",
            &crate::TextStyle::default(),
        );
        Ok(())
    }
}

/// A cell step [`DeckSession::check_table_cells`] checks.
pub(crate) enum TableCheck<'a> {
    Fill(TableCellRange, Option<&'a str>),
    Borders(TableCellRange, &'a TableBorderDraft),
    Merge(TableCellRange),
    Split(u32, u32),
    Distribute(TableAxis, Option<TableCellRange>),
    Style(&'a TableStyleOptions),
}

fn fill_json(color: Option<&str>) -> EditResult<String> {
    let fill = crate::deck::shape_fill(color)?;
    serde_json::to_string(&fill).map_err(|error| EditError::Json(error.to_string()))
}

fn border_outline(draft: &TableBorderDraft) -> EditResult<ShapeOutline> {
    if draft.edges == TableBorderEdges::None {
        return Ok(ShapeOutline::default());
    }
    if let Some(width) = draft.width_pt
        && (!width.is_finite() || !(0.0..=1_000.0).contains(&width))
    {
        return Err(invalid(format!(
            "border width {width}pt is outside the safe range"
        )));
    }
    Ok(ShapeOutline {
        width: Some(draft.width_pt.unwrap_or(1.0) * EMU_PER_POINT),
        color: Some(crate::deck::color_value(
            draft.color.as_deref().unwrap_or("#000000"),
        )?),
        ..ShapeOutline::default()
    })
}

/// The cell sides a border edit on `bounds` writes: each cell's own side, and the facing side
/// of the cell beyond an outer edge.
fn border_sides(
    located: &Located,
    (r0, c0, r1, c1): (usize, usize, usize, usize),
    edges: TableBorderEdges,
) -> Vec<(usize, usize, usize)> {
    let rows = located.view.rows();
    let columns = located.view.columns();
    let mut sides: Vec<(usize, usize, usize)> = Vec::new();
    let wants = |outer: bool, horizontal: bool, side: usize| -> bool {
        match edges {
            TableBorderEdges::All | TableBorderEdges::None => true,
            TableBorderEdges::Outside => outer,
            TableBorderEdges::Inside => !outer,
            TableBorderEdges::InsideHorizontal => !outer && horizontal,
            TableBorderEdges::InsideVertical => !outer && !horizontal,
            TableBorderEdges::Left => outer && side == 0,
            TableBorderEdges::Top => outer && side == 1,
            TableBorderEdges::Right => outer && side == 2,
            TableBorderEdges::Bottom => outer && side == 3,
        }
    };
    for r in r0..=r1 {
        for c in c0..=c1 {
            if located.view.origins[r][c] != (r, c) {
                continue;
            }
            let (row_span, column_span) = located.view.spans(r, c);
            let last_row = r + row_span - 1;
            let last_column = c + column_span - 1;
            for (side, outer, horizontal) in [
                (0, c == c0, false),
                (1, r == r0, true),
                (2, last_column == c1, false),
                (3, last_row == r1, true),
            ] {
                if !wants(outer, horizontal, side) {
                    continue;
                }
                sides.push((r, c, side));
                if outer {
                    match side {
                        0 if c > 0 => {
                            for rr in r..=last_row {
                                sides.push((rr, c - 1, 2));
                            }
                        }
                        1 if r > 0 => {
                            for cc in c..=last_column {
                                sides.push((r - 1, cc, 3));
                            }
                        }
                        2 if last_column + 1 < columns => {
                            for rr in r..=last_row {
                                sides.push((rr, last_column + 1, 0));
                            }
                        }
                        3 if last_row + 1 < rows => {
                            for cc in c..=last_column {
                                sides.push((last_row + 1, cc, 1));
                            }
                        }
                        _ => {}
                    }
                }
            }
        }
    }
    sides
}

fn merge_bounds(
    located: &Located,
    range: TableCellRange,
) -> EditResult<(usize, usize, usize, usize)> {
    let bounds = located.expand(range)?;
    if (bounds.0, bounds.1) == (bounds.2, bounds.3) {
        return Err(invalid("select more than one cell to merge"));
    }
    Ok(bounds)
}

/// The first cell of the merge that covers `row`, `column`.
fn split_origin(located: &Located, row: u32, column: u32) -> EditResult<(usize, usize)> {
    let (row, column) = (row as usize, column as usize);
    if row >= located.view.rows() || column >= located.view.columns() {
        return Err(invalid("cell is outside the table"));
    }
    let (or, oc) = located.view.origins[row][column];
    if located.view.spans(or, oc) == (1, 1) {
        return Err(invalid("the cell is not merged"));
    }
    Ok((or, oc))
}

/// The first and last row or column a distribution evens out.
fn distributed_lines(
    located: &Located,
    axis: TableAxis,
    range: Option<TableCellRange>,
) -> EditResult<(usize, usize)> {
    let (r0, c0, r1, c1) = match range {
        Some(range) => located.expand(range)?,
        None => (0, 0, located.view.rows() - 1, located.view.columns() - 1),
    };
    let lines = match axis {
        TableAxis::Rows => (r0, r1),
        TableAxis::Columns => (c0, c1),
    };
    if lines.0 == lines.1 {
        return Err(invalid("select at least two rows or columns to distribute"));
    }
    Ok(lines)
}

fn check_style_options(options: &TableStyleOptions) -> EditResult<()> {
    if options.values().iter().all(Option::is_none) {
        return Err(invalid("name at least one table style option"));
    }
    Ok(())
}

fn paragraph_draft(paragraph: &crate::ParagraphSnapshot) -> crate::TextParagraphDraft {
    crate::TextParagraphDraft {
        alignment: paragraph.alignment.clone(),
        bullet: None,
        runs: paragraph
            .runs
            .iter()
            .filter(|run| !run.text.is_empty())
            .map(|run| crate::TextRunDraft {
                text: run.text.clone(),
                style: run.style.clone(),
            })
            .collect(),
    }
}

/// Deletes the row or column at `index`, its cells and their stories; a merge whose first row
/// or column goes moves to the next one it covers.
fn delete_line(
    txn: &mut TransactionMut<'_>,
    stories: &MapRef,
    located: &Located,
    slide_id: &str,
    shape_id: &str,
    index: usize,
    row_axis: bool,
) -> EditResult<TableReceipt> {
    let live = &located.live;
    let (ids_key, maps_key) = if row_axis {
        (ROW_IDS, ROWS)
    } else {
        (COLUMN_IDS, COLUMNS)
    };
    let id = if row_axis {
        live.rows[index].id.clone()
    } else {
        live.columns[index].id.clone()
    };
    let array =
        id_array(&located.shape, txn, ids_key).ok_or_else(|| invalid("table is missing"))?;
    while let Some(at) = index_of(&array, txn, &id) {
        array.remove(txn, at);
    }
    if let Some(maps) = child_map(&located.shape, txn, maps_key) {
        maps.remove(txn, &id);
    }
    let cells = located.cells_map(txn);
    let (gone_rows, gone_columns): (HashSet<&str>, HashSet<&str>) = if row_axis {
        (HashSet::from([id.as_str()]), HashSet::new())
    } else {
        (HashSet::new(), HashSet::from([id.as_str()]))
    };
    remove_cells(&cells, txn, &gone_rows, &gone_columns);
    let others = if row_axis {
        live.columns.len()
    } else {
        live.rows.len()
    };
    let width = live.columns.len();
    for other in 0..others {
        let (r, c) = if row_axis {
            (index, other)
        } else {
            (other, index)
        };
        let key = located.view.storage_keys[r * width + c].clone();
        let origin = located.view.origins[r][c] == (r, c);
        let (row_span, column_span) = if origin {
            located.view.spans(r, c)
        } else {
            (1, 1)
        };
        let continues = if row_axis {
            row_span > 1
        } else {
            column_span > 1
        };
        if !continues && stories.get(txn, &key).is_some() {
            stories.remove(txn, &key);
        }
        if !origin {
            continue;
        }
        let rows: Vec<String> = live.rows[r..r + row_span]
            .iter()
            .map(|row| row.id.clone())
            .filter(|row| !row_axis || *row != id)
            .collect();
        let columns: Vec<String> = live.columns[c..c + column_span]
            .iter()
            .map(|column| column.id.clone())
            .filter(|column| row_axis || *column != id)
            .collect();
        let (Some(next_row), Some(next_column)) = (rows.first(), columns.first()) else {
            continue;
        };
        if continues {
            let (next_r, next_c) = if row_axis { (r + 1, c) } else { (r, c + 1) };
            let replaced = &located.view.storage_keys[next_r * width + next_c];
            if *replaced != key && stories.get(txn, replaced).is_some() {
                stories.remove(txn, replaced);
            }
            set_cell(&cells, txn, next_row, next_column, STORY, key.as_str());
        }
        let moved = live.cell(r, c).is_some_and(|cell| cell.moved);
        write_merge(&cells, txn, next_row, next_column, &rows, &columns, moved);
    }
    Ok(TableReceipt {
        row_count: live.rows.len() - usize::from(row_axis),
        column_count: live.columns.len() - usize::from(!row_axis),
        ..located.receipt(slide_id, shape_id)
    })
}

/// What carrying one positional 2.7 table into the live model writes.
pub(crate) struct TableMigration {
    live: LiveTable,
    template_edited: bool,
}

impl TableMigration {
    /// The migration as text, equal on every replica that reads the same table.
    pub(crate) fn fingerprint(&self) -> String {
        let mut cells: Vec<_> = self.live.cells.iter().collect();
        cells.sort_by(|a, b| a.0.cmp(b.0));
        format!(
            "{:?}|{:?}|{cells:?}|{:?}|{}",
            self.live.rows, self.live.columns, self.live.style, self.template_edited
        )
    }
}

/// Plans carrying a positional 2.7 table into the live model: its current rows and columns
/// get ids and its cells keep the stories they had. A stored structure that does not fit the
/// table's grid is set aside and the table is rebuilt from its grid, so opening never fails on it.
pub(crate) fn plan_positional_migration<T: ReadTxn>(
    shape: &MapRef,
    txn: &T,
    stories: &MapRef,
) -> EditResult<Option<TableMigration>> {
    if is_live(shape, txn) {
        return Ok(None);
    }
    let Some(table) = template_table(shape, txn)? else {
        return Ok(None);
    };
    if !is_live_candidate(&table) {
        return Ok(None);
    }
    let shape_id = map_string(shape, txn, "id").unwrap_or_default();
    let stored = map_string(shape, txn, "tableStructureJson").is_some();
    let columns = table.grid.len();
    let cells = table.rows.len() * columns;
    let structure = optional_json::<LegacyStructure, _>(shape, txn, "tableStructureJson")
        .ok()
        .flatten()
        .filter(|structure| {
            structure.rows.len() == table.rows.len()
                && structure.columns.len() == columns
                && structure.copied_columns.len() == columns
                && structure.story_keys.len() == cells
        });
    let mut live = LiveTable::seeded(&table);
    if let Some(structure) = &structure {
        for (index, (row, source)) in live.rows.iter_mut().zip(&structure.rows).enumerate() {
            row.id = format!("m{index}");
            row.source = Some(source.source_row);
            row.copied = source.copied;
        }
        for (index, column) in live.columns.iter_mut().enumerate() {
            column.id = format!("m{index}");
            column.source = Some(structure.columns[index]);
            column.copied = structure.copied_columns[index];
        }
        live.cells.clear();
        live.seed_merges(&table);
        for (r, row) in live.rows.iter().enumerate() {
            for (c, column) in live.columns.iter().enumerate() {
                live.cells
                    .entry((row.id.clone(), column.id.clone()))
                    .or_default()
                    .story = Some(structure.story_keys[r * columns + c].clone());
            }
        }
    } else {
        let listed = |key: &str| {
            crate::deck::map_string_array(shape, txn, key)
                .ok()
                .filter(|keys| keys.len() == cells)
        };
        let candidates: Vec<Vec<String>> = [listed("tableStoryKeys"), listed("textStories")]
            .into_iter()
            .flatten()
            .collect();
        for (r, row) in live.rows.iter().enumerate() {
            for (c, column) in live.columns.iter().enumerate() {
                let public = story_id(&shape_id, &row.id, &column.id);
                let found = candidates
                    .iter()
                    .map(|keys| &keys[r * columns + c])
                    .find(|key| stories.get(txn, key).is_some());
                if let Some(key) = found
                    && *key != public
                {
                    live.cells
                        .entry((row.id.clone(), column.id.clone()))
                        .or_default()
                        .story = Some(key.clone());
                }
            }
        }
    }
    Ok(Some(TableMigration {
        live,
        template_edited: stored,
    }))
}

/// Writes a planned migration into its shape, dropping the 2.7 keys.
pub(crate) fn apply_positional_migration(
    shape: &MapRef,
    txn: &mut TransactionMut<'_>,
    migration: &TableMigration,
) {
    if migration.template_edited {
        shape.insert(txn, "tableTemplateEdited", true);
    }
    let keys: Vec<String> = shape
        .keys(txn)
        .filter(|key| key.starts_with("tableEdit:"))
        .map(str::to_owned)
        .collect();
    for key in keys.iter().map(String::as_str).chain([
        "tableStructureJson",
        "tableStoryKeys",
        "tableGeneration",
        "tableColumnCount",
        "textStories",
    ]) {
        shape.remove(txn, key);
    }
    write_live_table(shape, txn, &migration.live);
}

/// The structure a 2.7 table edit stored.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct LegacyStructure {
    story_keys: Vec<String>,
    columns: Vec<usize>,
    copied_columns: Vec<bool>,
    rows: Vec<LegacyRow>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct LegacyRow {
    source_row: usize,
    copied: bool,
}
