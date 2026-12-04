//! Chart data: a chart part's table, set as one change and kept by part path.

use std::collections::BTreeMap;

use pptx_parse::{
    ChartDataRead, ChartDataRefusal, ChartTable, ChartWorkbook, ChartWrite, GraphicFrameData,
    PptxPackage,
};
use serde::{Deserialize, Serialize};
use yrs::{Map, ReadTxn, Transact, WriteTxn};

use crate::deck::{map_string, optional_json, require_slide_shape, shape_ref, slide_ref};
use crate::{CHARTS, DeckSession, EditCtx, EditError, EditResult};

/// A chart's data as the editor shows it.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartDataSnapshot {
    pub slide_id: String,
    pub shape_id: String,
    pub part_path: String,
    pub table: ChartTable,
    pub workbook: ChartWorkbook,
    /// The number of series the chart part holds, which a series' `source` indexes.
    pub source_series: usize,
    /// Why the data cannot be edited; absent when it can.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub refusal: Option<ChartDataRefusal>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartDataReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub part_path: String,
    pub changed: bool,
}

pub(crate) fn chart_error(message: impl Into<String>) -> EditError {
    EditError::InvalidChart(message.into())
}

/// The tables edits set, by chart part path.
pub(crate) fn live_tables<T: ReadTxn>(txn: &T) -> BTreeMap<String, ChartTable> {
    let Some(charts) = txn.get_map(CHARTS) else {
        return BTreeMap::new();
    };
    charts
        .keys(txn)
        .filter_map(|path| {
            let table: ChartTable = serde_json::from_str(&map_string(&charts, txn, path)?).ok()?;
            Some((path.to_owned(), table))
        })
        .collect()
}

/// The live tables a package's chart parts can take, checked against each part.
pub(crate) fn chart_tables<T: ReadTxn>(
    txn: &T,
    package: &PptxPackage,
) -> BTreeMap<String, ChartTable> {
    live_tables(txn)
        .into_iter()
        .filter(|(path, table)| {
            pptx_parse::chart_data(package, path).is_some_and(|read| {
                read.refusal.is_none() && table.validate(read.source_series).is_ok()
            })
        })
        .collect()
}

pub(crate) fn chart_writes<T: ReadTxn>(txn: &T, package: &PptxPackage) -> Vec<ChartWrite> {
    chart_tables(txn, package)
        .into_iter()
        .map(|(part_path, table)| ChartWrite { part_path, table })
        .collect()
}

/// `package` with the charts edits set drawn from their tables.
pub(crate) fn with_chart_tables<T: ReadTxn>(txn: &T, package: &mut PptxPackage) -> bool {
    let tables = chart_tables(txn, package);
    let mut changed = false;
    for (path, table) in tables {
        if let Some(chart) = pptx_parse::chart_with_table(package, &path, &table)
            && let Some(part) = package
                .charts
                .iter_mut()
                .find(|part| part.part_path == path)
        {
            part.chart = chart;
            changed = true;
        }
    }
    changed
}

impl DeckSession {
    fn chart_part<T: ReadTxn>(
        &self,
        txn: &T,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<String> {
        slide_ref(txn, slide_id)?;
        require_slide_shape(txn, slide_id, shape_id)?;
        let shape = shape_ref(txn, shape_id)?;
        match optional_json::<GraphicFrameData, _>(&shape, txn, "graphicJson")? {
            Some(GraphicFrameData::Chart {
                part_path: Some(part_path),
                ..
            }) => Ok(part_path),
            _ => Err(chart_error(format!("shape {shape_id} is not a chart"))),
        }
    }

    fn chart_read<T: ReadTxn>(&self, txn: &T, part_path: &str) -> EditResult<ChartDataRead> {
        let mut read = pptx_parse::chart_data(&self.package, part_path)
            .ok_or_else(|| chart_error(format!("chart part {part_path} cannot be read")))?;
        if read.refusal.is_none()
            && let Some(table) = live_tables(txn).remove(part_path)
            && table.validate(read.source_series).is_ok()
        {
            read.table = table;
        }
        Ok(read)
    }

    /// The data the chart `shape_id` draws: what an edit set, else its part's caches.
    pub fn chart_data(&self, slide_id: &str, shape_id: &str) -> EditResult<ChartDataSnapshot> {
        let txn = self.doc.transact();
        let part_path = self.chart_part(&txn, slide_id, shape_id)?;
        let read = self.chart_read(&txn, &part_path)?;
        Ok(ChartDataSnapshot {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            part_path,
            table: read.table,
            workbook: read.workbook,
            source_series: read.source_series,
            refusal: read.refusal,
        })
    }

    /// The data of the charts `shapes` name that can be read, in their order.
    pub(crate) fn chart_data_of(&self, shapes: &[(String, String)]) -> Vec<ChartDataSnapshot> {
        shapes
            .iter()
            .filter_map(|(slide_id, shape_id)| self.chart_data(slide_id, shape_id).ok())
            .collect()
    }

    /// Replaces the chart's data with `table` as one change: its caches and, when the workbook
    /// is in the file, the workbook too at save. Refuses charts [`ChartDataRefusal`] names.
    pub fn set_chart_data(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        table: &ChartTable,
    ) -> EditResult<ChartDataReceipt> {
        let (part_path, current) = {
            let txn = self.doc.transact();
            let part_path = self.chart_part(&txn, slide_id, shape_id)?;
            let read = self.chart_read(&txn, &part_path)?;
            if let Some(refusal) = read.refusal {
                return Err(chart_error(format!(
                    "the data of chart {shape_id} cannot be edited: {}",
                    refusal_text(refusal)
                )));
            }
            table.validate(read.source_series).map_err(chart_error)?;
            (part_path, read.table)
        };
        let changed = current != *table;
        if changed {
            let json =
                serde_json::to_string(table).map_err(|error| EditError::Json(error.to_string()))?;
            self.with_undo_capture(|| {
                let mut txn = self.transact_for(context);
                let charts = txn.get_or_insert_map(CHARTS);
                charts.insert(&mut txn, part_path.as_str(), json);
                Ok(())
            })?;
        }
        Ok(ChartDataReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            part_path,
            changed,
        })
    }
}

pub(crate) fn refusal_text(refusal: ChartDataRefusal) -> &'static str {
    match refusal {
        ChartDataRefusal::ChartType => {
            "scatter, bubble, stock and surface charts keep their data as it is"
        }
        ChartDataRefusal::MultiLevelCategories => "its categories have more than one level",
        ChartDataRefusal::NoWorkbook => "it has no workbook to keep its data",
        ChartDataRefusal::NoSeries => "it has no series",
        ChartDataRefusal::NoSource => "the session does not hold the file's parts",
    }
}
