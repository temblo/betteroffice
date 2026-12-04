//! A chart's data as a table: read from its part, written back to its caches and embedded
//! workbook.

use std::collections::{BTreeMap, HashMap};

use serde::{Deserialize, Serialize};

use crate::relationships::{Relationship, TargetMode, resolve_target};
use crate::xml::{ParseBudget, ParseLimits, XmlElement, XmlNode, parse_xml, serialize_xml};
use crate::{PptxError, PptxPackage};

/// The most series a chart table holds, as Excel charts allow.
pub const MAX_CHART_SERIES: usize = 255;
/// The most cells, series times categories, a chart table holds.
pub const MAX_CHART_TABLE_CELLS: usize = 10_000;
/// The most UTF-16 units of one series name or category.
pub const MAX_CHART_LABEL_UNITS: usize = 1_024;

const EMBEDDED_PACKAGE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";
const OLE_OBJECT: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject";
const TABLE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
const CALC_CHAIN: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain";

/// A chart's categories and series, one value per category in each series.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ChartTable {
    pub categories: Vec<String>,
    pub series: Vec<ChartTableSeries>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ChartTableSeries {
    pub name: String,
    /// One per category; `None` leaves the point blank.
    pub values: Vec<Option<f64>>,
    /// The chart's series this one keeps, by its place among them, so it keeps its formatting;
    /// absent for a new series.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source: Option<usize>,
}

/// Where a chart's data lives besides its caches.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ChartWorkbook {
    /// A workbook inside the file, which edits rewrite.
    Embedded,
    /// A workbook outside the file, which edits leave alone: only the caches change.
    Linked,
    /// No workbook: the chart has only its caches.
    None,
}

/// Why a chart's data cannot be edited.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ChartDataRefusal {
    /// Scatter, bubble, stock and surface charts, and charts PowerPoint keeps as `cx:` parts.
    ChartType,
    /// Categories on more than one level.
    MultiLevelCategories,
    /// The chart has no workbook to keep its data in.
    NoWorkbook,
    /// The chart has no series to take formatting from.
    NoSeries,
    /// The session does not hold the file's parts.
    NoSource,
}

/// A chart part's data, where it lives and whether it can be edited.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartDataRead {
    pub part_path: String,
    pub table: ChartTable,
    pub workbook: ChartWorkbook,
    /// The number of series the part itself holds, which `source` indexes.
    pub source_series: usize,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub refusal: Option<ChartDataRefusal>,
}

impl ChartTable {
    /// Checks the table's shape and limits, and each `source` against `source_series`.
    pub fn validate(&self, source_series: usize) -> Result<(), String> {
        if self.categories.is_empty() {
            return Err("a chart needs at least one category".to_owned());
        }
        if self.series.is_empty() {
            return Err("a chart needs at least one series".to_owned());
        }
        if self.series.len() > MAX_CHART_SERIES {
            return Err(format!("a chart holds at most {MAX_CHART_SERIES} series"));
        }
        if self
            .series
            .len()
            .checked_mul(self.categories.len())
            .is_none_or(|cells| cells > MAX_CHART_TABLE_CELLS)
        {
            return Err(format!(
                "a chart holds at most {MAX_CHART_TABLE_CELLS} values"
            ));
        }
        let mut sources = std::collections::HashSet::new();
        for label in self
            .categories
            .iter()
            .chain(self.series.iter().map(|series| &series.name))
        {
            if label.encode_utf16().count() > MAX_CHART_LABEL_UNITS {
                return Err(format!(
                    "a series name or category exceeds {MAX_CHART_LABEL_UNITS} characters"
                ));
            }
            if let Some(character) = label.chars().find(|character| !legal_xml(*character)) {
                return Err(format!(
                    "character U+{:04X} cannot be stored in a PPTX file",
                    character as u32
                ));
            }
        }
        for series in &self.series {
            if series.values.len() != self.categories.len() {
                return Err("each series needs one value per category".to_owned());
            }
            if series
                .values
                .iter()
                .flatten()
                .any(|value| !value.is_finite())
            {
                return Err("chart values must be finite numbers".to_owned());
            }
            if let Some(source) = series.source {
                if source >= source_series {
                    return Err(format!("the chart has no series {source}"));
                }
                if !sources.insert(source) {
                    return Err(format!("series {source} is kept twice"));
                }
            }
        }
        Ok(())
    }
}

fn legal_xml(character: char) -> bool {
    matches!(character, '\u{9}' | '\u{a}' | '\u{d}')
        || ('\u{20}'..='\u{d7ff}').contains(&character)
        || ('\u{e000}'..='\u{fffd}').contains(&character)
        || ('\u{10000}'..='\u{10ffff}').contains(&character)
}

const EDITABLE_GROUPS: [&str; 11] = [
    "barChart",
    "bar3DChart",
    "lineChart",
    "line3DChart",
    "pieChart",
    "pie3DChart",
    "doughnutChart",
    "ofPieChart",
    "areaChart",
    "area3DChart",
    "radarChart",
];

fn is_plot_group(element: &XmlElement) -> bool {
    let name = element.local_name();
    name.ends_with("Chart") && name != "chart"
}

fn plot_area(root: &XmlElement) -> Option<&XmlElement> {
    root.child("chart")?.child("plotArea")
}

fn plot_area_mut(root: &mut XmlElement) -> Option<&mut XmlElement> {
    root.child_mut("chart")?.child_mut("plotArea")
}

/// Every `c:ser` of the plot area in document order, with the index of its plot group.
fn source_series(plot_area: &XmlElement) -> Vec<(usize, &XmlElement)> {
    plot_area
        .child_elements()
        .filter(|element| is_plot_group(element))
        .enumerate()
        .flat_map(|(group, element)| element.children_named("ser").map(move |ser| (group, ser)))
        .collect()
}

fn val(element: Option<&XmlElement>) -> Option<&str> {
    element?.attribute_local("val")
}

/// A cache's points by index, `ptCount` long.
fn cache_points(cache: &XmlElement) -> Vec<Option<String>> {
    let count = val(cache.child("ptCount"))
        .and_then(|count| count.parse::<usize>().ok())
        .unwrap_or(0);
    let mut points: BTreeMap<usize, String> = BTreeMap::new();
    for point in cache.children_named("pt") {
        if let Some(index) = point
            .attribute("idx")
            .and_then(|index| index.parse::<usize>().ok())
            .filter(|index| *index < MAX_CHART_TABLE_CELLS)
        {
            points.insert(
                index,
                point
                    .child("v")
                    .map(XmlElement::text_content)
                    .unwrap_or_default(),
            );
        }
    }
    let length = count
        .min(MAX_CHART_TABLE_CELLS)
        .max(points.keys().next_back().map_or(0, |last| last + 1));
    (0..length).map(|index| points.remove(&index)).collect()
}

fn reference_cache(reference: &XmlElement) -> Option<&XmlElement> {
    match reference.local_name() {
        "strRef" => reference.child("strCache"),
        "numRef" => reference.child("numCache"),
        "strLit" | "numLit" => Some(reference),
        _ => None,
    }
}

fn series_name(series: &XmlElement) -> String {
    let Some(text) = series.child("tx") else {
        return String::new();
    };
    if let Some(value) = text.child("v") {
        return value.text_content();
    }
    text.child("strRef")
        .and_then(|reference| reference.child("strCache"))
        .map(cache_points)
        .and_then(|points| points.into_iter().next().flatten())
        .unwrap_or_default()
}

fn series_categories(series: &XmlElement) -> Vec<Option<String>> {
    series
        .child("cat")
        .and_then(|category| category.child_elements().next())
        .and_then(reference_cache)
        .map(cache_points)
        .unwrap_or_default()
}

fn series_values(series: &XmlElement) -> Vec<Option<f64>> {
    series
        .child("val")
        .and_then(|value| value.child_elements().next())
        .and_then(reference_cache)
        .map(cache_points)
        .unwrap_or_default()
        .into_iter()
        .map(|point| {
            point
                .and_then(|text| text.trim().parse::<f64>().ok())
                .filter(|value| value.is_finite())
        })
        .collect()
}

/// The table a chart part holds in its caches.
fn table_from_xml(plot_area: &XmlElement) -> ChartTable {
    let series = source_series(plot_area);
    let categories = series
        .iter()
        .map(|(_, series)| series_categories(series))
        .max_by_key(Vec::len)
        .unwrap_or_default();
    let count = categories.len().max(
        series
            .iter()
            .map(|(_, series)| series_values(series).len())
            .max()
            .unwrap_or(0),
    );
    let mut categories: Vec<String> = categories
        .into_iter()
        .map(Option::unwrap_or_default)
        .collect();
    categories.resize(count, String::new());
    ChartTable {
        categories,
        series: series
            .iter()
            .enumerate()
            .map(|(index, (_, series))| {
                let mut values = series_values(series);
                values.resize(count, None);
                ChartTableSeries {
                    name: series_name(series),
                    values,
                    source: Some(index),
                }
            })
            .collect(),
    }
}

fn refusal_for(plot_area: &XmlElement, workbook: ChartWorkbook) -> Option<ChartDataRefusal> {
    let groups: Vec<&XmlElement> = plot_area
        .child_elements()
        .filter(|element| is_plot_group(element))
        .collect();
    if groups.is_empty()
        || groups
            .iter()
            .any(|group| !EDITABLE_GROUPS.contains(&group.local_name()))
    {
        return Some(ChartDataRefusal::ChartType);
    }
    let series = source_series(plot_area);
    if series.is_empty() {
        return Some(ChartDataRefusal::NoSeries);
    }
    if series.iter().any(|(_, series)| {
        series
            .child("cat")
            .and_then(|category| category.child_elements().next())
            .is_some_and(|reference| reference.local_name() == "multiLvlStrRef")
    }) {
        return Some(ChartDataRefusal::MultiLevelCategories);
    }
    (workbook == ChartWorkbook::None).then_some(ChartDataRefusal::NoWorkbook)
}

fn external_data_relationship<'a>(
    package: &'a PptxPackage,
    part_path: &str,
    root: &XmlElement,
) -> Option<&'a Relationship> {
    let id = root.child("externalData")?.attribute_local("id")?;
    package
        .relationships
        .get(part_path)?
        .iter()
        .find(|relationship| relationship.id == id)
}

fn workbook_of(relationship: Option<&Relationship>) -> ChartWorkbook {
    match relationship {
        Some(relationship)
            if relationship.is_type(EMBEDDED_PACKAGE)
                && relationship.target_mode == TargetMode::Internal =>
        {
            ChartWorkbook::Embedded
        }
        Some(relationship)
            if relationship.target_mode == TargetMode::External
                || relationship.is_type(OLE_OBJECT) =>
        {
            ChartWorkbook::Linked
        }
        _ => ChartWorkbook::None,
    }
}

fn parse_part(bytes: &[u8], part_path: &str) -> Result<XmlElement, PptxError> {
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    parse_xml(bytes, part_path, &mut budget)
}

/// The data the chart part at `part_path` holds. Without the file's parts, the parsed chart's
/// series stand in and the data cannot be edited.
pub fn chart_data(package: &PptxPackage, part_path: &str) -> Option<ChartDataRead> {
    let Some(bytes) = package.part_bytes(part_path) else {
        let chart = package
            .charts
            .iter()
            .find(|chart| chart.part_path == part_path)?;
        let series: Vec<&ooxml_drawingml::chart::ChartSeries> = chart
            .chart
            .plot_groups
            .iter()
            .flat_map(|group| group.series.iter())
            .collect();
        let count = series
            .iter()
            .map(|series| series.categories.len().max(series.values.len()))
            .max()
            .unwrap_or(0);
        let mut categories = series
            .iter()
            .map(|series| series.categories.clone())
            .max_by_key(Vec::len)
            .unwrap_or_default();
        categories.resize(count, String::new());
        return Some(ChartDataRead {
            part_path: part_path.to_owned(),
            source_series: series.len(),
            table: ChartTable {
                categories,
                series: series
                    .iter()
                    .enumerate()
                    .map(|(index, series)| {
                        let mut values: Vec<Option<f64>> = series
                            .values
                            .iter()
                            .map(|value| value.is_finite().then_some(*value))
                            .collect();
                        values.resize(count, None);
                        ChartTableSeries {
                            name: series.name.clone().unwrap_or_default(),
                            values,
                            source: Some(index),
                        }
                    })
                    .collect(),
            },
            workbook: ChartWorkbook::None,
            refusal: Some(ChartDataRefusal::NoSource),
        });
    };
    let root = parse_part(bytes, part_path).ok()?;
    let plot_area = plot_area(&root)?;
    let workbook = workbook_of(external_data_relationship(package, part_path, &root));
    Some(ChartDataRead {
        part_path: part_path.to_owned(),
        table: table_from_xml(plot_area),
        source_series: source_series(plot_area).len(),
        refusal: refusal_for(plot_area, workbook),
        workbook,
    })
}

/// A cell box, columns and rows from 1.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(crate) struct CellBox {
    pub first_column: u32,
    pub first_row: u32,
    pub last_column: u32,
    pub last_row: u32,
}

impl CellBox {
    fn union(self, other: Self) -> Self {
        Self {
            first_column: self.first_column.min(other.first_column),
            first_row: self.first_row.min(other.first_row),
            last_column: self.last_column.max(other.last_column),
            last_row: self.last_row.max(other.last_row),
        }
    }

    fn contains(&self, column: u32, row: u32) -> bool {
        (self.first_column..=self.last_column).contains(&column)
            && (self.first_row..=self.last_row).contains(&row)
    }

    fn reference(&self) -> String {
        format!(
            "{}{}:{}{}",
            column_name(self.first_column),
            self.first_row,
            column_name(self.last_column),
            self.last_row
        )
    }
}

const MAX_SHEET_COLUMN: u32 = 16_384;
const MAX_SHEET_ROW: u32 = 1_048_576;

fn column_name(mut column: u32) -> String {
    let mut name = Vec::new();
    while column > 0 {
        let rest = (column - 1) % 26;
        name.push(b'A' + rest as u8);
        column = (column - 1) / 26;
    }
    name.reverse();
    String::from_utf8(name).unwrap_or_default()
}

/// `$B$2` or `B2` as (column, row).
fn parse_cell(reference: &str) -> Option<(u32, u32)> {
    let reference = reference.replace('$', "");
    let split = reference.find(|character: char| character.is_ascii_digit())?;
    let (letters, digits) = reference.split_at(split);
    if letters.is_empty() || letters.len() > 3 || !letters.chars().all(|c| c.is_ascii_alphabetic())
    {
        return None;
    }
    let column = letters.bytes().fold(0_u32, |sum, byte| {
        sum * 26 + u32::from(byte.to_ascii_uppercase() - b'A' + 1)
    });
    let row = digits.parse::<u32>().ok()?;
    ((1..=MAX_SHEET_COLUMN).contains(&column) && (1..=MAX_SHEET_ROW).contains(&row))
        .then_some((column, row))
}

/// A formula `Sheet1!$A$2:$A$4` as its sheet name, unquoted, and its cell box.
fn parse_formula(formula: &str) -> Option<(String, CellBox)> {
    let formula = formula.trim().trim_start_matches('=');
    let (sheet, range) = formula.rsplit_once('!')?;
    let sheet = sheet
        .strip_prefix('\'')
        .and_then(|sheet| sheet.strip_suffix('\''))
        .map(|sheet| sheet.replace("''", "'"))
        .unwrap_or_else(|| sheet.to_owned());
    let (first, last) = range.split_once(':').unwrap_or((range, range));
    let (first_column, first_row) = parse_cell(first)?;
    let (last_column, last_row) = parse_cell(last)?;
    Some((
        sheet,
        CellBox {
            first_column: first_column.min(last_column),
            first_row: first_row.min(last_row),
            last_column: first_column.max(last_column),
            last_row: first_row.max(last_row),
        },
    ))
}

/// The sheet a chart part's formulas name first, and the box its formulas on that sheet cover.
pub(crate) fn formula_box(root: &XmlElement) -> Option<(String, CellBox)> {
    let plot_area = plot_area(root)?;
    let formulas: Vec<(String, CellBox)> = plot_area
        .descendants_named("f")
        .into_iter()
        .filter_map(|formula| parse_formula(&formula.text_content()))
        .collect();
    let sheet = formulas.first()?.0.clone();
    formulas
        .into_iter()
        .filter(|(name, _)| *name == sheet)
        .map(|(_, cells)| cells)
        .reduce(CellBox::union)
        .map(|cells| (sheet, cells))
}

fn quoted_sheet(sheet: &str) -> String {
    if !sheet.is_empty()
        && sheet
            .chars()
            .all(|character| character.is_alphanumeric() || character == '_')
        && !sheet.starts_with(|character: char| character.is_ascii_digit())
    {
        sheet.to_owned()
    } else {
        format!("'{}'", sheet.replace('\'', "''"))
    }
}

fn number_text(value: f64) -> String {
    if value == 0.0 {
        "0".to_owned()
    } else {
        format!("{value}")
    }
}

fn prefixed(prefix: &str, local: &str) -> String {
    if prefix.is_empty() {
        local.to_owned()
    } else {
        format!("{prefix}:{local}")
    }
}

fn prefix_of(element: &XmlElement) -> &str {
    element
        .name
        .rsplit_once(':')
        .map_or("", |(prefix, _)| prefix)
}

fn value_element(prefix: &str, name: &str, value: impl Into<String>) -> XmlElement {
    XmlElement::new(prefixed(prefix, name)).with_attribute("val", value)
}

fn point(prefix: &str, index: usize, text: String) -> XmlElement {
    XmlElement::new(prefixed(prefix, "pt"))
        .with_attribute("idx", index.to_string())
        .with_child(XmlElement::new(prefixed(prefix, "v")).with_text(text))
}

fn string_reference(prefix: &str, formula: String, points: &[Option<String>]) -> XmlElement {
    let mut cache = XmlElement::new(prefixed(prefix, "strCache")).with_child(value_element(
        prefix,
        "ptCount",
        points.len().to_string(),
    ));
    for (index, text) in points.iter().enumerate() {
        if let Some(text) = text {
            cache = cache.with_child(point(prefix, index, text.clone()));
        }
    }
    XmlElement::new(prefixed(prefix, "strRef"))
        .with_child(XmlElement::new(prefixed(prefix, "f")).with_text(formula))
        .with_child(cache)
}

fn number_reference(
    prefix: &str,
    formula: String,
    format: &str,
    points: &[Option<f64>],
) -> XmlElement {
    let mut cache = XmlElement::new(prefixed(prefix, "numCache"))
        .with_child(XmlElement::new(prefixed(prefix, "formatCode")).with_text(format))
        .with_child(value_element(prefix, "ptCount", points.len().to_string()));
    for (index, value) in points.iter().enumerate() {
        if let Some(value) = value {
            cache = cache.with_child(point(prefix, index, number_text(*value)));
        }
    }
    XmlElement::new(prefixed(prefix, "numRef"))
        .with_child(XmlElement::new(prefixed(prefix, "f")).with_text(formula))
        .with_child(cache)
}

fn format_code(reference: Option<&XmlElement>) -> String {
    reference
        .and_then(|reference| reference.child("numCache").or(Some(reference)))
        .and_then(|cache| cache.child("formatCode"))
        .map(XmlElement::text_content)
        .filter(|code| !code.is_empty())
        .unwrap_or_else(|| "General".to_owned())
}

fn remove_children(element: &mut XmlElement, names: &[&str]) -> Option<usize> {
    let mut first = None;
    let mut index = 0;
    element.children.retain(|child| {
        let remove =
            matches!(child, XmlNode::Element(child) if names.contains(&child.local_name()));
        if remove && first.is_none() {
            first = Some(index);
        }
        if !remove {
            index += 1;
        }
        !remove
    });
    first
}

fn position_of(element: &XmlElement, names: &[&str]) -> Option<usize> {
    element.children.iter().position(
        |child| matches!(child, XmlNode::Element(child) if names.contains(&child.local_name())),
    )
}

fn insert_at(element: &mut XmlElement, index: usize, child: XmlElement) {
    let index = index.min(element.children.len());
    element.children.insert(index, XmlNode::Element(child));
}

fn set_value_child(series: &mut XmlElement, prefix: &str, name: &str, value: String) {
    match series.child_mut(name) {
        Some(element) => {
            element
                .attributes
                .retain(|key, _| crate::xml::local_name(key) != "val");
            element.set_attribute("val", value);
        }
        None => {
            let at = match name {
                "idx" => 0,
                _ => position_of(series, &["idx"]).map_or(0, |index| index + 1),
            };
            insert_at(series, at, value_element(prefix, name, value));
        }
    }
}

/// Drops point formatting and labels past the last category.
fn trim_points(series: &mut XmlElement, count: usize) {
    let past = |element: &XmlElement| {
        val(element.child("idx"))
            .and_then(|index| index.parse::<usize>().ok())
            .is_some_and(|index| index >= count)
    };
    series.children.retain(
        |child| !matches!(child, XmlNode::Element(child) if child.local_name() == "dPt" && past(child)),
    );
    if let Some(labels) = series.child_mut("dLbls") {
        labels.children.retain(
            |child| !matches!(child, XmlNode::Element(child) if child.local_name() == "dLbl" && past(child)),
        );
    }
}

struct SeriesLayout<'a> {
    sheet: &'a str,
    categories: &'a [String],
    numeric_categories: bool,
    category_format: &'a str,
}

fn write_series(
    series: &mut XmlElement,
    table: &ChartTableSeries,
    column: u32,
    index: usize,
    order: usize,
    layout: &SeriesLayout<'_>,
) {
    let prefix = prefix_of(series).to_owned();
    let prefix = prefix.as_str();
    let sheet = quoted_sheet(layout.sheet);
    let count = layout.categories.len();
    let last_row = count as u32 + 1;
    let letter = column_name(column);
    set_value_child(series, prefix, "idx", index.to_string());
    set_value_child(series, prefix, "order", order.to_string());
    let name = XmlElement::new(prefixed(prefix, "tx")).with_child(string_reference(
        prefix,
        format!("{sheet}!${letter}$1"),
        &[Some(table.name.clone())],
    ));
    let at = remove_children(series, &["tx"])
        .unwrap_or_else(|| position_of(series, &["order"]).map_or(0, |index| index + 1));
    insert_at(series, at, name);
    let value_format = format_code(
        series
            .child("val")
            .and_then(|value| value.child_elements().next()),
    );
    let category_formula = format!("{sheet}!$A$2:$A${last_row}");
    let category =
        XmlElement::new(prefixed(prefix, "cat")).with_child(if layout.numeric_categories {
            let numbers: Vec<Option<f64>> = layout
                .categories
                .iter()
                .map(|category| category.trim().parse::<f64>().ok())
                .collect();
            number_reference(prefix, category_formula, layout.category_format, &numbers)
        } else {
            let labels: Vec<Option<String>> = layout.categories.iter().cloned().map(Some).collect();
            string_reference(prefix, category_formula, &labels)
        });
    let values = XmlElement::new(prefixed(prefix, "val")).with_child(number_reference(
        prefix,
        format!("{sheet}!${letter}$2:${letter}${last_row}"),
        &value_format,
        &table.values,
    ));
    let at = remove_children(series, &["cat", "val"]).unwrap_or_else(|| {
        position_of(series, &["shape", "smooth", "bubble3D", "extLst"])
            .unwrap_or(series.children.len())
    });
    insert_at(series, at, values);
    insert_at(series, at, category);
    trim_points(series, count);
}

/// A copy of `template` for a new series: its structure without its own colours, point
/// formatting, labels of single points, trend lines and error bars.
fn new_series(template: &XmlElement) -> XmlElement {
    let mut series = template.clone();
    remove_children(
        &mut series,
        &["spPr", "dPt", "trendline", "errBars", "explosion", "extLst"],
    );
    if let Some(labels) = series.child_mut("dLbls") {
        labels.children.retain(
            |child| !matches!(child, XmlNode::Element(child) if child.local_name() == "dLbl"),
        );
    }
    series
}

/// The chart part with its series and caches replaced by `table`. Kept series keep their
/// formatting and `c:idx`; new ones copy the structure of the series before them and take fresh
/// indexes. Formulas point at the workbook layout [`patch_chart_workbook`] writes.
pub(crate) fn patch_chart_root(root: &mut XmlElement, table: &ChartTable) -> Result<(), String> {
    let (sheet, _) = formula_box(root).unwrap_or_else(|| {
        (
            "Sheet1".to_owned(),
            CellBox {
                first_column: 1,
                first_row: 1,
                last_column: 1,
                last_row: 1,
            },
        )
    });
    let plot_area = plot_area_mut(root).ok_or("the chart part has no plot area")?;
    let sources: Vec<(usize, XmlElement)> = source_series(plot_area)
        .into_iter()
        .map(|(group, series)| (group, series.clone()))
        .collect();
    if sources.is_empty() {
        return Err("the chart has no series to copy".to_owned());
    }
    table.validate(sources.len())?;
    let first_category = sources
        .iter()
        .find_map(|(_, series)| series.child("cat"))
        .and_then(|category| category.child_elements().next());
    let numeric_categories = first_category
        .is_some_and(|reference| matches!(reference.local_name(), "numRef" | "numLit"))
        && table
            .categories
            .iter()
            .all(|category| category.trim().parse::<f64>().is_ok_and(f64::is_finite));
    let category_format = format_code(first_category);
    let layout = SeriesLayout {
        sheet: &sheet,
        categories: &table.categories,
        numeric_categories,
        category_format: &category_format,
    };
    let mut next_index = sources
        .iter()
        .filter_map(|(_, series)| val(series.child("idx"))?.parse::<usize>().ok())
        .max()
        .map_or(0, |index| index + 1);
    let group_count = plot_area
        .child_elements()
        .filter(|element| is_plot_group(element))
        .count();
    let mut grouped: Vec<Vec<XmlElement>> = vec![Vec::new(); group_count];
    let mut previous = sources.len() - 1;
    for (order, entry) in table.series.iter().enumerate() {
        let (group, mut series) = match entry.source {
            Some(source) => {
                previous = source;
                (sources[source].0, sources[source].1.clone())
            }
            None => (sources[previous].0, new_series(&sources[previous].1)),
        };
        let index = match entry.source {
            Some(_) => val(series.child("idx"))
                .and_then(|index| index.parse::<usize>().ok())
                .unwrap_or(order),
            None => {
                next_index += 1;
                next_index - 1
            }
        };
        write_series(&mut series, entry, order as u32 + 2, index, order, &layout);
        grouped[group].push(series);
    }
    let mut groups = grouped.into_iter();
    for element in plot_area.children.iter_mut() {
        let XmlNode::Element(group) = element else {
            continue;
        };
        if !is_plot_group(group) {
            continue;
        }
        let series = groups.next().unwrap_or_default();
        let at = remove_children(group, &["ser"]).unwrap_or_else(|| {
            position_of(
                group,
                &[
                    "dLbls",
                    "gapWidth",
                    "overlap",
                    "serLines",
                    "firstSliceAng",
                    "holeSize",
                    "dropLines",
                    "hiLowLines",
                    "upDownBars",
                    "marker",
                    "smooth",
                    "gapDepth",
                    "shape",
                    "ofPieType",
                    "splitType",
                    "splitPos",
                    "custSplit",
                    "secondPieSize",
                    "axId",
                    "extLst",
                ],
            )
            .unwrap_or(group.children.len())
        });
        for (offset, series) in series.into_iter().enumerate() {
            insert_at(group, at + offset, series);
        }
    }
    Ok(())
}

/// The chart part's bytes with `table` written to its caches.
pub fn patch_chart_xml(
    bytes: &[u8],
    part_path: &str,
    table: &ChartTable,
) -> Result<Vec<u8>, String> {
    let mut root = parse_part(bytes, part_path).map_err(|error| error.to_string())?;
    patch_chart_root(&mut root, table)?;
    Ok(serialize_xml(&root))
}

/// The chart drawn from `table`: its part patched as save writes it and parsed again.
pub fn chart_with_table(
    package: &PptxPackage,
    part_path: &str,
    table: &ChartTable,
) -> Option<ooxml_drawingml::chart::ChartSpace> {
    let part = package
        .charts
        .iter()
        .find(|chart| chart.part_path == part_path)?;
    let bytes = package.part_bytes(part_path)?;
    let patched = patch_chart_xml(bytes, part_path, table).ok()?;
    let root = parse_part(&patched, part_path).ok()?;
    let theme = part
        .theme_part_path
        .as_deref()
        .and_then(|path| package.themes.iter().find(|theme| theme.part_path == path))
        .or_else(|| package.themes.first())
        .map(|theme| theme.theme.clone())
        .unwrap_or_default();
    let mut chart = crate::chart::parse_chart_part(&root, &theme)?;
    chart.user_shapes = part.chart.user_shapes.clone();
    Some(chart)
}

fn workbook_error(message: impl Into<String>) -> PptxError {
    PptxError::Write {
        part: "chart workbook".to_owned(),
        message: message.into(),
    }
}

fn part<'a>(parts: &'a [(String, Vec<u8>)], path: &str) -> Option<&'a [u8]> {
    parts
        .iter()
        .find(|(name, _)| name == path)
        .map(|(_, bytes)| bytes.as_slice())
}

fn relationships_path(part_path: &str) -> String {
    match part_path.rsplit_once('/') {
        Some((directory, name)) => format!("{directory}/_rels/{name}.rels"),
        None => format!("_rels/{part_path}.rels"),
    }
}

fn relationship_targets(
    parts: &[(String, Vec<u8>)],
    source: &str,
) -> Result<Vec<(String, String, String)>, PptxError> {
    let path = relationships_path(source);
    let Some(bytes) = part(parts, &path) else {
        return Ok(Vec::new());
    };
    let root = parse_part(bytes, &path)?;
    Ok(root
        .children_named("Relationship")
        .filter(|relationship| relationship.attribute("TargetMode") != Some("External"))
        .filter_map(|relationship| {
            Some((
                relationship.attribute("Id")?.to_owned(),
                relationship.attribute("Type")?.to_owned(),
                resolve_target(source, relationship.attribute("Target")?).ok()?,
            ))
        })
        .collect())
}

/// The worksheet part of the sheet named `sheet`, or the first sheet.
fn worksheet_path(parts: &[(String, Vec<u8>)], sheet: &str) -> Result<String, PptxError> {
    let workbook_path = parse_part(
        part(parts, "[Content_Types].xml").unwrap_or_default(),
        "[Content_Types].xml",
    )
    .ok()
    .and_then(|types| {
        types
            .children_named("Override")
            .find(|item| {
                item.attribute("ContentType")
                    .is_some_and(|kind| kind.contains("spreadsheetml.sheet.main"))
            })
            .and_then(|item| item.attribute("PartName"))
            .map(|name| name.trim_start_matches('/').to_owned())
    })
    .unwrap_or_else(|| "xl/workbook.xml".to_owned());
    let workbook = parse_part(
        part(parts, &workbook_path).ok_or_else(|| workbook_error("it has no workbook part"))?,
        &workbook_path,
    )?;
    let sheets: Vec<&XmlElement> = workbook
        .child("sheets")
        .map(|sheets| sheets.children_named("sheet").collect())
        .unwrap_or_default();
    let chosen = sheets
        .iter()
        .find(|item| item.attribute("name") == Some(sheet))
        .or_else(|| sheets.first())
        .ok_or_else(|| workbook_error("it has no sheet"))?;
    let id = chosen
        .attribute_local("id")
        .ok_or_else(|| workbook_error("its sheet has no relationship"))?;
    relationship_targets(parts, &workbook_path)?
        .into_iter()
        .find(|(relationship, _, _)| relationship == id)
        .map(|(_, _, target)| target)
        .ok_or_else(|| workbook_error("its sheet part is missing"))
}

fn cell_position(cell: &XmlElement) -> Option<(u32, u32)> {
    parse_cell(cell.attribute("r")?)
}

enum CellValue {
    Text(String),
    Number(f64),
}

fn cell_element(
    prefix: &str,
    column: u32,
    row: u32,
    value: &CellValue,
    style: Option<&str>,
) -> XmlElement {
    let mut cell = XmlElement::new(prefixed(prefix, "c"))
        .with_attribute("r", format!("{}{row}", column_name(column)));
    if let Some(style) = style {
        cell.set_attribute("s", style);
    }
    match value {
        CellValue::Number(number) => {
            cell.with_child(XmlElement::new(prefixed(prefix, "v")).with_text(number_text(*number)))
        }
        CellValue::Text(text) => {
            let mut text_element = XmlElement::new(prefixed(prefix, "t")).with_text(text.clone());
            if text.trim() != text {
                text_element.set_attribute("xml:space", "preserve");
            }
            cell.set_attribute("t", "inlineStr");
            cell.with_child(XmlElement::new(prefixed(prefix, "is")).with_child(text_element))
        }
    }
}

/// The cells the table takes: names in row 1 from column B, categories in column A from row 2,
/// each series' values in its column.
fn table_cells(table: &ChartTable, numeric_categories: bool) -> BTreeMap<(u32, u32), CellValue> {
    let mut cells = BTreeMap::new();
    for (index, category) in table.categories.iter().enumerate() {
        let row = index as u32 + 2;
        let value = match category.trim().parse::<f64>() {
            Ok(number) if numeric_categories && number.is_finite() => CellValue::Number(number),
            _ => CellValue::Text(category.clone()),
        };
        cells.insert((row, 1), value);
    }
    for (index, series) in table.series.iter().enumerate() {
        let column = index as u32 + 2;
        cells.insert((1, column), CellValue::Text(series.name.clone()));
        for (offset, value) in series.values.iter().enumerate() {
            if let Some(value) = value {
                cells.insert((offset as u32 + 2, column), CellValue::Number(*value));
            }
        }
    }
    cells
}

fn header_text(sheet: &XmlElement, shared: &[String], column: u32, row: u32) -> Option<String> {
    let cell = sheet
        .child("sheetData")?
        .children_named("row")
        .flat_map(|row| row.children_named("c"))
        .find(|cell| cell_position(cell) == Some((column, row)))?;
    match cell.attribute("t") {
        Some("s") => shared
            .get(
                cell.child("v")?
                    .text_content()
                    .trim()
                    .parse::<usize>()
                    .ok()?,
            )
            .cloned(),
        Some("inlineStr") => Some(cell.child("is")?.text_content()),
        _ => cell.child("v").map(XmlElement::text_content),
    }
}

fn shared_strings(parts: &[(String, Vec<u8>)], workbook_path: &str) -> Vec<String> {
    let Ok(targets) = relationship_targets(parts, workbook_path) else {
        return Vec::new();
    };
    let Some(path) = targets
        .iter()
        .find(|(_, kind, _)| kind.ends_with("/sharedStrings"))
        .map(|(_, _, target)| target.clone())
    else {
        return Vec::new();
    };
    part(parts, &path)
        .and_then(|bytes| parse_part(bytes, &path).ok())
        .map(|root| {
            root.children_named("si")
                .map(|item| {
                    item.descendants_named("t")
                        .into_iter()
                        .map(XmlElement::text_content)
                        .collect()
                })
                .collect()
        })
        .unwrap_or_default()
}

/// Rewrites the sheet's cells inside `clear`, which holds the old data and the new, with
/// `cells`, keeping each replaced cell's style and every cell outside.
fn patch_sheet(
    sheet: &mut XmlElement,
    clear: CellBox,
    cells: &BTreeMap<(u32, u32), CellValue>,
) -> Result<(), PptxError> {
    let prefix = prefix_of(sheet).to_owned();
    let data = sheet
        .child_mut("sheetData")
        .ok_or_else(|| workbook_error("its sheet has no data"))?;
    let mut rows: BTreeMap<u32, XmlElement> = BTreeMap::new();
    let mut styles: HashMap<(u32, u32), String> = HashMap::new();
    for node in std::mem::take(&mut data.children) {
        let XmlNode::Element(mut row) = node else {
            continue;
        };
        if row.local_name() != "row" {
            continue;
        }
        let Some(number) = row.attribute("r").and_then(|row| row.parse::<u32>().ok()) else {
            continue;
        };
        row.children.retain(|child| {
            let XmlNode::Element(cell) = child else {
                return true;
            };
            match cell_position(cell) {
                Some((column, cell_row)) if clear.contains(column, cell_row) => {
                    if let Some(style) = cell.attribute("s") {
                        styles.insert((cell_row, column), style.to_owned());
                    }
                    false
                }
                _ => true,
            }
        });
        rows.insert(number, row);
    }
    for ((row, column), value) in cells {
        let entry = rows.entry(*row).or_insert_with(|| {
            XmlElement::new(prefixed(&prefix, "row")).with_attribute("r", row.to_string())
        });
        entry.attributes.remove("spans");
        let cell = cell_element(
            &prefix,
            *column,
            *row,
            value,
            styles.get(&(*row, *column)).map(String::as_str),
        );
        let at = entry
            .children
            .iter()
            .position(|child| match child {
                XmlNode::Element(existing) => {
                    cell_position(existing).is_some_and(|(existing, _)| existing > *column)
                }
                XmlNode::Text(_) => false,
            })
            .unwrap_or(entry.children.len());
        entry.children.insert(at, XmlNode::Element(cell));
    }
    let mut bounds: Option<CellBox> = None;
    for row in rows.into_values() {
        for cell in row.children_named("c") {
            if let Some((column, cell_row)) = cell_position(cell) {
                let cell_box = CellBox {
                    first_column: column,
                    first_row: cell_row,
                    last_column: column,
                    last_row: cell_row,
                };
                bounds = Some(bounds.map_or(cell_box, |bounds| bounds.union(cell_box)));
            }
        }
        if row.children.is_empty() && row.attributes.len() <= 1 {
            continue;
        }
        data.children.push(XmlNode::Element(row));
    }
    if let (Some(dimension), Some(bounds)) = (sheet.child_mut("dimension"), bounds) {
        dimension.set_attribute("ref", bounds.reference());
    }
    Ok(())
}

/// Resizes the sheet's tables over the old data to the new, renaming their columns after the
/// header cells; a table whose header cells would not name it uniquely is dropped.
fn patch_tables(
    parts: &mut Vec<(String, Vec<u8>)>,
    sheet_path: &str,
    sheet: &mut XmlElement,
    old: CellBox,
    new: CellBox,
    headers: &[String],
) -> Result<(), PptxError> {
    let tables: Vec<(String, String)> = relationship_targets(parts, sheet_path)?
        .into_iter()
        .filter(|(_, kind, _)| kind == TABLE)
        .map(|(id, _, target)| (id, target))
        .collect();
    let mut unique = std::collections::HashSet::new();
    let nameable = headers
        .iter()
        .all(|header| !header.is_empty() && unique.insert(header.to_lowercase()));
    let mut dropped = Vec::new();
    for (id, path) in tables {
        let Some(bytes) = part(parts, &path) else {
            continue;
        };
        let mut table = parse_part(bytes, &path)?;
        let Some(reference) = table.attribute("ref").and_then(|reference| {
            let (first, last) = reference.split_once(':')?;
            let (first_column, first_row) = parse_cell(first)?;
            let (last_column, last_row) = parse_cell(last)?;
            Some(CellBox {
                first_column,
                first_row,
                last_column,
                last_row,
            })
        }) else {
            continue;
        };
        let overlaps = reference.first_column <= old.last_column
            && old.first_column <= reference.last_column
            && reference.first_row <= old.last_row
            && old.first_row <= reference.last_row;
        if !overlaps {
            continue;
        }
        if !nameable {
            dropped.push((id, path));
            continue;
        }
        let prefix = prefix_of(&table).to_owned();
        table.set_attribute("ref", new.reference());
        if let Some(filter) = table.child_mut("autoFilter") {
            filter.set_attribute("ref", new.reference());
        }
        if let Some(columns) = table.child_mut("tableColumns") {
            let template: Vec<XmlElement> =
                columns.children_named("tableColumn").cloned().collect();
            columns.children = headers
                .iter()
                .enumerate()
                .map(|(index, header)| {
                    let mut column = template
                        .get(index)
                        .cloned()
                        .unwrap_or_else(|| XmlElement::new(prefixed(&prefix, "tableColumn")));
                    column.children.clear();
                    column
                        .attributes
                        .retain(|key, _| matches!(key.as_str(), "id" | "name"));
                    column.set_attribute("id", (index + 1).to_string());
                    column.set_attribute("name", header.clone());
                    XmlNode::Element(column)
                })
                .collect();
            columns.set_attribute("count", headers.len().to_string());
        }
        let bytes = serialize_xml(&table);
        store(parts, &path, bytes);
    }
    if dropped.is_empty() {
        return Ok(());
    }
    let (ids, paths): (Vec<String>, Vec<String>) = dropped.into_iter().unzip();
    let ids: Vec<&str> = ids.iter().map(String::as_str).collect();
    if let Some(table_parts) = sheet.child_mut("tableParts") {
        table_parts.children.retain(|child| {
            !matches!(child, XmlNode::Element(item) if item.attribute_local("id").is_some_and(|id| ids.contains(&id)))
        });
        let count = table_parts.children_named("tablePart").count();
        table_parts.set_attribute("count", count.to_string());
        if count == 0 {
            remove_children(sheet, &["tableParts"]);
        }
    }
    remove_relationships(parts, sheet_path, &ids)?;
    remove_parts(parts, &paths)?;
    Ok(())
}

fn store(parts: &mut Vec<(String, Vec<u8>)>, path: &str, bytes: Vec<u8>) {
    match parts.iter_mut().find(|(name, _)| name == path) {
        Some((_, existing)) => *existing = bytes,
        None => parts.push((path.to_owned(), bytes)),
    }
}

fn remove_relationships(
    parts: &mut Vec<(String, Vec<u8>)>,
    source: &str,
    ids: &[&str],
) -> Result<(), PptxError> {
    let path = relationships_path(source);
    let Some(bytes) = part(parts, &path) else {
        return Ok(());
    };
    let mut root = parse_part(bytes, &path)?;
    root.children.retain(|child| {
        !matches!(child, XmlNode::Element(item) if item.attribute("Id").is_some_and(|id| ids.contains(&id)))
    });
    let bytes = serialize_xml(&root);
    store(parts, &path, bytes);
    Ok(())
}

fn remove_parts(parts: &mut Vec<(String, Vec<u8>)>, paths: &[String]) -> Result<(), PptxError> {
    parts.retain(|(name, _)| {
        !paths.contains(name) && !paths.iter().any(|path| *name == relationships_path(path))
    });
    let types_path = "[Content_Types].xml";
    let Some(bytes) = part(parts, types_path) else {
        return Ok(());
    };
    let mut root = parse_part(bytes, types_path)?;
    root.children.retain(|child| {
        !matches!(child, XmlNode::Element(item) if item.local_name() == "Override"
            && item.attribute("PartName").is_some_and(|name| paths.iter().any(|path| name.trim_start_matches('/') == path)))
    });
    let bytes = serialize_xml(&root);
    store(parts, types_path, bytes);
    Ok(())
}

/// The embedded workbook with `table` in the sheet the chart's formulas name: the old data box
/// cleared, the table written from A1 as [`patch_chart_root`]'s formulas read it, tables over it
/// resized and the calculation chain dropped, so Excel rebuilds it. Other parts keep their bytes.
pub(crate) fn patch_chart_workbook(
    bytes: &[u8],
    sheet: &str,
    old: Option<CellBox>,
    table: &ChartTable,
    numeric_categories: bool,
) -> Result<Vec<u8>, PptxError> {
    let mut parts = ooxml_opc::unzip_parts(bytes).map_err(workbook_error)?;
    let sheet_path = worksheet_path(&parts, sheet)?;
    let workbook_path = parse_part(
        part(&parts, "[Content_Types].xml").unwrap_or_default(),
        "[Content_Types].xml",
    )
    .ok()
    .and_then(|types| {
        types
            .children_named("Override")
            .find(|item| {
                item.attribute("ContentType")
                    .is_some_and(|kind| kind.contains("spreadsheetml.sheet.main"))
            })
            .and_then(|item| item.attribute("PartName"))
            .map(|name| name.trim_start_matches('/').to_owned())
    })
    .unwrap_or_else(|| "xl/workbook.xml".to_owned());
    let mut root = parse_part(
        part(&parts, &sheet_path).ok_or_else(|| workbook_error("its sheet part is missing"))?,
        &sheet_path,
    )?;
    let new = CellBox {
        first_column: 1,
        first_row: 1,
        last_column: table.series.len() as u32 + 1,
        last_row: table.categories.len() as u32 + 1,
    };
    let clear = old.map_or(new, |old| old.union(new));
    let shared = shared_strings(&parts, &workbook_path);
    let corner = header_text(&root, &shared, 1, 1);
    let mut cells = table_cells(table, numeric_categories);
    let mut headers = vec![corner.clone().unwrap_or_default()];
    headers.extend(table.series.iter().map(|series| series.name.clone()));
    let has_tables = relationship_targets(&parts, &sheet_path)?
        .iter()
        .any(|(_, kind, _)| kind == TABLE);
    if has_tables && headers[0].is_empty() {
        headers[0] = "Column1".to_owned();
        if headers[1..]
            .iter()
            .any(|header| header.eq_ignore_ascii_case("Column1"))
        {
            headers[0] = " ".to_owned();
        }
    }
    if corner.is_some() || has_tables {
        cells.insert((1, 1), CellValue::Text(headers[0].clone()));
    }
    patch_sheet(&mut root, clear, &cells)?;
    patch_tables(
        &mut parts,
        &sheet_path,
        &mut root,
        old.unwrap_or(new),
        new,
        &headers,
    )?;
    let sheet_bytes = serialize_xml(&root);
    store(&mut parts, &sheet_path, sheet_bytes);
    let chains: Vec<(String, String)> = relationship_targets(&parts, &workbook_path)?
        .into_iter()
        .filter(|(_, kind, _)| kind == CALC_CHAIN)
        .map(|(id, _, target)| (id, target))
        .collect();
    if !chains.is_empty() {
        let ids: Vec<&str> = chains.iter().map(|(id, _)| id.as_str()).collect();
        remove_relationships(&mut parts, &workbook_path, &ids)?;
        let paths: Vec<String> = chains.iter().map(|(_, path)| path.clone()).collect();
        remove_parts(&mut parts, &paths)?;
    }
    ooxml_opc::rezip_parts_preserving(&parts, bytes).map_err(workbook_error)
}

/// The chart part's embedded workbook part, if it has one.
pub(crate) fn embedded_workbook(package: &PptxPackage, part_path: &str) -> Option<String> {
    let bytes = package.part_bytes(part_path)?;
    let root = parse_part(bytes, part_path).ok()?;
    let relationship = external_data_relationship(package, part_path, &root)?;
    (workbook_of(Some(relationship)) == ChartWorkbook::Embedded)
        .then(|| relationship.resolved_target.clone())
        .flatten()
}

/// Whether the chart part's categories are numbers that `table` keeps as numbers.
pub(crate) fn numeric_categories(root: &XmlElement, table: &ChartTable) -> bool {
    plot_area(root)
        .map(source_series)
        .unwrap_or_default()
        .iter()
        .find_map(|(_, series)| series.child("cat"))
        .and_then(|category| category.child_elements().next())
        .is_some_and(|reference| matches!(reference.local_name(), "numRef" | "numLit"))
        && table
            .categories
            .iter()
            .all(|category| category.trim().parse::<f64>().is_ok_and(f64::is_finite))
}

/// Writes `table` to the chart part at `part_path` and to its embedded workbook, returning the
/// parts to replace.
pub(crate) fn chart_writes(
    package: &PptxPackage,
    current: &dyn Fn(&str) -> Option<Vec<u8>>,
    part_path: &str,
    table: &ChartTable,
) -> Result<Vec<(String, Vec<u8>)>, PptxError> {
    let source = package
        .part_bytes(part_path)
        .ok_or_else(|| PptxError::MissingPart(part_path.to_owned()))?;
    let root = parse_part(source, part_path)?;
    let old = formula_box(&root);
    let numeric = numeric_categories(&root, table);
    let bytes = current(part_path).unwrap_or_else(|| source.to_vec());
    let patched =
        patch_chart_xml(&bytes, part_path, table).map_err(|message| PptxError::Write {
            part: part_path.to_owned(),
            message,
        })?;
    let mut writes = vec![(part_path.to_owned(), patched)];
    if let Some(workbook) = embedded_workbook(package, part_path)
        && let Some(bytes) = current(&workbook)
    {
        let sheet = old
            .as_ref()
            .map(|(sheet, _)| sheet.clone())
            .unwrap_or_else(|| "Sheet1".to_owned());
        let patched =
            patch_chart_workbook(&bytes, &sheet, old.map(|(_, cells)| cells), table, numeric)?;
        writes.push((workbook, patched));
    }
    Ok(writes)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn formulas_parse_quoted_sheets_and_ranges() {
        assert_eq!(
            parse_formula("'My ''data'''!$B$2:$C$9"),
            Some((
                "My 'data'".to_owned(),
                CellBox {
                    first_column: 2,
                    first_row: 2,
                    last_column: 3,
                    last_row: 9
                }
            ))
        );
        assert_eq!(
            parse_formula("Sheet1!$A$1").map(|(_, cells)| cells.last_row),
            Some(1)
        );
        assert_eq!(parse_formula("nothing"), None);
        assert_eq!(column_name(1), "A");
        assert_eq!(column_name(27), "AA");
        assert_eq!(quoted_sheet("Sheet1"), "Sheet1");
        assert_eq!(quoted_sheet("My data"), "'My data'");
    }
}
