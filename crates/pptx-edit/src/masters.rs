//! Masters and layouts edited as slides are: an edit materializes them into the live model,
//! where their shapes take a slide's edits, and saving patches their parts.

use std::collections::{HashMap, HashSet};
use std::sync::Arc;

use pptx_parse::{PptxPackage, ShapeNode};
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use yrs::{Array, ArrayPrelim, Map, MapPrelim, ReadTxn, Transact, WriteTxn};

use crate::deck::{
    live_entry, live_shape_order, out_string, required_map, seed_shape, snapshot_slide,
};
use crate::inherit::{SlideContext, record_inherited};
use crate::{
    DeckSession, EditError, EditResult, MASTER_ORDER, MASTERS, SHAPES, STORIES, SlideScope,
    SlideSnapshot,
};

/// Whether a master view entry is a slide master or a layout.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum MasterKind {
    Master,
    Layout,
}

/// A master or layout as the master view lists them: each master, then its layouts.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MasterSummary {
    pub id: String,
    pub index: usize,
    pub kind: MasterKind,
    pub part_path: String,
    pub name: Option<String>,
    pub layout_type: Option<String>,
    /// A layout's master.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub master_id: Option<String>,
}

/// The drawing package for an epoch, with the master snapshots it was made from.
pub(crate) struct RenderPackage {
    epoch: u64,
    key: RenderKey,
    package: Arc<PptxPackage>,
}

/// What a render package draws besides the source: edited masters and layouts, and chart tables.
#[derive(PartialEq)]
struct RenderKey {
    snapshots: Vec<SlideSnapshot>,
    charts: std::collections::BTreeMap<String, pptx_parse::ChartTable>,
    themes: std::collections::BTreeMap<String, crate::themes::ThemeOverride>,
}

/// Whether `id` names a master or layout of the master view.
pub(crate) fn is_master_id(id: &str) -> bool {
    id.starts_with("master:") || id.starts_with("layout:")
}

/// The package's masters and layouts in master view order, with the layout each draws through.
pub(crate) fn master_view(package: &PptxPackage) -> Vec<(MasterSummary, Option<String>)> {
    let mut output = Vec::new();
    let mut listed = vec![false; package.layouts.len()];
    for (master_index, master) in package.masters.iter().enumerate() {
        let master_id = format!("master:{master_index}");
        let layouts: Vec<usize> = master
            .layout_part_paths
            .iter()
            .filter_map(|path| {
                package
                    .layouts
                    .iter()
                    .position(|layout| &layout.part_path == path)
            })
            .collect();
        output.push((
            MasterSummary {
                id: master_id.clone(),
                index: output.len(),
                kind: MasterKind::Master,
                part_path: master.part_path.clone(),
                name: master.name.clone(),
                layout_type: None,
                master_id: None,
            },
            layouts
                .first()
                .map(|index| package.layouts[*index].part_path.clone()),
        ));
        for layout_index in layouts {
            if std::mem::replace(&mut listed[layout_index], true) {
                continue;
            }
            let layout = &package.layouts[layout_index];
            output.push((
                MasterSummary {
                    id: format!("layout:{layout_index}"),
                    index: output.len(),
                    kind: MasterKind::Layout,
                    part_path: layout.part_path.clone(),
                    name: layout.name.clone(),
                    layout_type: layout.layout_type.clone(),
                    master_id: Some(master_id.clone()),
                },
                Some(layout.part_path.clone()),
            ));
        }
    }
    output
}

fn part_shapes<'a>(package: &'a PptxPackage, part_path: &str) -> &'a [ShapeNode] {
    package
        .layouts
        .iter()
        .find(|layout| layout.part_path == part_path)
        .map(|layout| layout.shapes.as_slice())
        .or_else(|| {
            package
                .masters
                .iter()
                .find(|master| master.part_path == part_path)
                .map(|master| master.shapes.as_slice())
        })
        .unwrap_or_default()
}

/// The ids of the materialized masters and layouts, each once: replicas that materialized
/// different reads of the package list an id twice.
pub(crate) fn master_ids<T: ReadTxn>(txn: &T) -> Vec<String> {
    let Some(order) = txn.get_array(MASTER_ORDER) else {
        return Vec::new();
    };
    let masters = txn.get_map(MASTERS);
    let mut seen = HashSet::new();
    order
        .iter(txn)
        .filter_map(|value| out_string(&value))
        .filter(|id| {
            masters
                .as_ref()
                .is_some_and(|masters| live_entry(masters, txn, id).is_some())
        })
        .filter(|id| seen.insert(id.clone()))
        .collect()
}

/// A master or layout as a fresh seed reads it from the package.
pub(crate) fn baseline_parent(
    package: &PptxPackage,
    summary: &MasterSummary,
    layout_part_path: Option<&str>,
) -> EditResult<SlideSnapshot> {
    let theme = pptx_parse::slide_theme(package, Some(&summary.part_path), layout_part_path);
    let context = SlideContext::new(package, Some(&summary.part_path), layout_part_path);
    let source_nodes = context.source_nodes_by_id();
    let mut shapes = Vec::new();
    for (index, shape) in part_shapes(package, &summary.part_path).iter().enumerate() {
        shapes.push(crate::deck::baseline_shape(
            &summary.id,
            &index.to_string(),
            shape,
            Some(&theme),
            &source_nodes,
        )?);
    }
    record_inherited(&mut shapes, &context);
    let (background, _) = crate::deck::declared_background(package, Some(&summary.part_path));
    Ok(SlideSnapshot {
        header_footer: None,
        title: None,
        hidden: None,
        layout: None,
        id: summary.id.clone(),
        source_part_path: Some(summary.part_path.clone()),
        layout_part_path: layout_part_path.map(str::to_owned),
        name: summary.name.clone(),
        notes: String::new(),
        background,
        background_edited: false,
        background_picture: None,
        shapes,
        transition: None,
        animations: Vec::new(),
    })
}

impl DeckSession {
    /// The slides that draw through any of the masters or layouts among `ids`.
    pub(crate) fn slides_drawing_through(
        &self,
        ids: &std::collections::BTreeSet<String>,
    ) -> EditResult<Vec<String>> {
        let parts: HashSet<String> = self
            .masters()
            .into_iter()
            .filter(|summary| ids.contains(&summary.id))
            .map(|summary| summary.part_path)
            .collect();
        if parts.is_empty() {
            return Ok(Vec::new());
        }
        let txn = self.doc.transact();
        let mut output = Vec::new();
        for slide_id in crate::deck::live_slide_ids(&txn)? {
            let slide = crate::deck::deck_slide_ref(&txn, &slide_id)?;
            let Some(layout) = crate::deck::map_string(&slide, &txn, "layoutPartPath") else {
                continue;
            };
            let master = self
                .package
                .layouts
                .iter()
                .find(|entry| entry.part_path == layout)
                .and_then(|entry| crate::deck::layout_master_path(&self.package, entry));
            if parts.contains(&layout) || master.is_some_and(|master| parts.contains(master)) {
                output.push(slide_id);
            }
        }
        Ok(output)
    }

    /// The deck's masters and layouts in master view order.
    pub fn masters(&self) -> Vec<MasterSummary> {
        master_view(&self.package)
            .into_iter()
            .map(|(summary, _)| summary)
            .collect()
    }

    /// Whether an edit put the masters and layouts into the live model.
    pub fn masters_materialized(&self) -> bool {
        !master_ids(&self.doc.transact()).is_empty()
    }

    /// Puts every master and layout into the live model, so their shapes take edits; `false` when
    /// they already were. The items come from a client derived from exactly what they hold, so
    /// replicas that read the same masters write the same items and merge them, whatever else
    /// their packages hold.
    pub fn materialize_masters(&self) -> EditResult<bool> {
        if self.masters_materialized() || self.package.masters.is_empty() {
            return Ok(false);
        }
        let package = Arc::clone(&self.package);
        let mut seed = b"pptx-masters-3.1:1".to_vec();
        seed.extend(crate::deck::fingerprint_from_doc(&self.doc)?.as_bytes());
        for (summary, layout_part_path) in master_view(&package) {
            let theme = pptx_parse::slide_theme(
                &package,
                Some(&summary.part_path),
                layout_part_path.as_deref(),
            );
            for value in [
                serde_json::to_vec(&(&summary, &layout_part_path)),
                serde_json::to_vec(part_shapes(&package, &summary.part_path)),
                serde_json::to_vec(&theme),
            ] {
                let bytes = value.map_err(|error| EditError::Json(error.to_string()))?;
                seed.extend(Sha256::digest(&bytes));
            }
        }
        crate::design::write_deterministically(&self.doc, &seed, |txn| {
            let masters = txn.get_or_insert_map(MASTERS);
            let order = txn.get_or_insert_array(MASTER_ORDER);
            let shapes = required_map(&*txn, SHAPES)?;
            let stories = required_map(&*txn, STORIES)?;
            for (summary, layout_part_path) in master_view(&package) {
                let theme = pptx_parse::slide_theme(
                    &package,
                    Some(&summary.part_path),
                    layout_part_path.as_deref(),
                );
                let entry = masters.insert(txn, summary.id.as_str(), MapPrelim::default());
                entry.insert(txn, "id", summary.id.as_str());
                entry.insert(
                    txn,
                    "kind",
                    match summary.kind {
                        crate::MasterKind::Master => "master",
                        crate::MasterKind::Layout => "layout",
                    },
                );
                entry.insert(txn, "sourcePartPath", summary.part_path.as_str());
                if let Some(layout) = &layout_part_path {
                    entry.insert(txn, "layoutPartPath", layout.as_str());
                }
                if let Some(name) = &summary.name {
                    entry.insert(txn, "name", name.as_str());
                }
                let shape_order = entry.insert(txn, "shapes", ArrayPrelim::default());
                for (index, shape) in part_shapes(&package, &summary.part_path).iter().enumerate() {
                    let shape_id = seed_shape(
                        &shapes,
                        &stories,
                        txn,
                        &summary.id,
                        &index.to_string(),
                        shape,
                        Some(&theme),
                    )?;
                    shape_order.push_back(txn, shape_id.as_str());
                }
                order.push_back(txn, summary.id.as_str());
            }
            Ok(())
        })?;
        Ok(true)
    }

    /// The masters' and layouts' live snapshots against `package`, in master view order; their
    /// package reads for those not materialized.
    pub(crate) fn master_snapshots(&self, package: &PptxPackage) -> EditResult<Vec<SlideSnapshot>> {
        let txn = self.doc.transact();
        let live = master_ids(&txn);
        let masters = txn.get_map(MASTERS);
        let shapes = required_map(&txn, SHAPES)?;
        let stories = required_map(&txn, STORIES)?;
        let mut output = Vec::new();
        for (summary, layout) in master_view(&self.package) {
            match &masters {
                Some(masters) if live.contains(&summary.id) => {
                    let mut snapshot =
                        snapshot_slide(masters, &shapes, &stories, package, &txn, &summary.id)?;
                    snapshot.hidden = None;
                    output.push(snapshot);
                }
                _ => output.push(baseline_parent(package, &summary, layout.as_deref())?),
            }
        }
        Ok(output)
    }

    /// One master or layout as the master view draws it.
    pub fn master_scope(&self, index: usize) -> EditResult<SlideScope> {
        let package = self.render_package();
        let snapshots = self.master_snapshots(&package)?;
        let length = snapshots.len();
        let slide = snapshots
            .into_iter()
            .nth(index)
            .ok_or(EditError::OutOfBounds {
                index: index.min(u32::MAX as usize) as u32,
                length: length as u32,
            })?;
        let (width_emu, height_emu) = {
            let size = self.slide_size()?;
            (size.width_emu, size.height_emu)
        };
        Ok(SlideScope {
            index,
            slide_part_paths: Vec::new(),
            slide,
            width_emu,
            height_emu,
        })
    }

    /// The package slides draw with: the source's, with edited masters and layouts patched in
    /// when the session holds the source parts to patch.
    pub fn render_package(&self) -> Arc<PptxPackage> {
        if !self.package.has_parts() {
            return Arc::clone(&self.package);
        }
        let epoch = self.epoch();
        if let Some(cached) = self.render_package.borrow().as_ref()
            && cached.epoch == epoch
        {
            return Arc::clone(&cached.package);
        }
        let (charts, themes) = {
            let txn = self.doc.transact();
            (
                crate::chart::live_tables(&txn),
                crate::themes::live_overrides(&txn),
            )
        };
        if !self.masters_materialized() && charts.is_empty() && themes.is_empty() {
            return Arc::clone(&self.package);
        }
        let snapshots = if self.masters_materialized() {
            match self.master_snapshots(&self.package) {
                Ok(snapshots) => snapshots,
                Err(_) => return Arc::clone(&self.package),
            }
        } else {
            Vec::new()
        };
        let key = RenderKey {
            snapshots,
            charts,
            themes,
        };
        if let Some(cached) = self.render_package.borrow_mut().as_mut()
            && cached.key == key
        {
            cached.epoch = epoch;
            return Arc::clone(&cached.package);
        }
        let edited = (!key.snapshots.is_empty())
            .then(|| crate::save::parent_writes(self, &key.snapshots, &HashMap::new()).ok())
            .flatten()
            .filter(|writes| !writes.is_empty())
            .and_then(|writes| pptx_parse::with_parent_edits(&self.package, &writes).ok());
        let package = match edited {
            None if key.charts.is_empty() && key.themes.is_empty() => Arc::clone(&self.package),
            edited => {
                let was_edited = edited.is_some();
                let mut package = edited.unwrap_or_else(|| (*self.package).clone());
                let themed = crate::themes::apply_overrides(&mut package, &key.themes);
                let charted = crate::chart::with_chart_tables(&self.doc.transact(), &mut package);
                if was_edited || themed || charted {
                    Arc::new(package)
                } else {
                    Arc::clone(&self.package)
                }
            }
        };
        *self.render_package.borrow_mut() = Some(RenderPackage {
            epoch,
            key,
            package: Arc::clone(&package),
        });
        package
    }

    /// Shows the masters and layouts in place of the slides in slide-indexed reads and drawing.
    /// While they show, undo and redo act only on the edits made since: an edit to a slide the
    /// view hides waits until the slides show again. Leaving keeps every entry, so undo there
    /// reaches master edits too, which the slides show.
    pub fn set_master_view(&self, on: bool) {
        if self.master_view.replace(on) != on {
            self.undo.borrow_mut().set_view_floor(on);
        }
    }

    pub fn master_view(&self) -> bool {
        self.master_view.get()
    }

    /// The ids slide-indexed reads and drawing list: the slides, or the master view's entries.
    pub fn view_slide_ids(&self) -> EditResult<Vec<String>> {
        if self.master_view() {
            Ok(self.masters().into_iter().map(|master| master.id).collect())
        } else {
            self.slide_ids()
        }
    }

    /// A slide, or a master view entry, as drawing reads it.
    pub fn view_scope(&self, index: usize) -> EditResult<SlideScope> {
        if self.master_view() {
            self.master_scope(index)
        } else {
            self.slide_scope(index)
        }
    }

    /// The deck, or in the master view its masters and layouts as its slides.
    pub fn view_snapshot(&self) -> EditResult<crate::DeckSnapshot> {
        let mut snapshot = self.snapshot()?;
        if self.master_view() {
            snapshot.slides = self.master_snapshots(&self.render_package())?;
            snapshot.comments.clear();
            snapshot.sections.clear();
        }
        Ok(snapshot)
    }

    /// The top-level shape ids of a master or layout an edit materialized.
    pub fn master_shape_ids(&self, master_id: &str) -> EditResult<Vec<String>> {
        let txn = self.doc.transact();
        let masters = required_map(&txn, MASTERS)?;
        let entry = live_entry(&masters, &txn, master_id)
            .ok_or_else(|| EditError::SlideNotFound(master_id.to_owned()))?;
        live_shape_order(&crate::deck::slide_shape_order(&entry, &txn)?, &txn)
    }
}
