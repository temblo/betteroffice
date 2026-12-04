//! Arranging shapes: geometry for several shapes at once, align and distribute, groups,
//! duplicates, deleting several shapes and drawing lines.

use std::collections::{HashMap, HashSet};

use ooxml_drawingml::ShapeFill;
use yrs::types::AsPrelim;
use yrs::types::text::YChange;
use yrs::{Array, In, Map, MapPrelim, MapRef, Out, ReadTxn, Text, TextRef, Transact};

use crate::deck::{
    ShapeTree, insert_child_rect, live_entry, map_bool, map_number, map_string, map_string_array,
    optional_json, required_i64, required_map, required_string, shape_rect, slide_ref,
    slide_shape_order, string_array, string_array_ref, stroked_outline, validate_coordinate,
};
use crate::{
    ArrangeMode, ArrangeRelative, DeckSession, EditCtx, EditError, EditResult, LineDraft, META,
    SHAPES, STORIES, ShapeGeometry, ShapeGeometryChange, ShapeReceipt, ShapeRect,
    ShapeTransformEntry, ShapeTransformReceipt, ShapesReceipt, ZOrder,
};

/// Shapes one arrangement may address.
pub const MAX_ARRANGED_SHAPES: usize = 1_000;
const MAX_GEOMETRY: i64 = 1_000_000_000_000_000;

pub(crate) fn is_line_geometry(geometry: &str) -> bool {
    matches!(geometry, "line" | "straightConnector1")
}

/// Rejects coordinates outside the safe range and extents that are negative, or zero where the
/// shape is not a line.
pub(crate) fn validate_geometry_rect(rect: ShapeRect, line: bool) -> EditResult<()> {
    for value in [rect.x, rect.y, rect.width, rect.height] {
        validate_coordinate(value)?;
    }
    let positive = if line {
        rect.width >= 0 && rect.height >= 0 && (rect.width > 0 || rect.height > 0)
    } else {
        rect.width > 0 && rect.height > 0
    };
    if positive {
        Ok(())
    } else {
        Err(EditError::InvalidGeometry(
            "shape width and height must be positive".to_owned(),
        ))
    }
}

/// `degrees` in `0..360`.
pub(crate) fn normalized_rotation(degrees: f64) -> EditResult<f64> {
    if !degrees.is_finite() || degrees.abs() > 1e9 {
        return Err(EditError::InvalidGeometry(format!(
            "rotation {degrees} is not a finite angle"
        )));
    }
    let turned = degrees.rem_euclid(360.0);
    let rounded = (turned * 60_000.0).round() / 60_000.0;
    Ok(if rounded >= 360.0 { 0.0 } else { rounded })
}

/// The axis-aligned box a rectangle covers once rotated about its center.
pub(crate) fn visual_bounds(rect: ShapeRect, rotation_deg: f64) -> [f64; 4] {
    let (sin, cos) = rotation_deg.to_radians().sin_cos();
    let (half_w, half_h) = (rect.width as f64 / 2.0, rect.height as f64 / 2.0);
    let extent_x = (half_w * cos).abs() + (half_h * sin).abs();
    let extent_y = (half_w * sin).abs() + (half_h * cos).abs();
    let center_x = rect.x as f64 + half_w;
    let center_y = rect.y as f64 + half_h;
    [
        center_x - extent_x,
        center_y - extent_y,
        center_x + extent_x,
        center_y + extent_y,
    ]
}

/// A child's geometry in its group's parent space: the child space scaled onto the group's
/// rectangle, then the group's flips and rotation about its center.
pub(crate) fn lift_geometry(
    group: &ShapeGeometry,
    child_rect: ShapeRect,
    child: &ShapeGeometry,
) -> ShapeGeometry {
    let ratio = |extent: i64, child: i64| {
        if child == 0 {
            1.0
        } else {
            extent as f64 / child as f64
        }
    };
    let scale_x = ratio(group.rect.width, child_rect.width);
    let scale_y = ratio(group.rect.height, child_rect.height);
    let width = child.rect.width as f64 * scale_x;
    let height = child.rect.height as f64 * scale_y;
    let x = group.rect.x as f64 + (child.rect.x - child_rect.x) as f64 * scale_x;
    let y = group.rect.y as f64 + (child.rect.y - child_rect.y) as f64 * scale_y;
    let group_center = (
        group.rect.x as f64 + group.rect.width as f64 / 2.0,
        group.rect.y as f64 + group.rect.height as f64 / 2.0,
    );
    let mut offset = (
        x + width / 2.0 - group_center.0,
        y + height / 2.0 - group_center.1,
    );
    if group.flip_h {
        offset.0 = -offset.0;
    }
    if group.flip_v {
        offset.1 = -offset.1;
    }
    let (sin, cos) = group.rotation_deg.to_radians().sin_cos();
    let center = (
        group_center.0 + offset.0 * cos - offset.1 * sin,
        group_center.1 + offset.0 * sin + offset.1 * cos,
    );
    let mirrored = group.flip_h != group.flip_v;
    let rotation = group.rotation_deg
        + if mirrored {
            -child.rotation_deg
        } else {
            child.rotation_deg
        };
    let width = width.round();
    let height = height.round();
    ShapeGeometry {
        rect: ShapeRect {
            x: (center.0 - width / 2.0).round() as i64,
            y: (center.1 - height / 2.0).round() as i64,
            width: width as i64,
            height: height as i64,
        },
        rotation_deg: normalized_rotation(rotation).unwrap_or_default(),
        flip_h: group.flip_h != child.flip_h,
        flip_v: group.flip_v != child.flip_v,
        aspect_ratio_locked: child.aspect_ratio_locked,
    }
}

/// Where each shape moves to align or distribute it, as `(index, x, y)` for the shapes that
/// move. `bounds` are the shapes' visual boxes; `slide` is the slide's size.
pub(crate) fn arrange_offsets(
    bounds: &[[f64; 4]],
    slide: (i64, i64),
    mode: ArrangeMode,
    relative: ArrangeRelative,
) -> EditResult<Vec<(usize, f64, f64)>> {
    if bounds.is_empty() {
        return Err(EditError::InvalidGeometry(
            "arranging needs at least one shape".to_owned(),
        ));
    }
    let distribute = matches!(
        mode,
        ArrangeMode::DistributeHorizontally | ArrangeMode::DistributeVertically
    );
    if distribute && relative == ArrangeRelative::Selection && bounds.len() < 3 {
        return Err(EditError::InvalidGeometry(
            "distributing within the selection needs at least three shapes".to_owned(),
        ));
    }
    let frame = match relative {
        ArrangeRelative::Slide => [0.0, 0.0, slide.0 as f64, slide.1 as f64],
        ArrangeRelative::Selection => {
            bounds
                .iter()
                .fold([f64::MAX, f64::MAX, f64::MIN, f64::MIN], |acc, b| {
                    [
                        acc[0].min(b[0]),
                        acc[1].min(b[1]),
                        acc[2].max(b[2]),
                        acc[3].max(b[3]),
                    ]
                })
        }
    };
    let mut moves = Vec::new();
    match mode {
        ArrangeMode::DistributeHorizontally | ArrangeMode::DistributeVertically => {
            let axis = usize::from(mode == ArrangeMode::DistributeVertically);
            let mut order: Vec<usize> = (0..bounds.len()).collect();
            order.sort_by(|a, b| {
                let center = |i: usize| bounds[i][axis] + bounds[i][axis + 2];
                center(*a).total_cmp(&center(*b)).then(a.cmp(b))
            });
            let sizes: f64 = bounds.iter().map(|b| b[axis + 2] - b[axis]).sum();
            let span = frame[axis + 2] - frame[axis];
            if order.len() == 1 {
                let index = order[0];
                let start = frame[axis] + (span - sizes) / 2.0;
                moves.push((index, axis, start - bounds[index][axis]));
            } else {
                let gap = (span - sizes) / (order.len() - 1) as f64;
                let mut cursor = frame[axis];
                for index in order {
                    moves.push((index, axis, cursor - bounds[index][axis]));
                    cursor += bounds[index][axis + 2] - bounds[index][axis] + gap;
                }
            }
        }
        _ => {
            let (axis, at) = match mode {
                ArrangeMode::AlignLeft => (0, 0.0),
                ArrangeMode::AlignCenter => (0, 0.5),
                ArrangeMode::AlignRight => (0, 1.0),
                ArrangeMode::AlignTop => (1, 0.0),
                ArrangeMode::AlignMiddle => (1, 0.5),
                _ => (1, 1.0),
            };
            let target = frame[axis] + (frame[axis + 2] - frame[axis]) * at;
            for (index, b) in bounds.iter().enumerate() {
                let edge = b[axis] + (b[axis + 2] - b[axis]) * at;
                moves.push((index, axis, target - edge));
            }
        }
    }
    Ok(moves
        .into_iter()
        .filter_map(|(index, axis, delta)| {
            let delta = delta.round();
            let offset = if axis == 0 {
                (index, delta, 0.0)
            } else {
                (index, 0.0, delta)
            };
            (delta != 0.0).then_some(offset)
        })
        .collect())
}

/// The shapes a removal deletes outright, in paint order: the listed ones and every group
/// all of whose children go, without those inside another removed shape.
fn removal_roots(tree: &ShapeTree, shape_ids: &[String]) -> Vec<String> {
    let mut removed: HashSet<&str> = shape_ids.iter().map(String::as_str).collect();
    loop {
        let emptied: Vec<&str> = tree
            .children
            .iter()
            .filter(|(id, children)| {
                !removed.contains(id.as_str())
                    && !children.is_empty()
                    && children
                        .iter()
                        .all(|child| removed.contains(child.as_str()))
            })
            .map(|(id, _)| id.as_str())
            .collect();
        if emptied.is_empty() {
            break;
        }
        removed.extend(emptied);
    }
    let mut roots = Vec::new();
    let mut stack: Vec<&String> = tree.top.iter().rev().collect();
    while let Some(id) = stack.pop() {
        if removed.contains(id.as_str()) {
            roots.push(id.clone());
        } else {
            stack.extend(tree.children(id).iter().rev());
        }
    }
    roots
}

/// The paint order `top` takes once `moved` go where `order` puts them.
pub(crate) fn reordered(top: &[String], moved: &HashSet<&str>, order: ZOrder) -> Vec<String> {
    let (selected, others): (Vec<String>, Vec<String>) = top
        .iter()
        .cloned()
        .partition(|id| moved.contains(id.as_str()));
    match order {
        ZOrder::Front => others.into_iter().chain(selected).collect(),
        ZOrder::Back => selected.into_iter().chain(others).collect(),
        ZOrder::Forward => {
            let mut next = top.to_vec();
            for index in (0..next.len().saturating_sub(1)).rev() {
                if moved.contains(next[index].as_str()) && !moved.contains(next[index + 1].as_str())
                {
                    next.swap(index, index + 1);
                }
            }
            next
        }
        ZOrder::Backward => {
            let mut next = top.to_vec();
            for index in 1..next.len() {
                if moved.contains(next[index].as_str()) && !moved.contains(next[index - 1].as_str())
                {
                    next.swap(index, index - 1);
                }
            }
            next
        }
    }
}

/// The union of visual boxes, rounded outward.
pub(crate) fn group_rect(bounds: &[[f64; 4]]) -> ShapeRect {
    let x0 = bounds.iter().map(|b| b[0]).fold(f64::MAX, f64::min).floor();
    let y0 = bounds.iter().map(|b| b[1]).fold(f64::MAX, f64::min).floor();
    let x1 = bounds.iter().map(|b| b[2]).fold(f64::MIN, f64::max).ceil();
    let y1 = bounds.iter().map(|b| b[3]).fold(f64::MIN, f64::max).ceil();
    ShapeRect {
        x: x0 as i64,
        y: y0 as i64,
        width: ((x1 - x0) as i64).max(1),
        height: ((y1 - y0) as i64).max(1),
    }
}

/// The source path a shape's XML lives at, for shapes that come from the file.
pub(crate) fn source_path(shape_id: &str, source_id: u32) -> Option<String> {
    if source_id == 0 {
        return None;
    }
    let path = &shape_id[shape_id.rfind(":shape:")? + ":shape:".len()..];
    path.split('.')
        .all(|segment| !segment.is_empty() && segment.bytes().all(|byte| byte.is_ascii_digit()))
        .then(|| path.to_owned())
}

pub(crate) fn live_geometry<T: ReadTxn>(shape: &MapRef, txn: &T) -> EditResult<ShapeGeometry> {
    Ok(ShapeGeometry {
        rect: shape_rect(shape, txn)?,
        rotation_deg: map_number(shape, txn, "rotationDeg").unwrap_or_default(),
        flip_h: map_bool(shape, txn, "flipH").unwrap_or_default(),
        flip_v: map_bool(shape, txn, "flipV").unwrap_or_default(),
        aspect_ratio_locked: map_bool(shape, txn, "aspectRatioLocked").unwrap_or_default(),
    })
}

fn write_geometry(
    shape: &MapRef,
    txn: &mut yrs::TransactionMut<'_>,
    before: &ShapeGeometry,
    after: &ShapeGeometry,
) {
    let position = [
        ("x", before.rect.x, after.rect.x),
        ("y", before.rect.y, after.rect.y),
    ];
    for (key, old, new) in position {
        if old != new {
            shape.insert(txn, key, new as f64);
        }
    }
    let (width, height) =
        crate::table::stored_size(shape, txn, after.rect.width, after.rect.height);
    if before.rect.width != after.rect.width {
        shape.insert(txn, "width", width as f64);
    }
    if before.rect.height != after.rect.height {
        shape.insert(txn, "height", height as f64);
    }
    if before.rotation_deg != after.rotation_deg {
        shape.insert(txn, "rotationDeg", after.rotation_deg);
    }
    if before.flip_h != after.flip_h {
        shape.insert(txn, "flipH", after.flip_h);
    }
    if before.flip_v != after.flip_v {
        shape.insert(txn, "flipV", after.flip_v);
    }
    if before.aspect_ratio_locked != after.aspect_ratio_locked {
        shape.insert(txn, "aspectRatioLocked", after.aspect_ratio_locked);
    }
}

pub(crate) fn slide_tree<T: ReadTxn>(txn: &T, slide_id: &str) -> EditResult<ShapeTree> {
    crate::deck::slide_shape_tree(txn, slide_id)
}

fn unique_ids(ids: &[String]) -> EditResult<()> {
    if ids.is_empty() {
        return Err(EditError::InvalidGeometry(
            "no shapes were given".to_owned(),
        ));
    }
    if ids.len() > MAX_ARRANGED_SHAPES {
        return Err(EditError::InvalidGeometry(format!(
            "an arrangement addresses at most {MAX_ARRANGED_SHAPES} shapes"
        )));
    }
    let mut seen = HashSet::new();
    if let Some(repeated) = ids.iter().find(|id| !seen.insert(id.as_str())) {
        return Err(EditError::InvalidGeometry(format!(
            "shape {repeated} is listed twice"
        )));
    }
    Ok(())
}

fn require_top_level(tree: &ShapeTree, ids: &[String]) -> EditResult<()> {
    unique_ids(ids)?;
    for id in ids {
        if !tree.top.contains(id) {
            return Err(EditError::ShapeNotFound(id.clone()));
        }
    }
    Ok(())
}

/// `ids` sorted into the slide's paint order.
fn paint_order(tree: &ShapeTree, ids: &[String]) -> Vec<String> {
    tree.top
        .iter()
        .filter(|id| ids.contains(id))
        .cloned()
        .collect()
}

fn line_shape<T: ReadTxn>(shape: &MapRef, txn: &T) -> bool {
    map_string(shape, txn, "geometry").is_some_and(|geometry| is_line_geometry(&geometry))
}

fn shape_entry<T: ReadTxn>(txn: &T, shape_id: &str) -> EditResult<MapRef> {
    let shapes = required_map(txn, SHAPES)?;
    live_entry(&shapes, txn, shape_id).ok_or_else(|| EditError::ShapeNotFound(shape_id.to_owned()))
}

fn slide_size<T: ReadTxn>(txn: &T) -> EditResult<(i64, i64)> {
    crate::design::deck_extent(&required_map(txn, META)?, txn)
}

/// Refuses shapes a group cannot hold.
fn require_groupable<T: ReadTxn>(shape: &MapRef, txn: &T, shape_id: &str) -> EditResult<()> {
    if shape.contains_key(txn, "placeholderJson") {
        return Err(EditError::InvalidGeometry(format!(
            "placeholder {shape_id} cannot be grouped"
        )));
    }
    let graphic: Option<pptx_parse::GraphicFrameData> = optional_json(shape, txn, "graphicJson")?;
    if matches!(graphic, Some(pptx_parse::GraphicFrameData::Table(_))) {
        return Err(EditError::InvalidGeometry(format!(
            "table {shape_id} cannot be grouped"
        )));
    }
    Ok(())
}

impl DeckSession {
    /// Sets the rectangle, rotation, flips or aspect lock of shapes on one slide as one change.
    pub fn set_shape_transforms(
        &self,
        context: &EditCtx,
        slide_id: &str,
        entries: &[ShapeTransformEntry],
    ) -> EditResult<ShapeTransformReceipt> {
        unique_ids(
            &entries
                .iter()
                .map(|entry| entry.shape_id.clone())
                .collect::<Vec<_>>(),
        )?;
        for entry in entries {
            if let Some(rotation) = entry.rotation_deg {
                normalized_rotation(rotation)?;
            }
        }
        let tree = slide_tree(&self.doc.transact(), slide_id)?;
        if let Some(missing) = entries.iter().find(|entry| !tree.contains(&entry.shape_id)) {
            return Err(EditError::ShapeNotFound(missing.shape_id.clone()));
        }
        {
            let txn = self.doc.transact();
            for entry in entries {
                if let Some(rect) = entry.rect {
                    let shape = shape_entry(&txn, &entry.shape_id)?;
                    validate_geometry_rect(rect, line_shape(&shape, &txn))?;
                }
            }
        }
        let mut txn = self.transact_for(context);
        let mut changes = Vec::with_capacity(entries.len());
        for entry in entries {
            let shape = shape_entry(&txn, &entry.shape_id)?;
            self.materialize_inherited(&mut txn, slide_id, &shape)?;
            let before = live_geometry(&shape, &txn)?;
            let after = ShapeGeometry {
                rect: entry.rect.unwrap_or(before.rect),
                rotation_deg: match entry.rotation_deg {
                    Some(rotation) => normalized_rotation(rotation)?,
                    None => before.rotation_deg,
                },
                flip_h: entry.flip_h.unwrap_or(before.flip_h),
                flip_v: entry.flip_v.unwrap_or(before.flip_v),
                aspect_ratio_locked: entry
                    .aspect_ratio_locked
                    .unwrap_or(before.aspect_ratio_locked),
            };
            write_geometry(&shape, &mut txn, &before, &after);
            changes.push(ShapeGeometryChange {
                shape_id: entry.shape_id.clone(),
                before,
                after,
            });
        }
        Ok(ShapeTransformReceipt {
            slide_id: slide_id.to_owned(),
            changes,
        })
    }

    /// Shapes whose aspect lock an edit turned off.
    pub(crate) fn unlocked_shapes(&self) -> EditResult<HashSet<String>> {
        let txn = self.doc.transact();
        let shapes = required_map(&txn, SHAPES)?;
        Ok(shapes
            .iter(&txn)
            .filter_map(|(id, value)| {
                let shape = value.cast::<MapRef>().ok()?;
                (map_bool(&shape, &txn, "aspectRatioLocked") == Some(false)).then(|| id.to_owned())
            })
            .collect())
    }

    /// A group's child space: its own, or the one its source declares.
    pub(crate) fn group_space<T: ReadTxn>(
        &self,
        txn: &T,
        slide_id: &str,
        group: &MapRef,
    ) -> EditResult<Option<ShapeRect>> {
        if let Some(rect) = crate::deck::child_rect_of(group, txn)? {
            return Ok(Some(rect));
        }
        let source_id = required_i64(group, txn, "sourceId")?;
        let slide = slide_ref(txn, slide_id)?;
        let source_part_path = map_string(&slide, txn, "sourcePartPath");
        let layout_part_path = map_string(&slide, txn, "layoutPartPath");
        let context = crate::inherit::SlideContext::new(
            &self.package,
            source_part_path.as_deref(),
            layout_part_path.as_deref(),
        );
        Ok(u32::try_from(source_id)
            .ok()
            .and_then(|id| context.source_nodes_by_id().get(&id).copied())
            .and_then(|node| match node {
                pptx_parse::ShapeNode::Group(group) => {
                    Some(crate::deck::group_child_rect(&group.base.transform))
                }
                _ => None,
            }))
    }

    /// The geometry and visual box of each shape, placeholders taking what they inherit.
    fn arranged_bounds<T: ReadTxn>(
        &self,
        txn: &T,
        slide_id: &str,
        ids: &[String],
    ) -> EditResult<Vec<(MapRef, ShapeGeometry, [f64; 4])>> {
        ids.iter()
            .map(|id| {
                let shape = shape_entry(txn, id)?;
                let geometry = self.effective_geometry(txn, slide_id, &shape)?;
                let bounds = visual_bounds(geometry.rect, geometry.rotation_deg);
                Ok((shape, geometry, bounds))
            })
            .collect()
    }

    /// Aligns or distributes top-level shapes, against the slide or the shapes' own bounds.
    /// `relative` defaults to the slide for one shape and to the selection for several.
    pub fn arrange_shapes(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_ids: &[String],
        mode: ArrangeMode,
        relative: Option<ArrangeRelative>,
    ) -> EditResult<ShapeTransformReceipt> {
        let (size, shapes) = {
            let txn = self.doc.transact();
            require_top_level(&slide_tree(&txn, slide_id)?, shape_ids)?;
            (
                slide_size(&txn)?,
                self.arranged_bounds(&txn, slide_id, shape_ids)?,
            )
        };
        let relative = relative.unwrap_or(if shape_ids.len() == 1 {
            ArrangeRelative::Slide
        } else {
            ArrangeRelative::Selection
        });
        let bounds: Vec<[f64; 4]> = shapes.iter().map(|(_, _, bounds)| *bounds).collect();
        let mut planned = Vec::new();
        for (index, dx, dy) in arrange_offsets(&bounds, size, mode, relative)? {
            let mut after = shapes[index].1;
            after.rect.x += dx as i64;
            after.rect.y += dy as i64;
            validate_geometry_rect(after.rect, true)?;
            planned.push((index, after));
        }
        let mut txn = self.transact_for(context);
        let mut changes = Vec::with_capacity(planned.len());
        for (index, after) in planned {
            let (shape, before, _) = &shapes[index];
            self.materialize_inherited(&mut txn, slide_id, shape)?;
            write_geometry(shape, &mut txn, before, &after);
            changes.push(ShapeGeometryChange {
                shape_id: shape_ids[index].clone(),
                before: *before,
                after,
            });
        }
        Ok(ShapeTransformReceipt {
            slide_id: slide_id.to_owned(),
            changes,
        })
    }

    /// Puts top-level shapes in a new group where the topmost of them was. Their geometry
    /// stays: the group's child space is its own rectangle.
    pub fn group_shapes(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_ids: &[String],
    ) -> EditResult<ShapeReceipt> {
        let (members, shapes, rect, effects) = {
            let txn = self.doc.transact();
            let tree = slide_tree(&txn, slide_id)?;
            require_top_level(&tree, shape_ids)?;
            let effects =
                crate::motion::slide_animations(&txn, &slide_ref(&txn, slide_id)?, slide_id, &tree);
            if shape_ids.len() < 2 {
                return Err(EditError::InvalidGeometry(
                    "a group needs at least two shapes".to_owned(),
                ));
            }
            for id in shape_ids {
                require_groupable(&shape_entry(&txn, id)?, &txn, id)?;
            }
            let members = paint_order(&tree, shape_ids);
            let shapes = self.arranged_bounds(&txn, slide_id, &members)?;
            let bounds: Vec<[f64; 4]> = shapes.iter().map(|(_, _, bounds)| *bounds).collect();
            let rect = group_rect(&bounds);
            validate_geometry_rect(rect, false)?;
            (members, shapes, rect, effects)
        };
        let shapes_map = required_map(&self.doc.transact(), SHAPES)?;
        let group_id = self.next_id("shape");
        let mut txn = self.transact_for(context);
        for (shape, _, _) in &shapes {
            self.materialize_inherited(&mut txn, slide_id, shape)?;
        }
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let raw = string_array_ref(&order, &txn);
        let topmost = members.last().expect("at least two members");
        let anchor = raw
            .iter()
            .rposition(|id| id == topmost)
            .ok_or_else(|| EditError::ShapeNotFound(topmost.clone()))?;
        let removed_before = raw[..anchor]
            .iter()
            .filter(|id| members.contains(id))
            .count();
        for (index, id) in raw.iter().enumerate().rev() {
            if members.contains(id) {
                order.remove(&mut txn, index as u32);
            }
        }
        let position = (anchor - removed_before) as u32;
        let group = shapes_map.insert(&mut txn, group_id.as_str(), MapPrelim::default());
        group.insert(&mut txn, "id", group_id.as_str());
        group.insert(&mut txn, "sourceId", 0_f64);
        group.insert(&mut txn, "kind", "group");
        group.insert(&mut txn, "name", "Group");
        group.insert(&mut txn, "x", rect.x as f64);
        group.insert(&mut txn, "y", rect.y as f64);
        group.insert(&mut txn, "width", rect.width as f64);
        group.insert(&mut txn, "height", rect.height as f64);
        group.insert(&mut txn, "rotationDeg", 0_f64);
        group.insert(&mut txn, "flipH", false);
        group.insert(&mut txn, "flipV", false);
        group.insert(&mut txn, "geometry", "group");
        insert_child_rect(&group, &mut txn, rect);
        group.insert(&mut txn, "textStories", string_array(&[]));
        group.insert(&mut txn, "children", string_array(&members));
        order.insert(&mut txn, position, group_id.as_str());
        crate::motion::move_effects_to_group(&mut txn, &effects, &members, &group_id);
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: group_id,
            index: position,
        })
    }

    /// Replaces top-level groups by their children, which keep where they are drawn.
    pub fn ungroup_shapes(
        &self,
        context: &EditCtx,
        slide_id: &str,
        group_ids: &[String],
    ) -> EditResult<ShapesReceipt> {
        type Lifted = (MapRef, ShapeGeometry, ShapeGeometry);
        type Lift = (String, MapRef, Vec<String>, Vec<Lifted>);
        let (lifts, effects): (Vec<Lift>, _) = {
            let txn = self.doc.transact();
            let tree = slide_tree(&txn, slide_id)?;
            require_top_level(&tree, group_ids)?;
            let effects =
                crate::motion::slide_animations(&txn, &slide_ref(&txn, slide_id)?, slide_id, &tree);
            let mut lifts = Vec::new();
            for group_id in paint_order(&tree, group_ids) {
                let group = shape_entry(&txn, &group_id)?;
                if required_string(&group, &txn, "kind")? != "group" {
                    return Err(EditError::InvalidGeometry(format!(
                        "shape {group_id} is not a group"
                    )));
                }
                let geometry = live_geometry(&group, &txn)?;
                let child_rect = self
                    .group_space(&txn, slide_id, &group)?
                    .unwrap_or(geometry.rect);
                let children = tree.children(&group_id).to_vec();
                let mut moved = Vec::with_capacity(children.len());
                for child_id in &children {
                    let child = shape_entry(&txn, child_id)?;
                    let before = live_geometry(&child, &txn)?;
                    let after = lift_geometry(&geometry, child_rect, &before);
                    validate_geometry_rect(after.rect, true)?;
                    moved.push((child, before, after));
                }
                lifts.push((group_id, group, children, moved));
            }
            (lifts, effects)
        };
        let groups: Vec<(String, Vec<String>)> = lifts
            .iter()
            .map(|(group_id, _, children, _)| (group_id.clone(), children.clone()))
            .collect();
        if effects.iter().any(|effect| {
            groups
                .iter()
                .any(|(group, _)| effect.shape_id.as_deref() == Some(group.as_str()))
        }) {
            self.ensure_effect_order(slide_id)?;
        }
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let mut lifted = Vec::new();
        for (group_id, group, children, moved) in lifts {
            for (child, before, after) in &moved {
                write_geometry(child, &mut txn, before, after);
            }
            let raw = string_array_ref(&order, &txn);
            let index = raw
                .iter()
                .position(|id| *id == group_id)
                .ok_or_else(|| EditError::ShapeNotFound(group_id.clone()))?;
            order.remove(&mut txn, index as u32);
            for (offset, child_id) in children.iter().enumerate() {
                order.insert(&mut txn, (index + offset) as u32, child_id.as_str());
            }
            group.insert(&mut txn, "children", string_array(&[]));
            group.remove(&mut txn, "id");
            lifted.extend(children);
        }
        crate::motion::move_effects_to_children(
            &mut txn,
            &slide,
            slide_id,
            &effects,
            &groups,
            || self.next_id("animation"),
        )?;
        Ok(ShapesReceipt {
            slide_id: slide_id.to_owned(),
            shape_ids: lifted,
        })
    }

    /// Removes shapes, top-level or inside groups, as one change. A group left without
    /// children goes too, and so on up.
    pub fn remove_shapes(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_ids: &[String],
    ) -> EditResult<ShapesReceipt> {
        unique_ids(shape_ids)?;
        let tree = slide_tree(&self.doc.transact(), slide_id)?;
        if let Some(missing) = shape_ids.iter().find(|id| !tree.contains(id)) {
            return Err(EditError::ShapeNotFound(missing.clone()));
        }
        let roots = removal_roots(&tree, shape_ids);
        let mut txn = self.transact_for(context);
        let mut parents: Vec<&String> = Vec::new();
        for id in &roots {
            if let Some(Some(parent)) = tree.parents.get(id)
                && !parents.contains(&parent)
            {
                parents.push(parent);
            }
        }
        for parent_id in parents {
            let parent = shape_entry(&txn, parent_id)?;
            let children: Vec<String> = map_string_array(&parent, &txn, "children")?
                .into_iter()
                .filter(|child| !roots.contains(child))
                .collect();
            parent.insert(&mut txn, "children", string_array(&children));
        }
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        for (index, id) in string_array_ref(&order, &txn).iter().enumerate().rev() {
            if roots.contains(id) {
                order.remove(&mut txn, index as u32);
            }
        }
        crate::deck::tombstone_shapes(&mut txn, &tree, &roots)?;
        Ok(ShapesReceipt {
            slide_id: slide_id.to_owned(),
            shape_ids: roots,
        })
    }

    /// Copies top-level shapes with everything inside them, offset by `dx`, `dy`, on top of
    /// the slide in their paint order.
    pub fn duplicate_shapes(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_ids: &[String],
        dx: i64,
        dy: i64,
    ) -> EditResult<ShapesReceipt> {
        validate_coordinate(dx)?;
        validate_coordinate(dy)?;
        let (tree, roots, moved) = {
            let txn = self.doc.transact();
            let tree = slide_tree(&txn, slide_id)?;
            require_top_level(&tree, shape_ids)?;
            let roots = paint_order(&tree, shape_ids);
            let mut moved = Vec::with_capacity(roots.len());
            for root in &roots {
                let rect = self
                    .effective_geometry(&txn, slide_id, &shape_entry(&txn, root)?)?
                    .rect;
                let (x, y) = (rect.x + dx, rect.y + dy);
                validate_coordinate(x)?;
                validate_coordinate(y)?;
                moved.push((x, y));
            }
            (tree, roots, moved)
        };
        let (shapes, stories) = {
            let txn = self.doc.transact();
            (required_map(&txn, SHAPES)?, required_map(&txn, STORIES)?)
        };
        let plan: Vec<(String, String)> = roots
            .iter()
            .flat_map(|root| tree.subtree(root))
            .map(|id| (id, self.next_id("shape")))
            .collect();
        let renamed: HashMap<&str, &str> = plan
            .iter()
            .map(|(old, new)| (old.as_str(), new.as_str()))
            .collect();
        let mut copies: Vec<(String, In)> = Vec::new();
        let mut texts: Vec<(String, String, String, In)> = Vec::new();
        {
            let txn = self.doc.transact();
            for (old_id, new_id) in &plan {
                let source = shape_entry(&txn, old_id)?;
                let mut shape = source.as_prelim(&txn);
                shape.insert("id".into(), new_id.clone().into());
                let children: Vec<String> = tree
                    .children(old_id)
                    .iter()
                    .filter_map(|id| renamed.get(id.as_str()).map(|id| (*id).to_owned()))
                    .collect();
                shape.insert("children".into(), string_array(&children).into());
                let source_id = required_i64(&source, &txn, "sourceId")?;
                let origin = map_string(&source, &txn, "copyOf")
                    .or_else(|| source_path(old_id, source_id.try_into().unwrap_or(0)));
                match origin {
                    Some(origin) => shape.insert("copyOf".into(), origin.into()),
                    None => shape.remove("copyOf"),
                };
                let mut new_texts = Vec::new();
                let live = crate::table::is_live(&source, &txn);
                for text_id in crate::table::shape_story_ids(&source, &txn)? {
                    let new_text_id = text_id.replacen(old_id.as_str(), new_id, 1);
                    let key = crate::table::storage_key(&txn, &text_id)?;
                    let text = match stories
                        .get(&txn, &key)
                        .and_then(|value| value.cast::<TextRef>().ok())
                    {
                        Some(text) => text,
                        None if live => continue,
                        None => return Err(EditError::StoryNotFound(text_id.clone())),
                    };
                    texts.push((
                        text_id,
                        key,
                        new_text_id.clone(),
                        In::Text(text.as_prelim(&txn)),
                    ));
                    new_texts.push(new_text_id);
                }
                if live {
                    crate::table::strip_story_keys(&mut shape);
                } else {
                    shape.insert("textStories".into(), string_array(&new_texts).into());
                }
                copies.push((new_id.clone(), shape.into()));
            }
        }
        let mut txn = self.transact_for(context);
        for (source_id, key, new_text_id, value) in texts {
            let text = stories
                .insert(&mut txn, new_text_id.as_str(), value)
                .cast::<TextRef>()
                .map_err(|_| EditError::StoryNotFound(new_text_id.clone()))?;
            crate::story::materialize_paragraph_joins(&text, &mut txn, &source_id)?;
            let prefix = format!("para:{key}:");
            for diff in text.diff(&txn, YChange::identity) {
                if let Out::YMap(marker) = diff.insert {
                    let copied = map_string(&marker, &txn, crate::PARA_ID)
                        .and_then(|old| {
                            old.strip_prefix(&prefix)
                                .filter(|index| index.parse::<usize>().is_ok())
                                .map(|index| format!("para:{new_text_id}:{index}"))
                        })
                        .unwrap_or_else(|| self.next_id("para"));
                    marker.insert(&mut txn, crate::PARA_ID, copied);
                }
            }
        }
        for (id, value) in copies {
            shapes.insert(&mut txn, id, value);
        }
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let mut created = Vec::with_capacity(roots.len());
        for (root, (x, y)) in roots.iter().zip(moved) {
            let new_id = renamed[root.as_str()].to_owned();
            let shape = shape_entry(&txn, &new_id)?;
            self.materialize_inherited(&mut txn, slide_id, &shape)?;
            shape.insert(&mut txn, "x", x as f64);
            shape.insert(&mut txn, "y", y as f64);
            order.push_back(&mut txn, new_id.as_str());
            created.push(new_id);
        }
        Ok(ShapesReceipt {
            slide_id: slide_id.to_owned(),
            shape_ids: created,
        })
    }

    /// Moves top-level shapes in their slide's paint order as one change.
    pub fn reorder_shapes(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_ids: &[String],
        order: ZOrder,
    ) -> EditResult<ShapesReceipt> {
        let tree = slide_tree(&self.doc.transact(), slide_id)?;
        require_top_level(&tree, shape_ids)?;
        let moved: HashSet<&str> = shape_ids.iter().map(String::as_str).collect();
        let next = reordered(&tree.top, &moved, order);
        if next == tree.top {
            return Ok(ShapesReceipt {
                slide_id: slide_id.to_owned(),
                shape_ids: Vec::new(),
            });
        }
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let live: HashSet<&str> = tree.top.iter().map(String::as_str).collect();
        let mut seen = HashSet::new();
        let stale: Vec<u32> = string_array_ref(&order, &txn)
            .iter()
            .enumerate()
            .filter(|(_, id)| {
                moved.contains(id.as_str()) || !live.contains(id.as_str()) || !seen.insert(*id)
            })
            .map(|(index, _)| index as u32)
            .collect();
        for index in stale.into_iter().rev() {
            order.remove(&mut txn, index);
        }
        for (index, id) in next.iter().enumerate() {
            if moved.contains(id.as_str()) {
                order.insert(&mut txn, index as u32, id.as_str());
            }
        }
        Ok(ShapesReceipt {
            slide_id: slide_id.to_owned(),
            shape_ids: paint_order(&tree, shape_ids),
        })
    }

    /// Draws a straight line, saved as a connector.
    pub fn add_line(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &LineDraft,
    ) -> EditResult<ShapeReceipt> {
        crate::model::validate_xml_text(&draft.name)?;
        for value in [draft.start.x, draft.start.y, draft.end.x, draft.end.y] {
            validate_coordinate(value)?;
        }
        let rect = ShapeRect {
            x: draft.start.x.min(draft.end.x),
            y: draft.start.y.min(draft.end.y),
            width: (draft.end.x - draft.start.x).abs(),
            height: (draft.end.y - draft.start.y).abs(),
        };
        if rect.width > MAX_GEOMETRY || rect.height > MAX_GEOMETRY {
            return Err(EditError::InvalidGeometry(
                "the line is longer than the safe range".to_owned(),
            ));
        }
        validate_geometry_rect(rect, true)?;
        let mut stroke = draft.stroke.clone();
        if stroke.color.is_none() {
            stroke.color = Some("#000000".to_owned());
        }
        if stroke.width_pt.is_none() {
            stroke.width_pt = Some(1.0);
        }
        let outline = stroked_outline(None, &stroke)?;
        let outline_json = to_json(&outline)?;
        let fill_json = to_json(&ShapeFill::named("none"))?;
        let (order, index, shapes) = {
            let txn = self.doc.transact();
            let slide = slide_ref(&txn, slide_id)?;
            let order = slide_shape_order(&slide, &txn)?;
            let index = order.len(&txn);
            (order, index, required_map(&txn, SHAPES)?)
        };
        let shape_id = self.next_id("shape");
        let mut txn = self.transact_for(context);
        let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
        shape.insert(&mut txn, "id", shape_id.as_str());
        shape.insert(&mut txn, "sourceId", 0_f64);
        shape.insert(&mut txn, "kind", "shape");
        shape.insert(&mut txn, "name", draft.name.as_str());
        shape.insert(&mut txn, "x", rect.x as f64);
        shape.insert(&mut txn, "y", rect.y as f64);
        shape.insert(&mut txn, "width", rect.width as f64);
        shape.insert(&mut txn, "height", rect.height as f64);
        shape.insert(&mut txn, "rotationDeg", 0_f64);
        shape.insert(&mut txn, "flipH", draft.end.x < draft.start.x);
        shape.insert(&mut txn, "flipV", draft.end.y < draft.start.y);
        shape.insert(&mut txn, "geometry", "line");
        shape.insert(&mut txn, "adjustValuesJson", "{}");
        shape.insert(&mut txn, "fillJson", fill_json);
        shape.insert(&mut txn, "outlineJson", outline_json);
        shape.insert(&mut txn, "textStories", string_array(&[]));
        shape.insert(&mut txn, "children", string_array(&[]));
        order.push_back(&mut txn, shape_id.as_str());
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            index,
        })
    }
}

fn to_json<T: serde::Serialize>(value: &T) -> EditResult<String> {
    serde_json::to_string(value).map_err(|error| EditError::Json(error.to_string()))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Where the point `(u, v)` of a shape's own box lands, its flips and turn applied.
    fn own_point(
        geometry: &ShapeGeometry,
        scale: (f64, f64),
        origin: (f64, f64),
        u: f64,
        v: f64,
    ) -> (f64, f64) {
        let rect = geometry.rect;
        let (width, height) = (rect.width as f64 * scale.0, rect.height as f64 * scale.1);
        let center = (
            origin.0 + (rect.x as f64 + rect.width as f64 / 2.0) * scale.0,
            origin.1 + (rect.y as f64 + rect.height as f64 / 2.0) * scale.1,
        );
        let mut local = ((u - 0.5) * width, (v - 0.5) * height);
        if geometry.flip_h {
            local.0 = -local.0;
        }
        if geometry.flip_v {
            local.1 = -local.1;
        }
        let (sin, cos) = geometry.rotation_deg.to_radians().sin_cos();
        (
            center.0 + local.0 * cos - local.1 * sin,
            center.1 + local.0 * sin + local.1 * cos,
        )
    }

    #[test]
    fn lifting_a_child_keeps_every_point_of_it_where_the_group_draws_it() {
        let child_rect = ShapeRect {
            x: 1_000,
            y: 2_000,
            width: 40_000,
            height: 20_000,
        };
        let child = ShapeGeometry {
            rect: ShapeRect {
                x: 11_000,
                y: 5_000,
                width: 9_000,
                height: 3_000,
            },
            rotation_deg: 33.0,
            flip_h: true,
            ..ShapeGeometry::default()
        };
        for (flip_h, flip_v) in [(false, false), (true, false), (false, true), (true, true)] {
            let group = ShapeGeometry {
                rect: ShapeRect {
                    x: 500_000,
                    y: 300_000,
                    width: 120_000,
                    height: 10_000,
                },
                rotation_deg: 71.0,
                flip_h,
                flip_v,
                aspect_ratio_locked: false,
            };
            let scale = (
                group.rect.width as f64 / child_rect.width as f64,
                group.rect.height as f64 / child_rect.height as f64,
            );
            let origin = (
                group.rect.x as f64 - child_rect.x as f64 * scale.0,
                group.rect.y as f64 - child_rect.y as f64 * scale.1,
            );
            let lifted = lift_geometry(&group, child_rect, &child);
            let center = (
                group.rect.x as f64 + group.rect.width as f64 / 2.0,
                group.rect.y as f64 + group.rect.height as f64 / 2.0,
            );
            for (u, v) in [(0.0, 0.0), (1.0, 0.0), (0.0, 1.0), (1.0, 1.0), (0.3, 0.8)] {
                let inside = own_point(&child, scale, origin, u, v);
                let mut offset = (inside.0 - center.0, inside.1 - center.1);
                if group.flip_h {
                    offset.0 = -offset.0;
                }
                if group.flip_v {
                    offset.1 = -offset.1;
                }
                let (sin, cos) = group.rotation_deg.to_radians().sin_cos();
                let drawn = (
                    center.0 + offset.0 * cos - offset.1 * sin,
                    center.1 + offset.0 * sin + offset.1 * cos,
                );
                let free = own_point(&lifted, (1.0, 1.0), (0.0, 0.0), u, v);
                assert!(
                    (drawn.0 - free.0).abs() <= 1.5 && (drawn.1 - free.1).abs() <= 1.5,
                    "flips {flip_h} {flip_v}, point {u} {v}: {drawn:?} != {free:?}"
                );
            }
        }
    }
}
