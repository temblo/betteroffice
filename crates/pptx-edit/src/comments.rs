use pptx_parse::{CommentFlavor, PptxPackage};
use sha2::{Digest, Sha256};
use yrs::types::AsPrelim;
use yrs::{Map, MapPrelim, MapRef, ReadTxn, Transact, TransactionMut, WriteTxn};

use crate::deck::{SourceImport, map_bool, map_number, map_string, required_map};
use crate::{
    BOOTSTRAP_CLIENT_ID, COMMENTS, CommentDraft, CommentReceipt, CommentSnapshot, DeckSession,
    EditCtx, EditError, EditResult, META, MIGRATE_ORIGIN, ShapeRect, ShapeSnapshot,
    doc_with_client_id, hydrate_doc,
};

/// The current UTC time as `YYYY-MM-DDTHH:MM:SS.mmmZ`, or `None` without a clock.
pub(crate) fn now_iso8601() -> Option<String> {
    #[cfg(not(all(target_family = "wasm", target_os = "unknown")))]
    let millis = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .ok()?
        .as_millis() as i64;
    #[cfg(all(target_family = "wasm", target_os = "unknown", feature = "wasm"))]
    let millis = js_sys::Date::now() as i64;
    #[cfg(all(target_family = "wasm", target_os = "unknown", not(feature = "wasm")))]
    let millis: i64 = return None;
    Some(iso8601(millis))
}

pub(crate) fn iso8601(millis: i64) -> String {
    let days = millis.div_euclid(86_400_000);
    let rest = millis.rem_euclid(86_400_000);
    let z = days + 719_468;
    let era = z.div_euclid(146_097);
    let doe = z - era * 146_097;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let day = doy - (153 * mp + 2) / 5 + 1;
    let month = if mp < 10 { mp + 3 } else { mp - 9 };
    let year = yoe + era * 400 + i64::from(month <= 2);
    format!(
        "{year:04}-{month:02}-{day:02}T{:02}:{:02}:{:02}.{:03}Z",
        rest / 3_600_000,
        rest / 60_000 % 60,
        rest / 1000 % 60,
        rest % 1000
    )
}

pub(crate) fn seeded_comment_id(index: usize, source_id: &str) -> String {
    format!("comment:{index}:{source_id}")
}

pub(crate) fn seed_comments(
    txn: &mut TransactionMut<'_>,
    package: &PptxPackage,
    slide_id_by_part: &dyn Fn(&str) -> Option<String>,
) -> EditResult<()> {
    let comments = txn.get_or_insert_map(COMMENTS);
    for (index, comment) in package.comments.iter().enumerate() {
        let Some(slide_id) = slide_id_by_part(&comment.slide_part_path) else {
            continue;
        };
        let author = package
            .comment_authors
            .iter()
            .find(|author| author.id == comment.author_id);
        let id = seeded_comment_id(index, &comment.id);
        let entry = comments.insert(txn, id.as_str(), MapPrelim::default());
        entry.insert(txn, "id", id.as_str());
        entry.insert(txn, "slideId", slide_id.as_str());
        entry.insert(
            txn,
            "author",
            author.map(|author| author.name.as_str()).unwrap_or(""),
        );
        entry.insert(
            txn,
            "initials",
            author.map(|author| author.initials.as_str()).unwrap_or(""),
        );
        entry.insert(txn, "text", comment.text.as_str());
        if let Some(created) = &comment.created {
            entry.insert(txn, "created", created.as_str());
        }
        let anchor = source_anchor(package, &slide_id, comment);
        let (x, y) = anchor
            .as_ref()
            .map_or((comment.x_emu, comment.y_emu), |anchor| {
                (anchor.1, anchor.2)
            });
        entry.insert(txn, "x", x as f64);
        entry.insert(txn, "y", y as f64);
        if let Some((shape_id, _, _)) = &anchor {
            entry.insert(txn, "shapeId", shape_id.as_str());
        }
        if let Some(parent) = &comment.parent_id {
            let parent_index = package.comments.iter().position(|candidate| {
                &candidate.id == parent && candidate.slide_part_path == comment.slide_part_path
            });
            if let Some(parent_index) = parent_index {
                entry.insert(
                    txn,
                    "parentId",
                    seeded_comment_id(parent_index, parent).as_str(),
                );
            }
        }
        entry.insert(
            txn,
            "resolved",
            comment.status.as_deref() == Some("resolved"),
        );
    }
    Ok(())
}

pub(crate) fn import_source_comments(
    session: &DeckSession,
    import: &mut SourceImport<'_>,
) -> EditResult<()> {
    {
        let txn = session.doc.transact();
        let meta = required_map(&txn, META)?;
        if map_bool(&meta, &txn, "commentsPendingSource") != Some(true) {
            return Ok(());
        }
    }
    let bootstrap = doc_with_client_id(BOOTSTRAP_CLIENT_ID);
    hydrate_doc(&bootstrap, &session.encode_state_as_update_v1())?;
    let slide_ids: std::collections::HashMap<_, _> = import
        .source
        .presentation
        .slides
        .iter()
        .enumerate()
        .map(|(index, slide)| {
            (
                slide.part_path.as_str(),
                format!("slide:{index}:{}", slide.id),
            )
        })
        .collect();
    seed_comments(
        &mut bootstrap.transact_mut_with(MIGRATE_ORIGIN),
        import.source,
        &|part| slide_ids.get(part).cloned(),
    )?;
    let update = bootstrap
        .transact()
        .encode_diff_v1(&session.doc.transact().state_vector());
    hydrate_doc(&session.doc, &update)?;
    import.package.comments.clone_from(&import.source.comments);
    import
        .package
        .comment_authors
        .clone_from(&import.source.comment_authors);
    import.package.comment_flavor = import.source.comment_flavor;
    let mut txn = session.doc.transact_mut_with(MIGRATE_ORIGIN);
    let meta = required_map(&txn, META)?;
    meta.insert(
        &mut txn,
        "commentFlavor",
        flavor_key(import.source.comment_flavor.unwrap_or_default()),
    );
    meta.insert(&mut txn, "commentsPendingSource", false);
    Ok(())
}

pub(crate) fn snapshot_comments<T: ReadTxn>(txn: &T) -> EditResult<Vec<CommentSnapshot>> {
    let comments = required_map(txn, COMMENTS)?;
    let mut trees: std::collections::HashMap<String, crate::deck::ShapeTree> =
        std::collections::HashMap::new();
    comment_keys(txn)?
        .iter()
        .map(|key| {
            let mut comment = snapshot_comment(&comments, txn, &key.id)?;
            if let Some(shape_id) = &comment.shape_id {
                let tree = match trees.entry(comment.slide_id.clone()) {
                    std::collections::hash_map::Entry::Occupied(entry) => entry.into_mut(),
                    std::collections::hash_map::Entry::Vacant(entry) => {
                        entry.insert(crate::deck::slide_shape_tree(txn, &comment.slide_id)?)
                    }
                };
                if !tree.contains(shape_id) {
                    comment.shape_id = None;
                }
            }
            Ok(comment)
        })
        .collect()
}

/// A digest of every comment, so a host can tell when they change; `None` without any.
#[cfg(any(feature = "engine", test))]
pub(crate) fn comments_stamp(comments: &[CommentSnapshot]) -> Option<String> {
    if comments.is_empty() {
        return None;
    }
    let digest = Sha256::digest(serde_json::to_vec(comments).ok()?);
    Some(
        digest[..12]
            .iter()
            .map(|byte| format!("{byte:02x}"))
            .collect(),
    )
}

/// A live comment's place in [`snapshot_comments`] order.
pub(crate) struct CommentKey {
    pub id: String,
    pub slide_id: String,
}

/// The live comments, ordered by creation time and id, without reading their text: those on a
/// slide of the deck whose thread still exists.
pub(crate) fn comment_keys<T: ReadTxn>(txn: &T) -> EditResult<Vec<CommentKey>> {
    let comments = required_map(txn, COMMENTS)?;
    let mut keys = Vec::new();
    for (id, value) in comments.iter(txn) {
        let Ok(entry) = value.cast::<MapRef>() else {
            return Err(EditError::InvalidState(format!(
                "comment {id} is not a map"
            )));
        };
        let slide_id = map_string(&entry, txn, "slideId").unwrap_or_default();
        if crate::deck::deck_slide_ref(txn, &slide_id).is_err() || orphaned(&comments, &entry, txn)
        {
            continue;
        }
        keys.push((map_string(&entry, txn, "created"), id.to_owned(), slide_id));
    }
    keys.sort();
    Ok(keys
        .into_iter()
        .map(|(_, id, slide_id)| CommentKey { id, slide_id })
        .collect())
}

pub(crate) fn snapshot_comment<T: ReadTxn>(
    comments: &MapRef,
    txn: &T,
    id: &str,
) -> EditResult<CommentSnapshot> {
    let entry = comments
        .get(txn, id)
        .and_then(|value| value.cast::<MapRef>().ok())
        .ok_or_else(|| EditError::InvalidState(format!("comment {id} is not a map")))?;
    Ok(CommentSnapshot {
        id: id.to_owned(),
        slide_id: map_string(&entry, txn, "slideId").unwrap_or_default(),
        author: map_string(&entry, txn, "author").unwrap_or_default(),
        initials: map_string(&entry, txn, "initials").unwrap_or_default(),
        text: map_string(&entry, txn, "text").unwrap_or_default(),
        created: map_string(&entry, txn, "created"),
        x_emu: map_number(&entry, txn, "x").unwrap_or(0.0) as i64,
        y_emu: map_number(&entry, txn, "y").unwrap_or(0.0) as i64,
        parent_id: live_parent(comments, &entry, txn),
        resolved: map_bool(&entry, txn, "resolved").unwrap_or(false),
        shape_id: map_string(&entry, txn, "shapeId")
            .filter(|shape| crate::deck::shape_ref(txn, shape).is_ok()),
    })
}

/// Whether a reply lost its thread: a comment up its chain of parents is gone, as when a reply
/// meets its thread's deletion from another replica. Such a reply is hidden until undo brings
/// the thread back.
fn orphaned<T: ReadTxn>(comments: &MapRef, entry: &MapRef, txn: &T) -> bool {
    let mut next = map_string(entry, txn, "parentId");
    let mut seen = std::collections::HashSet::new();
    while let Some(id) = next {
        if !seen.insert(id.clone()) || seen.len() > 128 {
            return false;
        }
        let Some(parent) = comments
            .get(txn, &id)
            .and_then(|value| value.cast::<MapRef>().ok())
        else {
            return true;
        };
        next = map_string(&parent, txn, "parentId");
    }
    false
}

/// Promotes alternating levels so undo cannot create nested replies.
fn live_parent<T: ReadTxn>(comments: &MapRef, entry: &MapRef, txn: &T) -> Option<String> {
    let parent_id = map_string(entry, txn, "parentId")?;
    let mut next = Some(parent_id.clone());
    let mut seen = std::collections::HashSet::new();
    let mut depth = 0;
    while let Some(id) = next {
        if !seen.insert(id.clone()) || depth == 128 {
            return None;
        }
        let Some(parent) = comments
            .get(txn, &id)
            .and_then(|value| value.cast::<MapRef>().ok())
        else {
            break;
        };
        depth += 1;
        next = map_string(&parent, txn, "parentId");
    }
    (depth % 2 == 1).then_some(parent_id)
}

/// The comments `snapshot_comments` returns for a doc `seed_comments` wrote,
/// computed without materializing a scratch document.
pub(crate) fn baseline_comments(
    package: &PptxPackage,
    slide_id_by_part: &dyn Fn(&str) -> Option<String>,
) -> Vec<CommentSnapshot> {
    let mut parents: std::collections::HashMap<String, Option<String>> =
        std::collections::HashMap::new();
    let mut comments = Vec::new();
    for (index, comment) in package.comments.iter().enumerate() {
        let Some(slide_id) = slide_id_by_part(&comment.slide_part_path) else {
            continue;
        };
        let author = package
            .comment_authors
            .iter()
            .find(|author| author.id == comment.author_id);
        let id = seeded_comment_id(index, &comment.id);
        let parent_id = comment.parent_id.as_ref().and_then(|parent| {
            package
                .comments
                .iter()
                .position(|candidate| {
                    &candidate.id == parent && candidate.slide_part_path == comment.slide_part_path
                })
                .map(|parent_index| seeded_comment_id(parent_index, parent))
        });
        parents.insert(id.clone(), parent_id.clone());
        let anchor = source_anchor(package, &slide_id, comment);
        let (x, y) = anchor
            .as_ref()
            .map_or((comment.x_emu, comment.y_emu), |anchor| {
                (anchor.1, anchor.2)
            });
        comments.push(CommentSnapshot {
            id,
            slide_id,
            author: author.map(|author| author.name.clone()).unwrap_or_default(),
            initials: author
                .map(|author| author.initials.clone())
                .unwrap_or_default(),
            text: comment.text.clone(),
            created: comment.created.clone(),
            x_emu: x as f64 as i64,
            y_emu: y as f64 as i64,
            parent_id,
            resolved: comment.status.as_deref() == Some("resolved"),
            shape_id: anchor.map(|(shape_id, _, _)| shape_id),
        });
    }
    for comment in &mut comments {
        if let Some(parent_id) = comment.parent_id.take() {
            comment.parent_id = baseline_parent(&parents, parent_id);
        }
    }
    comments.sort_by(|left, right| {
        left.created
            .cmp(&right.created)
            .then_with(|| left.id.cmp(&right.id))
    });
    comments
}

/// `live_parent` over the seeded map: a reply keeps its parent only when the
/// chain depth above it is odd.
fn baseline_parent(
    parents: &std::collections::HashMap<String, Option<String>>,
    parent_id: String,
) -> Option<String> {
    let mut next = Some(parent_id.clone());
    let mut seen = std::collections::HashSet::new();
    let mut depth = 0;
    while let Some(id) = next {
        if !seen.insert(id.clone()) || depth == 128 {
            return None;
        }
        let Some(parent) = parents.get(&id) else {
            break;
        };
        depth += 1;
        next = parent.clone();
    }
    (depth % 2 == 1).then_some(parent_id)
}

pub(crate) fn copied_comment_id(slide_id: &str, comment_id: &str) -> String {
    format!(
        "comment:copy:{}",
        derived_guid(&format!("{slide_id}:{comment_id}"))
    )
}

pub(crate) fn duplicate_comments<T: ReadTxn>(
    txn: &T,
    slide_id: &str,
    new_slide_id: &str,
) -> EditResult<Vec<(String, MapPrelim)>> {
    let comments = required_map(txn, COMMENTS)?;
    let rename = |id: &str| copied_comment_id(new_slide_id, id);
    let mut copies = Vec::new();
    for comment in snapshot_comments(txn)?
        .into_iter()
        .filter(|comment| comment.slide_id == slide_id)
    {
        let entry = comment_ref(&comments, txn, &comment.id)?;
        let id = rename(&comment.id);
        let mut copy = entry.as_prelim(txn);
        copy.insert("id".into(), id.clone().into());
        copy.insert("slideId".into(), new_slide_id.to_owned().into());
        let origin = map_string(&entry, txn, "copyOrigin").unwrap_or_else(|| comment.id.clone());
        copy.insert("copyOrigin".into(), origin.into());
        if let Some(parent) = comment.parent_id {
            copy.insert("parentId".into(), rename(&parent).into());
        } else {
            copy.remove("parentId");
        }
        match &comment.shape_id {
            Some(shape_id) => {
                let copied = crate::deck::duplicated_shape_id(slide_id, new_slide_id, shape_id);
                copy.insert("shapeId".into(), copied.into());
            }
            None => {
                copy.remove("shapeId");
            }
        }
        copies.push((id, copy));
    }
    Ok(copies)
}

pub(crate) fn comment_copy_origins<T: ReadTxn>(
    txn: &T,
) -> EditResult<std::collections::HashMap<String, String>> {
    let comments = required_map(txn, COMMENTS)?;
    let mut origins = std::collections::HashMap::new();
    for (id, value) in comments.iter(txn) {
        let Ok(entry) = value.cast::<MapRef>() else {
            return Err(EditError::InvalidState(format!(
                "comment {id} is not a map"
            )));
        };
        if let Some(origin) = map_string(&entry, txn, "copyOrigin") {
            origins.insert(id.to_owned(), origin);
        }
    }
    Ok(origins)
}

pub(crate) fn snapshot_flavor<T: ReadTxn>(txn: &T) -> EditResult<CommentFlavor> {
    let meta = required_map(txn, META)?;
    Ok(match map_string(&meta, txn, "commentFlavor").as_deref() {
        Some("modern") => CommentFlavor::Modern,
        _ => CommentFlavor::Legacy,
    })
}

pub(crate) fn flavor_key(flavor: CommentFlavor) -> &'static str {
    match flavor {
        CommentFlavor::Legacy => "legacy",
        CommentFlavor::Modern => "modern",
    }
}

/// A shape's box in its parent's space and, for a group, the child space its box maps.
#[derive(Clone, Copy, Debug)]
pub(crate) struct AnchorBox {
    pub rect: ShapeRect,
    pub child: Option<ShapeRect>,
}

/// The slide-space top-left corner of the last of `chain`, the boxes from a top-level shape down
/// to a comment's shape, each group's child space mapped onto its box, rotation aside: where a
/// modern comment's `pos` on that shape is measured from.
pub(crate) fn anchor_origin(chain: &[AnchorBox]) -> (i64, i64) {
    let Some((leaf, groups)) = chain.split_last() else {
        return (0, 0);
    };
    let (mut x, mut y) = (leaf.rect.x as f64, leaf.rect.y as f64);
    for group in groups.iter().rev() {
        let child = group.child.unwrap_or(group.rect);
        let scale = |extent: i64, inner: i64| {
            if inner > 0 {
                extent as f64 / inner as f64
            } else {
                1.0
            }
        };
        x = group.rect.x as f64 + (x - child.x as f64) * scale(group.rect.width, child.width);
        y = group.rect.y as f64 + (y - child.y as f64) * scale(group.rect.height, child.height);
    }
    (x.round() as i64, y.round() as i64)
}

/// The path of `shape_id` in a slide's shapes, as save writes them, and its anchor boxes.
pub(crate) fn snapshot_anchor(
    shapes: &[ShapeSnapshot],
    shape_id: &str,
) -> Option<(Vec<usize>, Vec<AnchorBox>)> {
    for (index, shape) in shapes.iter().enumerate() {
        let own = match &shape.inherited {
            Some(inherited) => ShapeRect {
                x: inherited.x,
                y: inherited.y,
                width: inherited.width,
                height: inherited.height,
            },
            None => ShapeRect {
                x: shape.x,
                y: shape.y,
                width: shape.width,
                height: shape.height,
            },
        };
        let anchor = AnchorBox {
            rect: own,
            child: shape.child_rect,
        };
        if shape.id == shape_id {
            return Some((vec![index], vec![anchor]));
        }
        if let Some((mut path, mut chain)) = snapshot_anchor(&shape.children, shape_id) {
            path.insert(0, index);
            chain.insert(0, anchor);
            return Some((path, chain));
        }
    }
    None
}

/// The seeded shape a modern source comment is anchored to, and the comment's point on the slide.
fn source_anchor(
    package: &PptxPackage,
    slide_id: &str,
    comment: &pptx_parse::Comment,
) -> Option<(String, i64, i64)> {
    let target = comment.shape_id.filter(|_| comment.parent_id.is_none())?;
    let slide = package
        .slides
        .iter()
        .find(|slide| slide.part_path == comment.slide_part_path)?;
    let context = crate::inherit::SlideContext::new(
        package,
        Some(&slide.part_path),
        slide.layout_part_path.as_deref(),
    );
    let (path, chain) = node_anchor(&slide.shapes, target, &context)?;
    let (x, y) = anchor_origin(&chain);
    Some((
        crate::deck::seeded_shape_id(slide_id, &path),
        x.saturating_add(comment.x_emu),
        y.saturating_add(comment.y_emu),
    ))
}

/// [`snapshot_anchor`] over a slide's source shapes, by `cNvPr/@id`, with a seeded path.
fn node_anchor(
    nodes: &[pptx_parse::ShapeNode],
    target: u32,
    context: &crate::inherit::SlideContext<'_>,
) -> Option<(String, Vec<AnchorBox>)> {
    for (index, node) in nodes.iter().enumerate() {
        let base = crate::deck::shape_base(node);
        let transform = &base.transform;
        let inherited = (transform.width <= 0 || transform.height <= 0)
            .then(|| {
                crate::inherit::inherited_transform(context, base.id, base.placeholder.as_ref())
            })
            .flatten()
            .unwrap_or(transform);
        let child = match node {
            pptx_parse::ShapeNode::Group(_) => Some(crate::deck::group_child_rect(transform)),
            _ => None,
        };
        let anchor = AnchorBox {
            rect: ShapeRect {
                x: inherited.x,
                y: inherited.y,
                width: inherited.width,
                height: inherited.height,
            },
            child,
        };
        if base.id == target {
            return Some((index.to_string(), vec![anchor]));
        }
        if let pptx_parse::ShapeNode::Group(group) = node
            && let Some((path, mut chain)) = node_anchor(&group.children, target, context)
        {
            chain.insert(0, anchor);
            return Some((format!("{index}.{path}"), chain));
        }
    }
    None
}

pub(crate) fn derived_guid(seed: &str) -> String {
    let digest = Sha256::digest(seed.as_bytes());
    let hex: String = digest
        .iter()
        .take(16)
        .map(|byte| format!("{byte:02X}"))
        .collect();
    format!(
        "{{{}-{}-{}-{}-{}}}",
        &hex[0..8],
        &hex[8..12],
        &hex[12..16],
        &hex[16..20],
        &hex[20..32]
    )
}

impl DeckSession {
    #[allow(clippy::too_many_arguments)]
    pub fn add_comment(
        &self,
        context: &EditCtx,
        slide_id: &str,
        author: &str,
        initials: &str,
        text: &str,
        created: &str,
        x_emu: i64,
        y_emu: i64,
    ) -> EditResult<CommentReceipt> {
        self.add_comment_draft(
            context,
            slide_id,
            &CommentDraft {
                author: author.to_owned(),
                initials: initials.to_owned(),
                text: text.to_owned(),
                created: created.to_owned(),
                x_emu: Some(x_emu),
                y_emu: Some(y_emu),
                shape_id: None,
            },
        )
    }

    /// Adds a root comment at a point of the slide or on one of its shapes.
    pub fn add_comment_draft(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &CommentDraft,
    ) -> EditResult<CommentReceipt> {
        let (comments, x_emu, y_emu) = self.check_comment_draft(slide_id, draft)?;
        self.automatic_undo_barrier();
        let comment_id = self.next_id("comment");
        let mut txn = self.transact_for(context);
        let entry = comments.insert(&mut txn, comment_id.as_str(), MapPrelim::default());
        entry.insert(&mut txn, "id", comment_id.as_str());
        entry.insert(&mut txn, "slideId", slide_id);
        entry.insert(&mut txn, "author", draft.author.as_str());
        entry.insert(&mut txn, "initials", draft.initials.as_str());
        entry.insert(&mut txn, "text", draft.text.as_str());
        entry.insert(&mut txn, "created", draft.created.as_str());
        entry.insert(&mut txn, "x", x_emu as f64);
        entry.insert(&mut txn, "y", y_emu as f64);
        if let Some(shape_id) = &draft.shape_id {
            entry.insert(&mut txn, "shapeId", shape_id.as_str());
        }
        entry.insert(&mut txn, "resolved", false);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(CommentReceipt {
            comment_id,
            slide_id: slide_id.to_owned(),
            parent_id: None,
            resolved: false,
        })
    }

    /// The comments map and the point a draft lands on, or why it cannot be added.
    pub(crate) fn check_comment_draft(
        &self,
        slide_id: &str,
        draft: &CommentDraft,
    ) -> EditResult<(MapRef, i64, i64)> {
        validate_fields(&draft.author, &draft.initials, &draft.text, &draft.created)?;
        if draft.text.is_empty() {
            return Err(EditError::InvalidComment("comment text is empty".into()));
        }
        for value in [draft.x_emu, draft.y_emu].into_iter().flatten() {
            check_coordinate(value)?;
        }
        let txn = self.doc.transact();
        crate::deck::deck_slide_ref(&txn, slide_id)?;
        let (x_emu, y_emu) = match &draft.shape_id {
            None => (draft.x_emu.unwrap_or(0), draft.y_emu.unwrap_or(0)),
            Some(shape_id) => {
                let tree = crate::deck::slide_shape_tree(&txn, slide_id)?;
                if !tree.contains(shape_id) {
                    return Err(EditError::ShapeNotFound(shape_id.clone()));
                }
                let mut top = shape_id.clone();
                while let Some(Some(parent)) = tree.parents.get(&top) {
                    top = parent.clone();
                }
                let rect = crate::deck::shape_rect(&crate::deck::shape_ref(&txn, &top)?, &txn)?;
                (
                    draft
                        .x_emu
                        .unwrap_or_else(|| rect.x.saturating_add(rect.width)),
                    draft.y_emu.unwrap_or(rect.y),
                )
            }
        };
        check_coordinate(x_emu)?;
        check_coordinate(y_emu)?;
        Ok((required_map(&txn, COMMENTS)?, x_emu, y_emu))
    }

    /// Replaces a comment's or reply's text.
    pub fn set_comment_text(
        &self,
        context: &EditCtx,
        comment_id: &str,
        text: &str,
    ) -> EditResult<CommentReceipt> {
        let (entry, receipt, unchanged) = self.check_comment_text(comment_id, text)?;
        if unchanged {
            return Ok(receipt);
        }
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        entry.insert(&mut txn, "text", text);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(receipt)
    }

    pub(crate) fn check_comment_text(
        &self,
        comment_id: &str,
        text: &str,
    ) -> EditResult<(MapRef, CommentReceipt, bool)> {
        crate::model::validate_xml_text(text)?;
        if text.is_empty() {
            return Err(EditError::InvalidComment("comment text is empty".into()));
        }
        let txn = self.doc.transact();
        let comments = required_map(&txn, COMMENTS)?;
        let entry = comment_ref(&comments, &txn, comment_id)?;
        let receipt = CommentReceipt {
            comment_id: comment_id.to_owned(),
            slide_id: map_string(&entry, &txn, "slideId").unwrap_or_default(),
            parent_id: live_parent(&comments, &entry, &txn),
            resolved: map_bool(&entry, &txn, "resolved").unwrap_or(false),
        };
        let unchanged = map_string(&entry, &txn, "text").as_deref() == Some(text);
        Ok((entry, receipt, unchanged))
    }

    pub fn reply_to_comment(
        &self,
        context: &EditCtx,
        comment_id: &str,
        author: &str,
        initials: &str,
        text: &str,
        created: &str,
    ) -> EditResult<CommentReceipt> {
        validate_fields(author, initials, text, created)?;
        if text.is_empty() {
            return Err(EditError::InvalidComment("reply text is empty".into()));
        }
        let (comments, slide_id) = {
            let txn = self.doc.transact();
            let comments = required_map(&txn, COMMENTS)?;
            let parent = comment_ref(&comments, &txn, comment_id)?;
            if live_parent(&comments, &parent, &txn).is_some() {
                return Err(EditError::InvalidComment(
                    "replies cannot be nested below a reply".into(),
                ));
            }
            let slide_id = map_string(&parent, &txn, "slideId").unwrap_or_default();
            (comments, slide_id)
        };
        self.automatic_undo_barrier();
        let reply_id = self.next_id("comment");
        let mut txn = self.transact_for(context);
        let entry = comments.insert(&mut txn, reply_id.as_str(), MapPrelim::default());
        entry.insert(&mut txn, "id", reply_id.as_str());
        entry.insert(&mut txn, "slideId", slide_id.as_str());
        entry.insert(&mut txn, "author", author);
        entry.insert(&mut txn, "initials", initials);
        entry.insert(&mut txn, "text", text);
        entry.insert(&mut txn, "created", created);
        entry.insert(&mut txn, "x", 0.0);
        entry.insert(&mut txn, "y", 0.0);
        entry.insert(&mut txn, "parentId", comment_id);
        entry.insert(&mut txn, "resolved", false);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(CommentReceipt {
            comment_id: reply_id,
            slide_id,
            parent_id: Some(comment_id.to_owned()),
            resolved: false,
        })
    }

    pub fn set_comment_position(
        &self,
        context: &EditCtx,
        comment_id: &str,
        x_emu: i64,
        y_emu: i64,
    ) -> EditResult<CommentReceipt> {
        check_coordinate(x_emu)?;
        check_coordinate(y_emu)?;
        let (entry, slide_id, resolved) = {
            let txn = self.doc.transact();
            let comments = required_map(&txn, COMMENTS)?;
            let entry = comment_ref(&comments, &txn, comment_id)?;
            if live_parent(&comments, &entry, &txn).is_some() {
                return Err(EditError::InvalidComment(
                    "replies share their root comment position".into(),
                ));
            }
            let slide_id = map_string(&entry, &txn, "slideId").unwrap_or_default();
            let resolved = map_bool(&entry, &txn, "resolved").unwrap_or(false);
            (entry, slide_id, resolved)
        };
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        entry.insert(&mut txn, "x", x_emu as f64);
        entry.insert(&mut txn, "y", y_emu as f64);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(CommentReceipt {
            comment_id: comment_id.to_owned(),
            slide_id,
            parent_id: None,
            resolved,
        })
    }

    pub fn set_comment_status(
        &self,
        context: &EditCtx,
        comment_id: &str,
        resolved: bool,
    ) -> EditResult<CommentReceipt> {
        let (entry, slide_id, parent_id) = {
            let txn = self.doc.transact();
            require_modern(&txn)?;
            let comments = required_map(&txn, COMMENTS)?;
            let entry = comment_ref(&comments, &txn, comment_id)?;
            let slide_id = map_string(&entry, &txn, "slideId").unwrap_or_default();
            let parent_id = live_parent(&comments, &entry, &txn);
            (entry, slide_id, parent_id)
        };
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        entry.insert(&mut txn, "resolved", resolved);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(CommentReceipt {
            comment_id: comment_id.to_owned(),
            slide_id,
            parent_id,
            resolved,
        })
    }

    pub fn remove_comment(
        &self,
        context: &EditCtx,
        comment_id: &str,
    ) -> EditResult<CommentReceipt> {
        let txn = self.doc.transact();
        let comments = required_map(&txn, COMMENTS)?;
        let entry = comment_ref(&comments, &txn, comment_id)?;
        let slide_id = map_string(&entry, &txn, "slideId").unwrap_or_default();
        let parent_id = live_parent(&comments, &entry, &txn);
        let resolved = map_bool(&entry, &txn, "resolved").unwrap_or(false);
        let mut replies: Vec<String> = comments
            .iter(&txn)
            .filter_map(|(id, value)| {
                let entry = value.cast::<MapRef>().ok()?;
                (map_string(&entry, &txn, "parentId").as_deref() == Some(comment_id))
                    .then(|| id.to_owned())
            })
            .collect();
        replies.sort();
        drop(txn);
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        for reply in replies {
            comments.remove(&mut txn, &reply);
        }
        comments.remove(&mut txn, comment_id);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(CommentReceipt {
            comment_id: comment_id.to_owned(),
            slide_id,
            parent_id,
            resolved,
        })
    }

    pub fn set_comment_flavor(
        &self,
        context: &EditCtx,
        flavor: CommentFlavor,
    ) -> EditResult<CommentFlavor> {
        let meta = {
            let txn = self.doc.transact();
            if !comment_keys(&txn)?.is_empty() {
                return Err(EditError::InvalidComment(
                    "the comment flavour is fixed once a deck has comments".into(),
                ));
            }
            required_map(&txn, META)?
        };
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        meta.insert(&mut txn, "commentFlavor", flavor_key(flavor));
        drop(txn);
        self.automatic_undo_barrier();
        Ok(flavor)
    }

    pub fn comments(&self) -> EditResult<Vec<CommentSnapshot>> {
        snapshot_comments(&self.doc.transact())
    }

    pub fn comment_flavor(&self) -> EditResult<CommentFlavor> {
        snapshot_flavor(&self.doc.transact())
    }
}

fn check_coordinate(value: i64) -> EditResult<()> {
    const MAX_COORDINATE: u64 = (1_u64 << 53) - 1;
    if value.unsigned_abs() > MAX_COORDINATE {
        return Err(EditError::InvalidComment(
            "coordinates exceed safe integer range".into(),
        ));
    }
    Ok(())
}

fn validate_fields(author: &str, initials: &str, text: &str, created: &str) -> EditResult<()> {
    for value in [author, initials, text, created] {
        crate::model::validate_xml_text(value)?;
    }
    Ok(())
}

fn require_modern<T: ReadTxn>(txn: &T) -> EditResult<()> {
    match snapshot_flavor(txn)? {
        CommentFlavor::Modern => Ok(()),
        CommentFlavor::Legacy => Err(EditError::InvalidComment(
            "resolved: legacy comments cannot represent status; use a deck with modern comments"
                .into(),
        )),
    }
}

/// A comment an edit can name: not a reply whose thread is gone.
fn comment_ref<T: ReadTxn>(comments: &MapRef, txn: &T, comment_id: &str) -> EditResult<MapRef> {
    comments
        .get(txn, comment_id)
        .and_then(|value| value.cast::<MapRef>().ok())
        .filter(|entry| !orphaned(comments, entry, txn))
        .ok_or_else(|| EditError::CommentNotFound(comment_id.to_owned()))
}
