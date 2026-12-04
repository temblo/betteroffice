//! Slide transitions and the effects of each slide's main animation sequence.
//!
//! A slide's transition is its source part's, with each field an edit set kept on the slide
//! entry, so edits to different fields merge. Effects live in [`ANIMATIONS`] by id, each naming
//! its slide; the slide entry's `animations` array orders them. The array comes from a client
//! derived from the slide, so replicas that start it at once start one array. Effects a migrated
//! deck imported from its source file stay out of the array until an edit lists them, and play
//! first. An effect whose shape is gone is not read, so deleting a shape removes its effects.

use std::collections::{HashMap, HashSet};

use pptx_parse::{
    AnimationClass, AnimationEffect, AnimationTrigger, PptxPackage, ShapeNode, Slide,
    SlideTransition, TRANSITION_KINDS, animation_default_amount, animation_directions,
    animation_effects, transition_directions, transition_takes_black,
};
use serde::{Deserialize, Deserializer, Serialize};
use yrs::{
    Any, Array, ArrayPrelim, ArrayRef, Map, MapPrelim, MapRef, Out, ReadTxn, Transact,
    TransactionMut, WriteTxn,
};

use crate::deck::{
    ShapeTree, deck_slide_ref, map_bool, map_number, map_string, out_string, seeded_shape_id,
    shape_base, slide_shape_tree, source_slide,
};
use crate::{
    ANIMATIONS, DeckSession, EditCtx, EditError, EditResult, ShapeSnapshot, SlideSnapshot,
};

const KIND: &str = "transitionKind";
const DIRECTION: &str = "transitionDirection";
const BLACK: &str = "transitionThroughBlack";
const DURATION: &str = "transitionDurationMs";
const ON_CLICK: &str = "transitionAdvanceOnClick";
const AFTER: &str = "transitionAdvanceAfterMs";
const TRANSITION_KEYS: [&str; 6] = [KIND, DIRECTION, BLACK, DURATION, ON_CLICK, AFTER];
/// The slide entry's array of effect ids.
const ORDER: &str = "animations";
const MAX_TRANSITION_MS: u32 = 60_000;
const MAX_ADVANCE_MS: u32 = 86_400_000;
const MAX_EFFECT_MS: u32 = 600_000;
const MAX_DELAY_MS: u32 = 3_600_000;
/// Effects one slide holds at most.
pub const MAX_ANIMATIONS: usize = 1_000;

/// A change to a slide's transition: each field given replaces that field.
#[derive(Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TransitionPatch {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub kind: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub direction: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub through_black: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub duration_ms: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub advance_on_click: Option<bool>,
    /// `null` stops advancing after a time.
    #[serde(
        default,
        deserialize_with = "present",
        skip_serializing_if = "Option::is_none"
    )]
    pub advance_after_ms: Option<Option<u32>>,
}

fn present<'de, D: Deserializer<'de>, T: Deserialize<'de>>(
    deserializer: D,
) -> Result<Option<Option<T>>, D::Error> {
    Option::deserialize(deserializer).map(Some)
}

/// One effect of a slide's main sequence.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AnimationSnapshot {
    pub id: String,
    /// The shape it plays on; `None` for an effect on something the deck does not model.
    pub shape_id: Option<String>,
    pub class: AnimationClass,
    /// A modeled effect; `None` plays as appear or disappear and keeps its XML on save.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub effect: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub direction: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub amount: Option<f64>,
    pub trigger: AnimationTrigger,
    pub delay_ms: u32,
    pub duration_ms: u32,
    /// The shape's text builds one first-level paragraph after another.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub by_paragraph: bool,
    /// The first and last paragraph an effect on part of the text plays on.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub paragraphs: Option<[u32; 2]>,
    /// The source effect nodes save writes again while the effect keeps its settings.
    #[serde(skip)]
    pub(crate) source_nodes: Vec<u32>,
    #[serde(skip)]
    pub(crate) group_id: Option<u32>,
    /// The source shape an effect on an unmodeled element names.
    #[serde(skip)]
    pub(crate) source_shape: Option<u32>,
}

/// A new effect on a shape.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct AnimationDraft {
    pub shape_id: String,
    pub class: AnimationClass,
    pub effect: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub direction: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub amount: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub trigger: Option<AnimationTrigger>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub delay_ms: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub duration_ms: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub by_paragraph: Option<bool>,
    /// Its place in the slide's sequence; last when omitted.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub index: Option<u32>,
}

/// A change to an effect: each field given replaces that setting.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct AnimationPatch {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub class: Option<AnimationClass>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub effect: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub direction: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub amount: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub trigger: Option<AnimationTrigger>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub delay_ms: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub duration_ms: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub by_paragraph: Option<bool>,
}

/// What a slideshow needs to play a slide: its transition, its effects, and the shapes inside
/// each animated group.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideMotion {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub transition: Option<SlideTransition>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub animations: Vec<AnimationSnapshot>,
    /// The shapes under each animated group, by the group's id.
    #[serde(default, skip_serializing_if = "std::collections::BTreeMap::is_empty")]
    pub members: std::collections::BTreeMap<String, Vec<String>>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AnimationReceipt {
    pub slide_id: String,
    pub animation_id: String,
    /// Its place in the slide's sequence.
    pub index: u32,
}

fn invalid(message: impl Into<String>) -> EditError {
    EditError::InvalidAnimation(message.into())
}

/// How long a newly chosen transition kind plays.
pub fn default_transition_duration(kind: &str) -> u32 {
    match kind {
        "none" => 0,
        "cut" => 500,
        "fade" => 700,
        "split" => 1500,
        "reveal" => 1600,
        _ => 1000,
    }
}

/// How long a newly chosen effect plays.
pub fn default_effect_duration(effect: &str) -> u32 {
    match effect {
        "appear" => 0,
        "float" => 1000,
        "spin" | "growShrink" | "transparency" => 2000,
        _ => 500,
    }
}

/// A modeled transition with a direction and black pass its kind takes.
pub(crate) fn normalized_transition(mut transition: SlideTransition) -> SlideTransition {
    if !TRANSITION_KINDS.contains(&transition.kind.as_str()) {
        return transition;
    }
    let directions = transition_directions(&transition.kind);
    if directions.is_empty() {
        transition.direction = None;
    } else if !transition
        .direction
        .as_deref()
        .is_some_and(|direction| directions.contains(&direction))
    {
        transition.direction = Some(directions[0].to_owned());
    }
    if !transition_takes_black(&transition.kind) {
        transition.through_black = false;
    }
    if transition.kind == "none" {
        transition.duration_ms = 0;
    }
    transition
}

/// The slide's transition: its source part's with the fields edits set; `None` when it has none.
pub(crate) fn slide_transition<T: ReadTxn>(
    slide: &MapRef,
    txn: &T,
    package: &PptxPackage,
) -> Option<SlideTransition> {
    let source_part_path = map_string(slide, txn, "sourcePartPath");
    let source = source_slide(package, source_part_path.as_deref())
        .and_then(|source| source.transition.clone());
    if !TRANSITION_KEYS
        .iter()
        .any(|key| slide.contains_key(txn, key))
    {
        return source;
    }
    let mut transition = source.unwrap_or_else(SlideTransition::none);
    if let Some(kind) = map_string(slide, txn, KIND) {
        transition.kind = kind;
    }
    match slide.get(txn, DIRECTION) {
        Some(Out::Any(Any::String(direction))) => {
            transition.direction = Some(direction.to_string())
        }
        Some(Out::Any(Any::Null)) => transition.direction = None,
        _ => {}
    }
    if let Some(black) = map_bool(slide, txn, BLACK) {
        transition.through_black = black;
    }
    if let Some(duration) = map_number(slide, txn, DURATION) {
        transition.duration_ms = duration.clamp(0.0, f64::from(MAX_TRANSITION_MS)) as u32;
    }
    if let Some(click) = map_bool(slide, txn, ON_CLICK) {
        transition.advance_on_click = click;
    }
    match slide.get(txn, AFTER) {
        Some(Out::Any(Any::Null)) => transition.advance_after_ms = None,
        _ => {
            if let Some(after) = map_number(slide, txn, AFTER) {
                transition.advance_after_ms =
                    Some(after.clamp(0.0, f64::from(MAX_ADVANCE_MS)) as u32);
            }
        }
    }
    let transition = normalized_transition(transition);
    (!transition.is_none()).then_some(transition)
}

/// The transition `patch` makes of `current`, and the slide entry keys to write.
fn patched_transition(
    current: &SlideTransition,
    patch: &TransitionPatch,
) -> EditResult<(SlideTransition, Vec<(&'static str, Any)>)> {
    let mut next = current.clone();
    let mut writes: Vec<(&'static str, Any)> = Vec::new();
    if let Some(kind) = &patch.kind {
        if !TRANSITION_KINDS.contains(&kind.as_str()) {
            return Err(invalid(format!(
                "transition kind {kind:?} is not one of {}",
                TRANSITION_KINDS.join(", ")
            )));
        }
        if *kind != current.kind {
            next.kind = kind.clone();
            writes.push((KIND, Any::from(kind.as_str())));
            if next.duration_ms == 0 && patch.duration_ms.is_none() {
                next.duration_ms = default_transition_duration(kind);
                writes.push((DURATION, Any::from(f64::from(next.duration_ms))));
            }
            if patch.through_black.is_none() {
                next.through_black = next.through_black && transition_takes_black(kind);
                writes.push((BLACK, Any::from(next.through_black)));
            }
        }
    }
    let kind = next.kind.clone();
    let modeled = TRANSITION_KINDS.contains(&kind.as_str());
    if let Some(direction) = &patch.direction {
        let directions = transition_directions(&kind);
        if !modeled || !directions.contains(&direction.as_str()) {
            return Err(invalid(format!(
                "a {kind} transition takes {}",
                if directions.is_empty() {
                    "no direction".to_owned()
                } else {
                    format!("a direction of {}", directions.join(", "))
                }
            )));
        }
        next.direction = Some(direction.clone());
        writes.push((DIRECTION, Any::from(direction.as_str())));
    } else if modeled && next.kind != current.kind {
        let directions = transition_directions(&kind);
        let kept = next
            .direction
            .as_deref()
            .filter(|direction| directions.contains(direction));
        next.direction = kept.or(directions.first().copied()).map(str::to_owned);
        writes.push((
            DIRECTION,
            next.direction.as_deref().map_or(Any::Null, Any::from),
        ));
    }
    if let Some(black) = patch.through_black {
        if black && !transition_takes_black(&kind) {
            return Err(invalid(format!(
                "a {kind} transition cannot pass through black"
            )));
        }
        next.through_black = black;
        writes.push((BLACK, Any::from(black)));
    }
    if let Some(duration) = patch.duration_ms {
        if duration > MAX_TRANSITION_MS || (duration == 0 && kind != "none") {
            return Err(invalid(format!(
                "a transition lasts 1 to {MAX_TRANSITION_MS} ms"
            )));
        }
        next.duration_ms = duration;
        writes.push((DURATION, Any::from(f64::from(duration))));
    }
    if let Some(click) = patch.advance_on_click {
        next.advance_on_click = click;
        writes.push((ON_CLICK, Any::from(click)));
    }
    if let Some(after) = patch.advance_after_ms {
        if after.is_some_and(|after| after > MAX_ADVANCE_MS) {
            return Err(invalid(format!(
                "a slide advances after at most {MAX_ADVANCE_MS} ms"
            )));
        }
        next.advance_after_ms = after;
        writes.push((
            AFTER,
            after.map_or(Any::Null, |after| Any::from(f64::from(after))),
        ));
    }
    Ok((normalized_transition(next), writes))
}

/// Checks a patch against the slide's transition, as a batch plans it.
pub(crate) fn check_transition_patch(
    current: Option<&SlideTransition>,
    patch: &TransitionPatch,
) -> EditResult<bool> {
    let current = current.cloned().unwrap_or_else(SlideTransition::none);
    let (next, _) = patched_transition(&current, patch)?;
    Ok(Some(next).filter(|next| !next.is_none())
        != Some(current).filter(|current| !current.is_none()))
}

fn class_name(class: AnimationClass) -> &'static str {
    match class {
        AnimationClass::Entrance => "entrance",
        AnimationClass::Exit => "exit",
        AnimationClass::Emphasis => "emphasis",
        AnimationClass::Path => "path",
        AnimationClass::Verb => "verb",
        AnimationClass::Media => "media",
    }
}

fn class_from(name: &str) -> Option<AnimationClass> {
    Some(match name {
        "entrance" => AnimationClass::Entrance,
        "exit" => AnimationClass::Exit,
        "emphasis" => AnimationClass::Emphasis,
        "path" => AnimationClass::Path,
        "verb" => AnimationClass::Verb,
        "media" => AnimationClass::Media,
        _ => return None,
    })
}

fn trigger_name(trigger: AnimationTrigger) -> &'static str {
    match trigger {
        AnimationTrigger::OnClick => "onClick",
        AnimationTrigger::WithPrevious => "withPrevious",
        AnimationTrigger::AfterPrevious => "afterPrevious",
    }
}

fn trigger_from(name: &str) -> AnimationTrigger {
    match name {
        "withPrevious" => AnimationTrigger::WithPrevious,
        "afterPrevious" => AnimationTrigger::AfterPrevious,
        _ => AnimationTrigger::OnClick,
    }
}

/// Seeded shape ids by `p:cNvPr/@id`, the first shape holding each id winning.
fn seeded_ids_by_source(slide_id: &str, shapes: &[ShapeNode]) -> HashMap<u32, String> {
    fn walk(slide_id: &str, path: &str, node: &ShapeNode, ids: &mut HashMap<u32, String>) {
        ids.entry(shape_base(node).id)
            .or_insert_with(|| seeded_shape_id(slide_id, path));
        if let ShapeNode::Group(group) = node {
            for (index, child) in group.children.iter().enumerate() {
                walk(slide_id, &format!("{path}.{index}"), child, ids);
            }
        }
    }
    let mut ids = HashMap::new();
    for (index, node) in shapes.iter().enumerate() {
        walk(slide_id, &index.to_string(), node, &mut ids);
    }
    ids
}

fn seeded_animation_id(slide_id: &str, index: usize) -> String {
    format!("{slide_id}:animation:{index}")
}

/// The effects a source slide seeds, as the live model reads them back.
pub(crate) fn baseline_animations(slide_id: &str, slide: &Slide) -> Vec<AnimationSnapshot> {
    let ids = seeded_ids_by_source(slide_id, &slide.shapes);
    slide
        .animations
        .iter()
        .enumerate()
        .map(|(index, effect)| seeded_snapshot(seeded_animation_id(slide_id, index), effect, &ids))
        .collect()
}

fn seeded_snapshot(
    id: String,
    effect: &AnimationEffect,
    ids: &HashMap<u32, String>,
) -> AnimationSnapshot {
    let shape_id = effect.shape_id.and_then(|spid| ids.get(&spid).cloned());
    AnimationSnapshot {
        id,
        source_shape: if shape_id.is_none() {
            effect.shape_id
        } else {
            None
        },
        shape_id,
        class: effect.class,
        effect: effect.effect.clone(),
        direction: effect.direction.clone(),
        amount: effect.amount,
        trigger: effect.trigger,
        delay_ms: effect.delay_ms,
        duration_ms: effect.duration_ms,
        by_paragraph: effect.by_paragraph,
        paragraphs: effect.paragraphs,
        source_nodes: effect.node_ids.clone(),
        group_id: effect.group_id,
    }
}

fn write_effect(entry: &MapRef, txn: &mut TransactionMut<'_>, effect: &AnimationSnapshot) {
    entry.insert(txn, "id", effect.id.as_str());
    if let Some(shape) = &effect.shape_id {
        entry.insert(txn, "shapeId", shape.as_str());
    }
    if let Some(spid) = effect.source_shape {
        entry.insert(txn, "sourceShape", f64::from(spid));
    }
    entry.insert(txn, "class", class_name(effect.class));
    if let Some(name) = &effect.effect {
        entry.insert(txn, "effect", name.as_str());
    }
    if let Some(direction) = &effect.direction {
        entry.insert(txn, "direction", direction.as_str());
    }
    if let Some(amount) = effect.amount {
        entry.insert(txn, "amount", amount);
    }
    entry.insert(txn, "trigger", trigger_name(effect.trigger));
    entry.insert(txn, "delayMs", f64::from(effect.delay_ms));
    entry.insert(txn, "durationMs", f64::from(effect.duration_ms));
    if effect.by_paragraph {
        entry.insert(txn, "byParagraph", true);
    }
    if let Some([start, end]) = effect.paragraphs {
        entry.insert(txn, "paragraphStart", f64::from(start));
        entry.insert(txn, "paragraphEnd", f64::from(end));
    }
    if !effect.source_nodes.is_empty() {
        entry.insert(
            txn,
            "sourceNodes",
            serde_json::to_string(&effect.source_nodes).unwrap_or_default(),
        );
    }
    if let Some(group) = effect.group_id {
        entry.insert(txn, "groupId", f64::from(group));
    }
}

/// Writes a source slide's effects into a seeded slide entry.
pub(crate) fn seed_animations(
    txn: &mut TransactionMut<'_>,
    slide_map: &MapRef,
    slide_id: &str,
    slide: &Slide,
) {
    if slide.animations.is_empty() {
        return;
    }
    let animations = txn.get_or_insert_map(ANIMATIONS);
    let order = slide_map.insert(txn, ORDER, ArrayPrelim::default());
    for effect in baseline_animations(slide_id, slide) {
        let entry = animations.insert(txn, effect.id.as_str(), MapPrelim::default());
        entry.insert(txn, "slideId", slide_id);
        write_effect(&entry, txn, &effect);
        order.push_back(txn, effect.id.as_str());
    }
}

fn u32_of<T: ReadTxn>(map: &MapRef, txn: &T, key: &str, maximum: u32) -> Option<u32> {
    map_number(map, txn, key).map(|value| value.clamp(0.0, f64::from(maximum)) as u32)
}

fn read_effect<T: ReadTxn>(id: &str, entry: &MapRef, txn: &T) -> Option<AnimationSnapshot> {
    let class = class_from(&map_string(entry, txn, "class")?)?;
    let paragraphs = u32_of(entry, txn, "paragraphStart", u32::MAX)
        .zip(u32_of(entry, txn, "paragraphEnd", u32::MAX))
        .map(|(start, end)| [start, end]);
    Some(AnimationSnapshot {
        id: id.to_owned(),
        shape_id: map_string(entry, txn, "shapeId"),
        class,
        effect: map_string(entry, txn, "effect"),
        direction: map_string(entry, txn, "direction"),
        amount: map_number(entry, txn, "amount"),
        trigger: trigger_from(&map_string(entry, txn, "trigger").unwrap_or_default()),
        delay_ms: u32_of(entry, txn, "delayMs", u32::MAX).unwrap_or(0),
        duration_ms: u32_of(entry, txn, "durationMs", u32::MAX).unwrap_or(0),
        by_paragraph: map_bool(entry, txn, "byParagraph").unwrap_or(false),
        paragraphs,
        source_nodes: map_string(entry, txn, "sourceNodes")
            .and_then(|json| serde_json::from_str(&json).ok())
            .unwrap_or_default(),
        group_id: u32_of(entry, txn, "groupId", u32::MAX),
        source_shape: u32_of(entry, txn, "sourceShape", u32::MAX),
    })
}

fn live_effect<T: ReadTxn>(animations: &MapRef, txn: &T, id: &str) -> Option<MapRef> {
    crate::deck::live_entry(animations, txn, id)
}

/// The slide's effect ids in sequence order, whatever their shapes: those seeded from its source
/// file that its array does not list, in the file's order, then those it lists, each once.
fn ordered_ids<T: ReadTxn>(txn: &T, slide: &MapRef, slide_id: &str) -> Vec<String> {
    let Some(animations) = txn.get_map(ANIMATIONS) else {
        return Vec::new();
    };
    let on_slide = |id: &str| {
        live_effect(&animations, txn, id)
            .is_some_and(|entry| map_string(&entry, txn, "slideId").as_deref() == Some(slide_id))
    };
    let listed: Vec<String> = slide
        .get(txn, ORDER)
        .and_then(|value| value.cast::<ArrayRef>().ok())
        .map(|order| {
            order
                .iter(txn)
                .filter_map(|value| out_string(&value))
                .collect()
        })
        .unwrap_or_default();
    let listed_ids: HashSet<&str> = listed.iter().map(String::as_str).collect();
    let mut seen = HashSet::new();
    let mut ids = Vec::new();
    for index in 0..MAX_ANIMATIONS {
        let id = seeded_animation_id(slide_id, index);
        if animations.get(txn, &id).is_none() {
            break;
        }
        if !listed_ids.contains(id.as_str()) && on_slide(&id) && seen.insert(id.clone()) {
            ids.push(id);
        }
    }
    for id in listed {
        if on_slide(&id) && seen.insert(id.clone()) {
            ids.push(id);
        }
    }
    ids
}

/// The slide's effects in sequence order, leaving out those whose shape is gone.
pub(crate) fn slide_animations<T: ReadTxn>(
    txn: &T,
    slide: &MapRef,
    slide_id: &str,
    tree: &ShapeTree,
) -> Vec<AnimationSnapshot> {
    let Some(animations) = txn.get_map(ANIMATIONS) else {
        return Vec::new();
    };
    ordered_ids(txn, slide, slide_id)
        .into_iter()
        .filter_map(|id| {
            let entry = live_effect(&animations, txn, &id)?;
            read_effect(&id, &entry, txn)
        })
        .filter(|effect| {
            effect
                .shape_id
                .as_deref()
                .is_none_or(|shape| tree.contains(shape))
        })
        .collect()
}

/// The shapes inside each animated group, by the group's id.
fn animated_members(
    animations: &[AnimationSnapshot],
    tree: &ShapeTree,
) -> std::collections::BTreeMap<String, Vec<String>> {
    animations
        .iter()
        .filter_map(|effect| effect.shape_id.as_deref())
        .filter_map(|id| {
            let below: Vec<String> = tree.subtree(id).into_iter().skip(1).collect();
            (!below.is_empty()).then(|| (id.to_owned(), below))
        })
        .collect()
}

/// A digest of what a slideshow reads of the slide's effects: their settings and the shapes
/// inside each animated group; `None` without effects.
#[cfg(any(feature = "engine", test))]
pub(crate) fn animations_stamp(
    animations: &[AnimationSnapshot],
    tree: &ShapeTree,
) -> Option<String> {
    use sha2::{Digest, Sha256};
    if animations.is_empty() {
        return None;
    }
    let json = serde_json::to_vec(&(animations, animated_members(animations, tree))).ok()?;
    let digest = Sha256::digest(json);
    Some(
        digest[..12]
            .iter()
            .map(|byte| format!("{byte:02x}"))
            .collect(),
    )
}

/// Whether a shape holds text an effect can build by paragraph.
pub(crate) fn holds_text(shape: &ShapeSnapshot) -> bool {
    shape.kind == crate::ShapeKind::Shape
        && shape.text_stories.iter().any(|story| {
            story
                .paragraphs
                .iter()
                .any(|paragraph| paragraph.runs.iter().any(|run| !run.text.is_empty()))
        })
}

/// The paragraph ranges a by-paragraph build plays: each first-level paragraph with text and the
/// deeper ones after it.
pub(crate) fn paragraph_groups(shape: &ShapeSnapshot) -> Vec<[u32; 2]> {
    let Some(story) = shape.text_stories.first() else {
        return Vec::new();
    };
    let top = story
        .paragraphs
        .iter()
        .map(|paragraph| paragraph.level)
        .min()
        .unwrap_or(0);
    let mut groups: Vec<[u32; 2]> = Vec::new();
    for (index, paragraph) in story.paragraphs.iter().enumerate() {
        let index = index as u32;
        if paragraph.runs.iter().all(|run| run.text.is_empty()) {
            continue;
        }
        match groups.last_mut() {
            Some(group) if paragraph.level > top => group[1] = index,
            _ => groups.push([index, index]),
        }
    }
    groups
}

/// The checked settings of a modeled effect: its class, effect, direction and amount.
fn checked_effect(
    class: AnimationClass,
    effect: &str,
    direction: Option<&str>,
    amount: Option<f64>,
) -> EditResult<(Option<String>, Option<f64>)> {
    let effects = animation_effects(class);
    if effects.is_empty() {
        return Err(invalid("an effect is an entrance, an exit or an emphasis"));
    }
    if !effects.contains(&effect) {
        return Err(invalid(format!(
            "{effect:?} is not one of {}",
            effects.join(", ")
        )));
    }
    let directions = animation_directions(effect);
    let direction = match direction {
        Some(direction) if directions.contains(&direction) => Some(direction.to_owned()),
        Some(direction) => {
            return Err(invalid(if directions.is_empty() {
                format!("{effect} takes no direction, not {direction:?}")
            } else {
                format!("{effect} takes a direction of {}", directions.join(", "))
            }));
        }
        None => directions.first().map(|direction| (*direction).to_owned()),
    };
    let amount = match (animation_default_amount(effect), amount) {
        (None, Some(_)) => return Err(invalid(format!("{effect} takes no amount"))),
        (None, None) => None,
        (Some(default), amount) => {
            let amount = amount.unwrap_or(default);
            let (low, high) = match effect {
                "spin" => (1.0, 3600.0),
                "growShrink" => (10.0, 1000.0),
                _ => (0.0, 100.0),
            };
            if !amount.is_finite() || amount < low || amount > high {
                return Err(invalid(format!(
                    "{effect} takes an amount from {low} to {high}"
                )));
            }
            Some(amount)
        }
    };
    Ok((direction, amount))
}

fn check_timing(delay: Option<u32>, duration: Option<u32>) -> EditResult<()> {
    if delay.is_some_and(|delay| delay > MAX_DELAY_MS) {
        return Err(invalid(format!(
            "an effect waits at most {MAX_DELAY_MS} ms"
        )));
    }
    if duration.is_some_and(|duration| duration > MAX_EFFECT_MS) {
        return Err(invalid(format!(
            "an effect lasts at most {MAX_EFFECT_MS} ms"
        )));
    }
    Ok(())
}

/// The effect a draft makes, checked against the slide's shapes.
pub(crate) fn drafted_effect(
    id: String,
    draft: &AnimationDraft,
    shape: &ShapeSnapshot,
    top: bool,
) -> EditResult<AnimationSnapshot> {
    if !top {
        return Err(invalid(
            "only shapes at the top of the slide take effects; animate their group",
        ));
    }
    let (direction, amount) = checked_effect(
        draft.class,
        &draft.effect,
        draft.direction.as_deref(),
        draft.amount,
    )?;
    check_timing(draft.delay_ms, draft.duration_ms)?;
    let by_paragraph = draft.by_paragraph.unwrap_or(false);
    if by_paragraph && !holds_text(shape) {
        return Err(invalid("only a shape with text builds by paragraph"));
    }
    Ok(AnimationSnapshot {
        id,
        shape_id: Some(shape.id.clone()),
        class: draft.class,
        effect: Some(draft.effect.clone()),
        direction,
        amount,
        trigger: draft.trigger.unwrap_or_default(),
        delay_ms: draft.delay_ms.unwrap_or(0),
        duration_ms: draft
            .duration_ms
            .unwrap_or_else(|| default_effect_duration(&draft.effect)),
        by_paragraph,
        paragraphs: None,
        source_nodes: Vec::new(),
        group_id: None,
        source_shape: None,
    })
}

/// The effect a patch makes of `current`, and the entry keys to write; `regenerate` when save
/// must write it from its settings.
pub(crate) fn patched_effect(
    current: &AnimationSnapshot,
    patch: &AnimationPatch,
    shape: Option<&ShapeSnapshot>,
) -> EditResult<(AnimationSnapshot, Vec<(&'static str, Any)>)> {
    check_timing(patch.delay_ms, patch.duration_ms)?;
    let mut next = current.clone();
    let mut writes: Vec<(&'static str, Any)> = Vec::new();
    let reshapes = patch.class.is_some()
        || patch.effect.is_some()
        || patch.direction.is_some()
        || patch.amount.is_some()
        || patch.duration_ms.is_some()
        || patch.by_paragraph.is_some();
    if reshapes {
        let class = patch.class.unwrap_or(current.class);
        let effect = match (&patch.effect, &current.effect) {
            (Some(effect), _) => effect.clone(),
            (None, Some(effect)) if animation_effects(class).contains(&effect.as_str()) => {
                effect.clone()
            }
            (None, _) if patch.class.is_some() => animation_effects(class)
                .first()
                .map(|effect| (*effect).to_owned())
                .ok_or_else(|| invalid("an effect is an entrance, an exit or an emphasis"))?,
            (None, _) => {
                return Err(invalid(
                    "an effect the deck does not model takes only a new trigger or delay, or a \
                     new effect",
                ));
            }
        };
        let kept_direction = patch.direction.clone().or_else(|| {
            current
                .direction
                .clone()
                .filter(|direction| animation_directions(&effect).contains(&direction.as_str()))
        });
        let kept_amount = patch.amount.or(current
            .amount
            .filter(|_| current.effect.as_deref() == Some(effect.as_str())));
        let (direction, amount) =
            checked_effect(class, &effect, kept_direction.as_deref(), kept_amount)?;
        let by_paragraph = patch.by_paragraph.unwrap_or(current.by_paragraph);
        if by_paragraph && !shape.is_some_and(holds_text) {
            return Err(invalid("only a shape with text builds by paragraph"));
        }
        let duration =
            patch
                .duration_ms
                .unwrap_or(if current.effect.as_deref() == Some(effect.as_str()) {
                    current.duration_ms
                } else {
                    default_effect_duration(&effect)
                });
        next.class = class;
        next.effect = Some(effect);
        next.direction = direction;
        next.amount = amount;
        next.duration_ms = duration;
        next.by_paragraph = by_paragraph;
        if by_paragraph {
            next.paragraphs = None;
        }
    }
    if let Some(trigger) = patch.trigger {
        next.trigger = trigger;
    }
    if let Some(delay) = patch.delay_ms {
        next.delay_ms = delay;
    }
    let settings_changed = next.class != current.class
        || next.effect != current.effect
        || next.direction != current.direction
        || next.amount != current.amount
        || next.duration_ms != current.duration_ms
        || next.by_paragraph != current.by_paragraph
        || next.paragraphs != current.paragraphs;
    if settings_changed {
        next.source_nodes.clear();
        writes.push(("class", Any::from(class_name(next.class))));
        writes.push((
            "effect",
            next.effect.as_deref().map_or(Any::Null, Any::from),
        ));
        writes.push((
            "direction",
            next.direction.as_deref().map_or(Any::Null, Any::from),
        ));
        writes.push(("amount", next.amount.map_or(Any::Null, Any::from)));
        writes.push(("durationMs", Any::from(f64::from(next.duration_ms))));
        writes.push(("byParagraph", Any::from(next.by_paragraph)));
        if next.paragraphs.is_none() && current.paragraphs.is_some() {
            writes.push(("paragraphStart", Any::Null));
            writes.push(("paragraphEnd", Any::Null));
        }
        writes.push(("sourceNodes", Any::Null));
    }
    if next.trigger != current.trigger {
        writes.push(("trigger", Any::from(trigger_name(next.trigger))));
    }
    if next.delay_ms != current.delay_ms {
        writes.push(("delayMs", Any::from(f64::from(next.delay_ms))));
    }
    Ok((next, writes))
}

/// A slide's shape found among its snapshot's, and whether it is at the top.
pub(crate) fn find_shape<'a>(
    shapes: &'a [ShapeSnapshot],
    id: &str,
) -> Option<(&'a ShapeSnapshot, bool)> {
    for shape in shapes {
        if shape.id == id {
            return Some((shape, true));
        }
        if let Some((found, _)) = find_shape(&shape.children, id) {
            return Some((found, false));
        }
    }
    None
}

/// The raw array index an effect lands at to show at `index` among `listed`, the slide's effects
/// without it.
fn raw_position<T: ReadTxn>(order: &ArrayRef, txn: &T, listed: &[String], index: u32) -> u32 {
    let Some(before) = listed.get(index as usize) else {
        return order.len(txn);
    };
    order
        .iter(txn)
        .position(|value| out_string(&value).as_deref() == Some(before.as_str()))
        .map_or(order.len(txn), |position| position as u32)
}

fn remove_entries(order: &ArrayRef, txn: &mut TransactionMut<'_>, id: &str) {
    let positions: Vec<u32> = order
        .iter(&*txn)
        .enumerate()
        .filter(|(_, value)| out_string(value).as_deref() == Some(id))
        .map(|(index, _)| index as u32)
        .collect();
    for position in positions.into_iter().rev() {
        order.remove(txn, position);
    }
}

/// Lists the effects the array does not list yet where they show: those before the first listed
/// one at its start, the others at its end.
fn list_every(order: &ArrayRef, txn: &mut TransactionMut<'_>, ids: &[String]) {
    let listed: HashSet<String> = order
        .iter(&*txn)
        .filter_map(|value| out_string(&value))
        .collect();
    let mut front = 0;
    let mut leading = true;
    for id in ids {
        if listed.contains(id) {
            leading = false;
        } else if leading {
            order.insert(txn, front, id.as_str());
            front += 1;
        } else {
            order.push_back(txn, id.as_str());
        }
    }
}

fn slide_order<T: ReadTxn>(slide: &MapRef, txn: &T) -> EditResult<ArrayRef> {
    slide
        .get(txn, ORDER)
        .and_then(|value| value.cast::<ArrayRef>().ok())
        .ok_or_else(|| EditError::InvalidState("missing effect order".to_owned()))
}

impl DeckSession {
    /// Makes the slide's effect order from a client derived from the slide, so replicas that make
    /// it at once make the same array and keep what each lists in it.
    pub(crate) fn ensure_effect_order(&self, slide_id: &str) -> EditResult<()> {
        let present = {
            let txn = self.doc.transact();
            let slide = deck_slide_ref(&txn, slide_id)?;
            slide
                .get(&txn, ORDER)
                .is_some_and(|value| value.cast::<ArrayRef>().is_ok())
        };
        if present {
            return Ok(());
        }
        let mut seed = b"pptx-animation-order-3.3:1".to_vec();
        seed.extend(slide_id.as_bytes());
        crate::design::write_deterministically(&self.doc, &seed, |txn| {
            deck_slide_ref(&*txn, slide_id)?.insert(txn, ORDER, ArrayPrelim::default());
            Ok(())
        })
    }

    /// The slide's transition; `None` when it has none.
    pub fn slide_transition(&self, slide_id: &str) -> EditResult<Option<SlideTransition>> {
        let txn = self.doc.transact();
        let slide = deck_slide_ref(&txn, slide_id)?;
        Ok(slide_transition(&slide, &txn, &self.package))
    }

    /// Changes the fields of the slide's transition `patch` names; `false` when it already was so.
    pub fn set_slide_transition(
        &self,
        context: &EditCtx,
        slide_id: &str,
        patch: &TransitionPatch,
    ) -> EditResult<bool> {
        let (slide, current) = {
            let txn = self.doc.transact();
            let slide = deck_slide_ref(&txn, slide_id)?;
            let current = slide_transition(&slide, &txn, &self.package);
            (slide, current)
        };
        let base = current.clone().unwrap_or_else(SlideTransition::none);
        let (next, writes) = patched_transition(&base, patch)?;
        if Some(next).filter(|next| !next.is_none()) == current {
            return Ok(false);
        }
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        for (key, value) in writes {
            slide.insert(&mut txn, key, value);
        }
        drop(txn);
        self.automatic_undo_barrier();
        Ok(true)
    }

    /// The slide's transition, its effects and the shapes inside each animated group.
    pub fn slide_motion(&self, slide_id: &str) -> EditResult<SlideMotion> {
        let txn = self.doc.transact();
        let slide = deck_slide_ref(&txn, slide_id)?;
        let tree = slide_shape_tree(&txn, slide_id)?;
        let animations = slide_animations(&txn, &slide, slide_id, &tree);
        let members = animated_members(&animations, &tree);
        Ok(SlideMotion {
            transition: slide_transition(&slide, &txn, &self.package),
            animations,
            members,
        })
    }

    /// The slide's effects in the order they play.
    pub fn slide_animations(&self, slide_id: &str) -> EditResult<Vec<AnimationSnapshot>> {
        let txn = self.doc.transact();
        let slide = deck_slide_ref(&txn, slide_id)?;
        let tree = slide_shape_tree(&txn, slide_id)?;
        Ok(slide_animations(&txn, &slide, slide_id, &tree))
    }

    fn slide_snapshot(&self, slide_id: &str) -> EditResult<SlideSnapshot> {
        let txn = self.doc.transact();
        deck_slide_ref(&txn, slide_id)?;
        crate::deck::snapshot_slide(
            &crate::deck::required_map(&txn, crate::SLIDES)?,
            &crate::deck::required_map(&txn, crate::SHAPES)?,
            &crate::deck::required_map(&txn, crate::STORIES)?,
            &self.package,
            &txn,
            slide_id,
        )
    }

    /// Adds an effect on a shape at the top of the slide.
    pub fn add_animation(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &AnimationDraft,
    ) -> EditResult<AnimationReceipt> {
        let snapshot = self.slide_snapshot(slide_id)?;
        let (shape, top) = find_shape(&snapshot.shapes, &draft.shape_id)
            .ok_or_else(|| EditError::ShapeNotFound(draft.shape_id.clone()))?;
        if snapshot.animations.len() >= MAX_ANIMATIONS {
            return Err(invalid(format!(
                "a slide holds at most {MAX_ANIMATIONS} effects"
            )));
        }
        let index = draft.index.unwrap_or(snapshot.animations.len() as u32);
        if index as usize > snapshot.animations.len() {
            return Err(EditError::OutOfBounds {
                index,
                length: snapshot.animations.len() as u32,
            });
        }
        let effect = drafted_effect(self.next_id("animation"), draft, shape, top)?;
        let listed: Vec<String> = snapshot
            .animations
            .iter()
            .map(|effect| effect.id.clone())
            .collect();
        let slide = deck_slide_ref(&self.doc.transact(), slide_id)?;
        self.ensure_effect_order(slide_id)?;
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        let animations = txn.get_or_insert_map(ANIMATIONS);
        let entry = animations.insert(&mut txn, effect.id.as_str(), MapPrelim::default());
        entry.insert(&mut txn, "slideId", slide_id);
        write_effect(&entry, &mut txn, &effect);
        let order = slide_order(&slide, &txn)?;
        list_every(&order, &mut txn, &listed);
        let at = raw_position(&order, &txn, &listed, index);
        order.insert(&mut txn, at, effect.id.as_str());
        drop(txn);
        self.automatic_undo_barrier();
        Ok(AnimationReceipt {
            slide_id: slide_id.to_owned(),
            animation_id: effect.id,
            index,
        })
    }

    fn effect_entry(
        &self,
        slide_id: &str,
        animation_id: &str,
    ) -> EditResult<(MapRef, SlideSnapshot, usize)> {
        let snapshot = self.slide_snapshot(slide_id)?;
        let position = snapshot
            .animations
            .iter()
            .position(|effect| effect.id == animation_id)
            .ok_or_else(|| {
                invalid(format!(
                    "effect {animation_id:?} is not on slide {slide_id:?}"
                ))
            })?;
        let txn = self.doc.transact();
        let entry = txn
            .get_map(ANIMATIONS)
            .and_then(|animations| live_effect(&animations, &txn, animation_id))
            .ok_or_else(|| invalid(format!("effect {animation_id:?} was not found")))?;
        Ok((entry, snapshot, position))
    }

    /// Changes the settings of one effect; `false` when it already was so.
    pub fn set_animation(
        &self,
        context: &EditCtx,
        slide_id: &str,
        animation_id: &str,
        patch: &AnimationPatch,
    ) -> EditResult<bool> {
        let (entry, snapshot, position) = self.effect_entry(slide_id, animation_id)?;
        let current = &snapshot.animations[position];
        let shape = current
            .shape_id
            .as_deref()
            .and_then(|id| find_shape(&snapshot.shapes, id))
            .map(|(shape, _)| shape);
        let (_, writes) = patched_effect(current, patch, shape)?;
        if writes.is_empty() {
            return Ok(false);
        }
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        for (key, value) in writes {
            if matches!(value, Any::Null) {
                entry.remove(&mut txn, key);
            } else {
                entry.insert(&mut txn, key, value);
            }
        }
        drop(txn);
        self.automatic_undo_barrier();
        Ok(true)
    }

    /// Removes one effect from the slide's sequence.
    pub fn remove_animation(
        &self,
        context: &EditCtx,
        slide_id: &str,
        animation_id: &str,
    ) -> EditResult<bool> {
        let (entry, _, _) = self.effect_entry(slide_id, animation_id)?;
        let slide = deck_slide_ref(&self.doc.transact(), slide_id)?;
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        entry.remove(&mut txn, "id");
        if let Some(order) = slide
            .get(&txn, ORDER)
            .and_then(|value| value.cast::<ArrayRef>().ok())
        {
            remove_entries(&order, &mut txn, animation_id);
        }
        drop(txn);
        self.automatic_undo_barrier();
        Ok(true)
    }

    /// Moves one effect to `index` of the slide's sequence; `false` when it is already there.
    pub fn move_animation(
        &self,
        context: &EditCtx,
        slide_id: &str,
        animation_id: &str,
        index: u32,
    ) -> EditResult<bool> {
        let (_, snapshot, position) = self.effect_entry(slide_id, animation_id)?;
        let length = snapshot.animations.len() as u32;
        if index >= length {
            return Err(EditError::OutOfBounds { index, length });
        }
        if position as u32 == index {
            return Ok(false);
        }
        let listed: Vec<String> = snapshot
            .animations
            .iter()
            .filter(|effect| effect.id != animation_id)
            .map(|effect| effect.id.clone())
            .collect();
        let slide = deck_slide_ref(&self.doc.transact(), slide_id)?;
        self.ensure_effect_order(slide_id)?;
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        let order = slide_order(&slide, &txn)?;
        let every: Vec<String> = snapshot
            .animations
            .iter()
            .map(|effect| effect.id.clone())
            .collect();
        list_every(&order, &mut txn, &every);
        remove_entries(&order, &mut txn, animation_id);
        let at = raw_position(&order, &txn, &listed, index);
        order.insert(&mut txn, at, animation_id);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(true)
    }
}

/// Starts on `live` the effect orders `stage` started, from the same derived client, so adopting
/// the stage's update leaves them out of its undo step: undoing it never takes away an array
/// another replica's effects were listed in meanwhile.
pub(crate) fn start_staged_effect_orders(
    live: &DeckSession,
    stage: &DeckSession,
) -> EditResult<()> {
    let started: Vec<String> = {
        let txn = live.doc.transact();
        let staged = stage.doc.transact();
        let slides = crate::deck::required_map(&txn, crate::SLIDES)?;
        let staged_slides = crate::deck::required_map(&staged, crate::SLIDES)?;
        let ordered = |slides: &MapRef, txn: &yrs::Transaction<'_>, id: &str| {
            crate::deck::live_entry(slides, txn, id).is_some_and(|slide| {
                slide
                    .get(txn, ORDER)
                    .is_some_and(|value| value.cast::<ArrayRef>().is_ok())
            })
        };
        crate::deck::live_slide_ids(&txn)?
            .into_iter()
            .filter(|id| !ordered(&slides, &txn, id) && ordered(&staged_slides, &staged, id))
            .collect()
    };
    for id in started {
        live.ensure_effect_order(&id)?;
    }
    Ok(())
}

/// Points an effect at `shape_id`, a group or a shape that was in one: it plays the whole shape,
/// a modeled effect is written again from its settings, and one the deck does not model keeps its
/// nodes without the build entry of the shape they named.
fn retarget(
    entry: &MapRef,
    txn: &mut TransactionMut<'_>,
    effect: &AnimationSnapshot,
    shape_id: &str,
) {
    entry.insert(txn, "shapeId", shape_id);
    for key in ["byParagraph", "paragraphStart", "paragraphEnd"] {
        entry.remove(txn, key);
    }
    entry.remove(
        txn,
        if effect.effect.is_some() {
            "sourceNodes"
        } else {
            "groupId"
        },
    );
}

/// Moves the effects of shapes put in a group to the group, keeping their places in the sequence.
/// An effect the deck does not model on part of a shape's text goes, as the group has none.
pub(crate) fn move_effects_to_group(
    txn: &mut TransactionMut<'_>,
    effects: &[AnimationSnapshot],
    members: &[String],
    group_id: &str,
) {
    let Some(animations) = txn.get_map(ANIMATIONS) else {
        return;
    };
    for effect in effects.iter().filter(|effect| {
        effect
            .shape_id
            .as_ref()
            .is_some_and(|shape| members.contains(shape))
    }) {
        let Some(entry) = live_effect(&animations, &*txn, &effect.id) else {
            continue;
        };
        if effect.effect.is_none() && effect.paragraphs.is_some() {
            entry.remove(txn, "id");
        } else {
            retarget(&entry, txn, effect, group_id);
        }
    }
}

/// Gives each shape of an ungrouped group the group's effects: the first shape keeps each effect,
/// and a copy for each other shape plays with it, right after it in the sequence.
pub(crate) fn move_effects_to_children(
    txn: &mut TransactionMut<'_>,
    slide: &MapRef,
    slide_id: &str,
    effects: &[AnimationSnapshot],
    groups: &[(String, Vec<String>)],
    mut next_id: impl FnMut() -> String,
) -> EditResult<()> {
    let children_of = |shape: &Option<String>| {
        groups
            .iter()
            .find(|(group, _)| shape.as_deref() == Some(group.as_str()))
            .map(|(_, children)| children)
            .filter(|children| !children.is_empty())
    };
    if !effects
        .iter()
        .any(|effect| children_of(&effect.shape_id).is_some())
    {
        return Ok(());
    }
    let animations = txn.get_or_insert_map(ANIMATIONS);
    let order = slide_order(slide, &*txn)?;
    let shown: Vec<String> = effects.iter().map(|effect| effect.id.clone()).collect();
    list_every(&order, txn, &shown);
    for effect in effects {
        let Some(children) = children_of(&effect.shape_id) else {
            continue;
        };
        let Some(entry) = live_effect(&animations, &*txn, &effect.id) else {
            continue;
        };
        retarget(&entry, txn, effect, &children[0]);
        let mut after = effect.id.clone();
        for child in &children[1..] {
            let copy = AnimationSnapshot {
                id: next_id(),
                shape_id: Some(child.clone()),
                trigger: AnimationTrigger::WithPrevious,
                by_paragraph: false,
                paragraphs: None,
                source_nodes: if effect.effect.is_some() {
                    Vec::new()
                } else {
                    effect.source_nodes.clone()
                },
                group_id: None,
                ..effect.clone()
            };
            let entry = animations.insert(txn, copy.id.as_str(), MapPrelim::default());
            entry.insert(txn, "slideId", slide_id);
            write_effect(&entry, txn, &copy);
            let at = order
                .iter(&*txn)
                .position(|value| out_string(&value).as_deref() == Some(after.as_str()))
                .map_or(order.len(&*txn), |position| position as u32 + 1);
            order.insert(txn, at, copy.id.as_str());
            after = copy.id;
        }
    }
    Ok(())
}

/// Writes the effects of a slide's copy, already renamed, under the copy.
pub(crate) fn write_animation_copies(
    txn: &mut TransactionMut<'_>,
    effects: &[AnimationSnapshot],
    new_slide_id: &str,
) {
    let animations = txn.get_or_insert_map(ANIMATIONS);
    for effect in effects {
        let entry = animations.insert(txn, effect.id.as_str(), MapPrelim::default());
        entry.insert(txn, "slideId", new_slide_id);
        write_effect(&entry, txn, effect);
    }
}

/// Effect ids and their shapes renamed for a slide's copy, as its baseline compares.
pub(crate) fn rename_duplicate_animations(
    effects: &mut [AnimationSnapshot],
    old_slide: &str,
    new_slide: &str,
) {
    for effect in effects {
        effect.id = effect.id.replacen(old_slide, new_slide, 1);
        if let Some(shape) = &mut effect.shape_id {
            *shape = shape.replacen(old_slide, new_slide, 1);
        }
    }
}

/// The client that imports a slide's effects from its source file: the same on every replica, so
/// replicas that import at once write the same items, and a state that holds it has them.
fn import_client(slide_id: &str) -> u64 {
    let mut seed = b"pptx-animations-import-3.3:1".to_vec();
    seed.extend(slide_id.as_bytes());
    crate::design::derived_client(&seed)
}

/// Seeds a migrated deck's effects from its source file once it is attached, for each slide of
/// the file still in the deck. Each slide's effects come from its own derived client under the
/// ids a seeded deck gives them, outside the slide's order, so the import does not depend on
/// what the replica holds: effects added before it stay, and an effect removed after it stays
/// removed when another replica imports later.
pub(crate) fn import_source_animations(doc: &yrs::Doc, source: &PptxPackage) -> EditResult<()> {
    use yrs::updates::decoder::Decode;
    use yrs::{ClientID, StateVector, Update};
    let (pending, slides) = {
        let txn = doc.transact();
        let meta = crate::deck::required_map(&txn, crate::META)?;
        let pending = map_bool(&meta, &txn, "animationsPendingSource") == Some(true);
        let entries = crate::deck::required_map(&txn, crate::SLIDES)?;
        let known = txn.state_vector();
        let mut targets = Vec::new();
        if pending {
            for id in crate::deck::live_slide_ids(&txn)? {
                let Some(slide) = crate::deck::live_entry(&entries, &txn, &id) else {
                    continue;
                };
                let part = map_string(&slide, &txn, "sourcePartPath");
                let Some(source_slide) = source_slide(source, part.as_deref()) else {
                    continue;
                };
                let client = import_client(&id);
                if source_slide.animations.is_empty() || known.get(&ClientID::new(client)) > 0 {
                    continue;
                }
                targets.push((id, client, source_slide));
            }
        }
        (pending, targets)
    };
    if !pending || slides.is_empty() {
        return Ok(());
    }
    for (id, client, slide) in slides {
        let scratch = crate::doc_with_client_id(client);
        {
            let mut txn = scratch.transact_mut_with(crate::MIGRATE_ORIGIN);
            let animations = txn.get_or_insert_map(ANIMATIONS);
            for effect in baseline_animations(&id, slide) {
                let entry = animations.insert(&mut txn, effect.id.as_str(), MapPrelim::default());
                entry.insert(&mut txn, "slideId", id.as_str());
                write_effect(&entry, &mut txn, &effect);
            }
        }
        let update = scratch
            .transact()
            .encode_state_as_update_v1(&StateVector::default());
        let update = Update::decode_v1(&update)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        doc.transact_mut_with(crate::MIGRATE_ORIGIN)
            .apply_update(update)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
    }
    let mut txn = doc.transact_mut_with(crate::MIGRATE_ORIGIN);
    crate::deck::required_map(&txn, crate::META)?.remove(&mut txn, "animationsPendingSource");
    Ok(())
}
