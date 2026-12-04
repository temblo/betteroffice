use std::collections::HashSet;
#[cfg(any(feature = "engine", test))]
use std::collections::{BTreeSet, HashMap};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};

#[cfg(any(feature = "engine", test))]
use serde::Serialize;
use yrs::sync::time::Clock;
#[cfg(any(feature = "engine", test))]
use yrs::types::{Event, PathSegment};
use yrs::undo::StackItem;
#[cfg(any(feature = "engine", test))]
use yrs::{DeepObservable, Map, MapRef, Subscription};
use yrs::{Doc, Origin, ReadTxn, Transact};

use crate::{COMMENTS, EditError, EditResult, META, SHAPES, SLIDE_ORDER, SLIDES, STORIES};

use crate::DeckSession;

const CAPTURE_TIMEOUT_MS: u64 = 500;

#[cfg(test)]
type HistorySets = Vec<(yrs::IdSet, yrs::IdSet)>;
#[cfg(test)]
type ClientClockCounts = Vec<(yrs::ClientID, u64)>;
#[cfg(test)]
type HistoryCounts = Vec<(ClientClockCounts, ClientClockCounts)>;

/// Policy for grouping tracked local transactions.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum UndoCaptureMode {
    #[default]
    Auto,
    Manual,
}

struct CaptureClock {
    source: Arc<dyn Clock>,
    state: Mutex<CaptureClockState>,
}

struct CaptureClockState {
    mode: UndoCaptureMode,
    holds: usize,
    ticks: u64,
    last_source: u64,
}

impl CaptureClock {
    fn new(source: Arc<dyn Clock>) -> Self {
        Self {
            state: Mutex::new(CaptureClockState {
                mode: UndoCaptureMode::Auto,
                holds: 0,
                ticks: 1,
                last_source: source.now(),
            }),
            source,
        }
    }

    fn mode(&self) -> UndoCaptureMode {
        self.state.lock().unwrap().mode
    }

    fn set_mode(&self, mode: UndoCaptureMode) {
        self.state.lock().unwrap().mode = mode;
    }
}

impl Clock for CaptureClock {
    fn now(&self) -> u64 {
        let mut state = self.state.lock().unwrap();
        let now = self.source.now();
        let elapsed = match (state.mode, state.holds) {
            (UndoCaptureMode::Auto, 0) => now.saturating_sub(state.last_source),
            _ => 0,
        };
        state.last_source = now;
        state.ticks = state.ticks.saturating_add(elapsed);
        state.ticks
    }
}

struct CaptureClockHold(Arc<CaptureClock>);

impl Drop for CaptureClockHold {
    fn drop(&mut self) {
        self.0.state.lock().unwrap().holds -= 1;
    }
}

impl DeckSession {
    pub(crate) fn with_undo_capture<T>(
        &self,
        operation: impl FnOnce() -> EditResult<T>,
    ) -> EditResult<T> {
        self.automatic_undo_barrier();
        let clock = self.undo.borrow().clock.clone();
        clock.state.lock().unwrap().holds += 1;
        let hold = CaptureClockHold(clock);
        let result = operation();
        drop(hold);
        self.automatic_undo_barrier();
        result
    }
}

pub struct DeckUndoManager {
    clock: Arc<CaptureClock>,
    inner: yrs::undo::UndoManager<()>,
    kept: Arc<AtomicBool>,
    /// While the master view shows, the undo and redo depths below which entries hold the slide
    /// view's edits, which undo and redo leave alone there.
    floor: Option<(usize, usize)>,
    #[cfg(any(feature = "engine", test))]
    history: Option<HistoryObserver>,
}

#[cfg(any(feature = "engine", test))]
#[derive(Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct HistoryReceipt {
    pub applied: bool,
    pub changed_slide_ids: BTreeSet<String>,
    pub deck_size_changed: bool,
    pub slide_order_changed: bool,
}

#[cfg(any(feature = "engine", test))]
#[derive(Default)]
struct HistoryState {
    owners: HashMap<String, String>,
    receipt: Option<HistoryReceipt>,
}

#[cfg(any(feature = "engine", test))]
struct HistoryObserver {
    state: Arc<Mutex<HistoryState>>,
    _subscriptions: Vec<Subscription>,
}

#[cfg(any(feature = "engine", test))]
fn index_shape<T: ReadTxn>(txn: &T, state: &mut HistoryState, shape_id: &str, slide_id: &str) {
    if state
        .owners
        .insert(shape_id.to_owned(), slide_id.to_owned())
        .as_deref()
        == Some(slide_id)
    {
        return;
    }
    refresh_shape(txn, state, shape_id, slide_id);
}

#[cfg(any(feature = "engine", test))]
fn refresh_shape<T: ReadTxn>(txn: &T, state: &mut HistoryState, shape_id: &str, slide_id: &str) {
    let Ok(shape) = crate::deck::shape_ref(txn, shape_id) else {
        return;
    };
    let Ok(stories) = crate::table::shape_story_ids(&shape, txn) else {
        return;
    };
    for story in stories {
        if let Ok(key) = crate::table::storage_key(txn, &story) {
            state.owners.insert(key, slide_id.to_owned());
        }
        state.owners.insert(story, slide_id.to_owned());
    }
    let Ok(children) = crate::deck::map_string_array(&shape, txn, "children") else {
        return;
    };
    for child in children {
        index_shape(txn, state, &child, slide_id);
    }
}

#[cfg(any(feature = "engine", test))]
fn index_slide<T: ReadTxn>(txn: &T, state: &mut HistoryState, slide_id: &str) {
    let Ok(slide) = crate::deck::slide_ref(txn, slide_id) else {
        return;
    };
    if let Ok(order) = crate::deck::slide_shape_order(&slide, txn) {
        for id in crate::deck::live_shape_order(&order, txn).unwrap_or_default() {
            index_shape(txn, state, &id, slide_id);
        }
    }
}

#[cfg(any(feature = "engine", test))]
impl DeckSession {
    pub(crate) fn enable_history_receipts(&self) -> EditResult<()> {
        let mut undo = self.undo.borrow_mut();
        if undo.history.is_some() {
            return Ok(());
        }
        let txn = self.doc.transact();
        let mut initial = HistoryState::default();
        for id in crate::deck::live_slide_ids(&txn)?
            .into_iter()
            .chain(crate::masters::master_ids(&txn))
        {
            index_slide(&txn, &mut initial, &id);
        }
        for (id, value) in crate::deck::required_map(&txn, COMMENTS)?.iter(&txn) {
            if let Ok(map) = value.cast::<MapRef>()
                && let Some(slide_id) = crate::deck::map_string(&map, &txn, "slideId")
                && crate::deck::slide_ref(&txn, &slide_id).is_ok()
            {
                initial.owners.insert(id.to_owned(), slide_id);
            }
        }
        let state = Arc::new(Mutex::new(initial));
        let mut subscriptions = Vec::new();
        for root in [SLIDES, crate::MASTERS, SHAPES, STORIES, COMMENTS, META] {
            let map = crate::deck::required_map(&txn, root)?;
            let state = state.clone();
            subscriptions.push(map.observe_deep(move |txn, events| {
                let mut state = state.lock().unwrap();
                let mut keys = BTreeSet::new();
                for event in events.iter() {
                    if let Some(PathSegment::Key(key)) = event.path().front() {
                        keys.insert(key.to_string());
                    } else if let Event::Map(event) = event {
                        keys.extend(event.keys(txn).keys().map(|key| key.to_string()));
                    }
                }
                for key in keys {
                    let previous_owner = state.owners.get(&key).cloned();
                    let owner = match root {
                        SLIDES | crate::MASTERS => Some(key.clone()),
                        COMMENTS => txn
                            .get_map(COMMENTS)
                            .and_then(|map| map.get(txn, &key))
                            .and_then(|value| value.cast::<MapRef>().ok())
                            .and_then(|map| crate::deck::map_string(&map, txn, "slideId"))
                            .or_else(|| previous_owner.clone()),
                        _ => previous_owner.clone(),
                    };
                    if let Some(receipt) = &mut state.receipt {
                        if root == META {
                            if key == "widthEmu" || key == "heightEmu" || key == "slideSize" {
                                receipt.deck_size_changed = true;
                            } else {
                                receipt
                                    .changed_slide_ids
                                    .extend(crate::deck::live_slide_ids(txn).unwrap_or_default());
                            }
                        }
                        if let Some(id) = &owner
                            && crate::deck::slide_ref(txn, id).is_ok()
                        {
                            receipt.changed_slide_ids.insert(id.clone());
                        }
                        if root == COMMENTS {
                            receipt.changed_slide_ids.extend(
                                previous_owner.filter(|id| crate::deck::slide_ref(txn, id).is_ok()),
                            );
                        }
                    }
                    if root == SLIDES || root == crate::MASTERS {
                        index_slide(txn, &mut state, &key);
                    } else if let Some(id) = owner {
                        if root == SHAPES {
                            refresh_shape(txn, &mut state, &key, &id);
                        } else if root == COMMENTS {
                            state.owners.insert(key, id);
                        }
                    }
                }
            }));
        }
        let order = txn
            .get_array(SLIDE_ORDER)
            .ok_or_else(|| EditError::InvalidState("missing slide order".to_owned()))?;
        let order_state = state.clone();
        subscriptions.push(order.observe_deep(move |_, _| {
            if let Some(receipt) = &mut order_state.lock().unwrap().receipt {
                receipt.slide_order_changed = true;
            }
        }));
        if let Some(sections) = txn.get_array(crate::SECTION_ORDER) {
            let order_state = state.clone();
            subscriptions.push(sections.observe_deep(move |_, _| {
                if let Some(receipt) = &mut order_state.lock().unwrap().receipt {
                    receipt.slide_order_changed = true;
                }
            }));
        }
        if let Some(animations) = txn.get_map(crate::ANIMATIONS) {
            let effect_state = state.clone();
            subscriptions.push(animations.observe_deep(move |txn, events| {
                let mut state = effect_state.lock().unwrap();
                let Some(receipt) = &mut state.receipt else {
                    return;
                };
                for event in events.iter() {
                    let mut keys = BTreeSet::new();
                    if let Some(PathSegment::Key(key)) = event.path().front() {
                        keys.insert(key.to_string());
                    } else if let Event::Map(event) = event {
                        keys.extend(event.keys(txn).keys().map(|key| key.to_string()));
                    }
                    for key in keys {
                        if let Some(slide_id) = txn
                            .get_map(crate::ANIMATIONS)
                            .and_then(|map| map.get(txn, &key))
                            .and_then(|value| value.cast::<MapRef>().ok())
                            .and_then(|map| crate::deck::map_string(&map, txn, "slideId"))
                            .filter(|id| crate::deck::slide_ref(txn, id).is_ok())
                        {
                            receipt.changed_slide_ids.insert(slide_id);
                        }
                    }
                }
            }));
        }
        if let Some(sections) = txn.get_map(crate::SECTIONS) {
            let order_state = state.clone();
            subscriptions.push(sections.observe_deep(move |_, _| {
                if let Some(receipt) = &mut order_state.lock().unwrap().receipt {
                    receipt.slide_order_changed = true;
                }
            }));
        }
        undo.history = Some(HistoryObserver {
            state,
            _subscriptions: subscriptions,
        });
        Ok(())
    }

    pub fn history_step(&self, redo: bool) -> EditResult<HistoryReceipt> {
        self.enable_history_receipts()?;
        let mut undo = self.undo.borrow_mut();
        let state = undo.history.as_ref().unwrap().state.clone();
        state.lock().unwrap().receipt = Some(HistoryReceipt::default());
        let applied = if redo { undo.redo() } else { undo.undo() };
        let mut receipt = state.lock().unwrap().receipt.take().unwrap();
        receipt.applied = applied;
        drop(undo);
        let drawn = self.slides_drawing_through(&receipt.changed_slide_ids)?;
        receipt.changed_slide_ids.extend(drawn);
        let txn = self.doc.transact();
        receipt
            .changed_slide_ids
            .retain(|id| crate::deck::slide_ref(&txn, id).is_ok());
        Ok(receipt)
    }
}

impl DeckUndoManager {
    pub(crate) fn new(doc: &Doc, client_id: u64) -> EditResult<Self> {
        let clock = Arc::new(CaptureClock::new(default_clock()));
        let kept = Arc::new(AtomicBool::new(false));
        let inner = build_inner(doc, client_id, &clock, &kept, Vec::new(), Vec::new())?;
        Ok(Self {
            inner,
            clock,
            kept,
            floor: None,
            #[cfg(any(feature = "engine", test))]
            history: None,
        })
    }

    fn step(&mut self, redo: bool) -> bool {
        if redo {
            self.inner.redo_blocking()
        } else {
            self.inner.undo_blocking()
        }
    }

    pub(crate) fn assert_replay_capture(&self) -> Result<(), crate::peer::PeerError> {
        if self.capture_mode() != UndoCaptureMode::Manual {
            return Err(crate::peer::PeerError::new(
                "capturePolicy",
                "replay requires manual undo capture",
            ));
        }
        Ok(())
    }

    /// Whether retained Yrs items may still reference deleted parents.
    pub(crate) fn ever_kept(&self) -> bool {
        self.kept.load(Ordering::Relaxed)
    }

    pub(crate) fn diagnostics(&self) -> (usize, usize) {
        (self.inner.undo_stack().len(), self.inner.redo_stack().len())
    }

    #[cfg(test)]
    pub(crate) fn stack_diagnostics(&self) -> (HistorySets, HistorySets) {
        let capture = |stack: &[yrs::undo::StackItem<()>]| {
            stack
                .iter()
                .map(|item| (item.deletions().clone(), item.insertions().clone()))
                .collect()
        };
        (
            capture(self.inner.undo_stack()),
            capture(self.inner.redo_stack()),
        )
    }

    #[cfg(test)]
    pub(crate) fn stack_clock_counts(&self) -> (HistoryCounts, HistoryCounts) {
        let counts = |set: &yrs::IdSet| -> ClientClockCounts {
            set.iter()
                .map(|(client, ranges)| {
                    let count = ranges
                        .iter()
                        .map(|range| u64::from(range.end - range.start))
                        .sum();
                    (*client, count)
                })
                .collect()
        };
        let capture = |stack: &[yrs::undo::StackItem<()>]| -> HistoryCounts {
            stack
                .iter()
                .map(|item| (counts(item.deletions()), counts(item.insertions())))
                .collect()
        };
        (
            capture(self.inner.undo_stack()),
            capture(self.inner.redo_stack()),
        )
    }

    pub fn capture_mode(&self) -> UndoCaptureMode {
        self.clock.mode()
    }

    pub fn set_capture_mode(&mut self, mode: UndoCaptureMode) {
        if self.capture_mode() != mode {
            self.add_undo_barrier();
            self.clock.set_mode(mode);
        }
    }

    pub fn undo(&mut self) -> bool {
        self.can_undo() && self.step(false)
    }

    pub fn redo(&mut self) -> bool {
        self.can_redo() && self.step(true)
    }

    /// Starts or ends the master view's scope: while it lasts, undo and redo act only on the
    /// edits made in it.
    pub(crate) fn set_view_floor(&mut self, on: bool) {
        self.floor = on.then(|| (self.inner.undo_stack().len(), self.inner.redo_stack().len()));
    }

    /// The floors, lowered to what the stacks hold now: an edit empties the redo stack.
    fn settled_floor(&mut self) -> Option<(usize, usize)> {
        let undo = self.inner.undo_stack().len();
        let redo = self.inner.redo_stack().len();
        if let Some((undo_floor, redo_floor)) = self.floor.as_mut() {
            *undo_floor = (*undo_floor).min(undo);
            *redo_floor = (*redo_floor).min(redo);
        }
        self.floor
    }

    pub fn clear(&mut self) {
        self.inner.clear_all();
        self.inner.reset();
    }

    pub fn can_undo(&mut self) -> bool {
        match self.settled_floor() {
            Some((floor, _)) => self.inner.undo_stack().len() > floor,
            None => self.inner.can_undo(),
        }
    }

    pub fn can_redo(&mut self) -> bool {
        match self.settled_floor() {
            Some((_, floor)) => self.inner.redo_stack().len() > floor,
            None => self.inner.can_redo(),
        }
    }

    pub fn add_undo_barrier(&mut self) {
        self.inner.reset();
    }

    /// Whether a capture holds automatic barriers back.
    pub(crate) fn holding(&self) -> bool {
        self.clock.state.lock().unwrap().holds > 0
    }
}

fn build_inner(
    doc: &Doc,
    client_id: u64,
    clock: &Arc<CaptureClock>,
    kept: &Arc<AtomicBool>,
    init_undo_stack: Vec<StackItem<()>>,
    init_redo_stack: Vec<StackItem<()>>,
) -> EditResult<yrs::undo::UndoManager<()>> {
    let txn = doc.transact();
    let order = txn
        .get_array(SLIDE_ORDER)
        .ok_or_else(|| EditError::InvalidState("missing slide order".to_owned()))?;
    let slides = txn
        .get_map(SLIDES)
        .ok_or_else(|| EditError::InvalidState("missing slides map".to_owned()))?;
    let shapes = txn
        .get_map(SHAPES)
        .ok_or_else(|| EditError::InvalidState("missing shapes map".to_owned()))?;
    let stories = txn
        .get_map(STORIES)
        .ok_or_else(|| EditError::InvalidState("missing stories map".to_owned()))?;
    let comments = txn
        .get_map(COMMENTS)
        .ok_or_else(|| EditError::InvalidState("missing comments map".to_owned()))?;
    let meta = txn
        .get_map(META)
        .ok_or_else(|| EditError::InvalidState("missing meta map".to_owned()))?;
    let sections = txn.get_map(crate::SECTIONS);
    let section_order = txn.get_array(crate::SECTION_ORDER);
    let masters = txn.get_map(crate::MASTERS);
    let master_order = txn.get_array(crate::MASTER_ORDER);
    let animations = txn.get_map(crate::ANIMATIONS);
    let charts = txn.get_map(crate::CHARTS);
    let themes = txn.get_map(crate::THEMES);
    drop(txn);
    let options = yrs::undo::Options {
        capture_timeout_millis: CAPTURE_TIMEOUT_MS,
        tracked_origins: HashSet::from([Origin::from(client_id)]),
        capture_transaction: None,
        timestamp: clock.clone(),
        init_undo_stack,
        init_redo_stack,
    };
    let mut inner = yrs::undo::UndoManager::with_options(options);
    inner.expand_scope(doc, &order);
    inner.expand_scope(doc, &slides);
    inner.expand_scope(doc, &shapes);
    inner.expand_scope(doc, &stories);
    inner.expand_scope(doc, &comments);
    inner.expand_scope(doc, &meta);
    if let Some(sections) = &sections {
        inner.expand_scope(doc, sections);
    }
    if let Some(animations) = &animations {
        inner.expand_scope(doc, animations);
    }
    if let Some(charts) = &charts {
        inner.expand_scope(doc, charts);
    }
    if let Some(themes) = &themes {
        inner.expand_scope(doc, themes);
    }
    if let Some(section_order) = &section_order {
        inner.expand_scope(doc, section_order);
    }
    if let Some(masters) = &masters {
        inner.expand_scope(doc, masters);
    }
    if let Some(master_order) = &master_order {
        inner.expand_scope(doc, master_order);
    }
    let flag = Arc::clone(kept);
    inner.observe_item_added_with("kept", move |_, _| flag.store(true, Ordering::Relaxed));
    Ok(inner)
}

fn default_clock() -> Arc<dyn Clock> {
    #[cfg(not(all(target_family = "wasm", target_os = "unknown")))]
    {
        Arc::new(|| {
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .map(|elapsed| elapsed.as_millis() as u64)
                .unwrap_or_default()
        })
    }
    #[cfg(all(target_family = "wasm", target_os = "unknown"))]
    {
        use std::sync::atomic::{AtomicU64, Ordering};
        let ticks = AtomicU64::new(0);
        Arc::new(move || ticks.fetch_add(CAPTURE_TIMEOUT_MS + 1, Ordering::Relaxed))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{EditCtx, ReadRequest, ShapeDraft, ShapeRect, TextStyle};

    fn session() -> DeckSession {
        let mut package = pptx_parse::PptxPackage::default();
        package.presentation.width_emu = 9144000;
        package.presentation.height_emu = 6858000;
        DeckSession::from_package_with_fingerprint(package, "history-receipts".to_owned(), 7)
            .unwrap()
    }

    #[test]
    fn history_receipts_exclude_deleted_slides_for_text_and_meta_changes() {
        let session = session();
        let context = EditCtx::local("test");
        let deleted = session.insert_slide(&context, 0, None).unwrap().slide_id;
        let live = session.insert_slide(&context, 1, None).unwrap().slide_id;
        let shape = session
            .add_text_box(
                &context,
                &deleted,
                &ShapeDraft {
                    name: "Text".to_owned(),
                    rect: ShapeRect {
                        x: 0,
                        y: 0,
                        width: 1000,
                        height: 1000,
                    },
                    text: "alpha".to_owned(),
                    style: TextStyle::default(),
                    autofit: None,
                    text_insets: None,
                },
            )
            .unwrap();
        session.clear_undo_history();
        let story = format!("story:{}:0", shape.shape_id);
        session
            .insert_text(&context, &story, 0, "X", &TextStyle::default())
            .unwrap();
        session.add_undo_barrier();
        session
            .delete_slide(
                &EditCtx {
                    origin: crate::EditOrigin::Remote,
                    author: "peer".to_owned(),
                },
                &deleted,
            )
            .unwrap();
        session.enable_history_receipts().unwrap();
        assert!(
            session
                .history_step(false)
                .unwrap()
                .changed_slide_ids
                .is_empty()
        );
        {
            let mut txn = session.transact_for(&context);
            let meta = txn.get_map(META).unwrap();
            meta.insert(&mut txn, "title", "changed");
        }
        session.add_undo_barrier();
        for redo in [false, true] {
            assert_eq!(
                session.history_step(redo).unwrap().changed_slide_ids,
                BTreeSet::from([live.clone()])
            );
        }
    }

    #[test]
    fn history_receipts_scope_text_without_reading_untouched_slide() {
        let session = session();
        let context = EditCtx::local("test");
        session.set_undo_capture_mode(UndoCaptureMode::Manual);
        session.enable_history_receipts().unwrap();
        let mut slides = Vec::new();
        let mut shapes = Vec::new();
        for index in 0..2 {
            let slide = session.insert_slide(&context, index, None).unwrap();
            let shape = session
                .add_text_box(
                    &context,
                    &slide.slide_id,
                    &ShapeDraft {
                        name: "Text".to_owned(),
                        rect: ShapeRect {
                            x: 0,
                            y: 0,
                            width: 1000,
                            height: 1000,
                        },
                        text: "alpha".to_owned(),
                        style: TextStyle::default(),
                        autofit: None,
                        text_insets: None,
                    },
                )
                .unwrap();
            slides.push(slide.slide_id);
            shapes.push(shape.shape_id);
        }
        session.add_undo_barrier();
        {
            let mut txn = session.doc.transact_mut_with(crate::REMOTE_ORIGIN);
            let shape = crate::deck::shape_ref(&txn, &shapes[1]).unwrap();
            shape.remove(&mut txn, "width");
        }
        assert!(session.snapshot().is_err());
        let story_id = format!("story:{}:0", shapes[0]);
        session
            .insert_text(&context, &story_id, 0, "Z", &TextStyle::default())
            .unwrap();
        session.add_undo_barrier();
        for (redo, text) in [(false, "alpha"), (true, "Zalpha")] {
            let receipt = session.history_step(redo).unwrap();
            assert!(receipt.applied);
            assert_eq!(
                receipt.changed_slide_ids,
                BTreeSet::from([slides[0].clone()])
            );
            assert!(!receipt.deck_size_changed);
            assert!(!receipt.slide_order_changed);
            let read = session
                .read_command_content(&ReadRequest {
                    slide_ids: Some(vec![slides[0].clone()]),
                })
                .unwrap()
                .unwrap();
            let value = serde_json::to_value(read).unwrap();
            assert_eq!(value["stories"][0]["text"], text);
        }
        assert!(session.snapshot().is_err());
    }

    #[test]
    fn history_receipts_report_slide_order_and_deck_size() {
        let session = session();
        let context = EditCtx::local("test");
        session.enable_history_receipts().unwrap();
        session.set_undo_capture_mode(UndoCaptureMode::Manual);
        let slide = session.insert_slide(&context, 0, None).unwrap();
        session.add_undo_barrier();
        for redo in [false, true] {
            let receipt = session.history_step(redo).unwrap();
            assert!(receipt.applied);
            assert!(receipt.slide_order_changed);
            assert!(!receipt.deck_size_changed);
            assert_eq!(
                receipt.changed_slide_ids,
                if redo {
                    BTreeSet::from([slide.slide_id.clone()])
                } else {
                    BTreeSet::new()
                }
            );
        }
        session.add_undo_barrier();
        {
            let mut txn = session.transact_for(&context);
            let meta = crate::deck::required_map(&txn, META).unwrap();
            meta.insert(&mut txn, "widthEmu", 1000_f64);
        }
        session.add_undo_barrier();
        for redo in [false, true] {
            let receipt = session.history_step(redo).unwrap();
            assert!(receipt.applied);
            assert!(receipt.deck_size_changed);
            assert!(!receipt.slide_order_changed);
        }
    }
}
