import type { PresentationCommandAck } from '@betteroffice/pptx/worker';
import type { AnimationSnapshot, PptxEditStep, SlideMotion } from '@betteroffice/pptx';
import { motionEffect, motionTargets, type PptxMotionEnvironment } from '../commands/motionGates';
import type { PptxCommandArgs } from '../commands/types';
import { invokePeerless } from './peerlessObjectCommands';
import { peerlessSlideSelection } from './peerlessSlideSelection';
import type { PeerlessPresentation } from './usePeerlessPresentation';

interface MotionRecord {
  stamp: string;
  motion: SlideMotion;
}

interface MotionState {
  records: Map<string, MotionRecord>;
  pending: Map<string, { stamp: string; promise: Promise<SlideMotion> }>;
  listeners: Set<() => void>;
  selected: string | null;
  release: (() => void) | null;
}

const states = new WeakMap<PeerlessPresentation, MotionState>();

function state(run: PeerlessPresentation): MotionState {
  let current = states.get(run);
  if (!current) {
    current = { records: new Map(), pending: new Map(), listeners: new Set(), selected: null, release: null };
    states.set(run, current);
  }
  return current;
}

function notify(current: MotionState): void {
  for (const listener of [...current.listeners]) listener();
}

/** What a slide's motion read depends on: its summary and, for a painted slide, its revision. */
function stampOf(run: PeerlessPresentation, slideId: string): string | null {
  const summary = run.client.state.slides.find((slide) => slide.id === slideId);
  if (!summary) return null;
  const view = run.store.getSnapshot();
  const frame = view.confirmed?.frame.slideId === slideId ? view.confirmed : view.thumbnails.get(slideId);
  return `${frame?.frame.slideRevision ?? 'none'}:${summary.animations ?? 0}:${JSON.stringify(summary.transition ?? null)}`;
}

/** @internal Reads a slide's transition, effects and animated groups, from the cache while it holds. */
export function loadPeerlessSlideMotion(run: PeerlessPresentation, slideId: string): Promise<SlideMotion> {
  run.require();
  const current = state(run);
  const stamp = stampOf(run, slideId);
  if (stamp === null) return Promise.resolve({});
  const summary = run.client.state.slides.find((slide) => slide.id === slideId);
  if (!summary?.animations) {
    const motion: SlideMotion = summary?.transition ? { transition: summary.transition } : {};
    if (current.records.get(slideId)?.stamp !== stamp) current.records.set(slideId, { stamp, motion });
    return Promise.resolve(current.records.get(slideId)!.motion);
  }
  const record = current.records.get(slideId);
  if (record?.stamp === stamp) return Promise.resolve(record.motion);
  const pending = current.pending.get(slideId);
  if (pending?.stamp === stamp) return pending.promise;
  if (!run.client.access) return Promise.resolve({});
  const promise = run.client.access('slideMotion', slideId).then((motion) => {
    if (current.pending.get(slideId)?.promise === promise) current.pending.delete(slideId);
    current.records.set(slideId, { stamp, motion });
    notify(current);
    return motion;
  }, (error: unknown) => {
    if (current.pending.get(slideId)?.promise === promise) current.pending.delete(slideId);
    if (!run.client.state.slides.some((slide) => slide.id === slideId)) return {};
    throw error;
  });
  current.pending.set(slideId, { stamp, promise });
  return promise;
}

/** @internal The last motion read of a slide, refreshed in the background when it went stale. */
export function peerlessSlideMotion(run: PeerlessPresentation, slideId: string): SlideMotion | null {
  const current = state(run);
  if (current.records.get(slideId)?.stamp !== stampOf(run, slideId)) {
    void loadPeerlessSlideMotion(run, slideId).catch(() => undefined);
  }
  return current.records.get(slideId)?.motion ?? null;
}

/** @internal Calls `listener` when a motion read lands or the selected effect changes. */
export function subscribePeerlessMotion(run: PeerlessPresentation, listener: () => void): () => void {
  const current = state(run);
  current.listeners.add(listener);
  return () => { current.listeners.delete(listener); };
}

/** @internal The effect the host selected. */
export function peerlessAnimationSelection(run: PeerlessPresentation): string | null {
  return state(run).selected;
}

/** @internal */
export function setPeerlessAnimationSelection(run: PeerlessPresentation, animationId: string | null): void {
  const current = state(run);
  if (current.selected === animationId) return;
  current.selected = animationId;
  notify(current);
}

/** @internal The shapes selected on the current slide, the leading one first. */
export function peerlessSelectedShapes(run: PeerlessPresentation): string[] {
  const selection = run.store.getSnapshot().selection;
  if (!selection) return [];
  if (selection.kind === 'object' && selection.members) return selection.members.map((member) => member.shapeId);
  return [selection.shapeId];
}

/** @internal The motion environment of a running editor. */
export function peerlessMotionEnvironment(run: PeerlessPresentation): PptxMotionEnvironment {
  const clientState = run.client.state;
  const all = (clientState.slides ?? []).map((slide) => ({ id: slide.id, transition: slide.transition ?? null }));
  const selected = peerlessSlideSelection(run).map((id) => all.find((slide) => slide.id === id)).filter(Boolean);
  const activeId = run.store.getSnapshot().confirmed?.frame.slideId ?? null;
  const motion = activeId && !clientState.masterView ? peerlessSlideMotion(run, activeId) : null;
  return {
    slides: selected.length ? selected as PptxMotionEnvironment['slides'] : all.filter((slide) => slide.id === activeId),
    all,
    active: activeId && motion ? { slideId: activeId, animations: motion.animations ?? [] } : null,
    shapeIds: peerlessSelectedShapes(run),
    selectedAnimationId: peerlessAnimationSelection(run),
    masterView: clientState.masterView ?? false,
  };
}

type MotionCommand = 'slideTransition' | 'addAnimation' | 'animation' | 'removeAnimation' | 'moveAnimation';

async function batch(run: PeerlessPresentation, steps: PptxEditStep[]): Promise<PresentationCommandAck> {
  const { version } = await run.client.flush();
  run.require();
  return run.store.dispatch({ kind: 'applyEdits', payload: { request: { expectVersion: version, source: 'host', steps },
    inputTime: performance.now(), undoGroup: 'batch' } });
}

function refused(ack: PresentationCommandAck): boolean {
  return ack.outcomes.some((outcome) => outcome.status === 'refused' || outcome.status === 'cancelled') ||
    ack.editResult?.ok === false;
}

/**
 * @internal Runs a transition or animation command on what it names or the selection; `null` when
 * there is nothing to act on.
 */
export function peerlessMotionCommand<K extends MotionCommand>(run: PeerlessPresentation, motion: PptxMotionEnvironment,
  id: K, args: PptxCommandArgs[K]): Promise<PresentationCommandAck> | null {
  const slideId = motion.active?.slideId;
  switch (id) {
    case 'slideTransition': {
      const value = args as PptxCommandArgs['slideTransition'];
      const targets = motionTargets(motion, value.slideIds, value.all)?.map((slide) => slide.id) ?? [];
      return targets.length
        ? invokePeerless(run, { method: 'setSlidesTransition', args: [targets, value.transition] }) : null;
    }
    case 'addAnimation': {
      const { shapeId, ...draft } = args as PptxCommandArgs['addAnimation'];
      const shapes = shapeId ? [shapeId] : motion.shapeIds;
      if (!slideId || !shapes.length) return null;
      const added = shapes.length === 1
        ? invokePeerless(run, { method: 'addAnimation', args: [slideId, { ...draft, shapeId: shapes[0]! }] })
        : batch(run, shapes.map((shape) => ({ op: 'addAnimation', target: { slideId, shapeId: shape }, ...draft })));
      return added.then((ack) => {
        const made = (ack as PresentationCommandAck & { mutationResult?: { animationId?: string } }).mutationResult?.animationId ??
          (ack.editResult?.ok ? ack.editResult.receipts[ack.editResult.receipts.length - 1]?.animationIds?.[0] : undefined);
        if (made && !refused(ack)) setPeerlessAnimationSelection(run, made);
        return ack;
      });
    }
    case 'animation': {
      const { animationId, ...patch } = args as PptxCommandArgs['animation'];
      const effect = motionEffect(motion, animationId);
      return slideId && effect
        ? invokePeerless(run, { method: 'setAnimation', args: [slideId, effect.id, patch] }) : null;
    }
    case 'removeAnimation': {
      const value = args as PptxCommandArgs['removeAnimation'];
      if (!slideId) return null;
      const named = value?.animationId ?? (motion.selectedAnimationId &&
        motion.active?.animations.some((effect) => effect.id === motion.selectedAnimationId) ? motion.selectedAnimationId : undefined);
      if (named) {
        return invokePeerless(run, { method: 'removeAnimation', args: [slideId, named] }).then((ack) => {
          if (!refused(ack) && peerlessAnimationSelection(run) === named) setPeerlessAnimationSelection(run, null);
          return ack;
        });
      }
      const shapes = new Set(motion.shapeIds);
      const effects: AnimationSnapshot[] = (motion.active?.animations ?? []).filter((effect) =>
        effect.shapeId !== null && shapes.has(effect.shapeId));
      if (!effects.length) return null;
      return effects.length === 1
        ? invokePeerless(run, { method: 'removeAnimation', args: [slideId, effects[0]!.id] })
        : batch(run, effects.map((effect) => ({ op: 'removeAnimation', target: { slideId, animationId: effect.id } })));
    }
    case 'moveAnimation': {
      const value = args as PptxCommandArgs['moveAnimation'];
      const effect = motionEffect(motion, value.animationId);
      if (!slideId || !effect) return null;
      const index = value.index ?? motion.active!.animations.indexOf(effect) + (value.by ?? 0);
      return invokePeerless(run, { method: 'moveAnimation', args: [slideId, effect.id, index] });
    }
    default: return null;
  }
}
