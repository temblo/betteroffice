import type { PresentationCommandAck } from '@betteroffice/pptx/worker';
import type { SlideBackground } from '@betteroffice/pptx';
import type { TFunction } from '@betteroffice/pptx-i18n';
import { designTargets, slideSizeEmu, type PptxDesignEnvironment } from '../commands/designGates';
import type { PptxCommandArgs, PptxSlideBackground } from '../commands/types';
import { bytesToBase64 } from './peerlessCellCommands';
import { invokePeerless } from './peerlessObjectCommands';
import { peerlessSlideSelection } from './peerlessSlideSelection';
import type { PeerlessPresentation } from './usePeerlessPresentation';

/** @internal The design environment of a running editor: the host's slide selection or the current slide. */
export function peerlessDesignEnvironment(run: PeerlessPresentation): PptxDesignEnvironment {
  const state = run.client.state;
  const masterView = state.masterView ?? false;
  const all = (state.slides ?? []).map((slide) => ({ id: slide.id, layoutPartPath: slide.layoutPartPath,
    hidden: slide.hidden ?? false, sectionId: slide.sectionId ?? null, background: slide.background ?? null }));
  const selected = peerlessSlideSelection(run).map((id) => all.find((slide) => slide.id === id)).filter(Boolean);
  const active = run.store.getSnapshot().confirmed?.frame.slideId;
  const slides = selected.length ? selected as PptxDesignEnvironment['slides'] : all.filter((slide) => slide.id === active);
  return { slides, all, sections: (state.sections ?? []).map(({ id, name }) => ({ id, name })),
    layouts: (state.layouts ?? []).map((layout) => ({ partPath: layout.partPath, name: layout.name,
      masterPartPath: layout.masterPartPath ?? null })),
    size: { width: state.size?.width ?? 0, height: state.size?.height ?? 0, type: state.sizeType ?? null }, masterView };
}

function background(value: PptxSlideBackground): SlideBackground {
  const rgb = (color: string) => ({ rgb: color.slice(1).toUpperCase() });
  switch (value.kind) {
    case 'inherit': return { kind: 'inherit' };
    case 'color': return { kind: 'fill', fill: { type: 'solid', color: rgb(value.color) } };
    case 'gradient': return { kind: 'fill', fill: { type: 'gradient', gradient: { type: 'linear',
      angle: ((value.angle ?? 90) % 360 + 360) % 360,
      stops: [{ position: 0, color: rgb(value.from) }, { position: 100_000, color: rgb(value.to) }] } } as never };
    case 'picture': return { kind: 'picture', picture: {
      contentType: value.contentType === 'image/jpg' ? 'image/jpeg' : value.contentType, mediaBase64: bytesToBase64(value.bytes) } };
  }
}

type DesignCommand = 'slideLayout' | 'slideBackground' | 'hideSlide' | 'addSection' | 'renameSection' | 'removeSection' |
  'moveSection' | 'slideSize' | 'editMaster';

/** @internal Runs a slide design command on the slides it names or the selected ones; `null` when it names none. */
export function peerlessDesignCommand<K extends DesignCommand>(run: PeerlessPresentation, design: PptxDesignEnvironment,
  id: K, args: PptxCommandArgs[K], t: TFunction): Promise<PresentationCommandAck> | null {
  const ids = (slideIds: readonly string[] | undefined) => designTargets(design, slideIds)?.map((slide) => slide.id) ?? [];
  const section = (sectionId: string | undefined) => sectionId ?? design.slides[0]?.sectionId ?? null;
  switch (id) {
    case 'slideLayout': {
      const { layoutPartPath, slideIds } = args as PptxCommandArgs['slideLayout'];
      const targets = ids(slideIds);
      return targets.length ? invokePeerless(run, { method: 'setSlidesLayout', args: [targets, layoutPartPath] }) : null;
    }
    case 'slideBackground': {
      const value = args as PptxCommandArgs['slideBackground'];
      const targets = value.all ? design.all.map((slide) => slide.id) : ids(value.slideIds);
      return targets.length
        ? invokePeerless(run, { method: 'setSlidesBackground', args: [targets, background(value.background)] }) : null;
    }
    case 'hideSlide': {
      const value = args as PptxCommandArgs['hideSlide'];
      const targets = designTargets(design, value?.slideIds) ?? [];
      if (!targets.length) return null;
      const hidden = value?.hidden ?? !targets.every((slide) => slide.hidden);
      return invokePeerless(run, { method: 'setSlidesHidden', args: [targets.map((slide) => slide.id), hidden] });
    }
    case 'addSection': {
      const value = args as PptxCommandArgs['addSection'];
      const slideId = value.slideId ?? design.slides[0]?.id;
      return slideId ? invokePeerless(run, { method: 'addSection',
        args: [slideId, value.name ?? t('commands.untitledSection'), t('commands.defaultSection')] }) : null;
    }
    case 'renameSection': {
      const value = args as PptxCommandArgs['renameSection'];
      const sectionId = section(value.sectionId);
      return sectionId ? invokePeerless(run, { method: 'renameSection', args: [sectionId, value.name] }) : null;
    }
    case 'removeSection': {
      const sectionId = section((args as PptxCommandArgs['removeSection']).sectionId);
      return sectionId ? invokePeerless(run, { method: 'removeSection', args: [sectionId] }) : null;
    }
    case 'moveSection': {
      const value = args as PptxCommandArgs['moveSection'];
      const sectionId = section(value.sectionId);
      return sectionId ? invokePeerless(run, { method: 'moveSection', args: [sectionId, value.index] }) : null;
    }
    case 'slideSize': {
      const value = args as PptxCommandArgs['slideSize'];
      return invokePeerless(run, { method: 'setSlideSize', args: [slideSizeEmu(value.size), value.mode ?? 'scale'] });
    }
    case 'editMaster': {
      const value = args as PptxCommandArgs['editMaster'];
      return run.store.dispatch({ kind: 'setMasterView', payload: { enabled: value?.enabled ?? !design.masterView,
        inputTime: performance.now(), undoGroup: 'masters' } });
    }
    default: return null;
  }
}
