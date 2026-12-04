import { describe, expect, test } from 'bun:test';
import { evaluatePptxCommand } from './evaluate';
import { SLIDE_SIZES, slideSizeEmu, type PptxDesignEnvironment } from './designGates';
import { PPTX_COMMAND_DESCRIPTORS } from './descriptors';
import { testEnvironment } from './testing';
import type { PptxCommandArgs, PptxCommandId } from './types';
import { slideshowOrder } from '../worker/PeerlessReview';

const TITLE = 'ppt/slideLayouts/slideLayout1.xml';
const CONTENT = 'ppt/slideLayouts/slideLayout2.xml';
const OTHER = 'ppt/slideLayouts/slideLayout3.xml';

function slide(id: string, overrides: Partial<PptxDesignEnvironment['all'][number]> = {}): PptxDesignEnvironment['all'][number] {
  return { id, layoutPartPath: TITLE, hidden: false, sectionId: 'section:0', background: null, ...overrides };
}

function design(overrides: Partial<PptxDesignEnvironment> = {}): PptxDesignEnvironment {
  const all = [slide('a'), slide('b', { hidden: true, background: { kind: 'color', color: '#ff0000' } }),
    slide('c', { layoutPartPath: CONTENT, sectionId: 'section:1' })];
  return { slides: [all[0]!], all, sections: [{ id: 'section:0', name: 'Intro' }, { id: 'section:1', name: 'End' }],
    layouts: [{ partPath: TITLE, name: 'Title', masterPartPath: 'm1' }, { partPath: CONTENT, name: 'Content', masterPartPath: 'm1' },
      { partPath: OTHER, name: 'Other', masterPartPath: 'm2' }],
    size: { width: 12_192_000, height: 6_858_000, type: null }, masterView: false, ...overrides };
}

function state<K extends PptxCommandId>(id: K, args?: PptxCommandArgs[K], overrides: Partial<PptxDesignEnvironment> = {},
  readOnly = false) {
  return evaluatePptxCommand(id, args, testEnvironment({ design: design(overrides), readOnly }));
}

describe('slide design commands', () => {
  test('are document edits that a read-only editor refuses, except the master view', () => {
    for (const [id, args] of [['slideLayout', { layoutPartPath: CONTENT }], ['slideBackground', { background: { kind: 'inherit' } }],
      ['hideSlide', null], ['addSection', {}], ['renameSection', { name: 'A' }], ['removeSection', {}],
      ['moveSection', { index: 1 }], ['slideSize', { size: 'standard' }]] as const) {
      expect(state(id, args as never).enabled).toBe(true);
      expect(state(id, args as never, {}, true).disabledReason?.code).toBe('read-only');
      expect(PPTX_COMMAND_DESCRIPTORS[id].mutatesDocument).toBe(true);
    }
    expect(state('editMaster', null, {}, true).enabled).toBe(true);
    expect(PPTX_COMMAND_DESCRIPTORS.editMaster.mutatesDocument).toBe(false);
  });

  test('a layout lists the layouts of the selected slides master and maps only within it', () => {
    const picker = state('slideLayout');
    expect(picker.value).toBe(TITLE);
    expect(picker.options?.map((option) => option.label)).toEqual(['Title', 'Content']);
    expect(picker.options?.map((option) => option.state.active)).toEqual([true, false]);
    expect(state('slideLayout', { layoutPartPath: OTHER }).disabledReason?.code).toBe('invalid-layout');
    expect(state('slideLayout', undefined, { slides: design().all }).value).toBeNull();
    expect(state('slideLayout', { layoutPartPath: CONTENT, slideIds: ['nope'] }).disabledReason?.code).toBe('slide-required');
  });

  test('a background reports the selected slides own one and mixes', () => {
    expect(state('slideBackground').value).toEqual({ kind: 'inherit' });
    const red = { slides: [design().all[1]!] };
    expect(state('slideBackground', undefined, red).value).toEqual({ kind: 'color', color: '#FF0000' });
    expect(state('slideBackground', { background: { kind: 'color', color: '#ff0000' } }, red).active).toBe(true);
    expect(state('slideBackground', undefined, { slides: design().all }).value).toBeNull();
    expect(state('slideBackground').options?.map((option) => option.label)).toEqual(['Layout background', 'White', 'Black']);
    expect(state('slideBackground', { background: { kind: 'color', color: 'red' } } as never).disabledReason?.code)
      .toBe('invalid-arguments');
  });

  test('hide reports hidden slides and refuses hiding every slide', () => {
    expect(state('hideSlide').active).toBe(false);
    expect(state('hideSlide', undefined, { slides: design().all.slice(0, 2) }).active).toBe('mixed');
    expect(state('hideSlide', { hidden: true, slideIds: ['a', 'b', 'c'] }).disabledReason?.code).toBe('last-slide');
    expect(state('hideSlide', { hidden: false, slideIds: ['a', 'b', 'c'] }).enabled).toBe(true);
    expect(state('hideSlide', null, { slides: [design().all[0]!, design().all[2]!] }).disabledReason?.code,
      'a toggle that would hide the last shown slides').toBe('last-slide');
    expect(state('hideSlide', { hidden: true, slideIds: ['a', 'c'] }).disabledReason?.code).toBe('last-slide');
    expect(state('hideSlide', null).enabled).toBe(true);
    expect(state('hideSlide', null, { slides: [design().all[1]!] }).enabled, 'showing a hidden slide').toBe(true);
  });

  test('section commands read the first selected slide and need one in a section', () => {
    expect(state('renameSection').value).toBe('Intro');
    expect(state('moveSection', undefined, { slides: [design().all[2]!] }).value).toBe(1);
    expect(state('removeSection', {}, { slides: [slide('x', { sectionId: null })] }).disabledReason?.code).toBe('section-required');
    expect(state('moveSection', { index: 2 }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('renameSection', { name: ' ' }).disabledReason?.code).toBe('invalid-arguments');
    expect(state('addSection', {}, { slides: [] }).disabledReason?.code).toBe('slide-required');
  });

  test('the slide size reports its preset or its points', () => {
    expect(state('slideSize').value).toBe('widescreen');
    expect(state('slideSize', undefined, { size: { width: 9_144_000, height: 6_858_000, type: 'screen4x3' } }).value)
      .toBe('standard');
    expect(state('slideSize', undefined, { size: { width: 12_700 * 500, height: 12_700 * 300, type: null } }).value)
      .toEqual({ widthPt: 500, heightPt: 300 });
    expect(state('slideSize').options?.map((option) => option.args.size)).toEqual(SLIDE_SIZES.map((entry) => entry.size));
    expect(slideSizeEmu('a4')).toEqual({ widthEmu: 9_906_000, heightEmu: 6_858_000, sizeType: 'A4' });
    expect(slideSizeEmu({ widthPt: 720, heightPt: 540 })).toEqual({ widthEmu: 9_144_000, heightEmu: 6_858_000 });
    expect(state('slideSize', { size: { widthPt: 10, heightPt: 540 } }).disabledReason?.code).toBe('invalid-arguments');
  });

  test('the master view turns off the slide commands but the background and reports itself', () => {
    const masters = { masterView: true };
    for (const id of ['slideLayout', 'hideSlide', 'insertSlide', 'deleteSlide', 'duplicateSlide', 'slideshow'] as const) {
      expect(state(id, undefined, masters).disabledReason?.code).toBe('master-view');
    }
    expect(state('editMaster', undefined, masters)).toMatchObject({ enabled: true, value: true, active: true });
    const layout = slide('layout:1', { sectionId: null });
    expect(state('slideBackground', { background: { kind: 'color', color: '#00ff00' } },
      { masterView: true, slides: [layout], all: [layout] }).enabled, 'a layout background is set in the master view')
      .toBe(true);
    expect(state('editMaster')).toMatchObject({ enabled: true, value: false, active: false });
  });

  test('a slideshow skips hidden slides but shows the one it starts from', () => {
    const slides = [{ id: 'a' }, { id: 'b', hidden: true }, { id: 'c' }, { id: 'd', hidden: true }];
    expect(slideshowOrder(slides, 'a')).toEqual([0, 2]);
    expect(slideshowOrder(slides, 'd')).toEqual([0, 2, 3]);
  });
});
