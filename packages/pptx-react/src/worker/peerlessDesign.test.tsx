import { open } from './peerlessTestHarness';
import { expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { PptxCommandAdmissionError } from '../commands/createPptxCommandStore';
const { act, waitFor } = await import('@testing-library/react');

const TITLE = 'ppt/slideLayouts/slideLayout2.xml';
const CONTENT = 'ppt/slideLayouts/slideLayout3.xml';

async function designDeck() {
  const file = new Uint8Array(await readFile(new URL('../../../../crates/pptx-render/tests/fixtures/prstgeom.pptx', import.meta.url)));
  const value = await open({ slideStrip: false, notes: false, file });
  for (let count = 0; count < 2; count++) {
    await act(async () => { await value.api.commands.execute('insertSlide', { layoutPartPath: TITLE }); });
  }
  await waitFor(() => expect(value.api.view.getSnapshot().slides).toHaveLength(3));
  return value;
}

test('the host view reports hidden slides, sections and the slides a host selected, and commands act on them', async () => {
  const value = await designDeck();
  const view = value.api.view;
  const commands = value.api.commands;
  const ids = view.getSnapshot().slides.map((slide) => slide.id);
  expect(view.getSnapshot()).toMatchObject({ masterView: false, sections: [], selectedSlideIds: [] });
  expect(view.getSnapshot().slides.map((slide) => [slide.kind, slide.hidden, slide.section])).toEqual(
    ids.map(() => ['slide', false, null]));

  act(() => { value.api.selectSlides([ids[1]!, ids[2]!]); });
  expect(view.getSnapshot().selectedSlideIds).toEqual([ids[1], ids[2]]);
  expect(commands.getState('hideSlide')).toMatchObject({ enabled: true, active: false });
  await act(async () => { expect(await commands.execute('hideSlide', null)).toEqual({ ok: true, status: 'executed' }); });
  await waitFor(() => expect(view.getSnapshot().slides.map((slide) => slide.hidden)).toEqual([false, true, true]));
  expect(commands.getState('hideSlide').active).toBe(true);

  await act(async () => { expect(await commands.execute('addSection', { name: 'Second' })).toEqual({ ok: true, status: 'executed' }); });
  await waitFor(() => expect(value.client.state.sections?.length).toBe(2));
  await waitFor(() => expect(view.getSnapshot().sections.map((section) => section.name)).toEqual(['Default Section', 'Second']));
  expect(view.getSnapshot().slides.map((slide) => slide.section?.name)).toEqual(['Default Section', 'Second', 'Second']);
  expect(commands.getState('renameSection').value).toBe('Second');

  expect(commands.getState('slideLayout').options?.map((option) => option.args.layoutPartPath)).toContain(CONTENT);
  await act(async () => { await commands.execute('slideLayout', { layoutPartPath: CONTENT }); });
  await waitFor(() => expect(view.getSnapshot().slides.map((slide) => slide.layoutPartPath)).toEqual(
    [view.getSnapshot().slides[0]!.layoutPartPath, CONTENT, CONTENT]));

  await act(async () => { await commands.execute('slideBackground', { background: { kind: 'color', color: '#00ff00' }, all: true }); });
  act(() => { value.api.selectSlides([]); });
  await waitFor(() => expect(commands.getState('slideBackground').value).toEqual({ kind: 'color', color: '#00FF00' }));

  await act(async () => { await commands.execute('slideSize', { size: 'standard' }); });
  await waitFor(() => expect(commands.getState('slideSize').value).toBe('standard'));
  expect(() => value.api.selectSlides(['a', 'a'])).toThrow(PptxCommandAdmissionError);
});

test('the master view lists masters and layouts, turns off slide commands and paints layout previews', async () => {
  const value = await designDeck();
  const view = value.api.view;
  const commands = value.api.commands;
  const slides = view.getSnapshot().slides.map((slide) => slide.id);
  const canvas = document.createElement('canvas');
  await act(async () => { await value.api.paintLayout(TITLE, canvas, 160); });
  expect(canvas.style.width).toBe('160px');
  await expect(value.api.paintLayout('ppt/slideLayouts/none.xml', canvas, 160)).rejects.toBeInstanceOf(PptxCommandAdmissionError);

  await act(async () => { await commands.execute('editMaster', { enabled: true }); });
  await waitFor(() => expect(view.getSnapshot().masterView).toBe(true));
  const entries = view.getSnapshot().slides;
  expect(entries[0]!.kind).toBe('master');
  expect(entries.slice(1).every((entry) => entry.kind === 'layout')).toBe(true);
  const names = new Map((value.client.state.masters ?? []).map((master) => [master.id, master.name]));
  const named = entries.findIndex((entry) => names.get(entry.id));
  expect(named, 'a layout has a name').toBeGreaterThan(0);
  await act(async () => { await value.api.goToSlide(named + 1); });
  await waitFor(() => expect(view.getSnapshot().activeSlideId).toBe(entries[named]!.id));
  for (const entry of view.getSnapshot().slides) {
    const name = names.get(entry.id);
    if (name) expect(entry.title, `${entry.kind} ${entry.id} shows its name`).toBe(name);
  }
  expect(commands.getState('hideSlide').disabledReason?.code).toBe('master-view');
  expect(commands.getState('insertSlide').disabledReason?.code).toBe('master-view');
  expect(commands.getState('editMaster')).toMatchObject({ enabled: true, active: true });
  const preview = document.createElement('canvas');
  await act(async () => { await value.api.paintLayout(TITLE, preview, 96); });
  expect(preview.style.width).toBe('96px');

  await act(async () => { await commands.execute('editMaster', null); });
  await waitFor(() => expect(view.getSnapshot().masterView).toBe(false));
  expect(view.getSnapshot().slides.map((slide) => slide.id)).toEqual(slides);
});
