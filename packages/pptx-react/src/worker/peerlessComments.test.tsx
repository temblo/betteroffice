import { open, story } from './peerlessTestHarness';
import { expect, spyOn, test } from 'bun:test';
import { peerlessImagePreparation } from './usePeerlessInsertion';
const { act, fireEvent, waitFor } = await import('@testing-library/react');

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0x0d, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 1, 0, 0,
  0, 1, 8, 6, 0, 0, 0, 0x1f, 0x15, 0xc4, 0x89, 0, 0, 0, 0x0d, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0xf8, 0xcf, 0xc0, 0xf0,
  0x1f, 0, 0x05, 0, 0x01, 0xff, 0x89, 0x99, 0x3d, 0x1d, 0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82]);

function withClipboard<T>(items: { type: string; data: Blob }[], run: () => Promise<T>): Promise<T> {
  const previous = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: {
    readText: async () => '',
    read: async () => [{ types: items.map((item) => item.type),
      getType: async (type: string) => items.find((item) => item.type === type)!.data }],
  } });
  return run().finally(() => {
    if (previous) Object.defineProperty(navigator, 'clipboard', previous);
    else Reflect.deleteProperty(navigator, 'clipboard');
  });
}

test('comment commands add, reply, edit, resolve and delete threads the view lists and pins draw', async () => {
  const value = await open({ commentAuthor: { name: 'Ana', initials: 'A' } });
  const { api } = value;
  const commands = api.commands;
  expect(api.view.getSnapshot().comments).toEqual([]);
  expect(commands.getState('addComment', { text: 'Check' }).disabledReason?.code).toBe('shape-required');
  await value.select();
  let added: Awaited<ReturnType<typeof commands.execute<'addComment'>>> | undefined;
  let selectedOnResolve = null as string | null;
  await act(async () => {
    added = await commands.execute('addComment', { text: 'Check this' });
    selectedOnResolve = api.view.getSnapshot().selectedCommentId;
  });
  const made = added?.ok ? added.output?.commentId : undefined;
  expect(added).toEqual({ ok: true, status: 'executed', output: { commentId: made! } });
  expect(typeof made).toBe('string');
  expect(selectedOnResolve, 'selected before the command resolves').toBe(made!);
  await waitFor(() => expect(api.view.getSnapshot().comments).toHaveLength(1));
  const thread = api.view.getSnapshot().comments[0]!;
  expect(thread.id).toBe(made!);
  expect(thread).toMatchObject({ author: 'Ana', initials: 'A', text: 'Check this', resolved: false,
    slideId: api.view.getSnapshot().activeSlideId, anchor: { kind: 'shape', shapeId: value.box.shapeId } });
  await waitFor(() => expect(api.view.getSnapshot().selectedCommentId).toBe(thread.id));
  const pin = await waitFor(() => value.view.getByTestId('pptx-comment-pin'));
  expect(pin.getAttribute('aria-pressed')).toBe('true');
  expect(pin.getAttribute('aria-label')).toBe('Comment by Ana');

  await act(async () => { expect((await commands.execute('replyComment', { text: 'Looks fine', author: { name: 'Ben' } })).ok).toBe(true); });
  await waitFor(() => expect(api.view.getSnapshot().comments[0]!.replies.map((reply) => [reply.author, reply.text]))
    .toEqual([['Ben', 'Looks fine']]));
  const reply = api.view.getSnapshot().comments[0]!.replies[0]!;
  expect(commands.getState('editComment', { commentId: reply.id, text: 'x' }).disabledReason?.code).toBe('not-comment-author');
  await act(async () => { expect((await commands.execute('editComment', { commentId: thread.id, text: 'Check this again' })).ok).toBe(true); });
  await waitFor(() => expect(api.view.getSnapshot().comments[0]!.text).toBe('Check this again'));
  expect(commands.getState('resolveComment', { resolved: true }).value).toBe(false);
  await act(async () => { expect((await commands.execute('resolveComment', { resolved: true })).ok).toBe(true); });
  await waitFor(() => expect(api.view.getSnapshot().comments[0]!.resolved).toBe(true));
  await waitFor(() => expect(value.view.getByTestId('pptx-comment-pin').getAttribute('aria-label')).toBe('Resolved comment by Ana'));
  await act(async () => { expect((await commands.execute('resolveComment', { resolved: false })).ok).toBe(true); });
  await waitFor(() => expect(api.view.getSnapshot().comments[0]!.resolved).toBe(false));

  await act(async () => {
    expect((await commands.execute('addComment', { text: 'A point', point: { xEmu: 4_000_000, yEmu: 3_000_000 } })).ok).toBe(true);
  });
  await waitFor(() => expect(value.view.getAllByTestId('pptx-comment-pin')).toHaveLength(2));
  const second = api.view.getSnapshot().comments[1]!;
  expect(second.anchor).toEqual({ kind: 'point', xEmu: 4_000_000, yEmu: 3_000_000 });
  act(() => { fireEvent.click(value.view.getAllByTestId('pptx-comment-pin')[0]!); });
  await waitFor(() => expect(api.view.getSnapshot().selectedCommentId).toBe(thread.id));
  await act(async () => { await api.selectComment(second.id); });
  expect(api.view.getSnapshot().selectedCommentId).toBe(second.id);
  await expect(api.selectComment('comment:none')).rejects.toMatchObject({ code: 'target-changed' });
  expect(api.view.getSnapshot().selectedCommentId, 'a refused selection keeps the last one').toBe(second.id);
  const pins = value.view.getAllByTestId('pptx-comment-pin');
  const selectedPin = pins.find((entry) => entry.getAttribute('data-comment-id') === second.id)!;
  expect(selectedPin.style.background).toBe('var(--bo-comment-pin-selected, #dbeafe)');
  expect(pins.find((entry) => entry !== selectedPin)!.style.background).toBe('var(--bo-comment-pin, #fef3c7)');
  expect(selectedPin.style.color).toBe('var(--bo-comment-pin-text, #111827)');

  await act(async () => { expect((await commands.execute('deleteComment', null)).ok).toBe(true); });
  await waitFor(() => expect(api.view.getSnapshot().comments.map((entry) => entry.id)).toEqual([thread.id]));
  expect(api.view.getSnapshot().selectedCommentId).toBeNull();
  await act(async () => { expect((await commands.execute('undo', null)).ok).toBe(true); });
  await waitFor(() => expect(api.view.getSnapshot().comments).toHaveLength(2));
  const saved = await api.save();
  expect(saved.byteLength).toBeGreaterThan(0);
});

test('find lists matches with their context, selects one and replaces one or all as one undo step', async () => {
  const value = await open();
  const { api } = value;
  const found = await api.findAll({ text: 'ALPHA' });
  expect(found.truncated).toBe(false);
  expect(found.matches.map((match) => [match.slideIndex, match.text, match.start, match.end, match.after])).toEqual([
    [0, 'alpha', 0, 5, ' beta'], [0, 'alpha', 13, 18, ' beta'], [1, 'alpha', 0, 5, ' beta'], [1, 'alpha', 13, 18, ' beta']]);
  expect((await api.findAll({ text: 'ALPHA', matchCase: true })).matches).toEqual([]);
  await act(async () => { expect(await api.selectMatch(found.matches[1]!)).toBe(true); });
  await waitFor(() => expect(value.client.state.selection).toMatchObject({ shapeId: value.box.shapeId, anchor: 13, focus: 18 }));
  const commands = api.commands;
  await act(async () => {
    expect(await commands.execute('replaceText', { match: found.matches[1]!, replacement: 'gamma' }))
      .toEqual({ ok: true, status: 'executed' });
  });
  await waitFor(async () => expect((await story(api)).text).toBe('alpha beta\nx\ngamma beta'));
  await act(async () => {
    expect((await commands.execute('replaceText', { match: found.matches[1]!, replacement: 'delta' })).ok,
      'a stale match no longer reads the same').toBe(false);
  });
  await act(async () => {
    expect(await commands.execute('replaceAll', { query: { text: 'beta', wholeWord: true }, replacement: 'B' }))
      .toEqual({ ok: true, status: 'executed', output: { replaced: 4, skipped: 0 } });
  });
  await waitFor(async () => expect((await story(api)).text).toBe('alpha B\nx\ngamma B'));
  expect((await api.findAll({ text: 'beta' })).matches, 'both slides').toEqual([]);
  await act(async () => { expect((await commands.execute('undo', null)).ok).toBe(true); });
  await waitFor(async () => expect((await story(api)).text).toBe('alpha beta\nx\ngamma beta'));
});

test('a read-only editor finds but does not replace or comment', async () => {
  const value = await open({ readOnly: true, commentAuthor: { name: 'Ana' } });
  const { api } = value;
  expect((await api.findAll({ text: 'beta' })).matches).toHaveLength(4);
  expect(api.commands.getState('replaceAll', { query: { text: 'beta' }, replacement: 'x' }).disabledReason?.code).toBe('read-only');
  expect(api.commands.getState('addComment', { text: 'x', point: { xEmu: 0, yEmu: 0 } }).disabledReason?.code).toBe('read-only');
});

test('pasting HTML keeps its formatting at the caret and an image becomes a picture fitted to the slide', async () => {
  const value = await open();
  const { api } = value;
  const text = await story(api);
  await act(async () => {
    expect(await api.selectText({ slide: 1, shapeId: value.box.shapeId!, storyId: text.storyId, start: 11, end: 12 })).toBe(true);
  });
  await withClipboard([
    { type: 'text/html', data: new Blob(['<p><b>Bold</b> and <a href="https://example.com">link</a></p><ul><li>Item</li></ul>'],
      { type: 'text/html' }) },
    { type: 'text/plain', data: new Blob(['Bold and link\nItem'], { type: 'text/plain' }) },
  ], async () => {
    await act(async () => { expect(await api.commands.execute('paste', null)).toEqual({ ok: true, status: 'executed' }); });
  });
  await waitFor(async () => expect((await story(api)).text).toBe('alpha beta\nBold and link\nItem\nalpha beta'));
  const handle = await api.handleAsync();
  const snapshot = await handle.snapshot();
  const paragraphs = snapshot.slides[0]!.shapes[0]!.textStories[0]!.paragraphs;
  const bold = paragraphs[1]!.runs.find((run) => run.text === 'Bold');
  expect(bold?.style.bold).toBe(true);
  expect(paragraphs[1]!.runs.find((run) => run.text === 'link')?.link).toEqual({ kind: 'url', href: 'https://example.com' });
  expect(JSON.parse(paragraphs[2]!.bulletJson ?? 'null')).not.toBeNull();
  await act(async () => { expect((await api.commands.execute('undo', null)).ok).toBe(true); });
  await waitFor(async () => expect((await story(api)).text).toBe('alpha beta\nx\nalpha beta'));

  const prepare = spyOn(peerlessImagePreparation, 'prepare').mockResolvedValue({ bytes: PNG.slice().buffer,
    contentType: 'image/png', width: 4000, height: 1000 });
  try {
    await act(async () => { await api.clearSelection(); });
    await withClipboard([{ type: 'image/png', data: new Blob([PNG], { type: 'image/png' }) }], async () => {
      await act(async () => { expect(await api.commands.execute('paste', null)).toEqual({ ok: true, status: 'executed' }); });
    });
    await waitFor(async () => expect((await handle.snapshot()).slides[0]!.shapes).toHaveLength(2));
    const picture = (await handle.snapshot()).slides[0]!.shapes[1]!;
    expect(picture.kind).toBe('picture');
    expect(picture.width).toBe(9_144_000);
    expect(picture.height).toBe(2_286_000);
    await withClipboard([{ type: 'image/png', data: new Blob([new Uint8Array(8 * 1024 * 1024 + 1)], { type: 'image/png' }) }], async () => {
      await act(async () => {
        expect(await api.commands.execute('paste', null)).toMatchObject({ ok: false, failure: { code: 'image-too-large',
          message: 'That image is too large to paste.' } });
      });
    });
  } finally { prepare.mockRestore(); }
});

test('a paste with an image and text pastes the text, and text past the limits is refused', async () => {
  const value = await open();
  const { api } = value;
  const text = await story(api);
  await act(async () => {
    expect(await api.selectText({ slide: 1, shapeId: value.box.shapeId!, storyId: text.storyId, start: 11, end: 12 })).toBe(true);
  });
  await withClipboard([
    { type: 'image/png', data: new Blob([PNG], { type: 'image/png' }) },
    { type: 'text/html', data: new Blob(['<table><tr><td>A1</td><td>B1</td></tr></table>'], { type: 'text/html' }) },
    { type: 'text/plain', data: new Blob(['A1\tB1'], { type: 'text/plain' }) },
  ], async () => {
    await act(async () => { expect(await api.commands.execute('paste', null)).toEqual({ ok: true, status: 'executed' }); });
  });
  await waitFor(async () => expect((await story(api)).text).toBe('alpha beta\nA1\tB1\nalpha beta'));
  const handle = await api.handleAsync();
  expect((await handle.snapshot()).slides[0]!.shapes, 'no picture').toHaveLength(1);

  await act(async () => { await api.clearSelection(); });
  await withClipboard([{ type: 'text/plain', data: new Blob(['line\n'.repeat(10_001)], { type: 'text/plain' }) }], async () => {
    await act(async () => {
      expect(await api.commands.execute('paste', null)).toMatchObject({ ok: false, failure: { code: 'paste-too-long',
        message: 'That text is too long to paste at once.' } });
    });
  });
  expect((await handle.snapshot()).slides[0]!.shapes).toHaveLength(1);
});
