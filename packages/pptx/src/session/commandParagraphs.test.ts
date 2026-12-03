import { expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { createSessionClient } from '../../../../shared/office-session/client';
import { createSessionHost } from '../../../../shared/office-session/host';
import { createInProcessPair } from '../../../../shared/office-session/testing/inProcessTransport';
import type { PptxStoryText } from '../edits';
import type { ParagraphSnapshot, StorySnapshot } from '../types';
import { paragraphState, validHyperlink } from './commandParagraphs';
import * as wasm from '../wasm/loader';
import { registerPresentationCommandHandlers } from './commandHost';
import { PRESENTATION_COMMAND_METHODS, type PresentationCommandAck, type PresentationCommandEnvelope,
  type PresentationCommandEvents, type PresentationCommandIntent, type PresentationCommandMethods,
  type PresentationCommandSelection } from './commandProtocol';

const identity = { session: 'paragraphs', incarnation: 'paragraphs-worker' };
const input = { inputTime: 1, undoGroup: 'typing' };

function selection(story: PptxStoryText, anchor = 0, focus = anchor): PresentationCommandSelection {
  return { slideId: story.slideId, shapeId: story.shapeId, storyId: story.storyId,
    anchor, focus, affinity: 'downstream', canResize: true };
}

async function deck(): Promise<Uint8Array> {
  const zip = new JSZip();
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
  const ids = [1, 2];
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>${ids.map((id) => `<Override PartName="/ppt/slides/slide${id}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('')}</Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst>${ids.map((id) => `<p:sldId id="${255 + id}" r:id="rId${id}"/>`).join('')}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${ids.map((id) => `<Relationship Id="rId${id}" Type="${rel}/slide" Target="slides/slide${id}.xml"/>`).join('')}</Relationships>`);
  for (const id of ids) zip.file(`ppt/slides/_rels/slide${id}.xml.rels`, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${rel}/hyperlink" Target="https://example.com/source" TargetMode="External"/></Relationships>`);
  for (const id of ids) zip.file(`ppt/slides/slide${id}.xml`, `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="6000000" cy="1200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>alpha </a:t></a:r><a:r><a:rPr sz="2400"><a:latin typeface="Liberation Sans"/><a:hlinkClick r:id="rId9"/></a:rPr><a:t>beta</a:t></a:r></a:p><a:p><a:r><a:rPr sz="2400"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>gamma</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  return zip.generateAsync({ type: 'uint8array' });
}

async function open(sourceBytes?: Uint8Array) {
  const pair = createInProcessPair();
  const registration = registerPresentationCommandHandlers({ initWasm: async () => {
    await wasm.initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  } });
  let handle: wasm.PresentationHandle;
  const original = wasm.openPresentation;
  const opened = spyOn(wasm, 'openPresentation').mockImplementation((...args) => {
    handle = original(...args);
    return handle;
  });
  createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
    handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
  });
  const rpc = createSessionClient<PresentationCommandMethods, PresentationCommandEvents>(pair.client,
    { methods: PRESENTATION_COMMAND_METHODS });
  try {
    const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const state = await rpc.call.openCommandEditor(new Uint8Array(sourceBytes ?? await deck()).buffer,
      { ...identity, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font).buffer }] });
    const result = (await rpc.call.readEditor({ ...identity, seq: 0 })).result;
    if (!result.ok) throw new Error(result.failure.message);
    return { state, stories: result.stories, handle: () => handle!,
      command(state: PresentationCommandAck, seq: number, intent: unknown, afterSeq?: number) {
        return rpc.call.command({ ...identity, seq, basis: { epoch: state.epoch, version: state.version },
          ...(afterSeq === undefined ? {} : { afterSeq }), ...(intent as PresentationCommandIntent) } as PresentationCommandEnvelope);
      },
      read: () => rpc.call.readEditor({ ...identity, seq: 0 }),
      thumbnail: (slideId: string, knownRevision?: number) => rpc.call.thumbnailFrame({ ...identity, slideId, knownRevision }),
      async dispose() { try { await rpc.dispose(); } finally { opened.mockRestore(); registration.dispose(); pair.client.close(); } },
    };
  } catch (error) {
    opened.mockRestore(); registration.dispose(); pair.client.close();
    throw error;
  }
}


type Session = Awaited<ReturnType<typeof open>>;

function runner(session: Session) {
  let state = session.state as PresentationCommandAck;
  let seq = 0;
  return {
    get state() { return state; },
    async command(intent: unknown) { state = await session.command(state, ++seq, intent); return state; },
  };
}

test('paragraph_properties_apply_report_and_undo_in_one_step', async () => {
  const session = await open();
  try {
    const story = session.stories[0]!;
    const run = runner(session);
    const at = { source: 'confirmed' as const, selection: selection(story, 0, 12) };
    const listed = await run.command({ kind: 'setParagraphProperties', payload: { ...input, at,
      properties: { bullet: { char: '•', font: 'Arial' }, lineSpacing: { multiple: 1.5 }, spaceBeforePt: 6 } } });
    expect(listed.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    const paragraphs = session.handle().story(story.storyId).paragraphs;
    expect(paragraphs.map((paragraph) => paragraph.bulletJson)).toEqual([
      '{"type":"character","value":"•"}', '{"type":"character","value":"•"}']);
    expect(paragraphs[0]!.lineSpacing).toEqual({ type: 'percent', value: 1.5 });
    expect(listed.editState.toolbar.paragraph).toEqual({
      list: { kind: 'bullet', char: '•', font: 'Arial' }, levels: { min: 0, max: 0 },
      lineSpacing: { multiple: 1.5 }, spaceBefore: 6, spaceAfter: 0,
    });
    const deeper = await run.command({ kind: 'setParagraphProperties', payload: { ...input,
      at: { source: 'confirmed', selection: selection(story, 12) }, properties: { levelDelta: 1 } } });
    expect(deeper.editState.toolbar.paragraph?.levels).toEqual({ min: 1, max: 1 });
    const all = await run.command({ kind: 'setSelection', payload: { ...input, selection: selection(story, 0, 12) } });
    expect(all.editState.toolbar.paragraph?.levels).toEqual({ min: 0, max: 1 });
    await run.command({ kind: 'undo', payload: input });
    expect(session.handle().story(story.storyId).paragraphs.map((paragraph) => paragraph.level)).toEqual([0, 0]);
    await run.command({ kind: 'undo', payload: input });
    expect(session.handle().story(story.storyId).paragraphs.map((paragraph) => paragraph.bulletJson)).toEqual([null, null]);
  } finally { await session.dispose(); }
});

test('invalid_paragraph_properties_are_refused', async () => {
  const session = await open();
  try {
    const run = runner(session);
    const at = { source: 'confirmed' as const, selection: selection(session.stories[0]!, 0) };
    for (const properties of [{ bullet: null, numbering: null }, { numbering: { scheme: 'decimal' } },
      { level: 9 }, { lineSpacing: { multiple: 0 } }, { bullet: { char: 'ab' } }, { indent: 4 }]) {
      const refused = await run.command({ kind: 'setParagraphProperties', payload: { ...input, at, properties } });
      expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    }
  } finally { await session.dispose(); }
});

test('highlight_formats_ranges_and_reports_state', async () => {
  const session = await open();
  try {
    const story = session.stories[0]!;
    const run = runner(session);
    const highlighted = await run.command({ kind: 'formatText', payload: { ...input,
      at: { source: 'confirmed', selection: selection(story, 0, 5) }, patch: { highlight: '#FFFF00' } } });
    expect(highlighted.editState.toolbar.formatting?.highlight).toBe('#FFFF00');
    expect(session.handle().story(story.storyId).paragraphs[0]!.runs[0]).toMatchObject({ text: 'alpha', style: { highlight: '#FFFF00' } });
    const mixed = await run.command({ kind: 'setSelection', payload: { ...input, selection: selection(story, 3, 8) } });
    expect(mixed.editState.toolbar.formatting?.highlight).toBeNull();
    await run.command({ kind: 'formatText', payload: { ...input,
      at: { source: 'confirmed', selection: selection(story, 0, 5) }, patch: { highlight: null } } });
    expect(session.handle().story(story.storyId).paragraphs[0]!.runs[0]!.style.highlight).toBeUndefined();
  } finally { await session.dispose(); }
});

test('links_set_report_and_remove_at_a_caret', async () => {
  const session = await open();
  try {
    const story = session.stories[0]!;
    const run = runner(session);
    const source = await run.command({ kind: 'setSelection', payload: { ...input, selection: selection(story, 7) } });
    expect(source.editState.toolbar.link).toEqual({ kind: 'url', href: 'https://example.com/source' });
    expect(source.editState.toolbar.hyperlink).toEqual({ url: 'https://example.com/source' });
    const linked = await run.command({ kind: 'setTextLink', payload: { ...input,
      at: { source: 'confirmed', selection: selection(story, 0, 5) }, link: { kind: 'slide', slideId: story.slideId } } });
    expect(linked.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(linked.editState.toolbar.link).toEqual({ kind: 'slide', slideId: story.slideId });
    expect(session.handle().story(story.storyId).paragraphs[0]!.runs[0]).toMatchObject({
      text: 'alpha', link: { kind: 'slide', slideId: story.slideId } });
    const removed = await run.command({ kind: 'setTextLink', payload: { ...input,
      at: { source: 'confirmed', selection: selection(story, 8) }, link: null } });
    expect(removed.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(removed.editState.toolbar.link).toBeNull();
    const runs = session.handle().story(story.storyId).paragraphs[0]!.runs;
    expect(runs.find((value) => value.text === 'beta')?.link).toEqual({ kind: 'none' });
    const outside = await run.command({ kind: 'setTextLink', payload: { ...input,
      at: { source: 'confirmed', selection: selection(story, 14) }, link: null } });
    expect(outside.outcomes[0]).toMatchObject({ status: 'noop', committed: false });
    const unsafe = await run.command({ kind: 'setTextLink', payload: { ...input,
      at: { source: 'confirmed', selection: selection(story, 0, 5) }, link: { kind: 'url', href: 'javascript:alert(1)' } } });
    expect(unsafe.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    const saved = await JSZip.loadAsync(session.handle().save());
    const slide = await saved.file('ppt/slides/slide1.xml')!.async('string');
    expect(slide).toContain('action="ppaction://hlinksldjump"');
    expect(slide.match(/hlinkClick/g)?.length).toBe(1);
  } finally { await session.dispose(); }
});

test('links_take_only_web_mail_and_phone_addresses', () => {
  for (const href of ['https://example.com', 'HTTP://example.com', 'mailto:a@example.com', 'tel:+1555']) {
    expect(validHyperlink({ kind: 'url', href })).toBe(true);
  }
  for (const href of ['ms-msdt:/id', 'search-ms:query=x', 'smb://host/share', 'javascript:alert(1)', 'file:///x', 'ftp://x']) {
    expect(validHyperlink({ kind: 'url', href })).toBe(false);
  }
});

test('percentage_spacing_from_the_file_reports_points', () => {
  const paragraph = (spaceBefore: ParagraphSnapshot['spaceBefore'], size = 20): ParagraphSnapshot => ({
    id: 'p', alignment: null, level: 0, bulletJson: null, spaceBefore,
    runs: [{ text: 'Text', style: { bold: null, italic: null, color: null, fontFamily: null, underline: null, fontSizePt: size } }] });
  const story = (...paragraphs: ParagraphSnapshot[]): StorySnapshot => ({ id: 's', length: 10, paragraphs });
  expect(paragraphState(story(paragraph({ type: 'percent', value: 0.5 })), 0, 0)?.spaceBefore).toBe(12);
  expect(paragraphState(story(paragraph({ type: 'percent', value: 0.5 }), paragraph({ type: 'points', value: 12 })), 0, 6)
    ?.spaceBefore).toBe(12);
  expect(paragraphState(story(paragraph({ type: 'percent', value: 0.5 }), paragraph({ type: 'points', value: 6 })), 0, 6)
    ?.spaceBefore).toBeNull();
});
