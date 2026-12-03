import { expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { createSessionClient } from '../../../../shared/office-session/client';
import { createSessionHost } from '../../../../shared/office-session/host';
import { createInProcessPair } from '../../../../shared/office-session/testing/inProcessTransport';
import * as wasm from '../wasm/loader';
import { registerPresentationCommandHandlers } from './commandHost';
import { PRESENTATION_COMMAND_METHODS, type PresentationCommandAck, type PresentationCommandEnvelope,
  type PresentationCommandEvents, type PresentationCommandIntent, type PresentationCommandMethods,
  type PresentationCommandObjectSelection } from './commandProtocol';

const identity = { session: 'arrange', incarnation: 'arrange-worker' };
const input = { inputTime: 1, undoGroup: 'typing' };


async function deck(): Promise<Uint8Array> {
  const zip = new JSZip();
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
  const ids = [1];
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>${ids.map((id) => `<Override PartName="/ppt/slides/slide${id}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('')}</Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst>${ids.map((id) => `<p:sldId id="${255 + id}" r:id="rId${id}"/>`).join('')}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${ids.map((id) => `<Relationship Id="rId${id}" Type="${rel}/slide" Target="slides/slide${id}.xml"/>`).join('')}</Relationships>`);
  for (const id of ids) zip.file(`ppt/slides/_rels/slide${id}.xml.rels`, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${rel}/hyperlink" Target="https://example.com/source" TargetMode="External"/></Relationships>`);
  for (const id of ids) zip.file(`ppt/slides/slide${id}.xml`, `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="A"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="2000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="4000000" y="1000000"/><a:ext cx="1000000" cy="1000000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></p:spPr></p:sp><p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="6000000" y="3000000"/><a:ext cx="2500000" cy="1000000"/><a:chOff x="6000000" y="3000000"/><a:chExt cx="2500000" cy="1000000"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="5" name="C"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="6000000" y="3000000"/><a:ext cx="1000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="6" name="D"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="7500000" y="3000000"/><a:ext cx="1000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFAA00"/></a:solidFill></p:spPr></p:sp></p:grpSp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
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
    return { state, handle: () => handle!,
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

test('several_shapes_select_toggle_and_report_their_arrangement', async () => {
  const session = await open();
  try {
    const run = runner(session);
    const ids = (name: string) => shape(session, name).id;
    const picked = await run.command({ kind: 'selectObject', payload: { ...input, frame: frame(run.state),
      shapeIds: [ids('A'), ids('B'), ids('G')] } });
    const selected = picked.selection as PresentationCommandObjectSelection;
    expect(selected.shapeId).toBe(ids('A'));
    expect(selected.members?.map((member) => member.shapeId)).toEqual([ids('A'), ids('B'), ids('G')]);
    const arrangement = picked.editState.object?.arrangement;
    expect(arrangement?.topLevelIds).toEqual([ids('A'), ids('B'), ids('G')]);
    expect(arrangement?.canGroup).toBe(true);
    expect(arrangement?.canUngroup).toBe(true);
    expect(arrangement?.y).toBeNull();
    const toggled = await run.command({ kind: 'selectObject', payload: { ...input, frame: frame(run.state),
      shapeId: ids('B'), mode: 'toggle' } });
    expect((toggled.selection as PresentationCommandObjectSelection).members?.map((member) => member.shapeId))
      .toEqual([ids('A'), ids('G')]);
    const all = await run.command({ kind: 'selectObject', payload: { ...input, frame: frame(run.state), all: true } });
    expect((all.selection as PresentationCommandObjectSelection).members).toHaveLength(3);
    const marquee = await run.command({ kind: 'selectObject', payload: { ...input, frame: frame(run.state),
      marquee: { x: 90, y: 90, width: 450, height: 150 } } });
    expect((marquee.selection as PresentationCommandObjectSelection).members?.map((member) => member.shapeId))
      .toEqual([ids('A'), ids('B')]);
    const empty = await run.command({ kind: 'selectObject', payload: { ...input, frame: frame(run.state),
      marquee: { x: 0, y: 600, width: 10, height: 10 } } });
    expect(empty.selection).toBeNull();
  } finally { await session.dispose(); }
});

test('a_second_click_enters_a_group_and_selection_stays_inside_it', async () => {
  const session = await open();
  try {
    const run = runner(session);
    const child = { x: 6_500_000 / 9525, y: 3_500_000 / 9525, scale: 1 };
    const group = await run.command({ kind: 'selectObject', payload: { ...input, frame: frame(run.state), ...child } });
    expect((group.selection as PresentationCommandObjectSelection).shapeId).toBe(shape(session, 'G').id);
    const entered = await run.command({ kind: 'selectObject', payload: { ...input, frame: frame(run.state), ...child, enter: true } });
    const inside = entered.selection as PresentationCommandObjectSelection;
    expect(inside.shapeId).toBe(shape(session, 'C').id);
    expect(inside.parentId).toBe(shape(session, 'G').id);
    expect(inside.canMove).toBe(true);
    expect(inside.parentSpace?.matrix).toEqual([1, 0, 0, 1, 0, 0]);
    expect(entered.editState.object?.arrangement?.topLevelIds).toEqual([]);
    expect(entered.editState.object?.formattable).toBe(true);
    await run.command({ kind: 'moveShape', payload: { ...input, frame: frame(run.state),
      target: { slideId: inside.slideId, shapeId: inside.shapeId, token: inside.token }, x: 6_100_000, y: 3_200_000 } });
    await run.command({ kind: 'invoke', payload: { ...input, method: 'setShapeFill', args: [inside.slideId, inside.shapeId, '#123456'] } });
    const moved = shape(session, 'C');
    expect([moved.x, moved.y, moved.resolvedFillColor]).toEqual([6_100_000, 3_200_000, '#123456']);
    const sibling = await run.command({ kind: 'selectObject', payload: { ...input, frame: frame(run.state),
      x: 8_000_000 / 9525, y: 3_500_000 / 9525, scale: 1 } });
    expect((sibling.selection as PresentationCommandObjectSelection).shapeId).toBe(shape(session, 'D').id);
  } finally { await session.dispose(); }
});

test('structural_edits_select_what_they_make_and_undo_in_one_step', async () => {
  const session = await open();
  try {
    const run = runner(session);
    const slideId = run.state.activeSlideId!;
    const [a, b] = [shape(session, 'A').id, shape(session, 'B').id];
    await run.command({ kind: 'selectObject', payload: { ...input, frame: frame(run.state), shapeIds: [a, b] } });
    const turned = await run.command({ kind: 'invoke', payload: { ...input, method: 'setShapeTransforms',
      args: [slideId, [{ shapeId: a, rotationDeg: 45 }, { shapeId: b, flipH: true }]] } });
    expect(turned.outcomes[0]).toMatchObject({ status: 'applied', committed: true });
    expect(shape(session, 'A').rotationDeg).toBe(45);
    expect((turned.selection as PresentationCommandObjectSelection).members).toHaveLength(2);
    expect((turned.selection as PresentationCommandObjectSelection).rotationDeg).toBe(45);
    const grouped = await run.command({ kind: 'invoke', payload: { ...input, method: 'groupShapes', args: [slideId, [a, b]] } });
    const group = (grouped.mutationResult as { shapeId: string }).shapeId;
    expect((grouped.selection as PresentationCommandObjectSelection).shapeId).toBe(group);
    expect((grouped.selection as PresentationCommandObjectSelection).members).toBeUndefined();
    const copies = await run.command({ kind: 'invoke', payload: { ...input, method: 'duplicateShapes', args: [slideId, [group], 152400, 152400] } });
    const copy = (copies.mutationResult as { shapeIds: string[] }).shapeIds[0]!;
    expect((copies.selection as PresentationCommandObjectSelection).shapeId).toBe(copy);
    const ungrouped = await run.command({ kind: 'invoke', payload: { ...input, method: 'ungroupShapes', args: [slideId, [copy]] } });
    expect((ungrouped.selection as PresentationCommandObjectSelection).members).toHaveLength(2);
    const removed = await run.command({ kind: 'invoke', payload: { ...input, method: 'removeShapes',
      args: [slideId, (ungrouped.selection as PresentationCommandObjectSelection).members!.map((member) => member.shapeId)] } });
    expect(removed.selection).toBeNull();
    await run.command({ kind: 'undo', payload: input });
    await run.command({ kind: 'undo', payload: input });
    await run.command({ kind: 'undo', payload: input });
    expect(session.handle().snapshot().slides[0]!.shapes.map((value) => value.name)).toEqual(['Group', 'G']);
    await run.command({ kind: 'undo', payload: input });
    expect(session.handle().snapshot().slides[0]!.shapes.map((value) => value.name)).toEqual(['A', 'B', 'G']);
    const refused = await run.command({ kind: 'invoke', payload: { ...input, method: 'groupShapes', args: [slideId, [a]] } });
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    const line = await run.command({ kind: 'invoke', payload: { ...input, method: 'addLine', args: [slideId,
      { name: 'Line', start: { x: 0, y: 0 }, end: { x: 900000, y: 0 }, stroke: { tailEnd: 'triangle', dash: 'dash' } }] } });
    expect((line.selection as PresentationCommandObjectSelection).line).toBe(true);
    expect(line.editState.object?.arrangement?.tailEnd).toBe('triangle');
    const saved = await JSZip.loadAsync(session.handle().save());
    expect(await saved.file('ppt/slides/slide1.xml')!.async('string')).toContain('<p:cxnSp>');
  } finally { await session.dispose(); }
});

test('a_turned_shape_resizes_along_its_own_axes', async () => {
  const session = await open();
  try {
    const run = runner(session);
    const slideId = run.state.activeSlideId!;
    const a = shape(session, 'A').id;
    await run.command({ kind: 'invoke', payload: { ...input, method: 'setShapeTransforms', args: [slideId, [{ shapeId: a, rotationDeg: 90 }]] } });
    const picked = await run.command({ kind: 'selectObject', payload: { ...input, frame: frame(run.state), shapeId: a } });
    const object = picked.selection as PresentationCommandObjectSelection;
    expect(object.canResize).toBe(true);
    const resized = await run.command({ kind: 'setShapeRect', payload: { ...input, frame: frame(run.state),
      target: { slideId, shapeId: a, token: object.token },
      rect: { x: 1_000_000, y: 1_000_000, width: 3_000_000, height: 1_000_000 } } });
    expect(resized.outcomes[0]).toMatchObject({ status: 'applied' });
    expect(shape(session, 'A')).toMatchObject({ width: 3_000_000, rotationDeg: 90 });
  } finally { await session.dispose(); }
});

function shape(session: Session, name: string) {
  const find = (shapes: ReturnType<ReturnType<Session['handle']>['snapshot']>['slides'][number]['shapes']): typeof shapes[number] | undefined => {
    for (const value of shapes) {
      if (value.name === name) return value;
      const child = find(value.children);
      if (child) return child;
    }
    return undefined;
  };
  return find(session.handle().snapshot().slides[0]!.shapes)!;
}

function frame(state: PresentationCommandAck) {
  const { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation } = state.frame!;
  return { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation };
}
