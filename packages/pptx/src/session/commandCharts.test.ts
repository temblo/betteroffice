import { expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { createSessionClient } from '../../../../shared/office-session/client';
import { createSessionHost } from '../../../../shared/office-session/host';
import { createInProcessPair } from '../../../../shared/office-session/testing/inProcessTransport';
import * as wasm from '../wasm/loader';
import { registerPresentationCommandHandlers } from './commandHost';
import { PRESENTATION_COMMAND_METHODS, type PresentationCommandAck, type PresentationCommandEnvelope,
  type PresentationCommandEvents, type PresentationCommandIntent, type PresentationCommandMethods } from './commandProtocol';
import type { ChartTable } from '../types';

const identity = { session: 'charts', incarnation: 'charts-worker' };
const input = { inputTime: 1, undoGroup: 'charts' };
const CHART = 'ppt/charts/chart1.xml';
const WORKBOOK = 'ppt/embeddings/Microsoft_Excel_Worksheet.xlsx';

async function workbook(): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
  zip.file('xl/worksheets/sheet1.xml', '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="B1" t="inlineStr"><is><t>North</t></is></c><c r="C1" t="inlineStr"><is><t>South</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Q1</t></is></c><c r="B2"><v>12</v></c><c r="C2"><v>8</v></c></row></sheetData></worksheet>');
  return zip.generateAsync({ type: 'uint8array' });
}

async function deck(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await readFile(new URL('../../../../crates/pptx-parse/tests/fixtures/chart-deck.pptx', import.meta.url)));
  const chart = (await zip.file(CHART)!.async('string'))
    .replace('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">',
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    .replace('</c:chart>', '</c:chart><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>');
  zip.file(CHART, chart);
  zip.file('ppt/charts/_rels/chart1.xml.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet.xlsx"/></Relationships>');
  zip.file(WORKBOOK, await workbook());
  const types = (await zip.file('[Content_Types].xml')!.async('string')).replace('<Default Extension="xml" ContentType="application/xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/><Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>');
  zip.file('[Content_Types].xml', types);
  return zip.generateAsync({ type: 'uint8array' });
}

async function open() {
  const pair = createInProcessPair();
  const registration = registerPresentationCommandHandlers({ initWasm: async () => {
    await wasm.initWasm(await readFile(new URL('../wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
  } });
  let handle: wasm.PresentationHandle | undefined;
  const original = wasm.openPresentation;
  const opened = spyOn(wasm, 'openPresentation').mockImplementation((...args) => (handle = original(...args)));
  createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
    handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
  });
  const rpc = createSessionClient<PresentationCommandMethods, PresentationCommandEvents>(pair.client,
    { methods: PRESENTATION_COMMAND_METHODS });
  const dispose = async () => { try { await rpc.dispose(); } finally { opened.mockRestore(); registration.dispose(); pair.client.close(); } };
  try {
    const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    let state: PresentationCommandAck = await rpc.call.openCommandEditor(new Uint8Array(await deck()).buffer, {
      ...identity, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font).buffer }], collaboration: true, clientId: 8401,
    });
    let seq = 0;
    return {
      state: () => state,
      handle: () => handle!,
      async run(intent: unknown) {
        seq += 1;
        state = await rpc.call.command({ ...identity, seq, basis: { epoch: state.epoch, version: state.version },
          ...(intent as PresentationCommandIntent) } as PresentationCommandEnvelope);
        return state.outcomes[0];
      },
      dispose,
    };
  } catch (error) {
    await dispose();
    throw error;
  }
}

function frame(state: PresentationCommandAck) {
  const { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation } = state.frame!;
  return { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation };
}

const invoke = (method: string, args: unknown[]) => ({ kind: 'invoke', payload: { ...input, method, args } });
const applied = { status: 'applied', committed: true };
const refused = { status: 'refused', reason: 'invalid-payload' };

const table: ChartTable = {
  categories: ['Q1', 'Q2', 'Q3', 'Q4'],
  series: [
    { name: 'South', values: [8, 14, 21, 30], source: 1 },
    { name: 'West', values: [1.5, null, 3, 4] },
  ],
};

test('a selected chart reports its workbook and takes a new table as one change', async () => {
  const session = await open();
  try {
    const slide = session.handle().snapshot().slides[0]!;
    const chart = slide.shapes.find((shape) => shape.name === 'Revenue chart')!;
    expect(await session.run({ kind: 'selectObject', payload: { ...input, frame: frame(session.state()), shapeId: chart.id } }))
      .toMatchObject({ status: 'applied' });
    expect(session.state().editState.object).toMatchObject({ chart: { workbook: 'embedded', refusal: null } });
    expect(session.handle().chartData(slide.id, chart.id)).toMatchObject({ workbook: 'embedded', sourceSeries: 2,
      table: { categories: ['Q1', 'Q2', 'Q3'], series: [{ name: 'North', source: 0 }, { name: 'South', source: 1 }] } });
    expect(await session.run(invoke('setChartData', [slide.id, chart.id, table]))).toMatchObject(applied);
    expect(session.handle().chartData(slide.id, chart.id).table).toEqual(table);
    const saved = await JSZip.loadAsync(session.handle().save());
    expect(await saved.file(CHART)!.async('string')).toContain('<c:f>Sheet1!$C$2:$C$5</c:f>');
    const embedded = await JSZip.loadAsync(await saved.file(WORKBOOK)!.async('uint8array'));
    const sheet = await embedded.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(sheet).toContain('<c r="C1" t="inlineStr"><is><t>West</t></is></c>');
    expect(sheet).toContain('<c r="B5"><v>30</v></c>');
    expect(session.handle().undo()).toMatchObject({ applied: true });
    expect(session.handle().chartData(slide.id, chart.id).table.series[0]!.name).toBe('North');
    for (const intent of [
      invoke('setChartData', [slide.id, chart.id, { ...table, series: [{ name: 'Short', values: [1] }] }]),
      invoke('setChartData', [slide.id, chart.id, { ...table, series: [{ name: 'Lost', values: [1, 2, 3, 4], source: 9 }] }]),
      invoke('setChartData', [slide.id, chart.id, { ...table, series: [table.series[0], table.series[0]] }]),
      invoke('setChartData', [slide.id, chart.id, { categories: [], series: [] }]),
      invoke('setChartData', [slide.id, chart.id, { ...table, extra: true }]),
      invoke('setChartData', [slide.id, slide.shapes.find((shape) => shape.name === 'Broken chart')!.id, table]),
    ]) expect(await session.run(intent)).toMatchObject(refused);
  } finally { await session.dispose(); }
});

test('agents set chart data in a batch and read it with the slide', async () => {
  const session = await open();
  try {
    const slide = session.handle().snapshot().slides[0]!;
    const chart = slide.shapes.find((shape) => shape.name === 'Revenue chart')!;
    const outcome = session.handle().applyEdits({ expectVersion: session.handle().version(), steps: [
      { op: 'setChartData', target: { slideId: slide.id, shapeId: chart.id }, table },
    ] });
    expect(outcome).toMatchObject({ ok: true, applied: true });
    const read = session.handle().readContent({ slideIds: [slide.id] });
    expect(read.ok && read.charts?.[0]).toMatchObject({ shapeId: chart.id, workbook: 'embedded', table });
  } finally { await session.dispose(); }
});
