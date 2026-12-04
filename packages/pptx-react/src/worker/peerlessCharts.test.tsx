import { expect, test } from 'bun:test';
import { act } from '@testing-library/react';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import type { ChartTable } from '@betteroffice/pptx';
import { open } from './peerlessTestHarness';

async function chartDeck(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await readFile(new URL('../../../../crates/pptx-parse/tests/fixtures/chart-deck.pptx', import.meta.url)));
  const book = new JSZip();
  book.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>');
  book.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>');
  book.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
  book.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>');
  const path = 'ppt/charts/chart1.xml';
  zip.file(path, (await zip.file(path)!.async('string'))
    .replace('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">',
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    .replace('</c:chart>', '</c:chart><c:externalData r:id="rId1"/>'));
  zip.file('ppt/charts/_rels/chart1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet.xlsx"/></Relationships>');
  zip.file('ppt/embeddings/Microsoft_Excel_Worksheet.xlsx', await book.generateAsync({ type: 'uint8array' }));
  return zip.generateAsync({ type: 'uint8array' });
}

const table: ChartTable = {
  categories: ['Q1', 'Q2'],
  series: [{ name: 'South', values: [8, 14], source: 1 }, { name: 'West', values: [1, null] }],
};

test('the host reads a chart table, sets a new one, and the command reports the selected chart', async () => {
  const value = await open({ file: await chartDeck() });
  const access = await value.api.handleAsync();
  const slide = (await access.snapshot()).slides[0]!;
  const chart = slide.shapes.find((shape) => shape.name === 'Revenue chart')!;
  const text = slide.shapes.find((shape) => shape.name === 'Broken chart')!;
  expect(await value.api.chartData(slide.id, chart.id)).toMatchObject({ workbook: 'embedded', sourceSeries: 2,
    table: { categories: ['Q1', 'Q2', 'Q3'] } });
  await act(async () => { await value.api.setChartData(slide.id, chart.id, table); });
  expect((await value.api.chartData(slide.id, chart.id)).table).toEqual(table);
  await expect(value.api.setChartData(slide.id, chart.id, { ...table, categories: ['Q1'] })).rejects
    .toMatchObject({ code: 'invalid-arguments' });
  await expect(value.api.chartData(slide.id, text.id)).rejects.toMatchObject({ code: 'invalid-arguments' });
  await act(async () => { await value.api.selectShapes(slide.id, [chart.id]); });
  expect(value.api.commands.getState('chartData', undefined)).toMatchObject({ enabled: true,
    value: { workbook: 'embedded', refusal: null } });
  const next = { ...table, series: [{ ...table.series[0]!, values: [9, 15] }] };
  await act(async () => { expect(await value.api.commands.execute('chartData', { table: next })).toMatchObject({ ok: true }); });
  expect((await value.api.chartData(slide.id, chart.id)).table).toEqual(next);
});
