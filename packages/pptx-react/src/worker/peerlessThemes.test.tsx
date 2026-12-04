import { expect, test } from 'bun:test';
import { act } from '@testing-library/react';
import { readFile } from 'node:fs/promises';
import { BUILTIN_THEME_IDS } from '../commands/themeGates';
import { open } from './peerlessTestHarness';

test('the host reads the theme and the built-in themes, and applies themes, colours and fonts', async () => {
  const file = new Uint8Array(await readFile(new URL('../../../../crates/pptx-render/tests/fixtures/prstgeom.pptx', import.meta.url)));
  const value = await open({ file });
  expect(await value.api.theme()).toMatchObject({ partPath: 'ppt/theme/theme1.xml', name: 'Office Theme',
    fonts: { major: 'Calibri Light', minor: 'Calibri' } });
  const builtins = await value.api.builtinThemes();
  expect(builtins.map((theme) => theme.id)).toEqual([...BUILTIN_THEME_IDS]);
  await act(async () => { await value.api.applyTheme({ builtin: 'paper' }); });
  expect((await value.api.theme()).name).toBe('Paper');
  expect(value.api.commands.getState('theme', undefined).value).toMatchObject({ name: 'Paper' });
  await act(async () => { await value.api.setThemeColor('accent1', '#123456'); });
  await act(async () => { await value.api.setThemeFont('major', 'Cambria'); });
  expect(await value.api.theme()).toMatchObject({ colors: { accent1: '#123456' }, fonts: { major: 'Cambria' } });
  const saved = await value.api.save();
  const { id: _id, preview: _preview, ...slate } = builtins.find((theme) => theme.id === 'slate')!;
  await act(async () => { await value.api.applyTheme(slate); });
  expect(await value.api.themeFromFile(saved)).toMatchObject({ name: 'Paper', colors: { accent1: '#123456' } });
  expect((await value.api.theme()).name).toBe('Slate');
  await expect(value.api.themeFromFile(new Uint8Array([1, 2, 3]))).rejects.toMatchObject({ code: 'invalid-arguments' });
  await expect(value.api.setThemeColor('accent9' as never, '#000000')).rejects.toMatchObject({ code: 'invalid-arguments' });
  await act(async () => { expect(await value.api.commands.execute('theme', { builtin: 'graphite' })).toMatchObject({ ok: true }); });
  expect((await value.api.theme()).name).toBe('Graphite');
});
