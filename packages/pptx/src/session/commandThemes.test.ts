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

const identity = { session: 'themes', incarnation: 'themes-worker' };
const input = { inputTime: 1, undoGroup: 'themes' };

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
    const bytes = await readFile(new URL('../../../../crates/pptx-render/tests/fixtures/prstgeom.pptx', import.meta.url));
    const font = await readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    let state: PresentationCommandAck = await rpc.call.openCommandEditor(new Uint8Array(bytes).buffer, {
      ...identity, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font).buffer }], collaboration: true, clientId: 8501,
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

const invoke = (method: string, args: unknown[]) => ({ kind: 'invoke', payload: { ...input, method, args } });
const applied = { status: 'applied', committed: true };
const refused = { status: 'refused', reason: 'invalid-payload' };

test('the deck theme takes a built-in theme, a whole theme, one colour and one font, and the edit state reports it', async () => {
  const session = await open();
  try {
    expect(session.state().editState.theme).toMatchObject({ name: 'Office Theme', colors: { accent1: '#4472C4' },
      fonts: { major: 'Calibri Light', minor: 'Calibri' } });
    const builtins = session.handle().builtinThemes();
    expect(builtins.map((theme) => theme.id)).toEqual(['classic', 'slate', 'ocean', 'forest', 'sunset', 'berry', 'paper', 'graphite']);
    expect(await session.run(invoke('applyBuiltinTheme', ['ocean']))).toMatchObject(applied);
    expect(session.state().editState.theme).toMatchObject({ name: 'Ocean', fonts: { major: 'Arial' } });
    const sunset = builtins.find((theme) => theme.id === 'sunset')!;
    const { id: _id, preview: _preview, ...definition } = sunset;
    expect(await session.run(invoke('applyTheme', [{ ...definition, name: 'Mine' }]))).toMatchObject(applied);
    expect(session.handle().theme()).toMatchObject({ name: 'Mine', colors: sunset.colors });
    expect(await session.run(invoke('setThemeColor', ['accent1', '#010203']))).toMatchObject(applied);
    expect(await session.run(invoke('setThemeFont', ['minor', 'Georgia']))).toMatchObject(applied);
    expect(session.state().editState.theme).toMatchObject({ colors: { accent1: '#010203' }, fonts: { minor: 'Georgia' } });
    const saved = session.handle().save();
    expect(session.handle().themeFromFile(saved)).toMatchObject({ name: 'Mine', fonts: { minor: 'Georgia' } });
    const zip = await JSZip.loadAsync(saved);
    expect(await zip.file('ppt/theme/theme1.xml')!.async('string')).toContain('<a:accent1><a:srgbClr val="010203"/></a:accent1>');
    for (const intent of [
      invoke('applyBuiltinTheme', ['nope']),
      invoke('applyTheme', [{ ...definition, colors: { accent1: '#000000' } }]),
      invoke('applyTheme', [{ ...definition, name: '' }]),
      invoke('setThemeColor', ['accent7', '#000000']),
      invoke('setThemeColor', ['accent1', 'blue']),
      invoke('setThemeFont', ['body', 'Georgia']),
      invoke('setThemeFont', ['major', ' ']),
    ]) expect(await session.run(intent)).toMatchObject(refused);
  } finally { await session.dispose(); }
});

test('agents apply themes, colours and fonts in batches', async () => {
  const session = await open();
  try {
    const handle = session.handle();
    expect(handle.applyEdits({ expectVersion: handle.version(), steps: [{ op: 'applyTheme', builtin: 'forest' }] }))
      .toMatchObject({ ok: true, applied: true });
    expect(handle.applyEdits({ expectVersion: handle.version(), steps: [{ op: 'setThemeColor', slot: 'accent2', color: '#FF0000' }] }))
      .toMatchObject({ ok: true, applied: true });
    expect(handle.applyEdits({ expectVersion: handle.version(), steps: [{ op: 'setThemeFont', slot: 'major', typeface: 'Cambria' }] }))
      .toMatchObject({ ok: true, applied: true });
    expect(handle.theme()).toMatchObject({ name: 'Forest', colors: { accent2: '#FF0000' }, fonts: { major: 'Cambria' } });
    expect(handle.applyEdits({ expectVersion: handle.version(), steps: [{ op: 'applyTheme', builtin: 'nope' }] }))
      .toMatchObject({ ok: false, failure: { code: 'invalid-step' } });
  } finally { await session.dispose(); }
});
