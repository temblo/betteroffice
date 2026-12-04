import { beforeAll, describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import JSZip from 'jszip';
import initWasm, * as wasmPptx from '../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import initPreflight, { font_preflight as wasmFontPreflight } from '../../packages/pptx/src/wasm/generated/preflight/pptx_preflight.js';
import { FORMATS, parseSurface } from '../../scripts/check-engine-surface';
import {
  coverageProblems,
  defineRow,
  oneEngineExports,
  oneEngineProblems,
  printParityCounts,
  rowName,
  runKnownDifference,
  runRow,
  surfaceMethods,
  ZipReturn,
  type EngineHandle,
  type Exclusion,
  type KnownDifference,
  type MaskedPath,
  type OneEngineOnly,
  type Row,
} from './harness';

type PptxEngine = typeof wasmPptx & { font_preflight: typeof wasmFontPreflight };
type Doc = wasmPptx.PptxDocument;
type Renderer = wasmPptx.PptxRenderer;

interface Pptx {
  engine: PptxEngine;
  doc: Doc;
  renderer: Renderer;
}

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const PML = 'application/vnd.openxmlformats-officedocument.presentationml';
const NS = `xmlns:a="${A}" xmlns:r="${REL}" xmlns:p="${P}"`;
const MAIN_PART = 'ppt/presentation.xml';
const PNG_BASE64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const PNG = Uint8Array.from(Buffer.from(PNG_BASE64, 'base64'));
const MP4_BASE64 = Buffer.from([0, 0, 0, 0x18, ...Buffer.from('ftypmp42'), 0, 0, 0, 0, ...Buffer.from('mp42isom')]).toString('base64');
const THEME_DEFINITION = {
  name: 'Parity',
  colors: { dk1: '#111111', lt1: '#FFFFFF', dk2: '#222222', lt2: '#EEEEEE', accent1: '#123456', accent2: '#654321',
    accent3: '#0A0B0C', accent4: '#C0B0A0', accent5: '#336699', accent6: '#993366', hlink: '#0000FF', folHlink: '#800080' },
  fonts: { major: 'Georgia', minor: 'Arial' },
};
const DATE = '2025-01-01T00:00:00Z';
const CLIENT = 4321;
const RECT = { x: 914400, y: 1828800, width: 2743200, height: 914400 };

const rels = (entries: [string, string, string][]) =>
  `<Relationships xmlns="${PKG_REL}">${entries.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const tree = (shapes: string) => `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree>`;
const run = (text: string) => `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>`;
const paragraphs = (...texts: string[]) => texts.map((text) => `<a:p>${run(text)}</a:p>`).join('');
const xfrm = (x: number, y: number, cx: number, cy: number) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
const placeholder = (id: number, name: string, ph: string, body: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp>`;
const textShape = (id: number, name: string, y: number, body: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(457200, y, 6000000, 900000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp>`;
const cell = (text: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paragraphs(text)}</a:txBody><a:tcPr/></a:tc>`;

const TABLE = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="457200" y="3200400"/><a:ext cx="4000000" cy="800000"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid><a:gridCol w="2000000"/><a:gridCol w="2000000"/></a:tblGrid>` +
  `<a:tr h="400000">${cell('A')}${cell('B')}</a:tr><a:tr h="400000">${cell('C')}${cell('D')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
const PICTURE = '<p:pic><p:nvPicPr><p:cNvPr id="5" name="Picture" descr="Parity pixel"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  `<p:spPr>${xfrm(6400800, 3200400, 914400, 914400)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;

const SLIDE1 = `<p:sld ${NS}><p:cSld>${tree(
  placeholder(2, 'Title', '<p:ph type="title"/>', paragraphs('Parity title')) +
  textShape(3, 'Body', 1371600, paragraphs('First parity paragraph', 'Second line of text')) +
  TABLE + PICTURE,
)}</p:cSld></p:sld>`;
const SLIDE2 = `<p:sld ${NS}><p:cSld name="Closing">${tree(textShape(2, 'Closing', 1371600, paragraphs('Closing parity slide')))}</p:cSld></p:sld>`;
const NOTES = `<p:notes ${NS}><p:cSld>${tree(placeholder(2, 'Notes', '<p:ph type="body" idx="1"/>', paragraphs('Speaker notes for parity')))}</p:cSld></p:notes>`;
const LAYOUT = `<p:sldLayout ${NS} type="obj"><p:cSld name="Content">${tree(
  placeholder(2, 'Title', '<p:ph type="title"/>', paragraphs('Layout title')) +
  placeholder(3, 'Body', '<p:ph type="body" idx="1"/>', paragraphs('Layout body')),
)}</p:cSld></p:sldLayout>`;
const MASTER = `<p:sldMaster ${NS}><p:cSld>${tree(
  placeholder(2, 'Title', '<p:ph type="title"/>', '<a:p/>') + placeholder(3, 'Body', '<p:ph type="body" idx="1"/>', '<a:p/>'),
)}</p:cSld><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` +
  '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="3200"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr/></p:otherStyle></p:txStyles></p:sldMaster>';
const THEME = `<a:theme xmlns:a="${A}" name="Parity"><a:themeElements><a:clrScheme name="Parity">` +
  ['dk1:000000', 'lt1:FFFFFF', 'dk2:222222', 'lt2:EEEEEE', 'accent1:4472C4', 'accent2:ED7D31', 'accent3:A5A5A5', 'accent4:FFC000', 'accent5:5B9BD5', 'accent6:70AD47', 'hlink:0563C1', 'folHlink:954F72']
    .map((entry) => entry.split(':')).map(([name, rgb]) => `<a:${name}><a:srgbClr val="${rgb}"/></a:${name}>`).join('') +
  '</a:clrScheme><a:fontScheme name="Parity"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme></a:themeElements></a:theme>';

async function buildFixture(): Promise<Uint8Array> {
  const zip = new JSZip();
  const date = new Date('2024-01-01T00:00:00Z');
  const override = (part: string, type: string) => `<Override PartName="/${part}" ContentType="${PML}.${type}"/>`;
  const parts: Record<string, string | Uint8Array> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
      override(MAIN_PART, 'presentation.main+xml') + override('ppt/slides/slide1.xml', 'slide+xml') + override('ppt/slides/slide2.xml', 'slide+xml') +
      override('ppt/notesSlides/notesSlide1.xml', 'notesSlide+xml') + override('ppt/comments/comment1.xml', 'comments+xml') + override('ppt/commentAuthors.xml', 'commentAuthors+xml') +
      override('ppt/slideLayouts/slideLayout1.xml', 'slideLayout+xml') + override('ppt/slideMasters/slideMaster1.xml', 'slideMaster+xml') +
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>',
    '_rels/.rels': rels([['rId1', 'officeDocument', MAIN_PART]]),
    [MAIN_PART]: `<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
    'ppt/_rels/presentation.xml.rels': rels([
      ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'], ['rId2', 'slide', 'slides/slide1.xml'], ['rId3', 'slide', 'slides/slide2.xml'],
      ['rId4', 'commentAuthors', 'commentAuthors.xml'], ['rId5', 'theme', 'theme/theme1.xml'],
    ]),
    'ppt/slides/slide1.xml': SLIDE1,
    'ppt/slides/_rels/slide1.xml.rels': rels([
      ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'notesSlide', '../notesSlides/notesSlide1.xml'],
      ['rId3', 'comments', '../comments/comment1.xml'], ['rIdImg', 'image', '../media/image1.png'],
    ]),
    'ppt/slides/slide2.xml': SLIDE2,
    'ppt/slides/_rels/slide2.xml.rels': rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']]),
    'ppt/notesSlides/notesSlide1.xml': NOTES,
    'ppt/notesSlides/_rels/notesSlide1.xml.rels': rels([['rId1', 'slide', '../slides/slide1.xml']]),
    'ppt/comments/comment1.xml': `<p:cmLst ${NS}><p:cm authorId="0" dt="2024-01-01T00:00:00.000" idx="1"><p:pos x="10" y="10"/><p:text>Seeded comment</p:text></p:cm></p:cmLst>`,
    'ppt/commentAuthors.xml': `<p:cmAuthorLst ${NS}><p:cmAuthor id="0" name="Parity" initials="P" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>`,
    'ppt/slideLayouts/slideLayout1.xml': LAYOUT,
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
    'ppt/slideMasters/slideMaster1.xml': MASTER,
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'theme', '../theme/theme1.xml']]),
    'ppt/theme/theme1.xml': THEME,
    'ppt/media/image1.png': PNG,
  };
  for (const [name, content] of Object.entries(parts)) zip.file(name, content, { date });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const fontBytes = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
const wasmEngine: PptxEngine = { ...wasmPptx, font_preflight: wasmFontPreflight };
const nativeEngine = createRequire(import.meta.url)('../pptx-native/index.js') as PptxEngine;
let fixture: Uint8Array;

beforeAll(async () => {
  await initWasm({ module_or_path: readFileSync(new URL('../../packages/pptx/src/wasm/generated/pptx_wasm_bg.wasm', import.meta.url)) });
  await initPreflight({ module_or_path: readFileSync(new URL('../../packages/pptx/src/wasm/generated/preflight/pptx_preflight_bg.wasm', import.meta.url)) });
  fixture = await buildFixture();
});

const bytes = () => fixture.slice();

// documentVersion() is "{nonce:016x}-{epoch}"; the nonce is minted per open.
function versionNonce(doc: Doc): string {
  const version = doc.documentVersion();
  if (!/^[0-9a-f]{16}-\d+$/.test(version)) throw new Error(`documentVersion ${JSON.stringify(version)} is not {nonce:016x}-{epoch}`);
  return version.slice(0, version.lastIndexOf('-'));
}

function engineFor(engine: PptxEngine) {
  return async (): Promise<EngineHandle<Pptx>> => {
    const doc = engine.PptxDocument.openCollaborative(bytes(), CLIENT);
    const renderer = new engine.PptxRenderer();
    const free = () => {
      renderer.free();
      doc.free();
    };
    try {
      renderer.registerFont('Arial', false, false, fontBytes);
      renderer.registerFallbackFont('Arial', false, false, fontBytes);
    } catch (error) {
      free();
      throw error;
    }
    return {
      target: { engine, doc, renderer },
      generated: () => [versionNonce(doc)],
      save: async () => doc.saveBytes(),
      free,
    };
  };
}

const makeWasm = engineFor(wasmEngine);
const makeNative = engineFor(nativeEngine);

function scoped<R>(doc: Doc, read: (doc: Doc) => R): R {
  try {
    return read(doc);
  } finally {
    doc.free();
  }
}

interface Snapshot {
  slides: { id: string; layoutPartPath: string | null; shapes: { id: string; name: string; mediaPartPath: string | null; textStories: { id: string }[] }[] }[];
  comments?: { id: string }[];
  sections?: { id: string }[];
}

const json = (value: unknown) => JSON.stringify(value);
const snapshot = (doc: Doc) => JSON.parse(doc.snapshotJson()) as Snapshot;
const slideId = (doc: Doc, index: number) => snapshot(doc).slides[index]!.id;
const layoutPart = (doc: Doc) => snapshot(doc).slides[0]!.layoutPartPath;

function shape(doc: Doc, name: string) {
  for (const slide of snapshot(doc).slides) {
    const found = slide.shapes.find((candidate) => candidate.name === name);
    if (found) return { slideId: slide.id, shapeId: found.id, storyId: found.textStories[0]?.id ?? '', mediaPartPath: found.mediaPartPath };
  }
  throw new Error(`no shape named ${name}`);
}

const ids = (doc: Doc, name: string) => {
  const { slideId: slide, shapeId } = shape(doc, name);
  return { slideId: slide, shapeId };
};
const story = (doc: Doc) => shape(doc, 'Body').storyId;
const seededComment = (doc: Doc) => snapshot(doc).comments![0]!.id;
const insertText = (doc: Doc, text = 'Inserted ') => doc.insertTextJson(json({ storyId: story(doc), index: 0, text, style: {} }));
const addComment = (doc: Doc) => (JSON.parse(doc.addCommentJson(json({
  slideId: slideId(doc, 0), author: 'Parity', initials: 'P', text: 'Added comment', created: DATE, xEmu: 31750, yEmu: 63500,
}))) as { commentId: string }).commentId;
const removeSeededComment = (doc: Doc) => doc.removeCommentJson(json({ commentId: seededComment(doc) }));
const modernComment = (doc: Doc) => {
  removeSeededComment(doc);
  doc.setCommentFlavorJson(json({ flavor: 'modern' }));
  return addComment(doc);
};
const FLAVOUR_FIXED = { name: 'string', reason: 'invalid comment: the comment flavour is fixed once a deck has comments' };
const table = (doc: Doc, extra: Record<string, unknown>) => json({ ...ids(doc, 'Table'), ...extra });
const editRequest = (doc: Doc) => {
  const body = shape(doc, 'Body');
  const closing = shape(doc, 'Closing');
  const step = (target: typeof body, text: string) => ({
    op: 'insertText',
    target: { kind: 'range', slideId: target.slideId, shapeId: target.shapeId, storyId: target.storyId, start: 0, end: 0 },
    at: 'start',
    text,
  });
  return json({ expectVersion: doc.documentVersion(), steps: [step(body, 'Draft: '), step(closing, 'Final: ')] });
};
const layout = ({ doc, renderer }: Pptx) => renderer.layoutSlideJson(doc, 0);
const PEER_FONTS = json([{ family: 'Arial', bold: false, italic: false, fallback: false, fingerprint: createHash('sha256').update(fontBytes).digest('hex') }]);
const sessionState = (doc: Doc) => ({
  documentVersion: doc.documentVersion(),
  clientId: doc.clientId,
  canUndo: doc.canUndo(),
  undoCaptureMode: doc.undoCaptureMode(),
  snapshot: JSON.parse(doc.snapshotJson()) as unknown,
});
const replayBaseline = (engine: PptxEngine) => engine.PptxDocument.openReplayBaseline(bytes(), CLIENT, undefined);
const pinnedIdentity = (engine: PptxEngine) => scoped(replayBaseline(engine), (worker) =>
  json({ ...JSON.parse(worker.peerHydrationJson(PEER_FONTS)) as Record<string, unknown>, versionNonce: '1' }));
const openPeer = (engine: PptxEngine) => engine.PptxDocument.openPeerDeckJson(bytes(), pinnedIdentity(engine), undefined);
const adoptedPeer = (engine: PptxEngine) => {
  const doc = openPeer(engine);
  try {
    doc.registerPeerFontsJson(PEER_FONTS);
    doc.adoptPeerIdentity();
    return doc;
  } catch (error) {
    doc.free();
    throw error;
  }
};
const U64_MAX = 18446744073709551615n;
const openingVersion = (path: string): MaskedPath => ({
  path,
  shape: (value) => {
    if (typeof value !== 'string' || !/^[0-9a-f]{16}-0$/.test(value)) throw new Error(`${JSON.stringify(value)} is not {nonce:016x}-0`);
    return value.slice(value.lastIndexOf('-'));
  },
});
const decimalU64 = (path: string): MaskedPath => ({
  path,
  shape: (value) => {
    if (typeof value !== 'string' || !/^(0|[1-9][0-9]*)$/.test(value) || BigInt(value) > U64_MAX) throw new Error(`${JSON.stringify(value)} is not a decimal u64`);
    return 'u64';
  },
});

const rows: Row<Pptx>[] = [
  { method: 'PptxDocument.openCollaborative', call: ({ engine }) => scoped(engine.PptxDocument.openCollaborative(bytes(), CLIENT), (d) => [d.snapshotJson(), d.clientId]) },
  {
    method: 'PptxDocument.openCollaborative',
    name: 'PptxDocument.openCollaborative (client 0)',
    throws: { name: 'string', reason: 'a client id must be positive' },
    call: ({ engine }) => engine.PptxDocument.openCollaborative(bytes(), 0),
  },
  defineRow({
    method: 'PptxDocument.openCollaborativeFromUpdate',
    setup: ({ doc }: Pptx) => {
      insertText(doc);
      return doc.encodeStateAsUpdate();
    },
    call: ({ engine }, update) => scoped(engine.PptxDocument.openCollaborativeFromUpdate(update, CLIENT + 1, bytes()), (d) => [d.snapshotJson(), new ZipReturn(d.saveBytes())]),
  }),
  {
    method: 'PptxDocument.openReplayBaseline',
    masked: [openingVersion('documentVersion')],
    call: ({ engine }) => scoped(replayBaseline(engine), sessionState),
  },
  {
    method: 'PptxDocument.peerHydrationJson',
    masked: [decimalU64('hydration.versionNonce'), openingVersion('after.documentVersion')],
    call: ({ engine }) => scoped(replayBaseline(engine), (worker) => ({ hydration: JSON.parse(worker.peerHydrationJson(PEER_FONTS)) as unknown, after: sessionState(worker) })),
  },
  {
    method: 'PptxDocument.openPeerDeckJson',
    masked: [openingVersion('documentVersion')],
    call: ({ engine }) => scoped(openPeer(engine), sessionState),
  },
  {
    method: 'PptxDocument.registerPeerFontsJson',
    masked: [openingVersion('after.documentVersion')],
    call: ({ engine }) => scoped(openPeer(engine), (doc) => ({ returned: doc.registerPeerFontsJson(PEER_FONTS), after: sessionState(doc) })),
  },
  {
    method: 'PptxDocument.adoptPeerIdentity',
    call: ({ engine }) => scoped(openPeer(engine), (doc) => {
      doc.registerPeerFontsJson(PEER_FONTS);
      return { returned: doc.adoptPeerIdentity(), after: sessionState(doc) };
    }),
  },
  {
    method: 'PptxDocument.replayJson',
    call: ({ engine }) => scoped(adoptedPeer(engine), (doc) => {
      const envelope = { sequence: 1, baseVersion: doc.documentVersion(), op: { method: 'insertText', args: [story(doc), 0, 'Replayed '] } };
      return { reply: JSON.parse(doc.replayJson(json(envelope))) as unknown, after: sessionState(doc) };
    }),
  },
  { method: 'PptxDocument.saveBytes', call: ({ doc }) => new ZipReturn(doc.saveBytes()) },
  { method: 'PptxRenderer.saveBytes', call: ({ doc, renderer }) => new ZipReturn(renderer.saveBytes(doc)) },
  { method: 'PptxDocument.version', call: ({ engine }) => engine.PptxDocument.version() },
  { method: 'PptxDocument.clientId', call: ({ doc }) => doc.clientId },
  { method: 'parsePptxJson', call: ({ engine }) => engine.parsePptxJson(bytes()) },
  { method: 'parsePptxJsonWithoutMedia', call: ({ engine }) => engine.parsePptxJsonWithoutMedia(bytes()) },
  { method: 'exportPptxStructuredJson', call: ({ engine }) => engine.exportPptxStructuredJson(bytes(), json({ includeNotes: true, includeComments: true })) },
  { method: 'exportPptxMarkdownJson', call: ({ engine }) => engine.exportPptxMarkdownJson(bytes(), json({ includeNotes: true, includeComments: true })) },
  {
    method: 'renderPptxMarkdownJson',
    call: ({ engine }) => engine.renderPptxMarkdownJson(json((JSON.parse(wasmEngine.exportPptxStructuredJson(bytes(), '{}')) as { content: unknown }).content), '{}'),
  },
  { method: 'font_preflight', call: ({ engine }) => engine.font_preflight(bytes(), 0) },
  { method: 'rendererVersion', call: ({ engine }) => engine.rendererVersion() },
  { method: 'PptxDocument.snapshotJson', call: ({ doc }) => doc.snapshotJson() },
  { method: 'PptxDocument.readContentJson', call: ({ doc }) => [doc.readContentJson('{}'), doc.readContentJson(json({ slideIds: [slideId(doc, 1)] }))] },
  { method: 'PptxDocument.findTextJson', call: ({ doc }) => doc.findTextJson(json({ text: 'parity', limit: 10 })) },
  { method: 'PptxDocument.searchTextJson', call: ({ doc }) => [false, true].map((caseSensitive) => doc.searchTextJson(json({ query: 'Parity', caseSensitive, limit: 10 }))) },
  {
    method: 'PptxDocument.findAllTextJson',
    call: ({ doc }) => [{ text: 'parity' }, { text: 'Parity', matchCase: true, wholeWord: true, includeNotes: false }]
      .map((query) => doc.findAllTextJson(json({ query, limit: 10 }))),
  },
  {
    method: 'PptxDocument.replaceAllTextJson',
    mutates: true,
    call: ({ doc }) => [doc.replaceAllTextJson(json({ query: { text: 'parity' }, replacement: 'Same' })),
      doc.findAllTextJson(json({ query: { text: 'same' } }))],
  },
  { method: 'PptxDocument.storyJson', call: ({ doc }) => doc.storyJson(json({ storyId: story(doc) })) },
  {
    method: 'PptxDocument.storyFormattingJson',
    call: ({ doc }) => {
      const { slideId: slide, shapeId, storyId } = shape(doc, 'Body');
      return doc.storyFormattingJson(json({ slideId: slide, shapeId, storyId }));
    },
  },
  { method: 'PptxDocument.commentsJson', call: ({ doc }) => doc.commentsJson() },
  { method: 'PptxDocument.mediaBytes', call: ({ doc }) => doc.mediaBytes(shape(doc, 'Picture').mediaPartPath!) },
  { method: 'PptxDocument.metafileSvg', voidReason: 'a PNG is not a metafile, so there is no SVG', call: ({ doc }) => doc.metafileSvg(shape(doc, 'Picture').mediaPartPath!) },
  { method: 'PptxDocument.insertTextJson', mutates: true, call: ({ doc }) => insertText(doc) },
  { method: 'PptxDocument.deleteTextJson', mutates: true, call: ({ doc }) => doc.deleteTextJson(json({ storyId: story(doc), start: 0, end: 6 })) },
  {
    method: 'PptxDocument.formatTextJson',
    mutates: true,
    call: ({ doc }) => doc.formatTextJson(json({ storyId: story(doc), start: 0, end: 5, patch: { bold: true, color: '#C00000', fontSizePt: 24 } })),
  },
  { method: 'PptxDocument.setParagraphAlignmentJson', mutates: true, call: ({ doc }) => doc.setParagraphAlignmentJson(json({ storyId: story(doc), start: 0, end: 5, alignment: 'ctr' })) },
  {
    method: 'PptxDocument.setParagraphPropertiesJson',
    mutates: true,
    call: ({ doc }) => doc.setParagraphPropertiesJson(json({ storyId: story(doc), start: 0, end: 5,
      properties: { bullet: { char: '•', font: 'Arial' }, lineSpacing: { multiple: 1.5 }, spaceAfterPt: 6 } })),
  },
  {
    method: 'PptxDocument.setTextLinkJson',
    mutates: true,
    call: ({ doc }) => doc.setTextLinkJson(json({ storyId: story(doc), start: 0, end: 5, link: { kind: 'url', href: 'https://example.com/' } })),
  },
  { method: 'PptxDocument.insertParagraphBreakJson', mutates: true, call: ({ doc }) => doc.insertParagraphBreakJson(json({ storyId: story(doc), index: 5 })) },
  {
    method: 'PptxDocument.setStoryParagraphsJson',
    mutates: true,
    call: ({ doc }) => doc.setStoryParagraphsJson(json({
      storyId: story(doc),
      paragraphs: [{ alignment: 'l', runs: [{ text: 'Replaced', style: { bold: true } }] }, { alignment: 'r', runs: [{ text: 'Second', style: { italic: true } }] }],
    })),
  },
  { method: 'PptxDocument.validateEditsJson', call: ({ doc }) => doc.validateEditsJson(editRequest(doc)) },
  { method: 'PptxDocument.applyEditsJson', mutates: true, call: ({ doc }) => doc.applyEditsJson(editRequest(doc)) },
  {
    method: 'PptxDocument.applyEditsJson',
    name: 'PptxDocument.applyEditsJson slide and shape steps',
    mutates: true,
    call: ({ doc }) => doc.applyEditsJson(json({ expectVersion: doc.documentVersion(), steps: [
      { op: 'insertSlide', index: 0 },
      { op: 'duplicateSlide', target: { slideId: slideId(doc, 1) } },
      { op: 'addTextBox', target: { slideId: slideId(doc, 0) }, rect: RECT, text: 'One\nTwo', style: { bold: true } },
      { op: 'addShape', target: { slideId: slideId(doc, 0) }, geometry: 'ellipse', rect: RECT, fill: '#4472C4', text: 'Hi' },
      { op: 'addPicture', target: { slideId: slideId(doc, 0) }, rect: RECT, picture: { contentType: 'image/png', mediaBase64: PNG_BASE64 } },
    ] })),
  },
  { method: 'PptxDocument.insertTableRowJson', mutates: true, call: ({ doc }) => doc.insertTableRowJson(table(doc, { index: 0, position: 'after', cells: ['E', 'F'] })) },
  { method: 'PptxDocument.deleteTableRowJson', mutates: true, call: ({ doc }) => doc.deleteTableRowJson(table(doc, { index: 1 })) },
  {
    method: 'PptxDocument.insertTableColumnJson',
    mutates: true,
    call: ({ doc }) => doc.insertTableColumnJson(table(doc, { index: 0, position: 'after', cells: ['X', 'Y'], width: 'split' })),
  },
  { method: 'PptxDocument.deleteTableColumnJson', mutates: true, call: ({ doc }) => doc.deleteTableColumnJson(table(doc, { index: 1 })) },
  {
    method: 'PptxDocument.addTableJson',
    mutates: true,
    call: ({ doc }) => doc.addTableJson(json({ slideId: slideId(doc, 1), draft: { name: 'Added table', rows: 2, columns: 3, cells: [['A', 'B']] } })),
  },
  {
    method: 'PptxDocument.setTableCellFillJson',
    mutates: true,
    call: ({ doc }) => doc.setTableCellFillJson(table(doc, { range: { firstRow: 0, firstColumn: 0, lastRow: 1, lastColumn: 1 }, color: '#ABCDEF' })),
  },
  {
    method: 'PptxDocument.setTableCellBordersJson',
    mutates: true,
    call: ({ doc }) => doc.setTableCellBordersJson(table(doc, { range: { firstRow: 0, firstColumn: 0, lastRow: 1, lastColumn: 1 },
      border: { edges: 'outside', color: '#112233', widthPt: 2 } })),
  },
  {
    method: 'PptxDocument.mergeTableCellsJson',
    mutates: true,
    call: ({ doc }) => doc.mergeTableCellsJson(table(doc, { range: { firstRow: 0, firstColumn: 0, lastRow: 0, lastColumn: 1 } })),
  },
  defineRow({
    method: 'PptxDocument.splitTableCellJson',
    mutates: true,
    setup: ({ doc }: Pptx) => doc.mergeTableCellsJson(table(doc, { range: { firstRow: 0, firstColumn: 0, lastRow: 1, lastColumn: 0 } })),
    call: ({ doc }) => doc.splitTableCellJson(table(doc, { row: 1, column: 0 })),
  }),
  { method: 'PptxDocument.distributeTableJson', mutates: true, call: ({ doc }) => doc.distributeTableJson(table(doc, { axis: 'columns' })) },
  {
    method: 'PptxDocument.setTableStyleOptionsJson',
    mutates: true,
    call: ({ doc }) => doc.setTableStyleOptionsJson(table(doc, { options: { firstRow: true, bandRow: true } })),
  },
  {
    method: 'PptxDocument.checkTableEditJson',
    voidReason: 'a valid edit passes by not throwing',
    call: ({ doc }) => doc.checkTableEditJson(table(doc, { edit: 'deleteRow', index: 0 })),
  },
  { method: 'PptxDocument.insertSlideJson', mutates: true, call: ({ doc }) => doc.insertSlideJson(json({ index: 1, layoutPartPath: layoutPart(doc) })) },
  { method: 'PptxDocument.duplicateSlideJson', mutates: true, call: ({ doc }) => doc.duplicateSlideJson(json({ slideId: slideId(doc, 0), toIndex: 2 })) },
  { method: 'PptxDocument.deleteSlideJson', mutates: true, call: ({ doc }) => doc.deleteSlideJson(json({ slideId: slideId(doc, 1) })) },
  { method: 'PptxDocument.moveSlideJson', mutates: true, call: ({ doc }) => doc.moveSlideJson(json({ slideId: slideId(doc, 1), toIndex: 0 })) },
  {
    method: 'PptxDocument.setSlideLayoutJson',
    mutates: true,
    call: ({ doc }) => doc.setSlideLayoutJson(json({ slideId: slideId(doc, 1), layoutPartPath: layoutPart(doc), mapping: [] })),
  },
  {
    method: 'PptxDocument.slideLayoutMappingJson',
    call: ({ doc }) => doc.slideLayoutMappingJson(json({ slideId: slideId(doc, 1), layoutPartPath: layoutPart(doc) })),
  },
  { method: 'PptxDocument.setSlideHiddenJson', mutates: true, call: ({ doc }) => doc.setSlideHiddenJson(json({ slideId: slideId(doc, 1), hidden: true })) },
  {
    method: 'PptxDocument.setSlideBackgroundJson',
    mutates: true,
    call: ({ doc }) => doc.setSlideBackgroundJson(json({ slideId: slideId(doc, 0), background: { kind: 'fill', fill: { type: 'solid', color: { rgb: '336699' } } } })),
  },
  {
    method: 'PptxDocument.setSlideBackgroundJson',
    name: 'PptxDocument.setSlideBackgroundJson (picture)',
    mutates: true,
    call: ({ doc }) => doc.setSlideBackgroundJson(json({ slideId: slideId(doc, 1), background: { kind: 'picture', picture: { contentType: 'image/png', mediaBase64: PNG_BASE64 } } })),
  },
  { method: 'PptxDocument.addSectionJson', mutates: true, call: ({ doc }) => doc.addSectionJson(json({ beforeSlideId: slideId(doc, 1), name: 'Second' })) },
  {
    method: 'PptxDocument.addSectionJson',
    name: 'PptxDocument.addSectionJson (first section name)',
    mutates: true,
    call: ({ doc }) => doc.addSectionJson(json({ beforeSlideId: slideId(doc, 1), name: 'Second', firstName: 'Primera' })),
  },
  defineRow({
    method: 'PptxDocument.moveSlideJson',
    name: 'PptxDocument.moveSlideJson (into a section)',
    mutates: true,
    setup: ({ doc }: Pptx) => doc.addSectionJson(json({ beforeSlideId: slideId(doc, 1), name: 'Second' })),
    call: ({ doc }) => doc.moveSlideJson(json({ slideId: slideId(doc, 0), toIndex: 0, sectionId: snapshot(doc).sections![1]!.id })),
  }),
  defineRow({
    method: 'PptxDocument.renameSectionJson',
    mutates: true,
    setup: ({ doc }: Pptx) => doc.addSectionJson(json({ beforeSlideId: slideId(doc, 1), name: 'Second' })),
    call: ({ doc }) => doc.renameSectionJson(json({ sectionId: snapshot(doc).sections![1]!.id, name: 'Renamed' })),
  }),
  defineRow({
    method: 'PptxDocument.moveSectionJson',
    mutates: true,
    setup: ({ doc }: Pptx) => doc.addSectionJson(json({ beforeSlideId: slideId(doc, 1), name: 'Second' })),
    call: ({ doc }) => doc.moveSectionJson(json({ sectionId: snapshot(doc).sections![1]!.id, toIndex: 0 })),
  }),
  defineRow({
    method: 'PptxDocument.removeSectionJson',
    mutates: true,
    setup: ({ doc }: Pptx) => doc.addSectionJson(json({ beforeSlideId: slideId(doc, 1), name: 'Second' })),
    call: ({ doc }) => doc.removeSectionJson(json({ sectionId: snapshot(doc).sections![1]!.id })),
  }),
  {
    method: 'PptxDocument.setSlideSizeJson',
    mutates: true,
    call: ({ doc }) => doc.setSlideSizeJson(json({ size: { widthEmu: 9144000, heightEmu: 6858000, sizeType: 'screen4x3' }, mode: 'scale' })),
  },
  { method: 'PptxDocument.materializeMastersJson', mutates: true, call: ({ doc }) => doc.materializeMastersJson() },
  {
    method: 'PptxDocument.setSlideTransitionJson',
    mutates: true,
    call: ({ doc }) => doc.setSlideTransitionJson(json({ slideId: slideId(doc, 1),
      transition: { kind: 'push', direction: 'up', durationMs: 1200, advanceAfterMs: 4000 } })),
  },
  {
    method: 'PptxDocument.addAnimationJson',
    mutates: true,
    call: ({ doc }) => doc.addAnimationJson(json({ slideId: shape(doc, 'Body').slideId,
      animation: { shapeId: shape(doc, 'Body').shapeId, class: 'entrance', effect: 'fly', direction: 'left', byParagraph: true } })),
  },
  defineRow({
    method: 'PptxDocument.setAnimationJson',
    mutates: true,
    setup: ({ doc }: Pptx) => doc.addAnimationJson(json({ slideId: shape(doc, 'Body').slideId,
      animation: { shapeId: shape(doc, 'Body').shapeId, class: 'emphasis', effect: 'spin' } })),
    call: ({ doc }) => doc.setAnimationJson(json({ slideId: shape(doc, 'Body').slideId,
      animationId: snapshot(doc).slides.find((slide) => slide.id === shape(doc, 'Body').slideId)!.animations![0]!.id,
      patch: { amount: 90, direction: 'counterClockwise', trigger: 'afterPrevious', delayMs: 250 } })),
  }),
  defineRow({
    method: 'PptxDocument.moveAnimationJson',
    mutates: true,
    setup: ({ doc }: Pptx) => {
      for (const effect of ['fade', 'zoom']) {
        doc.addAnimationJson(json({ slideId: shape(doc, 'Body').slideId,
          animation: { shapeId: shape(doc, 'Body').shapeId, class: 'entrance', effect } }));
      }
    },
    call: ({ doc }) => doc.moveAnimationJson(json({ slideId: shape(doc, 'Body').slideId,
      animationId: snapshot(doc).slides.find((slide) => slide.id === shape(doc, 'Body').slideId)!.animations![1]!.id, toIndex: 0 })),
  }),
  defineRow({
    method: 'PptxDocument.removeAnimationJson',
    mutates: true,
    setup: ({ doc }: Pptx) => doc.addAnimationJson(json({ slideId: shape(doc, 'Body').slideId,
      animation: { shapeId: shape(doc, 'Body').shapeId, class: 'exit', effect: 'wipe' } })),
    call: ({ doc }) => doc.removeAnimationJson(json({ slideId: shape(doc, 'Body').slideId,
      animationId: snapshot(doc).slides.find((slide) => slide.id === shape(doc, 'Body').slideId)!.animations![0]!.id })),
  }),
  defineRow({
    method: 'PptxDocument.slideMotionJson',
    setup: ({ doc }: Pptx) => {
      doc.addAnimationJson(json({ slideId: shape(doc, 'Body').slideId,
        animation: { shapeId: shape(doc, 'Body').shapeId, class: 'emphasis', effect: 'growShrink', amount: 120 } }));
      doc.setSlideTransitionJson(json({ slideId: shape(doc, 'Body').slideId, transition: { kind: 'fade', throughBlack: true } }));
    },
    call: ({ doc }) => doc.slideMotionJson(json({ slideId: shape(doc, 'Body').slideId })),
  }),
  {
    method: 'PptxDocument.setMasterView',
    call: ({ doc }) => { doc.setMasterView(true); return doc.snapshotJson(); },
  },
  { method: 'PptxDocument.masterView', call: ({ doc }) => doc.masterView() },
  { method: 'PptxDocument.setSlideNotesJson', mutates: true, call: ({ doc }) => doc.setSlideNotesJson(json({ slideId: slideId(doc, 0), text: 'Rewritten notes' })) },
  {
    method: 'PptxDocument.setSlideNotesJson',
    name: 'PptxDocument.setSlideNotesJson (new notes part)',
    mutates: true,
    call: ({ doc }) => doc.setSlideNotesJson(json({ slideId: slideId(doc, 1), text: 'First notes' })),
  },
  {
    method: 'PptxDocument.addTextBoxJson',
    mutates: true,
    call: ({ doc }) => doc.addTextBoxJson(json({ slideId: slideId(doc, 1), draft: { name: 'Added box', rect: RECT, text: 'Added text', style: { bold: true } } })),
  },
  {
    method: 'PptxDocument.addShapeJson',
    mutates: true,
    call: ({ doc }) => doc.addShapeJson(json({ slideId: slideId(doc, 1), draft: { name: 'Added shape', geometry: 'ellipse', rect: RECT, fill: '#123456' } })),
  },
  {
    method: 'PptxDocument.addPictureJson',
    mutates: true,
    call: ({ doc }) => doc.addPictureJson(json({ slideId: slideId(doc, 1), name: 'Added picture', rect: RECT, contentType: 'image/png', mediaBase64: PNG_BASE64 })),
  },
  {
    method: 'PptxDocument.setPictureCropJson',
    mutates: true,
    call: ({ doc }) => doc.setPictureCropJson(json({ ...ids(doc, 'Picture'), crop: { left: 0.25, top: 0, right: 0, bottom: 0.1 } })),
  },
  {
    method: 'PptxDocument.replacePictureJson',
    mutates: true,
    call: ({ doc }) => doc.replacePictureJson(json({ ...ids(doc, 'Picture'), media: { contentType: 'image/png', mediaBase64: PNG_BASE64 } })),
  },
  { method: 'PptxDocument.resetPictureJson', mutates: true, call: ({ doc }) => doc.resetPictureJson(json({ ...ids(doc, 'Picture'), size: true })) },
  {
    method: 'PptxDocument.setShapeAltTextJson',
    mutates: true,
    call: ({ doc }) => doc.setShapeAltTextJson(json({ ...ids(doc, 'Picture'), altText: { title: 'Logo', description: 'A pixel', decorative: true } })),
  },
  {
    method: 'PptxDocument.chartDataJson',
    name: 'PptxDocument.chartDataJson refuses a shape that is not a chart',
    throws: { name: 'string', reason: 'only charts have chart data', message: 'is not a chart' },
    call: ({ doc }) => doc.chartDataJson(json(ids(doc, 'Picture'))),
  },
  {
    method: 'PptxDocument.setChartDataJson',
    name: 'PptxDocument.setChartDataJson refuses a shape that is not a chart',
    mutates: true,
    throws: { name: 'string', reason: 'only charts have chart data', message: 'is not a chart' },
    call: ({ doc }) => doc.setChartDataJson(json({ ...ids(doc, 'Picture'), table: { categories: ['A'], series: [{ name: 'S', values: [1] }] } })),
  },
  { method: 'PptxDocument.themeJson', call: ({ doc }) => doc.themeJson() },
  { method: 'PptxDocument.builtinThemesJson', call: ({ doc }) => doc.builtinThemesJson() },
  { method: 'PptxDocument.themeFromFileJson', call: ({ doc }) => doc.themeFromFileJson(bytes()) },
  { method: 'PptxDocument.applyBuiltinThemeJson', mutates: true, call: ({ doc }) => doc.applyBuiltinThemeJson(json({ id: 'ocean' })) },
  { method: 'PptxDocument.applyThemeJson', mutates: true, call: ({ doc }) => doc.applyThemeJson(json({ theme: THEME_DEFINITION })) },
  { method: 'PptxDocument.setThemeColorJson', mutates: true, call: ({ doc }) => doc.setThemeColorJson(json({ slot: 'accent2', color: '#00AA00' })) },
  { method: 'PptxDocument.setThemeFontJson', mutates: true, call: ({ doc }) => doc.setThemeFontJson(json({ slot: 'minor', typeface: 'Georgia' })) },
  {
    method: 'PptxDocument.addMediaJson',
    mutates: true,
    call: ({ doc }) => doc.addMediaJson(json({ slideId: slideId(doc, 0), media: { name: 'Clip', contentType: 'video/mp4', mediaBase64: MP4_BASE64 } })),
  },
  defineRow({
    method: 'PptxDocument.setMediaOptionsJson',
    mutates: true,
    setup: ({ doc }: Pptx) => (JSON.parse(doc.addMediaJson(json({ slideId: slideId(doc, 0),
      media: { contentType: 'video/mp4', mediaBase64: MP4_BASE64 } }))) as { shapeId: string }).shapeId,
    call: ({ doc }, shapeId) => doc.setMediaOptionsJson(json({ slideId: slideId(doc, 0), shapeId, options: { play: 'auto', loop: true } })),
  }),
  defineRow({
    method: 'PptxDocument.shapeMediaJson',
    setup: ({ doc }: Pptx) => (JSON.parse(doc.addMediaJson(json({ slideId: slideId(doc, 0),
      media: { contentType: 'video/mp4', mediaBase64: MP4_BASE64 } }))) as { shapeId: string }).shapeId,
    call: ({ doc }, shapeId) => doc.shapeMediaJson(json({ slideId: slideId(doc, 0), shapeId })),
  }),
  defineRow({
    method: 'PptxDocument.mediaFileBytes',
    setup: ({ doc }: Pptx) => {
      const { shapeId } = JSON.parse(doc.addMediaJson(json({ slideId: slideId(doc, 0),
        media: { contentType: 'video/mp4', mediaBase64: MP4_BASE64 } }))) as { shapeId: string };
      return (JSON.parse(doc.shapeMediaJson(json({ slideId: slideId(doc, 0), shapeId }))) as { asset: string }).asset;
    },
    call: ({ doc }, asset) => [...doc.mediaFileBytes(json({ asset }))],
  }),
  { method: 'PptxDocument.removeShapeJson', mutates: true, call: ({ doc }) => doc.removeShapeJson(json(ids(doc, 'Picture'))) },
  { method: 'PptxDocument.bringShapeToFrontJson', mutates: true, call: ({ doc }) => doc.bringShapeToFrontJson(json(ids(doc, 'Title'))) },
  { method: 'PptxDocument.sendShapeToBackJson', mutates: true, call: ({ doc }) => doc.sendShapeToBackJson(json(ids(doc, 'Picture'))) },
  { method: 'PptxDocument.bringShapeForwardJson', mutates: true, call: ({ doc }) => doc.bringShapeForwardJson(json(ids(doc, 'Title'))) },
  { method: 'PptxDocument.sendShapeBackwardJson', mutates: true, call: ({ doc }) => doc.sendShapeBackwardJson(json(ids(doc, 'Picture'))) },
  { method: 'PptxDocument.moveShapeJson', mutates: true, call: ({ doc }) => doc.moveShapeJson(json({ ...ids(doc, 'Body'), x: 500000, y: 600000 })) },
  { method: 'PptxDocument.resizeShapeJson', mutates: true, call: ({ doc }) => doc.resizeShapeJson(json({ ...ids(doc, 'Body'), width: 4000000, height: 800000 })) },
  { method: 'PptxDocument.setShapeRectJson', mutates: true, call: ({ doc }) => doc.setShapeRectJson(json({ ...ids(doc, 'Body'), rect: RECT })) },
  { method: 'PptxDocument.setShapeFillJson', mutates: true, call: ({ doc }) => doc.setShapeFillJson(json({ ...ids(doc, 'Body'), color: '#3367D6' })) },
  {
    method: 'PptxDocument.setShapeStrokeJson',
    mutates: true,
    call: ({ doc }) => doc.setShapeStrokeJson(json({ ...ids(doc, 'Body'), stroke: { color: '#112233', widthPt: 2 } })),
  },
  {
    method: 'PptxDocument.setShapeTransformsJson',
    mutates: true,
    call: ({ doc }) => doc.setShapeTransformsJson(json({ slideId: ids(doc, 'Body').slideId,
      entries: [{ shapeId: ids(doc, 'Body').shapeId, rotationDeg: 30, flipH: true }, { shapeId: ids(doc, 'Title').shapeId, rect: RECT }] })),
  },
  {
    method: 'PptxDocument.arrangeShapesJson',
    mutates: true,
    call: ({ doc }) => doc.arrangeShapesJson(json({ slideId: ids(doc, 'Body').slideId,
      shapeIds: [ids(doc, 'Body').shapeId, ids(doc, 'Picture').shapeId], mode: 'alignLeft' })),
  },
  {
    method: 'PptxDocument.groupShapesJson',
    mutates: true,
    call: ({ doc }) => doc.groupShapesJson(json({ slideId: ids(doc, 'Body').slideId,
      shapeIds: [ids(doc, 'Body').shapeId, ids(doc, 'Picture').shapeId] })),
  },
  {
    method: 'PptxDocument.duplicateShapesJson',
    mutates: true,
    call: ({ doc }) => doc.duplicateShapesJson(json({ slideId: ids(doc, 'Body').slideId, shapeIds: [ids(doc, 'Body').shapeId], dx: 152400, dy: 152400 })),
  },
  {
    method: 'PptxDocument.removeShapesJson',
    mutates: true,
    call: ({ doc }) => doc.removeShapesJson(json({ slideId: ids(doc, 'Body').slideId, shapeIds: [ids(doc, 'Body').shapeId, ids(doc, 'Picture').shapeId] })),
  },
  {
    method: 'PptxDocument.addLineJson',
    mutates: true,
    call: ({ doc }) => doc.addLineJson(json({ slideId: slideId(doc, 1), draft: { name: 'Added line', start: { x: 0, y: 0 },
      end: { x: 900000, y: 300000 }, stroke: { color: '#112233', dash: 'dash', tailEnd: 'triangle' } } })),
  },
  defineRow({
    method: 'PptxDocument.ungroupShapesJson',
    mutates: true,
    setup: ({ doc }: Pptx) => JSON.parse(doc.groupShapesJson(json({ slideId: ids(doc, 'Body').slideId,
      shapeIds: [ids(doc, 'Body').shapeId, ids(doc, 'Picture').shapeId] }))) as { slideId: string; shapeId: string },
    call: ({ doc }, group) => doc.ungroupShapesJson(json({ slideId: group.slideId, shapeIds: [group.shapeId] })),
  }),
  { method: 'PptxDocument.addCommentJson', mutates: true, call: ({ doc }) => [addComment(doc), doc.commentsJson()] },
  defineRow({
    method: 'PptxDocument.replyToCommentJson',
    mutates: true,
    setup: ({ doc }: Pptx) => modernComment(doc),
    call: ({ doc }, commentId) => doc.replyToCommentJson(json({ commentId, author: 'Parity', initials: 'P', text: 'Reply', created: DATE })),
  }),
  defineRow({
    method: 'PptxDocument.replyToCommentJson',
    name: 'PptxDocument.replyToCommentJson refuses a reply to a reply',
    mutates: true,
    throws: { name: 'string', reason: 'invalid comment: replies cannot be nested below a reply' },
    setup: ({ doc }: Pptx) => (JSON.parse(doc.replyToCommentJson(json({
      commentId: modernComment(doc), author: 'Parity', initials: 'P', text: 'Reply', created: DATE,
    }))) as { commentId: string }).commentId,
    call: ({ doc }, replyId) => doc.replyToCommentJson(json({ commentId: replyId, author: 'Parity', initials: 'P', text: 'Nested', created: DATE })),
  }),
  defineRow({
    method: 'PptxDocument.commentFlavorJson',
    setup: ({ doc }: Pptx) => modernComment(doc),
    call: ({ doc }) => doc.commentFlavorJson(),
  }),
  defineRow({
    method: 'PptxDocument.setCommentTextJson',
    mutates: true,
    setup: ({ doc }: Pptx) => modernComment(doc),
    call: ({ doc }, commentId) => [doc.setCommentTextJson(json({ commentId, text: 'Edited comment' })), doc.commentsJson()],
  }),
  {
    method: 'PptxDocument.addCommentJson',
    name: 'PptxDocument.addCommentJson anchors a comment to a shape',
    mutates: true,
    call: ({ doc }) => [doc.addCommentJson(json({ ...ids(doc, 'Body'), author: 'Parity', text: 'On the body', created: DATE })),
      doc.commentsJson()],
  },
  { method: 'PptxDocument.setCommentPositionJson', mutates: true, call: ({ doc }) => doc.setCommentPositionJson(json({ commentId: seededComment(doc), xEmu: 95250, yEmu: 127000 })) },
  defineRow({
    method: 'PptxDocument.setCommentStatusJson',
    mutates: true,
    setup: ({ doc }: Pptx) => modernComment(doc),
    call: ({ doc }, commentId) => doc.setCommentStatusJson(json({ commentId, resolved: true })),
  }),
  {
    method: 'PptxDocument.setCommentStatusJson',
    name: 'PptxDocument.setCommentStatusJson refuses legacy comments',
    mutates: true,
    throws: { name: 'string', reason: 'invalid comment: legacy comments cannot represent status' },
    call: ({ doc }) => doc.setCommentStatusJson(json({ commentId: seededComment(doc), resolved: true })),
  },
  { method: 'PptxDocument.removeCommentJson', mutates: true, call: ({ doc }) => removeSeededComment(doc) },
  defineRow({
    method: 'PptxDocument.setCommentFlavorJson',
    mutates: true,
    setup: ({ doc }: Pptx) => removeSeededComment(doc),
    call: ({ doc }) => doc.setCommentFlavorJson(json({ flavor: 'modern' })),
  }),
  {
    method: 'PptxDocument.setCommentFlavorJson',
    name: 'PptxDocument.setCommentFlavorJson refuses on a commented deck',
    mutates: true,
    throws: FLAVOUR_FIXED,
    call: ({ doc }) => doc.setCommentFlavorJson(json({ flavor: 'modern' })),
  },
  defineRow({
    method: 'PptxDocument.undoJson',
    mutates: true,
    setup: ({ doc }: Pptx) => insertText(doc),
    call: ({ doc }) => doc.undoJson(),
  }),
  defineRow({
    method: 'PptxDocument.redoJson',
    mutates: true,
    setup: ({ doc }: Pptx) => {
      insertText(doc);
      doc.undoJson();
    },
    call: ({ doc }) => doc.redoJson(),
  }),
  defineRow({
    method: 'PptxDocument.undoReceiptJson',
    mutates: true,
    setup: ({ doc }: Pptx) => insertText(doc),
    call: ({ doc }) => doc.undoReceiptJson(),
  }),
  defineRow({
    method: 'PptxDocument.redoReceiptJson',
    mutates: true,
    setup: ({ doc }: Pptx) => {
      insertText(doc);
      doc.undoReceiptJson();
    },
    call: ({ doc }) => doc.redoReceiptJson(),
  }),
  defineRow({
    method: 'PptxDocument.canUndo',
    setup: ({ doc }: Pptx) => insertText(doc),
    call: ({ doc }) => doc.canUndo(),
  }),
  defineRow({
    method: 'PptxDocument.canRedo',
    setup: ({ doc }: Pptx) => {
      insertText(doc);
      doc.undoJson();
    },
    call: ({ doc }) => doc.canRedo(),
  }),
  {
    method: 'PptxDocument.addUndoBoundary',
    mutates: true,
    call: ({ doc }) => {
      insertText(doc, 'One ');
      const result = doc.addUndoBoundary();
      insertText(doc, 'Two ');
      return { result, after: doc.undoJson() };
    },
  },
  { method: 'PptxDocument.undoCaptureMode', call: ({ doc }) => doc.undoCaptureMode() },
  {
    method: 'PptxDocument.setUndoCaptureMode',
    call: ({ doc }) => {
      const result = doc.setUndoCaptureMode('manual');
      return { result, after: doc.undoCaptureMode() };
    },
  },
  { method: 'PptxRenderer.layoutSlideJson', call: ({ doc, renderer }) => [0, 1].map((index) => renderer.layoutSlideJson(doc, index)) },
  {
    method: 'PptxRenderer.previewShapeRectJson',
    call: ({ doc, renderer }) => {
      const target = shape(doc, 'Body');
      const before = JSON.parse(doc.snapshotJson()) as unknown;
      const preview = JSON.parse(renderer.previewShapeRectJson(doc, {
        slideId: target.slideId,
        shapeId: target.shapeId,
        x: 685800,
        y: 1600200,
        width: 5486400,
        height: 1371600,
      })) as unknown;
      const after = JSON.parse(doc.snapshotJson()) as unknown;
      expect(after).toStrictEqual(before);
      return { preview, before, after };
    },
  },
  { method: 'PptxRenderer.exportSlideJson', call: ({ doc, renderer }) => renderer.exportSlideJson(doc, 0) },
  defineRow({
    method: 'PptxRenderer.hitTestJson',
    setup: layout,
    call: ({ renderer }) => [[100, 60], [200, 200], [5, 5]].map(([x, y]) => renderer.hitTestJson(x!, y!)),
  }),
  {
    method: 'PptxRenderer.hitTestSlideJson',
    call: ({ doc, renderer }) => [[100, 60], [5, 5]].map(([x, y]) => renderer.hitTestSlideJson(doc, slideId(doc, 0), x!, y!)),
  },
  { method: 'PptxRenderer.slideLayoutKey', call: ({ doc, renderer }) => [0, 1].map((index) => renderer.slideLayoutKey(doc, index)) },
  { method: 'PptxRenderer.snapshotWithLayoutKeysJson', call: ({ doc, renderer }) => renderer.snapshotWithLayoutKeysJson(doc) },
  { method: 'PptxRenderer.requestedFontFacesJson', call: ({ doc, renderer }) => [renderer.requestedFontFacesJson(doc, null), renderer.requestedFontFacesJson(doc, slideId(doc, 1))] },
  defineRow({
    method: 'PptxRenderer.setActiveSlide',
    setup: ({ doc, renderer }: Pptx) => {
      renderer.layoutSlideJson(doc, 1);
      renderer.layoutSlideJson(doc, 0);
    },
    call: ({ doc, renderer }) => {
      const result = renderer.setActiveSlide(doc, slideId(doc, 1), renderer.slideLayoutKey(doc, 1));
      return { result, hits: [[100, 160], [5, 5]].map(([x, y]) => renderer.hitTestJson(x!, y!)) };
    },
  }),
  {
    method: 'PptxRenderer.registerFont',
    mutates: true,
    call: ({ doc, renderer }) => {
      const id = renderer.registerFont('Parity Sans', true, false, fontBytes);
      doc.formatTextJson(json({ storyId: story(doc), start: 0, end: 5, patch: { fontFamily: 'Parity Sans', bold: true } }));
      return { id, after: renderer.layoutSlideJson(doc, 0) };
    },
  },
  {
    method: 'PptxRenderer.registerFallbackFont',
    mutates: true,
    call: ({ doc, renderer }) => {
      const id = renderer.registerFallbackFont('Parity Sans', false, true, fontBytes);
      doc.formatTextJson(json({ storyId: story(doc), start: 0, end: 5, patch: { fontFamily: 'Parity Sans', italic: true } }));
      return { id, after: renderer.layoutSlideJson(doc, 0) };
    },
  },
  {
    method: 'PptxRenderer.setBrowserCoverageFallback',
    call: ({ doc, renderer }) => {
      const result = renderer.setBrowserCoverageFallback(true);
      return { result, after: renderer.layoutSlideJson(doc, 0) };
    },
  },
];

const GOLDEN = 'scripts/parity/pptx.ts drives it on both engines against parity/pptx/expected.json';
const TIMINGS = 'profiling twin of a covered call; only its wall-clock timings differ';
const exclusions: Exclusion[] = [
  { method: 'PptxDocument.free', reason: 'releases the object; the harness frees every document itself' },
  { method: 'PptxRenderer.free', reason: 'releases the object; the harness frees every renderer itself' },
  { method: 'PptxDocument.addTextBoxProfiledJson', reason: TIMINGS },
  { method: 'PptxDocument.deleteTextProfiledJson', reason: TIMINGS },
  { method: 'PptxDocument.insertSlideProfiledJson', reason: TIMINGS },
  { method: 'PptxDocument.insertTextProfiledJson', reason: TIMINGS },
  { method: 'PptxDocument.moveShapeProfiledJson', reason: TIMINGS },
  { method: 'PptxDocument.undoProfiledJson', reason: TIMINGS },
  { method: 'PptxRenderer.layoutSlideProfiledJson', reason: TIMINGS },
  { method: 'PptxDocument.documentVersion', reason: GOLDEN },
  { method: 'PptxDocument.exportMarkdownJson', reason: GOLDEN },
  { method: 'PptxDocument.exportStructuredJson', reason: GOLDEN },
  { method: 'PptxDocument.readCommandContentJson', reason: GOLDEN },
];

const knownDifferences: KnownDifference[] = [];

const notYetCovered: string[] = [
  'PptxDocument.acceptProposalJson', 'PptxDocument.anchorCaretJson', 'PptxDocument.applyUpdateJson', 'PptxDocument.clearUpdateObservation',
  'PptxDocument.drainUpdateEvent', 'PptxDocument.encodeDiff', 'PptxDocument.encodeStateAsUpdate', 'PptxDocument.encodeStateVector',
  'PptxDocument.listProposalsJson', 'PptxDocument.previewProposalJson', 'PptxDocument.proposalSlideStripJson', 'PptxDocument.proposeJson',
  'PptxDocument.rejectProposalJson', 'PptxDocument.resolveCaretAnchorJson', 'PptxDocument.sessionMetadataJson', 'PptxDocument.setCollaborative',
  'PptxDocument.setShapeAdjustJson', 'PptxDocument.startUpdateObservation', 'PptxDocument.validateProposalJson',
  'PptxRenderer.layoutProposalDiffSlideByIdJson', 'PptxRenderer.layoutProposalDiffSlideJson', 'PptxRenderer.layoutProposalSlideJson',
  'compileSlideJson', 'decodeFontFace', 'decodeTiffPng',
];

const FONT_PACKS = 'native reads installed font pack directories; wasm has no filesystem and loads @betteroffice/fonts bytes in JS';
const oneEngineOnly: OneEngineOnly[] = [
  {
    name: 'PptxRenderer.renderPngTarget', side: 'native', reason: 'BY_DESIGN',
    note: 'the wasm build carries no rasterizer; wasm draws PNG targets through the canvas in packages/pptx/src/wasm/enginePng.ts',
  },
  {
    name: 'PptxRenderer.registerDefaultFonts', side: 'native', reason: 'BY_DESIGN',
    note: `${FONT_PACKS}: registerDefaults (packages/pptx/src/wasm/enginePngFonts.ts:139) feeds requestedFontFacesJson faces to registerFont/registerFallbackFont`,
  },
  { name: 'configureFontPacks', side: 'native', reason: 'BY_DESIGN', note: `${FONT_PACKS} (packages/pptx/src/wasm/enginePngFonts.ts:139)` },
  { name: 'fontPackDiagnosticsJson', side: 'native', reason: 'BY_DESIGN', note: `${FONT_PACKS} (packages/pptx/src/wasm/enginePngFonts.ts:139)` },
  { name: 'engineVersion', side: 'native', reason: 'PARKED', note: 'engine build version; not exported by the wasm build yet' },
  { name: '__napiBindingTarget', side: 'native', reason: 'BUILD_METADATA', note: 'napi-rs build target marker' },
  {
    name: 'MetafileConverter', side: 'wasm', reason: 'PACKAGING',
    note: 'separate metafile_svg wasm module for the command host; native converts in the engine through PptxDocument.metafileSvg',
  },
];

function pptxSurfaces() {
  const read = (path: string) => parseSurface(readFileSync(new URL(`../../${path}`, import.meta.url), 'utf8'));
  const wasm = Object.entries(FORMATS).filter(([name]) => name === 'pptx' || name.startsWith('pptx-')).map(([, format]) => read(format.wasm));
  const native = read(FORMATS.pptx!.native);
  return { surface: surfaceMethods(wasm, native), oneEngine: oneEngineExports(wasm, native) };
}

describe('pptx native and wasm parity table', () => {
  test('every method on both engines is a row, an exclusion or not yet covered', () => {
    const { surface, oneEngine } = pptxSurfaces();
    const plan = { rows, exclusions, notYetCovered, knownDifferences, oneEngineOnly };
    printParityCounts('pptx', surface, plan);
    expect(coverageProblems(surface, plan)).toEqual([]);
    expect(oneEngineProblems(oneEngine, oneEngineOnly)).toEqual([]);
  });

  test('the not yet covered list only shrinks', () => {
    expect(notYetCovered.length).toBe(25);
  });

  for (const row of rows) {
    const known = knownDifferences.find((entry) => entry.method === row.method);
    test(known ? `${rowName(row)} still differs: ${known.reason}` : `${rowName(row)} matches`, async () => {
      await (known ? runKnownDifference(row, makeWasm, makeNative, MAIN_PART) : runRow(row, makeWasm, makeNative, MAIN_PART));
    }, 30_000);
  }
});
