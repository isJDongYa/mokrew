import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { resolve, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/docx');
const output = resolve(process.argv[3] ?? 'dist/test-results/docx-vector-icons');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createDocxDocumentSession: open } = await import(pathToFileURL(
  join(tree, 'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js')).href);
const unsafeSvg = [
    '<?xml-stylesheet href="https://example.invalid/paint.css"?><svg xmlns="http://www.w3.org/2000/svg"/>',
    '<svg xmlns="http://www.w3.org/2000/svg"><image href="https://example.invalid/raster.png"/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><foreignObject/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><use xml:base="https://example.invalid/" href="#x"/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><script>void(0)</script></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><use href="https://example.invalid/wire.svg"/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg" onload="void(0)"><path d="M0 0L1 1"/></svg>',
    '<svg xmlns="http://www.w3.org/2000/svg"><path style="fill: url(https://example.invalid/paint.svg)"/></svg>',
    '<not-svg xmlns="http://www.w3.org/2000/svg"/>',
  ];
const legend = 'docx-96-water-shift-icon-legend.docx';
const vectorName = 'docx-96-intake-signal.svg';
const svg = readFileSync(join(fixtures, vectorName));
const canvas = createCanvas(320, 200);
canvas.getContext('2d').drawImage(await loadImage(svg), 0, 0, 320, 200);
const png = canvas.toBuffer('image/png');
const command = { kind: 'word.insertImage', fileName: vectorName, alt: 'Intake signal', width: 96, height: 60,
  mimeType: 'image/png', svgBase64: svg.toString('base64'), base64: png.toString('base64') };
const icon = session => session.preview().word.blocks.find(item => item.type === 'image' && item.alt === 'Intake signal');

test('DOCX-E183 inserts an editable native picture with an Office SVG source and the original PNG compatibility path', async () => {
  mkdirSync(output, { recursive: true });
  for (const filename of [legend, 'docx-37-canal-service-notice-strict.docx']) {
    const session = open(filename, readFileSync(join(fixtures, filename)));
    assert.ok(session.apply(command).changed);
    assert.equal(session.state().legacyFallbackCount, 0);
    const active = icon(session);
    assert.equal(active.resourceId, active.vectorResourceId);
    assert.equal(active.name, vectorName);
    assert.deepEqual([active.width, active.height], [96, 60]);
    const path = join(output, 'native-svg-' + filename);
    writeFileSync(path, session.save());
    const files = unzipSync(readFileSync(path));
    assert.deepEqual(Buffer.from(files[active.vectorPartPath]), svg);
    assert.deepEqual(Buffer.from(files[active.fallbackResourceId]), png);
    assert.match(Buffer.from(files[session.preview().word.documentPart]).toString(), /<a:blip r:embed="[^"]+"><a:extLst><a:ext uri="\{96DAC541-7B7A-43D3-8B79-37D633B846F1\}"><asvg:svgBlip[^>]+r:embed="[^"]+"/u);
    assert.match(Buffer.from(files['[Content_Types].xml']).toString(), /ContentType="image\/svg\+xml"/u);
    const reopened = open(path, readFileSync(path));
    assert.deepEqual(icon(reopened), active);
    assert.deepEqual((await reopened.validateSchema()).issues, [], filename);
    for(const rejected of ['<svg>', ...unsafeSvg]){
      files[active.vectorPartPath] = Buffer.from(rejected);
      const previousOffice = open(filename, zipSync(files));
      assert.equal(icon(previousOffice).resourceId, active.fallbackResourceId);
    }
  }
});

test('unsafe or non-SVG image payloads are rejected before the native revision changes', () => {
  const session = open(legend, readFileSync(join(fixtures, legend)));
  for (const source of unsafeSvg) assert.throws(() => session.apply({ ...command, svgBase64: Buffer.from(source).toString('base64') }), /static SVG/u);
  assert.throws(() => session.apply({ ...command, base64: svg.toString('base64') }), /PNG compatibility/u);
  assert.equal(session.state().revision, 0);
  assert.equal(icon(session), undefined);
});
