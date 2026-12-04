import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { deflateSync } from 'node:zlib';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [action, fixtureDirectory, proofDirectory] = process.argv.slice(2);
assert.ok(['generate', 'verify'].includes(action) && fixtureDirectory);
const file = join(resolve(fixtureDirectory), 'pdf17-mesh-stream-boundaries.pdf');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree', 'node_modules/@mokrew');
const load = module => import(pathToFileURL(join(tree, module)).href);
const runtime = 'growth.document.pdf/dist/engine/pdfRuntime/';
const { createPdfFile, createPdfIncrementalUpdate } = await load(runtime + 'document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await load(runtime + 'document/pdfDocumentModel.js');
const name = value => ({ kind:'name', value });
const dict = entries => ({ kind:'dict', entries });
const stream = (data, entries = {}) => ({ kind:'stream', dict:dict(entries), data:Buffer.from(data) });
const hash = data => createHash('sha256').update(data).digest('hex');
const types = [4, 5, 6, 7];
const y = 120;

function meshData(type) {
    const bytes = [];
    let bits = '';
    function append(value, width = 8) {
        bits += value.toString(2).padStart(width, '0');
    }
    function align() {
        bits = bits.padEnd(Math.ceil(bits.length / 8) * 8, '0');
        for (let offset = 0; offset < bits.length; offset += 8) bytes.push(parseInt(bits.slice(offset, offset + 8), 2));
        bits = '';
    }
    if (type <= 5) {
        const vertices = [[0,10,0], [160,10,255], [0,106,0], [160,106,255]];
        for (const [index, values] of vertices.entries()) {
            if (type === 4) append(index === 3 ? 1 : 0, 2);
            for (const value of values) append(value);
            align();
        }
    } else {
        append(0, 2);
        const controls = [[0,10], [53,10], [106,10], [160,10], [160,42], [160,74], [160,106], [106,106],
            [53,106], [0,106], [0,74], [0,42]];
        if (type === 7) controls.push([53,42], [106,42], [106,74], [53,74]);
        for (const [x, y] of controls) { append(x); append(y); }
        for (const color of [0,255,255,0]) append(color);
        align();
    }
    return Buffer.from(bytes);
}

function generate() {
    const objects = [];
    function add(value) {
        const ref = { kind:'ref', objectNumber:objects.length + 1, generationNumber:0 };
        objects.push({ ref, value });
        return ref;
    }
    const pageTree = add(null);
    const transfer = add(dict({ FunctionType:2, Domain:[0,1], C0:[0,.28,.84], C1:[.86,.2,0], N:1 }));
    const pages = types.map(type => {
        const data = meshData(type);
        const encoded = deflateSync(data);
        const parameters = dict({ Predictor:1 });
        const shading = {
            ShadingType:type, ColorSpace:name('DeviceRGB'), Function:transfer, BBox:[20,0,140,120], Background:[.12,.66,.23],
            AntiAlias:true, BitsPerCoordinate:8, BitsPerComponent:8, Decode:[0,255,0,255,0,1],
            ...(type === 5 ? { VerticesPerRow:2 } : { BitsPerFlag:2 }),
        };
        const inline = add(stream(encoded, { ...shading, Filter:[name('FlateDecode')], DecodeParms:[parameters], DL:data.length }));
        const filename = 'mesh-' + type + '.bin';
        const payload = add(stream(deflateSync(encoded), { Type:name('EmbeddedFile'), Filter:name('FlateDecode'),
            Params:dict({ Size:encoded.length }) }));
        const source = add(dict({ Type:name('Filespec'), F:filename, UF:filename, EF:dict({ F:payload, UF:payload }) }));
        const embedded = add(stream('', { ...shading, F:source, FFilter:[name('FlateDecode')], FDecodeParms:[parameters], DL:data.length }));
        const pattern = (ref, x) => add(dict({ Type:name('Pattern'), PatternType:2, Shading:ref, Matrix:[1,0,0,1,x,0] }));
        const resources = dict({ Pattern:dict({ Inline:pattern(inline,0), Embedded:pattern(embedded,180) }),
            Shading:dict({ Direct:inline }) });
        const paint = add(stream([
            '1 g 0 0 520 120 re f',
            '/Pattern cs /Inline scn 0 0 160 120 re f',
            '/Pattern cs /Embedded scn 180 0 160 120 re f',
            'q 1 0 0 1 360 0 cm /Direct sh Q',
        ].join('\n')));
        return add(dict({ Type:name('Page'), Parent:pageTree, MediaBox:[0,0,520,120], Resources:resources, Contents:paint }));
    });
    objects[pageTree.objectNumber - 1].value = dict({ Type:name('Pages'), Kids:pages, Count:pages.length });
    const catalog = add(dict({ Type:name('Catalog'), Pages:pageTree }));
    const info = add(dict({ Title:'Shading mesh boundaries and embedded source streams' }));
    mkdirSync(resolve(fixtureDirectory), { recursive:true });
    writeFileSync(file, createPdfFile(objects, catalog, info, '1.7'));
}

function pixel(canvas, x, bottom) {
    return [...canvas.getContext('2d').getImageData(x, y - bottom, 1, 1).data].slice(0, 3);
}
function near(actual, expected, tolerance = 3) {
    assert.ok(actual.every((channel, index) => Math.abs(channel - expected[index]) <= tolerance),
        actual.join(',') + ' differs from ' + expected.join(','));
}
function validatePanels(canvas, expanded = false, reference = false) {
    const white = [255,255,255], green = [31,168,59];
    near(pixel(canvas, 40, 5), green);
    near(pixel(canvas, 10, 62), white);
    near(pixel(canvas, 150, 62), white);
    near(pixel(canvas, 400, 5), white);
    const cool = pixel(canvas, 40, 62);
    const warm = pixel(canvas, 120, 62);
    assert.ok(cool[2] > cool[0] + 75 && warm[0] > warm[2] + 80, JSON.stringify({ cool, warm }));
    if (reference) return;
    near(pixel(canvas, 220, 5), green);
    near(pixel(canvas, 190, 62), expanded ? pixel(canvas, 30, 62) : white, expanded ? 35 : 3);
    near(pixel(canvas, 330, 62), white);
    near(pixel(canvas, 220, 62), cool);
    near(pixel(canvas, 300, 62), warm);
}

async function verify() {
    assert.ok(proofDirectory);
    const proof = resolve(proofDirectory);
    mkdirSync(proof, { recursive:true });
    const { createPdfPreviewDocumentSource } = await load(runtime + 'pdfEngine.js');
    const { renderPdfPageToCanvas } = await load('document/dist/canvas/pdfCanvasDevice.js');
    const native = { requireById:id => ({
        'mokrew.trait.environment.filesystem':{ existsSync, readFileSync },
        'mokrew.trait.environment.module':{ createRequire },
    })[id] };
    const browserRuntime = { window:{ DOMException, DOMMatrix, Image }, document:{ createElement:() => createCanvas(1,1) } };
    const original = readFileSync(file);
    const model = parsePdfDocumentModel(original);
    const updates = model.getPages().map(page => {
        const resources = model.resolve(page.dict.entries.Resources);
        const patterns = model.resolve(resources.entries.Pattern);
        const shadingRef = model.resolve(patterns.entries.Embedded).entries.Shading;
        const prior = model.resolve(shadingRef);
        assert.equal(prior.data.length, 0);
        assert.equal(model.resolve(prior.dict.entries.F).entries.Type.value, 'Filespec');
        return { ref:shadingRef, value:stream(prior.data, { ...prior.dict.entries, BBox:[8,0,140,120] }) };
    });
    const saved = Buffer.from(createPdfIncrementalUpdate(model, { objects:updates }));
    const reopened = join(proof, 'native-mesh-reopened.pdf');
    writeFileSync(reopened, saved);
    assert.deepEqual(saved.subarray(0, original.length), original);
    const final = parsePdfDocumentModel(saved);
    assert.equal(final.getPages().length, types.length);
    for (const update of updates) assert.deepEqual(final.resolve(update.ref).dict.entries.BBox, [8,0,140,120]);
    const results = [];
    for (const [phase, input, bytes] of [['source', file, original], ['reopened', reopened, saved]]) {
        const source = createPdfPreviewDocumentSource(input, bytes, { environmentBonds:native });
        for (const [index, type] of types.entries()) {
            const preview = await source.createPreviewSnapshot(id => id, { pageOffset:index, pageLimit:1 });
            const canvas = createCanvas(1,1);
            await renderPdfPageToCanvas({ canvas, page:preview.pages[0], renderResources:preview.renderResources,
                scale:1, browserRuntime, sharedImageCache:new Map() });
            validatePanels(canvas, phase === 'reopened');
            const echo = canvas.toBuffer('image/png');
            const reference = execFileSync('pdftoppm', ['-r','72','-f',String(index + 1),'-l',String(index + 1),'-singlefile','-png',input],
                { stdio:['ignore','pipe','pipe'] });
            const image = await loadImage(reference);
            const refCanvas = createCanvas(image.width, image.height);
            refCanvas.getContext('2d').drawImage(image, 0, 0);
            validatePanels(refCanvas, false, true);
            writeFileSync(join(proof, phase + '-echo-' + type + '.png'), echo);
            writeFileSync(join(proof, phase + '-poppler-' + type + '.png'), reference);
            results.push({ phase, type, echo:hash(echo), reference:hash(reference) });
        }
    }
    writeFileSync(join(proof, 'verified-mesh-streams.json'), JSON.stringify({
        source:hash(original), saved:hash(saved), version:'1.7', results,
    }, null, 2) + '\n');
}

if (action === 'generate') generate();
else await verify();
