import { createHash } from 'node:crypto';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';

const folder = resolve(process.argv[2] ?? '.');
mkdirSync(folder, { recursive: true });
const ascii = value => Buffer.from(value, 'ascii');
const stream = (body, entries = '') => {
  const data = typeof body === 'string' ? ascii(body) : body;
  return Buffer.concat([ascii(`<< ${entries} /Length ${data.length} >>\nstream\n`), data, ascii('\nendstream')]);
};

function write(name, version, objects) {
  const head = Buffer.from(`%PDF-${version}\n%\xe2\xe3\xcf\xd3\n`, 'latin1');
  const parts = [head];
  let offset = head.length;
  const offsets = [0];
  objects.forEach((value, index) => {
    offsets.push(offset);
    const bytes = Buffer.concat([ascii(`${index + 1} 0 obj\n`), typeof value === 'string' ? ascii(value) : value, ascii('\nendobj\n')]);
    parts.push(bytes);
    offset += bytes.length;
  });
  const body = Buffer.concat(parts);
  const id = createHash('sha256').update(body).digest('hex').slice(0, 32);
  const xref = offsets.slice(1).map(value => String(value).padStart(10, '0') + ' 00000 n \n').join('');
  const trailer = ascii(`xref\n0 ${offsets.length}\n0000000000 65535 f \n${xref}trailer
<< /Size ${offsets.length} /Root 1 0 R /ID [<${id}> <${id}>] >>
startxref\n${offset}\n%%EOF\n`);
  writeFileSync(join(folder, name), Buffer.concat([body, trailer]));
}

const catalog = '<< /Type /Catalog /Pages 2 0 R >>';
const pageTree = references => `<< /Type /Pages /Count ${references.length} /Kids [${references.map(id=>id+' 0 R').join(' ')}] >>`;
const page = (contents, states) => `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 100]
  /Resources << /ProcSet [/PDF] /ExtGState << ${states} >> >> /Contents ${contents} 0 R >>`;
const halftone = key => `<< /Type /Halftone /HalftoneType 5 /Default ${key} 0 R >>`;
const round = frequency => `<< /Type /Halftone /HalftoneType 1 /Frequency ${frequency} /Angle 0 /SpotFunction /Round >>`;
const paintLeft = '.5 0 0 0 k 15 10 90 80 re f\n';
const paintRight = '.5 0 0 0 k 135 10 90 80 re f\n';
const origins = '/Screen 9 0 R /Phase 11 0 R /Zero 12 0 R';
const withOrigin = '/Screen gs /Zero gs\nq 1 0 0 1 1 0 cm /Phase gs 1 0 0 1 -1 0 cm\n'+paintLeft+'Q\n'+paintRight;
const noOrigin = '/Screen gs /Zero gs\n'+paintLeft+paintRight;
write('pdf20-halftone-origin-frozen-ctm.pdf','2.0',[
  catalog, pageTree([3,4,5]),
  page(6, origins), page(7,origins), page(8,origins),
  stream(withOrigin), stream(noOrigin), stream(withOrigin),
  `<< /Type /ExtGState /HT ${halftone(10)} >>`,
  round(36),
  '<< /Type /ExtGState /HTO [.75 .75] >>',
  '<< /Type /ExtGState /HTO [0 0] >>',
]);
const curves = '/Plate 7 0 R';
const sample = (range, bytes) => stream(Buffer.from(bytes),`/FunctionType 0 /Domain [0 1] /Range [0 ${range}] /Size [2] /BitsPerSample 16`);
write('pdf12-black-generation-undercolor-removal.pdf','1.2',[
  catalog, pageTree([3,4]),
  page(5,curves), page(6,curves),
  stream('/Plate gs .75 .5 .25 rg 15 10 90 80 re f\n'),
  stream('/Plate gs .125 .375 .625 .25 k 15 10 90 80 re f\n'),
  `<< /Type /ExtGState /BG 9 0 R /UCR 10 0 R /HT ${halftone(8)} >>`,
  round(36),
  sample(1,[0,0,255,255]),
  sample(.5,[0,0,255,255]),
]);
