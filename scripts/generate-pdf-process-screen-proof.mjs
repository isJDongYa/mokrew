import { createHash } from 'node:crypto';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';

const root = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const folder = join(root, 'arlington-process-screen-proof');
mkdirSync(folder, { recursive: true });

const ascii = value => Buffer.from(value, 'ascii');
const stream = (body, entries = '') => ascii(`<< ${entries} /Length ${Buffer.byteLength(body)} >>\nstream\n${body}endstream`);
const page = (state, extra = '', contents = 7) => `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 100]
  /Resources << /ExtGState << /PressScreen ${state} 0 R >> ${extra} >> /Contents ${contents} 0 R >>`;
const screen = frequency => `<< /Type /Halftone /HalftoneType 1 /Frequency ${frequency} /Angle 0 /SpotFunction /Round >>`;
const state = named => `<< /Type /ExtGState /HT << /Type /Halftone /HalftoneType 5
  /HalftoneName (Process printing screens) /Default 10 0 R ${named} >> >>`;

const objects = [
  '<< /Type /Catalog /Pages 2 0 R >>',
  '<< /Type /Pages /Count 4 /Kids [3 0 R 4 0 R 5 0 R 6 0 R] >>',
  page(8),
  page(9),
  page(8),
  page(8, '/XObject << /UnsupportedForm 13 0 R >>', 12),
  stream('/PressScreen gs\nq\n0.5 0 0 0 k 15 10 65 80 re f\nQ\n0 0 0 0.5 k 165 10 60 80 re f\n'),
  state('/Cyan 11 0 R'),
  state(''),
  screen(21),
  screen(53),
  stream('/PressScreen gs\n/UnsupportedForm Do\n'),
  stream('0.5 0 0 0 k 15 10 65 80 re f\n', '/Type /XObject /Subtype /Form /BBox [0 0 240 100] /Resources << >>'),
];
const head = Buffer.from('%PDF-1.5\n%\xe2\xe3\xcf\xd3\n', 'latin1');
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
writeFileSync(join(folder, 'pdf15-type5-process-screen-proof.pdf'), Buffer.concat([body, trailer]));
