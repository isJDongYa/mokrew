/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { closeSync, fstatSync, openSync, readdirSync, readSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { homedir } from 'node:os';
import { createHash } from 'node:crypto';
import { cmapCoverage, fontTable } from './fontCoverage.js';

type Candidate = { file:string; face:number; offset:number; weight:number; italic:boolean };
type Result = { digest:string; face:number; weight:number; italic:boolean; covers?:ReturnType<typeof cmapCoverage> };
const entries = new Map<string,Candidate[]>();
const recent = new Map<string,Result>();
let indexed = false;
let generation = 0;
export const localFontGeneration = () => generation;
export function resetPptxFontIndex() {
  generation++;
  indexed = false;
  recent.clear();
  entries.clear();
}
const readText = new TextDecoder('utf-16be');

function read(fd:number, offset:number, length:number) {
  if (length > 4_194_304) throw new RangeError('Font metadata limit');
  const bytes = Buffer.alloc(length);
  if (readSync(fd,bytes,0,length,offset) !== length) throw new Error('Incomplete font');
  return bytes;
}

function directory(fd:number, offset:number) {
  const tables = read(fd,offset,12).readUInt16BE(4);
  if (tables > 256) throw new RangeError('Font table count limit');
  return read(fd,offset,12 + tables*16);
}

const nameTag = Buffer.from('name').readUInt32BE();
const styleTag = Buffer.from('OS/2').readUInt32BE();

function identify(fd:number, file:string, offset:number, face:number, header = read(fd,offset,12)) {
  const countTables = header.readUInt16BE(4);
  if (countTables > 256) throw new RangeError('Font table count limit');
  const tables = read(fd,offset+12,countTables*16);
  // Locate both records in one pass, preserving fontTable's ASCII tag
  // decoding (high bit ignored) and first match for repeated tags.
  let nameIndex = -1, styleIndex = -1;
  for (let i=0;i<tables.length;i+=16) {
    const tag = tables.readUInt32BE(i) & 0x7f7f7f7f;
    if (nameIndex < 0 && tag === nameTag) nameIndex = i;
    if (styleIndex < 0 && tag === styleTag) styleIndex = i;
    if (nameIndex >= 0 && styleIndex >= 0) break;
  }
  if (nameIndex < 0 || styleIndex < 0 || tables.readUInt32BE(styleIndex+12) < 64) return;
  const nameLength = tables.readUInt32BE(nameIndex+12);
  if (nameLength > 524288) return;
  const table = read(fd,tables.readUInt32BE(nameIndex+8),nameLength);
  const style = read(fd,tables.readUInt32BE(styleIndex+8),64);
  const candidate = {file,offset,face,weight:style.readUInt16BE(4),italic:!!(style.readUInt16BE(62)&1)};
  const count = table.readUInt16BE(2), base = table.readUInt16BE(4);
  if (count > 4096 || count*12+6 > table.length) return;
  const aliases = new Set<string>();
  for (let i=6;i<6+count*12;i+=12) {
    const platform = table.readUInt16BE(i), field = table.readUInt16BE(i+6);
    const macRoman = platform === 1 && table.readUInt16BE(i+2) === 0;
    if ((!macRoman && platform !== 0 && platform !== 3) || (field !== 1 && field !== 16)) continue;
    const start = base+table.readUInt16BE(i+10), length = table.readUInt16BE(i+8);
    if (length > 512 || start+length > table.length) continue;
    const data = table.subarray(start,start+length);
    if (macRoman && data.some(byte=>byte>=128)) continue;
    const name = (macRoman ? data.toString('ascii') : readText.decode(data)).trim().toLowerCase();
    if (name) aliases.add(name);
  }
  for (const alias of aliases) {
    const list = entries.get(alias) ?? [];
    list.push(candidate);
    entries.set(alias,list);
  }
}

// Only enumerate fixed font roots. A family in the document is a lookup key,
// never a path. Keep only small name/style records until a face is actually used.
function index() {
  const roots = process.platform === 'darwin'
    ? ['/System/Library/Fonts','/Library/Fonts',join(homedir(),'Library/Fonts')]
    : process.platform === 'win32' ? [join(process.env.SystemRoot ?? 'C:\\Windows','Fonts')]
    : ['/usr/share/fonts','/usr/local/share/fonts',join(homedir(),'.local/share/fonts'),join(homedir(),'.fonts')];
  let remaining = 8192;
  function scan(root:string, depth:number) {
    if (depth > 6 || remaining <= 0) return;
    try {
      for (const item of readdirSync(root,{withFileTypes:true})) {
        if (--remaining < 0) break;
        const path = join(root,item.name);
        if (item.isDirectory()) { scan(path,depth+1); continue }
        if (!item.isFile() || !/\.(?:otf|ttf|ttc|otc)$/iu.test(item.name)) continue;
        let fd: number | undefined;
        try {
          fd = openSync(path,'r');
          const header = read(fd,0,12);
          if (header.toString('ascii',0,4) !== 'ttcf') identify(fd,path,0,0,header);
          else {
            const count = Math.min(128,header.readUInt32BE(8)), offsets = read(fd,12,count*4);
            for (let face=0;face<count;face++) identify(fd,path,offsets.readUInt32BE(face*4),face);
          }
        } catch { /* Unsupported or temporarily unavailable font. */ }
        finally { if (fd !== undefined) closeSync(fd); }
      }
    } catch { /* Optional system directory. */ }
  }
  for (const root of roots) scan(root,0);
  indexed = true;
}

export function localFont(family:string, variant:string):Result | undefined {
  if (!indexed) index();
  const matches = entries.get(family.trim().toLowerCase());
  if (!matches?.length) return;
  const italic = /italic/iu.test(variant), weight = /bold/iu.test(variant) ? 700 : 400;
  const cost = (c:Candidate) => Math.abs(c.weight-weight) + (c.italic === italic ? 0 : 1000);
  const selected = matches.reduce((best,c)=>cost(c)<cost(best)?c:best);
  const { file, face, offset } = selected;
  let fd: number | undefined;
  try {
    const stat = statSync(file);
    if (!stat.isFile() || stat.size > 256*1024*1024) return;
    const key = JSON.stringify([file,face,stat.ino,stat.size,stat.mtimeMs,stat.ctimeMs]);
    const previous = recent.get(key);
    if (previous) return previous;
    fd = openSync(file,'r');
    const header = directory(fd,offset), table = fontTable(header,'cmap');
    const covers = table && cmapCoverage(read(fd,table.offset,table.length));
    const sha = createHash('sha256'), buffer = Buffer.allocUnsafe(256*1024);
    for (let pos=0;pos<stat.size;) {
      const count = readSync(fd,buffer,0,Math.min(stat.size-pos,buffer.length),pos);
      if (!count) return;
      sha.update(buffer.subarray(0,count)); pos += count;
    }
    const after = fstatSync(fd);
    if (stat.size !== after.size || stat.mtimeMs !== after.mtimeMs || stat.ino !== after.ino) return;
    const result = { digest:sha.digest('hex'), face, weight:selected.weight, italic:selected.italic, covers };
    if (recent.size >= 32) {
    const first = recent.keys().next();
    if (!first.done) recent.delete(first.value);
  }
    recent.set(key,result);
    return result;
  } catch { return }
  finally { if (fd !== undefined) closeSync(fd); }
}
