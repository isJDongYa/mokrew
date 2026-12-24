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
import { optionalField } from '@mokrew/contracts/field-values';
import { parsePptxDocument } from './document.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';

// A recovery is possible only when the complete local records are followed by
// a consistent (possibly partial) directory. No searching past corrupt data,
// guessing descriptors or re-encoding XML, relationships or signed streams.
function damaged(): never {
  throw new Error('无法确认演示文稿的部件完整，已停止恢复，原件未改动。');
}
export function recoverPptxDirectory(input:Uint8Array, signal?:AbortSignal) {
  signal?.throwIfAborted();
  if (input.length > 512 * 1024 * 1024) damaged();
  const bytes=Buffer.from(input.buffer,input.byteOffset,input.byteLength);
  const word=(n:number)=>bytes.readUInt16LE(n);
  const dword=(n:number)=>bytes.readUInt32LE(n);
  const records=new Map<number,{name:Buffer;header:Buffer}>();
  let offset=0;
  while(offset+30<=bytes.length && dword(offset)===0x04034b50){
    signal?.throwIfAborted();
    const flags=word(offset+6),method=word(offset+8),packed=dword(offset+18),size=dword(offset+22);
    const nameSize=word(offset+26),extra=word(offset+28);
    const data=offset+30+nameSize+extra;
    if (records.size>=20_000 || !nameSize || flags & ~0x0806 || (method!==0 && method!==8)
      || data+packed>bytes.length || size===0xffffffff || (method===0 && size!==packed)) damaged();
    const name=bytes.subarray(offset+30,offset+30+nameSize);
    const header=Buffer.alloc(46);
    header.writeUInt32LE(0x02014b50,0);
    header.writeUInt16LE(20,4);
    bytes.copy(header,6,offset+4,offset+28);
    header.writeUInt32LE(offset,42);
    records.set(offset,{name,header});
    offset=data+packed;
  }
  if (!records.size || offset+4>bytes.length || dword(offset)!==0x02014b50) damaged();
  const directoryOffset=offset,count=records.size;
  while(offset+46<=bytes.length && dword(offset)===0x02014b50){
    const local=dword(offset+42),entry=records.get(local);
    if (!entry || word(offset+34) || !bytes.subarray(offset+6,offset+30).equals(entry.header.subarray(6,30))) damaged();
    const nameEnd=offset+46+word(offset+28);
    if (nameEnd>bytes.length) break;
    if (!bytes.subarray(offset+46,nameEnd).equals(entry.name)) damaged();
    const next=nameEnd+word(offset+30)+word(offset+32);
    if (next>bytes.length) break;
    offset=next;
    records.delete(local);
  }
  const remainder=bytes.length-offset;
  if (remainder>=4 && dword(offset)===(records.size?0x02014b50:0x06054b50)){
    if (!records.size && remainder>=22) damaged();
    if (records.size && remainder>=30 && !Array.from(records.values()).some(e=>
      bytes.subarray(offset+6,offset+30).equals(e.header.subarray(6,30)))) damaged();
  } else if (remainder) {
    const prefix=Buffer.from(records.size?[80,75,1,2]:[80,75,5,6]);
    if (remainder>=4 || !bytes.subarray(offset).equals(prefix.subarray(0,remainder))) damaged();
  }
  const directory:Buffer[]=[];
  let size=offset-directoryOffset;
  for(const {name,header} of records.values()){
    directory.push(header,name);
    size+=header.length+name.length;
  }
  const end=Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50);
  end.writeUInt16LE(count,8);
  end.writeUInt16LE(count,10);
  end.writeUInt32LE(size,12);
  end.writeUInt32LE(directoryOffset,16);
  const restored=Buffer.concat([bytes.subarray(0,offset),...directory,end]);
  // The normal reader verifies CRCs, paths, limits and markup compatibility.
  // Require the stronger save-time checks even though no content was edited.
  const {ast,entries}=parsePptxDocument(restored,{...optionalField('signal', signal)});
  validatePptxPackageForSave(entries);
  signal?.throwIfAborted();
  return {bytes:restored,parts:entries.size,slides:ast.presentation.slides.length};
}
