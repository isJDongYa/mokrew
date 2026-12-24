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
// Read only bounded container metadata, never codecs, URLs or temporary files.
// Return milliseconds in the original media timeline (before p14:trim).
import { itemAt } from '@mokrew/contracts/field-values';
export function pptxMediaDuration(bytes:Uint8Array):number|undefined {
  const data=Buffer.from(bytes.buffer,bytes.byteOffset,bytes.byteLength);
  if (data.length<12) return;
  const kind=data.toString('ascii',0,4);
  const duration=kind==='RIFF' && data.toString('ascii',8,12)==='WAVE' ? wave(data)
    : data.toString('ascii',4,8)==='ftyp' ? movie(data)
    : data.readUInt32BE(0)===0x1a45dfa3 ? webm(data)
    : kind==='OggS' ? ogg(data) : kind.startsWith('ID3') || data[0]===255 ? mpeg(data) : undefined;
  return duration!==undefined && Number.isFinite(duration) && duration>0 ? duration : undefined;
}

function wave(data:Buffer) {
  const end=8+data.readUInt32LE(4);
  if (end>data.length) return;
  let rate=0, size=0;
  for (let at=12,budget=4096;at+8<=end && budget--; ) {
    const tag=data.toString('ascii',at,at+4), len=data.readUInt32LE(at+4);
    at+=8;
    if (at+len>end) return;
    if (tag==='fmt ' && len>=16) {
      if (![1,3].includes(data.readUInt16LE(at))) return;
      rate=data.readUInt32LE(at+8);
      if (rate!==data.readUInt32LE(at+4)*data.readUInt16LE(at+12)) return;
    }
    if (tag==='data') size+=len;
    at+=len+(len%2);
  }
  return size*1000/rate;
}

function movie(data:Buffer) {
  function box(tag:string,start:number,end:number) {
    for (let at=start,budget=4096;at+8<=end && budget--; ) {
      const value=data.readUInt32BE(at);
      const size=value===1 ? 16 : 8;
      if (at+size>end) return;
      const length=value===1 ? Number(data.readBigUInt64BE(at+8)) : value || end-at;
      if (length<size || length>end-at) return;
      if (data.toString('ascii',at+4,at+8)===tag) return {start:at+size,end:at+length};
      at+=length;
    }
    return undefined;
  }
  const moov=box('moov',0,data.length);
  const header=moov && box('mvhd',moov.start,moov.end);
  if (!header) return;
  const version=data[header.start];
  if (version!==0 && version!==1) return;
  const offset=header.start+(version===0 ? 12 : 20);
  if (offset+(version===0 ? 8 : 12)>header.end) return;
  const scale=data.readUInt32BE(offset);
  const duration=version===0 ? data.readUInt32BE(offset+4) : Number(data.readBigUInt64BE(offset+4));
  if (!Number.isSafeInteger(duration) || version===0 && duration===0xffffffff) return;
  return duration*1000/scale;
}

function webm(data:Buffer) {
  function read(at:number,end:number,id=false) {
    if (at>=end || !data[at]) return;
    const width=Math.clz32(data[at])-23;
    if (at+width>end || id && width>4) return;
    const mask=255>>width;
    let value=id ? data[at] : data[at] & mask;
    let unknown=!id && value===mask;
    for(let i=1;i<width;i++) {
      value=value*256+itemAt(data, at+i);
      if(data[at+i]!==255) unknown=false;
    }
    if (!unknown && !Number.isSafeInteger(value)) return;
    return {value,unknown,next:at+width};
  }
  function find(tag:number,start:number,end:number) {
    for(let at=start,budget=4096;at<end && budget--;) {
      const id=read(at,end,true);
      const size=id && read(id.next,end);
      if (!id||!size||size.unknown&&id.value!==0x18538067) return;
      const stop=size.unknown ? end : size.next+size.value;
      if (stop>end) return;
      if (id.value===tag) return {start:size.next,end:stop};
      at=stop;
    }
    return undefined;
  }
  const seg=find(0x18538067,0,data.length);
  const info=seg && find(0x1549a966,seg.start,seg.end);
  if(!info)return;
  const scale=find(0x2ad7b1,info.start,info.end);
  const ticks=find(0x4489,info.start,info.end);
  if(!ticks || scale && (scale.end<=scale.start || scale.end-scale.start>6))return;
  const unit=scale ? data.readUIntBE(scale.start,scale.end-scale.start) : 1e6;
  const size=ticks.end-ticks.start;
  if(size!==4 && size!==8)return;
  return (size===8?data.readDoubleBE(ticks.start):data.readFloatBE(ticks.start))*unit/1e6;
}

// Each MP3 frame contributes the same number of samples even when its bit
// rate changes. Skip the optional ID3 tags and non-playing Xing/Info frame.
function mpeg(data:Buffer) {
  let at=0, end=data.length;
  if(data.toString('latin1',0,3)==='ID3') {
    for(let i=6;i<10;i++) if (itemAt(data, i)>=128) return;
    at=10+(itemAt(data, 6)<<21)+(itemAt(data, 7)<<14)+(itemAt(data, 8)<<7)+itemAt(data, 9);
    if(data[3]===4 && (itemAt(data, 5) & 16)) at+=10;
  }
  if(end>=128 && data.toString('latin1',end-128,end-125)==='TAG') end-=128;
  const rates=[44100,48000,32000];
  const mpeg1=[0,32,40,48,56,64,80,96,112,128,160,192,224,256,320];
  const mpeg2=[0,8,16,24,32,40,48,56,64,80,96,112,128,144,160];
  let rate=0, samples=0, padding=0;
  for(let budget=10_000_000;at+4<=end && budget--;) {
    const header=data.readUInt32BE(at);
    const version=(header>>>19)&3;
    const base=rates[(header>>>10)&3];
    const bitrate=(version===3?mpeg1:mpeg2)[(header>>>12)&15];
    if(header>>>21!==2047 || version===1 || ((header>>>17)&3)!==1 || !base || !bitrate) return;
    const hz=base/(version===3 ? 1 : version===2 ? 2 : 4);
    const count=version===3 ? 1152 : 576;
    const next=at+Math.floor(count*125*bitrate/hz)+((header>>>9)&1);
    if (next>end || rate && hz!==rate) return;
    if(!rate) {
      rate=hz;
      const mono=((header>>>6)&3)===3;
      const xing=at+4+(version===3 ? mono ? 17 : 32 : mono ? 9 : 17);
      if(xing+8<=next && ['Info','Xing'].includes(data.toString('latin1',xing,xing+4))) {
        const flags=data.readUInt32BE(xing+4);
        const info=xing+8+((flags&1)?4:0)+((flags&2)?4:0)+((flags&4)?100:0)+((flags&8)?4:0);
        if(info+24<=next && ['LAME','Lavc','Lavf'].includes(data.toString('latin1',info,info+4))) {
          const delay=data.readUIntBE(info+21,3);
          padding=(delay>>>12)+(delay&4095);
        }
        at=next;
        continue;
      }
    }
    samples+=count;
    at=next;
  }
  if (at===end && rate) return (samples-padding)*1000/rate;
  return undefined;
}

// Ogg multiplexes logical streams. Use their final granule positions rather
// than byte rate. Chained streams need a separate timeline, so fail closed.
function ogg(data:Buffer) {
  const tracks=new Map<number,{rate:number, skip:number, shift?:number, duration?:number, seq:number}>();
  let at=0;
  for(let budget=1_000_000;at+27<=data.length && budget--;) {
    if(data.readUInt32BE(at)!==0x4f676753 || data[at+4]!==0) return;
    const flags=itemAt(data, at+5), id=data.readUInt32LE(at+14), seq=data.readUInt32LE(at+18);
    const body=at+27+itemAt(data, at+26);
    if(body>data.length) return;
    let end=body;
    for(let i=at+27;i<body;i++) end+=itemAt(data, i);
    if(end>data.length) return;
    if(flags&2) {
      if(seq || tracks.size>=32 || tracks.has(id) || [...tracks.values()].some(t=>t.duration!==undefined)) return;
      const packet=data.subarray(body,end);
      if(packet.length>=19 && packet.toString('latin1',0,8)==='OpusHead') {
        tracks.set(id,{seq,rate:48000,skip:packet.readUInt16LE(10)});
      } else if(packet.length>=30 && packet[0]===1 && packet.toString('latin1',1,7)==='vorbis') {
        tracks.set(id,{seq,rate:packet.readUInt32LE(12),skip:0});
      } else if(packet.length>=42 && packet[0]===128 && packet.toString('latin1',1,7)==='theora') {
        const rate=packet.readUInt32BE(22)/packet.readUInt32BE(26);
        const shift=(packet.readUInt16BE(40)>>>5)&31;
        const skip=packet.readUIntBE(7,3)<0x030201 ? -1 : 0;
        tracks.set(id,{seq,rate,shift,skip});
      } else return;
    }
    const track=tracks.get(id);
    if(!track || track.duration!==undefined || !Number.isFinite(track.rate) || !track.rate || track.seq++!==seq) return;
    if(flags&4) {
      const granule=Number(data.readBigInt64LE(at+6));
      if(granule<0 || !Number.isSafeInteger(granule)) return;
      const step=2**(track.shift??0);
      track.duration=(Math.floor(granule/step)+granule%step-track.skip)*1000/track.rate;
    }
    at=end;
  }
  if (at===data.length) return Math.max(...[...tracks.values()].map(t=>t.duration??NaN));
  return undefined;
}
