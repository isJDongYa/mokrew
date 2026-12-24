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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
// Matroska/WebM presentation timestamps and named chapters, RFC 9559 §§ 11, 20.
// Only read timing metadata. The browser decodes the media payload.
type Element = { id: number; start: number; end: number };
type Integer = { width: number; value: number; unknown: boolean };
type Timeline = { frames?: number[]; chapters?: Map<string, number>; duration?: number };

const identifiers = {
    header: 0x1a45dfa3, docType: 0x4282, segment: 0x18538067, info: 0x1549a966, scale: 0x2ad7b1, duration: 0x4489,
    tracks: 0x1654ae6b, track: 0xae, trackType: 0x83, trackNumber: 0xd7, trackEnabled: 0xb9, trackScale: 0x23314f,
    trackOffset: 0x537f, codecDelay: 0x56aa, cluster: 0x1f43b675, clusterTime: 0xe7,
    simpleBlock: 0xa3, blockGroup: 0xa0, block: 0xa1, chapters: 0x1043a770, edition: 0x45b9, editionDefault: 0x45db,
    editionOrdered: 0x45dd, chapter: 0xb6, chapterStart: 0x91, chapterHidden: 0x98, chapterEnabled: 0x4598,
    chapterSegment: 0x6e67, chapterDisplay: 0x80, chapterName: 0x85,
} as const;

function variableInteger(bytes: Buffer, offset: number, end: number, keepMarker = false): Integer | undefined {
    if (offset >= end) return;
    const head = itemAt(bytes, offset);
    if (!head) return;
    const width = Math.clz32(head) - 23;
    if (width + offset > end || keepMarker && width > 4) return;
    const mask = (1 << (8 - width)) - 1;
    let value = keepMarker ? head : head & mask;
    let unknown = !keepMarker && value === mask;
    for (let i = 1; i < width; i++) {
        const byte = itemAt(bytes, offset + i);
        value = value * 256 + byte;
        unknown = unknown && byte === 255;
    }
    return unknown || Number.isSafeInteger(value) ? { width, value, unknown } : undefined;
}

export function readPdfWebmTimeline(bytes: Buffer): Timeline | undefined {
    let budget = 150_000;
    function elements(start: number, end: number): Element[] | undefined {
        const result: Element[] = [];
        while (start < end) {
            if (--budget < 0) return;
            const marker=variableInteger(bytes,start,end,true);
            if (!marker) return;
            const size=variableInteger(bytes,start+marker.width,end);
            if (!size || size.unknown && marker.value!==identifiers.segment) return;
            const payload=start+marker.width+size.width;
            const limit=size.unknown ? end : payload+size.value;
            if (limit>end) return;
            result.push({id:marker.value,start:payload,end:limit});
            start=limit;
        }
        return result;
    }
    const children=(entry?:Element)=>entry && elements(entry.start,entry.end);
    const uint=(entry?:Element)=>{
        if (!entry || entry.end-entry.start>8) return;
        let value=0;
        for (let i=entry.start;i<entry.end;i++) value=value*256+itemAt(bytes, i);
        return Number.isSafeInteger(value) ? value : undefined;
    };
    const float=(entry?:Element)=>{
        if (!entry) return;
        const length=entry.end-entry.start;
        return length===8 ? bytes.readDoubleBE(entry.start) : length===4 ? bytes.readFloatBE(entry.start) : undefined;
    };
    const string=(entry?:Element)=>entry && entry.end-entry.start<=4096 ? bytes.toString('utf8',entry.start,entry.end) : undefined;
    const i=identifiers;
    const file=elements(0,bytes.length);
    const header=children(file?.find(item=>item.id===i.header));
    if (string(header?.find(item=>item.id===i.docType))!=='webm') return;
    const segment=children(file?.find(item=>item.id===i.segment));
    if (!segment) return;
    const info=children(segment.find(item=>item.id===i.info));
    const scale=(uint(info?.find(item=>item.id===i.scale)) ?? 1_000_000)/1e9;
    if (!(scale>0)) return;
    const ticks=float(info?.find(item=>item.id===i.duration));
    const duration=ticks!==undefined && Number.isFinite(ticks) && ticks>0 ? ticks*scale : undefined;

    const trackEntries=children(segment.find(item=>item.id===i.tracks)) ?? [];
    const videoTracks=trackEntries.filter(item=>item.id===i.track).map(children)
        .filter(track=>uint(track?.find(item=>item.id===i.trackType))===1 && uint(track?.find(item=>item.id===i.trackEnabled))!==0);
    const [video]=videoTracks;
    const track = videoTracks.length===1 && video?.every(item=>![i.trackScale,i.trackOffset,i.codecDelay].some(id=>id===item.id))
        ? uint(video.find(item=>item.id===i.trackNumber)) : undefined;
    const frames=track && readFrames(track);

    function readFrames(track: number) {
        const checked:number[]=[];
        for (const cluster of (segment ?? []).filter(item=>item.id===i.cluster)) {
            const blocks=children(cluster);
            const timestamp=uint(blocks?.find(item=>item.id===i.clusterTime));
            if (!blocks || timestamp===undefined) return;
            for (const item of blocks) {
                const block=item.id===i.simpleBlock ? item : item.id===i.blockGroup ? children(item)?.find(entry=>entry.id===i.block) : undefined;
                if (!block) continue;
                const number=variableInteger(bytes,block.start,block.end);
                if (!number || number.unknown) return;
                if (number.value!==track) continue;
                const time=block.start+number.width;
                if (time+3>=block.end) return;
                const flags=itemAt(bytes, time+2);
                if (flags&6) return; // Laced timings require the individual frame durations.
                if (flags&8) continue;
                const presentation=(timestamp+bytes.readInt16BE(time))*scale;
                if (presentation<0 || !Number.isFinite(presentation)) return;
                checked.push(presentation);
            }
        }
        checked.sort((a,b)=>a-b);
        if (checked.length && checked.every((time,index)=>index===0 || time>itemAt(checked, index-1))) return checked;
        return undefined;
    }

    const section=segment.find(item=>item.id===i.chapters);
    const editions=children(section)?.filter(item=>item.id===i.edition).map(children) ?? [];
    const edition=editions.find(entry=>uint(entry?.find(item=>item.id===i.editionDefault))===1) ?? editions[0];
    const chapters = section===undefined || edition && uint(edition.find(item=>item.id===i.editionOrdered))!==1
        ? new Map<string,number>() : undefined;
    const duplicates=new Set<string>();
    function readChapters(edition:Element[],depth:number) {
        if (depth>12 || !chapters) return;
        for (const chapter of edition.filter(item=>item.id===i.chapter)) {
            const nodes=children(chapter);
            if (!nodes || nodes.some(item=>item.id===i.chapterSegment) || uint(nodes.find(item=>item.id===i.chapterEnabled))===0) continue;
            const start=uint(nodes.find(item=>item.id===i.chapterStart));
            if (start!==undefined && uint(nodes.find(item=>item.id===i.chapterHidden))!==1) {
                for (const display of nodes.filter(item=>item.id===i.chapterDisplay)) {
                    const label=string(children(display)?.find(item=>item.id===i.chapterName));
                    if (!label || duplicates.has(label)) continue;
                    const time=start/1e9;
                    if (!chapters.has(label) || chapters.get(label)===time) chapters.set(label,time);
                    else { chapters.delete(label); duplicates.add(label); }
                }
            }
            readChapters(nodes,depth+1);
        }
    }
    if (edition) readChapters(edition,0);
    return omitUndefined({frames:frames || undefined,chapters,duration});
}
