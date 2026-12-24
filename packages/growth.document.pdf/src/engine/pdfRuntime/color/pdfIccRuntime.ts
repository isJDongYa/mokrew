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
import { createPdfCodec } from '../codec/pdfCodecs.js';
import type { PdfEnvironment } from '../pdfTypes.js';

type IccEnvironment = Pick<PdfEnvironment, 'requireById'>;
type Profile = Uint8Array;
type IccColor = [number, number, number];
const byte = (value: number) => Math.max(0, Math.min(255, Math.round(value * 255)));
const intentNumbers: Record<string, number> = {
    Perceptual: 0, RelativeColorimetric: 1, Saturation: 2, AbsoluteColorimetric: 3,
};
type Transform = ReturnType<typeof createPdfCodec>['rgb'];
const runtimes = new WeakMap<IccEnvironment, WeakMap<Profile, Map<number, Transform | null>>>();

function selectIntentTable(profile: Profile, index: number): Profile {
    if (index===0 || profile.length<132) return profile;
    const table=new DataView(profile.buffer,profile.byteOffset,profile.byteLength);
    const count=table.getUint32(128);
    if (count>(profile.length-132)/12) return profile;
    const toPcs=0x41324230;
    const requested=toPcs + (index===3 ? 1 : index);
    let defaultTag=-1;
    let selectedTag=-1;
    for(let i=0;i<count;i++){
        const offset=132+i*12;
        const name=table.getUint32(offset);
        if (name===toPcs) defaultTag=offset;
        else if (name===requested) selectedTag=offset;
    }
    if (defaultTag<0 || selectedTag<0) return profile;
    const start=table.getUint32(selectedTag+4);
    const size=table.getUint32(selectedTag+8);
    if (start<132+count*12 || size<8 || start+size>profile.length) return profile;
    // QCMS selects A2B0. Redirect that entry in a private transform input only.
    const working=Uint8Array.from(profile);
    const tags=new DataView(working.buffer);
    tags.setUint32(defaultTag+4,start);
    tags.setUint32(defaultTag+8,size);
    return working;
}
export function transformPdfIccColor(environment: IccEnvironment | undefined, profile: Profile, components: number,
    values: number[], intent: string): IccColor | null {
    if (!environment || ![1, 3, 4].includes(components) || profile.length < 132 || profile.length > 16 * 1024 * 1024) return null;
    let profiles = runtimes.get(environment);
    if (!profiles) {
        profiles = new WeakMap<Profile, Map<number, Transform | null>>();
        runtimes.set(environment, profiles);
    }
    let transforms = profiles.get(profile);
    if (!transforms) {
        transforms = new Map<number, Transform | null>();
        profiles.set(profile, transforms);
    }
    const selected = Object.hasOwn(intentNumbers, intent) ? intentNumbers[intent] ?? 1 : 1;
    const key = components * 4 + selected;
    try {
        let convert = transforms.get(key);
        if (convert === undefined) {
            const codec = createPdfCodec(selectIntentTable(profile, selected));
            convert = codec.profile(components, selected) ? codec.rgb : null;
            transforms.set(key, convert);
        }
        if (!convert) return null;
        const rgb = convert(byte(values[0] ?? 0), byte(values[1] ?? 0), byte(values[2] ?? 0), byte(values[3] ?? 0));
        return [(rgb >>> 16) / 255, ((rgb >>> 8) & 255) / 255, (rgb & 255) / 255];
    } catch {
        transforms.set(key, null);
        return null;
    }
}
