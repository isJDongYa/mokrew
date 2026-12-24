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
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';

export const source='pdf-87-native-replacement-font.pdf';
export const targets=[
  {key:'arabic',text:'سلام 123',again:'سلام 12',select:[5,8,'123'],ranges:[[0,1],[1,2],[2,3],[3,4],[4,5],[5,6],[6,7],[7,8]],
    family:'noto-sans-arabic',file:'NotoSansArabic_400Regular.ttf',version:'0.4.3',
    sha:'252629ca0e87b6233851249b8cbf7b43445211a8caf199f1b306a19202251508'},
  {key:'devanagari',text:'किताब',again:'किता',select:[0,1,'कि'],ranges:[[0,2],[2,4],[4,5]],
    family:'noto-sans-devanagari',file:'NotoSansDevanagari_400Regular.ttf',version:'0.4.2',
    sha:'30f20b135b2b7b8c370ea30dd8c88f5174c1209f0373534ad4c814717f375b9e'},
  {key:'latin',text:'Cafe\u0301',again:'Fe\u0301',select:[4,5,'e\u0301'],ranges:[[0,1],[1,2],[2,3],[3,5]],
    family:'noto-sans',file:'NotoSans_400Regular.ttf',version:'0.4.2',
    sha:'fe8c022f48d8dd29f17b744d16f9346f4357e16f7d4f7be58b000ae7c291b614'},
];
export function material({family,file,version,sha}){
  const root=join(process.env.MOKREW_PDF_SHAPING_FONTS,family);
  assert.equal(JSON.parse(readFileSync(join(root,'package.json'))).version,version);
  const data=readFileSync(join(root,'400Regular',file));
  assert.equal(createHash('sha256').update(data).digest('hex'),sha);
  return data;
}
