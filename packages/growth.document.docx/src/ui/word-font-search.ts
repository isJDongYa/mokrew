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
import { isList } from '@mokrew/contracts/field-values';
// Search aliases are never emitted as the document's font family. Several
// platforms enumerate a Chinese typeface by its English family name only.
const names: [string,string][] = [
  ['SimSun','宋体'],['NSimSun','新宋体'],['SimHei','黑体'],['KaiTi','楷体'],['FangSong','仿宋'],
  ['Microsoft YaHei','微软雅黑'],['Microsoft JhengHei','微软正黑体'],['DengXian','等线'],
  ['PingFang SC','苹方简'],['PingFang TC','苹方繁'],['PingFang HK','苹方港'],
  ['Hiragino Sans GB','冬青黑体简体中文'],['Heiti SC','黑体简'],['Kaiti SC','楷体简'],['Songti SC','宋体简'],
  ['STFangsong','华文仿宋'],['STHeiti','华文黑体'],['STSong','华文宋体'],['STKaiti','华文楷体'],
  ['STZhongsong','华文中宋'],['STXihei','华文细黑'],['STLiti','华文隶书'],['STXingkai','华文行楷'],
  ['Noto Sans CJK SC','思源黑体'],['Noto Serif CJK SC','思源宋体'],['Source Han Sans SC','思源黑体'],
  ['Source Han Serif SC','思源宋体'],['DFKai-SB','标楷体'],['MingLiU','细明体'],['PMingLiU','新细明体'],
];
const latinKey = (s:string) => s.toLowerCase().replace(/[._\s-]+/gu,'');
const chineseNames = new Map(names.map(([family, chinese])=>[latinKey(family),chinese]));
const syllables = new Map<string,string>();
for (const pair of [
  '宋song','体體ti','楷kai','仿fang','黑hei','明ming','细細xi','新xin','华華hua','文wen','中zhong','软軟ruan',
  '微wei','雅ya','正zheng','等deng','线線xian','方fang','苹蘋ping','简簡jian','繁fan','港gang','东東dong',
  '冬dong','青qing','行xing','隶隸li','书書shu','源yuan','思si','标標biao','兰蘭lan','亭ting','大da','小xiao',
  '粗cu','圆圓yuan','幼you','轻輕qing','纤纖xian','长長chang','超chao','特te','准準zhun','常chang','规規gui',
  '经經jing','典dian','魏wei','娃wa','翩pian','柿shi','嘉jia','麗丽li','美mei','造zao','字zi','库庫ku',
  '光guang','灵靈ling','秀xiu','汉漢han','仪儀yi','锐銳rui','金jin','山shan','设設she','计計ji','有you',
  '限xian','印yin','刷shua','清qing','刻ke','北bei','京jing','公gong','文wen','阿a','里li','巴ba','普pu',
  '惠hui','悠you','手shou','写寫xie','报報bao','毛mao','笔筆bi','隽jun','数數shu','智zhi','能neng',
]) {
  const at = pair.search(/[a-z]/u);
  for (const han of pair.slice(0,at)) syllables.set(han,pair.slice(at));
}

export function fontSearchKeys(name:string):string[] {
  const normalized = latinKey(name);
  const cn = chineseNames.get(normalized) ?? normalized;
  const pinyin = [...cn].map(c=>syllables.get(c) ?? c);
  const keys = [normalized,cn,pinyin.join(''),pinyin.map(s=>s[0]).join('')];
  if (cn===normalized && /\p{Script=Han}/u.test(cn)) {
    for(const [english,local] of chineseNames) if(local===cn) keys.push(english);
  }
  return keys;
}

const storage = 'mokrew.docx.fonts.pinned';
export function readPinnedFonts():string[] {
  try {
    const stored:unknown=JSON.parse(localStorage.getItem(storage) ?? '[]');
    if(isList(stored)) return stored.filter((v):v is string=>typeof v==='string' && v.length>0 && v.length<=255);
  } catch { /* Profile storage is optional. */ }
  return [];
}
export function writePinnedFonts(names:string[]) {
  try { localStorage.setItem(storage,JSON.stringify(names)) } catch { /* Keep the current list usable. */ }
}
