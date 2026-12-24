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
import { object } from './fields.js';
// OOXML §17.6.12. A page uses the first applicable heading it contains, or
// the nearest preceding one in its section. Only explicitly numbered headings
// can supply a chapter. Footer, header and note paragraphs are never candidates.
type Fields=Record<string,unknown>;
const separators=new Map([['hyphen','‑'],['period','.'],['colon',':'],['emDash','—'],['enDash','–']]);

export function wordChapterNumbers(blocks:readonly Fields[],section:Fields,hidden?:ReadonlySet<number>) {
  const layout=object(section.pageLayout);
  const style=layout?.pageChapterStyle;
  if (typeof style!=='number'||!Number.isInteger(style)||style<1||style>9) return;
  const separator=separators.get(String(layout?.pageChapterSeparator??'hyphen'));
  if (!separator) return;
  const start=Number(section.startBlockIndex??0),end=Number(section.endBlockIndex??blocks.length);
  const byLevel=new Map<number,Map<string,string>>();
  for (let i=start;i<end;i++) {
    const b=blocks[i];
    if (!b||b.type!=='paragraph'||!b.id||hidden?.has(i)) continue;
    const ordinal=object(b.listMarker).chapterNumber;
    if (typeof ordinal!=='string'||!ordinal) continue;
    const level=Number(/^Heading([1-9])$/iu.exec(String(b.styleId))?.[1]??Number(b.outlineLevel)+1);
    if (!Number.isInteger(level)||level<1||level>style) continue;
    const entries=byLevel.get(level)??new Map<string,string>();
    entries.set(String(b.id),ordinal+separator);
    byLevel.set(level,entries);
  }
  if (!byLevel.size) return;
  const headings=byLevel.get(Math.max(...byLevel.keys()));
  if (!headings) return;
  return (ids:Iterable<string, void, void>,previous:string)=>{
    let current:string|undefined;
    for (const id of ids) {
      const prefix=headings.get(id);
      if (prefix) {
        current??=prefix;
        previous=prefix;
      }
    }
    return {current:current??previous,next:previous};
  };
}
