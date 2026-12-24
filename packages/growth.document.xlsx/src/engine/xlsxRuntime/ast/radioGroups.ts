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
import { itemAt } from '@mokrew/contracts/field-values';
import type { parseXlsxObjectAnchor } from '../spreadsheet/objectAnchor.js';

type Anchor = ReturnType<typeof parseXlsxObjectAnchor>;
type Marker = Anchor['from'];
type Control = {
  kind:string; id:string; anchor?:Anchor; groupLink?:string; linkedCell?:string; ignoredLinkedCell?:string;
  firstButton?:boolean; readOnly?:boolean; groupControlId?:string; radioIndex?:number; radioLinkId?:string; groupIssue?:string;
};

// Compare the two native markers, including offsets inside the same cell.
// Screen zoom, frozen panes and rounding to device pixels do not affect membership.
function before(a:Marker,b:Marker) {
  return (a.column<b.column || a.column===b.column && a.columnOffset<=b.columnOffset)
    && (a.row<b.row || a.row===b.row && a.rowOffset<=b.rowOffset);
}

function block(control:Control,message:string) {
  control.readOnly=true;
  control.groupIssue=message;
}

// Run on the worksheet's own controls in source order before they are frozen.
// Only the link owner stores fmlaLink. Every member exposes its effective link.
export function projectRadioGroups(controls:Control[]) {
  const groups=controls.filter(c=>c.kind==='group' && c.anchor);
  const members=new Map<string|undefined,Control[]>();
  const ambiguous=new Set<string>();
  for(const radio of controls) {
    if(radio.kind!=='radio')continue;
    const box=radio.anchor;
    if(!box || !before(box.from,box.to)) {
      block(radio,'选项按钮的位置不明确，无法确定分组。');
      continue;
    }
    const enclosing=groups.filter(g=>g.anchor && before(g.anchor.from,box.from)&&before(box.to,g.anchor.to));
    const linked=enclosing.filter(g=>g.groupLink);
    const owners=linked.length?linked:enclosing;
    if(owners.length>1) {
      for(const owner of owners)ambiguous.add(owner.id);
      block(radio,'选项按钮被多个分组框完整包围，请先移到唯一的分组框内。');
      continue;
    }
    const owner=owners[0];
    if(owner)radio.groupControlId=owner.id;
    // An explicit group formula owns the return cell. Keep that binding
    // separate from the writable, indexed link of an ordinary radio group.
    if(owner?.groupLink) {
      if (radio.linkedCell === undefined) delete radio.ignoredLinkedCell;
      else radio.ignoredLinkedCell=radio.linkedCell;
      radio.linkedCell=owner.groupLink;
      block(radio,'此分组框已指定返回值，不能单独改写选项按钮。');
      continue;
    }
    const group=members.get(owner?.id)??[];
    group.push(radio);
    members.set(owner?.id,group);
  }
  for(const [owner,group] of members) {
    if(owner && ambiguous.has(owner)) {
      for(const radio of group)block(radio,'此分组含有归属不明确的选项按钮，请先分开重叠的分组框。');
      continue;
    }
    const first=group.filter(c=>c.firstButton);
    const links=group.filter(c=>c.linkedCell);
    if(first.length>1 || links.length>1) {
      for(const radio of group)block(radio,'同一分组内有多个首项或返回值来源，不能确定选项顺序和链接。');
      continue;
    }
    if(first[0] && first[0]!==group[0]) {
      group.splice(group.indexOf(first[0]),1);
      group.unshift(first[0]);
    }
    const link=links[0]??itemAt(group, 0);
    for(const [index,radio] of group.entries()) {
      radio.radioIndex=index+1;
      radio.radioLinkId=link.id;
      if (link.linkedCell === undefined) delete radio.linkedCell;
      else radio.linkedCell=link.linkedCell;
    }
  }
}
