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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type { GridEdit, PreviewSheet, SpreadsheetSnapshot, XlsxWorksheetHyperlinkModel } from '../spreadsheet/spreadsheetTypes.js';
import { posix } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { createXlsxNodeMeta, freezeXlsxTree, markXlsxNodeEdited } from '../ast/workbookAst.js';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { allocateXlsxHyperlinkId, planXlsxSetHyperlink } from '../spreadsheet/hyperlinkEditor.js';
import { classifyXlsxHyperlinkTarget } from '../spreadsheet/hyperlink.js';
import { projectWorksheetHyperlinks } from '../spreadsheet/cellPresentation.js';

// The immutable source still describes the original archive. The current
// relationship index also includes pending links, even before the first save.
function planRelationships(ast: SpreadsheetSnapshot, sheet: {partPath: string}, links: readonly XlsxWorksheetHyperlinkModel[], prior: XlsxWorksheetHyperlinkModel | undefined, target: string | undefined) {
  const index = ast.linkIndex ?? ast.source;
  const source = sheet.partPath;
  const part = posix.join(posix.dirname(source),'_rels',posix.basename(source)+'.rels');
  const owner = index.relationships.find(r=>r.resolved===source && r.source===ast.workbook.partPath);
  if (!owner) throw new Error('Missing XLSX worksheet relationship: '+source);
  const type = owner.type.replace(/\/worksheet$/u,'/hyperlink');
  let relationships = index.relationships;
  let parts = index.parts;
  let relationshipId: string | undefined;
  if (target !== undefined) {
    const local = relationships.filter(r=>r.source===source);
    relationshipId = local.find(r=>r.type===type && r.mode==='External' && r.target===target)?.id;
    if (!relationshipId) {
      relationshipId = allocateXlsxHyperlinkId(local.map(r=>r.id));
      relationships = [...relationships,Object.freeze({source,part,id:relationshipId,type,mode:'External',target,resolved:target})];
      if (!parts.some(p=>p.path===part)) {
        const meta=markXlsxNodeEdited(createXlsxNodeMeta('xlsx:part:'+part,part));
        parts = [...parts,Object.freeze({path:part,meta,representation:'xml-ast',incoming:0,declaration:'Default',
          contentType:'application/vnd.openxmlformats-package.relationships+xml'})].sort((a,b)=>a.path < b.path ? -1 : 1);
      }
    }
  }
  const old = prior?.relationshipId;
  if (old && old!==relationshipId && !links.some(link=>link.relationshipId===old)) {
    relationships=relationships.filter(r=>r.source!==source || r.id!==old);
    if (!relationships.some(r=>r.source===source)) parts=parts.filter(p=>p.path!==part);
  }
  const linkIndex = index.relationships === relationships ? ast.linkIndex :
    Object.freeze({parts:Object.freeze(parts),relationships:Object.freeze(relationships)});
  return {linkIndex,relationshipId};
}

export function projectGridLinks(view: PreviewSheet, sheet: {hyperlinks: readonly XlsxWorksheetHyperlinkModel[]}) {
  const hyperlinks = freezeXlsxTree(projectWorksheetHyperlinks(sheet.hyperlinks));
  const rows = view.rows.map(row=>{
    let changed=false;
    const cells=row.cells.map(cell=>{
      const match=hyperlinks.find(link=>cell.row>=link.startRow && cell.row<=link.endRow &&
        cell.column>=link.startColumn && cell.column<=link.endColumn);
      if (match===cell.hyperlink) return cell;
      changed=true;
      const {hyperlink,...rest}=cell;
      return Object.freeze(match ? {...rest,hyperlink:match} : rest);
    });
    return changed ? Object.freeze({...row,cells:Object.freeze(cells)}) : row;
  });
  return Object.freeze({...view,rows:Object.freeze(rows),hyperlinks});
}

export function editWorksheetHyperlink(ast: SpreadsheetSnapshot, command: Extract<GridEdit, {kind:'sheet.setHyperlink'|'sheet.deleteHyperlink'}>) {
  const sheet=ast.worksheets.get(command.sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error('XLSX worksheet was not found: '+command.sheetId);
  const remove=command.kind==='sheet.deleteHyperlink';
  const {range,target,location,tooltip,display}=remove
    ? {range:parseXlsxCellRangeReference(command.range)} : planXlsxSetHyperlink(sheet,command);
  const {reference,startCell,endCell}=range;
  const prior=sheet.hyperlinks.find(item=>item.reference===reference);
  const links=sheet.hyperlinks.filter(item=>item!==prior);
  const {linkIndex,relationshipId}=planRelationships(ast,sheet,links,prior,target);
  const after: XlsxWorksheetHyperlinkModel | undefined = remove ? undefined : Object.freeze({
    id:sheet.id+':hyperlink:'+reference,reference,startCell,endCell,kind:target ? 'external' : 'internal',
    ...(target && {target,...optionalField('relationshipId', relationshipId)}),...(location && {location}),
    ...(tooltip!==undefined && {tooltip}),...(display!==undefined && {display}),
    ...(target ? classifyXlsxHyperlinkTarget(target) : {activation:'allowed' as const}),
  });
  if (isDeepStrictEqual(prior,after)) return {ast,changed:false};
  if (after) {
    links.push(after);
    links.sort((left,right)=>{
      const a=parseXlsxCellRangeReference(left.reference), b=parseXlsxCellRangeReference(right.reference);
      return a.start.row-b.start.row || a.start.column-b.start.column;
    });
  }
  const worksheet=Object.freeze({...sheet,meta:markXlsxNodeEdited(sheet.meta),hyperlinks:Object.freeze(links)});
  const worksheets=new Map(ast.worksheets);
  worksheets.set(sheet.id,worksheet);
  const sheets=ast.preview.workbook.sheets.map(view=>view.id===sheet.id ? projectGridLinks(view,worksheet) : view);
  const preview=Object.freeze({...ast.preview,workbook:Object.freeze({...ast.preview.workbook,sheets:Object.freeze(sheets)})});
  const meta=markXlsxNodeEdited(ast.meta);
  const nodeId=sheet.meta.nodeId+':link:'+reference;
  const edit=Object.freeze(omitUndefined({kind:command.kind,sheetId:sheet.id,range:reference,target,location,tooltip,display}));
  const next: SpreadsheetSnapshot = Object.freeze({...ast,meta,workbook:Object.freeze({...ast.workbook,meta}),worksheets,...optionalField('linkIndex', linkIndex),preview,
    gridEdits:Object.freeze([...ast.gridEdits,edit]),dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,nodeId])])});
  return Object.freeze({ast:next,changed:true,changedNodeIds:Object.freeze([nodeId]),
    structuralChanges:freezeXlsxTree([{kind:'property',property:'hyperlink',nodeId,...optionalField('before', prior),...optionalField('after', after)}]),
    inverse:Object.freeze({kind:'xlsx.internal.restore',commandKind:command.kind})});
}
