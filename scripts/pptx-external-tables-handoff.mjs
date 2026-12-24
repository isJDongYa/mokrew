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
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { strFromU8, unzipSync } from 'fflate';
import { changedParts, runHandoff } from './pptx-external-agent-roundtrip.mjs';

export const tablePhase = process.env.MOKREW_PPTX_TABLE_PHASE;
export const tableFile = 'pptx-28-native-table-valve-handover.pptx';
const saveAs = process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS === '1';
const diagram = { slideId:'256', shapeId:'6' };
const west = { ...diagram, cellId:'6:cell:1:1' };
export const newWidth = 1620000;
const initial = 1409700;
export function tableExpected(changed) {
  assert.ok(['A','B','C','verify'].includes(tablePhase));
  const wm = tablePhase === 'B' || tablePhase === 'verify';
  let text = 'WEST BAY';
  if (tablePhase !== 'A' || changed) text += ' ' + (wm ? '1' : '2') + '075' + Number(saveAs) + '1000000012345';
  if (tablePhase === 'C' && changed) text += ' 03';
  if (tablePhase === 'verify') text += '3';
  const width = tablePhase === 'A' || (tablePhase === 'B' && !changed) ? initial : newWidth;
  return { text, width };
}

function command() {
  if (tablePhase === 'B') return { kind:'presentation.setTableColumnWidth', ...diagram, columnId:'6:column:4', width:newWidth };
  return { kind:'presentation.setTableCellCharacters', ...west,
    replacements:[{ paragraphIndex:0, runIndex:0, expected:tableExpected(false).text, text:tableExpected(true).text }] };
}

export async function inspectTableHandoff(read,changed) {
  const { text, width } = tableExpected(changed);
  const { paragraphs } = await read({ scope:'text', ...west, detail:true });
  assert.deepEqual(paragraphs.items.map(p => p.text),[text,'Pressure isolated']);
  const tables = [];
  for (const [slideId,shapeId,widths,heights] of [
    ['256','6',[1676400,1619250,1695450,1285875,width],[542925,704850,657225,619125,638175]],
    ['258','6',[2933700],[581025]],
    ['258','7',[2479675,2479675,2479675],[552450,552450,552450]],
  ]) {
    const select = { scope:'table', slideId, shapeId };
    const grid = await read({ ...select, limit:100 });
    assert.equal(grid.rows,heights.length);
    assert.equal(grid.columns,widths.length);
    assert.equal(grid.cells.items.length,heights.length*widths.length);
    const cells = [];
    for (const item of grid.cells.items) {
      const { row,column,covered,ownerCellId } = item;
      if (row === 0 || column === 0 || item.id === west.cellId) {
        const { cell } = await read({ ...select, cellId:item.id, detail:true });
        assert.equal(cell.rowHeight,heights[row]);
        assert.equal(cell.columnWidth,widths[column]);
      }
      let owner = item.id;
      if (slideId === '256') {
        if (row === 0 && column === 2) owner = '6:cell:0:1';
        if (row === 4 && column === 0) owner = '6:cell:3:0';
        if ([1,2].includes(column) && [1,2].includes(row)) owner = west.cellId;
      }
      assert.equal(covered,item.id !== owner);
      assert.equal(ownerCellId,owner);
      cells.push([item.id,owner,item.text]);
    }
    tables.push({ slideId, shapeId, widths, heights, cells });
  }
  const groups = [];
  for (const [slideId,shapeId] of [['256','7'],['258','8']]) {
    const { shape } = await read({ scope:'shape', slideId, shapeId });
    assert.equal(shape.type,'group');
    assert.deepEqual(shape.bounds,{ x:8810625, y:1885950, width:2638425, height:1285875 });
    groups.push({slideId,shapeId,bounds:shape.bounds});
  }
  return { text,width,tables,groups };
}

export function tableParts(before,after,state) {
  const modified = changedParts(before,after);
  assert.deepEqual(modified,tablePhase === 'verify' ? [] : ['ppt/slides/slide1.xml']);
  const zip = unzipSync(after);
  const first = strFromU8(zip['ppt/slides/slide1.xml']);
  const links = strFromU8(zip['ppt/slides/_rels/slide1.xml.rels']);
  const url = 'https://example.org/valves/inspection-register';
  const link = (links.match(/<Relationship\b[^>]*>/gu) ?? []).find(item => item.includes('Target="'+url+'"'));
  assert.ok(link.includes('TargetMode="External"'));
  const id = link.match(/\bId="([^"]+)"/u)[1];
  assert.ok(first.includes('Pressure isolated'));
  assert.ok(first.includes('r:id="'+id+'"'));
  const headers = [...first.matchAll(/<a:gridCol w="([0-9]+)"/gu)].map(([,width]) => Number(width));
  assert.deepEqual(headers,state.tables[0].widths);
  return { modified,url,id };
}

if (process.argv[1] && pathToFileURL(resolve(process.argv[1])).href === import.meta.url) {
  await runHandoff(resolve(process.argv[2]),resolve(process.argv[3]),{
    inspect:inspectTableHandoff, command:tablePhase === 'verify' ? undefined : command,
    packageCheck:tableParts, saveAs,
  });
}
