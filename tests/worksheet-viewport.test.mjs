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
import test from 'node:test';
import { stepSplitEdge, splitEdge } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/ui/sheet-split.js';
import { worksheetScreen, worksheetScreenAxes, worksheetSplitAt, worksheetPanes } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/ui/sheet-screen.js';

test('worksheet split coordinates on a scaled grid round-trip through document twips', () => {
  const ruler = {scale:.9, digitWidth:7, minimumHeight:18};
  const layout = {defaultRowHeight:15, defaultColumnWidth:12, rows:[{row:2,height:28.6}]};
  for (const mac of [true,false]) {
    const screen = worksheetScreen(layout,{ruler},mac);
    const axes = worksheetScreenAxes(screen);
    const pane = {state:'split', activePane:'bottomRight', topLeftCell:'C5', ...worksheetSplitAt(screen,5,3,false)};
    const split = worksheetPanes({pane},axes,screen.scale);
    assert.ok(Math.abs(axes.columns.offset(3)-split.x)<.05);
    assert.ok(Math.abs(axes.rows.offset(5)-split.y)<.05);
    assert.equal(split.panes.length,4);
    assert.equal(split.activePane.row,5);
    assert.equal(split.activePane.column,3);
    const resized = worksheetPanes({pane:{...pane,xSplit:pane.xSplit+65*15}},axes,screen.scale);
    assert.ok(Math.abs((resized.x-split.x)*screen.scale-65)<1e-8);
    const frozen = worksheetPanes({pane:{state:'frozen',xSplit:2,ySplit:4}},axes,screen.scale);
    assert.equal(frozen.panes.length,1);
  }
});

test('a late split selection release follows the actual pointer timestamps, including a skipped frame', () => {
  const edge = splitEdge();
  assert.deepEqual(stepSplitEdge(edge,-1,50,false,100),{offset:100,count:1});
  assert.deepEqual(stepSplitEdge(edge,-1,315,false,80),{offset:80,count:1});
  assert.equal(stepSplitEdge(edge,-1,315,false,60),undefined);
  assert.deepEqual(stepSplitEdge(edge,-1,660,false,60),{offset:60,count:2});
  assert.deepEqual(stepSplitEdge(edge,-1,335,false,20),{offset:100,count:2});
});

test('split selection resets the delay on reentry and honours the initial rightward delay', () => {
  const edge = splitEdge();
  assert.equal(stepSplitEdge(edge,1,50,true,0),undefined);
  assert.equal(stepSplitEdge(edge,1,489,true,0),undefined);
  assert.deepEqual(stepSplitEdge(edge,1,490,true,0),{offset:0,count:1});
  assert.deepEqual(stepSplitEdge(edge,1,250,true,80),{offset:0,count:0});
  assert.equal(stepSplitEdge(edge,0,502,true,0),undefined);
  assert.deepEqual(stepSplitEdge(edge,-1,503,true,240),{offset:240,count:1});
  assert.equal(stepSplitEdge(edge,-1,570,true,160),undefined);
});
