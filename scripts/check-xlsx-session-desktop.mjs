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
import { workbookFiles } from './xlsx-revision-files.mjs';
import assert from 'node:assert/strict';
import { checkSessionDesktop } from './check-document-session-desktop.mjs';

export const sessionFixtures=[workbookFiles.X417];
export async function checkSession417(ctx) {
  const {until,evaluate,ui,gridValue,pressEnter}=ctx;
  await checkSessionDesktop(ctx,{
    name:workbookFiles.X417,surface:'.worksheet-grid:not([hidden])',initial:417,changed:4172,
    async show(expected) {
      await gridValue('Data','A1',String(expected));
      await gridValue('Data','B1',String(expected+1));
      await gridValue('Data','C1',String((expected+1)*2));
    },
    async query(read) {
      const sheetId=(await read({})).content.xlsx.items.find(s=>s.name==='Data').id;
      const query=cell=>read({xlsx:{scope:'cell',sheetId,cell}});
      const reply=await query('A1');
      const dependent=await query('B1'),terminal=await query('C1');
      assert.equal(reply.document.revision,terminal.document.revision);
      assert.equal(reply.document.revision,dependent.document.revision);
      const value=reply.content.xlsx.cell.value;
      assert.equal(dependent.content.xlsx.cell.value,value+1);
      assert.equal(terminal.content.xlsx.cell.value,(value+1)*2);
      assert.equal(dependent.content.xlsx.cell.formula.text,'A1+1');
      assert.equal(terminal.content.xlsx.cell.formula.text,'B1*2');
      return {value,reply,sheetId,dependent,terminal};
    },
    async manual() {
      await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'enable editing');
      await pressEnter('.worksheet-formula > input:first-child','A1');
      await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==="A1"'),'select A1');
      await pressEnter('.worksheet-formula-input','4172');
    },
    agent:({sheetId})=>({kind:'sheet.setCell',sheet:sheetId,cell:'A1',value:4172}),
    compare:(a,b)=>assert.deepEqual(a.dependent.content.xlsx.cell.formula,b.dependent.content.xlsx.cell.formula),
  });
}
