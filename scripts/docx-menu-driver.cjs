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
// Read the actual application menu installed for the isolated DOCX window.
// Native actions are issued separately by the application's guarded AX driver.
const { nativeMenus }=require('./docx-menu-scenarios.cjs');
const { app, Menu, BrowserWindow }=require('electron');
const assert=require('node:assert/strict');
const {writeFileSync,renameSync}=require('node:fs');
const {join}=require('node:path');
const dir=process.env.MOKREW_CHECKLIST_SAVED;
assert.equal(process.env.MOKREW_DOCX_SCENARIO_ONLY,'1');
assert.ok(nativeMenus.has(process.env.MOKREW_DOCX_SCENARIO));
assert.equal(process.env.MOKREW_TEST_DESKTOP_VISIBLE,'1');
assert.ok(dir);
const path=name=>join(dir,'menu-'+name+'.json');
function items(menu,ancestors=[]){
  return menu?.items.flatMap(item=>item.submenu?
    items(item.submenu,[...ancestors,item.label]):[{item,route:[...ancestors,item.label]}])??[];
}
let last='', installed;
app.on('browser-window-created',(_event,owner)=>{
  owner.once('show',()=>{app.focus({steal:true});owner.focus()});
  const poll=setInterval(()=>{
    if(owner.isDestroyed()||BrowserWindow.getFocusedWindow()!==owner)return;
    const menu=Menu.getApplicationMenu();
    const list=items(menu);
    const payload=JSON.stringify(list.filter(({item})=>item.label||item.type==='separator').map(({item,route})=>({
      route,type:item.type,accelerator:item.accelerator,checked:item.checked,enabled:item.enabled,visible:item.visible,role:item.role,
    })));
    // A replacement can carry the same captions but a different command
    // generation. Invalidate any in-progress menu traversal in that case.
    if(menu!==installed||payload!==last){
      writeFileSync(path('swap'),payload);renameSync(path('swap'),path('items'));
      last=payload;installed=menu;
    }
  },80);
  owner.once('closed',()=>clearInterval(poll));
});
import(process.env.MOKREW_TEST_CAPTURE_ENTRY).catch(error=>{console.error(error);app.exit(1)});
