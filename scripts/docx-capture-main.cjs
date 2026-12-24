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
// Isolated Electron test entry. There is deliberately no reference to the
// native print function. Intercept before any application code is loaded.
const {app}=require('electron');
const assert=require('node:assert/strict');
assert.equal(process.env.MOKREW_DOCX_SCENARIO_ONLY,'1');
assert.ok(process.env.MOKREW_DOCX_SCENARIO.startsWith('coreJob'));
app.on('web-contents-created',(_event,contents)=>{
  Object.defineProperty(contents,'getPrintersAsync',{value:async()=>[],writable:false,configurable:false});
  Object.defineProperty(contents,'print',{writable:false,configurable:false,value(options,done){
    const code='window.__capturePrint('+JSON.stringify(options)+')';
    contents.executeJavaScript(code).then(result=>{
      // Simulate a successful first pass only in the manual duplex test.
      // No scenario has access to the physical printing implementation.
      if (process.env.MOKREW_DOCX_SCENARIO === 'coreJobT009' && result === true) done(true);
      else done(false,'Print job canceled');
    },e=>done(false,e.message));
  }});
  contents.on('did-finish-load',async()=>{
    console.error('Isolated DOCX print sink',contents.id,await contents.executeJavaScript('window.__isolatedPrintSink=true'));
  });
});
import(process.env.MOKREW_TEST_CAPTURE_ENTRY).catch(e=>{console.error(e);app.exit(1)});
