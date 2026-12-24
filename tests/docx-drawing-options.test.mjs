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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {groupDrawingOptions} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/wordDrawingOptions.js';
import {OOXML_NAMESPACE as ns} from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/namespaces.js';
import {parseOoxmlXml} from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/xmlAst.js';

for (const [family,wp,drawing] of [
  ['Strict',ns.strictWordprocessingDrawing,ns.strictDrawingml],
  ['Transitional',ns.wordprocessingDrawing,ns.drawingml],
]) {
  test(family + ' drawing options read Word shape children using the owning vocabulary',()=>{
    const [group]=parseOoxmlXml(`<x:wgp xmlns:x="${wp}" xmlns:g="${drawing}" xmlns:alt="urn:other">
      <x:wsp>
        <alt:cNvPr id="740"/>
        <x:cNvPr id="8" name="First"/>
        <x:txbx id="5"><x:txbxContent/></x:txbx>
        <x:bodyPr anchor="ctr"/>
      </x:wsp>
      <x:wsp>
        <x:cNvPr id="9" name="Second"/>
        <g:linkedTxbx id="30" seq="3"/>
        <x:linkedTxbx id="5" seq="1"/>
      </x:wsp>
    </x:wgp>`).children;
    const options=groupDrawingOptions(group);
    const values=new Map(options.map(option=>[option.key,option.value]));
    assert.equal(values.get('wgp.wsp[0].cNvPr[0]@id'),'8');
    assert.equal(values.get('wgp.wsp[0].txbx[0]@id'),'5');
    assert.equal(values.get('wgp.wsp[0].bodyPr[0]@anchor'),'ctr');
    assert.equal(values.get('wgp.wsp[1].linkedTxbx[0]@id'),'5');
    assert.equal(values.get('wgp.wsp[1].linkedTxbx[0]@seq'),'1');
    assert.ok(!values.has('wgp.wsp[1].linkedTxbx[1]@id'));
    assert.ok(options.every(option=>option.readOnly));
  });
}
