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
import {test} from 'node:test';
import {OOXML_NAMESPACE, getOoxmlAttribute, setOoxmlAttribute, ooxmlElement, ooxmlName}
  from '../packages/document/dist/opc/ooxml/index.js';
import {readWordPictureStyle, writeWordPictureStyle}
  from '../packages/growth.document.docx/dist/engine/docxRuntime/wordPictures.js';

for (const strict of [false,true]) {
  test('DOCX picture opacity, independent adjustments and reset ('+(strict?'strict':'transitional')+')',()=>{
    const drawing=strict?OOXML_NAMESPACE.strictDrawingml:OOXML_NAMESPACE.drawingml;
    const picture=strict?OOXML_NAMESPACE.strictPicture:OOXML_NAMESPACE.picture;
    const draw=name=>ooxmlElement(ooxmlName('a',name,drawing));
    const pic=name=>ooxmlElement(ooxmlName('pic',name,picture));
    const target={blip:draw('blip'),picture:pic('pic')};
    const properties=pic('spPr');
    target.picture.children.push(properties);
    const extension=draw('extLst');
    target.blip.children.push(extension);
    const write=values=>writeWordPictureStyle(target,values);
    const read=()=>readWordPictureStyle(target);
    const alpha=()=>target.blip.children.filter(node=>node.name.localName==='alphaModFix');
    const amount=()=>getOoxmlAttribute(alpha()[0],'','amt');
    write({transparency:37.5});
    assert.deepEqual(read(),{transparency:37.5});
    assert.equal(amount(),strict?'62.5%':'62500');
    assert.equal(target.blip.children.at(-1),extension);
    const style={brightness:15,contrast:-10,borderWidth:1.5,borderColor:'AE3210',effect:'shadow',grayscale:true};
    write(style);
    // The diagonal offset is three points on both axes, stored as whole EMUs.
    const other={...style,shadowAngle:45,shadowDistance:Math.round(Math.hypot(3,3)*12700)/12700,
      shadowBlur:4,rotateShadow:true};
    assert.deepEqual(read(),{...other,transparency:37.5});
    for (const transparency of [100,99.999,.001,6.154]) {
      write({transparency});
      assert.equal(alpha().length,1);
      assert.deepEqual(read(),{...other,transparency});
      assert.equal(target.blip.children.at(-1),extension);
    }
    for (const invalid of [-1,100.01,null,'bad',Infinity,NaN]) {
      assert.throws(()=>write({transparency:invalid}),/Invalid picture transparency/u);
      assert.deepEqual(read(),{...other,transparency:6.154});
    }
    write({transparency:0});
    assert.deepEqual(read(),other);
    assert.equal(alpha().length,0);
    write({borderWidth:0,effect:'none',grayscale:false,brightness:0,contrast:0});
    assert.equal(read(),undefined);
    assert.deepEqual(target.blip.children,[extension]);
    const authored=draw('alphaModFix');
    target.blip.children.unshift(authored);
    assert.equal(read(),undefined);
    setOoxmlAttribute(authored,ooxmlName('','amt',''),strict?'49.5%':'49500');
    assert.deepEqual(read(),{transparency:50.5});
    write({brightness:20,contrast:12});
    assert.equal(alpha()[0],authored);
    assert.equal(amount(),strict?'49.5%':'49500');
  });
}
