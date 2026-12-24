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
import {unzipSync,strToU8} from 'fflate';
import {archive,link,main,links,relation,replace} from './docx-linked-settings.mjs';
export const register='docx-48-master-register.docx';
export const attachments='docx-48-attachment-register.docx';
export const attributes='customXml/gate-characteristics.xml',types='[Content_Types].xml';
export const printer='word/passive/queue.dat',wave='word/passive/track.bin',alias='word/passive/movie.mp4';
const drawing='http://schemas.openxmlformats.org/drawingml/2006/main';
export const printerMime='application/vnd.openxmlformats-officedocument.wordprocessingml.printerSettings';
export const movie='https://example.invalid/canal/movie.mp4';
export const characteristics='http://schemas.openxmlformats.org/officeDocument/2006/characteristics';
export const alternate='http://schemas.openxmlformats.org/officeDocument/2006/additionalCharacteristics';
export const sampleWav=()=>Buffer.from('524946462600000057415645666d74201000000001000100401f0000401f00000100080064617461020000008080','hex');

export function metadata(bytes,root=alternate){
  const p=unzipSync(bytes);
  if(root!==characteristics)replace(p,attributes,characteristics,root);
  replace(p,attributes,'</additionalCharacteristics>',
    '<characteristic name="Ledger" val="0" relation="le"/><characteristic name="Minimum" val="2" relation="gt"/>'+
    '<characteristic name="Maximum" val="9" relation="lt"/></additionalCharacteristics>');
  replace(p,main,'<w:t>Master Canal Maintenance Register</w:t>',
    '<w:rPr><w:lang w:val="en-CA" w:eastAsia="zh-Hant-TW" w:bidi="ar-EG"/></w:rPr><w:t>Master Canal Maintenance Register</w:t>');
  replace(p,main,'<w:body>','<w:body><w:p><w:pPr><w:framePr w:w="2.54cm" w:h="720" w:x="-3pt"/></w:pPr>'+
    '<w:r><w:t>Gauge</w:t></w:r></w:p>');
  return archive(p);
}
export function withMedia(bytes){
  const p=unzipSync(bytes);
  assert.ok(!p[printer]&&!p[wave]&&!p[alias]);
  p[printer]=strToU8('Mokrew opaque offline print record');
  p[wave]=sampleWav();
  p[alias]=strToU8('metadata, not a film');
  const refs=link('printer',relation+'/printerSettings','passive/queue.dat',false)+link('wave',relation+'/audio','passive/track.bin',false)+
    link('movie',relation+'/video',movie)+link('misnamed',relation+'/video','passive/movie.mp4',false);
  replace(p,links,'</Relationships>',refs+'</Relationships>');
  const declaration=(name,type)=>'<Override PartName="/'+name+'" ContentType="'+type+'"/>';
  replace(p,types,'</Types>',declaration(printer,printerMime)+declaration(wave,'audio/wav')+declaration(alias,'text/plain')+'</Types>');
  replace(p,main,'</w:sectPr>','<w:printerSettings r:id="printer"/></w:sectPr>');
  // A DrawingML extension can hold global a:videoFile. It is not a native
  // Word movie player. Neither opening nor saving downloads either target.
  replace(p,main,'<wp:docPr id="1" name="Picture 1"/>',
    '<wp:docPr xmlns:a="'+drawing+'" id="1" name="Picture 1">'+
    '<a:hlinkClick><a:snd r:embed="wave" name="Gauge sample"/></a:hlinkClick>'+
    '<a:extLst><a:ext uri="urn:local:movie"><a:videoFile r:link="movie"/></a:ext>'+
    '<a:ext uri="urn:local:misnamed"><a:videoFile r:link="misnamed"/></a:ext></a:extLst></wp:docPr>');
  return archive(p);
}
