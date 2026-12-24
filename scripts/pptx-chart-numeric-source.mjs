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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

export const numericChartFile='pptx-07a-numeric-xy-local.pptx';
export const stockChartFile='pptx-07b-numeric-stock-local.pptx';

// Derive a numeric/date category test from the same local, embedded sheet. Both
// representations change before opening the test document. No edits are made
// directly to an active session's source ZIP.
export function numericSource(bytes,stock=false) {
  const parts=unzipSync(bytes), chart='ppt/slides/charts/chart1.xml', book='ppt/embeddings/fixture-chart-1.xlsx';
  const workbook=unzipSync(parts[book]),sheet='xl/worksheets/sheet1.xml';
  let data=Buffer.from(workbook[sheet]).toString(), xml=Buffer.from(parts[chart]).toString();
  for (const [i,text] of ['North Pier','Outer Bay','Tide Beacon'].entries()) {
    const date=45101+i;
    data=data.replace('t="inlineStr"><x:is><x:t>'+text+'</x:t></x:is>', 't="n"><x:v>'+date+'</x:v>');
    xml=xml.replaceAll('<c:v>'+text+'</c:v>','<c:v>'+date+'</c:v>');
  }
  xml=xml.replace(/<c:cat>[\s\S]*?<\/c:cat>/gu,match=>match.replaceAll('strRef','numRef').replaceAll('strCache','numCache'));
  if (stock) {
    const [first]=xml.match(/<c:ser>[\s\S]*?<\/c:ser>/gu);
    const close=first.replaceAll('$B$','$D$').replaceAll('val="0"','val="2"').replace('invertIfNegative val="2"','invertIfNegative val="0"')
      .replace('Readings','Close').replace('>42<','>41<').replace('>38<','>37<').replace('>50<','>48<');
    xml=xml.replace('<c:axId',close+'<c:axId');
    const extra=['<x:c r="D1" t="inlineStr"><x:is><x:t>Close</x:t></x:is></x:c>',
      ...[41,37,48].map((v,i)=>'<x:c r="D'+(i+2)+'" t="n"><x:v>'+v+'</x:v></x:c>')];
    data=data.replaceAll('</x:row>',()=>extra.shift()+'</x:row>');
  }
  workbook[sheet]=Buffer.from(data);
  parts[book]=zipSync(workbook);
  parts[chart]=Buffer.from(xml);
  return zipSync(parts);
}


if (process.argv[1] && import.meta.url===pathToFileURL(process.argv[1]).href) {
  const dir=process.argv[2];
  if (!dir) throw new Error('Pass a temporary PPTX fixture directory');
  const original=readFileSync(join(dir,'pptx-07-tables-and-charts.pptx'));
  for (const name of [numericChartFile,stockChartFile]) {
    writeFileSync(join(dir,name),numericSource(original,name===stockChartFile),{flag:'wx'});
  }
}
