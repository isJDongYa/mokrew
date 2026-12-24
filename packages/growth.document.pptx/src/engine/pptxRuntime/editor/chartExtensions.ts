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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PresentationDrawing } from '../presentationTypes.js';
import type { Series } from './chartSeries.js';

type Chart = Omit<PresentationDrawing,'series'> & {series: readonly Series[]};
type Command = { action:'remove'|'setFormat'; fieldId:string; formatCode?:string; slideId:string; shapeId:string };

export function editChartExtension(drawing: Chart, command: Command) {
  const {fieldId,action,formatCode,slideId,shapeId}=command;
  if (drawing.type!=='chart' || typeof fieldId!=='string' || !drawing.chartFields || drawing.plots)
    throw new TypeError('Expected a chart with editable native extensions');
  const matches=drawing.chartFields.filter(field=>field.id===fieldId);
  if(matches.length!==1 || !matches[0]) throw new Error('Missing or ambiguous chart extension');
  const field=matches[0];
  const edit=Object.freeze({kind:'chartExtension',slideId,shapeId,action,fieldId,...optionalField('formatCode', formatCode)});
  if (action==='setFormat') {
    if(!['numFmt','@formatcode2','formatcode2'].includes(field.name) || typeof formatCode!=='string' || !formatCode
      || formatCode.length>32767 || /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/u.test(formatCode))
      throw new TypeError('Invalid native chart format');
    if(formatCode===field.value) return;
    const chartFields=Object.freeze(drawing.chartFields.map(item=>item===field ? Object.freeze({...field,value:formatCode}) : item));
    return {drawing:Object.freeze({...drawing,chartFields}),edit};
  }
  if (action!=='remove' || formatCode!==undefined) throw new TypeError('Invalid chart extension operation');
  if(field.name==='pivotSource' && drawing.chartFields.some(item=>item.version==='c15' && item.name==='numFmt'))
    throw new Error('PPTX chart extension still references the pivot source');
  const removed = new Set([fieldId]);
  for (const item of drawing.chartFields) if(item.parentId && removed.has(item.parentId)) removed.add(item.id);
  if (['datapointuniqueidmap','ptentry'].includes(field.name)) {
    const ids = new Set(drawing.chartFields.filter(item=>removed.has(item.id)).map(item=>item.pointId));
    if (drawing.chartFields.some(item=>item.seriesIndex===field.seriesIndex && item.version==='c16' &&
      item.name==='categoryFilterException' && ids.has(item.pointId)))
      throw new Error('Chart extension still references the data point');
  }
  const remaining = drawing.chartFields.filter(item=>!removed.has(item.id));
  const {chartFields,...other}=drawing;
  if (field.name==='autoCat') {
    other.series=Object.freeze(drawing.series.map(series=>{
      if(series.index!==field.seriesIndex) return series;
      if (!series.sources?.categories) throw new Error('PPTX category source is missing');
      const {autoCat,...categories}=series.sources.categories;
      return Object.freeze({...series,sources:Object.freeze({...series.sources,categories:Object.freeze(categories)})});
    }));
  }
  return {drawing:Object.freeze({...other,...(remaining.length?{chartFields:Object.freeze(remaining)}:{})}),edit};
}
