import { chartFilterCase } from '../../pptx-chart-filter-cases.mjs';
import { applyWithHistory } from './native-edits.mjs';

export const page = doc => doc.ast().presentation.slides[0];
export const chart = doc => page(doc).elements.find(element=>element.id==='9001');
export const target = doc => ({slideId:page(doc).id,shapeId:'9001'});

export function createPlot(doc, kind) {
  applyWithHistory(doc, {
    kind:'presentation.addChart', ...target(doc), ...chartFilterCase(kind),
    bounds:{x:400000,y:700000,width:5400000,height:2800000},
  });
}
