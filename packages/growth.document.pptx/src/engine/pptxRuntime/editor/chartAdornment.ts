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
import type { ChartAdornment, PptxChartAppearance } from '../ast/chartAppearance.js';

type Series = Readonly<{ values: readonly (string | number)[] }>;
const oneOf = (value:string,list:string[])=>list.includes(value);
function validSeries(index:number, model:PptxChartAppearance, series:readonly Series[]) {
  const selected = model.series.findIndex(item=>item.index===index);
  const current = model.series[selected];
  if (!current || !series[selected]) throw new Error('Select an existing PPTX chart series');
  const values = series[selected].values.filter((n): n is number => typeof n==='number' && Number.isFinite(n));
  return {current,values};
}

export function editChartAdornment(model:PptxChartAppearance, series:readonly Series[], setting:ChartAdornment) {
  if (!setting || typeof setting !== 'object') throw new TypeError('Missing chart element');
  const next = {...model};
  switch (setting.element) {
    case 'axis': {
      const {axis,visible} = setting;
      if (!oneOf(axis,['category','value']) || !model.axisTitleTargets?.[axis] || typeof visible!=='boolean')
        throw new Error('Select the horizontal or vertical chart axis');
      const property = axis==='category'?'hideCategory':'hideValue';
      if (Boolean(model[property])===!visible) return;
      if (visible) delete next[property];
      else next[property]=true;
      break;
    }
    case 'grid': {
      const {grid,visible}=setting;
      if (!oneOf(grid,['majorHorizontal','majorVertical','minorVertical']) || typeof visible!=='boolean'
        || !model.axisTitleTargets?.[grid==='majorHorizontal'?'value':'category']) throw new Error('Invalid chart grid line target');
      if (Boolean(model[grid])===visible) return;
      if (visible) next[grid]=true;
      else delete next[grid];
      break;
    }
    case 'lines': {
      const {lines} = setting;
      if (model.plot!=='line' || (lines!==null && !oneOf(lines,['dropLines','hiLowLines']))
        || (lines==='hiLowLines' && model.series.length<2)) throw new Error('Select a compatible line chart');
      if (Boolean(model.dropLines)===(lines==='dropLines') && Boolean(model.hiLowLines)===(lines==='hiLowLines')) return;
      delete next.dropLines;
      delete next.hiLowLines;
      if (lines) next[lines]=true;
      break;
    }
    case 'bars': {
      const {gap} = setting;
      if (model.plot!=='line' || (gap!==null && (model.series.length<2 || !Number.isInteger(gap) || gap<0 || gap>500)))
        throw new TypeError('Choose a gap between 0 and 500 percent for a multi-series line chart');
      if ((model.barGap??null)===gap) return;
      if (gap===null) delete next.barGap;
      else next.barGap=gap;
      break;
    }
    case 'trend':
    case 'errors': {
      const {current,values} = validSeries(setting.seriesIndex,model,series);
      const copy = {...current};
      if (setting.element==='trend') {
        const t=setting.trend;
        if (current.complexTrend) throw new Error('A custom or multiple trendline definition cannot be replaced');
        if (t!==null && (!t || !oneOf(t.type,['linear','exp','movingAvg']) || values.length<2 ||
          !Number.isFinite(t.forward) || t.forward<0 || t.forward>100 || !Number.isInteger(t.period) || t.period<2 ||
          typeof t.equation!=='boolean' || (t.type==='exp' && values.some(n=>n<=0)) ||
          (t.type==='movingAvg' && (t.period>values.length || t.forward!==0 || t.equation)) ||
          (t.type!=='movingAvg' && t.period!==2))) throw new TypeError('Invalid trendline or incompatible series values');
        if (t) copy.trend=Object.freeze({type:t.type,forward:t.forward,period:t.period,equation:t.equation});
        else delete copy.trend;
        if (JSON.stringify(copy.trend)===JSON.stringify(current.trend)) return;
        setting={element:'trend',seriesIndex:current.index,trend:copy.trend??null};
      } else {
        const e=setting.errors;
        if (current.complexErrors) throw new Error('Custom error ranges must be edited in the source data');
        if (e!==null && (!e || !oneOf(e.type,['stdErr','stdDev','percentage','fixedVal']) ||
          !oneOf(e.direction,['both','plus','minus']) || !Number.isFinite(e.value) || e.value<=0 ||
          (e.type==='stdErr' && e.value!==1) || (['stdDev','stdErr'].includes(e.type) && values.length<2)))
          throw new TypeError('Invalid error bars or insufficient observations');
        if (e) copy.errors=Object.freeze({type:e.type,direction:e.direction,value:e.value});
        else delete copy.errors;
        if (JSON.stringify(copy.errors)===JSON.stringify(current.errors)) return;
        setting={element:'errors',seriesIndex:current.index,errors:copy.errors??null};
      }
      next.series=Object.freeze(model.series.map(item=>item===current?Object.freeze(copy):item));
      break;
    }
    default: throw new Error('Unsupported chart element');
  }
  return {appearance:Object.freeze(next),setting:Object.freeze({...setting})};
}
