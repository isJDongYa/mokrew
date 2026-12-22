import { drawingTextWarpPaths } from '@mokrew/document/drawing/shape-geometry-core';
import { object, numeric, records, stringValue } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/workbench/ui/values';
import type { OfficeOption, OfficeTab } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

const presets: readonly OfficeOption[] = [
  ['textArchUp', ['上弧', 'Arch up']],
  ['textArchDown', ['下弧', 'Arch down']],
  ['textWave1', ['波浪', 'Wave']],
];

export function wordInsertArtTool(view: OfficeView, disabled: boolean, afterParagraphId: string) {
  const { tools } = view;
  return tools.form(['插入艺术字', 'Insert WordArt'], 'type', [
    { id: 'text', label: ['艺术字正文', 'WordArt text'] },
    { id: 'preset', label: ['形态', 'Transform'], options: presets, value: presets[0]![0] },
    { id: 'color', label: ['文字颜色', 'Text color'], type: 'color', value: '#125a7c' },
    { id: 'effect', label: ['文字效果', 'Text effects'], options: [
      ['plain', ['无效果', 'None']], ['outlineShadow', ['轮廓与阴影', 'Outline and shadow']],
    ], value: 'plain' },
  ], disabled ? undefined : ({ effect, ...values }) => ({ kind: 'word.insertWordArt', ...values,
    ...(effect === 'outlineShadow' ? { effect } : {}),
    name: tools.label(['艺术字', 'WordArt']), ...(afterParagraphId ? { afterParagraphId } : {}) }));
}

export function wordArtRibbon(view: OfficeView, drawing: Fields, readOnly: boolean): OfficeTab {
  const { tools } = view;
  const box = object(drawing.box);
  const drawingId = stringValue(drawing.drawingId);
  const paragraph=records(box.paragraphs)[0];
  const value = stringValue(paragraph?.text);
  const preset=stringValue(box.wordArtPreset);
  const color=stringValue(records(paragraph?.runs)[0]?.color).toLowerCase() || '#125a7c';
  const tab = tools.tab('word-text-box', ['艺术字格式', 'WordArt format'],
    tools.group(['文本', 'Text'], tools.form(['编辑艺术字', 'Edit WordArt text'], 'square-pen',
      [{ id: 'text', label: ['艺术字正文', 'WordArt text'], value },
       { id: 'preset', label: ['形态','Transform'],options:presets,value:preset },
       { id: 'color', label: ['文字颜色','Text color'],type:'color',value:color }],
      !readOnly && drawingId && box.simple === true
        ? values => ({ kind: 'word.setTextBoxText', drawingId,text:values.text,
          ...(values.preset!==preset ? {preset:values.preset} : {}),
          ...(values.color!==color ? {color:values.color} : {}) }) : undefined)));
  return { ...tab, contextual: true };
}

function wordArtPath(preset: string, width: number, height: number): string | undefined {
  const left = width * 0.045, right = width - left, middle = width / 2;
  switch (preset) {
    case 'textArchUp': return 'M ' + left + ' ' + height * 0.79 + ' Q ' + middle + ' ' + height * -0.04 + ' ' + right + ' ' + height * 0.79;
    case 'textArchDown': return 'M ' + left + ' ' + height * 0.43 + ' Q ' + middle + ' ' + height * 1.18 + ' ' + right + ' ' + height * 0.43;
    case 'textWave1': return 'M ' + left + ' ' + height * 0.65 + ' C ' + width * 0.29 + ' ' + height * 0.04
      + ' ' + width * 0.70 + ' ' + height * 1.10 + ' ' + right + ' ' + height * 0.57;
    default: return drawingTextWarpPaths(preset,[],width,height)[0];
  }
}

export function renderWordArt(box: Fields, width: number, height: number): SVGSVGElement | undefined {
  const preset = stringValue(box.wordArtPreset);
  const pathData = wordArtPath(preset, width, height);
  const paragraphs = records(box.paragraphs);
  const runs = records(paragraphs[0]?.runs);
  if (!pathData || paragraphs.length !== 1 || runs.length !== 1) return;
  const run = runs[0]!;
  const value = stringValue(run.text);
  if (!value) return;
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.classList.add('word-art-viewport');
  svg.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
  svg.setAttribute('role', 'img');
  svg.setAttribute('aria-label', value);
  Object.assign(svg.style, { inlineSize: '100%', blockSize: '100%', display: 'block', overflow: 'visible', pointerEvents: 'none' });
  const path = document.createElementNS(ns, 'path');
  path.id = 'word-art-' + crypto.randomUUID();
  path.setAttribute('d', pathData);
  path.setAttribute('fill', 'none');
  path.setAttribute('aria-hidden', 'true');
  const words = document.createElementNS(ns, 'text');
  const source = document.createElementNS(ns, 'textPath');
  source.setAttribute('href', '#' + path.id);
  source.setAttribute('startOffset', '50%');
  source.textContent = value;
  const family = stringValue(run.fontFamily) || 'Arial';
  const size = Math.min(height * 0.33, numeric(run.fontSize) || 28);
  words.setAttribute('font-family', family);
  words.setAttribute('font-size', String(size));
  words.setAttribute('fill', stringValue(run.color) || '#125a7c');
  words.setAttribute('font-weight', run.bold ? '700' : '400');
  words.setAttribute('font-style', run.italic ? 'italic' : 'normal');
  words.setAttribute('text-anchor', 'middle');
  const outline = object(run.glyphOutline), shadow = object(run.shadowProperties);
  if (outline.color && numeric(outline.width) > 0) {
    words.setAttribute('stroke', stringValue(outline.color));
    words.setAttribute('stroke-width', String(numeric(outline.width)));
    words.setAttribute('stroke-linejoin', 'round');
  }
  if (shadow.color) {
    const radians = numeric(shadow.direction) * Math.PI / 180;
    const distance = numeric(shadow.distance);
    const alpha = Math.round(255 * Math.min(1, Math.max(0, numeric(shadow.alpha))));
    const color = stringValue(shadow.color) + alpha.toString(16).padStart(2, '0');
    words.style.filter = 'drop-shadow(' + distance * Math.cos(radians) + 'px ' + distance * Math.sin(radians) +
      'px ' + numeric(shadow.blur) / 2 + 'px ' + color + ')';
  }
  const measure = document.createElement('canvas').getContext('2d');
  if (measure) {
    measure.font = (run.italic ? 'italic ' : '') + (run.bold ? 'bold ' : '') + size + 'px ' + JSON.stringify(family);
    if (measure.measureText(value).width > width * 0.82) {
      source.setAttribute('textLength', String(width * 0.82));
      source.setAttribute('lengthAdjust', 'spacingAndGlyphs');
    }
  }
  words.append(source);
  svg.append(path, words);
  return svg;
}
