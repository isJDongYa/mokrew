import { element } from './dom.js';
import { numeric, object, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

const svgNamespace = 'http://www.w3.org/2000/svg';
const fillShades: Record<string, [string, number]> = {
  lighten:['white',40], lightenLess:['white',20], darken:['black',40], darkenLess:['black',20],
};

export function wordShapeOutline(source: Fields): SVGSVGElement | undefined {
  const model = object(source.geometryDetail);
  const view = object(model.view);
  const paths = records(model.paths);
  const width = numeric(view.width), height = numeric(view.height);
  if (!(width > 0 && height > 0 && paths.length)) return;
  const vector = document.createElementNS(svgNamespace, 'svg');
  vector.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
  vector.setAttribute('preserveAspectRatio','none');
  vector.setAttribute('aria-hidden','true');
  vector.classList.add('word-native-shape-outline');
  const fill = stringValue(source.fill) || '#4472c4';
  const stroke = stringValue(source.stroke) || '#344d6a';
  const thickness = (numeric(source.strokeWidth) || 9_525).toString();
  for (const command of paths) {
    const outline = document.createElementNS(svgNamespace,'path');
    outline.setAttribute('d', stringValue(command.d));
    const mode = stringValue(command.fill);
    const shade = fillShades[mode];
    outline.style.fill = mode === 'none' || fill === 'transparent' ? 'none' : shade
      ? 'color-mix(in srgb, ' + fill + ', ' + shade[0] + ' ' + shade[1] + '%)' : fill;
    if (command.stroke !== false && stroke !== 'transparent') {
      outline.style.stroke = stroke;
      outline.setAttribute('stroke-width',thickness);
    }
    vector.append(outline);
  }
  return vector;
}

export function renderWordShape(drawing: Fields, fallback: string, selectable: boolean): HTMLElement {
  const model = object(drawing.geometryDetail);
  const frame = element('span','word-native-vector');
  frame.dataset.wordNativeShape = stringValue(drawing.drawingId ?? drawing.id);
  frame.dataset.wordShapeGeometry = stringValue(model.preset || model.kind);
  frame.style.width = (numeric(drawing.width) || 180) + 'pt';
  frame.style.height = (numeric(drawing.height) || 100) + 'pt';
  frame.setAttribute('role','img');
  frame.setAttribute('aria-label',stringValue(drawing.alt || drawing.name) || fallback);
  const angle = numeric(drawing.rotation);
  if (angle || drawing.flipH || drawing.flipV) {
    frame.style.transform = 'rotate(' + angle + 'deg) scale(' + (drawing.flipH ? -1 : 1) + ',' + (drawing.flipV ? -1 : 1) + ')';
  }
  if (selectable) frame.tabIndex = 0;
  const graph = wordShapeOutline(drawing);
  if (graph) frame.append(graph);
  else frame.append(element('span','word-diagram-fallback',fallback));
  return frame;
}
