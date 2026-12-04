import { element } from './dom.js';
import { renderWordArt } from './word-art.js';
import { numeric, object, records, stringValue } from './office-ribbon.js';

type Fields = Record<string, unknown>;
type GroupCanvas = { x: number; y: number; width: number; height: number };

export function paintWorksheetShape(tree: Fields, canvas?: GroupCanvas, bounds?: Pick<GroupCanvas,'width'|'height'>): HTMLElement {
  const group = tree.storage === 'grpSp';
  const visual = element('div', group ? 'sheet-drawing-group' : 'sheet-drawing-shape');
  visual.dataset.nativeShape = stringValue(tree.name) || stringValue(tree.id);
  visual.dataset.preset = stringValue(tree.shape) || (tree.storage === 'cxnSp' ? 'line' : 'rect');
  const alt = stringValue(tree.alt);
  if (alt) { visual.setAttribute('role', 'img'); visual.setAttribute('aria-label', alt) }
  visual.title = stringValue(tree.title) || alt;
  const geometry = object(tree.transform);
  const rotate = numeric(geometry.rotation), scaleX = geometry.flipX === true ? -1 : 1, scaleY = geometry.flipY === true ? -1 : 1;
  if (rotate || scaleX !== 1 || scaleY !== 1) visual.style.transform = 'rotate(' + rotate + 'deg) scale(' + scaleX + ',' + scaleY + ')';
  if (canvas) {
    visual.style.left = ((numeric(geometry.x) - canvas.x) / canvas.width * 100) + '%';
    visual.style.top = ((numeric(geometry.y) - canvas.y) / canvas.height * 100) + '%';
    visual.style.width = (numeric(geometry.width) / canvas.width * 100) + '%';
    visual.style.height = (numeric(geometry.height) / canvas.height * 100) + '%';
  }
  if (group) {
    const extent = { x: numeric(geometry.childX), y: numeric(geometry.childY),
      width: numeric(geometry.childWidth) || numeric(geometry.width) || 1,
      height: numeric(geometry.childHeight) || numeric(geometry.height) || 1 };
    for (const child of records(tree.children)) visual.append(paintWorksheetShape(child, extent));
  } else {
    const color = stringValue(tree.fill);
    const line = stringValue(tree.stroke);
    if (color) visual.style.backgroundColor = color;
    if (line) visual.style.borderColor = line;
    if (visual.dataset.preset === 'line' && line) visual.style.setProperty('--sheet-native-line', line);
    const width = numeric(geometry.width) || bounds?.width || 300;
    const height = numeric(geometry.height) || bounds?.height || 120;
    const decorative = renderWordArt(tree,width,height);
    if (decorative) {
      visual.dataset.wordArt = stringValue(tree.wordArtPreset);
      visual.append(decorative);
    } else if (tree.textBox === true) {
      visual.classList.add('sheet-drawing-text-box');
      for (const paragraph of records(tree.paragraphs)) {
        const row = element('div','sheet-drawing-paragraph');
        row.style.textAlign = paragraph.alignment === 'ctr' ? 'center' : paragraph.alignment === 'r' ? 'right' : 'left';
        for (const run of records(paragraph.runs)) {
          const text = element('span','',stringValue(run.text));
          if (stringValue(run.fontFamily)) text.style.fontFamily = stringValue(run.fontFamily);
          if (numeric(run.fontSize)) text.style.fontSize = numeric(run.fontSize) + 'pt';
          if (stringValue(run.color)) text.style.color = stringValue(run.color);
          if (run.bold === true) text.style.fontWeight = '700';
          if (run.italic === true) text.style.fontStyle = 'italic';
          row.append(text);
        }
        visual.append(row);
      }
      if (!visual.firstChild) visual.textContent = stringValue(tree.text);
    } else visual.textContent = stringValue(tree.text);
  }
  return visual;
}

export function paintWorksheetPicture(source: Fields, image: HTMLElement): HTMLElement {
  const alternative = stringValue(source.alt);
  const title = stringValue(source.title);
  if (alternative) image.setAttribute('alt', alternative);
  if (title) image.title = title;
  if (!source.crop) return image;
  const crop = object(source.crop);
  const width = 1 - numeric(crop.left) - numeric(crop.right);
  const height = 1 - numeric(crop.top) - numeric(crop.bottom);
  if (width <= 0 || height <= 0) return image;
  const viewport = element('div', 'sheet-drawing-crop');
  image.style.width = 100 / width + '%';
  image.style.height = 100 / height + '%';
  image.style.left = -numeric(crop.left) / width * 100 + '%';
  image.style.top = -numeric(crop.top) / height * 100 + '%';
  viewport.append(image);
  return viewport;
}
