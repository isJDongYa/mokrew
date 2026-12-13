import { element } from './dom.js';
import { object, solidColor, stringValue, type Caption, type Fields, type OfficeTools } from './office-ribbon.js';
import { slideSvgFile } from './slide-picture-resources.js';

const samples = [
  ['蓝色', 'Blue', '#27679D', '#133E67'],
  ['橙色', 'Orange', '#ED913D', '#934210'],
  ['青色', 'Teal', '#31A69B', '#125550'],
  ['紫色', 'Purple', '#9A76C2', '#492774'],
  ['白色', 'White', '#FFFFFF', '#2B3E57'],
  ['深灰色', 'Charcoal', '#334155', '#0F172A'],
] as const;

export function slideStyleStrip(tools: OfficeTools, type: 'text' | 'shape', targets: Fields[],
  apply: (style: Fields) => Fields | undefined) {
  const text = type === 'text';
  const gallery = element('div', 'office-slide-style-strip');
  gallery.setAttribute('role', 'group');
  gallery.setAttribute('aria-label', tools.label(text ? ['艺术字样式', 'WordArt styles'] : ['形状快速样式', 'Quick shape styles']));
  for (const [zh, en, color, edge] of samples) {
    const outline = { kind: 'solid', color: edge, width: text ? 1 : 2 };
    const style = text ? { color, textOutline: outline }
      : { fill: { kind: 'solid', color }, line: { ...outline, dash: 'solid' } };
    const caption: Caption = text ? [zh + '艺术字', en + ' WordArt'] : [zh + '形状样式', en + ' shape style'];
    const pressed = Boolean(targets.length) && targets.every(target => {
      const fill = object(text ? target.textPaint : target.fill);
      const line = object(text ? target.textOutline : target.line);
      return fill.kind === 'solid' && solidColor(fill.color).toUpperCase() === color
        && line.kind === 'solid' && solidColor(line.color).toUpperCase() === edge && line.width === outline.width
        && (text || line.dash === 'solid');
    });
    const button = tools.command(caption, 'type', apply(style), { pressed });
    const preview = element('span', text ? 'slide-style-text' : 'slide-style-shape', text ? 'A' : '');
    preview.style.setProperty('--sample-fill', color);
    preview.style.setProperty('--sample-line', edge);
    button.dataset.slideStyle = type;
    button.replaceChildren(preview);
    gallery.append(button);
  }
  return gallery;
}

// Native SVG plus a raster fallback. Neither the palette nor insertion requires a service.
const localIcons: readonly [Caption, string, string][] = [
  [['星形', 'Star'], 'star', 'M12 2 15 9 22 9 17 14 19 22 12 17 5 22 7 14 2 9 9 9Z'],
  [['爱心', 'Heart'], 'heart', 'M12 21 4 13C-3 6 6 -1 12 6 18 -1 27 6 20 13Z'],
  [['对勾', 'Check mark'], 'check', 'M1 12 4 9 9 14 20 3 23 6 9 20Z'],
  [['闪电', 'Lightning'], 'zap', 'M13 1 3 14H10L8 23 21 9H14L16 1Z'],
  [['位置', 'Location'], 'map-pin', 'M12 23C7 16 4 13 4 9A8 8 0 1 1 20 9C20 13 17 16 12 23ZM9 9A3 3 0 1 0 15 9A3 3 0 1 0 9 9Z'],
  [['旗帜', 'Flag'], 'flag', 'M3 2H6V3C10 0 14 6 21 3V14C14 17 10 11 6 14V22H3Z'],
];
export function slideIconLibrary(tools: OfficeTools, slideId: string, available: () => { x: number; y: number; width: number; height: number }) {
  return tools.menu(['图标', 'Icons'], 'shapes', slideId ? localIcons.map(([caption, icon, path]) => ({
    label: tools.label(caption), icon, run: () => tools.app.act(async () => {
      const area = available();
      const size = Math.min(area.width, area.height, 914400);
      const bounds = { x: Math.round(area.x + (area.width - size) / 2), y: area.y, width: size, height: size };
      const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256" viewBox="0 0 24 24">'
        + '<path fill="#27679D" fill-rule="evenodd" d="' + path + '"/></svg>';
      const picture = await slideSvgFile(btoa(svg));
      await tools.dispatch({ kind: 'presentation.addImage', slideId, bounds, name: tools.label(caption), ...picture });
    }),
  })) : []);
}

export function slideEquationButton(tools: OfficeTools, create: ((text: string) => Fields) | undefined) {
  const split = element('div', 'office-slide-insert-split');
  const label: Caption = ['公式（UnicodeMath）', 'Equation (UnicodeMath)'];
  const choices: [Caption, string][] = [
    [['分式', 'Fraction'], 'a/b'], [['平方', 'Square'], 'x^2'], [['下标', 'Subscript'], 'x_1'],
  ];
  const more = tools.action(['常用公式结构', 'Equation structures'], 'chevron-down', anchor => {
    tools.app.popups.menu(anchor, choices.map(([caption, value]) => ({
      label: tools.label(caption), run: () => tools.app.form(anchor, [
        { id: 'formula', label: tools.label(label), value },
      ], values => tools.dispatch(create!(stringValue(values.formula)))),
    })));
  }, { compact: true, disabled: !create });
  more.setAttribute('aria-haspopup', 'menu');
  split.append(tools.primary(tools.form(['插入公式', 'Insert equation'], 'sigma',
    [{ id: 'formula', label, value: 'x^2/2' }], create ? values => create(stringValue(values.formula)) : undefined)), more);
  return split;
}
