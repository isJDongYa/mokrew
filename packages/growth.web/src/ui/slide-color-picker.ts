import { button, element, field, input } from './dom.js';
import { numeric, object, officeLabel, solidColor, stringValue } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export type SlideColor = { kind: 'solid'; color: string; scheme?: string; transparency?: number }
  | { kind: 'automatic' | 'none' };

const standardColors = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
const themeRoles: readonly [string, string, Caption][] = [
  ['bg1', 'lt1', ['背景 1', 'Background 1']], ['tx1', 'dk1', ['文字 1', 'Text 1']],
  ['bg2', 'lt2', ['背景 2', 'Background 2']], ['tx2', 'dk2', ['文字 2', 'Text 2']],
  ...Array.from({ length: 6 }, (_, index): [string, string, Caption] => [
    'accent' + (index + 1), 'accent' + (index + 1), ['强调色 ' + (index + 1), 'Accent ' + (index + 1)],
  ]),
];

export function slidePaletteColor(paint: Fields, fallback = ''): SlideColor | undefined {
  if (paint.kind === 'none') return { kind: 'none' };
  const color = solidColor(paint) || solidColor(fallback);
  if (!color) return;
  const scheme = stringValue(paint.scheme);
  return { kind: 'solid', color: color.toUpperCase(), ...(scheme ? { scheme } : {}),
    ...(typeof paint.transparency === 'number' ? { transparency: paint.transparency } : {}) };
}

export function slidePaletteCss(paint: SlideColor): string {
  if (paint.kind !== 'solid') return 'transparent';
  return paint.transparency ? paint.color + Math.round(255 * (100 - paint.transparency) / 100).toString(16).padStart(2, '0') : paint.color;
}

function recentSlideColors(app: Workbench): string[] {
  try {
    const entries: unknown = JSON.parse(localStorage.getItem(app.storage(':pptx-recent-colors')) ?? '[]');
    return Array.isArray(entries) ? entries.map(solidColor).filter(Boolean).slice(0, 10) : [];
  } catch { return [] }
}

export function rememberSlideColor(app: Workbench, paint: SlideColor): void {
  if (paint.kind !== 'solid' || paint.scheme) return;
  const color = paint.color.toUpperCase();
  const recent = [color, ...recentSlideColors(app).filter(entry => entry.toUpperCase() !== color)].slice(0, 10);
  localStorage.setItem(app.storage(':pptx-recent-colors'), JSON.stringify(recent));
}

export function slideColorPicker(app: Workbench, options: {
  theme: Fields; current?: SlideColor; automatic?: boolean; noFill?: boolean; transparency?: boolean; custom?: boolean;
  choose: (paint: SlideColor) => void; preview: (paint?: SlideColor) => void;
}) {
  const local = (caption: Caption) => officeLabel(app, caption);
  const root = element('div', 'office-slide-color-picker');
  const swatches: { control: HTMLButtonElement; paint: SlideColor }[] = [];
  let selected = options.current;
  const transparencyLabel = local(['透明度（%）', 'Transparency (%)']);
  const transparency = input(transparencyLabel, String(selected?.kind === 'solid' ? numeric(selected.transparency) : 0), 'number');
  transparency.min = '0';
  transparency.max = '100';
  transparency.step = 'any';
  const alpha = () => Math.max(0, Math.min(100, numeric(transparency.valueAsNumber)));
  const adjusted = (paint: SlideColor): SlideColor => paint.kind === 'solid' && options.transparency
    ? { ...paint, transparency: alpha() } : paint;
  const choose = (paint: SlideColor) => {
    selected = adjusted(paint);
    sync();
    options.choose(selected);
  };
  function sync(): void {
    for (const { control, paint } of swatches) {
      const matching = paint.kind === selected?.kind && (paint.kind !== 'solid' || selected?.kind === 'solid'
        && (paint.scheme ? paint.scheme === selected.scheme : !selected.scheme && paint.color === selected.color));
      control.setAttribute('aria-pressed', String(matching));
      control.style.setProperty('--slide-color-chip', slidePaletteCss(adjusted(paint)));
    }
  }
  function addChoices(caption: Caption, choices: { key: string; label: string; paint: SlideColor }[]): void {
    if (!choices.length) return;
    const section = element('div', 'office-slide-color-group');
    const label = local(caption);
    section.setAttribute('role', 'group');
    section.setAttribute('aria-label', label);
    section.append(element('span', 'office-slide-color-group-label', label));
    const colors = element('div', 'office-slide-color-grid');
    for (const { key, label, paint } of choices) {
      const control = button(label, () => choose(paint), undefined, 'office-slide-color-swatch');
      control.dataset.slideColorSwatch = key;
      control.dataset.hint = label;
      control.replaceChildren(element('span'));
      control.addEventListener('pointerenter', () => options.preview(adjusted(paint)));
      control.addEventListener('pointerleave', () => options.preview());
      control.addEventListener('focus', () => options.preview(adjusted(paint)));
      control.addEventListener('blur', () => options.preview());
      colors.append(control);
      swatches.push({ control, paint });
    }
    section.append(colors);
    root.append(section);
  }
  const theme = object(options.theme.colors);
  const mapping = object(options.theme.colorMap);
  addChoices(['主题颜色', 'Theme colors'], themeRoles.flatMap(([scheme, fallback, name]) => {
    const color = solidColor(theme[stringValue(mapping[scheme]) || fallback]);
    return color ? [{ key: 'theme:' + scheme, label: local(name) + ' · ' + color, paint: { kind: 'solid', color, scheme } }] : [];
  }));
  const solidChoices = (colors: string[], type: string) => colors.map(color => ({
    key: type + ':' + color.toUpperCase(), label: color.toUpperCase(), paint: { kind: 'solid', color: color.toUpperCase() } as const,
  }));
  addChoices(['标准颜色', 'Standard colors'], solidChoices(standardColors, 'standard'));
  addChoices(['最近使用', 'Recent colors'], solidChoices(recentSlideColors(app), 'recent'));
  const actions = element('div', 'office-slide-color-actions');
  if (options.automatic) actions.append(button(local(['自动', 'Automatic']), () => choose({ kind: 'automatic' })));
  if (options.noFill) actions.append(button(local(['无填充', 'No fill']), () => choose({ kind: 'none' })));
  if (options.custom !== false) {
    const label = local(['自定义颜色', 'Custom color']);
    const custom = input(label, selected?.kind === 'solid' ? selected.color : '#000000', 'color');
    custom.addEventListener('input', () => options.preview(adjusted({ kind: 'solid', color: custom.value.toUpperCase() })));
    custom.addEventListener('change', () => choose({ kind: 'solid', color: custom.value.toUpperCase() }));
    actions.append(field(label, custom));
  }
  if (options.transparency) {
    const previewTransparency = () => {
      sync();
      if (selected?.kind === 'solid') options.preview(adjusted(selected));
    };
    transparency.addEventListener('input', previewTransparency);
    transparency.addEventListener('change', previewTransparency);
    actions.append(field(transparencyLabel, transparency), button(local(['应用透明度', 'Apply transparency']), () => {
      if (selected?.kind === 'solid' && transparency.validity.valid) choose(selected);
    }));
  }
  if (actions.childElementCount) root.append(actions);
  sync();
  return { root, set(paint: SlideColor) {
    selected = paint;
    transparency.value = String(paint.kind === 'solid' ? numeric(paint.transparency) : 0);
    sync();
  } };
}
