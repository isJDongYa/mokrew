import { button, element, field, input } from './dom.js';
import { object, solidColor } from './office-ribbon.js';
import type { Caption, Fields, OfficeTools } from './office-ribbon.js';

const themeColors = [
  ['dk1', 'dark1', ['深色 1', 'Dark 1']], ['lt1', 'light1', ['浅色 1', 'Light 1']],
  ['dk2', 'dark2', ['深色 2', 'Dark 2']], ['lt2', 'light2', ['浅色 2', 'Light 2']],
  ['accent1', 'accent1', ['强调色 1', 'Accent 1']], ['accent2', 'accent2', ['强调色 2', 'Accent 2']],
  ['accent3', 'accent3', ['强调色 3', 'Accent 3']], ['accent4', 'accent4', ['强调色 4', 'Accent 4']],
  ['accent5', 'accent5', ['强调色 5', 'Accent 5']], ['accent6', 'accent6', ['强调色 6', 'Accent 6']],
  ['hlink', 'hyperlink', ['超链接', 'Hyperlink']], ['folHlink', 'followedHyperlink', ['已访问链接', 'Followed hyperlink']],
] as const;
const standardColors = ['#000000', '#FFFFFF', '#C00000', '#FF0000', '#FFC000', '#FFFF00',
  '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
type Swatch = { color: string; label?: Caption; themeColor?: string };

export function wordShadingColor(choice:Fields) {
  return choice.color ? {pattern:'clear',fill:choice.color,...(choice.themeColor?{themeFill:choice.themeColor}:{})} : null;
}

export function wordColorPicker(tools: OfficeTools, word: Fields, value: unknown,
  change: ((format: Fields) => void) | undefined, preview?: (color?: string) => void, holdTarget?: () => (() => void) | undefined, split=false, surface?:'paragraph'|'cell') {
  const storage = tools.app.storage(':word-'+(surface??'font')+'-color-history');
  const option:Caption=surface==='paragraph' ? ['段落底纹选项','Paragraph shading options'] :
    surface==='cell' ? ['单元格底纹选项','Cell shading options'] : ['字体颜色选项','Font color options'];
  const current = solidColor(value);
  const trigger = tools.action(surface || split ? option : ['字体颜色', 'Font color'], surface==='cell'?'paint-bucket':split?'chevron-down':'type', anchor => {
    if (!change) return;
    const restore = holdTarget?.();
    const panel = element('div', 'menu word-font-palette');
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', tools.label(surface ? option : ['字体颜色', 'Font color']));
    let recent: string[] = [];
    try {
      const saved = JSON.parse(localStorage.getItem(storage) ?? '[]');
      if (Array.isArray(saved)) recent = saved.map(color => solidColor(color)).filter(Boolean).slice(0, 8);
    } catch { /* Ignore malformed color history. */ }
    function pick(color: string | null, themeColor: string | null = null): void {
      if (color && color !== 'auto') localStorage.setItem(storage, JSON.stringify([color, ...recent.filter(previous => previous !== color)].slice(0, 8)));
      tools.app.popups.close();
      change?.({ color, themeColor });
    }
    function section(title: Caption, swatches: Swatch[]): void {
      if (!swatches.length) return;
      const group = element('fieldset', 'word-palette-swatches');
      group.append(element('legend', '', tools.label(title)));
      for (const { label, color, themeColor } of swatches) {
        const name = label ? tools.label(label) + ' ' + color.toUpperCase() : color.toUpperCase();
        const swatch = button(name, () => pick(color, themeColor ?? null), undefined, 'word-palette-swatch');
        swatch.textContent = '';
        swatch.title = name;
        if (themeColor) swatch.dataset.wordThemeColor = themeColor;
        swatch.style.setProperty('--word-swatch', color);
        swatch.setAttribute('aria-pressed', String(current.toUpperCase() === color.toUpperCase()));
        swatch.addEventListener('pointerenter', () => preview?.(color));
        swatch.addEventListener('pointerleave', () => preview?.());
        swatch.addEventListener('focus', () => preview?.(color));
        swatch.addEventListener('blur', () => preview?.());
        group.append(swatch);
      }
      panel.append(group);
    }
    const authored = object(object(word.themePalette).palette);
    section(['主题色', 'Theme colors'], themeColors.flatMap(([key, themeColor, label]) => {
      const color = solidColor(authored[key]);
      return color ? [{ color, label, themeColor }] : [];
    }));
    section(['标准色', 'Standard colors'], standardColors.map(color => ({ color })));
    section(['最近使用', 'Recent colors'], recent.map(color => ({ color })));
    const actions = element('div', 'word-palette-actions');
    if (surface) actions.append(button(tools.label(['无填充','No fill']),()=>pick(null)));
    else actions.append(button(tools.label(['自动', 'Automatic']), () => pick('auto')),
      button(tools.label(['无色', 'Clear color']), () => pick(null)));
    const label = tools.label(surface ? ['自定义底纹颜色','Custom shading color'] : ['自定义字体颜色', 'Custom font color']);
    const custom = input(label, current || '#202126', 'color');
    custom.addEventListener('input', () => preview?.(custom.value));
    custom.addEventListener('change', () => pick(custom.value));
    actions.append(field(label, custom));
    const hexLabel = tools.label(['十六进制颜色', 'Hex color']);
    const hex = input(hexLabel, custom.value);
    hex.maxLength = 7;
    hex.placeholder = '#RRGGBB';
    const validHex = () => /^#?[0-9a-f]{6}$/iu.test(hex.value.trim());
    const hexColor = () => '#' + hex.value.trim().replace(/^#/u, '').toLowerCase();
    const applyHex = button(tools.label(['应用自定义颜色', 'Apply custom color']), () => { if (validHex()) pick(hexColor()) });
    const edit = element('div', 'word-custom-hex');
    edit.append(field(hexLabel, hex), applyHex);
    const updateHex = () => {
      const valid = validHex();
      applyHex.disabled = !valid;
      hex.setAttribute('aria-invalid', String(!valid));
      if (valid) custom.value = hexColor();
      preview?.(valid ? hexColor() : undefined);
    };
    hex.addEventListener('input', updateHex);
    hex.addEventListener('keydown', event => {
      if (event.key !== 'Enter' || event.isComposing || !validHex()) return;
      event.preventDefault();
      event.stopPropagation();
      pick(hexColor());
    });
    actions.append(edit);
    panel.append(actions);
    tools.app.popups.open(anchor.getBoundingClientRect(), panel, true, false, 'bottom', () => { preview?.(); restore?.() });
  }, { compact: true, disabled: !change });
  if(!split)trigger.classList.add('office-color', 'word-color-trigger');
  trigger.style.setProperty('--office-swatch', current || 'var(--word-paper-ink)');
  trigger.setAttribute('aria-haspopup', 'dialog');
  return trigger;
}
