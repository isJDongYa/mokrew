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
import type { SlideCommand } from './slide-command.js';
import { isList } from '@mokrew/contracts/field-values';
import type { SlideDrawingTool } from './slide-canvas-controls.js';
import type { OfficeOption, OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { pptxInsertableConnectorPresets, pptxInsertableShapePresets } from '@mokrew/pptx-shared/pptx-drawing-presets';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

const catalog = [
  { label: ['基本形状', 'Basic shapes'], items: [
    ['rect', ['矩形', 'Rectangle']], ['roundRect', ['圆角矩形', 'Rounded rectangle']], ['ellipse', ['椭圆', 'Ellipse']],
    ['triangle', ['三角形', 'Triangle']], ['rtTriangle', ['直角三角形', 'Right triangle']], ['diamond', ['菱形', 'Diamond']],
    ['hexagon', ['六边形', 'Hexagon']], ['parallelogram', ['平行四边形', 'Parallelogram']], ['trapezoid', ['梯形', 'Trapezoid']],
    ['nonIsoscelesTrapezoid', ['非等腰梯形', 'Non isosceles trapezoid']], ['pentagon', ['五边形', 'Pentagon']],
    ['heptagon', ['七边形', 'Heptagon']], ['octagon', ['八边形', 'Octagon']], ['decagon', ['十边形', 'Decagon']],
    ['dodecagon', ['十二边形', 'Dodecagon']], ['homePlate', ['箭头五边形', 'Home plate']],
  ] },
  { label: ['箭头', 'Block arrows'], items: [
    ['rightArrow', ['右箭头', 'Right arrow']], ['leftArrow', ['左箭头', 'Left arrow']], ['chevron', ['V 形箭头', 'Chevron']],
    ['leftRightArrow', ['双向箭头', 'Left-right arrow']], ['upArrow', ['上箭头', 'Up arrow']],
    ['downArrow', ['下箭头', 'Down arrow']], ['upDownArrow', ['上下箭头', 'Up down arrow']],
    ['quadArrow', ['四向箭头', 'Quad arrow']], ['stripedRightArrow', ['虚尾右箭头', 'Striped right arrow']],
    ['notchedRightArrow', ['燕尾右箭头', 'Notched right arrow']], ['bentUpArrow', ['直角上箭头', 'Bent up arrow']],
    ['leftUpArrow', ['左上箭头', 'Left up arrow']], ['leftRightUpArrow', ['左右上箭头', 'Left right up arrow']],
    ['bentArrow', ['肘形箭头', 'Bent arrow']], ['uturnArrow', ['回转箭头', 'U-turn arrow']],
    ['circularArrow', ['环形箭头', 'Circular arrow']], ['leftCircularArrow', ['左环形箭头', 'Left circular arrow']],
    ['leftRightCircularArrow', ['双向环形箭头', 'Left right circular arrow']],
    ['curvedRightArrow', ['右弧形箭头', 'Curved right arrow']], ['curvedLeftArrow', ['左弧形箭头', 'Curved left arrow']],
    ['curvedUpArrow', ['上弧形箭头', 'Curved up arrow']], ['curvedDownArrow', ['下弧形箭头', 'Curved down arrow']],
    ['swooshArrow', ['弯尾箭头', 'Swoosh arrow']],
  ] },
  { label: ['星形', 'Stars'], items: [
    ['star5', ['星形', 'Star']], ['star8', ['八角星', 'Eight-point star']], ['star4', ['四角星', '4-point star']],
    ['star6', ['六角星', '6-point star']], ['star7', ['七角星', '7-point star']], ['star10', ['十角星', '10-point star']],
    ['star12', ['十二角星', '12-point star']], ['star16', ['十六角星', '16-point star']],
    ['star24', ['二十四角星', '24-point star']], ['star32', ['三十二角星', '32-point star']],
    ['irregularSeal1', ['爆炸形一', 'Irregular seal 1']], ['irregularSeal2', ['爆炸形二', 'Irregular seal 2']],
  ] },
  { label: ['自由路径', 'Freeform paths'], items: [
    ['freeform', ['自由绘制', 'Freeform']], ['curve', ['曲线', 'Curve']],
  ] },
  { label: ['连接线', 'Connectors'], items: [
    ['straightConnector1', ['直线连接符', 'Straight connector']], ['bentConnector2', ['单折角连接符', 'One-bend connector']],
    ['bentConnector3', ['双折角连接符', 'Two-bend connector']], ['bentConnector4', ['三折角连接符', 'Three-bend connector']],
    ['bentConnector5', ['四折角连接符', 'Four-bend connector']], ['curvedConnector2', ['单弯曲连接符', 'One-curve connector']],
    ['curvedConnector3', ['双弯曲连接符', 'Two-curve connector']], ['curvedConnector4', ['三弯曲连接符', 'Three-curve connector']],
    ['curvedConnector5', ['四弯曲连接符', 'Four-curve connector']],
  ] },
  { label: ['线条与括号', 'Lines and brackets'], items: [
    ['line', ['直线', 'Line']], ['lineInv', ['反向直线', 'Inverse line']], ['arc', ['弧形', 'Arc']],
    ['leftBracket', ['左方括号', 'Left bracket']], ['rightBracket', ['右方括号', 'Right bracket']],
    ['leftBrace', ['左大括号', 'Left brace']], ['rightBrace', ['右大括号', 'Right brace']],
    ['bracketPair', ['双括号', 'Bracket pair']], ['bracePair', ['双大括号', 'Brace pair']],
  ] },
  { label: ['矩形与边框', 'Rectangles and frames'], items: [
    ['round1Rect', ['单圆角矩形', 'Single rounded corner']], ['round2SameRect', ['同侧双圆角矩形', 'Same-side rounded corners']],
    ['round2DiagRect', ['对角双圆角矩形', 'Diagonal rounded corners']],
    ['snipRoundRect', ['剪圆角矩形', 'Snipped and rounded rectangle']], ['snip1Rect', ['单剪角矩形', 'Single snipped corner']],
    ['snip2SameRect', ['同侧双剪角矩形', 'Same-side snipped corners']],
    ['snip2DiagRect', ['对角双剪角矩形', 'Diagonal snipped corners']], ['plaque', ['缺角矩形', 'Plaque']],
    ['foldedCorner', ['折角', 'Folded corner']], ['bevel', ['斜面', 'Bevel']], ['frame', ['图文框', 'Frame']],
    ['halfFrame', ['半框', 'Half frame']], ['corner', ['直角', 'Corner']], ['diagStripe', ['斜纹', 'Diagonal stripe']],
    ['cornerTabs', ['角部标签', 'Corner tabs']], ['squareTabs', ['方形标签', 'Square tabs']],
    ['plaqueTabs', ['凹角标签', 'Plaque tabs']],
  ] },
  { label: ['符号与立体形状', 'Symbols and solids'], items: [
    ['teardrop', ['泪滴', 'Teardrop']], ['pieWedge', ['扇形', 'Pie wedge']], ['pie', ['饼形', 'Pie']],
    ['blockArc', ['空心弧', 'Block arc']], ['donut', ['圆环', 'Donut']], ['noSmoking', ['禁止符', 'No smoking']],
    ['cube', ['立方体', 'Cube']], ['can', ['圆柱体', 'Can']], ['lightningBolt', ['闪电', 'Lightning bolt']],
    ['heart', ['心形', 'Heart']], ['sun', ['太阳', 'Sun']], ['moon', ['月亮', 'Moon']],
    ['smileyFace', ['笑脸', 'Smiley face']], ['chord', ['弦形', 'Chord']], ['cloud', ['云形', 'Cloud']],
    ['plus', ['十字形', 'Plus']], ['gear6', ['六齿齿轮', 'Gear 6']], ['gear9', ['九齿齿轮', 'Gear 9']],
    ['funnel', ['漏斗', 'Funnel']], ['mathPlus', ['加号', 'Math plus']], ['mathMinus', ['减号', 'Math minus']],
    ['mathMultiply', ['乘号', 'Math multiply']], ['mathDivide', ['除号', 'Math divide']],
    ['mathEqual', ['等号', 'Math equal']], ['mathNotEqual', ['不等号', 'Math not equal']], ['chartX', ['交叉标记', 'Chart x']],
    ['chartStar', ['星形标记', 'Chart star']], ['chartPlus', ['十字标记', 'Chart plus']],
  ] },
  { label: ['标注', 'Callouts'], items: [
    ['wedgeRectCallout', ['矩形标注', 'Rectangular callout']],
    ['wedgeRoundRectCallout', ['圆角矩形标注', 'Rounded rectangular callout']],
    ['wedgeEllipseCallout', ['椭圆标注', 'Oval callout']], ['cloudCallout', ['云形标注', 'Cloud callout']],
    ['leftArrowCallout', ['左箭头标注', 'Left arrow callout']], ['rightArrowCallout', ['右箭头标注', 'Right arrow callout']],
    ['upArrowCallout', ['上箭头标注', 'Up arrow callout']], ['downArrowCallout', ['下箭头标注', 'Down arrow callout']],
    ['leftRightArrowCallout', ['左右箭头标注', 'Left right arrow callout']],
    ['upDownArrowCallout', ['上下箭头标注', 'Up down arrow callout']],
    ['quadArrowCallout', ['四向箭头标注', 'Quad arrow callout']], ['callout1', ['直线标注', 'Callout 1']],
    ['callout2', ['单折线标注', 'Callout 2']], ['callout3', ['双折线标注', 'Callout 3']],
    ['accentCallout1', ['强调直线标注', 'Accent callout 1']], ['accentCallout2', ['强调单折线标注', 'Accent callout 2']],
    ['accentCallout3', ['强调双折线标注', 'Accent callout 3']], ['borderCallout1', ['带框直线标注', 'Border callout 1']],
    ['borderCallout2', ['带框单折线标注', 'Border callout 2']], ['borderCallout3', ['带框双折线标注', 'Border callout 3']],
    ['accentBorderCallout1', ['强调带框直线标注', 'Accent border callout 1']],
    ['accentBorderCallout2', ['强调带框单折线标注', 'Accent border callout 2']],
    ['accentBorderCallout3', ['强调带框双折线标注', 'Accent border callout 3']],
  ] },
  { label: ['旗帜与卷轴', 'Banners and scrolls'], items: [
    ['ribbon', ['下凸带形', 'Ribbon']], ['ribbon2', ['上凸带形', 'Ribbon 2']], ['ellipseRibbon', ['下弯带形', 'Ellipse ribbon']],
    ['ellipseRibbon2', ['上弯带形', 'Ellipse ribbon 2']], ['leftRightRibbon', ['左右箭头带形', 'Left right ribbon']],
    ['verticalScroll', ['竖卷轴', 'Vertical scroll']], ['horizontalScroll', ['横卷轴', 'Horizontal scroll']],
    ['wave', ['波形', 'Wave']], ['doubleWave', ['双波形', 'Double wave']],
  ] },
  { label: ['流程图', 'Flowchart'], items: [
    ['flowChartProcess', ['处理', 'Process']], ['flowChartDecision', ['判断', 'Decision']],
    ['flowChartInputOutput', ['数据', 'Input output']], ['flowChartPredefinedProcess', ['预定义过程', 'Predefined process']],
    ['flowChartInternalStorage', ['内部存储', 'Internal storage']], ['flowChartDocument', ['文档', 'Document']],
    ['flowChartMultidocument', ['多文档', 'Multidocument']], ['flowChartTerminator', ['开始或结束', 'Terminator']],
    ['flowChartPreparation', ['准备', 'Preparation']], ['flowChartManualInput', ['手动输入', 'Manual input']],
    ['flowChartManualOperation', ['手动操作', 'Manual operation']], ['flowChartConnector', ['连接符', 'Connector']],
    ['flowChartPunchedCard', ['穿孔卡片', 'Punched card']], ['flowChartPunchedTape', ['穿孔纸带', 'Punched tape']],
    ['flowChartSummingJunction', ['汇总连接', 'Summing junction']], ['flowChartOr', ['或者', 'Or']],
    ['flowChartCollate', ['对照', 'Collate']], ['flowChartSort', ['排序', 'Sort']],
    ['flowChartExtract', ['提取', 'Extract']], ['flowChartMerge', ['合并', 'Merge']],
    ['flowChartOfflineStorage', ['脱机存储', 'Offline storage']], ['flowChartOnlineStorage', ['联机存储', 'Online storage']],
    ['flowChartMagneticTape', ['磁带', 'Magnetic tape']], ['flowChartMagneticDisk', ['磁盘', 'Magnetic disk']],
    ['flowChartMagneticDrum', ['磁鼓', 'Magnetic drum']], ['flowChartDisplay', ['显示', 'Display']],
    ['flowChartDelay', ['延迟', 'Delay']], ['flowChartAlternateProcess', ['可选过程', 'Alternate process']],
    ['flowChartOffpageConnector', ['离页连接符', 'Offpage connector']],
  ] },
  { label: ['动作按钮', 'Action buttons'], items: [
    ['actionButtonBlank', ['空白按钮', 'Blank']], ['actionButtonHome', ['主页按钮', 'Home']],
    ['actionButtonHelp', ['帮助按钮', 'Help']], ['actionButtonInformation', ['信息按钮', 'Information']],
    ['actionButtonForwardNext', ['下一页按钮', 'Forward next']], ['actionButtonBackPrevious', ['上一页按钮', 'Back previous']],
    ['actionButtonEnd', ['末页按钮', 'End']], ['actionButtonBeginning', ['首页按钮', 'Beginning']],
    ['actionButtonReturn', ['返回按钮', 'Return']], ['actionButtonDocument', ['文档按钮', 'Document']],
    ['actionButtonSound', ['声音按钮', 'Sound']], ['actionButtonMovie', ['影片按钮', 'Movie']],
  ] },
] as const satisfies readonly { label: Caption; items: readonly OfficeOption[] }[];

const captions = new Map<string, Caption>(catalog.flatMap<OfficeOption>(group => [...group.items]));
const connectors = new Set(pptxInsertableConnectorPresets);
const insertable = new Set([...pptxInsertableShapePresets, ...pptxInsertableConnectorPresets]);
const recentKey = 'mokrew:pptx:recent-drawing-presets';
const namespace = 'http://www.w3.org/2000/svg';
const freeformPreview = { freeform: 'M 2,19 L 10,5 L 19,15 L 30,4', curve: 'M 2,19 C 11,0 16,0 19,13 C 22,25 26,18 30,5' };

function recentPresets(): string[] {
  try {
    const value: unknown = JSON.parse(localStorage.getItem(recentKey) ?? '[]');
    return isList(value) ? [...new Set(value.filter((id): id is string => typeof id === 'string' && insertable.has(id)))] : [];
  } catch {
    return [];
  }
}

export function rememberSlideDrawingPreset(preset: string): void {
  if (!insertable.has(preset)) return;
  try {
    localStorage.setItem(recentKey, JSON.stringify([preset, ...recentPresets().filter(id => id !== preset)].slice(0, 8)));
  } catch { /* The saved document is independent of optional workbench preferences. */ }
}

export async function openSlideShapePicker(tools: OfficeTools<SlideCommand>, anchor: HTMLElement, pick: (tool: SlideDrawingTool) => void,
  onClose: () => void, changePreset = false): Promise<void> {
  const { resolveDrawingShapeGeometry } = await import('@mokrew/document/drawing/shape-geometry-core');
  if (!anchor.isConnected) { onClose(); return }
  const panel = element('div', 'menu office-slide-shape-picker');
  panel.setAttribute('role', 'menu');
  panel.setAttribute('aria-label', tools.label(changePreset ? ['更改形状','Change shape'] : ['形状库', 'Shape gallery']));
  let dismiss: (() => void) | undefined;
  let dismissHint: (() => void) | undefined;
  let hintTimer: number | undefined;
  const hideHint = () => { clearTimeout(hintTimer); dismissHint?.(); dismissHint = undefined };

  function group(label: Caption, items: readonly OfficeOption[], recent = false): void {
    const list = element('div', 'office-slide-shape-category');
    const name = tools.label(label);
    list.setAttribute('role', 'group');
    list.setAttribute('aria-label', name);
    if (recent) list.dataset.slideRecentShapes = '';
    const heading = element('div', 'office-slide-shape-category-label', name);
    heading.setAttribute('aria-hidden', 'true');
    const grid = element('div', 'office-slide-shape-grid');
    for (const [preset, caption] of items) {
      const title = tools.label(caption);
      const custom = preset === 'freeform' || preset === 'curve' ? preset : undefined;
      if (changePreset && (custom || connectors.has(preset))) continue;
      const geometry = custom ? { paths: [{ d: freeformPreview[custom], fill: 'none', stroke: true }] }
        : resolveDrawingShapeGeometry({ kind: 'preset', preset, adjustments: [] }, 32, 24);
      const available = Boolean(custom || insertable.has(preset) && 'paths' in geometry);
      const tile = button(title, () => {
        if (!available) return;
        dismiss?.();
        pick(custom ? { kind: custom } : connectors.has(preset) ? { kind: 'connector', preset } : { kind: 'preset', preset });
      }, undefined, 'office-slide-shape-choice');
      tile.dataset.slideShapePreset = preset;
      tile.setAttribute('role', 'menuitem');
      tile.disabled = !available;
      const hint = available ? title : tools.label([`${title} · 暂不支持插入`, `${title} · Insertion unavailable`]);
      if (!available) tile.setAttribute('aria-description', hint);
      const vector = document.createElementNS(namespace, 'svg');
      vector.setAttribute('viewBox', '-2 -2 36 28');
      vector.setAttribute('aria-hidden', 'true');
      if ('paths' in geometry) for (const shape of geometry.paths) {
        const path = document.createElementNS(namespace, 'path');
        path.setAttribute('d', shape.d);
        path.setAttribute('fill', shape.fill === 'none' ? 'none' : 'var(--accent-fill)');
        path.setAttribute('stroke', shape.stroke ? 'currentColor' : 'none');
        vector.append(path);
      }
      tile.replaceChildren(vector);
      const schedule = () => {
        hideHint();
        hintTimer = window.setTimeout(() => {
          if (!tile.isConnected) return;
          const tooltip = element('div', 'workbench-hint', hint);
          tooltip.setAttribute('role', 'tooltip');
          dismissHint = tools.app.popups.open(tile, tooltip, false, false, 'bottom', undefined, true);
        }, 280);
      };
      tile.addEventListener('pointerenter', schedule);
      tile.addEventListener('pointerleave', hideHint);
      tile.addEventListener('focus', () => { if (tile.matches(':focus-visible')) schedule() });
      tile.addEventListener('blur', hideHint);
      grid.append(tile);
    }
    if (!grid.childElementCount) return;
    list.append(heading, grid);
    panel.append(list);
  }

  const recent = recentPresets().flatMap<OfficeOption>(preset => {
    const caption = captions.get(preset);
    return caption ? [[preset, caption]] : [];
  });
  if (recent.length) group(['最近使用', 'Recently used'], recent, true);
  for (const { label, items } of catalog) group(label, items);
  panel.addEventListener('keydown', event => {
    if (!['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) return;
    const tiles = [...panel.querySelectorAll<HTMLButtonElement>('.office-slide-shape-choice:not(:disabled)')];
    const current = document.activeElement;
    const index = tiles.findIndex(tile => tile === current);
    const grid = current?.parentElement;
    const columns = grid ? getComputedStyle(grid).gridTemplateColumns.split(' ').length : 1;
    const step = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -columns, ArrowDown: columns }[event.key];
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? tiles.length - 1 : index + (step ?? 0);
    event.preventDefault();
    tiles[Math.max(0, Math.min(tiles.length - 1, next))]?.focus();
  });
  dismiss = tools.app.popups.open(anchor, panel, true, false, 'bottom', () => { hideHint(); onClose() });
}
