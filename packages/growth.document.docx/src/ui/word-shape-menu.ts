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
import { lineMarker, svg as svgNode } from '@mokrew/document/ui/office-svg';
import { element, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

type Shape = readonly [preset: string, chinese: string, english: string];

const common: readonly Shape[] = [
  ['rect', '矩形', 'Rectangle'],
  ['roundRect', '圆角矩形', 'Rounded rectangle'],
  ['ellipse', '椭圆', 'Ellipse'],
  ['diamond', '菱形', 'Diamond'],
  ['triangle', '三角形', 'Triangle'],
  ['rightArrow', '右箭头', 'Right arrow'],
  ['upArrow', '上箭头', 'Up arrow']
];

const groups: readonly [Caption, readonly Shape[]][] = [
  [['线条与连接符', 'Lines and connectors'], [
    ['line', '直线', 'Line'],
    ['lineInv', '反向直线', 'Inverse line'],
    ['straightConnector1', '直线连接符', 'Straight connector 1'],
    ['bentConnector2', '一折连接符', 'Bent connector 2'],
    ['bentConnector3', '二折连接符', 'Bent connector 3'],
    ['bentConnector4', '三折连接符', 'Bent connector 4'],
    ['bentConnector5', '四折连接符', 'Bent connector 5'],
    ['curvedConnector2', '单弯连接符', 'Curved connector 2'],
    ['curvedConnector3', '双弯连接符', 'Curved connector 3'],
    ['curvedConnector4', '三弯连接符', 'Curved connector 4'],
    ['curvedConnector5', '四弯连接符', 'Curved connector 5']
  ]],
  [['矩形和多边形', 'Rectangles and polygons'], [
    ['rtTriangle', '直角三角形', 'Right triangle'],
    ['parallelogram', '平行四边形', 'Parallelogram'],
    ['trapezoid', '梯形', 'Trapezoid'],
    ['nonIsoscelesTrapezoid', '不等腰梯形', 'Non isosceles trapezoid'],
    ['pentagon', '五边形', 'Pentagon'],
    ['hexagon', '六边形', 'Hexagon'],
    ['heptagon', '七边形', 'Heptagon'],
    ['octagon', '八边形', 'Octagon'],
    ['decagon', '十边形', 'Decagon'],
    ['dodecagon', '十二边形', 'Dodecagon'],
    ['round1Rect', '单圆角矩形', 'Round 1rect'],
    ['round2SameRect', '同侧圆角矩形', 'Round 2same rect'],
    ['round2DiagRect', '对角圆角矩形', 'Round 2diag rect'],
    ['snipRoundRect', '剪角圆角矩形', 'Snip round rect'],
    ['snip1Rect', '单剪角矩形', 'Snip 1rect'],
    ['snip2SameRect', '同侧剪角矩形', 'Snip 2same rect'],
    ['snip2DiagRect', '对角剪角矩形', 'Snip 2diag rect'],
    ['plaque', '缺角矩形', 'Plaque']
  ]],
  [['基本形状', 'Basic shapes'], [
    ['teardrop', '泪滴', 'Teardrop'],
    ['homePlate', '五边箭头', 'Home plate'],
    ['chevron', '燕尾箭头', 'Chevron'],
    ['pieWedge', '扇形区', 'Pie wedge'],
    ['pie', '饼形', 'Pie'],
    ['blockArc', '空心弧', 'Block arc'],
    ['donut', '圆环', 'Donut'],
    ['noSmoking', '禁止符', 'No smoking'],
    ['cube', '立方体', 'Cube'],
    ['can', '圆柱体', 'Can'],
    ['lightningBolt', '闪电', 'Lightning bolt'],
    ['heart', '心形', 'Heart'],
    ['sun', '太阳', 'Sun'],
    ['moon', '月亮', 'Moon'],
    ['smileyFace', '笑脸', 'Smiley face'],
    ['foldedCorner', '折角', 'Folded corner'],
    ['bevel', '斜面', 'Bevel'],
    ['frame', '图文框', 'Frame'],
    ['halfFrame', '半框', 'Half frame'],
    ['corner', '直角', 'Corner'],
    ['diagStripe', '对角条纹', 'Diag stripe'],
    ['chord', '弦形', 'Chord'],
    ['arc', '弧形', 'Arc'],
    ['cloud', '云朵', 'Cloud']
  ]],
  [['箭头', 'Arrows'], [
    ['leftArrow', '左箭头', 'Left arrow'],
    ['downArrow', '下箭头', 'Down arrow'],
    ['stripedRightArrow', '条纹右箭头', 'Striped right arrow'],
    ['notchedRightArrow', '燕尾右箭头', 'Notched right arrow'],
    ['bentUpArrow', '折向上箭头', 'Bent up arrow'],
    ['leftRightArrow', '左右箭头', 'Left right arrow'],
    ['upDownArrow', '上下箭头', 'Up down arrow'],
    ['leftUpArrow', '左上箭头', 'Left up arrow'],
    ['leftRightUpArrow', '左右上箭头', 'Left right up arrow'],
    ['quadArrow', '四向箭头', 'Quad arrow'],
    ['bentArrow', '折角箭头', 'Bent arrow'],
    ['uturnArrow', 'U形箭头', 'Uturn arrow'],
    ['circularArrow', '环形箭头', 'Circular arrow'],
    ['leftCircularArrow', '反向环形箭头', 'Left circular arrow'],
    ['leftRightCircularArrow', '双向环形箭头', 'Left right circular arrow'],
    ['curvedRightArrow', '右弧形箭头', 'Curved right arrow'],
    ['curvedLeftArrow', '左弧形箭头', 'Curved left arrow'],
    ['curvedUpArrow', '上弧形箭头', 'Curved up arrow'],
    ['curvedDownArrow', '下弧形箭头', 'Curved down arrow'],
    ['swooshArrow', '弧形燕尾箭头', 'Swoosh arrow']
  ]],
  [['标注', 'Callouts'], [
    ['leftArrowCallout', '左箭头标注', 'Left arrow callout'],
    ['rightArrowCallout', '右箭头标注', 'Right arrow callout'],
    ['upArrowCallout', '上箭头标注', 'Up arrow callout'],
    ['downArrowCallout', '下箭头标注', 'Down arrow callout'],
    ['leftRightArrowCallout', '左右箭头标注', 'Left right arrow callout'],
    ['upDownArrowCallout', '上下箭头标注', 'Up down arrow callout'],
    ['quadArrowCallout', '四向箭头标注', 'Quad arrow callout'],
    ['callout1', '直线标注', 'Callout 1'],
    ['callout2', '折线标注', 'Callout 2'],
    ['callout3', '双折线标注', 'Callout 3'],
    ['accentCallout1', '带强调线直线标注', 'Accent callout 1'],
    ['accentCallout2', '带强调线折线标注', 'Accent callout 2'],
    ['accentCallout3', '带强调线双折线标注', 'Accent callout 3'],
    ['borderCallout1', '带框直线标注', 'Border callout 1'],
    ['borderCallout2', '带框折线标注', 'Border callout 2'],
    ['borderCallout3', '带框双折线标注', 'Border callout 3'],
    ['accentBorderCallout1', '带框强调直线标注', 'Accent border callout 1'],
    ['accentBorderCallout2', '带框强调折线标注', 'Accent border callout 2'],
    ['accentBorderCallout3', '带框强调双折线标注', 'Accent border callout 3'],
    ['wedgeRectCallout', '矩形标注', 'Wedge rect callout'],
    ['wedgeRoundRectCallout', '圆角矩形标注', 'Wedge round rect callout'],
    ['wedgeEllipseCallout', '椭圆标注', 'Wedge ellipse callout'],
    ['cloudCallout', '云形标注', 'Cloud callout']
  ]],
  [['星与旗帜', 'Stars and banners'], [
    ['star4', '四角星', 'Star 4'],
    ['star5', '五角星', 'Star 5'],
    ['star6', '六角星', 'Star 6'],
    ['star7', '七角星', 'Star 7'],
    ['star8', '八角星', 'Star 8'],
    ['star10', '十角星', 'Star 10'],
    ['star12', '十二角星', 'Star 12'],
    ['star16', '十六角星', 'Star 16'],
    ['star24', '二十四角星', 'Star 24'],
    ['star32', '三十二角星', 'Star 32'],
    ['irregularSeal1', '爆炸形一', 'Irregular seal 1'],
    ['irregularSeal2', '爆炸形二', 'Irregular seal 2'],
    ['ribbon', '下凸带形', 'Ribbon'],
    ['ribbon2', '上凸带形', 'Ribbon 2'],
    ['ellipseRibbon', '下弧带形', 'Ellipse ribbon'],
    ['ellipseRibbon2', '上弧带形', 'Ellipse ribbon 2'],
    ['leftRightRibbon', '左右带形', 'Left right ribbon'],
    ['verticalScroll', '竖卷轴', 'Vertical scroll'],
    ['horizontalScroll', '横卷轴', 'Horizontal scroll'],
    ['wave', '波形', 'Wave'],
    ['doubleWave', '双波形', 'Double wave']
  ]],
  [['流程图', 'Flowchart'], [
    ['flowChartProcess', '处理', 'Flow chart process'],
    ['flowChartDecision', '判断', 'Flow chart decision'],
    ['flowChartInputOutput', '数据', 'Flow chart input output'],
    ['flowChartPredefinedProcess', '预定义过程', 'Flow chart predefined process'],
    ['flowChartInternalStorage', '内部存储', 'Flow chart internal storage'],
    ['flowChartDocument', '文档', 'Flow chart document'],
    ['flowChartMultidocument', '多文档', 'Flow chart multidocument'],
    ['flowChartTerminator', '开始或结束', 'Flow chart terminator'],
    ['flowChartPreparation', '准备', 'Flow chart preparation'],
    ['flowChartManualInput', '手动输入', 'Flow chart manual input'],
    ['flowChartManualOperation', '手动操作', 'Flow chart manual operation'],
    ['flowChartConnector', '连接符', 'Flow chart connector'],
    ['flowChartPunchedCard', '穿孔卡', 'Flow chart punched card'],
    ['flowChartPunchedTape', '穿孔带', 'Flow chart punched tape'],
    ['flowChartSummingJunction', '汇总连接', 'Flow chart summing junction'],
    ['flowChartOr', '或者', 'Flow chart or'],
    ['flowChartCollate', '对照', 'Flow chart collate'],
    ['flowChartSort', '排序', 'Flow chart sort'],
    ['flowChartExtract', '提取', 'Flow chart extract'],
    ['flowChartMerge', '合并', 'Flow chart merge'],
    ['flowChartOfflineStorage', '脱机存储', 'Flow chart offline storage'],
    ['flowChartOnlineStorage', '联机存储', 'Flow chart online storage'],
    ['flowChartMagneticTape', '磁带', 'Flow chart magnetic tape'],
    ['flowChartMagneticDisk', '磁盘', 'Flow chart magnetic disk'],
    ['flowChartMagneticDrum', '磁鼓', 'Flow chart magnetic drum'],
    ['flowChartDisplay', '显示', 'Flow chart display'],
    ['flowChartDelay', '延迟', 'Flow chart delay'],
    ['flowChartAlternateProcess', '可选过程', 'Flow chart alternate process'],
    ['flowChartOffpageConnector', '离页连接符', 'Flow chart offpage connector']
  ]],
  [['操作按钮', 'Action buttons'], [
    ['actionButtonBlank', '空白按钮', 'Action button blank'],
    ['actionButtonHome', '主页按钮', 'Action button home'],
    ['actionButtonHelp', '帮助按钮', 'Action button help'],
    ['actionButtonInformation', '信息按钮', 'Action button information'],
    ['actionButtonForwardNext', '前进按钮', 'Action button forward next'],
    ['actionButtonBackPrevious', '后退按钮', 'Action button back previous'],
    ['actionButtonEnd', '结束按钮', 'Action button end'],
    ['actionButtonBeginning', '开始按钮', 'Action button beginning'],
    ['actionButtonReturn', '返回按钮', 'Action button return'],
    ['actionButtonDocument', '文档按钮', 'Action button document'],
    ['actionButtonSound', '声音按钮', 'Action button sound'],
    ['actionButtonMovie', '影片按钮', 'Action button movie']
  ]],
  [['括号和运算符', 'Brackets and operators'], [
    ['leftBracket', '左中括号', 'Left bracket'],
    ['rightBracket', '右中括号', 'Right bracket'],
    ['leftBrace', '左大括号', 'Left brace'],
    ['rightBrace', '右大括号', 'Right brace'],
    ['bracketPair', '双中括号', 'Bracket pair'],
    ['bracePair', '双大括号', 'Brace pair'],
    ['plus', '十字形', 'Plus'],
    ['mathPlus', '加号', 'Math plus'],
    ['mathMinus', '减号', 'Math minus'],
    ['mathMultiply', '乘号', 'Math multiply'],
    ['mathDivide', '除号', 'Math divide'],
    ['mathEqual', '等号', 'Math equal'],
    ['mathNotEqual', '不等号', 'Math not equal']
  ]],
  [['齿轮与其他符号', 'Gears and symbols'], [
    ['gear6', '六齿齿轮', 'Gear 6'],
    ['gear9', '九齿齿轮', 'Gear 9'],
    ['funnel', '漏斗', 'Funnel'],
    ['cornerTabs', '角形标签', 'Corner tabs'],
    ['squareTabs', '方形标签', 'Square tabs'],
    ['plaqueTabs', '缺角标签', 'Plaque tabs'],
    ['chartX', '交叉标记', 'Chart x'],
    ['chartStar', '星形标记', 'Chart star'],
    ['chartPlus', '加号标记', 'Chart plus']
  ]]
];

export function wordPictureShapeNames() {
  return [...common,...groups.flatMap(([,shapes])=>shapes)];
}

// Keep the large DrawingML definitions off the typing path. The popup requests
// previews only for the visible group, using the same paths as the page.
function preview(preset: string, label: string, gallery: boolean, tail=false) {
  const host = element('span', gallery ? 'word-shape-sample word-shape-tile' : 'word-shape-sample');
  host.title=label;
  if(tail)host.dataset.wordLineArrow='triangle';
  else host.dataset.wordShapePreset = preset;
  host.setAttribute('aria-hidden', 'true');
  void import('@mokrew/document/drawing/shape-geometry-core').then(({ resolveDrawingShapeGeometry }) => {
    if (!host.isConnected) return;
    const geometry = resolveDrawingShapeGeometry({ kind: 'preset', preset, adjustments: [] }, 32, 26);
    if (!('paths' in geometry)) return;
    const namespace = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(namespace, 'svg');
    svg.setAttribute('viewBox', '-2 -2 36 30');
    svg.setAttribute('stroke-linejoin', 'round');
    svg.setAttribute('stroke-width', '1.4');
    for (const item of geometry.paths) {
      const path = document.createElementNS(namespace, 'path');
      path.setAttribute('d', item.d);
      path.setAttribute('fill', item.fill === 'none' ? 'none' : 'currentColor');
      path.setAttribute('fill-opacity', '0.2');
      path.setAttribute('stroke', item.stroke ? 'currentColor' : 'none');
      if(tail){
        const defs=svgNode('defs');
        const id=lineMarker(defs,{type:'triangle'},'currentColor');
        if(id)path.setAttribute('marker-end',id);
        svg.append(defs);
      }
      svg.append(path);
    }
    host.append(svg);
    // Leader lines can extend outside a callout's nominal bounding rectangle.
    if (preset.toLowerCase().includes('callout')) {
      const bounds = svg.getBBox();
      svg.setAttribute('viewBox', [bounds.x - 2, bounds.y - 2, bounds.width + 4, bounds.height + 4].join(' '));
    }
  });
  return host;
}

export const wordCanvasDrawing=(tools:OfficeTools)=>({
  kind:'word.insertCanvas',name:tools.label(['绘图画布','Drawing canvas']),width:300,height:180,
});

export function wordShapeMenu(tools: OfficeTools, place: (geometry: string, name: string, tailEnd?: string) => void): MenuAction[] {
  const item = ([geometry, zh, en]: Shape, gallery: boolean): MenuAction => {
    const label = tools.label([zh, en]);
    return { label, run: () => place(geometry, label), sample: () => preview(geometry, label, gallery) };
  };
  // Ribbon refreshes are frequent. Defer building the complete gallery until
  // the user actually opens the menu.
  const categories = groups.map(([title, entries], index) => {
    let items: MenuAction[] | undefined;
    return { label: tools.label(title), separated: index === 0, run: () => {},
      get children() {
        if(!items) {
          items=entries.map(shape=>item(shape,true));
          if(index===0) {
            const label=tools.label(['带箭头直线','Line arrow']);
            items.splice(1,0,{label,run:()=>place('line',label,'triangle'),sample:()=>preview('line',label,true,true)});
          }
        }
        return items;
      } };
  });
  return [...common.map(shape => item(shape, false)), ...categories];
}
