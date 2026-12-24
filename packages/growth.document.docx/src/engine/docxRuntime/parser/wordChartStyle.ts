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
import { itemAt } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { diagramColor, paint, readWordDrawingPartRoot } from './wordDiagramDrawing.js';

type Node = NonNullable<Parameters<typeof paint>[0]>;
type Package = Parameters<typeof readWordDrawingPartRoot>[0] & {partTypes?: ReadonlyMap<string,string>};
type Relation = {id:string; type:string; targetMode?:string; resolvedTarget?:string};
type Palette = Record<string,string>;
const charts = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';
const link = 'http://schemas.microsoft.com/office/2012/relationships/';
const drawing = new Set<string>([ns.drawingml, ns.strictDrawingml]);
const children = (node?: Node) => node?.children.filter((item): item is Node => item.kind === 'element') ?? [];
const attr = (node: Node, key: string): string | undefined => getOoxmlAttribute(node, '', key);
const child = (node: Node | undefined, name: string) => children(node).find(el => el.name.namespaceUri === charts && el.name.localName === name);
const main = (node: Node | undefined, name: string) => children(node).find(el => drawing.has(el.name.namespaceUri) && el.name.localName === name);
const colors = new Set(['srgbClr','schemeClr','sysClr','prstClr','scrgbClr','hslClr']);

function stylePart(pkg: Package, relationships: readonly Relation[], role: 'chartStyle' | 'chartColorStyle') {
  const matches = relationships.filter(item => item.type === link + role);
  const relation = matches[0], path = relation?.resolvedTarget;
  if (matches.length !== 1 || !relation || relation.targetMode === 'External' || !path || !pkg.hasPart(path)) return;
  const contentType = pkg.partTypes?.get(path);
  if (contentType !== 'application/vnd.ms-office.' + role.toLowerCase() + '+xml') return;
  try {
    const root = readWordDrawingPartRoot(pkg, path);
    if (root?.name.namespaceUri !== charts || root.name.localName !== (role === 'chartStyle' ? role : 'colorStyle')) return;
    return {root, source:{partPath:path,relationshipId:relation.id,id:attr(root,'id')}};
  } catch { return } // A broken optional style must not prevent reading the chart or workbook.
}

function styleRole(node: Node, palette: Palette) {
  const refs = ['lnRef','fillRef','effectRef','fontRef'].flatMap(name => {
    const ref = child(node, name);
    if (!ref) return [];
    const source = child(ref,'styleClr') ?? children(ref).find(n => drawing.has(n.name.namespaceUri) && colors.has(n.name.localName));
    return [{name,index:attr(ref,'idx'),...(source && {
      kind:source.name.localName, value:attr(source,'val'), color:diagramColor(source,palette),
    })}];
  });
  const resolved = (key:string) => refs.find(ref => ref.name === key)?.color;
  const properties = child(node, 'spPr');
  const fill = paint(properties,palette) ?? resolved('fillRef');
  const line = paint(main(properties,'ln'),palette) ?? resolved('lnRef');
  const text = paint(child(node,'defRPr'),palette) ?? resolved('fontRef');
  return {refs,...(fill && {fill}),...(line && {line}),...(text && {text})};
}

// MS-ODRAWXML 2.8.3.2 orders each variation over the entire base palette.
// Resolve just the slots needed by this chart, including points in pie plots.
export function readWordChartStyle(pkg: Package, relationships: readonly Relation[], palette: Palette, slots:number) {
  const style = stylePart(pkg,relationships,'chartStyle');
  const color = stylePart(pkg,relationships,'chartColorStyle');
  const stylePartInfo = style && {
    ...style.source, roles:Object.fromEntries(children(style.root)
      .filter(entry => entry.name.namespaceUri === charts && child(entry,'fontRef'))
      .map(entry => [entry.name.localName, styleRole(entry,palette)])),
  };
  if (!color) return stylePartInfo ? {stylePart:stylePartInfo} : {};
  const base = children(color.root).filter(n => drawing.has(n.name.namespaceUri) && colors.has(n.name.localName));
  const variants = children(color.root).filter(n => n.name.namespaceUri === charts && n.name.localName === 'variation');
  const method = attr(color.root,'meth');
  const total = base.length * Math.max(1,variants.length);
  const cycle = method === 'cycle' ? Array.from({length:Math.min(total,slots)},(_,i) => {
    const root = itemAt(base, i % base.length);
    const effects = children(variants[Math.floor(i / base.length)]).filter(e => drawing.has(e.name.namespaceUri));
    return diagramColor({...root,children:[...root.children,...effects]},palette);
  }) : undefined;
  return {
    ...(stylePartInfo && {stylePart:stylePartInfo}),
    colorStyle:{...color.source,method,total,colors:base.map(node => ({
      kind:node.name.localName,value:attr(node,'val'),resolved:diagramColor(node,palette),
    })),variations:variants.map(node => children(node).filter(e => drawing.has(e.name.namespaceUri)).map(e => ({
      kind:e.name.localName,value:attr(e,'val'),
    }))),...(cycle && {cycle})},
  };
}

export function chartTheme(source: Node, palette: Palette) {
  const scheme = main(source, 'clrScheme');
  if (!scheme) return palette;
  const result = {...palette};
  for (const slot of children(scheme)) {
    if (!drawing.has(slot.name.namespaceUri)) continue;
    const color = diagramColor(children(slot)[0],palette);
    if (color && /^#[a-f\d]{6}$/iu.test(color)) result[slot.name.localName] = color.slice(1);
  }
  return result;
}
