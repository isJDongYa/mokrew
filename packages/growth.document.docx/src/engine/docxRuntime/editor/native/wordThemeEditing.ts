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
import { itemAt, isObject } from '@mokrew/contracts/field-values';
import type { WordCommand, WordPartChanges } from '../../wordTypes.js';
import { editThemeDrawingOptions } from '../../wordDrawingOptions.js';
import { wordNodes } from '../../ast/wordNodes.js';
import { posix } from 'node:path';
import { OOXML_NAMESPACE, childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { findRelatedWordPart } from './wordDocumentEditor.part03.js';
import { ensureContentTypeOverride, ensurePartRelationship } from './wordDocumentEditor.part09.js';
import { removeObsoleteThemeId, wordDefaultPalette, wordThemeFontRoles, wordThemeRoot, wordThemeSlots } from '../../parser/wordTheme.js';
import type { WordThemeElement } from '../../parser/wordTheme.js';

const themeMime = 'application/vnd.openxmlformats-officedocument.theme+xml';
const elements = 'themeElements';
const raw = (name: string) => ooxmlName('', name, '');
type ThemePartChanges = WordPartChanges;

function defaults(namespace: string): ReturnType<ThemePartChanges['read']> {
  const { node, declarations } = wordNodes({ a:namespace });
  const colors = wordThemeSlots.map(slot => node('a:' + slot,{},[node('a:srgbClr',{val:wordDefaultPalette[slot]})]));
  const fonts = ['major','minor'].map((group,index) => node('a:' + group + 'Font',{},[
    node('a:latin',{typeface:index ? 'Arial' : 'Georgia'}), node('a:ea',{typeface:''}), node('a:cs',{typeface:''}),
  ]));
  const fill = () => node('a:solidFill',{},[node('a:schemeClr',{val:'phClr'})]);
  const lines = [6350,12700,19050].map(w => node('a:ln',{w},[fill()]));
  const scheme = { name:'mokrew' };
  const formatting = node('a:fmtScheme',scheme,[
    node('a:fillStyleLst',{},[fill(),fill(),fill()]), node('a:lnStyleLst',{},lines),
    node('a:effectStyleLst',{},lines.map(() => node('a:effectStyle',{},[node('a:effectLst')]))),
    node('a:bgFillStyleLst',{},[fill(),fill(),fill()]),
  ]);
  const root = node('a:theme',{...declarations,...scheme},[node('a:themeElements',{},[
    node('a:clrScheme',scheme,colors), node('a:fontScheme',scheme,fonts), formatting,
  ])]);
  return { kind:'document', children:[root] };
}

const effectStyles = {
  minimal:{name:'Minimal',width:[6350,12700,19050],depth:0,blur:0,alpha:0},
  soft:{name:'Soft',width:[12700,19050,25400],depth:19050,blur:38100,alpha:24000},
  raised:{name:'Raised',width:[19050,31750,44450],depth:38100,blur:63500,alpha:41000},
} as const;
type EffectStyle = keyof typeof effectStyles;

function replaceEffects(elements:WordThemeElement, key:EffectStyle) {
  const ns=elements.name.namespaceUri;
  const matrix=firstOoxmlElement(elements,ns,'fmtScheme');
  const lns=matrix&&firstOoxmlElement(matrix,ns,'lnStyleLst');
  const styles=matrix&&firstOoxmlElement(matrix,ns,'effectStyleLst');
  const lines=lns?childOoxmlElements(lns,ns,'ln'):[];
  const effects:WordThemeElement[]=styles?childOoxmlElements(styles,ns,'effectStyle'):[];
  if(!matrix || lines.length<3 || effects.length<3)
    throw new Error('文档主题未定义完整的轮廓与效果样式');
  const preset=effectStyles[key];
  function create(host:WordThemeElement, local:string, attrs:Record<string,string|number>={}){
    const node=ooxmlElement(ooxmlName(host.name.prefix,local,ns));
    for(const [name,value] of Object.entries(attrs))setOoxmlAttribute(node,raw(name),String(value));
    return node;
  }
  for(const [i,width] of preset.width.entries()) {
    const style=itemAt(effects, i);
    if(firstOoxmlElement(style,ns,'effectDag'))
      throw new Error('主题含有效果图，无法安全替换阴影。请单独修改配色或字体。');
    setOoxmlAttribute(itemAt(lines, i),raw('w'),String(width));
    let list=firstOoxmlElement(style,ns,'effectLst');
    if(!list&&preset.depth){
      list=create(style,'effectLst');
      style.children.unshift(list);
    }
    if(!list)continue;
    const shadows=childOoxmlElements(list,ns,'outerShdw');
    if(shadows.length>1)throw new Error('主题的同一效果样式包含多个外阴影');
    const previous=shadows[0];
    if(!preset.depth){
      if(previous)list.children.splice(list.children.indexOf(previous),1);
      continue;
    }
    const shadow=create(list,'outerShdw',{dist:preset.depth*(i+1),blurRad:preset.blur*(i+1),dir:2700000,rotWithShape:0});
    const ink=create(shadow,'srgbClr',{val:'000000'});
    ink.children.push(create(ink,'alpha',{val:preset.alpha}));
    shadow.children.push(ink);
    if(previous)list.children.splice(list.children.indexOf(previous),1,shadow);
    else {
      const after=list.children.findIndex(item=>'name' in item && item.name.namespaceUri===ns &&
        ['prstShdw','reflection','softEdge'].includes(item.name.localName));
      list.children.splice(after<0?list.children.length:after,0,shadow);
    }
  }
  setOoxmlAttribute(matrix,raw('name'),preset.name);
}

const keys = (value: unknown) => isObject(value) ? Object.entries(value) : [];
const fontFace = (value: unknown) => typeof value === 'string' && value.length <= 64 && !/[\u0000-\u001f\u007f]/u.test(value);
export function wordThemeRequest(command: WordCommand<'word.setDocumentTheme'>) {
  if (command.removeObsoleteId !== undefined && (typeof command.removeObsoleteId !== 'string' ||
      Object.keys(command).some(key => !['kind','removeObsoleteId'].includes(key)))) {
    throw new TypeError('Remove the original theme identifier separately');
  }
  if (command.drawingOptions !== undefined &&
      Object.keys(command).some(key => !['kind','drawingOptions'].includes(key))) {
    throw new TypeError('Edit detailed theme properties separately from a palette replacement');
  }
  const colors = Object.fromEntries(keys(command.colors).map(([slot, value]) => {
    if (!wordThemeSlots.some(name=>name===slot) || typeof value !== 'string' || !/^#?[0-9a-f]{6}$/iu.test(value)) {
      throw new TypeError('Invalid DOCX theme color');
    }
    return [slot,value.replace(/^#/u,'').toUpperCase()];
  }));
  const fonts = Object.fromEntries(keys(command.fonts).map(([group,value]) => {
    if (group !== 'major' && group !== 'minor') throw new TypeError('Invalid DOCX theme font group');
    return [group,Object.fromEntries(keys(value).map(([role,font]) => {
      if (!wordThemeFontRoles.some(name=>name===role) || !fontFace(font) || role === 'latin' && !String(font).trim()) {
        throw new TypeError('Invalid DOCX theme typeface');
      }
      return [role,String(font).trim()];
    }))];
  }));
  for (const name of [command.colorName,command.fontName]) {
    if (name !== undefined && (!fontFace(name) || !String(name).trim())) throw new TypeError('Enter a name for the Word theme scheme');
  }
  if (command.effects!==undefined && (typeof command.effects!=='string'||!Object.hasOwn(effectStyles,command.effects)))
    throw new TypeError('Invalid DOCX theme effects');
  return { colors, fonts, effects:command.effects, colorName: typeof command.colorName === 'string' ? command.colorName.trim() : undefined,
    fontName: typeof command.fontName === 'string' ? command.fontName.trim() : undefined };
}

export function writeWordTheme(changes: ThemePartChanges,
  main: string, strict: boolean, command: WordCommand<'word.setDocumentTheme'>): void {
  const update = wordThemeRequest(command);
  let path = findRelatedWordPart(changes, main, /\/theme$/u);
  const namespace = strict ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  if (command.drawingOptions !== undefined || command.removeObsoleteId !== undefined) {
    if (!path || !changes.has(path)) throw new Error('The DOCX theme no longer exists');
    const theme = changes.read(path);
    const root = wordThemeRoot(theme);
    if (!root || root.name.namespaceUri !== namespace) throw new Error('Inconsistent DOCX theme root');
    if (typeof command.removeObsoleteId==='string') removeObsoleteThemeId(root,command.removeObsoleteId);
    else editThemeDrawingOptions(root,command.drawingOptions);
    changes.write(path,theme);
    return;
  }
  if (!path) {
    const parent = posix.dirname(main);
    let index = 1;
    do { path = posix.join(parent, 'theme', 'theme' + String(index++) + '.xml') } while (changes.has(path));
    const office = strict ? 'http://purl.oclc.org/ooxml/officeDocument/relationships' : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    ensurePartRelationship(changes, main, office + '/theme', posix.relative(parent, path), undefined);
  }
  const existing = changes.has(path);
  const theme = existing ? changes.read(path) : defaults(namespace);
  if (!existing) ensureContentTypeOverride(changes, '/' + path, themeMime);
  const root = wordThemeRoot(theme);
  if (!root) throw new Error('The DOCX theme part has no DrawingML theme root');
  const ns = root.name.namespaceUri;
  const style = firstOoxmlElement(root,ns,elements);
  const colors = style && firstOoxmlElement(style,ns,'clrScheme');
  const fonts = style && firstOoxmlElement(style,ns,'fontScheme');
  if (!style || !colors || !fonts) throw new Error('The DOCX theme is missing its color or font scheme');
  const drawing = (name:string) => ooxmlName(colors.name.prefix,name,ns);
  for (const [slot,value] of Object.entries(update.colors)) {
    const child = firstOoxmlElement(colors,ns,slot);
    if (!child) throw new Error('The DOCX theme is missing color slot '+slot);
    const existing = childOoxmlElements(child,ns,undefined)[0];
    if (existing?.name.localName === 'srgbClr') setOoxmlAttribute(existing,raw('val'),value);
    else {
      const replacement = ooxmlElement(drawing('srgbClr'));
      setOoxmlAttribute(replacement,raw('val'),value);
      if (existing) child.children.splice(child.children.indexOf(existing),1,replacement);
      else child.children.unshift(replacement);
    }
  }
  for (const [name,roles] of Object.entries(update.fonts)) {
    const group = firstOoxmlElement(fonts,ns,name+'Font');
    if (!group) throw new Error('The DOCX theme is missing font group '+name);
    for (const [role,face] of Object.entries(roles)) {
      const child = firstOoxmlElement(group,ns,role);
      if (!child) throw new Error('The DOCX theme is missing typeface role '+role);
      if (getOoxmlAttribute(child,undefined,'typeface') !== face) setOoxmlAttribute(child,raw('typeface'),face);
    }
  }
  if (update.colorName) setOoxmlAttribute(colors,raw('name'),update.colorName);
  if (update.effects) replaceEffects(style,update.effects);
  if (update.fontName) setOoxmlAttribute(fonts,raw('name'),update.fontName);
  changes.write(path, theme);
}
