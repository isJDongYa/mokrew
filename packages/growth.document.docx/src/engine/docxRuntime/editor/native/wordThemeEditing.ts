import { editThemeDrawingOptions } from '../../wordDrawingOptions.js';
import { wordNodes } from './wordNodes.js';
import { posix } from 'node:path';
import { OOXML_NAMESPACE, childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/xmlAst';
import { findRelatedWordPart } from './wordDocumentEditor.part03.js';
import { ensureContentTypeOverride, ensurePartRelationship } from './wordDocumentEditor.part09.js';
import { wordDefaultPalette, wordThemeFontRoles, wordThemeRoot, wordThemeSlots } from '../../parser/wordTheme.js';
import type { WordThemeElement } from '../../parser/wordTheme.js';

const themeMime = 'application/vnd.openxmlformats-officedocument.theme+xml';
const elements = 'themeElements';
const raw = (name: string) => ooxmlName('', name, '');
type ThemePartChanges = OoxmlPartDrafts & { inspect: OoxmlPartDrafts['read'] };

function defaults(namespace: string) {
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
  return { kind:'document', children:[root] } as ReturnType<ThemePartChanges['read']>;
}

const keys = (value: unknown) => value && typeof value === 'object' && !Array.isArray(value) ? Object.entries(value) : [];
const fontFace = (value: unknown) => typeof value === 'string' && value.length <= 64 && !/[\u0000-\u001f\u007f]/u.test(value);
export function wordThemeRequest(command: Record<string,unknown>) {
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
  return { colors, fonts, colorName: typeof command.colorName === 'string' ? command.colorName.trim() : undefined,
    fontName: typeof command.fontName === 'string' ? command.fontName.trim() : undefined };
}

export function writeWordTheme(entries: Map<string, Uint8Array>, changes: ThemePartChanges,
  main: string, strict: boolean, command: Record<string,unknown>): void {
  const update = wordThemeRequest(command);
  let path = findRelatedWordPart(entries, main, /\/theme$/u, changes);
  const namespace = strict ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  if (command.drawingOptions !== undefined) {
    if (!path || !changes.has(path)) throw new Error('The DOCX theme no longer exists');
    const theme = changes.read(path);
    const root = wordThemeRoot(theme);
    if (!root || root.name.namespaceUri !== namespace) throw new Error('Inconsistent DOCX theme root');
    editThemeDrawingOptions(root,command.drawingOptions);
    changes.write(path,theme);
    return;
  }
  if (!path) {
    const parent = posix.dirname(main);
    let index = 1;
    do { path = posix.join(parent, 'theme', 'theme' + String(index++) + '.xml') } while (changes.has(path));
    const office = strict ? 'http://purl.oclc.org/ooxml/officeDocument/relationships' : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    ensurePartRelationship(entries, main, office + '/theme', posix.relative(parent, path), undefined, changes);
  }
  const existing = changes.has(path);
  const theme = existing ? changes.read(path) : defaults(namespace);
  if (!existing) ensureContentTypeOverride(entries, '/' + path, themeMime, changes);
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
      const replacement = ooxmlElement(drawing('srgbClr')) as unknown as WordThemeElement;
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
  if (update.fontName) setOoxmlAttribute(fonts,raw('name'),update.fontName);
  changes.write(path, theme);
}
