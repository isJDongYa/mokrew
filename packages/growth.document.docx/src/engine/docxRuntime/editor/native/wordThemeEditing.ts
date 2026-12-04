import { posix } from 'node:path';
import { OOXML_NAMESPACE, childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName,
  parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { officePackageFromArchive, readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';
import { ensureContentTypeOverride, ensurePartRelationship } from './wordDocumentEditor.part09.js';
import { wordDefaultPalette, wordThemeFontRoles, wordThemeRoot, wordThemeSlots } from '../../parser/wordTheme.js';
import type { WordThemeElement } from '../../parser/wordTheme.js';

const themeMime = 'application/vnd.openxmlformats-officedocument.theme+xml';
const elements = 'themeElements';
const raw = (name: string) => ooxmlName('', name, '');

function defaults(namespace: string): string {
  const colors = wordThemeSlots.map(slot => '<a:'+slot+'><a:srgbClr val="'+wordDefaultPalette[slot]+'"/></a:'+slot+'>').join('');
  const fonts = ['major','minor'].map((group,index) =>
    '<a:'+group+'Font><a:latin typeface="'+(index ? 'Arial' : 'Georgia')+'"/><a:ea typeface=""/><a:cs typeface=""/></a:'+group+'Font>').join('');
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const lines = [6350,12700,19050].map(width => '<a:ln w="'+width+'">'+fill+'</a:ln>').join('');
  return '<a:theme xmlns:a="'+namespace+'" name="mokrew"><a:themeElements>'
    +'<a:clrScheme name="mokrew">'+colors+'</a:clrScheme><a:fontScheme name="mokrew">'+fonts+'</a:fontScheme>'
    +'<a:fmtScheme name="mokrew"><a:fillStyleLst>'+fill.repeat(3)+'</a:fillStyleLst><a:lnStyleLst>'+lines+'</a:lnStyleLst>'
    +'<a:effectStyleLst>'+'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)+'</a:effectStyleLst>'
    +'<a:bgFillStyleLst>'+fill.repeat(3)+'</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>';
}

const keys = (value: unknown) => value && typeof value === 'object' && !Array.isArray(value) ? Object.entries(value) : [];
const fontFace = (value: unknown) => typeof value === 'string' && value.length <= 64 && !/[\u0000-\u001f\u007f]/u.test(value);
export function wordThemeRequest(command: Record<string,unknown>) {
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

export function writeWordTheme(entries: Map<string,Uint8Array>, pkg: ReturnType<typeof officePackageFromArchive>,
  main: string, strict: boolean, command: Record<string,unknown>): void {
  const update = wordThemeRequest(command);
  let path = [...parseRelationships(pkg,main).values()].find(relation =>
    relation.type.endsWith('/theme') && relation.targetMode !== 'External' && pkg.hasPart(relation.target))?.target;
  const namespace = strict ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  const replacing = Boolean(path);
  if (!path) {
    const parent = posix.dirname(main);
    let index = 1;
    do { path = posix.join(parent,'theme','theme'+String(index++)+'.xml') } while (pkg.hasPart(path));
    const office = strict ? 'http://purl.oclc.org/ooxml/officeDocument/relationships' : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    ensurePartRelationship(entries,main,office+'/theme',posix.relative(parent,path),undefined);
    ensureContentTypeOverride(entries,'/'+path,themeMime);
  }
  const theme = parseOoxmlXml(replacing ? readArchiveText(entries,path) : defaults(namespace),path);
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
  writeArchiveText(entries,path,serializeOoxmlXml(theme));
}
