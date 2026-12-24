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
import { posix as path } from 'node:path';
import type { InitialPptxAst } from '../ast/initial.js';
import { OOXML_NAMESPACE as namespace } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { writeArchiveText, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';

const office = 'application/vnd.openxmlformats-officedocument.';
const pml = office + 'presentationml.';
const documentType = namespace.relationshipAttributes + '/';
const xmlns = ' xmlns:p="' + namespace.presentationml + '" xmlns:a="' + namespace.drawingml + '" xmlns:r="' + namespace.relationshipAttributes + '"';
const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const shapeTree = '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>';
const colorMap = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2"'
  + ' accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
const inheritColors = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';

function attribute(value: string) {
  return value.replaceAll('&', '&amp;').replaceAll('"', '&quot;').replaceAll('<', '&lt;');
}

type Design = InitialPptxAst['presentation'];
function contentPlaceholder(shape: Design['layouts'][number]['elements'][number]): string {
  const { bounds, defaultRun, placeholder } = shape;
  return '<p:sp><p:nvSpPr><p:cNvPr id="' + shape.id + '" name="' + attribute(shape.name) + '"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
    + '<p:nvPr><p:ph type="' + placeholder.type + '" idx="' + placeholder.index + '"/></p:nvPr></p:nvSpPr><p:spPr>'
    + '<a:xfrm><a:off x="' + bounds.x + '" y="' + bounds.y + '"/><a:ext cx="' + bounds.width + '" cy="' + bounds.height + '"/></a:xfrm></p:spPr>'
    + '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="' + defaultRun.fontSize * 100 + '"'
    + (defaultRun.bold ? ' b="1"' : '') + '/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>';
}

function standardTheme(theme: Design['themes'][number]): string {
  const palette = Object.entries(theme.colors).map(([role, value]) =>
    '<a:' + role + '><a:srgbClr val="' + value.slice(1) + '"/></a:' + role + '>').join('');
  const fonts = (family: string) => '<a:latin typeface="' + attribute(family) + '"/><a:ea typeface=""/><a:cs typeface=""/>';
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const lines = [9_525, 25_400, 38_100].map(width =>
    '<a:ln w="' + width + '">' + fill + '<a:prstDash val="solid"/></a:ln>').join('');
  const effects = '<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3);
  return '<a:theme xmlns:a="' + namespace.drawingml + '" name="' + attribute(theme.name) + '">'
    + '<a:themeElements><a:clrScheme name="' + attribute(theme.name) + '">' + palette + '</a:clrScheme>'
    + '<a:fontScheme name="' + attribute(theme.fontSchemeName) + '"><a:majorFont>' + fonts(theme.fonts.majorLatin) + '</a:majorFont><a:minorFont>' + fonts(theme.fonts.minorLatin) + '</a:minorFont></a:fontScheme>'
    + '<a:fmtScheme name="' + attribute(theme.name) + '"><a:fillStyleLst>' + fill.repeat(3) + '</a:fillStyleLst><a:lnStyleLst>' + lines + '</a:lnStyleLst>'
    + '<a:effectStyleLst>' + effects + '</a:effectStyleLst><a:bgFillStyleLst>' + fill.repeat(3) + '</a:bgFillStyleLst></a:fmtScheme>'
    + '</a:themeElements></a:theme>';
}

export function compileInitialPptx({ presentation: design }: InitialPptxAst): Uint8Array {
  const { partPath: main, slideSize, notesSize, slides, layouts, defaultRun } = design;
  const master = itemAt(design.masters, 0);
  const theme = master.theme;
  const entries = new Map<string, Uint8Array>();
  const overrides: Record<string, string> = {};
  const write = (part: string, value: string, contentType: string) => {
    writeArchiveText(entries, part, declaration + value);
    overrides[part] = contentType;
  };
  const link = (owner: string, id: string, kind: string, part: string) => ({
    id, type: documentType + kind, target: path.relative(path.dirname(owner), part), targetMode: 'Internal' as const,
  });
  writeArchiveText(entries, '[Content_Types].xml', declaration + '<Types xmlns="' + namespace.contentTypes + '"/>');
  const roster = slides.map(s => '<p:sldId id="' + s.id + '" r:id="' + s.relationshipId + '"/>').join('');
  write(main, '<p:presentation' + xmlns + '><p:sldMasterIdLst><p:sldMasterId id="' + master.id + '" r:id="' + master.relationshipId
    + '"/></p:sldMasterIdLst><p:sldIdLst>' + roster + '</p:sldIdLst>'
    + '<p:sldSz cx="' + slideSize.width + '" cy="' + slideSize.height + '"/><p:notesSz cx="' + notesSize.width + '" cy="' + notesSize.height + '"/>'
    + '<p:defaultTextStyle><a:defPPr><a:defRPr sz="' + defaultRun.fontSize * 100 + '"><a:latin typeface="' + attribute(defaultRun.fontFamily)
    + '"/></a:defRPr></a:defPPr></p:defaultTextStyle></p:presentation>', pml + 'presentation.main+xml');
  updateOoxmlRelationships(entries, '', { upsert: [link('', 'rPresentation', 'officeDocument', main)] });
  updateOoxmlRelationships(entries, main, { upsert: [link(main, master.relationshipId, 'slideMaster', master.partPath),
    ...slides.map(slide => link(main, slide.relationshipId, 'slide', slide.partPath))] });
  for (const slide of slides) {
    write(slide.partPath, '<p:sld' + xmlns + '><p:cSld name="' + attribute(slide.name) + '">' + shapeTree + '</p:cSld>'
      + inheritColors + '</p:sld>', pml + 'slide+xml');
    updateOoxmlRelationships(entries, slide.partPath, { upsert: [link(slide.partPath, 'rLayout', 'slideLayout', slide.layout.partPath)] });
  }
  const declarations = layouts.map(layout => '<p:sldLayoutId id="' + layout.id + '" r:id="' + layout.relationshipId + '"/>').join('');
  write(master.partPath, '<p:sldMaster' + xmlns + '><p:cSld name="' + attribute(master.name) + '">' + shapeTree + '</p:cSld>'
    + colorMap + '<p:sldLayoutIdLst>' + declarations + '</p:sldLayoutIdLst></p:sldMaster>', pml + 'slideMaster+xml');
  updateOoxmlRelationships(entries, master.partPath, { upsert: [
    ...layouts.map(layout => link(master.partPath, layout.relationshipId, 'slideLayout', layout.partPath)),
    link(master.partPath, 'rTheme', 'theme', theme.partPath)] });
  for (const layout of layouts) {
    const drawings = shapeTree.replace('</p:spTree>', layout.elements.map(contentPlaceholder).join('') + '</p:spTree>');
    write(layout.partPath, '<p:sldLayout' + xmlns + ' type="' + layout.type + '" preserve="1"><p:cSld name="'
      + attribute(layout.name) + '">' + drawings + '</p:cSld>' + inheritColors + '</p:sldLayout>', pml + 'slideLayout+xml');
    updateOoxmlRelationships(entries, layout.partPath, { upsert: [link(layout.partPath, 'rMaster', 'slideMaster', master.partPath)] });
  }
  write(theme.partPath, standardTheme(theme), office + 'theme+xml');
  updateOoxmlContentTypes(entries, { overrides });
  return writeOoxmlArchive(entries);
}
