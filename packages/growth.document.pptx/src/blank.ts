import { OOXML_NAMESPACE as namespace } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { writeArchiveText, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';

const office = 'application/vnd.openxmlformats-officedocument.';
const pml = office + 'presentationml.';
const documentType = namespace.relationshipAttributes + '/';
const main = 'ppt/presentation.xml';
const slide = 'ppt/slides/slide1.xml';
const master = 'ppt/slideMasters/slideMaster1.xml';
const layout = 'ppt/slideLayouts/slideLayout1.xml';
const contentLayout = 'ppt/slideLayouts/slideLayout2.xml';
const theme = 'ppt/theme/theme1.xml';
const xmlns = ' xmlns:p="' + namespace.presentationml + '" xmlns:a="' + namespace.drawingml + '" xmlns:r="' + namespace.relationshipAttributes + '"';
const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const shapeTree = '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>';
const colorMap = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2"'
  + ' accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
const inheritColors = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';

function contentPlaceholder(kind: 'title' | 'content'): string {
  const title = kind === 'title';
  const identity = title ? 'id="2" name="Title"' : 'id="3" name="Content Placeholder"';
  const placeholder = title ? 'type="title"' : 'idx="1"';
  const y = title ? 457_200 : 1_752_600;
  const height = title ? 1_066_800 : 4_648_200;
  const style = title ? 'sz="3200" b="1"' : 'sz="2000"';
  return '<p:sp><p:nvSpPr><p:cNvPr ' + identity + '/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
    + '<p:nvPr><p:ph ' + placeholder + '/></p:nvPr></p:nvSpPr><p:spPr>'
    + '<a:xfrm><a:off x="762000" y="' + y + '"/><a:ext cx="10668000" cy="' + height + '"/></a:xfrm></p:spPr>'
    + '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr ' + style + '/></a:lvl1pPr></a:lstStyle>'
    + '<a:p><a:endParaRPr/></a:p></p:txBody></p:sp>';
}

function standardTheme(): string {
  const colors = {
    dk1: '000000', lt1: 'FFFFFF', dk2: '22354A', lt2: 'EBF1F6', accent1: '286891', accent2: 'B75545',
    accent3: '4D794D', accent4: '745494', accent5: '19858C', accent6: 'AA762F', hlink: '075EBA', folHlink: '844797',
  };
  const palette = Object.entries(colors).map(([role, value]) => '<a:' + role + '><a:srgbClr val="' + value + '"/></a:' + role + '>').join('');
  const fonts = '<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>';
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const lines = [9_525, 25_400, 38_100].map(width =>
    '<a:ln w="' + width + '">' + fill + '<a:prstDash val="solid"/></a:ln>').join('');
  const effects = '<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3);
  return '<a:theme xmlns:a="' + namespace.drawingml + '" name="mokrew">'
    + '<a:themeElements><a:clrScheme name="mokrew">' + palette + '</a:clrScheme>'
    + '<a:fontScheme name="Arial"><a:majorFont>' + fonts + '</a:majorFont><a:minorFont>' + fonts + '</a:minorFont></a:fontScheme>'
    + '<a:fmtScheme name="mokrew"><a:fillStyleLst>' + fill.repeat(3) + '</a:fillStyleLst><a:lnStyleLst>' + lines + '</a:lnStyleLst>'
    + '<a:effectStyleLst>' + effects + '</a:effectStyleLst><a:bgFillStyleLst>' + fill.repeat(3) + '</a:bgFillStyleLst></a:fmtScheme>'
    + '</a:themeElements></a:theme>';
}

export function createBlankPptx(): Uint8Array {
  const entries = new Map<string, Uint8Array>();
  const emptyTypes = '<Types xmlns="' + namespace.contentTypes + '"/>';
  const presentation = '<p:presentation' + xmlns + '>'
    + '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rMaster"/></p:sldMasterIdLst>'
    + '<p:sldIdLst><p:sldId id="256" r:id="rSlide"/></p:sldIdLst>'
    + '<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>';
  const firstSlide = '<p:sld' + xmlns + '><p:cSld name="Slide 1">' + shapeTree + '</p:cSld>' + inheritColors + '</p:sld>';
  const slideMaster = '<p:sldMaster' + xmlns + '><p:cSld name="mokrew">' + shapeTree + '</p:cSld>' + colorMap
    + '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rLayout"/>'
    + '<p:sldLayoutId id="2147483650" r:id="rContentLayout"/></p:sldLayoutIdLst></p:sldMaster>';
  const slideLayout = '<p:sldLayout' + xmlns + ' type="blank" preserve="1"><p:cSld name="Blank">' + shapeTree + '</p:cSld>'
    + inheritColors + '</p:sldLayout>';
  const titleAndContent = '<p:sldLayout' + xmlns + ' type="obj" preserve="1"><p:cSld name="Title and Content">'
    + shapeTree.replace('</p:spTree>', contentPlaceholder('title') + contentPlaceholder('content') + '</p:spTree>')
    + '</p:cSld>' + inheritColors + '</p:sldLayout>';
  for (const [part, xml] of [
    ['[Content_Types].xml', emptyTypes], [main, presentation], [slide, firstSlide],
    [master, slideMaster], [layout, slideLayout], [contentLayout, titleAndContent], [theme, standardTheme()],
  ] as const) writeArchiveText(entries, part, declaration + xml);
  const link = (id: string, kind: string, target: string) => ({ id, type: documentType + kind, target, targetMode: 'Internal' });
  updateOoxmlRelationships(entries, '', { upsert: [link('rPresentation', 'officeDocument', main)] });
  updateOoxmlRelationships(entries, main, { upsert: [link('rMaster', 'slideMaster', 'slideMasters/slideMaster1.xml'),
    link('rSlide', 'slide', 'slides/slide1.xml')] });
  updateOoxmlRelationships(entries, slide, { upsert: [link('rLayout', 'slideLayout', '../slideLayouts/slideLayout1.xml')] });
  updateOoxmlRelationships(entries, master, { upsert: [link('rLayout', 'slideLayout', '../slideLayouts/slideLayout1.xml'),
    link('rContentLayout', 'slideLayout', '../slideLayouts/slideLayout2.xml'),
    link('rTheme', 'theme', '../theme/theme1.xml')] });
  for (const part of [layout, contentLayout]) {
    updateOoxmlRelationships(entries, part, { upsert: [link('rMaster', 'slideMaster', '../slideMasters/slideMaster1.xml')] });
  }
  updateOoxmlContentTypes(entries, { overrides: {
    [main]: pml + 'presentation.main+xml', [slide]: pml + 'slide+xml', [master]: pml + 'slideMaster+xml',
    [layout]: pml + 'slideLayout+xml', [contentLayout]: pml + 'slideLayout+xml', [theme]: office + 'theme+xml',
  } });
  return writeOoxmlArchive(entries);
}
