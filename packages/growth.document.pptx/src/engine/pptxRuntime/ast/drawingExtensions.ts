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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { freezePptxTextMarkup } from './textBody.js';

export type DrawingNode = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Field = 'fill' | 'line' | 'effects' | 'scene' | 'format';
type Host = 'gvml' | 'chartDrawing' | 'traceGroup' | 'inkAlternative' | 'cNvCxnSpPr' | 'spPr' | 'cNvPr' | 'cNvPicPr' | 'cNvGrpSpPr' | 'hlinkClick' | 'hlinkHover' | 'blip';
type Rule = { hosts: Host[]; ns: string; uri?: string; attrs: string[]; removable?: boolean; active?: string[]; field?: Field };
const drawing = 'http://schemas.microsoft.com/office/drawing/';
const a14 = OOXML_NAMESPACE.drawing2010;
const a15 = drawing+'2012/main';
const modes: Host[] = ['hlinkClick','hlinkHover'];
const rules: Record<string, Rule> = {
  compatExt: { hosts:['cNvPr'], ns:a14, uri:'63B3BB69-23CF-44E3-9099-C40C66FF867C', attrs:['spid'], removable:true },
  hiddenFill: { hosts:['spPr'], ns:a14, attrs:[], field:'fill', active:['noFill','solidFill','gradFill','blipFill','pattFill','grpFill'] },
  hiddenLine: { hosts:['spPr'], ns:a14, attrs:['w','cap','cmpd','algn'], field:'line', active:['ln'] },
  hiddenEffects: { hosts:['spPr'], ns:a14, attrs:[], field:'effects', active:['effectLst','effectDag'] },
  hiddenScene3d: { hosts:['spPr'], ns:a14, attrs:[], field:'scene', active:['scene3d'] },
  hiddenSp3d: { hosts:['spPr'], ns:a14, attrs:['z','extrusionH','contourW','prstMaterial'], field:'format', active:['sp3d'] },
  shadowObscured: { hosts:['spPr'], ns:a14, uri:'53640926-AAD7-44D8-BBD7-CCE9431645EC', attrs:['val'], removable:true },
  backgroundPr: { hosts:['cNvPr'], ns:a15, attrs:['bwMode','bwPure','bwNormal','targetScreenSize'] },
  nonVisualGroupProps: { hosts:['cNvGrpSpPr'], ns:a15, attrs:['isLegacyGroup'] },
  objectPr: { hosts:['cNvPicPr'], ns:a15, attrs:['objectId','isActiveX','linkType'] },
  signatureLine: { hosts:['cNvPicPr'], ns:a15, uri:'F385189D-CB6C-4498-A905-10932F83BE7A',
    attrs:['isSignatureLine','id','provId','signingInstructionsSet','allowComments','showSignDate'] },
  hlinkClr: { hosts:modes, ns:drawing+'2018/hyperlinkcolor', attrs:['val'], removable:true },
  lineSketchStyleProps: { hosts:['spPr'], ns:drawing+'2018/sketchyshapes', attrs:['sd'], removable:true },
  classification: { hosts:['cNvPr','spPr'], ns:drawing+'2020/classificationShape', attrs:['classificationOutcomeType'], removable:true },
  cxnDERefs: { hosts:['cNvPr','cNvCxnSpPr'], ns:drawing+'2014/main', attrs:['st','end'] },
  predDERef: { hosts:['cNvPr'], ns:drawing+'2014/main', attrs:['pred'] },
  liveFeedProps: { hosts:['cNvPr','cNvPicPr','blip'], ns:drawing+'2021/livefeed', attrs:[] },
  // Links are never routed to hyperlink actions, network loaders or script engines.
  oembed: { hosts:['cNvPr','cNvPicPr','blip'], ns:'http://schemas.microsoft.com/office/word/2020/oembed',
    attrs:['mediaType','picLocksAutoForOEmbed'] },
  scriptLink: { hosts:['cNvPr','cNvPicPr','spPr'], ns:drawing+'2021/scriptlink', attrs:[] },
};
const nodes = (item?: DrawingNode, ns?: string, name?: string): DrawingNode[] =>
  item ? childOoxmlElements(item,ns,name) : [];
const attr = (node: DrawingNode, name: string): string | undefined => getOoxmlAttribute(node,'',name);
const plain = (node?: DrawingNode) => node;

export function drawingExtensionRule(host: string, uri: string, name: { localName: string; namespaceUri: string }) {
  if (!Object.hasOwn(rules, name.localName)) return;
  const rule = rules[name.localName];
  if (rule && rule.ns === name.namespaceUri && rule.hosts.some(candidate => candidate === host)
    && (!rule.uri || rule.uri === uri.replace(/^\{|\}$/gu, '').toUpperCase())) return rule;
  return undefined;
}

export function extensionSites(shape: DrawingNode, source: typeof plain = plain) {
  const p = shape.name.namespaceUri, a = p === OOXML_NAMESPACE.strictPresentationml ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  const nv = nodes(shape,p).find(n => /^nv(Sp|CxnSp|GrpSp|Pic|GraphicFrame)Pr$/u.test(n.name.localName));
  const identity = nodes(nv,p,'cNvPr')[0];
  const candidates = [identity, nodes(nv,p,'cNvCxnSpPr')[0], nodes(nv,p,'cNvPicPr')[0], nodes(nv,p,'cNvGrpSpPr')[0],
    nodes(shape,p,'spPr')[0], ...modes.map(mode => nodes(identity,a,mode)[0]), nodes(nodes(shape,p,'blipFill')[0],a,'blip')[0]];
  if (shape.name.localName==='graphicFrame') {
    const pic = p===OOXML_NAMESPACE.strictPresentationml ? OOXML_NAMESPACE.strictPicture : OOXML_NAMESPACE.picture;
    const data=nodes(nodes(shape,a,'graphic')[0],a,'graphicData')[0];
    if (data && attr(data,'uri')===pic) {
      const target=nodes(data,pic,'pic')[0];
      candidates.push(nodes(target && (source(target)??target),pic,'spPr')[0]);
    }
  }
  return candidates.flatMap(node => {
    if (!node) return [];
    const owner = source(node) ?? node;
    const name = owner.name.localName;
    return nodes(owner,a,'extLst').flatMap(list => nodes(list,a,'ext').flatMap(ext => {
      const uri = attr(ext,'uri');
      if (!uri) return [];
      return nodes(ext).flatMap(marker => {
        const kind = marker.name.localName;
        const rule = drawingExtensionRule(name, uri, marker.name);
        const host = rule?.hosts.find(value => value === name);
        if (!rule || !host) return [];
        return [{ node, owner, host, a, list, ext, uri, marker, kind, rule }];
      });
    }));
  });
}

function visible(source: DrawingNode | undefined, ns: string) {
  if (!source || source.name.localName === 'noFill') return false;
  if (source.name.localName === 'ln') return !nodes(source,ns,'noFill').length;
  if (source.name.localName === 'effectLst') return !!nodes(source,ns).length;
  return true;
}

export function readDrawingExtensions<Fill, Line, Effects, Scene, Format>(
  shape: DrawingNode, source: typeof plain, project: (syntax: DrawingNode) => {
    fill?: Fill; line?: Line; effects: Effects; appearance3d?: {scene?: Scene; format?: Format};
  },
): readonly ProjectedExtension<Fill, Line, Effects, Scene, Format>[] | undefined {
  const result = extensionSites(shape,source).map(({ node,host,a,uri,marker,kind,rule }) => {
    const attrs = Object.fromEntries(rule.attrs.flatMap(key => {
      const value=attr(marker,key);
      return value === undefined ? [] : [[key,value.slice(0,1024)]];
    }));
    const summary = { kind, host, uri, attributes:Object.freeze(attrs),
      children:Object.freeze(nodes(marker).slice(0,24).map(item=>item.name.localName)),
      ...(kind==='signatureLine' && marker.attributes.some(item=>item.name.localName==='id' &&
        item.name.namespaceUri==='http://schemas.microsoft.com/office/thememl/2012/main') ? { deprecatedId:true } : {}),
      ...(['oembed','scriptLink','liveFeedProps'].includes(kind) ? { execution:'disabled' } : {}),
      ...(kind==='lineSketchStyleProps' ? { sketch:nodes(nodes(marker,rule.ns,'type')[0],rule.ns)[0]?.name.localName,
        seed:nodes(marker,rule.ns,'seed')[0]?.children.find(child=>child.kind==='text')?.value?.trim() } : {}),
    };
    const names=rule.active;
    if (!names) return Object.freeze({ summary:Object.freeze({ ...summary, removable:!!rule.removable }) });
    const active=nodes(node,a).find(item=>names.includes(item.name.localName));
    const shown=visible(active,a);
    // The live property wins when a producer leaves stale hidden data in place.
    const recovered = shown ? active : ['hiddenFill','hiddenEffects'].includes(kind)
      ? nodes(marker,a).find(item=>names.includes(item.name.localName))
      : { ...marker, name:ooxmlName('a',itemAt(names, 0),a) };
    if (!recovered || !visible(recovered,a)) return Object.freeze({summary:Object.freeze({...summary,visible:shown})});
    const exposed=freezePptxTextMarkup(recovered);
    const projection=project({ ...node,children:[recovered] });
    const overlay = { summary: Object.freeze({ ...summary, visible:shown, canToggle:true }), exposed,
      names:Object.freeze([...names]), authoredVisible:shown };
    const field = rule.field;
    if (field === 'fill') return Object.freeze({ ...overlay, field, value: projection.fill });
    if (field === 'line') return Object.freeze({ ...overlay, field, value: projection.line });
    if (field === 'effects') return Object.freeze({ ...overlay, field, value: projection.effects });
    if (field === 'format') return Object.freeze({ ...overlay, field, value: projection.appearance3d?.format });
    if (field === 'scene') return Object.freeze({ ...overlay, field, value: projection.appearance3d?.scene });
    throw new Error('Missing PPTX drawing extension rule');
  });
  return result.length ? Object.freeze(result) : undefined;
}

export type DrawingExtensionChange =
  | (DrawingExtension & {operation: 'show' | 'hide' | 'remove'; legacySignatureId?: boolean})
  | {summary: {kind:'animPr';host:'embedAnim'}; operation:'remove'};
export type DrawingExtension = Readonly<{
  summary: Readonly<{kind: string; host: Host; uri: string; attributes: Readonly<Record<string, string>>;
    children: readonly string[]; deprecatedId?: boolean; removable?: boolean; visible?: boolean; canToggle?: boolean}>;
  partPath?: string;
  exposed?: DrawingNode;
  authoredVisible?: boolean;
  field?: Field;
}>;
type ProjectedExtension<Fill, Line, Effects, Scene, Format> = DrawingExtension & (
  | {field?:undefined; value?:undefined}
  | {field:'fill'; value:Fill | undefined}
  | {field:'line'; value:Line | undefined}
  | {field:'effects'; value:Effects}
  | {field:'scene'; value:Scene | undefined}
  | {field:'format'; value:Format | undefined}
);
