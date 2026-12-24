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
import { optionalField } from '@mokrew/contracts/field-values';
import type { OoxmlElementSource, OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE as ns, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { validateOoxmlSchema, type OoxmlSchemaFamily } from '@mokrew/document/opc/ooxml/schemaValidation';
import {
  childOoxmlElements, cloneOoxmlNode, findOoxmlElements, getOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { standalone } from './schemaMarkup.js';

type Element = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Branch = { selected: number | string | null; choices: { requires: { namespace: string | undefined }[] }[] };
type MathHost = {
  part: string; xpath: string; host: 'paragraph' | 'properties' | 'unsupported';
  fallback: 'sp' | 'graphicFrame' | 'missing' | 'unprotected' | 'not-required';
  root?: string; namespace?: string; validContent: boolean; runProperties: number;
  settings?: { brkBin?: string; brkBinSub?: string };
  justification?: { declared?: string; effective: string };
};
const nodes = (parent: OoxmlElementSource) => childOoxmlElements(parent);
const is = (n: Element | undefined, uri: string, type: string) => n?.name?.namespaceUri === uri && n.name.localName === type;
const propsUri = '{4599F94E-CEE6-441E-89CC-EB005ECD8F06}';
const prohibited = new Set(['cGp', 'cGpRule', 'cSp', 'mcJc', 'rSp', 'rSpRule']);

// MS-ODRAWXML 2.2.5 and MS-PPTX 2.2.8. The base pass still validates the
// ordinary fallback. Inspect only an active Office Math extension in addition.
export function mathSchemaChecks(family: OoxmlSchemaFamily, iso2026?: Uint8Array, signal?: AbortSignal) {
  const [p,a,m] = family === 'strict' ? [ns.strictPresentationml,ns.strictDrawingml,ns.strictMath] as const
    : [ns.presentationml,ns.drawingml,ns.math] as const;
  const samples: MathHost[] = [];
  const report = { inspected: 0, invalidContent: 0, unprotected: 0, samples };
  function check(part: string, source: OoxmlXmlDocument, emit: (issue: {part: string; detail: string; xpath: string}) => void) {
    const [root] = nodes(source);
    if (!root || root.name.namespaceUri !== p || !findOoxmlElements(source, ns.drawing2010, 'm').length) return;
    const active = new WeakSet<Element>(), choices = new WeakMap<Element,Element>();
    processMarkupCompatibility(source, SUPPORTED_PPTX_NAMESPACES, {
      ignorePreservation: true, validateOrder: true,
      onElement(original: Element) { active.add(original); },
      onAlternate(branches: Branch, alternate: Element) {
        if (typeof branches.selected !== 'number'
            || !branches.choices[branches.selected]?.requires.some(item=>item.namespace === ns.drawing2010)) return;
        const choice = nodes(alternate).filter(c=>is(c,ns.markupCompatibility,'Choice'))[branches.selected];
        if (choice) choices.set(choice,alternate);
      },
    });
    const fragments = new Map<string,Buffer>();
    const owners = new Map<string,MathHost>();
    const parents: Element[] = [];
    const paragraphStyles = new WeakMap<Element,string>();
    const reject = (entry: MathHost, xpath: string, detail: string) => {
      if (entry.validContent) report.invalidContent++;
      entry.validContent = false;
      emit({part,xpath,detail});
    };
    function inspect(box: Element, xpath: string) {
      const parent = parents.at(-1);
      const properties = is(root,p,'presentationPr') && is(parent,p,'ext') && is(parents.at(-2),p,'extLst')
        && parents.at(-3)===root && getOoxmlAttribute(parent,'','uri')?.toUpperCase()===propsUri;
      const paragraph = is(parent,a,'p') && (is(parents.at(-2),p,'txBody') || is(parents.at(-2),a,'txBody'));
      const entry: MathHost = {part,xpath,host:properties?'properties':paragraph?'paragraph':'unsupported',
        fallback: properties?'not-required':'unprotected',validContent:true,runProperties:0};
      report.inspected++;
      if (report.samples.length<100) report.samples.push(entry);
      if (!properties && !paragraph) return reject(entry,xpath,'Office Math container has no supported parent');
      if (paragraph) {
        const choice = parents.findLast(n=>choices.has(n));
        const alternate = choice && choices.get(choice);
        if (alternate) {
          const fallback = nodes(alternate).find(n=>is(n,ns.markupCompatibility,'Fallback'));
          const items = fallback ? nodes(fallback) : [];
          entry.fallback = items.length!==1 ? 'missing' : is(items[0],p,'sp') ? 'sp'
            : is(items[0],p,'graphicFrame')?'graphicFrame':'missing';
          if (entry.fallback==='missing') emit({part,xpath,detail:'Office Math choice is missing a drawing fallback'});
        }
        if (entry.fallback==='unprotected' || entry.fallback==='missing') report.unprotected++;
      }
      const children = nodes(box);
      const math = children[0];
      if (!math || children.length!==1 || math.name.namespaceUri!==m
          || !(properties ? is(math,m,'mathPr') : is(math,m,'oMath') || is(math,m,'oMathPara'))) {
        return reject(entry,xpath,'Unexpected Office Math root for '+entry.host);
      }
      entry.root = math.name.localName;
      entry.namespace = math.name.namespaceUri;
      if (properties) {
        entry.settings = {};
        for (const key of ['brkBin','brkBinSub'] as const) {
          const option = nodes(math).find(n=>is(n,m,key));
          const value = option && getOoxmlAttribute(option,m,'val');
          if (typeof value==='string') entry.settings[key] = value;
        }
      } else if (parent && is(math,m,'oMathPara')) {
        // The first explicit justification in the containing paragraph wins.
        const style = nodes(math).find(n=>is(n,m,'oMathParaPr'));
        const jc = style && nodes(style).find(n=>is(n,m,'jc'));
        const declared = jc && getOoxmlAttribute(jc,m,'val');
        if (declared && !paragraphStyles.has(parent)) paragraphStyles.set(parent,declared);
        const effective = paragraphStyles.get(parent);
        if (effective) entry.justification = { ...(declared ? {declared} : {}), effective };
      }
      const copy: Element = cloneOoxmlNode(math);
      const stack = [...parents,box];
      const visit = (value: Element, path: string) => {
        const name = value.name.localName;
        const content = nodes(value);
        if (value.name.namespaceUri!==m || prohibited.has(name)) {
          return reject(entry,path,'Unsupported Office Math element '+value.name.qualifiedName);
        }
        if (value===copy && properties && content.some(n=>!is(n,m,'brkBin')&&!is(n,m,'brkBinSub'))) {
          reject(entry,path,'Unsupported Office Math document setting');
        }
        if (name==='r' && !content.some(n=>is(n,m,'t'))) reject(entry,path,'Office Math run requires text');
        stack.push(value);
        const seen = new Map<string,number>();
        for (const child of content) {
          const key = child.name.qualifiedName;
          const count = (seen.get(key) ?? 0)+1;
          seen.set(key,count);
          const childPath = path+'/'+key+'['+count+']';
          if (name==='r' && is(child,a,'rPr')) {
            if (content.slice(0,content.indexOf(child)).some(n=>is(n,a,'rPr') || is(n,m,'t'))) {
              reject(entry,childPath,'Unexpected DrawingML run property order');
            }
            // The extension permits a:rPr in m:r. Validate its actual
            // CT_TextCharacterProperties separately, with a legal a:r host.
            const style = standalone(child,stack).toString('utf8');
            fragments.set(childPath,Buffer.from('<a:tbl xmlns:a="'+a+'"><a:tblGrid><a:gridCol w="1"/></a:tblGrid>'
              +'<a:tr h="1"><a:tc><a:txBody><a:bodyPr/><a:p><a:r>'+style+'<a:t>x</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl>'));
            owners.set(childPath,entry);
            entry.runProperties++;
            value.children.splice(value.children.indexOf(child),1);
          } else visit(child,childPath);
        }
        stack.pop();
      };
      const path = xpath+'/'+copy.name.qualifiedName;
      visit(copy,path);
      fragments.set(path,standalone(copy,stack));
      owners.set(path,entry);
    }
    function walk(node: Element, xpath: string) {
      if (is(node,ns.drawing2010,'m') && active.has(node)) return inspect(node,xpath);
      parents.push(node);
      const seen = new Map<string,number>();
      for (const item of nodes(node)) {
        const key = item.name.qualifiedName;
        const count = (seen.get(key) ?? 0)+1;
        seen.set(key,count);
        walk(item,xpath+'/'+key+'['+count+']');
      }
      parents.pop();
    }
    walk(root,'/'+root.name.qualifiedName);
    if (fragments.size) validateOoxmlSchema(fragments,[...fragments.keys()].map(path=>({path,contentType:'application/xml'})),
      family,signal,{...optionalField('iso2026', iso2026),onIssue(issue) {
        const owner = owners.get(issue.part);
        if (!owner) throw new Error('PPTX math schema issue has no owner');
        const suffix = issue.xpath?.replace(/^\/[^/]+/u,'') ?? '';
        reject(owner,issue.part+(issue.part.endsWith('rPr[1]') ? '' : suffix),issue.detail);
      }});
  }
  return {check,report};
}
