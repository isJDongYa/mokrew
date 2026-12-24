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
import type { OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { officeMathLinearSource, parseOfficeMathElement } from '@mokrew/document/opc/ooxml/office-math';
import { childOoxmlElements, getOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';

type Syntax = Parameters<typeof parseOfficeMathElement>[0];
type PptxOfficeMathNode = ReturnType<typeof parseOfficeMathElement>;
type Profile = Readonly<{ presentationml: string; drawingml: string }>;
const mc = OOXML_NAMESPACE.markupCompatibility;

function children(node: Syntax | undefined, namespace?: string, name?: string): Syntax[] {
  return node ? childOoxmlElements(node, namespace, name) : [];
}

export function pptxOfficeMathRoot(node: Syntax): Syntax | undefined {
  if (node.name.localName !== 'm' || node.name.namespaceUri !== OOXML_NAMESPACE.drawing2010) return undefined;
  return children(node).find(({ name }) =>
    (name.namespaceUri === OOXML_NAMESPACE.math || name.namespaceUri === OOXML_NAMESPACE.strictMath)
    && (name.localName === 'oMath' || name.localName === 'oMathPara'));
}

export function projectPptxOfficeMath(source: Syntax): PptxOfficeMathNode {
  const root = parseOfficeMathElement(source, true);
  function freeze(node: PptxOfficeMathNode): void {
    for (const attribute of node.attributes) Object.freeze(attribute);
    for (const child of node.children) {
      if (child.kind === 'element') freeze(child);
      else Object.freeze(child);
    }
    Object.freeze(node.attributes);
    Object.freeze(node.children);
    Object.freeze(node);
  }
  freeze(root);
  return root;
}

export function activePptxMathDrawing(syntax: Syntax) {
  const textSources = new WeakMap<Syntax, Syntax>();
  const result = processMarkupCompatibility({ kind: 'document', children: [syntax as OoxmlXmlNode] }, SUPPORTED_PPTX_NAMESPACES, {
    onElement(original: Syntax, effective: Syntax) {
      if (original.name.localName === 'txBody') textSources.set(effective, original);
    },
  });
  const [shape] = result.children;
  if (shape?.kind !== 'element' || shape.name.localName !== 'sp') throw new Error('PPTX equation has no active drawing');
  return { shape, textSources };
}

export function createPptxMathFallbackIndex(root: Syntax, profile: Profile): WeakMap<Syntax, Syntax> {
  const byBody = new WeakMap<Syntax, Syntax>();
  function register(alternate: Syntax): void {
    if (alternate.name.namespaceUri !== mc || alternate.name.localName !== 'AlternateContent') return;
    const [fallback] = children(alternate, mc, 'Fallback');
    const [fallbackShape] = children(fallback, profile.presentationml, 'sp');
    if (!fallbackShape || children(fallback).length !== 1) return;
    const shapeId = mathShapeIdentity(fallbackShape, profile);
    const [fallbackBody] = children(fallbackShape, profile.presentationml, 'txBody');
    if (!shapeId || !fallbackBody) return;
    for (const choice of children(alternate, mc, 'Choice')) {
      const [shape] = children(choice, profile.presentationml, 'sp');
      if (!shape || children(choice).length !== 1 || mathShapeIdentity(shape, profile) !== shapeId) continue;
      const [body] = children(shape, profile.presentationml, 'txBody');
      const math = children(body, profile.drawingml, 'p')
        .flatMap(paragraph => children(paragraph).flatMap(node => pptxOfficeMathRoot(node) ?? []));
      const plainText = body && mathFallbackTextNode(fallbackBody,profile,body);
      if (body && plainText && math.length === 1 && officeMathLinearSource(itemAt(math, 0)) === textValue(plainText)) byBody.set(body, fallbackBody);
    }
  }
  register(root);
  visitOoxmlElements(root, register);
  return byBody;
}

// Locate the exact corresponding run. A reader-authored drawing with
// different text, run structure or multiple equations is preserved verbatim.
export function mathFallbackTextNode(body: Syntax | undefined, profile: Profile, active: Syntax): Syntax | undefined {
  const paragraphs = children(body,profile.drawingml,'p');
  const source = children(active,profile.drawingml,'p');
  if (source.length !== paragraphs.length) return undefined;
  const runs = (paragraph: Syntax) => children(paragraph).filter(({name}) =>
    !(name.namespaceUri === profile.drawingml && ['pPr','endParaRPr'].includes(name.localName)));
  let target: Syntax | undefined;
  for (const [index,original] of source.entries()) {
    const left = runs(original), right = runs(itemAt(paragraphs, index));
    if (left.length !== right.length) return undefined;
    for (const [offset,run] of left.entries()) {
      const pair = itemAt(right, offset);
      const text = children(pair,profile.drawingml,'t')[0];
      if (pptxOfficeMathRoot(run)) {
        if (target || !text || pair.name.namespaceUri !== profile.drawingml || pair.name.localName !== 'r') return undefined;
        target = text;
      } else {
        if (pair.name.namespaceUri !== run.name.namespaceUri || pair.name.localName !== run.name.localName) return undefined;
        const originalText = children(run,profile.drawingml,'t')[0];
        if ((originalText && textValue(originalText)) !== (text && textValue(text))) return undefined;
      }
    }
  }
  return target;
}

function mathShapeIdentity(shape: Syntax, profile: Profile): string | undefined {
  const [nv] = children(shape, profile.presentationml, 'nvSpPr');
  const [identity] = children(nv, profile.presentationml, 'cNvPr');
  return identity && getOoxmlAttribute(identity, '', 'id');
}

function textValue(node: Syntax): string {
  return node.children.flatMap(child => child.kind === 'text' || child.kind === 'cdata' ? [child.value] : []).join('');
}
