import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { officeMathLinearSource, parseOfficeMathElement } from '@mokrew/document/opc/ooxml/office-math';
import { childOoxmlElements, getOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';

type Syntax = Parameters<typeof parseOfficeMathElement>[0];
export type PptxOfficeMathNode = ReturnType<typeof parseOfficeMathElement>;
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
  const result = processMarkupCompatibility({ kind: 'document', children: [syntax] }, SUPPORTED_PPTX_NAMESPACES, {
    onElement(original: Syntax, effective: Syntax) {
      if (original.name.localName === 'txBody') textSources.set(effective, original);
    },
  });
  const [shape] = result.children as Syntax[];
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
    const plainText = mathFallbackTextNode(fallbackBody, profile);
    if (!shapeId || !fallbackBody || !plainText) return;
    const expected = textValue(plainText);
    for (const choice of children(alternate, mc, 'Choice')) {
      const [shape] = children(choice, profile.presentationml, 'sp');
      if (!shape || children(choice).length !== 1 || mathShapeIdentity(shape, profile) !== shapeId) continue;
      const [body] = children(shape, profile.presentationml, 'txBody');
      const math = children(body, profile.drawingml, 'p')
        .flatMap(paragraph => children(paragraph).flatMap(node => pptxOfficeMathRoot(node) ?? []));
      if (body && math.length === 1 && officeMathLinearSource(math[0]!) === expected) byBody.set(body, fallbackBody);
    }
  }
  register(root);
  visitOoxmlElements(root, register);
  return byBody;
}

export function mathFallbackTextNode(body: Syntax | undefined, profile: Profile): Syntax | undefined {
  const paragraphs = children(body, profile.drawingml, 'p');
  if (paragraphs.length !== 1) return undefined;
  const runs = children(paragraphs[0]).filter(({ name }) =>
    !(name.namespaceUri === profile.drawingml && ['pPr', 'endParaRPr'].includes(name.localName)));
  if (runs.length !== 1 || runs[0]?.name.namespaceUri !== profile.drawingml || runs[0].name.localName !== 'r') return undefined;
  return children(runs[0], profile.drawingml, 't')[0];
}

function mathShapeIdentity(shape: Syntax, profile: Profile): string | undefined {
  const [nv] = children(shape, profile.presentationml, 'nvSpPr');
  const [identity] = children(nv, profile.presentationml, 'cNvPr');
  return identity && getOoxmlAttribute(identity, '', 'id');
}

function textValue(node: Syntax): string {
  return node.children.flatMap(child => child.kind === 'text' || child.kind === 'cdata' ? [child.value] : []).join('');
}
