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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { createOfficeMath, officeMathLinearSource } from '@mokrew/document/opc/ooxml/office-math';
import { cloneOoxmlNode, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { firstChildInNamespace } from '../presentation/editorXmlSupport.js';
import { createPptxTextShapeMarkup } from './drawingCreation.js';

type Profile = Readonly<{ presentationml: string; drawingml: string; relationshipAttributes: string }>;
type Bounds = Readonly<{ x: number; y: number; width: number; height: number }>;
type Command = Readonly<{ text: string; name?: string; bounds: Bounds }>;
const compatibility = OOXML_NAMESPACE.markupCompatibility;
const drawing2010 = OOXML_NAMESPACE.drawing2010;
const declare = (prefix: string, value: string) => ({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value });
type Syntax = ReturnType<typeof createOfficeMath>;
const element = (name: ReturnType<typeof ooxmlName>, attributes: ReturnType<typeof declare>[], children: Syntax[]): Syntax =>
  ({ kind: 'element', name, attributes, children });

export function createPptxInlineMath(profile: Profile, input: string) {
  const math = profile.presentationml === OOXML_NAMESPACE.strictPresentationml ? OOXML_NAMESPACE.strictMath : OOXML_NAMESPACE.math;
  const equation = createOfficeMath(math, input);
  const formula = element(ooxmlName('a14','m',drawing2010), [declare('a14',drawing2010),declare('m',math)], [equation]);
  const text = element(ooxmlName('a','t',profile.drawingml), [], []);
  text.children.push({kind:'text',value:officeMathLinearSource(equation) ?? input});
  const fallbackRun = element(ooxmlName('a','r',profile.drawingml), [declare('a',profile.drawingml)], [text]);
  return {formula, fallbackRun};
}

/** Create one native math drawing and its existing-reader textual fallback with a shared shape identity. */
export function createPptxMathDrawingMarkup(profile: Profile, shapeId: string, command: Command) {
  const math = profile.presentationml === OOXML_NAMESPACE.strictPresentationml ? OOXML_NAMESPACE.strictMath : OOXML_NAMESPACE.math;
  const equation = createOfficeMath(math, command.text);
  const shape = createPptxTextShapeMarkup(profile, shapeId, {
    ...command, kind: 'presentation.addTextShape', name: command.name || 'Equation',
    paragraphs: [{ alignment: 'center', runs: [{ text: officeMathLinearSource(equation) ?? command.text, fontSize: 24 }] }],
  });
  const fallback = cloneOoxmlNode(shape);
  const body = firstChildInNamespace(shape, 'txBody', profile.presentationml);
  const paragraph = firstChildInNamespace(body, 'p', profile.drawingml);
  const run = firstChildInNamespace(paragraph, 'r', profile.drawingml);
  if (!paragraph || !run) throw new Error('PPTX equation text run is missing');
  const style = firstChildInNamespace(run, 'rPr', profile.drawingml);
  const defaults = style && cloneOoxmlNode(style);
  const properties = firstChildInNamespace(paragraph, 'pPr', profile.drawingml);
  if (properties && defaults) {
    defaults.name = ooxmlName('a', 'defRPr', profile.drawingml);
    properties.children.push(defaults);
  }
  const formula = element(ooxmlName('a14', 'm', drawing2010), [declare('m', math)], [equation]);
  paragraph.children.splice(paragraph.children.indexOf(run), 1, formula);
  return wrapPptxMathShape(shape,fallback);
}

// MS-ODRAWXML protects the complete drawing, even for one inline equation.
export function wrapPptxMathShape(shape: Syntax, fallback: Syntax) {
  const choice = element(ooxmlName('mc', 'Choice', compatibility), [declare('a14', drawing2010),
    { name: ooxmlName('', 'Requires', ''), value: 'a14' }], [shape]);
  return element(ooxmlName('mc', 'AlternateContent', compatibility), [declare('mc', compatibility)], [
    choice, element(ooxmlName('mc', 'Fallback', compatibility), [], [fallback]),
  ]);
}
