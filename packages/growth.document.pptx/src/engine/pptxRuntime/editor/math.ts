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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { officeMathLinearSource, setOfficeMathSlot } from '@mokrew/document/opc/ooxml/office-math';
import { childOoxmlElements, cloneOoxmlNode } from '@mokrew/document/opc/ooxml/xmlAst';
import { mathFallbackTextNode, pptxOfficeMathRoot } from '../parser/mathMarkup.js';
import { setElementText } from '../presentation/editorXmlSupport.js';

type Syntax = Parameters<typeof setOfficeMathSlot>[0];
type Profile = Readonly<{ presentationml: string; drawingml: string }>;
type Edit = Readonly<{ paragraph: number; equation: number; address: string; expected: string; text: string }>;

export function editPptxMathSlot(body: Syntax, sources: WeakMap<Syntax, Syntax> | undefined,
  fallback: Syntax | undefined, profile: Profile, command: Edit): Syntax | undefined {
  if (!Number.isSafeInteger(command.paragraph) || command.paragraph < 0
      || !Number.isSafeInteger(command.equation) || command.equation < 0) {
    throw new RangeError('Expected a native PPTX paragraph and equation index');
  }
  const paragraphs: Syntax[] = childOoxmlElements(body, profile.drawingml, 'p');
  const paragraph = paragraphs[command.paragraph];
  const equations: Syntax[] = paragraph
    ? childOoxmlElements(paragraph, OOXML_NAMESPACE.drawing2010, 'm').flatMap((box: Syntax) => pptxOfficeMathRoot(box) ?? []) : [];
  const equation = equations[command.equation];
  if (!equation) throw new Error('PPTX native equation was not found');
  const before = fallback && officeMathLinearSource(equation);
  setOfficeMathSlot(equation, command.address, command.expected, command.text, sources);
  if (!fallback || before === undefined) return undefined;
  const after = officeMathLinearSource(sources?.get(equation) ?? equation);
  if (after === undefined || after === before) return undefined;
  const next = cloneOoxmlNode(fallback);
  const text = mathFallbackTextNode(next, profile, body);
  if (!text) throw new Error('PPTX equation compatibility text shape is missing');
  setElementText(text as OoxmlXmlElement, after);
  return next;
}
