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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';

type InputField = { kind: 'ask' | 'fill'; prompt: string; bookmark?: string; defaultValue?: string; once: boolean };
type AutoTextList = { kind: 'autoTextList'; literal: string; style?: string; tip?: string };
type GlossaryEntry = {
  id: string; name: string; category?: string; gallery?: string; types?: string[]; styleId?: string;
  blocks: Array<{ type: string; text?: string; styleId?: string }>;
};
type Style = { id: string; name: string };
type Instruction = NonNullable<ReturnType<typeof parseWordFieldInstruction>>;

const readSwitch = (field: Instruction, key: string) => {
  const value = field.switches.get(key)?.at(-1);
  return typeof value === 'string' ? value : undefined;
};

export function readWordInteractiveField(source: string): InputField | AutoTextList | undefined {
  const opcode = source.trim().split(/\s/u, 1)[0]?.toUpperCase();
  if (opcode === 'ASK' || opcode === 'FILLIN') {
    const field = parseWordFieldInstruction(source, ['d']);
    if (!field || [...field.switches.keys()].some(key => !['d', 'o', '*'].includes(key))) return undefined;
    const ask = opcode === 'ASK';
    const [first, second] = field.args;
    const prompt = ask ? second : first ?? '';
    const bookmark = ask ? first : undefined;
    if (ask ? field.args.length !== 2 || !prompt || !/^[A-Za-z_][A-Za-z0-9_]{0,39}$/u.test(bookmark ?? '')
      : field.args.length > 1) return undefined;
    return { kind: ask ? 'ask' : 'fill', prompt:prompt ?? '', ...optionalField('bookmark', bookmark), ...optionalField('defaultValue', readSwitch(field, 'd')), once: field.switches.has('o') };
  }
  if (opcode !== 'AUTOTEXTLIST') return undefined;
  const field = parseWordFieldInstruction(source, ['s', 't']);
  if (!field || field.args.length !== 1 || [...field.switches.keys()].some(key => !['s', 't', '*'].includes(key))) return undefined;
  return { kind: 'autoTextList', literal: itemAt(field.args, 0), ...optionalField('style', readSwitch(field, 's')), ...optionalField('tip', readSwitch(field, 't')) };
}

export function validatedWordFieldAnswer(value: unknown, fallback: string): string {
  if (typeof value !== 'string') throw new TypeError('Invalid DOCX field answer');
  const answer = value.replace(/\r\n?/gu, '\n');
  if (answer.length > 100_000 || /[\u0000-\u0008\u000b-\u001f]/u.test(answer)) throw new TypeError('Invalid DOCX field answer');
  return answer || fallback;
}

export function wordFieldAutoTextOptions(field: AutoTextList, paragraphStyle: string | undefined, glossary: GlossaryEntry[], styles: Style[]) {
  const styleName = new Map(styles.map(style => [style.id.toLowerCase(), style.name.toLowerCase()]));
  const equivalent = (lookedUp: string | undefined, requested: string | undefined) => {
    if (!lookedUp || !requested) return false;
    const a = lookedUp.toLowerCase(), b = requested.toLowerCase();
    return (styleName.get(a) ?? a) === (styleName.get(b) ?? b);
  };
  const available = glossary.filter(item => /^(?:autotext|autotxt)$/iu.test(item.gallery ?? '')
    || item.types?.some(type => /^(?:autotext|autotxt)$/iu.test(type))).flatMap(item => {
    if (!item.blocks.length || item.blocks.some(block => block.type !== 'paragraph')) return [];
    const text = item.blocks.map(block => block.text ?? '').join('\n');
    return text.trim() ? [{ id: item.id, name: item.name, category:item.category, text, styleId: item.styleId ?? item.blocks[0]?.styleId }] : [];
  });
  const requested = field.style ?? paragraphStyle;
  const restricted = available.filter(item => equivalent(item.styleId, requested));
  return field.style !== undefined || restricted.length ? restricted : available;
}
