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
import { itemAt, object, records, stringValue } from '@mokrew/contracts/field-values';

type Fields = Record<string, unknown>;
const mathNamespace = 'http://www.w3.org/1998/Math/MathML';
const mathElement = (name: string, ...children: Node[]): MathMLElement => {
  const node = document.createElementNS(mathNamespace, name);
  node.append(...children);
  return node;
};
const token = (tag: string, text: string) => mathElement(tag, document.createTextNode(text));
const children = (node: Fields) => records(node.children).filter(item => item.kind === 'element');
const child = (node: Fields, name: string) => children(node).find(item => item.name === name) ?? {};
const value = (node: Fields) => stringValue(records(node.attributes).find(attribute => attribute.name === 'val')?.value);
const property = (node: Fields, type: string, name: string) => value(child(child(node, type), name));
const enabled = (node: Fields, type: string, name: string) => {
  const flag = child(child(node, type), name);
  return flag.kind === 'element' && !['0', 'false', 'off'].includes(value(flag));
};
export const wordMathFont = (settings: Fields): string => value(child(settings, 'mathFont'));
export function wordFormulaFont(data: Fields):string {
  const families=new Set<string>();
  const walk=(node:Fields)=>{
    if(node.name==='r'){
      const font=children(node).filter(p=>p.name==='rPr').map(p=>child(p,'rFonts')).find(f=>f.kind==='element');
      families.add(stringValue(records(font?.attributes).find(a=>a.name==='ascii')?.value));
    }else children(node).forEach(walk);
  };
  walk(object(data.ast));
  return families.size===1?[...families][0]??'':'';
}
const textOf = (node: Fields) => records(node.children).map(item => stringValue(item.text)).join('');
const sizeInHalfPoints = (run: Fields) => {
  const size = children(run).filter(item => item.name === 'rPr').map(item => value(child(item, 'sz'))).find(Boolean);
  return size && /^\d+$/u.test(size) ? Number(size) : undefined;
};
const fontSize = (parent: Fields, result: MathMLElement, slidePointSize?: (points: number) => string): void => {
  if (slidePointSize) {
    const properties = children(parent).find(item => item.name === 'rPr'
      && typeof item.namespaceUri === 'string' && item.namespaceUri.includes('drawingml/'));
    const size = Number(records(properties?.attributes).find(item => item.name === 'sz')?.value);
    if (size >= 100 && size <= 400000) result.style.fontSize = slidePointSize(size / 100);
    return;
  }
  const size = sizeInHalfPoints(parent);
  if (size !== undefined && size >= 2 && size <= 800) result.style.fontSize = size / 2 + 'pt';
};
const slotKinds = new Set(['num', 'den', 'deg', 'e', 'sub', 'sup', 'lim', 'fName']);
export const wordMathSlot = (node: Fields): string | undefined => node.name === 't' ? textOf(node)
  : slotKinds.has(stringValue(node.name)) && children(node).every((item, index, parts) =>
      (index === 0 && item.name === 'argPr') || (index === parts.length - 1 && item.name === 'ctrlPr')) ? '' : undefined;

function mathRun(text: string): MathMLElement {
  const tokens = text.match(/\d+(?:[.,]\d+)?|[\p{L}\p{M}]+|\s+|[^\s]/gu) ?? [];
  return mathElement('mrow', ...tokens.map(part => {
    const tag = /^\d/u.test(part) ? 'mn' : /^\p{L}/u.test(part) ? 'mi' : /^\s/u.test(part) ? 'mtext' : 'mo';
    return token(tag, part);
  }));
}

function mathFence(text: string, stretchy: boolean): MathMLElement {
  const fence = token('mo', text);
  fence.setAttribute('fence', 'true');
  fence.setAttribute('stretchy', String(stretchy));
  return fence;
}

// Some installed math fonts have no horizontal stretch assemblies. Chromium
// keeps a short glyph even when the enclosing MathML operator is much wider.
// Use the actual typeset width after font fallback, editing or resizing. The
// transform cannot resize its container, so this does not cause a layout loop.
function stretchWordMark(frame:MathMLElement,mark:MathMLElement) {
  mark.setAttribute('stretchy','true');
  // A decorative mark has no slot. Let clicks reach the expression beneath it.
  if(mark.parentElement===frame)mark.style.pointerEvents='none';
  const fit=()=>{
    if(!mark.isConnected)return;
    const target=frame.getBoundingClientRect().width;
    const scale=Number(mark.getAttribute('data-word-mark-scale'))||1;
    const original=mark.getBoundingClientRect().width/scale;
    if(!original)return;
    const next=target>original+1?target/original:1;
    if(Math.abs(next-scale)>.001){
      mark.style.transformOrigin='center center';
      mark.style.transform=next===1?'':'scaleX('+next+')';
      mark.setAttribute('data-word-mark-scale',String(next));
    }
  };
  // MathML's internal boxes don't deliver ResizeObserver content sizes
  // consistently. Measure on mount and observe their containing HTML run.
  queueMicrotask(()=>{
    fit();
    const run=frame.closest('math')?.parentElement;
    if(run)new ResizeObserver(fit).observe(run);
  });
  return frame;
}

type Render = (node: Fields) => MathMLElement;
type Editable = (node: Fields, result: MathMLElement, text: string) => MathMLElement;

function equationRows(node: Fields, render: Render, edit: Editable): MathMLElement {
  const table = mathElement('mtable');
  for (const row of children(node).filter(item => item.name === 'e')) {
    const groups: MathMLElement[][] = [[]];
    for (const term of children(row).filter(item => item.name !== 'argPr')) {
      const runs = term.name === 'r' ? children(term).filter(item => item.name === 't') : [];
      if (!runs.some(run => textOf(run).includes('&'))) { itemAt(groups, groups.length - 1).push(render(term)); continue }
      for (const run of runs) {
        const text = textOf(run);
        for (const [index, fragment] of text.split('&').entries()) {
          if (index) groups.push([]);
          if (fragment) itemAt(groups, groups.length - 1).push(edit(run, mathRun(fragment), text));
        }
      }
    }
    table.append(mathElement('mtr', ...groups.map((group, index) => {
      const cell = mathElement('mtd', mathElement('mrow', ...group));
      cell.setAttribute('data-word-math-align', index % 2 ? 'start' : 'end');
      cell.style.textAlign = index % 2 ? 'left' : 'right';
      return cell;
    })));
  }
  return table;
}

function expression(node: Fields, render: Render, edit: Editable,docx:boolean): MathMLElement {
  const name = stringValue(node.name);
  const slot = (key: string) => render(child(node, key));
  const body = () => slot('e');
  switch (name) {
    case 'f': {
      const kind = property(node, 'fPr', 'type');
      const num = slot('num');
      const den = slot('den');
      if (kind === 'lin' || kind === 'skw') {
        const row=mathElement('mrow',num,token('mo',kind==='lin'?'/':'∕'),den);
        row.setAttribute('data-word-fraction',kind);
        if(docx&&kind==='skw'){
          num.style.setProperty('math-depth','add(1)');
          den.style.setProperty('math-depth','add(1)');
          num.style.transform='translateY(-0.32em)';
          den.style.transform='translateY(0.26em)';
        }
        return row;
      }
      const fraction = mathElement('mfrac', num, den);
      if (docx&&property(child(node,'num'),'argPr','argSz')==='-1'&&property(child(node,'den'),'argPr','argSz')==='-1') {
        fraction.setAttribute('data-word-fraction','small');
        fraction.style.fontSize='78%';
      }
      if (kind === 'noBar') fraction.setAttribute('linethickness', '0');
      return fraction;
    }
    case 'rad':
      return child(node, 'deg').kind === 'element' && !enabled(node, 'radPr', 'degHide')
        ? mathElement('mroot', body(), slot('deg')) : mathElement('msqrt', body());
    case 'sSub':
      return mathElement('msub', body(), slot('sub'));
    case 'sSup':
      return mathElement('msup', body(), slot('sup'));
    case 'sSubSup':
      return mathElement('msubsup', body(), slot('sub'), slot('sup'));
    case 'sPre':
      return mathElement('mmultiscripts', body(), mathElement('mprescripts'), slot('sub'), slot('sup'));
    case 'limLow':
    case 'limUpp': {
      const base=body();
      if(docx)for(const op of base.querySelectorAll('mo'))op.setAttribute('stretchy','true');
      const frame=mathElement(name==='limLow'?'munder':'mover',base,slot('lim'));
      const arrow=docx&&/^[←→↔⇐⇒⇔]$/u.test(base.textContent??'')&&base.querySelector<MathMLElement>('mo');
      return arrow?stretchWordMark(frame,arrow):frame;
    }
    case 'acc': {
      const ch=property(node,'accPr','chr')||'̂';
      const base = body();
      // Preserve a combining circumflex on a single variable. The spacing
      // surrogate is for wide accents over an expression, not a second token.
      const singleHat = ch === '\u0302' && Array.from(base.textContent ?? '').length === 1;
      const accents: Record<string, string> = {'⃗':'→','⃖':'←','⃡':'↔','̂':'^'};
      const wide = docx && !singleHat ? accents[ch] : undefined;
      const mark=token('mo',wide??ch);
      const accent = mathElement('mover', base, mark);
      accent.setAttribute('accent', 'true');
      return wide?stretchWordMark(accent,mark):accent;
    }
    case 'bar': {
      const below = property(node, 'barPr', 'pos') === 'bot';
      const base = body();
      const mark = token('mo', below ? '_' : '¯');
      const bar = mathElement(below ? 'munder' : 'mover', base, mark);
      bar.setAttribute(below ? 'accentunder' : 'accent', 'true');
      return docx?stretchWordMark(bar,mark):bar;
    }
    case 'm':
      return mathElement('mtable', ...children(node).filter(row => row.name === 'mr').map(row =>
        mathElement('mtr', ...children(row).filter(cell => cell.name === 'e').map(cell => mathElement('mtd', render(cell))))));
    case 'eqArr':
      return equationRows(node, render, edit);
    case 'd': {
      const specs = child(node, 'dPr');
      const delimiter = (part: string, fallback: string) => child(specs, part).kind === 'element' ? value(child(specs, part)) : fallback;
      const stretchy = !['0', 'false', 'off'].includes(property(node, 'dPr', 'grow'));
      const container = mathElement('mrow', mathFence(delimiter('begChr', '('), stretchy));
      const operands = children(node).filter(item => item.name === 'e');
      for (const [index, item] of operands.entries()) {
        if (index > 0) container.append(mathFence(delimiter('sepChr', '|'), stretchy));
        container.append(render(item));
      }
      container.append(mathFence(delimiter('endChr', ')'), stretchy));
      return container;
    }
    case 'func': {
      if(!docx)return mathElement('mrow',slot('fName'),body());
      const name=slot('fName');
      for(const token of name.querySelectorAll('mi'))token.setAttribute('mathvariant','normal');
      return mathElement('mrow',name,token('mo','⁡'),body());
    }
    case 'groupChr': {
      if(!docx)return body();
      const below=property(node,'groupChrPr','pos')==='bot';
      const brace=token('mo',property(node,'groupChrPr','chr')||(below?'⏟':'⏞'));
      brace.setAttribute('stretchy','true');
      return stretchWordMark(mathElement(below?'munder':'mover',body(),brace),brace);
    }
    case 'borderBox': {
      if(!docx)return body();
      const box=mathElement('mrow',body());
      box.style.cssText='border:1px solid currentColor;padding:0.14em;margin-inline:0.1em';
      return box;
    }
    case 'nary': {
      const operator = token('mo', property(node, 'naryPr', 'chr') || '∫');
      if(docx)operator.setAttribute('largeop','true');
      const lower = child(node, 'sub').kind === 'element' && !enabled(node, 'naryPr', 'subHide');
      const upper = child(node, 'sup').kind === 'element' && !enabled(node, 'naryPr', 'supHide');
      const limits = property(node, 'naryPr', 'limLoc') === 'undOvr';
      const head = lower && upper ? mathElement(limits ? 'munderover' : 'msubsup', operator, slot('sub'), slot('sup'))
        : lower ? mathElement(limits ? 'munder' : 'msub', operator, slot('sub'))
          : upper ? mathElement(limits ? 'mover' : 'msup', operator, slot('sup')) : operator;
      const row=mathElement('mrow',head,body());
      if(docx)row.style.setProperty('math-style','normal');
      return row;
    }
    default:
      return mathElement('mrow', ...children(node).filter(item => !stringValue(item.name).endsWith('Pr')).map(render));
  }
}

export function wordMathNode(data: Fields, address: string): Fields | undefined {
  const indices = address.split('.').map(Number);
  let current = object(data.ast);
  for (const index of indices) current = children(current)[index] ?? {};
  return current.kind === 'element' ? current : undefined;
}

export function renderWordMath(data: Fields, editLabel?: string, placeholderLabel?: string,
  slidePointSize?: (points: number) => string): MathMLElement | undefined {
  const ast = object(data.ast);
  if (ast.kind !== 'element') return;
  const paths = new Map<Fields, string>();
  function collect(node: Fields, path: number[]): void {
    if (path.length) paths.set(node, path.join('.'));
    children(node).forEach((item, index) => collect(item, [...path, index]));
  }
  if (editLabel && typeof data.ordinal === 'number') collect(ast, []);
  const edit: Editable = (node, result, text) => {
    const path = paths.get(node);
    if (editLabel && path) {
      result.setAttribute('data-word-math-slot', path);
      result.setAttribute('tabindex', '0');
      result.setAttribute('aria-label', text ? editLabel + ' · ' + text : placeholderLabel ?? editLabel);
    }
    if (!text) result.setAttribute('data-word-math-placeholder', '');
    return result;
  };
  const render: Render = node => {
    const slot = wordMathSlot(node);
    const result = slot === undefined ? expression(node, render, edit,!slidePointSize)
      : edit(node, slot ? mathRun(slot) : token('mo', '□'), slot);
    if (slot === undefined && typeof node.linear === 'string') edit(node, result, node.linear);
    const size = property(node, 'argPr', 'argSz');
    if (/^-?[12]$/u.test(size)) result.style.setProperty('math-depth', `add(${-Number(size)})`);
    if (node.name === 'r') {
      fontSize(node, result, slidePointSize);
      if (slidePointSize) {
        const style = property(node,'rPr','sty');
        if (style === 'p' || style === 'b') for (const letter of result.querySelectorAll('mi')) letter.setAttribute('mathvariant', 'normal');
        if (style === 'b' || style === 'bi') result.style.fontWeight = 'bold';
      }
    }
    else if (typeof node.name === 'string') fontSize(child(child(node, node.name + 'Pr'), 'ctrlPr'), result, slidePointSize);
    return result;
  };
  const node = mathElement('math', render(ast));
  node.setAttribute('display', data.display === 'block' ? 'block' : 'inline');
  // Chromium can clip the remainder of an identifier inside a radical
  // when it inherits the Word paragraph's emergency line breaking.
  if (!slidePointSize) {
    node.style.overflowWrap = 'normal';
    node.style.wordBreak = 'normal';
    node.style.whiteSpace = 'nowrap';
    node.style.minInlineSize = 'max-content';
  }
  if (typeof data.id === 'string') node.setAttribute('data-word-math', data.id);
  if (paths.size) node.setAttribute('data-word-math-ordinal', String(data.ordinal));
  return node;
}
