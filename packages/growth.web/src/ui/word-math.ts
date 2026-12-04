import { object, records, stringValue } from './office-ribbon.js';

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
  : slotKinds.has(stringValue(node.name)) && children(node).every(item => item.name === 'argPr') ? '' : undefined;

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

type Render = (node: Fields) => MathMLElement;
type Editable = (node: Fields, result: MathMLElement, text: string) => MathMLElement;

function equationRows(node: Fields, render: Render, edit: Editable): MathMLElement {
  const table = mathElement('mtable');
  for (const row of children(node).filter(item => item.name === 'e')) {
    const groups: MathMLElement[][] = [[]];
    for (const term of children(row).filter(item => item.name !== 'argPr')) {
      const runs = term.name === 'r' ? children(term).filter(item => item.name === 't') : [];
      if (!runs.some(run => textOf(run).includes('&'))) { groups.at(-1)!.push(render(term)); continue }
      for (const run of runs) {
        const text = textOf(run);
        for (const [index, fragment] of text.split('&').entries()) {
          if (index) groups.push([]);
          if (fragment) groups.at(-1)!.push(edit(run, mathRun(fragment), text));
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

function expression(node: Fields, render: Render, edit: Editable): MathMLElement {
  const name = stringValue(node.name);
  const slot = (key: string) => render(child(node, key));
  const body = () => slot('e');
  switch (name) {
    case 'f': {
      const kind = property(node, 'fPr', 'type');
      const num = slot('num');
      const den = slot('den');
      if (kind === 'lin' || kind === 'skw') return mathElement('mrow', num, token('mo', kind === 'lin' ? '/' : '∕'), den);
      const fraction = mathElement('mfrac', num, den);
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
      return mathElement('munder', body(), slot('lim'));
    case 'limUpp':
      return mathElement('mover', body(), slot('lim'));
    case 'acc': {
      const accent = mathElement('mover', body(), token('mo', property(node, 'accPr', 'chr') || '̂'));
      accent.setAttribute('accent', 'true');
      return accent;
    }
    case 'bar': {
      const below = property(node, 'barPr', 'pos') === 'bot';
      const bar = mathElement(below ? 'munder' : 'mover', body(), token('mo', below ? '_' : '¯'));
      bar.setAttribute(below ? 'accentunder' : 'accent', 'true');
      return bar;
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
    case 'nary': {
      const operator = token('mo', property(node, 'naryPr', 'chr') || '∫');
      const lower = child(node, 'sub').kind === 'element' && !enabled(node, 'naryPr', 'subHide');
      const upper = child(node, 'sup').kind === 'element' && !enabled(node, 'naryPr', 'supHide');
      const limits = property(node, 'naryPr', 'limLoc') === 'undOvr';
      const head = lower && upper ? mathElement(limits ? 'munderover' : 'msubsup', operator, slot('sub'), slot('sup'))
        : lower ? mathElement(limits ? 'munder' : 'msub', operator, slot('sub'))
          : upper ? mathElement(limits ? 'mover' : 'msup', operator, slot('sup')) : operator;
      return mathElement('mrow', head, body());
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
    const result = slot === undefined ? expression(node, render, edit)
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
  if (typeof data.id === 'string') node.setAttribute('data-word-math', data.id);
  if (paths.size) node.setAttribute('data-word-math-ordinal', String(data.ordinal));
  return node;
}
