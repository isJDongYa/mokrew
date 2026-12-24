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
// Arlington grammar, ISO 32000-2:2020 and resolved errata. Unknown rules remain explicit.
export const unknown = Symbol('unresolved predicate');
export const inactive = Symbol('rule outside its applicable version or condition');
const missing = Symbol('missing PDF value');
const binaryOperators = new Map([
  ['||', 1], ['&&', 2], ['==', 3], ['!=', 3], ['<', 3], ['<=', 3], ['>', 3], ['>=', 3],
  ['+', 4], ['-', 4], ['*', 5], ['/', 5], ['mod', 5],
]);
const tokenPattern = /\s+|fn:[A-Za-z][A-Za-z0-9_]*|&&|\|\||==|!=|<=|>=|'[^']*'|\*::@?[A-Za-z0-9_.]+|@\*|@\d+\*(?=\s*(?:[!<>=,)]|$))|@?[A-Za-z0-9_.]+(?:[-:][A-Za-z0-9_.]+)*(?:::(?:@?[A-Za-z0-9_.]+(?:[-:][A-Za-z0-9_.]+)*|\*))*|[<>+*/(),\[\]-]/gyu;
const nameToken = /^(?:@?[A-Za-z0-9_.:-]+)(?:::(?:@?[A-Za-z0-9_.:-]+|\*))*$/u;
const processColorants = new Set(['Cyan','Magenta','Yellow','Black']);
const standardHalftoneColorants = new Set([...processColorants,'Gray','Red','Green','Blue']);
const parsed = new Map();

export function parseArlingtonCondition(source) {
  if (typeof source !== 'string' || source.length > 8192) return;
  if (parsed.has(source)) return parsed.get(source);
  function read() {
    const tokens = [];
    let offset = 0;
    for (const part of source.matchAll(tokenPattern)) {
      if (part.index !== offset || tokens.length >= 1024) return;
      offset += part[0].length;
      if (part[0].trim()) tokens.push(part[0]);
    }
    if (offset !== source.length) return;
    let position = 0;
    function expression(minimum = 0, depth = 0) {
      if (depth > 80) throw new Error('Predicate nesting');
      const head = tokens[position++];
      if (head === undefined) throw new Error('Expected Arlington term');
      let node;
      if (head === '(') {
        node = expression(0, depth + 1);
        if (tokens[position++] !== ')') throw new Error('Unclosed Arlington expression');
      } else if (head.startsWith('fn:')) {
        if (tokens[position++] !== '(') throw new Error('Expected predicate argument list');
        const args = [];
        if (tokens[position] !== ')') {
          do { args.push(expression(0, depth + 1)); } while (tokens[position] === ',' && ++position);
        }
        if (tokens[position++] !== ')') throw new Error('Unclosed predicate arguments');
        node = { call: head.slice(3), args };
      } else if (head === '[') {
        const items = [];
        while (position < tokens.length && tokens[position] !== ']') items.push(expression(6, depth + 1));
        if (tokens[position++] !== ']') throw new Error('Unclosed PDF array');
        node = { items };
      } else if (head === '-') {
        node = { negate: expression(6, depth + 1) };
      } else if (head.startsWith("'")) {
        node = { literal: head.slice(1, -1) };
      } else if (/^\d+(?:\.\d*)?$|^\.\d+$/u.test(head)) {
        node = { literal: Number(head), token: head };
      } else if (['TRUE','FALSE','true','false','null'].includes(head)) {
        node = { literal: head === 'null' ? null : head.toLowerCase() === 'true', spelling:head };
      } else if (head === '*' || head === '@*' || head.startsWith('*::') || /^@\d+\*$/u.test(head) || nameToken.test(head)) {
        node = { name: head };
      } else {
        throw new Error('Unexpected Arlington token');
      }
      for (;;) {
        const op = tokens[position];
        const precedence = binaryOperators.get(op);
        if (precedence === undefined || precedence < minimum) return node;
        position++;
        node = { op, left: node, right: expression(precedence + 1, depth + 1) };
      }
    }
    try {
      const root = expression();
      if (position === tokens.length) return root;
    } catch { /* An unrecognized model expression cannot supply positive evidence. */ }
  }
  const result = read();
  if (parsed.size >= 16384) parsed.clear();
  parsed.set(source, result);
  return result;
}

function entriesOf(value) {
  if (value?.kind === 'stream') return value.dict.entries;
  if (value?.kind === 'dict') return value.entries;
  if (Array.isArray(value)) return value;
}

function primitive(value) {
  return value?.kind === 'name' ? value.value : value;
}

function versionCondition(name, version, target) {
  if (!Number.isFinite(version) || !Number.isFinite(target)) return unknown;
  if (name === 'BeforeVersion') return version < target;
  if (name === 'SinceVersion') return version >= target;
  return version === target;
}

function truth(value) {
  if (value === true || value === false || value === inactive) return value;
  return value === missing ? missing : unknown;
}

function combine(op, left, right) {
  const a = truth(left);
  const b = truth(right);
  if (a === inactive) return b;
  if (b === inactive) return a;
  if (op === '&&' && (a === false || b === false)) return false;
  if (op === '||' && (a === true || b === true)) return true;
  return a === b ? a : unknown;
}

function compare(op, left, right) {
  if (left === inactive || right === inactive) return inactive;
  if (left === missing || right === missing) return missing;
  if (left === unknown || right === unknown) return unknown;
  left = primitive(left);
  right = primitive(right);
  if (op === '==' || op === '!=') {
    if (Array.isArray(left) && Array.isArray(right)) {
      const equal = left.length === right.length && left.every((value,index) => compare('==',value,right[index]) === true);
      return op === '==' ? equal : !equal;
    }
    if (left !== null && typeof left === 'object' || right !== null && typeof right === 'object') return unknown;
    return op === '==' ? left === right : left !== right;
  }
  if (!Number.isFinite(left) || !Number.isFinite(right)) return unknown;
  if (op === '<') return left < right;
  if (op === '<=') return left <= right;
  if (op === '>') return left > right;
  if (op === '>=') return left >= right;
  if (op === '+') return left + right;
  if (op === '-') return left - right;
  if (op === '*') return left * right;
  if (right === 0) return unknown;
  return op === '/' ? left / right : left % right;
}

function defaultsFor(frame, key, context) {
  const declared = frame?.definition?.rows.find(row => row.key === key)?.defaultValue;
  if (!declared || context.defaultsDepth >= 4) return missing;
  const candidates = declared.split(';').map(value => value.trim()).filter(value => value && value !== '[]');
  if (!candidates.length) return missing;
  const result = candidates.map(expression => {
    const list = splitArlingtonList(expression);
    return evaluate(parseArlingtonCondition(list.length === 1 ? list[0] : expression), {...context,frame,defaultsDepth:context.defaultsDepth+1});
  }).filter(value => value !== inactive);
  if (!result.length) return missing;
  return result.every(value => compare('==',result[0],value) === true) ? result[0] : unknown;
}

function lookup(path, context, useDefault = true) {
  if (typeof path !== 'string') return unknown;
  if (path==='@*' && context.wildcardEntry) return context.value;
  if (context.repeatKey && path==='@'+context.repeatKey) return context.value;
  if (context.wildcardEntry && path.startsWith('*::')) {
    const entries=entriesOf(context.value);
    if (!entries) return unknown;
    return lookup(path.slice(3),{...context,frame:{entries,value:context.value,parent:context.frame},
      wildcardEntry:false,repeatKey:undefined},useDefault);
  }
  let { frame } = context;
  let entries = frame?.entries;
  const parts = path.split('::');
  let position = 0;
  if (parts[0] === 'trailer') {
    frame = context.trailerFrame;
    entries = frame?.entries;
    position++;
    if (parts[position] === 'Catalog') parts[position] = 'Root';
  } else {
    while (parts[position] === 'parent') {
      frame = frame?.parent;
      entries = frame?.entries;
      position++;
    }
  }
  if (!entries) return unknown;
  if (position === parts.length) return frame?.value ?? unknown;
  for (; position < parts.length; position++) {
    const key = parts[position].replace(/^@/u,'');
    if (key === '*' && !useDefault && position === parts.length-1) {
      const values = Object.values(entries).map(raw => ({raw,resolved:context.resolve(raw)}));
      if (values.some(({resolved}) => resolved !== undefined && resolved !== null)) return true;
      return values.some(({raw,resolved}) => raw !== null && raw !== undefined && (resolved === undefined || resolved === null)) ? unknown : missing;
    }
    if (key.includes('*')) return unknown;
    if (!Object.hasOwn(entries,key)) {
      return useDefault && position === parts.length-1 ? defaultsFor(frame,key,context) : missing;
    }
    const raw = entries[key];
    const value = context.resolve(raw);
    if (value === undefined || value === null) {
      if (raw !== null && raw !== undefined) return unknown;
      return useDefault && position === parts.length-1 ? defaultsFor(frame,key,context) : missing;
    }
    if (position === parts.length-1) return value;
    // A stream dictionary is internal to the stream, not a map of appearance states.
    if (!useDefault && value?.kind === 'stream' && position === parts.length-2 && parts[position+1] === '*') return missing;
    entries = entriesOf(value);
    if (!entries) return unknown;
    frame = undefined;
  }
  return unknown;
}

function argumentPath(node) {
  return node?.name ?? node?.token;
}

function nameTreeHas(raw, match, context) {
  if (raw === missing) return false;
  const pending = [raw];
  const seen = new Set();
  let incomplete = false;
  while (pending.length) {
    const entry = context.resolve(pending.pop());
    if (seen.has(entry) || seen.size >= 100_000) return unknown;
    seen.add(entry);
    if (entry?.kind !== 'dict') { incomplete = true; continue; }
    const values = context.resolve(entry.entries.Names);
    const children = context.resolve(entry.entries.Kids);
    if (Array.isArray(values) && values.length % 2 === 0) {
      for (let index = 0; index < values.length; index += 2) if (match(context.resolve(values[index]),context.resolve(values[index+1]))) return true;
    } else if (entry.entries.Names !== undefined) incomplete = true;
    if (Array.isArray(children)) pending.push(...children);
    else if (entry.entries.Kids !== undefined) incomplete = true;
  }
  return incomplete ? unknown : false;
}

function bitTest(context, low, high, set) {
  if (!Number.isInteger(low) || !Number.isInteger(high) || low < 1 || high > 32 || high < low) return unknown;
  if (!Number.isInteger(context.value) || context.value < -(2**31) || context.value > 2**32-1) return false;
  const start = BigInt(low-1);
  const mask = (1n << BigInt(high-low+1)) - 1n;
  return (BigInt.asUintN(32,BigInt(context.value)) >> start & mask) === (set ? mask : 0n);
}

function evaluateCall(name, args, context) {
  const arg = index => evaluate(args[index],context);
  const get = index => lookup(argumentPath(args[index]),context);
  const flag = index => truth(arg(index));
  const scalar = index => primitive(arg(index));
  if (name === 'Eval') return arg(0);
  if (name === 'Not') {
    const result = flag(0);
    return typeof result === 'boolean' ? !result : result;
  }
  if (['SinceVersion','BeforeVersion','IsPDFVersion'].includes(name)) {
    const applies = versionCondition(name,context.version,args[0]?.literal);
    return args.length === 1 ? applies : applies === true ? arg(1) : applies === false ? inactive : unknown;
  }
  if (name === 'Deprecated') return arg(1);
  if (name === 'Extension') {
    const applies = context.extensions?.get(argumentPath(args[0])) ?? unknown;
    if (context.mode === 'since' && args[1]?.token !== undefined) {
      return combine('&&',applies,versionCondition('SinceVersion',context.version,args[1].literal));
    }
    return args.length === 1 ? applies : applies === true ? arg(1) : applies === false ? inactive : unknown;
  }
  if (name === 'IsPresent') {
    const path = argumentPath(args[0]);
    const test = path === undefined ? flag(0) : lookup(path,context,false);
    const present = path === undefined ? test : test === missing ? false : test === unknown ? unknown : true;
    if (args.length === 1) return present === missing ? false : present;
    if (present === true) return flag(1);
    return present === false || present === missing ? inactive : present;
  }
  if (name === 'IsMeaningful') {
    const meaningful = flag(0);
    return meaningful === false ? inactive : meaningful;
  }
  if (name === 'IsRequired' || name === 'MustBeDirect' || name === 'MustBeIndirect') {
    if (args.length === 0 && (name === 'MustBeDirect' || name === 'MustBeIndirect')) return true;
    return flag(0);
  }
  if (name === 'Ignore') {
    if (!args.length) return inactive;
    const condition = flag(0);
    return condition === true ? inactive : condition === false ? true : condition;
  }
  if (name === 'Contains') {
    const candidate = get(0);
    if (candidate === missing) return false;
    if (!Array.isArray(candidate)) return compare('==',candidate,arg(1));
    const matches = candidate.map(item => compare('==',context.resolve(item),arg(1)));
    return matches.includes(true) ? true : matches.includes(unknown) ? unknown : false;
  }
  if (name === 'ArrayLength' || name === 'StringLength') {
    const input = argumentPath(args[0])==='*' && context.wildcardEntry ? context.value : get(0);
    if (input === missing && name === 'ArrayLength' && context.defaultDecodeParameters
      && context.defaultDecodeParameters.key===argumentPath(args[0])) {
      return context.defaultDecodeParameters.count;
    }
    if (input === missing) return missing;
    if (name === 'ArrayLength') return Array.isArray(input) ? input.length : unknown;
    return typeof input === 'string' ? input.length : unknown;
  }
  if (name === 'RectWidth' || name === 'RectHeight') {
    const rectangle = get(0);
    if (!Array.isArray(rectangle) || rectangle.length !== 4) return unknown;
    const coordinates = rectangle.map(value => context.resolve(value));
    if (!coordinates.every(Number.isFinite)) return unknown;
    const axis = name === 'RectWidth' ? 0 : 1;
    return Math.abs(coordinates[axis+2] - coordinates[axis]);
  }
  if (name === 'HasProcessColorants' || name === 'HasSpotColorants') {
    const input = get(0);
    if (!Array.isArray(input)) return unknown;
    const colorants = input.map(value => context.resolve(value));
    if (!colorants.every(colorant => colorant?.kind === 'name' && !!colorant.value)) return unknown;
    return colorants.some(colorant => processColorants.has(colorant.value) === (name === 'HasProcessColorants'));
  }
  // ISO 32000-2 §10.6.5.6 and Table 132 distinguish standard process components
  // from custom-device and named spot components, which need contextual evidence.
  if (name === 'KeyNameIsColorant' && args.length === 0 && context.wildcardEntry
    && context.frame?.definition?.name === 'HalftoneType5') {
    return standardHalftoneColorants.has(context.entryKey) ? true : unknown;
  }
  if (name === 'ArraySortAscending') {
    const input = get(0);
    const step = scalar(1);
    if (!Array.isArray(input) || !Number.isInteger(step) || step < 1) return unknown;
    const values = input.filter((_,index) => index % step === 0).map(value => context.resolve(value));
    return values.every((value,index) => Number.isFinite(value) && (index === 0 || value >= values[index-1]));
  }
  if (name === 'IsLastInNumberFormatArray') {
    const input = get(0);
    return Array.isArray(input) && input.length ? context.resolve(input.at(-1)) === context.frame?.value : unknown;
  }
  if (name === 'InNameTree') {
    const template = context.frame?.definition?.name==='PageObject' && context.entryKey==='TemplateInstantiated'
      && context.value?.kind==='name';
    const keyValue=template ? context.value.value : context.value;
    if (typeof keyValue !== 'string') return unknown;
    return nameTreeHas(get(0),key => typeof key === 'string' && key === keyValue,context);
  }
  if (name === 'InKeyMap') {
    const definition = get(0);
    if (definition === missing) return false;
    if (definition?.kind !== 'dict' || context.value?.kind !== 'name') return unknown;
    return Object.hasOwn(definition.entries,context.value.value);
  }
  if (name === 'IsEncryptedWrapper') {
    const view = lookup('trailer::Root::Collection::@View',context,false);
    if (view === unknown) return unknown;
    if (primitive(view) !== 'H') return false;
    const associated = lookup('trailer::Root::AF',context,false);
    if (associated === missing) return false;
    if (!Array.isArray(associated)) return unknown;
    const embedded = lookup('trailer::Root::Names::EmbeddedFiles',context,false);
    return nameTreeHas(embedded,(_key,entry) => entry?.kind === 'dict'
      && primitive(context.resolve(entry.entries.AFRelationship)) === 'EncryptedPayload'
      && associated.some(item => context.resolve(item) === entry),context);
  }
  if (name === 'IsFieldName') {
    const value = arg(0);
    return typeof value === 'string' ? value.length > 0 && !value.includes('.') : unknown;
  }
  if (name === 'IsHexString') return context.isHexString?.() ?? unknown;
  if (name === 'AlwaysUnencrypted') return context.encrypted === false || context.knownUnencrypted === true ? true : unknown;
  if (name === 'FileSize') return context.fileSize ?? unknown;
  if (name === 'FontHasLatinChars') return context.fontHasLatinChars?.(context.frame) ?? unknown;
  if (name === 'IsPDFTagged') {
    const marked=lookup('trailer::Root::MarkInfo::@Marked',context,false);
    return marked===missing ? false : typeof marked==='boolean' ? marked : unknown;
  }
  if (name === 'PageContainsStructContentItems') return context.pageContainsStructContentItems?.(context.frame,context.value) ?? unknown;
  if (name === 'LocalTargetAnnotation') return context.localTargetAnnotation?.(context.frame,context.value) ?? unknown;
  if (name === 'ImageIsStructContentItem') return context.imageIsStructContentItem?.(context.frame,context.value) ?? unknown;
  if (name === 'ImageBitDepth') {
    const filter=lookup('F',context,false)===missing ? 'Filter' : 'FFilter';
    const authored=lookup(filter,context,false);
    const filters=Array.isArray(authored) ? authored.map(item=>primitive(context.resolve(item)))
      : authored===missing ? [] : [primitive(authored)];
    if (filters.some(item=>typeof item!=='string')) return unknown;
    if (lookup('@ImageMask',context,false)===true) return context.value===1;
    if (filters.includes('JPXDecode') && context.version>=1.5) return true;
    const binary=filters.some(item=>item==='CCITTFaxDecode'||item==='JBIG2Decode');
    const octets=filters.some(item=>item==='RunLengthDecode'||item==='DCTDecode');
    if (binary && octets) return false;
    if (binary || octets) return context.value===(binary ? 1 : 8);
    return [1,2,4,8].includes(context.value) || (context.version>=1.5 && context.value===16);
  }
  if (name === 'NoCycle') {
    const visited=new Set([context.frame?.value]);
    let node=context.value;
    while (node?.kind==='stream') {
      if (visited.has(node)) return false;
      if (visited.size>=4096) return unknown;
      visited.add(node);
      if (node.dict.entries.Type?.value!=='ObjStm') return unknown;
      if (node.dict.entries.Extends===undefined) return true;
      node=context.resolve(node.dict.entries.Extends);
    }
    return unknown;
  }
  if (name === 'BitClear' || name === 'BitSet') return bitTest(context,scalar(0),scalar(0),name==='BitSet');
  if (name === 'BitsClear' || name === 'BitsSet') return bitTest(context,scalar(0),scalar(1),name==='BitsSet');
  if (name === 'NotStandard14Font') {
    const baseFont = lookup('@BaseFont',context);
    const subtype = lookup('@Subtype',context);
    if (baseFont?.kind !== 'name' || subtype?.kind !== 'name') return unknown;
    return !(subtype.value === 'Type1' && /^(?:Times-(?:Roman|Bold|Italic|BoldItalic)|Helvetica(?:-Bold|-Oblique|-BoldOblique)?|Courier(?:-Bold|-Oblique|-BoldOblique)?|Symbol|ZapfDingbats)$/u.test(baseFont.value));
  }
  return unknown;
}

function evaluate(node, context) {
  if (!node) return unknown;
  if (node.call) return evaluateCall(node.call,node.args,context);
  if (node.op) {
    const left = evaluate(node.left,context);
    if (node.op === '&&' && left === false || node.op === '||' && left === true) return left;
    const right = evaluate(node.right,context);
    if (node.op === '&&' || node.op === '||') return combine(node.op,left,right);
    return compare(node.op,left,right);
  }
  if (node.items) return node.items.map(item => evaluate(item,context));
  if (node.negate) {
    const value = evaluate(node.negate,context);
    return Number.isFinite(value) ? -value : unknown;
  }
  if (node.name !== undefined) return node.name.includes('@') || node.name.includes('::') ? lookup(node.name,context) : node.name;
  if (context.mode === 'since' && node.token !== undefined) return versionCondition('SinceVersion',context.version,node.literal);
  return node.literal;
}

export function evaluateArlington(source, context) {
  const result = evaluate(parseArlingtonCondition(source),{defaultsDepth:0,...context});
  return result === missing ? unknown : result;
}

function splitArlingtonList(source) {
  if (!source.startsWith('[') || !source.endsWith(']')) return source ? [source] : [];
  const contents = source.slice(1,-1).trim();
  if (!contents) return [];
  const values = [];
  let start = 0, level = 0, quoted = false;
  for (let index = 0; index < contents.length; index++) {
    const char = contents[index];
    if (char === "'") quoted = !quoted;
    if (quoted) continue;
    if (char === '[' || char === '(') level++;
    if (char === ']' || char === ')') level--;
    if (char === ',' && level === 0) { values.push(contents.slice(start,index)); start = index+1; }
  }
  values.push(contents.slice(start));
  return values.map(value => value.trim());
}

export function evaluateArlingtonOptions(source, context) {
  context = {defaultsDepth:0,...context};
  const optionValue=node=>context.value?.kind==='name' && (node?.token ?? node?.spelling)!==undefined
    ? node.token ?? node.spelling : evaluate(node,context);
  if (typeof source !== 'string' || source.length > 8192) return unknown;
  let expressions = splitArlingtonList(source);
  if (Array.isArray(context.value) && expressions.length === 1 && !parseArlingtonCondition(expressions[0]) && parseArlingtonCondition(source)?.items) expressions = [source];
  if (!expressions.length) return true;
  let possible = false;
  let present = false;
  let uncertain = false;
  let deferredRequired = false;
  let conditionalOnly = false;
  for (const option of expressions) {
    let node = parseArlingtonCondition(option);
    if (!node) { uncertain = true; continue; }
    let deferredGate = false;
    while (node?.call === 'Deprecated' || ['SinceVersion','BeforeVersion','IsPDFVersion','Extension'].includes(node?.call)) {
      if (node.call === 'Deprecated') { node = node.args[1]; continue; }
      const applies = evaluate({...node,args:node.args.slice(0,1)},context);
      if (applies === false) {
        node = undefined;
        break;
      }
      deferredGate ||= applies !== true;
      node = node.args[1];
    }
    if (!node) continue;
    if (node.call === 'RequiredValue') {
      if (deferredGate) { deferredRequired = true; continue; }
      const condition = truth(evaluate(node.args[0],context));
      const matches = compare('==',context.value,optionValue(node.args[1]));
      if (condition === true && matches === false) return false;
      if ((condition === unknown || condition === missing || matches === unknown) && matches !== true) deferredRequired = true;
      if (matches === true) possible = true;
      present = true;
      continue;
    }
    const value = optionValue(node);
    if (value === inactive) { conditionalOnly ||= node.call === 'Eval'; continue; }
    present = true;
    if (option === '*') possible ||= context.value?.kind === 'name';
    else if (node.call === 'Eval') {
      if (value === true && !deferredGate) possible = true;
      if (value === true && deferredGate) uncertain = true;
      if (value !== true && value !== false) uncertain = true;
    } else {
      const matches = compare('==',context.value,value);
      if (matches === true && !deferredGate) possible = true;
      if (matches === true && deferredGate) uncertain = true;
      if (matches === unknown || matches === missing) uncertain = true;
    }
  }
  if (deferredRequired) return unknown;
  if (possible) return true;
  return uncertain ? unknown : !present && conditionalOnly ? inactive : false;
}

export function validArlingtonDate(value) {
  if (typeof value !== 'string') return false;
  const fields = /^D:(\d{4})(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?(?:(Z)|([+-])(?:(\d{2})(?:'(\d{2})?'?)?)?)?$/u.exec(value);
  if (!fields) return false;
  if ((fields[7] || fields[8]) && fields[6] === undefined) return false;
  if (fields[8] && !fields[9]) return false;
  const [year,month=1,day=1,hour=0,minute=0,second=0] = fields.slice(1,7).map(value => value === undefined ? undefined : Number(value));
  const zoneHour = Number(fields[9] ?? 0);
  const zoneMinute = Number(fields[10] ?? 0);
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  const days = [31,leap ? 29 : 28,31,30,31,30,31,31,30,31,30,31];
  return year > 0 && month >= 1 && month <= 12 && day >= 1 && day <= days[month-1]
    && hour <= 23 && minute <= 59 && second <= 59 && zoneHour <= 23 && zoneMinute <= 59;
}
