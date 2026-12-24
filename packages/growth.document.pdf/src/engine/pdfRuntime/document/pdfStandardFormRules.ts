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
import { strings } from '@mokrew/contracts/field-values';
import type { PdfAdditionalActionSnapshot, PdfFormFieldSnapshot } from '../pdfTypes.js';

type FieldAction = PdfAdditionalActionSnapshot;
export type PdfDateFormat = 'yyyy-mm-dd' | 'm/d/yyyy' | 'mm/dd/yyyy';
type Calculation = { operation: 'AVG' | 'SUM' | 'PRD' | 'MIN' | 'MAX'; names: string[] };

function unchainedScript(actions: FieldAction[], event: string): string | undefined {
    const action = actions.find(entry => entry.event === event)?.action;
    if (action?.type !== 'JavaScript' || action.next?.length || action.linkedActions?.length) return;
    return typeof action.script === 'string' && action.script.length <= 4096 ? action.script : undefined;
}

export function pdfStandardDateFormat(actions: FieldAction[] = []): PdfDateFormat | undefined {
    if (actions.some(({ event }) => event === 'V')) return;
    const format = unchainedScript(actions, 'F')?.match(/^\s*AFDate_FormatEx\s*\(\s*(['"])(yyyy-mm-dd|m\/d\/yyyy|mm\/dd\/yyyy)\1\s*\)\s*;?\s*$/u);
    const keystroke = unchainedScript(actions, 'K')?.match(/^\s*AFDate_KeystrokeEx\s*\(\s*(['"])(yyyy-mm-dd|m\/d\/yyyy|mm\/dd\/yyyy)\1\s*\)\s*;?\s*$/u);
    if (actions.some(({ event }) => event === 'F') && !format || actions.some(({ event }) => event === 'K') && !keystroke) return;
    if (format && keystroke && format[2] !== keystroke[2]) return;
    const pattern = format?.[2] ?? keystroke?.[2];
    if (pattern === 'yyyy-mm-dd' || pattern === 'm/d/yyyy' || pattern === 'mm/dd/yyyy') return pattern;
    return undefined;
}

export function validPdfStandardDate(value: string, format: PdfDateFormat): boolean {
    const match = format === 'yyyy-mm-dd' ? /^(\d{4})-(\d{2})-(\d{2})$/u.exec(value)
        : format === 'mm/dd/yyyy' ? /^(\d{2})\/(\d{2})\/(\d{4})$/u.exec(value) : /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/u.exec(value);
    if (!match) return false;
    const [year,month,day] = (format === 'yyyy-mm-dd' ? match.slice(1) : [match[3],match[1],match[2]]).map(Number);
    if (!year || !month || !day || month > 12) return false;
    const cal = new Date(0);
    cal.setUTCFullYear(year,month-1,day);
    return cal.getUTCMonth() === month-1 && cal.getUTCDate() === day;
}

export function pdfStandardCalculation(actions: FieldAction[] = []): Calculation | undefined {
    const script = unchainedScript(actions, 'C');
    const match=script?.match(/^\s*AFSimple_Calculate\s*\(\s*(['"])(AVG|SUM|PRD|MIN|MAX)\1\s*,\s*(\[[\s\S]*\]|"[^"\\]*")\s*\)\s*;?\s*$/u);
    if (!match?.[3]) return;
    const operation = match[2];
    if (operation !== 'AVG' && operation !== 'SUM' && operation !== 'PRD' && operation !== 'MIN' && operation !== 'MAX') return;
    try {
        const list: unknown = JSON.parse(match[3]);
        const names: unknown = typeof list === 'string' ? list.split(',').map(name=>name.trim()) : list;
        if (strings(names) && names.length > 0 && names.length <= 64
            && names.every(name=>typeof name === 'string' && name.length > 0 && name.length <= 256)) {
            return {operation, names};
        }
    } catch { /* The declaration is outside the supported subset. */ }
    return undefined;
}

// A bounded declarative rule only. Names are serialized as one JSON array,
// and the same parser used on import must recognize the entire declaration.
export function pdfCalculationScript(rule:Calculation) {
    const {operation,names}=rule;
    if(!['AVG','SUM','PRD','MIN','MAX'].includes(operation) || !strings(names) || names.length>64 ||
       names.some(name=>typeof name!=='string'||name.length>256))throw new RangeError('计算规则无效。');
    const script='AFSimple_Calculate("'+operation+'",'+JSON.stringify(names)+');';
    if(script.length>4096 || !pdfStandardCalculation([{event:'C',action:{type:'JavaScript',script}}]))
        throw new RangeError('字段名称超出计算声明支持的长度。');
    return script;
}

type NumberStyle={precision:number;separators:number;currency:string;prefix:boolean;parentheses:boolean};
type NumericRule={format?:NumberStyle;range?:{min?:number;max?:number}};
function numberStyle(script?:string):NumberStyle|undefined {
    const match=script?.match(/^\s*AFNumber_(?:Format|Keystroke)\s*\(\s*(\d{1,2})\s*,\s*([0-3])\s*,\s*([02])\s*,\s*0\s*,\s*(['"])([^'"\\\r\n]{0,12})\4\s*,\s*(true|false)\s*\)\s*;?\s*$/u);
    if (!match || Number(match[1])>12) return;
    return {precision:Number(match[1]),separators:Number(match[2]),parentheses:match[3]==='2',
        currency:match[5] ?? '',prefix:match[6]==='true'};
}
export function pdfStandardNumberRule(actions:FieldAction[]=[]):NumericRule|undefined {
    const rule:NumericRule={};
    for(const {event} of actions) {
        if(!['K','F','V'].includes(event)) continue;
        const script=unchainedScript(actions,event);
        if(event==='V') {
            const m=script?.match(/^\s*AFRange_Validate\s*\(\s*(true|false)\s*,\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*,\s*(true|false)\s*,\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*\)\s*;?\s*$/u);
            if(!m || !Number.isFinite(Number(m[2])) || !Number.isFinite(Number(m[4])))return;
            rule.range={...(m[1]==='true'?{min:Number(m[2])}:{}),...(m[3]==='true'?{max:Number(m[4])}:{})};
        } else {
            const style=numberStyle(script);
            if (!style||!script?.trim().startsWith(event==='K'?'AFNumber_Keystroke':'AFNumber_Format'))return;
            if (rule.format && JSON.stringify(style)!==JSON.stringify(rule.format)) return;
            rule.format=style;
        }
    }
    if(rule.format||rule.range)return rule;
    return undefined;
}

export function pdfNumberAppearance(text:string,rule?:NumericRule) {
    if(!rule || !text.trim())return text;
    const number=Number(text),{range,format}=rule;
    if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/u.test(text.trim())||!Number.isFinite(number)
        || (range?.min!==undefined && number<range.min) || (range?.max!==undefined && number>range.max)) {
        const bounds=range?.min!==undefined
            ? range.max!==undefined ? range.min+' 至 '+range.max+'，含边界' : '不小于 '+range.min
            : range?.max!==undefined ? '不大于 '+range.max : '';
        throw new RangeError('PDF 字段必须是允许范围内的数字'+(bounds?'（'+bounds+'）':'')+'。');
    }
    if(!format)return text;
    if(Math.abs(number)>=1e21)throw new RangeError('PDF 数值超出定点格式范围。');
    const [units,fraction]=Math.abs(number).toFixed(format.precision).split('.');
    const comma=format.separators>=2;
    const group=format.separators%2===0 ? (units ?? '').replace(/\B(?=(\d{3})+(?!\d))/gu,comma?'.':',') : units;
    const digits=group+(fraction?(comma?',':'.')+fraction:'');
    const display=format.prefix?format.currency+digits:digits+format.currency;
    return number>=0?display:format.parentheses?'('+display+')':'-'+display;
}

export type NamedFormField = PdfFormFieldSnapshot & {name:string; ref:string; terminal:true};
export function isNamedFormField(field: PdfFormFieldSnapshot): field is NamedFormField {
    return field.terminal === true && Boolean(field.name && field.ref);
}

export type CalculationInfo={rule?:Calculation;status:'local'|'unsupported'|'invalid-source'|'cycle-or-dependent'|'unordered';order?:number;step?:number};

// A declarative expression is the only executable representation. /CO breaks ties
// between independent rules. Never evaluate the embedded script or its /Next.
export function describePdfCalculations(fields:PdfFormFieldSnapshot[],order:string[]) {
    const named=new Map<string,NamedFormField|null>();
    const byId=new Map<string,NamedFormField>();
    for(const field of fields)if(isNamedFormField(field)){
        named.set(field.name,named.has(field.name)?null:field);
        byId.set(field.id,field);
        if(field.additionalActions?.some(a=>a.event==='C'))field.calculation={status:'unordered'};
    }
    const dependencies=new Map<string,Set<string>>();
    const successors=new Map<string,string[]>();
    const blocked=new Set<string>();
    for(const [i,id] of order.entries()){
        const field=byId.get(id);
        if(!field?.calculation)continue;
        const {name,additionalActions:actions}=field;
        if(field.calculation.order!==undefined){blocked.add(name);continue;}
        const rule=pdfStandardCalculation(actions);
        field.calculation={order:i,...(rule !== undefined && { rule }),status:'unsupported'};
        if(!rule || field.type!=='Tx' || field.dateFormat || named.get(name)!==field ||
            !field.numberRule && actions?.some(a=>['F','K','V'].includes(a.event)))continue;
        const inputs=new Set<string>();
        for(const source of new Set(rule.names)){
            const input=named.get(source);
            if(!input || input.type!=='Tx'||input.dateFormat)blocked.add(name);
            if(input?.calculation){
                inputs.add(source);
                const targets=successors.get(source)??[];
                targets.push(name);
                successors.set(source,targets);
            }
        }
        field.calculation.status='cycle-or-dependent';
        dependencies.set(name,inputs);
    }
    for(const [name,inputs] of dependencies)for(const input of inputs)if(!dependencies.has(input))blocked.add(name);
    for(const name of blocked){
        const info=named.get(name)?.calculation;
        if(info) info.status='invalid-source';
        for(const child of successors.get(name)??[])blocked.add(child);
    }
    const ready=[...dependencies.keys()].filter(name=>!blocked.has(name)&&!dependencies.get(name)?.size);
    for(const [step,name] of ready.entries()){
        const info=named.get(name)?.calculation;
        if (!info) continue;
        info.step=step;info.status='local';
        for(const child of successors.get(name)??[]){
            const remaining=dependencies.get(child);
            if(remaining?.delete(name)&&!remaining.size&&!blocked.has(child))ready.push(child);
        }
    }
}
