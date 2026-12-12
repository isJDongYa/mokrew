type FieldAction = { event: string; action: { type: string; script?: string; next?: unknown[]; linkedActions?: unknown[] } };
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
    return (format?.[2] ?? keystroke?.[2]) as PdfDateFormat | undefined;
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
    if (!match) return;
    try {
        const list: unknown = JSON.parse(match[3]!);
        const names: unknown = typeof list === 'string' ? list.split(',').map(name=>name.trim()) : list;
        if (Array.isArray(names) && names.length > 0 && names.length <= 64
            && names.every(name=>typeof name === 'string' && name.length > 0 && name.length <= 256)) {
            return {operation:match[2] as Calculation['operation'],names};
        }
    } catch { /* The declaration is outside the supported subset. */ }
}
