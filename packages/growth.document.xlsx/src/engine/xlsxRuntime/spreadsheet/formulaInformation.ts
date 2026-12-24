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
import { basename, dirname, sep } from 'node:path';
import { freemem, totalmem, version } from 'node:os';
import { parseXlsxNumberFormat } from './numberFormat.js';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';

type ErrorValue = { kind: 'error'; code: string };
type Value = { kind: 'text'; value: string } | { kind: 'number'; value: number } | { kind: 'boolean'; value: boolean }
  | { kind: 'blank' } | ErrorValue;
import type { RtdReader } from './realTimeFeed.js';

export type XlsxFormulaEnvironment = { externalVersion?:string|number;clockVersion?:string|number;randomVersion?:string|number;locale?: string; documentPath?: string; openWorksheetCount?: () => number; release?: string; rtd?: RtdReader };
type CellDetails = {
  row: number; column: number; value: () => import('./calculationTypes.js').FormulaValue; hasFormula: boolean; columnWidth: number;
  worksheet: string; path?: string;
  style?: { numberFormat?: { code?: string }; alignment?: { horizontal?: string }; protection?: { locked?: boolean } };
};

const number = (value: number): Value => ({ kind: 'number', value });
const text = (value: string): Value => ({ kind: 'text', value });
const unknownCategory: ErrorValue = { kind: 'error', code: '#VALUE!' };

const categories = 'address col color contents filename format parentheses prefix protect row type width'.split(' ');
const categoryTranslations = [
  'ünvan col rəng mündəricat fayladi format parentheses prefix protect sətir tip en',
  'dirección columna color contenido nombrearchivo formato parentesis prefijo proteger fila tipo ancho',
  'adresa sloupec barva obsah názevsouboru formát závorky prefix zámek řádek typ šířka',
  'adresse kolonne farve indhold filnavn format parenteser foranstillet beskyt række værditype bredde',
  'adresse spalte farbe inhalt dateiname format klammern präfix schutz zeile typ breite',
  'aadress veerg värv sisu failinimi vorming sulud eesliide kaitse rida tüüp laius',
  'osoite sarake väri sisältö tiedostonnimi muoto sulkeet etuliite suojaus rivi tyyppi leveys',
  'adresse colonne couleur contenu nomfichier format parentheses prefixe protege ligne type largeur',
  'cím oszlop szín tartalom fájlnév forma zárójelek előtag védett sor típus széles',
  'indirizzo col colore contenuto nomefile formato parentesi prefisso proteggi riga tipo larghezza',
  'мекенжай баған түс мазмұны файлатауы пішім жақшалар префикс қорғаныс жол түр ені',
  'adrese kolonna krāsa saturs faila_nosaukums formāts iekavas prefikss aizsargāt rinda tips platums',
  'adresse kol farge innhold filnavn format parenteser prefiks beskytt rad type bredde',
  'adres kolom kleur inhoud bestandsnaam notatie haakjes voorvoegsel bescherming rij type breedte',
  'adres kolumna kolor zawartość nazwa_pliku format nawiasy prefiks ochrona wiersz typ szerokość',
  'endereço col cor conteúdo nome.arquivo formato parênteses prefixo proteger lin tipo largura',
  'endereço col cor conteúdo nome.ficheiro formato parênteses prefixo proteger linha tipo largura',
  'адрес столбец цвет содержимое имяфайла формат скобки префикс защита строка тип длина',
  'adresa stĺpec farba obsah názovsúboru formát zátvorky vloženýznak ochrana riadok typ šírka',
  'address sto color contents filename format parentheses prefix protect vrstica type širina',
  'adress kol färg innehåll filnamn format parenteser prefix skydd rad typ bredd',
  'adres süt renk içerik dosyaadi biçim ayraç önek koruma sat tür genişlik',
  'адреса стовпець колір вміст ім`я_файлу формат дужки префікс захист рядок тип довжина',
];
const categoryNames = new Map(categories.map(key => [key, key]));
for (const row of categoryTranslations) row.split(' ').forEach((label, index) => categoryNames.set(label.normalize(), itemAt(categories, index)));

function fileName(path: string | undefined, sheet: string): string {
  return path ? dirname(path) + (dirname(path).endsWith(sep) ? '' : sep) + '[' + basename(path) + ']' + sheet : '';
}

type FormatToken = { kind: string; raw: string; quoted?: boolean; escaped?: boolean; symbol?: string; currency?: string };

function selectedPresentation(code: string) {
  const { sections } = parseXlsxNumberFormat(code || 'General');
  const [positive, negative] = sections;
  const tokens: readonly FormatToken[] = positive?.tokens ?? [];
  const color = ['black', 'blue', 'cyan', 'green', 'magenta', 'red', 'white', 'yellow'].includes(negative?.color?.toLowerCase() ?? '');
  const parentheses = tokens.some(token => token.kind === 'literal' && !token.quoted && !token.escaped && token.raw.includes('('));
  if (/^general$/iu.test(positive?.source?.trim() ?? '')) return { format: 'G', color, parentheses };
  const symbols = tokens.filter(token => ['amPm', 'dateTime', 'placeholder', 'text'].includes(token.kind));
  const first = symbols[0]?.kind;
  let format = '';
  if (first === 'dateTime') {
    const pattern = symbols.map(token => token.kind === 'dateTime' ? token.symbol?.[0] ?? '?' : token.kind === 'amPm' ? 'a' : '?').join('');
    const patterns: [RegExp, string][] = [
      [/^dmy/u, 'D1'], [/^dm/u, 'D2'], [/^my/u, 'D3'], [/^mdy/u, 'D4'], [/^md/u, 'D5'],
      [/^hmsa/u, 'D6'], [/^hma/u, 'D7'], [/^hms/u, 'D8'], [/^hm/u, 'D9'],
    ];
    format = patterns.find(([match]) => match.test(pattern))?.[1] ?? 'G';
  } else {
    const has = (kind: string) => tokens.some(token => token.kind === kind);
    const currency = tokens.some(token => token.kind === 'locale' && token.currency
      || token.kind === 'literal' && !token.escaped && !token.quoted && token.raw.includes('$'));
    const group = tokens.findIndex((token, index) => token.kind === 'comma' && tokens[index - 1]?.kind === 'placeholder'
      && tokens[index + 1]?.kind === 'placeholder');
    const decimal = tokens.findIndex(token => token.kind === 'decimal');
    format = has('text') ? 'G' : currency ? 'C' : has('percent') ? 'P' : has('exponent') ? 'S'
      : group >= 0 && (decimal < 0 || group < decimal) ? ',' : has('placeholder') ? 'F' : 'G';
    if (format !== 'G') {
      const decimals = decimal < 0 ? [] : tokens.slice(decimal + 1, tokens.findIndex(token => token.kind === 'exponent') < 0
        ? undefined : tokens.findIndex(token => token.kind === 'exponent'));
      format += has('placeholder') ? decimals.reduce((count, token) => count + (token.kind === 'placeholder' ? token.raw.length : 0), 0)
        : format === 'C' ? 15 : '';
    }
  }
  return { format: format + (parentheses ? '()' : '') + (color ? '-' : ''), color, parentheses };
}

function absoluteAddress(row: number, column: number): string {
  return formatXlsxCellReference({ row, column }).replace(/^([A-Z]+)([0-9]+)$/u, (_, letters: string, digits: string) => '$' + letters + '$' + digits);
}

export function xlsxCellInformation(category: string, cell: CellDetails): import('./calculationTypes.js').FormulaValue {
  const key = categoryNames.get(category.toLowerCase().normalize());
  if (key === 'address') return text(absoluteAddress(cell.row, cell.column));
  if (key === 'col') return number(cell.column);
  if (key === 'row') return number(cell.row);
  if (key === 'width') return number(Math.round(cell.columnWidth));
  if (key === 'filename') return text(fileName(cell.path, cell.worksheet));
  if (key === 'protect') return number(cell.style?.protection?.locked === false ? 0 : 1);
  if (key === 'format' || key === 'color' || key === 'parentheses') {
    const presentation = selectedPresentation(cell.style?.numberFormat?.code ?? 'General');
    return key === 'format' ? text(presentation.format)
      : number(cell.value().kind === 'number' && presentation[key] ? 1 : 0);
  }
  if (key === 'contents' || key === 'type' || key === 'prefix') {
    if (key === 'type' && cell.hasFormula) return text('v');
    const value = cell.value();
    if (key === 'contents') return value.kind === 'blank' ? number(0) : value;
    if (key === 'type') return text(value.kind === 'blank' ? 'b' : value.kind === 'text' ? 'l' : 'v');
    const alignment = cell.style?.alignment?.horizontal ?? 'general';
    const labels: Record<string, string> = { general: "'", left: "'", right: '"', center: '^', fill: '\\' };
    return text(value.kind === 'text' ? labels[alignment] ?? '' : '');
  }
  return unknownCategory;
}

export function xlsxEnvironmentInformation(category: string, environment: XlsxFormulaEnvironment | undefined,
  model: { sheets: number; origin?: string; mode?: string }): Value {
  const key = category.toLowerCase();
  if (key === 'numfile') return number(environment?.openWorksheetCount?.() ?? model.sheets);
  if (key === 'recalc') return text(model.mode === 'manual' ? 'Manual' : 'Automatic');
  if (key === 'origin') {
    const { row, column } = parseXlsxCellReference(model.origin ?? 'A1');
    return text('$A:' + absoluteAddress(row, column));
  }
  if (!['directory', 'osversion', 'release', 'system', 'memavail', 'memused', 'totmem'].includes(key)) return unknownCategory;
  if (!environment) return { kind: 'error', code: '#BLOCKED!' };
  if (key === 'directory') {
    const path = environment.documentPath ? dirname(environment.documentPath) : process.cwd();
    return text(path.endsWith(sep) ? path : path + sep);
  }
  if (key === 'osversion') return text(version());
  if (key === 'release') return text(environment.release ?? '');
  if (key === 'system') return text(process.platform === 'darwin' ? 'macintosh' : process.platform === 'win32' ? 'pcdos' : process.platform);
  if (key === 'memavail') return number(freemem());
  if (key === 'memused') return number(process.memoryUsage().heapUsed);
  if (key === 'totmem') return number(totalmem());
  return unknownCategory;
}
