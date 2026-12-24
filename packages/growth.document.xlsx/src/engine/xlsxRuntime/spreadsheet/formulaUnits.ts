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
type Unit = { family: string; scale: number; shift: number; metric: boolean; power: number };
const units = new Map<string, Unit>();
const prefixes = new Map([['Y', 1e24], ['Z', 1e21], ['E', 1e18], ['P', 1e15], ['T', 1e12], ['G', 1e9], ['M', 1e6], ['k', 1e3],
  ['h', 1e2], ['da', 1e1], ['e', 1e1], ['d', 1e-1], ['c', 1e-2], ['m', 1e-3], ['u', 1e-6],
  ['n', 1e-9], ['p', 1e-12], ['f', 1e-15], ['a', 1e-18], ['z', 1e-21], ['y', 1e-24]]);

const binaryPrefixes = new Map(['ki','Mi','Gi','Ti','Pi','Ei','Zi','Yi'].map((p,i) => [p, 2 ** (10 * (i + 1))] as const));
function register(family: string, entries: ReadonlyArray<readonly [string, number, boolean?, number?]>, power = 1): void {
  for (const [names, scale, metric = false, shift = 0] of entries) {
    for (const name of names.split(' ')) units.set(name, { family, scale, shift, metric, power });
  }
}

register('mass', [['g', 1, true], ['lbm', 453.59237], ['ozm', 28.349523125], ['sg', 14_593.902937206364], ['u', 1.66053906660e-21, true]]);
const pound = 453.59237;
register('mass', [['grain', pound / 7000], ['cwt shweight', 100 * pound], ['uk_cwt lcwt hweight', 112 * pound],
  ['stone', 14 * pound], ['ton', 2000 * pound], ['uk_ton LTON brton', 2240 * pound]]);
const lightYear = 299792458 * 31557600;
const surveyFoot = 1200 / 3937;
register('length', [['m', 1, true], ['ang', 1e-10, true], ['ft', .3048], ['in', .0254], ['mi', 1609.344], ['Nmi', 1852],
  ['Pica Picapt', .0254 / 72], ['pica', .0254 / 6], ['yd', .9144], ['ell', 45 * .0254], ['ly', lightYear],
  ['parsec pc', 149597870700 * 648000 / Math.PI, true], ['survey_mi', 5280 * surveyFoot]]);
// The prefix applies to the length, before squaring/cubing. Volume scales
// are in litres so existing liquid measures can use the same conversions.
for (const name of ['m','ang','ft','in','ly','mi','Nmi','Pica','Picapt','yd']) {
  const length = units.get(name);
  if (!length) throw new Error('XLSX unit table is missing a base length');
  register('area', [[name + '2 ' + name + '^2', length.scale ** 2, length.metric]], 2);
  register('volume', [[name + '3 ' + name + '^3', 1000 * length.scale ** 3, length.metric]], 3);
}
register('area', [['uk_acre',43560 * .3048 ** 2], ['us_acre',43560 * surveyFoot ** 2], ['ar',100,true],
  ['ha',10000], ['Morgen',2500]]);
register('information', [['byte',8,true], ['bit',1,true]]);
register('speed', [['admkn',6080 * .3048 / 3600], ['kn',1852 / 3600], ['m/h m/hr',1 / 3600,true],
  ['m/s m/sec',1,true], ['mph',1609.344 / 3600]]);
register('time', [['sec s', 1, true], ['mn min', 60], ['hr', 3600], ['day d', 86400], ['yr', 365.25 * 86400]]);
register('pressure', [['at atm', 101_325], ['mmHg', 133.322387415], ['P p Pa', 1, true], ['psi', 4.4482216152605 / .0254 ** 2], ['Torr', 101325 / 760]]);
register('force', [['N', 1, true], ['dy dyn', 1e-5, true], ['lbf', 4.4482216152605]]);
register('energy', [['J', 1, true], ['BTU btu', 1055.05585262], ['c', 4.184, true], ['cal', 4.1868, true],
  ['e', 1e-7, true], ['ev eV', 1.602176634e-19, true], ['flb', 1.3558179483314], ['Wh wh', 3600, true],
  ['HPh hh', 745.6998715822702 * 3600]]);
register('power', [['W w', 1, true], ['H hp HP h', 745.6998715822702], ['PS',735.49875]]);
register('magnetism', [['T', 1, true], ['ga', 1e-4, true]]);
register('temperature', [['K kel', 1, true], ['C cel', 1, false, 273.15], ['F fah', 5 / 9, false, 459.67 * 5 / 9],
  ['Rank',5 / 9], ['Reau',1.25,false,273.15]]);
const usGallon = 3.785411784;
const imperialGallon = 4.54609;
register('volume', [['l L lt', 1, true], ['ml', .001], ['AU_tbs', .02], ['CZ_mass', 1.4147], ['CZ_mug', .358],
  ['GB_tbs CA_tbs JP_tbs', .015], ['imperial_gal uk_gal AU_gal CA_gal GB_gal', imperialGallon],
  ['imperial_oz AU_oz CA_oz GB_oz', imperialGallon / 160],
  ['imperial_pt AU_pt CA_pt GB_pt uk_pt', imperialGallon / 8],
  ['imperial_qt uk_qt AU_qt CA_qt GB_qt', imperialGallon / 4],
  ['JP_cup', .2], ['metric_cup AU_cup CA_cup NZ_cup', .25],
  ['metric_tsp tspm AU_tsp CA_tsp JP_tsp GB_tsp', .005],
  ['barrel',42 * usGallon], ['bushel',2150.42 * .0254 ** 3 * 1000],
  ['GRT regton',100 * .3048 ** 3 * 1000], ['MTON',40 * .3048 ** 3 * 1000],
  ['gal US_gal', usGallon], ['qt US_qt', usGallon / 4], ['pt us_pt US_pt', usGallon / 8],
  ['cup US_cup', usGallon / 16], ['oz US_oz', usGallon / 128],
  ['tbs US_tbs', usGallon / 256], ['tsp US_tsp', usGallon / 768]]);

function unit(name: string): Unit | undefined {
  const direct = units.get(name);
  if (direct) return direct;
  for (const characters of [2, 1]) {
    const base = units.get(name.slice(characters));
    if (!base?.metric) continue;
    const prefix = name.slice(0, characters);
    const scale = prefixes.get(prefix) ?? (base.family === 'information' && binaryPrefixes.get(prefix));
    if (scale) return { ...base, scale: base.scale * scale ** base.power };
  }
  return undefined;
}

export function convertXlsxUnits(value: number, from: string, to: string): number | '#N/A' | '#NUM!' {
  const source = unit(from);
  const target = unit(to);
  if (!source || !target || source.family !== target.family) return '#N/A';
  // Avoid overflowing a common base (e.g. converting large light years to parsecs).
  const result = source.shift === target.shift
      ? value * (source.scale / target.scale)
      : (value * source.scale + source.shift - target.shift) / target.scale;
  return Number.isFinite(result) ? result || 0 : '#NUM!';
}
