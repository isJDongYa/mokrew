type Unit = { family: string; scale: number; shift: number; metric: boolean };
const units = new Map<string, Unit>();
const prefixes = new Map([['E', 1e18], ['P', 1e15], ['T', 1e12], ['G', 1e9], ['M', 1e6], ['k', 1e3],
  ['h', 1e2], ['da', 1e1], ['e', 1e1], ['d', 1e-1], ['c', 1e-2], ['m', 1e-3], ['u', 1e-6],
  ['n', 1e-9], ['p', 1e-12], ['f', 1e-15], ['a', 1e-18], ['z', 1e-21], ['y', 1e-24]]);

function register(family: string, entries: ReadonlyArray<readonly [string, number, boolean?, number?]>): void {
  for (const [names, scale, metric = false, shift = 0] of entries) {
    for (const name of names.split(' ')) units.set(name, { family, scale, shift, metric });
  }
}

register('mass', [['g', 1, true], ['lbm', 453.59237], ['ozm', 28.349523125], ['sg', 14_593.902937206364], ['u', 1.66053906660e-21]]);
register('length', [['m', 1, true], ['ang', 1e-10], ['ft', .3048], ['in', .0254], ['mi', 1609.344], ['Nmi', 1852],
  ['Pica', .0254 / 72], ['yd', .9144]]);
register('time', [['sec s', 1, true], ['mn min', 60], ['hr', 3600], ['day d', 86400], ['yr', 365.25 * 86400]]);
register('pressure', [['at atm', 101_325], ['mmHg', 133.322387415], ['P p Pa', 1, true]]);
register('force', [['N', 1, true], ['dy dyn', 1e-5, true], ['lbf', 4.4482216152605]]);
register('energy', [['J', 1, true], ['BTU btu', 1055.05585262], ['c', 4.184, true], ['cal', 4.1868, true],
  ['e', 1e-7, true], ['ev eV', 1.602176634e-19, true], ['flb', 1.3558179483314], ['Wh wh', 3600, true],
  ['HPh hh', 745.6998715822702 * 3600]]);
register('power', [['W w', 1, true], ['H hp', 745.6998715822702]]);
register('magnetism', [['T', 1, true], ['ga', 1e-4, true]]);
register('temperature', [['K kel', 1, true], ['C cel', 1, false, 273.15], ['F fah', 5 / 9, false, 459.67 * 5 / 9]]);
const usGallon = 3.785411784;
const imperialGallon = 4.54609;
register('volume', [['l L lt', 1, true], ['ml', .001, true], ['AU_tbs', .02], ['CZ_mass', 1.4147], ['CZ_mug', .358],
  ['GB_tbs CA_tbs JP_tbs', .015], ['imperial_gal AU_gal CA_gal GB_gal', imperialGallon],
  ['imperial_oz AU_oz CA_oz GB_oz', imperialGallon / 160],
  ['imperial_pt AU_pt CA_pt GB_pt uk_pt', imperialGallon / 8],
  ['imperial_qt AU_qt CA_qt GB_qt', imperialGallon / 4],
  ['JP_cup', .2], ['metric_cup AU_cup CA_cup NZ_cup', .25],
  ['metric_tsp AU_tsp CA_tsp JP_tsp GB_tsp', .005],
  ['gal US_gal', usGallon], ['qt US_qt', usGallon / 4], ['pt us_pt US_pt', usGallon / 8],
  ['cup US_cup', usGallon / 16], ['oz US_oz', usGallon / 128],
  ['tbs US_tbs', usGallon / 256], ['tsp US_tsp', usGallon / 768]]);

function unit(name: string): Unit | undefined {
  const direct = units.get(name);
  if (direct) return direct;
  for (const characters of [2, 1]) {
    const scale = prefixes.get(name.slice(0, characters));
    const base = units.get(name.slice(characters));
    if (scale && base?.metric) return { ...base, scale: base.scale * scale };
  }
}

export function convertXlsxUnits(value: number, from: string, to: string): number | '#N/A' | '#NUM!' {
  const source = unit(from);
  const target = unit(to);
  if (!source || !target || source.family !== target.family) return '#N/A';
  const result = (value * source.scale + (source.shift - target.shift)) / target.scale;
  return Number.isFinite(result) ? result || 0 : '#NUM!';
}
