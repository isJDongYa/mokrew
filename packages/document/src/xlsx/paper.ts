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
// ECMA-376 Part 1 §18.3.1.63. Dimensions are in millimetres, in the order
// given by the paper code (Ledger and rotated stock can already be wide).
type Stock = readonly [id: number, name: string, width: number, height: number];
const inches = (id: number, name: string, width: number, height: number): Stock =>
  [id, name, width * 25.4, height * 25.4];
const letter = inches(1,'Letter',8.5,11);
export const sheetPaperSizes: readonly Stock[] = [
  letter, inches(2,'Letter Small',8.5,11), inches(3,'Tabloid',11,17),
  inches(4,'Ledger',17,11), inches(5,'Legal',8.5,14), inches(6,'Statement',5.5,8.5),
  inches(7,'Executive',7.25,10.5), [8,'A3',297,420], [9,'A4',210,297], [10,'A4 Small',210,297],
  [11,'A5',148,210], [12,'B4',250,353], [13,'B5',176,250], inches(14,'Folio',8.5,13),
  [15,'Quarto',215,275], inches(16,'10 × 14',10,14), inches(17,'11 × 17',11,17), inches(18,'Note',8.5,11),
  inches(19,'Envelope #9',3.875,8.875), inches(20,'Envelope #10',4.125,9.5), inches(21,'Envelope #11',4.5,10.375),
  inches(22,'Envelope #12',4.75,11), inches(23,'Envelope #14',5,11.5), inches(24,'C',17,22),
  inches(25,'D',22,34), inches(26,'E',34,44), [27,'Envelope DL',110,220], [28,'Envelope C5',162,229],
  [29,'Envelope C3',324,458], [30,'Envelope C4',229,324], [31,'Envelope C6',114,162], [32,'Envelope C65',114,229],
  [33,'Envelope B4',250,353], [34,'Envelope B5',176,250], [35,'Envelope B6',176,125], [36,'Envelope Italy',110,230],
  inches(37,'Envelope Monarch',3.875,7.5), inches(38,'Envelope 6¾',3.625,6.5), inches(39,'US Fanfold',14.875,11),
  inches(40,'German Fanfold',8.5,12), inches(41,'German Legal Fanfold',8.5,13), [42,'ISO B4',250,353],
  [43,'Japanese Double Postcard',200,148], inches(44,'9 × 11',9,11), inches(45,'10 × 11',10,11),
  inches(46,'15 × 11',15,11), [47,'Envelope Invite',220,220], inches(50,'Letter Extra',9.275,12),
  inches(51,'Legal Extra',9.275,15), inches(52,'Tabloid Extra',11.69,18), [53,'A4 Extra',236,322],
  inches(54,'Letter Transverse',8.275,11), [55,'A4 Transverse',210,297], inches(56,'Letter Extra Transverse',9.275,12),
  [57,'Super A',227,356], [58,'Super B',305,487], inches(59,'Letter Plus',8.5,12.69), [60,'A4 Plus',210,330],
  [61,'A5 Transverse',148,210], [62,'JIS B5 Transverse',182,257], [63,'A3 Extra',322,445], [64,'A5 Extra',174,235],
  [65,'ISO B5 Extra',201,276], [66,'A2',420,594], [67,'A3 Transverse',297,420], [68,'A3 Extra Transverse',322,445],
  [69,'Japanese Double Postcard',200,148], [70,'A6',105,148],
  // The table only names the Japanese envelopes. Use the PWG media sizes
  // (CUPS EnvKaku2/3, EnvChou3/4 and EnvYou4). For 75 and 106–108 rotate
  // the corresponding non-rotated stock (1 and 93–95).
  [71,'Kaku #2',240,332], [72,'Kaku #3',216,277], [73,'Chou #3',120,235], [74,'Chou #4',90,205],
  inches(75,'Letter Rotated',11,8.5), [76,'A3 Rotated',420,297], [77,'A4 Rotated',297,210], [78,'A5 Rotated',210,148],
  [79,'JIS B4 Rotated',364,257], [80,'JIS B5 Rotated',257,182], [81,'Japanese Postcard Rotated',148,100],
  [82,'Japanese Double Postcard Rotated',148,200], [83,'A6 Rotated',148,105], [84,'Kaku #2 Rotated',332,240],
  [85,'Kaku #3 Rotated',277,216], [86,'Chou #3 Rotated',235,120], [87,'Chou #4 Rotated',205,90],
  [88,'JIS B6',128,182], [89,'JIS B6 Rotated',182,128], inches(90,'12 × 11',12,11), [91,'You #4',105,235],
  [92,'You #4 Rotated',235,105], [93,'PRC 16K',146,215], [94,'PRC 32K',97,151], [95,'PRC 32K Big',97,151],
  [96,'PRC #1',102,165], [97,'PRC #2',102,176], [98,'PRC #3',125,176], [99,'PRC #4',110,208],
  [100,'PRC #5',110,220], [101,'PRC #6',120,230], [102,'PRC #7',160,230], [103,'PRC #8',120,309],
  [104,'PRC #9',229,324], [105,'PRC #10',324,458], [106,'PRC 16K Rotated',215,146],
  [107,'PRC 32K Rotated',151,97], [108,'PRC 32K Big Rotated',151,97], [109,'PRC #1 Rotated',165,102],
  [110,'PRC #2 Rotated',176,102], [111,'PRC #3 Rotated',176,125], [112,'PRC #4 Rotated',208,110],
  [113,'PRC #5 Rotated',220,110], [114,'PRC #6 Rotated',230,120], [115,'PRC #7 Rotated',230,160],
  [116,'PRC #8 Rotated',309,120], [117,'PRC #9 Rotated',324,229], [118,'PRC #10 Rotated',458,324],
];
const byId = new Map(sheetPaperSizes.map(stock => [stock[0], stock]));
export function isSheetPaperSize(id: number): boolean {
  return byId.has(id);
}
const unitMM: Record<string, number> = { mm: 1, cm: 10, in: 25.4, pt: 25.4 / 72, pc: 25.4 / 6, pi: 25.4 / 6 };
function millimetres(measure: unknown) {
  if (!measure || typeof measure !== 'object' || !('unit' in measure) || !('value' in measure)
    || typeof measure.unit !== 'string' || typeof measure.value !== 'number') return;
  const length = measure.value * (unitMM[measure.unit] ?? 0);
  if (Number.isFinite(length) && length > 0) return length;
  return undefined;
}

export function sheetPaperDimensions(setup: {
  paperSize?: number; paperWidth?: unknown; paperHeight?: unknown; orientation?: string;
}) {
  const id = setup.paperSize ?? 1;
  const stock = byId.get(id);
  const customWidth = millimetres(setup.paperWidth);
  const customHeight = millimetres(setup.paperHeight);
  // A single measure cannot identify custom stock. Preserve it on the source
  // without mixing it with the other dimension of a different paper size.
  const custom = customWidth !== undefined && customHeight !== undefined;
  let width = custom ? customWidth : (stock ?? letter)[2];
  let height = custom ? customHeight : (stock ?? letter)[3];
  if (setup.orientation === 'landscape' && width < height || setup.orientation === 'portrait' && width > height) {
    [width, height] = [height, width];
  }
  return { width, height, custom, ...(!stock && { paperSizeDiagnostic: {
    code: 'XLSX_UNKNOWN_PAPER_SIZE', paperSize: id, layout: custom ? 'custom' : 'Letter',
  } }) };
}
