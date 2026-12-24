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
const densities = [
  ['V055', [['BETADIST(0.5,1,2)', .75], ['BETADIST(0.5,1,2,-4.5,7.3)', .66791152, 5e-9], ['BETADIST(0.5,1,2,,2.3)', .387523629, 5e-10]]],
  // The closed form for BETA(1,2) is 1-sqrt(1-p). The three V056 print values do not meet the numeric acceptance tolerance.
  ['Beta inverse', [['BETAINV(0.5,1,2)', .2928932188134525], ['BETAINV(0.5,1,2,-4.5,7.3)', -1.0438600180012603],
    ['BETAINV(0.5,1,2,,2.3)', .6736544032709408]]],
  ['V060', [['BINOMDIST(6,10,0.5,FALSE)', .205078125], ['BINOMDIST(6,10,0.5,TRUE)', .828125]]],
  ['V092', [['CRITBINOM(6,0.5,0.75)', 4], ['CRITBINOM(12,0.3,0.95)', 6]]],
  ['V136', [['ERF(1.234,4.5432)', .08096060, 5e-8, .0809605829105099], ['ERF(0,1.345)', .94284416, 5e-8, .942844171087856]]],
  ['V137', [['ERFC(1.234)', .08096060, 5e-8, .0809605830423316], ['ERFC(0)', 1]]],
  ['V142', [['EXPONDIST(0.2,10,FALSE)', 1.353352832, 5e-10], ['EXPONDIST(2.3,1.5,TRUE)', .968254364, 5e-10]]],
  ['V159', [['GAMMADIST(10,9,2,FALSE)', .03263902, 5e-9], ['GAMMADIST(10,9,2,TRUE)', .068093631, 5e-8, .0680936347218484]]],
  ['V160', [['GAMMAINV(0.068,9,2)', 9.997130086, 5e-7, 9.99712996747266]]],
  ['V161', [['GAMMALN(4.5)', 2.453736571, 5e-10]]],
  ['V174', [['HYPGEOMDIST(1,4,8,20)', .363261, 5e-7]]],
  ['V228', [['LOGINV(0.039084,3.5,1.2)', 4.000025219, 5e-10]]],
  ['V229', [['LOGNORMDIST(4,3.5,1.2)', .039083556, 5e-10]]],
  ['V253', [['NEGBINOMDIST(6,10,0.5)', .076370239, 5e-10]]],
  ['V257', [['NORMDIST(42,40,1.5,TRUE)', .90878878, 5e-9], ['NORMDIST(42,40,1.5,FALSE)', .10934005, 5e-9]]],
  ['V258', [['NORMINV(0.908789,40,1.5)', 42.00000201, 5e-9]]],
  ['V259', [['NORMSDIST(1.333333)', .90878873, 5e-9], ['NORMSDIST(-1.5)', .06680720, 5e-9]]],
  ['V260', [['NORMSINV(0.945)', 1.59819314, 5e-9], ['NORMSINV(0.13)', -1.12639113, 5e-9]]],
  ['V282', [['POISSON(2,5,TRUE)', .124652019, 5e-10], ['POISSON(2,5,FALSE)', .084224337, 5e-10]]],
  ['V374', [['WEIBULL(105,20,100,TRUE)', .92958139, 5e-9], ['WEIBULL(105,20,100,FALSE)', .035588864, 5e-10]]],
  ['Tail limits', [
    ['BETA.DIST(0.5,2,2,FALSE)', 1.5], ['BETA.DIST(0.5,1E8,1E8,TRUE)', .5],
    ['BETA.INV(0.5,1,2,10,20)', 12.928932188134525], ['BETA.DIST(1.1,2,3,TRUE)', '#NUM!'],
    ['BETA.DIST(0.2,2,3,TRUE,,0.5)', .5248], ['BETA.DIST(0.2,2,3,TRUE,"bad",1)', '#VALUE!'],
    ['BINOM.DIST(0,5000000,0,TRUE)', 1], ['BINOM.DIST(0,5000000,1,FALSE)', 0], ['BINOM.DIST(4,3,0.5,FALSE)', '#NUM!'],
    ['BINOM.INV(6,0.5,0.75)', 4], ['BINOM.INV(6,0.5,0)', '#NUM!'], ['BINOM.INV(4,0.5,0.0625)', 0],
    ['POISSON.DIST(0,0,TRUE)', 1], ['POISSON.DIST(0,0,FALSE)', 1], ['POISSON.DIST(1,0,FALSE)', 0],
    ['NEGBINOM.DIST(0,2,0.5,TRUE)', .25], ['NEGBINOM.DIST(1,2,0.5,TRUE)', .5],
    ['HYPGEOM.DIST(1,4,8,20,TRUE)', .4654282765737874], ['HYPGEOM.DIST(0,2,4,5,FALSE)', '#NUM!'],
    ['GAMMA.DIST(1000000,1000000,1,TRUE)', .5001329807608725, 3e-12], ['GAMMA.INV(0,2,3)', 0],
    ['NORM.S.DIST(-37,TRUE)', 5.725571222524577e-300, 1e-310], ['NORM.S.INV(1E-300)', -37.0470962993612],
    ['NORM.S.DIST(0,FALSE)', .3989422804014327], ['NORM.DIST(0,0,0,TRUE)', '#NUM!'], ['NORM.INV(1,0,1)', '#NUM!'],
    ['LOGNORM.DIST(1,0,1,FALSE)', .3989422804014327], ['LOGNORM.DIST(0,0,1,TRUE)', '#NUM!'],
    ['EXPON.DIST(1E-15,2,TRUE)', 1.999999999999998e-15, 1e-27], ['WEIBULL.DIST(0,1,2,FALSE)', .5],
    ['ERF.PRECISE(-1)', -.8427007929497149], ['ERFC.PRECISE(-1)', 1.8427007929497148], ['ERF(10,11)', 2.0884875823216786e-45, 1e-55],
    ["NORM.DIST('Sample measurements'!L2,40,1.5,TRUE)", .9087887802741321],
  ]],
];

const tests = [
  ['V064', [['CHIDIST(3.5,4)', .47787835, 5e-8, .477878344488724], ['CHIDIST(12.34,7)', .089917721, 5e-8, .0899177220310849]]],
  ['V065', [['CHIINV(0.5,4)', 3.356694001, 5e-8 * 3.356694001, 3.35669398003332], ['CHIINV(0.3,7)', 8.38343064, 5e-8 * 8.38343064, 8.38343082860838]]],
  ['V066', [["CHITEST('Sample measurements'!G2:H4,'Sample measurements'!G6:H8)", .000308, 5e-7]]],
  ['V075', [['CONFIDENCE(0.4,5,12)', 1.214775614, 5e-10], ['CONFIDENCE(0.75,9,7)', 1.083909234, 5e-10]]],
  ['V146', [['FDIST(12.345,3,4)', .017226183, 5e-10]]],
  ['V149', [['FINV(0.5,3,4)', .940534076, 5e-10]]],
  ['V156', [["FTEST('Sample measurements'!D6:D10,'Sample measurements'!E6:E10)", .648317847, 5e-10]]],
  ['V349', [['TDIST(1.959999998,60,1)', .027322464, 5e-8, .0273224649879605], ['TDIST(1.959999998,60,2)', .054644927, 5e-8, .0546449299759211]]],
  ['V353', [['TINV(0.054644927,60)', 1.95999999, 5e-8 * 1.95999999, 1.96000002286236]]],
  ['V361', [["TTEST('Sample measurements'!A2:A10,'Sample measurements'!B2:B10,2,1)", .196016, 5e-7]]],
  ['V384', [['ZTEST({3,6,7,8,6,5,4,2,1,9},4)', .090574197, 5e-10], ['ZTEST({3,6,7,8,6,5,4,2,1,9},6)', .863043389, 5e-10]]],
  ['Test limits', [
    ['CHISQ.DIST.RT(200,2)', 3.720075976020836e-44, 1e-54], ['CHISQ.INV.RT(1E-200,2)', 921.0340371976183],
    ['CHISQ.DIST(0,2,FALSE)', .5], ['CHISQ.DIST(0,4,FALSE)', 0], ['CHISQ.INV(0,5)', 0], ['CHISQ.INV.RT(1,4)', 0],
    ['CHISQ.TEST({1,1;2,2},{1,1;2,2})', 1], ['CHISQ.TEST({1,2},{0,2})', '#DIV/0!'], ['CHISQ.TEST({1,2},{1,2;2,1})', '#N/A'],
    ['F.DIST.RT(1E100,5,2)', 1e-100, 1e-110], ['F.DIST(0,2,10,FALSE)', 1], ['F.DIST(-1,2,10,TRUE)', '#NUM!'],
    ['F.INV.RT(0.25,2,2)', 3], ['F.INV(0.25,2,2)', 1 / 3], ['F.TEST({1,2,3},{1,2,3})', 1], ['FTEST({1,1},{2,3})', '#DIV/0!'],
    ['T.DIST.RT(1E160,1)', 1e-160 / Math.PI, 1e-170], ['T.DIST.RT(-1,1)', .75], ['T.DIST(0,1,FALSE)', 1 / Math.PI],
    ['T.INV(0.25,1)', -1], ['T.INV.2T(1,4)', 0], ['T.DIST.2T(-1,4)', '#NUM!'],
    ['T.TEST({1,2,3},{1,2,3},2,3)', 1], ['T.TEST({1,2},{1,2,3},2,1)', '#N/A'],
    ["T.TEST('Sample measurements'!D6:D10,'Sample measurements'!E6:E10,2,2)", .00251547747806766],
    ["T.TEST('Sample measurements'!D6:D10,'Sample measurements'!E6:E10,2,3)", .00286626702545093],
    ["Z.TEST('Sample measurements'!J2:J11,4)", .090574197, 5e-10], ['Z.TEST({1,2},2,0)', '#NUM!'],
    ['CONFIDENCE.NORM(0.05,4,100)', .7839855938160217], ['CONFIDENCE(0.5,5,0)', '#NUM!'],
  ]],
];

export const xlsxProbabilitySheets = [['Distributions', densities], ['Significance tests', tests]];

export function probabilityRows(groups) {
  let next = 5;
  return groups.map(([id, cases]) => [id, cases.map(([formula, expected, tolerance, independentlyCalculated]) => ({
    row: next++, formula, expected, tolerance, independentlyCalculated,
  }))]);
}
