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
// Key, source fixture, page count, source SHA-256, External resave SHA-256.
const original = [
  ['P099', 'pptx-52-native-review-anchors.pptx', 2,
    'c3049ed2caff48ed4880273271bd5031470b2189c67150ed9a0bd90ce4eaac17',
    '3c1142759c059f3a4456ad683f26f9a9fb398451ca5dcd89520734fa997d53fe'],
  ['P115', 'pptx-70-large-composite-geometry.pptx', 160,
    '5d4abe13daad27d00da696ad2e19e8ffdb26df4c300f46cf22d0e3c4ab28ed14',
    '7ab89150fa01dc967304f25175b3befdb84ac7a36aacbdc1ce09ccdce3274603'],
  ['P124', 'pptx-79-chart-compatibility-and-secondary-axis.pptx', 3,
    '27999f0132b3a344820812175131b5dc3d94c6e7a06fac90bfeef287efcea1e6',
    '071f82d54d42c81b564ccce0980ced865e435bd559a2208340e83055a9c65d0c'],
  ['P144', 'regressions/modern-comments/pptx-52-optional-body-multi-monikers.pptx', 2,
    '0964a073c6b861b596085713dbc5445c7b5654730205d5e5fcf4c2ada6b4bfc8',
    'b98c529e6e0a8bc235bcbb1b9d8fe58d05668acd4935ad6b644443573dcb7aa7'],
];

// Independent, reopened Save As controls from the same source bytes.
// Key each run to its actual External build, without accepting arbitrary re-saves.
const revised = {
  P099: '4b66caed3f260ce33d951917ee5233e4a2979c9feff1aad673eee3564012ff57',
  P115: '287c7a698601b4a519d6498b364babcb46aa1cbb17bcac65b9ca74f92d00ff8c',
  P124: '92ad9b155cab1aaa51e83f10e701079ad1410c1c28ddc334b2fe2e563c4c490f',
  P144: '9371e0901c94ec37347d4cd2dae088cb4181a60d93a9b9f055facce01b182038',
};
const version = process.env.MOKREW_PPTX_EXTERNAL_CONTROLS_VERSION ?? 'reference';
if (!['reference','12.1.30324'].includes(version)) throw new Error('Unknown External controls version');
export const cases = version === 'reference' ? original
  : original.map(([id,name,count,sha]) => [id,name,count,sha,revised[id]]);
