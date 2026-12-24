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
export const DRAWING_LOCK_DEFINITIONS = Object.freeze({
  sp: Object.freeze({ path: ['nvSpPr', 'cNvSpPr'], element: 'spLocks', attributes: ['noChangeAspect', 'noGrp', 'noMove', 'noResize', 'noRot', 'noSelect', 'noTextEdit', 'noAdjustHandles', 'noEditPoints'] }),
  pic: Object.freeze({ path: ['nvPicPr', 'cNvPicPr'], element: 'picLocks', attributes: ['noChangeAspect', 'noCrop', 'noGrp', 'noMove', 'noResize', 'noRot', 'noSelect'] }),
  graphicFrame: Object.freeze({ path: ['nvGraphicFramePr', 'cNvGraphicFramePr'], element: 'graphicFrameLocks', attributes: ['noChangeAspect', 'noDrilldown', 'noGrp', 'noMove', 'noResize', 'noSelect'] }),
  grpSp: Object.freeze({ path: ['nvGrpSpPr', 'cNvGrpSpPr'], element: 'grpSpLocks', attributes: ['noChangeAspect', 'noGrp', 'noMove', 'noResize', 'noRot', 'noSelect', 'noUngrp'] }),
  cxnSp: Object.freeze({ path: ['nvCxnSpPr', 'cNvCxnSpPr'], element: 'cxnSpLocks', attributes: ['noAdjustHandles', 'noChangeArrowheads', 'noChangeAspect', 'noChangeShapeType', 'noEditPoints', 'noGrp', 'noMove', 'noResize', 'noRot', 'noSelect'] }),
});

const definitions = new Map(Object.entries(DRAWING_LOCK_DEFINITIONS));
export function drawingLockDefinition(name: string) {
  return definitions.get(name);
}

const lockTypes: Readonly<Record<string, keyof typeof DRAWING_LOCK_DEFINITIONS>> = {
  shape: 'sp', image: 'pic', video: 'pic', audio: 'pic', group: 'grpSp', connector: 'cxnSp',
  chart: 'graphicFrame', table: 'graphicFrame', diagram: 'graphicFrame', 'embedded-object': 'graphicFrame',
};

export function checkDrawingLocks(type: string, values: NonNullable<import('../presentationTypes.js').PresentationDrawing['locks']>) {
  const kind = lockTypes[type];
  if (!kind) throw new TypeError('PPTX drawing does not expose editable locks: ' + type);
  for (const [name, value] of Object.entries(values)) {
    if (typeof value !== 'boolean' || !DRAWING_LOCK_DEFINITIONS[kind].attributes.includes(name)) {
      throw new TypeError('Invalid PPTX lock ' + name + ' for ' + type);
    }
  }
}
