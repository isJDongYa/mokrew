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
export const fieldsFixtures = ['docx-40-field-register.docx', 'docx-16-character-formatting.docx'];
export const bookmarkLink = 'https://example.org/calibration-register';
export const addedBookmark = 'ShiftReview';

export const fieldCases = [
  ['V024', 'Author', 'AUTHOR', 'Rina Patel'],
  ['V025', 'Glossary text', 'AUTOTEXT', 'Hold pressure at 42 kPa.'],
  ['V029', 'Comments', 'COMMENTS', 'Calibration confirmed for November.'],
  ['V030', 'Comparison', 'COMPARE', '1'],
  ['V031', 'Created', 'CREATEDATE', '19 Apr 2026'],
  ['V033', 'Live date', 'DATE', '2026-12-02'],
  ['V034', 'Capacity', 'DOCPROPERTY', '3,764.25'],
  ['V035', 'Inspection tag', 'DOCVARIABLE', 'WR-FD-908'],
  ['V036', 'Editing minutes', 'EDITTIME', '45'],
  ['V037', 'Filename', 'FILENAME', fieldsFixtures[0]],
  ['V040', 'Form checkbox', 'FORMCHECKBOX', '☒'],
  ['V041', 'Form dropdown', 'FORMDROPDOWN', 'Proceed'],
  ['V042', 'Form text', 'FORMTEXT', 'West gate'],
  ['V043', 'Reserve navigation', 'GOTOBUTTON', 'Go to reserve record'],
  ['V046', 'Conditional', 'IF', 'Ready'],
  ['V050', 'Keywords', 'KEYWORDS', 'west reach; pressure gauge'],
  ['V051', 'Last saved by', 'LASTSAVEDBY', 'Sofia Herrera'],
  ['V060', 'Referencing note', 'NOTEREF', '1'],
  ['V061', 'Character statistic', 'NUMCHARS', '1499'],
  ['V062', 'Physical pages', 'NUMPAGES', '3'],
  ['V063', 'Word statistic', 'NUMWORDS', '231'],
  ['V064', 'Printed page', 'PAGE', '8'],
  ['V065', 'Reserve page', 'PAGEREF', '7'],
  ['V067', 'Last printed', 'PRINTDATE', '2026-11-22'],
  ['V069', 'Quoted value', 'QUOTE', 'Ready For Inspection'],
  ['V071', 'Read reserve bookmark', 'REF', 'WR-204'],
  ['V072', 'Revision', 'REVNUM', '14'],
  ['V073', 'Last saved', 'SAVEDATE', '2026-11-28 16:05'],
  ['V074', 'Section number', 'SECTION', '2'],
  ['V075', 'Pages in section', 'SECTIONPAGES', '2'],
  ['V076', 'Primary label', 'SEQ', '4'],
  ['V077', 'Remembered state', 'SET', ''],
  ['V079', 'Current heading', 'STYLEREF', 'Inspection references'],
  ['V080', 'Subject', 'SUBJECT', 'Reservoir instrument verification'],
  ['V081', 'Unicode symbol', 'SYMBOL', 'Ω'],
  ['V084', 'Source template', 'TEMPLATE', 'WestReach.dotx'],
  ['V085', 'Live time', 'TIME', '08:14:16'],
  ['V086', 'Title', 'TITLE', 'West Reach Field Register'],
];
