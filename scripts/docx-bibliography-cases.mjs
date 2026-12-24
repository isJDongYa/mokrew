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
export const bibliographyFixtures = ['docx-47-bibliography-register.docx'];
export const bibliographyResults = {
  APA: {
    'Published review': '(Chen, 2019)',
    'Field manual': '(River Survey Board, 2024)',
    'Two-source comparison': '(Chen, 2019, p. 14; River Survey Board, 2024, pp. 28–32)',
    'Signed handover': 'Editorial archive citation',
    'Off-site report': 'Reference preserved offline',
    'Source bibliography': 'Chen, A. (2019). Measuring channel drift. Survey Review, 12(2), 11–24.\nRiver Survey Board. (2024). Field observations at Stone Creek. Bristol: Basin Press.',
  },
  MLA: {
    'Published review': '(Chen)',
    'Field manual': '(River Survey Board)',
    'Two-source comparison': '(Chen 14; River Survey Board 28–32)',
    'Signed handover': 'Editorial archive citation',
    'Off-site report': 'Reference preserved offline',
    'Source bibliography': 'Chen, Ada. “Measuring channel drift.” Survey Review, vol. 12, no. 2, 2019, pp. 11–24.\nRiver Survey Board. Field observations at Stone Creek. Basin Press, 2024.',
  },
};
