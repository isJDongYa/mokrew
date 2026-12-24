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
export const fieldProfileFixtures = ['docx-57-field-user-profile.docx'];
export const previousProfile = {
  USERNAME: 'Earlier Dispatch Officer', USERINITIALS: 'EDO', USERADDRESS: '12 Archive Lane\nDepot Office\nHillsborough H1 1AA',
};
export const fieldProfile = {
  name: '梁敏', initials: 'LM', address: '47 Signal Walk\nNorth Intake Operations\nStockton ST4 9DL',
};
export const profileFields = {
  USERNAME: fieldProfile.name, USERINITIALS: fieldProfile.initials, USERADDRESS: fieldProfile.address,
};
