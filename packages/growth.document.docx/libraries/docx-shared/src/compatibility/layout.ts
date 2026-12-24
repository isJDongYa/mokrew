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
// Local layout preferences supply missing rules only. Authored settings
// always precede target defaults, even when the explicit value is false.
export type DocxLayoutProfile = Readonly<{
  id:string; version:string;
  digits?:'whole-then-split';
  orphanLines?:1|2;
}>;

export const docxLayoutProfiles = {
  standard: Object.freeze({id:'standard',version:'1'}),
  desktop: Object.freeze({id:'desktop',version:'12.1.29182',digits:'whole-then-split',orphanLines:2}),
} as const satisfies Record<string,DocxLayoutProfile>;

// Only explicit reviews match a known environment. Neither an ordinary
// save nor the local line break preference consults this list.
const observed = Object.freeze({
  product:'desktop-word',version:docxLayoutProfiles.desktop.version,
  platform:'macos',language:'zh-CN',fonts:'device',purpose:'display',
});
export const docxReviewTargets = Object.freeze([
  observed,
  Object.freeze({
    product:'microsoft-word',version:'16.118.26121439',
    platform:'macos',language:'zh-CN',fonts:'device',purpose:'display',
  }),
]);

export function docxLayoutTarget(target:{product:string;version:string;platform:string;language?:string;fonts?:string}) {
  return target.product===observed.product && target.platform===observed.platform
    && target.language===observed.language && (target.fonts===observed.fonts||target.fonts==='local')
    && target.version===observed.version
    ? docxLayoutProfiles.desktop : docxLayoutProfiles.standard;
}

// Consult this only after paragraph and document rules have been resolved.
export function implicitDigitWrap(profile:DocxLayoutProfile, text:string) {
  if (profile.digits==='whole-then-split' && /[0-9]{2}/u.test(text))
    return {wordBreak:'normal',overflowWrap:'anywhere',source:'consecutive-digits'} as const;
  return undefined;
}
