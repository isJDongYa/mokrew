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
export type Flag = 'isCanvas' | 'shadowObscured';
export type Part = {kind:'contentPart'; relationshipId:string; bwMode?:string; name?:string};
export type Member = {kind:'lineSketchStyleProps'|'classification'|'hlinkClr'; memberId:string; uri:string;
  value?:string; relationshipId?:string; preset?:string; seed?:string; sd?:string};
export type Extension = {kind:Flag;value:boolean}|Part|Member|{
  kind:'animPr';uri:string;name:string;length:string;offset:string;count:number|string;auto:boolean;extensions:number;
};
