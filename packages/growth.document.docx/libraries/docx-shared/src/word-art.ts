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
// Presets combine text geometry with editable run effects.
export const wordArtPresets = ['textArchUp','textArchDown','textWave1'] as const;

export function wordArtEffects(effect:string|undefined,color:string){
  switch(effect){
    case undefined:case 'plain':return {};
    case 'outlineShadow':return {glyphOutline:{color:'#123149',width:.75},glyphShadow:true};
    case 'outline':return {glyphFill:'none',glyphOutline:{color,width:1}};
    case 'shadow':return {glyphShadow:true};
    case 'reflection':return {glyphReflection:true};
    case 'glow':return {glyphGlow:true};
    default:throw new TypeError('Choose a supported WordArt effect');
  }
}
