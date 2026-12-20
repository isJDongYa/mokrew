// WPS and Word store editable WordArt as a warped text box and run
// properties. Both the local swatches and the writer use these properties.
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
