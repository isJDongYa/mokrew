// WPS and Word store editable WordArt as a warped text box and run
// properties. Both the local swatches and the writer use these properties.
export const wordArtPresets = ['textArchUp','textArchDown','textWave1'] as const;

// Point distances, clockwise degrees and unit opacity are shared by the
// renderer, the text settings dialog and the native w14 writer.
export const glyphDefaults = {
  glyphShadow:{color:'#000000',direction:45,distance:2,blur:3,alpha:.45},
  glyphGlow:{color:'#5385D4',radius:5,alpha:.65},
  glyphReflection:{distance:1,alpha:.5,extent:.9},
} as const;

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
