// Point distances, clockwise degrees and unit opacity are shared by the
// renderer, the text settings dialog and native text writers.
export const glyphDefaults = {
  glyphShadow:{color:'#000000',direction:45,distance:2,blur:3,alpha:.45},
  glyphGlow:{color:'#5385D4',radius:5,alpha:.65},
  glyphReflection:{distance:1,alpha:.5,extent:.9},
} as const;
