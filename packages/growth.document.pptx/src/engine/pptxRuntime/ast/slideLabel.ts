// An ordinal belongs to the current roster, not to an immutable slide node.
// Only pages with no authored cSld/@name follow their current position.
export function pptxSlideLabel(slide: { name?: string; inferredName?: boolean }, position: number) {
  return slide.inferredName ? `Slide ${position + 1}` : slide.name;
}
