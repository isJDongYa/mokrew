// Independent geometry for the child of a pair of rotated/flipped groups.
export function nestedCenter(slide) {
  const outer = slide.elements.find(s => s.id === '79');
  const inner = outer.children.find(s => s.id === '78');
  const {bounds} = inner.children.find(s => s.id === '71');
  const point = {x:bounds.x+bounds.width/2, y:bounds.y+bounds.height/2};
  return [inner, outer].reduce((p, group) => {
    const frame = group.childBounds, {x,y,width,height} = group.bounds;
    const dx = ((p.x-frame.x)/frame.width-.5)*width*(group.flipHorizontal ? -1 : 1);
    const dy = ((p.y-frame.y)/frame.height-.5)*height*(group.flipVertical ? -1 : 1);
    const radians = (group.rotation ?? 0)*Math.PI/180;
    return {x:x+width/2+dx*Math.cos(radians)-dy*Math.sin(radians),
      y:y+height/2+dx*Math.sin(radians)+dy*Math.cos(radians)};
  }, point);
}
