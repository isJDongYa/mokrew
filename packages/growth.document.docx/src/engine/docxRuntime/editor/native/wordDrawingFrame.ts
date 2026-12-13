// The same page coordinates are used by picture, WordArt, shape and text box placement.
export function wordDrawingFrame(command:Record<string,unknown>) {
  if (command.placement !== 'floating') return {start:'<wp:inline distT="0" distB="0" distL="0" distR="0">',wrap:'',end:'</wp:inline>'};
  const position = (value:unknown) => {
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 0 || value > 10000)
      throw new RangeError('Invalid drawing position on the page');
    return Math.round(value * 12_700);
  };
  const start = '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
    + '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>' + position(command.horizontalOffset) + '</wp:posOffset></wp:positionH>'
    + '<wp:positionV relativeFrom="page"><wp:posOffset>' + position(command.verticalOffset) + '</wp:posOffset></wp:positionV>';
  return {start,wrap:'<wp:wrapNone/>',end:'</wp:anchor>'};
}
