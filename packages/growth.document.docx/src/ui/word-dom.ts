// cloneNode returns Node even when the page layout requires an exact DOM subtype.
// Check the clone itself before reading its layout or control properties.
export function cloneWordElement<T extends Element>(node: Node, type: { new(): T }, deep = false): T {
  const clone = node.cloneNode(deep);
  if (!(clone instanceof type)) throw new TypeError('Unexpected Word layout element');
  return clone;
}

export function wordCanvasContext(canvas: HTMLCanvasElement, settings?: CanvasRenderingContext2DSettings) {
  const context = canvas.getContext('2d', settings);
  if (!context) throw new Error('Canvas 2D drawing is unavailable');
  return context;
}
