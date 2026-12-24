import { itemAt } from '@mokrew/contracts/field-values';
const SVG_MIME = 'image/svg+xml';

export async function rasterizeOfficeSvg(base64: string): Promise<{ width: number; height: number; pngBase64: string }> {
  const image = new Image();
  image.src = 'data:' + SVG_MIME + ';base64,' + base64;
  await image.decode();
  const { naturalWidth: width, naturalHeight: height } = image;
  if (!width || !height) throw new Error('SVG image has no drawable viewport');
  const scale = Math.min(2, 2048 / Math.max(width, height));
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(width * scale));
  canvas.height = Math.max(1, Math.round(height * scale));
  const context = canvas.getContext('2d');
  if (!context) throw new Error('SVG fallback canvas is unavailable');
  context.drawImage(image, 0, 0, canvas.width, canvas.height);
  return { width, height, pngBase64: itemAt(canvas.toDataURL('image/png').split(','), 1) };
}
