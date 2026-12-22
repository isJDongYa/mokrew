import { toDataURL } from 'qrcode';

export function encodeSlideQr(value: string): Promise<string> {
  return toDataURL(value, { errorCorrectionLevel: 'M', margin: 4, scale: 8 });
}
