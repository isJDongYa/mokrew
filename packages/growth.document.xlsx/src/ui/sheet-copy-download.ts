import { downloadFile } from '@mokrew/workbench/ui/download';
import { decodeBase64 } from '@mokrew/workbench/ui/values';

export function downloadSheetCopy(filename: string, base64: string) {
  const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  downloadFile(new Blob([decodeBase64(base64)], { type }), filename, 30_000);
}
