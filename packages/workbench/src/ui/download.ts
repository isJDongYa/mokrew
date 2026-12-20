export function safeFilename(value: string, fallback: string): string {
  return value.replace(/[\x00-\x1f\x7f\/:*?"<>|]/gu, '_').trim().replace(/^[.]+|[.]+$/gu, '').slice(0, 120) || fallback;
}
export function downloadFile(asset: Blob, filename: string, releaseAfter = 2000): void {
  const url = URL.createObjectURL(asset);
  try {
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    link.click();
  } finally {
    // The browser consumes the URL asynchronously after the click.
    setTimeout(() => URL.revokeObjectURL(url), releaseAfter);
  }
}
