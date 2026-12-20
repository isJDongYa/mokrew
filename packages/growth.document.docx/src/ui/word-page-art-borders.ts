import { isWordArtBorder } from '@mokrew/docx-shared/word-art-borders';

const archiveName = new Map([['palmsColor', 'palmsColo'], ['waveline', 'waveLine']]);

export function predefinedWordPageBorder(style: string, position: string): string {
  if (!isWordArtBorder(style)) return '';
  return '/office-art-borders/' + (archiveName.get(style) ?? style) + '_' + position + '.png';
}
