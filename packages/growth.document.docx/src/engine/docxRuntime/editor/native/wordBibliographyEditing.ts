import { ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/xmlAst';
import { bibliographySourcesRoot, bibliographyStylePaths, isWordBibliographyStyle } from '../../wordBibliography.js';

export function editWordBibliographyStyle(parts: OoxmlPartDrafts, stores: readonly string[], style: unknown) {
  if (!isWordBibliographyStyle(style)) throw new Error('Unsupported DOCX bibliography style');
  const styles = {
    SelectedStyle: '\\' + bibliographyStylePaths[style],
    StyleName: style,
    URI: 'http://schemas.openxmlformats.org/bibliographicStyle/' + style,
  };
  for (const partPath of stores) {
    const document = parts.read(partPath);
    const root = bibliographySourcesRoot(document);
    if (!root) throw new Error('DOCX bibliography source store changed before editing: ' + partPath);
    for (const [name, value] of Object.entries(styles)) setOoxmlAttribute(root, ooxmlName('', name, ''), value);
    parts.write(partPath, document);
  }
}
