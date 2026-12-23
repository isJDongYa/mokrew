import type { WordAstContext, WordDocumentEditCommand } from '../../wordTypes.js';
import type { OoxmlDraftEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { wordStories } from '../../ast/wordStories.js';
import { wordPicturePart } from '../../wordPictures.js';
import { moveWordPictureAnchor, shiftWordPictureLayer } from './wordAnchorEditing.js';
import { patchWordImageProperties, replaceWordImage } from './wordDocumentEditor.part07.js';
import { deleteWordDrawingPlacement } from './wordDocumentEditor.part08.js';
import { findAncestor, isWord, requireWordDrawing } from './wordDocumentEditor.part09.js';

// Story paths are resolved from this revision. In particular, an rId in a
// note or header is unrelated to the same rId on the document part.
function hasPicture(blocks: any[], id: string): boolean {
  return blocks.some(block => block.runs?.some(({image}: Record<string, any>) => image?.type === 'image' && image.drawingId === id)
    || block.rows?.some((row: Record<string, any>) => row.cells.some((cell: Record<string, any>) => hasPicture(cell.blocks, id)))
    || block.blocks && hasPicture(block.blocks, id));
}

export function writeStoryPicture(entries: OoxmlDraftEntries, ast: Record<string, any>, parts: Record<string, any>, command: WordDocumentEditCommand) {
  const contents = new Map();
  const story = wordStories(ast.word, ast.container, contents).find(item => item.id === command.storyId);
  if (!story || story.kind === 'note-separator' || !story.partPath
    || (command.partPath !== undefined && command.partPath !== story.partPath)
    || !hasPicture(contents.get(story.id), command.drawingId)) {
    throw new Error('DOCX picture is not in the selected story');
  }
  const partPath = story.partPath;
  const document = parts.read(partPath);
  const root = document.children.find((node: OoxmlXmlElement) => node.kind === 'element');
  if (!root) throw new Error('DOCX picture owner is missing');
  const context: Record<string, any> = { entries, partPath, partChanges:parts, document, root,
    wordNamespace:root.name.namespaceUri, wordPrefix:root.name.prefix || 'w' };
  const placement = requireWordDrawing(context as WordAstContext, command.drawingId, 'blip');
  if (!wordPicturePart(placement)) throw new Error('Select a DrawingML picture');
  // Relationship retirement checks the entire owner part. Layer order and
  // anchor movement, by contrast, are local to a single note, box or story.
  const local = ({body:'body', comment:'comment', footnote:'footnote', endnote:'endnote', 'text-box':'txbxContent'} as Record<string, string>)[story.kind];
  context.body = local ? findAncestor(root, placement, node => isWord(node, local)) : root;
  if (!context.body) throw new Error('DOCX picture story has no matching container');
  switch (command.kind) {
    case 'word.replaceImage':
      replaceWordImage(entries, partPath, context as WordAstContext, command);
      break;
    case 'word.setImageProperties':
      patchWordImageProperties(entries, partPath, context as WordAstContext, command);
      break;
    case 'word.shiftImageLayer':
      shiftWordPictureLayer(context as WordAstContext, command);
      break;
    case 'word.moveImageAnchor': {
      if (!story.blockIds.includes(command.paragraphId)) throw new Error('Move the picture within its original story');
      const item = contents.get(story.id).find((p: Record<string, unknown>) => p.id === command.paragraphId);
      const paragraphId = story.kind === 'text-box' && item?.nativeId ? 'word:para:' + item.nativeId : command.paragraphId;
      moveWordPictureAnchor(context as WordAstContext, {...command, paragraphId});
      break;
    }
    case 'word.deleteDrawing':
      if (!deleteWordDrawingPlacement(partPath, context as WordAstContext, command.drawingId))
        throw new Error('DOCX picture placement is missing');
      break;
    default:
      throw new Error('Unsupported DOCX picture command');
  }
  parts.write(partPath, document);
}
