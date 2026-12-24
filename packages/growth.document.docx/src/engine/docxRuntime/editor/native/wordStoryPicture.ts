/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import type { WordAstContext, WordCommand, WordPartChanges, WordSessionSnapshot } from '../../wordTypes.js';
import type { OoxmlDraftEntries } from '@mokrew/document/opc/ooxml/index';
import { wordStories, type StoryBlock } from '../../ast/wordStories.js';
import { wordPicturePart } from '../../wordPictures.js';
import { moveWordPictureAnchor, shiftWordPictureLayer } from './wordAnchorEditing.js';
import { patchWordImageProperties, replaceWordImage } from './wordDocumentEditor.part07.js';
import { deleteWordDrawingPlacement } from './wordDocumentEditor.part08.js';
import { findAncestor, isWord, requireWordDrawing } from './wordDocumentEditor.part09.js';

// Story paths are resolved from this revision. In particular, an rId in a
// note or header is unrelated to the same rId on the document part.
function hasPicture(blocks: readonly StoryBlock[] | undefined, id: string): boolean {
  return !!blocks?.some(block => block.runs?.some(({image}) => image?.type === 'image' && image.drawingId === id)
    || block.rows?.some(row => row.cells?.some(cell => hasPicture(cell.blocks, id)))
    || hasPicture(block.blocks, id));
}

export function writeStoryPicture(entries: OoxmlDraftEntries, ast:WordSessionSnapshot, parts:WordPartChanges, command: WordCommand<'word.setImageProperties' | 'word.replaceImage' | 'word.deleteDrawing' | 'word.moveImageAnchor' | 'word.shiftImageLayer'>) {
  const contents = new Map<string, StoryBlock[]>();
  const story = wordStories(ast.word, ast.container, contents).find(item => item.id === command.storyId);
  if (!story || story.kind === 'note-separator' || !story.partPath
    || (command.partPath !== undefined && command.partPath !== story.partPath)
    || !hasPicture(contents.get(story.id), command.drawingId)) {
    throw new Error('DOCX picture is not in the selected story');
  }
  const partPath = story.partPath;
  const document = parts.read(partPath);
  const root = document.children.find(node => node.kind === 'element');
  if (!root) throw new Error('DOCX picture owner is missing');
  const owner:WordAstContext = { entries, partPath, partChanges:parts, document, root, body:root,
    wordNamespace:root.name.namespaceUri, wordPrefix:root.name.prefix || 'w' };
  const placement = requireWordDrawing(owner, command.drawingId, 'blip');
  if (!wordPicturePart(placement)) throw new Error('Select a DrawingML picture');
  // Relationship retirement checks the entire owner part. Layer order and
  // anchor movement, by contrast, are local to a single note, box or story.
  const names: Partial<Record<typeof story.kind,string>> = {body:'body',comment:'comment',footnote:'footnote',endnote:'endnote','text-box':'txbxContent'};
  const local = names[story.kind];
  const body = local ? findAncestor(root, placement, node => isWord(node, local)) : root;
  if (!body) throw new Error('DOCX picture story has no matching container');
  const context = {...owner,body};
  switch (command.kind) {
    case 'word.replaceImage':
      replaceWordImage(entries, partPath, context, command);
      break;
    case 'word.setImageProperties':
      patchWordImageProperties(entries, partPath, context, command);
      break;
    case 'word.shiftImageLayer':
      shiftWordPictureLayer(context, command);
      break;
    case 'word.moveImageAnchor': {
      if (!story.blockIds.includes(command.paragraphId)) throw new Error('Move the picture within its original story');
      const item = contents.get(story.id)?.find(p => p.id === command.paragraphId);
      const paragraphId = story.kind === 'text-box' && item?.nativeId ? 'word:para:' + item.nativeId : command.paragraphId;
      moveWordPictureAnchor(context, {...command, paragraphId});
      break;
    }
    case 'word.deleteDrawing':
      if (!deleteWordDrawingPlacement(partPath, context, command.drawingId))
        throw new Error('DOCX picture placement is missing');
      break;
    default:
      throw new Error('Unsupported DOCX picture command');
  }
  parts.write(partPath, document);
}
