// @ts-nocheck
import { isDeepStrictEqual } from 'node:util';
import { advanceWordTextVersion } from './wordNativeVersions.js';
import { nativeWordIdentifier } from '../../wordIdentifiers.js';
import { activeWordElements } from './wordDocumentEditor.part04.js';
import { wordArtEffects } from '@mokrew/docx-shared/word-art';
import { parseRunProperties } from '../../parser/word.part04.js';
import { isDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import { hasDrawingShapePreset } from '@mokrew/document/drawing/shape-geometry-core';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { drawingGeometry, wordDrawingFrame } from './wordDrawingFrame.js';
import { wordNodes } from '../../ast/wordNodes.js';
import { insertBodyBlock } from './wordDocumentEditor.part07.js';
import { docxParagraphLeading } from '@mokrew/docx-shared/reflow';
import { readWordShapeGeometry } from '../../parser/wordShapeGeometry.js';
import { wordShapeInsets, wordArtPreset, wordArtPresets, wordArtTextNode, wordShapeTextNode } from '../../parser/wordTextBox.js';
import { createParagraph, nextNumericId } from './wordDocumentEditor.part05.js';
import { randomWordId, requireWordDrawing, descendantElementsByLocalName, setElementText, textContentInEngine, findAncestor, findParent } from './wordDocumentEditor.part09.js';
import { wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { writeWordTextSelectionEdit } from './wordTextSelection.js';
import { formatWordRunRange, patchRunProperties } from './runFormatting.js';

const shapeNamespace = OOXML_NAMESPACE.wordprocessingShape;
const property = (name) => ooxmlName('', name, '');
const attribute = (node, name) => getOoxmlAttribute(node, undefined, name);
const shapeChild = (node, name) => node && childOoxmlElements(node, shapeNamespace, name)[0];

export function isWordTextBoxCommand(command) {
    return ['word.insertCanvas','word.insertShape','word.insertTextBox', 'word.insertWordArt', 'word.setTextBoxText', 'word.editTextBoxParagraph', 'word.linkTextBoxes', 'word.setTextBoxDirection'].includes(command.kind);
}

export function writeWordTextBoxCommand(context, command) {
    if (command.kind === 'word.insertCanvas' || command.kind === 'word.insertShape' || command.kind === 'word.insertTextBox' || command.kind === 'word.insertWordArt') return insertTextBox(context, command);
    const box = requireTextBox(context, command.drawingId);
    if (command.kind === 'word.setTextBoxDirection') {
        const body = shapeChild(box,'bodyPr');
        const story = shapeChild(box,'txbx');
        const id = story && attribute(story,'id');
        // A standalone text box may have an authored story id. Only a linked
        // continuation or an ambiguous start makes a local direction edit unsafe.
        const linked = id !== undefined && (findOoxmlElements(context.body, shapeNamespace, 'linkedTxbx')
            .some(node => Number(attribute(node,'id')) === Number(id))
            || findOoxmlElements(context.body, shapeNamespace, 'txbx')
                .some(node => node !== story && Number(attribute(node,'id')) === Number(id)));
        if (!body || !story || wordArtPreset(box) || !['horz','eaVert'].includes(command.direction)
            || shapeChild(box,'linkedTxbx') || linked) throw new Error('Select an unlinked Word text box');
        setOoxmlAttribute(body,property('vert'),command.direction);
        return;
    }
    if (command.kind === 'word.editTextBoxParagraph') {
        const story = childOoxmlElements(shapeChild(box, 'txbx') ?? { children: [] }, context.wordNamespace, 'txbxContent')[0];
        const paragraph = story && childOoxmlElements(story, context.wordNamespace, 'p')[command.paragraphIndex];
        if (!Number.isSafeInteger(command.paragraphIndex) || !paragraph || wordArtPreset(box)) {
            throw new Error('Select a paragraph in a native Word text box story');
        }
        if (command.endParagraphIndex !== undefined && command.endParagraphIndex!==command.paragraphIndex) {
            // Linked boxes share one logical story. Keep the suffix's original
            // runs and properties, even when it paints in another frame.
            const end=command.endParagraphIndex;
            const paragraphs=childOoxmlElements(story,context.wordNamespace,'p');
            if (!Number.isSafeInteger(end)||end<=command.paragraphIndex||!paragraphs[end]||command.format)
              throw new RangeError('Invalid text box selection');
            const range=paragraphs.slice(command.paragraphIndex,end+1);
            if (childOoxmlElements(story).length!==paragraphs.length||range.some(p=>childOoxmlElements(p).some(r=>
                r.name.namespaceUri!==context.wordNamespace||r.name.localName!=='pPr'&&
                (r.name.localName!=='r'||childOoxmlElements(r).some(c=>c.name.namespaceUri!==context.wordNamespace||
                  !['rPr','t','tab','br','cr'].includes(c.name.localName))))))
              throw new Error('所选文本框范围内有暂不支持合并的对象');
            const suffix=paragraphs[end];
            const length=wordVisibleTextLength(paragraph);
            if(command.endOffset!==0)writeWordTextSelectionEdit(context,{kind:'word.editTextSelection',
              startOffset:0,endOffset:command.endOffset,text:''},suffix);
            const excluded=new Set(range.slice(1));
            story.children=story.children.filter(node=>!excluded.has(node));
            paragraph.children.push(...childOoxmlElements(suffix,context.wordNamespace,'r'));
            if(command.startOffset!==length||command.text||command.runs||command.split)
              writeWordTextSelectionEdit(context,{...command,kind:command.split?'word.splitAtSelection':'word.editTextSelection',
                endOffset:length},paragraph);
            return;
        }
        if(command.guide!==undefined)writeWordTextSelectionEdit(context,{...command,kind:'word.setPhoneticGuide'},paragraph);
        else if (command.format) formatWordRunRange(context, paragraph, command, false);
        else writeWordTextSelectionEdit(context, { ...command,
            expectedLength:command.expectedLength??wordVisibleTextLength(paragraph),
            kind: command.split ? 'word.splitAtSelection' : 'word.editTextSelection' }, paragraph);
        return;
    }
    if (command.kind === 'word.setTextBoxText') {
        if (wordArtPreset(box)) {
            const target = wordArtTextNode(box);
            if (!target) throw new Error('This WordArt has rich or linked content that requires its source application');
            const text = validatedWordArtText(command.text);
            if (command.preset !== undefined) {
                if (!wordArtPresets.includes(command.preset)) throw new TypeError('Choose a supported WordArt preset');
                const warp = childOoxmlElements(shapeChild(box,'bodyPr')).find(node => node.name.localName === 'prstTxWarp'
                    && [OOXML_NAMESPACE.drawingml,OOXML_NAMESPACE.strictDrawingml].includes(node.name.namespaceUri));
                setOoxmlAttribute(warp,property('prst'),command.preset);
            }
            setElementText(target,text);
            if (command.color !== undefined) {
                const color = String(command.color).replace(/^#/u,'');
                if (!/^[0-9a-f]{6}$/iu.test(color)) throw new TypeError('Enter a hex WordArt color');
                const paragraph = findOoxmlElements(shapeChild(box,'txbx'),context.wordNamespace,'p')[0];
                const properties=findOoxmlElements(paragraph,context.wordNamespace,'rPr')[0];
                const current=properties ? parseRunProperties(properties) : {};
                const hollow=current.glyphFill==='none' && current.glyphOutline?.width>0;
                const format=hollow ? {color,glyphFill:'none',glyphOutline:{...current.glyphOutline,color}} : {color};
                formatWordRunRange(context,paragraph,{startOffset:0,endOffset:text.length,format},false);
            }
            return;
        }
        if (command.color !== undefined || command.preset !== undefined) throw new TypeError('Select a WordArt shape');
        const contents = plainStory(context, box);
        if (!contents) throw new Error('Edit rich text or linked continuations in the first text box using its source application');
        contents.children = storyParagraphs(context, command.text);
        return;
    }
    const target = requireTextBox(context, command.targetDrawingId);
    if (wordArtPreset(box) || wordArtPreset(target)) throw new Error('WordArt is not a linked text box');
    if (command.unlink !== undefined && typeof command.unlink !== 'boolean') throw new TypeError('Unknown text box link action');
    const source = shapeChild(box, 'txbx');
    if (box === target || !source || shapeChild(box,'linkedTxbx')) throw new Error('Link a text-box story to a different empty text box');
    const knownStories = findOoxmlElements(context.body, shapeNamespace, 'txbx');
    const continuations = findOoxmlElements(context.body, shapeNamespace, 'linkedTxbx');
    const known = new Set([...knownStories, ...continuations].map(node => String(Number(attribute(node,'id')))));
    const startId = attribute(source, 'id');
    const id = startId ?? nextNumericId(known, 1);
    if (!/^\d+$/u.test(id) || Number(id) > 65_535) throw new RangeError('Invalid text-box story identifier');
    const related = node => Number(attribute(node,'id')) === Number(id);
    if (knownStories.some(node => node !== source && related(node))) throw new Error('The text-box story identifier is ambiguous');
    const seq = node => Number(attribute(node,'seq'));
    const order = continuations.filter(related).sort((a,b) => seq(a)-seq(b));
    if (order.some((node,index) => seq(node) !== index+1 || !/^\d+$/u.test(attribute(node,'seq'))))
        throw new Error('文本框链的顺序重复或中断，未修改原始内容');
    if (command.unlink) {
        // Text lives only at the head. Removing one frame reflows the same
        // story through the remaining frames in their original order.
        const current = shapeChild(target,'linkedTxbx');
        const rank = order.indexOf(current);
        if (startId === undefined || rank < 0 || shapeChild(target,'txbx') ||
            childOoxmlElements(target,shapeNamespace,'linkedTxbx').length !== 1 ||
            childOoxmlElements(current).length || current.attributes.some(a => !['id','seq'].includes(a.name.localName)
                && a.name.prefix !== 'xmlns')) throw new Error('Select a continuation in this text box chain');
        const {node,declarations} = wordNodes({w:context.wordNamespace});
        const empty = node('w:txbxContent', declarations, [createParagraph(context, [{text:''}])]);
        target.children[target.children.indexOf(current)] = ooxmlElement(ooxmlName(current.name.prefix,'txbx',shapeNamespace),
            current.attributes.filter(a => a.name.prefix === 'xmlns'), [empty]);
        for (const next of order.slice(rank+1)) setOoxmlAttribute(next,property('seq'),String(seq(next)-1));
        return;
    }
    const contents = plainStory(context, target);
    if (!contents || shapeChild(target,'linkedTxbx') || textContentInEngine(contents) ||
        ['tab','br','cr'].some(name => findOoxmlElements(contents, context.wordNamespace,name).length)) {
        throw new Error('Link a text-box story to a different empty text box');
    }
    const original = shapeChild(target, 'txbx');
    const replacedStory = attribute(original, 'id');
    if (replacedStory !== undefined && continuations.some(node => Number(attribute(node,'id')) === Number(replacedStory))) {
        throw new Error('The destination text box already starts a linked story');
    }
    const sequence=order.length+1;
    if (sequence > 65_535) throw new RangeError('This linked text story cannot take another text box');
    setOoxmlAttribute(source, property('id'), id);
    target.children[target.children.indexOf(original)] = ooxmlElement(ooxmlName(original.name.prefix, 'linkedTxbx', shapeNamespace), [
        ...original.attributes.filter(a => a.name.prefix === 'xmlns'),
        { name: property('id'), value: id }, { name: property('seq'), value: String(sequence) },
    ]);
}

function requireTextBox(context, id) {
    const placement = requireWordDrawing(context, id, 'wsp');
    const shapes = findOoxmlElements(placement, shapeNamespace, 'wsp');
    if (shapes.length !== 1 || wordShapeTextNode(shapes[0])
        || !shapeChild(shapes[0], 'txbx') && !shapeChild(shapes[0], 'linkedTxbx')) {
        throw new Error('Select a single native Word text box');
    }
    return shapes[0];
}

function plainStory(context, box) {
    const current = shapeChild(box, 'txbx');
    if (!current) return;
    const story = childOoxmlElements(current, context.wordNamespace, 'txbxContent')[0];
    if (!story) return;
    const only = (node, allowed) => childOoxmlElements(node).every(child =>
        child.name.namespaceUri === context.wordNamespace && allowed.includes(child.name.localName));
    if (!only(story, ['p']) || childOoxmlElements(story).some(paragraph =>
        !only(paragraph, ['r']) || childOoxmlElements(paragraph).some(run => !only(run, ['t', 'tab', 'br', 'cr'])))) return;
    return story;
}

function storyParagraphs(context, value) {
    if (typeof value !== 'string' || value.length > 32_767 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(value)) {
        throw new TypeError('Text box content must be valid text with at most 32,767 characters');
    }
    return value.replace(/\r\n?/gu, '\n').split('\n').map(line => createParagraph(context, [{ text: line }]));
}

function validatedWordArtText(value) {
    if (typeof value !== 'string' || !value.trim() || value.length > 160 || !value.isWellFormed() || /[\x00-\x1f\uFFFE\uFFFF]/u.test(value)) {
        throw new TypeError('Enter one line of WordArt text with up to 160 characters');
    }
    return value;
}

// Fit whole line boxes inside the authored text rectangle, without using
// device fonts or guessing how many characters fit. Only the first label
// gets an explicit pitch. Subsequent edits retain the source paragraph.
function newCaptionPitch(surface, body, placement, size) {
    const natural = Math.round(docxParagraphLeading({},size)*20);
    const extent = childOoxmlElements(placement,placement.name.namespaceUri,'extent')[0];
    const geometry = extent && readWordShapeGeometry(surface,Number(attribute(extent,'cx')),Number(attribute(extent,'cy')));
    const bounds = geometry?.textBounds;
    if (!bounds || attribute(body,'wrap')==='none') return natural/20;
    const { top, bottom } = wordShapeInsets(body);
    const available = Math.floor((bounds.bottom-bounds.top-Math.round((top+bottom)*12700))/635);
    const minimum = size*20;
    const lines = Math.max(1,Math.min(Math.ceil(available/natural),Math.floor(available/minimum)));
    return Math.max(minimum,Math.min(natural,Math.floor(available/lines)))/20;
}

// A VML fallback is independently authored unless the selected shape and
// its peer carry exactly the same single paragraph, identity and styling.
// Never rebuild the VML subtree or guess which one of several choices to edit.
function pairedShapeLabel(context, placement, shape) {
    const {markupCompatibility:mc,wordprocessingml:w,wordprocessingDrawing:wp,vml:v,
        officeVml:o,wordVml:w10,word2010:w14,drawingml:a,xmlns,xml} = OOXML_NAMESPACE;
    const matches = (node,uri,name) => node?.name.namespaceUri===uri && node.name.localName===name;
    const alternate = findAncestor(context.root,placement,n=>matches(n,mc,'AlternateContent'));
    if (!alternate || context.wordNamespace!==w || placement.name.namespaceUri!==wp) return;
    const [choice,fallback,extra] = childOoxmlElements(alternate);
    if (extra || !matches(choice,mc,'Choice') || !matches(fallback,mc,'Fallback')) return;
    const only = (node,uri,name) => {
        const elements = node && childOoxmlElements(node);
        if (elements?.length===1 && matches(elements[0],uri,name)) return elements[0];
    };
    const drawing = only(choice,w,'drawing'), pict = only(fallback,w,'pict');
    if (!pict || !drawing || only(drawing,wp,placement.name.localName)!==placement) return;
    const [graphic,second] = childOoxmlElements(placement,a,'graphic');
    const data = only(graphic,a,'graphicData');
    if (second || only(data,shapeNamespace,'wsp')!==shape || attribute(data,'uri')!==shapeNamespace
        || childOoxmlElements(shape,shapeNamespace,'txbx').length!==1) return;
    const bare = item=>item.attributes.every(attr=>attr.name.namespaceUri===xmlns);
    if (![alternate,fallback,pict,shapeChild(shape,'txbx')].every(bare) || choice.attributes.some(attr=>
        attr.name.namespaceUri!==xmlns && !matches(attr,'','Requires'))) return;
    let selected = false;
    const active = activeWordElements(context,(decision,node)=>{
        if (node!==alternate) return;
        const required = decision.choices[0]?.requires;
        selected = decision.selected===0 && required?.length===1 && required[0].namespace===shapeNamespace;
    });
    if (!selected || !active.has(drawing)) return;

    const [props,another] = childOoxmlElements(placement,wp,'docPr');
    const name = getOoxmlAttribute(props,'','name');
    const [legacy,duplicate] = childOoxmlElements(pict,v,'shape');
    if (!name?.trim() || another || duplicate || !legacy || getOoxmlAttribute(legacy,'','id')!==name
        || childOoxmlElements(pict).some(n=>n!==legacy && !matches(n,v,'shapetype'))) return;
    const unique = (uri,tag,key) => findOoxmlElements(context.root,uri,tag)
        .filter(n=>getOoxmlAttribute(n,'',key)===name).length===1;
    if (!unique(wp,'docPr','name') || !unique(v,'shape','id')) return;
    const [definition,otherType] = childOoxmlElements(pict,v,'shapetype');
    if (otherType || definition && (!getOoxmlAttribute(definition,'','id') ||
        getOoxmlAttribute(legacy,'','type')!=='#'+getOoxmlAttribute(definition,'','id') ||
        childOoxmlElements(definition).some(n=>childOoxmlElements(n).length ||
            !matches(n,v,'stroke') && !matches(n,v,'path')))) return;
    const [box,linked] = childOoxmlElements(legacy,v,'textbox');
    if (!box || linked || !bare(box) || /mso-next-textbox/iu.test(attribute(legacy,'style')??'')
        || legacy.attributes.some(({name:n})=>n.namespaceUri!==xmlns && !(
            n.namespaceUri===o && ['spid','spt','gfxdata'].includes(n.localName) ||
            !n.namespaceUri && ['id','type','style','coordsize','fillcolor','filled','stroked',
                'strokecolor','strokeweight'].includes(n.localName)))) return;
    for (const child of childOoxmlElements(legacy)) {
        if (child===box) continue;
        if (childOoxmlElements(child).length) return;
        if (matches(child,o,'lock')) {
            if (child.attributes.some(a=>a.name.namespaceUri!==xmlns && !matches(a,v,'ext') &&
                !['0','false','f','off'].includes(a.value))) return;
        } else if (matches(child,v,'imagedata')) {
            if (child.attributes.some(a=>a.name.namespaceUri!==xmlns && !(matches(a,o,'title') && a.value===''))) return;
        } else if (!matches(child,v,'fill') && !matches(child,v,'stroke') &&
            !matches(child,w10,'wrap') && !matches(child,w10,'anchorlock')) return;
    }

    const content = only(shapeChild(shape,'txbx'),w,'txbxContent'), peer = only(box,w,'txbxContent');
    if (!content || !peer || !isDeepStrictEqual(content,peer)) return;
    const paragraph = only(peer,w,'p');
    const version = getOoxmlAttribute(paragraph,w14,'textId');
    if (version!==undefined && !nativeWordIdentifier(version)) return;
    const id = getOoxmlAttribute(paragraph,w14,'paraId');
    if (!nativeWordIdentifier(id) || findOoxmlElements(context.root,w,'p')
        .filter(p=>getOoxmlAttribute(p,w14,'paraId')?.toUpperCase()===id.toUpperCase()).length!==2) return;
    const plain = node => node.name.namespaceUri===w && !/Change$/u.test(node.name.localName) &&
        node.attributes.every(a=>[w,w14,xml,xmlns].includes(a.name.namespaceUri)) &&
        childOoxmlElements(node).every(plain);
    const [target,other] = findOoxmlElements(peer,w,'t');
    if (target && !other && plain(peer) && target.children.length===1 && target.children[0].kind==='text') {
        return {target,owner:only(content,w,'p'),paragraph};
    }
}

export function setWordShapeText(context, shape, value, placement) {
    const properties = shapeChild(shape,'cNvSpPr'), body = shapeChild(shape,'bodyPr');
    const surface=shapeChild(shape,'spPr');
    const preset=surface && attribute(childOoxmlElements(surface,undefined,'prstGeom')[0],'prst');
    if (!properties || !body || isDrawingLinePreset(preset) || shapeChild(shape,'linkedTxbx') || ['1','true'].includes(attribute(properties,'txBox'))
        || childOoxmlElements(body,undefined,'prstTxWarp').length)
        throw new TypeError('选择单个可编辑文字的原生图形');
    if (typeof value !== 'string' || !value.trim() || !value.isWellFormed() || /[\x00-\x1f\uFFFE\uFFFF]/u.test(value))
        throw new TypeError('请输入单行图形文字');
    if (shapeChild(shape,'txbx')) {
        const existing = wordShapeTextNode(shape);
        if (!existing) throw new Error('请使用文本框编辑器修改此图形中的内容');
        const mirror = pairedShapeLabel(context, placement, shape);
        // Both branches encode the same paragraph. Letting the final reconciliation
        // stamp each copy separately would split their identity on the next edit.
        if (mirror && mirror.target.children[0].value!==value) advanceWordTextVersion(mirror.owner,mirror.paragraph);
        for (const target of mirror ? [existing, mirror.target] : [existing]) {
            setElementText(target,value);
            if (/^\s|\s$/u.test(value)) setOoxmlAttribute(target,ooxmlName('xml','space',OOXML_NAMESPACE.xml),'preserve');
        }
        return;
    }
    const {node,declarations} = wordNodes({w:context.wordNamespace,wsh:shapeNamespace});
    const fontSize = 12;
    const paragraph = createParagraph(context,[{text:value,fontSize,color:'FFFFFF'}],
        {alignment:'center',spaceBefore:0,spaceAfter:0,lineRule:'exact',
            lineSpacing:newCaptionPitch(surface,body,placement,fontSize)});
    const story = node('wsh:txbx',declarations,[node('w:txbxContent',{},[paragraph])]);
    shape.children.splice(shape.children.indexOf(body),0,story);
    setOoxmlAttribute(properties,property('txBox'),'0');
    setOoxmlAttribute(body,property('anchor'),'ctr');
    setOoxmlAttribute(body,property('vert'),'horz');
}

// The canvas uses local, unscaled EMUs. Resolve a single, active direct
// canvas, never a nested graphic in an unrelated anchor or fallback branch.
function insertCanvasMember(context, command, a, wp, shape, cx, cy) {
    const anchor = requireWordDrawing(context, command.canvasId, 'wpc');
    const drawing = findParent(context.root, anchor);
    const graphic = childOoxmlElements(anchor, a, 'graphic')[0];
    const data = graphic && childOoxmlElements(graphic, a, 'graphicData')[0];
    const canvas = data && childOoxmlElements(data, OOXML_NAMESPACE.wordprocessingCanvas, 'wpc')[0];
    const extent = childOoxmlElements(anchor, wp, 'extent')[0];
    if (!canvas || !extent || childOoxmlElements(data).length !== 1 ||
        attribute(data, 'uri') !== OOXML_NAMESPACE.wordprocessingCanvas || anchor.name.namespaceUri !== wp ||
        !['anchor', 'inline'].includes(anchor.name.localName) || ['1','true','on'].includes(attribute(anchor,'locked')) ||
        drawing?.name.localName !== 'drawing' || !activeWordElements(context).has(drawing)) throw new Error('请选择可编辑的绘图画布');
    const {horizontalOffset, verticalOffset} = command;
    const x = Math.round(horizontalOffset * 12700), y = Math.round(verticalOffset * 12700);
    if (![horizontalOffset,verticalOffset].every(n => Number.isFinite(n) && n >= 0) ||
        !(x + cx <= Number(attribute(extent,'cx')) && y + cy <= Number(attribute(extent,'cy'))))
        throw new RangeError('请在画布范围内绘制图形');
    const off = findOoxmlElements(shape,a,'off')[0];
    setOoxmlAttribute(off,property('x'),String(x));
    setOoxmlAttribute(off,property('y'),String(y));
    const end = childOoxmlElements(canvas, OOXML_NAMESPACE.wordprocessingCanvas, 'extLst')[0];
    canvas.children.splice(end ? canvas.children.indexOf(end) : canvas.children.length, 0, shape);
}

function insertTextBox(context, command) {
    const strict = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml;
    const wp = strict ? OOXML_NAMESPACE.strictWordprocessingDrawing : OOXML_NAMESPACE.wordprocessingDrawing;
    const a = strict ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
    const canvas = command.kind === 'word.insertCanvas';
    const shape = command.kind === 'word.insertShape';
    const member = command.canvasId !== undefined;
    if (member && !shape) throw new TypeError('画布仅支持插入图形');
    const box = command.kind === 'word.insertTextBox';
    const geometry = shape ? command.geometry : box && command.geometry !== undefined ? command.geometry : 'rect';
    if (box && !['rect','roundRect','ellipse','wedgeRoundRectCallout','hexagon','snip2DiagRect'].includes(geometry))
        throw new TypeError('Unsupported text box geometry');
    if (typeof geometry !== 'string' || !hasDrawingShapePreset(geometry))
        throw new TypeError('Unsupported drawing geometry');
    const art = command.kind === 'word.insertWordArt';
    if (art && !wordArtPresets.includes(command.preset)) throw new TypeError('Choose a supported WordArt preset');
    const color = art ? String(command.color ?? '125A7C').replace(/^#/u, '') : '';
    if (art && !/^[0-9a-f]{6}$/iu.test(color)) throw new TypeError('Enter a hex WordArt color');
    const taken = new Set(descendantElementsByLocalName(context.root, 'docPr').map(node => attribute(node, 'id')));
    if (member) for (const item of descendantElementsByLocalName(context.root,'cNvPr')) taken.add(attribute(item,'id'));
    const id = nextNumericId(taken, 1);
    const title = command.name ?? (canvas ? 'Canvas ' : art ? 'WordArt ' : shape ? 'Shape ' : 'Text Box ') + id;
    if (typeof title !== 'string' || title.length > 255 || /[\u0000-\u001f]/u.test(title)) throw new Error('Enter a valid text-box name');
    const width = Number(command.width ?? (canvas ? 300 : art ? 280 : 252)), height = Number(command.height ?? (canvas ? 180 : 90));
    const line = shape && isDrawingLinePreset(geometry);
    const minimum = line ? .1 : 24;
    if (!(width >= minimum && width <= 1200 && height >= minimum && height <= 1200))
        throw new RangeError('Drawing dimensions must be between ' + minimum + ' and 1,200 points');
    if (command.tailEnd!==undefined && (!line || !['arrow','triangle','oval','stealth','diamond'].includes(command.tailEnd)))
        throw new TypeError('请选择线条和有效的终点箭头');
    if ([command.flipH,command.flipV].some(value=>value!==undefined && (!line || typeof value!=='boolean')))
        throw new TypeError('请选择线条及有效的翻转方向');
    const cx = Math.round(width * 12_700), cy = Math.round(height * 12_700);
    const effects=art && command.effect!==undefined ? wordArtEffects(command.effect,'#'+color) : undefined;
    const { node, declarations } = wordNodes({w:context.wordNamespace, wp, a, mc:OOXML_NAMESPACE.markupCompatibility,
        ...(canvas ? {wpc:OOXML_NAMESPACE.wordprocessingCanvas} : {wsh:shapeNamespace})});
    const place = (content, uri, prefix) => {
        const frame = wordDrawingFrame(node, command, cx, cy, [
            node('wp:docPr',{id,name:title}),node('a:graphic',{},[node('a:graphicData',{uri},[content])]),
        ]);
        const paragraph = node('w:p',{...declarations,'mc:Ignorable':prefix},[node('w:r',{},[node('w:drawing',{},[frame])])]);
        setOoxmlAttribute(paragraph,ooxmlName('w14','paraId',OOXML_NAMESPACE.word2010),randomWordId());
        return paragraph;
    };
    if (canvas) {
        insertBodyBlock(context, command.afterParagraphId, place(node('wpc:wpc'),OOXML_NAMESPACE.wordprocessingCanvas,'wpc'));
        return;
    }
    const fill = (color, shade = false) => node('a:solidFill', {}, [
        node(shape ? 'a:schemeClr' : 'a:srgbClr', { val:color }, shade ? [node('a:shade', { val:65000 })] : []),
    ]);
    const boxColor = (input, fallback) => {
        if (!box || input === undefined) return fallback;
        if (typeof input !== 'string' || !/^#?[0-9a-f]{6}$/iu.test(input))
            throw new TypeError('Choose a six-digit RGB text box color');
        return input.replace(/^#/u, '').toUpperCase();
    };
    const surface = art ? [node('a:noFill'),node('a:ln',{},[node('a:noFill')])]
        : [line ? node('a:noFill') : fill(shape ? 'accent1' : boxColor(command.fill, 'FFFFFF')),
            node('a:ln',{w:12700},[fill(shape ? 'accent1' : boxColor(command.border, '646C73'), shape),
                ...(command.tailEnd ? [node('a:tailEnd',{type:command.tailEnd})] : [])])];
    const body = art ? {wrap:'none',anchor:'ctr',lIns:0,tIns:0,rIns:0,bIns:0,fromWordArt:1} : {wrap:'square',anchor:'t'};
    if (command.insets !== undefined) {
        const values = command.insets;
        const sides = {left:'lIns', top:'tIns', right:'rIns', bottom:'bIns'};
        if (shape || art || !values || typeof values !== 'object' || Array.isArray(values)
            || Object.keys(values).some(k => !Object.hasOwn(sides,k))) throw new TypeError('Choose text box insets in points');
        for (const [side,key] of Object.entries(sides)) {
            const distance = values[side];
            if (distance === undefined) continue;
            if (!Number.isFinite(distance) || distance < 0) throw new RangeError('Invalid text box inset');
            body[key] = Math.round(distance*12700);
        }
        if ((body.lIns ?? 91440) + (body.rIns ?? 91440) >= cx || (body.tIns ?? 45720) + (body.bIns ?? 45720) >= cy)
            throw new RangeError('Text box insets leave no room for the story');
    }
    const drawing = drawingGeometry(node,cx,cy,geometry);
    for (const flag of ['flipH','flipV']) if (command[flag]) setOoxmlAttribute(drawing[0],property(flag),'1');
    const wsp = node('wsh:wsp',member ? {'xmlns:wsh':shapeNamespace,'xmlns:a':a} : {},[
        ...(member ? [node('wsh:cNvPr',{id,name:title})] : []),
        node('wsh:cNvSpPr',shape ? {} : {txBox:1}),
        node('wsh:spPr',{},[...drawing, ...surface]),
        ...(shape ? [] : [node('wsh:txbx',{},[node('w:txbxContent')])]),
        node('wsh:bodyPr',{vert:!art && command.direction === 'eaVert' ? 'eaVert' : 'horz', ...body},
            [...(art ? [node('a:prstTxWarp',{prst:command.preset},[node('a:avLst')])] : []), node('a:noAutofit')]),
    ]);
    if (member) return insertCanvasMember(context,command,a,wp,wsp,cx,cy);
    const paragraph = place(wsp,shapeNamespace,'wsh');
    if (!shape) findOoxmlElements(paragraph, context.wordNamespace, 'txbxContent')[0].children = art
        ? [createParagraph(context, [{ text: validatedWordArtText(command.text), bold: true, fontSize: 28, fontFamily: 'Arial', color }], { alignment: 'center' })]
        : storyParagraphs(context, command.text ?? '');
    if (effects) {
        const runProperties = findOoxmlElements(paragraph,context.wordNamespace,'rPr')[0];
        patchRunProperties(context,runProperties,effects);
    }
    insertBodyBlock(context, command.afterParagraphId, paragraph);
}
