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
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {join} from 'node:path';
import {verifier, read, save, out, sample, sha} from './support/runtime.mjs';
import {open, store, fileFor, strict} from './support/standard-session.mjs';

const file=fileFor(47),input=sample(file);
const editor=open(file,input);
const text=Buffer.from('证据（实测）\n');
const initial={filename:'市区🗺.txt',description:'说明书第一版',text:'标注（原件）'};
const renamed={filename:'文档🔖.txt',description:'修订后的附件',text:'批注修改，第二版'};
const notes=ast=>read(ast,{scope:'annotations'}).items.map(x=>x.annotation).filter(x=>x.subtype==='FileAttachment');
function verify(ast,{filename,description,text}){
    const [note]=notes(ast);
    assert.equal(notes(ast).length,1);
    assert.equal(note.contents,text);
    assert.equal(note.fileAttachment.filename,filename);
    assert.equal(note.fileAttachment.description,description);
    return note.id;
}
try{
    assert.equal(notes(editor.ast()).length,0);
    assert.ok(editor.apply({operation:'addFileAttachmentAnnotation',pageNumber:1,x:57,y:120,width:24,height:24,
        ...initial,dataBase64:text.toString('base64'),contentType:'text/plain',iconName:'Paperclip'}).changed);
    const annotationId=verify(editor.ast(),initial);
    assert.ok(editor.undo());
    assert.equal(notes(editor.ast()).length,0);
    assert.ok(editor.redo());
    verify(editor.ast(),initial);
    const first=store('initial',editor.serialize());
    verify(strict(first),initial);
    assert.ok(editor.apply({operation:'updateFileAttachmentAnnotation',pageNumber:1,annotationId,...renamed}).changed);
    verify(editor.ast(),renamed);
    assert.ok(editor.undo());
    verify(editor.ast(),initial);
    assert.ok(editor.redo());
    verify(editor.ast(),renamed);
    const last=store('renamed',editor.serialize());
    verify(strict(last),renamed);
    for(const [stage,fields] of [['initial',initial],['renamed',renamed]]){
        const result=JSON.parse(execFileSync(verifier,['-c',`import pikepdf,json,sys
with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 a=next(a for a in d.pages[0].Annots if str(a.Subtype)=='/FileAttachment')
 assert str(a.FS.F)==str(a.FS.UF)
 print(json.dumps(dict(text=str(a.Contents),filename=str(a.FS.UF),description=str(a.FS.Desc),data=bytes(a.FS.EF.F.read_bytes()).hex())))`,join(out,stage+'.pdf')]));
        assert.deepEqual(result,{...fields,data:text.toString('hex')});
    }
    assert.deepEqual(sample(file),input);
    save('attachment-text',{file,source:sha(input),first:sha(first),renamed:sha(last),data:sha(text),initial,updated:renamed});
    console.log('PASS Unicode attachment annotation names, text, descriptions and payload');
}finally{editor.close()}
