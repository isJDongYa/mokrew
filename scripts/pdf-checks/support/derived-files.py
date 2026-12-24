# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Cold-open independent page-selection and cleanup results from the desktop."""
import hashlib
import json
import sys
from pathlib import Path

import pikepdf as pdf

fixtures, branch, output, selection, cleanup, printed = map(Path,sys.argv[1:7])
build=sys.argv[7]
report=dict(build=build,extractions=[],cleanup=[])


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def page_stream(page):
    content=page.Contents
    parts=list(content) if isinstance(content,pdf.Array) else [content]
    return b"\n".join(stream.read_bytes() for stream in parts)


def document(file):
    obj=pdf.open(file,attempt_recovery=False)
    assert not obj.check_pdf_syntax()
    return obj


def read(path):
    data=json.loads(path.read_text())
    assert data["build"]==build
    return data


cases=read(branch/"branches.json")
tree=read(selection/"extraction.json")
with document(fixtures/tree["file"]) as initial:
    source=[page_stream(page) for page in initial.pages]
    assert not initial.Root.get("/Outlines")
    assert not initial.Root.get("/AcroForm")
before, after=tree["steps"][5:7]
for key in ("id","documentId","revision","cursor","historyNode","astRevision","pages","disk","fields","annotations","outline"):
    assert before[key]==after[key],key
assert after["sameRoot"] and before["disk"]==digest(fixtures/tree["file"])
assert cases["prepared"]==digest(selection/"prepared.pdf")
assert after["output"]==digest(selection/"selection.pdf")
for file,pages in [(selection/"prepared.pdf",[1,2,3]),(selection/"selection.pdf",[1,3])]+[
        (branch/entry["name"],entry["pages"]) for entry in cases["copies"]]:
    with document(file) as doc:
        assert [p.label for p in doc.pages]==["SHEET-"+str(i+6) for i in pages]
        assert [page_stream(p) for p in doc.pages]==[source[i-1] for i in pages]
        target=doc.pages[pages.index(3)].objgen
        assert str(doc.Root.Outlines.First.Title)=="Last sheet"
        assert doc.Root.Outlines.First.Dest[0].objgen==target
        name,destination=doc.Root.Names.Dests.Names
        assert str(name)=="detail" and destination[0].objgen==target
        assert str(destination[1])=="/XYZ" and list(destination)[2:]==[45,270,1]
        widgets={}
        for original,page in zip(pages,doc.pages):
            annotations=list(page.Annots)
            assert [str(v.Subtype) for v in annotations]=={
                1:["/Link"],2:["/Square","/Widget"],3:["/Widget"]}[original]
            for obj in annotations:
                assert obj.P.objgen==page.objgen
                if str(obj.Subtype)=="/Link":
                    assert obj.Dest[0].objgen==target
                elif str(obj.Subtype)=="/Widget":
                    widgets[str(obj.T)]=obj.objgen
        assert widgets=={str(f.T):f.objgen for f in doc.Root.AcroForm.Fields}
        assert sorted(widgets)==(["Kept","Removed"] if 2 in pages else ["Kept"])
        if 2 not in pages:
            assert all(str(o.get("/T",""))!="Removed" for o in doc.objects if isinstance(o,pdf.Dictionary))
        report["extractions"].append(dict(file=file.name,pages=pages,target=target,widgets=widgets,sha=digest(file)))

copy=read(cleanup/"cleanup.json")
initial=fixtures/copy["file"]
assert digest(initial)==copy["source"]
with document(initial) as original:
    keys=set(original.docinfo.keys())
    assert "/Title" in keys
    expected=page_stream(original.pages[0])
    assert b"ALPHA 417" in expected
for file,number in [(branch/"before-resume.pdf",418),(cleanup/"clean.pdf",418),(cleanup/"latest.pdf",419)]:
    with document(file) as doc:
        entries=set(doc.docinfo.keys())
        assert entries==(keys-{"/Title"} if number==418 else keys)
        assert len(doc.pages)==1
        assert page_stream(doc.pages[0])==expected.replace(b"ALPHA 417",b"ALPHA "+str(number).encode())
        assert ("/Prev" in doc.trailer)==(number==419)
        report["cleanup"].append(dict(file=file.name,number=number,metadata=sorted(entries),sha=digest(file)))
assert report["cleanup"][0]["sha"]==cases["concurrent"]["digest"]
assert report["cleanup"][1]["sha"]==copy["steps"][3]["receipt"]["digest"]
assert report["cleanup"][2]["sha"]==copy["steps"][-2]["disk"]
print("Checked six page trees, named and direct destinations, forms and three independent revision outputs.")


def verify_print(folder):
    import subprocess
    from PIL import Image,ImageChops
    events=read(folder/"print-save.json")["steps"]
    before,baseline,changed,saved,printed,undo,redo,cold=events
    assert baseline["projection"]["origin"]["ast"]["revision"]==before["astRevision"]
    assert printed["projection"]["origin"]["ast"]["revision"]==changed["astRevision"]==saved["save"]["revision"]
    assert printed["projection"]["origin"]["documentRevision"]==changed["revision"]
    assert baseline["projection"]["layers"]==printed["projection"]["layers"]=="Print"
    assert changed["dirty"] and not saved["dirty"] and not redo["dirty"]
    assert changed["historyNode"]==saved["historyNode"]==redo["historyNode"]
    assert before["historyNode"]==undo["historyNode"]
    assert undo["text"]=="ALPHA 417" and redo["text"]==cold["current"]=="ALPHA 418"
    assert saved["save"]["saveId"] and cold["sha"]==saved["save"]["digest"]
    assert len({baseline["digest"],printed["digest"],saved["save"]["digest"]})==3
    outputs={}
    for key,expected in [("independent",printed["digest"]),("baseline",baseline["digest"]),("ordinary",cold["sha"])]:
        file=folder/(key+".pdf")
        assert digest(file)==expected
        with document(file) as parsed:
            assert len(parsed.pages)==1 and list(parsed.pages[0].MediaBox)==[0,0,600,720]
            assert ("/Prev" in parsed.trailer)==(key=="ordinary")
            if key=="ordinary":
                assert b"ALPHA 418" in page_stream(parsed.pages[0])
        subprocess.run(["pdftoppm","-r","144","-png","-singlefile",str(file),str(output/key)],check=True)
        image=Image.open(output/(key+".png")).convert("RGB")
        assert image.size==(1200,1440)
        outputs[key]=image
    region=ImageChops.difference(outputs["independent"],outputs["baseline"]).getbbox()
    assert region and 405<=region[0]<region[2]<=490 and 205<=region[1]<region[3]<=282
    return dict(bbox=region,receipt=saved["save"],printOrigin=printed["projection"],printed=printed["digest"])


report["print"]=verify_print(printed)
(output/"independent.json").write_text(json.dumps(report,indent=2)+"\n")
print("Verified ordinary, baseline and concurrent print outputs",report["print"]["bbox"])
