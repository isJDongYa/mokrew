"""Compare the recipient's PDF, page images and thumbnails with cold file renders."""
from pathlib import Path
import hashlib
import json
import runpy
import subprocess
import sys
import tempfile

from PIL import Image,ImageChops,ImageStat
import pikepdf as pdf

fixtures,root=map(Path,sys.argv[1:3])
folder=root/"release-access"
desktop=root/"follow-up/releasedCopy"
access=json.loads((folder/"access.json").read_text())
assert access["build"]==Path("dist/tree/tree-lock.sha256").read_text().strip()
original=fixtures/"pdf-26-native-removal-and-revisions.pdf"
delivery=folder/"released.pdf"
cold=runpy.run_path(str(Path(__file__).with_name("check-pdf-07-redactions.py")))
checked=cold["audit_file"](original,delivery,access["removed"],["LEFT SURVIVES","RIGHT SURVIVES","PUBLIC A","PUBLIC B"],[1,1,1])
assert checked["sha"]==access["delivered"]
with pdf.open(delivery,attempt_recovery=False) as doc:
    assert not doc.attachments and "/Metadata" not in doc.Root and "/Info" not in doc.trailer
    assert all("/Thumb" not in page for page in doc.pages)
    assert not any(str(v.get("/Type"))=="/EmbeddedFile" for v in doc.objects if isinstance(v,pdf.Stream))
# Dropping a file attachment removes its visible icon on sheet 3. The
# original body, rendered without annotations, must stay pixel-identical there.
with cold["screen"].open(original) as old, cold["screen"].open(delivery) as new:
    assert old[2].get_pixmap(annots=False).samples==new[2].get_pixmap(annots=False).samples
    assert [a.type[1] for a in old[2].annots()]==["FileAttachment"] and not list(new[2].annots())
    checked["thirdPageBodyUnchanged"]=True
print("Verified delivered objects",checked["objects"])
(folder/"physical.json").write_text(json.dumps(checked,indent=2)+"\n")

def surface(path):
    source=Image.open(path).convert("RGBA")
    opaque=Image.new("RGBA",source.size,"white")
    opaque.alpha_composite(source)
    return opaque.convert("RGB")


def difference(first,second):
    scaled=second.resize(first.size,Image.Resampling.LANCZOS)
    return sum(ImageStat.Stat(ImageChops.difference(first,scaled)).mean)/3


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


thumbs=json.loads((desktop/"thumbnails.json").read_text())
assert thumbs["build"]==access["build"]
measurements=[]
with tempfile.TemporaryDirectory() as temp:
    for n in [1,2,3]:
        src=desktop/("original-"+str(n)+".png")
        target=desktop/("delivered-"+str(n)+".png")
        rendered=folder/("agent-"+str(n)+".png")
        assert digest(src)==thumbs["originalPages"]["thumbnails"][n-1]["digest"]
        assert digest(target)==thumbs["deliveredPages"]["thumbnails"][n-1]["digest"]
        assert digest(rendered)==access["renders"][n-1]["digest"]
        before,after,agent=map(surface,[src,target,rendered])
        reference=Path(temp)/str(n)
        subprocess.run(["pdftoppm","-r","144","-singlefile","-f",str(n),"-l",str(n),"-png",str(delivery),str(reference)],check=True)
        paper=surface(reference.with_suffix(".png"))
        measurements.append(dict(page=n,agentVsFile=difference(agent,paper),thumbnailVsFile=difference(after,paper),
                                 thumbnailVsAgent=difference(after,agent),sourceVsFile=difference(before,paper),
                                 changed=bool(ImageChops.difference(before,after).getbbox())))
        entry=measurements[-1]
        print(entry)
        assert entry["agentVsFile"]<10 and entry["thumbnailVsFile"]<10 and entry["thumbnailVsAgent"]<10
        assert entry["changed"]==(n!=3)
        if n!=3:
            assert entry["thumbnailVsFile"]<entry["sourceVsFile"]
(folder/"thumbnails.json").write_text(json.dumps(measurements,indent=2)+"\n")
