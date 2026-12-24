# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Structural witnesses for saved PDF/A test files, separate from rule-report validation."""
from pathlib import Path
import hashlib,json,subprocess,sys
import pikepdf
folder=Path(sys.argv[1])
proof={}
def sha(data):
    return hashlib.sha256(data).hexdigest()
for src in sorted(folder.glob('S06-*.pdf')):
    result={'sha256':sha(src.read_bytes())}
    with pikepdf.open(src,attempt_recovery=False,inherit_page_attributes=False) as d:
        result['warnings']=d.check_pdf_syntax()
        if src.name.startswith('S06-011'):
            physical=d.get_object(16,0)
            child,=physical.K
            assert child.objgen==(22,0)
            result['structParent']=dict(physical=physical.objgen,child=child.objgen,pointer=child.P.objgen)
            assert child.P.objgen==((10,0) if 'broken' in src.name else (16,0))
        if src.name.startswith(('S06-009','S06-010')):
            spec,=d.Root.AF
            assert d.Root.Names.EmbeddedFiles.Names[1].objgen==spec.objgen==(61,0)
            payload=spec.EF.F.read_bytes()
            assert spec.EF.F.Subtype==pikepdf.Name('/application/xml')
            assert str(spec.F)==str(spec.UF)=='invoice.xml'
            assert spec.EF.F.Params.Size==len(payload)
            assert b'D2026-114' in payload and b'158.52' in payload
            result['invoice']=dict(sha256=sha(payload),ref=spec.objgen)
        if src.name.startswith('S06-013'):
            spec,=d.Root.AF
            payload=spec.EF.F.read_bytes()
            assert spec.EF.F.Subtype==pikepdf.Name('/application/octet-stream')
            assert len(payload)==2589
            result['nonPDF']=sha(payload)
        if src.name.startswith('S06-014'):
            annot=d.get_object(11,0)
            assert annot.Subtype==pikepdf.Name('/3D')
            model=annot['/3DD']
            result['model']={'size':len(model.read_bytes()),'subtype':str(model.Subtype),'appearance':bool(annot.get('/AP'))}
            assert bool(annot.get('/AP'))==('pass' in src.name)
    if src.name.startswith(('S06-003','S06-004','S06-005','S06-011')):
        image=subprocess.check_output(['pdftoppm','-r','72','-f','1','-l','1','-singlefile','-png',str(src)])
        assert len(image)>500
        result['render']=sha(image)
        src.with_suffix('.png').write_bytes(image)
    proof[src.name]=result
assert len({x['render'] for k,x in proof.items() if k.startswith('S06-003')})==1
assert len({x['render'] for k,x in proof.items() if k.startswith('S06-004')})==2
assert len({x['invoice']['sha256'] for k,x in proof.items() if 'invoice' in x})==1
(folder/'object-witness.json').write_text(json.dumps(proof,indent=2)+'\n')
print(len(proof),'object witnesses',sum(bool(x['warnings']) for x in proof.values()),'syntax warnings')
