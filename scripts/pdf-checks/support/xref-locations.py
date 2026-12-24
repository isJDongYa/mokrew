# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify all physical cross-reference entries, including object stream indexes."""
from pathlib import Path
from io import BytesIO
import hashlib
import json
import re
import sys

import pikepdf


def inspect(path):
    data = path.read_bytes()
    with pikepdf.open(path,attempt_recovery=False) as pdf:
        assert not pdf.check_pdf_syntax(), path
        entries, containers, slices = {}, {}, {}
        for (n,g), x in pdf.get_xref_table().items():
            key = f"{n} {g}"
            assert pdf.get_object((n,g)) is not None
            if x.type == 1:
                match = re.match(rb"(\d+)\s+(\d+)\s+obj\b",data[x.offset:x.offset+80])
                assert match and list(map(int,match.groups())) == [n,g], (path,n,g,x)
                entries[key] = dict(kind="in-use",offset=x.offset)
                continue
            assert x.type == 2 and g==0
            number, index = x.obj_stream_number, x.obj_stream_index
            if number not in containers:
                stream = pdf.get_object((number,0))
                assert str(stream.Type) == "/ObjStm"
                decoded = stream.read_bytes()
                first = int(stream.First)
                header = list(map(int,decoded[:first].split()))
                assert len(header) == 2*int(stream.N)
                starts = [first+offset for offset in header[1::2]]+[len(decoded)]
                assert all(0 <= a < b <= len(decoded) for a,b in zip(starts,starts[1:]))
                containers[number] = (header[::2], starts, decoded)
            ids, offsets, decoded = containers[number]
            assert ids[index]==n
            raw=decoded[offsets[index]:offsets[index+1]].strip()
            assert raw
            slices[n]=raw
            entries[key] = dict(kind="compressed",container=number,index=index)
        if slices:
            # Put the decoded slices in an in-memory array in the same PDF
            # so that nested indirect references keep their original meaning.
            number=int(pdf.trailer.Size)
            root,gen=pdf.Root.objgen
            prev=int(re.findall(rb"startxref\s+(\d+)",data)[-1])
            body=data+b"\n"+f"{number} 0 obj\n[\n".encode()+b"\n".join(slices.values())+b"\n]\nendobj\n"
            xref=f"xref\n{number} 1\n{len(data)+1:010} 00000 n \n"
            trailer=f"trailer\n<< /Root {root} {gen} R /Size {number+1} /Prev {prev} >>\nstartxref\n{len(body)}\n%%EOF\n"
            with pikepdf.open(BytesIO(body+(xref+trailer).encode()),attempt_recovery=False) as probe:
                parsed=probe.get_object((number,0))
                assert len(parsed)==len(slices)
                for n,member in zip(slices,parsed):
                    stored=probe.get_object((n,0))
                    if isinstance(member,pikepdf.Object):
                        assert member.unparse(resolved=True)==stored.unparse(resolved=True)
                    else:
                        assert member==stored
        return dict(digest=hashlib.sha256(data).hexdigest(),pages=len(pdf.pages),entries=entries)


def verify(fixtures,folder,dest,build):
    report=json.loads((folder/"locations.json").read_text())
    assert report["build"]==build
    assert len(report["results"])==3
    evidence=[]
    for item in report["results"]:
        for stage,path in (("source",fixtures/item["name"]),("written",folder/(item["id"]+".pdf"))):
            actual=inspect(path)
            expected=item[stage]
            assert expected["digest"]==actual["digest"] and expected["pages"]==actual["pages"]
            rows={e["key"]:{k:v for k,v in e.items() if k not in ("source","key")} for e in expected["entries"]}
            assert rows==actual["entries"], path
            evidence.append(dict(file=path.name,stage=stage,entries=len(rows),digest=actual["digest"],
                                 compressed=sum(e["kind"]=="compressed" for e in rows.values())))
    (dest/"verified.json").write_text(json.dumps(evidence,indent=2)+"\n")
    print("Cross-reference entries verified",[(e["stage"],e["entries"],e["compressed"]) for e in evidence])


if __name__=="__main__":
    verify(*map(Path,sys.argv[1:4]),sys.argv[4])
