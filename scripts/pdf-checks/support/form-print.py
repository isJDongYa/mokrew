# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check form packets and physical print records with a second reader."""
import hashlib
import json
import logging
import sys

from pypdf import PdfReader
from pypdf.generic import BooleanObject


def plain(raw):
    value = raw.get_object()
    if isinstance(value, BooleanObject):
        return value.value
    if isinstance(value, dict):
        return {str(k): plain(v) for k, v in value.items()}
    if isinstance(value, list):
        return [plain(v) for v in value]
    return value


def check_form(reader):
    form = reader.root_object["/AcroForm"]
    result = dict(fields={str(k): str(v.get("/V")) for k, v in (reader.get_fields() or {}).items()})
    if "/XFA" in form:
        xfa = form["/XFA"]
        packets = zip(xfa[::2], xfa[1::2], strict=True) if isinstance(xfa, list) else [("XDP", xfa)]
        result["xfa"] = {str(key): hashlib.sha256(raw.get_object().get_data()).hexdigest() for key, raw in packets}
        result["needsRendering"] = reader.root_object["/NeedsRendering"].value
    if "/CO" in form:
        field = form["/CO"][0].get_object()
        action = field["/AA"]["/C"]
        result["calculation"] = list(map(str, [field["/T"], field["/V"], field["/DV"], action["/S"], action["/JS"]]))
    return result


def ref(pointer):
    return f"{pointer.idnum}:{pointer.generation}"


def check_print(reader):
    indices = {ref(page.indirect_reference): number for number, page in enumerate(reader.pages, 1)}
    root = reader.root_object["/DPartRoot"]
    leaves, records = [], []

    def visit(pointer, depth):
        node = pointer.get_object()
        if "/Start" in node:
            start = node.raw_get("/Start")
            end = node.raw_get("/End") if "/End" in node else start
            bounds = indices[ref(start)], indices[ref(end)]
            leaves.append([ref(pointer), *bounds])
        else:
            children = [visit(child, depth + 1) for group in node["/DParts"]
                        for child in (group if isinstance(group, list) else [group])]
            bounds = children[0][0], children[-1][1]
        if depth == root["/RecordLevel"]:
            records.append([ref(pointer), *bounds])
        return bounds

    visit(root.raw_get("/DPartRootNode"), 0)
    links = [[i, ref(page.indirect_reference), ref(page.raw_get("/DPart"))] for i, page in enumerate(reader.pages, 1)]
    result = dict(leaves=leaves, records=records, links=links)
    if len(links) == 130:
        headers = []
        for index, prefix in [(0, "SEE YOU SOON AT"), (13, "WELCOME BACK TO")]:
            text = " ".join(reader.pages[index].extract_text().split())
            headers.append(prefix in text and "CEREBELLUM" in text)
        result["headers"] = headers
    else:
        blocks = root["/DPartRootNode"]["/DParts"]
        result["printClasses"] = [plain(node.get_object()["/DPM"]) for block in blocks for node in block]
        result["pageClasses"] = [page["/DPart"]["/DPM"]["/Batch"] for page in reader.pages]
    return result


logging.getLogger("pypdf").setLevel(logging.ERROR)
pdf = PdfReader(sys.argv[1], strict=True)
result = dict(pages=len(pdf.pages), language=pdf.root_object.get("/Lang"))
if "/AcroForm" in pdf.root_object:
    result.update(check_form(pdf))
if "/DPartRoot" in pdf.root_object:
    result.update(check_print(pdf))
print(json.dumps(result))
