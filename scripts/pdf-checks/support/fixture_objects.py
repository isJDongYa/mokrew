# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
from hashlib import sha256
from io import BytesIO
from pathlib import Path
import sys
import zlib

from pypdf import PdfReader


def directories():
    samples, output = map(Path,sys.argv[1:])
    if not __debug__ or output.resolve().is_relative_to(samples.resolve()):
        raise ValueError('Pass a separate output directory and run with assertions enabled')
    return samples, output


def step_record(raw, digest):
    # The approved STEP header attributes its authors. Keep this one line from the
    # registered sample and construct the model, geometry and all other fields.
    assert sha256(raw).hexdigest() == digest
    annotations = PdfReader(BytesIO(raw)).pages[0]['/Annots']
    models = [ref.get_object()['/3DD'] for ref in annotations if '/3DD' in ref.get_object()]
    model, = [item for item in models if item.get('/Subtype') == '/STEP']
    record, = [line for line in model.get_data().splitlines() if line.startswith(b'FILE_NAME(')]
    return record


class Pdf:
    def __init__(self):
        self.objects = [None]

    def reserve(self):
        self.objects.append(None)
        return len(self.objects) - 1

    def put(self, value, number=None):
        number = self.reserve() if number is None else number
        self.objects[number] = value.encode('ascii') if isinstance(value, str) else value
        return number

    def stream(self, fields, content, flate=False):
        if flate:
            content = zlib.compress(content)
            fields += ' /Filter /FlateDecode'
        return self.put(f'<< {fields} /Length {len(content)} >>\nstream\n'.encode('ascii') + content + b'\nendstream')

    def write(self, output, catalog):
        result = bytearray(b'%PDF-2.0\n%\xe2\xe3\xcf\xd3\n')
        offsets = []
        for number, value in enumerate(self.objects[1:], 1):
            offsets.append(len(result))
            result += f'{number} 0 obj\n'.encode('ascii') + value + b'\nendobj\n'
        xref = len(result)
        result += f'xref\n0 {len(self.objects)}\n0000000000 65535 f \n'.encode('ascii')
        for offset in offsets:
            result += f'{offset:010d} 00000 n \n'.encode('ascii')
        result += f'trailer\n<< /Size {len(self.objects)} /Root {link(catalog)} >>\nstartxref\n{xref}\n%%EOF\n'.encode('ascii')
        output.write_bytes(result)


def link(number):
    return f'{number} 0 R'
