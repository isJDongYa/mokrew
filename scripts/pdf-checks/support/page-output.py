# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Read physical image metadata and compare direction with an independent reference."""
from hashlib import sha256
from io import BytesIO
from json import dumps, loads
from math import ceil
from pathlib import Path
import sys
from zipfile import ZipFile
import pymupdf
from PIL import Image, ImageChops, ImageStat

folder = Path(sys.argv[1])
result = loads((folder / 'published.json').read_bytes())
source = Path(sys.argv[2]) / result['fixture']
assert sha256(source.read_bytes()).hexdigest() == result['source']
doc = pymupdf.open(source)
observations = []
for output in result['outputs']:
    dpi, turn = output['dpi'], output['turn']
    file = folder / output['stored']
    archive = ZipFile(file) if file.suffix == '.zip' else None
    if archive:
        assert archive.namelist() == [r['entry'] for r in output['results']]
    for item in output['results']:
        page = doc[item['page'] - 1]
        data = archive.read(item['entry']) if archive else file.read_bytes()
        assert sha256(data).hexdigest() == item['sha256']
        image = Image.open(BytesIO(data))
        assert image.format == output['imageFormat'].upper()
        physical = image.info['dpi']
        assert all(abs(actual - dpi) < .03 for actual in physical), (dpi,physical)
        size = tuple(ceil(v*dpi/72) for v in (page.rect.width, page.rect.height))
        if turn in (90,270):
            size = size[::-1]
        assert image.size == size, (image.size,size)
        pixels = page.get_pixmap(dpi=dpi,alpha=False)
        ref = Image.frombytes('RGB',(pixels.width,pixels.height),pixels.samples)
        thumb = (128,128)
        actual = image.convert('RGB').resize(thumb)
        def difference(rotation):
            expected = ref.rotate(-rotation,expand=True).resize(thumb)
            return round(sum(ImageStat.Stat(ImageChops.difference(actual,expected)).mean) / 3,4)
        errors = {t:difference(t) for t in (0,90,180,270)}
        assert errors[turn] == min(errors.values()) and errors[turn] < 12, (file,errors)
        observations.append(dict(file=file.name,page=item['page'],format=image.format,size=size,dpi=physical,
                                 requestedTurn=turn,meanErrorByClockwiseRotation=errors))
    if archive:
        archive.close()
(folder / 'file-properties.json').write_text(dumps(observations,indent=2)+'\n')
print(len(observations),'images', max(r['meanErrorByClockwiseRotation'][r['requestedTurn']] for r in observations))
