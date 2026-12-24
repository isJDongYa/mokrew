# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent readback of preflight copies, proof colors, plates and trim marks."""
import hashlib
import io
import json
import subprocess
import sys
from pathlib import Path

import pikepdf as pdf
from PIL import Image, ImageCms

folder = Path(sys.argv[1])
cases = json.loads((folder/'press-results.json').read_text())
srgb = ImageCms.createProfile('sRGB')


def transform(raw, mode, samples):
    profile = ImageCms.ImageCmsProfile(io.BytesIO(raw))
    row = Image.new(mode, (len(samples), 1))
    row.putdata(samples)
    result = ImageCms.profileToProfile(row, profile, srgb, renderingIntent=1, outputMode='RGB')
    return [list(result.getpixel((x, 0))) for x in range(len(samples))]


def close(expected, actual, tolerance):
    assert len(actual) >= len(expected)
    assert all(abs(a-b) <= tolerance for a, b in zip(expected, actual)), (expected, actual)


def verify(path, observed):
    with pdf.open(path, attempt_recovery=False) as doc:
        page = doc.pages[0]
        code = path.name[:7]
        result = {}
        if code == 'S06-021':
            commands = [str(op.operator) for op in pdf.parse_content_stream(page)]
            assert commands[0:3] == ['q', 'rg', 'Q'] and commands[9] == 'f'
            assert (commands[7] == 'rg') == ('rgb' in path.name)
            assert doc.pdf_version == ('1.3' if '2001' in path.name else '1.4')
            result.update(operators=commands, version=doc.pdf_version)
        elif code in ('S06-022', 'S06-027'):
            colors = []
            for idx, current in enumerate(doc.pages):
                intent = (current.obj.get('/OutputIntents') or doc.Root.OutputIntents)[0]
                rgb = intent.DestOutputProfile.read_bytes()
                picture = current.Resources.XObject.Im0
                space = picture.ColorSpace
                source = space[1].read_bytes() if code == 'S06-022' else rgb
                pixel = tuple(picture.read_bytes()[:3])
                assert pixel == (84,140,184)
                expected = transform(rgb, 'RGB', [pixel]) + transform(source, 'RGB', [pixel])
                native = observed['colors'] if code == 'S06-022' else observed[idx]
                for a, b in zip(expected, native):
                    close(a, b, 4)
                colors.append(dict(target=hashlib.sha256(rgb).hexdigest(), source=hashlib.sha256(source).hexdigest(),
                                   condition=str(intent.OutputConditionIdentifier), samples=expected))
            result['colors'] = colors
        elif code == 'S06-023':
            plates = {}
            for ink in ['Cyan','Magenta','Yellow','Black','EchoMagentaInk']:
                external = Image.open(str(path)+'-'+ink+'.tif')
                native = Image.open(str(path)+'-1-'+ink+'.png').convert('L')
                assert external.size == (620,380)
                external_raw = external.convert('L')
                points = [(45,55),(187,88)]
                check = [external_raw.getpixel((x*2,(190-y)*2)) for x,y in points]
                close(check, [item[0] for item in observed[ink]], 1)
                for x,y in points:
                    nx, ny = int(x*native.width/310), int((190-y)*native.height/190)
                    for dx in range(-3,4):
                        for dy in range(-3,4):
                            assert abs(native.getpixel((nx+dx,ny+dy))-external_raw.getpixel((2*x+dx,(190-y)*2+dy))) <= 1
                plates[ink] = check
            cmyk = [(255-plates['Cyan'][i],255-plates['EchoMagentaInk'][i],255-plates['Yellow'][i],
                     255-plates['Black'][i]) for i in (0,1)]
            profile = doc.Root.OutputIntents[0].DestOutputProfile.read_bytes()
            colors = transform(profile,'CMYK',cmyk)
            for a,b in zip(colors,observed['composite']):
                close(a,b,4)
            result.update(plates=plates, colors=colors)
        elif code == 'S06-024':
            icc = doc.Root.OutputIntents[0]
            assert '/DestOutputProfile' not in icc
            result.update(external=str(icc.DestOutputProfileRef.ProfileName))
        elif code == 'S06-025':
            proxy = page.Resources.XObject.Proxy
            assert proxy.objgen == (10,0) and '/EF' not in proxy.Ref.F
            assert str(proxy.Ref.F.F) == observed['file']
            result.update(reference=str(proxy.Ref.F.F), target=int(proxy.Ref.Page))
        elif code == 'S06-026':
            raw = doc.Root.OutputIntents[0].DestOutputProfile.read_bytes()
            profile = ImageCms.ImageCmsProfile(io.BytesIO(raw))
            assert profile.profile.xcolor_space == '5CLR'
            labels = list(profile.profile.colorant_table)
            order = [str(x)[1:] for x in page.Resources.ColorSpace.Press[1]]
            assert order == observed['order'] and labels == observed['target']
            result.update(order=order, target=labels)
        elif code == 'S06-028':
            assert list(page.TrimBox) == [32,32,278,158]
            assert int(page.BleedBox[0]) == (36 if 'undersized' in path.name else 26)
            assert [int(a.Rect[0]) for a in page.Annots] == [52 if 'misplaced' in path.name else 26,272]
            rendered = subprocess.run(['pdftoppm','-r','144','-singlefile','-png',str(path)],check=True,capture_output=True)
            image = Image.open(io.BytesIO(rendered.stdout)).convert('RGB')
            pts = [image.getpixel((x*2,(190-y)*2)) for x,y in [(25,99),(28,99),(35,99),(32,12),(278,177)]]
            assert pts[0] == (255,255,255) and pts[1][2] > pts[1][0] and pts[2][0] > pts[2][2]
            assert max(pts[4]) < 64 and (max(pts[3]) < 64) == ('misplaced' not in path.name)
            result.update(colors=pts, trim=list(page.TrimBox), bleed=list(page.BleedBox))
        else:
            raise ValueError(code)
        return result


assert len(cases) == 15
for key in cases:
    a,b = json.loads((folder/(key+'-press.json')).read_text())
    one = verify(folder/(key+'-in.pdf'),a['observed'])
    two = verify(folder/(key+'-out.pdf'),b['observed'])
    assert one == two
    (folder/(key+'-independent.json')).write_text(json.dumps(one,indent=2))
    print(key, 'verified')
