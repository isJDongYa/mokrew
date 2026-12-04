#!/usr/bin/env python3
"""Build the passive annotation atlas from generated media and the credited veraPDF artwork."""
from base64 import b64encode
from io import BytesIO
import json
import math
from pathlib import Path
import struct
import subprocess
import sys
import tempfile
import wave
import zlib

from pypdf import PdfReader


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


def tone():
    data = BytesIO()
    with wave.open(data, 'wb') as sound:
        sound.setparams((1, 2, 8000, 0, 'NONE', 'not compressed'))
        sound.writeframes(b''.join(struct.pack('<h', round(5000 * math.sin(i * math.tau * 440 / 8000))) for i in range(1000)))
    return data.getvalue()


def videos():
    with tempfile.TemporaryDirectory() as directory:
        outputs = []
        for extension, codec in [('mp4', 'mpeg4'), ('nut', 'rawvideo')]:
            path = Path(directory) / ('video.' + extension)
            subprocess.run(['ffmpeg', '-v', 'error', '-f', 'lavfi', '-i', 'color=c=green:size=40x24:rate=8:duration=0.5',
                            '-c:v', codec, '-threads', '1', '-y', str(path)], check=True)
            outputs.append(path.read_bytes())
    return outputs


def gltf_triangle():
    vertices = struct.pack('<9f', 0, 0, 0, 20, 0, 0, 7, 14, 3)
    return json.dumps({'asset': {'version': '2.0'}, 'scene': 0, 'scenes': [{'nodes': [0]}],
                       'nodes': [{'mesh': 0}], 'meshes': [{'primitives': [{'attributes': {'POSITION': 0}}]}],
                       'buffers': [{'byteLength': len(vertices), 'uri': 'data:application/octet-stream;base64,' + b64encode(vertices).decode()}],
                       'bufferViews': [{'buffer': 0, 'byteLength': len(vertices), 'target': 34962}],
                       'accessors': [{'bufferView': 0, 'componentType': 5126, 'count': 3, 'type': 'VEC3',
                                      'min': [0, 0, 0], 'max': [20, 14, 3]}]}, separators=(',', ':')).encode()


def main(fixtures, prc):
    pdf = Pdf()
    catalog, pages, page = [pdf.reserve() for _ in range(3)]
    font = pdf.put('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>')
    content = pdf.stream('', b'0.95 0.96 0.97 rg 0 0 480 420 re f 0.09 0.16 0.23 rg BT /F1 19 Tf 24 388 Td (Harbor media and print annotations) Tj ET')
    mp4, nut = videos()
    wav = tone()
    def asset(name, mime, payload):
        stream = pdf.stream('/Type /EmbeddedFile /Subtype /' + mime.replace('/', '#2F') + f' /Params << /Size {len(payload)} >>', payload, True)
        return pdf.put(f'<< /Type /Filespec /F ({name}) /UF ({name}) /EF << /F {link(stream)} /UF {link(stream)} >> >>')
    audio = asset('tone.wav', 'audio/wav', wav)
    video = asset('green-loop.mp4', 'video/mp4', mp4)
    legacy = asset('archive-loop.nut', 'video/x-nut', nut)
    mesh = asset('triangle.gltf', 'model/gltf+json', gltf_triangle())
    source = PdfReader(fixtures / 'comparison-53-verapdf-4e-annotation-pass.pdf')
    u3d = source.pages[0]['/Annots'][0].get_object()['/3DD'].get_data()
    assert u3d.startswith(b'U3D\0')
    assert prc.read_bytes().startswith(b'PRC')
    step = b'''ISO-10303-21;
HEADER;
FILE_DESCRIPTION(('Harbor triangle wire coordinates'),'2;1');
FILE_NAME('triangle.stp','2026-12-03T00:00:00',('mokrew'),('mokrew'),'Fixture generator','mokrew','');
FILE_SCHEMA(('AP242_MANAGED_MODEL_BASED_3D_ENGINEERING_MIM_LF'));
ENDSEC;
DATA;
#1=CARTESIAN_POINT('a',(0.,0.,0.));
#2=CARTESIAN_POINT('b',(20.,0.,0.));
#3=CARTESIAN_POINT('c',(7.,14.,3.));
#4=POLYLINE('triangle',(#1,#2,#3,#1));
ENDSEC;
END-ISO-10303-21;
'''
    audio_stream = pdf.stream('/Type /Sound /R 8000 /C 1 /B 8 /E /Raw', bytes(128 + round(24 * math.sin(i * math.tau * 440 / 8000)) for i in range(1000)), True)
    def cover(rgb):
        return pdf.stream('/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8', bytes(rgb) * 4, True)
    def form(rgb, fields=''):
        return pdf.stream('/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >> ' + fields,
                          (' '.join(str(value) for value in rgb) + ' rg 0 0 1 1 re f').encode())
    movie_poster, rich_poster = cover((28, 129, 191)), cover((219, 108, 45))
    sound_form, screen_form, model_form, print_form, watermark_form, projection_form = [form(color) for color in [
        (.2, .43, .43), (.16, .47, .28), (.45, .32, .69), (.20, .51, .27), (.67, .48, .12), (.56, .23, .41)]]
    trap_form = form((.51, .28, .22), '/PCM /DeviceCMYK /SeparationColorNames [/SpotOrange] /TrapRegions [<< /TP /Internal /TZ [0 0 1 0 1 1 0 1] >>] /TrapStyles (Harbor trap)')
    measure = pdf.put('<< /Type /3DMeasure /Subtype /LD3 /AP [0 0 0] /A1 [0 0 0] /A2 [20 0 0] /TP [7 5 0] /TY [0 1 0] /V 20 /U (mm) >>')
    view_main = pdf.put('<< /Type /3DView /XN (Harbor oblique) /IN (harbor-oblique) /MS /M /C2W [1 0 0 0 1 0 0 0 1 7 4 40] /CO 40 /P << /Subtype /P /N 2 /F 90 /FOV 35 >> >>')
    view_second = pdf.put('<< /Type /3DView /XN (Harbor alternate) /IN (harbor-alternate) /MS /M /C2W [1 0 0 0 1 0 0 0 1 0 0 30] /CO 30 >>')
    view_rich = pdf.put(f'<< /Type /3DView /XN (Harbor mesh) /IN (harbor-mesh) /Snapshot {link(rich_poster)} >>')
    def artwork(kind, data):
        return pdf.stream(f'/Type /3D /Subtype /{kind} /VA [{link(view_second)} {link(view_main)}] /DV /F', data, True)
    u3d_stream, prc_stream, step_stream = (artwork(kind, payload) for kind, payload in [('U3D', u3d), ('PRC', prc.read_bytes()), ('STEP', step)])
    screen = pdf.reserve()
    def media_rendition(name, spec, mime):
        return f'<< /Type /Rendition /S /MR /N ({name}) /C << /Type /MediaClip /S /MCD /D {link(spec)} /CT ({mime}) >> /P << /MH << /V 65 /C true /A false /RC 2 >> >> >>'
    def rendition_action(rendition, operation):
        return f'<< /Type /Action /S /Rendition /OP {operation} /AN {link(screen)} /R {rendition} >>'
    rich_config = pdf.put(f'<< /Type /RichMediaConfiguration /Subtype /3D /Name (Harbor glTF) /Instances [<< /Type /RichMediaInstance /Subtype /3D /Asset {link(mesh)} /Scene 0 >>] >>')
    def annotation(subtype, rect, extra, number=None):
        return pdf.put(f'<< /Type /Annot /Subtype /{subtype} /P {link(page)} /F 4 /Rect [{rect}] {extra} >>', number)
    def ap(appearance):
        return f'/AP << /N {link(appearance)} >>'
    refs = [
        annotation('Movie', '24 298 144 358', f'/T (Archive loop) /Movie << /F {link(legacy)} /Aspect [40 24] /Rotate 90 /Poster {link(movie_poster)} >> /A << /Start [2 8] /Duration [4 8] /ShowControls true /Rate 1.25 /Volume 0.5 /Mode /Repeat /Synchronous false >>'),
        annotation('Sound', '160 298 280 358', f'/Name /Speaker /Sound {link(audio_stream)} ' + ap(sound_form)),
        annotation('Screen', '296 298 416 358', '/T (Media playback choices) /A ' + rendition_action(media_rendition('MP4 loop', video, 'video/mp4'), 0)
                   + ' /AA << /PV ' + rendition_action(media_rendition('WAV tone', audio, 'audio/wav'), 0) + ' >> ' + ap(screen_form), screen),
        annotation('3D', '24 222 144 282', f'/3DD << /Type /3DRef /3DD {link(u3d_stream)} >> /3DB [28 225 139 279] /3DV (harbor-oblique) /3DI true /3DA << /A /XA /AIS /L /D /PI /DIS /U /TB true /NP false >> ' + ap(model_form)),
        annotation('3D', '160 222 280 282', f'/3DD {link(prc_stream)} /3DV 1 ' + ap(model_form)),
        annotation('3D', '296 222 416 282', f'/3DD {link(step_stream)} /3DV /L ' + ap(model_form)),
        annotation('RichMedia', '24 146 144 206', f'/RichMediaContent << /Type /RichMediaContent /Assets << /Names [(triangle.gltf) {link(mesh)}] >> /Configurations [{link(rich_config)}] /Views [{link(view_rich)}] >> /RichMediaSettings << /Activation << /Condition /XA /View {link(view_rich)} /Configuration {link(rich_config)} /Presentation << /Style /Embedded /NavigationPane true /Toolbar false /Transparent false >> >> /Deactivation << /Condition /PI >> >>'),
        annotation('PrinterMark', '160 146 280 206', '/MN /RegistrationTarget ' + ap(print_form)),
        annotation('Watermark', '296 146 416 206', '/FixedPrint << /Type /FixedPrint /Matrix [1 0 0 1 4 5] /H 0.03 /V 0.08 >> ' + ap(watermark_form)),
        annotation('Projection', '24 70 144 130', f'/ExData << /Type /ExData /Subtype /3DM /M3DREF {link(measure)} >> ' + ap(projection_form)),
        annotation('TrapNet', '160 70 280 130', f'/LastModified (D:20261203000000Z) /Version [{link(content)}] /AnnotStates [null /Normal] /FontFauxing [{link(font)}] /AS /Active /AP << /N << /Active {link(trap_form)} >> >>'),
    ]
    refs_text = ' '.join(map(link, refs))
    pdf.put(f'<< /Type /Page /Parent {link(pages)} /MediaBox [0 0 480 420] /Resources << /Font << /F1 {link(font)} >> >> /Contents {link(content)} /Annots [{refs_text}] >>', page)
    pdf.put(f'<< /Type /Pages /Kids [{link(page)}] /Count 1 >>', pages)
    pdf.put(f'<< /Type /Catalog /Pages {link(pages)} /Lang (en-US) /Extensions << /ISO_ [<< /BaseVersion /2.0 /ExtensionLevel 24064 >> << /BaseVersion /2.0 /ExtensionLevel 32007 >>] >> >>', catalog)
    pdf.write(fixtures / 'pdf-68-passive-media-and-print-annotations.pdf', catalog)


if __name__ == '__main__':
    main(Path(sys.argv[1]), Path(sys.argv[2]))
