"""Generate two image-codec PDF fixtures and one damaged data-stream fixture.

The second argument is SerenityOS's generated bitmap-symbol-global.jbig2 fixture
from Tests/LibGfx/test-inputs/jbig2 (git blob 561452677ffad973997027df766de367ffc9fa9a).
Its standalone headers and terminators are separated according to ISO 32000.
"""
from io import BytesIO
from pathlib import Path
import sys
import zlib
from PIL import Image, ImageDraw

ROOT = Path(sys.argv[1])
ROOT.mkdir(parents=True,exist_ok=True)

def segments(data):
    # The fixed catalogue specimen is sequentially organized, with a known page count.
    assert data[:9] == bytes.fromhex("974a42320d0a1a0a01")
    cursor = 13
    while cursor < len(data):
        start = cursor
        number = int.from_bytes(data[cursor:cursor+4],"big")
        flags = data[cursor+4]
        count = data[cursor+5] >> 5
        assert count < 5
        cursor += 6 + count * (1 if number <= 256 else 2 if number <= 65536 else 4)
        page_bytes = 4 if flags & 64 else 1
        page = int.from_bytes(data[cursor:cursor+page_bytes],"big")
        cursor += page_bytes
        length = int.from_bytes(data[cursor:cursor+4],"big")
        cursor += 4
        assert length < 0xffffffff
        end = cursor+length
        yield flags & 63, page, data[start:end], data[cursor:end]
        cursor = end
    assert cursor == len(data)

def source_image():
    image = Image.new("RGB",(64,40),(242,212,91))
    draw = ImageDraw.Draw(image)
    draw.rectangle((0,0,28,39), fill=(29,78,145))
    draw.rectangle((47,20,63,39), fill=(182,48,49))
    return image

def encoded_image(fmt):
    output = BytesIO()
    source_image().save(output,format=fmt,quality=100,subsampling=0)
    return output.getvalue()

def fax():
    grayscale = Image.new('1',(64,40),1)
    draw = ImageDraw.Draw(grayscale)
    draw.rectangle((0,0,22,39),fill=0)
    draw.rectangle((40,20,54,39),fill=0)
    out = BytesIO()
    grayscale.save(out,format='TIFF',compression='group4')
    binary = out.getvalue()
    with Image.open(BytesIO(binary)) as tiff:
        offsets=tiff.tag_v2[273]
        sizes=tiff.tag_v2[279]
        compression=tiff.tag_v2[259]
        assert compression == 4 and len(offsets)==len(sizes)==1
        return binary[offsets[0]:offsets[0]+sizes[0]]

def jbig():
    jbig2 = Path(sys.argv[2]).read_bytes()
    table=list(segments(jbig2))
    globals_=b''.join(raw for kind,page,raw,_ in table if page == 0 and kind != 51)
    payload=b''.join(raw for kind,page,raw,_ in table if page == 1 and kind not in (49, 51))
    info=next(data for kind,page,raw,data in table if kind == 48)
    width,height = (int.from_bytes(info[index:index+4],"big") for index in (0,4))
    assert (width,height)==(399,400) and globals_ and payload
    return globals_,payload,width,height

def stream(data, dictionary=b''):
    return b'<< /Length '+str(len(data)).encode()+b' '+dictionary+b' >>\nstream\n'+data+b'\nendstream'

def write_pdf(path, entries):
    streams = [b'%PDF-2.0\n%\xe2\xe3\xcf\xd3\n']
    positions = [b'0000000000 65535 f \n']
    offset = len(streams[0])
    for index,entry in enumerate(entries,1):
        body=f'{index} 0 obj\n'.encode()+entry+b'\nendobj\n'
        positions.append(f'{offset:010d} 00000 n \n'.encode())
        streams.append(body)
        offset+=len(body)
    streams.extend([
        b'xref\n0 '+str(len(positions)).encode()+b'\n',b''.join(positions),
        f'trailer\n<< /Size {len(positions)} /Root 1 0 R >>\nstartxref\n{offset}\n%%EOF\n'.encode(),
    ])
    path.write_bytes(b''.join(streams))

def page(faults=False):
    globals_, jbig2, jbigW, jbigH = jbig()
    cases = [
        (b'DCTDecode',encoded_image('JPEG'),64,40,b'DeviceRGB',8,b''),
        (b'JPXDecode',encoded_image('JPEG2000'),64,40,b'DeviceRGB',8,b''),
        (b'CCITTFaxDecode',fax(),64,40,b'DeviceGray',1,b'/DecodeParms << /K -1 /Columns 64 /Rows 40 /BlackIs1 false >>'),
        (b'JBIG2Decode',jbig2,jbigW,jbigH,b'DeviceGray',1,b'/DecodeParms << /JBIG2Globals 10 0 R >>'),
    ]
    resources = b' '.join(b'/I'+str(i).encode()+b' '+str(i+6).encode()+b' 0 R' for i in range(4)) + b' /I4 11 0 R'
    content = b'BT /F1 20 Tf 30 328 Td (Canal image stream check) Tj ET\n'
    for i,(codec,*_) in enumerate(cases):
        x=36+(i%2)*250
        y=177-(i//2)*134
        content+= f'q 146 0 0 100 {x} {y} cm /I{i} Do Q\n'.encode()
        content+= f'BT /F1 14 Tf {x} {y-18} Td ('.encode()+codec+b') Tj ET\n'
    content+=b'q 52 0 0 52 450 43 cm /I4 Do Q\n'
    entries=[
        b'<< /Type /Catalog /Pages 2 0 R >>',
        b'<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
        b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 520 360] /Resources << /Font << /F1 4 0 R >> /XObject << '+resources+b' >> >> /Contents 5 0 R >>',
        b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
        stream(content),
    ]
    for codec, data, width, height, color, bits, more in cases:
        if faults:
            data = data[:min(3,len(data)//2)]
        entries.append(stream(data,b'/Type /XObject /Subtype /Image /Width '+str(width).encode()+b' /Height '+str(height).encode()+
            b' /ColorSpace /'+color+b' /BitsPerComponent '+str(bits).encode()+b' /Filter /'+codec+b' '+more))
    entries.append(stream(globals_))
    entries.append(entries[8])
    file = 'comparison-38-damaged-image-filters.pdf' if faults else 'comparison-38-native-image-filters.pdf'
    write_pdf(ROOT / file,entries)

def damaged_data():
    invalid_checksum = bytearray(zlib.compress(b'clear text checksum witness'))
    invalid_checksum[-1] ^= 1
    samples = [
        (b'ASCIIHexDecode',b'4G>'),(b'ASCII85Decode',b'!~>'),
        (b'LZWDecode',b'\x80\x00'),(b'FlateDecode',bytes(invalid_checksum)),
        (b'RunLengthDecode',b'\x04!'),(b'BrotliDecode',b'\x00'),
    ]
    entries=[
        b'<< /Type /Catalog /Pages 2 0 R /CodecTest [6 0 R 7 0 R 8 0 R 9 0 R 10 0 R 11 0 R] >>',
        b'<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
        b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 520 360] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>',
        b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
        stream(b'BT /F1 20 Tf 30 328 Td (Damaged stream filter registry) Tj ET'),
    ]
    entries+= [stream(body,b'/Filter /'+name) for name,body in samples]
    write_pdf(ROOT/'comparison-38-damaged-data-filters.pdf',entries)

page()
page(faults=True)
damaged_data()
