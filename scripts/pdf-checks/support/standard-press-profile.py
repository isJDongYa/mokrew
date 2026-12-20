"""Generate a five-channel test ICC with Little CMS. No runtime dependency."""
import ctypes as c
from ctypes.util import find_library
from itertools import product
import os
from pathlib import Path
import sys
from PIL import ImageCms

local = Path(ImageCms.__file__).parent / '.dylibs/liblcms2.2.dylib'
lib = c.CDLL(os.getenv('MOKREW_LCMS') or (str(local) if local.exists() else find_library('lcms2')))
u, p, word, string = c.c_uint32, c.c_void_p, c.c_uint16, c.c_char_p


def call(name, result, *params):
    f = getattr(lib, 'cms' + name)
    f.restype = result
    f.argtypes = params
    return f


def tag(value):
    return int.from_bytes(value.encode('ascii'), 'big')


def curve(count):
    return call('StageAllocToneCurves', p, p, u, p)(None, count, None)


def lut(inputs, outputs):
    size = 3
    rows = []
    for values in product((0, 32768, 65535), repeat=inputs):
        if inputs == 5:
            cyan, magenta, yellow, black, orange = values
            rows.extend([max(0, 65535-black-(cyan+magenta+yellow+orange)//4),
                         max(0, min(65535, 32768+(magenta+orange-cyan)//5)),
                         min(65535, 32768+(yellow+orange)//5)])
        else:
            light, red, gold = values
            rows.extend([max(0, 32768-red), max(0, red-32768), max(0, gold-32768), 65535-light, 0])
    samples = (word*len(rows))(*rows)
    pipe = call('PipelineAlloc', p, p, u, u)(None, inputs, outputs)
    grid = call('StageAllocCLut16bit', p, p, u, u, u, p)(None, size, inputs, outputs, samples)
    for stage in (curve(inputs), grid, curve(outputs)):
        assert stage and call('PipelineInsertStage', c.c_int, p, c.c_int, p)(pipe, 1, stage)
    return pipe


def label(title):
    mlu = call('MLUalloc', p, p, u)(None, 1)
    assert call('MLUsetASCII', c.c_int, p, string, string, string)(mlu, b'en', b'US', title)
    return mlu


destination = Path(sys.argv[1])
profile = call('CreateProfilePlaceholder', p, p)(None)
assert profile
for prop, value in [('DeviceClass','prtr'), ('ColorSpace','5CLR'), ('PCS','Lab ')]:
    call('Set' + prop, None, p, u)(profile, tag(value))
call('SetProfileVersion', None, p, c.c_double)(profile, 4.3)
inks = [b'Cyan', b'Magenta', b'Yellow', b'Black', b'Orange']
colorants = call('AllocNamedColorList', p, p, u, u, string, string)(None, 5, 0, b'', b'')
forward, backward = lut(5,3), lut(3,5)
for i, ink in enumerate(inks):
    full = (word*5)(*[65535 if j==i else 0 for j in range(5)])
    lab = (word*3)()
    call('PipelineEval16', None, p,p,p)(full,lab,forward)
    assert call('AppendNamedColor', c.c_int, p, string, p, p)(colorants, ink, lab, (word*16)())
write = call('WriteTag', c.c_int, p, u, p)
for key, value in [('clrt', colorants), ('desc',label(b'Five channel test')),
                   ('cprt',label(b'Synthetic test data')),('wtpt',call('D50_XYZ',p)())]:
    assert write(profile,tag(key),value)
for number in range(3):
    assert write(profile,tag('A2B'+str(number)),forward)
    assert write(profile,tag('B2A'+str(number)),backward)
assert call('SaveProfileToFile', c.c_int, p,string)(profile,os.fsencode(destination))
call('CloseProfile',c.c_int,p)(profile)
profile = call('OpenProfileFromFile',p,string,string)(os.fsencode(destination),b'r')
assert call('GetColorSpace',u,p)(profile)==tag('5CLR')
colors = call('ReadTag',p,p,u)(profile,tag('clrt'))
assert call('NamedColorCount',u,p)(colors)==5
for index, expected in enumerate(inks):
    value = c.create_string_buffer(256)
    assert call('NamedColorInfo',c.c_int,p,u,p,p,p,p,p)(colors,index,value,None,None,None,None)
    assert value.value==expected
call('CloseProfile',c.c_int,p)(profile)
print('Checked printed colorants', inks)
