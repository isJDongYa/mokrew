#!/usr/bin/env python3
# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Build one GLB and one STEP model with multiple authored PDF view choices."""
from fixture_objects import Pdf, directories, link, step_record
import json
import struct

samples, out = directories()
pdf=Pdf()
root,pages,page=(pdf.reserve() for _ in range(3))
font=pdf.put('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>')
base=pdf.stream('',b'.95 .96 .97 rg 0 0 460 390 re f .13 .2 .24 rg BT /F1 20 Tf 23 352 Td (Harbor authored engineering views) Tj ET')
faces=[([-8,-5,0,8,-5,0,-8,6,0],[.04,.28,.85,1]),([-8,6,0,8,-5,0,9,6,8],[.85,.05,.10,1])]
vertices=b''.join(struct.pack('<9f',*xyz) for xyz,color in faces)
asset={'asset':{'version':'2.0'},'scene':0,'scenes':[{'nodes':[0]}],'nodes':[{'mesh':0}],
  'buffers':[{'byteLength':len(vertices)}],'bufferViews':[{'buffer':0,'byteOffset':i*36,'byteLength':36} for i in range(2)],
  'accessors':[{'bufferView':i,'componentType':5126,'count':3,'type':'VEC3',
                'min':[min(values[axis::3]) for axis in range(3)],'max':[max(values[axis::3]) for axis in range(3)]}
               for i,(values,color) in enumerate(faces)],
  'materials':[{'pbrMetallicRoughness':{'baseColorFactor':color}} for coords,color in faces],
  'meshes':[{'primitives':[{'attributes':{'POSITION':i},'material':i} for i in range(2)]}]}
raw_json=json.dumps(asset,separators=(',',':')).encode('utf8')
raw_json+=b' '*((-len(raw_json))%4)
glb=struct.pack('<4sII',b'glTF',2,28+len(raw_json)+len(vertices))+struct.pack('<II',len(raw_json),0x4e4f534a)+raw_json
# Model buffers are little-endian IEEE float triples.
glb+=struct.pack('<II',len(vertices),0x004e4942)+vertices
embedded=pdf.stream('/Type /EmbeddedFile /Subtype /model#2Fgltf-binary',glb,True)
asset_ref=pdf.put(f'<< /Type /Filespec /F (folded-panel.glb) /UF (folded-panel.glb) /EF << /F {link(embedded)} /UF {link(embedded)} >> >>')
config=pdf.put(f'<< /Type /RichMediaConfiguration /Subtype /3D /Instances [<< /Type /RichMediaInstance /Subtype /3D /Asset {link(asset_ref)} /Scene 0 >>] >>')

def view(name,matrix,projection):
    return pdf.put(f'<< /Type /3DView /XN ({name}) /IN ({name}) /MS /M /C2W [{matrix}] /P << {projection} >> /BG << /Type /3DBG /C [0.91 0.94 0.97] >> >>')

perspective='/Subtype /P /CS /XNF /N 2 /F 80 /FOV 50 /PS /H'
face=view('Harbor front perspective','1 0 0 0 1 0 0 0 1 0 0 -30',perspective)
edge=view('Harbor side perspective','0 0 -1 0 1 0 1 0 0 -30 0 0',perspective)
step_view=view('Harbor orthographic wireframe','1 0 0 0 1 0 0 0 1 0 0 -30','/Subtype /O /CS /XNF /N 2 /F 80 /OS 3 /OB /Absolute')
metadata = step_record((samples/'pdf-81-initial-gltf-and-step-geometry.pdf').read_bytes(),
    '9c1c0526b315e40f014798e15636aaff840b001665e12d7ab5a9cd13ceb8f1f9')
step=pdf.stream(f'/Type /3D /Subtype /STEP /VA [{link(step_view)}] /DV /F',b'''ISO-10303-21;
HEADER;
FILE_DESCRIPTION(('Folded panel wireframe'),'2;1');
''' + metadata + b'''
FILE_SCHEMA(('AP242_MANAGED_MODEL_BASED_3D_ENGINEERING_MIM_LF'));
ENDSEC;
DATA;
#1=CARTESIAN_POINT('a',(-8.0,-5.0,0.0));
#2=CARTESIAN_POINT('b',(8.0,-5.0,0.0));
#3=CARTESIAN_POINT('c',(9.0,6.0,8.0));
#4=CARTESIAN_POINT('d',(-8.0,6.0,0.0));
#5=POLYLINE('outline',(#1,#2,#3,#4,#1));
#6=POLYLINE('hinge',(#2,#4));
ENDSEC;
END-ISO-10303-21;
''',True)
compat=pdf.stream('/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>',b'.42 .46 .50 rg 0 0 1 1 re f')
media=f'/RichMediaContent << /Type /RichMediaContent /Assets << /Names [(folded-panel.glb) {link(asset_ref)}] >> /Configurations [{link(config)}] /Views [{link(face)} {link(edge)}] >>'

def annotation(subtype,rect,detail):
    return pdf.put(f'<< /Type /Annot /Subtype /{subtype} /P {link(page)} /F 4 /Rect [{rect}] /AP << /N {link(compat)} >> {detail} >>')

a=annotation('RichMedia','25 201 125 281',media+f' /RichMediaSettings << /Activation << /Condition /XA /View {link(face)} /Configuration {link(config)} >> >>')
b=annotation('RichMedia','145 201 245 281',media+f' /RichMediaSettings << /Activation << /Condition /XA /View {link(edge)} /Configuration {link(config)} >> >>')
c=annotation('3D','265 201 365 281',f'/3DD {link(step)} /3DV /F /3DB [265 201 365 281]')
pdf.put(f'<< /Type /Page /Parent {link(pages)} /MediaBox [0 0 460 390] /Resources << /Font << /F1 {link(font)} >> >> /Contents {link(base)} /Annots [{link(a)} {link(b)} {link(c)}] >>',page)
pdf.put(f'<< /Type /Pages /Count 1 /Kids [{link(page)}] >>',pages)
pdf.put(f'<< /Type /Catalog /Pages {link(pages)} /Lang (en-US) /Extensions << /ISO_ [<< /BaseVersion /2.0 /ExtensionLevel 24064 >> << /BaseVersion /2.0 /ExtensionLevel 32007 >>] >> >>',root)
pdf.write(out/'pdf-81-initial-gltf-and-step-geometry.pdf',root)
