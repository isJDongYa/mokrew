# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent full-part schema controls for the revision, text and style fixtures."""
from pathlib import Path
from copy import deepcopy
from lxml import etree as E
import hashlib,json,sys,xmlschema
profile=sys.argv[3]
folder='schema1' if profile=='strict' else 'schema4'
old,new=[Path(p)/folder/'sml.xsd' for p in sys.argv[1:3]]
xs='{http://www.w3.org/2001/XMLSchema}'
parser=E.XMLParser(no_network=True,resolve_entities=False)
source=E.parse(str(old),parser)
schema=E.XMLSchema(source)
edition=xmlschema.XMLSchema10(str(new),validation='lax',allow='local',use_fallback=False)
diagnostics=[e.message for e in edition.all_errors]
assert len(diagnostics)==7 and sum('xml:space' in m for m in diagnostics)==5,diagnostics
assert all(sum('default value '+repr(v) in d for d in diagnostics)==1 for v in ('true','false'))
ns=source.getroot().get('targetNamespace')
sml='{'+ns+'}'
rel='{'+source.getroot().nsmap['r']+'}'
def decls(doc):return {e.get('name'):e for e in doc.getroot() if e.get('name')}
types=decls(source)
updated=decls(E.parse(str(new),parser))
shared={'s:'+key:e for key,e in decls(E.parse(str(old.parent/'shared-commonSimpleTypes.xsd'),parser)).items()}
def local(node):return E.QName(node).localname
def enum(name):
 if name not in types and name not in shared:return []
 return [e.get('value') for e in (types[name] if name in types else shared[name]).iter(xs+'enumeration')]
def children(t):return {n.get('name'):n for n in types[t].iter(xs+'element')}
def names(t):return {n.get('name')or n.get('ref'):n for n in types[t] if n.tag==xs+'attribute'}
def attribute(key):return rel+'id' if key=='r:id' else key
def typ(a):return a.get('type')or a.get('ref')

target=set('CT_'+n for n in '''Reviewed ReviewedRevisions RevisionAutoFormatting RevisionCellChange RevisionComment
 RevisionConflict RevisionCustomView RevisionDefinedName RevisionFormatting RevisionHeader RevisionHeaders
 RevisionInsertSheet RevisionMove RevisionQueryTableField RevisionRowColumn RevisionSheetRename Revisions
 SharedUser SheetId SheetIdMap UndoInfo Users Authors Comment CommentList CommentPr Comments IntProperty
 PhoneticPr PhoneticRun RElt RPrElt Rst CellAlignment CellStyle Dxf Dxfs NumFmt NumFmts TableStyle
 TableStyleElement TableStyles Cell'''.split())
assert len(target)==43
groups=('AG_RevData','AG_AutoFormat')
special=('ST_DxfId','ST_RefA')
groupRefs={k:set() for k in groups+special}
for name,node in types.items():
 for el in node:
  if el.get('ref') in groups:groupRefs[el.get('ref')].add(name)
  if el.get('type') in special:groupRefs[el.get('type')].add(name+'@'+el.get('name'))
found={k:set() for k in groupRefs}
variants=[];rows={};defaults={};enums={};changes={};extra=[]
def check(root,t,label,valid=True,isoValid=None):
 xml=E.tostring(root,encoding='unicode')
 if isoValid is None:isoValid=valid
 row=rows.setdefault(t,dict(valid=0,invalid=0,isoValid=0,isoInvalid=0,locations=[]))
 assert schema.validate(root)==valid,(t,label,str(schema.error_log))
 issue=next(edition.iter_errors(xml,use_defaults=False),None)
 assert (issue is None)==isoValid,(t,label,str(issue)[:900])
 row['valid' if valid else 'invalid']+=1
 row['isoValid' if isoValid else 'isoInvalid']+=1
 variants.append([path,t,label,xml,valid])
 if isoValid!=valid:extra.append([t,label,valid,isoValid])

def attributes(root,node,t,attrs):
 saved=dict(node.attrib)
 def restore():node.attrib.clear();node.attrib.update(saved)
 for k,a in attrs.items():
  if a.get('use')!='required':node.attrib.pop(attribute(k),None)
 defaults[t]={k:a.get('default') for k,a in attrs.items() if a.get('default')!=None}
 check(root,t,'no optional attrs')
 restore()
 values={'xsd:boolean':'true','xsd:unsignedByte':'255','xsd:int':'-5','xsd:unsignedInt':'1',
  's:ST_Xstring':'Example','s:ST_Guid':'{343F2C0C-E8EC-41A5-94A1-80D98FE7DD8C}',
  'ST_RefA':'$A$1','ST_Ref':'A1:B2','ST_CellRef':'A1','ST_Sqref':'A1 B2','ST_TextRotation':'90',
  'ST_FontId':'0','ST_NumFmtId':'1','ST_DxfId':'0','ST_CellStyleXfId':'0'}
 for k,a in attrs.items():
  if attribute(k) not in node.attrib:
   node.set(attribute(k),values.get(typ(a)) or enum(typ(a))[0])
 check(root,t,'explicit attrs')
 restore()
 bad={'xsd:boolean':'on','xsd:unsignedInt':'4294967296','xsd:unsignedByte':'256','xsd:int':'-2147483649',
  's:ST_Guid':'bad','xsd:dateTime':'2026-02-29T09:00:00Z','ST_NumFmtId':'-1','ST_FontId':'-1',
  'ST_DxfId':'-1','ST_CellStyleXfId':'4294967296'}
 for k,a in attrs.items():
  name=attribute(k);kind=typ(a)
  if a.get('use')=='required':
   del node.attrib[name];check(root,t,'missing @'+k,False);restore()
  if kind in bad or enum(kind):
   node.set(name,bad.get(kind,'unknown'));check(root,t,'invalid @'+k,False);restore()
  if kind=='ST_TextRotation':
   for i in [0,1,89,90,91,179,180,181,254,255,256]:
    node.set(name,str(i));check(root,t,'rotation '+str(i),i<=180 or i==255)
   restore()
  elif enum(kind):
   enums.setdefault(kind,{})[t+'@'+k]=enum(kind)
   for v in enum(kind):
    node.set(name,v);check(root,t,k+'='+v)
   restore()

def references(root,node,t,location):
 for g in groups:
  if t not in groupRefs[g] or t in found[g]:continue
  found[g].add(t)
  attributes(root,node,g,names(g))
  rows[g]['locations'].append(location)
 for k,a in names(t).items():
  g=typ(a)
  name=t+'@'+k
  if g not in special or name in found[g]:continue
  found[g].add(name)
  saved=dict(node.attrib)
  values=[('0',True),('4294967295',True),('-1',False),('4294967296',False),('1.0',False)] if g=='ST_DxfId' else [
    ('A1',True),('$A$1',True),('D1:D30',True),('bad',True)]
  for value,valid in values:
   node.set(k,value)
   check(root,g,name+'='+value,valid)
  node.attrib.clear();node.attrib.update(saved)
  rows[g]['locations'].append(location+'@'+k)

def structure(root,node,t,rules):
 old=node.text;node.text='unexpected text'
 check(root,t,'text',False);node.text=old
 node.set('unknown','1');check(root,t,'attribute',False);del node.attrib['unknown']
 if not rules:return
 model=next(e for e in types[t] if e.tag in (xs+'choice',xs+'sequence'))
 choice=model.tag==xs+'choice'
 cells=list(node)
 optional=[e.get('minOccurs')=='0' for e in rules.values()]
 empty=model.get('minOccurs')=='0' or (any(optional) if choice else all(optional))
 del node[:];check(root,t,'empty',empty);node.extend(cells)
 if len(node)>1 and local(node[0])!=local(node[-1]):
  last=node[-1];node.insert(0,last);check(root,t,'order',choice);node.append(last)
 done=set()
 for child in cells:
  k=local(child)
  if k in done:continue
  done.add(k)
  rule=rules[k]
  cap=(model if choice else rule).get('maxOccurs','1')
  copy=deepcopy(child)
  node.insert(node.index(child),copy);check(root,t,'repeat '+k,cap!='1');node.remove(copy)
  if not choice and rule.get('minOccurs')!='0' and len(node.findall(sml+k))==1:
   i=node.index(child);node.remove(child);check(root,t,'omit '+k,False);node.insert(i,child)
  if cap=='256':
   for n in [256,257]:
    del node[:];node.extend(deepcopy(child) for _ in range(n));check(root,t,'count '+str(n),n<=256)
   del node[:];node.extend(cells)
 if 'extLst' in rules and not node.findall(sml+'extLst'):
  tail=E.SubElement(node,sml+'extLst');check(root,t,'extension last')
  if cells:node.insert(0,tail);check(root,t,'extension first',False)
  node.remove(tail)
 if t=='CT_CommentPr':
  for key in ['colHidden','rowHidden','uiObject']:
   node.set(key,'true');check(root,t,'2026 '+key,False,True);del node.attrib[key]
 if t=='CT_CellAlignment':
  node.set('readingOrder','false');check(root,t,'2026 invalid default authored as text',False);del node.attrib['readingOrder']

seen=set();usedSites=set()
def walk(root,node,t,location):
 if t not in types:return
 rules=children(t)
 references(root,node,t,location)
 if t in target and (t,location) not in seen:
  first=t not in rows
  seen.add((t,location))
  check(root,t,'host '+location)
  rows[t]['locations'].append(location)
  E.SubElement(node,sml+'unknownChild');check(root,t,'invalid child '+location,False);del node[-1]
  if first:
   attributes(root,node,t,names(t))
   structure(root,node,t,rules)
  elif t in ['CT_Cell','CT_IntProperty','CT_CellAlignment','CT_NumFmt']:
   attributes(root,node,t,names(t))
 for child in node:
  k=local(child)
  if child.tag==sml+k and k in rules:
   usedSites.add((t,k,rules[k].get('type')))
   walk(root,child,rules[k].get('type'),location+'/'+k)

for label,path,xml in json.load(sys.stdin):
 root=E.fromstring(xml.encode(),parser)
 check(root,'part/'+local(root),label)
 if label=='walk':
  usedSites.add(('',local(root),types[local(root)].get('type')))
  walk(root,root,types[local(root)].get('type'),local(root))
# CT_Macrosheet was never bound to a global element in the old schemas.
# Probe its phoneticPr slot alone with the unchanged declaration.
assert 'CT_Macrosheet' not in updated
assert not any(e.get('type')=='CT_Macrosheet' for e in source.getroot().iter())
wrapper=E.fromstring(('<xs:schema xmlns:xs="'+xs[1:-1]+'" xmlns:s="'+ns+'" targetNamespace="'+ns+'">'+
 '<xs:include schemaLocation="'+old.resolve().as_uri()+'"/><xs:element name="probe" type="s:CT_Macrosheet"/></xs:schema>').encode(),parser)
probe=E.XMLSchema(wrapper)
macro=[]
def probeMacro(label,valid,attrs=None,count=1,first=False):
 root=E.Element(sml+'probe',nsmap={None:ns})
 if not first:E.SubElement(root,sml+'sheetData')
 for _ in range(count):E.SubElement(root,sml+'phoneticPr',**(attrs or {}))
 if first:E.SubElement(root,sml+'sheetData')
 assert probe.validate(root)==valid,(label,str(probe.error_log))
 macro.append([label,valid])
probeMacro('absent',True,count=0)
probeMacro('defaults',True,{'fontId':'0'})
probeMacro('missing fontId',False)
probeMacro('out of order',False,{'fontId':'0'},first=True)
probeMacro('duplicate',False,{'fontId':'0'},count=2)
for k in ['alignment','type']:
 for v in enum(typ(names('CT_PhoneticPr')[k])):
  probeMacro(k+'='+v,True,{'fontId':'0',k:v})
 probeMacro(k+'=unknown',False,{'fontId':'0',k:'unknown'})

# Check all direct declarations, not just a token match in one part.
usedSites.add(('CT_Macrosheet','phoneticPr','CT_PhoneticPr'))
requiredSites={(name,rule.get('name'),rule.get('type')) for name,node in types.items()
 for rule in node.iterdescendants(xs+'element') if rule.get('type') in target}
requiredSites.update(('',name,node.get('type')) for name,node in types.items()
 if node.tag==xs+'element' and node.get('type') in target)
assert requiredSites<=usedSites,requiredSites-usedSites
for t in ('ST_FormulaExpression ST_RevisionAction ST_rwColActionType ST_PhoneticAlignment ST_PhoneticType '
          'ST_TextHAlign ST_TextVAlign ST_HorizontalAlignment ST_TableStyleType ST_VerticalAlignment').split():
 fields={name+'@'+a.get('name') for name,node in types.items()
  for a in node if a.get('type')==t}
 assert fields and fields==set(enums[t]),(t,fields,enums.get(t))
assert {name for name,node in types.items() for a in node if a.get('type')=='ST_TextRotation'}=={'CT_CellAlignment'}
assert types['ST_RefA'].find(xs+'restriction').get('base')=='xsd:string'
assert not target-set(rows),target-set(rows)
assert groupRefs==found,{k:groupRefs[k]-found[k] for k in groupRefs}
for t in sorted(target):
 for key,a in names(t).items():
  oldDefault=a.get('default')
  newDefault=next(n.get('default') for n in updated[t] if (n.get('name')or n.get('ref'))==key)
  if oldDefault!=newDefault:changes[t+'@'+key]=[oldDefault,newDefault]
for key in ['colHidden','rowHidden','uiObject']:
 assert key not in names('CT_CommentPr')
 assert next(n for n in updated['CT_CommentPr'] if n.get('name')==key).get('default')=='false'
assert len(changes)==10,changes
assert len(extra)==3,extra
assert len(found['ST_DxfId'])==14
out=dict(ecma=hashlib.sha256(old.read_bytes()).hexdigest(),iso=hashlib.sha256(new.read_bytes()).hexdigest(),
 legacyMacroProbe=macro,directSites=sorted(requiredSites),
 diagnostics=diagnostics,hosts=rows,defaults=defaults,enumFields=enums,changedDefaults=changes,
 commentDifferences=extra,references={k:sorted(v) for k,v in found.items()})
print(json.dumps([out,variants],ensure_ascii=False))
