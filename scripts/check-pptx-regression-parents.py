"""Replay only the suites with diagnostics, against a historical checkout and its locked build."""
from concurrent.futures import ThreadPoolExecutor
from json import loads
from pathlib import Path
from sys import argv
import os
import subprocess

archive,sample,design,output = map(Path,argv[1:5])
def group(path):
    parts=path.split('/')
    return 'legacy' if parts[0]=='legacy' else parts[1]

groups=sorted({group(row['path']) for row in loads((archive/'output.json').read_text()) if row.get('errors')})
def launch(suite):
    target=output/suite
    parent=target/'parents'
    parent.mkdir(parents=True,exist_ok=True)
    (parent/'parents.jsonl').unlink(missing_ok=True)
    snapshot=archive/'snap'
    command=['node','--import',str(Path(__file__).with_name('pptx-regression-parent-trace.mjs').resolve())]
    if suite=='legacy':
        # Only tests producing the archived diagnostic artifacts. Some other tests in
        # this historical snapshot refer to obsolete command contracts.
        pattern='^PPTX-E(127|128|135|15[789]|160|162|16[567]|18[79]|19[0178]|23[789]|24[0-4]|26[4-8]) '
        command.extend(['--test-name-pattern='+pattern,'scripts/check-document-checklists.mjs',str(sample)])
    else:
        command.append('scripts/check-pptx-'+suite+'.mjs')
        command.append(str(sample if suite=='ast-io' else sample/'__echoink_document_fixtures__/pptx'))
        if suite=='source-inspection':
            command.append(str(design))
    command.append(str(target))
    with (target/'test.log').open('w') as stream:
        result=subprocess.run(command,cwd=snapshot,stdout=stream,stderr=subprocess.STDOUT,timeout=720,env={
          **os.environ, 'MOKREW_PPTX_PARENT_TRACE': str(parent),'MOKREW_TEST1_DIR':str(sample),
          'MOKREW_DOCUMENT_TREE': str(snapshot/'dist/tree'),
        })
    print(suite,result.returncode,flush=True)
    return result.returncode
with ThreadPoolExecutor(3) as workers:
    assert not any(list(workers.map(launch,argv[5:] or groups)))
