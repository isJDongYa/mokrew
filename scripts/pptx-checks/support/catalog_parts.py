"""Keep catalog identities and validator archives stable across native imports."""
import sys
from pathlib import Path
from declaration_cases import DECLARATIONS, SOURCES
from schema_archives import Schemas, schema_directory
from typed_hosts import Annexes, digest, read, write


def run(plan, verify):
    mode = sys.argv[1]
    assets, fixtures, out, installed, alternate = map(Path, sys.argv[2:])
    profiles = {family: Schemas(installed, alternate, family) for family in 'ST'}
    inputs = {name: digest((assets / name).read_bytes()) for name in [DECLARATIONS, SOURCES]}
    inputs.update({key: value for profile in profiles.values() for key, value in profile.archives.items()})
    if mode == 'plan':
        write(out / 'schemas.json', inputs)
    else:
        assert read(out / 'schemas.json') == inputs
    with schema_directory(profiles) as folder:
        {'plan': plan, 'verify': verify}[mode](assets, Annexes(folder), fixtures, out)
