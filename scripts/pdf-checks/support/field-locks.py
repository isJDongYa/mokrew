# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
from importlib.metadata import version
import json
import logging
from pathlib import Path
import sys

from pyhanko.keys import load_certs_from_pemder
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.sign.validation import validate_pdf_signature
from pyhanko.sign.validation.settings import KeyUsageConstraints
from pyhanko_certvalidator import ValidationContext

root_path, source, reopened, forbidden = map(Path, sys.argv[1:])
roots = list(load_certs_from_pemder([str(root_path)]))
assert len(roots) == 2
logging.getLogger('pyhanko.sign.diff_analysis.policies').setLevel(logging.CRITICAL)
local_usage = KeyUsageConstraints(key_usage={'digital_signature'})

def audit(path):
    rows = {}
    with path.open('rb') as stream:
        document = PdfFileReader(stream)
        for signature in document.embedded_signatures:
            status = validate_pdf_signature(signature, key_usage_settings=local_usage,
                signer_validation_context=ValidationContext(trust_roots=roots, allow_fetching=False))
            rows[signature.field_name] = dict(valid=status.valid, trusted=status.trusted, policy=status.docmdp_ok,
                coverage=status.coverage.name, modification=status.modification_level.name)
            if signature.fieldmdp is not None:
                rows[signature.field_name]['lockedFields'] = signature.fieldmdp.fields
    return rows

checks = {name: audit(path) for name, path in [('original', source), ('reopened', reopened), ('forbidden', forbidden)]}
for group in checks.values():
    assert all(row['valid'] and row['trusted'] for row in group.values()), group
    assert group['LeadApproval']['lockedFields'] == ['Release.Seal', 'Release.Account']
assert checks['original']['LeadApproval']['coverage'] == 'ENTIRE_FILE'
assert checks['original']['LeadApproval']['policy'] is True
assert checks['reopened']['LeadApproval']['coverage'] == 'ENTIRE_REVISION'
assert checks['reopened']['LeadApproval']['policy'] is True
assert checks['reopened']['LeadApproval']['modification'] == 'FORM_FILLING'
assert checks['reopened']['DispatchApproval']['coverage'] == 'ENTIRE_FILE'
assert checks['reopened']['DispatchApproval']['policy'] is True
assert checks['forbidden']['LeadApproval']['coverage'] == 'ENTIRE_REVISION'
assert checks['forbidden']['LeadApproval']['policy'] is False
assert checks['forbidden']['LeadApproval']['modification'] == 'OTHER'
print(json.dumps({'version': version('pyhanko'), 'checks': checks}, indent=2))
