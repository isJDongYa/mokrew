# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
import json
import sys
from pathlib import Path
from pyhanko.pdf_utils.crypt.pubkey import SimpleEnvelopeKeyDecrypter
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import copy_into_new_writer

source, target = map(Path, sys.argv[1:3])
certs, case = Path(sys.argv[3]), sys.argv[4]
with source.open("rb") as stream:
    reader = PdfFileReader(stream)
    if case == "F190":
        from pyhanko.sign.general import load_cert_from_pemder
        from pyhanko.sign.validation import validate_pdf_signature
        from pyhanko_certvalidator import ValidationContext
        status = reader.decrypt("synthetic-v002-signed-mac-owner")
        trust = ValidationContext(trust_roots=[load_cert_from_pemder(certs / "alina.crt")])
        signature = validate_pdf_signature(reader.embedded_signatures[0], signer_validation_context=trust)
        assert signature.intact and signature.valid and signature.trusted
    else:
        recipient = sys.argv[5] if case == "two-recipients" else "alina"
        assert recipient in ("alina", "bruno")
        identity = SimpleEnvelopeKeyDecrypter.load_pkcs12(certs / f"{recipient}.p12", b"synthetic-only-85")
        status = reader.decrypt_pubkey(identity)
    if case in ("F190", "F191"):
        assert status.mac_status.name == "SUCCESSFUL"
        if sys.argv[5]:
            assert reader.trailer["/Info"]["/Title"] == sys.argv[5]
    else:
        assert status.status.name == "USER"
    result = {"status": status.status.name}
    if case in ("F203", "F204"):
        names = reader.root["/Names"]["/EmbeddedFiles"]["/Names"]
        spec, = [names[i+1].get_object() for i in range(0, len(names), 2) if names[i] == "signal-readings.csv"]
        result.update(csv=spec["/EF"]["/UF"].data.decode("utf-8"), description=spec["/Desc"])
    with target.open('wb') as output:
        options = {'stream_xrefs': False} if case in ('F190', 'F191') else {}
        copy_into_new_writer(reader, options).write(output)
    print(json.dumps(result))
