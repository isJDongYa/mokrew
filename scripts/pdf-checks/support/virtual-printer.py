# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Capture app-printed PDFs in two temporary loopback-only IPP queues."""
import http.server
import struct
import sys
from pathlib import Path


QUEUES = {
    'mokrew_virtual_alpha': 'mokrew virtual Alpha',
    'mokrew_virtual_bravo': 'mokrew virtual Bravo',
}
DIRECTORY = Path(sys.argv[1]).resolve()
PAGES = (Path(__file__).with_name('virtual-printer.ppd')).read_bytes()
GET_PRINTERS = 0x4002
GET_DEFAULT = 0x4001
PRINTER_ATTRIBUTES = 0x0B
PRINT_JOB, VALIDATE_JOB, CREATE_JOB, SEND_DOCUMENT, JOB_ATTRIBUTES, GET_JOBS = (2, 4, 5, 6, 9, 10)


def attribute(tag, name, value):
    name = name.encode()
    if isinstance(value, str):
        value = value.encode()
    elif isinstance(value, int):
        value = struct.pack('!I', value)
    return struct.pack('!BH', tag, len(name)) + name + struct.pack('!H', len(value)) + value


class IppRegistry(http.server.BaseHTTPRequestHandler):
    protocol_version = 'HTTP/1.1'

    def send_bytes(self, mime, data):
        self.send_response(200)
        self.send_header('Content-Type', mime)
        self.send_header('Content-Length', str(len(data)))
        self.send_header('Connection', 'close')
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        if self.path not in {f'/printers/{name}.ppd' for name in QUEUES}:
            self.send_error(404)
            return
        self.send_bytes('application/vnd.cups-ppd', PAGES)

    def read_ipp_request(self):
        if self.headers.get('Transfer-Encoding') != 'chunked':
            return self.rfile.read(int(self.headers.get('Content-Length', 0)))
        data = bytearray()
        while size := int(self.rfile.readline(), 16):
            data.extend(self.rfile.read(size))
            self.rfile.readline()
        self.rfile.readline()
        return bytes(data)

    def do_POST(self):
        if self.client_address[0] != '127.0.0.1':
            self.send_error(403)
            return
        data = self.read_ipp_request()
        if len(data) < 8:
            self.send_error(400)
            return
        operation = int.from_bytes(data[2:4], 'big')
        server = f'ipp://127.0.0.1:{self.server.server_port}'
        payload = b'\x01' + attribute(0x47, 'attributes-charset', 'utf-8') + attribute(0x48, 'attributes-natural-language', 'en')
        destination = next((name for name in QUEUES if self.path == f'/printers/{name}'), None)
        if operation in (GET_PRINTERS, GET_DEFAULT, PRINTER_ATTRIBUTES):
            for name, label in QUEUES.items():
                if operation == PRINTER_ATTRIBUTES and destination != name and name.encode() not in data:
                    continue
                payload += b'\x04' + attribute(0x42, 'printer-name', name) + attribute(0x41, 'printer-info', label)
                payload += attribute(0x45, 'printer-uri-supported', f'{server}/printers/{name}')
                payload += attribute(0x41, 'printer-make-and-model', 'mokrew loopback test device')
                payload += attribute(0x23, 'printer-state', 3) + attribute(0x22, 'printer-is-accepting-jobs', b'\x01')
                payload += attribute(0x21, 'printer-type', 0) + attribute(0x44, 'printer-state-reasons', 'none')
                if operation == GET_DEFAULT:
                    break
        if operation in (PRINT_JOB, CREATE_JOB, SEND_DOCUMENT, JOB_ATTRIBUTES):
            payload += b'\x02' + attribute(0x21, 'job-id', 801) + attribute(0x45, 'job-uri', f'{server}/jobs/801')
            payload += attribute(0x23, 'job-state', 9)
        if operation in (PRINT_JOB, SEND_DOCUMENT) and destination:
            offset = data.find(b'%PDF-')
            if offset >= 0:
                temporary = DIRECTORY / (destination + '.tmp')
                with temporary.open('xb') as stream:
                    stream.write(data[offset:])
                temporary.replace(DIRECTORY / (destination + '.pdf'))
        supported = (GET_PRINTERS, GET_DEFAULT, PRINTER_ATTRIBUTES, PRINT_JOB, VALIDATE_JOB,
                     CREATE_JOB, SEND_DOCUMENT, JOB_ATTRIBUTES, GET_JOBS)
        status = b'\x00\x00' if operation in supported else b'\x05\x01'
        self.send_bytes('application/ipp', data[:2] + status + data[4:8] + payload + b'\x03')


DIRECTORY.mkdir(parents=True, exist_ok=True)
if any(DIRECTORY.iterdir()):
    raise ValueError('Use an empty directory for the isolated print test.')
with http.server.ThreadingHTTPServer(('127.0.0.1', 0), IppRegistry) as registry:
    (DIRECTORY / 'port').write_text(str(registry.server_port))
    registry.serve_forever()
