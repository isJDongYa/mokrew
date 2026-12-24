# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Wrap a single encoded strip in a TIFF directory for independent decoding."""
import io
import struct
import sys

from PIL import Image, features

assert features.check_codec("libtiff")
width, height, compression = map(int, sys.argv[1:])
strip = sys.stdin.buffer.read()
shorts = {258: 1, 259: compression, 262: 0, 266: 1, 277: 1, 284: 1}
longs = {256: width, 257: height, 278: height, 279: len(strip)}
if compression == 3:
    longs[292] = 0
count = len(shorts) + len(longs) + 1
longs[273] = 8 + 2 + 12 * count + 4
directory = bytearray(struct.pack("<2sHIH", b"II", 42, 8, count))
for tag, value in sorted({**longs, **shorts}.items()):
    directory += struct.pack("<HHII", tag, 3 if tag in shorts else 4, 1, value)
directory += bytes(4)
assert len(directory) == longs[273]
with Image.open(io.BytesIO(directory + strip)) as image:
    image.load()
    assert image.size == (width, height)
    sys.stdout.buffer.write(image.tobytes())
