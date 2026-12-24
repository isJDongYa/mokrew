# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independently read the two collection structures and their embedded images."""
import sys

import pikepdf


def pixel(thumb):
    assert thumb.is_indirect
    return pikepdf.PdfImage(thumb).as_pil_image().getpixel((4, 4))


with pikepdf.open(sys.argv[1]) as source, pikepdf.open(sys.argv[2]) as saved:
    if "/AF" in source.Root:
        first, other = saved.Root.AF
        assert first.CI.is_indirect
        assert str(first.CI.Station) == "北码头" and float(first.CI.Priority) == 9.25
        assert str(first.CI.Inspected) == "D:20260205"
        assert str(first.CI.Lot.P) == "B-" and str(first.CI.Lot.D) == "8"
        assert str(first.CI.Internal) == "draft"
        assert first.EF.F.read_bytes() == source.Root.AF[0].EF.F.read_bytes()
        assert pixel(first.Thumb) == (41, 133, 97)
        assert pixel(other.Thumb) == (33, 71, 121)
    else:
        original = source.Root.Collection.Folders.Child
        left = saved.Root.Collection.Folders.Child
        right = left.Next
        file = saved.Root.Names.EmbeddedFiles.Names[1]
        assert not left.CI.is_indirect and str(left.CI.Team) == "近岸小组"
        assert str(left.CI.Private) == "ignored" and int(left.CI.Reading) == 11
        assert str(right.CI.Team) == "Crew two"
        assert file.get("/Thumb") is None
        assert pixel(original.Thumb) == (12, 110, 95)
        assert pixel(left.Thumb) == (215, 59, 119)
        assert pixel(right.Thumb) == (12, 110, 95)
