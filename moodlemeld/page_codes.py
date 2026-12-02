"""Plain-text identifiers for the small Data Matrix on submission pages."""

import re


def compact_page_id(batch: str, sid: int, file_number: int, page_number: int) -> str | None:
    # Pairs of decimal digits occupy one Data Matrix codeword. Zero-based
    # student and page numbers let the last student and page fit the same box.
    if not (1 <= sid <= 1000 and 1 <= file_number <= 9 and 1 <= page_number <= 100):
        return None
    return f"MM2{int(batch, 16):020d}{sid - 1:03d}{file_number}{page_number - 1:02d}"


def read_compact_page_id(payload: bytes) -> list | None:
    match = re.fullmatch(rb"MM2([0-9]{20})([0-9]{3})([1-9])([0-9]{2})", payload)
    if not match:
        return None
    batch, student, file_number, page = map(int, match.groups())
    if batch >= 1 << 64:
        return None
    return ["MM1", f"{batch:016x}", student + 1, "page", file_number, page + 1]
