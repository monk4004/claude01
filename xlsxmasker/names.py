"""결과 파일 이름 만들기.

맥은 한글 파일명을 자모가 분리된 형태(NFD)로 넘기는 경우가 있어, 그대로 쓰면
Windows에서 'ㅁㅕㅇㄷㅏㄴ'처럼 보인다. 결과 파일명은 항상 NFC로 맞추고,
Windows에서 쓸 수 없는 문자와 예약 이름도 피한다.
"""
from __future__ import annotations

import re
import unicodedata
from pathlib import Path

_BAD = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)),
             *(f"LPT{i}" for i in range(1, 10))}
_MAX_STEM = 150


def nfc(text: str) -> str:
    return unicodedata.normalize("NFC", text)


def safe_stem(filename: str, fallback: str = "파일") -> str:
    """업로드된 파일 이름에서 확장자를 뺀, Windows에서 안전한 NFC 이름."""
    name = nfc(filename or "")
    name = re.split(r"[\\/]", name)[-1]          # 브라우저가 경로째 보내는 경우
    stem = name.rsplit(".", 1)[0] if "." in name.lstrip(".") else name
    stem = _BAD.sub("_", stem).strip().rstrip(". ")
    if stem.split(".")[0].upper() in _RESERVED:
        stem = "_" + stem
    return stem[:_MAX_STEM] or fallback


def out_filename(filename: str, suffix: str, ext: str = ".xlsx") -> str:
    return f"{safe_stem(filename)}_{suffix}{ext}"


def out_path(src: Path, suffix: str, ext: str = ".xlsx") -> Path:
    """명령줄용: 원본과 같은 폴더에 NFC 이름으로."""
    return src.with_name(out_filename(src.name, suffix, ext))
