"""纯 Python 读取旧版二进制 .ppt 的幻灯片文本。

该模块仅在 LibreOffice/PowerPoint 无界面转换不可用时使用。
它不启动 Office、不访问桌面，也不执行鼠标或键盘操作。
"""

from __future__ import annotations

import re
import struct
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterator


CFB_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")
FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
MAXREGSECT = 0xFFFFFFFA

RT_DOCUMENT = 1000
RT_SLIDE = 1006
RT_PP_DRAWING = 1033
RT_TEXT_HEADER = 3999
RT_TEXT_CHARS = 4000
RT_TEXT_BYTES = 4008
RT_LEGACY_TEXT_CHARS = 4026


def u16(data: bytes, offset: int) -> int:
    return struct.unpack_from("<H", data, offset)[0]


def u32(data: bytes, offset: int) -> int:
    return struct.unpack_from("<I", data, offset)[0]


def u64(data: bytes, offset: int) -> int:
    return struct.unpack_from("<Q", data, offset)[0]


@dataclass
class DirectoryEntry:
    name: str
    object_type: int
    start_sector: int
    size: int


class CompoundFile:
    """小型的 Compound File Binary 读取器，只负责打开 OLE 流。"""

    def __init__(self, path: Path):
        self.path = path
        self.data = path.read_bytes()
        if len(self.data) < 512 or self.data[:8] != CFB_SIGNATURE:
            raise ValueError("不是有效的旧版 OLE/PPT 文件")
        self.sector_size = 1 << u16(self.data, 30)
        self.mini_sector_size = 1 << u16(self.data, 32)
        self.mini_cutoff = u32(self.data, 56)
        self.first_directory_sector = u32(self.data, 48)
        self.first_mini_fat_sector = u32(self.data, 60)
        self.mini_fat_sector_count = u32(self.data, 64)
        self.first_difat_sector = u32(self.data, 68)
        self.difat_sector_count = u32(self.data, 72)
        self.fat_sector_ids = self._read_difat()
        self.fat = self._read_fat()
        self.entries = self._read_directory()
        self.entry_by_name = {entry.name.casefold(): entry for entry in self.entries}
        self.root_entry = next(
            (entry for entry in self.entries if entry.object_type == 5),
            None,
        )
        self._mini_stream: bytes | None = None
        self._mini_fat: list[int] | None = None

    def _sector(self, sector_id: int) -> bytes:
        offset = (sector_id + 1) * self.sector_size
        end = offset + self.sector_size
        if offset < 0 or end > len(self.data):
            raise ValueError(f"OLE 扇区越界：{sector_id}")
        return self.data[offset:end]

    def _read_difat(self) -> list[int]:
        sector_ids: list[int] = []
        for offset in range(76, 512, 4):
            sector_id = u32(self.data, offset)
            if sector_id <= MAXREGSECT:
                sector_ids.append(sector_id)
        next_sector = self.first_difat_sector
        seen: set[int] = set()
        for _ in range(self.difat_sector_count):
            if next_sector > MAXREGSECT or next_sector in seen:
                break
            seen.add(next_sector)
            sector = self._sector(next_sector)
            entries = self.sector_size // 4
            for index in range(entries - 1):
                sector_id = u32(sector, index * 4)
                if sector_id <= MAXREGSECT:
                    sector_ids.append(sector_id)
            next_sector = u32(sector, (entries - 1) * 4)
        return sector_ids

    def _read_fat(self) -> list[int]:
        fat_entries: list[int] = []
        for sector_id in self.fat_sector_ids:
            sector = self._sector(sector_id)
            fat_entries.extend(
                struct.unpack_from(f"<{self.sector_size // 4}I", sector, 0)
            )
        return fat_entries

    def _chain(self, start_sector: int, table: list[int], limit: int | None = None) -> list[int]:
        chain: list[int] = []
        seen: set[int] = set()
        sector_id = start_sector
        while sector_id <= MAXREGSECT:
            if sector_id in seen:
                raise ValueError("OLE 扇区链存在循环")
            seen.add(sector_id)
            chain.append(sector_id)
            if limit is not None and len(chain) >= limit:
                break
            if sector_id >= len(table):
                break
            sector_id = table[sector_id]
        return chain

    def _read_normal_stream(self, start_sector: int, size: int | None = None) -> bytes:
        limit = None if size is None else max(1, (size + self.sector_size - 1) // self.sector_size)
        chunks = [self._sector(sector_id) for sector_id in self._chain(start_sector, self.fat, limit)]
        data = b"".join(chunks)
        return data if size is None else data[:size]

    def _read_directory(self) -> list[DirectoryEntry]:
        directory_data = self._read_normal_stream(self.first_directory_sector)
        entries: list[DirectoryEntry] = []
        for offset in range(0, len(directory_data), 128):
            entry = directory_data[offset : offset + 128]
            if len(entry) < 128:
                break
            name_length = u16(entry, 64)
            if name_length < 2 or name_length > 64:
                continue
            name_bytes = entry[: name_length - 2]
            name = name_bytes.decode("utf-16le", errors="replace")
            object_type = entry[66]
            start_sector = u32(entry, 116)
            size = u64(entry, 120)
            entries.append(
                DirectoryEntry(
                    name=name,
                    object_type=object_type,
                    start_sector=start_sector,
                    size=size,
                )
            )
        return entries

    def _ensure_mini_stream(self) -> None:
        if self._mini_stream is not None:
            return
        if self.root_entry is None:
            raise ValueError("OLE 根目录缺失")
        self._mini_stream = self._read_normal_stream(
            self.root_entry.start_sector,
            self.root_entry.size,
        )
        mini_fat_data = (
            self._read_normal_stream(self.first_mini_fat_sector)
            if self.first_mini_fat_sector <= MAXREGSECT
            else b""
        )
        self._mini_fat = list(
            struct.unpack_from(
                f"<{len(mini_fat_data) // 4}I",
                mini_fat_data,
                0,
            )
        )

    def _read_mini_stream(self, start_sector: int, size: int) -> bytes:
        self._ensure_mini_stream()
        assert self._mini_stream is not None
        assert self._mini_fat is not None
        chunks: list[bytes] = []
        sector_id = start_sector
        seen: set[int] = set()
        while sector_id <= MAXREGSECT:
            if sector_id in seen:
                raise ValueError("OLE 迷你扇区链存在循环")
            seen.add(sector_id)
            offset = sector_id * self.mini_sector_size
            chunks.append(self._mini_stream[offset : offset + self.mini_sector_size])
            if sector_id >= len(self._mini_fat):
                break
            sector_id = self._mini_fat[sector_id]
        return b"".join(chunks)[:size]

    def read_stream(self, name: str) -> bytes:
        entry = self.entry_by_name.get(name.casefold())
        if entry is None:
            raise KeyError(f"OLE 流不存在：{name}")
        if entry.size < self.mini_cutoff:
            return self._read_mini_stream(entry.start_sector, entry.size)
        return self._read_normal_stream(entry.start_sector, entry.size)


def iter_record_positions(
    data: bytes,
    start: int = 0,
    end: int | None = None,
) -> Iterator[tuple[int, int, int, int, int, bytes]]:
    """遍历记录，并返回 body 的实际起止偏移。"""
    end = len(data) if end is None else min(end, len(data))
    offset = start
    while offset + 8 <= end:
        version_instance = u16(data, offset)
        rec_type = u16(data, offset + 2)
        rec_len = u32(data, offset + 4)
        body_start = offset + 8
        body_end = body_start + rec_len
        if body_end > end:
            break
        yield (
            version_instance & 0x000F,
            rec_type,
            rec_len,
            body_start,
            body_end,
            data[body_start:body_end],
        )
        offset = body_end


def iter_records(
    data: bytes,
    start: int = 0,
    end: int | None = None,
) -> Iterator[tuple[int, int, int, bytes]]:
    """遍历 PowerPoint 二进制记录，返回 recVer、recType、recLen、body。"""
    for version, rec_type, rec_len, _, _, body in iter_record_positions(data, start, end):
        yield version, rec_type, rec_len, body


def clean_text(value: str) -> str:
    value = value.replace("\x0b", "\n").replace("\r", "\n").replace("\x00", "")
    value = re.sub(r"[\x01-\x08\x0c\x0e-\x1f]", " ", value)
    value = re.sub(r"[ \t]+\n", "\n", value)
    value = re.sub(r"\n{3,}", "\n\n", value)
    return value.strip()


def meaningful_text(value: str) -> bool:
    cleaned = clean_text(value)
    compact = re.sub(r"\s+", "", cleaned)
    if len(compact) < 1:
        return False
    if not re.search(r"[A-Za-z0-9\u4e00-\u9fff]", cleaned):
        return False
    printable = sum(1 for char in compact if char.isprintable())
    return printable / len(compact) >= 0.75


def decode_text_bytes(body: bytes) -> str:
    candidates: list[str] = []
    for encoding in ("utf-8", "gb18030", "cp936", "cp1252", "latin1"):
        try:
            value = body.decode(encoding)
        except UnicodeDecodeError:
            continue
        if meaningful_text(value):
            candidates.append(value)
    if not candidates:
        return ""
    return max(candidates, key=lambda value: (len(re.findall(r"[\u4e00-\u9fff]", value)), len(value)))


def decode_text_chars(body: bytes) -> str:
    if len(body) % 2:
        body = body[:-1]
    try:
        value = body.decode("utf-16le", errors="replace")
    except Exception:
        return ""
    return value if meaningful_text(value) else ""


def collect_slide_text(
    data: bytes,
    start: int,
    end: int,
    *,
    depth: int = 0,
) -> list[str]:
    texts: list[str] = []
    if depth > 40:
        return texts
    for version, rec_type, rec_len, body_start, body_end, body in iter_record_positions(
        data, start, end
    ):
        if rec_type == RT_TEXT_CHARS:
            value = decode_text_chars(body)
            if value:
                texts.append(value)
        elif rec_type == RT_TEXT_BYTES:
            value = decode_text_bytes(body)
            if value:
                texts.append(value)
        elif rec_type == RT_LEGACY_TEXT_CHARS:
            # PPDrawing files produced by several Office versions store
            # Unicode text directly in record type 4026.
            value = decode_text_chars(body)
            if value:
                texts.append(value)
        if rec_type == RT_PP_DRAWING and rec_len >= 12:
            # PPDrawing starts with a short record followed by a 4-byte
            # drawing-group id. The OfficeArt records begin at offset 12.
            texts.extend(
                collect_slide_text(
                    body,
                    12,
                    len(body),
                    depth=depth + 1,
                )
            )
            continue
        if version == 0x0F and rec_len:
            texts.extend(
                collect_slide_text(
                    data,
                    body_start,
                    body_end,
                    depth=depth + 1,
                )
            )
    return texts


def find_slides(
    data: bytes,
    start: int = 0,
    end: int | None = None,
    *,
    depth: int = 0,
) -> list[list[str]]:
    end = len(data) if end is None else end
    slides: list[list[str]] = []
    if depth > 50:
        return slides
    for version, rec_type, rec_len, body_start, body_end, body in iter_record_positions(
        data, start, end
    ):
        if rec_type == RT_SLIDE:
            texts = collect_slide_text(data, body_start, body_end)
            slides.append(texts)
        elif version == 0x0F and rec_len:
            slides.extend(
                find_slides(
                    data,
                    body_start,
                    body_end,
                    depth=depth + 1,
                )
            )
    return slides


def normalize_slide_texts(raw_texts: list[str]) -> list[str]:
    output: list[str] = []
    seen: set[str] = set()
    for raw in raw_texts:
        for paragraph in clean_text(raw).split("\n"):
            text = re.sub(r"\s+", " ", paragraph).strip()
            if not text or text in seen:
                continue
            if re.fullmatch(r"(?:幻灯片|Slide)\s*\d+", text, re.IGNORECASE):
                continue
            if re.fullmatch(r"_*PPT\d+_*", text, re.IGNORECASE):
                continue
            if re.fullmatch(r"(?:单击|点击).*(?:标题|文本).*", text):
                continue
            if re.fullmatch(r"Click to edit.*", text, re.IGNORECASE):
                continue
            seen.add(text)
            output.append(text)
    return output


def extract_legacy_ppt(input_path: Path) -> dict[str, Any]:
    compound = CompoundFile(input_path)
    stream = compound.read_stream("PowerPoint Document")
    raw_slides = find_slides(stream)
    slides: list[dict[str, Any]] = []
    for index, raw_texts in enumerate(raw_slides, start=1):
        paragraphs = normalize_slide_texts(raw_texts)
        text = "\n".join(paragraphs)
        if not text:
            continue
        title = next(
            (
                paragraph
                for paragraph in paragraphs
                if len(paragraph) >= 2
                and not re.fullmatch(r"[\d\s.,:;+\-/%()]+", paragraph)
            ),
            paragraphs[0],
        )
        slides.append(
            {
                "slide": len(slides) + 1,
                "title": title,
                "text_blocks": [
                    {
                        "shape_name": "旧版 PPT 文本记录",
                        "shape_type": "LEGACY_TEXT_ATOM",
                        "placeholder_type": "",
                        "alt_text": "",
                        "x": 0,
                        "y": 0,
                        "width": 0,
                        "height": 0,
                        "paragraphs": [
                            {"text": paragraph, "level": 0, "alignment": None}
                            for paragraph in paragraphs
                        ],
                        "text": text,
                    }
                ],
                "tables": [],
                "charts": [],
                "images": [],
                "other_shapes": [],
                "xml_only_text": [],
                "notes": "",
                "stats": {
                    "text_characters": len(re.sub(r"\s+", "", text)),
                    "text_block_count": 1,
                    "table_count": 0,
                    "chart_count": 0,
                    "image_count": 0,
                },
                "visual_review_required": True,
                "visual_review_reasons": [
                    "旧版 .ppt 使用纯文本回退，图片、图表和精确版式无法由该回退完整还原"
                ],
            }
        )
    if not slides:
        raise RuntimeError("旧版 .ppt 中未解析到可识别的幻灯片文本")
    return {
        "slides": slides,
        "stream_count": len(compound.entries),
        "legacy_slide_containers": len(raw_slides),
    }
