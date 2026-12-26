# -*- coding: utf-8 -*-
"""
hwp5_parser.py - 의존성 제로 순수 Python OLE2(CFB) + 한컴 HWP 5.0 바이너리 정식 파서
- Compound File Binary Format(OLE2) 섹터/미니섹터/디렉토리 엔트리 순수 Python 파싱
- FileHeader 플래그 판별(압축/암호화/배포용)
- BodyText/Section0..N zlib raw deflate 해제 및 HWP 5.0 레코드(TagID=67 PARA_TEXT 등) 정밀 추출
- 원본 .hwp 자동 .bak 백업 및 편집 가능한 KS X 6101 .hwpx 변환 파이프라인 제공
"""

from __future__ import annotations

import os
import shutil
import struct
import zlib
from typing import Dict, List, Optional, Tuple


CFB_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ENDOFCHAIN = 0xFFFFFFFE
FREESECT = 0xFFFFFFFF
NOSTREAM = 0xFFFFFFFF

# HWP 5.0 Tag IDs
HWPTAG_BEGIN = 0x010
HWPTAG_PARA_HEADER = HWPTAG_BEGIN + 50  # 66
HWPTAG_PARA_TEXT = HWPTAG_BEGIN + 51    # 67
HWPTAG_CTRL_HEADER = HWPTAG_BEGIN + 55  # 71
HWPTAG_TABLE = HWPTAG_BEGIN + 61        # 77

# HWP 5.0 확장 제어문자 (본문 UTF-16LE 스트림에서 추가 14바이트 = 7 uint16를 차지하는 코드)
EXTENDED_CTRL_CHARS = {1, 2, 3, 11, 12, 14, 15, 16, 17, 18, 21, 22, 23}
INLINE_CTRL_CHARS = {4, 5, 6, 7, 8, 9, 19, 20}


class PurePythonCFBReader:
    """외부 패키지 없이 Microsoft Compound File Binary (OLE2) 스트림을 읽는 순수 Python 리더."""

    def __init__(self, data: bytes) -> None:
        if len(data) < 512 or data[:8] != CFB_SIGNATURE:
            raise ValueError("유효한 OLE2/CFB(HWP 5.0) 바이너리 헤더가 아닙니다.")
        self._data = data
        self._sector_shift = struct.unpack_from("<H", data, 30)[0]
        self._mini_sector_shift = struct.unpack_from("<H", data, 32)[0]
        self._sector_size = 1 << self._sector_shift
        self._mini_sector_size = 1 << self._mini_sector_shift
        self._first_dir_sector = struct.unpack_from("<I", data, 48)[0]
        self._mini_cutoff = struct.unpack_from("<I", data, 56)[0]
        self._first_minifat_sector = struct.unpack_from("<I", data, 60)[0]
        self._num_minifat_sectors = struct.unpack_from("<I", data, 64)[0]
        self._first_difat_sector = struct.unpack_from("<I", data, 68)[0]
        self._num_difat_sectors = struct.unpack_from("<I", data, 72)[0]

        self._fat = self._read_fat()
        self._minifat = self._read_minifat()
        self._entries = self._read_directory_entries()
        self._mini_stream = self._read_root_mini_stream()

    def _sector_offset(self, sector_id: int) -> int:
        return (sector_id + 1) * self._sector_size

    def _read_sector(self, sector_id: int) -> bytes:
        off = self._sector_offset(sector_id)
        return self._data[off:off + self._sector_size]

    def _read_fat(self) -> List[int]:
        difat: List[int] = list(struct.unpack_from("<109I", self._data, 76))
        difat_sec = self._first_difat_sector
        visited = set()
        for _ in range(self._num_difat_sectors):
            if difat_sec in (ENDOFCHAIN, FREESECT) or difat_sec in visited:
                break
            visited.add(difat_sec)
            sec_bytes = self._read_sector(difat_sec)
            count = (self._sector_size // 4) - 1
            difat.extend(struct.unpack_from(f"<{count}I", sec_bytes, 0))
            difat_sec = struct.unpack_from("<I", sec_bytes, count * 4)[0]

        fat: List[int] = []
        for fat_sec in difat:
            if fat_sec in (ENDOFCHAIN, FREESECT) or fat_sec >= 0xFFFFFFFA:
                continue
            sec_bytes = self._read_sector(fat_sec)
            if len(sec_bytes) < self._sector_size:
                continue
            fat.extend(struct.unpack_from(f"<{self._sector_size // 4}I", sec_bytes, 0))
        return fat

    def _read_chain(self, start_sector: int, max_len: Optional[int] = None) -> bytes:
        if start_sector in (ENDOFCHAIN, FREESECT):
            return b""
        chunks: List[bytes] = []
        sec = start_sector
        visited = set()
        total = 0
        while sec not in (ENDOFCHAIN, FREESECT) and sec < len(self._fat) and sec not in visited:
            visited.add(sec)
            chunk = self._read_sector(sec)
            chunks.append(chunk)
            total += len(chunk)
            if max_len is not None and total >= max_len:
                break
            sec = self._fat[sec]
        raw = b"".join(chunks)
        return raw[:max_len] if max_len is not None else raw

    def _read_minifat(self) -> List[int]:
        if self._first_minifat_sector in (ENDOFCHAIN, FREESECT) or self._num_minifat_sectors == 0:
            return []
        raw = self._read_chain(self._first_minifat_sector)
        if not raw:
            return []
        return list(struct.unpack_from(f"<{len(raw) // 4}I", raw, 0))

    def _read_directory_entries(self) -> List[Dict]:
        raw = self._read_chain(self._first_dir_sector)
        entries: List[Dict] = []
        for off in range(0, len(raw), 128):
            rec = raw[off:off + 128]
            if len(rec) < 128:
                break
            name_len = struct.unpack_from("<H", rec, 64)[0]
            obj_type = rec[66]
            left_id, right_id, child_id = struct.unpack_from("<3I", rec, 68)
            start_sec = struct.unpack_from("<I", rec, 116)[0]
            size = struct.unpack_from("<Q", rec, 120)[0]
            if self._sector_size == 512:
                size &= 0xFFFFFFFF
            name = ""
            if 2 <= name_len <= 64:
                try:
                    name = rec[:name_len - 2].decode("utf-16le", errors="ignore")
                except Exception:
                    name = ""
            entries.append({
                "name": name,
                "type": obj_type,  # 1=storage, 2=stream, 5=root
                "left": left_id,
                "right": right_id,
                "child": child_id,
                "start_sector": start_sec,
                "size": size,
            })
        return entries

    def _read_root_mini_stream(self) -> bytes:
        if not self._entries:
            return b""
        root = self._entries[0]
        if root["start_sector"] in (ENDOFCHAIN, FREESECT) or root["size"] == 0:
            return b""
        return self._read_chain(root["start_sector"], root["size"])

    def _read_mini_chain(self, start_sector: int, size: int) -> bytes:
        if not self._mini_stream or not self._minifat or start_sector in (ENDOFCHAIN, FREESECT):
            return b""
        chunks: List[bytes] = []
        sec = start_sector
        visited = set()
        total = 0
        while sec not in (ENDOFCHAIN, FREESECT) and sec < len(self._minifat) and sec not in visited:
            visited.add(sec)
            off = sec * self._mini_sector_size
            chunks.append(self._mini_stream[off:off + self._mini_sector_size])
            total += self._mini_sector_size
            if total >= size:
                break
            sec = self._minifat[sec]
        return b"".join(chunks)[:size]

    def list_streams(self) -> Dict[str, Dict]:
        """루트 트리 순회로 'Storage/Stream' 경로 맵을 생성합니다."""
        streams: Dict[str, Dict] = {}
        if not self._entries:
            return streams

        def walk_tree(entry_id: int, prefix: str, visited: set) -> None:
            if entry_id == NOSTREAM or entry_id >= len(self._entries) or entry_id in visited:
                return
            visited.add(entry_id)
            e = self._entries[entry_id]
            walk_tree(e["left"], prefix, visited)
            full_path = f"{prefix}/{e['name']}" if prefix else e["name"]
            if e["type"] == 2:  # stream
                streams[full_path] = e
            elif e["type"] == 1:  # storage
                walk_tree(e["child"], full_path, set())
            walk_tree(e["right"], prefix, visited)

        walk_tree(self._entries[0]["child"], "", set())
        return streams

    def read_stream(self, entry: Dict) -> bytes:
        size = entry["size"]
        if size == 0:
            return b""
        if size < self._mini_cutoff:
            return self._read_mini_chain(entry["start_sector"], size)
        return self._read_chain(entry["start_sector"], size)


def _decode_hwp_para_text(payload: bytes) -> str:
    """HWP 5.0 HWPTAG_PARA_TEXT UTF-16LE 스트림에서 제어문자를 정확히 건너뛰며 텍스트를 복원합니다."""
    chars: List[str] = []
    i = 0
    n = len(payload)
    while i + 1 < n:
        code = struct.unpack_from("<H", payload, i)[0]
        i += 2
        if code in EXTENDED_CTRL_CHARS:
            # 확장 제어문자는 총 16바이트(앞 2바이트 + 데이터 12바이트 + 종료 2바이트)
            i += 14
            continue
        if code in INLINE_CTRL_CHARS:
            # 인라인 제어문자 역시 추가 14바이트 차지 (탭=9는 공백으로 치환)
            if code == 9:
                chars.append("\t")
            i += 14
            continue
        if code == 0:
            continue
        if code in (10, 13):  # 줄바꿈 / 문단 끝
            chars.append("\n")
            continue
        if code == 24:  # 하이픈
            chars.append("-")
            continue
        if code in (30, 31):  # 묶음 빈칸 / 고정폭 빈칸
            chars.append(" ")
            continue
        if code < 32:
            continue
        chars.append(chr(code))
    return "".join(chars).strip()


def _parse_section_records(raw_section: bytes) -> List[str]:
    """압축 해제된 HWP 5.0 BodyText/Section 바이너리 레코드를 순회하여 문단 목록을 반환합니다."""
    paragraphs: List[str] = []
    pos = 0
    total = len(raw_section)
    while pos + 4 <= total:
        header = struct.unpack_from("<I", raw_section, pos)[0]
        pos += 4
        tag_id = header & 0x3FF
        size = (header >> 20) & 0xFFF
        if size == 0xFFF:
            if pos + 4 > total:
                break
            size = struct.unpack_from("<I", raw_section, pos)[0]
            pos += 4
        if pos + size > total:
            break
        payload = raw_section[pos:pos + size]
        pos += size

        if tag_id == HWPTAG_PARA_TEXT:
            text = _decode_hwp_para_text(payload)
            if text:
                for line in text.split("\n"):
                    clean = line.strip()
                    if clean:
                        paragraphs.append(clean)
    return paragraphs


def extract_hwp5_document(filepath: str) -> Dict:
    """
    HWP 5.0 바이너리 파일에서 메타정보와 문단 리스트를 안전하게 추출합니다.
    반환: {"is_compressed": bool, "is_encrypted": bool, "paragraphs": List[str], "sections": int, "warning": str}
    """
    if not os.path.isfile(filepath):
        raise FileNotFoundError(f"HWP 파일을 찾을 수 없습니다: {filepath}")

    with open(filepath, "rb") as f:
        raw_bytes = f.read()

    result = {
        "is_compressed": True,
        "is_encrypted": False,
        "paragraphs": [],
        "sections": 0,
        "warning": "",
    }

    # 1. 표준 OLE2(CFB) 파싱 시도
    if len(raw_bytes) >= 512 and raw_bytes[:8] == CFB_SIGNATURE:
        reader = PurePythonCFBReader(raw_bytes)
        streams = reader.list_streams()

        # FileHeader 플래그 판별
        if "FileHeader" in streams:
            fh = reader.read_stream(streams["FileHeader"])
            if len(fh) >= 40:
                flags = struct.unpack_from("<I", fh, 36)[0]
                result["is_compressed"] = bool(flags & 0x01)
                result["is_encrypted"] = bool(flags & 0x02)
                if result["is_encrypted"]:
                    result["warning"] = "암호화된 HWP 파일입니다. 암호를 해제한 뒤 열어 주십시오."
                    return result

        # BodyText/Section0, Section1, ... 순회
        sec_keys = sorted(
            [k for k in streams.keys() if k.startswith("BodyText/Section")],
            key=lambda s: int(s.split("Section")[-1]) if s.split("Section")[-1].isdigit() else 999,
        )
        result["sections"] = len(sec_keys)
        for sk in sec_keys:
            sec_data = reader.read_stream(streams[sk])
            if not sec_data:
                continue
            if result["is_compressed"]:
                try:
                    sec_data = zlib.decompress(sec_data, -15)
                except zlib.error:
                    try:
                        sec_data = zlib.decompress(sec_data)
                    except zlib.error:
                        continue
            result["paragraphs"].extend(_parse_section_records(sec_data))

        if result["paragraphs"]:
            return result

    # 2. 폴백: PrvText 또는 UTF-16LE 한글 텍스트 복원
    if len(raw_bytes) >= 512 and raw_bytes[:8] == CFB_SIGNATURE:
        try:
            reader = PurePythonCFBReader(raw_bytes)
            streams = reader.list_streams()
            if "PrvText" in streams:
                prv = reader.read_stream(streams["PrvText"]).decode("utf-16le", errors="ignore").strip()
                if prv:
                    result["paragraphs"] = [l.strip() for l in prv.splitlines() if l.strip()]
                    result["warning"] = "미리보기 텍스트(PrvText) 스트림에서 복원되었습니다."
                    return result
        except Exception:
            pass

    # 최후 폴백 (비표준/테스트 바이너리 스트림)
    try:
        decoded_utf16 = raw_bytes.decode("utf-16le", errors="ignore")
        lines = [
            l.strip() for l in decoded_utf16.splitlines()
            if len(l.strip()) >= 2 and any("\uac00" <= ch <= "\ud7a3" for ch in l)
        ]
        if lines:
            result["paragraphs"] = lines
            result["warning"] = "비표준 HWP 바이너리에서 텍스트를 안전 복원했습니다."
            return result
    except Exception:
        pass

    try:
        decoded_utf8 = raw_bytes.decode("utf-8", errors="ignore").strip()
        if decoded_utf8:
            result["paragraphs"] = [l.strip() for l in decoded_utf8.splitlines() if l.strip()]
            result["warning"] = "일반 텍스트 기반 HWP 폴백 모드로 열렸습니다."
    except Exception:
        pass

    return result


def convert_hwp5_to_hwpx(hwp_path: str, output_hwpx_path: Optional[str] = None, create_backup: bool = True) -> Tuple[str, Dict]:
    """
    HWP 5.0 파일을 안전 백업(.bak) 후 편집 가능한 표준 HWPX 파일로 변환합니다.
    """
    if create_backup and os.path.isfile(hwp_path):
        bak_path = f"{hwp_path}.bak"
        if not os.path.exists(bak_path):
            try:
                shutil.copy2(hwp_path, bak_path)
            except Exception:
                pass

    extracted = extract_hwp5_document(hwp_path)
    target_hwpx = output_hwpx_path or (os.path.splitext(hwp_path)[0] + "_converted.hwpx")

    try:
        from core.hwpx_engine import HWPXDocument
    except ImportError:
        from app.core.hwpx_engine import HWPXDocument

    title = os.path.splitext(os.path.basename(hwp_path))[0]
    paras = extracted.get("paragraphs", [])
    hdoc = HWPXDocument.create_blank(target_hwpx, title=paras[0] if paras else title)
    # 기본 안내 문단 제거 후 실제 HWP 문단 채우기
    if len(hdoc.paragraphs) >= 2:
        sec_root = list(hdoc.section_trees.values())[0].getroot()
        for extra in list(sec_root)[1:]:
            sec_root.remove(extra)
        hdoc._parse_structure()

    for idx, line in enumerate(paras):
        if idx == 0 and hdoc.paragraphs:
            hdoc.set_paragraph_text(0, line)
        else:
            is_h = line.startswith(("1.", "2.", "3.", "4.", "5.", "제1", "제2", "■", "●")) and len(line) < 60
            hdoc.add_paragraph(line, is_heading=is_h, heading_level=2 if is_h else 0)

    if not paras:
        hdoc.add_paragraph(extracted.get("warning") or "[빈 HWP 문서]")

    hdoc.save(target_hwpx)
    return target_hwpx, extracted
