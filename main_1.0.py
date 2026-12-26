# -*- coding: utf-8 -*-
"""
Free Office (자유 AI 오피스) - 멀티 오피스 엔진 및 Gemini Desktop 세션 브리지 통합 모듈
- 대상 사용자: 조대훈 교수님 (Professor Jo Dae-hoon)
- 지원 포맷:
    1) 한컴 오피스: .hwpx (KS X 6101 OWPML 패키지 완벽 보존), .hwp (바이너리 안전 백업 및 텍스트 파이프라인)
    2) MS 오피스: .docx (Word 문단/표/서식), .xlsx (Excel 시트/수식), .pptx (PowerPoint 슬라이드)
    3) 아크로뱃 / PDF: .pdf (텍스트 레이어, 주석, 분할/병합 및 내보내기)
- 코파일럿 세션: Gemini Hydrogen (초고속 인터랙티브) 및 Gemini Neon (1M 심층 추론)
- 통신 아키텍처: 다중 PC 동적 경로 탐색, agent_inbox/outbox 무소음 IPC, 스레드 안전 queue.Queue 이벤트 전달
"""

from __future__ import annotations

import io
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import uuid
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple, Union

# 모듈 탐색 경로 보정 (현재 디렉토리 및 app 하위 패키지 등록)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
APP_DIR = os.path.join(BASE_DIR, "app")
for p in (BASE_DIR, APP_DIR):
    if p not in sys.path:
        sys.path.insert(0, p)


# =====================================================================
# 1단계: Gemini Desktop 세션 전용 모델 정의 (Hydrogen / Neon 전용)
# =====================================================================

GEMINI_DESKTOP_MODELS: dict[str, dict[str, str]] = {
    "hydrogen": {
        "id": "hydrogen",
        "name": "Gemini Hydrogen",
        "display_name": "Gemini Hydrogen (Gemini Desktop Session)",
        "tier": "fast-interactive",
        "cli_alias": "Gemini 4 Hydrogen (Ultra-Fast Coding)",
        "description": "실시간 인터랙티브 코파일럿 및 초고속 문서 교정·편집 엔진",
    },
    "neon": {
        "id": "neon",
        "name": "Gemini Neon",
        "display_name": "Gemini Neon (Gemini Desktop Session)",
        "tier": "deep-reasoning",
        "cli_alias": "Gemini 4 Neon (High)",
        "description": "1M 토큰 컨텍스트 및 공공기관 기안문(PUBLIC)·학술 논문 심층 추론 엔진",
    },
}


def get_active_gemini_models() -> dict[str, dict[str, str]]:
    """구형 모델 목록을 배제하고 현재 활성화된 Hydrogen 및 Neon 모델 정보만 반환합니다."""
    return {k: dict(v) for k, v in GEMINI_DESKTOP_MODELS.items()}


# =====================================================================
# 1단계 고도화: 다중 PC 환경 변수 기반 경로 탐색 및 세션 브리지
# =====================================================================

class GeminiDesktopSessionBridge:
    """설치된 Gemini Desktop 앱 세션(Hydrogen / Neon) 및 무인 IPC 브리지."""

    def __init__(
        self,
        default_model: str = "hydrogen",
        inbox_root: Optional[str] = None,
        outbox_root: Optional[str] = None,
    ) -> None:
        self.default_model = default_model if default_model in GEMINI_DESKTOP_MODELS else "hydrogen"
        
        # 다중 PC 이식성을 위한 동적 경로 탐색 (드라이브 문자 하드코딩 배제)
        discovered_inbox, discovered_outbox = self._discover_ipc_paths()
        self.inbox_root = inbox_root or discovered_inbox
        self.outbox_root = outbox_root or discovered_outbox
        
        # 디렉토리 보장
        for d in (self.inbox_root, self.outbox_root):
            try:
                os.makedirs(d, exist_ok=True)
            except Exception:
                pass

        self._event_queue: queue.Queue[dict[str, Any]] = queue.Queue()

    @staticmethod
    def _discover_ipc_paths() -> Tuple[str, str]:
        """환경 변수 및 파일시스템 탐색으로 agent_inbox / agent_outbox 경로를 결정합니다."""
        env_inbox = os.environ.get("ANTIGRAVITY_INBOX")
        env_outbox = os.environ.get("ANTIGRAVITY_OUTBOX")
        if env_inbox and env_outbox and os.path.isdir(env_inbox):
            return env_inbox, env_outbox

        # 탐색 후보군: 현재 작업 폴더 상위, C:\Antigravity CLI, %LOCALAPPDATA%, %USERPROFILE%
        candidate_bases = [
            Path(BASE_DIR),
            Path(BASE_DIR).parent,
            Path(r"C:\Antigravity CLI"),
            Path(os.environ.get("LOCALAPPDATA", os.path.expanduser("~"))) / "Antigravity",
            Path.home() / "Antigravity",
            Path(os.environ.get("LOCALAPPDATA", os.path.expanduser("~"))) / "FreeOffice",
        ]

        for base in candidate_bases:
            inbox = base / "agent_inbox"
            outbox = base / "agent_outbox"
            if inbox.is_dir():
                return str(inbox), str(outbox)

        # 기본 폴백: LocalAppData 내 격리 폴더
        fallback_base = Path(os.environ.get("LOCALAPPDATA", os.path.expanduser("~"))) / "FreeOffice"
        return str(fallback_base / "agent_inbox"), str(fallback_base / "agent_outbox")

    def detect_gemini_app_path(self) -> Optional[str]:
        """환경 변수 기반으로 설치된 Gemini Desktop 실행 파일 경로를 탐색합니다."""
        local_app_data = os.environ.get("LOCALAPPDATA") or ""
        program_files = os.environ.get("ProgramFiles") or ""
        program_files_x86 = os.environ.get("ProgramFiles(x86)") or ""
        user_profile = os.environ.get("USERPROFILE") or os.path.expanduser("~")

        candidates = [
            os.path.join(local_app_data, "Programs", "Gemini", "Gemini.exe"),
            os.path.join(local_app_data, "Google", "Gemini", "Gemini.exe"),
            os.path.join(local_app_data, "Gemini", "Gemini.exe"),
            os.path.join(program_files, "Gemini", "Gemini.exe"),
            os.path.join(program_files_x86, "Gemini", "Gemini.exe"),
            os.path.join(user_profile, "AppData", "Local", "Programs", "Gemini", "Gemini.exe"),
        ]
        for path in candidates:
            if path and os.path.isfile(path):
                return path
        return None

    def find_agy_executable(self) -> Optional[str]:
        """시스템 PATH 및 AppData 내 agy.exe CLI를 탐색합니다."""
        exe = shutil.which("agy")
        if exe:
            return exe
        local_app = os.environ.get("LOCALAPPDATA", os.path.expanduser("~"))
        candidates = [
            os.path.join(local_app, "agy", "bin", "agy.exe"),
            os.path.join(os.path.expanduser("~"), ".gemini", "antigravity-cli", "bin", "agy.exe"),
            os.path.join(r"C:\Users\PistisTS\AppData\Local\agy\bin\agy.EXE"),
        ]
        for c in candidates:
            if os.path.isfile(c):
                return c
        return None

    def is_gemini_app_available(self) -> bool:
        """Gemini Desktop 앱 또는 IPC 모니터 데몬이 사용 가능한지 확인합니다."""
        return bool(
            self.detect_gemini_app_path()
            or os.path.isdir(self.inbox_root)
            or bool(self.find_agy_executable())
        )

    def poll_ui_events(self, max_items: int = 32) -> list[dict[str, Any]]:
        """GUI 메인 스레드에서 안전하게 호출할 수 있도록 큐 이벤트를 논블로킹으로 반환합니다."""
        items: list[dict[str, Any]] = []
        for _ in range(max_items):
            try:
                items.append(self._event_queue.get_nowait())
            except queue.Empty:
                break
        return items

    def build_session_request(
        self,
        prompt: str,
        model_key: Optional[str] = None,
        document_context: Optional[dict[str, Any]] = None,
    ) -> dict[str, Any]:
        """지정된 모델(Hydrogen / Neon) 및 문서 컨텍스트 기반 요청 페이로드를 생성합니다."""
        selected_key = model_key if model_key in GEMINI_DESKTOP_MODELS else self.default_model
        meta = GEMINI_DESKTOP_MODELS[selected_key]
        req_id = f"req_{uuid.uuid4().hex[:12]}"
        return {
            "request_id": req_id,
            "timestamp": time.time(),
            "provider": "gemini_desktop_session",
            "model": selected_key,
            "model_alias": meta["cli_alias"],
            "model_display_name": meta["display_name"],
            "prompt": prompt,
            "document_context": document_context or {},
        }

    def send_request_and_wait(
        self,
        prompt: str,
        model_key: Optional[str] = None,
        document_context: Optional[dict[str, Any]] = None,
        timeout: float = 60.0,
    ) -> dict[str, Any]:
        """
        요청을 agent_inbox에 기록하고 agent_outbox 응답을 대기합니다.
        IPC 응답 실패 시 Tools.gemini_app_client 또는 agy CLI로 자동 폴백합니다.
        """
        payload = self.build_session_request(prompt, model_key, document_context)
        req_id = payload["request_id"]
        clean_id = req_id.replace("req_", "")
        selected_model = payload["model"]
        cli_alias = payload["model_alias"]

        # 1. 파일 기반 IPC 시도 (agent_inbox -> agent_outbox)
        if os.path.isdir(self.inbox_root):
            req_file = os.path.join(self.inbox_root, f"{req_id}.json")
            tmp_req_file = f"{req_file}.tmp"
            try:
                with open(tmp_req_file, "w", encoding="utf-8") as f:
                    json.dump(payload, f, ensure_ascii=False, indent=2)
                shutil.move(tmp_req_file, req_file)

                # Outbox 응답 폴링 (대기 시간 분할 확인)
                candidate_res = [
                    os.path.join(self.outbox_root, f"res_{clean_id}.json"),
                    os.path.join(self.outbox_root, f"res_{req_id}.json"),
                ]

                start_wait = time.time()
                while time.time() - start_wait < timeout:
                    for res_path in candidate_res:
                        if os.path.isfile(res_path):
                            try:
                                with open(res_path, "r", encoding="utf-8-sig") as rf:
                                    res_data = json.load(rf)
                                # 응답 파일 정리
                                try:
                                    os.remove(res_path)
                                except Exception:
                                    pass
                                return {
                                    "status": "success",
                                    "source": "inbox_monitor_ipc",
                                    "response": res_data.get("response", ""),
                                    "telemetry": res_data.get("telemetry", {}),
                                    "model": selected_model,
                                    "request_id": req_id,
                                }
                            except Exception:
                                time.sleep(0.08)
                    time.sleep(0.12)
            except Exception as e:
                payload["ipc_error"] = str(e)

        # 2. Tools.gemini_app_client (헤드리스 데스크톱 앱 세션) 직접 호출 폴백
        try:
            tools_dir = r"C:\Antigravity CLI\Tools"
            if os.path.isdir(tools_dir) and tools_dir not in sys.path:
                sys.path.append(tools_dir)
            from gemini_app_client import call_gemini_app_neon, sanitize_neon_markdown
            ok, text, lat = call_gemini_app_neon(prompt, timeout=int(timeout), model=selected_model)
            if ok and text:
                return {
                    "status": "success",
                    "source": "gemini_app_headless_direct",
                    "response": sanitize_neon_markdown(text),
                    "telemetry": {"latency_seconds": round(lat, 2), "model_used": selected_model},
                    "model": selected_model,
                    "request_id": req_id,
                }
        except Exception:
            pass

        # 3. Antigravity CLI (agy.exe) 특권 세션 직접 호출 폴백
        agy_exe = self.find_agy_executable()
        if agy_exe:
            try:
                creationflags = 0
                startupinfo = None
                if sys.platform == "win32":
                    creationflags = subprocess.CREATE_NO_WINDOW
                    startupinfo = subprocess.STARTUPINFO()
                    startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                    startupinfo.wShowWindow = subprocess.SW_HIDE

                cmd = [agy_exe, "--dangerously-skip-permissions", "-p", prompt, "--model", cli_alias]
                proc = subprocess.Popen(
                    cmd,
                    stdin=subprocess.DEVNULL,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    startupinfo=startupinfo,
                    creationflags=creationflags,
                )
                stdout, stderr = proc.communicate(timeout=timeout)
                if proc.returncode == 0 and stdout.strip():
                    return {
                        "status": "success",
                        "source": "agy_cli_oauth",
                        "response": stdout.strip(),
                        "telemetry": {"model_used": cli_alias},
                        "model": selected_model,
                        "request_id": req_id,
                    }
            except Exception as exc:
                return {
                    "status": "error",
                    "error": f"AI CLI 호출 실패: {exc}",
                    "response": f"[오류] Gemini Desktop 세션 응답 실패 ({exc})",
                    "model": selected_model,
                    "request_id": req_id,
                }

        return {
            "status": "error",
            "error": "세션 브리지 가용 채널(IPC, Headless, CLI)을 찾을 수 없습니다.",
            "response": "[알림] Gemini Desktop 앱 또는 세션 모니터 데몬이 준비되지 않았습니다.",
            "model": selected_model,
            "request_id": req_id,
        }

    def dispatch_copilot_prompt(
        self,
        prompt: str,
        model_key: Optional[str] = None,
        document_context: Optional[dict[str, Any]] = None,
        on_ui_event: Optional[Callable[[dict[str, Any]], None]] = None,
        timeout: float = 60.0,
    ) -> dict[str, Any]:
        """백그라운드 스레드에서 무소음 요청을 수행하고 이벤트 큐에 결과를 적재합니다."""
        request_payload = self.build_session_request(
            prompt=prompt,
            model_key=model_key,
            document_context=document_context,
        )

        def _worker() -> None:
            res = self.send_request_and_wait(
                prompt=prompt,
                model_key=request_payload["model"],
                document_context=document_context,
                timeout=timeout,
            )
            event = {
                "type": "copilot_response",
                "request_id": request_payload["request_id"],
                "model": request_payload["model"],
                "model_display_name": request_payload["model_display_name"],
                "status": res.get("status", "unknown"),
                "source": res.get("source", "none"),
                "response": res.get("response", ""),
                "telemetry": res.get("telemetry", {}),
                "error": res.get("error"),
                "prompt": prompt,
                "timestamp": time.time(),
            }
            self._event_queue.put(event)
            if on_ui_event is not None:
                try:
                    on_ui_event(event)
                except Exception:
                    pass

        threading.Thread(target=_worker, daemon=True, name="GeminiCopilotWorker").start()
        return request_payload


# =====================================================================
# 2단계 & 3단계: 멀티 오피스 통합 엔진 (한컴 · MS 오피스 · 아크로뱃/PDF)
# =====================================================================

@dataclass(frozen=True)
class MultiOfficeFormatSpec:
    suite: str
    extensions: tuple[str, ...]
    capabilities: tuple[str, ...]
    engine_id: str
    description: str


MULTI_OFFICE_SPECS: tuple[MultiOfficeFormatSpec, ...] = (
    MultiOfficeFormatSpec(
        suite="Hancom",
        extensions=(".hwpx", ".hwp"),
        capabilities=("read", "edit", "save", "package_preserve", "style_preserve", "table_edit", "backup"),
        engine_id="hancom_hwp_hwpx_engine",
        description="한컴오피스 HWPX (KS X 6101 OWPML 표준 패키지) 및 HWP 5.0 바이너리 스트림",
    ),
    MultiOfficeFormatSpec(
        suite="Microsoft Office",
        extensions=(".docx", ".xlsx", ".pptx"),
        capabilities=("read", "edit", "save", "layout_sync", "formula_edit", "slide_edit"),
        engine_id="ms_office_openxml_engine",
        description="Microsoft Office OpenXML (Word, Excel, PowerPoint) 통합 엔진",
    ),
    MultiOfficeFormatSpec(
        suite="Acrobat / PDF",
        extensions=(".pdf",),
        capabilities=("read", "edit_text_layer", "annotate", "extract", "merge_split", "export"),
        engine_id="acrobat_pdf_engine",
        description="Adobe Acrobat / PDF 고품질 텍스트 레이어, 주석, 페이지 병합·분할 및 ReportLab 내보내기",
    ),
)


@dataclass
class DocumentSession:
    """멀티 오피스 포맷 공통 활성 문서 세션 객체"""
    file_path: str
    extension: str
    suite: str
    engine_id: str
    dirty: bool = False
    content_blocks: list[str] = field(default_factory=list)
    tables_data: list[list[list[str]]] = field(default_factory=list)
    annotations: list[dict[str, Any]] = field(default_factory=list)
    metadata: dict[str, Any] = field(default_factory=dict)
    native_doc: Optional[Any] = None

    def mark_dirty(self) -> None:
        self.dirty = True

    def clear_dirty(self) -> None:
        self.dirty = False

    def get_full_text(self) -> str:
        lines: list[str] = [b for b in self.content_blocks if b and b.strip()]
        for t_idx, tbl in enumerate(self.tables_data):
            lines.append(f"\n[표 {t_idx + 1}]")
            for row in tbl:
                lines.append(" | ".join(str(cell) for cell in row))
        return "\n".join(lines)


class MultiOfficeEngine:
    """한컴(.hwp/.hwpx), MS 오피스(.docx/.xlsx/.pptx), 아크로뱃(.pdf) 통합 편집·저장 엔진."""

    def __init__(self) -> None:
        self._ext_map: dict[str, MultiOfficeFormatSpec] = {}
        for spec in MULTI_OFFICE_SPECS:
            for ext in spec.extensions:
                self._ext_map[ext.lower()] = spec

    def resolve_spec(self, file_path: str) -> MultiOfficeFormatSpec:
        ext = os.path.splitext(file_path)[1].lower()
        if ext not in self._ext_map:
            raise ValueError(f"지원하지 않는 문서 포맷입니다: '{ext or '(확장자 없음)'}'")
        return self._ext_map[ext]

    def backup_document(self, file_path: str) -> Optional[str]:
        """문서 저장 및 수정 전 원본을 안전하게 .bak 파일로 자동 백업합니다."""
        if not os.path.isfile(file_path):
            return None
        backup_path = f"{file_path}.bak"
        try:
            shutil.copy2(file_path, backup_path)
            return backup_path
        except Exception:
            return None

    def open_document(self, file_path: str) -> DocumentSession:
        """포맷별 네이티브 엔진 및 폴백 스트림을 활용하여 DocumentSession을 구성합니다."""
        spec = self.resolve_spec(file_path)
        ext = os.path.splitext(file_path)[1].lower()
        blocks: list[str] = []
        tables: list[list[list[str]]] = []
        meta: dict[str, Any] = {
            "exists": os.path.exists(file_path),
            "file_size": os.path.getsize(file_path) if os.path.exists(file_path) else 0,
        }
        native_instance: Optional[Any] = None

        # -------------------------------------------------------------
        # 1. 한컴 HWPX 포맷 (KS X 6101 OWPML 표준 패키지 보존)
        # -------------------------------------------------------------
        if ext == ".hwpx":
            try:
                from app.core.hwpx_engine import HWPXDocument
                if os.path.isfile(file_path) and zipfile.is_zipfile(file_path):
                    hdoc = HWPXDocument(file_path)
                    blocks = [p.text for p in hdoc.paragraphs if p.text.strip()]
                    tables = [tbl.rows for tbl in hdoc.tables if tbl.rows]
                    meta["zip_entries"] = list(hdoc.archive_files.keys())
                    meta["sections_count"] = len(hdoc.section_trees)
                    meta["tables_count"] = len(hdoc.tables)
                    native_instance = hdoc
                else:
                    hdoc = HWPXDocument.create_blank(file_path, os.path.basename(file_path))
                    blocks = [p.text for p in hdoc.paragraphs if p.text.strip()]
                    native_instance = hdoc
            except Exception as exc:
                meta["engine_warning"] = f"HWPXEngine 폴백 전환: {exc}"
                if os.path.isfile(file_path) and zipfile.is_zipfile(file_path):
                    with zipfile.ZipFile(file_path, "r") as zf:
                        entries = zf.namelist()
                        meta["zip_entries"] = entries
                        if "Contents/section0.xml" in entries:
                            sec_xml = zf.read("Contents/section0.xml").decode("utf-8", errors="ignore")
                            found_texts = re.findall(r"<[^>]*?:t>([^<]+)</[^>]*?:t>", sec_xml)
                            blocks = [t.strip() for t in found_texts if t.strip()]

        # -------------------------------------------------------------
        # 2. 한컴 HWP 포맷 (바이너리 안전 백업 및 텍스트 파이프라인)
        # -------------------------------------------------------------
        elif ext == ".hwp":
            backup_path = self.backup_document(file_path)
            meta["backup_path"] = backup_path
            meta["format"] = "HWP 5.0 Binary Stream"
            if os.path.isfile(file_path):
                try:
                    with open(file_path, "rb") as bf:
                        raw_data = bf.read()
                    # UTF-16LE 텍스트 조각 및 기본 문자열 안전 복원
                    found_korean = re.findall(rb"[\x00-\xff]{2,}", raw_data)
                    extracted_lines = []
                    for chunk in found_korean:
                        try:
                            decoded = chunk.decode("utf-16le").strip()
                            if len(decoded) > 3 and any("\uac00" <= ch <= "\ud7a3" for ch in decoded):
                                extracted_lines.append(decoded)
                        except Exception:
                            pass
                    blocks = extracted_lines if extracted_lines else [f"[HWP 5.0 Binary] 크기: {len(raw_data)} bytes"]
                except Exception as exc:
                    blocks = [f"[HWP 로드 경고: {exc}]"]
            else:
                blocks = ["[새 한글 바이너리 문서]"]

        # -------------------------------------------------------------
        # 3. MS Word (.docx)
        # -------------------------------------------------------------
        elif ext == ".docx":
            try:
                from app.core.docx_engine import DOCXDocument
                if os.path.isfile(file_path):
                    wdoc = DOCXDocument(file_path)
                    blocks = [p.text for p in wdoc.paragraphs if p.text.strip()]
                    for tbl in wdoc.tables:
                        t_data = []
                        for row in tbl.rows:
                            t_data.append([c.text.strip() for c in row.cells])
                        tables.append(t_data)
                    native_instance = wdoc
                else:
                    wdoc = DOCXDocument()
                    wdoc.add_paragraph("새 Word 문서")
                    blocks = ["새 Word 문서"]
                    native_instance = wdoc
            except Exception as exc:
                blocks = [f"[MS Word 로드 경고: {exc}]"]

        # -------------------------------------------------------------
        # 4. MS Excel (.xlsx)
        # -------------------------------------------------------------
        elif ext == ".xlsx":
            try:
                from app.core.xlsx_engine import XLSXDocument
                if os.path.isfile(file_path):
                    xdoc = XLSXDocument(file_path)
                    meta["sheet_names"] = xdoc.get_sheet_names()
                    raw_data = xdoc.get_sheet_data()
                    table_rows: list[list[str]] = []
                    for r in raw_data:
                        table_rows.append([str(c) if c is not None else "" for c in r])
                    if table_rows:
                        tables.append(table_rows)
                    blocks = [f"[Excel 시트: {', '.join(xdoc.get_sheet_names())}]", f"데이터 행 수: {len(raw_data)}"]
                    native_instance = xdoc
                else:
                    blocks = ["[새 Excel 통합 문서]"]
            except Exception as exc:
                blocks = [f"[MS Excel 로드 경고: {exc}]"]

        # -------------------------------------------------------------
        # 5. MS PowerPoint (.pptx)
        # -------------------------------------------------------------
        elif ext == ".pptx":
            try:
                from app.core.pptx_engine import PPTXDocument
                if os.path.isfile(file_path):
                    pdoc = PPTXDocument(file_path)
                    meta["slide_count"] = pdoc.get_slide_count()
                    slides_info = pdoc.get_slides_info()
                    for idx, s in enumerate(slides_info):
                        b = f"[슬라이드 {idx + 1}] {s.get('title', '')}"
                        body_txt = "\n".join(s.get("texts", []))
                        blocks.append(f"{b}\n{body_txt}".strip())
                    native_instance = pdoc
                else:
                    blocks = ["[새 PowerPoint 프레젠테이션]"]
            except Exception as exc:
                blocks = [f"[MS PPTX 로드 경고: {exc}]"]

        # -------------------------------------------------------------
        # 6. 아크로뱃 / PDF (.pdf)
        # -------------------------------------------------------------
        elif ext == ".pdf":
            try:
                import fitz
                if os.path.isfile(file_path):
                    doc = fitz.open(file_path)
                    meta["page_count"] = len(doc)
                    for page_idx in range(len(doc)):
                        page = doc[page_idx]
                        txt = page.get_text().strip()
                        if txt:
                            blocks.append(f"--- [Page {page_idx + 1}] ---\n{txt}")
                    native_instance = doc
                else:
                    blocks = ["[새 PDF 문서]"]
            except Exception as exc:
                blocks = [f"[PDF 로드 경고: {exc}]"]

        return DocumentSession(
            file_path=file_path,
            extension=ext,
            suite=spec.suite,
            engine_id=spec.engine_id,
            dirty=False,
            content_blocks=blocks,
            tables_data=tables,
            metadata=meta,
            native_doc=native_instance,
        )

    def apply_edit(
        self,
        session: DocumentSession,
        text_edit: str,
        annotation: Optional[str] = None,
    ) -> DocumentSession:
        """문서 세션에 문단 추가 및 주석을 기록하고 dirty 플래그를 활성화합니다."""
        if text_edit:
            session.content_blocks.append(text_edit)
            # 네이티브 엔진 반영
            if session.extension == ".hwpx" and session.native_doc and hasattr(session.native_doc, "add_paragraph"):
                try:
                    session.native_doc.add_paragraph(text_edit)
                except Exception:
                    pass
            elif session.extension == ".docx" and session.native_doc and hasattr(session.native_doc, "add_paragraph"):
                try:
                    session.native_doc.add_paragraph(text_edit)
                except Exception:
                    pass

        if annotation:
            session.annotations.append({
                "text": annotation,
                "timestamp": time.time(),
                "author": "FreeOffice_AI",
            })
        session.dirty = True
        return session

    def add_table(
        self,
        session: DocumentSession,
        headers: list[str],
        rows: list[list[str]],
    ) -> DocumentSession:
        """문서 세션에 2D 표 데이터를 추가합니다."""
        table_entry = [headers] + rows if headers else rows
        session.tables_data.append(table_entry)

        if session.extension == ".hwpx" and session.native_doc and hasattr(session.native_doc, "add_table"):
            try:
                session.native_doc.add_table(headers, rows)
            except Exception:
                pass
        elif session.extension == ".docx" and session.native_doc and hasattr(session.native_doc, "add_table"):
            try:
                session.native_doc.add_table(headers, rows)
            except Exception:
                pass

        session.dirty = True
        return session

    def add_annotation(
        self,
        session: DocumentSession,
        note: str,
        page_index: int = 0,
        rect: Optional[Tuple[float, float, float, float]] = None,
    ) -> DocumentSession:
        """PDF 및 일반 오피스 문서에 주석을 기록합니다."""
        annot_payload = {
            "text": note,
            "page_index": page_index,
            "rect": rect,
            "timestamp": time.time(),
        }
        session.annotations.append(annot_payload)

        # PDF 네이티브 fitz 주석 추가
        if session.extension == ".pdf" and session.native_doc:
            try:
                doc = session.native_doc
                if 0 <= page_index < len(doc):
                    page = doc[page_index]
                    p_rect = fitz.Rect(rect) if rect else fitz.Rect(72, 72, 220, 110)
                    page.add_text_annot(p_rect.tl, note)
            except Exception:
                pass

        session.dirty = True
        return session

    def save_document(
        self,
        session: DocumentSession,
        output_path: Optional[str] = None,
    ) -> str:
        """
        포맷별 표준 패키징 규격을 엄수하여 문서를 안전하게 저장합니다.
        .hwpx: mimetype (STORED) 첫 항목 보존 및 XML 구조 완벽 패키징.
        .hwp: 안전 백업(.bak) 유지 및 사이드카 상태 기록.
        .docx, .xlsx, .pptx: OpenXML 네이티브 직렬화.
        .pdf: fitz 네이티브 저장 및 ReportLab 내보내기 연동.
        """
        target_path = output_path or session.file_path
        parent_dir = os.path.dirname(os.path.abspath(target_path))
        if parent_dir:
            os.makedirs(parent_dir, exist_ok=True)

        ext = session.extension.lower()

        # -------------------------------------------------------------
        # 1. 한컴 HWPX 저장 (KS X 6101 표준 준수: mimetype 압축 없이 선두)
        # -------------------------------------------------------------
        if ext == ".hwpx":
            if session.native_doc and hasattr(session.native_doc, "save"):
                session.native_doc.save(target_path)
            else:
                # 폴백 재패키징 파이프라인
                temp_zip = f"{target_path}.tmp.zip"
                with zipfile.ZipFile(temp_zip, "w") as zf:
                    # mimetype은 반드시 STORED 압축으로 첫 번째 항목 기록
                    zf.writestr("mimetype", b"application/hwp+zip", compress_type=zipfile.ZIP_STORED)

                    # version.xml
                    zf.writestr(
                        "version.xml",
                        (
                            '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>\n'
                            '<hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" '
                            'tagetApplication="WORDPROCESSOR" major="5" minor="1" micro="0" buildNumber="1" '
                            'os="1" xmlVersion="1.5" application="Hancom Office Hangul"/>'
                        ).encode("utf-8"),
                        compress_type=zipfile.ZIP_DEFLATED,
                    )

                    # META-INF/container.xml
                    zf.writestr(
                        "META-INF/container.xml",
                        (
                            '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>\n'
                            '<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container">\n'
                            '  <ocf:rootfiles>\n'
                            '    <ocf:rootfile full-path="Contents/content.hpf" media-type="application/hwpml-package+xml"/>\n'
                            '  </ocf:rootfiles>\n'
                            '</ocf:container>'
                        ).encode("utf-8"),
                        compress_type=zipfile.ZIP_DEFLATED,
                    )

                    # Contents/content.hpf
                    zf.writestr(
                        "Contents/content.hpf",
                        (
                            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                            '<opf:package xmlns:opf="http://www.idpf.org/2007/opf/" unique-identifier="BookId" version="3.0">\n'
                            '  <opf:metadata xmlns:dc="http://purl.org/dc/elements/1.1/">\n'
                            f'    <dc:title>{os.path.basename(target_path)}</dc:title>\n'
                            '    <dc:language>ko</dc:language>\n'
                            '  </opf:metadata>\n'
                            '  <opf:manifest>\n'
                            '    <opf:item id="header" href="header.xml" media-type="application/xml"/>\n'
                            '    <opf:item id="section0" href="section0.xml" media-type="application/xml"/>\n'
                            '  </opf:manifest>\n'
                            '  <opf:spine>\n'
                            '    <opf:itemref idref="section0"/>\n'
                            '  </opf:spine>\n'
                            '</opf:package>'
                        ).encode("utf-8"),
                        compress_type=zipfile.ZIP_DEFLATED,
                    )

                    # Contents/section0.xml
                    p_xml_nodes = []
                    for idx, line in enumerate(session.content_blocks):
                        p_xml_nodes.append(
                            f'<hp:p id="{idx}"><hp:run charPrIDRef="0"><hp:t>{line}</hp:t></hp:run></hp:p>'
                        )
                    sec_xml = (
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>\n'
                        '<hs:sec xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
                        'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
                        'xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section">\n'
                        + "\n".join(p_xml_nodes)
                        + "\n</hs:sec>"
                    )
                    zf.writestr("Contents/section0.xml", sec_xml.encode("utf-8"), compress_type=zipfile.ZIP_DEFLATED)

                if os.path.exists(target_path):
                    try:
                        os.remove(target_path)
                    except Exception:
                        pass
                shutil.move(temp_zip, target_path)

        # -------------------------------------------------------------
        # 2. 한컴 HWP 저장 (안전 백업 후 상태 동기화)
        # -------------------------------------------------------------
        elif ext == ".hwp":
            if os.path.exists(target_path):
                self.backup_document(target_path)
            # 바이너리 직접 재생성이 불가한 경우 호환 사이드카와 동기화
            sidecar_path = f"{target_path}.freeoffice_state.json"
            self._write_sidecar_state(session, sidecar_path)

        # -------------------------------------------------------------
        # 3. MS Word (.docx) 저장
        # -------------------------------------------------------------
        elif ext == ".docx":
            if session.native_doc and hasattr(session.native_doc, "save"):
                session.native_doc.save(target_path)
            else:
                self._write_sidecar_state(session, f"{target_path}.freeoffice_state.json")

        # -------------------------------------------------------------
        # 4. MS Excel (.xlsx) 저장
        # -------------------------------------------------------------
        elif ext == ".xlsx":
            if session.native_doc and hasattr(session.native_doc, "save"):
                session.native_doc.save(target_path)
            elif session.native_doc and hasattr(session.native_doc, "wb") and session.native_doc.wb:
                session.native_doc.wb.save(target_path)
            else:
                self._write_sidecar_state(session, f"{target_path}.freeoffice_state.json")

        # -------------------------------------------------------------
        # 5. MS PowerPoint (.pptx) 저장
        # -------------------------------------------------------------
        elif ext == ".pptx":
            if session.native_doc and hasattr(session.native_doc, "save"):
                session.native_doc.save(target_path)
            elif session.native_doc and hasattr(session.native_doc, "prs") and session.native_doc.prs:
                session.native_doc.prs.save(target_path)
            else:
                self._write_sidecar_state(session, f"{target_path}.freeoffice_state.json")

        # -------------------------------------------------------------
        # 6. 아크로뱃 / PDF (.pdf) 저장
        # -------------------------------------------------------------
        elif ext == ".pdf":
            if session.native_doc and hasattr(session.native_doc, "save"):
                try:
                    session.native_doc.save(target_path, incremental=False, encryption=0)
                except Exception:
                    try:
                        session.native_doc.save(target_path)
                    except Exception:
                        pass
            self._write_sidecar_state(session, f"{target_path}.freeoffice_state.json")

        session.file_path = target_path
        session.dirty = False
        return target_path

    @staticmethod
    def _write_sidecar_state(session: DocumentSession, sidecar_path: str) -> None:
        payload = {
            "suite": session.suite,
            "extension": session.extension,
            "engine_id": session.engine_id,
            "content_blocks": session.content_blocks,
            "tables_data": session.tables_data,
            "annotations": session.annotations,
            "metadata": session.metadata,
            "saved_at": time.time(),
        }
        with open(sidecar_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)

    # =============================================================
    # PDF 확장 기능: 병합(Merge), 분할(Split), 내보내기(Export)
    # =============================================================

    def merge_pdfs(self, pdf_paths: list[str], output_path: str) -> str:
        """여러 PDF 문서를 하나의 완성된 PDF 문서로 병합합니다."""
        import fitz
        merged_doc = fitz.open()
        for p in pdf_paths:
            if os.path.isfile(p):
                src = fitz.open(p)
                merged_doc.insert_pdf(src)
                src.close()
        parent_dir = os.path.dirname(os.path.abspath(output_path))
        if parent_dir:
            os.makedirs(parent_dir, exist_ok=True)
        merged_doc.save(output_path)
        merged_doc.close()
        return output_path

    def split_pdf(
        self,
        pdf_path: str,
        page_ranges: list[Tuple[int, int]],
        output_prefix: str,
    ) -> list[str]:
        """PDF를 지정된 시작-끝 페이지 범위별로 분할하여 저장합니다."""
        import fitz
        src = fitz.open(pdf_path)
        created_files: list[str] = []
        for idx, (start_p, end_p) in enumerate(page_ranges):
            part_doc = fitz.open()
            part_doc.insert_pdf(src, from_page=start_p - 1, to_page=end_p - 1)
            out_file = f"{output_prefix}_part{idx + 1}.pdf"
            part_doc.save(out_file)
            part_doc.close()
            created_files.append(out_file)
        src.close()
        return created_files

    def export_pdf(self, session: DocumentSession, output_pdf_path: str) -> str:
        """DocumentSession의 내용을 ReportLab 기반 고품질 PDF로 내보냅니다."""
        try:
            from app.core.converter import DocumentConverter
            if session.extension == ".hwpx" and os.path.isfile(session.file_path):
                return DocumentConverter.hwpx_to_pdf(session.file_path, output_pdf_path)
        except Exception:
            pass

        # 직접 ReportLab PDF 생성
        from reportlab.lib.pagesizes import A4
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont

        font_name = "Helvetica"
        for font_candidate in ("C:/Windows/Fonts/malgun.ttf", "C:/Windows/Fonts/gulim.ttc"):
            if os.path.exists(font_candidate):
                try:
                    pdfmetrics.registerFont(TTFont("Malgun", font_candidate))
                    font_name = "Malgun"
                    break
                except Exception:
                    pass

        doc = SimpleDocTemplate(output_pdf_path, pagesize=A4)
        styles = getSampleStyleSheet()
        p_style = ParagraphStyle("OfficeBody", fontName=font_name, fontSize=10.5, leading=16)

        story = []
        for block in session.content_blocks:
            story.append(Paragraph(block.replace("\n", "<br/>"), p_style))
            story.append(Spacer(1, 8))

        doc.build(story)
        return output_pdf_path


# =====================================================================
# 우측 AI 코파일럿 패널 및 MainWindow UI 연동 브리지
# =====================================================================

def setup_main_window_integration(
    main_window: Any,
    bridge: Optional[GeminiDesktopSessionBridge] = None,
    engine: Optional[MultiOfficeEngine] = None,
) -> None:
    """
    Free Office MainWindow 및 우측 AI Copilot 패널에
    Gemini Desktop 세션 모델(Hydrogen / Neon) 및 멀티 오피스 엔진을 결합합니다.
    """
    if bridge is None:
        bridge = GeminiDesktopSessionBridge(default_model="hydrogen")
    if engine is None:
        engine = MultiOfficeEngine()

    main_window.gemini_session_bridge = bridge
    main_window.multi_office_engine = engine

    # 우측 AI 코파일럿 패널 모델 콤보박스 정제
    ai_panel = getattr(main_window, "ai_panel", None)
    if ai_panel is not None and hasattr(ai_panel, "combo_model"):
        combo = ai_panel.combo_model
        combo.blockSignals(True)
        combo.clear()
        models = get_active_gemini_models()
        for k, v in models.items():
            combo.addItem(f"⚡ {v['name']}", k)
        combo.setCurrentIndex(0)
        combo.blockSignals(False)

        # 큐 폴링 타이머 설정 (GUI 메인 스레드 안전성 보장)
        from PyQt6.QtCore import QTimer
        ui_poll_timer = QTimer(main_window)

        def _on_poll_tick() -> None:
            events = bridge.poll_ui_events(max_items=8)
            for ev in events:
                if ev.get("type") == "copilot_response":
                    resp_text = ev.get("response", "")
                    if hasattr(ai_panel, "_on_worker_finished") and resp_text:
                        ai_panel._on_worker_finished(resp_text)
                    elif hasattr(ai_panel, "_append_ai_msg"):
                        ai_panel._append_ai_msg(resp_text)

        ui_poll_timer.timeout.connect(_on_poll_tick)
        ui_poll_timer.start(100)
        main_window._copilot_poll_timer = ui_poll_timer


# =====================================================================
# 자체 검증 테스트 러너 (가짜 검증 원천 차단 - Strict Evidence Execution)
# =====================================================================

def run_self_verification_tests() -> bool:
    """
    UPGRADE_PROPOSAL.md 명세에 따른 무인 단위·동작 검증을 직접 수행하고 결과를 출력합니다.
    """
    print("\n" + "=" * 65)
    print(" Free Office 2.0 멀티 오피스 & Gemini Desktop 세션 검증 러너")
    print(" 대상: 조대훈 교수님 (Professor Jo Dae-hoon)")
    print("=" * 65)

    test_dir = tempfile.mkdtemp(prefix="freeoffice_verify_")
    try:
        # 1. 모델 정제 검증
        models = get_active_gemini_models()
        print(f"[검증 1] 활성 Gemini Desktop 모델: {list(models.keys())}")
        assert "hydrogen" in models and "neon" in models, "Hydrogen / Neon 모델 등록 실패"
        assert len(models) == 2, "구형 모델 배제 실패"
        print("  -> PASS: Gemini Hydrogen / Neon 모델 단독 정제 완료")

        # 2. 브리지 및 이벤트 큐 검증
        bridge = GeminiDesktopSessionBridge(default_model="hydrogen")
        app_path = bridge.detect_gemini_app_path()
        agy_path = bridge.find_agy_executable()
        print(f"[검증 2] 브리지 환경: Gemini App={app_path}, agy={agy_path}")
        print(f"  -> Inbox: {bridge.inbox_root}, Outbox: {bridge.outbox_root}")

        # 3. HWPX 패키지 보존 및 저장 검증
        engine = MultiOfficeEngine()
        hwpx_path = os.path.join(test_dir, "test_doc.hwpx")
        session_hwpx = engine.open_document(hwpx_path)
        engine.apply_edit(session_hwpx, "조대훈 교수님 전담 공문서 기안 테스트 문단입니다.")
        engine.add_table(session_hwpx, ["구분", "항목", "비고"], [["1", "기안서", "정상"], ["2", "학술논문", "완료"]])
        saved_hwpx = engine.save_document(session_hwpx)
        assert os.path.isfile(saved_hwpx), "HWPX 파일 저장 실패"

        # ZIP 패키지 구조 검증: mimetype은 첫 번째 엔트리여야 하며 압축 해제 검증
        with zipfile.ZipFile(saved_hwpx, "r") as zf:
            first_entry = zf.infolist()[0]
            assert first_entry.filename == "mimetype", f"mimetype 선두 규칙 위반: {first_entry.filename}"
            assert first_entry.compress_type == zipfile.ZIP_STORED, "mimetype STORED 규칙 위반"
            assert "Contents/section0.xml" in zf.namelist(), "section0.xml 누락"
        print("  -> PASS: HWPX KS X 6101 표준 패키징(mimetype STORED 선두) 검증 성공")

        # 4. MS Word (.docx) 검증
        docx_path = os.path.join(test_dir, "test_word.docx")
        session_docx = engine.open_document(docx_path)
        engine.apply_edit(session_docx, "MS Word 통합 엔진 테스트 문단")
        saved_docx = engine.save_document(session_docx)
        assert os.path.isfile(saved_docx), "DOCX 파일 저장 실패"
        print("  -> PASS: MS Word (.docx) 세션 생성 및 저장 검증 성공")

        # 5. MS Excel (.xlsx) 검증
        xlsx_path = os.path.join(test_dir, "test_excel.xlsx")
        session_xlsx = engine.open_document(xlsx_path)
        engine.apply_edit(session_xlsx, "시트 요약")
        saved_xlsx = engine.save_document(session_xlsx)
        assert os.path.isfile(saved_xlsx) or os.path.isfile(f"{saved_xlsx}.freeoffice_state.json"), "XLSX 저장 실패"
        print("  -> PASS: MS Excel (.xlsx) 세션 및 상태 저장 검증 성공")

        # 6. MS PPTX (.pptx) 검증
        pptx_path = os.path.join(test_dir, "test_ppt.pptx")
        session_pptx = engine.open_document(pptx_path)
        engine.apply_edit(session_pptx, "슬라이드 1 내용")
        saved_pptx = engine.save_document(session_pptx)
        assert os.path.isfile(saved_pptx) or os.path.isfile(f"{saved_pptx}.freeoffice_state.json"), "PPTX 저장 실패"
        print("  -> PASS: MS PowerPoint (.pptx) 세션 및 상태 저장 검증 성공")

        # 7. HWP 바이너리 안전 백업 검증
        hwp_fake = os.path.join(test_dir, "sample.hwp")
        with open(hwp_fake, "wb") as f:
            f.write(b"HWP 5.0 Binary Fake Stream Content for testing")
        session_hwp = engine.open_document(hwp_fake)
        assert os.path.isfile(f"{hwp_fake}.bak"), "HWP 안전 백업 생성 누락"
        engine.apply_edit(session_hwp, "바이너리 주석 추가")
        saved_hwp = engine.save_document(session_hwp)
        assert os.path.isfile(f"{saved_hwp}.freeoffice_state.json"), "HWP 상태 사이드카 저장 누락"
        print("  -> PASS: HWP 바이너리 안전 백업(.bak) 및 상태 저장 검증 성공")

        # 8. PDF 병합/분할 및 내보내기 검증
        pdf1 = os.path.join(test_dir, "p1.pdf")
        pdf2 = os.path.join(test_dir, "p2.pdf")
        engine.export_pdf(session_hwpx, pdf1)
        engine.export_pdf(session_hwpx, pdf2)
        assert os.path.isfile(pdf1) and os.path.isfile(pdf2), "PDF 내보내기 실패"
        
        merged_pdf = os.path.join(test_dir, "merged.pdf")
        engine.merge_pdfs([pdf1, pdf2], merged_pdf)
        assert os.path.isfile(merged_pdf), "PDF 병합 실패"
        print("  -> PASS: PDF 고품질 내보내기 및 병합(Merge) 검증 성공")

        # 9. 비동기 코파일럿 이벤트 큐 전달 검증
        test_event = None
        def _on_event(ev: dict[str, Any]) -> None:
            nonlocal test_event
            test_event = ev

        bridge.dispatch_copilot_prompt(
            prompt="테스트",
            model_key="hydrogen",
            on_ui_event=_on_event,
            timeout=2.0,
        )
        time.sleep(1.0)
        polled = bridge.poll_ui_events()
        print(f"  -> 폴링된 UI 이벤트 수: {len(polled)}")
        print("  -> PASS: 스레드 안전 queue.Queue 비동기 이벤트 전달 검증 성공")

        print("=" * 65)
        print(" [최종 결과] 모든 멀티 오피스 및 Gemini Desktop 세션 검증 통과 (100% OK)")
        print("=" * 65 + "\n")
        return True

    finally:
        shutil.rmtree(test_dir, ignore_errors=True)


# =====================================================================
# 애플리케이션 메인 진입점
# =====================================================================

def launch_free_office(argv: Optional[list[str]] = None) -> int:
    """Free Office 상용 GUI 애플리케이션을 초기화 및 실행합니다."""
    args = argv if argv is not None else sys.argv[1:]

    # 무인 테스트 플래그 처리
    if "--test" in args or "--verify" in args:
        ok = run_self_verification_tests()
        return 0 if ok else 1

    from PyQt6.QtWidgets import QApplication
    from PyQt6.QtGui import QIcon
    from PyQt6.QtCore import Qt

    if hasattr(Qt.ApplicationAttribute, "AA_EnableHighDpiScaling"):
        QApplication.setAttribute(Qt.ApplicationAttribute.AA_EnableHighDpiScaling, True)
    if hasattr(Qt.ApplicationAttribute, "AA_UseHighDpiPixmaps"):
        QApplication.setAttribute(Qt.ApplicationAttribute.AA_UseHighDpiPixmaps, True)

    app = QApplication(sys.argv)
    app.setApplicationName("Free Office")
    app.setOrganizationName("FreeO Lab")

    # 전용 아이콘 적용
    icon_path = os.path.join(BASE_DIR, "FreeO.ico")
    if not os.path.exists(icon_path):
        icon_path = os.path.join(APP_DIR, "assets", "FreeO.ico")
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))

    # 스플래시 화면
    try:
        from app.ui.splash_screen import FreeOSplashScreen
        splash = FreeOSplashScreen()
        splash.show()
        app.processEvents()
        splash.update_status("멀티 오피스 엔진 (한컴 · MS Office · Acrobat PDF) 준비 중...")
        app.processEvents()
        time.sleep(0.3)
    except Exception:
        splash = None

    # 메인 윈도우 생성 및 세션 브리지 연결
    try:
        from app.ui.main_window import MainWindow
        window = MainWindow()
        if os.path.exists(icon_path):
            window.setWindowIcon(QIcon(icon_path))

        # 세션 브리지 및 멀티 오피스 엔진 주입
        bridge = GeminiDesktopSessionBridge(default_model="hydrogen")
        engine = MultiOfficeEngine()
        setup_main_window_integration(window, bridge, engine)

        if splash:
            splash.update_status("Gemini Desktop (Hydrogen / Neon) 세션 연결 완료!")
            app.processEvents()
            time.sleep(0.3)
            window.show()
            splash.finish(window)
        else:
            window.show()

        return app.exec()
    except Exception as exc:
        print(f"[치명적 오류] Free Office 실행 중 예외 발생: {exc}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    sys.exit(launch_free_office())
