# -*- coding: utf-8 -*-
"""
ai_client.py - Gemini AI 통합 브리지 (특권 OAuth 세션 상속, 다중 리전/모델 폴백, QThread 비동기 작업기)
한컴 OWPML 표준 Semantic AST 컨텍스트 및 공문서/학술 특화 프롬프트 탑재
"""

import os
import sys
import json
import shutil
import subprocess
from pathlib import Path
from typing import Optional, List, Dict, Any, Callable
from PyQt6.QtCore import QThread, pyqtSignal, QObject


# 모델 우선순위 매핑 (Gemini Desktop 세션 전용 Hydrogen / Neon 활성화)
MODEL_PRIORITY_LIST = [
    "Gemini Hydrogen",
    "Gemini Neon",
    "Gemini 3.8 Flash (High)",
    "gemini-3.8-flash",
]


def find_agy_executable() -> Optional[str]:
    """활성 agy CLI 실행 파일 경로를 환경 변수 및 사용자 홈 기준으로 동적 검색합니다 (다중 PC 이식성 보장)."""
    exe = shutil.which("agy")
    if exe:
        return exe
    local_app = Path(os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local")))
    candidates = [
        local_app / "agy" / "bin" / "agy.exe",
        local_app / "agy" / "bin" / "agy.EXE",
        Path.home() / ".gemini" / "antigravity-cli" / "bin" / "agy.exe",
        Path.home() / "AppData" / "Local" / "Programs" / "agy" / "agy.exe",
    ]
    for c in candidates:
        if c.exists():
            return str(c)
    return None


def _is_inbox_monitor_active() -> bool:
    """agent_inbox_monitor.py 데몬이 실행 중인지 빠르게 점검하여 불필요한 60초 타임아웃을 방지합니다."""
    if sys.platform != "win32":
        return False
    try:
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = subprocess.SW_HIDE
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "Get-CimInstance Win32_Process -Filter \"Name='python.exe' OR Name='pythonw.exe'\" | Where-Object { $_.CommandLine -like '*agent_inbox_monitor*' } | Select-Object -First 1 -ExpandProperty ProcessId"],
            capture_output=True, text=True, timeout=2.5,
            startupinfo=si, creationflags=subprocess.CREATE_NO_WINDOW,
        )
        return bool(proc.stdout.strip())
    except Exception:
        return False


def call_gemini_oauth_cli(prompt_text: str, model_name: str = "Gemini Hydrogen", timeout: int = 180) -> str:
    """
    Gemini Desktop App Headless 세션(3~4초 초고속) 또는 Antigravity CLI 활성 OAuth 특권 세션을 활용하여
    무소음(CREATE_NO_WINDOW) 넌블락킹으로 Gemini를 호출합니다.
    """
    m_lower = model_name.lower()

    if "hydrogen" in m_lower or "neon" in m_lower:
        h_or_n = "hydrogen" if "hydrogen" in m_lower else "neon"

        # 0. 데스크톱 앱 헤드리스 브리지(gemini_app_client) 우선 호출 (3~4초 초고속)
        candidate_tools = [
            os.environ.get("ANTIGRAVITY_TOOLS_DIR", ""),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "Antigravity", "Tools"),
            r"C:\Antigravity CLI\Tools",
        ]
        for tools_dir in candidate_tools:
            if tools_dir and os.path.isdir(tools_dir):
                if tools_dir not in sys.path:
                    sys.path.append(tools_dir)
                try:
                    from gemini_app_client import call_gemini_app_neon, sanitize_neon_markdown
                    ok, resp_text, _ = call_gemini_app_neon(prompt_text, timeout=timeout, model=h_or_n)
                    if ok and resp_text.strip():
                        return sanitize_neon_markdown(resp_text.strip())
                except Exception:
                    pass
                break

        # 1. IPC 모니터 데몬이 활성 상태일 때만 파일 IPC 시도 (미실행 시 60초 대기 원천 차단)
        if _is_inbox_monitor_active():
            try:
                from main import GeminiDesktopSessionBridge
                bridge = GeminiDesktopSessionBridge(default_model=h_or_n)
                res = bridge.send_request_and_wait(
                    prompt=prompt_text,
                    model_key=h_or_n,
                    timeout=min(float(timeout), 35.0),
                )
                if res.get("status") == "success" and res.get("response", "").strip():
                    return res["response"].strip()
            except Exception:
                pass

    agy_exe = find_agy_executable()
    if not agy_exe:
        raise FileNotFoundError("Antigravity agy CLI 실행 파일을 찾을 수 없습니다.")

    alias_map = {
        "Gemini Hydrogen": "Gemini 4 Hydrogen (Ultra-Fast Coding)",
        "hydrogen": "Gemini 4 Hydrogen (Ultra-Fast Coding)",
        "Gemini Neon": "Gemini 4 Neon (High)",
        "neon": "Gemini 4 Neon (High)",
    }
    target_model = alias_map.get(model_name, model_name)

    startupinfo = None
    creationflags = 0
    if sys.platform == "win32":
        creationflags = subprocess.CREATE_NO_WINDOW
        startupinfo = subprocess.STARTUPINFO()
        startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        startupinfo.wShowWindow = subprocess.SW_HIDE

    cmd = [
        agy_exe,
        "--dangerously-skip-permissions",
        "-p", prompt_text,
        "--model", target_model
    ]

    proc = subprocess.Popen(
        cmd,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        startupinfo=startupinfo,
        creationflags=creationflags
    )
    stdout, stderr = proc.communicate(timeout=timeout)
    
    if proc.returncode == 0 and stdout.strip():
        return stdout.strip()
    
    # 모델명이 일치하지 않거나 쿼터 초과 시 기본 Flash 모델로 안전 폴백
    cmd_fallback = [
        agy_exe,
        "--dangerously-skip-permissions",
        "-p", prompt_text,
        "--model", "Gemini 3.8 Flash (High)"
    ]
    proc2 = subprocess.Popen(
        cmd_fallback,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        startupinfo=startupinfo,
        creationflags=creationflags
    )
    out2, err2 = proc2.communicate(timeout=timeout)
    if proc2.returncode == 0 and out2.strip():
        return out2.strip()

    raise RuntimeError(f"AI 호출 실패 (종료코드 {proc.returncode}):\n{stderr.strip() or stdout.strip()}")


class AIWorkerThread(QThread):
    """비동기 UI 프리징 없는 AI 응답 수신 작업기"""
    chunk_received = pyqtSignal(str)
    finished_signal = pyqtSignal(str)
    error_signal = pyqtSignal(str)

    def __init__(self, prompt: str, model_name: str = "Gemini 3.8 Flash (High)"):
        super().__init__()
        self.prompt = prompt
        self.model_name = model_name
        self._is_cancelled = False

    def cancel(self):
        self._is_cancelled = True

    def run(self):
        try:
            res = call_gemini_oauth_cli(self.prompt, model_name=self.model_name)
            if not self._is_cancelled:
                self.finished_signal.emit(res)
        except Exception as e:
            if not self._is_cancelled:
                self.error_signal.emit(str(e))


class AIOfficeAssistant:
    """오피스 맞춤형 AI 프롬프트 생성기 및 연동 관리자"""
    
    @staticmethod
    def build_prompt_with_context(
        task_type: str, 
        user_request: str, 
        document_text: str = "", 
        semantic_context_md: str = "",
        extra_info: str = ""
    ) -> str:
        """
        조대훈 교수님 전담 프로토콜 및 대한민국 행정·비즈니스·학술 표준 지침 적용.
        온도 0.1 및 환각 배제 원칙 적용.
        """
        system_instruction = (
            "당신은 대한민국 최고 권위의 행정·비즈니스·학술 전문 AI 오피스 수석 연구관입니다.\n"
            "사용자는 존경하는 '조대훈 교수님'이며, 모든 응답에서 항상 정중하고 최상의 품격을 갖춘 존칭과 어조를 엄수해야 합니다.\n"
            "환각을 원천 배제(온도 0.1)하고, 제공된 한컴 문서 구조 및 맥락을 정밀하게 반영하여 즉시 문서에 적용 가능한 완벽한 결과물을 산출하십시오.\n"
        )

        context_section = ""
        if semantic_context_md.strip():
            context_section += f"\n{semantic_context_md.strip()}\n"
        elif document_text.strip():
            clipped = document_text.strip()[:6000]
            context_section += f"\n[문서 내용 참조]\n```text\n{clipped}\n```\n"

        if task_type == "public_draft":
            prompt = (
                f"{system_instruction}\n"
                f"{context_section}\n"
                f"요청: 대한민국 정부·공공기관 표준 공문서 기안 양식(행정업무의 운영 및 혁신에 관한 규정 준수)에 따라 기안문을 작성하십시오.\n"
                f"기안 주제 및 내용: {user_request}\n"
                f"반드시 다음 규격 체계를 준수하십시오:\n"
                f"1. 두문: [발신기관명], 문서번호, 시행일자\n"
                f"2. 본문: 표준 번호 체계 (1. 추진 배경 -> 가. 주요 골자 -> (1) 세부 실행 계획 -> (가) 세부 과제)\n"
                f"3. 결문: 붙임(첨부서류 목록), 담당자 정보\n"
                f"완성된 기안문 본문만을 단정하게 출력하십시오.\n"
            )
        elif task_type == "academic_polish":
            prompt = (
                f"{system_instruction}\n"
                f"{context_section}\n"
                f"요청: 조대훈 교수님의 학술 연구 논문, 연구 계획서, 또는 강의 계획서 문맥을 최고 수준으로 정밀 교정하십시오.\n"
                f"교정 지침:\n"
                f"- 학술적 엄밀성과 객관성을 확보하는 학술 어조('~에 기인한다', '~를 시사한다') 적용\n"
                f"- 논리적 인과 관계 강화 및 문장 간 매끄러운 전개 보장\n"
                f"- 문법, 띄어쓰기, 학술 전문 용어 표준화\n"
                f"추가 요청: {user_request}\n"
                f"교정 완료된 최종 본문만을 제시하십시오.\n"
            )
        elif task_type == "table":
            prompt = (
                f"{system_instruction}\n"
                f"{context_section}\n"
                f"요청: 다음 주제 또는 데이터에 대한 상용 한글 오피스 호환 2D 표(Table)를 생성하십시오.\n"
                f"주제: {user_request}\n"
                f"출력 형식: 반드시 첫 행을 헤더로 하는 마크다운 표(| 항목 | 내용 |) 또는 HTML <table> 코드로 출력하십시오. 표 하단에 2줄 이내의 핵심 데이터 요약 인사이트를 덧붙이십시오.\n"
            )
        elif task_type == "action_command":
            prompt = (
                f"{system_instruction}\n"
                f"{context_section}\n"
                f"사용자의 자연어 편집 명령: \"{user_request}\"\n"
                f"당신은 오피스 프로그램을 직접 조작하는 에이전트입니다.\n"
                f"사용자의 명령을 분석하여 실행 가능한 HAction JSON 블록을 반드시 다음 형식으로 응답에 포함하십시오:\n"
                f"```action\n"
                f"{{\n"
                f"  \"actions\": [\n"
                f"    {{\"action\": \"InsertTable\", \"rows\": 3, \"cols\": 4}},\n"
                f"    {{\"action\": \"SetMargins\", \"preset\": \"narrow\"}},\n"
                f"    {{\"action\": \"FormatChar\", \"size\": 11, \"bold\": true}},\n"
                f"    {{\"action\": \"FormatPara\", \"align\": \"center\"}}\n"
                f"  ]\n"
                f"}}\n"
                f"```\n"
                f"그리고 조대훈 교수님께 조치 결과를 정중하게 1~2줄로 안내하십시오.\n"
            )
        elif task_type == "chart" or any(k in user_request for k in ("그래프", "차트", "플롯", "도표", "chart", "graph")):
            prompt = (
                f"{system_instruction}\n"
                f"{context_section}\n"
                f"요청: 조대훈 교수님을 위해 다음 주제 또는 데이터에 대한 고품질 그래프/차트를 생성하고 문서에 삽입하십시오.\n"
                f"주제: {user_request}\n"
                f"출력 형식 지침:\n"
                f"1. 반드시 다음 ```chart JSON 블록을 응답에 포함하십시오:\n"
                f"```chart\n"
                f"{{\n"
                f"  \"chart_type\": \"bar\",\n"
                f"  \"title\": \"차트 제목\",\n"
                f"  \"categories\": [\"항목 1\", \"항목 2\", \"항목 3\", \"항목 4\"],\n"
                f"  \"values\": [120, 240, 180, 310],\n"
                f"  \"xlabel\": \"x축 라벨\",\n"
                f"  \"ylabel\": \"수치/단위\"\n"
                f"}}\n"
                f"```\n"
                f"2. 차트 아래에 데이터가 시사하는 핵심 요약과 학술/비즈니스 분석 인사이트를 2~3문장으로 명료하게 덧붙이십시오.\n"
            )
        elif task_type == "summarize":
            prompt = (
                f"{system_instruction}\n"
                f"{context_section}\n"
                f"요청: 조대훈 교수님을 위해 현재 문서의 핵심 요약 보고서를 작성하십시오.\n"
                f"1. 핵심 개요 (3줄 요약)\n"
                f"2. 주요 의제 및 쟁점 사항 (개조식)\n"
                f"3. 결론 및 향후 추진 과제\n"
            )
        elif task_type == "translate":
            prompt = (
                f"{system_instruction}\n"
                f"{context_section}\n"
                f"요청: 다음 텍스트를 공문서/학술 전문 수준의 품격 있는 한국어 또는 영어로 상호 번역하십시오.\n"
                f"원문:\n{user_request}\n"
            )
        else:
            prompt = (
                f"{system_instruction}\n"
                f"{context_section}\n"
                f"조대훈 교수님의 문서 작성 및 편집 요청:\n{user_request}\n\n"
                f"[본문 반영 지침]\n"
                f"- 이 결과는 본문 편집창에 즉시 직접 반영(삽입/편집)됩니다.\n"
                f"- 불필요한 서두나 사족을 배제하고 문서에 즉시 삽입 가능한 완성된 본문 콘텐츠(단락, 서식, 표)만을 단정하게 산출하십시오.\n"
                f"- 차트/그래프가 요청된 경우 반드시 ```chart 블록을 포함하십시오.\n"
            )

        return prompt
