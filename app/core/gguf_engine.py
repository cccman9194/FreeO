# -*- coding: utf-8 -*-
"""
gguf_engine.py - 로컬 GGUF 모델 엔진 (llama-cpp-python 기반 비동기 오피스 어시스턴트)
다운로드된 GGUF 폴더 탐색, 모델 캐싱, QThread 백그라운드 추론 지원
"""

import os
import sys
import gc
import json
from pathlib import Path
from typing import List, Dict, Optional, Any
from PyQt6.QtCore import QThread, pyqtSignal

LLAMA_CPP_AVAILABLE = False
Llama = None

def ensure_llama_cpp() -> bool:
    """llama-cpp-python 및 DLL 바이너리를 동적 안전 로드 (부팅 시 C++ DLL 누락으로 인한 강제 크래시 방지)"""
    global LLAMA_CPP_AVAILABLE, Llama
    if LLAMA_CPP_AVAILABLE and Llama is not None:
        return True
    try:
        from llama_cpp import Llama as _Llama
        Llama = _Llama
        LLAMA_CPP_AVAILABLE = True
        return True
    except (ImportError, FileNotFoundError, OSError, Exception):
        LLAMA_CPP_AVAILABLE = False
        Llama = None
        return False

# 모듈 로드 시 안전 시도
try:
    ensure_llama_cpp()
except (ImportError, FileNotFoundError, OSError, Exception):
    LLAMA_CPP_AVAILABLE = False
    Llama = None


def get_config_file_path() -> Path:
    """Returns a valid config path writable on any PC."""
    if getattr(sys, 'frozen', False):
        app_dir = Path(sys.executable).parent
    else:
        app_dir = Path(__file__).resolve().parent.parent.parent
    local_cfg = app_dir / "app_config.json"
    if local_cfg.exists():
        return local_cfg
    appdata_cfg = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "Free Office" / "app_config.json"
    try:
        appdata_cfg.parent.mkdir(parents=True, exist_ok=True)
    except Exception:
        pass
    return appdata_cfg


CONFIG_FILE_PATH = get_config_file_path()

# 기본 검색 후보 폴더 목록 (D:\ 드라이브 부재 시에도 안전하도록 존재 여부 확인)
CANDIDATE_MODEL_DIRS = [
    str(Path.home() / "Downloads"),
    str(Path.home() / "Documents" / "models"),
    r"C:\Antigravity CLI\models",
]
if os.path.exists("D:\\"):
    CANDIDATE_MODEL_DIRS.extend([
        r"D:\앱 개발\Paper Writer\models",
        r"D:\앱 개발\Free Office\models",
    ])


class GGUFConfigManager:
    @staticmethod
    def load_config() -> Dict[str, Any]:
        default_folder = r"C:\Antigravity CLI\models"
        for c in CANDIDATE_MODEL_DIRS:
            if os.path.exists(c) and any(f.endswith(".gguf") for f in os.listdir(c)):
                default_folder = c
                break

        cfg = {
            "gguf_folder": default_folder,
            "selected_model": "",
            "n_ctx": 4096,
            "n_threads": min(8, os.cpu_count() or 4),
            "temperature": 0.1,
        }
        if CONFIG_FILE_PATH.exists():
            try:
                with open(CONFIG_FILE_PATH, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    cfg.update(data)
            except Exception:
                pass
        return cfg

    @staticmethod
    def save_config(cfg: Dict[str, Any]):
        try:
            with open(CONFIG_FILE_PATH, "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
        except Exception:
            pass


def scan_gguf_models(folder_path: str) -> List[Dict[str, Any]]:
    """지정된 폴더에서 *.gguf 파일들을 검색하여 파일명 및 크기 정보 반환 (생성형/임베딩/멀티모달 구분)"""
    models = []
    if not folder_path or not os.path.exists(folder_path):
        return models

    try:
        for entry in os.scandir(folder_path):
            if entry.is_file() and entry.name.lower().endswith(".gguf"):
                name_lower = entry.name.lower()
                is_mmproj = name_lower.startswith("mmproj-") or "-mmproj" in name_lower
                is_embedding = "embedding" in name_lower or "bge-" in name_lower or "e5-" in name_lower
                is_generative = not is_mmproj and not is_embedding

                try:
                    size_bytes = entry.stat().st_size
                    size_gb = size_bytes / (1024 ** 3)
                    size_str = f"{round(size_gb, 2)} GB" if size_gb >= 0.1 else f"{round(size_bytes / (1024 ** 2), 1)} MB"
                    
                    if is_mmproj:
                        label = f"🖼️ [멀티모달 투영] {entry.name} ({size_str})"
                    elif is_embedding:
                        label = f"📊 [임베딩 전용] {entry.name} ({size_str})"
                    else:
                        label = f"💬 [생성형] {entry.name} ({size_str})"

                    models.append({
                        "filename": entry.name,
                        "path": entry.path,
                        "size_gb": round(size_gb, 2),
                        "label": label,
                        "is_generative": is_generative,
                        "is_embedding": is_embedding,
                        "is_mmproj": is_mmproj
                    })
                except Exception:
                    models.append({
                        "filename": entry.name,
                        "path": entry.path,
                        "size_gb": 0.0,
                        "label": entry.name,
                        "is_generative": is_generative,
                        "is_embedding": is_embedding,
                        "is_mmproj": is_mmproj
                    })
    except Exception as e:
        print(f"GGUF 폴더 탐색 오류: {e}")

    # 생성형 모델 우선, 그 다음 파일명 알파벳순 정렬
    models.sort(key=lambda m: (0 if m.get("is_generative") else 1, m["filename"].lower()))
    return models


class GGUFEngine:
    _instance: Optional['GGUFEngine'] = None
    _current_model_path: Optional[str] = None
    _llm: Optional[Any] = None

    @classmethod
    def get_instance(cls) -> 'GGUFEngine':
        if cls._instance is None:
            cls._instance = GGUFEngine()
        return cls._instance

    def load_model(self, model_path: str, n_ctx: int = 4096) -> bool:
        """지정된 GGUF 모델을 메모리에 로드 (동일 모델일 경우 재사용)"""
        if not ensure_llama_cpp() or Llama is None:
            raise RuntimeError(
                "로컬 GGUF 추론 엔진(llama-cpp-python / llama.dll)을 로드할 수 없습니다.\n"
                "우측 패널의 'AI 엔진'에서 Google Gemini (Pro/Flash) 또는 Antigravity CLI 모드를 이용해 주십시오."
            )

        if not os.path.exists(model_path):
            raise FileNotFoundError(f"GGUF 모델 파일을 찾을 수 없습니다: {model_path}")

        name_lower = Path(model_path).name.lower()
        if name_lower.startswith("mmproj-") or "-mmproj" in name_lower:
            raise ValueError(
                f"선택하신 '{Path(model_path).name}'은(는) 멀티모달(비전/오디오) 투영용 보조 가중치(mmproj) 파일입니다.\n"
                "독립적인 텍스트 생성 모델이 아니므로 오피스 글쓰기 보조에 사용할 수 없습니다.\n"
                "대화 및 문서 작성을 위해 Causal LM 텍스트 생성 모델(예: artex-coder-7b 등)을 선택해 주십시오."
            )
        if "embedding" in name_lower or "bge-" in name_lower or "e5-" in name_lower:
            raise ValueError(
                f"선택하신 '{Path(model_path).name}'은(는) 텍스트 생성을 위한 Causal LM이 아니라 '벡터 임베딩/특성 추출(Feature Extraction)' 전용 모델입니다.\n\n"
                "• 역할: 문장 및 문서를 검색용 수치 벡터(768차원)로 변환하는 RAG 색인 전용 모델입니다.\n"
                "• Free Office 오피스 작성/답변을 위해서는 문장을 생성하는 Causal LM 모델(예: 'artex-coder-7b.Q4_K_M.gguf' 등)을 선택해 주십시오."
            )

        if self._current_model_path == model_path and self._llm is not None:
            return True

        # 이전 모델 언로드 및 가비지 컬렉션
        if self._llm is not None:
            del self._llm
            self._llm = None
            gc.collect()

        n_threads = min(8, os.cpu_count() or 4)
        self._llm = Llama(
            model_path=model_path,
            n_ctx=n_ctx,
            n_threads=n_threads,
            verbose=False
        )
        self._current_model_path = model_path
        return True

    def generate(
        self,
        user_prompt: str,
        system_prompt: str = "당신은 최고 수준의 한국어 AI 오피스 어시스턴트입니다.",
        max_tokens: int = 2048,
        temperature: float = 0.1
    ) -> str:
        """현재 로드된 모델로 텍스트 생성"""
        if self._llm is None:
            raise RuntimeError("로드된 GGUF 모델이 없습니다. 모델을 먼저 선택해주세요.")

        messages = [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt}
        ]

        try:
            # 채팅 템플릿(create_chat_completion)을 우선 시도
            res = self._llm.create_chat_completion(
                messages=messages,
                max_tokens=max_tokens,
                temperature=temperature
            )
            choices = res.get("choices", [])
            if choices and "message" in choices[0]:
                content = choices[0]["message"].get("content", "").strip()
                if content:
                    return content
        except Exception:
            # 모델 자체 채팅 템플릿 파싱 실패 시 일반 프롬프트 폴백
            fallback_prompt = f"### 시스템:\n{system_prompt}\n\n### 사용자:\n{user_prompt}\n\n### 답변:\n"
            res = self._llm(
                fallback_prompt,
                max_tokens=max_tokens,
                temperature=temperature,
                stop=["### 사용자:", "### 시스템:"]
            )
            choices = res.get("choices", [])
            if choices and "text" in choices[0]:
                return choices[0]["text"].strip()

        return ""


class GGUFWorkerThread(QThread):
    """비동기 UI 프리징 없는 GGUF 모델 응답 수신 작업기"""
    finished_signal = pyqtSignal(str)
    error_signal = pyqtSignal(str)

    def __init__(self, model_path: str, user_prompt: str, system_prompt: str = ""):
        super().__init__()
        self.model_path = model_path
        self.user_prompt = user_prompt
        self.system_prompt = system_prompt or "당신은 최고 수준의 대한민국 AI 오피스 어시스턴트입니다."
        self._is_cancelled = False

    def cancel(self):
        self._is_cancelled = True

    def run(self):
        try:
            engine = GGUFEngine.get_instance()
            engine.load_model(self.model_path)
            if self._is_cancelled:
                return

            res = engine.generate(
                user_prompt=self.user_prompt,
                system_prompt=self.system_prompt,
                temperature=0.1
            )
            if not self._is_cancelled:
                self.finished_signal.emit(res)
        except Exception as e:
            if not self._is_cancelled:
                self.error_signal.emit(str(e))
