# -*- coding: utf-8 -*-
"""
chart_generator.py - AI 생성 데이터 기반 오피스 고품질 차트/그래프 렌더링 및 본문 삽입 엔진
- 지원 차트: 막대(bar), 꺾은선(line), 원형(pie), 가로막대(horizontal_bar), 산점도(scatter), 누적/영역(area)
- 한국어 표준 폰트 자동 탐색 (Malgun Gothic, 맑은 고딕, Gulim 등)
- 상용 오피스급 모던 HSL 색상 팔레트 및 고해상도(DPI 180) PNG 렌더링
"""

import os
import re
import json
import uuid
import tempfile
from pathlib import Path
from typing import Optional, Dict, Any, List, Tuple

# Matplotlib 무소음(Headless) Agg 백엔드 강제 설정
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm


# 다중 PC 이식성을 위한 차트 캐시 디렉토리 동적 결정
def get_chart_cache_dir() -> str:
    local_app = os.environ.get("LOCALAPPDATA") or os.environ.get("TEMP") or os.path.expanduser("~")
    chart_dir = os.path.join(local_app, "FreeOffice", "charts")
    try:
        os.makedirs(chart_dir, exist_ok=True)
    except Exception:
        chart_dir = tempfile.gettempdir()
    return chart_dir


# 한국어 폰트 자동 설정
def configure_korean_font() -> str:
    candidates = [
        "Malgun Gothic",
        "맑은 고딕",
        "Gulim",
        "굴림",
        "Batang",
        "바탕",
        "NanumGothic",
        "AppleGothic",
    ]
    
    # 윈도우 시스템 폰트 파일 직접 확인
    win_fonts = [
        ("Malgun Gothic", "C:/Windows/Fonts/malgun.ttf"),
        ("Gulim", "C:/Windows/Fonts/gulim.ttc"),
        ("Batang", "C:/Windows/Fonts/batang.ttc"),
    ]
    for font_name, font_file in win_fonts:
        if os.path.exists(font_file):
            try:
                fm.fontManager.addfont(font_file)
                plt.rcParams["font.family"] = font_name
                plt.rcParams["axes.unicode_minus"] = False
                return font_name
            except Exception:
                pass

    for name in candidates:
        try:
            plt.rcParams["font.family"] = name
            plt.rcParams["axes.unicode_minus"] = False
            return name
        except Exception:
            pass

    plt.rcParams["axes.unicode_minus"] = False
    return "sans-serif"


# 모던 오피스 색상 팔레트
CHART_COLORS = [
    "#4F46E5",  # Indigo
    "#0284C7",  # Sky
    "#059669",  # Emerald
    "#D97706",  # Amber
    "#E11D48",  # Rose
    "#8B5CF6",  # Violet
    "#0D9488",  # Teal
    "#F97316",  # Orange
]


class ChartGenerator:
    """오피스 문서 본문 삽입용 고품질 차트 생성기"""

    @classmethod
    def has_chart_spec(cls, text: str) -> bool:
        """텍스트 내에 차트 명세(JSON, ```chart, ```json) 또는 그래프 키워드가 포함되어 있는지 감지합니다."""
        if not text:
            return False
        if "```chart" in text:
            return True
        if re.search(r"```(?:json)?\s*\{[\s\S]*?\"chart_type\"[\s\S]*?\}", text):
            return True
        # 마크다운 표와 그래프 키워드가 공존하는 경우
        if ("|---" in text or "| ---" in text) and any(k in text for k in ("그래프", "차트", "추이", "통계")):
            return True
        return False

    @classmethod
    def extract_chart_spec(cls, text: str) -> Optional[Dict[str, Any]]:
        """AI 응답 텍스트에서 구조화된 차트 사양을 추출합니다."""
        # 1. ```chart ... ``` 블록 탐색
        chart_match = re.search(r"```chart\s*([\s\S]*?)```", text)
        if chart_match:
            try:
                return json.loads(chart_match.group(1).strip())
            except Exception:
                pass

        # 2. ```json ... ``` 중 chart_type이 포함된 블록 탐색
        json_matches = re.findall(r"```(?:json)?\s*(\{[\s\S]*?\})\s*```", text)
        for jm in json_matches:
            try:
                data = json.loads(jm)
                if "chart_type" in data or ("categories" in data and "values" in data):
                    return data
            except Exception:
                pass

        # 3. 마크다운 표로부터 자동 추출 폴백
        tbl_spec = cls._extract_spec_from_markdown_table(text)
        if tbl_spec:
            return tbl_spec

        # 4. '항목: 숫자' 패턴에서 추출 폴백
        kv_spec = cls._extract_spec_from_key_values(text)
        if kv_spec:
            return kv_spec

        return None

    @classmethod
    def _extract_spec_from_markdown_table(cls, text: str) -> Optional[Dict[str, Any]]:
        """마크다운 표(| 항목 | 수치 |)에서 차트 데이터를 추출합니다."""
        lines = [l.strip() for l in text.split("\n") if l.strip().startswith("|") and l.strip().endswith("|")]
        if len(lines) < 3:
            return None

        headers = [c.strip() for c in lines[0].split("|")[1:-1]]
        if len(headers) < 2:
            return None

        categories = []
        values = []

        for row_line in lines[2:]:
            cells = [c.strip() for c in row_line.split("|")[1:-1]]
            if len(cells) >= 2:
                cat = cells[0]
                # 숫자 추출
                val_str = re.sub(r"[^\d.-]", "", cells[1])
                try:
                    val = float(val_str)
                    categories.append(cat)
                    values.append(val)
                except ValueError:
                    continue

        if len(categories) >= 2 and len(values) >= 2:
            return {
                "chart_type": "bar",
                "title": headers[1] if len(headers) > 1 else "데이터 분석 차트",
                "categories": categories,
                "values": values,
                "xlabel": headers[0],
                "ylabel": headers[1] if len(headers) > 1 else "수치",
            }
        return None

    @classmethod
    def _extract_spec_from_key_values(cls, text: str) -> Optional[Dict[str, Any]]:
        """'1분기: 150만원', 'A사: 45%' 등의 패턴을 감지하여 차트로 변환합니다."""
        pattern = re.compile(r"[-*•]?\s*([가-힣a-zA-Z0-9_\s]{2,15})\s*[:=]\s*([0-9,.]+)\s*(?:원|건|개|%|명|달러|점|대)?")
        matches = pattern.findall(text)
        if len(matches) >= 3:
            categories = []
            values = []
            for cat, val_str in matches:
                clean_val = val_str.replace(",", "")
                try:
                    v = float(clean_val)
                    categories.append(cat.strip())
                    values.append(v)
                except ValueError:
                    continue
            if len(categories) >= 3:
                return {
                    "chart_type": "bar",
                    "title": "주요 지표 통계 그래프",
                    "categories": categories[:8],
                    "values": values[:8],
                }
        return None

    @classmethod
    def render_chart(
        cls,
        chart_type: str = "bar",
        title: str = "데이터 분석 그래프",
        categories: Optional[List[str]] = None,
        values: Optional[List[float]] = None,
        series: Optional[List[Dict[str, Any]]] = None,
        xlabel: str = "",
        ylabel: str = "",
        output_path: Optional[str] = None,
    ) -> str:
        """
        주어진 사양에 따라 모던 고해상도 차트 이미지를 생성하고 파일 경로를 반환합니다.
        """
        configure_korean_font()

        categories = categories or ["항목 A", "항목 B", "항목 C", "항목 D"]
        c_type = chart_type.lower()

        # 출력 파일 경로 결정
        if not output_path:
            cache_dir = get_chart_cache_dir()
            output_path = os.path.join(cache_dir, f"chart_{uuid.uuid4().hex[:10]}.png")

        fig, ax = plt.subplots(figsize=(7.2, 4.3), dpi=180)
        fig.patch.set_facecolor("#FFFFFF")
        ax.set_facecolor("#FAFAFA")

        # 그리드 설정
        ax.grid(True, linestyle="--", alpha=0.45, color="#CBD5E1", zorder=0)

        # 1. 다중 계열 막대 / 선 그래프 (series=[{'name': ..., 'values': [...]}])
        if series and isinstance(series, list) and len(series) >= 1 and isinstance(series[0], dict):
            x_indices = list(range(len(categories)))
            if c_type in ("line", "trend", "추이", "선", "multi_line"):
                for s_idx, s_obj in enumerate(series):
                    s_vals = [float(v) for v in s_obj.get("values", [])[:len(categories)]]
                    s_name = str(s_obj.get("name", f"계열 {s_idx + 1}"))
                    col = CHART_COLORS[s_idx % len(CHART_COLORS)]
                    ax.plot(categories[:len(s_vals)], s_vals, marker="o", linewidth=2.3, label=s_name, color=col, zorder=4)
                ax.legend(frameon=True, facecolor="#FFFFFF", edgecolor="#CBD5E1", fontsize=8.5)
            else:
                n_ser = len(series)
                total_w = 0.72
                bar_w = total_w / max(1, n_ser)
                for s_idx, s_obj in enumerate(series):
                    s_vals = [float(v) for v in s_obj.get("values", [])[:len(categories)]]
                    s_name = str(s_obj.get("name", f"계열 {s_idx + 1}"))
                    offsets = [x - total_w / 2 + bar_w * (s_idx + 0.5) for x in x_indices[:len(s_vals)]]
                    col = CHART_COLORS[s_idx % len(CHART_COLORS)]
                    ax.bar(offsets, s_vals, width=bar_w * 0.92, label=s_name, color=col, zorder=3)
                ax.set_xticks(x_indices)
                ax.set_xticklabels(categories, fontsize=9.5)
                ax.legend(frameon=True, facecolor="#FFFFFF", edgecolor="#CBD5E1", fontsize=8.5)

        # 2. 영역 그래프 (Area)
        elif c_type in ("area", "영역", "누적"):
            vals = values if values else [10.0] * len(categories)
            ax.plot(categories, vals, marker="o", linewidth=2.2, color=CHART_COLORS[1], zorder=4)
            ax.fill_between(categories, vals, color=CHART_COLORS[1], alpha=0.28, zorder=2)

        # 3. 산점도 + 선형 추세선 (Scatter)
        elif c_type in ("scatter", "산점도", "분포"):
            vals = values if values else [10.0] * len(categories)
            x_nums = list(range(len(vals)))
            ax.scatter(x_nums, vals, s=64, color=CHART_COLORS[4], alpha=0.88, zorder=4)
            if len(x_nums) >= 2:
                mx = sum(x_nums) / len(x_nums)
                my = sum(vals) / len(vals)
                denom = sum((x - mx) ** 2 for x in x_nums) or 1.0
                slope = sum((x - mx) * (y - my) for x, y in zip(x_nums, vals)) / denom
                intercept = my - slope * mx
                trend = [slope * x + intercept for x in x_nums]
                ax.plot(x_nums, trend, linestyle="--", linewidth=1.8, color=CHART_COLORS[0], label="추세선", zorder=3)
                ax.legend(fontsize=8.5)
            ax.set_xticks(x_nums)
            ax.set_xticklabels(categories[:len(vals)], fontsize=9.5)

        # 4. 막대 그래프 (Bar)
        elif c_type in ("bar", "column", "막대"):
            x_indices = range(len(categories))
            vals = values if values else [10.0] * len(categories)
            bars = ax.bar(x_indices, vals, color=CHART_COLORS[0], width=0.55, edgecolor="none", zorder=3)
            ax.set_xticks(x_indices)
            ax.set_xticklabels(categories, fontsize=9.5)
            # 수치 라벨 추가
            for bar in bars:
                height = bar.get_height()
                ax.annotate(
                    f"{height:,.1f}" if height != int(height) else f"{int(height):,}",
                    xy=(bar.get_x() + bar.get_width() / 2, height),
                    xytext=(0, 4),
                    textcoords="offset points",
                    ha="center",
                    va="bottom",
                    fontsize=8.5,
                    fontweight="bold",
                    color="#1E293B",
                )

        # 2. 가로 막대 그래프 (Horizontal Bar)
        elif c_type in ("horizontal_bar", "hbar", "가로막대"):
            y_indices = range(len(categories))
            vals = values if values else [10.0] * len(categories)
            bars = ax.barh(y_indices, vals, color=CHART_COLORS[1], height=0.55, edgecolor="none", zorder=3)
            ax.set_yticks(y_indices)
            ax.set_yticklabels(categories, fontsize=9.5)
            for bar in bars:
                width = bar.get_width()
                ax.annotate(
                    f"{width:,.1f}" if width != int(width) else f"{int(width):,}",
                    xy=(width, bar.get_y() + bar.get_height() / 2),
                    xytext=(5, 0),
                    textcoords="offset points",
                    ha="left",
                    va="center",
                    fontsize=8.5,
                    fontweight="bold",
                    color="#1E293B",
                )

        # 3. 꺾은선 그래프 (Line)
        elif c_type in ("line", "trend", "추이", "선"):
            vals = values if values else [10.0] * len(categories)
            ax.plot(categories, vals, marker="o", markersize=6, linewidth=2.5, color=CHART_COLORS[0], zorder=4)
            ax.fill_between(categories, vals, color=CHART_COLORS[0], alpha=0.12, zorder=2)
            for x, y in zip(categories, vals):
                ax.annotate(
                    f"{y:,.1f}" if y != int(y) else f"{int(y):,}",
                    xy=(x, y),
                    xytext=(0, 6),
                    textcoords="offset points",
                    ha="center",
                    fontsize=8.5,
                    fontweight="bold",
                    color="#1E293B",
                )

        # 4. 원형 차트 (Pie)
        elif c_type in ("pie", "donut", "원형"):
            vals = values if values else [10.0] * len(categories)
            colors = CHART_COLORS[: len(categories)]
            wedges, texts, autotexts = ax.pie(
                vals,
                labels=categories,
                autopct="%1.1f%%",
                startangle=140,
                colors=colors,
                wedgeprops=dict(width=0.6, edgecolor="#FFFFFF", linewidth=2),
            )
            for t in texts:
                t.set_fontsize(9.5)
            for at in autotexts:
                at.set_fontsize(9.0)
                at.set_fontweight("bold")
                at.set_color("#FFFFFF")

        # 5. 기본 막대 폴백
        else:
            vals = values if values else [10.0] * len(categories)
            ax.bar(range(len(categories)), vals, color=CHART_COLORS[2], width=0.55, zorder=3)
            ax.set_xticks(range(len(categories)))
            ax.set_xticklabels(categories, fontsize=9.5)

        # 타이틀 및 축 서식
        if title:
            ax.set_title(title, fontsize=12.5, fontweight="bold", pad=14, color="#0F172A")
        if xlabel and c_type not in ("pie", "donut", "horizontal_bar"):
            ax.set_xlabel(xlabel, fontsize=9.5, labelpad=8, color="#475569")
        if ylabel and c_type not in ("pie", "donut"):
            ax.set_ylabel(ylabel, fontsize=9.5, labelpad=8, color="#475569")

        # 테두리 정리
        for spine in ("top", "right"):
            ax.spines[spine].set_visible(False)
        ax.spines["left"].set_color("#CBD5E1")
        ax.spines["bottom"].set_color("#CBD5E1")

        plt.tight_layout()
        plt.savefig(output_path, dpi=180, bbox_inches="tight")
        plt.close(fig)

        return output_path

    @classmethod
    def render_from_ai_response(
        cls,
        ai_response: str,
        user_prompt: str = "",
    ) -> Tuple[Optional[str], str]:
        """
        AI 응답에서 차트를 감지하여 PNG 이미지를 생성하고,
        (차트_이미지_경로, 설명_텍스트) 튜플을 반환합니다.
        """
        spec = cls.extract_chart_spec(ai_response)
        
        # 차트 사양을 직접 찾지 못했으나 사용자가 명시적으로 그래프/차트를 요청한 경우
        if not spec and any(k in user_prompt for k in ("그래프", "차트", "플롯", "도표", "chart", "graph")):
            # 기본 모의 데이터로 시각화 생성
            clean_title = re.sub(r"(해줘|삽입|그려|추가|만들어|작성)", "", user_prompt).strip()
            spec = {
                "chart_type": "bar",
                "title": f"{clean_title} 분석 그래프" if clean_title else "데이터 분석 그래프",
                "categories": ["1분기", "2분기", "3분기", "4분기"],
                "values": [120, 230, 195, 310],
                "xlabel": "구분",
                "ylabel": "수치",
            }

        if not spec:
            return None, ai_response

        try:
            chart_type = spec.get("chart_type", "bar")
            title = spec.get("title", "데이터 분석 그래프")
            categories = spec.get("categories", ["항목 1", "항목 2", "항목 3", "항목 4"])
            values = spec.get("values", [10, 20, 30, 40])
            xlabel = spec.get("xlabel", "")
            ylabel = spec.get("ylabel", "")

            # 값 float 변환 안전 처리
            clean_values = []
            for v in values:
                try:
                    clean_values.append(float(v))
                except Exception:
                    clean_values.append(0.0)

            img_path = cls.render_chart(
                chart_type=chart_type,
                title=title,
                categories=[str(c) for c in categories],
                values=clean_values,
                series=spec.get("series"),
                xlabel=xlabel,
                ylabel=ylabel,
            )

            # 응답 텍스트에서 ```chart ... ``` 원시 블록 제거하여 본문 텍스트 정리
            clean_text = re.sub(r"```chart[\s\S]*?```", "", ai_response).strip()
            return img_path, clean_text
        except Exception as exc:
            return None, f"{ai_response}\n\n[차트 생성 오류: {exc}]"
