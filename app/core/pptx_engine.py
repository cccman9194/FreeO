# -*- coding: utf-8 -*-
"""
pptx_engine.py - MS PowerPoint (.pptx) 슬라이드 읽기, 편집 및 프레젠테이션 생성 엔진
"""

import os
from typing import List, Dict, Optional, Any
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN


class PPTXDocument:
    def __init__(self, filepath: Optional[str] = None):
        self.filepath = filepath
        self.prs: Optional[Presentation] = None
        self.is_loaded = False
        
        if filepath and os.path.exists(filepath):
            self.load(filepath)

    def load(self, filepath: str):
        """PPTX 프레젠테이션을 로드합니다."""
        self.filepath = filepath
        self.prs = Presentation(filepath)
        self.is_loaded = True

    def get_slide_count(self) -> int:
        """총 슬라이드 수를 반환합니다."""
        if not self.prs:
            return 0
        return len(self.prs.slides)

    def get_slides_info(self) -> List[Dict[str, Any]]:
        """각 슬라이드의 제목과 본문 텍스트 정보를 추출하여 반환합니다."""
        if not self.prs:
            return []
        slides_info = []
        for i, slide in enumerate(self.prs.slides):
            title = ""
            texts = []
            if slide.shapes.title and slide.shapes.title.text:
                title = slide.shapes.title.text.strip()
            
            for shape in slide.shapes:
                if shape.has_text_frame and shape != slide.shapes.title:
                    shape_text = shape.text_frame.text.strip()
                    if shape_text:
                        texts.append(shape_text)
            
            slides_info.append({
                "index": i,
                "title": title or f"슬라이드 {i + 1}",
                "content": "\n".join(texts),
                "shape_count": len(slide.shapes)
            })
        return slides_info

    def get_full_text(self) -> str:
        """AI 컨텍스트용 전체 슬라이드 텍스트를 반환합니다."""
        if not self.prs:
            return ""
        lines = []
        for s in self.get_slides_info():
            lines.append(f"--- [슬라이드 {s['index'] + 1}: {s['title']}] ---")
            if s['content']:
                lines.append(s['content'])
        return "\n".join(lines)

    def set_slide_title(self, index: int, new_title: str):
        """특정 슬라이드의 제목을 갱신합니다."""
        if not self.prs or not (0 <= index < len(self.prs.slides)):
            return
        slide = self.prs.slides[index]
        if slide.shapes.title:
            slide.shapes.title.text = new_title

    def set_slide_content(self, index: int, new_content: str):
        """특정 슬라이드의 본문 텍스트를 갱신합니다."""
        if not self.prs or not (0 <= index < len(self.prs.slides)):
            return
        slide = self.prs.slides[index]
        for shape in slide.shapes:
            if shape.has_text_frame and shape != slide.shapes.title:
                shape.text_frame.text = new_content
                return
        
        # 본문 shape가 없는 경우 새로 추가
        left = Inches(1)
        top = Inches(2)
        width = Inches(8)
        height = Inches(4.5)
        txBox = slide.shapes.add_textbox(left, top, width, height)
        tf = txBox.text_frame
        tf.text = new_content

    def add_slide(self, title: str, content: str, layout_idx: int = 1):
        """새 슬라이드를 추가합니다 (layout_idx: 0=제목, 1=제목 및 내용)."""
        if not self.prs:
            self.prs = Presentation()
        
        slide_layout = self.prs.slide_layouts[layout_idx if layout_idx < len(self.prs.slide_layouts) else 1]
        slide = self.prs.slides.add_slide(slide_layout)
        
        if slide.shapes.title:
            slide.shapes.title.text = title
        
        # 본문 placeholder가 있으면 채우고, 없으면 텍스트박스 생성
        body_shape = None
        for shape in slide.placeholders:
            if shape != slide.shapes.title:
                body_shape = shape
                break
        
        if body_shape and body_shape.has_text_frame:
            body_shape.text_frame.text = content
        else:
            left = Inches(1)
            top = Inches(2)
            width = Inches(8)
            height = Inches(4.5)
            txBox = slide.shapes.add_textbox(left, top, width, height)
            tf = txBox.text_frame
            tf.text = content

        return slide

    def delete_slide(self, index: int) -> bool:
        """특정 인덱스의 슬라이드를 삭제합니다."""
        if not self.prs or not (0 <= index < len(self.prs.slides)):
            return False
        rId = self.prs.slides._sldIdLst[index].rId
        self.prs.part.drop_rel(rId)
        del self.prs.slides._sldIdLst[index]
        return True

    def remove_slide(self, index: int) -> bool:
        return self.delete_slide(index)

    def add_image_to_slide(self, index: int, img_path: str, left_in: float = 5.6, top_in: float = 2.0, width_in: float = 3.8) -> bool:
        """지정된 슬라이드에 이미지 또는 차트 PNG를 삽입합니다."""
        if not self.prs or not (0 <= index < len(self.prs.slides)) or not os.path.isfile(img_path):
            return False
        slide = self.prs.slides[index]
        slide.shapes.add_picture(img_path, Inches(left_in), Inches(top_in), width=Inches(width_in))
        return True

    def move_slide(self, old_index: int, new_index: int) -> bool:
        """슬라이드의 순서를 변경합니다."""
        if not self.prs or not (0 <= old_index < len(self.prs.slides)) or not (0 <= new_index < len(self.prs.slides)):
            return False
        sldIdLst = self.prs.slides._sldIdLst
        elem = sldIdLst[old_index]
        sldIdLst.remove(elem)
        sldIdLst.insert(new_index, elem)
        return True

    def save(self, filepath: Optional[str] = None):
        """프레젠테이션을 저장합니다."""
        target = filepath or self.filepath
        if not target:
            raise ValueError("저장할 파일 경로가 없습니다.")
        if not self.prs:
            self.prs = Presentation()
        self.prs.save(target)
        self.filepath = target

    @classmethod
    def create_deck_from_sections(
        cls,
        output_path: str,
        deck_title: str,
        sections: List[Dict[str, Any]],
        subtitle: str = "Free Office 3.0 AI 자동 생성 프레젠테이션",
    ) -> "PPTXDocument":
        """문서 섹션 리스트([{'title': ..., 'content': ..., 'image': ...}])로부터 완성된 PPTX 덱을 생성합니다."""
        inst = cls()
        inst.prs = Presentation()
        # 와이드스크린 16:9 비율 설정
        inst.prs.slide_width = Inches(13.333)
        inst.prs.slide_height = Inches(7.5)

        title_slide = inst.prs.slides.add_slide(inst.prs.slide_layouts[0])
        if title_slide.shapes.title:
            title_slide.shapes.title.text = deck_title
        if len(title_slide.placeholders) > 1:
            title_slide.placeholders[1].text = subtitle

        for sec in sections:
            s_title = str(sec.get("title", "주요 내용")).strip() or "주요 내용"
            s_content = str(sec.get("content", "")).strip()
            slide = inst.add_slide(s_title, s_content, layout_idx=1)
            img_path = sec.get("image")
            if img_path and os.path.isfile(img_path):
                try:
                    slide.shapes.add_picture(img_path, Inches(7.2), Inches(1.8), width=Inches(5.4))
                except Exception:
                    pass

        parent_dir = os.path.dirname(os.path.abspath(output_path))
        if parent_dir:
            os.makedirs(parent_dir, exist_ok=True)
        inst.save(output_path)
        inst.is_loaded = True
        return inst

    @classmethod
    def create_blank(cls, output_path: str, title: str = "새 프레젠테이션") -> "PPTXDocument":
        """기본 슬라이드가 포함된 새 프레젠테이션을 생성합니다."""
        inst = cls()
        inst.prs = Presentation()
        
        # 1. 제목 슬라이드
        title_slide = inst.prs.slides.add_slide(inst.prs.slide_layouts[0])
        title_slide.shapes.title.text = title
        if len(title_slide.placeholders) > 1:
            title_slide.placeholders[1].text = "AI 오피스 프레젠테이션 문서"

        # 2. 본문 슬라이드
        inst.add_slide("개요 및 목표", "• 핵심 전략 수립\n• 효율적인 협업 체계 구축\n• AI 기반 스마트 오피스 완성")
        inst.save(output_path)
        inst.is_loaded = True
        return inst
