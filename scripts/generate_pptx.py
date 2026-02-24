#!/usr/bin/env python3
"""
slides.md → PPTX 변환기 (템플릿 복제 방식)

템플릿 슬라이드를 복제하고 텍스트만 교체하여 디자인을 100% 유지합니다.

템플릿 슬라이드 구조 (가천대 템플릿 기준):
  - 슬라이드 1: 표지 (제목, 영문부제, 교수명, 학기)
  - 슬라이드 2: 목차 (01~04 번호 + 제목)
  - 슬라이드 3: 섹션 구분 (큰 번호 + 섹션 제목)
  - 슬라이드 4: 콘텐츠 (제목 + 본문 박스)
  - 슬라이드 5~: 다양한 레이아웃 변형

사용법:
    python scripts/generate_pptx.py
    python scripts/generate_pptx.py --input content/slides.md --output output/presentation.pptx
    python scripts/generate_pptx.py --template templates/my_template.pptx
"""

import argparse
import copy
import re
import os
import sys
from pathlib import Path
from datetime import datetime
from lxml import etree

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT


# === 스타일 상수 (템플릿 없을 때 폴백용) ===
BLUE_BAR_COLOR = RGBColor(0x1F, 0x4E, 0x79)
DARK_TEXT = RGBColor(0x33, 0x33, 0x33)
WHITE_TEXT = RGBColor(0xFF, 0xFF, 0xFF)

SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

FONT_TITLE = "맑은 고딕"
FONT_BODY = "맑은 고딕"


# ──────────────────────────────────────────
# 마크다운 파싱 (기존과 동일)
# ──────────────────────────────────────────

def parse_front_matter(text):
    """YAML front matter 파싱 (간이)"""
    meta = {}
    match = re.match(r'^---\s*\n(.*?)\n---', text, re.DOTALL)
    if match:
        for line in match.group(1).strip().split('\n'):
            if ':' in line:
                key, val = line.split(':', 1)
                meta[key.strip()] = val.strip()
        text = text[match.end():].strip()
    return meta, text


def parse_slides(text):
    """마크다운 텍스트를 슬라이드 리스트로 파싱"""
    slides = []
    current = None

    for line in text.split('\n'):
        if line.startswith('## '):
            if current:
                slides.append(current)
            title = line[3:].strip()
            current = {
                'title': title,
                'bullets': [],
                'notes': [],
                'images': [],
                'table': None,
                'is_title': '표지' in title,
                'is_thanks': '감사' in title,
            }
            continue

        if line.strip() == '---':
            continue

        if current is None:
            continue

        # 이미지
        img_match = re.search(r'<!-- image:\s*(.+?)\s*-->', line)
        if img_match:
            current['images'].append(img_match.group(1).strip())
            continue

        # 발표자 노트
        if line.startswith('> '):
            current['notes'].append(line[2:].strip())
            continue

        # 테이블
        if line.strip().startswith('|'):
            if current['table'] is None:
                current['table'] = []
            current['table'].append(line.strip())
            continue

        # 글머리 기호
        bullet_match = re.match(r'^(\s*)-\s+(.+)', line)
        if bullet_match:
            indent = len(bullet_match.group(1)) // 2
            text = bullet_match.group(2).strip()
            current['bullets'].append((indent, text))
            continue

        # 숫자 리스트
        num_match = re.match(r'^(\s*)\d+\.\s+(.+)', line)
        if num_match:
            indent = len(num_match.group(1)) // 2
            text = num_match.group(2).strip()
            current['bullets'].append((indent, text))
            continue

    if current:
        slides.append(current)

    return slides


def parse_table(table_lines):
    """마크다운 테이블 파싱 → 2D 리스트"""
    rows = []
    for line in table_lines:
        cells = [c.strip() for c in line.strip('|').split('|')]
        if all(re.match(r'^[-:]+$', c) for c in cells):
            continue
        rows.append(cells)
    return rows


def strip_md(text):
    """마크다운 **굵게** 제거, plain text 반환"""
    return re.sub(r'\*\*(.+?)\*\*', r'\1', text)


def bullets_to_text(bullets):
    """글머리 기호 리스트를 줄바꿈 텍스트로 변환"""
    lines = []
    for level, text in bullets:
        prefix = "  " * level + "• " if level > 0 else "• "
        lines.append(prefix + strip_md(text))
    return '\n'.join(lines)


# ──────────────────────────────────────────
# 템플릿 슬라이드 복제 엔진
# ──────────────────────────────────────────

def duplicate_slide(prs, slide_index):
    """템플릿의 slide_index번째 슬라이드를 복제하여 끝에 추가"""
    template_slide = prs.slides[slide_index]
    slide_layout = template_slide.slide_layout

    # 새 슬라이드 추가
    new_slide = prs.slides.add_slide(slide_layout)

    # 기존 placeholder 등 제거
    for shape in list(new_slide.shapes):
        sp = shape._element
        sp.getparent().remove(sp)

    # 템플릿 슬라이드의 모든 shape를 deep copy
    for shape in template_slide.shapes:
        el = copy.deepcopy(shape._element)
        new_slide.shapes._spTree.append(el)

    # 배경 복사
    src_bg = template_slide.background._element
    dst_bg = new_slide.background._element
    # bgPr (background properties) 복사
    nsmap = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
             'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'}
    src_bgPr = src_bg.find('p:bgPr', nsmap)
    if src_bgPr is not None:
        dst_bgPr = dst_bg.find('p:bgPr', nsmap)
        if dst_bgPr is not None:
            dst_bg.remove(dst_bgPr)
        dst_bg.append(copy.deepcopy(src_bgPr))

    return new_slide


def set_shape_text(slide, shape_name, new_text):
    """슬라이드에서 shape_name의 첫 번째 텍스트 프레임 내용을 교체 (서식 유지)"""
    for shape in slide.shapes:
        if shape.name == shape_name and shape.has_text_frame:
            tf = shape.text_frame
            if tf.paragraphs:
                # 첫 번째 paragraph의 첫 번째 run 텍스트만 교체
                p = tf.paragraphs[0]
                if p.runs:
                    p.runs[0].text = new_text
                    # 나머지 run 제거
                    for run in p.runs[1:]:
                        run._r.getparent().remove(run._r)
                else:
                    p.text = new_text
                # 나머지 paragraph 제거
                for extra_p in tf.paragraphs[1:]:
                    extra_p._p.getparent().remove(extra_p._p)
            return True
    return False


def set_shape_multiline(slide, shape_name, lines):
    """shape의 텍스트를 여러 줄로 교체 (첫 번째 paragraph의 서식 복제)"""
    for shape in slide.shapes:
        if shape.name == shape_name and shape.has_text_frame:
            tf = shape.text_frame
            if not tf.paragraphs:
                return

            # 첫 번째 paragraph를 서식 템플릿으로 사용
            template_p = tf.paragraphs[0]._p

            # 기존 paragraph 모두 제거
            p_parent = template_p.getparent()
            for p in list(tf.paragraphs):
                p._p.getparent().remove(p._p)

            # 새 paragraph 추가 (template 서식 복제)
            for i, line_text in enumerate(lines):
                new_p = copy.deepcopy(template_p)
                # run 텍스트 교체
                nsmap = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
                runs = new_p.findall('a:r', nsmap)
                if runs:
                    # 첫 번째 run에 텍스트 설정
                    t_elem = runs[0].find('a:t', nsmap)
                    if t_elem is not None:
                        t_elem.text = line_text
                    # 나머지 run 제거
                    for r in runs[1:]:
                        new_p.remove(r)
                else:
                    # run이 없으면 새로 만들기
                    r_elem = etree.SubElement(new_p, '{http://schemas.openxmlformats.org/drawingml/2006/main}r')
                    t_elem = etree.SubElement(r_elem, '{http://schemas.openxmlformats.org/drawingml/2006/main}t')
                    t_elem.text = line_text

                p_parent.append(new_p)

            return True
    return False


def find_shape_by_partial_name(slide, partial):
    """shape name에 partial이 포함된 shape 찾기"""
    for shape in slide.shapes:
        if partial.lower() in shape.name.lower():
            return shape
    return None


# ──────────────────────────────────────────
# 템플릿 기반 슬라이드 생성
# ──────────────────────────────────────────

def remove_template_slides(prs):
    """템플릿 기존 슬라이드 모두 제거"""
    while len(prs.slides) > 0:
        rId = prs.slides._sldIdLst[0].get(
            '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
        prs.part.drop_rel(rId)
        prs.slides._sldIdLst.remove(prs.slides._sldIdLst[0])


def analyze_template(prs):
    """템플릿 슬라이드 유형 분석 → 인덱스 매핑 반환"""
    mapping = {
        'title': 0,       # 표지
        'toc': 1,         # 목차
        'section': 2,     # 섹션 구분
        'content': 3,     # 콘텐츠 (기본)
    }

    # 추가 레이아웃 탐지 (슬라이드 수에 따라)
    n = len(prs.slides)
    if n > 4:
        mapping['content'] = 3  # 기본 콘텐츠는 항상 4번째

    # 다양한 콘텐츠 변형 수집
    content_variants = []
    for i in range(3, n):
        content_variants.append(i)
    mapping['content_variants'] = content_variants

    return mapping


class TemplateEngine:
    """템플릿 기반 프레젠테이션 생성 엔진"""

    def __init__(self, template_path):
        self.tpl = Presentation(template_path)
        self.mapping = analyze_template(self.tpl)
        self.tpl_slide_count = len(self.tpl.slides)

        # 각 슬라이드의 XML을 미리 저장
        self.slide_xmls = []
        self.slide_bgs = []
        for slide in self.tpl.slides:
            shapes_xml = []
            for shape in slide.shapes:
                shapes_xml.append(copy.deepcopy(shape._element))
            self.slide_xmls.append(shapes_xml)

            # 배경 저장
            nsmap = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'}
            bgPr = slide.background._element.find('p:bgPr', nsmap)
            self.slide_bgs.append(copy.deepcopy(bgPr) if bgPr is not None else None)

        # 출력용 프레젠테이션 생성 (템플릿에서 슬라이드 제거)
        self.prs = Presentation(template_path)
        remove_template_slides(self.prs)

    def _add_from_template(self, tpl_index):
        """템플릿 tpl_index번째 슬라이드를 복제하여 추가"""
        layout = self.tpl.slides[tpl_index].slide_layout
        # 레이아웃이 출력 prs에 없을 수 있으므로 첫 번째 레이아웃 사용
        try:
            new_slide = self.prs.slides.add_slide(self.prs.slide_layouts[0])
        except:
            new_slide = self.prs.slides.add_slide(self.prs.slide_layouts[0])

        # 기존 shapes 제거
        for shape in list(new_slide.shapes):
            sp = shape._element
            sp.getparent().remove(sp)

        # 템플릿 shapes 복사
        for el in self.slide_xmls[tpl_index]:
            new_slide.shapes._spTree.append(copy.deepcopy(el))

        # 배경 복사
        if self.slide_bgs[tpl_index] is not None:
            nsmap = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'}
            dst_bg = new_slide.background._element
            dst_bgPr = dst_bg.find('p:bgPr', nsmap)
            if dst_bgPr is not None:
                dst_bg.remove(dst_bgPr)
            dst_bg.append(copy.deepcopy(self.slide_bgs[tpl_index]))

        return new_slide

    def add_title_slide(self, meta):
        """표지 슬라이드 (템플릿 슬라이드 1 복제)"""
        slide = self._add_from_template(self.mapping['title'])

        title = meta.get('title', '')
        subtitle = meta.get('subtitle', '')
        author = meta.get('author', '')
        affiliation = meta.get('affiliation', '')
        date = meta.get('date', '')

        # Text 2 = 한글 제목
        set_shape_text(slide, 'Text 2', title)
        # Text 3 = 영문 부제
        set_shape_text(slide, 'Text 3', subtitle)
        # Text 5 = 교수명 | 소속 + 날짜
        author_line = f"{author}  |  {affiliation}" if affiliation else author
        set_shape_multiline(slide, 'Text 5', [author_line, date])
        # Text 1 = GACHON UNIVERSITY (그대로 유지)

        return slide

    def add_toc_slide(self, sections):
        """목차 슬라이드 (템플릿 슬라이드 2 복제)"""
        if self.tpl_slide_count < 2:
            return None

        slide = self._add_from_template(self.mapping['toc'])

        # 목차 항목 교체 (Text 4/5 = 01번, Text 8/9 = 02번, ...)
        toc_text_pairs = [
            ('Text 4', 'Text 5'),   # 01
            ('Text 8', 'Text 9'),   # 02
            ('Text 12', 'Text 13'), # 03
            ('Text 16', 'Text 17'), # 04
        ]

        for i, (num_name, title_name) in enumerate(toc_text_pairs):
            if i < len(sections):
                set_shape_text(slide, num_name, f"{i+1:02d}")
                # 목차 제목은 한글만 (영문 줄 제거)
                set_shape_multiline(slide, title_name, [sections[i]])
            else:
                set_shape_text(slide, num_name, '')
                set_shape_multiline(slide, title_name, [''])

        return slide

    def add_section_slide(self, section_num, section_title):
        """섹션 구분 슬라이드 (템플릿 슬라이드 3 복제)"""
        if self.tpl_slide_count < 3:
            return None

        slide = self._add_from_template(self.mapping['section'])

        # Text 0 = 섹션 번호 (큰 글씨)
        set_shape_text(slide, 'Text 0', f"{section_num:02d}")
        # Text 1 = 섹션 한글 제목
        set_shape_text(slide, 'Text 1', section_title)
        # Text 2 = 영문 제목 (비우거나 유지)
        set_shape_text(slide, 'Text 2', '')

        return slide

    def add_content_slide(self, title, body_text, section_label='', page_num=''):
        """콘텐츠 슬라이드 (템플릿 슬라이드 4 복제)"""
        tpl_idx = self.mapping['content']
        if tpl_idx >= self.tpl_slide_count:
            tpl_idx = min(3, self.tpl_slide_count - 1)

        slide = self._add_from_template(tpl_idx)

        # Text 1 = 슬라이드 제목
        set_shape_text(slide, 'Text 1', title)
        # Text 3 = 섹션 라벨 (우측 상단)
        if section_label:
            set_shape_text(slide, 'Text 3', section_label)
        # Text 5 = 본문 내용
        body_lines = body_text.split('\n') if body_text else ['']
        set_shape_multiline(slide, 'Text 5', body_lines)
        # Text 7 = 페이지 번호
        if page_num:
            set_shape_text(slide, 'Text 7', str(page_num))

        return slide

    def add_thanks_slide(self, meta):
        """감사 슬라이드 (템플릿 마지막 또는 표지 변형)"""
        # 템플릿에 인용 슬라이드(14번)가 있으면 사용, 없으면 표지 재활용
        quote_idx = min(13, self.tpl_slide_count - 1)
        slide = self._add_from_template(quote_idx)

        # 인용 텍스트 위치에 감사 메시지
        set_shape_text(slide, 'Text 1', '감사합니다')
        # 발표자 정보
        author = meta.get('author', '')
        affiliation = meta.get('affiliation', '')
        set_shape_text(slide, 'Text 3', f"{author} | {affiliation}")

        return slide

    def save(self, output_path):
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        self.prs.save(output_path)


# ──────────────────────────────────────────
# 폴백: 템플릿 없을 때 기본 스타일
# ──────────────────────────────────────────

def set_font(run, name=FONT_BODY, size=18, bold=False, color=DARK_TEXT):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def add_rich_text(tf, text, size=18, bold=False, color=DARK_TEXT, level=0):
    p = tf.add_paragraph()
    p.level = level
    p.space_after = Pt(4)
    pattern = re.compile(r'\*\*(.+?)\*\*')
    last_end = 0
    for m in pattern.finditer(text):
        if m.start() > last_end:
            run = p.add_run()
            run.text = text[last_end:m.start()]
            set_font(run, size=size, bold=bold, color=color)
        run = p.add_run()
        run.text = m.group(1)
        set_font(run, size=size, bold=True, color=color)
        last_end = m.end()
    if last_end < len(text):
        run = p.add_run()
        run.text = text[last_end:]
        set_font(run, size=size, bold=bold, color=color)
    return p


def fallback_generate(slides_data, meta, output_path):
    """템플릿 없이 기본 스타일로 생성"""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    layout = prs.slide_layouts[6]  # blank

    # 표지
    slide = prs.slides.add_slide(layout)
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = BLUE_BAR_COLOR
    txBox = slide.shapes.add_textbox(Inches(1.5), Inches(2.0), Inches(10), Inches(1.5))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = meta.get('title', '')
    set_font(run, name=FONT_TITLE, size=40, bold=True, color=WHITE_TEXT)

    # 콘텐츠 슬라이드
    for sd in slides_data:
        if sd['is_title']:
            continue
        slide = prs.slides.add_slide(layout)
        # 제목
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(12), Inches(0.8))
        p = title_box.text_frame.paragraphs[0]
        run = p.add_run()
        run.text = sd['title']
        set_font(run, name=FONT_TITLE, size=28, bold=True)
        # 본문
        if sd['bullets']:
            body_box = slide.shapes.add_textbox(Inches(0.7), Inches(1.2), Inches(11.5), Inches(5.5))
            body_box.text_frame.word_wrap = True
            for level, text in sd['bullets']:
                add_rich_text(body_box.text_frame, text, size=18, level=level)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    prs.save(output_path)
    return len(prs.slides)


# ──────────────────────────────────────────
# 메인 생성 로직
# ──────────────────────────────────────────

def generate(input_path, output_path, template_path=None, project_root=None):
    """메인 생성 함수"""
    with open(input_path, 'r', encoding='utf-8') as f:
        raw = f.read()

    meta, body = parse_front_matter(raw)
    print(f"[*] 메타데이터: {meta}")

    slides_data = parse_slides(body)
    print(f"[*] {len(slides_data)}개 슬라이드 파싱 완료")

    # 템플릿이 없으면 폴백
    if not template_path or not os.path.exists(template_path):
        print("[*] 템플릿 없음 — 기본 스타일 적용")
        count = fallback_generate(slides_data, meta, output_path)
        print(f"\n[OK] 저장 완료: {output_path}")
        print(f"     슬라이드 수: {count}")
        return

    print(f"[*] 템플릿 사용: {template_path}")
    engine = TemplateEngine(template_path)
    print(f"  [*] 템플릿 슬라이드 {engine.tpl_slide_count}개 분석 완료")

    # 콘텐츠 슬라이드만 필터링 (표지/감사 제외)
    content_slides = [s for s in slides_data if not s['is_title'] and not s['is_thanks']]
    thanks_slides = [s for s in slides_data if s['is_thanks']]

    # 1. 표지
    engine.add_title_slide(meta)
    print("  [+] 표지")

    # 2. 목차 (콘텐츠 슬라이드 제목들)
    toc_titles = [s['title'] for s in content_slides[:8]]  # 최대 8개
    engine.add_toc_slide(toc_titles)
    print("  [+] 목차")

    # 3. 콘텐츠 슬라이드
    page = 3
    for i, sd in enumerate(content_slides):
        body = ''
        if sd['bullets']:
            body = bullets_to_text(sd['bullets'])
        if sd['table']:
            table_data = parse_table(sd['table'])
            table_lines = []
            for row in table_data:
                table_lines.append(' | '.join(row))
            if body:
                body += '\n\n'
            body += '\n'.join(table_lines)

        engine.add_content_slide(
            title=sd['title'],
            body_text=body,
            section_label=meta.get('title', ''),
            page_num=str(page),
        )
        print(f"  [+] [{page}] {sd['title']}")
        page += 1

        # 발표자 노트
        if sd['notes']:
            slide = engine.prs.slides[-1]
            notes = slide.notes_slide
            tf = notes.notes_text_frame
            for note in sd['notes']:
                p = tf.add_paragraph()
                p.text = note

    # 4. 감사 슬라이드
    if thanks_slides:
        engine.add_thanks_slide(meta)
        print("  [+] 감사합니다")

    # 저장
    engine.save(output_path)
    total = len(engine.prs.slides)
    print(f"\n[OK] 저장 완료: {output_path}")
    print(f"     슬라이드 수: {total}")


def find_template(templates_dir):
    """templates 폴더에서 첫 번째 .pptx 파일 찾기"""
    if os.path.isdir(templates_dir):
        for f in os.listdir(templates_dir):
            if f.endswith('.pptx') and not f.startswith('~'):
                return os.path.join(templates_dir, f)
    return None


def main():
    parser = argparse.ArgumentParser(description='slides.md → PPTX 변환기')
    parser.add_argument('--input', '-i', default=None,
                        help='입력 마크다운 파일 (기본: content/slides.md)')
    parser.add_argument('--output', '-o', default=None,
                        help='출력 PPTX 파일 (기본: output/YYYYMMDD_제목.pptx)')
    parser.add_argument('--template', '-t', default=None,
                        help='템플릿 PPTX 파일 (기본: templates/ 폴더 자동 탐색)')
    args = parser.parse_args()

    script_dir = Path(__file__).resolve().parent
    project_root = script_dir.parent

    input_path = args.input or str(project_root / 'content' / 'slides.md')
    if not os.path.exists(input_path):
        print(f"[ERROR] 입력 파일을 찾을 수 없습니다: {input_path}")
        sys.exit(1)

    template_path = args.template
    if template_path is None:
        template_path = find_template(str(project_root / 'templates'))

    if args.output:
        output_path = args.output
    else:
        with open(input_path, 'r', encoding='utf-8') as f:
            m, _ = parse_front_matter(f.read())
        title = m.get('title', 'presentation')
        safe_title = re.sub(r'[^\w가-힣]', '_', title)
        date_str = datetime.now().strftime('%Y%m%d')
        output_path = str(project_root / 'output' / f'{date_str}_{safe_title}.pptx')

    print(f"[*] 입력: {input_path}")
    print(f"[*] 출력: {output_path}")
    print(f"[*] 프로젝트 루트: {project_root}")
    print()

    generate(input_path, output_path, template_path, str(project_root))


if __name__ == '__main__':
    main()
