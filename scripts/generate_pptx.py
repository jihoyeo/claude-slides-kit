#!/usr/bin/env python3
"""
slides.md → PPTX 변환기

사용법:
    python scripts/generate_pptx.py
    python scripts/generate_pptx.py --input content/slides.md --output output/presentation.pptx
    python scripts/generate_pptx.py --template templates/my_template.pptx

slides.md 포맷:
    - YAML front matter (---로 감싸기): title, subtitle, author, affiliation, date
    - ## 로 시작하는 줄 = 새 슬라이드 제목
    - - 로 시작하는 줄 = 글머리 기호
    - | 테이블 = 표 (간이 지원)
    - > 로 시작하는 줄 = 발표자 노트
    - <!-- image: path --> = 이미지 삽입
    - --- = 슬라이드 구분 (## 없이 단독 사용 시)
"""

import argparse
import re
import os
import sys
from pathlib import Path
from datetime import datetime

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE


# === 스타일 상수 ===
BLUE_BAR_COLOR = RGBColor(0x1F, 0x4E, 0x79)      # 청색 세로 바
GRAY_HEADER_COLOR = RGBColor(0xD9, 0xD9, 0xD9)    # 회색 헤더 배경
DARK_TEXT = RGBColor(0x33, 0x33, 0x33)             # 본문 텍스트
WHITE_TEXT = RGBColor(0xFF, 0xFF, 0xFF)
ACCENT_BLUE = RGBColor(0x2E, 0x75, 0xB6)          # 강조 청색

SLIDE_WIDTH = Inches(13.333)   # 16:9 와이드스크린
SLIDE_HEIGHT = Inches(7.5)

FONT_TITLE = "맑은 고딕"
FONT_BODY = "맑은 고딕"
FONT_FALLBACK = "Arial"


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
        # 슬라이드 제목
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
                'layout_hint': None,
            }
            # 레이아웃 힌트
            if '<!-- layout:' in line:
                m = re.search(r'<!-- layout:\s*(\w+)', line)
                if m:
                    current['layout_hint'] = m.group(1)
            continue

        # --- 만으로 슬라이드 구분 (front matter 제외)
        if line.strip() == '---':
            continue

        if current is None:
            # 표지 전 라인은 무시 (이미 front matter에서 처리)
            # 단, # 으로 시작하면 표지 콘텐츠로 취급
            if line.startswith('# ') and not line.startswith('## '):
                # 무시 — front matter의 title 사용
                pass
            continue

        # 레이아웃 힌트 (인라인)
        if '<!-- layout:' in line:
            m = re.search(r'<!-- layout:\s*(\w+)', line)
            if m:
                current['layout_hint'] = m.group(1)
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

        # 테이블 (간이: | 로 시작하는 연속 줄)
        if line.strip().startswith('|'):
            if current['table'] is None:
                current['table'] = []
            current['table'].append(line.strip())
            continue

        # 글머리 기호
        bullet_match = re.match(r'^(\s*)-\s+(.+)', line)
        if bullet_match:
            indent = len(bullet_match.group(1)) // 2  # 들여쓰기 레벨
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

        # 빈 줄이나 기타: 무시
        # ### 부제목 등은 별도 처리하지 않음 (표지에서 사용)

    if current:
        slides.append(current)

    return slides


def parse_table(table_lines):
    """마크다운 테이블 파싱 → 2D 리스트"""
    rows = []
    for line in table_lines:
        cells = [c.strip() for c in line.strip('|').split('|')]
        # 구분선 (---) 무시
        if all(re.match(r'^[-:]+$', c) for c in cells):
            continue
        rows.append(cells)
    return rows


def strip_md_formatting(text):
    """마크다운 굵게/이탤릭 제거 후 텍스트 반환 (서식 정보 포함)"""
    segments = []
    pattern = re.compile(r'\*\*(.+?)\*\*')
    last_end = 0
    for m in pattern.finditer(text):
        if m.start() > last_end:
            segments.append((text[last_end:m.start()], False))
        segments.append((m.group(1), True))
        last_end = m.end()
    if last_end < len(text):
        segments.append((text[last_end:], False))
    return segments


def set_font(run, name=FONT_BODY, size=18, bold=False, color=DARK_TEXT):
    """폰트 설정 헬퍼"""
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def add_rich_text(tf, text, size=18, bold=False, color=DARK_TEXT, level=0):
    """마크다운 굵게 처리를 포함한 텍스트 추가"""
    p = tf.add_paragraph()
    p.level = level
    p.space_after = Pt(4)

    segments = strip_md_formatting(text)
    for seg_text, is_bold in segments:
        run = p.add_run()
        run.text = seg_text
        set_font(run, size=size, bold=bold or is_bold, color=color)

    return p


def add_blue_bar(slide):
    """왼쪽 청색 세로 바 추가"""
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        left=0, top=0,
        width=Inches(0.4), height=SLIDE_HEIGHT
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = BLUE_BAR_COLOR
    bar.line.fill.background()
    return bar


def add_gray_header(slide):
    """상단 회색 헤더 바 추가"""
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        left=Inches(0.4), top=0,
        width=SLIDE_WIDTH - Inches(0.4), height=Inches(1.1)
    )
    header.fill.solid()
    header.fill.fore_color.rgb = GRAY_HEADER_COLOR
    header.line.fill.background()
    return header


def create_title_slide(prs, meta):
    """표지 슬라이드 생성"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

    # 배경색
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = BLUE_BAR_COLOR

    # 제목
    title = meta.get('title', 'Presentation')
    txBox = slide.shapes.add_textbox(
        Inches(1.5), Inches(2.0), Inches(10), Inches(1.5)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = title
    set_font(run, name=FONT_TITLE, size=40, bold=True, color=WHITE_TEXT)

    # 부제목
    subtitle = meta.get('subtitle', '')
    if subtitle:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        p2.space_before = Pt(12)
        run2 = p2.add_run()
        run2.text = subtitle
        set_font(run2, name=FONT_TITLE, size=24, color=WHITE_TEXT)

    # 발표자 정보
    info_box = slide.shapes.add_textbox(
        Inches(1.5), Inches(5.0), Inches(10), Inches(1.5)
    )
    tf2 = info_box.text_frame
    tf2.word_wrap = True
    author = meta.get('author', '')
    affiliation = meta.get('affiliation', '')
    date = meta.get('date', datetime.now().strftime('%Y-%m-%d'))

    for text in [author, affiliation, date]:
        if text:
            p = tf2.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            run.text = text
            set_font(run, size=18, color=WHITE_TEXT)

    return slide


def create_content_slide(prs, slide_data, project_root):
    """일반 콘텐츠 슬라이드 생성"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

    # 청색 바 + 회색 헤더
    add_blue_bar(slide)
    add_gray_header(slide)

    # 제목
    title_box = slide.shapes.add_textbox(
        Inches(0.7), Inches(0.15), Inches(11), Inches(0.85)
    )
    tf_title = title_box.text_frame
    tf_title.word_wrap = True
    p = tf_title.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = slide_data['title']
    set_font(run, name=FONT_TITLE, size=28, bold=True, color=DARK_TEXT)

    # 콘텐츠 영역 계산
    content_top = Inches(1.3)
    content_left = Inches(0.7)
    content_width = Inches(11.5)
    content_height = Inches(5.5)

    has_table = slide_data['table'] is not None
    has_image = len(slide_data['images']) > 0

    # 이미지가 있으면 콘텐츠 영역 줄이기
    if has_image:
        content_width = Inches(7.0)

    # 글머리 기호
    if slide_data['bullets']:
        txt_box = slide.shapes.add_textbox(
            content_left, content_top, content_width, content_height
        )
        tf = txt_box.text_frame
        tf.word_wrap = True

        for i, (level, text) in enumerate(slide_data['bullets']):
            add_rich_text(tf, text, size=18, level=level, color=DARK_TEXT)

    # 테이블
    if has_table:
        table_data = parse_table(slide_data['table'])
        if table_data:
            rows = len(table_data)
            cols = len(table_data[0]) if table_data else 1

            tbl_top = content_top
            if slide_data['bullets']:
                # 글머리 기호 아래에 배치
                bullet_count = len(slide_data['bullets'])
                tbl_top = content_top + Inches(bullet_count * 0.4 + 0.3)

            table_shape = slide.shapes.add_table(
                rows, cols,
                content_left, tbl_top,
                content_width, Inches(min(rows * 0.5, 4.0))
            )
            table = table_shape.table

            for r, row_data in enumerate(table_data):
                for c, cell_text in enumerate(row_data):
                    if c < cols:
                        cell = table.cell(r, c)
                        cell.text = cell_text.strip()
                        for para in cell.text_frame.paragraphs:
                            para.font.size = Pt(14)
                            para.font.name = FONT_BODY
                            if r == 0:
                                para.font.bold = True
                                para.font.color.rgb = WHITE_TEXT

                # 헤더 행 색상
                if r == 0:
                    for c in range(cols):
                        cell = table.cell(0, c)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = BLUE_BAR_COLOR

    # 이미지
    if has_image:
        for i, img_path in enumerate(slide_data['images']):
            full_path = os.path.join(project_root, img_path)
            if os.path.exists(full_path):
                try:
                    slide.shapes.add_picture(
                        full_path,
                        Inches(8.5), content_top + Inches(i * 3.0),
                        width=Inches(4.0)
                    )
                except Exception as e:
                    print(f"  [!] 이미지 삽입 실패: {img_path} — {e}")
            else:
                print(f"  [!] 이미지 파일 없음: {full_path}")

    # 발표자 노트
    if slide_data['notes']:
        notes_slide = slide.notes_slide
        tf_notes = notes_slide.notes_text_frame
        for note in slide_data['notes']:
            p = tf_notes.add_paragraph()
            p.text = note

    return slide


def create_thanks_slide(prs, slide_data):
    """감사합니다 슬라이드"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = BLUE_BAR_COLOR

    txBox = slide.shapes.add_textbox(
        Inches(1.5), Inches(2.5), Inches(10), Inches(1.5)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = slide_data['title']
    set_font(run, name=FONT_TITLE, size=44, bold=True, color=WHITE_TEXT)

    # 연락처 등 추가 내용
    if slide_data['bullets']:
        info_box = slide.shapes.add_textbox(
            Inches(1.5), Inches(4.0), Inches(10), Inches(2.5)
        )
        tf2 = info_box.text_frame
        tf2.word_wrap = True
        for _, text in slide_data['bullets']:
            segments = strip_md_formatting(text)
            p = tf2.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            for seg_text, is_bold in segments:
                run = p.add_run()
                run.text = seg_text
                set_font(run, size=20, bold=is_bold, color=WHITE_TEXT)

    return slide


def generate(input_path, output_path, template_path=None, project_root=None):
    """메인 생성 함수"""
    # 입력 파일 읽기
    with open(input_path, 'r', encoding='utf-8') as f:
        raw = f.read()

    # front matter 파싱
    meta, body = parse_front_matter(raw)
    print(f"[*] 메타데이터: {meta}")

    # 슬라이드 파싱
    slides = parse_slides(body)
    print(f"[*] {len(slides)}개 슬라이드 파싱 완료")

    # 프레젠테이션 생성
    if template_path and os.path.exists(template_path):
        print(f"[*] 템플릿 사용: {template_path}")
        prs = Presentation(template_path)
    else:
        print("[*] 기본 스타일 적용 (청색 바 + 회색 헤더)")
        prs = Presentation()

    # 슬라이드 크기 (16:9)
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    if project_root is None:
        project_root = str(Path(input_path).parent.parent)

    # 표지 생성
    create_title_slide(prs, meta)
    print("  [+] 표지 슬라이드 생성")

    # 각 슬라이드 생성
    for i, sd in enumerate(slides):
        if sd['is_title']:
            continue  # 표지는 이미 생성
        elif sd['is_thanks']:
            create_thanks_slide(prs, sd)
            print(f"  [+] [{i+1}] {sd['title']} (감사 슬라이드)")
        else:
            create_content_slide(prs, sd, project_root)
            print(f"  [+] [{i+1}] {sd['title']}")

    # 저장
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    prs.save(output_path)
    print(f"\n[OK] 저장 완료: {output_path}")
    print(f"     슬라이드 수: {len(prs.slides)}")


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

    # 프로젝트 루트 결정
    script_dir = Path(__file__).resolve().parent
    project_root = script_dir.parent

    # 입력 파일
    input_path = args.input or str(project_root / 'content' / 'slides.md')
    if not os.path.exists(input_path):
        print(f"[ERROR] 입력 파일을 찾을 수 없습니다: {input_path}")
        sys.exit(1)

    # 템플릿
    template_path = args.template
    if template_path is None:
        template_path = find_template(str(project_root / 'templates'))

    # 출력 파일
    if args.output:
        output_path = args.output
    else:
        # 메타데이터에서 제목 추출
        with open(input_path, 'r', encoding='utf-8') as f:
            meta, _ = parse_front_matter(f.read())
        title = meta.get('title', 'presentation')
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
