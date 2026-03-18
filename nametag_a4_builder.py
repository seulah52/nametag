"""
A4 가로 1페이지에 명찰 2열 배치, 재단선·좌상단 로고·배경(bg.png 또는 기하학 패턴).
"""
from __future__ import annotations

import os
from io import BytesIO
from pathlib import Path
from typing import BinaryIO

import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Mm, Pt

# =============================================================================
# 디자인 설정 (여기만 수정하면 됩니다)
# =============================================================================

# 슬라이드: A4 가로 (mm)
SLIDE_WIDTH_MM = 297
SLIDE_HEIGHT_MM = 210

# 페이지 여백·명찰 간격 (mm)
PAGE_MARGIN_MM = 10
GAP_BETWEEN_CARDS_MM = 6
# 명찰 세로 높이 (mm) — 남는 세로는 위아래 균등 배치
CARD_HEIGHT_MM = 182

# 기하학 패턴 색 (bg.png 없을 때)
GEO_COLOR_BASE = (245, 250, 255)
GEO_COLOR_SKY_1 = (175, 210, 240)
GEO_COLOR_SKY_2 = (140, 185, 230)
GEO_COLOR_CORNER = (45, 85, 130)

# 텍스트
DEPT_FONT_PT = 28
NAME_FONT_PT = 56
TEXT_COLOR_RGB = (20, 50, 90)
# 폰트에 맞는 텍스트 영역 높이(mm)
DEPT_TEXT_BOX_MM = 20
NAME_TEXT_BOX_MM = 40
TEXT_GAP_MM = 4
FONT_NAME = "Malgun Gothic"  # 고딕 (없으면 Arial 등으로 대체 가능)

# 로고: 명찰 카드 왼쪽 상단 (작게)
LOGO_CORNER_WIDTH_MM = 32  # 표시 너비(mm), 비율 유지
LOGO_CORNER_INSET_MM = 5  # 카드 왼쪽·위쪽 여백(mm)

# 배경 이미지 파일명 (프로젝트 루트 또는 바이트 업로드 우선)
BG_IMAGE_PATH = "bg.png"
LOGO_IMAGE_PATH = "logo.png"

# 재단선
CROP_MARK_LEN_MM = 4.0
CROP_LINE_PT = 0.35
CROP_COLOR_RGB = (40, 40, 40)

# 하단 장식 띠 (레퍼런스 느낌, 선택)
FOOTER_BAND_HEIGHT_MM = 14
FOOTER_BAND_RGB = (24, 52, 88)


# =============================================================================
# 데이터
# =============================================================================


def load_employees_excel(source: str | BinaryIO) -> pd.DataFrame:
    if isinstance(source, str):
        df = pd.read_excel(source, engine="openpyxl")
    else:
        source.seek(0)
        df = pd.read_excel(source, engine="openpyxl")
    required = {"부서", "이름"}
    missing = required - set(df.columns.astype(str))
    if missing:
        raise ValueError(f"엑셀에 필요한 컬럼이 없습니다: {missing}")
    df = df[["부서", "이름"]].copy()
    df["부서"] = df["부서"].astype(str).str.strip()
    df["이름"] = df["이름"].astype(str).str.strip()
    df = df.drop_duplicates(subset=["부서", "이름"], keep="first").reset_index(drop=True)
    return df


def _rgb(c: tuple[int, int, int]) -> RGBColor:
    return RGBColor(c[0], c[1], c[2])


def _make_small_logo_png(logo_bytes: bytes, max_w_mm: float) -> bytes:
    """좌상단용 작은 로고 PNG(비율 유지, 선명)"""
    im = Image.open(BytesIO(logo_bytes)).convert("RGBA")
    max_px = max(32, int(max_w_mm * 11))
    im.thumbnail((max_px, max_px), Image.Resampling.LANCZOS)
    out = BytesIO()
    im.save(out, format="PNG")
    out.seek(0)
    return out.getvalue()


def _draw_thin_line(
    slide,
    x0: int,
    y0: int,
    x1: int,
    y1: int,
) -> None:
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x0, y0, x1, y1)
    conn.line.width = Pt(CROP_LINE_PT)
    conn.line.color.rgb = _rgb(CROP_COLOR_RGB)


def _draw_crop_around_rect(
    slide,
    left: int,
    top: int,
    w: int,
    h: int,
    extend: int,
) -> None:
    """사각형 외곽에 L형 재단선 틱"""
    le = extend
    # 좌상
    _draw_thin_line(slide, left - le, top, left, top)
    _draw_thin_line(slide, left, top - le, left, top)
    # 우상
    _draw_thin_line(slide, left + w, top, left + w + le, top)
    _draw_thin_line(slide, left + w, top - le, left + w, top)
    # 좌하
    _draw_thin_line(slide, left - le, top + h, left, top + h)
    _draw_thin_line(slide, left, top + h, left, top + h + le)
    # 우하
    _draw_thin_line(slide, left + w, top + h, left + w + le, top + h)
    _draw_thin_line(slide, left + w, top + h, left + w, top + h + le)


def _draw_gap_center_crop(
    slide,
    x_center: int,
    y0: int,
    y1: int,
    half: int,
) -> None:
    """두 명찰 사이 중앙 세로 재단 표시"""
    _draw_thin_line(slide, x_center, y0 - half, x_center, y0 + half)
    _draw_thin_line(slide, x_center, y1 - half, x_center, y1 + half)


def _fill_geometric_background(slide, left: int, top: int, w: int, h: int) -> None:
    base = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, w, h)
    base.fill.solid()
    base.fill.fore_color.rgb = _rgb(GEO_COLOR_BASE)
    base.line.fill.background()

    strip_h = max(h // 8, int(Mm(12)))
    s1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left - int(Mm(8)), top + h // 6, w + int(Mm(16)), strip_h)
    s1.rotation = -22
    s1.fill.solid()
    s1.fill.fore_color.rgb = _rgb(GEO_COLOR_SKY_1)
    s1.line.fill.background()

    s2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left - int(Mm(5)), top + h * 2 // 3, w + int(Mm(12)), strip_h // 2)
    s2.rotation = 18
    s2.fill.solid()
    s2.fill.fore_color.rgb = _rgb(GEO_COLOR_SKY_2)
    s2.line.fill.background()

    tri = slide.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, left + w - int(Mm(28)), top, int(Mm(28)), int(Mm(28)))
    tri.fill.solid()
    tri.fill.fore_color.rgb = _rgb(GEO_COLOR_CORNER)
    tri.line.fill.background()

    tri2 = slide.shapes.add_shape(
        MSO_SHAPE.RIGHT_TRIANGLE, left, top + h - int(Mm(32)), int(Mm(32)), int(Mm(32))
    )
    tri2.rotation = 180
    tri2.fill.solid()
    tri2.fill.fore_color.rgb = _rgb(GEO_COLOR_CORNER)
    tri2.line.fill.background()


def _fill_bg_image(slide, left: int, top: int, w: int, h: int, bg_bytes: bytes) -> None:
    stream = BytesIO(bg_bytes)
    stream.seek(0)
    pic = slide.shapes.add_picture(stream, left, top, width=w)
    pic.width = w
    pic.height = h
    pic.left = left
    pic.top = top


def _add_footer_band(slide, left: int, top: int, w: int) -> None:
    fh = int(Mm(FOOTER_BAND_HEIGHT_MM))
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top - fh, w, fh)
    bar.fill.solid()
    bar.fill.fore_color.rgb = _rgb(FOOTER_BAND_RGB)
    bar.line.fill.background()


def _add_card_text(
    slide,
    cx: int,
    cy_top: int,
    w: int,
    dept: str,
    name: str,
) -> None:
    gap = int(Mm(TEXT_GAP_MM))
    dept_h = int(Mm(DEPT_TEXT_BOX_MM))
    name_h = int(Mm(NAME_TEXT_BOX_MM))
    left = cx - w // 2
    dept_box = slide.shapes.add_textbox(left, cy_top, w, dept_h)
    tf = dept_box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = dept
    p.alignment = PP_ALIGN.CENTER
    p.font.name = FONT_NAME
    p.font.size = Pt(DEPT_FONT_PT)
    p.font.bold = False
    p.font.color.rgb = _rgb(TEXT_COLOR_RGB)

    name_box = slide.shapes.add_textbox(left, cy_top + dept_h + gap, w, name_h)
    tf2 = name_box.text_frame
    tf2.word_wrap = True
    tf2.vertical_anchor = MSO_ANCHOR.MIDDLE
    p2 = tf2.paragraphs[0]
    p2.text = name
    p2.alignment = PP_ALIGN.CENTER
    p2.font.name = FONT_NAME
    p2.font.size = Pt(NAME_FONT_PT)
    p2.font.bold = True
    p2.font.color.rgb = _rgb(TEXT_COLOR_RGB)


def _draw_one_nametag(
    slide,
    left: int,
    top: int,
    w: int,
    h: int,
    dept: str | None,
    name: str | None,
    logo_png: bytes | None,
    bg_bytes: bytes | None,
) -> None:
    if bg_bytes:
        try:
            _fill_bg_image(slide, left, top, w, h, bg_bytes)
        except Exception:
            _fill_geometric_background(slide, left, top, w, h)
    else:
        _fill_geometric_background(slide, left, top, w, h)

    if logo_png:
        stream = BytesIO(logo_png)
        stream.seek(0)
        inset = int(Mm(LOGO_CORNER_INSET_MM))
        pic = slide.shapes.add_picture(
            stream, left + inset, top + inset, width=int(Mm(LOGO_CORNER_WIDTH_MM))
        )

    foot_top = top + h
    _add_footer_band(slide, left, foot_top, w)

    if dept and name:
        fh = int(Mm(FOOTER_BAND_HEIGHT_MM))
        gap = int(Mm(TEXT_GAP_MM))
        dept_h = int(Mm(DEPT_TEXT_BOX_MM))
        name_h = int(Mm(NAME_TEXT_BOX_MM))
        block = dept_h + gap + name_h
        avail = h - fh
        cy_top = top + max(int(Mm(2)), (avail - block) // 2)
        _add_card_text(slide, left + w // 2, cy_top, w - int(Mm(8)), dept, name)


def _blank_layout(prs: Presentation):
    for layout in prs.slide_layouts:
        n = (layout.name or "").lower()
        if "blank" in n or "빈" in (layout.name or ""):
            return layout
    return prs.slide_layouts[-1]


def _clear_shapes(slide) -> None:
    for sh in list(slide.shapes):
        slide.shapes._spTree.remove(sh.element)


def build_a4_two_up_pptx_bytes(
    df: pd.DataFrame,
    logo_bytes: bytes | None = None,
    bg_bytes: bytes | None = None,
) -> bytes:
    """직원 표 → A4 가로 2열 명찰 PPT 바이트"""
    if df.empty:
        raise ValueError("직원 데이터가 없습니다.")

    logo_src = logo_bytes
    if logo_src is None and Path(LOGO_IMAGE_PATH).is_file():
        logo_src = Path(LOGO_IMAGE_PATH).read_bytes()
    corner_logo: bytes | None = None
    if logo_src:
        corner_logo = _make_small_logo_png(logo_src, LOGO_CORNER_WIDTH_MM)

    bg_src = bg_bytes
    if bg_src is None and Path(BG_IMAGE_PATH).is_file():
        bg_src = Path(BG_IMAGE_PATH).read_bytes()

    prs = Presentation()
    prs.slide_width = int(Mm(SLIDE_WIDTH_MM))
    prs.slide_height = int(Mm(SLIDE_HEIGHT_MM))
    layout = _blank_layout(prs)

    inner_w = SLIDE_WIDTH_MM - 2 * PAGE_MARGIN_MM
    gap = GAP_BETWEEN_CARDS_MM
    card_w_mm = (inner_w - gap) / 2.0
    card_h = int(Mm(CARD_HEIGHT_MM))
    margin = int(Mm(PAGE_MARGIN_MM))
    card_w = int(Mm(card_w_mm))
    vert_space = int(Mm(SLIDE_HEIGHT_MM)) - 2 * margin - card_h
    card_top = margin + max(0, vert_space // 2)

    rows: list[tuple[str, str]] = list(zip(df["부서"].tolist(), df["이름"].tolist()))
    pairs: list[tuple[tuple[str, str] | None, tuple[str, str] | None]] = []
    for i in range(0, len(rows), 2):
        a = rows[i]
        b = rows[i + 1] if i + 1 < len(rows) else None
        pairs.append((a, b))

    ext = int(Mm(CROP_MARK_LEN_MM))
    half_tick = int(Mm(2))
    gap_center_x = margin + card_w + int(Mm(gap / 2.0))

    for left_person, right_person in pairs:
        slide = prs.slides.add_slide(layout)
        _clear_shapes(slide)

        bg_slide = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
        )
        bg_slide.fill.solid()
        bg_slide.fill.fore_color.rgb = RGBColor(255, 255, 255)
        bg_slide.line.fill.background()

        x_left = margin
        x_right = margin + card_w + int(Mm(gap))

        if left_person:
            _draw_one_nametag(
                slide, x_left, card_top, card_w, card_h,
                left_person[0], left_person[1], corner_logo, bg_src,
            )
        else:
            _draw_one_nametag(
                slide, x_left, card_top, card_w, card_h, None, None, corner_logo, bg_src
            )

        if right_person:
            _draw_one_nametag(
                slide, x_right, card_top, card_w, card_h,
                right_person[0], right_person[1], corner_logo, bg_src,
            )
        else:
            _draw_one_nametag(
                slide, x_right, card_top, card_w, card_h, None, None, corner_logo, bg_src
            )

        _draw_crop_around_rect(slide, x_left, card_top, card_w, card_h, ext)
        _draw_crop_around_rect(slide, x_right, card_top, card_w, card_h, ext)
        _draw_gap_center_crop(
            slide, gap_center_x, card_top + ext, card_top + card_h - ext, half_tick
        )

    buf = BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()


def slide_count_for_n_people(n: int) -> int:
    return (n + 1) // 2 if n else 0


def main_cli() -> None:
    """data.xlsx → output_a4.pptx (프로젝트 루트)"""
    path = Path("data.xlsx")
    if not path.is_file():
        raise SystemExit("data.xlsx 파일이 없습니다.")
    df = load_employees_excel(str(path))
    out = Path("output_a4.pptx")
    out.write_bytes(build_a4_two_up_pptx_bytes(df))
    print(f"저장: {out} ({slide_count_for_n_people(len(df))}장)")


if __name__ == "__main__":
    main_cli()
