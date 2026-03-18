"""

엑셀 직원 명단을 읽어 명찰 슬라이드를 생성합니다.

(부서·이름 중복 제거, 로고·폰트·배경·테두리 반영)

"""

from __future__ import annotations

import os
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from typing import BinaryIO



import pandas as pd

from pptx import Presentation

from pptx.dml.color import RGBColor

from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from pptx.util import Emu, Inches, Pt



# ---------------------------------------------------------------------------

# 레이아웃 모드: False면 코드로 명찰 디자인 생성, True면 template.pptx 복제+플레이스홀더만 치환

USE_LEGACY_TEMPLATE_MODE = False



# ---------------------------------------------------------------------------

# 슬라이드 크기 (명찰 세로형에 가깝게; 필요 시 가로형으로 Inches(10), Inches(5.625) 등으로 변경)

SLIDE_WIDTH = Inches(7.5)

SLIDE_HEIGHT = Inches(10.0)



# ---------------------------------------------------------------------------

# 로고 (상단 헤더 띠 안에서 가로 중앙; 크기·세로 위치 변수화)

LOGO_PATH = "logo.png"

LOGO_DISPLAY_WIDTH = Inches(2.0)  # 표시 너비(비율에 맞춰 높이 자동)

# 헤더 띠 상단에서 로고까지 오프셋 (None이면 띠 안 세로 중앙)

LOGO_TOP_IN_HEADER: int | None = None  # 예: int(Inches(0.15))

# 가로 중앙 정렬 후 추가 이동(EMU, 음수 가능)

LOGO_LEFT_OFFSET = 0



# ---------------------------------------------------------------------------

# 푸른 계열 배경·헤더·명찰 카드 (레퍼런스: 전문적인 톤)

SLIDE_BG_RGB = (52, 96, 148)  # 슬라이드 전체 배경

HEADER_BAR_RGB = (24, 52, 88)  # 상단 진한 파란 띠

HEADER_BAR_HEIGHT = Inches(1.15)

FOOTER_BAR_RGB = (24, 52, 88)  # 하단 띠

FOOTER_BAR_HEIGHT = Inches(0.65)

FOOTER_TEXT = ""  # 고정 문구 필요 시 문자열 입력

FOOTER_TEXT_PT = 10



CARD_FILL_RGB = (255, 255, 255)

CARD_BORDER_RGB = (24, 52, 88)

CARD_BORDER_PT = 2.5

# 카드 위치·높이 (가로는 슬라이드 너비에서 여백만큼 뺀 값으로 런타임 계산)

CARD_LEFT = Inches(0.55)

CARD_TOP = Inches(1.35)

CARD_HEIGHT = Inches(6.2)

CARD_SIDE_MARGIN = Inches(1.1)  # 좌우 합산 여백 (카드 너비 = 슬라이드너비 - 이 값)



# 부서·이름 텍스트 (슬라이드 수평 중앙 = 카드 내 전폭 박스 + 가운데 정렬)

DEPT_FONT_PT = 14

NAME_FONT_PT = 28

TEXT_COLOR_RGB = (24, 52, 88)  # 진한 파랑



# 템플릿 플레이스홀더 (레거시 모드 전용)

PLACEHOLDER_DEPT = "{{부서}}"

PLACEHOLDER_NAME = "{{이름}}"





def _blank_slide_layout(prs: Presentation):

    for layout in prs.slide_layouts:

        name = (layout.name or "").lower()

        if "blank" in name or "빈" in (layout.name or ""):

            return layout

    return prs.slide_layouts[-1]





def duplicate_slide(prs: Presentation, source_index: int) -> None:

    source = prs.slides[source_index]

    blank_layout = _blank_slide_layout(prs)

    new_slide = prs.slides.add_slide(blank_layout)

    for shape in source.shapes:

        newel = deepcopy(shape.element)

        new_slide.shapes._spTree.insert_element_before(newel, "p:extLst")





def replace_placeholders_on_slide(slide, dept: str, name: str) -> None:

    replacements = {PLACEHOLDER_DEPT: str(dept), PLACEHOLDER_NAME: str(name)}



    def apply_to_text_frame(text_frame) -> None:

        text = text_frame.text

        for ph, val in replacements.items():

            text = text.replace(ph, val)

        if text != text_frame.text:

            text_frame.text = text



    for shape in slide.shapes:

        if shape.has_text_frame:

            apply_to_text_frame(shape.text_frame)

        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:

            for sub in shape.shapes:

                if sub.has_text_frame:

                    apply_to_text_frame(sub.text_frame)





def load_employees_excel(source: str | BinaryIO) -> pd.DataFrame:
    """파일 경로 또는 업로드 스트림에서 직원 표를 읽고 중복을 제거합니다."""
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





def _set_slide_background_rgb(slide, r: int, g: int, b: int) -> None:

    fill = slide.background.fill

    fill.solid()

    fill.fore_color.rgb = RGBColor(r, g, b)





def _add_header_footer_bars(slide, slide_w: int, slide_h: int) -> None:

    header = slide.shapes.add_shape(

        MSO_SHAPE.RECTANGLE, 0, 0, slide_w, int(HEADER_BAR_HEIGHT)

    )

    header.fill.solid()

    header.fill.fore_color.rgb = RGBColor(*HEADER_BAR_RGB)

    header.line.fill.background()

    footer_top = slide_h - int(FOOTER_BAR_HEIGHT)

    footer = slide.shapes.add_shape(

        MSO_SHAPE.RECTANGLE, 0, footer_top, slide_w, int(FOOTER_BAR_HEIGHT)

    )

    footer.fill.solid()

    footer.fill.fore_color.rgb = RGBColor(*FOOTER_BAR_RGB)

    footer.line.fill.background()

    if FOOTER_TEXT:

        box = slide.shapes.add_textbox(0, footer_top, slide_w, int(FOOTER_BAR_HEIGHT))

        tf = box.text_frame

        tf.margin_bottom = tf.margin_top = Emu(0)

        p = tf.paragraphs[0]

        p.text = FOOTER_TEXT

        p.alignment = PP_ALIGN.CENTER

        p.font.size = Pt(FOOTER_TEXT_PT)

        p.font.color.rgb = RGBColor(255, 255, 255)





def _add_logo_top_center(slide, slide_w: int, logo_bytes: bytes | None) -> None:
    """logo_bytes가 있으면 삽입, 없으면 로고 없이 진행합니다."""
    if not logo_bytes:
        return
    stream = BytesIO(logo_bytes)
    stream.seek(0)
    pic = slide.shapes.add_picture(stream, 0, 0, width=int(LOGO_DISPLAY_WIDTH))
    pic.left = int((slide_w - pic.width) / 2) + int(LOGO_LEFT_OFFSET)
    if LOGO_TOP_IN_HEADER is not None:
        pic.top = int(LOGO_TOP_IN_HEADER)
    else:
        pic.top = int((int(HEADER_BAR_HEIGHT) - pic.height) / 2)





def _add_nametag_card(slide, card_width: int) -> None:

    card = slide.shapes.add_shape(

        MSO_SHAPE.ROUNDED_RECTANGLE,

        int(CARD_LEFT),

        int(CARD_TOP),

        card_width,

        int(CARD_HEIGHT),

    )

    try:

        card.adjustments[0] = 0.05

    except (AttributeError, IndexError):

        pass

    card.fill.solid()

    card.fill.fore_color.rgb = RGBColor(*CARD_FILL_RGB)

    line = card.line

    line.color.rgb = RGBColor(*CARD_BORDER_RGB)

    line.width = Pt(CARD_BORDER_PT)





def _add_centered_text(

    slide,

    left: int,

    top: int,

    width: int,

    height: int,

    text: str,

    font_pt: int,

    bold: bool,

) -> None:

    """슬라이드 내 지정 영역 전체 너비 박스 + 가운데 정렬로 수평 중앙 정렬"""

    box = slide.shapes.add_textbox(left, top, width, height)

    tf = box.text_frame

    tf.word_wrap = True

    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    tf.margin_left = tf.margin_right = Emu(91440)

    p = tf.paragraphs[0]

    p.text = text

    p.alignment = PP_ALIGN.CENTER

    p.font.size = Pt(font_pt)

    p.font.bold = bold

    p.font.color.rgb = RGBColor(*TEXT_COLOR_RGB)





def _clear_slide_shapes(slide) -> None:

    """기본 레이아웃 플레이스홀더 제거"""

    for shape in list(slide.shapes):

        slide.shapes._spTree.remove(shape.element)





def prepare_n_slides(prs: Presentation, count: int) -> None:

    layout = _blank_slide_layout(prs)

    cur = len(prs.slides)

    if cur == 0:

        for _ in range(count):

            prs.slides.add_slide(layout)

    elif cur < count:

        for _ in range(count - cur):

            prs.slides.add_slide(layout)

    elif cur > count:

        raise ValueError(

            "기본 슬라이드 수가 인원보다 많습니다. Presentation()만 사용하세요."

        )

    for i in range(count):

        _clear_slide_shapes(prs.slides[i])





def build_programmatic_nametag_slide(
    slide,
    dept: str,
    name: str,
    slide_w: int,
    slide_h: int,
    logo_bytes: bytes | None = None,
) -> None:
    card_w = slide_w - int(CARD_SIDE_MARGIN)
    _set_slide_background_rgb(slide, *SLIDE_BG_RGB)
    _add_header_footer_bars(slide, slide_w, slide_h)
    _add_logo_top_center(slide, slide_w, logo_bytes)
    _add_nametag_card(slide, card_w)

    inner_left = int(CARD_LEFT) + int(Inches(0.35))

    inner_width = card_w - int(Inches(0.7))

    # 이름(28pt 굵게)을 카드 중앙 쪽, 부서(14pt)는 그 위

    center_y = int(CARD_TOP) + int(CARD_HEIGHT) // 2

    name_h = int(Inches(1.05))

    dept_h = int(Inches(0.55))

    gap = int(Inches(0.12))

    name_top = center_y - name_h // 2 + gap // 2

    dept_top = name_top - dept_h - gap

    _add_centered_text(

        slide, inner_left, dept_top, inner_width, dept_h, str(dept), DEPT_FONT_PT, False

    )

    _add_centered_text(

        slide, inner_left, name_top, inner_width, name_h, str(name), NAME_FONT_PT, True

    )


def build_nametag_presentation_bytes(
    df: pd.DataFrame,
    logo_bytes: bytes | None = None,
) -> bytes:
    """데이터프레임으로 명찰 PPT를 생성해 바이트로 반환합니다."""
    if df.empty:
        raise ValueError("직원 데이터가 없습니다.")
    n = len(df)
    resolved_logo = logo_bytes
    if resolved_logo is None and Path(LOGO_PATH).is_file():
        resolved_logo = Path(LOGO_PATH).read_bytes()
    prs = Presentation()
    prs.slide_width = int(SLIDE_WIDTH)
    prs.slide_height = int(SLIDE_HEIGHT)
    prepare_n_slides(prs, n)
    sw, sh = prs.slide_width, prs.slide_height
    for i in range(n):
        build_programmatic_nametag_slide(
            prs.slides[i],
            df.iloc[i]["부서"],
            df.iloc[i]["이름"],
            sw,
            sh,
            resolved_logo,
        )
    buf = BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()


def main() -> None:

    excel_path = "data.xlsx"

    template_path = "template.pptx"

    output_path = "output.pptx"



    df = load_employees_excel(excel_path)

    if df.empty:

        raise ValueError("직원 데이터가 없습니다.")

    n = len(df)



    if USE_LEGACY_TEMPLATE_MODE:

        if not os.path.isfile(template_path):

            raise FileNotFoundError(f"레거시 모드에 필요한 {template_path} 가 없습니다.")

        prs = Presentation(template_path)

        if len(prs.slides) < 1:

            raise ValueError("template.pptx에 슬라이드가 없습니다.")

        for _ in range(n - 1):

            duplicate_slide(prs, 0)

        for i in range(n):

            replace_placeholders_on_slide(prs.slides[i], df.iloc[i]["부서"], df.iloc[i]["이름"])

    else:

        prs = Presentation()

        prs.slide_width = int(SLIDE_WIDTH)

        prs.slide_height = int(SLIDE_HEIGHT)

        prepare_n_slides(prs, n)

        sw, sh = prs.slide_width, prs.slide_height

        logo_b = Path(LOGO_PATH).read_bytes() if Path(LOGO_PATH).is_file() else None

        for i in range(n):

            build_programmatic_nametag_slide(

                prs.slides[i],
                df.iloc[i]["부서"],
                df.iloc[i]["이름"],
                sw,
                sh,
                logo_b,
            )



    prs.save(output_path)

    print(f"저장 완료: {output_path} (슬라이드 {n}장)")





if __name__ == "__main__":

    main()


