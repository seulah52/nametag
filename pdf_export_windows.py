"""
Windows + Microsoft PowerPoint 설치 시 PPTX → PDF 변환 (COM).
"""
from __future__ import annotations

import os
import platform
import tempfile
from pathlib import Path


def pptx_bytes_to_pdf_bytes(pptx_bytes: bytes) -> bytes:
    """
    PPT 바이트를 PDF 바이트로 변환합니다.
    원인: PowerPoint 미설치·COM 오류 시 RuntimeError.
    해결: Office PowerPoint 설치 또는 PPT만 다운로드 후 수동 PDF 저장.
    """
    if platform.system() != "Windows":
        raise RuntimeError(
            "PDF 자동 변환은 Windows에서만 지원합니다. "
            "Mac/Linux는 LibreOffice `soffice --headless --convert-to pdf` 등을 별도로 사용하세요."
        )
    try:
        import comtypes.client  # type: ignore[import-untyped]
    except ImportError as e:
        raise RuntimeError("comtypes 패키지가 필요합니다: pip install comtypes") from e

    pp_save_as_pdf = 32

    with tempfile.TemporaryDirectory() as tmp:
        pptx_path = str(Path(tmp) / "nametag.pptx")
        pdf_path = str(Path(tmp) / "nametag.pdf")
        with open(pptx_path, "wb") as f:
            f.write(pptx_bytes)
        pptx_abs = os.path.abspath(pptx_path)
        pdf_abs = os.path.abspath(pdf_path)

        app = comtypes.client.CreateObject("PowerPoint.Application")
        try:
            app.Visible = False
            # ReadOnly, Untitled, WithWindow
            deck = app.Presentations.Open(pptx_abs, True, False, False)
            try:
                deck.SaveAs(pdf_abs, pp_save_as_pdf)
            finally:
                deck.Close()
        finally:
            app.Quit()

        if not os.path.isfile(pdf_abs):
            raise RuntimeError("PDF 파일이 생성되지 않았습니다. PowerPoint에서 PPT를 열 수 있는지 확인하세요.")
        return Path(pdf_abs).read_bytes()


def is_windows_pdf_available() -> bool:
    if platform.system() != "Windows":
        return False
    try:
        import comtypes.client  # noqa: F401
    except ImportError:
        return False
    return True
