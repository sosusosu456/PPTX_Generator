"""
python-pptx を使った PPTX レイアウト情報分析モジュール。
各スライドのプレースホルダー・画像・フォント・色などのデザイン情報を抽出する。
"""
from __future__ import annotations

import io
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Emu


# プレースホルダー種別の日本語マッピング
_PH_TYPE_LABEL: dict[int, str] = {
    PP_PLACEHOLDER.TITLE: "タイトル",
    PP_PLACEHOLDER.BODY: "本文",
    PP_PLACEHOLDER.CENTER_TITLE: "中央タイトル",
    PP_PLACEHOLDER.SUBTITLE: "サブタイトル",
    PP_PLACEHOLDER.DATE: "日付",
    PP_PLACEHOLDER.FOOTER: "フッター",
    PP_PLACEHOLDER.SLIDE_NUMBER: "スライド番号",
    PP_PLACEHOLDER.PICTURE: "画像PH",
    PP_PLACEHOLDER.CHART: "グラフPH",
    PP_PLACEHOLDER.TABLE: "テーブルPH",
    PP_PLACEHOLDER.OBJECT: "オブジェクト",
}


@dataclass
class ImageInfo:
    """スライド内の画像情報"""
    shape_name: str
    left_ratio: float    # スライド幅に対する左端位置 (0.0〜1.0)
    top_ratio: float     # スライド高さに対する上端位置 (0.0〜1.0)
    width_ratio: float   # スライド幅に対する幅
    height_ratio: float  # スライド高さに対する高さ
    pixel_width: int
    pixel_height: int


@dataclass
class PlaceholderInfo:
    """プレースホルダー情報"""
    ph_type: str         # プレースホルダー種別ラベル
    left_ratio: float
    top_ratio: float
    width_ratio: float
    height_ratio: float
    font_sizes: list[int] = field(default_factory=list)   # 登場したフォントサイズ (pt)
    font_names: list[str] = field(default_factory=list)   # 登場したフォント名
    text_length: int = 0


@dataclass
class SlideLayoutProfile:
    """1スライドのレイアウトプロファイル"""
    slide_index: int
    slide_width_emu: int
    slide_height_emu: int
    layout_name: str          # スライドレイアウト名
    placeholders: list[PlaceholderInfo] = field(default_factory=list)
    images: list[ImageInfo] = field(default_factory=list)
    shape_count: int = 0      # 全シェイプ数
    has_chart: bool = False
    has_table: bool = False


@dataclass
class PptxLayoutAnalysis:
    """1ファイル分のレイアウト分析結果"""
    file_path: str
    total_slides: int
    slide_width_emu: int
    slide_height_emu: int
    slides: list[SlideLayoutProfile] = field(default_factory=list)
    # ファイル全体の集計
    all_font_sizes: list[int] = field(default_factory=list)
    all_font_names: list[str] = field(default_factory=list)


def analyze_layout(pptx_path: str | Path) -> PptxLayoutAnalysis:
    """
    PPTXファイルのレイアウト情報を python-pptx で分析する。

    Args:
        pptx_path: 分析対象のPPTXファイルパス

    Returns:
        PptxLayoutAnalysis: レイアウト分析結果
    """
    pptx_path = Path(pptx_path)
    prs = Presentation(str(pptx_path))

    slide_w = prs.slide_width
    slide_h = prs.slide_height

    result = PptxLayoutAnalysis(
        file_path=str(pptx_path),
        total_slides=len(prs.slides),
        slide_width_emu=slide_w,
        slide_height_emu=slide_h,
    )

    for idx, slide in enumerate(prs.slides):
        profile = _analyze_slide_layout(idx, slide, slide_w, slide_h)
        result.slides.append(profile)
        result.all_font_sizes.extend(
            fs for ph in profile.placeholders for fs in ph.font_sizes
        )
        result.all_font_names.extend(
            fn for ph in profile.placeholders for fn in ph.font_names
        )

    return result


# ──────────────────────────────────────────
# 内部ヘルパー関数
# ──────────────────────────────────────────

def _analyze_slide_layout(
    idx: int, slide, slide_w: Emu, slide_h: Emu
) -> SlideLayoutProfile:
    layout_name = slide.slide_layout.name if slide.slide_layout else "不明"

    profile = SlideLayoutProfile(
        slide_index=idx,
        slide_width_emu=int(slide_w),
        slide_height_emu=int(slide_h),
        layout_name=layout_name,
        shape_count=len(slide.shapes),
    )

    for shape in slide.shapes:
        # プレースホルダー
        if shape.is_placeholder:
            ph_info = _extract_placeholder(shape, slide_w, slide_h)
            profile.placeholders.append(ph_info)

        # 画像（Picture）
        elif shape.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE = 13
            img_info = _extract_image(shape, slide_w, slide_h)
            if img_info:
                profile.images.append(img_info)

        # グラフ (shape.chart はグラフ以外で ValueError を投げるので try/except で判定)
        try:
            _ = shape.chart
            profile.has_chart = True
        except (ValueError, AttributeError):
            pass

        # テーブル
        try:
            if shape.has_table:
                profile.has_table = True
        except AttributeError:
            pass

    return profile


def _extract_placeholder(shape, slide_w: Emu, slide_h: Emu) -> PlaceholderInfo:
    ph_type_val = shape.placeholder_format.type if shape.placeholder_format else None
    ph_label = _PH_TYPE_LABEL.get(ph_type_val, f"不明({ph_type_val})")

    ph_info = PlaceholderInfo(
        ph_type=ph_label,
        left_ratio=shape.left / slide_w if slide_w else 0,
        top_ratio=shape.top / slide_h if slide_h else 0,
        width_ratio=shape.width / slide_w if slide_w else 0,
        height_ratio=shape.height / slide_h if slide_h else 0,
    )

    if shape.has_text_frame:
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                if run.font.size:
                    ph_info.font_sizes.append(int(run.font.size.pt))
                if run.font.name:
                    ph_info.font_names.append(run.font.name)
        ph_info.text_length = len(shape.text_frame.text)

    return ph_info


def _extract_image(shape, slide_w: Emu, slide_h: Emu) -> ImageInfo | None:
    try:
        img_blob = shape.image.blob
        img = Image.open(io.BytesIO(img_blob))
        px_w, px_h = img.size
    except Exception:
        px_w, px_h = 0, 0

    return ImageInfo(
        shape_name=shape.name,
        left_ratio=shape.left / slide_w if slide_w else 0,
        top_ratio=shape.top / slide_h if slide_h else 0,
        width_ratio=shape.width / slide_w if slide_w else 0,
        height_ratio=shape.height / slide_h if slide_h else 0,
        pixel_width=px_w,
        pixel_height=px_h,
    )


def top_fonts(analysis: PptxLayoutAnalysis, n: int = 5) -> list[tuple[str, int]]:
    """使用頻度上位nフォントを返す"""
    return Counter(analysis.all_font_names).most_common(n)


def top_font_sizes(analysis: PptxLayoutAnalysis, n: int = 5) -> list[tuple[int, int]]:
    """使用頻度上位nフォントサイズを返す"""
    return Counter(analysis.all_font_sizes).most_common(n)
