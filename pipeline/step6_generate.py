"""
ステップ6: PPTX生成

レビュー済みのスライド構成案（Markdown）をもとに、
テンプレートベースでPPTXを生成する。

テンプレートファイル（templates/base.pptx）があればそれを使用し、
なければ python-pptx のデフォルトレイアウトで生成する。

入力:
  - workspace/step5_slide_structure.md（レビュー済み）
  - workspace/step1_images/ または step3 の画像群
  - templates/base.pptx（あれば使用）

出力:
  - workspace/step6_output.pptx
"""
from __future__ import annotations

import json
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Inches, Pt

from .interfaces import Workspace
from .step5_structure import parse_structure

# スライドサイズ（16:9）
SLIDE_WIDTH = Inches(13.33)
SLIDE_HEIGHT = Inches(7.5)

# カラーパレット（シンプルなビジネス向け）
COLOR_BG_TITLE = RGBColor(0x1F, 0x3A, 0x5F)     # 濃紺
COLOR_BG_SECTION = RGBColor(0x2E, 0x75, 0xB6)   # 青
COLOR_BG_WHITE = RGBColor(0xFF, 0xFF, 0xFF)      # 白
COLOR_TEXT_WHITE = RGBColor(0xFF, 0xFF, 0xFF)    # 白テキスト
COLOR_TEXT_DARK = RGBColor(0x1F, 0x1F, 0x1F)    # ほぼ黒
COLOR_TEXT_GRAY = RGBColor(0x60, 0x60, 0x60)    # グレー
COLOR_ACCENT = RGBColor(0x2E, 0x75, 0xB6)        # 青アクセント
COLOR_BULLET_LINE = RGBColor(0x2E, 0x75, 0xB6)  # 箇条書きライン


def generate_pptx(workspace: Workspace, template_path: str | Path | None = None) -> Path:
    """
    スライド構成案からPPTXを生成する。

    Args:
        workspace:     ワークスペース設定
        template_path: テンプレートPPTXのパス（Noneでデフォルト）

    Returns:
        生成されたPPTXファイルのPath
    """
    if not workspace.slide_structure.exists():
        raise FileNotFoundError(
            f"スライド構成案が見つかりません: {workspace.slide_structure}\n"
            "先に step5 を実行し、内容をレビューしてください。"
        )

    slides_spec = parse_structure(workspace.slide_structure)
    if not slides_spec:
        raise ValueError("スライド構成案が空です")

    # 画像マニフェスト読み込み
    image_map = _load_image_map(workspace)

    # テンプレート or 新規プレゼン
    if template_path and Path(template_path).exists():
        prs = Presentation(str(template_path))
    else:
        prs = Presentation()
        prs.slide_width = SLIDE_WIDTH
        prs.slide_height = SLIDE_HEIGHT

    # 既存スライドを全削除（テンプレートの場合）
    if template_path and Path(template_path).exists():
        for _ in range(len(prs.slides)):
            rId = prs.slides._sldIdLst[0].get("r:id")
            prs.part.drop_rel(rId)
            del prs.slides._sldIdLst[0]

    for spec in slides_spec:
        _add_slide(prs, spec, image_map, workspace)

    workspace.output_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(workspace.output_pptx))
    return workspace.output_pptx


# ──────────────────────────────────────────
# スライド種別ごとのレイアウト処理
# ──────────────────────────────────────────

def _add_slide(prs: Presentation, spec: dict, image_map: dict, workspace: Workspace) -> None:
    template = spec.get("template", "説明")
    dispatch = {
        "タイトル":   _layout_title,
        "アジェンダ": _layout_agenda,
        "データ提示": _layout_data,
        "課題一覧":   _layout_issues,
        "比較":       _layout_compare,
        "まとめ":     _layout_summary,
        "説明":       _layout_text,
    }
    fn = dispatch.get(template, _layout_text)

    # ブランクレイアウトを使ってフルコントロール
    blank_layout = prs.slide_layouts[6]  # Blank
    slide = prs.slides.add_slide(blank_layout)

    fn(slide, spec, image_map, workspace)


def _layout_title(slide, spec: dict, image_map: dict, workspace: Workspace) -> None:
    """表紙スライド"""
    _fill_bg(slide, COLOR_BG_TITLE)

    # タイトル（中央大きく）
    _add_textbox(
        slide,
        spec.get("title", ""),
        left=Inches(1.5), top=Inches(2.5),
        width=Inches(10.33), height=Inches(1.5),
        font_size=36, bold=True, color=COLOR_TEXT_WHITE,
        align=PP_ALIGN.CENTER,
    )
    # サブタイトル（本文1行目）
    body_first = spec.get("body", "").splitlines()[0] if spec.get("body") else ""
    if body_first:
        _add_textbox(
            slide, body_first,
            left=Inches(1.5), top=Inches(4.2),
            width=Inches(10.33), height=Inches(0.6),
            font_size=18, color=RGBColor(0xCC, 0xDD, 0xFF),
            align=PP_ALIGN.CENTER,
        )
    # 下部ライン
    _add_line(slide, Inches(1.5), Inches(4.0), Inches(10.33), COLOR_ACCENT)


def _layout_agenda(slide, spec: dict, image_map: dict, workspace: Workspace) -> None:
    """アジェンダスライド"""
    _fill_bg(slide, COLOR_BG_WHITE)
    _add_title_bar(slide, spec.get("title", "目次"))

    body = spec.get("body", "")
    _add_bullet_list(
        slide, body,
        left=Inches(1.2), top=Inches(1.8),
        width=Inches(10.93), height=Inches(5.0),
        font_size=20,
    )


def _layout_data(slide, spec: dict, image_map: dict, workspace: Workspace) -> None:
    """データ提示スライド（画像あり/なし両対応）"""
    _fill_bg(slide, COLOR_BG_WHITE)
    _add_title_bar(slide, spec.get("title", ""))

    image_id = spec.get("image_id", "").strip()
    img_path = image_map.get(image_id) if image_id else None

    if img_path and img_path.exists():
        # 左: テキスト、右: 画像
        _add_bullet_list(
            slide, spec.get("body", ""),
            left=Inches(0.5), top=Inches(1.8),
            width=Inches(5.5), height=Inches(5.0),
            font_size=16,
        )
        try:
            slide.shapes.add_picture(
                str(img_path),
                left=Inches(6.2), top=Inches(1.8),
                width=Inches(6.6), height=Inches(4.8),
            )
        except Exception:
            pass
    else:
        # テキストのみ（全幅）
        _add_bullet_list(
            slide, spec.get("body", ""),
            left=Inches(0.8), top=Inches(1.8),
            width=Inches(11.73), height=Inches(5.0),
            font_size=18,
        )


def _layout_issues(slide, spec: dict, image_map: dict, workspace: Workspace) -> None:
    """課題一覧スライド"""
    _fill_bg(slide, COLOR_BG_WHITE)
    _add_title_bar(slide, spec.get("title", "課題・障害事項"), bar_color=RGBColor(0xC0, 0x30, 0x30))

    _add_bullet_list(
        slide, spec.get("body", ""),
        left=Inches(0.8), top=Inches(1.8),
        width=Inches(11.73), height=Inches(5.0),
        font_size=17, bullet_color=RGBColor(0xC0, 0x30, 0x30),
    )


def _layout_compare(slide, spec: dict, image_map: dict, workspace: Workspace) -> None:
    """比較スライド（上下2分割）"""
    _fill_bg(slide, COLOR_BG_WHITE)
    _add_title_bar(slide, spec.get("title", ""))

    lines = [l for l in spec.get("body", "").splitlines() if l.strip()]
    mid = len(lines) // 2
    top_text = "\n".join(lines[:mid])
    bottom_text = "\n".join(lines[mid:])

    _add_bullet_list(
        slide, top_text,
        left=Inches(0.8), top=Inches(1.8),
        width=Inches(11.73), height=Inches(2.3),
        font_size=16,
    )
    # 区切り線
    _add_line(slide, Inches(0.8), Inches(4.2), Inches(11.73), COLOR_ACCENT)
    _add_bullet_list(
        slide, bottom_text,
        left=Inches(0.8), top=Inches(4.4),
        width=Inches(11.73), height=Inches(2.3),
        font_size=16,
    )


def _layout_summary(slide, spec: dict, image_map: dict, workspace: Workspace) -> None:
    """まとめスライド"""
    _fill_bg(slide, COLOR_BG_WHITE)
    _add_title_bar(slide, spec.get("title", "まとめ・ネクストアクション"), bar_color=RGBColor(0x1A, 0x75, 0x40))

    _add_bullet_list(
        slide, spec.get("body", ""),
        left=Inches(0.8), top=Inches(1.8),
        width=Inches(11.73), height=Inches(5.0),
        font_size=18, bullet_color=RGBColor(0x1A, 0x75, 0x40),
    )


def _layout_text(slide, spec: dict, image_map: dict, workspace: Workspace) -> None:
    """説明スライド（汎用テキスト）"""
    _fill_bg(slide, COLOR_BG_WHITE)
    _add_title_bar(slide, spec.get("title", ""))

    _add_bullet_list(
        slide, spec.get("body", ""),
        left=Inches(0.8), top=Inches(1.8),
        width=Inches(11.73), height=Inches(5.0),
        font_size=17,
    )


# ──────────────────────────────────────────
# 共通UI部品
# ──────────────────────────────────────────

def _fill_bg(slide, color: RGBColor) -> None:
    from pptx.oxml.ns import qn
    import lxml.etree as etree
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_title_bar(slide, title: str, bar_color: RGBColor = COLOR_BG_SECTION) -> None:
    """タイトルバー（左端カラーバー + タイトルテキスト）"""
    # 左カラーバー
    bar = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left=Inches(0), top=Inches(0),
        width=Inches(0.15), height=Inches(1.3),
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = bar_color
    bar.line.fill.background()

    # タイトルテキスト
    _add_textbox(
        slide, title,
        left=Inches(0.3), top=Inches(0.15),
        width=Inches(12.7), height=Inches(1.0),
        font_size=26, bold=True, color=COLOR_TEXT_DARK,
    )


def _add_textbox(
    slide, text: str,
    left, top, width, height,
    font_size: int = 18,
    bold: bool = False,
    color: RGBColor = COLOR_TEXT_DARK,
    align: PP_ALIGN = PP_ALIGN.LEFT,
) -> None:
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color


def _add_bullet_list(
    slide, body: str,
    left, top, width, height,
    font_size: int = 17,
    bullet_color: RGBColor = COLOR_ACCENT,
) -> None:
    """箇条書きテキストボックスを追加する"""
    if not body.strip():
        return

    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    lines = [l for l in body.splitlines() if l.strip()]
    for i, line in enumerate(lines):
        # 先頭の記号（・、-、*）を除去
        clean = line.lstrip("・-* \t")

        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()

        p.space_before = Pt(4)
        run = p.add_run()
        run.text = f"• {clean}"
        run.font.size = Pt(font_size)
        run.font.color.rgb = COLOR_TEXT_DARK


def _add_line(slide, left, top, width, color: RGBColor) -> None:
    """水平線を追加する"""
    from pptx.util import Pt as PtUtil
    line = slide.shapes.add_shape(
        1,  # RECTANGLE
        left=left, top=top,
        width=width, height=Pt(2),
    )
    line.fill.solid()
    line.fill.fore_color.rgb = color
    line.line.fill.background()


def _load_image_map(workspace: Workspace) -> dict[str, Path]:
    """画像IDからファイルパスへのマッピングを返す"""
    manifest_path = workspace.captioned_manifest if workspace.captioned_manifest.exists() else workspace.image_manifest
    if not manifest_path.exists():
        return {}
    data = json.loads(manifest_path.read_text(encoding="utf-8"))
    return {
        d["id"]: workspace.root / d["file"]
        for d in data
    }
