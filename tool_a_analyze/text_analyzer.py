"""
MarkItDown を使った PPTX テキスト構造分析モジュール。
各スライドのMarkdown変換テキストから、見出し階層・箇条書きの深さ・
テキスト量などの構造情報を抽出する。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from markitdown import MarkItDown


@dataclass
class SlideTextProfile:
    """1スライドのテキスト構造プロファイル"""
    slide_index: int          # 0始まり
    raw_markdown: str         # MarkItDownの変換結果（スライド部分）
    title: str                # 最初のH1/H2をタイトルとみなす
    heading_levels: list[int] # 登場した見出しレベルのリスト (1=H1, 2=H2, ...)
    bullet_max_depth: int     # 箇条書きの最大ネスト深さ
    bullet_count: int         # 箇条書き項目の総数
    text_char_count: int      # 本文テキストの文字数（見出し含む）
    has_table: bool           # テーブルがあるか


@dataclass
class PptxTextAnalysis:
    """1ファイル分のテキスト分析結果"""
    file_path: str
    total_slides: int
    slides: list[SlideTextProfile] = field(default_factory=list)


def analyze_text(pptx_path: str | Path) -> PptxTextAnalysis:
    """
    PPTXファイルをMarkItDownで変換し、スライドごとのテキスト構造を分析する。

    Args:
        pptx_path: 分析対象のPPTXファイルパス

    Returns:
        PptxTextAnalysis: テキスト分析結果
    """
    pptx_path = Path(pptx_path)
    md = MarkItDown()
    result = md.convert(str(pptx_path))
    full_markdown = result.text_content

    # MarkItDownはスライドを "<!-- Slide number: N -->" のコメントで区切る
    slides_md = _split_by_slide(full_markdown)

    profiles = []
    for idx, slide_md in enumerate(slides_md):
        profiles.append(_analyze_slide_text(idx, slide_md))

    return PptxTextAnalysis(
        file_path=str(pptx_path),
        total_slides=len(profiles),
        slides=profiles,
    )


# ──────────────────────────────────────────
# 内部ヘルパー関数
# ──────────────────────────────────────────

def _split_by_slide(markdown: str) -> list[str]:
    """
    MarkItDownの出力をスライドごとに分割する。
    区切りパターン: "<!-- Slide number: N -->"
    区切りがない場合はファイル全体を1スライドとして扱う。
    """
    pattern = r"<!-- Slide number: \d+ -->"
    parts = re.split(pattern, markdown)
    # 先頭の空白部分（区切りより前）は捨てる
    slides = [p.strip() for p in parts if p.strip()]
    if not slides:
        slides = [markdown.strip()]
    return slides


def _analyze_slide_text(idx: int, md: str) -> SlideTextProfile:
    lines = md.splitlines()

    heading_levels: list[int] = []
    title = ""
    bullet_depths: list[int] = []
    has_table = False
    text_chars = 0

    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue

        # 見出し
        h_match = re.match(r"^(#{1,6})\s+(.*)", stripped)
        if h_match:
            level = len(h_match.group(1))
            heading_levels.append(level)
            if not title:
                title = h_match.group(2).strip()
            text_chars += len(h_match.group(2))
            continue

        # 箇条書き（-、*、番号付き）
        # インデントレベルをスペース数から推定（4スペース = 1レベル）
        b_match = re.match(r"^(\s*)[-*+]|\d+\.\s", line)
        if b_match:
            indent = len(line) - len(line.lstrip())
            depth = indent // 2 + 1  # 2スペース単位でネスト
            bullet_depths.append(depth)
            text_chars += len(stripped)
            continue

        # テーブル行
        if "|" in stripped and stripped.startswith("|"):
            has_table = True
            text_chars += len(stripped)
            continue

        # 通常テキスト
        text_chars += len(stripped)

    return SlideTextProfile(
        slide_index=idx,
        raw_markdown=md,
        title=title,
        heading_levels=heading_levels,
        bullet_max_depth=max(bullet_depths, default=0),
        bullet_count=len(bullet_depths),
        text_char_count=text_chars,
        has_table=has_table,
    )
