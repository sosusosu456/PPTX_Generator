"""
分析レポート生成モジュール。
text_analyzer, layout_analyzer, slide_classifier の結果を統合し、
JSON と Markdown 形式のレポートを生成する。
"""
from __future__ import annotations

import json
import statistics
from collections import Counter
from dataclasses import asdict
from pathlib import Path

from .layout_analyzer import PptxLayoutAnalysis, top_font_sizes, top_fonts
from .slide_classifier import SlideClassification
from .text_analyzer import PptxTextAnalysis


def generate_report(
    text_analysis: PptxTextAnalysis,
    layout_analysis: PptxLayoutAnalysis,
    classifications: list[SlideClassification],
    output_dir: str | Path,
    stem: str,
) -> tuple[Path, Path]:
    """
    分析結果を統合して JSON と Markdown レポートを出力する。

    Args:
        text_analysis:    テキスト分析結果
        layout_analysis:  レイアウト分析結果
        classifications:  スライド分類結果
        output_dir:       出力先ディレクトリ
        stem:             出力ファイルのベース名（拡張子なし）

    Returns:
        (json_path, md_path) のタプル
    """
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    data = _build_data(text_analysis, layout_analysis, classifications)

    json_path = output_dir / f"{stem}_analysis.json"
    json_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    md_path = output_dir / f"{stem}_analysis.md"
    md_path.write_text(_build_markdown(data, stem), encoding="utf-8")

    return json_path, md_path


# ──────────────────────────────────────────
# データ構築
# ──────────────────────────────────────────

def _build_data(
    ta: PptxTextAnalysis,
    la: PptxLayoutAnalysis,
    cls: list[SlideClassification],
) -> dict:
    cls_by_idx = {c.slide_index: c for c in cls}

    slides_data = []
    for i in range(ta.total_slides):
        text_p = ta.slides[i] if i < len(ta.slides) else None
        layout_p = la.slides[i] if i < len(la.slides) else None
        clf = cls_by_idx.get(i)

        slide_entry: dict = {"slide_number": i + 1}

        if text_p:
            slide_entry["title"] = text_p.title
            slide_entry["text_char_count"] = text_p.text_char_count
            slide_entry["bullet_count"] = text_p.bullet_count
            slide_entry["bullet_max_depth"] = text_p.bullet_max_depth
            slide_entry["has_table_text"] = text_p.has_table
            slide_entry["heading_levels"] = text_p.heading_levels

        if layout_p:
            slide_entry["layout_name"] = layout_p.layout_name
            slide_entry["image_count"] = len(layout_p.images)
            slide_entry["has_chart"] = layout_p.has_chart
            slide_entry["has_table_layout"] = layout_p.has_table
            slide_entry["shape_count"] = layout_p.shape_count
            slide_entry["placeholders"] = [
                {
                    "type": ph.ph_type,
                    "top_ratio": round(ph.top_ratio, 3),
                    "left_ratio": round(ph.left_ratio, 3),
                    "width_ratio": round(ph.width_ratio, 3),
                    "height_ratio": round(ph.height_ratio, 3),
                    "text_length": ph.text_length,
                    "font_sizes": ph.font_sizes,
                }
                for ph in layout_p.placeholders
            ]
            slide_entry["images"] = [
                {
                    "name": img.shape_name,
                    "left_ratio": round(img.left_ratio, 3),
                    "top_ratio": round(img.top_ratio, 3),
                    "width_ratio": round(img.width_ratio, 3),
                    "height_ratio": round(img.height_ratio, 3),
                }
                for img in layout_p.images
            ]

        if clf:
            slide_entry["role"] = clf.role
            slide_entry["role_confidence"] = clf.confidence
            slide_entry["role_reason"] = clf.reason

        slides_data.append(slide_entry)

    # 全体統計
    role_counter = Counter(s.get("role", "不明") for s in slides_data)
    char_counts = [s["text_char_count"] for s in slides_data if "text_char_count" in s]
    img_counts = [s["image_count"] for s in slides_data if "image_count" in s]

    summary = {
        "total_slides": ta.total_slides,
        "role_distribution": dict(role_counter),
        "text_char_count": {
            "mean": round(statistics.mean(char_counts), 1) if char_counts else 0,
            "median": statistics.median(char_counts) if char_counts else 0,
            "max": max(char_counts, default=0),
            "min": min(char_counts, default=0),
        },
        "image_count_per_slide": {
            "mean": round(statistics.mean(img_counts), 2) if img_counts else 0,
            "total": sum(img_counts),
            "slides_with_image": sum(1 for c in img_counts if c > 0),
        },
        "top_fonts": top_fonts(la, 5),
        "top_font_sizes_pt": top_font_sizes(la, 5),
        "slides_with_chart": sum(1 for s in slides_data if s.get("has_chart")),
        "slides_with_table": sum(1 for s in slides_data if s.get("has_table_layout")),
    }

    return {
        "file": ta.file_path,
        "summary": summary,
        "slides": slides_data,
    }


# ──────────────────────────────────────────
# Markdown 生成
# ──────────────────────────────────────────

def _build_markdown(data: dict, stem: str) -> str:
    s = data["summary"]
    lines = [
        f"# 分析レポート: {stem}",
        "",
        "## サマリ",
        "",
        f"- **総スライド数**: {s['total_slides']}",
        "",
        "### スライド役割の分布",
        "",
    ]

    for role, count in sorted(s["role_distribution"].items(), key=lambda x: -x[1]):
        pct = count / s["total_slides"] * 100 if s["total_slides"] else 0
        lines.append(f"- {role}: {count}枚 ({pct:.1f}%)")

    lines += [
        "",
        "### テキスト量（文字数/スライド）",
        "",
        f"- 平均: {s['text_char_count']['mean']}文字",
        f"- 中央値: {s['text_char_count']['median']}文字",
        f"- 最大: {s['text_char_count']['max']}文字",
        f"- 最小: {s['text_char_count']['min']}文字",
        "",
        "### 画像・グラフ・テーブル",
        "",
        f"- 画像を含むスライド: {s['image_count_per_slide']['slides_with_image']}枚"
        f" (合計 {s['image_count_per_slide']['total']}画像)",
        f"- グラフを含むスライド: {s['slides_with_chart']}枚",
        f"- テーブルを含むスライド: {s['slides_with_table']}枚",
        "",
        "### フォント傾向",
        "",
        f"- よく使われるフォント: {', '.join(f[0] for f in s['top_fonts']) if s['top_fonts'] else 'データなし'}",
        f"- よく使われるフォントサイズ: {', '.join(str(f[0])+'pt' for f in s['top_font_sizes_pt']) if s['top_font_sizes_pt'] else 'データなし'}",
        "",
        "---",
        "",
        "## スライド別詳細",
        "",
    ]

    for slide in data["slides"]:
        n = slide["slide_number"]
        role = slide.get("role", "不明")
        title = slide.get("title", "（タイトルなし）")
        chars = slide.get("text_char_count", "-")
        images = slide.get("image_count", 0)
        layout = slide.get("layout_name", "-")
        reason = slide.get("role_reason", "")

        lines.append(f"### スライド {n}: {title}")
        lines.append(f"- **役割**: {role}  _{reason}_")
        lines.append(f"- **レイアウト**: {layout}")
        lines.append(f"- **テキスト文字数**: {chars}文字")
        lines.append(f"- **画像数**: {images}枚")
        if slide.get("has_chart"):
            lines.append("- グラフあり")
        if slide.get("has_table_layout"):
            lines.append("- テーブルあり")
        lines.append("")

    return "\n".join(lines)
