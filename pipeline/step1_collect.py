"""
ステップ1: 素材集約

元資料（PDF / Excel / PPTX）を一括処理し、
テキスト（MarkItDown）と画像（python-pptx / openpyxl）を抽出する。

入力:  元資料ファイル群が入ったフォルダ
出力:
  workspace/step1_texts/{stem}.md         ← 各資料のMarkdown
  workspace/step1_images/{img_id}.png     ← 抽出画像
  workspace/step1_image_manifest.json     ← 画像メタデータ一覧
"""
from __future__ import annotations

import io
import json
from pathlib import Path

from markitdown import MarkItDown
from PIL import Image
from pptx import Presentation

from .interfaces import ImageEntry, SourceText, Workspace

# 対応拡張子
_TEXT_EXTS = {".pdf", ".xlsx", ".xls", ".pptx", ".ppt", ".docx", ".txt", ".md"}
_IMAGE_EXTS = {".pptx", ".ppt"}  # 画像抽出はPPTXのみ（PDFは未対応）


def collect(input_dir: str | Path, workspace: Workspace) -> tuple[list[SourceText], list[ImageEntry]]:
    """
    元資料フォルダを処理して、テキストと画像を抽出する。

    Args:
        input_dir: 元資料が入ったフォルダ
        workspace: ワークスペース設定

    Returns:
        (source_texts, image_entries)
    """
    workspace.ensure_dirs()
    input_dir = Path(input_dir)

    source_files = sorted(
        f for f in input_dir.iterdir()
        if f.is_file() and f.suffix.lower() in _TEXT_EXTS
    )

    if not source_files:
        print(f"  警告: 元資料が見つかりません: {input_dir}")
        return [], []

    md_converter = MarkItDown()
    source_texts: list[SourceText] = []
    image_entries: list[ImageEntry] = []
    img_counter = 0

    for src_file in source_files:
        print(f"  処理中: {src_file.name}")

        # ── テキスト抽出 ──────────────────────────
        try:
            result = md_converter.convert(str(src_file))
            markdown = result.text_content
        except Exception as e:
            print(f"    テキスト抽出エラー: {e}")
            markdown = f"[変換エラー: {e}]"

        st = SourceText(source_file=src_file.name, markdown=markdown)
        source_texts.append(st)

        # Markdownファイルとして保存
        out_md = workspace.texts_dir / f"{src_file.stem}.md"
        out_md.write_text(markdown, encoding="utf-8")

        # ── 画像抽出（PPTXのみ）────────────────────
        if src_file.suffix.lower() in _IMAGE_EXTS:
            entries = _extract_images_from_pptx(
                src_file, workspace, src_file.name, img_counter
            )
            img_counter += len(entries)
            image_entries.extend(entries)

    # 画像マニフェストをJSONで保存
    manifest_data = [
        {
            "id": e.id,
            "file": e.file,
            "source_file": e.source_file,
            "slide_index": e.slide_index,
            "caption": e.caption,
        }
        for e in image_entries
    ]
    workspace.image_manifest.write_text(
        json.dumps(manifest_data, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    return source_texts, image_entries


def load_image_manifest(workspace: Workspace) -> list[ImageEntry]:
    """保存済みの画像マニフェストを読み込む"""
    if not workspace.image_manifest.exists():
        return []
    data = json.loads(workspace.image_manifest.read_text(encoding="utf-8"))
    return [ImageEntry(**d) for d in data]


def save_image_manifest(entries: list[ImageEntry], workspace: Workspace) -> None:
    """画像マニフェストをJSONで保存する（キャプション更新後に使う）"""
    manifest_data = [
        {
            "id": e.id,
            "file": e.file,
            "source_file": e.source_file,
            "slide_index": e.slide_index,
            "caption": e.caption,
        }
        for e in entries
    ]
    workspace.captioned_manifest.write_text(
        json.dumps(manifest_data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


# ──────────────────────────────────────────
# 内部ヘルパー
# ──────────────────────────────────────────

def _extract_images_from_pptx(
    pptx_path: Path,
    workspace: Workspace,
    source_name: str,
    start_counter: int,
) -> list[ImageEntry]:
    """PPTXファイルから画像を抽出してワークスペースに保存する"""
    entries: list[ImageEntry] = []
    counter = start_counter

    try:
        prs = Presentation(str(pptx_path))
    except Exception as e:
        print(f"    PPTX読み込みエラー: {e}")
        return entries

    for slide_idx, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            if shape.shape_type != 13:  # PICTURE
                continue
            try:
                blob = shape.image.blob
                content_type = shape.image.content_type
                ext = _content_type_to_ext(content_type)

                # 小さすぎる画像（アイコン等）はスキップ
                img = Image.open(io.BytesIO(blob))
                w, h = img.size
                if w < 100 or h < 100:
                    continue

                img_id = f"img_{counter:03d}"
                img_filename = f"{img_id}{ext}"
                img_path = workspace.images_dir / img_filename
                img_path.write_bytes(blob)

                entries.append(ImageEntry(
                    id=img_id,
                    file=str(img_path.relative_to(workspace.root)),
                    source_file=source_name,
                    slide_index=slide_idx,
                ))
                counter += 1

            except Exception as e:
                print(f"    画像抽出スキップ (slide {slide_idx}): {e}")

    return entries


def _content_type_to_ext(content_type: str) -> str:
    mapping = {
        "image/png": ".png",
        "image/jpeg": ".jpg",
        "image/gif": ".gif",
        "image/bmp": ".bmp",
        "image/tiff": ".tiff",
        "image/emf": ".emf",
        "image/wmf": ".wmf",
    }
    return mapping.get(content_type, ".png")
