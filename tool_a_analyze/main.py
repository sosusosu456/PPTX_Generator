"""
Tool A: 過去パワポ分析スクリプト

使い方:
  # .env をプロジェクトルートに作成してから実行
  python -m tool_a_analyze.main data/input_pptx/

  # 特定ファイルのみ
  python -m tool_a_analyze.main data/input_pptx/sample.pptx

  # LLM分類をスキップ（テキスト・レイアウト分析のみ）
  python -m tool_a_analyze.main data/input_pptx/ --no-classify

  # 出力先を変更
  python -m tool_a_analyze.main data/input_pptx/ --output data/analysis_output/
"""
from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from dotenv import load_dotenv

# python tool_a_analyze/main.py で直接実行された場合もインポートできるようにする
if __package__ is None or __package__ == "":
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    from tool_a_analyze.layout_analyzer import analyze_layout
    from tool_a_analyze.report_generator import generate_report
    from tool_a_analyze.slide_classifier import classify_slides
    from tool_a_analyze.text_analyzer import analyze_text
else:
    from .layout_analyzer import analyze_layout
    from .report_generator import generate_report
    from .slide_classifier import classify_slides
    from .text_analyzer import analyze_text


def main() -> None:
    load_dotenv()

    parser = argparse.ArgumentParser(
        description="過去パワポを分析してレポートを生成するツール (Tool A)"
    )
    parser.add_argument(
        "input",
        help="分析するPPTXファイル、またはPPTXが入っているフォルダのパス",
    )
    parser.add_argument(
        "--output",
        default="data/analysis_output",
        help="レポートの出力先フォルダ (デフォルト: data/analysis_output)",
    )
    parser.add_argument(
        "--no-classify",
        action="store_true",
        help="GPT-4oによるスライド役割分類をスキップする",
    )
    args = parser.parse_args()

    input_path = Path(args.input)
    output_dir = Path(args.output)

    # 対象ファイルの収集
    if input_path.is_dir():
        pptx_files = sorted(input_path.glob("*.pptx"))
    elif input_path.suffix.lower() == ".pptx":
        pptx_files = [input_path]
    else:
        print(f"エラー: .pptx ファイルまたはフォルダを指定してください: {input_path}", file=sys.stderr)
        sys.exit(1)

    if not pptx_files:
        print(f"PPTXファイルが見つかりませんでした: {input_path}", file=sys.stderr)
        sys.exit(1)

    print(f"対象ファイル数: {len(pptx_files)}")
    print(f"出力先: {output_dir.resolve()}")
    print()

    for pptx_file in pptx_files:
        _process_file(pptx_file, output_dir, skip_classify=args.no_classify)

    print("\n完了！")


def _process_file(pptx_file: Path, output_dir: Path, skip_classify: bool) -> None:
    print(f"処理中: {pptx_file.name}")

    # ── Step 1: テキスト分析 ──────────────────
    print("  [1/3] テキスト構造を分析中（MarkItDown）...")
    try:
        text_result = analyze_text(pptx_file)
    except Exception as e:
        print(f"  テキスト分析エラー: {e}")
        return

    # ── Step 2: レイアウト分析 ───────────────
    print("  [2/3] レイアウト情報を分析中（python-pptx）...")
    try:
        layout_result = analyze_layout(pptx_file)
    except Exception as e:
        print(f"  レイアウト分析エラー: {e}")
        return

    # ── Step 3: スライド役割分類 ─────────────
    if skip_classify:
        print("  [3/3] スライド分類スキップ")
        classifications = []
    else:
        print(f"  [3/3] スライド役割を分類中（GPT-4o, {text_result.total_slides}枚）...")
        slide_texts = [
            (s.slide_index, s.raw_markdown)
            for s in text_result.slides
        ]
        try:
            classifications = classify_slides(slide_texts)
        except EnvironmentError as e:
            print(f"  分類エラー（Azure OpenAI 未設定）: {e}")
            print("  --no-classify オプションで分類をスキップできます")
            classifications = []
        except Exception as e:
            print(f"  分類エラー: {e}")
            classifications = []

    # ── Step 4: レポート生成 ──────────────────
    stem = pptx_file.stem
    json_path, md_path = generate_report(
        text_result, layout_result, classifications, output_dir, stem
    )
    print(f"  -> JSON: {json_path}")
    print(f"  -> MD:   {md_path}")
    print(f"  完了（{text_result.total_slides}スライド）")
    print()


if __name__ == "__main__":
    main()
