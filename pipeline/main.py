"""
パイプライン CLI オーケストレーター

使い方:
  # ステップ1: 元資料から素材を集約する
  python pipeline/main.py collect --input data/source_materials/

  # ステップ2: テキストに意味タグを付与する
  python pipeline/main.py tag

  # ステップ3: 画像キャプションを生成する（GPT-4o Vision）
  python pipeline/main.py caption

  # ステップ5: スライド構成案を生成する（レビュー前）
  python pipeline/main.py structure --purpose "週次スクラム進捗報告" --slides 6 --focus "課題フォーカス"

  # ★ ここで workspace/step5_slide_structure.md を人間がレビュー・編集 ★

  # ステップ6: レビュー済み構成案からPPTXを生成する
  python pipeline/main.py generate

  # ステップ1〜5を一括実行（ステップ5のレビューまで）
  python pipeline/main.py run --input data/source_materials/ --purpose "週次報告" --slides 6
"""
from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

from dotenv import load_dotenv

# 直接実行 / モジュール実行 両対応
if __package__ is None or __package__ == "":
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    from pipeline.interfaces import Workspace
    from pipeline.step1_collect import collect
    from pipeline.step2_tag import tag_texts
    from pipeline.step3_caption import caption_images
    from pipeline.step5_structure import generate_structure
    from pipeline.step6_generate import generate_pptx
else:
    from .interfaces import Workspace
    from .step1_collect import collect
    from .step2_tag import tag_texts
    from .step3_caption import caption_images
    from .step5_structure import generate_structure
    from .step6_generate import generate_pptx

DEFAULT_WORKSPACE = "data/workspace"
DEFAULT_TEMPLATE = "templates/base.pptx"


def main() -> None:
    load_dotenv()

    parser = argparse.ArgumentParser(
        description="PPT自動生成パイプライン",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--workspace", default=DEFAULT_WORKSPACE,
        help=f"作業ディレクトリ (デフォルト: {DEFAULT_WORKSPACE})",
    )
    parser.add_argument(
        "--template", default=DEFAULT_TEMPLATE,
        help=f"テンプレートPPTXパス (デフォルト: {DEFAULT_TEMPLATE})",
    )

    sub = parser.add_subparsers(dest="command", required=True)

    # ── collect ─────────────────────────────
    p_collect = sub.add_parser("collect", help="ステップ1: 元資料から素材を集約する")
    p_collect.add_argument(
        "--input", required=True,
        help="元資料が入ったフォルダのパス",
    )

    # ── tag ─────────────────────────────────
    sub.add_parser("tag", help="ステップ2: テキストに意味タグを付与する（Azure OpenAI必要）")

    # ── caption ─────────────────────────────
    sub.add_parser("caption", help="ステップ3: 画像キャプションを生成する（Azure OpenAI必要）")

    # ── structure ───────────────────────────
    p_structure = sub.add_parser("structure", help="ステップ5: スライド構成案を生成する（Azure OpenAI必要）")
    p_structure.add_argument("--purpose", required=True, help="報告目的（例: '週次スクラム進捗報告'）")
    p_structure.add_argument("--slides", type=int, default=6, help="スライド枚数（デフォルト: 6）")
    p_structure.add_argument("--focus", default="", help="重点トピック（例: '課題フォーカス'）")

    # ── generate ────────────────────────────
    sub.add_parser("generate", help="ステップ6: レビュー済み構成案からPPTXを生成する")

    # ── run ─────────────────────────────────
    p_run = sub.add_parser("run", help="ステップ1〜5を一括実行（構成案レビューまで）")
    p_run.add_argument("--input", required=True, help="元資料が入ったフォルダのパス")
    p_run.add_argument("--purpose", required=True, help="報告目的")
    p_run.add_argument("--slides", type=int, default=6, help="スライド枚数")
    p_run.add_argument("--focus", default="", help="重点トピック")
    p_run.add_argument("--no-caption", action="store_true", help="ステップ3（画像キャプション）をスキップ")

    args = parser.parse_args()
    ws = Workspace(args.workspace)
    template = args.template if Path(args.template).exists() else None

    if args.command == "collect":
        _cmd_collect(ws, args.input)

    elif args.command == "tag":
        _cmd_tag(ws)

    elif args.command == "caption":
        _cmd_caption(ws)

    elif args.command == "structure":
        _cmd_structure(ws, args.purpose, args.slides, args.focus)

    elif args.command == "generate":
        _cmd_generate(ws, template)

    elif args.command == "run":
        _cmd_collect(ws, args.input)
        _cmd_tag(ws)
        if not args.no_caption:
            _cmd_caption(ws)
        _cmd_structure(ws, args.purpose, args.slides, args.focus)
        print()
        print("=" * 60)
        print(f"★ スライド構成案を確認・編集してください ★")
        print(f"   {ws.slide_structure.resolve()}")
        print()
        print("編集が完了したら以下のコマンドでPPTXを生成できます:")
        print(f"  python pipeline/main.py generate --workspace {args.workspace}")
        print("=" * 60)


# ──────────────────────────────────────────
# 各コマンドの実装
# ──────────────────────────────────────────

def _cmd_collect(ws: Workspace, input_dir: str) -> None:
    print("\n[ステップ1] 素材集約 ─────────────────────")
    texts, images = collect(input_dir, ws)
    print(f"  テキスト: {len(texts)}ファイル")
    print(f"  画像:     {len(images)}枚")


def _cmd_tag(ws: Workspace) -> None:
    print("\n[ステップ2] テキストタグ付け ─────────────")
    try:
        pool = tag_texts(ws)
        print(f"  タグ付きチャンク: {len(pool.chunks)}件")
        print(f"  → {ws.tagged_pool}")
    except EnvironmentError as e:
        print(f"  エラー（Azure OpenAI未設定）: {e}")
        sys.exit(1)


def _cmd_caption(ws: Workspace) -> None:
    print("\n[ステップ3] 画像キャプション生成 ──────────")
    try:
        entries = caption_images(ws)
        print(f"  キャプション生成完了: {len(entries)}枚")
        print(f"  → {ws.captioned_manifest}")
    except EnvironmentError as e:
        print(f"  エラー（Azure OpenAI未設定）: {e}")
        sys.exit(1)


def _cmd_structure(ws: Workspace, purpose: str, slides: int, focus: str) -> None:
    print("\n[ステップ5] スライド構成案生成 ─────────────")
    try:
        out_path = generate_structure(ws, purpose, slides, focus)
        print(f"  生成完了: {out_path}")
    except EnvironmentError as e:
        print(f"  エラー（Azure OpenAI未設定）: {e}")
        sys.exit(1)
    except RuntimeError as e:
        print(f"  エラー: {e}")
        sys.exit(1)


def _cmd_generate(ws: Workspace, template: str | None) -> None:
    print("\n[ステップ6] PPTX生成 ────────────────────")
    try:
        out_path = generate_pptx(ws, template)
        print(f"  生成完了: {out_path.resolve()}")
    except (FileNotFoundError, ValueError) as e:
        print(f"  エラー: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
