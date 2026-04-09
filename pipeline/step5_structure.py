"""
ステップ5: スライド構成案生成

素材プール（タグ付きテキスト + 画像キャプション）と
報告目的・分量指示をもとに、LLMがスライド構成案をMarkdownで生成する。

★ 出力ファイルを人間がレビューしてからステップ6へ進む ★

入力:
  - workspace/step2_tagged_pool.json
  - workspace/step3_image_manifest.json（なければstep1のものを使用）
  - 報告目的・分量指示（CLI引数）

出力:
  - workspace/step5_slide_structure.md

スライド構成案のフォーマット:
  ## [スライド N]
  テンプレート: <種別>
  タイトル: <タイトル>
  本文:
  <本文テキスト>
  画像ID: <img_xxx or 空>
  備考: <備考>
  ---
"""
from __future__ import annotations

import json
import os
from pathlib import Path

from openai import AzureOpenAI

from .interfaces import ImageEntry, TaggedPool, Workspace
from .step1_collect import load_image_manifest
from .step2_tag import load_tagged_pool

# テンプレート種別と用途の説明
_TEMPLATE_DESCRIPTIONS = """
テンプレート種別（必ずこの中から選ぶこと）:
  タイトル    : 表紙・セクション区切り。タイトルとサブタイトルのみ。
  アジェンダ  : 目次。箇条書きでスライドの流れを示す。
  データ提示  : グラフ・数値・進捗など定量データが主体。画像IDを指定できる。
  課題一覧    : 課題・障害・リスクのリスト。対応状況も含む。
  比較        : 複数案・状況の対比。左右2列か上下で並べる。
  まとめ      : 結論・サマリ・ネクストアクション。
  説明        : 概念説明・背景・定性的な情報。テキスト主体。
"""

_SYSTEM_PROMPT = f"""\
あなたはスクラムマスターの報告書作成を支援するアシスタントです。
提供された素材（タグ付きテキストと画像情報）をもとに、PowerPointのスライド構成案を生成してください。

{_TEMPLATE_DESCRIPTIONS}

出力フォーマット（必ずこの形式で出力すること）:
# スライド構成案

## [スライド 1]
テンプレート: タイトル
タイトル: <スライドタイトル>
本文:
<本文テキスト（箇条書きは「・」で始める）>
画像ID: <img_xxx または空欄>
備考: <補足事項や注意点>

---

## [スライド 2]
...

ルール:
- 1枚のスライドの本文は箇条書き5〜7項目以内に収める
- テキストは日本語で書く
- 素材に含まれていない内容は作らない（ハルシネーション禁止）
- 画像IDは素材リストに存在するものだけ使う
- 必ず指定されたスライド枚数ぴったりに収める
"""


def generate_structure(
    workspace: Workspace,
    purpose: str,
    slide_count: int,
    focus: str = "",
    client: AzureOpenAI | None = None,
    deployment: str | None = None,
) -> Path:
    """
    スライド構成案を生成してMarkdownファイルに保存する。

    Args:
        workspace:   ワークスペース設定
        purpose:     報告目的（例: "週次スクラム進捗報告"）
        slide_count: スライド枚数
        focus:       重点トピック（例: "課題フォーカス"、空でもよい）
        client:      AzureOpenAIクライアント
        deployment:  デプロイ名

    Returns:
        生成されたMarkdownファイルのPath
    """
    if client is None:
        client = _build_client()
    if deployment is None:
        deployment = os.getenv("AZURE_OPENAI_DEPLOYMENT_GPT4O", "gpt-4o")

    pool = load_tagged_pool(workspace)

    # キャプション付きマニフェストを優先、なければstep1のものを使用
    if workspace.captioned_manifest.exists():
        manifest_path = workspace.captioned_manifest
    else:
        manifest_path = workspace.image_manifest

    images: list[ImageEntry] = []
    if manifest_path.exists():
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        images = [ImageEntry(**d) for d in data]

    user_message = _build_user_message(pool, images, purpose, slide_count, focus)

    print(f"  LLMに構成案を生成させています（目標: {slide_count}枚）...")
    try:
        response = client.chat.completions.create(
            model=deployment,
            messages=[
                {"role": "system", "content": _SYSTEM_PROMPT},
                {"role": "user", "content": user_message},
            ],
            max_tokens=3000,
            temperature=0.3,
        )
        structure_md = response.choices[0].message.content.strip()
    except Exception as e:
        raise RuntimeError(f"構成案生成エラー: {e}") from e

    workspace.slide_structure.write_text(structure_md, encoding="utf-8")
    return workspace.slide_structure


def parse_structure(md_path: Path) -> list[dict]:
    """
    スライド構成案Markdownをパースして辞書のリストを返す。
    step6_generate.py が使用する。

    Returns:
        [
          {
            "index": 1,
            "template": "タイトル",
            "title": "...",
            "body": "...",
            "image_id": "img_001",
            "note": "..."
          },
          ...
        ]
    """
    text = md_path.read_text(encoding="utf-8")
    slides = []
    current: dict | None = None

    for line in text.splitlines():
        stripped = line.strip()

        # スライドブロック開始
        if stripped.startswith("## [スライド"):
            if current:
                slides.append(_finalize(current))
            import re
            m = re.search(r"\d+", stripped)
            idx = int(m.group()) if m else len(slides) + 1
            current = {"index": idx, "template": "", "title": "", "body": [], "image_id": "", "note": ""}
            continue

        if current is None:
            continue

        if stripped.startswith("テンプレート:"):
            current["template"] = stripped.replace("テンプレート:", "").strip()
        elif stripped.startswith("タイトル:"):
            current["title"] = stripped.replace("タイトル:", "").strip()
        elif stripped.startswith("画像ID:"):
            current["image_id"] = stripped.replace("画像ID:", "").strip()
        elif stripped.startswith("備考:"):
            current["note"] = stripped.replace("備考:", "").strip()
        elif stripped == "本文:":
            pass  # 次の行から本文開始
        elif stripped == "---":
            if current:
                slides.append(_finalize(current))
                current = None
        else:
            if stripped and current.get("title"):  # 本文行
                current["body"].append(stripped)

    if current:
        slides.append(_finalize(current))

    return slides


# ──────────────────────────────────────────
# 内部ヘルパー
# ──────────────────────────────────────────

def _build_user_message(pool: TaggedPool, images: list[ImageEntry], purpose: str, slide_count: int, focus: str) -> str:
    lines = [
        f"【報告目的】{purpose}",
        f"【スライド枚数】{slide_count}枚",
    ]
    if focus:
        lines.append(f"【重点トピック】{focus}")
    lines.append("")

    # タグ付きテキスト素材（最大3000文字）
    lines.append("【テキスト素材】")
    total_chars = 0
    for chunk in pool.chunks:
        entry = f"タグ: {', '.join(chunk.tags)}\n{chunk.content}\n"
        if total_chars + len(entry) > 3000:
            lines.append("（以下省略）")
            break
        lines.append(entry)
        total_chars += len(entry)

    # 画像素材
    if images:
        lines.append("\n【画像素材】")
        for img in images:
            caption = img.caption or "（キャプションなし）"
            lines.append(f"- {img.id}: {caption}")

    return "\n".join(lines)


def _finalize(current: dict) -> dict:
    current["body"] = "\n".join(current["body"])
    return current


def _build_client() -> AzureOpenAI:
    endpoint = os.getenv("AZURE_OPENAI_ENDPOINT")
    api_key = os.getenv("AZURE_OPENAI_API_KEY")
    api_version = os.getenv("AZURE_OPENAI_API_VERSION", "2024-12-01-preview")
    if not endpoint or not api_key:
        raise EnvironmentError(
            "環境変数 AZURE_OPENAI_ENDPOINT と AZURE_OPENAI_API_KEY を設定してください。"
        )
    return AzureOpenAI(azure_endpoint=endpoint, api_key=api_key, api_version=api_version)
