"""
ステップ3: 画像処理（キャプション生成）

ステップ1で抽出した画像をGPT-4o Visionに投入し、
報告書での用途が判断できるレベルのキャプションを生成する。

入力:  workspace/step1_image_manifest.json + 画像ファイル群
出力:  workspace/step3_image_manifest.json（captionフィールドを埋める）
"""
from __future__ import annotations

import base64
import os
from pathlib import Path

from openai import AzureOpenAI

from .interfaces import ImageEntry, Workspace
from .step1_collect import load_image_manifest, save_image_manifest

_CAPTION_PROMPT = """\
この画像はスクラムマスターが作成した報告書に使われていたものです。
以下の形式で簡潔に説明してください（1〜2文）:
- グラフ・図表の場合: 種類、表示されている内容、読み取れる主要な数値や傾向
- スクリーンショットの場合: 何のツール・画面か、表示されている主な情報
- その他の図・イラストの場合: 何を表しているか

例:
「2024年Q3のスプリント進捗を示す棒グラフ。完了率78%、遅延タスク3件が確認できる。」
「Jiraのバックログ画面。優先度Highの未完了チケットが7件表示されている。」
"""


def caption_images(
    workspace: Workspace,
    client: AzureOpenAI | None = None,
    deployment: str | None = None,
) -> list[ImageEntry]:
    """
    画像マニフェストの全画像にキャプションを付与する。

    Args:
        workspace:  ワークスペース設定
        client:     AzureOpenAIクライアント
        deployment: GPT-4oのデプロイ名

    Returns:
        キャプション付きのImageEntryリスト（step3_image_manifest.jsonにも保存）
    """
    if client is None:
        client = _build_client()
    if deployment is None:
        deployment = os.getenv("AZURE_OPENAI_DEPLOYMENT_GPT4O", "gpt-4o")

    entries = load_image_manifest(workspace)
    if not entries:
        print("  画像が見つかりません（スキップ）")
        return []

    print(f"  画像数: {len(entries)}枚")
    for entry in entries:
        img_path = workspace.root / entry.file
        if not img_path.exists():
            print(f"  スキップ（ファイルなし）: {entry.file}")
            continue

        # EMF/WMF はVision APIで扱えないのでスキップ
        if img_path.suffix.lower() in (".emf", ".wmf"):
            entry.caption = "[EMF/WMF形式のため自動キャプション不可]"
            continue

        print(f"  キャプション生成中: {entry.id} ({img_path.name})")
        entry.caption = _generate_caption(client, deployment, img_path)
        print(f"    → {entry.caption[:60]}...")

    save_image_manifest(entries, workspace)
    return entries


# ──────────────────────────────────────────
# 内部ヘルパー
# ──────────────────────────────────────────

def _generate_caption(client: AzureOpenAI, deployment: str, img_path: Path) -> str:
    try:
        b64 = base64.b64encode(img_path.read_bytes()).decode()
        ext = img_path.suffix.lower().lstrip(".")
        mime = _ext_to_mime(ext)

        response = client.chat.completions.create(
            model=deployment,
            messages=[
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": _CAPTION_PROMPT},
                        {
                            "type": "image_url",
                            "image_url": {"url": f"data:{mime};base64,{b64}"},
                        },
                    ],
                }
            ],
            max_tokens=150,
            temperature=0,
        )
        return response.choices[0].message.content.strip()
    except Exception as e:
        return f"[キャプション生成エラー: {e}]"


def _ext_to_mime(ext: str) -> str:
    mapping = {
        "png": "image/png",
        "jpg": "image/jpeg",
        "jpeg": "image/jpeg",
        "gif": "image/gif",
        "bmp": "image/bmp",
        "tiff": "image/tiff",
        "tif": "image/tiff",
    }
    return mapping.get(ext, "image/png")


def _build_client() -> AzureOpenAI:
    endpoint = os.getenv("AZURE_OPENAI_ENDPOINT")
    api_key = os.getenv("AZURE_OPENAI_API_KEY")
    api_version = os.getenv("AZURE_OPENAI_API_VERSION", "2024-12-01-preview")
    if not endpoint or not api_key:
        raise EnvironmentError(
            "環境変数 AZURE_OPENAI_ENDPOINT と AZURE_OPENAI_API_KEY を設定してください。"
        )
    return AzureOpenAI(azure_endpoint=endpoint, api_key=api_key, api_version=api_version)
