"""
ステップ2: テキスト構造化（意味タグ付け）

ステップ1で得たMarkdownテキストをLLMに投入し、
情報の種類ごとに意味タグを付与する。

タグ体系:
  [進捗データ]   スプリント進捗、完了率、ベロシティなど
  [課題一覧]     課題、問題、障害、リスク
  [成果・実績]   達成事項、完了タスク、デリバリー実績
  [スケジュール] 予定、マイルストーン、リリース日程
  [数値指標]     KPI、メトリクス、定量データ
  [意思決定]     決定事項、承認依頼、選択肢の比較
  [背景・文脈]   前提情報、経緯、説明

入力:  workspace/step1_texts/*.md
出力:  workspace/step2_tagged_pool.json
"""
from __future__ import annotations

import json
import os
from pathlib import Path

from openai import AzureOpenAI

from .interfaces import TaggedChunk, TaggedPool, Workspace

TAGS = [
    "[進捗データ]",
    "[課題一覧]",
    "[成果・実績]",
    "[スケジュール]",
    "[数値指標]",
    "[意思決定]",
    "[背景・文脈]",
]

_SYSTEM_PROMPT = f"""\
あなたはスクラムマスターの報告書作成を支援するアシスタントです。
与えられたMarkdownテキストを読み、情報の塊（段落・箇条書きグループ）ごとに
以下のタグを付与してJSON配列で返してください。

使用できるタグ:
{chr(10).join(f'  {t}' for t in TAGS)}

出力形式（JSON配列）:
[
  {{
    "tags": ["[進捗データ]"],
    "content": "該当する文章・箇条書きをそのまま抜粋"
  }},
  ...
]

ルール:
- 1つの塊に複数タグを付けてもよい
- 報告書に使えそうにない情報（装飾テキスト、ページ番号等）は含めない
- contentはできる限り原文のまま残す（要約しない）
- 必ずJSON配列のみを返す（説明文は不要）
"""


def tag_texts(workspace: Workspace, client: AzureOpenAI | None = None, deployment: str | None = None) -> TaggedPool:
    """
    step1_texts フォルダの全Markdownファイルをタグ付けし、TaggedPoolを返す。

    Args:
        workspace: ワークスペース設定
        client:    AzureOpenAIクライアント
        deployment: デプロイ名

    Returns:
        TaggedPool（workspace/step2_tagged_pool.json にも保存）
    """
    if client is None:
        client = _build_client()
    if deployment is None:
        deployment = os.getenv("AZURE_OPENAI_DEPLOYMENT_GPT4O", "gpt-4o")

    pool = TaggedPool()
    chunk_counter = 0

    md_files = sorted(workspace.texts_dir.glob("*.md"))
    if not md_files:
        print("  警告: step1_texts にMarkdownファイルがありません")
        return pool

    for md_file in md_files:
        print(f"  タグ付け中: {md_file.name}")
        text = md_file.read_text(encoding="utf-8")

        if not text.strip():
            continue

        chunks = _tag_single_file(client, deployment, md_file.name, text)
        for c in chunks:
            c.id = f"txt_{chunk_counter:03d}"
            chunk_counter += 1
            pool.chunks.append(c)

        print(f"    {len(chunks)}チャンク抽出")

    # JSON保存
    _save_pool(pool, workspace)
    return pool


def load_tagged_pool(workspace: Workspace) -> TaggedPool:
    """保存済みのTaggedPoolを読み込む"""
    if not workspace.tagged_pool.exists():
        return TaggedPool()
    data = json.loads(workspace.tagged_pool.read_text(encoding="utf-8"))
    pool = TaggedPool()
    for d in data:
        pool.chunks.append(TaggedChunk(
            id=d["id"],
            source_file=d["source_file"],
            tags=d["tags"],
            content=d["content"],
        ))
    return pool


# ──────────────────────────────────────────
# 内部ヘルパー
# ──────────────────────────────────────────

def _tag_single_file(client: AzureOpenAI, deployment: str, filename: str, text: str) -> list[TaggedChunk]:
    # 長いテキストは先頭4000文字に制限（トークン節約）
    truncated = text[:4000]

    try:
        response = client.chat.completions.create(
            model=deployment,
            messages=[
                {"role": "system", "content": _SYSTEM_PROMPT},
                {"role": "user", "content": f"ファイル名: {filename}\n\n{truncated}"},
            ],
            max_tokens=2000,
            temperature=0,
            response_format={"type": "json_object"},
        )
        raw = response.choices[0].message.content.strip()
        return _parse_response(raw, filename)
    except Exception as e:
        print(f"    タグ付けエラー: {e}")
        return []


def _parse_response(raw: str, source_file: str) -> list[TaggedChunk]:
    try:
        data = json.loads(raw)
        # response_format=json_object の場合、配列がラップされることがある
        if isinstance(data, dict):
            # キーが1つで配列の場合
            for v in data.values():
                if isinstance(v, list):
                    data = v
                    break
        if not isinstance(data, list):
            return []

        chunks = []
        for item in data:
            tags = item.get("tags", [])
            content = item.get("content", "").strip()
            if content:
                chunks.append(TaggedChunk(
                    id="",  # 呼び出し元で採番
                    source_file=source_file,
                    tags=tags,
                    content=content,
                ))
        return chunks
    except (json.JSONDecodeError, KeyError, TypeError):
        return []


def _save_pool(pool: TaggedPool, workspace: Workspace) -> None:
    data = [
        {"id": c.id, "source_file": c.source_file, "tags": c.tags, "content": c.content}
        for c in pool.chunks
    ]
    workspace.tagged_pool.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def _build_client() -> AzureOpenAI:
    endpoint = os.getenv("AZURE_OPENAI_ENDPOINT")
    api_key = os.getenv("AZURE_OPENAI_API_KEY")
    api_version = os.getenv("AZURE_OPENAI_API_VERSION", "2024-12-01-preview")
    if not endpoint or not api_key:
        raise EnvironmentError(
            "環境変数 AZURE_OPENAI_ENDPOINT と AZURE_OPENAI_API_KEY を設定してください。"
        )
    return AzureOpenAI(azure_endpoint=endpoint, api_key=api_key, api_version=api_version)
