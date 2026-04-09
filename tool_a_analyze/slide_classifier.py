"""
GPT-4o (Azure OpenAI) を使ったスライド役割分類モジュール。
各スライドのテキスト情報をもとに、スライドの「役割」を分類する。

分類カテゴリ:
  - タイトル       : 資料の表紙・セクション扉
  - アジェンダ     : 目次・内容一覧
  - データ提示     : グラフ・数値・進捗などのデータを主体とするスライド
  - 課題一覧       : 課題・問題・リスクのリスト
  - 比較           : 複数案の比較・対比
  - まとめ         : 結論・サマリ・ネクストアクション
  - 説明           : 概念説明・背景情報・テキスト主体
  - その他         : 上記に当てはまらないもの
"""
from __future__ import annotations

import os
from dataclasses import dataclass

from openai import AzureOpenAI

# 分類カテゴリ定義
SLIDE_ROLES = [
    "タイトル",
    "アジェンダ",
    "データ提示",
    "課題一覧",
    "比較",
    "まとめ",
    "説明",
    "その他",
]

_SYSTEM_PROMPT = """\
あなたはスクラムマスターが作成した報告用PowerPointスライドの内容を分析するアシスタントです。
スライドのテキスト内容をもとに、そのスライドの「役割」を以下のカテゴリから1つだけ選んでください。

カテゴリ:
- タイトル       : 資料の表紙、またはセクション扉スライド
- アジェンダ     : 目次・内容一覧スライド
- データ提示     : グラフ・数値・進捗などのデータが主体のスライド
- 課題一覧       : 課題・問題・リスクのリストが主体のスライド
- 比較           : 複数案や状況の比較・対比が主体のスライド
- まとめ         : 結論・サマリ・ネクストアクションが主体のスライド
- 説明           : 概念説明・背景情報などテキスト説明が主体のスライド
- その他         : 上記に当てはまらないもの

回答は必ずカテゴリ名のみを1行で返してください。説明は不要です。
"""


@dataclass
class SlideClassification:
    """1スライドの分類結果"""
    slide_index: int
    role: str          # 分類カテゴリ
    confidence: str    # "high" / "low"（判断が難しい場合 low）
    reason: str        # 分類の根拠（簡潔に）


def classify_slides(
    slide_texts: list[tuple[int, str]],
    client: AzureOpenAI | None = None,
    deployment: str | None = None,
) -> list[SlideClassification]:
    """
    スライドのテキストリストを受け取り、各スライドの役割を分類する。

    Args:
        slide_texts: [(slide_index, text), ...] のリスト
        client: AzureOpenAIクライアント（Noneの場合は環境変数から生成）
        deployment: デプロイ名（Noneの場合は環境変数 AZURE_OPENAI_DEPLOYMENT_GPT4O）

    Returns:
        SlideClassification のリスト
    """
    if client is None:
        client = _build_client()
    if deployment is None:
        deployment = os.getenv("AZURE_OPENAI_DEPLOYMENT_GPT4O", "gpt-4o")

    results = []
    for slide_idx, text in slide_texts:
        role, reason = _classify_single(client, deployment, slide_idx, text)
        # 根拠が得られた場合は confidence=high、フォールバックは low
        confidence = "low" if role == "その他" and not reason else "high"
        results.append(SlideClassification(
            slide_index=slide_idx,
            role=role,
            confidence=confidence,
            reason=reason,
        ))

    return results


def _classify_single(
    client: AzureOpenAI, deployment: str, idx: int, text: str
) -> tuple[str, str]:
    """単一スライドを分類し (role, reason) を返す"""
    # テキストが空の場合はスキップ
    if not text.strip():
        return "その他", "テキストなし"

    # トークン節約のため先頭1000文字に制限
    truncated = text[:1000]

    try:
        response = client.chat.completions.create(
            model=deployment,
            messages=[
                {"role": "system", "content": _SYSTEM_PROMPT},
                {
                    "role": "user",
                    "content": (
                        f"スライド {idx + 1} のテキスト内容:\n\n{truncated}\n\n"
                        "このスライドの役割カテゴリを1つ答えてください。\n"
                        "次の形式で回答してください:\n"
                        "カテゴリ: <カテゴリ名>\n"
                        "根拠: <1〜2文で理由>"
                    ),
                },
            ],
            max_tokens=100,
            temperature=0,
        )
        raw = response.choices[0].message.content.strip()
        return _parse_response(raw)

    except Exception as e:
        return "その他", f"分類エラー: {e}"


def _parse_response(raw: str) -> tuple[str, str]:
    """レスポンスをパースして (role, reason) を返す"""
    role = "その他"
    reason = ""

    for line in raw.splitlines():
        if line.startswith("カテゴリ:"):
            candidate = line.replace("カテゴリ:", "").strip()
            if candidate in SLIDE_ROLES:
                role = candidate
        elif line.startswith("根拠:"):
            reason = line.replace("根拠:", "").strip()

    # フォールバック: 1行回答（カテゴリ名のみ）
    if role == "その他":
        first_line = raw.splitlines()[0].strip() if raw else ""
        if first_line in SLIDE_ROLES:
            role = first_line

    return role, reason


def _build_client() -> AzureOpenAI:
    """環境変数から AzureOpenAI クライアントを生成する"""
    endpoint = os.getenv("AZURE_OPENAI_ENDPOINT")
    api_key = os.getenv("AZURE_OPENAI_API_KEY")
    api_version = os.getenv("AZURE_OPENAI_API_VERSION", "2024-12-01-preview")

    if not endpoint or not api_key:
        raise EnvironmentError(
            "環境変数 AZURE_OPENAI_ENDPOINT と AZURE_OPENAI_API_KEY を設定してください。"
        )

    return AzureOpenAI(
        azure_endpoint=endpoint,
        api_key=api_key,
        api_version=api_version,
    )
