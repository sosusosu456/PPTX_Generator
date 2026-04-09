"""
パイプライン ステップ間インターフェース定義。

各ステップは決められた形式で入力を受け取り、決められた形式で出力する。
このファイルのデータ型を変えない限り、各ステップの内部実装は自由に変更できる。

ワークスペース構造:
    data/workspace/
    ├── step1_texts/           # 元資料ごとのMarkdownテキスト (.md)
    ├── step1_images/          # 抽出画像ファイル群
    ├── step1_image_manifest.json   # 画像メタデータ一覧
    ├── step2_tagged_pool.json      # 意味タグ付きテキストプール
    ├── step3_image_manifest.json   # キャプション追記後の画像メタデータ
    ├── step5_slide_structure.md    # ★ 人間レビュー用スライド構成案
    └── step6_output.pptx           # 最終生成物
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path


# ──────────────────────────────────────────
# ステップ1 出力
# ──────────────────────────────────────────

@dataclass
class SourceText:
    """元資料から抽出した1ファイル分のテキスト情報"""
    source_file: str          # 元ファイルのパス（相対）
    markdown: str             # MarkItDownの変換結果


@dataclass
class ImageEntry:
    """抽出した1枚の画像情報（step1 → step3 → step5 で更新される）"""
    id: str                   # 一意ID（例: "img_001"）
    file: str                 # 画像ファイルのパス（ワークスペース相対）
    source_file: str          # 元資料のパス
    slide_index: int          # 元資料の何枚目のスライドか（-1=不明）
    caption: str = ""         # step3で付与するキャプション


# ──────────────────────────────────────────
# ステップ2 出力
# ──────────────────────────────────────────

@dataclass
class TaggedChunk:
    """意味タグが付いたテキストの断片"""
    id: str                        # 一意ID（例: "txt_001"）
    source_file: str               # 元資料
    tags: list[str]                # タグ例: ["[進捗データ]", "[数値指標]"]
    content: str                   # テキスト本文


@dataclass
class TaggedPool:
    """全元資料から抽出・タグ付けされたテキストプール（step5への入力）"""
    chunks: list[TaggedChunk] = field(default_factory=list)


# ──────────────────────────────────────────
# ステップ5 出力 / ステップ6 入力
# ──────────────────────────────────────────

@dataclass
class SlideSpec:
    """1枚のスライド仕様（構成案Markdownをパースした結果）"""
    index: int                # 1始まり
    template: str             # テンプレート種別
    title: str                # スライドタイトル
    body: str                 # 本文テキスト（箇条書き含む）
    image_id: str = ""        # 使用画像のID（なければ空文字）
    note: str = ""            # 備考

    # 有効なテンプレート種別
    VALID_TEMPLATES: list[str] = field(default_factory=lambda: [
        "タイトル", "アジェンダ", "データ提示", "課題一覧", "比較", "まとめ", "説明"
    ])


# ──────────────────────────────────────────
# ワークスペース パス管理
# ──────────────────────────────────────────

class Workspace:
    """ワークスペースのパスを一元管理するクラス"""

    def __init__(self, root: str | Path):
        self.root = Path(root)

    # --- step1 ---
    @property
    def texts_dir(self) -> Path:
        return self.root / "step1_texts"

    @property
    def images_dir(self) -> Path:
        return self.root / "step1_images"

    @property
    def image_manifest(self) -> Path:
        return self.root / "step1_image_manifest.json"

    # --- step2 ---
    @property
    def tagged_pool(self) -> Path:
        return self.root / "step2_tagged_pool.json"

    # --- step3 ---
    @property
    def captioned_manifest(self) -> Path:
        return self.root / "step3_image_manifest.json"

    # --- step5 ---
    @property
    def slide_structure(self) -> Path:
        return self.root / "step5_slide_structure.md"

    # --- step6 ---
    @property
    def output_pptx(self) -> Path:
        return self.root / "step6_output.pptx"

    def ensure_dirs(self) -> None:
        """必要なディレクトリをすべて作成する"""
        self.root.mkdir(parents=True, exist_ok=True)
        self.texts_dir.mkdir(exist_ok=True)
        self.images_dir.mkdir(exist_ok=True)
