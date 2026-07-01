---
name: pptx_willcstyle
description: WILLC（ウィルク株式会社）ブランドのPPTX資料を作成するスキル。「ウィルク資料作って」「WILLC PPTX」「提案書作って（ウィルク用）」などで発動。スライドマスター＋4レイアウト（Cover/Section/Bullets/TwoCol）が組み込まれた.pptxを生成する。Cover には WILLC フルロゴ、本文スライド右上には WILLC シンボルロゴが自動配置される。
---

# WILLC PPTX 資料作成スキル

ウィルク株式会社のスライドマスターと4つのレイアウト（Cover / Section / Bullets / TwoCol）を **.pptxファイルの中に組み込んだ状態** で出力する。納品先がPowerPointを編集するときに「新しいスライド」から4レイアウトを選べる。

## デザイン仕様

- **白背景**（グラデ枠なし・クリーン）
- 右上に WILLC シンボルロゴ（マスター継承・全スライド共通）
- Cover には WILLC フルロゴ（W+WILLC）を下部中央に自動配置
- 箇条書き系タイトル下に50%幅のアクセントイエロー下線
- ブレットは **黒の丸（●）**、本文左端はタイトル左端と揃う
- フォント: Noto Sans JP
- BudouX で日本語の自然な改行

### カラーパレット

| 用途 | カラー |
|---|---|
| 背景（白） | `#FFFFFF` |
| メインテキスト（黒） | `#000000` |
| アクセント（イエロー） | `#FFE100` |
| サブテキスト（グレー） | `#666666` |

## レイアウトの使い分け

| レイアウト | 用途 |
|---|---|
| `Cover` | 表紙（中央タイトル + サブタイトル + 下部中央フルロゴ） |
| `Section` | セクション区切り（中央に1行タイトル） |
| `Bullets` | 箇条書き（タイトル + イエロー下線 + 箇条書き） |
| `TwoCol` | 2列箇条書き（タイトル + イエロー下線 + 左右サブタイトル + 2カラム本文） |

### レイアウト内のプレースホルダー構成

- **Cover**: タイトル (idx=0) + サブタイトル (idx=1) + フルロゴ自動配置
- **Section**: タイトル (idx=0)
- **Bullets**: タイトル (idx=0) + 本文 (idx=1)
- **TwoCol**: タイトル (idx=0) + 左サブタイトル (idx=10) + 左本文 (idx=1) + 右サブタイトル (idx=11) + 右本文 (idx=2)

## イントロは無し

**WILLC版は冒頭イントロスライドを自動挿入しない**。`Deck()` は空テンプレからスタートし、ユーザーが必要なスライドを `d.cover()` / `d.bullets()` 等で組み立てる。会社紹介スライドが必要な場合は手動で `d.bullets("ウィルク株式会社について", [...])` を追加する。

## 同梱ファイル

- `willc.pptx` — テンプレート（マスター＋4レイアウト＋WILLC ロゴ／下線色 #FFE100）
- `willc_logo_symbol.png` — シンボルロゴ（W+黄色しずく・本文スライド右上用）
- `willc_logo_full.png` — フルロゴ（W+WILLC文字・Cover下部用）
- `willc_pptx.py` — スライド生成用 Python ヘルパー（`Deck` クラス）

## 手順

### 1. プロジェクトフォルダを作る

`~/dev-projects/<プロジェクト名>/` を作成し、以下をコピー:

```bash
mkdir -p ~/dev-projects/<プロジェクト名>
cp ~/.claude/skills/pptx_willcstyle/willc.pptx ~/dev-projects/<プロジェクト名>/
cp ~/.claude/skills/pptx_willcstyle/willc_pptx.py ~/dev-projects/<プロジェクト名>/
cp ~/.claude/skills/pptx_willcstyle/willc_logo_full.png ~/dev-projects/<プロジェクト名>/
```

`willc_logo_symbol.png` はテンプレ pptx に組み込み済みなのでコピー不要。
`willc_logo_full.png` は Cover でランタイム参照されるので必ずコピー。

### 2. 依存をインストール（初回のみ）

```bash
pip install python-pptx budoux Pillow
```

Windowsで `pip` が無い場合：`python -m pip install python-pptx budoux Pillow`

### 3. ビルドスクリプトを書く

`build.py` を作成し、以下のように `Deck` を使ってスライドを組み立てる:

```python
from willc_pptx import Deck

d = Deck()

# 表紙（WILLC フルロゴが自動で下部中央に入る）
d.cover("外国人人材紹介サービスのご提案", "ウィルク株式会社")

# セクション区切り
d.section("01. サービス概要")

# 箇条書き
d.bullets("ご提供するサービス",
    ["特定技能ビザ取得サポート",
     "登録支援機関業務（10項目）",
     "受入企業向け制度説明会"])

# 2列の対比
d.twocol("導入前後の変化",
    ["人材確保が不安定", "言語サポート不足", "ビザ手続きが煩雑"],
    ["継続的な人材供給", "多言語サポート完備", "ワンストップで対応"],
    left_head="Before", right_head="After")

# 締めスライド
d.cover("お問い合わせ", "ウィルク株式会社  s-araki@willc.co.jp")

d.save("output.pptx")
```

### 4. 実行

```bash
cd ~/dev-projects/<プロジェクト名>
python build.py
```

### 5. （任意）PDF化

PowerPointで開いて確認するのが手軽。コマンドラインでPDF出力する場合はOSに合わせて。

## API リファレンス

### `Deck(template=None)`

WILLCテンプレ `willc.pptx` をロードしてデッキを作る。
- `template=<path>`: 任意の.pptxをテンプレとして読み込み（全スライド削除）
- **イントロスライドの自動挿入はなし**

### `d.cover(title, subtitle="")`

表紙スライドを追加。**下部中央に WILLC フルロゴ（willc_logo_full.png）を自動配置**する。

### `d.section(title)`

セクション区切りスライドを追加。

### `d.bullets(title, items: list[str])`

箇条書きスライドを追加。`items` の各要素が1ブレット。タイトル下にアクセントイエロー（#FFE100）の下線が引かれる。

### `d.twocol(title, left: list[str], right: list[str], left_head=None, right_head=None)`

2列箇条書きスライドを追加。`left_head` / `right_head` を指定すると、専用のサブタイトルプレースホルダー (idx=10 左, idx=11 右) に入る（本文より大きく・タイトルより少し小さい・ブレットなし）。

**PowerPointで手動編集する場合**: 「新しいスライド > TwoCol」を選ぶと5つのプレースホルダー（タイトル / 左サブタイトル / 左本文 / 右サブタイトル / 右本文）が表示される。

### `d.save(path)`

`.pptx` として保存。

### 文字数の自動折り返し（max_chars）

各レイアウトのプレースホルダ幅とフォントサイズに合わせて、BudouX で文節境界に折り返す。デフォルト値は `willc_pptx.WRAP` で調整可能:

```python
import willc_pptx
willc_pptx.WRAP["bullets_body"] = 28
```

| キー | デフォルト | 用途 |
|---|---|---|
| `cover_title` | 12 | 表紙タイトル（60pt） |
| `cover_subtitle` | 24 | 表紙サブタイトル（22pt） |
| `section` | 16 | セクション区切り（46pt） |
| `bullets_title` | 22 | 箇条書きタイトル（36pt） |
| `bullets_body` | 28 | 箇条書き本文（22pt） |
| `twocol_title` | 22 | 2列タイトル（36pt） |
| `twocol_head` | 16 | 2列カラムサブタイトル（28pt） |
| `twocol_body` | 16 | 2列本文（19pt） |

### 孤立行（寡婦）の自動回避

- `jp_wrap()` の末尾処理で、最後の行の幅が `ORPHAN_MIN_W`（デフォルト 3.0 = 全角3文字相当）以下なら、直前の行に吸収する
- 「は」「も」「いい」などの1〜2文字単独行を自動で前行末にくっつける
- 詳細は `willc_pptx.py` の内部実装参照

## ガイドライン

- **1ブレットは1メッセージで簡潔に**。長い説明は2行折返しで読みづらくなるので、内容を分けるか言い換える
- **TwoCol** は対比やbefore/afterに使う。同じ粒度の項目を左右で揃えること
- **Section** は流れの転換点だけに使う。多用しない
- **画像や図** を入れたい場合は `python-pptx` の `slide.shapes.add_picture()` を直接呼ぶ:
  ```python
  s = d.bullets("画像入りスライド", ["説明1", "説明2"])
  from pptx.util import Inches
  s.shapes.add_picture("path/to/img.png", Inches(7.5), Inches(2.5), height=Inches(3.5))
  ```
- 出力先は `~/dev-projects/<プロジェクト名>/<deck>.pptx` を推奨

## 注意事項

- ロゴはマスター（シンボル）と Cover スライド（フルロゴ）に埋め込まれているので **スライド側に重複追加しない**
- 不要なレイアウト（Title Slide, Two Content など）は既に削除済み。再追加するとPowerPointの「新しいスライド」メニューが汚れる
- 完了したら全ファイルのフルパスをユーザーに報告すること

| `include_intro` 引数 | あり | **なし**（不要） |
