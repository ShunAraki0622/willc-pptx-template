# WILLC PPTX Template

<p align="center">
  <img src="assets/logo/04_Logo_Basic02.png" alt="WILLC" width="320">
</p>

<p align="center">
  <strong>ウィルク株式会社 公式プレゼンテンプレート</strong><br>
  PowerPoint / Claude Code / Python から使える、ブランド統一 PPTX テンプレート集
</p>

<p align="center">
  <img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="License">
  <img src="https://img.shields.io/badge/PowerPoint-16:9-orange" alt="PowerPoint">
  <img src="https://img.shields.io/badge/Claude%20Code-Skill-purple" alt="Claude Skill">
</p>

---

## 📖 概要

ウィルク株式会社の提案書・営業資料・研修資料のデザインを **どのツールでも同じ見た目で再現できる** ように整備したテンプレートパッケージです。

- ✅ **PowerPoint テンプレ**（マスター＋4レイアウト組み込み済）
- ✅ **Claude Code スキル**（対話でスライド自動生成）
- ✅ **デザインガイドライン**（他ツール手動再現用の完全仕様書）
- ✅ **ブランドロゴ4種**（用途別使い分け）

## 🎨 デザインコンセプト

**「黒×黄のシンプル＆クリーン」**

| 用途 | カラー |
|---|---|
| 背景 | `#FFFFFF` |
| メインテキスト | `#000000` |
| アクセント | `#FFE100` |
| サブテキスト | `#666666` |

フォント：**Noto Sans JP**

## 📁 リポジトリ構成

```
willc-pptx-template/
├── README.md                    ← このファイル
├── DESIGN_GUIDELINE.md          ← デザイン仕様書（詳細版）
├── LICENSE                       ← MIT ライセンス
│
├── assets/logo/                  ← ブランドロゴ（4種類）
│   ├── 03_Logo_Basic01.png      ← シンボル単体（黒地・本文右上用）
│   ├── 04_Logo_Basic02.png      ← フルロゴ（W+WILLC・表紙用）
│   ├── 06_Logo_White01.png      ← 白バージョン1
│   └── 07_Logo_White02.png      ← 白バージョン2
│
├── templates/
│   └── willc.pptx               ← PowerPoint テンプレート本体
│
├── claude-skill/                 ← Claude Code スキル一式
│   ├── SKILL.md
│   ├── willc_pptx.py
│   ├── willc_logo_full.png
│   └── willc_logo_symbol.png
│
└── samples/
    └── willc_sample.pptx        ← サンプル出力（5スライド）
```

## 🚀 使い方（3パターン）

### 🅰️ PowerPoint で使う（一番簡単・推奨）

1. `templates/willc.pptx` をダウンロード
2. PowerPoint で開いて「名前を付けて保存」で複製
3. 「ホーム」→「新しいスライド」▼ から **Cover / Section / Bullets / TwoCol** の4レイアウトが選択可能
4. テキスト入力・画像挿入で完成

→ **Python 不要・コード不要**。PowerPoint だけで完結！

### 🅱️ Claude Code スキルとして使う（自動生成）

`claude-skill/` フォルダを `~/.claude/skills/pptx_willcstyle/` に配置：

```bash
# リポジトリを clone
git clone https://github.com/ShunAraki0622/willc-pptx-template.git

# スキルを Claude Code に登録
cp -r willc-pptx-template/claude-skill ~/.claude/skills/pptx_willcstyle

# 依存パッケージ
pip install python-pptx budoux Pillow
```

Claude Code で以下のように話しかけると自動発動：
- 「ウィルク資料作って」
- 「WILLC PPTX」
- 「提案書作って（ウィルク用）」

### 🅲 Python スクリプトから直接叩く

```python
from willc_pptx import Deck

d = Deck()
d.cover("外国人人材紹介サービスのご提案", "ウィルク株式会社")
d.section("01. サービス概要")
d.bullets("ご提供するサービス",
    ["特定技能ビザ取得サポート",
     "登録支援機関業務（10項目）",
     "受入企業向け制度説明会"])
d.twocol("導入前後の変化",
    ["人材確保が不安定", "言語サポート不足", "ビザ手続きが煩雑"],
    ["継続的な人材供給", "多言語サポート完備", "ワンストップで対応"],
    left_head="Before", right_head="After")
d.cover("お問い合わせ", "s-araki@willc.co.jp")
d.save("output.pptx")
```

詳細は `claude-skill/SKILL.md` を参照。

## 📐 4つのスライドレイアウト

| レイアウト | 用途 | プレビュー例 |
|---|---|---|
| **Cover** | 表紙・締めスライド | 中央タイトル＋サブタイトル＋下部中央フルロゴ |
| **Section** | 章の区切り | 中央に1行タイトル |
| **Bullets** | 箇条書き本文 | タイトル＋黄色下線＋箇条書き |
| **TwoCol** | 2列対比 | タイトル＋黄色下線＋左右サブタイトル＋左右本文 |

## 📖 詳細仕様

デザイン仕様の全詳細は [DESIGN_GUIDELINE.md](./DESIGN_GUIDELINE.md) を参照。

- ロゴ配置ルール（サイズ・位置）
- カラーパレット（HEX / RGB / CMYK）
- フォントサイズ表
- 日本語改行ルール
- NG事項一覧
- Canva / Figma / Google Slides での再現方法

## 🛠️ 依存ライブラリ（Python 使用時のみ）

```bash
pip install python-pptx budoux Pillow
```

## 🏢 ブランドについて

**ウィルク株式会社**（[willc.co.jp](https://willc.co.jp)）
- 所在：日本
- 事業：人材事業・SNS運用代行・DX研修 ほか

## 📜 ライセンス

- **コード（`willc_pptx.py` 等）**：[MIT License](./LICENSE)
- **ロゴ画像（`assets/logo/*.png`）**：**ウィルク株式会社の商標**。改変・営利目的の再配布・第三者ブランドへの流用は禁止。ウィルクとの取引・パートナー関係における利用は可。

## 🤝 コントリビュート

改善提案・バグ報告は Issues / Pull Request でお願いします。

## 📮 お問い合わせ

新木 駿（`s-araki@willc.co.jp`）
