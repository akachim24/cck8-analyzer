# CCK-8 解析ツール

Fer-1救済実験など、CCK-8アッセイのデータを自動解析するStreamlitアプリ。

## 機能

- 96-well plateのCCK-8 Excel生データを読み込み
- プレート配置をGUIで定義(複数細胞株対応、テンプレート保存可)
- 外れ値除去 (Grubbs検定 メイン / IQR法 補足)
- 多群比較統計検定:
  - Welch t検定 (仮説①: LSR寄与)
  - Dunnett検定 + Welch t (Bonferroni補正補足) (仮説②: Fer-1救済 / 仮説③: Fer-1単独効果)
  - Two-way ANOVA交互作用 (siRNA × Fer-1濃度)
- Fold change計算 (Primary参照群基準 / Secondary参照群基準 両方)
- 出力:
  - 集計Excel (全数値+統計結果)
  - 棒グラフPNG (吸光度・fold change、有意差ブラケット付き)
  - PowerPointスライド (実験報告書テンプレ準拠 navy/blue palette)
  - 解析レポートPDF

## ローカル実行

```bash
# 1. リポジトリをクローン
git clone <repo-url>
cd cck8_analyzer

# 2. 仮想環境を作る (推奨)
python3 -m venv .venv
source .venv/bin/activate  # Mac/Linux
# .venv\Scripts\activate  # Windows

# 3. 依存パッケージをインストール
pip install -r requirements.txt

# 4. アプリ起動
streamlit run app.py
```

ブラウザで http://localhost:8501 が開きます。

## Streamlit Cloud デプロイ

1. このリポジトリをGitHubにpush
2. https://streamlit.io/cloud にログイン (GitHubアカウント)
3. "New app" → リポジトリとブランチを選択 → `app.py` を指定
4. Deploy
5. URL (例: `https://xxx.streamlit.app`) でアクセス可能に

## 使い方

### Step 1: 実験設定
- 実験名、細胞株、タイムポイント、CCK-8読取時刻を入力
- 実験群を表で編集 (群名、siRNA、Fer-1濃度、Primary/Secondary参照群フラグ)
- Primary参照群 = Ctrl=1基準のfold change用
- Secondary参照群 = LSR KD=1基準のfold change用

### Step 2: プレート配置
- 各細胞株について、wellと群の対応を確認
- 「クイック操作」で列・行をまとめて割り当て
- デフォルトでFer-1救済実験のレイアウト(列2-9に8群、列10にBlank)が適用される

### Step 3: アップロード&解析
- CCK-8 Excelファイルを複数アップロード
- 各ファイルに細胞株/タイムポイント/CCK-8読取時刻を割り当て(ファイル名から自動推定)
- 「解析を実行」 → 4種類のファイルがダウンロード可能

## ファイル構成

```
cck8_analyzer/
├─ app.py                    # Streamlit メインアプリ (UI 3画面)
├─ core/
│  ├─ parser.py              # CCK-8 Excelパーサー
│  ├─ stats.py               # 統計検定
│  └─ outputs.py             # Excel/PNG/PPTX/PDF生成
├─ requirements.txt
└─ README.md
```

## 仮想環境ノート (Mac)

```bash
# Python 3.10以上推奨
python3 --version

# venv作成
python3 -m venv .venv
source .venv/bin/activate

pip install --upgrade pip
pip install -r requirements.txt

streamlit run app.py
```

## トラブルシューティング

### 日本語フォント警告
matplotlib側で日本語フォント警告が出ることがありますが、PNG生成自体は動作します。
完全に消すには、システムに `Yu Gothic` (Mac) や `Meiryo` (Windows) フォントを入れてください。

### Excelパース失敗
CCK-8出力Excelの形式が大きく異なる場合、`core/parser.py` の `_extract_from_grid` 関数を調整してください。
キーワード「吸光度」を含むヘッダー行を探す設計のため、別フォーマットでも比較的柔軟に対応可能。
