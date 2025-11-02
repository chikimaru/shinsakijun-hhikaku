# 危険物規制審査基準 質疑・通知比較ツール

## プロジェクト概要

高松市と四日市市の「危険物規制審査基準」PDFから質疑・通知を自動抽出し、両市で共通するもの、各市独自のものを比較分析するツール。

### 目的
- 2つの自治体の審査基準を効率的に比較
- 共通する質疑・通知を特定
- 施設区分別（製造所、屋内貯蔵所等）に分類
- Excelファイルで視覚的に比較可能

### 処理対象
- **高松市危険物規制審査基準.pdf** (428ページ)
- **honnpenn-ikkatu-2.pdf (四日市市)** (452ページ)

## 生成されるファイル

### 質疑版
- **CSV:** `extracted_questions_improved.csv`
- **Excel:** `質疑比較表_完全版_改善版.xlsx`
  - 共通質疑: **40件**
  - 高松のみ: 30件
  - 四日市のみ: 42件
  - 総質疑数: 112種類

### 通知版
- **CSV:** `extracted_notices_improved.csv`
- **Excel:** `通知比較表_完全版.xlsx`
  - 共通通知: **24件**
  - 高松のみ: 41件
  - 四日市のみ: 30件
  - 総通知数: 95種類

### Excelシート構成（両ファイル共通）
1. **使い方（説明書）**
2. **共通のみ** - 両市に存在（緑色）
3. **全質疑/全通知** - すべてのデータ（条件付き色分け）
4. **製造所** - 施設区分別
5. **屋内貯蔵所** - 施設区分別
6. **屋外タンク貯蔵所** - 施設区分別
7. **屋内タンク貯蔵所** - 施設区分別
8. **地下タンク貯蔵所** - 施設区分別
9. **簡易タンク貯蔵所** - 施設区分別
10. **移動タンク貯蔵所** - 施設区分別
11. **屋外貯蔵所** - 施設区分別

### 色分けルール
- 🟩 **緑色**: 両市共通
- 🟦 **青色**: 高松市のみ
- 🟥 **赤色**: 四日市市のみ

---

## 環境構築

### 必要なパッケージ
```bash
pip install pdfplumber pandas openpyxl
```

### requirements.txt
```
pdfplumber>=0.9.0
pandas>=2.0.0
openpyxl>=3.1.0
```

---

## 使い方

### 1. 施設区分設定ファイルの準備

`facility_sections_corrected.json` を作成：
```json
{
  "高松市": [
    {"name": "製造所", "start_page": 209, "end_page": 230},
    {"name": "屋内貯蔵所", "start_page": 231, "end_page": 240},
    ...
  ],
  "四日市市": [
    {"name": "製造所", "start_page": 126, "end_page": 136},
    ...
  ]
}
```

### 2. 質疑の抽出と比較

```bash
# 質疑を抽出
python extract_questions_improved.py

# Excelファイルを生成
python create_complete_excel.py
```

### 3. 通知の抽出と比較

```bash
# 通知を抽出
python extract_notices_improved.py

# Excelファイルを生成
python create_notices_excel.py
```

---

## 技術的な詳細

### 正規化ロジック

質疑・通知を比較する際、以下の正規化を適用：

#### 1. Unicode正規化 (NFKC)
```python
text = unicodedata.normalize('NFKC', text)
```

#### 2. 全角→半角変換
- 全角数字 → 半角数字: `０１２３` → `0123`
- 全角英字 → 半角英字: `ＡＢＣ` → `ABC`
- 全角記号 → 半角記号: `（）．` → `().`

#### 3. カンマの統一
- すべてのカンマを半角に統一: `、` `，` `，` → `,`

#### 4. スペース削除
- 全角・半角スペースをすべて削除

#### 5. 年号変換
重要な順序：**具体的なパターン（年月日）→ 単純なパターン（年のみ）**

```python
# 平成元年12月21日 → H1.12.21 (先に処理)
inner_text = re.sub(r'平成元年(\d+)月(\d+)日付け', r'H1.\1.\2', inner_text)

# 平成XX年YY月ZZ日 → HXX.YY.ZZ
inner_text = re.sub(r'平成(\d+)年(\d+)月(\d+)日付け', r'H\1.\2.\3', inner_text)

# 平成元年 → H1 (後で処理)
inner_text = re.sub(r'平成元年', 'H1', inner_text)

# 平成XX年 → HXX
inner_text = re.sub(r'平成(\d+)年', r'H\1', inner_text)

# 昭和・令和も同様
```

### 抽出パターン

#### 質疑
```python
pattern = r'[（(][^）)]*質疑[^）)]*[）)]'
```

#### 通知
```python
pattern = r'[（(][^）)]*通知[^）)]*[）)]'
```

### 施設区分の判定

ページ番号から施設区分を自動判定：

```python
def get_facility_from_page(page_num, facility_sections):
    for section in facility_sections:
        if section['start_page'] <= page_num <= section['end_page']:
            return section['name']
    return None
```

---

## 遭遇した問題と解決方法

### 問題1: カンマの違いで一致しない

**問題:**
- `(S44.1.6消防予第1号質疑,S61.11.20消防危第109号質疑)` (半角カンマ)
- `(S44.1.6消防予第1号質疑、S61.11.20消防危第109号質疑)` (全角カンマ)

これらが別の質疑として認識されていた（5件）

**解決:**
```python
text = text.replace('、', ',').replace('，', ',')
```

### 問題2: 全角数字が半角に変換されない

**問題:**
- `(平成元年１２月２１日付け消防危第１１４号質疑)` (全角数字)
- Unicode正規化だけでは変換されない

**解決:**
```python
# 明示的な変換テーブル
zen_digits = '０１２３４５６７８９'
han_digits = '0123456789'
trans_table = str.maketrans(zen_digits, han_digits)
text = text.translate(trans_table)
```

### 問題3: 年号変換の順序ミス

**問題:**
- `平成元年12月21日` → `H112月21日` (誤変換)
- 「平成元年 → H1」を先に適用してしまった

**解決:**
年月日パターンを先に処理：
```python
# ✅ 正しい順序
inner_text = re.sub(r'平成元年(\d+)月(\d+)日', r'H1.\1.\2', inner_text)  # 先
inner_text = re.sub(r'平成元年', 'H1', inner_text)                        # 後
```

### 最終結果

修正前：
- 共通質疑: 37件（不足）

修正後：
- 共通質疑: **40件**（期待値達成！）
- 既存ファイル（39件）より1件多い（新規発見質疑あり）

---

## ファイル構成

```
C:\Users\PC_User\claude\審査基準\
├── CLAUDE.md                               ← このファイル
├── facility_sections_corrected.json        ← 施設区分設定
│
├── extract_questions_improved.py           ← 質疑抽出スクリプト
├── extract_notices_improved.py             ← 通知抽出スクリプト
├── create_complete_excel.py                ← 質疑用Excel生成
├── create_notices_excel.py                 ← 通知用Excel生成
│
├── extracted_questions_improved.csv        ← 質疑抽出結果
├── extracted_notices_improved.csv          ← 通知抽出結果
│
└── (デスクトップに生成)
    ├── 質疑比較表_完全版_改善版.xlsx
    └── 通知比較表_完全版.xlsx
```

---

## 各スクリプトの詳細

### extract_questions_improved.py / extract_notices_improved.py

**機能:**
- PDFから質疑/通知を正規表現で抽出
- 包括的な正規化を適用
- 施設区分を自動判定
- 両市のデータをグループ化
- CSV出力

**主要関数:**
- `comprehensive_normalization(text)` - 全角→半角、カンマ統一、スペース削除
- `normalize_question(text)` / `normalize_notice(text)` - 年号変換含む完全正規化
- `get_facility_from_page(page_num, facility_sections)` - 施設区分判定
- `extract_questions_from_pdf_with_facility()` - PDF抽出メイン処理

### create_complete_excel.py / create_notices_excel.py

**機能:**
- CSVからExcelを生成
- 複数シート作成（使い方、共通のみ、全データ、施設区分別）
- 条件付き色分け（緑/青/赤）
- オートフィルタ設定
- 列幅の自動調整

**カラーコード:**
```python
GREEN_FILL = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')  # 共通
BLUE_FILL = PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid')   # 高松のみ
RED_FILL = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')    # 四日市のみ
```

---

## データ形式

### CSVカラム構成

| 列名 | 説明 |
|------|------|
| 区分 | 施設区分（複数の場合は「／」で連結） |
| normalized_key | 正規化後の識別キー |
| 高松_count | 高松市での出現回数 |
| 高松_pages | 高松市での出現ページ（カンマ区切り） |
| 四日市_count | 四日市市での出現回数 |
| 四日市_pages | 四日市市での出現ページ（カンマ区切り） |
| 高松_texts | 高松市での元テキスト（最大5件） |
| 四日市_texts | 四日市市での元テキスト（最大5件） |

### 正規化キーの例

**元テキスト:**
```
（平成元年１２月２１日付け消防危第１１４号質疑）
```

**正規化後:**
```
(H1.12.21消防危第114号質疑)
```

---

## カスタマイズ方法

### 別のPDFファイルを処理する場合

1. **PDFパスを変更**
```python
pdf1_path = r'C:\path\to\your\file1.pdf'
pdf2_path = r'C:\path\to\your\file2.pdf'
```

2. **施設区分マッピングを更新**
`facility_sections_corrected.json` を編集

3. **都市名を変更**
```python
questions1 = extract_questions_from_pdf_with_facility(
    pdf1_path, "file1.pdf", "都市A", facility_mapping['都市A']
)
```

### 別のパターンを抽出する場合

パターンを変更：
```python
# 例: 「回答」を抽出
pattern = r'[（(][^）)]*回答[^）)]*[）)]'
```

---

## トラブルシューティング

### Q: PDFから何も抽出されない

**A:** パターンを確認してください：
```python
# テスト用コード
import re
text = "あなたのPDFのサンプルテキスト"
pattern = r'[（(][^）)]*質疑[^）)]*[）)]'
matches = re.findall(pattern, text)
print(matches)
```

### Q: 施設区分が正しく判定されない

**A:** `facility_sections_corrected.json` のページ範囲を確認：
```python
# PDFのページを確認
with pdfplumber.open(pdf_path) as pdf:
    page = pdf.pages[209]  # 210ページ目（0-indexed）
    print(page.extract_text()[:500])
```

### Q: 共通質疑/通知が期待より少ない

**A:** 正規化が正しく動作しているか確認：
```python
from unicodedata import normalize
text1 = "（平成元年１２月２１日消防危第１１４号質疑）"
text2 = "（H1.12.21消防危第114号質疑）"
print(normalize_question(text1))
print(normalize_question(text2))
# 両方とも同じ出力になるはず
```

### Q: UnicodeEncodeError が発生

**A:** これは表示の問題です。ファイル生成には影響しません：
```
UnicodeEncodeError: 'cp932' codec can't encode character '\u2705'
```
生成されたExcelファイルは正常に使用できます。

---

## 今後の拡張案

### 1. Web UIの作成
- Streamlit / Flask でブラウザから実行可能に
- PDFアップロード機能
- リアルタイムプレビュー

### 2. 差分分析機能
- 既存ファイルとの比較
- 変更点のハイライト
- 変更履歴の記録

### 3. 複数自治体対応
- 3都市以上の比較
- ベン図での可視化
- 共通項目の集計

### 4. 自然言語処理の活用
- 質疑内容の自動分類
- 類似質疑の検出
- キーワード抽出

---

## 開発履歴

### 初期バージョン
- 基本的な抽出機能
- 簡易な正規化

### 改善版 (最終)
- 包括的正規化ロジック
- カンマ統一処理
- 全角数字完全対応
- 年号変換順序の修正
- **共通質疑: 37件 → 40件に改善**

---

## 参考情報

### 正規表現パターン

| パターン | 説明 |
|---------|------|
| `[（(]` | 全角または半角の開き括弧 |
| `[^）)]` | 全角または半角の閉じ括弧以外 |
| `*` | 0回以上の繰り返し |
| `質疑` | 「質疑」という文字列 |

### Unicodeデータベース正規化形式

- **NFKC**: 互換文字を標準形式に変換（全角→半角含む）
- 最も包括的な正規化形式

---

## ライセンス

このツールは教育・研究目的で作成されました。
審査基準の正式な判断には、必ず各消防本部の最新資料を参照してください。

---

## 作成日

2025年11月2日

## 最終更新

2025年11月2日

---

**開発者ノート:**
このプロジェクトでは、テキストの正規化が最も重要でした。特にカンマ、全角数字、年号変換の順序が一致率に大きく影響しました。将来的にこのツールを拡張する場合は、正規化ロジックを最優先で保持してください。
