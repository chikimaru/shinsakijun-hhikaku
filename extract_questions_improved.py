import pdfplumber
import re
import pandas as pd
import json
from collections import defaultdict
import unicodedata

def comprehensive_normalization(text):
    """包括的な正規化：全角→半角、カンマ統一、スペース削除"""
    if not text:
        return ""

    # 1. NFKCで統一（全角英数字を半角に）
    text = unicodedata.normalize('NFKC', text)

    # 2. 全角数字を明示的に半角に変換（念のため）
    zen_digits = '０１２３４５６７８９'
    han_digits = '0123456789'
    trans_table = str.maketrans(zen_digits, han_digits)
    text = text.translate(trans_table)

    # 3. 全角カンマを半角に統一
    text = text.replace('、', ',').replace('，', ',')

    # 4. 全角括弧を半角に
    text = text.replace('（', '(').replace('）', ')')

    # 5. 全角ピリオドを半角に
    text = text.replace('．', '.')

    # 6. 改行・タブを削除
    text = text.replace('\n', '').replace('\r', '').replace('\t', '')

    # 7. すべてのスペース（全角・半角）を削除（最後に実行）
    text = text.replace(' ', '').replace('　', '')

    return text

def normalize_question(text):
    """質疑テキストを正規化してnormalized_keyを作成する"""
    if not text:
        return ""

    # まず包括的正規化を適用
    text = comprehensive_normalization(text)

    # 括弧内のテキストを抽出
    match = re.match(r'[（(](.+)[）)]', text)
    if not match:
        return text

    inner_text = match.group(1)

    # 年号変換（スペースなし前提で処理）
    # 重要: より具体的なパターン（年月日）を先に処理し、その後で単純なパターン（年のみ）を処理

    # 平成元年YY月ZZ日付け → H1.YY.ZZ （平成元年の日付パターンを最初に処理）
    inner_text = re.sub(r'平成元年(\d+)月(\d+)日付け', r'H1.\1.\2', inner_text)
    inner_text = re.sub(r'平成元年(\d+)月(\d+)日', r'H1.\1.\2', inner_text)

    # 平成XX年YY月ZZ日付け → HXX.YY.ZZ
    inner_text = re.sub(r'平成(\d+)年(\d+)月(\d+)日付け', r'H\1.\2.\3', inner_text)
    inner_text = re.sub(r'平成(\d+)年(\d+)月(\d+)日', r'H\1.\2.\3', inner_text)

    # 平成元年 → H1 （日付パターンの後で処理）
    inner_text = re.sub(r'平成元年', 'H1', inner_text)

    # 平成XX年 → HXX
    inner_text = re.sub(r'平成(\d+)年', r'H\1', inner_text)

    # 昭和XX年YY月ZZ日付け → SXX.YY.ZZ
    inner_text = re.sub(r'昭和(\d+)年(\d+)月(\d+)日付け', r'S\1.\2.\3', inner_text)
    inner_text = re.sub(r'昭和(\d+)年(\d+)月(\d+)日', r'S\1.\2.\3', inner_text)

    # 昭和XX年 → SXX
    inner_text = re.sub(r'昭和(\d+)年', r'S\1', inner_text)

    # 令和XX年YY月ZZ日付け → RXX.YY.ZZ
    inner_text = re.sub(r'令和(\d+)年(\d+)月(\d+)日付け', r'R\1.\2.\3', inner_text)
    inner_text = re.sub(r'令和(\d+)年(\d+)月(\d+)日', r'R\1.\2.\3', inner_text)

    # 令和XX年 → RXX
    inner_text = re.sub(r'令和(\d+)年', r'R\1', inner_text)

    # 「付け」「日付」を削除
    inner_text = inner_text.replace('付け', '').replace('日付', '')

    # 最終的にスペースを再度削除（念のため）
    inner_text = inner_text.replace(' ', '').replace('　', '')

    # 括弧で囲む（半角）
    return f'({inner_text})'

def get_facility_from_page(page_num, facility_sections):
    """ページ番号から施設区分を取得"""
    for section in facility_sections:
        if section['start_page'] <= page_num <= section['end_page']:
            return section['name']
    return None

def extract_questions_from_pdf_with_facility(pdf_path, pdf_name, city_name, facility_sections):
    """PDFから質疑を抽出（施設区分付き）"""
    print(f"\n{pdf_name}を処理中...")

    results = []

    # 質疑のパターン（全角・半角両方）
    pattern = r'[（(][^）)]*質疑[^）)]*[）)]'

    with pdfplumber.open(pdf_path) as pdf:
        total_pages = len(pdf.pages)
        print(f"  総ページ数: {total_pages}")

        for page_num in range(total_pages):
            if (page_num + 1) % 50 == 0:
                print(f"    処理中: {page_num + 1}/{total_pages}ページ")

            page = pdf.pages[page_num]
            text = page.extract_text()

            if not text:
                continue

            # 施設区分を判定
            facility = get_facility_from_page(page_num + 1, facility_sections)

            matches = re.findall(pattern, text)

            if matches:
                for match in matches:
                    # 元のテキストを保存（表示用）
                    original_text = match.replace('\n', '').replace('\r', '').replace('\t', '')

                    # 正規化
                    normalized = normalize_question(match)

                    results.append({
                        'page': page_num + 1,
                        'facility': facility,
                        'original_text': original_text,
                        'normalized_key': normalized,
                        'city': city_name
                    })

        print(f"  完了: 見つかった質疑 {len(results)}件")

    return results

# 施設区分マッピングを読み込む
mapping_file = r'C:\Users\PC_User\claude\審査基準\facility_sections_corrected.json'
with open(mapping_file, 'r', encoding='utf-8') as f:
    facility_mapping = json.load(f)

# PDF処理
pdf1_path = r'C:\Users\PC_User\Desktop\審査基準-20251102T060813Z-1-001\審査基準\審査基準共通質疑\高松市危険物規制審査基準.pdf'
pdf2_path = r'C:\Users\PC_User\Desktop\審査基準-20251102T060813Z-1-001\審査基準\審査基準共通質疑\honnpenn-ikkatu-2.pdf'

print("=" * 80)
print("質疑抽出プロセス開始（改善版 - 正規化強化）")
print("=" * 80)

# 抽出
questions1 = extract_questions_from_pdf_with_facility(
    pdf1_path, "高松市危険物規制審査基準.pdf", "高松", facility_mapping['高松市']
)

questions2 = extract_questions_from_pdf_with_facility(
    pdf2_path, "honnpenn-ikkatu-2.pdf (四日市市)", "四日市", facility_mapping['四日市市']
)

# 全質疑を結合
all_questions = questions1 + questions2

# normalized_keyごとにグループ化
grouped = defaultdict(lambda: {'高松': [], '四日市': []})

for q in all_questions:
    if q['facility']:  # 施設区分が判定できたもののみ
        grouped[q['normalized_key']][q['city']].append(q)

# 集計
results = []

for norm_key in sorted(grouped.keys()):
    data = grouped[norm_key]

    # 高松市の情報
    takamatsu_items = data['高松']
    takamatsu_count = len(takamatsu_items)
    takamatsu_pages = sorted(set([item['page'] for item in takamatsu_items]))
    takamatsu_facilities = sorted(set([item['facility'] for item in takamatsu_items if item['facility']]))
    takamatsu_texts = list(set([item['original_text'] for item in takamatsu_items]))[:5]

    # 四日市市の情報
    yokkaichi_items = data['四日市']
    yokkaichi_count = len(yokkaichi_items)
    yokkaichi_pages = sorted(set([item['page'] for item in yokkaichi_items]))
    yokkaichi_facilities = sorted(set([item['facility'] for item in yokkaichi_items if item['facility']]))
    yokkaichi_texts = list(set([item['original_text'] for item in yokkaichi_items]))[:5]

    # 施設区分の結合
    all_facilities = sorted(set(takamatsu_facilities + yokkaichi_facilities))
    facility_str = '／'.join(all_facilities) if all_facilities else ''

    results.append({
        '区分': facility_str,
        'normalized_key': norm_key,
        '高松_count': takamatsu_count,
        '高松_pages': ', '.join(map(str, takamatsu_pages)),
        '四日市_count': yokkaichi_count,
        '四日市_pages': ', '.join(map(str, yokkaichi_pages)),
        '高松_texts': '; '.join(takamatsu_texts),
        '四日市_texts': '; '.join(yokkaichi_texts)
    })

# DataFrameに変換
df = pd.DataFrame(results)

# 出力
output_file = r'C:\Users\PC_User\claude\審査基準\extracted_questions_improved.csv'
df.to_csv(output_file, index=False, encoding='utf-8-sig')

print("\n" + "=" * 80)
print("集計結果（改善版）")
print("=" * 80)
print(f"総質疑数（施設区分特定済み）: {len(df)}種類")

common = df[(df['高松_count'] > 0) & (df['四日市_count'] > 0)]
takamatsu_only = df[(df['高松_count'] > 0) & (df['四日市_count'] == 0)]
yokkaichi_only = df[(df['高松_count'] == 0) & (df['四日市_count'] > 0)]

print(f"  両方に存在: {len(common)}種類")
print(f"  高松のみ: {len(takamatsu_only)}種類")
print(f"  四日市のみ: {len(yokkaichi_only)}種類")

print(f"\n抽出結果を {output_file} に保存しました。")

# 施設区分ごとの統計
print("\n【施設区分ごとの質疑数】")
facility_stats = df['区分'].value_counts()
for facility, count in facility_stats.head(10).items():
    print(f"  {facility:30s}: {count:3d}件")

print(f"\n期待値: 共通質疑は約40件になるはずです")
