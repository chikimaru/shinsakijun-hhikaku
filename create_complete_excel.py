import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

# CSVファイルを読み込む（改善版を使用）
csv_file = r'C:\Users\PC_User\claude\審査基準\extracted_questions_improved.csv'
df = pd.read_csv(csv_file, encoding='utf-8-sig')

# 整数型に変換
df['高松_count'] = df['高松_count'].astype(int)
df['四日市_count'] = df['四日市_count'].astype(int)

# 出力ファイル（改善版）
output_file = r'C:\Users\PC_User\Desktop\審査基準-20251102T060813Z-1-001\審査基準\審査基準共通質疑\質疑比較表_完全版_改善版.xlsx'

# Excelライターを作成
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    # 1. 使い方シート
    usage_data = {
        '項目': ['目的', '', 'シート構成', '', '', 'ミニシート', '', 'データの見方', '', '', '', '', '', '備考'],
        '説明': [
            'このファイルは、高松市および四日市市の『危険物規制審査基準』に記載されている質疑を自動抽出し、施設区分ごとに比較・分析したものです。',
            '',
            '【主要シート】\n・共通のみ：両市に共通して存在する質疑\n・全質疑：全ての質疑（施設区分別に色分け）',
            '',
            '【施設区分別シート】\n各危険物施設ごとに質疑をまとめています：\n・製造所\n・屋内貯蔵所\n・屋外タンク貯蔵所\n・屋内タンク貯蔵所\n・地下タンク貯蔵所\n・簡易タンク貯蔵所\n・移動タンク貯蔵所\n・屋外貯蔵所',
            '',
            '',
            '区分：施設区分（複数の施設にまたがる場合は「施設A／施設B」と表示）\nnormalized_key：質疑の識別キー（正規化済み）\n高松_count：高松市での出現回数\n高松_pages：高松市での出現ページ番号\n高松_texts：高松市での実際のテキスト\n四日市_count：四日市市での出現回数\n四日市_pages：四日市市での出現ページ番号\n四日市_texts：四日市市での実際のテキスト',
            '',
            '',
            '',
            '',
            '',
            'この資料は比較・審査基準の作成補助を目的としています。正式な審査判断には各消防本部の最新資料を必ず参照してください。'
        ]
    }
    usage_df = pd.DataFrame(usage_data)
    usage_df.to_excel(writer, sheet_name='使い方（説明書）', index=False)

    # 2. 共通のみシート
    common_df = df[(df['高松_count'] > 0) & (df['四日市_count'] > 0)].copy()
    common_df = common_df.sort_values('区分')
    common_df.to_excel(writer, sheet_name='共通のみ', index=False)

    # 3. 全質疑シート
    all_df = df.copy().sort_values('区分')
    all_df.to_excel(writer, sheet_name='全質疑', index=False)

    # 4-11. 施設区分別シート
    facilities = [
        '製造所',
        '屋内貯蔵所',
        '屋外タンク貯蔵所',
        '屋内タンク貯蔵所',
        '地下タンク貯蔵所',
        '簡易タンク貯蔵所',
        '移動タンク貯蔵所',
        '屋外貯蔵所'
    ]

    for facility in facilities:
        # 該当施設区分を含む行を抽出（「施設A／施設B」のようなケースも含む）
        facility_df = df[df['区分'].str.contains(facility, na=False)].copy()
        facility_df = facility_df.sort_values('normalized_key')

        if len(facility_df) > 0:
            facility_df.to_excel(writer, sheet_name=facility, index=False)

# Excelファイルを再度開いて書式設定
wb = openpyxl.load_workbook(output_file)

# 色定義
GREEN_FILL = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')  # 緑
BLUE_FILL = PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid')   # 青
RED_FILL = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')    # 赤

# 共通のみシートに緑色を適用
if '共通のみ' in wb.sheetnames:
    ws = wb['共通のみ']
    for row in range(2, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            ws.cell(row=row, column=col).fill = GREEN_FILL
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    for col in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = 20

# 全質疑シートに条件付き色分け
if '全質疑' in wb.sheetnames:
    ws_all = wb['全質疑']
    for row in range(2, ws_all.max_row + 1):
        takamatsu_count = ws_all.cell(row=row, column=3).value  # 高松_count
        yokkaichi_count = ws_all.cell(row=row, column=5).value  # 四日市_count

        if takamatsu_count > 0 and yokkaichi_count > 0:
            fill = GREEN_FILL
        elif takamatsu_count > 0:
            fill = BLUE_FILL
        else:
            fill = RED_FILL

        for col in range(1, ws_all.max_column + 1):
            ws_all.cell(row=row, column=col).fill = fill

    ws_all.auto_filter.ref = f"A1:{get_column_letter(ws_all.max_column)}{ws_all.max_row}"
    for col in range(1, ws_all.max_column + 1):
        ws_all.column_dimensions[get_column_letter(col)].width = 20

# 施設区分別シートにも色分け
for facility in facilities:
    if facility in wb.sheetnames:
        ws = wb[facility]
        for row in range(2, ws.max_row + 1):
            takamatsu_count = ws.cell(row=row, column=3).value
            yokkaichi_count = ws.cell(row=row, column=5).value

            if takamatsu_count > 0 and yokkaichi_count > 0:
                fill = GREEN_FILL
            elif takamatsu_count > 0:
                fill = BLUE_FILL
            else:
                fill = RED_FILL

            for col in range(1, ws.max_column + 1):
                ws.cell(row=row, column=col).fill = fill

        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 20

# 使い方シートの列幅調整
if '使い方（説明書）' in wb.sheetnames:
    ws_usage = wb['使い方（説明書）']
    ws_usage.column_dimensions['A'].width = 15
    ws_usage.column_dimensions['B'].width = 100

# 保存
wb.save(output_file)

print("=" * 80)
print("完全版Excelファイル作成完了")
print("=" * 80)
print(f"ファイル: {output_file}")
print(f"\nシート構成:")
print(f"  1. 使い方（説明書）")
print(f"  2. 共通のみ - {len(common_df)}件 (緑色)")
print(f"  3. 全質疑 - {len(all_df)}件 (条件付き色分け)")

sheet_num = 4
for facility in facilities:
    if facility in wb.sheetnames:
        count = len(df[df['区分'].str.contains(facility, na=False)])
        print(f"  {sheet_num}. {facility} - {count}件 (条件付き色分け)")
        sheet_num += 1

print("\n✅ 全てのデータシートにオートフィルタが設定されています")
print("✅ 色分けが完了しています（緑=共通、青=高松のみ、赤=四日市のみ）")
print("✅ 施設区分ごとにシートが作成されています")
