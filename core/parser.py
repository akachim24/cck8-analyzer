"""
CCK-8 Excelファイルのパーサー

過去データのフォーマット:
- A2: 測定種別 (例: WST-8 assay)
- A3: 測定日時
- A6: 波長 (例: 波長: 492 nm)
- A8: プレート名
- 行10: 吸光度ヘッダー (B-M列に1-12)
- 行11-18: A-H行のデータ (B-M列に値)

行番号がずれる可能性に備え、「吸光度」キーワードでヘッダー行を検出する設計。
"""

import xlrd
import openpyxl
import pandas as pd
import numpy as np
from pathlib import Path


def parse_cck8_excel(file_path_or_bytes, file_name=""):
    """
    CCK-8 Excelファイルを読み込み、96-well の吸光度データをDataFrameで返す。
    
    Returns:
        dict: {
            'metadata': {'title': str, 'date': str, 'wavelength': str, 'plate_name': str},
            'absorbance': pd.DataFrame (8x12, index=A-H, columns=1-12),
            'sample_names': pd.DataFrame or None (8x12, あれば),
        }
    """
    # ファイル拡張子で読み込み方法を切り替え
    is_xls = False
    if isinstance(file_path_or_bytes, (str, Path)):
        path = str(file_path_or_bytes)
        if path.endswith('.xls'):
            is_xls = True
    else:
        # バイトデータの場合、ファイル名で判定
        if file_name.endswith('.xls'):
            is_xls = True
    
    if is_xls:
        return _parse_xls(file_path_or_bytes)
    else:
        return _parse_xlsx(file_path_or_bytes)


def _parse_xls(file_path_or_bytes):
    """xlrdで.xlsを読む"""
    if isinstance(file_path_or_bytes, (str, Path)):
        wb = xlrd.open_workbook(str(file_path_or_bytes))
    else:
        wb = xlrd.open_workbook(file_contents=file_path_or_bytes)
    
    sheet = wb.sheet_by_index(0)
    
    # 全セルを2次元配列に
    grid = []
    for row_idx in range(sheet.nrows):
        row = []
        for col_idx in range(sheet.ncols):
            v = sheet.cell_value(row_idx, col_idx)
            row.append(v)
        grid.append(row)
    
    return _extract_from_grid(grid)


def _parse_xlsx(file_path_or_bytes):
    """openpyxlで.xlsxを読む"""
    if isinstance(file_path_or_bytes, (str, Path)):
        wb = openpyxl.load_workbook(str(file_path_or_bytes), data_only=True)
    else:
        from io import BytesIO
        wb = openpyxl.load_workbook(BytesIO(file_path_or_bytes), data_only=True)
    
    sheet = wb.active
    
    grid = []
    for row in sheet.iter_rows(values_only=True):
        grid.append([v if v is not None else '' for v in row])
    
    return _extract_from_grid(grid)


def _extract_from_grid(grid):
    """2次元配列から情報を抽出"""
    metadata = {
        'title': '',
        'date': '',
        'wavelength': '',
        'plate_name': '',
    }
    
    abs_header_row = None
    sample_header_row = None
    
    for i, row in enumerate(grid):
        if not row:
            continue
        first_cell = str(row[0]) if row[0] else ''
        
        # メタデータ抽出
        if 'WST' in first_cell or 'CCK' in first_cell or 'assay' in first_cell.lower():
            metadata['title'] = first_cell
        elif '/' in first_cell and (':' in first_cell or '20' in first_cell):
            metadata['date'] = first_cell
        elif '波長' in first_cell or 'nm' in first_cell.lower():
            metadata['wavelength'] = first_cell
        elif 'プレート' in first_cell or 'plate' in first_cell.lower():
            metadata['plate_name'] = first_cell
        
        # 吸光度ヘッダー行検出: 「吸光度」を含み、続く列に1,2,3...が並ぶ
        if '吸光度' in first_cell and abs_header_row is None:
            # 次の列以降に 1, 2, 3,... が並ぶか確認
            try:
                col_values = [int(float(row[j])) for j in range(1, min(13, len(row))) if row[j] != '']
                if len(col_values) >= 6 and col_values[0] == 1:
                    abs_header_row = i
            except (ValueError, TypeError):
                pass
        
        # サンプル名ヘッダー検出
        if ('サンプル' in first_cell or 'sample' in first_cell.lower()) and sample_header_row is None and abs_header_row is not None and i > abs_header_row:
            try:
                col_values = [int(float(row[j])) for j in range(1, min(13, len(row))) if row[j] != '']
                if len(col_values) >= 6 and col_values[0] == 1:
                    sample_header_row = i
            except (ValueError, TypeError):
                pass
    
    if abs_header_row is None:
        raise ValueError("吸光度データが見つかりません。Excelの形式を確認してください。")
    
    # 吸光度データ抽出 (ヘッダーの次行から8行: A-H)
    abs_data = np.full((8, 12), np.nan)
    rows_letters = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']
    
    for r_idx in range(8):
        data_row_idx = abs_header_row + 1 + r_idx
        if data_row_idx >= len(grid):
            break
        row = grid[data_row_idx]
        if not row:
            continue
        
        # 行ラベル確認
        first_cell = str(row[0]) if len(row) > 0 and row[0] else ''
        # A-H のいずれかでなければスキップ (ただしマップとして埋める)
        
        for c_idx in range(12):
            cell_idx = c_idx + 1  # B列(index=1)から
            if cell_idx >= len(row):
                break
            v = row[cell_idx]
            if v == '' or v is None:
                continue
            try:
                abs_data[r_idx, c_idx] = float(v)
            except (ValueError, TypeError):
                pass
    
    abs_df = pd.DataFrame(abs_data, index=rows_letters, columns=list(range(1, 13)))
    
    # サンプル名抽出 (任意)
    sample_df = None
    if sample_header_row is not None:
        sample_arr = [['' for _ in range(12)] for _ in range(8)]
        for r_idx in range(8):
            data_row_idx = sample_header_row + 1 + r_idx
            if data_row_idx >= len(grid):
                break
            row = grid[data_row_idx]
            for c_idx in range(12):
                cell_idx = c_idx + 1
                if cell_idx >= len(row):
                    break
                v = row[cell_idx]
                if v != '' and v is not None:
                    sample_arr[r_idx][c_idx] = str(v)
        sample_df = pd.DataFrame(sample_arr, index=rows_letters, columns=list(range(1, 13)))
    
    return {
        'metadata': metadata,
        'absorbance': abs_df,
        'sample_names': sample_df,
    }


if __name__ == '__main__':
    # テスト実行
    result = parse_cck8_excel('/mnt/user-data/uploads/Kuramochi_HEC1_CCK8_72h_1h.xls')
    print("=== Metadata ===")
    for k, v in result['metadata'].items():
        print(f"  {k}: {v}")
    print("\n=== Absorbance ===")
    print(result['absorbance'].round(4))
    print("\n=== Sample names (first 4 rows) ===")
    if result['sample_names'] is not None:
        print(result['sample_names'].head(4))
