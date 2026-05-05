"""
出力生成モジュール

- 棒グラフ PNG (吸光度版・fold change版)
- 集計 Excel
- PowerPoint スライド (実験報告書テンプレ準拠)
- 解析レポート PDF
"""

import io
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib
matplotlib.rcParams['font.family'] = ['DejaVu Sans', 'Hiragino Sans', 'Yu Gothic', 'Meiryo', 'sans-serif']
matplotlib.rcParams['axes.unicode_minus'] = False

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE


# ===========================
# カラーパレット (実験報告書テンプレ準拠 navy/blue)
# ===========================
PALETTE = {
    'navy': '#1B2A4A',
    'blue': '#3B82F6',
    'lightbg': '#F4F6FA',
    'ctrl': '#3B82F6',     # 青
    'kd': '#E24B4A',        # 赤
    'gray': '#888780',
    'gridline': '#E5E7EB',
}


# ===========================
# 棒グラフ生成
# ===========================

def significance_marker(p):
    """p値から有意差マーカーを返す"""
    if np.isnan(p):
        return ''
    if p < 0.001:
        return '***'
    if p < 0.01:
        return '**'
    if p < 0.05:
        return '*'
    return 'n.s.'


def make_bar_chart(summary_df, title='', ylabel='Absorbance (450 nm)', 
                   value_col='mean', sem_col='sem',
                   group_order=None, color_map=None,
                   significance_brackets=None,
                   reference_line=None, ref_label=None,
                   figsize=(8, 5)):
    """
    棒グラフを生成。
    
    Args:
        summary_df: index=group_name, 列=mean, sem (or fold_change, fold_sem)
        significance_brackets: list of dict
            [{'from': 'siCtrl', 'to': 'siLSR', 'p_value': 0.001, 'label': 'p=0.001'}]
        reference_line: float (e.g., 1.0 for fold change)
    
    Returns:
        bytes: PNG画像
    """
    if group_order is None:
        group_order = list(summary_df.index)
    
    # フィルタ
    df = summary_df.loc[[g for g in group_order if g in summary_df.index]].copy()
    
    means = df[value_col].values
    sems = df[sem_col].values if sem_col in df.columns else np.zeros_like(means)
    
    # 色決定: groupに'siLSR'やKDを含むかで色分け
    if color_map is None:
        colors = []
        for g in df.index:
            if 'LSR' in g or 'KD' in g:
                colors.append(PALETTE['kd'])
            else:
                colors.append(PALETTE['ctrl'])
    else:
        colors = [color_map.get(g, PALETTE['gray']) for g in df.index]
    
    fig, ax = plt.subplots(figsize=figsize, dpi=120)
    
    x = np.arange(len(df))
    bars = ax.bar(x, means, yerr=sems, capsize=4,
                   color=colors, edgecolor='black', linewidth=0.6,
                   error_kw={'linewidth': 0.8, 'ecolor': '#333'})
    
    # 基準線
    if reference_line is not None:
        ax.axhline(reference_line, color=PALETTE['gray'], linestyle='--', linewidth=0.6, alpha=0.7)
        if ref_label:
            ax.text(len(df) - 0.5, reference_line, ref_label, fontsize=8, 
                    color=PALETTE['gray'], va='bottom', ha='right')
    
    # 軸ラベル
    ax.set_xticks(x)
    # ラベルが長い場合は改行
    labels = []
    for g in df.index:
        if len(g) > 12:
            # 「+」で改行
            if '+' in g:
                parts = g.split('+', 1)
                labels.append(parts[0].strip() + '\n+' + parts[1].strip())
            else:
                labels.append(g)
        else:
            labels.append(g)
    ax.set_xticklabels(labels, rotation=30, ha='right', fontsize=9)
    
    ax.set_ylabel(ylabel, fontsize=11)
    ax.set_title(title, fontsize=12, fontweight='bold', color=PALETTE['navy'])
    
    # スタイル
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#999')
    ax.spines['bottom'].set_color('#999')
    ax.tick_params(axis='both', colors='#555', labelsize=9)
    ax.yaxis.grid(True, linestyle='-', linewidth=0.3, color=PALETTE['gridline'], alpha=0.7)
    ax.set_axisbelow(True)
    
    # y軸の上限を有意差ブラケット用に確保
    ymax = np.nanmax(means + sems) if len(means) > 0 else 1
    bracket_space = 0.18 * ymax
    
    # 有意差ブラケット
    if significance_brackets:
        # 群名 -> x座標のマップ
        idx_map = {g: i for i, g in enumerate(df.index)}
        
        # ブラケットを上から積み重ねる
        bracket_y_start = ymax + bracket_space * 0.3
        bracket_height = bracket_space * 0.5
        
        for bi, br in enumerate(significance_brackets):
            from_g = br['from']
            to_g = br['to']
            if from_g not in idx_map or to_g not in idx_map:
                continue
            x1 = idx_map[from_g]
            x2 = idx_map[to_g]
            y = bracket_y_start + bi * bracket_height
            
            # ブラケット描画
            ax.plot([x1, x1, x2, x2], 
                    [y, y + bracket_height * 0.2, y + bracket_height * 0.2, y],
                    color='black', linewidth=0.8)
            
            # ラベル
            label = br.get('label') or significance_marker(br.get('p_value', np.nan))
            ax.text((x1 + x2) / 2, y + bracket_height * 0.2, label,
                    ha='center', va='bottom', fontsize=10, fontweight='bold')
        
        ax.set_ylim(top=bracket_y_start + len(significance_brackets) * bracket_height + bracket_space * 0.3)
    
    plt.tight_layout()
    
    # PNGバイトに保存
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=120, bbox_inches='tight', facecolor='white')
    plt.close(fig)
    buf.seek(0)
    return buf.read()


# ===========================
# Excel 集計ファイル
# ===========================

def make_summary_excel(analysis_results, group_data_raw, experiment_meta=None):
    """
    集計Excelを生成。
    
    Args:
        analysis_results: dict 構造
            {
                'cell_line': {
                    'timepoint_h': {
                        'group_data': dict,
                        'analysis': run_full_analysis の出力,
                        'fold_change_primary': DataFrame (Ctrl基準),
                        'fold_change_secondary': DataFrame (LSR基準),
                    }
                }
            }
        experiment_meta: {'experiment_name', 'cck8_readout', etc}
    
    Returns:
        bytes: xlsxファイル
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "概要"
    
    navy_fill = PatternFill(start_color="1B2A4A", end_color="1B2A4A", fill_type="solid")
    blue_fill = PatternFill(start_color="F4F6FA", end_color="F4F6FA", fill_type="solid")
    lightblue_fill = PatternFill(start_color="E6F1FB", end_color="E6F1FB", fill_type="solid")
    bold_white = Font(bold=True, color="FFFFFF", size=11)
    bold = Font(bold=True, size=11)
    thin_border = Border(
        left=Side(style='thin', color='B5D4F4'),
        right=Side(style='thin', color='B5D4F4'),
        top=Side(style='thin', color='B5D4F4'),
        bottom=Side(style='thin', color='B5D4F4'),
    )
    
    # 概要ページ
    ws['A1'] = experiment_meta.get('experiment_name', 'CCK-8解析結果') if experiment_meta else 'CCK-8解析結果'
    ws['A1'].font = Font(bold=True, size=16, color="1B2A4A")
    
    row = 3
    if experiment_meta:
        for k, v in experiment_meta.items():
            ws.cell(row=row, column=1, value=k).font = bold
            ws.cell(row=row, column=2, value=str(v))
            row += 1
    
    row += 2
    ws.cell(row=row, column=1, value="シート一覧:").font = bold
    row += 1
    
    sheet_index_start = row
    
    # 各細胞株 × タイムポイントごとにシート作成
    for cell_line, tp_dict in analysis_results.items():
        for tp, data in tp_dict.items():
            sheet_name = f"{cell_line}_{tp}h"[:31]  # Excelシート名は31文字まで
            
            ws_data = wb.create_sheet(sheet_name)
            _write_data_sheet(ws_data, cell_line, tp, data,
                              navy_fill, blue_fill, lightblue_fill, bold_white, bold, thin_border)
            
            ws.cell(row=row, column=1, value=f"  {sheet_name}: {cell_line} - Fer-1添加後{tp}h").font = Font(size=10)
            row += 1
    
    # raw データシート
    ws_raw = wb.create_sheet("Rawデータ")
    _write_raw_sheet(ws_raw, group_data_raw, navy_fill, bold_white, bold, thin_border)
    ws.cell(row=row, column=1, value="  Rawデータ: 全wellの吸光度データ").font = Font(size=10)
    
    # 列幅調整
    for col_letter in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']:
        ws.column_dimensions[col_letter].width = 22
    
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


def _write_data_sheet(ws, cell_line, tp, data, navy_fill, blue_fill, lightblue_fill, bold_white, bold, thin_border):
    """1シートに1細胞株×1タイムポイントの全結果を書き込む"""
    ws['A1'] = f"{cell_line} / Fer-1添加後 {tp}h"
    ws['A1'].font = Font(bold=True, size=14, color="1B2A4A")
    
    row = 3
    
    # === 集計表 (Grubbs) ===
    ws.cell(row=row, column=1, value="集計 (Grubbs外れ値除去)").font = bold
    row += 1
    
    summary = data['analysis']['summary_grubbs']
    headers = ['群', 'n_元', 'n_除去後', 'Mean', 'SD', 'SEM', '除去された値']
    for ci, h in enumerate(headers):
        c = ws.cell(row=row, column=ci+1, value=h)
        c.fill = navy_fill
        c.font = bold_white
        c.border = thin_border
        c.alignment = Alignment(horizontal='center')
    row += 1
    
    for grp in summary.index:
        s = summary.loc[grp]
        ws.cell(row=row, column=1, value=grp).font = bold
        ws.cell(row=row, column=2, value=int(s['n_original']))
        ws.cell(row=row, column=3, value=int(s['n_after']))
        ws.cell(row=row, column=4, value=round(s['mean'], 5) if not pd.isna(s['mean']) else '')
        ws.cell(row=row, column=5, value=round(s['sd'], 5) if not pd.isna(s['sd']) else '')
        ws.cell(row=row, column=6, value=round(s['sem'], 5) if not pd.isna(s['sem']) else '')
        removed_str = ', '.join([f'{v:.4f}' for v in s['removed_values']]) if s['removed_values'] else '—'
        ws.cell(row=row, column=7, value=removed_str)
        for ci in range(7):
            ws.cell(row=row, column=ci+1).border = thin_border
        row += 1
    
    row += 2
    
    # === IQR比較 ===
    ws.cell(row=row, column=1, value="集計 (IQR外れ値除去 - 補足)").font = bold
    row += 1
    summary_iqr = data['analysis']['summary_iqr']
    headers = ['群', 'n_元', 'n_除去後', 'Mean', 'SD', 'SEM', '除去された値']
    for ci, h in enumerate(headers):
        c = ws.cell(row=row, column=ci+1, value=h)
        c.fill = navy_fill
        c.font = bold_white
        c.border = thin_border
        c.alignment = Alignment(horizontal='center')
    row += 1
    for grp in summary_iqr.index:
        s = summary_iqr.loc[grp]
        ws.cell(row=row, column=1, value=grp).font = bold
        ws.cell(row=row, column=2, value=int(s['n_original']))
        ws.cell(row=row, column=3, value=int(s['n_after']))
        ws.cell(row=row, column=4, value=round(s['mean'], 5) if not pd.isna(s['mean']) else '')
        ws.cell(row=row, column=5, value=round(s['sd'], 5) if not pd.isna(s['sd']) else '')
        ws.cell(row=row, column=6, value=round(s['sem'], 5) if not pd.isna(s['sem']) else '')
        removed_str = ', '.join([f'{v:.4f}' for v in s['removed_values']]) if s['removed_values'] else '—'
        ws.cell(row=row, column=7, value=removed_str)
        for ci in range(7):
            ws.cell(row=row, column=ci+1).border = thin_border
        row += 1
    
    row += 2
    
    # === Fold change 表 (Primary基準) ===
    if 'fold_change_primary' in data:
        ws.cell(row=row, column=1, value=f"Fold change ({data.get('primary_ref', 'Primary')}=1基準)").font = bold
        row += 1
        fc = data['fold_change_primary']
        headers = ['群', 'Mean', 'SEM', 'Fold change', 'Fold SEM']
        for ci, h in enumerate(headers):
            c = ws.cell(row=row, column=ci+1, value=h)
            c.fill = navy_fill
            c.font = bold_white
            c.border = thin_border
        row += 1
        for grp in fc.index:
            s = fc.loc[grp]
            ws.cell(row=row, column=1, value=grp).font = bold
            ws.cell(row=row, column=2, value=round(s['mean'], 5) if not pd.isna(s['mean']) else '')
            ws.cell(row=row, column=3, value=round(s['sem'], 5) if not pd.isna(s['sem']) else '')
            ws.cell(row=row, column=4, value=round(s['fold_change'], 4) if not pd.isna(s['fold_change']) else '')
            ws.cell(row=row, column=5, value=round(s['fold_sem'], 4) if not pd.isna(s['fold_sem']) else '')
            for ci in range(5):
                ws.cell(row=row, column=ci+1).border = thin_border
            row += 1
        row += 2
    
    # === Fold change 表 (Secondary基準) ===
    if 'fold_change_secondary' in data:
        ws.cell(row=row, column=1, value=f"Fold change ({data.get('secondary_ref', 'Secondary')}=1基準)").font = bold
        row += 1
        fc = data['fold_change_secondary']
        headers = ['群', 'Mean', 'SEM', 'Fold change', 'Fold SEM']
        for ci, h in enumerate(headers):
            c = ws.cell(row=row, column=ci+1, value=h)
            c.fill = navy_fill
            c.font = bold_white
            c.border = thin_border
        row += 1
        for grp in fc.index:
            s = fc.loc[grp]
            ws.cell(row=row, column=1, value=grp).font = bold
            ws.cell(row=row, column=2, value=round(s['mean'], 5) if not pd.isna(s['mean']) else '')
            ws.cell(row=row, column=3, value=round(s['sem'], 5) if not pd.isna(s['sem']) else '')
            ws.cell(row=row, column=4, value=round(s['fold_change'], 4) if not pd.isna(s['fold_change']) else '')
            ws.cell(row=row, column=5, value=round(s['fold_sem'], 4) if not pd.isna(s['fold_sem']) else '')
            for ci in range(5):
                ws.cell(row=row, column=ci+1).border = thin_border
            row += 1
        row += 2
    
    # === 検定結果 ===
    ws.cell(row=row, column=1, value="統計検定結果").font = bold
    row += 1
    
    for comp in data['analysis']['comparisons']:
        ws.cell(row=row, column=1, value=comp['name']).font = bold
        ws.cell(row=row, column=1).fill = lightblue_fill
        ws.cell(row=row, column=2, value=f"({comp['type']})")
        row += 1
        
        if comp['type'] == 'welch_t':
            ws.cell(row=row, column=2, value=f"比較: {comp['comparison']}")
            row += 1
            ws.cell(row=row, column=2, value=f"t = {comp['t_stat']:.4f}, p = {comp['p_value']:.4f} {significance_marker(comp['p_value'])}")
            row += 1
        
        elif comp['type'] == 'dunnett':
            ws.cell(row=row, column=2, value=f"比較: {comp['comparison']}")
            row += 1
            ws.cell(row=row, column=2, value="Dunnett (メイン):").font = bold
            row += 1
            for d in comp['dunnett_main']:
                ws.cell(row=row, column=3, value=f"{d['name']}: t={d['t_stat']:.3f}, p={d['p_value']:.4f} {significance_marker(d['p_value'])}")
                row += 1
            ws.cell(row=row, column=2, value="Welch t (補足、Bonferroni補正):").font = bold
            row += 1
            for w in comp['welch_supplementary']:
                ws.cell(row=row, column=3, value=f"{w['name']}: p_raw={w['p_raw']:.4f}, p_bonf={w['p_bonferroni']:.4f} {significance_marker(w['p_bonferroni'])}")
                row += 1
        
        elif comp['type'] == 'two_way_anova':
            if 'error' in comp and comp.get('error'):
                ws.cell(row=row, column=2, value=f"エラー: {comp['error']}")
                row += 1
            else:
                ws.cell(row=row, column=2, value=f"Factor A (siRNA) p = {comp['factor_a_p']:.4f} {significance_marker(comp['factor_a_p'])}")
                row += 1
                ws.cell(row=row, column=2, value=f"Factor B (Fer-1濃度) p = {comp['factor_b_p']:.4f} {significance_marker(comp['factor_b_p'])}")
                row += 1
                ws.cell(row=row, column=2, value=f"交互作用 p = {comp['interaction_p']:.4f} {significance_marker(comp['interaction_p'])}").font = bold
                row += 1
        
        row += 1
    
    # 列幅
    ws.column_dimensions['A'].width = 28
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 16
    ws.column_dimensions['F'].width = 14
    ws.column_dimensions['G'].width = 28


def _write_raw_sheet(ws, group_data_raw, navy_fill, bold_white, bold, thin_border):
    """全Rawデータをまとめたシート"""
    ws['A1'] = "全Rawデータ (well毎の吸光度)"
    ws['A1'].font = Font(bold=True, size=14, color="1B2A4A")
    
    row = 3
    headers = ['細胞株', 'タイムポイント(h)', '群', 'n', '吸光度値']
    for ci, h in enumerate(headers):
        c = ws.cell(row=row, column=ci+1, value=h)
        c.fill = navy_fill
        c.font = bold_white
        c.border = thin_border
    row += 1
    
    for (cell_line, tp), groups in group_data_raw.items():
        for grp_name, values in groups.items():
            for i, v in enumerate(values):
                ws.cell(row=row, column=1, value=cell_line)
                ws.cell(row=row, column=2, value=tp)
                ws.cell(row=row, column=3, value=grp_name)
                ws.cell(row=row, column=4, value=i+1)
                ws.cell(row=row, column=5, value=round(v, 5) if not pd.isna(v) else '')
                row += 1
    
    ws.column_dimensions['A'].width = 16
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 24
    ws.column_dimensions['D'].width = 8
    ws.column_dimensions['E'].width = 14


# ===========================
# PowerPoint生成
# ===========================

def make_pptx(analysis_results, charts_dict, experiment_meta=None):
    """
    PowerPointスライド生成 (実験報告書テンプレ準拠 navy/blue)
    
    Args:
        analysis_results: 上記と同じ
        charts_dict: {(cell_line, tp, 'absorbance'/'fold'): png_bytes}
    """
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)
    
    blank_layout = prs.slide_layouts[6]
    
    # === タイトルスライド ===
    slide = prs.slides.add_slide(blank_layout)
    _add_title_bar(slide, prs)
    
    title_text = experiment_meta.get('experiment_name', 'CCK-8解析結果') if experiment_meta else 'CCK-8解析結果'
    tb = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(11.33), Inches(2))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.size = Pt(40)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
    
    # メタ情報
    if experiment_meta:
        meta_tb = slide.shapes.add_textbox(Inches(1), Inches(4.2), Inches(11.33), Inches(2))
        meta_tf = meta_tb.text_frame
        meta_tf.word_wrap = True
        for k, v in experiment_meta.items():
            if k == 'experiment_name':
                continue
            p = meta_tf.add_paragraph() if meta_tf.paragraphs[0].text else meta_tf.paragraphs[0]
            p.text = f"{k}: {v}"
            p.font.size = Pt(14)
            p.font.color.rgb = RGBColor(0x5F, 0x5E, 0x5A)
    
    # === 各細胞株 × タイムポイントごとにスライド ===
    for cell_line, tp_dict in analysis_results.items():
        for tp, data in tp_dict.items():
            # 吸光度スライド
            _add_chart_slide(prs, blank_layout, 
                f"{cell_line} - Fer-1添加後 {tp}h - 吸光度",
                charts_dict.get((cell_line, tp, 'absorbance')),
                data, value_type='absorbance')
            
            # Fold change (Primary) スライド
            if (cell_line, tp, 'fold_primary') in charts_dict:
                _add_chart_slide(prs, blank_layout,
                    f"{cell_line} - Fer-1添加後 {tp}h - Fold change (Ctrl=1基準)",
                    charts_dict[(cell_line, tp, 'fold_primary')],
                    data, value_type='fold_primary')
            
            # Fold change (Secondary) スライド
            if (cell_line, tp, 'fold_secondary') in charts_dict:
                _add_chart_slide(prs, blank_layout,
                    f"{cell_line} - Fer-1添加後 {tp}h - Fold change (LSR KD=1基準)",
                    charts_dict[(cell_line, tp, 'fold_secondary')],
                    data, value_type='fold_secondary')
    
    # 統計まとめスライド
    _add_stats_summary_slide(prs, blank_layout, analysis_results)
    
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.read()


def _add_title_bar(slide, prs):
    """ヘッダー帯"""
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
        Inches(0), Inches(0), prs.slide_width, Inches(0.5))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
    bar.line.fill.background()
    

def _add_chart_slide(prs, layout, title, chart_png, data, value_type):
    slide = prs.slides.add_slide(layout)
    _add_title_bar(slide, prs)
    
    # タイトル
    tb = slide.shapes.add_textbox(Inches(0.3), Inches(0.6), Inches(12.7), Inches(0.5))
    tf = tb.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
    
    # 棒グラフ画像
    if chart_png:
        img_buf = io.BytesIO(chart_png)
        slide.shapes.add_picture(img_buf, Inches(0.5), Inches(1.3), 
                                 width=Inches(7.5), height=Inches(5))
    
    # 右側に統計サマリー
    summary_tb = slide.shapes.add_textbox(Inches(8.3), Inches(1.3), Inches(4.8), Inches(5.5))
    sf = summary_tb.text_frame
    sf.word_wrap = True
    
    p = sf.paragraphs[0]
    p.text = "統計検定結果"
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
    
    for comp in data['analysis']['comparisons']:
        if comp['type'] == 'welch_t':
            p = sf.add_paragraph()
            p.text = f"\n{comp['name']}: p={comp['p_value']:.4f} {significance_marker(comp['p_value'])}"
            p.font.size = Pt(11)
        elif comp['type'] == 'dunnett':
            p = sf.add_paragraph()
            p.text = f"\n{comp['name']} (Dunnett):"
            p.font.size = Pt(11)
            p.font.bold = True
            for d in comp['dunnett_main']:
                p = sf.add_paragraph()
                p.text = f"  {d['name']}: p={d['p_value']:.4f} {significance_marker(d['p_value'])}"
                p.font.size = Pt(10)
        elif comp['type'] == 'two_way_anova':
            if 'error' not in comp or not comp.get('error'):
                p = sf.add_paragraph()
                p.text = f"\n交互作用 p = {comp['interaction_p']:.4f} {significance_marker(comp['interaction_p'])}"
                p.font.size = Pt(11)
                p.font.bold = True


def _add_stats_summary_slide(prs, layout, analysis_results):
    """全細胞株×タイムポイントの統計まとめ"""
    slide = prs.slides.add_slide(layout)
    _add_title_bar(slide, prs)
    
    tb = slide.shapes.add_textbox(Inches(0.3), Inches(0.6), Inches(12.7), Inches(0.5))
    p = tb.text_frame.paragraphs[0]
    p.text = "統計検定 全体まとめ"
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
    
    # シンプルテキスト一覧
    sb = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(12.3), Inches(5.5))
    sf = sb.text_frame
    sf.word_wrap = True
    
    first = True
    for cell_line, tp_dict in analysis_results.items():
        for tp, data in tp_dict.items():
            p = sf.paragraphs[0] if first else sf.add_paragraph()
            first = False
            p.text = f"\n{cell_line} - {tp}h"
            p.font.size = Pt(13)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0x1B, 0x2A, 0x4A)
            
            for comp in data['analysis']['comparisons']:
                if comp['type'] == 'welch_t':
                    p = sf.add_paragraph()
                    p.text = f"  {comp['name']}: p={comp['p_value']:.4f} {significance_marker(comp['p_value'])}"
                    p.font.size = Pt(10)
                elif comp['type'] == 'dunnett':
                    p = sf.add_paragraph()
                    p.text = f"  {comp['name']}: " + ", ".join(
                        [f"{d['name'].split('+')[-1].strip() if '+' in d['name'] else d['name']}: p={d['p_value']:.4f}{significance_marker(d['p_value'])}"
                         for d in comp['dunnett_main']])
                    p.font.size = Pt(10)
                elif comp['type'] == 'two_way_anova' and not comp.get('error'):
                    p = sf.add_paragraph()
                    p.text = f"  交互作用: p={comp['interaction_p']:.4f} {significance_marker(comp['interaction_p'])}"
                    p.font.size = Pt(10)


# ===========================
# PDF レポート (reportlab)
# ===========================

def make_pdf_report(analysis_results, charts_dict, experiment_meta=None):
    """
    解析レポートPDFを生成。
    """
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image as RLImage, Table, TableStyle, PageBreak
    from reportlab.lib import colors
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    
    # 日本語フォント
    pdfmetrics.registerFont(UnicodeCIDFont('HeiseiKakuGo-W5'))
    
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                             leftMargin=2*cm, rightMargin=2*cm,
                             topMargin=2*cm, bottomMargin=2*cm)
    
    story = []
    styles = getSampleStyleSheet()
    
    title_style = ParagraphStyle('JTitle', parent=styles['Heading1'],
        fontName='HeiseiKakuGo-W5', fontSize=18, textColor=colors.HexColor('#1B2A4A'),
        spaceAfter=12)
    h2_style = ParagraphStyle('JH2', parent=styles['Heading2'],
        fontName='HeiseiKakuGo-W5', fontSize=14, textColor=colors.HexColor('#1B2A4A'),
        spaceBefore=12, spaceAfter=6)
    body_style = ParagraphStyle('JBody', parent=styles['Normal'],
        fontName='HeiseiKakuGo-W5', fontSize=10, leading=14)
    small_style = ParagraphStyle('JSmall', parent=styles['Normal'],
        fontName='HeiseiKakuGo-W5', fontSize=9, leading=12, textColor=colors.HexColor('#5F5E5A'))
    
    # タイトル
    title_text = experiment_meta.get('experiment_name', 'CCK-8解析レポート') if experiment_meta else 'CCK-8解析レポート'
    story.append(Paragraph(title_text, title_style))
    
    if experiment_meta:
        for k, v in experiment_meta.items():
            if k == 'experiment_name':
                continue
            story.append(Paragraph(f"{k}: {v}", small_style))
    
    story.append(Spacer(1, 0.5*cm))
    
    # 各細胞株×タイムポイント
    for cell_line, tp_dict in analysis_results.items():
        for tp, data in tp_dict.items():
            story.append(PageBreak())
            story.append(Paragraph(f"{cell_line} - Fer-1添加後 {tp}h", h2_style))
            
            # 集計表
            summary = data['analysis']['summary_grubbs']
            tbl_data = [['群', 'n_元', 'n_除去後', 'Mean', 'SD', 'SEM']]
            for grp in summary.index:
                s = summary.loc[grp]
                tbl_data.append([
                    grp,
                    str(int(s['n_original'])),
                    str(int(s['n_after'])),
                    f"{s['mean']:.4f}" if not pd.isna(s['mean']) else '—',
                    f"{s['sd']:.4f}" if not pd.isna(s['sd']) else '—',
                    f"{s['sem']:.4f}" if not pd.isna(s['sem']) else '—',
                ])
            
            tbl = Table(tbl_data, colWidths=[4.5*cm, 1.5*cm, 1.5*cm, 2*cm, 2*cm, 2*cm])
            tbl.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1B2A4A')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('FONTNAME', (0, 0), (-1, -1), 'HeiseiKakuGo-W5'),
                ('FONTSIZE', (0, 0), (-1, -1), 9),
                ('GRID', (0, 0), (-1, -1), 0.3, colors.HexColor('#B5D4F4')),
                ('ALIGN', (1, 0), (-1, -1), 'CENTER'),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ('PADDING', (0, 0), (-1, -1), 4),
            ]))
            story.append(tbl)
            story.append(Spacer(1, 0.4*cm))
            
            # 棒グラフ (吸光度)
            if (cell_line, tp, 'absorbance') in charts_dict:
                img = RLImage(io.BytesIO(charts_dict[(cell_line, tp, 'absorbance')]), 
                              width=15*cm, height=9.5*cm)
                story.append(img)
            
            # 検定結果
            story.append(Spacer(1, 0.3*cm))
            story.append(Paragraph("統計検定結果", h2_style))
            for comp in data['analysis']['comparisons']:
                if comp['type'] == 'welch_t':
                    story.append(Paragraph(
                        f"<b>{comp['name']}</b> (Welch t検定): {comp['comparison']}<br/>"
                        f"  t = {comp['t_stat']:.3f}, p = {comp['p_value']:.4f} {significance_marker(comp['p_value'])}",
                        body_style))
                elif comp['type'] == 'dunnett':
                    txt = f"<b>{comp['name']}</b> (Dunnett検定): {comp['comparison']}<br/>"
                    for d in comp['dunnett_main']:
                        txt += f"  {d['name']}: p={d['p_value']:.4f} {significance_marker(d['p_value'])}<br/>"
                    story.append(Paragraph(txt, body_style))
                elif comp['type'] == 'two_way_anova' and not comp.get('error'):
                    story.append(Paragraph(
                        f"<b>{comp['name']}</b> (Two-way ANOVA):<br/>"
                        f"  Factor A (siRNA) p={comp['factor_a_p']:.4f}, "
                        f"Factor B (Fer-1) p={comp['factor_b_p']:.4f}, "
                        f"<b>交互作用 p={comp['interaction_p']:.4f} {significance_marker(comp['interaction_p'])}</b>",
                        body_style))
                story.append(Spacer(1, 0.2*cm))
    
    doc.build(story)
    buf.seek(0)
    return buf.read()


if __name__ == '__main__':
    # テストデータで動作確認
    import sys
    sys.path.insert(0, '/home/claude/cck8_analyzer')
    from core.stats import run_full_analysis, calculate_fold_change
    
    np.random.seed(42)
    test_data = {
        'siCtrl': np.random.normal(1.0, 0.1, 6).tolist(),
        'siCtrl+Fer-1 0.2': np.random.normal(1.0, 0.1, 6).tolist(),
        'siCtrl+Fer-1 0.5': np.random.normal(1.0, 0.1, 6).tolist(),
        'siCtrl+Fer-1 1.0': np.random.normal(1.0, 0.1, 6).tolist(),
        'siLSR': np.random.normal(0.65, 0.08, 6).tolist(),
        'siLSR+Fer-1 0.2': np.random.normal(0.75, 0.1, 6).tolist(),
        'siLSR+Fer-1 0.5': np.random.normal(0.85, 0.1, 6).tolist(),
        'siLSR+Fer-1 1.0': np.random.normal(0.95, 0.1, 6).tolist(),
    }
    
    comparisons = [
        {'name': '仮説①', 'type': 'welch_t', 'base': 'siCtrl', 'target': 'siLSR'},
        {'name': '仮説②', 'type': 'dunnett', 'base': 'siLSR', 
         'targets': ['siLSR+Fer-1 0.2', 'siLSR+Fer-1 0.5', 'siLSR+Fer-1 1.0']},
        {'name': '仮説③', 'type': 'dunnett', 'base': 'siCtrl', 
         'targets': ['siCtrl+Fer-1 0.2', 'siCtrl+Fer-1 0.5', 'siCtrl+Fer-1 1.0']},
    ]
    
    analysis = run_full_analysis(test_data, comparisons)
    fc_primary = calculate_fold_change(analysis['summary_grubbs'], 'siCtrl')
    fc_secondary = calculate_fold_change(analysis['summary_grubbs'], 'siLSR')
    
    # 棒グラフ生成テスト (有意差ブラケット付き)
    sig_brackets = [
        {'from': 'siCtrl', 'to': 'siLSR', 'p_value': analysis['comparisons'][0]['p_value']},
    ]
    for d in analysis['comparisons'][1]['dunnett_main']:
        sig_brackets.append({'from': 'siLSR', 'to': d['name'], 'p_value': d['p_value']})
    
    png = make_bar_chart(analysis['summary_grubbs'], 
                          title='KURAMOCHI - 72h Absorbance',
                          significance_brackets=sig_brackets)
    with open('/home/claude/cck8_analyzer/test_chart.png', 'wb') as f:
        f.write(png)
    print(f"PNG saved: {len(png)} bytes")
    
    # Fold change グラフ
    png_fc = make_bar_chart(fc_primary,
                              title='KURAMOCHI - 72h Fold change (Ctrl=1)',
                              ylabel='Fold change vs Ctrl',
                              value_col='fold_change', sem_col='fold_sem',
                              reference_line=1.0, ref_label='Ctrl=1')
    with open('/home/claude/cck8_analyzer/test_fold.png', 'wb') as f:
        f.write(png_fc)
    print(f"Fold PNG saved: {len(png_fc)} bytes")
