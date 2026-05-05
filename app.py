"""
CCK-8 解析ツール - Streamlit アプリ

使い方:
    streamlit run app.py
"""

import streamlit as st
import pandas as pd
import numpy as np
import json
import io
import zipfile
from pathlib import Path

from core.parser import parse_cck8_excel
from core.stats import run_full_analysis, calculate_fold_change
from core.outputs import make_bar_chart, make_summary_excel, make_pptx, make_pdf_report

# =========================
# ページ設定
# =========================
st.set_page_config(
    page_title="CCK-8 解析ツール",
    page_icon="🧪",
    layout="wide",
)

# カスタムCSS
st.markdown("""
<style>
.stApp { background-color: #FAFBFC; }
h1 { color: #1B2A4A; }
h2 { color: #1B2A4A; }
h3 { color: #3B82F6; }
.stButton button { border-radius: 6px; }
.step-indicator {
    display: flex;
    align-items: center;
    gap: 8px;
    margin: 16px 0 24px 0;
    font-size: 14px;
    color: #5F5E5A;
}
.step-active {
    background: #1B2A4A;
    color: white;
    padding: 4px 12px;
    border-radius: 12px;
    font-weight: 500;
}
.step-inactive {
    background: #E5E7EB;
    color: #5F5E5A;
    padding: 4px 12px;
    border-radius: 12px;
}
</style>
""", unsafe_allow_html=True)

# =========================
# セッション状態の初期化
# =========================
def init_state():
    if 'step' not in st.session_state:
        st.session_state.step = 1
    if 'config' not in st.session_state:
        st.session_state.config = default_config()
    if 'plate_layout' not in st.session_state:
        # {(cell_line, well_id): group_name}, well_id = "B2", "C3", ...
        st.session_state.plate_layout = {}
    if 'uploaded_files_meta' not in st.session_state:
        # [{'name': str, 'data': bytes, 'cell_line': str, 'timepoint': int, 'cck8_readout': str}]
        st.session_state.uploaded_files_meta = []
    if 'analysis_done' not in st.session_state:
        st.session_state.analysis_done = False
    if 'analysis_results' not in st.session_state:
        st.session_state.analysis_results = None


def default_config():
    """Fer-1救済実験のデフォルト設定"""
    return {
        'experiment_name': 'Fer-1救済実験',
        'cell_lines': ['KURAMOCHI', 'RMG-I'],
        'timepoints': [24, 48, 72],
        'cck8_readouts': ['1h', '2h'],
        'groups': [
            {'name': 'siCtrl', 'siRNA': 'Ctrl', 'drug': 0.0, 'is_primary_ref': True, 'is_secondary_ref': False},
            {'name': 'siCtrl+Fer-1 0.2', 'siRNA': 'Ctrl', 'drug': 0.2, 'is_primary_ref': False, 'is_secondary_ref': False},
            {'name': 'siCtrl+Fer-1 0.5', 'siRNA': 'Ctrl', 'drug': 0.5, 'is_primary_ref': False, 'is_secondary_ref': False},
            {'name': 'siCtrl+Fer-1 1.0', 'siRNA': 'Ctrl', 'drug': 1.0, 'is_primary_ref': False, 'is_secondary_ref': False},
            {'name': 'siLSR', 'siRNA': 'LSR', 'drug': 0.0, 'is_primary_ref': False, 'is_secondary_ref': True},
            {'name': 'siLSR+Fer-1 0.2', 'siRNA': 'LSR', 'drug': 0.2, 'is_primary_ref': False, 'is_secondary_ref': False},
            {'name': 'siLSR+Fer-1 0.5', 'siRNA': 'LSR', 'drug': 0.5, 'is_primary_ref': False, 'is_secondary_ref': False},
            {'name': 'siLSR+Fer-1 1.0', 'siRNA': 'LSR', 'drug': 1.0, 'is_primary_ref': False, 'is_secondary_ref': False},
        ],
        'outlier_method': 'grubbs',
        'alpha': 0.05,
    }


def default_plate_layout(config):
    """デフォルトのプレート配置 (列2-9 × 行B-G に8群、列10 B-D に Blank)"""
    layout = {}
    for cell_line in config['cell_lines']:
        # 列2-9 を群1-8 に対応
        for col_idx, group in enumerate(config['groups']):
            col = col_idx + 2  # 列2から
            for row in 'BCDEFG':
                well_id = f"{row}{col}"
                layout[(cell_line, well_id)] = group['name']
        # Blank: 列10 B-D
        for row in 'BCD':
            layout[(cell_line, f"{row}10")] = '__BLANK__'
    return layout


# =========================
# ヘッダー
# =========================
def render_header():
    st.markdown("# 🧪 CCK-8 解析ツール")
    st.markdown(f"##### {st.session_state.config['experiment_name']}")
    
    step = st.session_state.step
    cols = st.columns([1, 1, 1])
    labels = ['1. 実験設定', '2. プレート配置', '3. アップロード&解析']
    for i, (col, label) in enumerate(zip(cols, labels), 1):
        with col:
            if step == i:
                st.markdown(f"<div style='background:#1B2A4A;color:white;padding:8px 16px;border-radius:6px;text-align:center;font-weight:500;'>{label}</div>", unsafe_allow_html=True)
            elif step > i:
                st.markdown(f"<div style='background:#EAF3DE;color:#173404;padding:8px 16px;border-radius:6px;text-align:center;'>✓ {label}</div>", unsafe_allow_html=True)
            else:
                st.markdown(f"<div style='background:#F1EFE8;color:#888780;padding:8px 16px;border-radius:6px;text-align:center;'>{label}</div>", unsafe_allow_html=True)
    
    st.markdown("---")


# =========================
# 画面1: 実験設定
# =========================
def screen_setup():
    st.markdown("### 実験基本情報")
    
    config = st.session_state.config
    
    config['experiment_name'] = st.text_input("実験名", value=config['experiment_name'])
    
    col1, col2 = st.columns(2)
    with col1:
        cell_lines_str = st.text_input("細胞株 (カンマ区切り)", value=','.join(config['cell_lines']))
        config['cell_lines'] = [c.strip() for c in cell_lines_str.split(',') if c.strip()]
    with col2:
        timepoints_str = st.text_input("タイムポイント (h、カンマ区切り)", value=','.join(map(str, config['timepoints'])))
        try:
            config['timepoints'] = [int(t.strip()) for t in timepoints_str.split(',') if t.strip()]
        except ValueError:
            st.error("タイムポイントは数字で入力してください")
    
    cck8_str = st.text_input("CCK-8 読取時刻 (カンマ区切り、例: 1h,2h)", 
                              value=','.join(config['cck8_readouts']))
    config['cck8_readouts'] = [c.strip() for c in cck8_str.split(',') if c.strip()]
    
    st.markdown("### 実験群の定義")
    st.caption("Primary参照群 = Ctrl=1基準のfold changeで使う群 / Secondary参照群 = KD=1基準のfold changeで使う群")
    
    # 群編集
    groups_data = []
    for g in config['groups']:
        groups_data.append({
            '群名': g['name'],
            'siRNA': g['siRNA'],
            'Fer-1 (μM)': g['drug'],
            'Primary参照': g.get('is_primary_ref', False),
            'Secondary参照': g.get('is_secondary_ref', False),
        })
    
    edited_df = st.data_editor(
        pd.DataFrame(groups_data),
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            'Primary参照': st.column_config.CheckboxColumn(),
            'Secondary参照': st.column_config.CheckboxColumn(),
            'Fer-1 (μM)': st.column_config.NumberColumn(format="%.2f"),
        },
        key='groups_editor',
    )
    
    # 編集結果を反映
    new_groups = []
    for _, r in edited_df.iterrows():
        if pd.notna(r['群名']) and str(r['群名']).strip():
            new_groups.append({
                'name': str(r['群名']).strip(),
                'siRNA': str(r['siRNA']) if pd.notna(r['siRNA']) else '',
                'drug': float(r['Fer-1 (μM)']) if pd.notna(r['Fer-1 (μM)']) else 0.0,
                'is_primary_ref': bool(r['Primary参照']),
                'is_secondary_ref': bool(r['Secondary参照']),
            })
    config['groups'] = new_groups
    
    st.markdown("### 統計設定")
    col1, col2 = st.columns(2)
    with col1:
        config['outlier_method'] = st.selectbox(
            "外れ値除去 (メイン)", ['grubbs', 'iqr', 'none'],
            index=['grubbs', 'iqr', 'none'].index(config.get('outlier_method', 'grubbs')))
    with col2:
        config['alpha'] = st.number_input("有意水準 α", value=config.get('alpha', 0.05),
                                            min_value=0.001, max_value=0.5, step=0.01, format="%.3f")
    
    st.info("""
**自動実施される統計検定:**
- 仮説①: Primary vs Secondary 参照群 → Welch t検定
- 仮説②: Secondary参照群 vs その他 secondary系列 → Dunnett検定 + Welch t検定 (Bonferroni補正併記)
- 仮説③: Primary参照群 vs その他 primary系列 → Dunnett検定 + Welch t検定 (Bonferroni補正併記)
- 交互作用: siRNA × Fer-1 濃度 → Two-way ANOVA
    """)
    
    # 設定の検証
    primary_count = sum(1 for g in config['groups'] if g.get('is_primary_ref'))
    secondary_count = sum(1 for g in config['groups'] if g.get('is_secondary_ref'))
    
    if primary_count != 1:
        st.warning(f"⚠ Primary参照群が {primary_count} 群あります。1群選択してください。")
    if secondary_count != 1:
        st.warning(f"⚠ Secondary参照群が {secondary_count} 群あります。1群選択してください。")
    
    # ナビゲーション
    st.markdown("---")
    col1, col2, col3 = st.columns([1, 5, 1])
    with col3:
        if st.button("次へ →", type="primary", use_container_width=True,
                     disabled=(primary_count != 1 or secondary_count != 1)):
            # プレート配置をデフォルト初期化
            if not st.session_state.plate_layout:
                st.session_state.plate_layout = default_plate_layout(config)
            st.session_state.step = 2
            st.rerun()


# =========================
# 画面2: プレート配置
# =========================
def screen_plate():
    config = st.session_state.config
    
    st.markdown("### プレート配置")
    st.caption("各細胞株について、wellと群の対応を確認・編集します。")
    
    # デフォルト配置がなければ作る
    if not st.session_state.plate_layout:
        st.session_state.plate_layout = default_plate_layout(config)
    
    # 細胞株切り替えタブ
    cell_line_tabs = st.tabs(config['cell_lines'])
    
    for tab, cell_line in zip(cell_line_tabs, config['cell_lines']):
        with tab:
            render_plate_for_cell_line(cell_line)
    
    st.markdown("---")
    col1, col2, col3 = st.columns([1, 5, 1])
    with col1:
        if st.button("← 戻る", use_container_width=True):
            st.session_state.step = 1
            st.rerun()
    with col3:
        if st.button("次へ →", type="primary", use_container_width=True):
            st.session_state.step = 3
            st.rerun()


def render_plate_for_cell_line(cell_line):
    config = st.session_state.config
    layout = st.session_state.plate_layout
    
    # 群の選択肢
    group_options = ['(未割当)', '__BLANK__', '__PBS__'] + [g['name'] for g in config['groups']]
    
    # 群ごとの色
    color_map = generate_color_map(config['groups'])
    color_map['__BLANK__'] = '#FFFFFF'
    color_map['__PBS__'] = '#E1F5EE'
    color_map['(未割当)'] = '#F1EFE8'
    
    # 凡例
    st.markdown("**群の色凡例:**")
    legend_cols = st.columns(min(len(config['groups']) + 2, 5))
    items = config['groups'] + [{'name': '__BLANK__'}, {'name': '__PBS__'}]
    for i, g in enumerate(items):
        col = legend_cols[i % len(legend_cols)]
        with col:
            color = color_map.get(g['name'], '#888780')
            label = 'Blank' if g['name'] == '__BLANK__' else ('PBS' if g['name'] == '__PBS__' else g['name'])
            st.markdown(f"<div style='display:flex;align-items:center;gap:6px;margin:2px 0;'><div style='width:18px;height:18px;border-radius:50%;background:{color};border:0.5px solid #888;'></div><span style='font-size:12px;'>{label}</span></div>", unsafe_allow_html=True)
    
    st.markdown("---")
    
    # クイック操作
    with st.expander("📐 クイック操作 (一括設定)"):
        c1, c2, c3 = st.columns(3)
        with c1:
            quick_col = st.selectbox("列を選択", list(range(1, 13)), key=f"qc_col_{cell_line}")
        with c2:
            quick_rows = st.multiselect("行を選択", list('ABCDEFGH'), default=list('BCDEFG'), key=f"qc_rows_{cell_line}")
        with c3:
            quick_group = st.selectbox("→ 割り当て先", group_options, key=f"qc_group_{cell_line}")
        
        if st.button("一括適用", key=f"qc_apply_{cell_line}"):
            for row in quick_rows:
                well_id = f"{row}{quick_col}"
                if quick_group == '(未割当)':
                    layout.pop((cell_line, well_id), None)
                else:
                    layout[(cell_line, well_id)] = quick_group
            st.success(f"列 {quick_col} の行 {quick_rows} に '{quick_group}' を適用しました")
            st.rerun()
    
    # プレートグリッド表示 (HTML)
    plate_html = render_plate_html(cell_line, layout, color_map)
    st.markdown(plate_html, unsafe_allow_html=True)
    
    # 個別well編集
    with st.expander("🔧 個別well編集 (微調整)"):
        c1, c2, c3 = st.columns([1, 1, 2])
        with c1:
            edit_row = st.selectbox("行", list('ABCDEFGH'), key=f"er_{cell_line}")
        with c2:
            edit_col = st.selectbox("列", list(range(1, 13)), key=f"ec_{cell_line}")
        with c3:
            well_id = f"{edit_row}{edit_col}"
            current = layout.get((cell_line, well_id), '(未割当)')
            current_idx = group_options.index(current) if current in group_options else 0
            new_val = st.selectbox(f"{well_id} の群", group_options, index=current_idx, key=f"ev_{cell_line}")
            if new_val != current:
                if new_val == '(未割当)':
                    layout.pop((cell_line, well_id), None)
                else:
                    layout[(cell_line, well_id)] = new_val
                st.rerun()
    
    # 配置サマリー
    summary_rows = []
    for g in config['groups']:
        wells = [w for (cl, w), grp in layout.items() if cl == cell_line and grp == g['name']]
        summary_rows.append({'群': g['name'], 'well数': len(wells), 'well一覧': ', '.join(sorted(wells))})
    blank_wells = [w for (cl, w), grp in layout.items() if cl == cell_line and grp == '__BLANK__']
    summary_rows.append({'群': 'Blank', 'well数': len(blank_wells), 'well一覧': ', '.join(sorted(blank_wells))})
    pbs_wells = [w for (cl, w), grp in layout.items() if cl == cell_line and grp == '__PBS__']
    if pbs_wells:
        summary_rows.append({'群': 'PBS', 'well数': len(pbs_wells), 'well一覧': ', '.join(sorted(pbs_wells))})
    
    st.markdown("**配置サマリー**")
    st.dataframe(pd.DataFrame(summary_rows), hide_index=True, use_container_width=True)


def generate_color_map(groups):
    """群の色を自動割り当て"""
    # siRNAでベース色決定 (Ctrl=青系、LSR=赤系)
    blue_shades = ['#D3D1C7', '#CECBF6', '#AFA9EC', '#7F77DD', '#534AB7']
    red_shades = ['#FAC775', '#F5C4B3', '#F0997B', '#D85A30', '#993C1D']
    
    blue_idx, red_idx = 0, 0
    color_map = {}
    for g in groups:
        si = g.get('siRNA', '').lower()
        if 'lsr' in si or 'kd' in si.replace('ctrl', ''):
            color_map[g['name']] = red_shades[min(red_idx, len(red_shades) - 1)]
            red_idx += 1
        else:
            color_map[g['name']] = blue_shades[min(blue_idx, len(blue_shades) - 1)]
            blue_idx += 1
    return color_map


def render_plate_html(cell_line, layout, color_map):
    """プレートのHTMLレンダリング"""
    rows = list('ABCDEFGH')
    cols = list(range(1, 13))
    
    html = '<div style="overflow-x:auto;"><table style="border-collapse:collapse;margin:8px auto;">'
    
    # ヘッダー行
    html += '<tr><td></td>'
    for c in cols:
        html += f'<td style="text-align:center;font-size:11px;color:#888;padding:2px 4px;">{c}</td>'
    html += '</tr>'
    
    for r in rows:
        html += f'<tr><td style="font-size:11px;color:#888;padding:2px 4px;">{r}</td>'
        for c in cols:
            well_id = f"{r}{c}"
            grp = layout.get((cell_line, well_id), None)
            if grp is None:
                color = '#FFFFFF'
                border = '1px dashed #CCCCCC'
                title = f"{well_id} (未割当)"
            elif grp == '__BLANK__':
                color = '#FFFFFF'
                border = '1.5px solid #888780'
                title = f"{well_id} = Blank"
            elif grp == '__PBS__':
                color = '#E1F5EE'
                border = '1px solid #1D9E75'
                title = f"{well_id} = PBS"
            else:
                color = color_map.get(grp, '#888780')
                border = '0.5px solid #555'
                title = f"{well_id} = {grp}"
            html += f'<td style="padding:1px;"><div title="{title}" style="width:24px;height:24px;border-radius:50%;background:{color};border:{border};"></div></td>'
        html += '</tr>'
    html += '</table></div>'
    return html


# =========================
# 画面3: アップロード & 解析
# =========================
def screen_upload():
    config = st.session_state.config
    
    st.markdown("### Excelファイルのアップロード")
    
    uploaded = st.file_uploader(
        "CCK-8 Excelファイルを選択 (.xls / .xlsx、複数可)",
        accept_multiple_files=True,
        type=['xls', 'xlsx'],
    )
    
    if uploaded:
        # 既存メタデータと突き合わせ、新規分のみ追加
        existing_names = {f['name'] for f in st.session_state.uploaded_files_meta}
        for uf in uploaded:
            if uf.name not in existing_names:
                file_bytes = uf.read()
                # 自動推定
                cell_line_guess = next((cl for cl in config['cell_lines'] if cl.lower() in uf.name.lower()), config['cell_lines'][0])
                tp_guess = config['timepoints'][0]
                for tp in config['timepoints']:
                    if f"{tp}h" in uf.name.lower() or f"_{tp}_" in uf.name.lower():
                        tp_guess = tp
                        break
                cck8_guess = config['cck8_readouts'][0]
                for cr in config['cck8_readouts']:
                    if cr.lower() in uf.name.lower():
                        cck8_guess = cr
                        break
                
                st.session_state.uploaded_files_meta.append({
                    'name': uf.name,
                    'data': file_bytes,
                    'cell_line': cell_line_guess,
                    'timepoint': tp_guess,
                    'cck8_readout': cck8_guess,
                })
    
    if st.session_state.uploaded_files_meta:
        st.markdown(f"**アップロード済み: {len(st.session_state.uploaded_files_meta)}件**")
        
        # 各ファイルのメタデータ編集
        for i, fm in enumerate(st.session_state.uploaded_files_meta):
            with st.container():
                cols = st.columns([3, 2, 2, 2, 1])
                with cols[0]:
                    st.markdown(f"**{fm['name']}**")
                with cols[1]:
                    fm['cell_line'] = st.selectbox(
                        "細胞株", config['cell_lines'],
                        index=config['cell_lines'].index(fm['cell_line']) if fm['cell_line'] in config['cell_lines'] else 0,
                        key=f"cl_{i}", label_visibility="collapsed")
                with cols[2]:
                    fm['timepoint'] = st.selectbox(
                        "TP", config['timepoints'],
                        index=config['timepoints'].index(fm['timepoint']) if fm['timepoint'] in config['timepoints'] else 0,
                        key=f"tp_{i}", label_visibility="collapsed", format_func=lambda x: f"{x}h")
                with cols[3]:
                    fm['cck8_readout'] = st.selectbox(
                        "CCK-8", config['cck8_readouts'],
                        index=config['cck8_readouts'].index(fm['cck8_readout']) if fm['cck8_readout'] in config['cck8_readouts'] else 0,
                        key=f"cr_{i}", label_visibility="collapsed")
                with cols[4]:
                    if st.button("×", key=f"del_{i}"):
                        st.session_state.uploaded_files_meta.pop(i)
                        st.rerun()
        
        # ファイル数チェック
        expected = len(config['cell_lines']) * len(config['timepoints']) * len(config['cck8_readouts'])
        actual = len(st.session_state.uploaded_files_meta)
        if actual < expected:
            st.warning(f"⚠ 想定 {expected}件のうち {actual}件アップロード済み")
        else:
            st.success(f"✓ {actual}ファイル準備完了")
        
        st.markdown("### 出力ファイル形式")
        out_cols = st.columns(4)
        with out_cols[0]:
            out_excel = st.checkbox("集計Excel", value=True)
        with out_cols[1]:
            out_png = st.checkbox("棒グラフPNG", value=True)
        with out_cols[2]:
            out_pptx = st.checkbox("PowerPoint", value=True)
        with out_cols[3]:
            out_pdf = st.checkbox("解析レポートPDF", value=True)
        
        st.markdown("---")
        col1, col2, col3 = st.columns([1, 2, 1])
        with col1:
            if st.button("← 戻る", use_container_width=True):
                st.session_state.step = 2
                st.rerun()
        with col2:
            if st.button("🚀 解析を実行", type="primary", use_container_width=True,
                          disabled=(len(st.session_state.uploaded_files_meta) == 0)):
                with st.spinner("解析中..."):
                    run_analysis(out_excel, out_png, out_pptx, out_pdf)
                st.success("解析完了!")
                st.session_state.analysis_done = True
                st.rerun()
    
    # 結果表示
    if st.session_state.analysis_done and st.session_state.analysis_results:
        st.markdown("---")
        st.markdown("### 📊 解析結果ダウンロード")
        for cck8_readout, files in st.session_state.analysis_results.items():
            st.markdown(f"**CCK-8 {cck8_readout} 読取セット:**")
            file_cols = st.columns(min(len(files), 4))
            for i, (label, content) in enumerate(files.items()):
                with file_cols[i % len(file_cols)]:
                    st.download_button(
                        label=f"⬇ {label}",
                        data=content,
                        file_name=f"{config['experiment_name']}_{cck8_readout}_{label}",
                        use_container_width=True,
                    )


def run_analysis(out_excel, out_png, out_pptx, out_pdf):
    """全ファイルを解析し、出力ファイルを生成する"""
    config = st.session_state.config
    layout = st.session_state.plate_layout
    
    # CCK-8 読取時刻ごとに独立に解析
    results_by_readout = {}
    
    for cck8_readout in config['cck8_readouts']:
        # この読取時刻のファイルだけ抽出
        relevant_files = [f for f in st.session_state.uploaded_files_meta if f['cck8_readout'] == cck8_readout]
        if not relevant_files:
            continue
        
        # 細胞株 × タイムポイント のデータ集約
        analysis_results = {}  # {cell_line: {tp: {...}}}
        group_data_raw = {}     # {(cell_line, tp): {group_name: [values]}}
        charts_dict = {}
        
        for fm in relevant_files:
            cell_line = fm['cell_line']
            tp = fm['timepoint']
            
            # Excel パース
            try:
                parsed = parse_cck8_excel(fm['data'], file_name=fm['name'])
            except Exception as e:
                st.error(f"{fm['name']}: 解析失敗 - {e}")
                continue
            
            abs_df = parsed['absorbance']  # 8x12 DataFrame
            
            # well -> 群 にマッピング (この cell_line のレイアウトを使用)
            cell_layout = {w: g for (cl, w), g in layout.items() if cl == cell_line}
            
            # Blank 値計算
            blank_wells = [w for w, g in cell_layout.items() if g == '__BLANK__']
            blank_values = []
            for w in blank_wells:
                row, col = w[0], int(w[1:])
                v = abs_df.loc[row, col]
                if not pd.isna(v):
                    blank_values.append(v)
            blank_mean = np.mean(blank_values) if blank_values else 0.0
            
            # 群ごとに値を収集 (Blank補正)
            group_values = {}
            for w, grp_name in cell_layout.items():
                if grp_name in ('__BLANK__', '__PBS__'):
                    continue
                row, col = w[0], int(w[1:])
                v = abs_df.loc[row, col]
                if pd.isna(v):
                    continue
                v_corrected = v - blank_mean
                if grp_name not in group_values:
                    group_values[grp_name] = []
                group_values[grp_name].append(v_corrected)
            
            # 検定設定を作成
            primary_ref = next((g['name'] for g in config['groups'] if g.get('is_primary_ref')), None)
            secondary_ref = next((g['name'] for g in config['groups'] if g.get('is_secondary_ref')), None)
            
            # 仮説①、②、③、交互作用
            comparisons = []
            if primary_ref and secondary_ref:
                comparisons.append({
                    'name': '仮説①: LSR寄与',
                    'type': 'welch_t',
                    'base': primary_ref,
                    'target': secondary_ref,
                })
            
            # 仮説②: secondary_ref + 同じsiRNAのFer-1群
            if secondary_ref:
                sec_group = next(g for g in config['groups'] if g['name'] == secondary_ref)
                sec_siRNA = sec_group['siRNA']
                sec_drug_targets = [g['name'] for g in config['groups'] 
                                     if g['siRNA'] == sec_siRNA and g['drug'] > 0]
                if sec_drug_targets:
                    comparisons.append({
                        'name': '仮説②: Fer-1救済',
                        'type': 'dunnett',
                        'base': secondary_ref,
                        'targets': sec_drug_targets,
                    })
            
            # 仮説③: primary_ref + 同じsiRNAのFer-1群
            if primary_ref:
                pri_group = next(g for g in config['groups'] if g['name'] == primary_ref)
                pri_siRNA = pri_group['siRNA']
                pri_drug_targets = [g['name'] for g in config['groups'] 
                                     if g['siRNA'] == pri_siRNA and g['drug'] > 0]
                if pri_drug_targets:
                    comparisons.append({
                        'name': '仮説③: Fer-1単独効果',
                        'type': 'dunnett',
                        'base': primary_ref,
                        'targets': pri_drug_targets,
                    })
            
            # 交互作用 (Two-way ANOVA)
            siRNA_mapping = {g['name']: g['siRNA'] for g in config['groups']}
            drug_mapping = {g['name']: g['drug'] for g in config['groups']}
            comparisons.append({
                'name': '交互作用',
                'type': 'two_way_anova',
                'factor_a': {'name': 'siRNA', 'mapping': siRNA_mapping},
                'factor_b': {'name': 'Fer1_uM', 'mapping': drug_mapping},
            })
            
            # 解析実行
            analysis = run_full_analysis(group_values, comparisons,
                                          outlier_method=config['outlier_method'],
                                          alpha=config['alpha'])
            
            # Fold change 計算
            fc_primary = calculate_fold_change(analysis['summary_grubbs'], primary_ref) if primary_ref else None
            fc_secondary = calculate_fold_change(analysis['summary_grubbs'], secondary_ref) if secondary_ref else None
            
            # ストア
            if cell_line not in analysis_results:
                analysis_results[cell_line] = {}
            analysis_results[cell_line][tp] = {
                'analysis': analysis,
                'fold_change_primary': fc_primary,
                'fold_change_secondary': fc_secondary,
                'primary_ref': primary_ref,
                'secondary_ref': secondary_ref,
                'group_values': group_values,
            }
            group_data_raw[(cell_line, tp)] = group_values
            
            # 棒グラフ生成
            if out_png or out_pptx or out_pdf:
                # 有意差ブラケット作成
                sig_brackets = []
                for c in analysis['comparisons']:
                    if c['type'] == 'welch_t':
                        sig_brackets.append({'from': c['comparison'].split(' vs ')[0], 
                                              'to': c['comparison'].split(' vs ')[1].split(',')[0],
                                              'p_value': c['p_value']})
                    elif c['type'] == 'dunnett':
                        for d in c['dunnett_main']:
                            base = c['comparison'].split(' vs ')[0]
                            sig_brackets.append({'from': base, 'to': d['name'], 'p_value': d['p_value']})
                
                group_order = [g['name'] for g in config['groups']]
                
                # 吸光度
                png = make_bar_chart(
                    analysis['summary_grubbs'],
                    title=f"{cell_line} - {tp}h Absorbance ({cck8_readout})",
                    ylabel='Absorbance (450 nm, blank補正)',
                    group_order=group_order,
                    significance_brackets=sig_brackets,
                )
                charts_dict[(cell_line, tp, 'absorbance')] = png
                
                # Fold change (Primary)
                if fc_primary is not None:
                    png_p = make_bar_chart(
                        fc_primary,
                        title=f"{cell_line} - {tp}h Fold change ({primary_ref}=1)",
                        ylabel=f'Fold change vs {primary_ref}',
                        value_col='fold_change', sem_col='fold_sem',
                        group_order=group_order,
                        reference_line=1.0, ref_label=f'{primary_ref}=1',
                        significance_brackets=sig_brackets,
                    )
                    charts_dict[(cell_line, tp, 'fold_primary')] = png_p
                
                # Fold change (Secondary)
                if fc_secondary is not None:
                    # secondary基準のとき、ブラケットも secondary 関連だけに絞る
                    sig_sec = [b for b in sig_brackets if secondary_ref in (b['from'], b['to'])]
                    png_s = make_bar_chart(
                        fc_secondary,
                        title=f"{cell_line} - {tp}h Fold change ({secondary_ref}=1)",
                        ylabel=f'Fold change vs {secondary_ref}',
                        value_col='fold_change', sem_col='fold_sem',
                        group_order=group_order,
                        reference_line=1.0, ref_label=f'{secondary_ref}=1',
                        significance_brackets=sig_sec,
                    )
                    charts_dict[(cell_line, tp, 'fold_secondary')] = png_s
        
        # この読取時刻分の出力ファイル生成
        outputs = {}
        meta = {
            'experiment_name': config['experiment_name'],
            'CCK-8読取時刻': cck8_readout,
            '細胞株': ', '.join(config['cell_lines']),
            'タイムポイント(h)': ', '.join(map(str, config['timepoints'])),
        }
        
        if out_excel:
            xlsx_bytes = make_summary_excel(analysis_results, group_data_raw, meta)
            outputs['summary.xlsx'] = xlsx_bytes
        
        if out_png:
            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, 'w') as zf:
                for (cl, tp, kind), png_bytes in charts_dict.items():
                    zf.writestr(f"{cl}_{tp}h_{kind}.png", png_bytes)
            outputs['charts.zip'] = zip_buf.getvalue()
        
        if out_pptx:
            pptx_bytes = make_pptx(analysis_results, charts_dict, meta)
            outputs['slides.pptx'] = pptx_bytes
        
        if out_pdf:
            try:
                pdf_bytes = make_pdf_report(analysis_results, charts_dict, meta)
                outputs['report.pdf'] = pdf_bytes
            except Exception as e:
                st.warning(f"PDF生成エラー: {e}")
        
        results_by_readout[cck8_readout] = outputs
    
    st.session_state.analysis_results = results_by_readout


# =========================
# サイドバー: 設定保存・読込
# =========================
def render_sidebar():
    with st.sidebar:
        st.markdown("### ⚙ 設定")
        
        # 設定エクスポート
        config_json = json.dumps({
            'config': st.session_state.config,
            'plate_layout': {f"{cl}|{w}": g for (cl, w), g in st.session_state.plate_layout.items()},
        }, ensure_ascii=False, indent=2)
        
        st.download_button(
            "💾 設定をエクスポート",
            data=config_json.encode('utf-8'),
            file_name=f"{st.session_state.config['experiment_name']}_config.json",
            mime='application/json',
            use_container_width=True,
        )
        
        # 設定インポート
        uploaded_config = st.file_uploader("📂 設定をインポート", type=['json'], key='config_uploader')
        if uploaded_config:
            try:
                data = json.loads(uploaded_config.read().decode('utf-8'))
                st.session_state.config = data['config']
                layout_dict = data.get('plate_layout', {})
                st.session_state.plate_layout = {}
                for k, v in layout_dict.items():
                    cl, w = k.split('|', 1)
                    st.session_state.plate_layout[(cl, w)] = v
                st.success("設定を読み込みました")
                st.rerun()
            except Exception as e:
                st.error(f"インポート失敗: {e}")
        
        st.markdown("---")
        
        if st.button("🔄 リセット", use_container_width=True):
            for key in list(st.session_state.keys()):
                del st.session_state[key]
            st.rerun()
        
        st.markdown("---")
        st.caption("CCK-8解析ツール v1.0\nMasashi研究室向け")


# =========================
# メイン
# =========================
def main():
    init_state()
    render_sidebar()
    render_header()
    
    if st.session_state.step == 1:
        screen_setup()
    elif st.session_state.step == 2:
        screen_plate()
    elif st.session_state.step == 3:
        screen_upload()


if __name__ == '__main__':
    main()
