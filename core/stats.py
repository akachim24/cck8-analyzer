"""
統計解析モジュール

機能:
- 外れ値除去 (Grubbs検定 / IQR法)
- Welch t検定 (仮説①、補足検定)
- Dunnett検定 (仮説②③)
- Two-way ANOVA (交互作用)
- Bonferroni補正
- Fold change 計算
"""

import numpy as np
import pandas as pd
from scipy import stats
from itertools import combinations


# ============================
# 外れ値除去
# ============================

def grubbs_test(values, alpha=0.05):
    """
    Grubbs検定で外れ値を1つずつ除去する (反復適用)。
    n >= 3 で実施。n < 3 ならそのまま返す。
    
    Returns:
        cleaned: np.array (外れ値除去後)
        removed: list of (value, index) (除去された外れ値)
    """
    arr = np.array(values, dtype=float)
    arr = arr[~np.isnan(arr)]
    
    if len(arr) < 3:
        return arr, []
    
    removed = []
    working = arr.copy()
    original_indices = list(range(len(arr)))
    
    while len(working) >= 3:
        n = len(working)
        mean = np.mean(working)
        std = np.std(working, ddof=1)
        
        if std == 0:
            break
        
        # 各値のG統計量
        g_values = np.abs(working - mean) / std
        max_g_idx = np.argmax(g_values)
        max_g = g_values[max_g_idx]
        
        # 臨界値
        t_crit = stats.t.ppf(1 - alpha / (2 * n), n - 2)
        g_crit = (n - 1) / np.sqrt(n) * np.sqrt(t_crit**2 / (n - 2 + t_crit**2))
        
        if max_g > g_crit:
            removed.append((working[max_g_idx], original_indices[max_g_idx]))
            working = np.delete(working, max_g_idx)
            original_indices.pop(max_g_idx)
        else:
            break
    
    return working, removed


def iqr_outliers(values, k=1.5):
    """
    IQR法で外れ値を除去。
    
    Returns:
        cleaned: np.array
        removed: list of (value, index)
    """
    arr = np.array(values, dtype=float)
    arr = arr[~np.isnan(arr)]
    
    if len(arr) < 4:
        return arr, []
    
    q1 = np.percentile(arr, 25)
    q3 = np.percentile(arr, 75)
    iqr = q3 - q1
    lower = q1 - k * iqr
    upper = q3 + k * iqr
    
    mask = (arr >= lower) & (arr <= upper)
    cleaned = arr[mask]
    removed = [(v, i) for i, v in enumerate(arr) if not mask[i]]
    
    return cleaned, removed


def remove_outliers(values, method='grubbs', alpha=0.05):
    """外れ値除去のラッパー"""
    if method == 'grubbs':
        return grubbs_test(values, alpha=alpha)
    elif method == 'iqr':
        return iqr_outliers(values)
    else:
        raise ValueError(f"Unknown method: {method}")


# ============================
# 検定
# ============================

def welch_t_test(group1, group2):
    """
    Welch t検定 (two-tailed)。等分散を仮定しない。
    
    Returns:
        t_stat, p_value
    """
    g1 = np.array(group1, dtype=float)
    g2 = np.array(group2, dtype=float)
    g1 = g1[~np.isnan(g1)]
    g2 = g2[~np.isnan(g2)]
    
    if len(g1) < 2 or len(g2) < 2:
        return np.nan, np.nan
    
    t_stat, p_val = stats.ttest_ind(g1, g2, equal_var=False)
    return t_stat, p_val


def dunnett_test(control, treatments, treatment_names=None):
    """
    Dunnett検定。control を基準に複数の treatment と比較。
    
    statsmodels の dunnett を使用 (利用可能な場合)。
    なければ自前実装で代替。
    
    Args:
        control: array-like (基準群のデータ)
        treatments: list of array-like (各処理群のデータ)
        treatment_names: list of str (オプション)
    
    Returns:
        list of dict: [{name, mean_diff, p_value, t_stat}]
    """
    try:
        from scipy.stats import dunnett
        # SciPy >= 1.11 で dunnett が使える
        ctrl = np.array(control, dtype=float)
        ctrl = ctrl[~np.isnan(ctrl)]
        
        treats_clean = []
        for t in treatments:
            arr = np.array(t, dtype=float)
            arr = arr[~np.isnan(arr)]
            treats_clean.append(arr)
        
        result = dunnett(*treats_clean, control=ctrl)
        
        output = []
        for i, t_arr in enumerate(treats_clean):
            name = treatment_names[i] if treatment_names else f'treatment_{i+1}'
            mean_diff = np.mean(t_arr) - np.mean(ctrl)
            output.append({
                'name': name,
                'mean_diff': mean_diff,
                't_stat': result.statistic[i],
                'p_value': result.pvalue[i],
            })
        return output
    except (ImportError, AttributeError):
        # フォールバック: scikit_posthocsのdunnett
        return _dunnett_fallback(control, treatments, treatment_names)


def _dunnett_fallback(control, treatments, treatment_names=None):
    """statsmodelsのMultiComparison.allpairtest + Bonferroni代替"""
    # 簡易版: ペアごとにWelch t検定し、Dunnett-Bonferroni的に補正
    output = []
    n_comparisons = len(treatments)
    
    for i, t in enumerate(treatments):
        name = treatment_names[i] if treatment_names else f'treatment_{i+1}'
        t_stat, p_raw = welch_t_test(control, t)
        # Bonferroni-Holm的な補正の一種としてp値を補正
        p_adj = min(p_raw * n_comparisons, 1.0) if not np.isnan(p_raw) else np.nan
        ctrl_mean = np.nanmean(control)
        t_mean = np.nanmean(t)
        output.append({
            'name': name,
            'mean_diff': t_mean - ctrl_mean,
            't_stat': t_stat,
            'p_value': p_adj,
            'p_raw': p_raw,
            'note': 'Welch t + Bonferroni補正 (Dunnettフォールバック)',
        })
    return output


def two_way_anova(data_dict, factor_a_name='siRNA', factor_b_name='drug'):
    """
    Two-way ANOVA。交互作用項のp値を返す。
    
    Args:
        data_dict: {(factor_a_value, factor_b_value): [values, ...]}
            例: {('Ctrl', 0): [...], ('Ctrl', 0.2): [...], ('LSR', 0): [...], ...}
        factor_a_name, factor_b_name: 要因名
    
    Returns:
        dict: {
            'factor_a_p': p値,
            'factor_b_p': p値,
            'interaction_p': p値,
            'anova_table': pd.DataFrame,
        }
    """
    import statsmodels.api as sm
    from statsmodels.formula.api import ols
    
    # ロング形式に変換
    rows = []
    for (a, b), values in data_dict.items():
        for v in values:
            if not np.isnan(v):
                rows.append({factor_a_name: str(a), factor_b_name: str(b), 'value': v})
    
    df = pd.DataFrame(rows)
    
    if df.empty or df[factor_a_name].nunique() < 2 or df[factor_b_name].nunique() < 2:
        return {
            'factor_a_p': np.nan,
            'factor_b_p': np.nan,
            'interaction_p': np.nan,
            'anova_table': None,
            'error': 'データ不足: 2way ANOVAには各要因2水準以上必要',
        }
    
    formula = f'value ~ C({factor_a_name}) + C({factor_b_name}) + C({factor_a_name}):C({factor_b_name})'
    try:
        model = ols(formula, data=df).fit()
        anova_table = sm.stats.anova_lm(model, typ=2)
        
        return {
            'factor_a_p': anova_table.loc[f'C({factor_a_name})', 'PR(>F)'],
            'factor_b_p': anova_table.loc[f'C({factor_b_name})', 'PR(>F)'],
            'interaction_p': anova_table.loc[f'C({factor_a_name}):C({factor_b_name})', 'PR(>F)'],
            'anova_table': anova_table,
        }
    except Exception as e:
        return {
            'factor_a_p': np.nan,
            'factor_b_p': np.nan,
            'interaction_p': np.nan,
            'anova_table': None,
            'error': str(e),
        }


# ============================
# 集計と Fold change
# ============================

def summarize_groups(group_data, outlier_method='grubbs', alpha=0.05):
    """
    各群の統計量(平均、SD、SEM、外れ値情報)を集計する。
    
    Args:
        group_data: dict {group_name: [values, ...]}
        outlier_method: 'grubbs' or 'iqr' or 'none'
    
    Returns:
        pd.DataFrame: index=group_name, columns=[n_original, n_after, mean, sd, sem, removed]
    """
    rows = []
    for name, values in group_data.items():
        original = np.array(values, dtype=float)
        original = original[~np.isnan(original)]
        n_orig = len(original)
        
        if outlier_method == 'none':
            cleaned = original
            removed = []
        else:
            cleaned, removed = remove_outliers(original, method=outlier_method, alpha=alpha)
        
        n_clean = len(cleaned)
        if n_clean > 0:
            mean = np.mean(cleaned)
            sd = np.std(cleaned, ddof=1) if n_clean > 1 else 0.0
            sem = sd / np.sqrt(n_clean) if n_clean > 1 else 0.0
        else:
            mean = sd = sem = np.nan
        
        rows.append({
            'group': name,
            'n_original': n_orig,
            'n_after': n_clean,
            'mean': mean,
            'sd': sd,
            'sem': sem,
            'removed_values': [r[0] for r in removed],
            'cleaned_values': cleaned.tolist(),
        })
    
    return pd.DataFrame(rows).set_index('group')


def calculate_fold_change(summary_df, reference_group):
    """
    指定の基準群を1としたfold changeを計算。
    エラー伝播でSEM_foldも計算 (ratio of independent means の近似)。
    
    Args:
        summary_df: summarize_groupsの出力
        reference_group: 基準とする群名
    
    Returns:
        pd.DataFrame: 元のsummary + fold_change, fold_sem 列を追加
    """
    if reference_group not in summary_df.index:
        return summary_df
    
    ref_mean = summary_df.loc[reference_group, 'mean']
    ref_sem = summary_df.loc[reference_group, 'sem']
    
    df = summary_df.copy()
    df['fold_change'] = df['mean'] / ref_mean
    
    # 比のSEMの近似式 (ratio of two means with independent errors):
    # SEM(A/B) ≈ |A/B| * sqrt((SEM_A/A)^2 + (SEM_B/B)^2)
    fold_sem = []
    for grp in df.index:
        m = df.loc[grp, 'mean']
        s = df.loc[grp, 'sem']
        if m == 0 or ref_mean == 0:
            fold_sem.append(np.nan)
        else:
            fc = m / ref_mean
            rel_err = np.sqrt((s/m)**2 + (ref_sem/ref_mean)**2)
            fold_sem.append(abs(fc) * rel_err)
    df['fold_sem'] = fold_sem
    
    return df


# ============================
# メインの解析実行
# ============================

def run_full_analysis(group_data, comparisons, outlier_method='grubbs', alpha=0.05):
    """
    全解析パイプラインを実行。
    
    Args:
        group_data: dict {group_name: [values]}
        comparisons: list of dict, 例:
            [
                {'name': '仮説①', 'type': 'welch_t', 'base': 'siCtrl', 'target': 'siLSR'},
                {'name': '仮説②', 'type': 'dunnett', 'base': 'siLSR', 
                    'targets': ['siLSR+Fer-1 0.2', 'siLSR+Fer-1 0.5', 'siLSR+Fer-1 1.0']},
                {'name': '交互作用', 'type': 'two_way_anova', 
                    'factor_a': {'name': 'siRNA', 'mapping': {'siCtrl': 'Ctrl', 'siLSR': 'LSR', ...}},
                    'factor_b': {'name': 'drug_uM', 'mapping': {'siCtrl': 0, 'siCtrl+Fer-1 0.2': 0.2, ...}}
                },
            ]
    
    Returns:
        dict: {
            'summary_grubbs': DataFrame,
            'summary_iqr': DataFrame,
            'comparisons': [{name, type, results, ...}],
        }
    """
    # 外れ値除去2方式で集計
    summary_grubbs = summarize_groups(group_data, outlier_method='grubbs', alpha=alpha)
    summary_iqr = summarize_groups(group_data, outlier_method='iqr')
    
    # 比較ごとの検定実施
    comp_results = []
    for comp in comparisons:
        ctype = comp['type']
        result = {'name': comp['name'], 'type': ctype}
        
        if ctype == 'welch_t':
            base = comp['base']
            target = comp['target']
            base_data = summary_grubbs.loc[base, 'cleaned_values']
            target_data = summary_grubbs.loc[target, 'cleaned_values']
            t, p = welch_t_test(base_data, target_data)
            result['comparison'] = f'{base} vs {target}'
            result['t_stat'] = t
            result['p_value'] = p
        
        elif ctype == 'dunnett':
            base = comp['base']
            targets = comp['targets']
            base_data = summary_grubbs.loc[base, 'cleaned_values']
            target_data_list = [summary_grubbs.loc[t, 'cleaned_values'] for t in targets]
            
            # メイン: Dunnett
            dunnett_results = dunnett_test(base_data, target_data_list, targets)
            result['dunnett_main'] = dunnett_results
            
            # 補足: Welch t + Bonferroni補正
            welch_results = []
            for t_name, t_data in zip(targets, target_data_list):
                t_stat, p_raw = welch_t_test(base_data, t_data)
                p_bonf = min(p_raw * len(targets), 1.0) if not np.isnan(p_raw) else np.nan
                welch_results.append({
                    'name': t_name,
                    't_stat': t_stat,
                    'p_raw': p_raw,
                    'p_bonferroni': p_bonf,
                })
            result['welch_supplementary'] = welch_results
            result['comparison'] = f'{base} vs {", ".join(targets)}'
        
        elif ctype == 'two_way_anova':
            # factor_a, factor_b の mapping から data_dict を作成
            fa = comp['factor_a']
            fb = comp['factor_b']
            data_dict = {}
            for grp_name in group_data.keys():
                if grp_name in fa['mapping'] and grp_name in fb['mapping']:
                    a_val = fa['mapping'][grp_name]
                    b_val = fb['mapping'][grp_name]
                    key = (a_val, b_val)
                    if key not in data_dict:
                        data_dict[key] = []
                    data_dict[key].extend(summary_grubbs.loc[grp_name, 'cleaned_values'])
            
            anova_result = two_way_anova(data_dict, 
                factor_a_name=fa['name'], factor_b_name=fb['name'])
            result.update(anova_result)
        
        comp_results.append(result)
    
    return {
        'summary_grubbs': summary_grubbs,
        'summary_iqr': summary_iqr,
        'comparisons': comp_results,
    }


if __name__ == '__main__':
    # テストデータで動作確認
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
        {'name': '交互作用', 'type': 'two_way_anova',
         'factor_a': {'name': 'siRNA', 
            'mapping': {'siCtrl': 'Ctrl', 'siCtrl+Fer-1 0.2': 'Ctrl', 'siCtrl+Fer-1 0.5': 'Ctrl', 'siCtrl+Fer-1 1.0': 'Ctrl',
                        'siLSR': 'LSR', 'siLSR+Fer-1 0.2': 'LSR', 'siLSR+Fer-1 0.5': 'LSR', 'siLSR+Fer-1 1.0': 'LSR'}},
         'factor_b': {'name': 'Fer1_uM',
            'mapping': {'siCtrl': 0, 'siCtrl+Fer-1 0.2': 0.2, 'siCtrl+Fer-1 0.5': 0.5, 'siCtrl+Fer-1 1.0': 1.0,
                        'siLSR': 0, 'siLSR+Fer-1 0.2': 0.2, 'siLSR+Fer-1 0.5': 0.5, 'siLSR+Fer-1 1.0': 1.0}}},
    ]
    
    result = run_full_analysis(test_data, comparisons)
    
    print("=== Summary (Grubbs) ===")
    print(result['summary_grubbs'][['n_original', 'n_after', 'mean', 'sd', 'sem']].round(4))
    
    print("\n=== Fold change (Ctrl基準) ===")
    fc = calculate_fold_change(result['summary_grubbs'], 'siCtrl')
    print(fc[['mean', 'fold_change', 'fold_sem']].round(4))
    
    print("\n=== Comparisons ===")
    for c in result['comparisons']:
        print(f"\n--- {c['name']} ({c['type']}) ---")
        if c['type'] == 'welch_t':
            print(f"  {c['comparison']}: t={c['t_stat']:.3f}, p={c['p_value']:.4f}")
        elif c['type'] == 'dunnett':
            print(f"  {c['comparison']}")
            print("  Dunnett (main):")
            for d in c['dunnett_main']:
                print(f"    {d['name']}: t={d['t_stat']:.3f}, p={d['p_value']:.4f}")
            print("  Welch t (supplementary):")
            for w in c['welch_supplementary']:
                print(f"    {w['name']}: p_raw={w['p_raw']:.4f}, p_bonf={w['p_bonferroni']:.4f}")
        elif c['type'] == 'two_way_anova':
            print(f"  Interaction p: {c['interaction_p']:.4f}")
            print(f"  Factor A p: {c['factor_a_p']:.4f}")
            print(f"  Factor B p: {c['factor_b_p']:.4f}")
