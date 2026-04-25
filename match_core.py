#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
匹配引擎 v2.5 - 供 Web 服务调用
移除 GUI 文件选择，增加进度回调。
"""

import os
import time
import pandas as pd
import numpy as np
from collections import defaultdict
import warnings
from rapidfuzz import fuzz, process

warnings.filterwarnings('ignore')


# ===================== 相似度计算 =====================
def compute_similarity(str1, str2):
    if pd.isna(str1) or pd.isna(str2) or str1 == "" or str2 == "":
        return 0
    s1, s2 = str(str1).strip(), str(str2).strip()
    if s1 == s2:
        return 100
    return fuzz.WRatio(s1, s2)


# ===================== 解析输出配置（可选） =====================
def parse_output_config(mapping_path):
    try:
        xl = pd.ExcelFile(mapping_path)
        if '输出配置' not in xl.sheet_names:
            return None
        df_config = pd.read_excel(xl, sheet_name='输出配置', dtype=str)
        if '输出列名' not in df_config.columns:
            return None
        output_columns = []
        for _, row in df_config.iterrows():
            col_name = str(row['输出列名']).strip()
            if col_name and col_name != 'nan':
                output_columns.append(col_name)
        return output_columns if output_columns else None
    except Exception as e:
        print(f"读取输出配置失败: {e}")
        return None


# ===================== 映射表解析 =====================
def parse_mapping(mapping_path):
    try:
        df = pd.read_excel(mapping_path, dtype=str, sheet_name=0)
    except Exception as e:
        raise Exception(f"读取映射表失败: {e}")

    required_cols = {'原始数据', '匹配键', '优先级', 'OMC数据列'}
    missing = required_cols - set(df.columns)
    if missing:
        raise Exception(f"映射表缺少必要列: {missing}")

    similarity_fields = {'a': '产品', 'b': 'OMC产品'}
    if '相似度字段A' in df.columns:
        val_a = str(df.iloc[0].get('相似度字段A', '')).strip()
        if val_a and val_a != 'nan':
            similarity_fields['a'] = val_a
    if '相似度字段B' in df.columns:
        val_b = str(df.iloc[0].get('相似度字段B', '')).strip()
        if val_b and val_b != 'nan':
            similarity_fields['b'] = val_b

    threshold = 20
    if '相似度阈值' in df.columns:
        val_th = str(df.iloc[0].get('相似度阈值', '')).strip()
        if val_th and val_th != 'nan':
            try:
                threshold = int(float(val_th))
            except:
                print(f"相似度阈值解析失败，使用默认值 20")
    print(f"相似度比较字段: A='{similarity_fields['a']}', B='{similarity_fields['b']}', 阈值={threshold}")

    match_keys = {}
    for _, row in df.iterrows():
        src = str(row['原始数据']).strip()
        if not src:
            continue
        key_name = str(row['匹配键']).strip()
        if not key_name:
            continue
        priority_val = row['优先级']
        try:
            priority = int(priority_val) if pd.notna(priority_val) else 999
        except:
            priority = 999
        omc_col = str(row['OMC数据列']).strip()
        if not omc_col or omc_col == 'nan':
            omc_col = src

        if key_name not in match_keys:
            match_keys[key_name] = {'cols_a': [], 'cols_b': [], 'priority': priority}
        match_keys[key_name]['cols_a'].append(src)
        match_keys[key_name]['cols_b'].append(omc_col)

    if not match_keys:
        raise Exception("映射表中未定义任何有效的匹配键")
    return match_keys, similarity_fields, threshold


# ===================== 读取Excel（支持多工作表合并） =====================
def read_excel_merge_sheets(file_path):
    try:
        xl = pd.ExcelFile(file_path)
        sheet_names = xl.sheet_names
        print(f"  发现 {len(sheet_names)} 个工作表: {', '.join(sheet_names)}")
        all_dfs = []
        all_columns = set()
        for sheet in sheet_names:
            df = pd.read_excel(xl, sheet_name=sheet, dtype=str, na_filter=False)
            df = df.dropna(how='all')
            if not df.empty:
                all_dfs.append(df)
                all_columns.update(df.columns)
                print(f"    '{sheet}': {len(df)} 行")
            else:
                print(f"    '{sheet}': 空，跳过")
        if not all_dfs:
            raise Exception("所有工作表均无有效数据")
        for df in all_dfs:
            for col in all_columns:
                if col not in df.columns:
                    df[col] = None
        merged = pd.concat(all_dfs, ignore_index=True)
        print(f"  合并后总行数: {len(merged)}")
        return merged
    except Exception as e:
        raise Exception(f"读取Excel文件失败: {e}")


def read_excel_first_sheet(file_path):
    df = pd.read_excel(file_path, dtype=str, sheet_name=0, na_filter=False)
    df = df.dropna(how='all')
    print(f"  读取工作表: 共 {len(df)} 行")
    return df


# ===================== 高亮保存（供下载使用，返回路径） =====================
def save_with_highlight(df, out_path, threshold, similarity_col='similarity'):
    try:
        from openpyxl.styles import PatternFill
        with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Sheet1')
            workbook = writer.book
            worksheet = writer.sheets['Sheet1']
            sim_col_idx = None
            for col_idx, col_name in enumerate(df.columns, start=1):
                if col_name == similarity_col:
                    sim_col_idx = col_idx
                    break
            if sim_col_idx is None:
                print("  未找到相似度列，跳过高亮")
                return
            yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            for row_idx in range(2, len(df) + 2):
                cell = worksheet.cell(row=row_idx, column=sim_col_idx)
                val = cell.value
                try:
                    score = float(val) if val is not None else 0
                except:
                    score = 0
                if score < threshold:
                    for col_idx in range(1, len(df.columns) + 1):
                        worksheet.cell(row=row_idx, column=col_idx).fill = yellow_fill
            print(f"  已高亮相似度 < {threshold} 的行")
    except Exception as e:
        print(f"  高亮失败，但文件已保存: {e}")


# ===================== B表预分组 =====================
def build_b_groups(df_b, match_keys, sim_field_b):
    sim_b_processed = df_b[sim_field_b].fillna('').astype(str).str.strip().str.lower()
    for key_name, cfg in match_keys.items():
        cols = cfg['cols_b']
        key_series = df_b[cols[0]].fillna('').astype(str)
        for col in cols[1:]:
            key_series = key_series + '|' + df_b[col].fillna('').astype(str)
        key_series = key_series.str.replace(r'(\|)+', '|', regex=True).str.strip('|')
        df_b[f'__tmp_key_{key_name}'] = key_series
    b_groups = {}
    for key_name in match_keys:
        groups = defaultdict(list)
        tmp_col = f'__tmp_key_{key_name}'
        for idx, row in df_b.iterrows():
            key_val = row[tmp_col]
            if not key_val:
                continue
            groups[key_val].append((idx, sim_b_processed.iloc[idx]))
        b_groups[key_name] = dict(groups)
        print(f"    匹配键 '{key_name}': {len(b_groups[key_name])} 个唯一键值, 候选总数 {sum(len(v) for v in b_groups[key_name].values())}")
    return b_groups, df_b


# ===================== 单行匹配（达标即停策略） =====================
def match_single_row_no_cache(a_row_dict, a_sim_proc, match_keys_sorted, b_groups, threshold):
    best_sim = 0
    best_b_idx = -1
    best_key = ''
    for key_name, cfg in match_keys_sorted:
        tmp_col = f'__tmp_key_{key_name}'
        key_val = a_row_dict.get(tmp_col, '')
        if not key_val:
            continue
        candidates = b_groups.get(key_name, {}).get(key_val)
        if not candidates:
            continue
        choices = [c[1] for c in candidates]
        result = process.extractOne(a_sim_proc, choices, scorer=fuzz.WRatio)
        if result:
            score = result[1]
            idx_in_candidates = result[2]
            b_idx = candidates[idx_in_candidates][0]
            if score >= threshold:
                return score, b_idx, key_name
            if score > best_sim:
                best_sim = score
                best_b_idx = b_idx
                best_key = key_name
    return best_sim, best_b_idx, best_key


# ===================== 主匹配函数（接收路径 + 进度回调） =====================
def match_files(file_a, file_b, mapping_path, output_dir=None, progress_callback=None):
    """
    参数:
        file_a, file_b, mapping_path: 文件路径
        output_dir: 输出目录（默认与表A同目录）
        progress_callback: 函数(current, total)，用于报告进度
    返回:
        输出文件路径
    """
    print("\n开始匹配流程 (v2.5 Web版)")
    print("=" * 60)

    # 1. 解析映射表
    match_keys, sim_fields, threshold = parse_mapping(mapping_path)
    output_columns = parse_output_config(mapping_path)

    # 2. 读取文件
    print(f"\n读取表A: {file_a}")
    df_a = read_excel_merge_sheets(file_a)
    print(f"读取表B: {file_b}")
    df_b = read_excel_first_sheet(file_b)

    # 校验字段
    if sim_fields['a'] not in df_a.columns:
        raise Exception(f"表A缺失字段: {sim_fields['a']}")
    if sim_fields['b'] not in df_b.columns:
        raise Exception(f"表B缺失字段: {sim_fields['b']}")
    for key_name, cfg in match_keys.items():
        for col in cfg['cols_a']:
            if col not in df_a.columns:
                raise Exception(f"表A缺失列: {col}")
        for col in cfg['cols_b']:
            if col not in df_b.columns:
                raise Exception(f"表B缺失列: {col}")

    # 预处理 A 表相似度字段
    sim_a_processed = df_a[sim_fields['a']].fillna('').astype(str).str.strip().str.lower()

    # 为 A 表构建临时匹配键列
    for key_name, cfg in match_keys.items():
        cols = cfg['cols_a']
        key_series = df_a[cols[0]].fillna('').astype(str)
        for col in cols[1:]:
            key_series = key_series + '|' + df_a[col].fillna('').astype(str)
        key_series = key_series.str.replace(r'(\|)+', '|', regex=True).str.strip('|')
        df_a[f'__tmp_key_{key_name}'] = key_series

    # 构建 B 表分组索引
    print("\n构建B表分组...")
    b_groups, df_b = build_b_groups(df_b, match_keys, sim_fields['b'])

    sorted_keys = sorted(match_keys.items(), key=lambda x: x[1]['priority'])

    # 开始匹配
    total = len(df_a)
    a_rows = df_a.to_dict(orient='records')
    best_sim_list = [0] * total
    best_b_idx_list = [-1] * total
    best_key_list = [''] * total

    # 报告初始进度
    if progress_callback:
        progress_callback(0, total)

    t_start = time.time()
    for idx in range(total):
        sim, b_idx, key = match_single_row_no_cache(
            a_rows[idx], sim_a_processed.iloc[idx], sorted_keys, b_groups, threshold
        )
        best_sim_list[idx] = sim
        if b_idx >= 0:
            best_b_idx_list[idx] = b_idx
            best_key_list[idx] = key

        # 每处理 100 行报告一次进度（或最后一行）
        if progress_callback and (idx % 100 == 0 or idx == total - 1):
            progress_callback(idx + 1, total)

    print(f"匹配完成: {total} 行, 耗时 {time.time()-t_start:.1f}s")

    # 删除临时列
    for key_name in match_keys:
        df_a.drop(columns=[f'__tmp_key_{key_name}'], inplace=True, errors='ignore')

    # 构建输出 DataFrame
    if output_columns is None:
        a_cols = [col for col in df_a.columns if not col.startswith('__tmp_key_')]
        b_cols = [col for col in df_b.columns if not col.startswith('__tmp_key_')]
        output_columns = a_cols + b_cols + ['similarity', '匹配来源键']
        seen = set()
        unique = []
        for col in output_columns:
            if col not in seen:
                seen.add(col)
                unique.append(col)
        output_columns = unique

    result_data = {col: [] for col in output_columns}
    b_rows_dict = df_b.to_dict(orient='records')
    for idx in range(total):
        a_row = a_rows[idx]
        b_idx = best_b_idx_list[idx]
        sim = best_sim_list[idx]
        key_source = best_key_list[idx]
        b_row = b_rows_dict[b_idx] if b_idx >= 0 else {}
        for col in output_columns:
            if col == 'similarity':
                result_data[col].append(sim)
            elif col == '匹配来源键':
                result_data[col].append(key_source)
            elif col in b_row:
                result_data[col].append(b_row[col])
            elif col in a_row:
                result_data[col].append(a_row[col])
            else:
                result_data[col].append('')

    result_df = pd.DataFrame(result_data)

    # 保存结果
    if output_dir is None:
        output_dir = os.path.dirname(file_a) or '.'
    os.makedirs(output_dir, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(file_a))[0]
    out_path = os.path.join(output_dir, f"{base_name}_匹配结果.xlsx")
    save_with_highlight(result_df, out_path, threshold)
    print(f"结果已保存至: {out_path}")
    return out_path