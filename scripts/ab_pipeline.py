#!/usr/bin/env python3
"""
AB档询单Skill - 核心处理流程
支持两种模式：
  全流程: python ab_pipeline.py <输入表-1.xlsx> <输入表-2.csv> <输入表-3.xlsx> [输出目录]
  Phase2: python ab_pipeline.py --phase2 <输出表-5.xlsx> <输入表-3.xlsx> [输出目录]
"""
import sys
import os
from datetime import datetime
import pandas as pd
import numpy as np


def load_input_table1(filepath):
    df = pd.read_excel(filepath, dtype={'商品id': str, '内容id': str})
    df.columns = [c.strip() for c in df.columns]
    numeric_cols = ['动销达人数', '支付GMV(含国补)', '支付GMV(含国补)的环比增长率',
                    '稿均GMV', '总退货退款率(GMV)', 'T+7结算率(含国补)']
    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')
    return df


def load_input_table2(filepath):
    df = pd.read_csv(filepath, dtype=str)
    ids = df.iloc[:, 0].dropna().str.strip()
    ids = ids[ids != '']
    return set(ids.tolist())


def step1_filter_output1(df):
    mask = (df['动销达人数'] >= 5) & (df['支付GMV(含国补)'] >= 35000)
    is_fushi = df['行业大类名称'] == '服饰内衣'
    fushi_mask = is_fushi & (df['总退货退款率(GMV)'] <= 0.30) & (df['T+7结算率(含国补)'] >= 0.35)
    other_mask = (~is_fushi) & (df['总退货退款率(GMV)'] <= 0.20) & (df['T+7结算率(含国补)'] >= 0.60)
    mask = mask & (fushi_mask | other_mask)
    return df[mask].copy()


def step1_filter_c1(df):
    mask = (df['动销达人数'] >= 5) & (df['支付GMV(含国补)'] >= 35000)
    is_fushi = df['行业大类名称'] == '服饰内衣'
    fushi_mask = is_fushi & (df['T+7结算率(含国补)'] >= 0.35)
    other_mask = (~is_fushi) & (df['T+7结算率(含国补)'] >= 0.60)
    mask = mask & (fushi_mask | other_mask)
    mask = mask & (df['动销达人数'] >= 73) & (df['稿均GMV'] >= 1300) & (df['支付GMV(含国补)的环比增长率'] >= 0)
    result = df[mask].copy()
    result['A/B/C'] = 'C1'
    return result


def step2_classify(output1):
    df = output1.copy()
    df['A/B/C'] = ''
    a_mask = (df['动销达人数'] >= 150) & (df['稿均GMV'] >= 2000) & (df['支付GMV(含国补)的环比增长率'] >= 0.10)
    df.loc[a_mask, 'A/B/C'] = 'A'
    b_mask = (~a_mask) & (df['动销达人数'] >= 73) & (df['稿均GMV'] >= 1300) & (df['支付GMV(含国补)的环比增长率'] >= 0)
    df.loc[b_mask, 'A/B/C'] = 'B'
    c2_mask = (df['动销达人数'] >= 73) & (df['稿均GMV'] >= 1300) & (df['支付GMV(含国补)的环比增长率'] < 0)
    df.loc[c2_mask, 'A/B/C'] = 'C2'
    return df


def run_pipeline(input1_path, input2_path, output_dir, date_str=None):
    """Phase 1: 筛选、分级、去重、补量"""
    if date_str is None:
        date_str = datetime.now().strftime('%Y-%m-%d')

    print("=" * 60)
    print(f"AB档询单 Phase 1 - {date_str}")
    print("=" * 60)

    df = load_input_table1(input1_path)
    dedup_ids = load_input_table2(input2_path)
    print(f"  输入表-1: {len(df)} 行")
    print(f"  输入表-2: {len(dedup_ids)} 个去重ID")

    # 第一步就去重，后续全流程不再需要去重检查
    before_dedup = len(df)
    df = df[~df['商品id'].astype(str).isin(dedup_ids)].copy()
    print(f"  去重后: {len(df)} 行 (剔除 {before_dedup - len(df)} 条)")

    # Step 1
    print("\n[第一步] 筛选输出表-1 和 中间表-1(C1)")
    output1 = step1_filter_output1(df)
    middle1 = step1_filter_c1(df)
    print(f"  输出表-1（入池商品）: {len(output1)} 行")
    print(f"  中间表-1（C1）: {len(middle1)} 行")
    out1_path = os.path.join(output_dir, f'{date_str}-入池商品.xlsx')
    output1.to_excel(out1_path, index=False)

    # Step 2
    print("\n[第二步] A/B/C分级")
    output1_classified = step2_classify(output1)
    a_count = (output1_classified['A/B/C'] == 'A').sum()
    b_count = (output1_classified['A/B/C'] == 'B').sum()
    c2_count = (output1_classified['A/B/C'] == 'C2').sum()
    print(f"  A: {a_count}, B: {b_count}, C2: {c2_count}")

    ab_data = output1_classified[output1_classified['A/B/C'].isin(['A', 'B'])].copy()
    out2_path = os.path.join(output_dir, f'{date_str}-AB商品未去重.xlsx')
    ab_data.to_excel(out2_path, index=False)

    c2_data = output1_classified[output1_classified['A/B/C'] == 'C2'].copy()
    output3 = pd.concat([middle1, c2_data], ignore_index=True)
    out3_path = os.path.join(output_dir, f'{date_str}-C商品未去重.xlsx')
    output3.to_excel(out3_path, index=False)
    print(f"  输出表-2（AB未去重）: {len(ab_data)} 行")
    print(f"  输出表-3（C未去重）: {len(output3)} 行")

    # Step 3: AB已去重（已在第一步去重，此处直接输出）
    print("\n[第三步] AB商品已去重")
    output4 = ab_data.copy()
    out4_path = os.path.join(output_dir, f'{date_str}-AB商品已去重.xlsx')
    output4.to_excel(out4_path, index=False)
    print(f"  输出表-4（AB已去重）: {len(output4)} 行")

    # Step 4 & 5: 补量
    print("\n[第四步] C商品数量判断")
    c_count = len(output3)
    print(f"  输出表-3 数据条数: {c_count}")

    df_cls = output1_classified.copy()
    already_selected = df_cls[df_cls['A/B/C'].isin(['A', 'B'])].copy()
    candidate_pool = df_cls[~df_cls['A/B/C'].isin(['A', 'B'])].copy()

    current_ab = already_selected.copy()
    cnt = len(current_ab)

    supplements_report = {}

    if cnt < 1000 and c_count > 0:
        print("\n[第五步] 进入补量流程")
        print(f"  A+B 数量: {cnt}")

        # 补1
        if cnt < 1000:
            bu1_mask = (
                (candidate_pool['动销达人数'] >= 73) &
                (candidate_pool['稿均GMV'] >= 1000) &
                (candidate_pool['稿均GMV'] < 1300) &
                (candidate_pool['支付GMV(含国补)的环比增长率'] >= 0)
            )
            bu1 = candidate_pool[bu1_mask].copy()
            bu1['A/B/C'] = '补1'
            current_ab = pd.concat([current_ab, bu1], ignore_index=True)
            candidate_pool = candidate_pool[~bu1_mask]
            cnt = len(current_ab)
            supplements_report['补1'] = len(bu1)
            print(f"  补1 新增 {len(bu1)} 条, 总数: {cnt}")

        # 补2
        if cnt < 1000:
            bu2_mask = (
                (candidate_pool['动销达人数'] >= 73) &
                (candidate_pool['稿均GMV'] >= 800) &
                (candidate_pool['稿均GMV'] < 1000) &
                (candidate_pool['支付GMV(含国补)的环比增长率'] >= 0)
            )
            bu2 = candidate_pool[bu2_mask].copy()
            bu2['A/B/C'] = '补2'
            current_ab = pd.concat([current_ab, bu2], ignore_index=True)
            candidate_pool = candidate_pool[~bu2_mask]
            cnt = len(current_ab)
            supplements_report['补2'] = len(bu2)
            print(f"  补2 新增 {len(bu2)} 条, 总数: {cnt}")

        # 补3
        if cnt < 1000:
            bu3_mask = (
                (candidate_pool['动销达人数'] >= 50) &
                (candidate_pool['动销达人数'] < 73) &
                (candidate_pool['稿均GMV'] >= 800) &
                (candidate_pool['支付GMV(含国补)的环比增长率'] >= 0)
            )
            bu3 = candidate_pool[bu3_mask].copy()
            bu3['A/B/C'] = '补3'
            current_ab = pd.concat([current_ab, bu3], ignore_index=True)
            candidate_pool = candidate_pool[~bu3_mask]
            cnt = len(current_ab)
            supplements_report['补3'] = len(bu3)
            print(f"  补3 新增 {len(bu3)} 条, 总数: {cnt}")

        # 补C1
        if cnt < 1000:
            c1_data = middle1.copy()
            existing_ids = set(current_ab['商品id'].astype(str))
            c1_data = c1_data[~c1_data['商品id'].astype(str).isin(existing_ids)]
            c1_data = c1_data.sort_values('总退货退款率(GMV)', ascending=True)
            bc1 = c1_data.head(50).copy()
            bc1['A/B/C'] = '补C1'
            current_ab = pd.concat([current_ab, bc1], ignore_index=True)
            cnt = len(current_ab)
            supplements_report['补C1'] = len(bc1)
            print(f"  补C1 新增 {len(bc1)} 条, 总数: {cnt}")

        # 补C2
        if cnt < 1000:
            c2_from_cls = df_cls[df_cls['A/B/C'] == 'C2'].copy()
            existing_ids = set(current_ab['商品id'].astype(str))
            c2_from_cls = c2_from_cls[~c2_from_cls['商品id'].astype(str).isin(existing_ids)]
            c2_from_cls = c2_from_cls.sort_values('支付GMV(含国补)的环比增长率', ascending=False)
            bc2 = c2_from_cls.head(50).copy()
            bc2['A/B/C'] = '补C2'
            current_ab = pd.concat([current_ab, bc2], ignore_index=True)
            cnt = len(current_ab)
            supplements_report['补C2'] = len(bc2)
            print(f"  补C2 新增 {len(bc2)} 条, 总数: {cnt}")

    else:
        print("  C商品充足或无需补量")

    # 输出表-5
    print("\n[最终输出]")
    output5 = current_ab.copy()
    out5_path = os.path.join(output_dir, f'{date_str}-询单商品未分拣.xlsx')
    output5.to_excel(out5_path, index=False)
    print(f"  输出表-5（询单商品未分拣）: {len(output5)} 行 → {out5_path}")

    if 'A/B/C' in output5.columns:
        print("  各级别分布:")
        for label in ['A', 'B', '补1', '补2', '补3', '补C1', '补C2']:
            count = (output5['A/B/C'] == label).sum()
            if count > 0:
                print(f"    {label}: {count}")

    print()
    return {
        'out1': out1_path, 'out2': out2_path, 'out3': out3_path,
        'out4': out4_path, 'out5': out5_path,
        'a_count': a_count, 'b_count': b_count, 'c2_count': c2_count,
        'c_total': c_count, 'final_count': len(output5),
        'supplements': supplements_report
    }


# ========== Phase 2: 佣金匹配与社群垂类分拣 ==========

SHEQUN_MAPPING = [
    ('服饰内衣', lambda cat2: cat2 == '男装', '男装'),
    ('服饰内衣', lambda cat2: cat2 == '童装', '童装童鞋'),
    ('鞋靴箱包', lambda cat2: cat2 == '童鞋', '童装童鞋'),
    ('母婴宠物', lambda cat2: cat2 == '母婴用品', '童装童鞋'),
    ('服饰内衣', lambda cat2: cat2 not in ['男装', '童装'], '女装'),
    ('美妆', None, '美妆'),
    ('生鲜', None, '美食'),
    ('滋补保健', None, '美食'),
    ('食品饮料', None, '美食'),
    ('运动户外', None, '运动户外'),
    ('鞋靴箱包', None, '鞋包服配'),
    ('智能家居', None, '家居生活'),
    ('个护家清', None, '生活日常'),
    ('医疗健康', None, '医疗健康'),
    ('图书教育', None, '知识文化'),
    ('3C数码家电', None, '科技'),
    ('母婴宠物', None, '生活日常'),
]

TARGET_TRACKS = ['A1-服饰美奢', 'A2-生活日百', 'A3-耐用消费', 'B1-女装', 'B2-时尚综合']


def map_shequn_chuilei(row):
    industry = str(row['行业大类名称']).strip()
    sub_cat = str(row['二级类目名称(标准类目)']).strip()
    for ind_keyword, condition, chuilei in SHEQUN_MAPPING:
        if ind_keyword in industry:
            if condition is None or condition(sub_cat):
                return chuilei
    return '生活日常'


def _map_shequn_generic(row):
    industry = str(row.get('行业大类名称', row.get('行业大类', ''))).strip()
    sub_cat = str(row.get('二级类目名称(标准类目)', row.get('二级类目', ''))).strip()
    for ind_keyword, condition, chuilei in SHEQUN_MAPPING:
        if ind_keyword in industry:
            if condition is None or condition(sub_cat):
                return chuilei
    return '生活日常'


def run_phase2(output5_path, input3_path, output_dir, date_str=None):
    if date_str is None:
        date_str = datetime.now().strftime('%Y-%m-%d')

    print("=" * 60)
    print(f"AB档询单 Phase 2 - {date_str}")
    print("=" * 60)

    out5 = pd.read_excel(output5_path, dtype={'商品id': str})
    in3 = pd.read_excel(input3_path, dtype={'商品ID': str})
    in3.columns = [c.strip() for c in in3.columns]

    print(f"  输出表-5: {len(out5)} 行")
    print(f"  输入表-3: {len(in3)} 行")

    # 匹配
    print("\n[第一步] 通过商品id匹配")
    merged = out5.merge(
        in3[['商品ID', '店铺id', '店铺名称', '全部or普通佣金率', '近30天支付订单量']],
        left_on='商品id', right_on='商品ID', how='left'
    )
    merged = merged.drop_duplicates(subset='商品id', keep='first')
    unmatched = merged['全部or普通佣金率'].isna().sum()
    if unmatched > 0:
        print(f"  未匹配到佣金数据: {unmatched} 条")

    # 佣金筛选
    print("\n[第二步] 按佣金率筛选")
    has_commission = merged['全部or普通佣金率'].notna()
    commission_ok = merged['全部or普通佣金率'] >= 5
    middle3 = merged[has_commission & commission_ok].copy()
    removed = len(merged) - len(middle3)
    print(f"  剔除 {removed} 条（佣金率<5或为空）")
    print(f"  中间表-3: {len(middle3)} 行")

    # 社群垂类映射
    print("\n[第三步] 映射社群垂类")
    middle3['映射社群垂类'] = middle3.apply(map_shequn_chuilei, axis=1)
    ab_mask = middle3['A/B/C'].isin(['A', 'B'])
    ab_top3_idx = middle3[ab_mask].nlargest(3, '支付GMV(含国补)').index
    middle3.loc[ab_top3_idx, '映射社群垂类'] = '娱乐休闲'
    middle4 = middle3.copy()
    chuilei_dist = middle4['映射社群垂类'].value_counts().to_dict()
    print(f"  中间表-4: {len(middle4)} 行")
    print(f"  社群垂类分布: {chuilei_dist}")

    # 分表
    print("\n[第四步] 按行业小二分表")

    out6_cols = {
        '商品id': '商品id', '商品名称': '商品名称', '店铺名称': '店铺名称',
        '店铺id': '店铺id', '行业大类名称': '行业大类',
        '二级类目名称(标准类目)': '二级类目', '二级子赛道': '二级子赛道',
        '行业小二姓名': '行业小二', '近30天支付订单量': '近30天销量',
        '全部or普通佣金率': '佣金率（%）', '映射社群垂类': '映射社群垂类',
    }
    out7_cols = {
        '商品id': '商品id', '商品名称': '商品名称', '店铺名称': '店铺名称',
        '行业大类名称': '行业大类', '二级类目名称(标准类目)': '二级类目',
        '二级子赛道': '二级子赛道', '行业小二姓名': '行业小二',
        '近30天支付订单量': '近30天销量', '全部or普通佣金率': '佣金率（%）',
        '映射社群垂类': '映射社群垂类', 'A/B/C': 'A/B/C',
    }

    def build_output(df, col_map):
        result = df[list(col_map.keys())].copy()
        result.columns = list(col_map.values())
        return result

    self_service = middle4[middle4['行业小二姓名'] == '自助中心小二']
    out6 = build_output(self_service, out6_cols)
    out6_path = os.path.join(output_dir, f'{date_str}-询单自助中心.xlsx')
    out6.to_excel(out6_path, index=False)
    print(f"  自助中心: {len(out6)} 行 → {out6_path}")

    bpo = middle4[middle4['行业小二姓名'] != '自助中心小二']
    out7 = build_output(bpo, out7_cols)
    out7_path = os.path.join(output_dir, f'{date_str}-询单bpo.xlsx')
    out7.to_excel(out7_path, index=False)
    print(f"  BPO: {len(out7)} 行 → {out7_path}")

    print()
    return {
        'out6': out6_path, 'out7': out7_path,
        'self_service_count': len(out6), 'bpo_count': len(out7),
        'matched': len(merged), 'removed': removed,
        'chuilei_dist': chuilei_dist
    }


def run_subtrack_split(bpo_path, c_path, orig_path, commission_path, output_dir, date_str=None):
    """Phase 3: 分赛道补充与输出"""
    if date_str is None:
        date_str = datetime.now().strftime('%Y-%m-%d')

    print("=" * 60)
    print(f"AB档询单 Phase 3 - 分赛道补充 - {date_str}")
    print("=" * 60)

    bpo = pd.read_excel(bpo_path, dtype={'商品id': str, '店铺id': str})
    c_pool = pd.read_excel(c_path, dtype={'商品id': str, '内容id': str})
    c_pool.columns = [c.strip() for c in c_pool.columns]
    orig = pd.read_excel(orig_path, dtype={'商品id': str, '内容id': str})
    orig.columns = [c.strip() for c in orig.columns]
    commission = pd.read_excel(commission_path, dtype={'商品ID': str})
    commission.columns = [c.strip() for c in commission.columns]

    commission['全部or普通佣金率'] = pd.to_numeric(commission['全部or普通佣金率'], errors='coerce')

    for col in ['支付GMV(含国补)', '支付GMV(含国补)的环比增长率', '稿均GMV', '总退货退款率(GMV)', 'T+7结算率(含国补)', '动销达人数']:
        if col in c_pool.columns:
            c_pool[col] = pd.to_numeric(c_pool[col], errors='coerce')
        if col in orig.columns:
            orig[col] = pd.to_numeric(orig[col], errors='coerce')

    print(f"  BPO: {len(bpo)} 行, C池: {len(c_pool)} 行, 原始表: {len(orig)} 行, 佣金表: {len(commission)} 行")

    comm_cols = ['商品ID', '店铺id', '店铺名称', '全部or普通佣金率', '近30天支付订单量']

    c_with_comm = c_pool.merge(commission[comm_cols], left_on='商品id', right_on='商品ID', how='inner')
    c_with_comm = c_with_comm.drop_duplicates(subset='商品id', keep='first')
    c_with_comm = c_with_comm[c_with_comm['全部or普通佣金率'] >= 5].copy()

    orig_with_comm = orig.merge(commission[comm_cols], left_on='商品id', right_on='商品ID', how='inner')
    orig_with_comm = orig_with_comm.drop_duplicates(subset='商品id', keep='first')
    orig_with_comm = orig_with_comm[orig_with_comm['全部or普通佣金率'] >= 5].copy()

    all_sheets = {}
    used_ids = set()
    track_report = {}

    for track in TARGET_TRACKS:
        print(f"\n  {track}:", end=' ')

        track_bpo = bpo[bpo['二级子赛道'] == track].copy()
        current_count = len(track_bpo)

        if current_count >= 100:
            print(f"BPO {current_count}条 ✓")
            used_ids.update(track_bpo['商品id'].astype(str))
            all_sheets[track] = track_bpo
            track_report[track] = {'bpo': current_count, 'supp_c1': 0, 'supp_c2': 0, 'supp_fallback': 0, 'final': current_count}
            continue

        needed = 100 - current_count
        existing_ids = set(track_bpo['商品id'].astype(str)) | used_ids

        c_track = c_with_comm[
            (c_with_comm['二级子赛道'] == track) &
            (~c_with_comm['商品id'].astype(str).isin(existing_ids))
        ].copy()

        c1 = c_track[c_track['A/B/C'] == 'C1'].sort_values('总退货退款率(GMV)', ascending=True)
        c2 = c_track[c_track['A/B/C'] == 'C2'].sort_values('支付GMV(含国补)的环比增长率', ascending=False)

        supplement_list = []
        c1_idx, c2_idx = 0, 0
        while len(supplement_list) < needed and (c1_idx < len(c1) or c2_idx < len(c2)):
            if c1_idx < len(c1) and len(supplement_list) < needed:
                supplement_list.append(('C1', c1.iloc[c1_idx])); c1_idx += 1
            if c2_idx < len(c2) and len(supplement_list) < needed:
                supplement_list.append(('C2', c2.iloc[c2_idx])); c2_idx += 1

        fall_take = 0
        if len(supplement_list) < needed:
            remaining = needed - len(supplement_list)
            for _, row in supplement_list:
                used_ids.add(str(row['商品id']))
            existing_ids_now = existing_ids | used_ids

            fallback = orig_with_comm[
                (orig_with_comm['二级子赛道'] == track) &
                (~orig_with_comm['商品id'].astype(str).isin(existing_ids_now))
            ].copy()
            fallback['_quality'] = fallback['动销达人数'].fillna(0) * fallback['稿均GMV'].fillna(0)
            fallback = fallback.sort_values('_quality', ascending=False)
            fall_take = min(remaining, len(fallback))
            for i in range(fall_take):
                supplement_list.append(('原池', fallback.iloc[i]))

        if supplement_list:
            supp_rows = [r for _, r in supplement_list]
            supp_df = pd.DataFrame(supp_rows)
            supp_df['映射社群垂类'] = supp_df.apply(_map_shequn_generic, axis=1)

            supp_out = pd.DataFrame({
                '商品id': supp_df['商品id'],
                '商品名称': supp_df['商品名称'],
                '店铺名称': supp_df['店铺名称'],
                '行业大类': supp_df['行业大类名称'],
                '二级类目': supp_df['二级类目名称(标准类目)'],
                '二级子赛道': supp_df['二级子赛道'],
                '行业小二': supp_df['行业小二姓名'],
                '近30天销量': supp_df['近30天支付订单量'],
                '佣金率（%）': supp_df['全部or普通佣金率'],
                '映射社群垂类': supp_df['映射社群垂类'],
                'A/B/C': supp_df.get('A/B/C', ''),
            })

            combined = pd.concat([track_bpo, supp_out], ignore_index=True)
            for rid in supp_out['商品id'].astype(str):
                used_ids.add(rid)
        else:
            combined = track_bpo

        used_ids.update(track_bpo['商品id'].astype(str))
        final_count = len(combined)
        status = "✓" if final_count >= 100 else f"⚠ 差{100-final_count}"
        print(f"{current_count}→{final_count}条 (C1:{c1_idx} C2:{c2_idx} 原池:{fall_take}) {status}")
        all_sheets[track] = combined
        track_report[track] = {'bpo': current_count, 'supp_c1': c1_idx, 'supp_c2': c2_idx, 'supp_fallback': fall_take, 'final': final_count}

    out_path = os.path.join(output_dir, f'{date_str}-分赛道最终表格.xlsx')
    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
        for track in TARGET_TRACKS:
            if track in all_sheets and len(all_sheets[track]) > 0:
                sheet_name = track.replace('-', '_')
                all_sheets[track].to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"\n  分赛道最终表格: {out_path}")
    return {'out': out_path, 'report': track_report}


def run_phase4_enrichment(self_service_path, subtrack_path, product_info_path, coupon_csv_path, output_dir, date_str=None):
    """Phase 4: 后处理 - 补充商品信息字段（三级类目、四级类目、品牌、店铺id、是否有券）+ ID汇总"""
    if date_str is None:
        date_str = datetime.now().strftime('%Y-%m-%d')

    print("=" * 60)
    print(f"AB档询单 Phase 4 - 商品信息补充 - {date_str}")
    print("=" * 60)

    # 加载商品信息源
    src = pd.read_excel(product_info_path, dtype={'商品ID': str})
    src = src.drop_duplicates(subset='商品ID', keep='first')
    cat_lookup = src.set_index('商品ID')[['三级类目名称', '四级类目名称']]
    cat_lookup.columns = ['三级类目', '四级类目']
    brand_lookup = src.set_index('商品ID')['标准品牌名称'] if '标准品牌名称' in src.columns else None
    shop_lookup = src.set_index('商品ID')['店铺ID'] if '店铺ID' in src.columns else None

    # 加载有券ID
    coupon_ids = set()
    if coupon_csv_path and os.path.exists(coupon_csv_path):
        coupon_ids = set(pd.read_csv(coupon_csv_path, header=None, dtype=str)
                         .iloc[:, 0].str.strip().str.strip('"'))
    print(f"  商品信息源: {len(src)} 条, 有券ID: {len(coupon_ids)} 个")

    def enrich(df):
        for c in ['三级类目', '四级类目', '标准品牌名称', '店铺id', '是否有券']:
            df = df.drop(columns=[c], errors='ignore')
        idx = list(df.columns).index('二级类目') + 1
        df = df.merge(cat_lookup, left_on='商品id', right_index=True, how='left')
        if brand_lookup is not None:
            df['标准品牌名称'] = df['商品id'].map(brand_lookup)
        if shop_lookup is not None:
            if '店铺id' not in df.columns:
                col_idx = list(df.columns).index('店铺名称') + 1
                df['店铺id'] = df['商品id'].map(shop_lookup)
                df = df[list(df.columns[:col_idx]) + ['店铺id'] + [c for c in df.columns[col_idx:] if c != '店铺id']]
        if coupon_ids:
            df['是否有券'] = df['商品id'].astype(str).str.strip().isin(coupon_ids).map({True: '是', False: '否'})
        new_cols = list(df.columns[:idx]) + ['三级类目', '四级类目'] + [c for c in df.columns[idx:] if c not in ('三级类目', '四级类目')]
        return df[new_cols]

    # 自助中心
    print("\n[第一步] 补充自助中心")
    df_self = pd.read_excel(self_service_path, dtype={'商品id': str})
    cat_m_before = df_self['商品id'].isin(cat_lookup.index).sum()
    df_self = enrich(df_self)
    df_self.to_excel(self_service_path, index=False)
    coupon_hit = (df_self['是否有券'] == '是').sum() if '是否有券' in df_self.columns else 0
    print(f"  自助中心: {len(df_self)}行, 类目匹配{df_self['三级类目'].notna().sum()}, 有券{coupon_hit}, 品牌{df_self['标准品牌名称'].notna().sum() if '标准品牌名称' in df_self.columns else 'N/A'}")

    # 分赛道
    print("\n[第二步] 补充分赛道")
    sheets = pd.read_excel(subtrack_path, sheet_name=None, dtype={'商品id': str})
    all_ids = set()
    with pd.ExcelWriter(subtrack_path, engine='openpyxl') as writer:
        for sname, df in sheets.items():
            all_ids.update(df['商品id'].dropna().astype(str).str.strip())
            df = enrich(df)
            df.to_excel(writer, sheet_name=sname, index=False)
    total = sum(len(d) for d in sheets.values())
    print(f"  分赛道: {total}行")

    # 汇总
    print("\n[第三步] 生成商品ID汇总")
    all_ids.update(df_self['商品id'].dropna().astype(str).str.strip())
    summary = pd.DataFrame(sorted(all_ids), columns=['商品id'])
    summary_path = os.path.join(output_dir, f'{date_str}-最终商品id汇总.xlsx')
    summary.to_excel(summary_path, index=False)
    print(f"  最终商品id汇总: {len(summary)} 条 → {summary_path}")

    print()
    return {'summary': summary_path, 'total_ids': len(summary)}


def run_full_pipeline(input1_path, input2_path, input3_path, output_dir, date_str=None, enrich_info_path=None, enrich_coupon_path=None):
    """完整三阶段流程：Phase1 → Phase2 → Phase3"""
    if date_str is None:
        date_str = datetime.now().strftime('%Y-%m-%d')

    print("=" * 70)
    print(f"  AB档询单全流程 - {date_str}")
    print("=" * 70)

    # Phase 1
    p1 = run_pipeline(input1_path, input2_path, output_dir, date_str)

    # Phase 2
    p2 = run_phase2(p1['out5'], input3_path, output_dir, date_str)

    # Phase 3
    p3 = run_subtrack_split(p2['out7'], p1['out3'], input1_path, input3_path, output_dir, date_str)

    # Phase 4 (optional): 商品信息补充
    p4 = None
    if enrich_info_path:
        p4 = run_phase4_enrichment(p2['out6'], p3['out'], enrich_info_path,
                                   enrich_coupon_path, output_dir, date_str)

    # 汇总报告
    print("\n" + "=" * 70)
    print("  全流程完成 - 汇总报告")
    print("=" * 70)

    print(f"\n  Phase 1 - 商品分级:")
    print(f"    输入: {__import__('pandas').read_excel(input1_path).__len__()} 行")
    print(f"    A: {p1['a_count']}, B: {p1['b_count']}, C2: {p1['c2_count']}, C1: {p1['c_total'] - p1['c2_count']}")
    if p1['supplements']:
        print(f"    补量: {p1['supplements']}")
    print(f"    输出表-5: {p1['final_count']} 条")

    print(f"\n  Phase 2 - 佣金匹配:")
    print(f"    匹配: {p2['matched']} 条, 剔除(佣金<5): {p2['removed']} 条")
    print(f"    自助中心: {p2['self_service_count']} 条, BPO: {p2['bpo_count']} 条")
    print(f"    社群垂类: {p2['chuilei_dist']}")

    print(f"\n  Phase 3 - 分赛道:")
    for track in TARGET_TRACKS:
        r = p3['report'].get(track, {})
        final = r.get('final', 0)
        status = "✓" if final >= 100 else f"⚠"
        print(f"    {track}: {r.get('bpo',0)}→{final}条 (C1:{r.get('supp_c1',0)} C2:{r.get('supp_c2',0)} 原池:{r.get('supp_fallback',0)}) {status}")

    print(f"\n  输出文件:")
    for k, v in p1.items():
        if k.startswith('out') and os.path.exists(v):
            print(f"    {os.path.basename(v)}")
    for k, v in p2.items():
        if k.startswith('out') and os.path.exists(v):
            print(f"    {os.path.basename(v)}")
    print(f"    {os.path.basename(p3['out'])}")
    if p4:
        print(f"    {os.path.basename(p4['summary'])}")

    return {'p1': p1, 'p2': p2, 'p3': p3, 'p4': p4}


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print("用法:")
        print("  全流程: python ab_pipeline.py <输入表-1.xlsx> <输入表-2.csv> <输入表-3.xlsx> [输出目录] [--enrich <商品信息.xlsx> <券.csv>]")
        print("  Phase2: python ab_pipeline.py --phase2 <输出表-5.xlsx> <输入表-3.xlsx> [输出目录]")
        sys.exit(1)

    if sys.argv[1] == '--phase2':
        if len(sys.argv) < 4:
            print("Phase 2 需要: --phase2 <输出表-5.xlsx> <输入表-3.xlsx> [输出目录]")
            sys.exit(1)
        run_phase2(sys.argv[2], sys.argv[3],
                   sys.argv[4] if len(sys.argv) > 4 else os.path.dirname(sys.argv[2]) or '.')
    elif len(sys.argv) >= 4 and not sys.argv[1].startswith('--'):
        input1 = sys.argv[1]
        input2 = sys.argv[2]
        input3 = sys.argv[3]
        output = sys.argv[4] if len(sys.argv) > 4 and not sys.argv[4].startswith('--') else os.path.dirname(input1) or '.'
        # 解析 --enrich 可选参数
        enrich_info = None
        enrich_coupon = None
        for i, arg in enumerate(sys.argv):
            if arg == '--enrich' and i + 2 < len(sys.argv):
                enrich_info = sys.argv[i + 1]
                enrich_coupon = sys.argv[i + 2] if not sys.argv[i + 2].startswith('--') else None
        run_full_pipeline(input1, input2, input3, output,
                         enrich_info_path=enrich_info, enrich_coupon_path=enrich_coupon)
    else:
        # Legacy Phase 1 only
        input1 = sys.argv[1]
        input2 = sys.argv[2]
        output = sys.argv[3] if len(sys.argv) > 3 else os.path.dirname(input1) or '.'
        run_pipeline(input1, input2, output)
