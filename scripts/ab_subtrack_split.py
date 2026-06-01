#!/usr/bin/env python3
"""
AB档询单 - 分赛道补充与分Sheet输出
对BPO中A1/A2/A3/B1/B2五个二级子赛道分别检查，不足100条的从C商品中下探补数。
C1+C2取完后若仍不足，从原始Top品表中按质量排序补充。
"""
import sys
import os
from datetime import datetime
import pandas as pd
import numpy as np

TARGET_TRACKS = ['A1-服饰美奢', 'A2-生活日百', 'A3-耐用消费', 'B1-女装', 'B2-时尚综合']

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


def map_shequn(row):
    industry = str(row.get('行业大类名称', row.get('行业大类', ''))).strip()
    sub_cat = str(row.get('二级类目名称(标准类目)', row.get('二级类目', ''))).strip()
    for ind_keyword, condition, chuilei in SHEQUN_MAPPING:
        if ind_keyword in industry:
            if condition is None or condition(sub_cat):
                return chuilei
    return '生活日常'


def build_output_rows(supp_df, include_ab_col=True):
    """将补充DataFrame构建为与BPO一致的输出列"""
    result = pd.DataFrame({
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
    return result


def run_subtrack_split(bpo_path, c_path, orig_path, commission_path, output_dir, date_str=None):
    if date_str is None:
        date_str = datetime.now().strftime('%Y-%m-%d')

    print("=" * 60)
    print(f"AB档分赛道补充 - {date_str}")
    print("=" * 60)

    # 加载数据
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

    print(f"  BPO: {len(bpo)} 行")
    print(f"  C商品池: {len(c_pool)} 行")
    print(f"  原始Top品: {len(orig)} 行")
    print(f"  佣金表: {len(commission)} 行")

    # 构建带佣金的全量池
    comm_cols = ['商品ID', '店铺id', '店铺名称', '全部or普通佣金率', '近30天支付订单量']

    # C池 + 佣金
    c_with_comm = c_pool.merge(commission[comm_cols], left_on='商品id', right_on='商品ID', how='inner')
    c_with_comm = c_with_comm.drop_duplicates(subset='商品id', keep='first')
    c_with_comm = c_with_comm[c_with_comm['全部or普通佣金率'] >= 5].copy()
    print(f"  C池佣金>=5: {len(c_with_comm)} 条")

    # 原始表 + 佣金（用于C池外的fallback）
    orig_with_comm = orig.merge(commission[comm_cols], left_on='商品id', right_on='商品ID', how='inner')
    orig_with_comm = orig_with_comm.drop_duplicates(subset='商品id', keep='first')
    orig_with_comm = orig_with_comm[orig_with_comm['全部or普通佣金率'] >= 5].copy()
    print(f"  原始表佣金>=5: {len(orig_with_comm)} 条")

    all_sheets = {}
    # 累计已用ID（避免跨赛道重复补数）
    used_ids = set()

    for track in TARGET_TRACKS:
        print(f"\n--- {track} ---")

        track_bpo = bpo[bpo['二级子赛道'] == track].copy()
        current_count = len(track_bpo)
        print(f"  BPO现有: {current_count} 条")

        if current_count >= 100:
            print(f"  已达标，无需补充")
            used_ids.update(track_bpo['商品id'].astype(str))
            all_sheets[track] = track_bpo
            continue

        needed = 100 - current_count
        print(f"  缺口: {needed} 条，开始下探补数")

        existing_ids = set(track_bpo['商品id'].astype(str)) | used_ids

        # Step 1: 从C池中取 C1 + C2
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
                supplement_list.append(('C1', c1.iloc[c1_idx]))
                c1_idx += 1
            if c2_idx < len(c2) and len(supplement_list) < needed:
                supplement_list.append(('C2', c2.iloc[c2_idx]))
                c2_idx += 1

        print(f"  C1取{c1_idx}条, C2取{c2_idx}条, 小计{len(supplement_list)}条")

        # Step 2: C池不足 → 从原始表中按质量取（动销*稿均GMV降序）
        if len(supplement_list) < needed:
            remaining = needed - len(supplement_list)
            # 收集已用ID
            for _, row in supplement_list:
                used_ids.add(str(row['商品id']))
            existing_ids_now = existing_ids | used_ids

            fallback = orig_with_comm[
                (orig_with_comm['二级子赛道'] == track) &
                (~orig_with_comm['商品id'].astype(str).isin(existing_ids_now))
            ].copy()

            # 质量分 = 动销达人数 * 稿均GMV
            fallback['_quality'] = fallback['动销达人数'].fillna(0) * fallback['稿均GMV'].fillna(0)
            fallback = fallback.sort_values('_quality', ascending=False)

            fall_take = min(remaining, len(fallback))
            for i in range(fall_take):
                supplement_list.append(('原池', fallback.iloc[i]))

            print(f"  原始表补充{fall_take}条（按动销*稿均GMV降序）")

        actual_supp = len(supplement_list)
        if actual_supp < needed:
            print(f"  ⚠ 所有来源已穷尽，实际补充 {actual_supp} 条（目标{needed}）")
        else:
            print(f"  共补充 {actual_supp} 条")

        if supplement_list:
            supp_rows = [r for _, r in supplement_list]
            supp_df = pd.DataFrame(supp_rows)

            if '映射社群垂类' not in supp_df.columns:
                supp_df['映射社群垂类'] = supp_df.apply(map_shequn, axis=1)

            supp_out = build_output_rows(supp_df)
            combined = pd.concat([track_bpo, supp_out], ignore_index=True)

            for rid in supp_out['商品id'].astype(str):
                used_ids.add(rid)
        else:
            combined = track_bpo

        used_ids.update(track_bpo['商品id'].astype(str))

        final_count = len(combined)
        print(f"  最终: {final_count} 条")
        all_sheets[track] = combined

    # 输出
    out_path = os.path.join(output_dir, f'{date_str}-分赛道最终表格.xlsx')
    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
        for track in TARGET_TRACKS:
            if track in all_sheets and len(all_sheets[track]) > 0:
                sheet_name = track.replace('-', '_')
                all_sheets[track].to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"\n{'=' * 60}")
    print(f"分赛道最终表格已保存: {out_path}")
    print(f"\n各赛道汇总:")
    for track in TARGET_TRACKS:
        cnt = len(all_sheets.get(track, pd.DataFrame()))
        status = "✓" if cnt >= 100 else f"⚠ 差{100-cnt}"
        print(f"  {track}: {cnt} 条 {status}")

    return out_path


if __name__ == '__main__':
    if len(sys.argv) < 5:
        print("用法: python ab_subtrack_split.py <BPO文件> <C商品文件> <原始Top品文件> <佣金文件> [输出目录]")
        sys.exit(1)

    run_subtrack_split(sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4],
                       sys.argv[5] if len(sys.argv) > 5 else os.path.dirname(sys.argv[1]))
