#!/usr/bin/env python3
"""
AB档询单Skill - 核心处理流程
将输入表-1和输入表-2按照需求文档进行多步筛选、分级、去重、补量。
"""

import sys
import os
from datetime import datetime
import pandas as pd


def load_input_table1(filepath):
    """加载输入表-1（Excel格式）"""
    df = pd.read_excel(filepath, dtype={'商品id': str, '内容id': str})
    # 标准化列名（去除空格）
    df.columns = [c.strip() for c in df.columns]
    # 确保数值列类型正确（排除ID列，它们需要保持字符串精度）
    numeric_cols = ['动销达人数', '支付GMV(含国补)', '支付GMV(含国补)的环比增长率',
                    '稿均GMV', '总退货退款率(GMV)', 'T+7结算率(含国补)']
    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')
    return df


def load_input_table2(filepath):
    """加载输入表-2（CSV格式，第一列为商品id）"""
    df = pd.read_csv(filepath, dtype=str)
    # 取第一列作为去重ID列表，过滤空值
    ids = df.iloc[:, 0].dropna().str.strip()
    ids = ids[ids != '']
    return set(ids.tolist())


def step1_filter_output1(df):
    """
    第一步-输出表-1筛选：
    1. 动销达人数 ≥ 5
    2. 支付GMV(含国补) ≥ 35000
    3. 服饰内衣: 退货率 ≤ 0.30 AND T+7 ≥ 0.35
       其他: 退货率 ≤ 0.20 AND T+7 ≥ 0.60
    """
    mask = (df['动销达人数'] >= 5) & (df['支付GMV(含国补)'] >= 35000)

    is_fushi = df['行业大类名称'] == '服饰内衣'

    # 服饰内衣的退货率和结算率条件
    fushi_mask = is_fushi & (df['总退货退款率(GMV)'] <= 0.30) & (df['T+7结算率(含国补)'] >= 0.35)
    # 非服饰内衣的条件
    other_mask = (~is_fushi) & (df['总退货退款率(GMV)'] <= 0.20) & (df['T+7结算率(含国补)'] >= 0.60)

    mask = mask & (fushi_mask | other_mask)
    return df[mask].copy()


def step1_filter_c1(df):
    """
    第一步-中间表-1（C1）筛选：
    1. 动销达人数 ≥ 5
    2. 支付GMV(含国补) ≥ 35000
    3. 服饰内衣: T+7 ≥ 0.35, 其他: T+7 ≥ 0.60
    4. 动销达人数 ≥ 73 AND 稿均GMV ≥ 1300 AND 增长率 ≥ 0%
    （注意：此处没有退货率条件）
    """
    mask = (df['动销达人数'] >= 5) & (df['支付GMV(含国补)'] >= 35000)

    is_fushi = df['行业大类名称'] == '服饰内衣'
    fushi_mask = is_fushi & (df['T+7结算率(含国补)'] >= 0.35)
    other_mask = (~is_fushi) & (df['T+7结算率(含国补)'] >= 0.60)
    mask = mask & (fushi_mask | other_mask)

    # 额外的C1条件
    mask = mask & (df['动销达人数'] >= 73) & (df['稿均GMV'] >= 1300) & (df['支付GMV(含国补)的环比增长率'] >= 0)

    result = df[mask].copy()
    result['A/B/C'] = 'C1'
    return result


def step2_classify(output1):
    """
    第二步：对输出表-1进行A/B/C分级
    A: 动销达人数 ≥ 150, 稿均GMV ≥ 2000, 增长率 ≥ 10%
    B: 动销达人数 ≥ 73, 稿均GMV ≥ 1300, 增长率 ≥ 0%, 且非A
    C2: 动销达人数 ≥ 73, 稿均GMV ≥ 1300, 增长率 < 0%
    """
    df = output1.copy()
    df['A/B/C'] = ''

    # A级
    a_mask = (df['动销达人数'] >= 150) & (df['稿均GMV'] >= 2000) & (df['支付GMV(含国补)的环比增长率'] >= 0.10)
    df.loc[a_mask, 'A/B/C'] = 'A'

    # B级（非A）
    b_mask = (~a_mask) & (df['动销达人数'] >= 73) & (df['稿均GMV'] >= 1300) & (df['支付GMV(含国补)的环比增长率'] >= 0)
    df.loc[b_mask, 'A/B/C'] = 'B'

    # C2级
    c2_mask = (df['动销达人数'] >= 73) & (df['稿均GMV'] >= 1300) & (df['支付GMV(含国补)的环比增长率'] < 0)
    df.loc[c2_mask, 'A/B/C'] = 'C2'

    return df


def step5_relaxation(output1_classified, dedup_ids):
    """
    第五步：逐级放宽标准补量
    返回: (补量DataFrame列表, 是否触发补量)
    """
    df = output1_classified.copy()
    already_selected = df[df['A/B/C'].isin(['A', 'B'])].copy()

    # 候选池：输出表-1中未被标记为A/B的数据
    candidate_pool = df[~df['A/B/C'].isin(['A', 'B'])].copy()

    supplements = []
    current_ab = already_selected.copy()

    def check_count(ab_df, label):
        """检查去重后数量"""
        deduped = ab_df[~ab_df['商品id'].astype(str).isin(dedup_ids)]
        return len(deduped), deduped

    cnt, _ = check_count(current_ab, 'A+B')
    print(f"  A+B 去重后数量: {cnt}")

    # 补1: 稿均GMV ≥ 1000（从1300放宽），其他条件不变
    if cnt < 1000:
        bu1_mask = (
            (candidate_pool['动销达人数'] >= 73) &
            (candidate_pool['稿均GMV'] >= 1000) &
            (candidate_pool['稿均GMV'] < 1300) &  # 之前不满足1300的
            (candidate_pool['支付GMV(含国补)的环比增长率'] >= 0)
        )
        bu1 = candidate_pool[bu1_mask].copy()
        if len(bu1) > 0:
            bu1['A/B/C'] = '补1'
            supplements.append(bu1)
            current_ab = pd.concat([current_ab, bu1], ignore_index=True)
            candidate_pool = candidate_pool[~bu1_mask]
        cnt, _ = check_count(current_ab, 'A+B+补1')
        print(f"  补1 新增 {len(bu1)} 条, 去重后总数: {cnt}")

    # 补2: 稿均GMV ≥ 800（从1300放宽）
    if cnt < 1000:
        bu2_mask = (
            (candidate_pool['动销达人数'] >= 73) &
            (candidate_pool['稿均GMV'] >= 800) &
            (candidate_pool['稿均GMV'] < 1000) &  # 之前不满足1000的
            (candidate_pool['支付GMV(含国补)的环比增长率'] >= 0)
        )
        bu2 = candidate_pool[bu2_mask].copy()
        if len(bu2) > 0:
            bu2['A/B/C'] = '补2'
            supplements.append(bu2)
            current_ab = pd.concat([current_ab, bu2], ignore_index=True)
            candidate_pool = candidate_pool[~bu2_mask]
        cnt, _ = check_count(current_ab, 'A+B+补1+补2')
        print(f"  补2 新增 {len(bu2)} 条, 去重后总数: {cnt}")

    # 补3: 动销达人数 ≥ 50 AND 稿均GMV ≥ 800
    if cnt < 1000:
        bu3_mask = (
            (candidate_pool['动销达人数'] >= 50) &
            (candidate_pool['动销达人数'] < 73) &  # 之前不满足73的
            (candidate_pool['稿均GMV'] >= 800) &
            (candidate_pool['支付GMV(含国补)的环比增长率'] >= 0)
        )
        bu3 = candidate_pool[bu3_mask].copy()
        if len(bu3) > 0:
            bu3['A/B/C'] = '补3'
            supplements.append(bu3)
            current_ab = pd.concat([current_ab, bu3], ignore_index=True)
            candidate_pool = candidate_pool[~bu3_mask]
        cnt, _ = check_count(current_ab, 'A+B+补1+补2+补3')
        print(f"  补3 新增 {len(bu3)} 条, 去重后总数: {cnt}")

    # 补C1: 从C1中取退货率最低的前50
    # C1是从中间表-1来的，需要重新获取
    return current_ab, supplements, cnt


def run_pipeline(input1_path, input2_path, output_dir, date_str=None):
    """运行完整的AB档询单处理流程"""
    if date_str is None:
        date_str = datetime.now().strftime('%Y-%m-%d')

    print("=" * 60)
    print(f"AB档询单处理流程 - {date_str}")
    print("=" * 60)

    # 加载数据
    print("\n[加载数据]")
    df = load_input_table1(input1_path)
    dedup_ids = load_input_table2(input2_path)
    print(f"  输入表-1: {len(df)} 行")
    print(f"  输入表-2: {len(dedup_ids)} 个去重ID")

    # ========== 第一步 ==========
    print("\n[第一步] 筛选输出表-1 和 中间表-1(C1)")

    output1 = step1_filter_output1(df)
    middle1 = step1_filter_c1(df)
    print(f"  输出表-1（入池商品）: {len(output1)} 行")
    print(f"  中间表-1（C1）: {len(middle1)} 行")

    # 保存输出表-1
    out1_path = os.path.join(output_dir, f'{date_str}-入池商品.xlsx')
    output1.to_excel(out1_path, index=False)
    print(f"  已保存: {out1_path}")

    # ========== 第二步 ==========
    print("\n[第二步] A/B/C分级")

    output1_classified = step2_classify(output1)
    a_count = (output1_classified['A/B/C'] == 'A').sum()
    b_count = (output1_classified['A/B/C'] == 'B').sum()
    c2_count = (output1_classified['A/B/C'] == 'C2').sum()
    print(f"  A: {a_count}, B: {b_count}, C2: {c2_count}")

    # 输出表-2: A+B
    ab_data = output1_classified[output1_classified['A/B/C'].isin(['A', 'B'])].copy()
    out2_path = os.path.join(output_dir, f'{date_str}-AB商品未去重.xlsx')
    ab_data.to_excel(out2_path, index=False)
    print(f"  输出表-2（AB商品未去重）: {len(ab_data)} 行 → {out2_path}")

    # 输出表-3: C2 + 中间表-1(C1) 汇总
    c2_data = output1_classified[output1_classified['A/B/C'] == 'C2'].copy()
    output3 = pd.concat([middle1, c2_data], ignore_index=True)
    out3_path = os.path.join(output_dir, f'{date_str}-C商品未去重.xlsx')
    output3.to_excel(out3_path, index=False)
    print(f"  输出表-3（C商品未去重）: {len(output3)} 行 → {out3_path}")

    # ========== 第三步 ==========
    print("\n[第三步] AB商品去重")
    output4 = ab_data[~ab_data['商品id'].astype(str).isin(dedup_ids)].copy()
    out4_path = os.path.join(output_dir, f'{date_str}-AB商品已去重.xlsx')
    output4.to_excel(out4_path, index=False)
    print(f"  输出表-4（AB商品已去重）: {len(output4)} 行 → {out4_path}")

    # ========== 第四步 ==========
    print("\n[第四步] 判断C商品数量")
    c_count = len(output3)
    print(f"  输出表-3 数据条数: {c_count}")

    if c_count >= 1000:
        print("  C商品数量 ≥ 1000，流程结束。")
        print("\n最终输出文件:")
        print(f"  {out1_path}")
        print(f"  {out2_path}")
        print(f"  {out3_path}")
        print(f"  {out4_path}")
        return

    # ========== 第五步 ==========
    print("\n[第五步] C商品不足1000，进入补量流程")

    df_cls = output1_classified.copy()
    dedup_ids_str = set(str(x) for x in dedup_ids)

    already_selected = df_cls[df_cls['A/B/C'].isin(['A', 'B'])].copy()
    candidate_pool = df_cls[~df_cls['A/B/C'].isin(['A', 'B'])].copy()

    all_supplements = []

    def dedup_count(ab_df):
        return len(ab_df[~ab_df['商品id'].astype(str).isin(dedup_ids_str)])

    current_ab = already_selected.copy()
    cnt = dedup_count(current_ab)
    print(f"  A+B 去重后数量: {cnt}")

    # --- 补1: 稿均GMV ≥ 1000 ---
    if cnt < 1000:
        bu1_mask = (
            (candidate_pool['动销达人数'] >= 73) &
            (candidate_pool['稿均GMV'] >= 1000) &
            (candidate_pool['稿均GMV'] < 1300) &
            (candidate_pool['支付GMV(含国补)的环比增长率'] >= 0)
        )
        bu1 = candidate_pool[bu1_mask].copy()
        bu1['A/B/C'] = '补1'
        all_supplements.append(bu1)
        current_ab = pd.concat([current_ab, bu1], ignore_index=True)
        candidate_pool = candidate_pool[~bu1_mask]
        cnt = dedup_count(current_ab)
        print(f"  补1 新增 {len(bu1)} 条, 去重后总数: {cnt}")

    # --- 补2: 稿均GMV ≥ 800 ---
    if cnt < 1000:
        bu2_mask = (
            (candidate_pool['动销达人数'] >= 73) &
            (candidate_pool['稿均GMV'] >= 800) &
            (candidate_pool['稿均GMV'] < 1000) &
            (candidate_pool['支付GMV(含国补)的环比增长率'] >= 0)
        )
        bu2 = candidate_pool[bu2_mask].copy()
        bu2['A/B/C'] = '补2'
        all_supplements.append(bu2)
        current_ab = pd.concat([current_ab, bu2], ignore_index=True)
        candidate_pool = candidate_pool[~bu2_mask]
        cnt = dedup_count(current_ab)
        print(f"  补2 新增 {len(bu2)} 条, 去重后总数: {cnt}")

    # --- 补3: 动销达人数 ≥ 50 AND 稿均GMV ≥ 800 ---
    if cnt < 1000:
        bu3_mask = (
            (candidate_pool['动销达人数'] >= 50) &
            (candidate_pool['动销达人数'] < 73) &
            (candidate_pool['稿均GMV'] >= 800) &
            (candidate_pool['支付GMV(含国补)的环比增长率'] >= 0)
        )
        bu3 = candidate_pool[bu3_mask].copy()
        bu3['A/B/C'] = '补3'
        all_supplements.append(bu3)
        current_ab = pd.concat([current_ab, bu3], ignore_index=True)
        candidate_pool = candidate_pool[~bu3_mask]
        cnt = dedup_count(current_ab)
        print(f"  补3 新增 {len(bu3)} 条, 去重后总数: {cnt}")

    # --- 补C1: C1按退货率升序取前50 ---
    if cnt < 1000:
        c1_data = middle1.copy()
        # 排除已经在current_ab中的商品
        existing_ids = set(current_ab['商品id'].astype(str))
        c1_data = c1_data[~c1_data['商品id'].astype(str).isin(existing_ids)]
        c1_data = c1_data.sort_values('总退货退款率(GMV)', ascending=True)
        bc1 = c1_data.head(50).copy()
        bc1['A/B/C'] = '补C1'
        all_supplements.append(bc1)
        current_ab = pd.concat([current_ab, bc1], ignore_index=True)
        cnt = dedup_count(current_ab)
        print(f"  补C1 新增 {len(bc1)} 条, 去重后总数: {cnt}")

    # --- 补C2: C2按增长率降序取前50 ---
    if cnt < 1000:
        c2_from_cls = df_cls[df_cls['A/B/C'] == 'C2'].copy()
        existing_ids = set(current_ab['商品id'].astype(str))
        c2_from_cls = c2_from_cls[~c2_from_cls['商品id'].astype(str).isin(existing_ids)]
        c2_from_cls = c2_from_cls.sort_values('支付GMV(含国补)的环比增长率', ascending=False)
        bc2 = c2_from_cls.head(50).copy()
        bc2['A/B/C'] = '补C2'
        all_supplements.append(bc2)
        current_ab = pd.concat([current_ab, bc2], ignore_index=True)
        cnt = dedup_count(current_ab)
        print(f"  补C2 新增 {len(bc2)} 条, 去重后总数: {cnt}")

    # --- 输出表-5: 去重后的最终结果 ---
    print("\n[最终输出]")
    output5 = current_ab[~current_ab['商品id'].astype(str).isin(dedup_ids_str)].copy()
    out5_path = os.path.join(output_dir, f'{date_str}-询单商品未分拣.xlsx')
    output5.to_excel(out5_path, index=False)
    print(f"  输出表-5（询单商品未分拣）: {len(output5)} 行 → {out5_path}")

    # 统计各级别数量
    if 'A/B/C' in output5.columns:
        print("\n  各级别分布:")
        for label in ['A', 'B', '补1', '补2', '补3', '补C1', '补C2']:
            count = (output5['A/B/C'] == label).sum()
            if count > 0:
                print(f"    {label}: {count}")

    print("\n所有输出文件:")
    for f in [out1_path, out2_path, out3_path, out4_path, out5_path]:
        if os.path.exists(f):
            print(f"  {f}")
    print("\n流程完成!")


# ========== Phase 2: 佣金匹配与社群垂类分拣 ==========

# 社群垂类映射规则：(行业大类关键词, 二级类目条件函数, 社群垂类)
# 按顺序匹配，命中即停止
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

EXPECTED_CHUALEI = {'美妆', '美食', '女装', '男装', '运动户外', '鞋包服配',
                     '童装童鞋', '家居生活', '生活日常', '医疗健康', '知识文化', '科技', '娱乐休闲'}


def map_shequn_chuilei(row):
    """根据行业大类名称和二级类目名称映射社群垂类"""
    industry = str(row['行业大类名称']).strip()
    sub_cat = str(row['二级类目名称(标准类目)']).strip()

    for ind_keyword, condition, chuilei in SHEQUN_MAPPING:
        if ind_keyword in industry:
            if condition is None or condition(sub_cat):
                return chuilei
    # fallback
    return '生活日常'


def run_phase2(output5_path, input3_path, output_dir, date_str=None):
    """
    Phase 2: 佣金匹配 + 社群垂类映射 + 按行业小二分表
    """
    if date_str is None:
        date_str = datetime.now().strftime('%Y-%m-%d')

    print("=" * 60)
    print(f"AB档询单 Phase 2 - {date_str}")
    print("=" * 60)

    # 加载数据
    print("\n[加载数据]")
    out5 = pd.read_excel(output5_path, dtype={'商品id': str})
    in3 = pd.read_excel(input3_path, dtype={'商品ID': str})

    # 标准化输入表-3列名
    in3.columns = [c.strip() for c in in3.columns]

    print(f"  输出表-5: {len(out5)} 行")
    print(f"  输入表-3: {len(in3)} 行")

    # ========== 第一步: 匹配 ==========
    print("\n[第一步] 通过商品id匹配")
    merged = out5.merge(
        in3[['商品ID', '店铺id', '店铺名称', '全部or普通佣金率', '近30天支付订单量']],
        left_on='商品id',
        right_on='商品ID',
        how='left'
    )
    # 去重：如果输入表-3有多条匹配，保留第一条
    merged = merged.drop_duplicates(subset='商品id', keep='first')
    print(f"  匹配后: {len(merged)} 行")
    unmatched = merged['全部or普通佣金率'].isna().sum()
    if unmatched > 0:
        print(f"  未匹配到佣金数据: {unmatched} 条")

    # ========== 第二步: 筛选 ==========
    print("\n[第二步] 按佣金率筛选")
    # 剔除空值
    has_commission = merged['全部or普通佣金率'].notna()
    # 剔除 < 5
    commission_ok = merged['全部or普通佣金率'] >= 5
    middle3 = merged[has_commission & commission_ok].copy()
    removed = len(merged) - len(middle3)
    print(f"  剔除 {removed} 条（佣金率<5或为空）")
    print(f"  中间表-3: {len(middle3)} 行")

    # ========== 第三步: 映射社群垂类 ==========
    print("\n[第三步] 映射社群垂类")

    # 先按规则映射
    middle3['映射社群垂类'] = middle3.apply(map_shequn_chuilei, axis=1)

    # A和B中支付GMV前3名 → 娱乐休闲
    ab_mask = middle3['A/B/C'].isin(['A', 'B'])
    ab_top3_idx = middle3[ab_mask].nlargest(3, '支付GMV(含国补)').index
    middle3.loc[ab_top3_idx, '映射社群垂类'] = '娱乐休闲'

    middle4 = middle3.copy()
    chuilei_dist = middle4['映射社群垂类'].value_counts().to_dict()
    print(f"  中间表-4: {len(middle4)} 行")
    print(f"  社群垂类分布: {chuilei_dist}")

    # ========== 第四步: 按行业小二分表 ==========
    print("\n[第四步] 按行业小二分表")

    # 构建输出列
    # 输出表-6 列: 商品id, 商品名称, 店铺名称, 店铺id, 行业大类, 二级类目, 二级子赛道, 行业小二, 近30天销量, 佣金率(%), 映射社群垂类
    out6_cols = {
        '商品id': '商品id',
        '商品名称': '商品名称',
        '店铺名称': '店铺名称',
        '店铺id': '店铺id',
        '行业大类名称': '行业大类',
        '二级类目名称(标准类目)': '二级类目',
        '二级子赛道': '二级子赛道',
        '行业小二姓名': '行业小二',
        '近30天支付订单量': '近30天销量',
        '全部or普通佣金率': '佣金率（%）',
        '映射社群垂类': '映射社群垂类',
    }

    # 输出表-7 列: 商品id, 商品名称, 店铺名称, 行业大类, 二级类目, 二级子赛道, 行业小二, 近30天销量, 佣金率(%), 映射社群垂类, A/B/C
    out7_cols = {
        '商品id': '商品id',
        '商品名称': '商品名称',
        '店铺名称': '店铺名称',
        '行业大类名称': '行业大类',
        '二级类目名称(标准类目)': '二级类目',
        '二级子赛道': '二级子赛道',
        '行业小二姓名': '行业小二',
        '近30天支付订单量': '近30天销量',
        '全部or普通佣金率': '佣金率（%）',
        '映射社群垂类': '映射社群垂类',
        'A/B/C': 'A/B/C',
    }

    def build_output(df, col_map):
        result = df[list(col_map.keys())].copy()
        result.columns = list(col_map.values())
        return result

    # 自助中心小二
    self_service = middle4[middle4['行业小二姓名'] == '自助中心小二']
    out6 = build_output(self_service, out6_cols)
    out6_path = os.path.join(output_dir, f'{date_str}-询单自助中心.xlsx')
    out6.to_excel(out6_path, index=False)
    print(f"  自助中心: {len(out6)} 行 → {out6_path}")

    # BPO（非自助中心小二）
    bpo = middle4[middle4['行业小二姓名'] != '自助中心小二']
    out7 = build_output(bpo, out7_cols)
    out7_path = os.path.join(output_dir, f'{date_str}-询单bpo.xlsx')
    out7.to_excel(out7_path, index=False)
    print(f"  BPO: {len(out7)} 行 → {out7_path}")

    print("\nPhase 2 完成!")
    print(f"\n所有输出文件:")
    for f in [out6_path, out7_path]:
        if os.path.exists(f):
            print(f"  {f}")


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print("用法:")
        print("  Phase 1: python ab_pipeline.py <输入表-1.xlsx> <输入表-2.csv> [输出目录]")
        print("  Phase 2: python ab_pipeline.py --phase2 <输出表-5.xlsx> <输入表-3.xlsx> [输出目录]")
        sys.exit(1)

    if sys.argv[1] == '--phase2':
        if len(sys.argv) < 4:
            print("Phase 2 需要: --phase2 <输出表-5.xlsx> <输入表-3.xlsx> [输出目录]")
            sys.exit(1)
        out5_path = sys.argv[2]
        in3_path = sys.argv[3]
        output = sys.argv[4] if len(sys.argv) > 4 else os.path.dirname(out5_path) or '.'
        run_phase2(out5_path, in3_path, output)
    else:
        input1 = sys.argv[1]
        input2 = sys.argv[2]
        output = sys.argv[3] if len(sys.argv) > 3 else os.path.dirname(input1) or '.'
        run_pipeline(input1, input2, output)
