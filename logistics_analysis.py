#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
物流配送效率分析脚本
功能：数据清洗、多维度分析、可视化、报告生成
作者：智能助手
版本：v1.0
日期：2024-01-01
"""
import sys
import os
import traceback

# 强制设置UTF-8编码
if sys.stdout.encoding != 'UTF-8':
    sys.stdout.reconfigure(encoding='utf-8')

import pandas as pd
import matplotlib.pyplot as plt
from matplotlib import rcParams
import numpy as np
from datetime import datetime

# ==================== 配置区 ====================
# 配置matplotlib支持中文显示
rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'DejaVu Sans']
rcParams['axes.unicode_minus'] = False
rcParams['figure.dpi'] = 100
rcParams['figure.figsize'] = (12, 8)

# 输入输出配置
INPUT_FILE = '配送数据.xlsx'  # 可替换为CSV文件：'配送数据.csv'
OUTPUT_DIR = 'analysis_results'
REPORT_FILE = '分析报告.txt'
CLEANED_DATA_FILE = '清洗后数据.xlsx'

# 超时阈值（小时）
OVERTIME_THRESHOLD = 24

def print_log(msg):
    """输出日志"""
    print(msg)
    with open('run.log', 'a', encoding='utf-8') as f:
        f.write(msg + '\n')

# ==================== 模块1：数据读取 ====================
def read_data(file_path):
    """
    读取配送数据，支持Excel和CSV格式
    :param file_path: 数据文件路径
    :return: DataFrame
    """
    print_log(f"[INFO] 正在读取数据文件: {file_path}")
    
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"数据文件不存在: {file_path}")
    
    file_ext = os.path.splitext(file_path)[1].lower()
    
    try:
        if file_ext == '.xlsx':
            df = pd.read_excel(file_path, engine='openpyxl')
        elif file_ext == '.csv':
            df = pd.read_csv(file_path, encoding='utf-8-sig')
        else:
            raise ValueError("不支持的文件格式，请使用Excel(.xlsx)或CSV(.csv)")
        
        print_log(f"[INFO] 数据读取完成，共 {len(df)} 条记录，{len(df.columns)} 个字段")
        return df
    except Exception as e:
        print_log(f"[ERROR] 数据读取失败: {str(e)}")
        raise

# ==================== 模块2：数据清洗 ====================
def clean_data(df):
    """
    数据清洗：校验完整性、修正异常值、处理缺失值、去重
    :param df: 原始数据DataFrame
    :return: 清洗后DataFrame
    """
    print_log("\n[INFO] 开始数据清洗...")
    
    # 定义必需字段
    required_columns = ['运单号', '配送员ID', '出发网点', '目的区域', 
                        '下单时间', '取件时间', '配送完成时间', 
                        '配送距离', '配送费用', '是否超时', '客户评分']
    
    # 校验字段完整性
    missing_cols = [col for col in required_columns if col not in df.columns]
    if missing_cols:
        raise ValueError(f"缺失必需字段: {missing_cols}")
    
    # 1. 去重（按运单号）
    initial_count = len(df)
    df = df.drop_duplicates(subset=['运单号'], keep='first').reset_index(drop=True)
    print_log(f"[清洗] 去除重复运单: {initial_count - len(df)} 条")
    
    # 2. 处理时间字段
    time_columns = ['下单时间', '取件时间', '配送完成时间']
    for col in time_columns:
        df[col] = pd.to_datetime(df[col], errors='coerce')
    
    # 计算配送时长（小时）
    df['配送时长'] = (df['配送完成时间'] - df['取件时间']).dt.total_seconds() / 3600
    df['配送时长'] = df['配送时长'].round(2)
    
    # 3. 修正配送距离异常值（≤0置1km）
    invalid_distance = df[df['配送距离'] <= 0].shape[0]
    df.loc[df['配送距离'] <= 0, '配送距离'] = 1.0
    print_log(f"[清洗] 修正配送距离异常值: {invalid_distance} 条")
    
    # 4. 统一超时标记格式
    df['是否超时'] = df['是否超时'].astype(str).str.strip().str.lower()
    df['是否超时'] = df['是否超时'].map({
        '是': '是', '1': '是', 'true': '是', '超时': '是',
        '否': '否', '0': '否', 'false': '否', '未超时': '否'
    }).fillna('否')
    
    # 计算超时标记（超24小时）
    df['超时24小时'] = (df['配送时长'] > OVERTIME_THRESHOLD).map({True: '是', False: '否'})
    
    # 5. 处理客户评分缺失值（填充均值）
    score_mean = df['客户评分'].mean()
    missing_score = df['客户评分'].isna().sum()
    df['客户评分'] = df['客户评分'].fillna(score_mean).round(1)
    print_log(f"[清洗] 填充客户评分缺失值: {missing_score} 条（均值: {score_mean:.1f}）")
    
    # 6. 处理配送费用异常值
    df['配送费用'] = pd.to_numeric(df['配送费用'], errors='coerce').fillna(0)
    
    print_log(f"[INFO] 数据清洗完成，剩余 {len(df)} 条有效记录")
    return df

# ==================== 模块3：维度分析 ====================
def analyze_data(df):
    """
    多维度分析：效率指标、成本分析、服务分析
    :param df: 清洗后数据
    :return: 分析结果字典
    """
    print_log("\n[INFO] 开始数据分析...")
    results = {}
    
    # ========== 效率指标分析 ==========
    print_log("[分析] 效率指标...")
    
    # 各区域配送时长统计
    area_duration_stats = df.groupby('目的区域')['配送时长'].agg(['mean', 'median', 'count']).round(2)
    area_duration_stats.columns = ['平均配送时长(小时)', '中位数配送时长(小时)', '订单量']
    results['区域配送时长'] = area_duration_stats
    
    # 各区域超时率（超24小时）
    area_overtime = df.groupby('目的区域')['超时24小时'].value_counts(normalize=True).unstack()
    if '是' in area_overtime.columns:
        area_overtime_rate = (area_overtime['是'] * 100).round(2)
    else:
        area_overtime_rate = pd.Series(0, index=area_overtime.index)
    results['区域超时率'] = area_overtime_rate
    
    # 配送员人均配送量
    courier_stats = df.groupby('配送员ID').agg({
        '运单号': 'count',
        '配送时长': 'mean',
        '客户评分': 'mean'
    }).round(2)
    courier_stats.columns = ['配送量', '平均配送时长', '平均评分']
    courier_stats = courier_stats.sort_values('配送量', ascending=False)
    results['配送员统计'] = courier_stats
    
    # 配送员准时率
    courier_on_time = df.groupby('配送员ID')['超时24小时'].value_counts(normalize=True).unstack()
    if '否' in courier_on_time.columns:
        courier_stats['准时率(%)'] = (courier_on_time['否'] * 100).round(2)
    else:
        courier_stats['准时率(%)'] = 100.0
    results['配送员统计'] = courier_stats
    
    # ========== 成本分析 ==========
    print_log("[分析] 成本分析...")
    
    # 配送费用与距离/时长的相关性
    corr_distance_cost = df['配送距离'].corr(df['配送费用']).round(4)
    corr_duration_cost = df['配送时长'].corr(df['配送费用']).round(4)
    results['相关性分析'] = {
        '配送距离-配送费用': corr_distance_cost,
        '配送时长-配送费用': corr_duration_cost
    }
    
    # 高成本低效率订单（费用高于75分位数且超时）
    cost_threshold = df['配送费用'].quantile(0.75)
    high_cost_low_eff = df[(df['配送费用'] > cost_threshold) & (df['超时24小时'] == '是')]
    results['高成本低效率订单'] = high_cost_low_eff
    results['成本阈值'] = cost_threshold
    
    # ========== 服务分析 ==========
    print_log("[分析] 服务分析...")
    
    # 配送员评分排行
    courier_score_rank = courier_stats['平均评分'].sort_values(ascending=False)
    results['配送员评分排行'] = courier_score_rank
    
    # 评分与超时率的关联分析
    score_overtime_corr = df.groupby('配送员ID').apply(
        lambda x: pd.Series({
            '平均评分': x['客户评分'].mean(),
            '超时率': (x['超时24小时'] == '是').mean() * 100
        })
    ).round(2)
    score_overtime_corr_value = score_overtime_corr['平均评分'].corr(score_overtime_corr['超时率']).round(4)
    results['评分超时关联'] = score_overtime_corr_value
    
    print_log("[INFO] 数据分析完成")
    return results

# ==================== 模块4：可视化 ====================
def create_visualizations(df, results):
    """
    创建可视化图表并保存
    :param df: 清洗后数据
    :param results: 分析结果
    """
    print_log("\n[INFO] 开始生成可视化图表...")
    
    # 创建输出目录
    if not os.path.exists(OUTPUT_DIR):
        os.makedirs(OUTPUT_DIR)
    
    # 统一配色方案
    colors = ['#2E86AB', '#A23B72', '#F18F01', '#C73E1D', '#3B1F2B', '#508991']
    
    # ========== 图表1：区域超时率对比柱状图 ==========
    print_log("[可视化] 生成区域超时率对比图...")
    fig, ax = plt.subplots(figsize=(12, 6))
    
    overtime_data = results['区域超时率'].sort_values(ascending=True)
    bars = ax.barh(overtime_data.index, overtime_data.values, color=colors[0], alpha=0.7)
    
    # 添加数值标注
    for bar in bars:
        width = bar.get_width()
        ax.text(width + 0.3, bar.get_y() + bar.get_height()/2,
                f'{width}%',
                ha='left', va='center', fontsize=10)
    
    ax.set_title('各区域配送超时率对比（超24小时）', fontsize=14, pad=20)
    ax.set_xlabel('超时率(%)', fontsize=12)
    ax.set_ylabel('目的区域', fontsize=12)
    ax.set_xlim(0, max(overtime_data.values) * 1.15 if len(overtime_data) > 0 else 100)
    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/1_区域超时率对比.png', dpi=300, bbox_inches='tight')
    plt.close()
    
    # ========== 图表2：配送时长分布直方图+箱线图 ==========
    print_log("[可视化] 生成配送时长分布图...")
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(15, 6))
    
    # 直方图
    ax1.hist(df['配送时长'], bins=30, color=colors[1], alpha=0.7, edgecolor='white')
    ax1.set_title('配送时长分布直方图', fontsize=14, pad=20)
    ax1.set_xlabel('配送时长(小时)', fontsize=12)
    ax1.set_ylabel('订单数量', fontsize=12)
    ax1.grid(axis='y', alpha=0.3)
    
    # 箱线图（按区域分组）
    areas = df['目的区域'].unique()
    area_box_data = [df[df['目的区域'] == area]['配送时长'].values for area in areas]
    bp = ax2.boxplot(area_box_data, patch_artist=True, tick_labels=areas)
    
    # 设置箱线图颜色
    for patch, color in zip(bp['boxes'], colors[:len(area_box_data)]):
        patch.set_facecolor(color)
        patch.set_alpha(0.7)
    
    ax2.set_title('各区域配送时长箱线图', fontsize=14, pad=20)
    ax2.set_ylabel('配送时长(小时)', fontsize=12)
    ax2.tick_params(axis='x', rotation=45)
    
    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/2_配送时长分布.png', dpi=300, bbox_inches='tight')
    plt.close()
    
    # ========== 图表3：配送员效率雷达图 ==========
    print_log("[可视化] 生成配送员效率雷达图...")
    
    # 取配送量前8的配送员
    top_couriers = results['配送员统计'].head(8)
    
    if len(top_couriers) >= 3:
        # 数据标准化（0-100）
        radar_data = pd.DataFrame({
            '配送量': (top_couriers['配送量'] / top_couriers['配送量'].max() * 100).round(2),
            '准时率': top_couriers['准时率(%)'],
            '评分': (top_couriers['平均评分'] / 5 * 100).round(2)
        })
        
        labels = ['配送量', '准时率', '评分']
        num_vars = len(labels)
        angles = [n / float(num_vars) * 2 * np.pi for n in range(num_vars)]
        angles += angles[:1]  # 闭合
        
        fig, ax = plt.subplots(figsize=(10, 10), subplot_kw=dict(polar=True))
        
        for i, (courier_id, data) in enumerate(radar_data.iterrows()):
            values = data.values.tolist()
            values += values[:1]
            ax.plot(angles, values, linewidth=2, label=f'配送员{courier_id}', 
                    color=colors[i % len(colors)])
            ax.fill(angles, values, alpha=0.15, color=colors[i % len(colors)])
        
        ax.set_xticks(angles[:-1])
        ax.set_xticklabels(labels, fontsize=12)
        ax.set_title('配送员效率雷达图（前8名）', fontsize=14, pad=30)
        ax.legend(loc='upper right', bbox_to_anchor=(1.3, 1.0))
        
        plt.tight_layout()
        plt.savefig(f'{OUTPUT_DIR}/3_配送员效率雷达图.png', dpi=300, bbox_inches='tight')
        plt.close()
    
    # ========== 图表4：配送费用-距离散点图 ==========
    print_log("[可视化] 生成配送费用-距离散点图...")
    fig, ax = plt.subplots(figsize=(10, 6))
    
    # 采样避免点过密（最多500个点）
    sample_df = df.sample(min(500, len(df))) if len(df) > 500 else df
    
    scatter = ax.scatter(sample_df['配送距离'], sample_df['配送费用'], 
                         c=sample_df['配送时长'], cmap='viridis', 
                         alpha=0.6, s=50, edgecolor='white')
    
    # 添加趋势线
    if len(df) > 1:
        z = np.polyfit(df['配送距离'], df['配送费用'], 1)
        p = np.poly1d(z)
        ax.plot(df['配送距离'], p(df['配送距离']), "r--", alpha=0.8, 
                label=f'趋势线 y={z[0]:.2f}x+{z[1]:.2f}')
    
    # 标注相关性系数
    corr = results['相关性分析']['配送距离-配送费用']
    ax.text(0.05, 0.95, f'相关性系数: {corr}', transform=ax.transAxes,
            bbox=dict(facecolor='white', alpha=0.8), fontsize=11)
    
    ax.set_title('配送费用与配送距离关系散点图', fontsize=14, pad=20)
    ax.set_xlabel('配送距离(km)', fontsize=12)
    ax.set_ylabel('配送费用(元)', fontsize=12)
    ax.grid(alpha=0.3)
    ax.legend()
    
    # 添加颜色条
    cbar = plt.colorbar(scatter)
    cbar.set_label('配送时长(小时)', fontsize=10)
    
    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/4_配送费用距离散点图.png', dpi=300, bbox_inches='tight')
    plt.close()
    
    print_log(f"[INFO] 可视化图表已保存到目录: {OUTPUT_DIR}")

# ==================== 模块5：报告生成 ====================
def generate_report(df, results):
    """
    生成文字版分析报告
    :param df: 清洗后数据
    :param results: 分析结果
    """
    print_log("\n[INFO] 开始生成分析报告...")
    
    report_content = []
    report_content.append("=" * 60)
    report_content.append("物流配送效率分析报告")
    report_content.append(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    report_content.append("=" * 60)
    
    # ========== 数据概览 ==========
    report_content.append("\n【1. 数据概览】")
    report_content.append(f"- 清洗后有效记录数: {len(df)}")
    report_content.append(f"- 涉及配送员数量: {df['配送员ID'].nunique()}")
    report_content.append(f"- 覆盖目的区域: {df['目的区域'].nunique()} 个")
    report_content.append(f"- 分析周期: 从 {df['下单时间'].min().strftime('%Y-%m-%d')} 到 {df['下单时间'].max().strftime('%Y-%m-%d')}")
    
    # ========== 效率指标分析 ==========
    report_content.append("\n【2. 效率指标分析】")
    
    # 区域配送时长
    report_content.append("\n◆ 各区域配送时长统计:")
    for area, row in results['区域配送时长'].iterrows():
        report_content.append(f"  {area}: 平均{row['平均配送时长(小时)']}小时，"
                            f"中位数{row['中位数配送时长(小时)']}小时，共{row['订单量']}单")
    
    # 超时率
    report_content.append("\n◆ 各区域24小时超时率:")
    for area, rate in results['区域超时率'].sort_values(ascending=False).items():
        report_content.append(f"  {area}: {rate}%")
    
    avg_overtime = results['区域超时率'].mean().round(2)
    report_content.append(f"\n  整体平均超时率: {avg_overtime}%")
    
    # 配送员效率
    report_content.append("\n◆ 配送员效率TOP3:")
    top3 = results['配送员统计'].head(3)
    for cid, row in top3.iterrows():
        report_content.append(f"  配送员{cid}: 配送{row['配送量']}单，"
                            f"准时率{row['准时率(%)']}%，平均评分{row['平均评分']}")
    
    # ========== 成本分析 ==========
    report_content.append("\n【3. 成本分析】")
    report_content.append(f"\n◆ 相关性分析:")
    report_content.append(f"  - 配送距离与配送费用相关性: {results['相关性分析']['配送距离-配送费用']}")
    report_content.append(f"  - 配送时长与配送费用相关性: {results['相关性分析']['配送时长-配送费用']}")
    
    report_content.append(f"\n◆ 高成本低效率订单分析:")
    report_content.append(f"  - 费用阈值（75分位数）: {results['成本阈值']:.2f}元")
    report_content.append(f"  - 高成本且超时订单数: {len(results['高成本低效率订单'])}")
    if len(results['高成本低效率订单']) > 0:
        high_cost_rate = round(len(results['高成本低效率订单']) / len(df) * 100, 2)
        report_content.append(f"  - 占总订单比例: {high_cost_rate}%")
        top_high_cost = results['高成本低效率订单'].nlargest(min(3, len(results['高成本低效率订单'])), '配送费用')
        report_content.append(f"  - 费用最高的3单区域分布: {', '.join(top_high_cost['目的区域'].tolist())}")
    
    # ========== 服务分析 ==========
    report_content.append("\n【4. 服务分析】")
    report_content.append("\n◆ 配送员客户评分TOP3:")
    top3_score = results['配送员评分排行'].head(3)
    for cid, score in top3_score.items():
        report_content.append(f"  配送员{cid}: {score:.1f}分")
    
    report_content.append(f"\n◆ 评分与超时率关联分析:")
    report_content.append(f"  - 相关性系数: {results['评分超时关联']}")
    if results['评分超时关联'] < -0.5:
        report_content.append(f"  - 结论: 超时率与客户评分呈较强负相关，超时越多评分越低")
    elif results['评分超时关联'] < -0.2:
        report_content.append(f"  - 结论: 超时率与客户评分呈较弱负相关")
    else:
        report_content.append(f"  - 结论: 超时率与客户评分无明显线性相关")
    
    # ========== 优化建议 ==========
    report_content.append("\n【5. 配送优化建议】")
    report_content.append("\n■ 效率提升建议:")
    
    # 针对高超时区域建议
    high_overtime_areas = results['区域超时率'][results['区域超时率'] > avg_overtime].index.tolist()
    if high_overtime_areas:
        report_content.append(f"  1. 重点关注高超时区域: {', '.join(high_overtime_areas)}")
        report_content.append(f"     - 建议优化该区域配送路线，增加配送人员配置")
        report_content.append(f"     - 考虑在该区域增设临时配送网点")
    
    report_content.append(f"  2. 配送员绩效管理:")
    report_content.append(f"     - 对效率排名靠前的配送员进行经验分享和奖励")
    report_content.append(f"     - 对超时率较高的配送员进行培训和帮扶")
    
    report_content.append("\n■ 成本优化建议:")
    if results['相关性分析']['配送距离-配送费用'] > 0.5:
        report_content.append(f"  1. 配送距离与费用相关性较高，建议:")
        report_content.append(f"     - 优化路线规划，减少迂回运输")
        report_content.append(f"     - 对远距离订单考虑合并配送，降低单位成本")
    else:
        report_content.append(f"  1. 配送距离与费用相关性较低，建议检查定价机制合理性")
    
    if len(results['高成本低效率订单']) > 0:
        report_content.append(f"  2. 针对高成本低效率订单（共{len(results['高成本低效率订单'])}单）:")
        report_content.append(f"     - 分析该类订单的区域和时间分布特征")
        report_content.append(f"     - 考虑调整该类订单的定价策略或配送模式")
    
    report_content.append("\n■ 服务质量提升建议:")
    if results['评分超时关联'] < -0.3:
        report_content.append(f"  1. 超时率显著影响客户评分，建议:")
        report_content.append(f"     - 加强配送时效管控，建立超时预警机制")
        report_content.append(f"     - 对预计超时的订单提前与客户沟通，降低投诉风险")
    
    report_content.append(f"  2. 建立配送员评分激励机制:")
    report_content.append(f"     - 将客户评分纳入绩效考核指标")
    report_content.append(f"     - 定期开展服务质量培训，提升配送服务水平")
    
    report_content.append("\n" + "=" * 60)
    report_content.append("报告结束")
    report_content.append("=" * 60)
    
    # 保存报告
    with open(f'{OUTPUT_DIR}/{REPORT_FILE}', 'w', encoding='utf-8') as f:
        f.write('\n'.join(report_content))
    
    # 保存清洗后数据
    df.to_excel(f'{OUTPUT_DIR}/{CLEANED_DATA_FILE}', index=False, engine='openpyxl')
    
    print_log(f"[INFO] 分析报告已保存: {OUTPUT_DIR}/{REPORT_FILE}")
    print_log(f"[INFO] 清洗后数据已保存: {OUTPUT_DIR}/{CLEANED_DATA_FILE}")
    
    # 打印报告摘要到控制台
    print_log("\n" + "=" * 60)
    print_log("分析报告摘要")
    print_log("=" * 60)
    print_log(f"有效订单数: {len(df)}")
    print_log(f"平均超时率: {avg_overtime}%")
    print_log(f"配送距离-费用相关性: {results['相关性分析']['配送距离-配送费用']}")
    print_log(f"高成本低效率订单: {len(results['高成本低效率订单'])}单")
    print_log("=" * 60)

# ==================== 主函数 ====================
def main():
    """
    主函数：执行完整分析流程
    """
    # 清空运行日志
    with open('run.log', 'w', encoding='utf-8') as f:
        f.write('')
    
    print_log("=" * 60)
    print_log("物流配送效率分析工具 v1.0")
    print_log("=" * 60)
    
    try:
        # 1. 读取数据
        df_raw = read_data(INPUT_FILE)
        
        # 2. 数据清洗
        df_clean = clean_data(df_raw)
        
        # 3. 数据分析
        results = analyze_data(df_clean)
        
        # 4. 可视化
        create_visualizations(df_clean, results)
        
        # 5. 生成报告
        generate_report(df_clean, results)
        
        print_log("\n[SUCCESS] 分析流程完成！")
        print_log(f"[INFO] 所有结果已保存到目录: {os.path.abspath(OUTPUT_DIR)}")
        
    except Exception as e:
        print_log(f"\n[ERROR] 分析过程出错: {str(e)}")
        print_log(traceback.format_exc())
        raise

if __name__ == '__main__':
    main()
