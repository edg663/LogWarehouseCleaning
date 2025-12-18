import os
import sys
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from scipy.stats import norm
from openpyxl.utils import get_column_letter

# ================= 配置区域 =================
CURRENT_FILE_PATH = os.path.abspath(__file__)
PROJECT_ROOT = os.path.dirname(os.path.dirname(CURRENT_FILE_PATH))

# 输入：DWS 层数据 (已经是宽表了)
INPUT_FILE = os.path.join(PROJECT_ROOT, 'output', 'dws', 'true.xlsx')

# 输出目录
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'output', 'ads')
IMG_DIR = os.path.join(OUTPUT_DIR, 'img')

os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(IMG_DIR, exist_ok=True)

# 定义需要分析的阶段顺序
STAGE_ORDER = [
    "视频抽帧",
    "视频分镜",
    "分镜首帧提取",
    "所有分镜首帧的原始帧召回",
    "基于召回结果裁剪原片"
]

# ================= 绘图配置 (解决中文乱码) =================
plt.rcParams['axes.unicode_minus'] = False
if sys.platform.startswith('win'):
    plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei']
else:
    plt.rcParams['font.sans-serif'] = ['Arial Unicode MS', 'PingFang SC']


# ================= 功能函数 =================

def apply_excel_styles(writer, sheet_name):
    """应用冻结首行和自动列宽"""
    try:
        worksheet = writer.sheets[sheet_name]
        worksheet.freeze_panes = 'A2'
        for column in worksheet.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            for cell in column:
                try:
                    if cell.value:
                        cell_len = len(str(cell.value))
                        # 中文估算宽度
                        if isinstance(cell.value, str):
                            cell_len = len(cell.value.encode('utf-8')) // 1.5
                        max_length = max(max_length, cell_len)
                except:
                    pass
            worksheet.column_dimensions[column_letter].width = max(10, min(max_length + 2, 60))
    except Exception:
        pass


def plot_stage_distribution(series, stage_name, save_folder):
    """
    绘制单个阶段的耗时分布图 (直方图 + 正态拟合曲线)
    """
    # 过滤掉 0 或空值 (有些阶段可能耗时极短或者是补的0)
    data = series[series > 0].dropna()

    if len(data) < 5:
        return  # 样本太少不画

    plt.figure(figsize=(10, 6), dpi=100)

    # 1. 直方图
    plt.hist(
        data,
        bins=30,
        density=True,
        alpha=0.6,
        color='#5DADE2',
        edgecolor='white',
        label='实际分布'
    )

    # 2. 正态拟合
    mu, std = norm.fit(data)
    xmin, xmax = plt.xlim()
    x = np.linspace(xmin, xmax, 100)
    p = norm.pdf(x, mu, std)

    plt.plot(
        x,
        p,
        'r--',
        linewidth=2,
        label=rf'拟合曲线 ($\mu={mu:.1f}, \sigma={std:.1f}$)'
    )

    # 3. P90 线
    p90 = np.percentile(data, 90)
    plt.axvline(p90, color='orange', linestyle=':', linewidth=2, label=f'P90: {p90:.1f}s')

    plt.title(f'耗时分布: {stage_name}', fontsize=14)
    plt.xlabel('耗时 (秒)', fontsize=12)
    plt.ylabel('概率密度', fontsize=12)
    plt.legend()
    plt.grid(True, alpha=0.3, linestyle='--')

    # 保存
    safe_name = str(stage_name).replace('/', '_').replace('\\', '_')
    img_path = os.path.join(save_folder, f'{safe_name}.png')
    plt.savefig(img_path)
    plt.close()
    print(f"    📊 图表已保存: {os.path.basename(img_path)}")


def run_task():
    print(f"Reading DWS data: {INPUT_FILE}")
    if not os.path.exists(INPUT_FILE):
        print("⚠️ 输入文件不存在")
        return

    # 直接读取宽表 (因为 DWS 已经转置好了)
    df_wide = pd.read_excel(INPUT_FILE)
    if df_wide.empty:
        return

    print(">>> [ADS层] 正在进行统计分析与可视化...")

    # 确认哪些阶段列在表里实际存在
    existing_stages = [col for col in STAGE_ORDER if col in df_wide.columns]

    # 准备要分析的列：所有存在的阶段 + 总时长
    # 注意：DWS层生成的列名是 "总时长"，所以这里用 "总时长"
    metrics_cols = existing_stages.copy()
    if '总时长' in df_wide.columns:
        metrics_cols.append('总时长')

    analysis_results = []

    # 循环分析每一列
    for col in metrics_cols:
        series = df_wide[col]
        # 计算统计指标
        stats = series.describe(percentiles=[0.5, 0.9, 0.95])

        analysis_results.append({
            '阶段/项目': col,
            '样本数': int(stats['count']),
            '平均值(Mean)': round(stats['mean'], 2),
            '中位数(P50)': round(stats['50%'], 2),
            'P90(90%覆盖)': round(stats['90%'], 2),
            'P95(极值预估)': round(stats['95%'], 2),
            '最小值': round(stats['min'], 2),
            '最大值': round(stats['max'], 2),
            '标准差': round(stats['std'], 2)
        })

        # 画图
        try:
            plot_stage_distribution(series, col, IMG_DIR)
        except Exception as e:
            print(f"    ⚠️ 画图失败 ({col}): {e}")

    # 生成 Excel 报告
    report_df = pd.DataFrame(analysis_results)

    # 调整列顺序
    report_cols = [
        '阶段/项目', '平均值(Mean)', 'P90(90%覆盖)', '样本数',
        '中位数(P50)', 'P95(极值预估)', '最大值', '标准差'
    ]
    # 防止某些列不存在报错
    final_report_cols = [c for c in report_cols if c in report_df.columns]
    report_df = report_df[final_report_cols]

    final_report_path = os.path.join(OUTPUT_DIR, '最终耗时分析报告.xlsx')

    try:
        with pd.ExcelWriter(final_report_path, engine='openpyxl') as writer:
            # Sheet 1: 统计摘要
            report_df.to_excel(writer, sheet_name='统计摘要', index=False)
            apply_excel_styles(writer, '统计摘要')

            # Sheet 2: 视频耗时详情 (直接把 DWS 的宽表放进来作为明细)
            df_wide.to_excel(writer, sheet_name='视频耗时详情', index=False)
            apply_excel_styles(writer, '视频耗时详情')

        print(f"\n✅ ADS 最终报告已生成: {final_report_path}")
        print(f"✅ 统计图表目录: {IMG_DIR}")

    except Exception as e:
        print(f"❌ 保存报告失败: {e}")


if __name__ == "__main__":
    run_task()