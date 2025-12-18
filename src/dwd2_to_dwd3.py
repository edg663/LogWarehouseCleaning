import os
import pandas as pd
from openpyxl.utils import get_column_letter

# ================= 配置区域 =================
CURRENT_FILE_PATH = os.path.abspath(__file__)
PROJECT_ROOT = os.path.dirname(os.path.dirname(CURRENT_FILE_PATH))

# 输入：DWD 层最干净的数据 true2.xlsx
INPUT_FILE = os.path.join(PROJECT_ROOT, 'output', 'dwd', 'true2.xlsx')

# 输出：改为 DWD 层结果
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'output', 'dwd')
OUTPUT_FILE = os.path.join(OUTPUT_DIR, 'true_dws.xlsx')

# 确保输出目录存在
os.makedirs(OUTPUT_DIR, exist_ok=True)

# 阶段映射字典 (数字 -> 中文)
STAGE_ID_TO_NAME = {
    1: "视频抽帧",
    2: "视频分镜",
    3: "分镜首帧提取",
    4: "所有分镜首帧的原始帧召回",
    5: "基于召回结果裁剪原片"
}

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
                        max_length = max(max_length, cell_len)
                except:
                    pass
            adjusted_width = (max_length + 2)
            worksheet.column_dimensions[column_letter].width = max(10, min(adjusted_width, 80))
    except Exception:
        pass


def time_str_to_seconds(time_str):
    """
    将 HH:MM:SS 字符串转换为秒数 (int)
    例如: "00:01:30" -> 90
    """
    try:
        if pd.isna(time_str) or not isinstance(time_str, str):
            return 0

        # 处理可能包含中文冒号的情况
        time_str = time_str.replace('：', ':')
        parts = time_str.split(':')

        if len(parts) == 3:
            h, m, s = map(int, parts)
            return h * 3600 + m * 60 + s
        elif len(parts) == 2:
            m, s = map(int, parts)
            return m * 60 + s
        else:
            return 0
    except Exception:
        return 0


def run_task():
    print(f"Reading DWD Level 2 data: {INPUT_FILE}")

    if not os.path.exists(INPUT_FILE):
        print("⚠️ 输入文件不存在，请先运行 dwd1_to_dwd2.py (或确保 true2.xlsx 存在)")
        return

    try:
        df = pd.read_excel(INPUT_FILE)
    except Exception as e:
        print(f"读取失败: {e}")
        return

    if df.empty:
        print("⚠️ 数据为空，跳过处理")
        return

    print("正在进行维度还原和指标计算...")

    # 1. 维度还原：数字 -> 中文阶段名
    df['阶段名'] = df['阶段序号'].map(STAGE_ID_TO_NAME)

    # 2. 指标计算：HH:MM:SS -> 秒数
    df['阶段耗时（秒）'] = df['阶段耗时'].apply(time_str_to_seconds)

    # 3. 列筛选与重排序
    required_columns = [
        "用户",
        "日志时间",
        "视频名",
        "阶段名",
        "阶段耗时",
        "阶段耗时（秒）"
    ]

    # 确保只取存在的列，防止报错
    final_df = df[required_columns].copy()

    # ================= 保存结果 =================
    try:
        with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
            final_df.to_excel(writer, index=False, sheet_name='Sheet1')
            apply_excel_styles(writer, 'Sheet1')

        print(f"✅ DWD 处理完成，结果已保存: {OUTPUT_FILE}")
        print(f"   共处理行数: {len(final_df)}")

    except Exception as e:
        print(f"❌ 保存文件失败: {e}")


if __name__ == "__main__":
    run_task()
