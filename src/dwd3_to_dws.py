import os
import pandas as pd
from openpyxl.utils import get_column_letter

# ================= 配置区域 =================
CURRENT_FILE_PATH = os.path.abspath(__file__)
PROJECT_ROOT = os.path.dirname(os.path.dirname(CURRENT_FILE_PATH))

# 输入：DWD 层数据 (请确保文件名与上一层输出一致，默认是 true2.xlsx)
INPUT_FILE = os.path.join(PROJECT_ROOT, 'output', 'dwd', 'true2.xlsx')

# 输出：DWS 层结果
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'output', 'dws')
OUTPUT_FILE = os.path.join(OUTPUT_DIR, 'true.xlsx')

os.makedirs(OUTPUT_DIR, exist_ok=True)

# 阶段映射字典
STAGE_MAPPING = {
    1: "视频抽帧",
    2: "视频分镜",
    3: "分镜首帧提取",
    4: "所有分镜首帧的原始帧召回",
    5: "基于召回结果裁剪原片"
}

# 所有的阶段列名 (用于求和)
STAGE_COLUMNS_LIST = [
    "视频抽帧",
    "视频分镜",
    "分镜首帧提取",
    "所有分镜首帧的原始帧召回",
    "基于召回结果裁剪原片"
]

# 最终需要的列顺序 (加上总时长)
FINAL_COLUMNS = [
                    "用户",
                    "视频名"
                ] + STAGE_COLUMNS_LIST + ["总时长"]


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
                        if isinstance(cell.value, str):
                            cell_len = len(cell.value.encode('utf-8')) // 1.5
                        max_length = max(max_length, cell_len)
                except:
                    pass
            adjusted_width = (max_length + 2)
            worksheet.column_dimensions[column_letter].width = max(10, min(adjusted_width, 50))
    except Exception:
        pass


def time_str_to_seconds(time_str):
    """将时间字符串转换为秒数"""
    try:
        if pd.isna(time_str): return 0
        t_str = str(time_str).strip().replace('：', ':')
        parts = t_str.split(':')

        if len(parts) == 3:
            return int(parts[0]) * 3600 + int(parts[1]) * 60 + int(parts[2])
        elif len(parts) == 2:
            return int(parts[0]) * 60 + int(parts[1])
        else:
            return 0
    except:
        return 0


def run_task():
    print(f"Reading DWD Level 2 data: {INPUT_FILE}")

    if not os.path.exists(INPUT_FILE):
        print(f"⚠️ 输入文件不存在: {INPUT_FILE}")
        return

    try:
        df = pd.read_excel(INPUT_FILE)
    except Exception as e:
        print(f"读取失败: {e}")
        return

    if df.empty:
        print("⚠️ 数据为空，跳过处理")
        return

    print("正在进行数据转置与总时长计算...")

    # 1. 转换秒数
    df['seconds'] = df['阶段耗时'].apply(time_str_to_seconds)

    # === 关键修改：生成执行批次ID ===
    # 目的：区分同一用户、同一视频的多次执行记录，防止被合并去重。
    # 逻辑：对于每一个（用户+视频+阶段），计算它是第几次出现。
    df['run_id'] = df.groupby(['用户', '视频名', '阶段序号']).cumcount()

    # 2. 数据透视 (Pivot) -> 变成宽表
    # 关键修改：将 'run_id' 加入 index，这样不同批次的数据就会被分成不同的行
    df_pivot = df.pivot_table(
        index=['用户', '视频名', 'run_id'],
        columns='阶段序号',
        values='seconds',
        aggfunc='first'
    ).reset_index()

    # 3. 重命名阶段列
    df_pivot.rename(columns=STAGE_MAPPING, inplace=True)

    # 4. 确保所有阶段列都存在 (防止缺失补0)
    for col in STAGE_COLUMNS_LIST:
        if col not in df_pivot.columns:
            df_pivot[col] = 0

    # ================= 核心新增逻辑：计算总时长 =================
    # 对 5 个阶段的秒数进行横向求和
    df_pivot['总时长'] = df_pivot[STAGE_COLUMNS_LIST].sum(axis=1)

    # 5. 整理列顺序 (这里会自动丢弃 run_id 列，只保留业务数据)
    df_final = df_pivot[FINAL_COLUMNS].copy()

    # ================= 保存结果 =================
    try:
        with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
            df_final.to_excel(writer, index=False, sheet_name='Sheet1')
            apply_excel_styles(writer, 'Sheet1')

        print(f"✅ DWS 宽表已生成 (含总时长): {OUTPUT_FILE}")
        # 这里输出的数量应该会变回 23020 / 5 = 4604 (假设) 这样的完整数量
        print(f"   共处理视频任务数 (含重复跑): {len(df_final)}")
        print(f"   样例数据:\n{df_final.head(1).to_string(index=False)}")

    except Exception as e:
        print(f"❌ 保存文件失败: {e}")


if __name__ == "__main__":
    run_task()