import os
import re
import pandas as pd
from openpyxl.utils import get_column_letter

# ================= 配置区域 =================
CURRENT_FILE_PATH = os.path.abspath(__file__)
PROJECT_ROOT = os.path.dirname(os.path.dirname(CURRENT_FILE_PATH))

ODS_INPUT_FILE = os.path.join(PROJECT_ROOT, 'output', 'ods', 'true.xlsx')
DWD_OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'output', 'dwd')

os.makedirs(DWD_OUTPUT_DIR, exist_ok=True)

# 阶段映射字典 (Key: 中文名, Value: 序号)
STAGE_MAPPING = {
    "视频抽帧": 1,
    "视频分镜": 2,
    "分镜首帧提取": 3,
    "所有分镜首帧的原始帧召回": 4,
    "基于召回结果裁剪原片": 5
}

# ================= 功能函数 =================

def apply_excel_styles(writer, sheet_name):
    """应用冻结首行和自动列宽样式"""
    worksheet = writer.sheets[sheet_name]
    worksheet.freeze_panes = 'A2'
    for column in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)
        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        worksheet.column_dimensions[column_letter].width = max(10, min(max_length + 2, 80))


def normalize_user_name(source_name):
    """
    清洗用户名：去掉末尾的 log, logs, _log 等
    """
    if not isinstance(source_name, str):
        return str(source_name)

    return re.sub(r'[\s_]*logs?$', '', source_name, flags=re.IGNORECASE).strip()


def run_task():
    print(f"Reading ODS data from: {ODS_INPUT_FILE}")

    if not os.path.exists(ODS_INPUT_FILE):
        print("⚠️ ODS 文件不存在，请先运行 log_to_ods.py")
        return

    try:
        df_ods = pd.read_excel(ODS_INPUT_FILE)
    except Exception as e:
        print(f"读取 ODS 文件失败: {e}")
        return

    if df_ods.empty:
        print("⚠️ ODS 数据为空，跳过 DWD 处理")
        return

    # 1. 规范化用户名
    df_ods['用户'] = df_ods['来源'].apply(normalize_user_name)

    # 2. 阶段映射
    df_ods['阶段序号'] = df_ods['阶段名'].map(STAGE_MAPPING)

    # 3. 只保留阶段映射成功的数据
    df_true = df_ods[df_ods['阶段序号'].notna()].copy()
    df_true['阶段序号'] = df_true['阶段序号'].astype(int)

    # 4. 筛选需要的列
    required_columns = ["用户", "日志时间", "视频名", "阶段序号", "阶段耗时"]
    final_columns = [col for col in required_columns if col in df_true.columns]
    df_true = df_true[final_columns]

    # ================= 保存 True.xlsx =================
    true_excel_path = os.path.join(DWD_OUTPUT_DIR, 'true.xlsx')
    with pd.ExcelWriter(true_excel_path, engine='openpyxl') as writer:
        df_true.to_excel(writer, index=False, sheet_name='Sheet1')
        apply_excel_styles(writer, 'Sheet1')

    print(f"✅ DWD True 保存完毕: {true_excel_path} (共 {len(df_true)} 条)")


if __name__ == "__main__":
    run_task()
