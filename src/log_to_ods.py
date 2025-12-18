import os
import re
import pandas as pd
from openpyxl.utils import get_column_letter  # 用于获取列号字母 A, B, C...
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

# ================= 配置区域 =================
CURRENT_FILE_PATH = os.path.abspath(__file__)
PROJECT_ROOT = os.path.dirname(os.path.dirname(CURRENT_FILE_PATH))

RAW_LOGS_DIR = os.path.join(PROJECT_ROOT, 'data', 'raw_logs')
ODS_OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'output', 'ods')

os.makedirs(ODS_OUTPUT_DIR, exist_ok=True)

TARGET_KEYWORD = "阶段完成"
LOG_PATTERN = re.compile(
    r"\[(\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2})\].*?【阶段完成】.*?已完成(.*?)，.*?耗时[：:]\s*(\d+:\d+:\d+).*?已保存到[：:]\s*(.*)$"
)


# ================= 功能函数 =================

def clean_text_for_excel(text):
    if isinstance(text, str):
        return ILLEGAL_CHARACTERS_RE.sub("", text)
    return text


def apply_excel_styles(writer, sheet_name):
    """
    对指定的 Sheet 应用样式：冻结首行 + 自动调整列宽
    """
    worksheet = writer.sheets[sheet_name]

    # 1. 冻结首行 (A2 表示冻结 A2 上方和左侧的区域，即冻结第一行)
    worksheet.freeze_panes = 'A2'

    # 2. 自动调整列宽
    for column in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)  # 获取列字母，如 A, B

        # 遍历该列所有单元格，找到最长的内容
        for cell in column:
            try:
                if cell.value:
                    cell_len = len(str(cell.value))
                    # 考虑到中文字符宽度，稍微给多一点权重（可选）
                    # 简单处理：直接取长度
                    if cell_len > max_length:
                        max_length = cell_len
            except:
                pass

        # 设置宽度：基础长度 + 2个字符余量
        adjusted_width = (max_length + 2)

        # 限制最大宽度为 80，防止“原日志内容”太长导致没法看
        # 限制最小宽度为 10，防止标题被遮挡
        final_width = max(10, min(adjusted_width, 80))

        worksheet.column_dimensions[column_letter].width = final_width


def run_task():
    print(f"Checking raw logs directory: {RAW_LOGS_DIR}")

    true_data_list = []
    false_data_list = []

    stats = {
        "total_keyword_lines": 0,
        "true_captured_lines": 0,
        "false_dropped_lines": 0
    }

    for root, dirs, files in os.walk(RAW_LOGS_DIR):
        source_name = os.path.basename(root)
        if root == RAW_LOGS_DIR:
            continue

        for file in files:
            file_path = os.path.join(root, file)
            try:
                with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                    lines = f.readlines()

                for line in lines:
                    line = line.strip()
                    if not line:
                        continue

                    if TARGET_KEYWORD in line:
                        stats["total_keyword_lines"] += 1
                        cleaned_line = clean_text_for_excel(line)
                        match = LOG_PATTERN.search(cleaned_line)

                        if match:
                            stats["true_captured_lines"] += 1
                            video_path = match.group(4).strip()
                            video_name = os.path.basename(video_path)
                            true_data_list.append({
                                "来源": source_name,
                                "日志时间": match.group(1),
                                "视频名": video_name,
                                "阶段名": match.group(2).strip(),
                                "阶段耗时": match.group(3),
                                "原日志内容": cleaned_line
                            })
                        else:
                            stats["false_dropped_lines"] += 1
                            false_data_list.append({
                                "来源": source_name,
                                "原日志内容": cleaned_line,
                                "原因": "正则不匹配"
                            })
            except Exception as e:
                print(f"读取文件出错 {file_path}: {e}")

    # ================= 保存 True.xlsx (带样式) =================
    true_excel_path = os.path.join(ODS_OUTPUT_DIR, 'true.xlsx')

    # 即使数据为空，也要创建带表头的空 DataFrame
    if true_data_list:
        df_true = pd.DataFrame(true_data_list)
        cols = ["来源", "日志时间", "视频名", "阶段名", "阶段耗时", "原日志内容"]
        df_true = df_true[cols]
    else:
        df_true = pd.DataFrame(columns=["来源", "日志时间", "视频名", "阶段名", "阶段耗时", "原日志内容"])

    # 使用 ExcelWriter 上下文管理器来保存并应用样式
    with pd.ExcelWriter(true_excel_path, engine='openpyxl') as writer:
        df_true.to_excel(writer, index=False, sheet_name='Sheet1')
        apply_excel_styles(writer, 'Sheet1')

    print(f"✅ ODS True 保存完毕: {true_excel_path}")

    # ================= 保存 False.xlsx (带样式) =================
    false_excel_path = os.path.join(ODS_OUTPUT_DIR, 'false.xlsx')

    df_stats = pd.DataFrame([
        {"统计项": "日志里出现'阶段完成'总数", "数值": stats["total_keyword_lines"]},
        {"统计项": "True.xlsx 提取行数", "数值": stats["true_captured_lines"]},
        {"统计项": "False (清洗失败) 行数", "数值": stats["false_dropped_lines"]}
    ])

    if false_data_list:
        df_false_detail = pd.DataFrame(false_data_list)
    else:
        df_false_detail = pd.DataFrame(columns=["来源", "原日志内容", "原因"])

    with pd.ExcelWriter(false_excel_path, engine='openpyxl') as writer:
        # Sheet 1: 失败明细
        df_false_detail.to_excel(writer, sheet_name='清洗失败明细', index=False)
        apply_excel_styles(writer, '清洗失败明细')

        # Sheet 2: 统计概览
        df_stats.to_excel(writer, sheet_name='统计概览', index=False)
        apply_excel_styles(writer, '统计概览')

    print(f"✅ ODS False 保存完毕: {false_excel_path}")


if __name__ == "__main__":
    run_task()