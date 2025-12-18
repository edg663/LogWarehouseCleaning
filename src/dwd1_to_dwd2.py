import os
import pandas as pd
from openpyxl.utils import get_column_letter

# ================= 配置区域 =================
CURRENT_FILE_PATH = os.path.abspath(__file__)
PROJECT_ROOT = os.path.dirname(os.path.dirname(CURRENT_FILE_PATH))

INPUT_FILE = os.path.join(PROJECT_ROOT, 'output', 'dwd', 'true.xlsx')
OUTPUT_TRUE2 = os.path.join(PROJECT_ROOT, 'output', 'dwd', 'true2.xlsx')
OUTPUT_FALSE = os.path.join(PROJECT_ROOT, 'output', 'dwd', 'false.xlsx')

TARGET_SEQUENCE = [1, 2, 3, 4, 5]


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


def process_group_sequence(group):
    """
    在分组中查找 **所有** 完整的 1->2->3->4->5 序列。
    只要顺序对、步骤全，全部保留。
    """
    group = group.reset_index(drop=True)
    stages = group['阶段序号'].tolist()

    seq_len = len(TARGET_SEQUENCE)
    data_len = len(stages)

    valid_indices = set()

    # === 扫描逻辑：从头到尾寻找所有匹配 ===
    i = 0
    while i <= data_len - seq_len:
        # 检查当前切片是否等于 [1, 2, 3, 4, 5]
        if stages[i: i + seq_len] == TARGET_SEQUENCE:
            # 找到了一组！将这5行的索引标记为有效
            for offset in range(seq_len):
                valid_indices.add(i + offset)
            # 跳过这5行，继续找下一组
            i += seq_len
        else:
            i += 1

    # === 分流数据 ===
    if valid_indices:
        # 提取有效行
        valid_df = group.iloc[sorted(list(valid_indices))].copy()

        # 提取无效行
        all_indices = set(range(data_len))
        invalid_indices_set = all_indices - valid_indices

        if invalid_indices_set:
            invalid_df = group.iloc[sorted(list(invalid_indices_set))].copy()
            invalid_df['原因'] = "冗余数据(被后续完整流程覆盖)或流程中断"
        else:
            invalid_df = pd.DataFrame()

        return valid_df, invalid_df

    else:
        # === 连一组完整的都没找到 ===
        invalid_df = group.copy()
        current_set = set(stages)
        missing = set(TARGET_SEQUENCE) - current_set
        if missing:
            reason = f"流程缺失: 少了阶段 {sorted(list(missing))}"
        else:
            reason = "顺序错乱(虽包含1-5但无法组成连续序列)"
        invalid_df['原因'] = reason
        return None, invalid_df


def run_task():
    print(f"Reading DWD Level 1 data: {INPUT_FILE}")

    if not os.path.exists(INPUT_FILE):
        print("⚠️ 输入文件不存在")
        return

    df = pd.read_excel(INPUT_FILE)
    if df.empty: return

    # 1. 严格排序
    print("正在排序 (视频 > 用户 > 时间 > 阶段)...")
    df.sort_values(
        by=['视频名', '用户', '日志时间', '阶段序号'],
        ascending=[True, True, True, True],
        inplace=True
    )

    print("正在执行序列匹配校验 (保留所有完整的 1-5 流程)...")

    valid_rows_list = []
    invalid_rows_list = []

    grouped = df.groupby(['用户', '视频名'])

    for (user, video), group in grouped:
        valid_df, invalid_df = process_group_sequence(group)

        if valid_df is not None:
            valid_rows_list.append(valid_df)

        if invalid_df is not None and not invalid_df.empty:
            invalid_rows_list.append(invalid_df)

    # ================= 输出 True2 =================
    if valid_rows_list:
        df_true2 = pd.concat(valid_rows_list)
        with pd.ExcelWriter(OUTPUT_TRUE2, engine='openpyxl') as writer:
            df_true2.to_excel(writer, index=False, sheet_name='Sheet1')
            apply_excel_styles(writer, 'Sheet1')
        print(f"✅ DWD True2 已保存: {OUTPUT_TRUE2} (共 {len(df_true2)} 行)")
    else:
        print("⚠️ 没有数据通过序列校验")
        pd.DataFrame(columns=df.columns).to_excel(OUTPUT_TRUE2, index=False)

    # ================= 输出 False =================
    if invalid_rows_list:
        df_false_new = pd.concat(invalid_rows_list)
        cols = list(df_false_new.columns)
        if '原因' in cols:
            cols.remove('原因')
            cols.insert(0, '原因')
            df_false_new = df_false_new[cols]

        mode = 'a' if os.path.exists(OUTPUT_FALSE) else 'w'
        if_sheet_exists = 'replace' if mode == 'a' else None

        try:
            with pd.ExcelWriter(OUTPUT_FALSE, engine='openpyxl', mode=mode, if_sheet_exists=if_sheet_exists) as writer:
                sheet_name = '完整性校验失败'
                df_false_new.to_excel(writer, index=False, sheet_name=sheet_name)
                apply_excel_styles(writer, sheet_name)
            print(f"✅ DWD False 已更新: {OUTPUT_FALSE}")
        except Exception as e:
            print(f"⚠️ 写入 False 失败: {e}")
            df_false_new.to_excel(OUTPUT_FALSE.replace('.xlsx', '_seq_error.xlsx'), index=False)


if __name__ == "__main__":
    run_task()