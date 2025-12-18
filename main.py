import os
import sys
import time

# 将 src 目录加入模块搜索路径
sys.path.append(os.path.join(os.path.dirname(__file__), 'src'))

# 导入所有模块
try:
    from src import log_to_ods        # 1. 采集
    from src import ods_to_dwd1       # 2. 清洗
    from src import dwd1_to_dwd2      # 3. 序列校验 (已修复)
    from src import dwd2_to_dwd3      # 4. 格式转换
    from src import dwd3_to_dws       # 5. 宽表透视
    from src import dws_to_ads        # 6. 分析绘图
except ImportError as e:
    print(f"❌ 导入模块失败: {e}")
    sys.exit(1)

def print_separator(step_name):
    print("\n" + "="*60)
    print(f"🚀 正在执行: {step_name}")
    print("="*60)

def main():
    start_total = time.time()
    print("LogWarehouseCleaning ETL 主流程启动")

    # 1. ODS
    print_separator("1. Log -> ODS")
    log_to_ods.run_task()

    # 2. DWD1
    print_separator("2. ODS -> DWD1")
    ods_to_dwd1.run_task()

    # 3. DWD2 (序列校验)
    print_separator("3. DWD1 -> DWD2 (Seq Check)")
    dwd1_to_dwd2.run_task()

    # 4. DWD3 (中文还原)
    print_separator("4. DWD2 -> DWD3")
    dwd2_to_dwd3.run_task()

    # 5. DWS (透视+总时长)
    print_separator("5. DWD3 -> DWS")
    dwd3_to_dws.run_task()

    # 6. ADS (报表)
    print_separator("6. DWS -> ADS")
    dws_to_ads.run_task()

    duration = time.time() - start_total
    print("\n" + "="*60)
    print(f"✅✅✅ 任务全部完成！总耗时: {duration:.2f} 秒")

if __name__ == "__main__":
    main()