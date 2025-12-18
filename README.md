
# LogWarehouseCleaning - 日志数仓清洗与分析系统

本项目是一个基于 Python 的 ETL（Extract, Transform, Load）数据处理管道。它旨在处理非结构化的视频处理日志，将其转化为结构化数据，并按照数仓分层架构（ODS -> DWD -> DWS -> ADS）进行清洗、校验、汇总和可视化分析。

## 🏗 项目架构

项目严格遵循数据仓库分层设计：

* **ODS (贴源层)**: 原始日志正则提取，保留原始痕迹。
* **DWD (明细层)**: 数据标准化、维度映射、**核心业务流程完整性校验**（1-5 阶段序列检查）。
* **DWS (汇总层)**: 数据转置（行转列宽表），计算业务指标（总耗时）。
* **ADS (应用层)**: 统计分析（P90/P95/均值），生成分布直方图与最终汇报 Excel。

## 📂 目录结构

LogWarehouseCleaning/
├── data/
│   └── raw_logs/           # [输入] 存放原始日志文件（支持多级目录）
├── output/                 # [输出] 各层级的处理结果
│   ├── ods/                # ODS层：初步提取结果 (true/false.xlsx)
│   ├── dwd/                # DWD层：清洗与序列校验结果
│   ├── dws/                # DWS层：宽表与聚合结果
│   └── ads/                # ADS层：最终分析报告与图表
│       └── img/            # 生成的耗时分布统计图
├── src/                    # [源码] ETL 处理脚本
│   ├── log_to_ods.py
│   ├── ods_to_dwd1.py
│   ├── dwd1_to_dwd2.py
│   ├── dwd2_to_dwd3.py
│   ├── dwd3_to_dws.py
│   └── dws_to_ads.py
├── main.py                 # [入口] 全流程调度脚本
├── requirements.txt        # 依赖库列表
└── README.md               # 项目说明文档

## 🚀 快速开始

### 1. 环境准备

确保已安装 Python 3.8+。建议使用虚拟环境：

```bash
python -m venv .venv
.venv\Scripts\activate   # Windows
pip install -r requirements.txt
```

### 2. 准备数据

将你的日志文件夹放入 `data/raw_logs/` 目录下。

### 3. 运行程序

```bash
python main.py
```

程序将依次执行 6 个步骤，并在控制台输出进度。

## 📊 数据流转详解

### 1. ODS 层 (Log -> ODS)
* **输入**: `data/raw_logs` 下的文本日志。
* **逻辑**: 使用正则表达式提取 `时间`、`阶段名`、`耗时`、`视频路径`。
* **输出**:
  * `true.xlsx`: 匹配成功的有效日志。
  * `false.xlsx`: 格式错误的日志。

### 2. DWD 层 (ODS -> DWD)
* **DWD1 (标准化)**: 去除用户名后缀，映射阶段名为数字序号。
* **DWD2 (序列校验)**: 使用滑动窗口算法保留完整的 `1->2->3->4->5` 流程。
* **DWD3 (格式化)**: 数字序号还原为中文阶段名，并将 `HH:MM:SS` 转换为秒数。

### 3. DWS 层 (DWD -> DWS)
* 数据透视，将纵表转换为宽表。
* 计算总时长 = 5 个阶段耗时之和。
* 输出包含用户、视频名、各阶段耗时、总时长。

### 4. ADS 层 (DWS -> ADS)
* 统计分析：样本数、均值、中位数(P50)、P90/P95、最大最小值、标准差。
* 绘制耗时分布直方图和正态拟合曲线。
* 输出 `最终耗时分析报告.xlsx` 和 `output/ads/img/` 图表。

## 🛠️ 依赖库
* pandas
* openpyxl
* matplotlib
* scipy
* numpy

## 📝 常见问题
* `false.xlsx` 中出现“冗余数据”：日志重试或重复尝试会被标记。
* P90 表示 90% 的任务在该时间内完成，衡量性能稳定性。
