from pathlib import Path

# 日志目录
log_dir = Path(r"D:\Python\LogWarehouseCleaning\data\raw_logs")
keyword = "阶段完成"

def count_keyword_occurrences(directory: Path, keyword: str) -> int:
    count = 0
    for file_path in directory.rglob("*"):  # 遍历目录及子目录
        if file_path.is_file():
            try:
                for line in file_path.read_text(encoding="utf-8", errors="ignore").splitlines():
                    if keyword in line:
                        count += 1
            except Exception as e:
                print(f"读取文件失败: {file_path}, 错误: {e}")
    return count

if __name__ == "__main__":
    total = count_keyword_occurrences(log_dir, keyword)
    print(f"日志中 '{keyword}' 出现的总次数: {total}")
