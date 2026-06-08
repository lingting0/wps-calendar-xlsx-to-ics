"""
将 WPS 日历导出的 xlsx 文件转换为 ICS 文件，可导入到 Google Calendar / Nextcloud 等。

使用方法：
    1. pip install pandas openpyxl
    2. 把 xlsx 文件放在脚本同目录
    3. 修改下方 FILES 列表（不含 .xlsx 后缀）
    4. python xlsx_to_ics.py

xlsx 格式要求（WPS 日历导出格式）：
    无表头，第1行为元数据（脚本自动跳过），第2行起为数据。
    列 0 = 开始时间，列 1 = 结束时间，列 2 = 标题，列 3 = 分类。
    时间格式：YYYY/MM/DD HH:MM 或 YYYY/MM/DD（全天）。
"""

import pandas as pd
from datetime import datetime, date as date_cls, timezone, timedelta
import uuid
import os
import openpyxl.descriptors.base

# ---- 修复 openpyxl 部分版本的兼容问题（datetime.date vs datetime.datetime）----
_convert_original = openpyxl.descriptors.base._convert

def _convert_patched(expected_type, value):
    if expected_type == datetime and isinstance(value, date_cls) and not isinstance(value, datetime):
        value = datetime.combine(value, datetime.min.time())
    return _convert_original(expected_type, value)

openpyxl.descriptors.base._convert = _convert_patched

# ==================== 配置区 ====================
# 需要处理的文件列表（不含 .xlsx 后缀），留空则自动扫描当前目录所有 .xlsx
FILES = []

# 本地时区偏移（小时），用于转换到 UTC
LOCAL_UTC_OFFSET_HOURS = 8  # Asia/Shanghai

# xlsx 列索引（0 起），对应：开始时间、结束时间、标题、分类
COL_START = 0
COL_END = 1
COL_TITLE = 2
COL_CATEGORY = 3
# ================================================

TIME_FMTS = ["%Y/%m/%d %H:%M", "%Y/%m/%d"]


def to_dt(val):
    """单元格值 → naive datetime（不含时区）"""
    if isinstance(val, datetime):
        return val.replace(tzinfo=None)
    if pd.isna(val):
        raise ValueError("时间为空")
    s = str(val).strip()
    for fmt in TIME_FMTS:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    raise ValueError(f"无法解析时间: {s}")


def to_utc_str(dt_naive, is_all_day):
    """本地时间 → UTC 格式化字符串"""
    if is_all_day:
        return dt_naive.strftime("%Y%m%d")
    dt_utc = dt_naive - timedelta(hours=LOCAL_UTC_OFFSET_HOURS)
    return dt_utc.strftime("%Y%m%dT%H%M%SZ")


def escape_ics_text(s):
    """转义 iCalendar 特殊字符"""
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def generate_ics(xlsx_path: str, ics_path: str):
    print(f"处理: {os.path.basename(xlsx_path)}")

    df = pd.read_excel(xlsx_path, header=None, skiprows=1)
    df = df.dropna(subset=[COL_START, COL_END, COL_TITLE], how="all")
    print(f"  共 {len(df)} 条日程")

    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//XLSX2ICS//CN",
    ]

    for _, row in df.iterrows():
        if pd.isna(row[COL_TITLE]):
            continue

        dt_start = to_dt(row[COL_START])
        dt_end = to_dt(row[COL_END])
        title = escape_ics_text(str(row[COL_TITLE]).strip())

        start_str = str(row[COL_START]).strip()
        end_str = str(row[COL_END]).strip()
        is_all_day = (" " not in start_str) and (" " not in end_str)

        lines += [
            "BEGIN:VEVENT",
            f"UID:{uuid.uuid4()}",
            f"DTSTAMP:{datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%SZ')}",
        ]

        if is_all_day:
            lines += [
                f"DTSTART;VALUE=DATE:{to_utc_str(dt_start, True)}",
                f"DTEND;VALUE=DATE:{to_utc_str(dt_end + timedelta(days=1), True)}",
            ]
        else:
            lines += [
                f"DTSTART:{to_utc_str(dt_start, False)}",
                f"DTEND:{to_utc_str(dt_end, False)}",
            ]

        lines.append(f"SUMMARY:{title}")

        if pd.notna(row[COL_CATEGORY]):
            cat = str(row[COL_CATEGORY]).strip()
            if cat and cat != "所属日历":
                lines.append(f"CATEGORIES:{escape_ics_text(cat)}")

        lines.append("END:VEVENT")

    lines.append("END:VCALENDAR")

    # newline="" 防止 Windows 下 \r\n 被二次转换
    with open(ics_path, "w", encoding="utf-8", newline="") as f:
        f.write("\r\n".join(lines))

    print(f"  已生成: {os.path.basename(ics_path)}")


def main():
    base = os.path.dirname(__file__) or "."

    if FILES:
        names = FILES
    else:
        # 自动扫描目录中的 xlsx 文件
        names = [
            os.path.splitext(f)[0]
            for f in os.listdir(base)
            if f.endswith(".xlsx")
        ]

    if not names:
        print("未找到 xlsx 文件，请在 FILES 中指定文件名或放置 xlsx 到脚本同目录。")
        return

    for name in names:
        xlsx_path = os.path.join(base, f"{name}.xlsx")
        ics_path = os.path.join(base, f"{name}.ics")
        if os.path.exists(xlsx_path):
            generate_ics(xlsx_path, ics_path)
        else:
            print(f"跳过: {os.path.basename(xlsx_path)} 不存在")

    print("\n完成!")


if __name__ == "__main__":
    main()
