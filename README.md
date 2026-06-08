# wps-calendar-xlsx-to-ics

将 WPS 日历导出的 xlsx 文件转换为标准的 ICS 日历文件，可导入到 Google Calendar、Nextcloud、Outlook 等日历应用。

## 安装依赖

```bash
pip install pandas openpyxl
```

## 使用方法

1. 将 WPS 日历导出的 xlsx 文件放到脚本同目录
2. 修改 `xlsx_to_ics.py` 中的配置（如无需自定义可直接运行）：

```python
FILES = []           # 留空自动扫描目录中所有 .xlsx 文件
LOCAL_UTC_OFFSET_HOURS = 8   # 时区偏移，默认 Asia/Shanghai
```

3. 运行脚本：

```bash
python xlsx_to_ics.py
```

4. 生成的 `.ics` 文件在同目录下，导入到你的日历应用即可。

## xlsx 表格格式

适用于 WPS 日历导出的格式：

| 列 0 | 列 1 | 列 2 | 列 3 |
|------|------|------|------|
| 开始时间 | 结束时间 | 标题 | 所属日历 |

- 第 1 行为元数据行，脚本自动跳过
- 支持两种时间格式：
  - `2026/03/05 09:00` — 带时间的普通事件
  - `2026/03/05` — 全天事件
- 可同时处理多个 xlsx 文件，每个文件对应生成一个 ics

## 注意事项

- 非全天事件的时间会转换为 UTC（带 `Z` 后缀），确保在任意时区正确显示
- 全天事件的 DTEND 按 RFC 5545 规范设为结束日期下一天
- Windows 下写入文件已处理 `\r\n` 换行符问题，避免导入失败
