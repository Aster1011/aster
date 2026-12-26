from __future__ import annotations

import calendar
import csv
import html
import os
import re
from urllib.parse import quote
from datetime import date, datetime, time, timedelta
from pathlib import Path
from uuid import uuid4

from flask import Flask, Response, abort, request, send_file
from openpyxl import load_workbook


APP_DIR = Path(__file__).resolve().parent
GENERATED_DIR = APP_DIR / "generated"
UPLOAD_DIR = APP_DIR / "uploads"
app = Flask(__name__)

SHIFT_MAP = {
    "白": {"title": "白班", "periods": [(time(8, 0), time(11, 30)), (time(14, 0), time(17, 0))]},
    "中": {"title": "中班", "periods": [(time(11, 30), time(14, 0)), (time(17, 0), time(21, 30))]},
    "研": {"title": "科研班", "all_day": True},
    "北": {"title": "江北", "periods": [(time(8, 0), time(11, 30)), (time(14, 0), time(17, 0))]},
    "普": {"title": "普放", "periods": [(time(8, 0), time(11, 30)), (time(14, 0), time(17, 0))]},
    "三": {"title": "三维", "periods": [(time(8, 0), time(11, 30)), (time(14, 0), time(17, 0))]},
    "胃": {"title": "胃肠", "periods": [(time(8, 0), time(11, 30)), (time(14, 0), time(17, 0))]},
    "胃肠": {"title": "胃肠", "periods": [(time(8, 0), time(11, 30)), (time(14, 0), time(17, 0))]},
    "夜": {"title": "大夜", "periods": [(time(17, 0), time(8, 0))]},
    "大夜": {"title": "大夜", "periods": [(time(17, 0), time(8, 0))]},
}


def is_red_font(cell) -> bool:
    color = cell.font.color
    return bool(color and color.type == "rgb" and color.rgb and color.rgb.upper().endswith("FF0000"))


def safe_name(value: str) -> str:
    cleaned = re.sub(r"[^\w\u4e00-\u9fff.-]+", "_", value.strip())
    return cleaned or "排班"


def ics_escape(value: str) -> str:
    return value.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def fold_line(line: str) -> str:
    if len(line.encode("utf-8")) <= 73:
        return line
    parts = []
    current = ""
    for char in line:
        candidate = current + char
        if len(candidate.encode("utf-8")) > 73:
            parts.append(current)
            current = " " + char
        else:
            current = candidate
    parts.append(current)
    return "\r\n".join(parts)


def fmt_dt(dt: datetime) -> str:
    return dt.strftime("%Y%m%dT%H%M%S")


def fmt_date(d: date) -> str:
    return d.strftime("%Y%m%d")


def fmt_periods(periods) -> str:
    return "，".join(
        f"{start:%H:%M}-{'次日' if end <= start else ''}{end:%H:%M}"
        for start, end in periods
    )


def event_title(code: str, is_red: bool) -> str:
    title = SHIFT_MAP.get(code, {}).get("title", code)
    if is_red:
        return ("普" if code == "普" else title) + "（红）"
    return title


def find_person_row(ws, person: str, name_col: int) -> int:
    for row in range(1, ws.max_row + 1):
        value = ws.cell(row, name_col).value
        if isinstance(value, str) and value.strip().startswith(person):
            return row
    raise ValueError(f"没有在姓名列找到：{person}")


def read_schedule(xlsx_path: Path, person: str, year: int, month: int) -> list[dict]:
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb.active
    name_col, date_row = (4, 2) if ws["D2"].value == "姓名" else (1, 1)
    person_row = find_person_row(ws, person, name_col)
    days = calendar.monthrange(year, month)[1]
    rows = []
    for day in range(1, days + 1):
        col = day + name_col
        cell = ws.cell(person_row, col)
        code = cell.value
        if isinstance(code, str):
            code = code.strip()
        rows.append({
            "date": date(year, month, day),
            "weekday": ws.cell(date_row + 1, col).value,
            "source_header": ws.cell(date_row, col).value,
            "code": code or "",
            "is_red": is_red_font(cell),
        })
    return rows


def build_files(xlsx_path: Path, person: str, year: int, month: int, combine_periods: bool) -> tuple[Path, Path, int]:
    rows = read_schedule(xlsx_path, person, year, month)
    GENERATED_DIR.mkdir(parents=True, exist_ok=True)
    base = f"{safe_name(person)}_{year}年{month:02d}月排班"
    csv_path = GENERATED_DIR / f"{base}_核对表.csv"
    ics_path = GENERATED_DIR / f"{base}_导入日历.ics"

    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=["日期", "星期", "表头原数字", "班次代码", "日历标题", "起止时间", "实际时段", "备注"],
        )
        writer.writeheader()
        for item in rows:
            code = item["code"]
            title = span = actual = note = ""
            if code and code != "空":
                shift = SHIFT_MAP.get(code)
                title = event_title(code, item["is_red"])
                if shift and shift.get("all_day"):
                    span = actual = "全天"
                elif shift:
                    periods = shift["periods"]
                    actual = fmt_periods(periods)
                    span = fmt_periods([(periods[0][0], periods[-1][1])]) if combine_periods else actual
                else:
                    note = "未知班次"
                if item["is_red"]:
                    note = "红字" if not note else note + "，红字"
            writer.writerow({
                "日期": item["date"].isoformat(),
                "星期": item["weekday"],
                "表头原数字": item["source_header"],
                "班次代码": code,
                "日历标题": title,
                "起止时间": span,
                "实际时段": actual,
                "备注": note,
            })

    now = datetime.now().strftime("%Y%m%dT%H%M%S")
    ics_lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//Codex//Schedule Import App//CN",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        f"X-WR-CALNAME:{person} {year}年{month:02d}月排班",
        "X-WR-TIMEZONE:Asia/Shanghai",
        "BEGIN:VTIMEZONE",
        "TZID:Asia/Shanghai",
        "BEGIN:STANDARD",
        "DTSTART:19700101T000000",
        "TZOFFSETFROM:+0800",
        "TZOFFSETTO:+0800",
        "TZNAME:CST",
        "END:STANDARD",
        "END:VTIMEZONE",
    ]

    event_count = 0
    for item in rows:
        code = item["code"]
        if not code or code == "空":
            continue
        shift = SHIFT_MAP.get(code)
        if not shift:
            continue
        title = event_title(code, item["is_red"])
        desc_parts = [f"姓名：{person}", f"原班次代码：{code}"]
        if item["is_red"]:
            desc_parts.append("备注：红字")
        if shift.get("all_day"):
            start_date = item["date"]
            end_date = start_date + timedelta(days=1)
            ics_lines.extend([
                "BEGIN:VEVENT",
                f"UID:{uuid4()}@schedule-app.local",
                f"DTSTAMP:{now}",
                f"SUMMARY:{ics_escape(title)}",
                f"DESCRIPTION:{ics_escape('；'.join(desc_parts))}",
                f"DTSTART;VALUE=DATE:{fmt_date(start_date)}",
                f"DTEND;VALUE=DATE:{fmt_date(end_date)}",
                "END:VEVENT",
            ])
            event_count += 1
            continue

        periods = shift["periods"]
        event_periods = [(periods[0][0], periods[-1][1])] if combine_periods else periods
        if combine_periods and len(periods) > 1:
            desc_parts.append(f"实际时段：{fmt_periods(periods)}")
        for start_time, end_time in event_periods:
            start_dt = datetime.combine(item["date"], start_time)
            end_dt = datetime.combine(item["date"], end_time)
            if end_dt <= start_dt:
                end_dt += timedelta(days=1)
            ics_lines.extend([
                "BEGIN:VEVENT",
                f"UID:{uuid4()}@schedule-app.local",
                f"DTSTAMP:{now}",
                f"SUMMARY:{ics_escape(title)}",
                f"DESCRIPTION:{ics_escape('；'.join(desc_parts))}",
                f"DTSTART;TZID=Asia/Shanghai:{fmt_dt(start_dt)}",
                f"DTEND;TZID=Asia/Shanghai:{fmt_dt(end_dt)}",
                "END:VEVENT",
            ])
            event_count += 1

    ics_lines.append("END:VCALENDAR")
    ics_path.write_text("\r\n".join(fold_line(line) for line in ics_lines) + "\r\n", encoding="utf-8")
    return ics_path, csv_path, event_count


def page(body: str) -> str:
    return f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>排班转日历</title>
<style>
:root {{ color-scheme: light; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; }}
body {{ margin: 0; background: #f6f7f9; color: #1f2328; }}
main {{ max-width: 880px; margin: 0 auto; padding: 32px 20px; }}
h1 {{ font-size: 28px; margin: 0 0 20px; }}
form, .result {{ background: #fff; border: 1px solid #d8dee4; border-radius: 8px; padding: 20px; }}
.grid {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 16px; }}
label {{ display: grid; gap: 6px; font-size: 14px; font-weight: 600; }}
input, button {{ font: inherit; }}
input[type="text"], input[type="number"], input[type="file"] {{ padding: 10px 12px; border: 1px solid #c9d1d9; border-radius: 6px; background: #fff; }}
.check {{ display: flex; align-items: center; gap: 10px; margin: 18px 0; font-weight: 600; }}
button {{ padding: 10px 14px; border: 0; border-radius: 6px; background: #0969da; color: #fff; cursor: pointer; }}
a.button {{ display: inline-block; margin: 10px 10px 0 0; padding: 10px 14px; border-radius: 6px; background: #0969da; color: #fff; text-decoration: none; }}
.muted {{ color: #57606a; font-size: 14px; }}
.error {{ color: #b42318; font-weight: 600; }}
@media (max-width: 680px) {{ .grid {{ grid-template-columns: 1fr; }} }}
</style>
</head>
<body>
<main>
<h1>排班转日历</h1>
{body}
</main>
</body>
</html>"""


FORM = """
<form method="post" enctype="multipart/form-data" action="/generate">
  <div class="grid">
    <label>排班表 .xlsx
      <input type="file" name="schedule" accept=".xlsx" required>
    </label>
    <label>姓名
      <input type="text" name="person" required>
    </label>
    <label>年份
      <input type="number" name="year" value="2026" min="2000" max="2100" required>
    </label>
    <label>月份
      <input type="number" name="month" value="7" min="1" max="12" required>
    </label>
  </div>
  <label class="check">
    <input type="checkbox" name="combine" value="1" checked>
    合并分段班次为一个日历事件
  </label>
  <button type="submit">生成日历文件</button>
  <p class="muted">已内置：白班/江北/普放/三维/胃肠 08:00-11:30、14:00-17:00；中班 11:30-14:00、17:00-21:30；科研班全天。红字班次加注（红）。</p>
</form>
"""


@app.get("/")
def index():
    return Response(page(FORM), mimetype="text/html")


@app.get("/download/<path:name>")
def download(name: str):
    file_path = (GENERATED_DIR / name).resolve()
    if GENERATED_DIR.resolve() not in file_path.parents or not file_path.exists():
        abort(404)
    content_type = "text/calendar; charset=utf-8" if file_path.suffix == ".ics" else "text/csv; charset=utf-8"
    response = send_file(file_path, mimetype=content_type, as_attachment=True, download_name=file_path.name)
    fallback = "schedule" + file_path.suffix
    encoded_name = quote(file_path.name)
    response.headers["Content-Disposition"] = f"attachment; filename={fallback}; filename*=UTF-8''{encoded_name}"
    return response


@app.post("/generate")
def generate():
    try:
        upload = request.files.get("schedule")
        person = request.form.get("person", "").strip()
        year = int(request.form.get("year", "0"))
        month = int(request.form.get("month", "0"))
        combine = request.form.get("combine") == "1"
        if upload is None or upload.filename == "":
            raise ValueError("请上传排班表")
        if not person:
            raise ValueError("请填写姓名")
        if not (1 <= month <= 12):
            raise ValueError("月份需要在 1-12 之间")
        UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
        upload_path = UPLOAD_DIR / f"{uuid4()}.xlsx"
        upload.save(upload_path)
        ics_path, csv_path, count = build_files(upload_path, person, year, month, combine)
        body = f"""
<div class="result">
  <p>已生成 {count} 个日历事件。</p>
  <a class="button" href="/download/{html.escape(ics_path.name)}">下载 .ics 日历文件</a>
  <a class="button" href="/download/{html.escape(csv_path.name)}">下载核对表 CSV</a>
  <p class="muted">合并分段：{"是" if combine else "否"}</p>
</div>
"""
        return Response(page(body + FORM), mimetype="text/html")
    except Exception as exc:
        return Response(page(f'<p class="error">{html.escape(str(exc))}</p>' + FORM), status=400, mimetype="text/html")


def main() -> None:
    port = int(os.environ.get("PORT", "8765"))
    host = os.environ.get("HOST", "127.0.0.1")
    app.run(host=host, port=port)


if __name__ == "__main__":
    main()
