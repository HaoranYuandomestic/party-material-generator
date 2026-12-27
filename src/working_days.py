"""离线中国工作日日历；只计算已核实年份，不用周一至周五冒充法定工作日。"""
from datetime import date, timedelta

# 国务院办公厅年度节假日安排。范围包含首尾两日；调休上班优先于周末。
CALENDARS = {
    2024: (
        "https://www.gov.cn/zhengce/content/202310/content_6911527.htm",
        "01-01,02-10:02-17,04-04:04-06,05-01:05-05,06-10,09-15:09-17,10-01:10-07",
        "02-04,02-18,04-07,04-28,05-11,09-14,09-29,10-12",
    ),
    2025: (
        "https://www.gov.cn/zhengce/content/202411/content_6986382.htm",
        "01-01,01-28:02-04,04-04:04-06,05-01:05-05,05-31:06-02,10-01:10-08",
        "01-26,02-08,04-27,09-28,10-11",
    ),
    2026: (
        "https://www.gov.cn/zhengce/content/202511/content_7047090.htm",
        "01-01:01-03,02-15:02-23,04-04:04-06,05-01:05-05,06-19:06-21,09-25:09-27,10-01:10-07",
        "01-04,02-14,02-28,05-09,09-20,10-10",
    ),
    2027: (
        "https://www.gov.cn/zhengce/zhengceku/202611/content_7085102.htm",
        "01-01:01-03,02-05:02-13,04-03:04-05,05-01:05-05,06-09,09-15,10-01:10-07",
        "01-31,02-14,05-08,09-26,10-09",
    ),
}


def _expand(year, values):
    days = set()
    for interval in values.split(","):
        bounds = interval.split(":")
        start = date.fromisoformat(f"{year}-{bounds[0]}")
        end = date.fromisoformat(f"{year}-{bounds[-1]}")
        while start <= end:
            days.add(start)
            start += timedelta(days=1)
    return days


_REST = {year: _expand(year, spec[1]) for year, spec in CALENDARS.items()}
_WORK = {year: _expand(year, spec[2]) for year, spec in CALENDARS.items()}


def is_workday(day: date) -> bool:
    if day.year not in CALENDARS:
        raise ValueError(f"尚未配置{day.year}年法定节假日及调休安排，公示结束日期需人工确认")
    if day in _WORK[day.year]:
        return True
    return day.weekday() < 5 and day not in _REST[day.year]


def notice_end(start: date, count: int = 5) -> date:
    """起始日若为工作日计为第1天，否则从之后首个工作日开始计数。"""
    if isinstance(count, bool) or not isinstance(count, int) or count < 1:
        raise ValueError("工作日数必须为正整数")
    day = start
    while True:
        if is_workday(day):
            count -= 1
            if count == 0:
                return day
        day += timedelta(days=1)
