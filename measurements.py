"""Shared experiment records, independent of instrument sampling times."""
import math
import re


RECORDS = {
    "glucose": ("血糖", {"value": "血糖"}),
    "tdcRecords": ("TDC", {"value": "TDC"}),
    "bloodPressure": ("血压", {"sbp": "收缩压", "dbp": "舒张压"}),
    "coreTemperature": ("腋下核心温度", {"value": "腋下核心温度"}),
    "heartRate": ("心率", {"value": "心率"}),
    "heartHeight": ("相对心脏高度", {"value": "相对心脏高度(cm)"}),
}


def validate_records(project, *, exporting=False):
    for key, (label, fields) in RECORDS.items():
        points = project.setdefault(key, [])
        if not isinstance(points, list):
            raise ValueError(f"{label}记录须为列表")
        for index, point in enumerate(points, 1):
            row = f"{label}第 {index} 条"
            if not isinstance(point, dict):
                raise ValueError(f"{row}格式无效")
            time = point.setdefault("time", "")
            # Older glucose records may contain seconds.
            if not isinstance(time, str) or (time and not re.fullmatch(
                    r"(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?", time)):
                raise ValueError(f"{row}时间无效，请输入 HH:MM")
            for field, title in fields.items():
                value = point.setdefault(field, "")
                if exporting and (not time or value == ""):
                    raise ValueError(f"请补全{row}的时间和{title}或删除空行")
                if value == "":
                    continue
                try:
                    number = float(value)
                except (ValueError, TypeError, OverflowError):
                    raise ValueError(f"{row}{title}无效") from None
                if isinstance(value, bool) or not math.isfinite(number):
                    raise ValueError(f"{row}{title}无效")
                point[field] = number
