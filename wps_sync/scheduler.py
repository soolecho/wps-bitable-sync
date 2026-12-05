"""定时调度：按周几 + 指定时间点 / 时间段内按间隔 触发同步。

纯 Python 实现，不依赖 Qt，方便复用和单独验证。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import Callable

WEEKDAY_NAMES = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")


def parse_hhmm(text: str) -> tuple[int, int]:
    """把 'HH:MM' 解析成 (小时, 分钟)。"""
    parts = str(text or "").strip().split(":")
    if len(parts) != 2:
        raise ValueError(f"时间格式应为 HH:MM：{text}")
    hour, minute = int(parts[0]), int(parts[1])
    if not 0 <= hour <= 23 or not 0 <= minute <= 59:
        raise ValueError(f"时间超出范围：{text}")
    return hour, minute


@dataclass
class ScheduleConfig:
    enabled: bool = False
    # 0=周一 … 6=周日；空列表表示每天执行
    weekdays: list[int] = field(default_factory=lambda: list(range(7)))
    times: list[str] = field(default_factory=lambda: ["09:00"])
    interval_enabled: bool = False
    interval_start: str = "09:00"
    interval_end: str = "18:00"
    interval_minutes: int = 60

    @classmethod
    def from_dict(cls, data: object) -> "ScheduleConfig":
        data = data if isinstance(data, dict) else {}
        weekdays_raw = data.get("weekdays")
        if isinstance(weekdays_raw, list):
            weekdays = sorted(
                {
                    int(day)
                    for day in weekdays_raw
                    if str(day).isdigit() and 0 <= int(day) <= 6
                }
            )
        else:
            weekdays = list(range(7))

        times: list[str] = []
        times_raw = data.get("times")
        if isinstance(times_raw, list):
            for text in times_raw:
                try:
                    parse_hhmm(str(text))
                except ValueError:
                    continue
                value = str(text).strip()
                if value not in times:
                    times.append(value)

        try:
            minutes = int(data.get("interval_minutes") or 60)
        except (TypeError, ValueError):
            minutes = 60

        return cls(
            enabled=bool(data.get("enabled")),
            weekdays=weekdays,
            times=sorted(times),
            interval_enabled=bool(data.get("interval_enabled")),
            interval_start=str(data.get("interval_start") or "09:00"),
            interval_end=str(data.get("interval_end") or "18:00"),
            interval_minutes=max(1, minutes),
        )

    def to_dict(self) -> dict:
        return {
            "enabled": self.enabled,
            "weekdays": list(self.weekdays),
            "times": list(self.times),
            "interval_enabled": self.interval_enabled,
            "interval_start": self.interval_start,
            "interval_end": self.interval_end,
            "interval_minutes": self.interval_minutes,
        }


class Scheduler:
    """根据配置判断当前时刻是否该触发同步。

    启动时会把「今天已经过去的时间点」标记为已执行，避免刚打开软件就补跑。
    """

    def __init__(
        self,
        config: ScheduleConfig,
        now_func: Callable[[], datetime] | None = None,
    ) -> None:
        self.config = config
        self._now = now_func or datetime.now
        self._fired: set[str] = set()
        self._day: date | None = None
        self.prime(self._now())

    # ---------------- 内部工具 ----------------

    def _reset_day(self, now: datetime) -> None:
        if self._day != now.date():
            self._day = now.date()
            self._fired.clear()

    def _is_day(self, now: datetime) -> bool:
        return not self.config.weekdays or now.weekday() in self.config.weekdays

    @staticmethod
    def _key(now: datetime, label: str) -> str:
        return f"{now.date().isoformat()}|{label}"

    def _interval_points(self) -> list[str]:
        minutes = int(self.config.interval_minutes or 0)
        if minutes <= 0:
            return []
        try:
            start_h, start_m = parse_hhmm(self.config.interval_start)
            end_h, end_m = parse_hhmm(self.config.interval_end)
        except ValueError:
            return []
        start = start_h * 60 + start_m
        end = end_h * 60 + end_m
        if end < start:
            return []
        return [
            f"{value // 60:02d}:{value % 60:02d}"
            for value in range(start, end + 1, minutes)
        ]

    # ---------------- 对外接口 ----------------

    def prime(self, now: datetime | None = None) -> None:
        """把今天当前时刻之前（含当前分钟）的计划标记为已执行。"""
        now = now or self._now()
        self._reset_day(now)
        if not self.config.enabled or not self._is_day(now):
            return
        current = now.strftime("%H:%M")
        for text in self.config.times:
            if text <= current:
                self._fired.add(self._key(now, f"point:{text}"))
        if self.config.interval_enabled:
            for text in self._interval_points():
                if text <= current:
                    self._fired.add(self._key(now, f"interval:{text}"))

    def due(self, now: datetime | None = None) -> list[str]:
        """返回本次需要触发的原因（空列表表示不触发）。"""
        now = now or self._now()
        if not self.config.enabled:
            return []
        self._reset_day(now)
        if not self._is_day(now):
            return []

        current = now.strftime("%H:%M")
        labels: list[str] = []

        for text in sorted(set(self.config.times)):
            if text != current:
                continue
            key = self._key(now, f"point:{text}")
            if key not in self._fired:
                self._fired.add(key)
                labels.append(f"定时 {text}")

        if self.config.interval_enabled:
            for text in self._interval_points():
                if text != current:
                    continue
                key = self._key(now, f"interval:{text}")
                if key not in self._fired:
                    self._fired.add(key)
                    labels.append(f"间隔 {text}")

        return labels

    def next_run(self, now: datetime | None = None) -> tuple[datetime, str] | None:
        """返回下一次执行时间与说明；未启用时返回 None。"""
        now = now or self._now()
        if not self.config.enabled:
            return None

        candidates = [(text, "定时") for text in self.config.times]
        if self.config.interval_enabled:
            candidates += [(text, "间隔") for text in self._interval_points()]

        base_day = now.date()
        for offset in range(0, 9):
            day = base_day + timedelta(days=offset)
            if self.config.weekdays and day.weekday() not in self.config.weekdays:
                continue
            best: tuple[datetime, str] | None = None
            for text, label in candidates:
                try:
                    hour, minute = parse_hhmm(text)
                except ValueError:
                    continue
                candidate = datetime(day.year, day.month, day.day, hour, minute)
                if candidate <= now:
                    continue
                if best is None or candidate < best[0]:
                    best = (candidate, f"{label} {text}")
            if best is not None:
                return best
        return None
