"""
Recap logged at the end of a run: duration, what was processed and how fast.

    recap = RunRecap(logger)
    ...
    recap.log({"files downloaded": 120}, size_bytes=52_428_800)
    -> Recap: 2 min 05 s, 120 files downloaded (57.6/min), 50.0 MB (409.6 KB/s)
"""

import time

# Below this, a rate means nothing (and could divide by zero).
MIN_SECONDS_FOR_RATE = 1


def format_duration(seconds):
    """3725.4 -> '1 h 02 min 05 s'."""
    seconds = int(round(seconds))
    hours, rest = divmod(seconds, 3600)
    minutes, seconds = divmod(rest, 60)
    if hours:
        return f"{hours} h {minutes:02d} min {seconds:02d} s"
    if minutes:
        return f"{minutes} min {seconds:02d} s"
    return f"{seconds} s"


def format_bytes(n):
    """Binary units, as monitoring.py: 1536 -> '1.5 KB'."""
    for unit in ["B", "KB", "MB", "GB"]:
        if n < 1024:
            return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} TB"


class RunRecap:
    """Starts timing when created; log() writes the recap line."""

    def __init__(self, logger, clock=time.monotonic):
        self.logger = logger
        self._clock = clock
        self._start = clock()

    def log(self, counts=None, size_bytes=None):
        """
        Log one recap line and return its values. counts maps a label to a
        number ({"files downloaded": 120}), each given a rate per minute;
        size_bytes, when given, a volume and a rate per second.
        """
        seconds = self._clock() - self._start
        timed = seconds >= MIN_SECONDS_FOR_RATE
        parts = [format_duration(seconds)]
        recap = {"duration_seconds": round(seconds, 1)}

        for label, count in (counts or {}).items():
            if timed:
                per_minute = count / seconds * 60
                parts.append(f"{count} {label} ({per_minute:.1f}/min)")
                recap[label] = {"count": count, "per_minute": round(per_minute, 1)}
            else:
                parts.append(f"{count} {label}")
                recap[label] = {"count": count}

        if size_bytes is not None:
            recap["bytes"] = size_bytes
            if timed:
                per_second = size_bytes / seconds
                parts.append(
                    f"{format_bytes(size_bytes)} ({format_bytes(per_second)}/s)"
                )
                recap["bytes_per_second"] = round(per_second)
            else:
                parts.append(format_bytes(size_bytes))

        self.logger.info("Recap: " + ", ".join(parts))
        return recap
