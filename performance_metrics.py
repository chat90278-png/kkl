# -*- coding: utf-8 -*-
"""
performance_metrics.py — KKL çalışma zamanı ölçüm yardımcıları.

Uygulamanın ana akışını değiştirmeden dosya boyutu, okuma/analiz süreleri,
üretilen çıktı boyutları ve temel üretim sayaçlarını toplar. Ölçümler sunum veya
sonradan inceleme için JSON raporu olarak dışa aktarılabilir.
"""

from __future__ import annotations

import json
import os
import threading
import time
from contextlib import contextmanager
from datetime import datetime
from typing import Any, Dict, Iterator, List, Optional


def _utc_iso_now() -> str:
    return datetime.utcnow().replace(microsecond=0).isoformat() + "Z"


def _safe_basename(path: str) -> str:
    try:
        return os.path.basename(path)
    except Exception:
        return str(path or "")


def file_size_bytes(path: str) -> int:
    try:
        return int(os.path.getsize(path))
    except Exception:
        return 0


def format_bytes(num_bytes: Any) -> str:
    try:
        value = float(num_bytes or 0)
    except (TypeError, ValueError):
        value = 0.0
    units = ("B", "KB", "MB", "GB", "TB")
    idx = 0
    while value >= 1024 and idx < len(units) - 1:
        value /= 1024.0
        idx += 1
    if idx == 0:
        return f"{int(value)} {units[idx]}"
    return f"{value:.2f} {units[idx]}"


def format_duration(seconds: Any) -> str:
    try:
        sec = float(seconds or 0)
    except (TypeError, ValueError):
        sec = 0.0
    if sec < 1:
        return f"{sec * 1000:.0f} ms"
    if sec < 60:
        return f"{sec:.2f} sn"
    minutes = int(sec // 60)
    rest = sec - minutes * 60
    return f"{minutes} dk {rest:.1f} sn"


class PerformanceRun:
    """Tek bir KTD → KKL üretim oturumu için hafif metrik toplayıcı."""

    def __init__(self, source_file: str = "", output_dir: str = "") -> None:
        self.session_id = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.source_file = os.path.abspath(source_file) if source_file else ""
        self.output_dir = os.path.abspath(output_dir) if output_dir else ""
        self.started_at = _utc_iso_now()
        self.ended_at: Optional[str] = None
        self._started_perf = time.perf_counter()
        self._lock = threading.Lock()
        self.events: List[Dict[str, Any]] = []
        self.sheets: Dict[str, Dict[str, Any]] = {}
        self.outputs: List[Dict[str, Any]] = []
        self.selection: Dict[str, Any] = {}
        self.source_info = self._file_info(self.source_file)

    @staticmethod
    def _file_info(path: str) -> Dict[str, Any]:
        if not path:
            return {"path": "", "name": "", "size_bytes": 0, "size_human": "0 B"}
        size = file_size_bytes(path)
        return {
            "path": os.path.abspath(path),
            "name": _safe_basename(path),
            "size_bytes": size,
            "size_human": format_bytes(size),
        }

    def elapsed(self) -> float:
        return time.perf_counter() - self._started_perf

    @contextmanager
    def timed(self, name: str, category: str = "genel", **details: Any) -> Iterator[Dict[str, Any]]:
        started = time.perf_counter()
        payload: Dict[str, Any] = {}
        try:
            yield payload
        finally:
            payload.update(details)
            self.record_event(name, category=category, duration_seconds=time.perf_counter() - started, **payload)

    def record_event(self, name: str, category: str = "genel", duration_seconds: Optional[float] = None, **details: Any) -> None:
        event = {
            "at": _utc_iso_now(),
            "elapsed_seconds": round(self.elapsed(), 6),
            "category": category,
            "name": name,
            "details": details,
        }
        if duration_seconds is not None:
            event["duration_seconds"] = round(float(duration_seconds), 6)
            event["duration_human"] = format_duration(duration_seconds)
        with self._lock:
            self.events.append(event)

    def record_selection(self, sheet_count: int, queue_count: int, tip_summary: str = "") -> None:
        with self._lock:
            self.selection = {
                "selected_sheet_count": int(sheet_count or 0),
                "selected_queue_count": int(queue_count or 0),
                "tip_summary": tip_summary,
            }

    def record_sheet(self, sheet_name: str, **metrics: Any) -> None:
        if not sheet_name:
            return
        with self._lock:
            current = self.sheets.setdefault(sheet_name, {"sheet_name": sheet_name})
            current.update(metrics)

    def record_output(self, **metrics: Any) -> None:
        path = metrics.get("output_path") or metrics.get("path") or ""
        if path:
            size = file_size_bytes(str(path))
            metrics.setdefault("output_file", _safe_basename(str(path)))
            metrics.setdefault("output_size_bytes", size)
            metrics.setdefault("output_size_human", format_bytes(size))
        with self._lock:
            self.outputs.append(metrics)

    def finish(self) -> Dict[str, Any]:
        self.ended_at = _utc_iso_now()
        return self.to_dict()

    def to_dict(self) -> Dict[str, Any]:
        total_duration = self.elapsed()
        with self._lock:
            sheets = list(self.sheets.values())
            outputs = list(self.outputs)
            events = list(self.events)
            selection = dict(self.selection)
        return {
            "session_id": self.session_id,
            "started_at": self.started_at,
            "ended_at": self.ended_at,
            "total_duration_seconds": round(total_duration, 6),
            "total_duration_human": format_duration(total_duration),
            "source_file": self.source_info,
            "output_dir": self.output_dir,
            "selection": selection,
            "totals": {
                "sheet_count": len(sheets),
                "output_count": len(outputs),
                "total_output_size_bytes": sum(int(o.get("output_size_bytes") or 0) for o in outputs),
                "total_output_size_human": format_bytes(sum(int(o.get("output_size_bytes") or 0) for o in outputs)),
                "total_physical_rows": sum(int(o.get("physical_rows") or 0) for o in outputs),
                "total_prepared_rows": sum(int(o.get("prepared_rows") or 0) for o in outputs),
            },
            "sheets": sheets,
            "outputs": outputs,
            "events": events,
        }

    def save_json(self, output_dir: Optional[str] = None) -> str:
        target_dir = os.path.abspath(output_dir or self.output_dir or os.getcwd())
        os.makedirs(target_dir, exist_ok=True)
        path = os.path.join(target_dir, f"kkl_performans_{self.session_id}.json")
        data = self.finish()
        with open(path, "w", encoding="utf-8") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=2)
        return path

    def summary_lines(self, max_outputs: int = 5) -> List[str]:
        data = self.to_dict()
        totals = data["totals"]
        lines = [
            f"Performans özeti: kaynak {data['source_file']['name']} ({data['source_file']['size_human']}) · toplam süre {data['total_duration_human']}",
            f"Okunan sheet: {totals['sheet_count']} · üretilen çıktı: {totals['output_count']} · fiziksel satır: {totals['total_physical_rows']} · çıktı boyutu: {totals['total_output_size_human']}",
        ]
        for out in data["outputs"][:max_outputs]:
            lines.append(
                f"  - {out.get('output_file', '?')}: {out.get('physical_rows', 0)} fiziksel satır, "
                f"{out.get('output_size_human', '0 B')}, toplam {format_duration(out.get('total_duration_seconds', 0))}"
            )
        remaining = max(0, len(data["outputs"]) - max_outputs)
        if remaining:
            lines.append(f"  - … ve {remaining} çıktı daha")
        return lines
