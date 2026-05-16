import os
import time
import threading
import logging
import gc
import tracemalloc
from dataclasses import dataclass, field
from typing import Optional, Dict, List

logger = logging.getLogger(__name__)

try:
    import psutil
    HAS_PSUTIL = True
except ImportError:
    HAS_PSUTIL = False


@dataclass
class ResourceSnapshot:
    timestamp: float
    cpu_percent: float
    memory_rss_mb: float
    memory_vms_mb: float
    disk_read_mb: float
    disk_write_mb: float
    io_read_count: int
    io_write_count: int
    thread_count: int
    handle_count: int


@dataclass
class ConversionMetrics:
    input_path: str
    output_path: str
    file_size_mb: float
    conversion_type: str
    duration_seconds: float
    peak_memory_mb: float
    avg_cpu_percent: float
    peak_cpu_percent_info: float
    avg_memory_mb: float
    total_disk_read_mb: float
    total_disk_write_mb: float
    snapshots: List[ResourceSnapshot] = field(default_factory=list)


class ResourceMonitor:
    def __init__(self, sampling_interval: float = 0.5):
        self.sampling_interval = sampling_interval
        self._process = None
        self._stop_event = threading.Event()
        self._monitor_thread: Optional[threading.Thread] = None
        self._snapshots: List[ResourceSnapshot] = []
        self._lock = threading.Lock()
        self._start_time: float = 0
        self._initial_io: Optional[Dict] = None
        self._peak_memory: float = 0
        self._peak_cpu: float = 0
        self._memory_leak_samples: List[float] = []

    def _get_process(self):
        if self._process is None:
            try:
                self._process = psutil.Process(os.getpid())
            except Exception:
                pass
        return self._process

    def _get_io_counters(self):
        if not HAS_PSUTIL:
            return None
        proc = self._get_process()
        if proc is None:
            return None
        try:
            return proc.io_counters()
        except Exception:
            return None

    def _snapshot(self) -> ResourceSnapshot:
        proc = self._get_process()
        cpu = 0.0
        memory_rss = 0.0
        memory_vms = 0.0
        thread_count = 0
        handle_count = 0
        disk_read_mb = 0.0
        disk_write_mb = 0.0
        io_read_count = 0
        io_write_count = 0

        if proc is not None and HAS_PSUTIL:
            try:
                with proc.oneshot():
                    cpu = proc.cpu_percent()
                    mem = proc.memory_info()
                    memory_rss = mem.rss / (1024 * 1024)
                    memory_vms = mem.vms / (1024 * 1024)
                    thread_count = proc.num_threads()
                    try:
                        handle_count = proc.num_handles()
                    except Exception:
                        handle_count = 0

                    io_counters = proc.io_counters()
                    if io_counters and self._initial_io:
                        delta_read = io_counters.read_bytes - self._initial_io["read_bytes"]
                        delta_write = io_counters.write_bytes - self._initial_io["write_bytes"]
                        disk_read_mb = delta_read / (1024 * 1024)
                        disk_write_mb = delta_write / (1024 * 1024)
                        io_read_count = io_counters.read_count
                        io_write_count = io_counters.write_count
                    elif io_counters:
                        disk_read_mb = io_counters.read_bytes / (1024 * 1024)
                        disk_write_mb = io_counters.write_bytes / (1024 * 1024)
                        io_read_count = io_counters.read_count
                        io_write_count = io_counters.write_count
            except Exception:
                pass

        if memory_rss > self._peak_memory:
            self._peak_memory = memory_rss
        if cpu > self._peak_cpu:
            self._peak_cpu = cpu

        self._memory_leak_samples.append(memory_rss)

        return ResourceSnapshot(
            timestamp=time.time(),
            cpu_percent=cpu,
            memory_rss_mb=memory_rss,
            memory_vms_mb=memory_vms,
            disk_read_mb=disk_read_mb,
            disk_write_mb=disk_write_mb,
            io_read_count=io_read_count,
            io_write_count=io_write_count,
            thread_count=thread_count,
            handle_count=handle_count,
        )

    def start(self):
        self._stop_event.clear()
        self._snapshots.clear()
        self._memory_leak_samples.clear()
        self._peak_memory = 0
        self._peak_cpu = 0
        self._start_time = time.time()

        io_counters = self._get_io_counters()
        if io_counters:
            self._initial_io = {
                "read_bytes": io_counters.read_bytes,
                "write_bytes": io_counters.write_bytes,
            }
        else:
            self._initial_io = {"read_bytes": 0, "write_bytes": 0}

        if HAS_PSUTIL:
            proc = self._get_process()
            if proc:
                try:
                    proc.cpu_percent()
                except Exception:
                    pass

        self._monitor_thread = threading.Thread(target=self._monitor_loop, daemon=True)
        self._monitor_thread.start()

    def stop(self) -> ConversionMetrics:
        self._stop_event.set()
        if self._monitor_thread and self._monitor_thread.is_alive():
            self._monitor_thread.join(timeout=3)

        return self._compute_metrics()

    def _monitor_loop(self):
        while not self._stop_event.is_set():
            snapshot = self._snapshot()
            with self._lock:
                self._snapshots.append(snapshot)
            time.sleep(self.sampling_interval)

    def _compute_metrics(self) -> ConversionMetrics:
        with self._lock:
            snapshots = list(self._snapshots)

        duration = time.time() - self._start_time
        if not snapshots:
            return ConversionMetrics(
                input_path="", output_path="", file_size_mb=0,
                conversion_type="", duration_seconds=duration,
                peak_memory_mb=0, avg_cpu_percent=0, peak_cpu_percent_info=0,
                avg_memory_mb=0, total_disk_read_mb=0, total_disk_write_mb=0,
                snapshots=snapshots,
            )

        peak_memory = max(s.memory_rss_mb for s in snapshots) if snapshots else 0
        avg_cpu = sum(s.cpu_percent for s in snapshots) / len(snapshots) if snapshots else 0
        peak_cpu = max(s.cpu_percent for s in snapshots) if snapshots else 0
        avg_memory = sum(s.memory_rss_mb for s in snapshots) / len(snapshots) if snapshots else 0

        last = snapshots[-1] if snapshots else None
        total_disk_read = last.disk_read_mb if last else 0
        total_disk_write = last.disk_write_mb if last else 0

        return ConversionMetrics(
            input_path="", output_path="", file_size_mb=0,
            conversion_type="", duration_seconds=duration,
            peak_memory_mb=peak_memory, avg_cpu_percent=avg_cpu,
            peak_cpu_percent_info=peak_cpu, avg_memory_mb=avg_memory,
            total_disk_read_mb=total_disk_read, total_disk_write_mb=total_disk_write,
            snapshots=snapshots,
        )

    def get_current_snapshot(self):
        return self._snapshot()

    def detect_memory_leak(self, threshold_growth_mb: float = 50.0) -> Optional[str]:
        if len(self._memory_leak_samples) < 10:
            return None

        recent = self._memory_leak_samples[-10:]
        older = self._memory_leak_samples[-30:-10] if len(self._memory_leak_samples) >= 30 else self._memory_leak_samples[:-10]

        if not older:
            return None

        recent_avg = sum(recent) / len(recent)
        older_avg = sum(older) / len(older)
        growth = recent_avg - older_avg

        if growth > threshold_growth_mb:
            return (
                f"检测到潜在内存增长: 近期均值 {recent_avg:.1f}MB vs 早期均值 {older_avg:.1f}MB "
                f"(增长 {growth:.1f}MB)"
            )
        return None

    def force_garbage_collection(self):
        gc.collect()
        gc.collect()

    @property
    def peak_memory_mb(self) -> float:
        return self._peak_memory

    @property
    def peak_cpu_percent(self) -> float:
        return self._peak_cpu

    @staticmethod
    def get_system_memory_info() -> Dict[str, float]:
        if not HAS_PSUTIL:
            return {}
        try:
            mem = psutil.virtual_memory()
            return {
                "total_gb": mem.total / (1024 ** 3),
                "available_gb": mem.available / (1024 ** 3),
                "used_percent": mem.percent,
            }
        except Exception:
            return {}

    @staticmethod
    def get_system_cpu_count() -> int:
        return os.cpu_count() or 1


class MetricsCollector:
    def __init__(self):
        self._metrics: List[ConversionMetrics] = []
        self._lock = threading.Lock()

    def add(self, metrics: ConversionMetrics):
        with self._lock:
            self._metrics.append(metrics)

    def get_summary(self) -> Dict:
        with self._lock:
            if not self._metrics:
                return {}
            total = len(self._metrics)
            durations = [m.duration_seconds for m in self._metrics]
            peak_mems = [m.peak_memory_mb for m in self._metrics]
            avg_cpus = [m.avg_cpu_percent for m in self._metrics]
            successes = total

            return {
                "total_conversions": total,
                "success_count": successes,
                "failure_count": total - successes,
                "avg_duration_sec": sum(durations) / total,
                "max_duration_sec": max(durations),
                "min_duration_sec": min(durations),
                "avg_peak_memory_mb": sum(peak_mems) / total,
                "max_peak_memory_mb": max(peak_mems),
                "avg_cpu_percent": sum(avg_cpus) / total,
                "max_cpu_percent": max(avg_cpus),
                "details": [self._metric_to_dict(m) for m in self._metrics],
            }

    def _metric_to_dict(self, m: ConversionMetrics) -> Dict:
        return {
            "file": os.path.basename(m.input_path),
            "size_mb": m.file_size_mb,
            "type": m.conversion_type,
            "duration_sec": round(m.duration_seconds, 2),
            "peak_memory_mb": round(m.peak_memory_mb, 1),
            "avg_cpu_percent": round(m.avg_cpu_percent, 1),
            "peak_cpu_percent": round(m.peak_cpu_percent_info, 1),
            "avg_memory_mb": round(m.avg_memory_mb, 1),
            "disk_read_mb": round(m.total_disk_read_mb, 1),
            "disk_write_mb": round(m.total_disk_write_mb, 1),
        }

    def clear(self):
        with self._lock:
            self._metrics.clear()
