import os
import io
import time
import gc
import weakref
import logging
import threading
from typing import Optional, Callable, Any, Generator, List
from pathlib import Path

logger = logging.getLogger(__name__)


CHUNK_SIZE_DEFAULT = 2 * 1024 * 1024

MEMORY_LIMIT_PERCENT = 80
MEMORY_CHECK_INTERVAL = 1.0


class MemoryGuard:
    def __init__(self, limit_percent: float = MEMORY_LIMIT_PERCENT):
        self.limit_percent = limit_percent
        self._check_timer: Optional[threading.Timer] = None
        self._on_pressure: Optional[Callable[[], None]] = None
        self._stop_event = threading.Event()
        self._lock = threading.Lock()
        self._leak_candidates: List[weakref.ref] = []
        self._freed_objects: int = 0
        self._last_log_time: float = 0

    def set_pressure_callback(self, callback: Callable[[], None]):
        self._on_pressure = callback

    def start_monitoring(self, interval: float = MEMORY_CHECK_INTERVAL):
        self._stop_event.clear()
        self._schedule_check(interval)

    def stop_monitoring(self):
        self._stop_event.set()
        if self._check_timer:
            self._check_timer.cancel()

    def _schedule_check(self, interval: float):
        if self._stop_event.is_set():
            return
        self._check_timer = threading.Timer(interval, self._memory_check, args=[interval])
        self._check_timer.daemon = True
        self._check_timer.start()

    def _memory_check(self, interval: float):
        try:
            import psutil
            mem = psutil.virtual_memory()
            if mem.percent > self.limit_percent:
                now = time.time()
                if now - self._last_log_time > 30:
                    logger.warning(
                        f"Memory pressure detected: {mem.percent:.1f}% used "
                        f"(limit: {self.limit_percent}%), triggering emergency GC"
                    )
                    self._last_log_time = now
                self._emergency_cleanup()
                if self._on_pressure:
                    self._on_pressure()
        except ImportError:
            pass
        finally:
            self._schedule_check(interval)

    def _emergency_cleanup(self):
        freed = 0
        for ref in self._leak_candidates[:]:
            obj = ref()
            if obj is not None and hasattr(obj, 'close'):
                try:
                    obj.close()
                    freed += 1
                except Exception:
                    pass
            elif obj is None:
                self._leak_candidates.remove(ref)
                self._freed_objects += 1

        gc.collect()
        gc.collect()

        if freed > 0:
            logger.info(f"Emergency cleanup: freed {freed} objects")

    def track_object(self, obj: Any):
        try:
            self._leak_candidates.append(weakref.ref(obj, self._on_object_freed))
        except TypeError:
            pass

    def _on_object_freed(self, ref):
        with self._lock:
            self._freed_objects += 1
            try:
                self._leak_candidates.remove(ref)
            except ValueError:
                pass

    @property
    def tracked_count(self) -> int:
        with self._lock:
            return len(self._leak_candidates)

    @property
    def freed_count(self) -> int:
        with self._lock:
            return self._freed_objects


class StreamedFileReader:
    def __init__(self, file_path: str, chunk_size: int = CHUNK_SIZE_DEFAULT):
        self.file_path = file_path
        self.chunk_size = chunk_size
        self._file_size = os.path.getsize(file_path)
        self._bytes_read = 0

    @property
    def total_size(self) -> int:
        return self._file_size

    @property
    def progress(self) -> float:
        if self._file_size == 0:
            return 100.0
        return (self._bytes_read / self._file_size) * 100

    def read_chunks(self) -> Generator[bytes, None, None]:
        self._bytes_read = 0
        with open(self.file_path, 'rb') as f:
            while True:
                chunk = f.read(self.chunk_size)
                if not chunk:
                    break
                self._bytes_read += len(chunk)
                yield chunk

    def read_in_memory(self) -> bytes:
        chunk_parts = []
        for chunk in self.read_chunks():
            chunk_parts.append(chunk)
        return b''.join(chunk_parts)


class Pdf2DocxStreamConverter:
    def __init__(self, pdf_path: str, progress_callback: Optional[Callable[[int, str], None]] = None):
        self.pdf_path = pdf_path
        self.progress_callback = progress_callback
        self._cv = None

    def _report(self, pct: int, msg: str):
        if self.progress_callback:
            self.progress_callback(pct, msg)

    def convert(self, output_path: str) -> str:
        from pdf2docx import Converter as PDFConverter

        self._report(5, "正在流式解析PDF结构...")

        cv = PDFConverter(self.pdf_path)
        self._cv = cv

        self._report(10, "PDF结构解析完成，开始逐页转换...")

        cv.convert(output_path, start=0, end=None)
        cv.close()
        self._cv = None
        cv = None

        self._report(95, "流式转换完成")
        return output_path

    def close(self):
        if self._cv is not None:
            try:
                self._cv.close()
            except Exception:
                pass
            self._cv = None


class DocxToPdfStreamConverter:
    def __init__(self, docx_path: str, progress_callback: Optional[Callable[[int, str], None]] = None):
        self.docx_path = docx_path
        self.progress_callback = progress_callback
        self._doc = None
        self._elements: List = []
        self._total_elements = 0

    def _report(self, pct: int, msg: str):
        if self.progress_callback:
            self.progress_callback(pct, msg)

    def parse_streaming(self, batch_size: int = 50):
        from docx import Document

        self._report(5, "正在流式解析Word文档...")

        self._doc = Document(self.docx_path)

        total_paras = len(self._doc.paragraphs)
        self._total_elements = total_paras

        self._report(8, f"文档共 {total_paras} 个段落，开始分批处理...")

        for i in range(0, total_paras, batch_size):
            batch_end = min(i + batch_size, total_paras)
            batch = self._doc.paragraphs[i:batch_end]

            for para in batch:
                text = para.text.strip()
                if not text:
                    self._elements.append(('spacer', None))
                else:
                    style_name = para.style.name.lower() if para.style and para.style.name else ''
                    is_heading = 'heading' in style_name
                    safe_text = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                    self._elements.append(('text', (safe_text, is_heading)))

            pct = 10 + int(80 * batch_end / max(total_paras, 1))
            self._report(pct, f"已解析段落 {batch_end}/{total_paras}...")

            if batch_end < total_paras:
                del batch
                gc.collect()

        self._report(90, "文档解析完成，开始构建PDF...")

    def get_elements(self):
        return self._elements

    def close(self):
        self._elements.clear()
        self._elements = []
        if self._doc is not None:
            del self._doc
            self._doc = None
        gc.collect()


class ObjectPool:
    def __init__(self, factory: Callable[[], Any], max_size: int = 10,
                 reset_func: Optional[Callable[[Any], None]] = None):
        self._factory = factory
        self._max_size = max_size
        self._reset_func = reset_func
        self._pool: List[Any] = []
        self._in_use: set = set()
        self._lock = threading.Lock()

    def acquire(self) -> Any:
        with self._lock:
            if self._pool:
                obj = self._pool.pop()
            else:
                obj = self._factory()
            self._in_use.add(id(obj))
            return obj

    def release(self, obj: Any):
        with self._lock:
            obj_id = id(obj)
            if obj_id in self._in_use:
                self._in_use.discard(obj_id)
            if len(self._pool) < self._max_size:
                if self._reset_func:
                    self._reset_func(obj)
                self._pool.append(obj)
            else:
                if hasattr(obj, 'close'):
                    try:
                        obj.close()
                    except Exception:
                        pass
                del obj

    def clear(self):
        with self._lock:
            for obj in self._pool:
                if hasattr(obj, 'close'):
                    try:
                        obj.close()
                    except Exception:
                        pass
            self._pool.clear()
            self._in_use.clear()
            gc.collect()

    @property
    def pool_size(self) -> int:
        with self._lock:
            return len(self._pool)

    @property
    def in_use_count(self) -> int:
        with self._lock:
            return len(self._in_use)


class MemoryEfficientWriter:
    def __init__(self, output_path: str, max_buffer_mb: int = 16):
        self.output_path = output_path
        self.max_buffer_size = max_buffer_mb * 1024 * 1024
        self._buffer = io.BytesIO()

    def write(self, data: bytes):
        self._buffer.write(data)
        if self._buffer.tell() > self.max_buffer_size:
            self._flush()

    def _flush(self):
        with open(self.output_path, 'ab') as f:
            f.write(self._buffer.getvalue())
        self._buffer.seek(0)
        self._buffer.truncate(0)

    def finalize(self):
        if self._buffer.tell() > 0:
            self._flush()
        self._buffer.close()
        del self._buffer


class LeakDetector:
    def __init__(self, sample_interval: int = 10):
        self.sample_interval = sample_interval
        self._operation_count = 0
        self._memory_samples: List[float] = []
        self._start_memory: float = 0
        self._enabled = False

    def start(self):
        self._enabled = True
        self._operation_count = 0
        self._memory_samples.clear()
        try:
            import psutil
            self._start_memory = psutil.Process(os.getpid()).memory_info().rss / (1024 * 1024)
        except ImportError:
            self._start_memory = 0

    def record(self):
        if not self._enabled:
            return
        self._operation_count += 1
        if self._operation_count % self.sample_interval == 0:
            try:
                import psutil
                mem = psutil.Process(os.getpid()).memory_info().rss / (1024 * 1024)
                self._memory_samples.append(mem)
            except ImportError:
                pass

    def check(self) -> Optional[str]:
        if len(self._memory_samples) < 3:
            return None

        first_third = self._memory_samples[:len(self._memory_samples) // 3]
        last_third = self._memory_samples[-len(self._memory_samples) // 3:]

        avg_first = sum(first_third) / len(first_third)
        avg_last = sum(last_third) / len(last_third)
        growth = avg_last - avg_first

        if growth > 50:
            return f"Potential memory leak detected: +{growth:.1f} MB over {len(self._memory_samples)} samples"
        return None

    def stop(self) -> Optional[str]:
        self._enabled = False
        return self.check()
