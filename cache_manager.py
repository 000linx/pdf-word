import os
import io
import time
import hashlib
import shutil
import tempfile
import threading
import logging
from pathlib import Path
from typing import Optional, Dict, Tuple
from dataclasses import dataclass
from collections import OrderedDict

logger = logging.getLogger(__name__)


@dataclass
class CacheEntry:
    file_path: str
    file_size: int
    created_at: float
    last_accessed: float
    access_count: int
    hash_key: str
    conversion_type: str


class TmpfsManager:
    def __init__(self, max_cache_mb: int = 512):
        self.max_cache_bytes = max_cache_mb * 1024 * 1024
        self._temp_dir: Optional[str] = None
        self._current_size: int = 0
        self._lock = threading.Lock()

    def initialize(self):
        base_dir = tempfile.gettempdir()
        self._temp_dir = os.path.join(base_dir, f"pdf_word_tmpfs_{os.getpid()}")
        os.makedirs(self._temp_dir, exist_ok=True)
        logger.info(f"TmpfsManager initialized: {self._temp_dir}")

    def get_temp_path(self, prefix: str = "", suffix: str = "") -> str:
        if self._temp_dir is None:
            self.initialize()
        fd, path = tempfile.mkstemp(prefix=prefix, suffix=suffix, dir=self._temp_dir)
        os.close(fd)
        return path

    def get_temp_dir(self) -> str:
        if self._temp_dir is None:
            self.initialize()
        return self._temp_dir

    def write_bytes(self, data: bytes, prefix: str = "", suffix: str = "") -> str:
        path = self.get_temp_path(prefix, suffix)
        with open(path, 'wb') as f:
            f.write(data)
        with self._lock:
            self._current_size += len(data)
        self._evict_if_needed()
        return path

    def read_bytes(self, path: str) -> bytes:
        with open(path, 'rb') as f:
            return f.read()

    def copy_from_disk(self, source_path: str, prefix: str = "", suffix: str = "") -> str:
        file_size = os.path.getsize(source_path)
        dest = self.get_temp_path(prefix, suffix)
        shutil.copy2(source_path, dest)
        with self._lock:
            self._current_size += file_size
        self._evict_if_needed()
        return dest

    def copy_to_disk(self, source_path: str, dest_path: str):
        shutil.copy2(source_path, dest_path)

    def remove(self, path: str):
        try:
            size = os.path.getsize(path)
            os.remove(path)
            with self._lock:
                self._current_size -= size
        except FileNotFoundError:
            pass
        except Exception as e:
            logger.warning(f"Failed to remove tmpfs file {path}: {e}")

    def _evict_if_needed(self):
        with self._lock:
            if self._current_size <= self.max_cache_bytes:
                return
            excess = self._current_size - int(self.max_cache_bytes * 0.8)
            self._evict_lru(excess)

    def _evict_lru(self, target_bytes: int):
        if self._temp_dir is None:
            return
        try:
            files = []
            for entry in os.scandir(self._temp_dir):
                if entry.is_file():
                    stat = entry.stat()
                    files.append((entry.path, stat.st_mtime, stat.st_size))
            files.sort(key=lambda x: x[1])

            freed = 0
            for path, _, size in files:
                if freed >= target_bytes:
                    break
                try:
                    os.remove(path)
                    freed += size
                except Exception:
                    pass
            self._current_size -= freed
            logger.info(f"Tmpfs eviction: freed {freed / (1024*1024):.1f}MB")
        except Exception as e:
            logger.error(f"Tmpfs eviction error: {e}")

    def cleanup(self):
        if self._temp_dir and os.path.exists(self._temp_dir):
            try:
                shutil.rmtree(self._temp_dir, ignore_errors=True)
                logger.info(f"TmpfsManager cleanup: {self._temp_dir}")
            except Exception as e:
                logger.error(f"Tmpfs cleanup error: {e}")
        self._temp_dir = None
        self._current_size = 0

    @property
    def current_size_mb(self) -> float:
        with self._lock:
            return self._current_size / (1024 * 1024)


class ConversionCache:
    def __init__(self, max_entries: int = 50, max_size_mb: int = 1024):
        self.max_entries = max_entries
        self.max_size_bytes = max_size_mb * 1024 * 1024
        self._cache: OrderedDict[str, CacheEntry] = OrderedDict()
        self._lock = threading.Lock()
        self._tmpfs = TmpfsManager(max_cache_mb=max_size_mb)
        self._hit_count = 0
        self._miss_count = 0

    def initialize(self):
        self._tmpfs.initialize()

    @staticmethod
    def compute_hash(file_path: str, conversion_type: str) -> str:
        hasher = hashlib.sha256()
        hasher.update(os.path.abspath(file_path).encode('utf-8'))
        hasher.update(conversion_type.encode('utf-8'))
        try:
            stat = os.stat(file_path)
            hasher.update(str(stat.st_size).encode('utf-8'))
            hasher.update(str(stat.st_mtime).encode('utf-8'))
        except Exception:
            pass
        return hasher.hexdigest()

    def get(self, file_path: str, conversion_type: str) -> Optional[str]:
        hash_key = self.compute_hash(file_path, conversion_type)

        with self._lock:
            if hash_key not in self._cache:
                self._miss_count += 1
                return None

            entry = self._cache[hash_key]

            try:
                current_mtime = os.path.getmtime(file_path)
            except OSError:
                self._cache.pop(hash_key, None)
                self._miss_count += 1
                return None

            if entry.created_at < current_mtime - 1:
                self._evict_entry(hash_key)
                self._miss_count += 1
                return None

            if not os.path.exists(entry.file_path):
                self._evict_entry(hash_key)
                self._miss_count += 1
                return None

            entry.last_accessed = time.time()
            entry.access_count += 1
            self._cache.move_to_end(hash_key)
            self._hit_count += 1

            return entry.file_path

    def put(self, source_path: str, converted_path: str, conversion_type: str) -> Optional[str]:
        hash_key = self.compute_hash(source_path, conversion_type)

        with self._lock:
            if hash_key in self._cache:
                old_entry = self._cache[hash_key]
                try:
                    if os.path.exists(old_entry.file_path):
                        os.remove(old_entry.file_path)
                except Exception:
                    pass
                self._cache.pop(hash_key)

            while len(self._cache) >= self.max_entries:
                oldest_key = next(iter(self._cache))
                self._evict_entry(oldest_key)

            try:
                cached_path = self._tmpfs.copy_from_disk(
                    converted_path,
                    prefix="cached_",
                    suffix=Path(converted_path).suffix
                )
            except Exception:
                logger.warning("Failed to cache to tmpfs, falling back to disk path")
                cached_path = converted_path

            entry = CacheEntry(
                file_path=cached_path,
                file_size=os.path.getsize(converted_path),
                created_at=time.time(),
                last_accessed=time.time(),
                access_count=1,
                hash_key=hash_key,
                conversion_type=conversion_type,
            )
            self._cache[hash_key] = entry
            self._cache.move_to_end(hash_key)

            return cached_path

    def _evict_entry(self, hash_key: str):
        entry = self._cache.pop(hash_key, None)
        if entry:
            try:
                if os.path.exists(entry.file_path):
                    os.remove(entry.file_path)
            except Exception:
                pass

    def get_stats(self) -> Dict:
        with self._lock:
            total = self._hit_count + self._miss_count
            return {
                "cache_entries": len(self._cache),
                "max_entries": self.max_entries,
                "tmpfs_size_mb": self._tmpfs.current_size_mb,
                "hit_count": self._hit_count,
                "miss_count": self._miss_count,
                "hit_rate": f"{(self._hit_count / max(total, 1)) * 100:.1f}%" if total > 0 else "N/A",
            }

    def clear(self):
        with self._lock:
            for entry in self._cache.values():
                try:
                    if os.path.exists(entry.file_path):
                        os.remove(entry.file_path)
                except Exception:
                    pass
            self._cache.clear()
            self._hit_count = 0
            self._miss_count = 0

    def cleanup(self):
        self.clear()
        self._tmpfs.cleanup()


class DiskIOOptimizer:
    def __init__(self, enable_tmpfs: bool = True, enable_cache: bool = True):
        self.enable_tmpfs = enable_tmpfs
        self.enable_cache = enable_cache
        self._tmpfs = TmpfsManager() if enable_tmpfs else None
        self._cache = ConversionCache() if enable_cache else None

    def initialize(self):
        if self._tmpfs:
            self._tmpfs.initialize()
        if self._cache:
            self._cache.initialize()

    def get_temp_dir(self) -> str:
        if self._tmpfs:
            return self._tmpfs.get_temp_dir()
        return tempfile.gettempdir()

    def stage_input_file(self, file_path: str) -> str:
        if self._tmpfs and os.path.getsize(file_path) < 100 * 1024 * 1024:
            return self._tmpfs.copy_from_disk(file_path)
        return file_path

    def get_temp_path(self, prefix: str = "", suffix: str = "") -> str:
        if self._tmpfs:
            return self._tmpfs.get_temp_path(prefix, suffix)
        fd, path = tempfile.mkstemp(prefix=prefix, suffix=suffix)
        os.close(fd)
        return path

    def finalize_output(self, temp_output: str, final_output: str):
        if temp_output != final_output:
            shutil.copy2(temp_output, final_output)
            if self._tmpfs and temp_output.startswith(self._tmpfs.get_temp_dir()):
                self._tmpfs.remove(temp_output)

    def check_cache(self, file_path: str, conversion_type: str) -> Optional[str]:
        if self._cache:
            return self._cache.get(file_path, conversion_type)
        return None

    def update_cache(self, source_path: str, converted_path: str, conversion_type: str):
        if self._cache:
            self._cache.put(source_path, converted_path, conversion_type)

    def remove_temp(self, path: str):
        if self._tmpfs:
            self._tmpfs.remove(path)
        else:
            try:
                os.remove(path)
            except FileNotFoundError:
                pass

    def get_stats(self) -> Dict:
        stats = {"tmpfs_enabled": self.enable_tmpfs, "cache_enabled": self.enable_cache}
        if self._cache:
            stats["cache"] = self._cache.get_stats()
        return stats

    def cleanup(self):
        if self._tmpfs:
            self._tmpfs.cleanup()
        if self._cache:
            self._cache.cleanup()
