import os
import time
import queue
import threading
import logging
from concurrent.futures import ThreadPoolExecutor, Future
from typing import Callable, Optional, Any, Dict, List
from dataclasses import dataclass
from enum import Enum

logger = logging.getLogger(__name__)


class TaskPriority(Enum):
    LOW = 0
    NORMAL = 1
    HIGH = 2
    CRITICAL = 3


@dataclass
class ScheduledTask:
    task_id: str
    func: Callable
    args: tuple
    kwargs: dict
    priority: TaskPriority
    submitted_at: float
    cpu_affinity: Optional[int]


@dataclass
class TaskResult:
    task_id: str
    success: bool
    result: Any
    error: Optional[str]
    duration: float
    cpu_core: Optional[int]


class CpuAffinityManager:
    def __init__(self, reserved_cores: int = 1):
        total_cores = os.cpu_count() or 1
        self.total_cores = total_cores
        self.reserved_cores = min(reserved_cores, total_cores - 1) if total_cores > 1 else 0
        self.available_cores = list(range(self.reserved_cores, total_cores))
        self._core_usage: Dict[int, int] = {}
        self._lock = threading.Lock()

        for core in self.available_cores:
            self._core_usage[core] = 0

    @property
    def worker_core_count(self) -> int:
        return len(self.available_cores)

    def assign_core(self) -> Optional[int]:
        with self._lock:
            if not self.available_cores:
                return None
            best_core = min(self.available_cores, key=lambda c: self._core_usage.get(c, 0))
            self._core_usage[best_core] = self._core_usage.get(best_core, 0) + 1
            return best_core

    def release_core(self, core: int):
        with self._lock:
            if core in self._core_usage:
                self._core_usage[core] = max(0, self._core_usage[core] - 1)

    def bind_to_core(self, core: int):
        try:
            os.sched_setaffinity(0, {core})
            return True
        except (AttributeError, OSError):
            return False

    def get_current_binding(self) -> Optional[int]:
        try:
            affinity = os.sched_getaffinity(0)
            if len(affinity) == 1:
                return next(iter(affinity))
            return None
        except (AttributeError, OSError):
            return None

    def reset_affinity(self):
        try:
            all_cores = set(range(os.cpu_count() or 1))
            os.sched_setaffinity(0, all_cores)
        except (AttributeError, OSError):
            pass


class TaskScheduler:
    def __init__(self, max_concurrent: int = None, reserved_cores: int = 1):
        if max_concurrent is None:
            total = os.cpu_count() or 1
            max_concurrent = max(1, total - reserved_cores)

        self.max_concurrent = max_concurrent
        self._cpu_manager = CpuAffinityManager(reserved_cores=reserved_cores)
        self._executor = ThreadPoolExecutor(
            max_workers=max_concurrent,
            thread_name_prefix="pdf_word_worker"
        )
        self._task_queue: queue.PriorityQueue = queue.PriorityQueue()
        self._active_tasks: Dict[str, Future] = {}
        self._completed_tasks: Dict[str, TaskResult] = {}
        self._lock = threading.Lock()
        self._running = False
        self._dispatch_thread: Optional[threading.Thread] = None
        self._shutdown_event = threading.Event()
        self._task_counter = 0
        self._condition = threading.Condition()

    def start(self):
        with self._lock:
            if self._running:
                return
            self._running = True
            self._shutdown_event.clear()

        self._dispatch_thread = threading.Thread(
            target=self._dispatch_loop, daemon=True, name="task_dispatcher"
        )
        self._dispatch_thread.start()

        logger.info(
            f"TaskScheduler started: max_concurrent={self.max_concurrent}, "
            f"worker_cores={self._cpu_manager.worker_core_count}"
        )

    def stop(self, wait: bool = True):
        with self._lock:
            self._running = False
        self._shutdown_event.set()

        with self._condition:
            self._condition.notify_all()

        if wait and self._dispatch_thread and self._dispatch_thread.is_alive():
            self._dispatch_thread.join(timeout=5)

        self._executor.shutdown(wait=wait, cancel_futures=True)

    def submit(
        self,
        func: Callable,
        *args,
        priority: TaskPriority = TaskPriority.NORMAL,
        cpu_affinity: Optional[int] = None,
        **kwargs
    ) -> str:
        with self._lock:
            self._task_counter += 1
            task_id = f"task_{self._task_counter}_{int(time.time() * 1000)}"

        task = ScheduledTask(
            task_id=task_id,
            func=func,
            args=args,
            kwargs=kwargs,
            priority=priority,
            submitted_at=time.time(),
            cpu_affinity=cpu_affinity,
        )

        self._task_queue.put((priority.value, self._task_counter, task))

        with self._condition:
            self._condition.notify()

        return task_id

    def submit_batch(
        self,
        tasks: List[tuple],
        priority: TaskPriority = TaskPriority.NORMAL,
    ) -> List[str]:
        task_ids = []
        for task_tuple in tasks:
            func = task_tuple[0]
            args = task_tuple[1] if len(task_tuple) > 1 else ()
            kwargs = task_tuple[2] if len(task_tuple) > 2 else {}
            task_id = self.submit(func, *args, priority=priority, **kwargs)
            task_ids.append(task_id)
        return task_ids

    def get_result(self, task_id: str, timeout: Optional[float] = None) -> TaskResult:
        deadline = time.time() + timeout if timeout else None
        while True:
            with self._lock:
                if task_id in self._completed_tasks:
                    return self._completed_tasks.pop(task_id)

            if deadline and time.time() >= deadline:
                raise TimeoutError(f"Task {task_id} did not complete within {timeout}s")

            time.sleep(0.05)

    def wait_all(self, timeout: Optional[float] = None):
        deadline = time.time() + timeout if timeout else None
        while True:
            with self._lock:
                if not self._active_tasks and self._task_queue.empty():
                    return

            if deadline and time.time() >= deadline:
                raise TimeoutError(f"Not all tasks completed within {timeout}s")

            time.sleep(0.1)

    def get_queue_depth(self) -> int:
        return self._task_queue.qsize()

    def get_active_count(self) -> int:
        with self._lock:
            return len(self._active_tasks)

    def get_stats(self) -> Dict:
        with self._lock:
            return {
                "max_concurrent": self.max_concurrent,
                "queue_depth": self._task_queue.qsize(),
                "active_tasks": len(self._active_tasks),
                "completed_tasks": len(self._completed_tasks),
                "task_counter": self._task_counter,
                "cpu_cores_available": self._cpu_manager.worker_core_count,
            }

    def _dispatch_loop(self):
        while self._running and not self._shutdown_event.is_set():
            self._cleanup_completed()

            with self._lock:
                available_slots = self.max_concurrent - len(self._active_tasks)

            for _ in range(available_slots):
                try:
                    _, _, task = self._task_queue.get(timeout=0.1)
                except queue.Empty:
                    break

                self._launch_task(task)

            with self._condition:
                self._condition.wait(timeout=0.2)

    def _launch_task(self, task: ScheduledTask):
        assigned_core = task.cpu_affinity
        if assigned_core is None:
            assigned_core = self._cpu_manager.assign_core()

        wrapped_func = self._wrap_with_affinity(task.func, assigned_core)
        future = self._executor.submit(
            self._execute_task, task.task_id, wrapped_func,
            task.args, task.kwargs, assigned_core
        )

        with self._lock:
            self._active_tasks[task.task_id] = future

    def _wrap_with_affinity(self, func: Callable, core: Optional[int]) -> Callable:
        if core is None:
            return func

        cpu_manager = self._cpu_manager

        def wrapper(*args, **kwargs):
            cpu_manager.bind_to_core(core)
            try:
                return func(*args, **kwargs)
            finally:
                cpu_manager.reset_affinity()

        return wrapper

    def _execute_task(
        self, task_id: str, func: Callable, args: tuple,
        kwargs: dict, core: Optional[int]
    ) -> TaskResult:
        start = time.time()
        try:
            result = func(*args, **kwargs)
            task_result = TaskResult(
                task_id=task_id,
                success=True,
                result=result,
                error=None,
                duration=time.time() - start,
                cpu_core=core,
            )
        except Exception as e:
            import traceback
            task_result = TaskResult(
                task_id=task_id,
                success=False,
                result=None,
                error=f"{type(e).__name__}: {str(e)}\n{traceback.format_exc()}",
                duration=time.time() - start,
                cpu_core=core,
            )

        if core is not None:
            self._cpu_manager.release_core(core)

        with self._lock:
            self._completed_tasks[task_id] = task_result

        return task_result

    def _cleanup_completed(self):
        with self._lock:
            done_ids = [
                tid for tid, fut in self._active_tasks.items()
                if fut.done()
            ]
            for tid in done_ids:
                self._active_tasks.pop(tid, None)


class RateLimiter:
    def __init__(self, max_per_second: float = 2.0):
        self.max_per_second = max_per_second
        self._min_interval = 1.0 / max_per_second
        self._last_dispatch: float = 0
        self._lock = threading.Lock()

    def acquire(self) -> float:
        with self._lock:
            now = time.time()
            wait_time = self._min_interval - (now - self._last_dispatch)
            if wait_time > 0:
                time.sleep(wait_time)
                self._last_dispatch = time.time()
            else:
                self._last_dispatch = now
            return max(0, wait_time)

    def try_acquire(self) -> bool:
        with self._lock:
            now = time.time()
            if now - self._last_dispatch >= self._min_interval:
                self._last_dispatch = now
                return True
            return False


class PriorityThreadPool:
    def __init__(self, max_workers: int = None, reserved_cores: int = 1):
        if max_workers is None:
            total = os.cpu_count() or 1
            max_workers = max(1, total - reserved_cores)
        self._scheduler = TaskScheduler(
            max_concurrent=max_workers,
            reserved_cores=reserved_cores,
        )

    def start(self):
        self._scheduler.start()

    def stop(self):
        self._scheduler.stop()

    def submit(self, func, *args, **kwargs):
        return self._scheduler.submit(func, *args, **kwargs)

    def get_result(self, task_id: str, timeout: Optional[float] = None):
        return self._scheduler.get_result(task_id, timeout)
