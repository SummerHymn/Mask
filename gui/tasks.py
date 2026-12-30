"""后台任务执行器：单飞工作线程 + 终态事件队列，不依赖 Tk。

只导入标准库与 gui.models；工作线程的非守护/异常脱敏/忙态解除语义见 V2 §5.1。
"""

import queue
import threading
from typing import Callable

from gui.models import GuiError, JobEvent, JobFailed, JobKind, JobSucceeded

__all__ = ["TaskBusyError", "TaskRunner"]

# 非 GuiError 异常的固定安全文案；只填异常类名，绝不拼接 str(exc)。
_UNEXPECTED_ERROR_TEMPLATE = (
    "操作未完成：发生了未预期的错误（{error_type}）。"
    "请检查文件是否完整、未被其他程序占用后重试。"
)


class TaskBusyError(RuntimeError):
    """当前已有在途任务时重复提交所抛出的异常（RuntimeError 的子类）。"""


class TaskRunner:
    """同一时刻只允许一个在途后台任务的执行器。

    - ``submit`` 置忙态后立即返回 ``job_id``（从 1 开始递增），工作线程名为
      ``mask01-job-{job_id}`` 且 ``daemon=False``；
    - 工作线程只向队列放入恰好一个终态事件；
    - 忙态只在 ``poll()`` 取走当前在途任务的终态事件时解除；
    - ``wait_idle`` 只 join 当前工作线程，不解除忙态。
    """

    def __init__(self) -> None:
        self._events: queue.Queue[JobEvent] = queue.Queue()
        self._lock = threading.Lock()
        self._busy = False
        self._busy_job_id: int | None = None
        self._next_job_id = 0
        self._thread: threading.Thread | None = None

    @property
    def is_busy(self) -> bool:
        return self._busy

    def submit(self, kind: JobKind, work: Callable[[], object]) -> int:
        with self._lock:
            if self._busy:
                raise TaskBusyError("当前已有任务正在执行，请等待其结束后再提交新任务。")
            self._next_job_id += 1
            job_id = self._next_job_id
            thread = threading.Thread(
                target=self._run_job,
                args=(job_id, kind, work),
                name=f"mask01-job-{job_id}",
                daemon=False,
            )
            self._busy = True
            self._busy_job_id = job_id
            try:
                thread.start()
            except BaseException:
                # 线程未能启动时回滚忙态，避免执行器永久卡死；异常原样向上抛。
                self._busy = False
                self._busy_job_id = None
                raise
            self._thread = thread
            return job_id

    def poll(self) -> list[JobEvent]:
        events: list[JobEvent] = []
        while True:
            try:
                event = self._events.get_nowait()
            except queue.Empty:
                break
            events.append(event)
            if isinstance(event, (JobSucceeded, JobFailed)):
                with self._lock:
                    if self._busy and event.job_id == self._busy_job_id:
                        # 只在取到"当前在途任务"的终态时清忙态；后续事件不再影响忙态。
                        self._busy = False
                        self._busy_job_id = None
        return events

    def wait_idle(self, timeout: float | None = None) -> bool:
        thread = self._thread
        if thread is None:
            return True
        thread.join(timeout)
        return not thread.is_alive()

    def _run_job(self, job_id: int, kind: JobKind, work: Callable[[], object]) -> None:
        try:
            payload = work()
        except Exception as exc:
            # 只捕获 Exception，不吞 KeyboardInterrupt / SystemExit 等 BaseException。
            if isinstance(exc, GuiError):
                message = str(exc)
            else:
                message = _UNEXPECTED_ERROR_TEMPLATE.format(error_type=type(exc).__name__)
            event: JobEvent = JobFailed(
                job_id=job_id,
                kind=kind,
                message=message,
                error_type=type(exc).__name__,
            )
        else:
            event = JobSucceeded(job_id=job_id, kind=kind, payload=payload)
        self._events.put(event)
