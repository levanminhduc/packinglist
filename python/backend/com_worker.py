import logging
import queue
import threading
import time
from typing import Any, Callable, Optional, Tuple

from backend.errors import RpcError

logger = logging.getLogger(__name__)

RPC_E_CALL_REJECTED = -2147418111
RPC_E_SERVERCALL_RETRYLATER = -2147417846
VBA_E_IGNORE = -2146777998
RETRY_HRESULTS = (RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER, VBA_E_IGNORE)
RETRY_DELAY_SECONDS = 0.15
MAX_RETRY_SECONDS = 30.0


def _is_busy_error(error: Exception) -> bool:
    args = getattr(error, "args", ())
    try:
        if args and args[0] in RETRY_HRESULTS:
            return True
    except TypeError:
        pass
    return getattr(error, "hresult", None) in RETRY_HRESULTS


class ComWorker:

    def __init__(
        self,
        initializer: Optional[Callable[[], None]] = None,
        finalizer: Optional[Callable[[], None]] = None,
    ):
        self._initializer = initializer
        self._finalizer = finalizer
        self._jobs: "queue.Queue[Optional[Tuple[Callable[[], Any], queue.Queue, threading.Event]]]" = queue.Queue()
        self._thread: Optional[threading.Thread] = None

    def start(self) -> None:
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()

    def _run(self) -> None:
        if self._initializer is not None:
            self._initializer()
        try:
            while True:
                job = self._jobs.get()
                if job is None:
                    return
                fn, reply, abandoned = job
                if abandoned.is_set():
                    continue
                try:
                    reply.put((self._call_with_retry(fn), None))
                except Exception as job_error:
                    reply.put((None, job_error))
        finally:
            if self._finalizer is not None:
                self._finalizer()

    def _call_with_retry(self, fn: Callable[[], Any]) -> Any:
        deadline = time.monotonic() + MAX_RETRY_SECONDS
        reported = False
        while True:
            try:
                return fn()
            except Exception as error:
                if not _is_busy_error(error) or time.monotonic() >= deadline:
                    raise
                if not reported:
                    logger.warning("Excel đang bận, sẽ thử lại tối đa %.0fs: %s", MAX_RETRY_SECONDS, error)
                    reported = True
                time.sleep(RETRY_DELAY_SECONDS)

    def call(self, fn: Callable[[], Any], timeout: Optional[float] = None) -> Any:
        reply: "queue.Queue[Tuple[Any, Optional[Exception]]]" = queue.Queue()
        abandoned = threading.Event()
        self._jobs.put((fn, reply, abandoned))
        try:
            result, error = reply.get(timeout=timeout)
        except queue.Empty:
            abandoned.set()
            raise RpcError(
                "COM_BUSY",
                "Excel không phản hồi (có thể đang mở hộp thoại hoặc đang chỉnh sửa ô). "
                "Vui lòng đóng hộp thoại trong Excel rồi thử lại.",
            )
        if error is not None:
            raise error
        return result

    def stop(self) -> None:
        self._jobs.put(None)
        if self._thread is not None:
            self._thread.join(timeout=5)
