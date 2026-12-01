import json
import logging
import queue
import sys
import threading
import time
from pathlib import Path
from typing import Any, BinaryIO, Callable, Dict, FrozenSet, Optional, Tuple

HEADER_SEPARATOR = b"\r\n\r\n"
CONTENT_LENGTH_PREFIX = b"Content-Length: "

logger = logging.getLogger(__name__)

PARSE_ERROR = -32700
METHOD_NOT_FOUND = -32601
INTERNAL_ERROR = -32603

DEFAULT_CALL_TIMEOUT_SECONDS = 100.0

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


def take_protocol_stdout() -> BinaryIO:
    protocol = sys.stdout.buffer
    sys.stdout = sys.stderr
    return protocol


class RpcError(Exception):

    def __init__(self, code: str, message: str, step: Optional[int] = None):
        super().__init__(message)
        self.code = code
        self.message = message
        self.step = step


def read_message(stream: BinaryIO) -> Optional[Dict[str, Any]]:
    header = b""
    while not header.endswith(HEADER_SEPARATOR):
        chunk = stream.read(1)
        if not chunk:
            return None
        header += chunk

    length = int(header[len(CONTENT_LENGTH_PREFIX):-len(HEADER_SEPARATOR)])
    body = stream.read(length)
    return json.loads(body.decode("utf-8"))


def write_message(stream: BinaryIO, payload: Dict[str, Any]) -> None:
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    stream.write(CONTENT_LENGTH_PREFIX + str(len(body)).encode("ascii") + HEADER_SEPARATOR)
    stream.write(body)
    stream.flush()


def serve(
    instream: BinaryIO,
    outstream: BinaryIO,
    handlers: Dict[str, Callable[[Dict[str, Any]], Any]],
    worker: Optional["ComWorker"] = None,
    direct: FrozenSet[str] = frozenset(),
    long_running: FrozenSet[str] = frozenset(),
) -> None:
    while True:
        try:
            request = read_message(instream)
        except (json.JSONDecodeError, UnicodeDecodeError):
            write_message(outstream, {
                "jsonrpc": "2.0",
                "id": None,
                "error": {
                    "code": PARSE_ERROR,
                    "message": "Nội dung message không phải JSON hợp lệ",
                },
            })
            continue

        if request is None:
            return

        method = request.get("method")
        if method not in handlers:
            write_message(outstream, {
                "jsonrpc": "2.0",
                "id": request.get("id"),
                "error": {
                    "code": METHOD_NOT_FOUND,
                    "message": f"Không có lệnh '{method}'",
                },
            })
            continue

        request_id = request.get("id")

        def progress(step: int, total: int, label: str) -> None:
            write_message(outstream, {
                "jsonrpc": "2.0",
                "method": "progress",
                "params": {"token": request_id, "step": step, "total": total, "label": label},
            })

        params = request.get("params", {})

        def run() -> Any:
            return handlers[method](params, progress)

        try:
            if worker is None or method in direct:
                result = run()
            else:
                timeout = None if method in long_running else DEFAULT_CALL_TIMEOUT_SECONDS
                result = worker.call(run, timeout=timeout)
        except RpcError as domain_error:
            write_message(outstream, {
                "jsonrpc": "2.0",
                "id": request.get("id"),
                "error": {
                    "code": INTERNAL_ERROR,
                    "message": domain_error.message,
                    "data": {"code": domain_error.code, "step": domain_error.step},
                },
            })
            continue
        except Exception as handler_error:
            logger.error("Lệnh '%s' lỗi: %s", method, handler_error, exc_info=True)
            write_message(outstream, {
                "jsonrpc": "2.0",
                "id": request.get("id"),
                "error": {
                    "code": INTERNAL_ERROR,
                    "message": f"Lỗi khi chạy lệnh '{method}': {handler_error}",
                },
            })
            continue

        write_message(outstream, {
            "jsonrpc": "2.0",
            "id": request["id"],
            "result": result,
        })


SIDECAR_VERSION = "1.0.0"
DIRECT_METHODS = frozenset({"sidecar.ping", "sidecar.version"})


def base_path() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).parent.parent


def configure_logging() -> None:
    logs_dir = base_path() / "logs"
    logs_dir.mkdir(exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
        handlers=[
            logging.FileHandler(logs_dir / "rpc_server.log", encoding="utf-8"),
            logging.StreamHandler(sys.stderr),
        ],
    )


def build_handlers() -> Dict[str, Callable[..., Any]]:
    from backend.command_registry import build_handlers as build_command_handlers
    from backend.excel_session import ExcelSession

    return build_command_handlers(ExcelSession())


def initialize_com() -> None:
    import pythoncom
    pythoncom.CoInitialize()


def finalize_com() -> None:
    import pythoncom
    pythoncom.CoUninitialize()


def main() -> int:
    configure_logging()
    protocol_out = take_protocol_stdout()
    worker = ComWorker(initializer=initialize_com, finalizer=finalize_com)
    worker.start()
    logger.info("Sidecar khởi động")
    try:
        from backend.command_registry import LONG_RUNNING_METHODS

        serve(
            sys.stdin.buffer,
            protocol_out,
            build_handlers(),
            worker=worker,
            direct=DIRECT_METHODS,
            long_running=LONG_RUNNING_METHODS,
        )
    finally:
        worker.stop()
        logger.info("Sidecar dừng")
    return 0


if __name__ == "__main__":
    from backend.rpc_server import main as module_main

    sys.exit(module_main())
