import json
import logging
import re
import sys
import threading
from logging.handlers import RotatingFileHandler
from pathlib import Path
from typing import Any, BinaryIO, Callable, Dict, FrozenSet, Optional

from backend.com_worker import ComWorker
from backend.errors import RpcError

HEADER_SEPARATOR = b"\r\n\r\n"
CONTENT_LENGTH_PREFIX = b"Content-Length: "
CONTENT_LENGTH_PATTERN = re.compile(rb"content-length:[ \t]*(\d+)[ \t]*\r\n", re.IGNORECASE)

logger = logging.getLogger(__name__)

PARSE_ERROR = -32700
INVALID_REQUEST = -32600
METHOD_NOT_FOUND = -32601
INTERNAL_ERROR = -32603

DEFAULT_CALL_TIMEOUT_SECONDS = 100.0

LOG_MAX_BYTES = 2 * 1024 * 1024
LOG_BACKUP_COUNT = 3

SKIP_MESSAGE = object()
END_OF_INPUT = object()


class FrameHeaderError(ValueError):
    pass


def take_protocol_stdout() -> BinaryIO:
    protocol = sys.stdout.buffer
    sys.stdout = sys.stderr
    return protocol


def parse_content_length(header: bytes) -> int:
    declared = CONTENT_LENGTH_PATTERN.findall(header)
    if not declared:
        raise FrameHeaderError("Header thiếu hoặc sai Content-Length")
    return int(declared[-1])


def read_frame(stream: BinaryIO) -> Optional[bytes]:
    header = b""
    while not header.endswith(HEADER_SEPARATOR):
        chunk = stream.read(1)
        if not chunk:
            return None
        header += chunk

    length = parse_content_length(header)
    return stream.read(length)


def decode_body(body: bytes) -> Any:
    return json.loads(body.decode("utf-8"))


def read_message(stream: BinaryIO) -> Optional[Any]:
    body = read_frame(stream)
    return None if body is None else decode_body(body)


def write_message(stream: BinaryIO, payload: Dict[str, Any]) -> None:
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    stream.write(CONTENT_LENGTH_PREFIX + str(len(body)).encode("ascii") + HEADER_SEPARATOR)
    stream.write(body)
    stream.flush()


def error_response(request_id: Any, code: int, message: str) -> Dict[str, Any]:
    return {
        "jsonrpc": "2.0",
        "id": request_id,
        "error": {"code": code, "message": message},
    }


def make_sender(outstream: BinaryIO) -> Callable[[Dict[str, Any]], None]:
    write_lock = threading.Lock()

    def send(payload: Dict[str, Any]) -> None:
        with write_lock:
            write_message(outstream, payload)

    return send


def read_request(instream: BinaryIO, send: Callable[[Dict[str, Any]], None]) -> Any:
    try:
        body = read_frame(instream)
        return END_OF_INPUT if body is None else decode_body(body)
    except FrameHeaderError as header_error:
        send(error_response(None, PARSE_ERROR, str(header_error)))
    except (json.JSONDecodeError, UnicodeDecodeError):
        send(error_response(None, PARSE_ERROR, "Nội dung message không phải JSON hợp lệ"))
    return SKIP_MESSAGE


def invalid_request_reason(request: Any) -> Optional[str]:
    if not isinstance(request, dict):
        return "Request phải là một object JSON"
    if not isinstance(request.get("method"), str):
        return "Request thiếu 'method'"
    if "params" in request and not isinstance(request["params"], dict):
        return "'params' phải là một object"
    return None


def run_handler(
    method: str,
    run: Callable[[], Any],
    worker: Optional["ComWorker"],
    direct: FrozenSet[str],
    long_running: FrozenSet[str],
) -> Any:
    if worker is None or method in direct:
        return run()
    timeout = None if method in long_running else DEFAULT_CALL_TIMEOUT_SECONDS
    return worker.call(run, timeout=timeout)


def failure_response(request_id: Any, method: str, failure: Exception) -> Dict[str, Any]:
    if isinstance(failure, RpcError):
        return {
            "jsonrpc": "2.0",
            "id": request_id,
            "error": {
                "code": INTERNAL_ERROR,
                "message": failure.message,
                "data": {"code": failure.code, "step": failure.step},
            },
        }
    logger.error("Lệnh '%s' lỗi: %s", method, failure, exc_info=True)
    return error_response(request_id, INTERNAL_ERROR, f"Lỗi khi chạy lệnh '{method}': {failure}")


def handle_request(
    request: Dict[str, Any],
    send: Callable[[Dict[str, Any]], None],
    handlers: Dict[str, Callable[..., Any]],
    worker: Optional["ComWorker"],
    direct: FrozenSet[str],
    long_running: FrozenSet[str],
) -> None:
    method = request["method"]
    request_id = request.get("id")
    is_notification = "id" not in request

    if method not in handlers:
        send(error_response(request_id, METHOD_NOT_FOUND, f"Không có lệnh '{method}'"))
        return

    def progress(step: int, total: int, label: str) -> None:
        send({
            "jsonrpc": "2.0",
            "method": "progress",
            "params": {"token": request_id, "step": step, "total": total, "label": label},
        })

    params = request.get("params", {})

    def run() -> Any:
        return handlers[method](params, progress)

    try:
        result = run_handler(method, run, worker, direct, long_running)
    except Exception as failure:
        response = failure_response(request_id, method, failure)
    else:
        response = {"jsonrpc": "2.0", "id": request_id, "result": result}

    if not is_notification:
        send(response)


def serve(
    instream: BinaryIO,
    outstream: BinaryIO,
    handlers: Dict[str, Callable[[Dict[str, Any]], Any]],
    worker: Optional["ComWorker"] = None,
    direct: FrozenSet[str] = frozenset(),
    long_running: FrozenSet[str] = frozenset(),
) -> None:
    send = make_sender(outstream)
    while True:
        request = read_request(instream, send)
        if request is SKIP_MESSAGE:
            continue
        if request is END_OF_INPUT:
            return

        reason = invalid_request_reason(request)
        if reason is not None:
            request_id = request.get("id") if isinstance(request, dict) else None
            send(error_response(request_id, INVALID_REQUEST, reason))
            continue

        handle_request(request, send, handlers, worker, direct, long_running)


DIRECT_METHODS = frozenset({"sidecar.ping", "sidecar.version"})


def base_path() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).parents[2]


def configure_logging() -> None:
    logs_dir = base_path() / "logs"
    logs_dir.mkdir(exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
        handlers=[
            RotatingFileHandler(
                logs_dir / "rpc_server.log",
                maxBytes=LOG_MAX_BYTES,
                backupCount=LOG_BACKUP_COUNT,
                encoding="utf-8",
            ),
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
    sys.exit(main())
