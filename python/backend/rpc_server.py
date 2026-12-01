import json
import logging
import sys
from pathlib import Path
from typing import Any, BinaryIO, Callable, Dict, FrozenSet, Optional

from backend.com_worker import ComWorker
from backend.errors import RpcError

HEADER_SEPARATOR = b"\r\n\r\n"
CONTENT_LENGTH_PREFIX = b"Content-Length: "

logger = logging.getLogger(__name__)

PARSE_ERROR = -32700
METHOD_NOT_FOUND = -32601
INTERNAL_ERROR = -32603

DEFAULT_CALL_TIMEOUT_SECONDS = 100.0



def take_protocol_stdout() -> BinaryIO:
    protocol = sys.stdout.buffer
    sys.stdout = sys.stderr
    return protocol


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
    sys.exit(main())
