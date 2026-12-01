import io
import logging
import logging.handlers
import re
import sys
import threading
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend import rpc_server
from backend.command_registry import LONG_RUNNING_METHODS
from backend.rpc_server import serve

PARSE_ERROR = -32700
INVALID_REQUEST = -32600

VALID_PING = b'{"jsonrpc":"2.0","id":99,"method":"ping"}'
PONG = {"jsonrpc": "2.0", "id": 99, "result": "pong"}


def frame(body: bytes) -> bytes:
    return b"Content-Length: " + str(len(body)).encode("ascii") + b"\r\n\r\n" + body


def parse_frames(raw: bytes) -> List[Dict[str, Any]]:
    import json

    messages: List[Dict[str, Any]] = []
    position = 0
    pattern = re.compile(rb"Content-Length: (\d+)\r\n\r\n")
    while position < len(raw):
        match = pattern.match(raw, position)
        assert match is not None, f"frame lệch tại byte {position}: {raw[position:position + 40]!r}"
        length = int(match.group(1))
        start = match.end()
        body = raw[start:start + length]
        assert len(body) == length, "frame bị cắt ngắn"
        messages.append(json.loads(body.decode("utf-8")))
        position = start + length
    return messages


def run_serve(raw_input: bytes, calls: Optional[List[Dict[str, Any]]] = None) -> List[Dict[str, Any]]:
    seen = calls if calls is not None else []

    def ping(params: Dict[str, Any], progress: Any) -> str:
        seen.append(params)
        return "pong"

    outstream = io.BytesIO()
    serve(io.BytesIO(raw_input), outstream, {"ping": ping})
    return parse_frames(outstream.getvalue())


@pytest.mark.parametrize(
    "bad_header",
    [
        b"Content-Type: application/json\r\n\r\n",
        b"X-Other: 1\r\n\r\n",
        b"Content-Length: abc\r\n\r\n",
        b"Content-Length: \r\n\r\n",
        b"Content-Length: 12x\r\n\r\n",
    ],
)
def test_bad_header_answers_parse_error_and_keeps_serving(bad_header: bytes) -> None:
    responses = run_serve(bad_header + frame(VALID_PING))

    assert len(responses) == 2
    assert responses[0]["id"] is None
    assert responses[0]["error"]["code"] == PARSE_ERROR
    assert responses[1] == PONG


def test_bad_header_between_valid_requests_does_not_lose_neighbours() -> None:
    first = b'{"jsonrpc":"2.0","id":1,"method":"ping"}'
    second = b'{"jsonrpc":"2.0","id":2,"method":"ping"}'

    responses = run_serve(
        frame(first) + b"Content-Length: nope\r\n\r\n" + frame(second)
    )

    assert [r.get("id") for r in responses] == [1, None, 2]
    assert responses[1]["error"]["code"] == PARSE_ERROR
    assert responses[2]["result"] == "pong"


@pytest.mark.parametrize(
    "body, expected_id",
    [
        (b"[1,2,3]", None),
        (b'"chuoi"', None),
        (b"42", None),
        (b"null", None),
        (b'{"jsonrpc":"2.0","id":4}', 4),
        (b'{"jsonrpc":"2.0","id":5,"method":null}', 5),
        (b'{"jsonrpc":"2.0","id":6,"method":"ping","params":[1,2]}', 6),
        (b'{"jsonrpc":"2.0","id":7,"method":"ping","params":"x"}', 7),
        (b'{"jsonrpc":"2.0","method":"ping","params":[1]}', None),
        (b'{"jsonrpc":"2.0"}', None),
    ],
)
def test_invalid_request_answers_32600_with_request_id_or_null(
    body: bytes, expected_id: Optional[int]
) -> None:
    calls: List[Dict[str, Any]] = []

    responses = run_serve(frame(body) + frame(VALID_PING), calls)

    assert len(responses) == 2
    assert responses[0]["error"]["code"] == INVALID_REQUEST
    assert responses[0]["id"] == expected_id
    assert responses[1] == PONG
    assert calls == [{}]


def test_invalid_params_never_reach_the_handler() -> None:
    calls: List[Dict[str, Any]] = []

    run_serve(frame(b'{"jsonrpc":"2.0","id":6,"method":"ping","params":[1,2]}'), calls)

    assert calls == []


def test_request_without_id_runs_the_command_and_sends_no_response() -> None:
    calls: List[Dict[str, Any]] = []

    responses = run_serve(
        frame(b'{"jsonrpc":"2.0","method":"ping","params":{"a":1}}') + frame(VALID_PING),
        calls,
    )

    assert calls == [{"a": 1}, {}]
    assert responses == [PONG]


def test_request_without_id_and_without_params_runs_the_command_silently() -> None:
    calls: List[Dict[str, Any]] = []

    responses = run_serve(frame(b'{"jsonrpc":"2.0","method":"ping"}'), calls)

    assert calls == [{}]
    assert responses == []


def test_failing_notification_sends_no_response_and_loop_survives() -> None:
    def boom(params: Dict[str, Any], progress: Any) -> None:
        raise ValueError("vỡ")

    outstream = io.BytesIO()
    serve(
        io.BytesIO(frame(b'{"jsonrpc":"2.0","method":"boom"}') + frame(VALID_PING)),
        outstream,
        {"boom": boom, "ping": lambda params, progress: "pong"},
    )

    assert parse_frames(outstream.getvalue()) == [PONG]


class ChunkingStream:
    def __init__(self) -> None:
        self.chunks: List[bytes] = []

    def write(self, data: bytes) -> int:
        for offset in range(0, len(data), 3):
            self.chunks.append(data[offset:offset + 3])
            time.sleep(0.0005)
        return len(data)

    def flush(self) -> None:
        return None

    def getvalue(self) -> bytes:
        return b"".join(self.chunks)


def test_progress_from_another_thread_never_splits_a_response_frame() -> None:
    progress_count = 25
    started: List[threading.Thread] = []

    def work(params: Dict[str, Any], progress: Any) -> str:
        def emit() -> None:
            for step in range(progress_count):
                progress(step, progress_count, "Đang xử lý bước dài")

        thread = threading.Thread(target=emit, daemon=True)
        started.append(thread)
        thread.start()
        time.sleep(0.01)
        return "xong"

    outstream = ChunkingStream()
    serve(
        io.BytesIO(frame(b'{"jsonrpc":"2.0","id":1,"method":"work"}')),
        outstream,
        {"work": work},
    )
    for thread in started:
        thread.join(timeout=30)
        assert not thread.is_alive()

    messages = parse_frames(outstream.getvalue())

    progress_messages = [m for m in messages if m.get("method") == "progress"]
    results = [m for m in messages if "result" in m]
    assert len(progress_messages) == progress_count
    assert results == [{"jsonrpc": "2.0", "id": 1, "result": "xong"}]
    assert sorted(m["params"]["step"] for m in progress_messages) == list(range(progress_count))


def test_two_concurrent_requests_progress_frames_stay_well_formed() -> None:
    started: List[threading.Thread] = []

    def work(params: Dict[str, Any], progress: Any) -> str:
        def emit() -> None:
            for step in range(15):
                progress(step, 15, "Đọc dải thùng")

        thread = threading.Thread(target=emit, daemon=True)
        started.append(thread)
        thread.start()
        return "ok"

    outstream = ChunkingStream()
    serve(
        io.BytesIO(
            frame(b'{"jsonrpc":"2.0","id":1,"method":"work"}')
            + frame(b'{"jsonrpc":"2.0","id":2,"method":"work"}')
        ),
        outstream,
        {"work": work},
    )
    for thread in started:
        thread.join(timeout=30)
        assert not thread.is_alive()

    messages = parse_frames(outstream.getvalue())

    assert len([m for m in messages if m.get("method") == "progress"]) == 30
    assert sorted(m["id"] for m in messages if "result" in m) == [1, 2]


def test_pdf_parse_is_a_long_running_method() -> None:
    assert "pdf.parse" in LONG_RUNNING_METHODS


@pytest.fixture
def isolated_root_logger():
    root = logging.getLogger()
    saved_handlers = list(root.handlers)
    saved_level = root.level
    try:
        yield root
    finally:
        for handler in list(root.handlers):
            root.removeHandler(handler)
            if handler not in saved_handlers and not type(handler).__module__.startswith("_pytest"):
                handler.close()
        for handler in saved_handlers:
            root.addHandler(handler)
        root.setLevel(saved_level)


def test_rpc_server_log_rotates_at_2mb_keeping_3_backups(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, isolated_root_logger: logging.Logger
) -> None:
    monkeypatch.setattr(rpc_server, "base_path", lambda: tmp_path)
    for existing in list(isolated_root_logger.handlers):
        isolated_root_logger.removeHandler(existing)

    rpc_server.configure_logging()

    file_handlers = [
        handler
        for handler in isolated_root_logger.handlers
        if isinstance(handler, logging.FileHandler)
    ]
    assert len(file_handlers) == 1
    handler = file_handlers[0]
    assert isinstance(handler, logging.handlers.RotatingFileHandler)
    assert Path(handler.baseFilename) == tmp_path / "logs" / "rpc_server.log"
    assert handler.maxBytes == 2 * 1024 * 1024
    assert handler.backupCount == 3
