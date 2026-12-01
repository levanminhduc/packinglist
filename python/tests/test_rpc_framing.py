import io
import subprocess
import sys
import threading
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.com_worker import ComWorker
from backend.errors import RpcError
from backend.rpc_server import (
    read_message,
    serve,
    take_protocol_stdout,
    write_message,
)


def framed(*bodies: bytes) -> io.BytesIO:
    stream = io.BytesIO()
    for body in bodies:
        stream.write(b"Content-Length: " + str(len(body)).encode("ascii") + b"\r\n\r\n")
        stream.write(body)
    stream.seek(0)
    return stream


class TestWriteMessage(unittest.TestCase):

    def test_content_length_counts_utf8_bytes_not_characters(self):
        stream = io.BytesIO()

        write_message(stream, {"id": 1, "result": "Đã ghi 5 size"})

        header, body = stream.getvalue().split(b"\r\n\r\n", 1)
        declared = int(header.decode("ascii").split(": ")[1])
        self.assertEqual(declared, len(body))
        self.assertGreater(len(body), len(body.decode("utf-8")))


class TestReadMessage(unittest.TestCase):

    def test_reads_exactly_one_message_leaving_the_next_intact(self):
        stream = io.BytesIO(
            b'Content-Length: 8\r\n\r\n{"id":1}'
            b'Content-Length: 8\r\n\r\n{"id":2}'
        )

        first = read_message(stream)
        second = read_message(stream)

        self.assertEqual(first, {"id": 1})
        self.assertEqual(second, {"id": 2})

    def test_returns_none_when_stream_closes(self):
        self.assertIsNone(read_message(io.BytesIO(b"")))

    def test_returns_none_when_stream_closes_mid_header(self):
        self.assertIsNone(read_message(io.BytesIO(b"Content-Length: 8\r\n")))


class TestProtocolStdout(unittest.TestCase):

    def test_print_never_reaches_the_protocol_stream(self):
        protocol = io.BytesIO()
        log = io.StringIO()
        original_out, original_err = sys.stdout, sys.stderr
        sys.stdout, sys.stderr = SimpleNamespace(buffer=protocol), log
        try:
            handle = take_protocol_stdout()
            print("rác debug từ manager")
            write_message(handle, {"id": 1})
        finally:
            sys.stdout, sys.stderr = original_out, original_err

        protocol.seek(0)
        self.assertEqual(read_message(protocol), {"id": 1})
        self.assertEqual(log.getvalue(), "rác debug từ manager\n")


class TestComWorker(unittest.TestCase):

    def test_calls_run_on_one_thread_that_is_not_the_caller(self):
        worker = ComWorker()
        worker.start()
        try:
            thread_ids = [worker.call(threading.get_ident) for _ in range(3)]
        finally:
            worker.stop()

        self.assertEqual(len(set(thread_ids)), 1)
        self.assertNotIn(threading.get_ident(), thread_ids)

    def test_call_reraises_the_error_raised_on_the_worker_thread(self):
        def refuse():
            raise RpcError("NO_WORKBOOK", "Chưa mở file Excel nào")

        worker = ComWorker()
        worker.start()
        try:
            with self.assertRaises(RpcError) as caught:
                worker.call(refuse)
        finally:
            worker.stop()

        self.assertEqual(caught.exception.code, "NO_WORKBOOK")

    def test_initializer_runs_on_the_worker_thread(self):
        seen = []
        worker = ComWorker(initializer=lambda: seen.append(threading.get_ident()))
        worker.start()
        try:
            worker_thread = worker.call(threading.get_ident)
        finally:
            worker.stop()

        self.assertEqual(seen, [worker_thread])


class TestServeRouting(unittest.TestCase):

    def test_com_methods_run_on_the_worker_thread(self):
        worker = ComWorker()
        worker.start()
        outstream = io.BytesIO()
        try:
            serve(
                framed(b'{"jsonrpc":"2.0","id":1,"method":"size.scan"}'),
                outstream,
                {"size.scan": lambda params, progress: threading.get_ident()},
                worker=worker,
            )
        finally:
            worker.stop()

        outstream.seek(0)
        self.assertNotEqual(read_message(outstream)["result"], threading.get_ident())

    def test_serve_khong_truyen_long_running(self):
        worker = ComWorker()
        worker.start()
        outstream = io.BytesIO()
        try:
            serve(
                framed(b'{"jsonrpc":"2.0","id":1,"method":"size.scan"}'),
                outstream,
                {"size.scan": lambda params, progress: "xong"},
                worker=worker,
            )
        finally:
            worker.stop()

        outstream.seek(0)
        self.assertEqual(read_message(outstream)["result"], "xong")

    def test_direct_methods_bypass_the_com_worker(self):
        class RefusingWorker:
            def call(self, fn, timeout=None):
                raise AssertionError("lệnh direct không được đi qua worker COM")

        outstream = io.BytesIO()
        serve(
            framed(b'{"jsonrpc":"2.0","id":1,"method":"sidecar.ping"}'),
            outstream,
            {"sidecar.ping": lambda params, progress: "pong"},
            worker=RefusingWorker(),
            direct=frozenset({"sidecar.ping"}),
        )

        outstream.seek(0)
        self.assertEqual(read_message(outstream)["result"], "pong")


class TestServeLoop(unittest.TestCase):

    def test_malformed_body_answers_parse_error_with_null_id(self):
        instream = framed(b'{"id":1')
        outstream = io.BytesIO()

        serve(instream, outstream, {})

        outstream.seek(0)
        response = read_message(outstream)
        self.assertIsNone(response["id"])
        self.assertEqual(response["error"]["code"], -32700)

    def test_keeps_serving_after_malformed_body(self):
        instream = framed(
            b'{"id":1',
            b'{"jsonrpc":"2.0","id":2,"method":"ping"}',
        )
        outstream = io.BytesIO()

        serve(instream, outstream, {"ping": lambda params, progress: "pong"})

        outstream.seek(0)
        read_message(outstream)
        second = read_message(outstream)

        self.assertEqual(second, {"jsonrpc": "2.0", "id": 2, "result": "pong"})

    def test_broken_header_with_a_body_then_a_valid_frame_answers_the_valid_request(self):
        orphan_body = b'{"jsonrpc":"2.0","id":1,"method":"ping"}'
        instream = io.BytesIO(
            b"Content-Type: x\r\n\r\n" + orphan_body
            + framed(
                b'{"jsonrpc":"2.0","id":2,"method":"ping"}',
                b'{"jsonrpc":"2.0","id":3,"method":"ping"}',
            ).getvalue()
        )
        outstream = io.BytesIO()

        serve(instream, outstream, {"ping": lambda params, progress: "pong"})

        outstream.seek(0)
        first = read_message(outstream)
        second = read_message(outstream)
        third = read_message(outstream)

        self.assertIsNone(first["id"])
        self.assertEqual(first["error"]["code"], -32700)
        self.assertEqual(second, {"jsonrpc": "2.0", "id": 2, "result": "pong"})
        self.assertEqual(third, {"jsonrpc": "2.0", "id": 3, "result": "pong"})
        self.assertIsNone(read_message(outstream))

    def test_unknown_method_answers_method_not_found(self):
        instream = framed(b'{"jsonrpc":"2.0","id":3,"method":"khong.ton.tai"}')
        outstream = io.BytesIO()

        serve(instream, outstream, {})

        outstream.seek(0)
        response = read_message(outstream)
        self.assertEqual(response["id"], 3)
        self.assertEqual(response["error"]["code"], -32601)

    def test_handler_crash_does_not_kill_the_loop(self):
        def boom(params, progress):
            raise ValueError("vỡ")

        instream = framed(
            b'{"jsonrpc":"2.0","id":1,"method":"boom"}',
            b'{"jsonrpc":"2.0","id":2,"method":"ping"}',
        )
        outstream = io.BytesIO()

        serve(instream, outstream, {"boom": boom, "ping": lambda params, progress: "pong"})

        outstream.seek(0)
        read_message(outstream)
        second = read_message(outstream)

        self.assertEqual(second, {"jsonrpc": "2.0", "id": 2, "result": "pong"})

    def test_handler_crash_is_logged_with_its_cause(self):
        def boom(params, progress):
            raise ValueError("vỡ ở giữa")

        with self.assertLogs("backend.rpc_server", level="ERROR") as captured:
            serve(
                framed(b'{"jsonrpc":"2.0","id":1,"method":"boom"}'),
                io.BytesIO(),
                {"boom": boom},
            )

        self.assertIn("vỡ ở giữa", "\n".join(captured.output))

    def test_domain_error_carries_stable_code_and_failed_step(self):
        def fail(params, progress):
            raise RpcError("NO_WORKBOOK", "Chưa mở file Excel nào", step=3)

        instream = framed(b'{"jsonrpc":"2.0","id":9,"method":"fail"}')
        outstream = io.BytesIO()

        serve(instream, outstream, {"fail": fail})

        outstream.seek(0)
        response = read_message(outstream)

        self.assertEqual(response["error"]["message"], "Chưa mở file Excel nào")
        self.assertEqual(response["error"]["data"], {"code": "NO_WORKBOOK", "step": 3})

    def test_progress_notifications_precede_the_result_and_carry_no_id(self):
        def export(params, progress):
            progress(1, 2, "Đọc dải thùng")
            progress(2, 2, "Dán vào sheet mới")
            return "xong"

        instream = framed(b'{"jsonrpc":"2.0","id":12,"method":"box.export"}')
        outstream = io.BytesIO()

        serve(instream, outstream, {"box.export": export})

        outstream.seek(0)
        first = read_message(outstream)
        second = read_message(outstream)
        final = read_message(outstream)

        self.assertEqual(first, {
            "jsonrpc": "2.0",
            "method": "progress",
            "params": {"token": 12, "step": 1, "total": 2, "label": "Đọc dải thùng"},
        })
        self.assertEqual(second["params"]["step"], 2)
        self.assertEqual(final, {"jsonrpc": "2.0", "id": 12, "result": "xong"})


class TestSidecarProcess(unittest.TestCase):

    def _ask(self, body: bytes, timeout: int = 30):
        request = b"Content-Length: " + str(len(body)).encode("ascii") + b"\r\n\r\n" + body
        process = subprocess.Popen(
            [sys.executable, "-m", "backend"],
            cwd=str(Path(__file__).parent.parent),
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        received = {}

        def read_response():
            received["message"] = read_message(process.stdout)

        try:
            process.stdin.write(request)
            process.stdin.flush()
            reader = threading.Thread(target=read_response, daemon=True)
            reader.start()
            reader.join(timeout=timeout)
            self.assertIn("message", received, "sidecar không trả lời")
            return received["message"]
        finally:
            if process.poll() is None:
                process.kill()

    def test_a_domain_error_keeps_its_code_across_the_process_boundary(self):
        response = self._ask(b'{"jsonrpc":"2.0","id":7,"method":"size.scan","params":{}}')

        self.assertEqual(response["error"]["data"]["code"], "NO_WORKBOOK")
        self.assertEqual(response["error"]["message"], "Vui lòng mở file Excel trước!")

    def test_answers_over_real_pipes_then_exits_when_stdin_closes(self):
        body = b'{"jsonrpc":"2.0","id":1,"method":"sidecar.ping"}'
        request = b"Content-Length: " + str(len(body)).encode("ascii") + b"\r\n\r\n" + body

        process = subprocess.Popen(
            [sys.executable, "-m", "backend"],
            cwd=str(Path(__file__).parent.parent),
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        received = {}

        def read_response():
            received["message"] = read_message(process.stdout)

        try:
            process.stdin.write(request)
            process.stdin.flush()

            reader = threading.Thread(target=read_response, daemon=True)
            reader.start()
            reader.join(timeout=30)

            self.assertIn(
                "message", received,
                "sidecar chưa trả lời khi stdin còn mở — nhiều khả năng thiếu flush",
            )
            self.assertEqual(
                received["message"],
                {"jsonrpc": "2.0", "id": 1, "result": "pong"},
            )

            process.stdin.close()
            self.assertEqual(process.wait(timeout=30), 0)
        finally:
            if process.poll() is None:
                process.kill()


if __name__ == "__main__":
    unittest.main()
