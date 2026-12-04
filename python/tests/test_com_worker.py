import io
import sys
import threading
import time
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.command_registry import LONG_RUNNING_METHODS, PROGRESS_METHODS
from backend.com_worker import (
    MAX_RETRY_SECONDS,
    RETRY_HRESULTS,
    RPC_E_CALL_REJECTED,
    ComWorker,
)
from backend.errors import RpcError
from backend.rpc_server import (
    DEFAULT_CALL_TIMEOUT_SECONDS,
    read_message,
    serve,
)


def framed(*bodies: bytes) -> io.BytesIO:
    stream = io.BytesIO()
    for body in bodies:
        stream.write(b"Content-Length: " + str(len(body)).encode("ascii") + b"\r\n\r\n")
        stream.write(body)
    stream.seek(0)
    return stream


class FakeComError(Exception):

    def __init__(self, hresult: int):
        super().__init__(hresult, "Call was rejected by callee.", None, None)
        self.hresult = hresult


class RecordingWorker:

    def __init__(self):
        self.timeouts = []

    def call(self, fn, timeout=None):
        self.timeouts.append(timeout)
        return fn()


class TestComWorkerCall(unittest.TestCase):

    def test_call_tra_ket_qua(self):
        worker = ComWorker()
        worker.start()
        try:
            self.assertEqual(worker.call(lambda: 42), 42)
        finally:
            worker.stop()

    def test_call_nem_lai_loi_cua_job(self):
        def refuse():
            raise ValueError("hỏng")

        worker = ComWorker()
        worker.start()
        try:
            with self.assertRaises(ValueError) as caught:
                worker.call(refuse)
        finally:
            worker.stop()

        self.assertEqual(str(caught.exception), "hỏng")

    def test_call_khong_timeout_khi_none(self):
        worker = ComWorker()
        worker.start()
        try:
            self.assertEqual(worker.call(lambda: "xong", timeout=None), "xong")
        finally:
            worker.stop()

    def test_call_timeout_raise_com_busy(self):
        released = threading.Event()

        def block():
            released.wait(timeout=10)
            return "muộn"

        worker = ComWorker()
        worker.start()
        try:
            with self.assertRaises(RpcError) as caught:
                worker.call(block, timeout=0.1)
        finally:
            released.set()
            worker.stop()

        self.assertEqual(caught.exception.code, "COM_BUSY")
        self.assertIn("Excel không phản hồi", caught.exception.message)

    def test_job_het_han_bi_bo_qua_khi_den_luot(self):
        released = threading.Event()
        da_chay = []

        def block():
            released.wait(timeout=10)
            return "muộn"

        def sau():
            da_chay.append("sau")
            return "sau"

        worker = ComWorker()
        worker.start()
        try:
            with self.assertRaises(RpcError):
                worker.call(block, timeout=0.1)
            with self.assertRaises(RpcError):
                worker.call(sau, timeout=0.1)
            released.set()
            time.sleep(0.3)
        finally:
            worker.stop()

        self.assertEqual(da_chay, [])


class TestComWorkerRetry(unittest.TestCase):

    def test_thu_lai_khi_excel_bao_ban_roi_thanh_cong(self):
        lan = {"so": 0}

        def ban_hai_lan():
            lan["so"] += 1
            if lan["so"] < 3:
                raise FakeComError(RPC_E_CALL_REJECTED)
            return "xong"

        worker = ComWorker()
        worker.start()
        try:
            self.assertEqual(worker.call(ban_hai_lan), "xong")
        finally:
            worker.stop()

        self.assertEqual(lan["so"], 3)

    def test_moi_hresult_ban_deu_duoc_thu_lai(self):
        for hresult in RETRY_HRESULTS:
            lan = {"so": 0}

            def ban_mot_lan(hresult=hresult):
                lan["so"] += 1
                if lan["so"] < 2:
                    raise FakeComError(hresult)
                return hresult

            worker = ComWorker()
            worker.start()
            try:
                self.assertEqual(worker.call(ban_mot_lan), hresult)
            finally:
                worker.stop()

    def test_loi_thuong_khong_bi_thu_lai(self):
        lan = {"so": 0}

        def vo():
            lan["so"] += 1
            raise ValueError("vỡ")

        worker = ComWorker()
        worker.start()
        try:
            with self.assertRaises(ValueError):
                worker.call(vo)
        finally:
            worker.stop()

        self.assertEqual(lan["so"], 1)

    def test_bo_cuoc_sau_khi_het_thoi_gian_thu_lai(self):
        import backend.com_worker as com_worker

        goc_max = com_worker.MAX_RETRY_SECONDS
        goc_delay = com_worker.RETRY_DELAY_SECONDS
        com_worker.MAX_RETRY_SECONDS = 0.2
        com_worker.RETRY_DELAY_SECONDS = 0.01

        def luon_ban():
            raise FakeComError(RPC_E_CALL_REJECTED)

        worker = ComWorker()
        worker.start()
        try:
            with self.assertRaises(FakeComError):
                worker.call(luon_ban)
        finally:
            worker.stop()
            com_worker.MAX_RETRY_SECONDS = goc_max
            com_worker.RETRY_DELAY_SECONDS = goc_delay

        self.assertEqual(goc_max, MAX_RETRY_SECONDS)


class TestServeTimeoutRouting(unittest.TestCase):

    def test_serve_dung_timeout_theo_method(self):
        worker = RecordingWorker()
        serve(
            framed(
                b'{"jsonrpc":"2.0","id":1,"method":"box.export"}',
                b'{"jsonrpc":"2.0","id":2,"method":"size.scan"}',
            ),
            io.BytesIO(),
            {
                "box.export": lambda params, progress: "xong",
                "size.scan": lambda params, progress: [],
            },
            worker=worker,
            long_running=LONG_RUNNING_METHODS,
        )

        self.assertEqual(worker.timeouts, [None, DEFAULT_CALL_TIMEOUT_SECONDS])

    def test_session_open_file_khong_bi_timeout(self):
        worker = RecordingWorker()
        serve(
            framed(b'{"jsonrpc":"2.0","id":1,"method":"session.open_file"}'),
            io.BytesIO(),
            {"session.open_file": lambda params, progress: True},
            worker=worker,
            long_running=LONG_RUNNING_METHODS,
        )

        self.assertEqual(worker.timeouts, [None])

    def test_serve_com_busy_tra_error_dung_shape(self):
        class BusyWorker:
            def call(self, fn, timeout=None):
                raise RpcError("COM_BUSY", "Excel không phản hồi (thử lại sau).")

        outstream = io.BytesIO()
        serve(
            framed(b'{"jsonrpc":"2.0","id":5,"method":"size.scan"}'),
            outstream,
            {"size.scan": lambda params, progress: []},
            worker=BusyWorker(),
        )

        outstream.seek(0)
        response = read_message(outstream)
        self.assertEqual(response["error"]["code"], -32603)
        self.assertEqual(response["error"]["data"]["code"], "COM_BUSY")
        self.assertIn("Excel không phản hồi", response["error"]["message"])

    def test_worker_that_bi_timeout_tra_com_busy_qua_serve(self):
        released = threading.Event()

        def block(params, progress):
            released.wait(timeout=10)
            return "muộn"

        import backend.rpc_server as rpc_server

        goc = rpc_server.DEFAULT_CALL_TIMEOUT_SECONDS
        rpc_server.DEFAULT_CALL_TIMEOUT_SECONDS = 0.1
        worker = ComWorker()
        worker.start()
        outstream = io.BytesIO()
        try:
            serve(
                framed(b'{"jsonrpc":"2.0","id":8,"method":"size.scan"}'),
                outstream,
                {"size.scan": block},
                worker=worker,
            )
        finally:
            rpc_server.DEFAULT_CALL_TIMEOUT_SECONDS = goc
            released.set()
            worker.stop()

        outstream.seek(0)
        response = read_message(outstream)
        self.assertEqual(response["error"]["data"]["code"], "COM_BUSY")


class TestLongRunningMethods(unittest.TestCase):

    def test_bao_gom_progress_methods_va_ba_lenh_com_dai(self):
        self.assertTrue(PROGRESS_METHODS <= LONG_RUNNING_METHODS)
        self.assertEqual(LONG_RUNNING_METHODS, {
            "session.open_file", "session.prepare_copied_sheet",
            "box.export", "pdf.apply_import", "pdf.parse", "pdf.import_batch",
            "pdf.check_batch",
        })

    def test_moi_lenh_long_running_deu_co_that(self):
        from backend.command_registry import COMMANDS

        for method in LONG_RUNNING_METHODS:
            self.assertIn(method, COMMANDS)

    def test_timeout_thap_hon_timeout_phia_csharp(self):
        self.assertLess(DEFAULT_CALL_TIMEOUT_SECONDS, 120.0)


if __name__ == "__main__":
    unittest.main()
