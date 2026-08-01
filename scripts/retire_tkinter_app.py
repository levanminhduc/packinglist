import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent

REMOVE_TESTS = [
    "tests/test_box_list_export_progress_dialog.py",
    "tests/test_copy_sheet_progress_dialog.py",
    "tests/test_auto_write_hide_after_import.py",
    "tests/test_quantity_reconciliation.py",
    "tests/test_box_reconciliation.py",
]

REMOVE_APP = [
    "excel_realtime_controller.py",
    "excel_realtime_controller.spec",
    "ui/excel_realtime_controller.py",
    "ui/size_quantity_input_dialog.py",
    "ui/po_update_dialog.py",
    "ui/color_code_update_dialog.py",
    "ui/pdf_import_dialog.py",
    "ui/pdf_reader_dialog.py",
    "ui/sheet_rename_dialog.py",
    "ui/copy_sheet_progress_dialog.py",
    "ui/box_list_export_progress_dialog.py",
    "ui/duplicate_size_dialog.py",
]

MUST_KEEP = [
    "excel_viewer.py",
    "ui/excel_viewer_window.py",
    "ui/ui_config.py",
    "ui/size_filter_dialog.py",
    "ui/size_filter_config_dialog.py",
    "ui/settings_dialog.py",
]

UI_INIT_AFTER = '''from ui.ui_config import UIConfig
from ui.size_filter_dialog import SizeFilterDialog
from ui.size_filter_config_dialog import SizeFilterConfigDialog

__all__ = ["UIConfig", "SizeFilterDialog", "SizeFilterConfigDialog"]
'''

VIEWER_LAUNCH_OLD = '''            controller_script = Path(__file__).parent.parent / "excel_realtime_controller.py"

            if not controller_script.exists():
                messagebox.showerror(
                    "Lỗi",
                    f"Không tìm thấy file excel_realtime_controller.py"
                )
                return

            subprocess.Popen([sys.executable, str(controller_script)])'''

VIEWER_LAUNCH_NEW = '''            root = Path(__file__).parent.parent
            candidates = [
                root / "dist" / "ExcelController" / "ExcelRealtimeController.exe",
                root / "ExcelRealtimeController.exe",
            ]
            controller_exe = next((p for p in candidates if p.exists()), None)

            if controller_exe is None:
                messagebox.showerror(
                    "Lỗi",
                    "Không tìm thấy ExcelRealtimeController.exe.\\n\\n"
                    "Hãy chạy build_csharp.ps1 để tạo bản phát hành."
                )
                return

            subprocess.Popen([str(controller_exe)])'''

SHARED_CONFIG_OLD = '''    def test_the_tkinter_entry_point_is_still_present(self):
        self.assertTrue((PROJECT_ROOT / "excel_realtime_controller.py").exists())
        self.assertTrue((PROJECT_ROOT / "ui" / "excel_realtime_controller.py").exists())

'''


def edit(root: Path, rel: str, old: str, new: str, report):
    path = root / rel
    if not path.exists():
        report.append(f"BO QUA (khong co): {rel}")
        return
    text = path.read_text(encoding="utf-8")
    if old not in text:
        report.append(f"CANH BAO: khong tim thay doan can sua trong {rel}")
        return
    path.write_text(text.replace(old, new, 1), encoding="utf-8")
    report.append(f"da sua {rel}")


def apply_removal(root: Path):
    report = []

    for rel in REMOVE_TESTS + REMOVE_APP:
        target = root / rel
        if target.exists():
            target.unlink()
            report.append(f"da xoa {rel}")
        else:
            report.append(f"BO QUA (khong co): {rel}")

    (root / "ui" / "__init__.py").write_text(UI_INIT_AFTER, encoding="utf-8")
    report.append("da sua ui/__init__.py - bo import ExcelRealtimeController")

    edit(root, "ui/excel_viewer_window.py",
         VIEWER_LAUNCH_OLD, VIEWER_LAUNCH_NEW, report)
    edit(root, "tests/test_shared_config.py", SHARED_CONFIG_OLD, "", report)

    return report


def verify(root: Path):
    problems = []

    for rel in MUST_KEEP:
        if not (root / rel).exists():
            problems.append(f"MAT file phai giu: {rel}")

    checks = [
        ("excel_viewer import duoc", "import excel_viewer"),
        ("backend import duoc",
         "from backend.command_registry import command_names; assert len(command_names()) > 30"),
        ("ui package import duoc", "import ui"),
    ]
    for label, code in checks:
        proc = subprocess.run([sys.executable, "-c", code], cwd=str(root),
                              capture_output=True, text=True, encoding="utf-8", errors="replace")
        if proc.returncode != 0:
            tail = (proc.stderr or "").strip().splitlines()
            problems.append(f"{label}: THAT BAI - {tail[-1] if tail else '?'}")

    proc = subprocess.run(
        [sys.executable, "-m", "pytest", "tests/", "--color=no", "-q", "-p", "no:cacheprovider"],
        cwd=str(root), capture_output=True, text=True, encoding="utf-8", errors="replace")
    lines = proc.stdout.splitlines()
    summary = next((ln for ln in reversed(lines)
                    if "passed" in ln or "failed" in ln or "error" in ln), "?")
    for ln in lines:
        if ln.startswith(("FAILED", "ERROR")):
            problems.append(ln)

    return summary, problems


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Go bo app tkinter sau khi ban C# da chay on dinh (task 12.3 + 12.5)")
    parser.add_argument("--apply", action="store_true",
                        help="Thuc su xoa trong repo. Mac dinh chi chay thu trong thu muc tam.")
    args = parser.parse_args()

    if not args.apply:
        sandbox = Path(tempfile.mkdtemp(prefix="retire-tkinter-"))
        print(f"CHAY THU trong {sandbox}")
        for name in ("excel_automation", "backend", "ui", "tests", "config", "data"):
            source = PROJECT_ROOT / name
            if source.exists():
                shutil.copytree(source, sandbox / name,
                                ignore=shutil.ignore_patterns("__pycache__", "*.pyc", "cache"))
        for name in ("excel_realtime_controller.py", "excel_viewer.py", "main.py",
                     "excel_realtime_controller.spec", "excel_backend.spec"):
            source = PROJECT_ROOT / name
            if source.exists():
                shutil.copy2(source, sandbox / name)
        root = sandbox
    else:
        root = PROJECT_ROOT
        print(f"AP DUNG THAT vao {root}")

    try:
        for line in apply_removal(root):
            print("  " + line)

        print("\n=== Kiem tra sau khi go ===")
        summary, problems = verify(root)
        print("  " + summary)
        for problem in problems:
            print("  " + problem)

        if problems:
            print("\nKET LUAN: CON VAN DE - chua nen ap dung that")
            return 1

        print("\nKET LUAN: AN TOAN")
        if not args.apply:
            print("Chay lai voi --apply de go bo that (nho commit truoc).")
        return 0
    finally:
        if not args.apply:
            shutil.rmtree(root, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
