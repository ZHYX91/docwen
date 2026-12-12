"""Measure the batch list on a guest desktop. Run from the checkout with
python -m tools.batch_list_benchmark --output NEW_DIRECTORY --guest ID

Each sample uses a fresh process and warms a separate 50-row list. The timer
ends after Qt handles viewport paint, before compositor/display latency.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import platform
import subprocess
import sys
from pathlib import Path
from time import perf_counter

from tools.run_lease import managed_run
from tools.run_source import source_environment

SIZES = (50, 500, 2000)
REPEATS = 5
WIDTHS = (400, 560) * 5
SCROLL_PERCENT = (10, 30, 60, 80, 100, 90, 70, 40, 20, 0)
ROOT = Path(__file__).resolve().parents[1]


def dataset(size: int) -> list[str]:
    # Fixed virtual paths; use the same resolver seam as the widget tests.
    return [f"/docwen-benchmark/{i:04d}-{'年度工作报告及附件' * (1 + i % 4)}.md" for i in range(size)]


def distribution(values: list[float]) -> dict:
    ordered = sorted(values)
    return {
        "n": len(values),
        **{f"p{p}": ordered[math.ceil(p * len(values) / 100) - 1] for p in (50, 95, 99)},
    }


def summarize(samples: list[dict]) -> dict:
    if len(samples) != REPEATS or any(row["environment"] != samples[0]["environment"] for row in samples):
        raise ValueError("Incomplete samples or different desktop environments")
    result = {}
    for name, count in (
        ("first_ms", 1),
        ("ready_ms", 1),
        ("peak_bytes", 1),
        ("resize_ms", len(WIDTHS)),
        ("scroll_ms", len(SCROLL_PERCENT)),
    ):
        values = []
        for row in samples:
            group = row[name] if count > 1 else [row[name]]
            if len(group) != count or any(not math.isfinite(v) or v <= 0 for v in group):
                raise ValueError(f"Invalid {name} sample")
            values.extend(group)
        result[name] = distribution(values)
    return result


def peak_bytes() -> int:
    if sys.platform != "win32":
        import resource

        return resource.getrusage(resource.RUSAGE_SELF).ru_maxrss * (1 if sys.platform == "darwin" else 1024)

    import ctypes as ct
    from ctypes import wintypes as wt

    class Counters(ct.Structure):
        _fields_ = [("cb", wt.DWORD), ("faults", wt.DWORD), ("peak", ct.c_size_t), ("rest", ct.c_size_t * 7)]

    counters = Counters()
    counters.cb = ct.sizeof(counters)
    current = ct.windll.kernel32.GetCurrentProcess
    current.restype = wt.HANDLE
    read = ct.windll.psapi.GetProcessMemoryInfo
    read.argtypes = [wt.HANDLE, ct.POINTER(Counters), wt.DWORD]
    if not read(current(), ct.byref(counters), counters.cb):
        raise ct.WinError()
    return counters.peak


def measure(size: int) -> dict:
    from PySide6.QtCore import QEvent, QObject, qVersion
    from PySide6.QtTest import QTest
    from PySide6.QtWidgets import QListView, QListWidget, QWidget

    from docwen_gui.app import create_qapplication
    from docwen_gui.view_models.batch_list_vm import BatchListViewModel
    from docwen_gui.widgets.batch_list import BatchList

    class PaintCounter(QObject):
        count = 0

        def eventFilter(self, watched, event):
            if event.type() == QEvent.Type.Paint:
                self.count += 1
            return False

    app = create_qapplication([])
    app.setQuitOnLastWindowClosed(False)
    if app.platformName() in {"offscreen", "minimal"}:
        raise RuntimeError("A guest desktop is required")

    def wait_until(condition):
        deadline = perf_counter() + 120
        while not condition():
            if perf_counter() >= deadline:
                raise TimeoutError("Batch list did not render")
            app.processEvents()

    def exercise(n):
        vm = BatchListViewModel()
        # The production list is a child pane. A top-level window can be
        # clamped to its layout's minimum width by the native window manager.
        window = QWidget()
        window.resize(560, 600)
        panel = BatchList(view_model=vm, parent=window)
        panel.resize(560, 600)
        window.show()
        if not QTest.qWaitForWindowExposed(window):
            raise RuntimeError("Batch panel not exposed")
        QTest.qWait(50)
        if panel.width() != 560 or panel.height() != 600:
            raise RuntimeError(f"Expected initial 560x600 panel, got {panel.width()}x{panel.height()}")
        (view,) = [v for v in panel.findChildren(QListView) if v.isVisible() and v.property("batchCategory") == "text"]
        viewport = view.viewport()
        paints = PaintCounter()
        viewport.installEventFilter(paints)
        paths = dataset(n)

        def respond(action):
            before = paints.count
            start = perf_counter()
            action()
            wait_until(lambda: paints.count > before)
            return (perf_counter() - start) * 1000

        def add():
            added, failed = vm.add_files(
                paths, file_resolver=lambda _: {"detected_format": "markdown", "workflow_category": "markdown"}
            )
            if failed or len(added) != n or view.model().rowCount() != n:
                raise RuntimeError("Missing rows")

        started = perf_counter()
        first = respond(add)
        # Card creation continues after the first paint, eight rows per tick.
        wait_until(lambda: not getattr(panel, "_pending_entry_widget_attachments", ()))
        app.processEvents()
        ready = (perf_counter() - started) * 1000
        if isinstance(view, QListWidget) and any(view.itemWidget(view.item(i)) is None for i in range(n)):
            raise RuntimeError("Missing row widgets")

        resize = []
        scroll = []
        for width in WIDTHS:
            QTest.qWait(50)
            resize.append(respond(lambda w=width: panel.resize(w, 600)))
            if panel.width() != width or panel.height() != 600:
                raise RuntimeError(f"Expected {width}x600 panel, got {panel.width()}x{panel.height()}")
        bar = view.verticalScrollBar()
        for percent in SCROLL_PERCENT:
            QTest.qWait(50)
            target = bar.maximum() * percent // 100
            if bar.value() == target:
                raise RuntimeError("No scroll movement")
            scroll.append(respond(lambda value=target: bar.setValue(value)))
            if bar.value() != target:
                raise RuntimeError("Unexpected scroll position")
        window.close()
        window.deleteLater()
        app.sendPostedEvents(None, QEvent.Type.DeferredDelete)
        return {"first_ms": first, "ready_ms": ready, "resize_ms": resize, "scroll_ms": scroll}

    exercise(50)
    sample = exercise(size)
    screen = app.primaryScreen()
    environment = [
        platform.platform(),
        platform.python_version(),
        qVersion(),
        app.platformName(),
        (screen.size().width(), screen.size().height()),
        screen.devicePixelRatio(),
        app.font().toString(),
    ]
    return {**sample, "environment": environment, "peak_bytes": peak_bytes()}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--guest", required=True)
    parser.add_argument("--worker", type=int, choices=SIZES, help=argparse.SUPPRESS)
    args = parser.parse_args()
    output = args.output.resolve()
    if args.worker:
        with output.open("x", encoding="utf-8") as stream:
            json.dump(measure(args.worker), stream)
        return

    def git(*arguments):
        return subprocess.check_output(["git", *arguments], cwd=ROOT, text=True).strip()

    manifest = {
        "guest": args.guest,
        "revision": git("rev-parse", "HEAD"),
        "status": git("status", "--porcelain"),
        "script_sha256": hashlib.sha256(Path(__file__).read_bytes()).hexdigest(),
        "dataset_sha256": hashlib.sha256(json.dumps(dataset(max(SIZES))).encode()).hexdigest(),
        "sizes": SIZES,
        "warmup_rows": 50,
        "repeats": REPEATS,
        "widths": WIDTHS,
        "scroll_percent": SCROLL_PERCENT,
    }
    output.mkdir()
    (output / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    summary = {}
    for size in SIZES:
        samples = []
        for i in range(REPEATS):
            path = output / f"{size}-{i + 1}.json"
            with managed_run(output, prefix="sample-", owner="docwen.tools.batch-list", kind="source-launch") as run:
                (run.root / "temp").mkdir()
                subprocess.run(
                    [
                        sys.executable,
                        "-m",
                        "tools.batch_list_benchmark",
                        "--worker",
                        str(size),
                        "--guest",
                        args.guest,
                        "--output",
                        str(path),
                    ],
                    cwd=ROOT,
                    env=source_environment(ROOT, run.root),
                    check=True,
                    timeout=600,
                )
                samples.append(json.loads(path.read_text(encoding="utf-8")))
        summary[size] = summarize(samples)
    (output / "summary.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
