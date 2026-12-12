"""Exercise the benchmark controller without Qt or a desktop."""

import json
import sys
from pathlib import Path
from types import SimpleNamespace

import pytest
from tools import batch_list_benchmark as bench

pytestmark = pytest.mark.unit


def _sample():
    return {
        "environment": "guest",
        "first_ms": 12,
        "ready_ms": 300,
        "peak_bytes": 9999,
        "resize_ms": list(range(1, 11)),
        "scroll_ms": list(range(11, 21)),
    }


def test_nested_unique_data():
    small, medium, full = map(bench.dataset, bench.SIZES)
    assert len(set(full)) == 2000
    assert small == medium[:50] == full[:50]
    assert medium == full[:500]


@pytest.mark.parametrize("fail", [False, True])
def test_raw_and_summary(monkeypatch, tmp_path, fail):
    output = tmp_path / "result"
    monkeypatch.setattr(sys, "argv", ["bench", "--guest", "guest", "--output", str(output)])
    counts = []

    def worker(command, **options):
        counts.append(int(command[command.index("--worker") + 1]))
        assert options["check"] and options["timeout"] > 0
        assert Path(options["env"]["TEMP"]).is_dir()
        if fail and len(counts) == 2:
            raise TimeoutError
        Path(command[-1]).write_text(json.dumps(_sample()), encoding="utf-8")

    monkeypatch.setattr(bench, "subprocess", SimpleNamespace(run=worker, check_output=lambda *a, **kw: "mock"))
    if fail:
        with pytest.raises(TimeoutError):
            bench.main()
        assert (output / "50-1.json").exists()
        assert not (output / "summary.json").exists()
        return
    bench.main()
    assert counts == [50] * 5 + [500] * 5 + [2000] * 5
    assert json.loads((output / "2000-5.json").read_text()) == _sample()
    summary = json.loads((output / "summary.json").read_text())
    assert summary["500"]["resize_ms"] == {"n": 50, "p50": 5, "p95": 10, "p99": 10}
    assert summary["50"]["first_ms"]["n"] == 5
    with pytest.raises(FileExistsError):
        bench.main()


@pytest.mark.parametrize("key, value", [("environment", "different"), ("resize_ms", []), ("peak_bytes", float("nan"))])
def test_invalid_samples(key, value):
    with pytest.raises(ValueError):
        bench.summarize([_sample() for _ in range(4)] + [{**_sample(), key: value}])


def test_incomplete_samples():
    with pytest.raises(ValueError):
        bench.summarize([_sample()])
