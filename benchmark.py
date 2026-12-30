"""Generate synthetic measurements or test the local ExcelPlot script. No external files required."""

import sys, os, time, tempfile, argparse, importlib.util, platform
from pathlib import Path
import numpy as np


def generate(path, n):
    x = np.r_[0:179, 177:-1:-1]
    rng = np.random.default_rng(113)
    with path.open("wb") as f:
        f.write(("SN," + ",".join(map(str, x)) + "\n").encode())
        t = np.arange(len(x)) * np.pi / 178
        base = 41 * np.sin(t) + 12 * np.sin(2 * t)
        for i in range(0, n, 5000):
            k = min(5000, n - i)
            mat = np.rint(
                base[None, :] * rng.uniform(0.8, 1.2, (k, 1))
                + rng.normal(0, 1.5, (k, len(t)))
            ).astype(np.int16)
            if i + k == n:
                mat[-1, 89] = 99
            for j, row in enumerate(mat):
                f.write(
                    (
                        "S%08d," % (i + j + 1) + ",".join(map(str, row.tolist())) + "\n"
                    ).encode()
                )


def test(path, version, large, expected, engine=False):
    file = Path(__file__).with_name("ExcelPlot_V" + version + ".py")
    spec = importlib.util.spec_from_file_location("app", file)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["app"] = mod
    spec.loader.exec_module(mod)
    app = mod.application()
    if large and version == "10":
        raise SystemExit("V10 has no large mode")
    start = time.perf_counter()
    if engine:
        if version != "11":
            raise ValueError("engine mode needs V11")
        store = mod.CurveStore()
        store.ingest(path, 0, 1, 357)
        print(
            f"Loaded {store.count:,} curves in {time.perf_counter() - start:.2f}s",
            flush=True,
        )
        assert store.count == expected and store.high == 99 and store.skipped == 0
        image = mod.G.QImage(1200, 650, mod.G.QImage.Format_ARGB32_Premultiplied)
        image.fill(mod.Qt.white)
        x = mod.smoothblock(store.x[None])[0]
        assert len(x) == 1425
        rect = mod.C.QRectF(80, 20, 1100, 560)
        total = 0
        for i in range(0, expected, store.block):
            y = store.read(i, min(expected - i, store.block))
            mod.render_batch(image, rect, (0, 178, -70, 110), x, y, True)
            total += len(y)
            if i % 100000 < store.block:
                print(f"Rendered {total:,}", flush=True)
        assert total == expected and store.read(expected - 1, 1)[0, 89] == 99
        assert any(
            image.pixelColor(x, y).name() == "#196bcc"
            for x in range(628, 633)
            for y in range(51, 58)
        ), "sentinel missing"
        print(f"V11 full engine, {total:,} curves, {time.perf_counter() - start:.2f}s")
        if os.name == "posix":
            import resource

            print(
                "Peak RSS %.1f MiB"
                % (
                    resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
                    / (1048576 if sys.platform == "darwin" else 1024)
                )
            )
        store.close()
        return
    if large:
        w = mod.LargeWindow()
        w.resize(1200, 760)
        w.open_path(path, 0, 1, 357)
    else:
        w = mod.Window()
        w.resize(1200, 760)
        w.install_book(mod.read_file(path), path)
    w.show()
    app.processEvents()
    if large:
        while w.canvas.done < w.store.count:
            if w.canvas.paused:
                raise RuntimeError(w.status.text())
            w.canvas.advance()
        app.processEvents()
    snap = w.grab()
    elapsed = time.perf_counter() - start
    if large:
        n = w.store.count
        w.query.setText("S%08d" % n)
        w.find()
        assert w.canvas.focusrow == n - 1
        assert w.store.read(n - 1, 1)[0, 89] == 99
        assert w.canvas.done == n
        assert w.store.source_rows[-1] == n + 1
    else:
        n = len(w.canvas.ids)
        assert w.canvas.y.shape == (n, 1425)
        w.select_series([n - 1])
        assert w.rows_selected() == [n]
    assert n == expected
    assert not snap.isNull()
    print(
        platform.system(), version, n, "rows, 357 samples, %.2fs" % elapsed, flush=True
    )
    if os.name == "posix":
        import resource

        print(
            "Peak RSS %.1f MiB"
            % (
                resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
                / (1048576 if sys.platform == "darwin" else 1024)
            ),
            flush=True,
        )
    w.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("n", type=int)
    parser.add_argument("--version", default="11", choices=["10", "11"])
    parser.add_argument("--large", action="store_true")
    parser.add_argument(
        "--engine",
        action="store_true",
        help="Run the full V11 renderer on a fixed-size image without the interactive window",
    )
    args = parser.parse_args()
    if args.n <= 0:
        parser.error("n must be positive")
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    with tempfile.TemporaryDirectory() as d:
        p = Path(d) / "benchmark.csv"
        generate(p, args.n)
        test(p, args.version, args.large, args.n, args.engine)
