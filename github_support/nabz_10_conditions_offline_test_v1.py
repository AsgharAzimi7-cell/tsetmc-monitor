# -*- coding: utf-8 -*-
"""Offline-only unit test for NABZ marketwide 10-condition signal engine.

No TSETMC requests, proxy, GitHub, SQLite database, Telegram, or source edits.
Place this file beside TSETMC_COLLECTOR_FINAL_V4.py and run:
    py nabz_10_conditions_offline_test_v1.py
Or specify source path:
    py nabz_10_conditions_offline_test_v1.py --source "C:\\path\\TSETMC_COLLECTOR_FINAL_V4.py"
"""
from __future__ import annotations
import argparse
import importlib.util
import sys
import tempfile
import zipfile
from pathlib import Path

DAY = 20261214
INSCODE = "123456789"
AVG20 = 1_000_000
PRICE_RIAL = 100_000


def load_source(path: Path):
    spec = importlib.util.spec_from_file_location("nabz_source_under_test", path)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Cannot load source: {path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    required = ["NabzSignalEngine", "NabzSignal"]
    missing = [x for x in required if not hasattr(module, x)]
    if missing:
        raise RuntimeError(f"Source does not expose signal engine: {missing}")
    return module


def engine(mod):
    return mod.NabzSignalEngine("TEST", DAY, INSCODE, AVG20)


def client_row(t, rb, rs, lb, ls, rbc=10, rsc=10, lbc=1, lsc=1,
               price=PRICE_RIAL):
    return {
        "inscode": INSCODE, "day": DAY, "t": float(t), "status": "READY",
        "rb": float(rb), "rs": float(rs), "lb": float(lb), "ls": float(ls),
        "rbc": float(rbc), "rsc": float(rsc), "lbc": float(lbc), "lsc": float(lsc),
        "price": float(price),
    }


def price_row(t, price, volume, market_time):
    return {
        "inscode": INSCODE, "day": DAY, "t": float(t),
        "price": float(price), "volume": float(volume),
        "value": float(volume * price), "trades": float(max(1, volume // 1000)),
        "market_time": float(market_time),
    }


def book_row(t, buy, sell, upper=1000.0, lower=900.0):
    return {
        "inscode": INSCODE, "day": DAY, "t": float(t), "complete": True,
        "buy": {float(k): float(v) for k, v in buy.items()},
        "sell": {float(k): float(v) for k, v in sell.items()},
        "upper": float(upper), "lower": float(lower),
    }


def nums(signals):
    return [s.number for s in signals]


def client_two(e, a, b):
    out1 = e.client(a)
    out2 = e.client(b)
    return out1 + out2


def price_two(e, a, b):
    out1 = e.price(a)
    out2 = e.price(b)
    return out1 + out2


def book_two(e, a, b):
    out1 = e.book(a)
    out2 = e.book(b)
    return out1 + out2


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", default=None,
                    help="Path to the exact V13/V13.1 source file")
    ap.add_argument("--source-zip", default=None,
                    help="V13.1 source ZIP; only TSETMC_COLLECTOR_FINAL_V4.py is extracted to a temporary folder")
    args = ap.parse_args()
    temp_source_dir = None
    if args.source_zip:
        zip_path = Path(args.source_zip).expanduser().resolve()
        if not zip_path.is_file():
            print("SOURCE_ZIP_NOT_FOUND:", zip_path)
            return 2
        temp_source_dir = tempfile.TemporaryDirectory(prefix="nabz_rule_test_")
        source = Path(temp_source_dir.name) / "TSETMC_COLLECTOR_FINAL_V4.py"
        try:
            with zipfile.ZipFile(zip_path, "r") as zf:
                matches = [n for n in zf.namelist()
                           if Path(n).name == "TSETMC_COLLECTOR_FINAL_V4.py"]
                if len(matches) != 1:
                    raise RuntimeError(f"Expected one collector source in ZIP; found {len(matches)}")
                source.write_bytes(zf.read(matches[0]))
        except Exception as exc:
            temp_source_dir.cleanup()
            print("SOURCE_ZIP_READ_ERROR:", exc)
            return 2
        source_label = str(zip_path)
    else:
        source = Path(args.source or "TSETMC_COLLECTOR_FINAL_V4.py").expanduser().resolve()
        if not source.is_file():
            print("SOURCE_NOT_FOUND:", source)
            print("Use --source-zip with the current V13.1 source package, or --source with the .py path.")
            return 2
        source_label = str(source)

    try:
        mod = load_source(source)
    except Exception:
        if temp_source_dir:
            temp_source_dir.cleanup()
        raise
    results = []
    gaps = []

    def check(name, fn):
        try:
            ok, detail = fn()
            results.append((name, bool(ok), str(detail)))
        except Exception as exc:
            results.append((name, False, f"EXCEPTION {type(exc).__name__}: {exc}"))

    # 1. Large real-person buy: interval >= 1B toman, daily per-capita >= 500M, BP >= 2.
    def c1():
        e = engine(mod)
        s = client_two(e,
            client_row(36000, 0, 0, 100000, 100000, rbc=1, rsc=1),
            client_row(36030, 100000, 50000, 100000, 150000, rbc=1, rsc=1))
        return 1 in nums(s), f"signals={nums(s)}"
    check("01 real large buy", c1)

    # 2. Mirror large real-person sell.
    def c2():
        e = engine(mod)
        s = client_two(e,
            client_row(36000, 100000, 0, 0, 100000, rbc=1, rsc=1),
            client_row(36030, 200000, 100000, 0, 100000, rbc=4, rsc=1))
        return 2 in nums(s), f"signals={nums(s)}"
    check("02 real large sell", c2)

    # 3. Legal gross buy >=25% avg20; legal sell is tested separately.
    def c3():
        e = engine(mod)
        s = client_two(e,
            client_row(36000, 100000, 100000, 0, 0),
            client_row(36030, 100000, 350000, 250000, 0))
        return (any(x.number == 3 and x.side == "buy" for x in s)
                and any(x.number == 4 and x.side == "sell" for x in s)), f"signals={[(x.number,x.side) for x in s]}"
    check("03 legal gross buy", c3)

    # 4. Real gross buy >=25% avg20; real sell is tested separately.
    def c4():
        e = engine(mod)
        s = client_two(e,
            client_row(36000, 100000, 100000, 0, 0),
            client_row(36030, 350000, 100000, 0, 250000))
        return (any(x.number == 4 and x.side == "buy" for x in s)
                and any(x.number == 3 and x.side == "sell" for x in s)), f"signals={[(x.number,x.side) for x in s]}"
    check("04 real gross buy", c4)

    # 5. Net real cumulative flow crosses +50% avg20.
    def c5():
        e = engine(mod)
        s = client_two(e,
            client_row(36000, 100000, 100000, 0, 0),
            client_row(36030, 600000, 100000, 0, 500000))
        return any(x.number == 5 and x.side == "buy" for x in s), f"signals={[(x.number,x.side) for x in s]}"
    check("05 net real flow", c5)

    def c5_sell():
        e = engine(mod)
        s = client_two(e,
            client_row(36000, 100000, 100000, 0, 0),
            client_row(36030, 100000, 600000, 500000, 0))
        return any(x.number == 5 and x.side == "sell" for x in s), f"signals={[(x.number,x.side) for x in s]}"
    check("05 net real outflow", c5_sell)

    # 6. Two-stage volume: 20% initial alert, then 50% escalation.
    def c6():
        e = engine(mod)
        a = e.price(price_row(36000, 1000, 100000, 36000))
        b = e.price(price_row(36030, 1000, 300000, 36030))
        c = e.price(price_row(36060, 1000, 600000, 36060))
        stages = [x.metrics.get("stage") for x in b + c if x.number == 6]
        return stages == ["20pct", "50pct"], f"stages={stages}; first={nums(a)}"
    check("06 abnormal volume 20/50", c6)

    # 7. Queue change exactly +25% at the limit.
    def c7():
        e = engine(mod)
        s = book_two(e,
            book_row(36000, {1000: 100000}, {}),
            book_row(36030, {1000: 125000}, {}))
        return any(x.number == 7 and x.side == "buy" for x in s), f"signals={[(x.number,x.side) for x in s]}"
    check("07 queue change 25pct", c7)

    def c7_sell():
        e = engine(mod)
        s = book_two(e,
            book_row(36000, {}, {900: 100000}),
            book_row(36030, {}, {900: 125000}))
        return any(x.number == 7 and x.side == "sell" for x in s), f"signals={[(x.number,x.side) for x in s]}"
    check("07 sell queue change 25pct", c7_sell)

    # 8. Same visible order price: initial 20% avg20, then exactly 50% reduction.
    def c8():
        e = engine(mod)
        s = book_two(e,
            book_row(36000, {999: 200000}, {1001: 10000}),
            book_row(36060, {999: 100000}, {1001: 10000}))
        return any(x.number == 8 and x.side == "buy" for x in s), f"signals={[(x.number,x.side) for x in s]}"
    check("08 visible order reduction 50pct", c8)

    def c8_sell():
        e = engine(mod)
        s = book_two(e,
            book_row(36000, {999: 10000}, {901: 200000}),
            book_row(36060, {999: 10000}, {901: 100000}))
        return any(x.number == 8 and x.side == "sell" for x in s), f"signals={[(x.number,x.side) for x in s]}"
    check("08 visible sell-order reduction 50pct", c8_sell)

    # 9. Price -3%, volume +20% avg20, interval real seller power >=1.2.
    def c9():
        e = engine(mod)
        e.client(client_row(36000, 100000, 100000, 0, 0, rbc=10, rsc=10))
        e.price(price_row(36000, 1000, 100000, 36000))
        e.client(client_row(36030, 200000, 220000, 20000, 0, rbc=11, rsc=11))
        s = e.price(price_row(36030, 970, 300000, 36030))
        return 9 in nums(s), f"signals={nums(s)}"
    check("09 price fall + sell pressure", c9)

    # 10. Price +3%, volume +20% avg20, interval real buyer power >=1.2.
    def c10():
        e = engine(mod)
        e.client(client_row(36000, 100000, 100000, 0, 0, rbc=10, rsc=10))
        e.price(price_row(36000, 1000, 100000, 36000))
        e.client(client_row(36030, 220000, 200000, 0, 20000, rbc=11, rsc=11))
        s = e.price(price_row(36030, 1030, 300000, 36030))
        return 10 in nums(s), f"signals={nums(s)}"
    check("10 price rise + buy pressure", c10)

    # Boundary / suppression tests: just below thresholds must not trigger.
    def neg6():
        e = engine(mod)
        e.price(price_row(36000, 1000, 100000, 36000))
        s = e.price(price_row(36030, 1000, 299999, 36030))
        return 6 not in nums(s), f"signals={nums(s)}"
    check("NEG volume below 20pct", neg6)

    def neg7():
        e = engine(mod)
        s = book_two(e, book_row(36000, {1000: 100000}, {}),
                     book_row(36030, {1000: 124999}, {}))
        return 7 not in nums(s), f"signals={[(x.number,x.side) for x in s]}"
    check("NEG queue below 25pct", neg7)

    def neg8():
        e = engine(mod)
        s = book_two(e, book_row(36000, {999: 200000}, {1001: 10000}),
                     book_row(36060, {999: 100001}, {1001: 10000}))
        return 8 not in nums(s), f"signals={[(x.number,x.side) for x in s]}"
    check("NEG order reduction below 50pct", neg8)

    def neg9_10():
        # Missing/insufficient movement should suppress both price-pressure rules.
        e9 = engine(mod)
        e9.client(client_row(36000, 100000, 100000, 0, 0, rbc=10, rsc=10))
        e9.price(price_row(36000, 1000, 100000, 36000))
        e9.client(client_row(36030, 200000, 220000, 20000, 0, rbc=11, rsc=11))
        s9 = e9.price(price_row(36030, 970.1, 300000, 36030))  # -2.99%
        e10 = engine(mod)
        e10.client(client_row(36000, 100000, 100000, 0, 0, rbc=10, rsc=10))
        e10.price(price_row(36000, 1000, 100000, 36000))
        e10.client(client_row(36030, 220000, 200000, 0, 20000, rbc=11, rsc=11))
        s10 = e10.price(price_row(36030, 1029.9, 300000, 36030))  # +2.99%
        return 9 not in nums(s9) and 10 not in nums(s10), f"s9={nums(s9)} s10={nums(s10)}"
    check("NEG price move below 3pct", neg9_10)

    def neg1():
        e = engine(mod)
        s = client_two(e,
            client_row(36000, 0, 0, 100000, 100000, rbc=1, rsc=1),
            client_row(36030, 99999, 50000, 100000, 149999, rbc=1, rsc=1))
        return 1 not in nums(s), f"signals={nums(s)}"
    check("NEG real buy below 1B/BP threshold", neg1)

    def neg2():
        e = engine(mod)
        s = client_two(e,
            client_row(36000, 100000, 0, 0, 100000, rbc=1, rsc=1),
            client_row(36030, 200000, 99999, 0, 100001, rbc=4, rsc=1))
        return 2 not in nums(s), f"signals={nums(s)}"
    check("NEG real sell below 1B/BP threshold", neg2)

    def neg3_4():
        e3 = engine(mod)
        s3 = client_two(e3,
            client_row(36000, 100000, 100000, 0, 0),
            client_row(36030, 100000, 349999, 249999, 0))
        e4 = engine(mod)
        s4 = client_two(e4,
            client_row(36000, 100000, 100000, 0, 0),
            client_row(36030, 349999, 100000, 0, 249999))
        return (not any(x.number == 3 for x in s3)
                and not any(x.number == 4 for x in s4)), f"s3={[(x.number,x.side) for x in s3]} s4={[(x.number,x.side) for x in s4]}"
    check("NEG gross flow below 25pct", neg3_4)

    def neg5():
        e = engine(mod)
        s = client_two(e,
            client_row(36000, 100000, 100000, 0, 0),
            client_row(36030, 599999, 100000, 0, 499999))
        return 5 not in nums(s), f"signals={nums(s)}"
    check("NEG net real flow below 50pct", neg5)

    def neg9_10_bp():
        e9 = engine(mod)
        e9.client(client_row(36000, 100000, 100000, 0, 0, rbc=10, rsc=10))
        e9.price(price_row(36000, 1000, 100000, 36000))
        e9.client(client_row(36030, 184000, 200000, 16000, 0, rbc=11, rsc=11))
        s9 = e9.price(price_row(36030, 970, 300000, 36030))  # BP 0.84, not enough sell dominance
        e10 = engine(mod)
        e10.client(client_row(36000, 100000, 100000, 0, 0, rbc=10, rsc=10))
        e10.price(price_row(36000, 1000, 100000, 36000))
        e10.client(client_row(36030, 219000, 200000, 0, 19000, rbc=11, rsc=11))
        s10 = e10.price(price_row(36030, 1030, 300000, 36030))  # BP 1.19, not enough buy dominance
        return 9 not in nums(s9) and 10 not in nums(s10), f"s9={nums(s9)} s10={nums(s10)}"
    check("NEG price pressure below 1.2", neg9_10_bp)

    def duplicate_suppression():
        # Same cumulative volume and same visible book after the trigger must not re-fire.
        e6 = engine(mod)
        e6.price(price_row(36000, 1000, 100000, 36000))
        first = e6.price(price_row(36030, 1000, 300000, 36030))
        second = e6.price(price_row(36060, 1000, 300000, 36060))
        e7 = engine(mod)
        e7.book(book_row(36000, {1000: 100000}, {}))
        first7 = e7.book(book_row(36030, {1000: 125000}, {}))
        second7 = e7.book(book_row(36060, {1000: 125000}, {}))
        return (6 in nums(first) and 6 not in nums(second)
                and 7 in nums(first7) and 7 not in nums(second7)), f"vol={nums(first)}/{nums(second)} queue={nums(first7)}/{nums(second7)}"
    check("Duplicate suppression for 6 and 7", duplicate_suppression)

    def independent_event_not_suppressed():
        e = engine(mod)
        e.book(book_row(36000, {1000: 100000}, {}))
        first = e.book(book_row(36030, {1000: 125000}, {}))
        second = e.book(book_row(36060, {1000: 156250}, {}))
        return (any(x.number == 7 for x in first)
                and any(x.number == 7 for x in second)), f"first={nums(first)} second={nums(second)}"
    check("Independent new event is not suppressed", independent_event_not_suppressed)

    def merge_overlap():
        e = engine(mod)
        s = client_two(e,
            client_row(36000, 100000, 100000, 0, 0),
            client_row(36030, 600000, 100000, 0, 500000))
        merged = e.merge(s)
        counts = [x["number"] for msg in merged for x in msg["signals"]]
        return len(merged) == 1 and all(n in counts for n in (1, 3, 4, 5)), f"messages={len(merged)} merged_signals={counts}"
    check("Overlapping reasons merged into one event", merge_overlap)

    # Rule 8 limitation probe: disappearance from top-5 is not currently treated as a zero.
    def gap8():
        e = engine(mod)
        s = book_two(e,
            book_row(36000, {999: 200000}, {1001: 10000}),
            book_row(36030, {998: 50000}, {1001: 10000}))
        return 8 not in nums(s), f"current behavior: no #8 when old price level disappears from visible depth; needs explicit design decision"
    gaps.append(("05 first snapshot already above 50%", "Rule #5 only reports a fresh crossing; if the first valid ClientType snapshot is already beyond +/-50% avg20, no signal is emitted until a later crossing."))
    gaps.append(("08 level disappears from top-5", "Current engine does not infer a zero when the old price level vanishes from visible depth."))

    passed = sum(1 for _, ok, _ in results if ok)
    failed = len(results) - passed
    print("=" * 72)
    print("NABZ 10-CONDITION OFFLINE TEST")
    print("Source:", source_label)
    print("Collector version:", getattr(mod, "COLLECTOR_VERSION", "unknown"))
    print("=" * 72)
    for name, ok, detail in results:
        print(f"{'PASS' if ok else 'FAIL'} | {name} | {detail}")
    print("-" * 72)
    print(f"RESULT: {passed}/{len(results)} checks passed; {failed} failed")
    for name, detail in gaps:
        print(f"GAP | {name} | {detail}")
    if temp_source_dir:
        temp_source_dir.cleanup()
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
