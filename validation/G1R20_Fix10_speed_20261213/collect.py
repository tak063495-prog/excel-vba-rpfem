"""Validate completed Excel runs and collect their timings and physical audit results."""
import argparse
import hashlib
import json
import math
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
INPUTS = ROOT / "docs/benchmarks/G1R17_native26_20261013/data/inputs"
BASE = HERE.parent / "G1R20_Fix10_p06_20261213/RESULTS.json"


def read(path):
    return json.loads(path.read_text(encoding="utf8"))


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def collect(folder, case, before, book_hash, dll_hash):
    result = read(folder / "results" / f"{case}.json")
    data = folder / "cases" / case
    source = folder / "inputs" / f"{case}.json"
    assert result["case"] == case and result["status"] == "PASS_TARGET", case
    assert result["input_sha256"] == sha(source) and read(source) == read(INPUTS / source.name)
    assert result["source_sha256"] == book_hash and result["dll_sha256"] == dll_hash == before["dll_sha256"]
    assert result["preset_macro"] == "RPX_Speed2pctPreset" and result["preset_check"]["pass"]
    assert result["production_source_check"]["pass"] and not result.get("extra_settings")
    settings = result["actual_settings"]
    assert (settings["GAP"], settings["FS_TOL"], settings["QUADRATURE"]) == (0.02, 0.0001, 8)
    assert result["result_current"] and not result["root_search_incomplete"]
    assert result["summary_fields"][12:16] == ["True", "True", "False", "False"]
    lo, hi = result["lower_fs"], result["upper_fs"]
    assert 0 < lo <= hi < math.inf
    gap = 2 * (hi - lo) / (hi + lo)
    assert gap <= 0.02 and math.isclose(result["relative_gap"], gap, rel_tol=1e-12, abs_tol=1e-14)
    audit = result["independent_audit"]
    assert audit["pass"] and result["witness_q"] == [8, 8]
    assert [w["side"] for w in audit["results"]] == ["lower", "upper"]
    for w, fs in zip(audit["results"], (lo, hi)):
        assert w["pass"] and w["physical_audit"]["pass"] and w["metadata"]["q"] == 8
        assert math.isclose(w["metadata"]["fs"], fs, rel_tol=1e-12)
    log = data / "analysis.tsv"
    assert sha(log) == result["log_summary"]["log_sha256"]
    lines = log.read_text(encoding="utf16").splitlines()
    final = lines[-1].split("\t")
    assert final[6] == "run_end" and float(final[1]) == result["analysis_seconds"] > 0
    events = ["order_cache_lookup", "accuracy_dll_call", "phi_zero_upper_optimum",
              "thin_native_search", "upper_scale_retry", "hsd_border_quality"]
    return {
        "previous": {k: before[k] for k in ["analysis_seconds", "relative_gap", "lower_fs", "upper_fs"]},
        **{k: result[k] for k in ["analysis_seconds", "relative_gap", "lower_fs", "upper_fs",
                                  "element_counts", "root_width", "root_search_incomplete",
                                  "witness_q", "status", "input_sha256", "independent_audit"]},
        "solve_count": result["log_summary"]["solve_count"],
        "events": {event: sum(f"\t{event}\t" in line for line in lines) for event in events},
        "analysis_log_sha256": sha(log),
        "witness_sha256": {side: sha(data / f"witness_{side}.bin") for side in ("lower", "upper")},
    }


def check_cancellation(folder, book_hash):
    run = read(folder / "results/P10A.json")
    assert run["source_sha256"] == book_hash and run["production_source_check"]["pass"]
    assert run["status"] == "CANCELLED_BY_USER" and not run["fs_obtained"]
    assert run["error_number"] == 18 and run["error"] == "ANALYSIS_CANCELLED"
    log = folder / "cases/P10A/analysis.tsv"
    assert sha(log) == run["log_summary"]["log_sha256"]
    lines = log.read_text(encoding="utf16").splitlines()
    cancelled = [r for r in lines if "\taccuracy_dll_call\t" in r and "cancelled=True" in r]
    assert len(cancelled) == 1 and "finite_candidate=False" in cancelled[0]
    assert "\trun_end\t" in lines[-1] and "status=CANCELLED" in lines[-1]
    return {"case": "P10A", "cancelled_calls": len(cancelled), "status": run["status"],
            "fs_obtained": False, "analysis_log_sha256": sha(log)}


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("runs", nargs="+", type=Path, help="completed batch folders, each with results, cases and inputs")
    cli.add_argument("--delivery", type=Path, default=ROOT / "versions/G1R20_Fix10/delivery")
    cli.add_argument("--cancel", type=Path, help="separate P10A batch stopped during a native call")
    cli.add_argument("--out", type=Path, default=HERE / "RESULTS.json")
    args = cli.parse_args()
    if not __debug__:
        raise RuntimeError("Run with Python assertions enabled")
    base = read(BASE)
    cases = {**base["ordinary_cases"], **base["p06_cases"]}
    book_hash = sha(args.delivery / "RPFEM_20261207_G1R20_Fix10.xlsm")
    dll_hash = sha(args.delivery / "rpfem_native_x64.dll")
    records = {}
    for run in args.runs:
        done = read(run / "results/ALL_FINISHED.json")
        assert done["source_sha_unchanged"] and done["dll_sha_unchanged"]
        for case, status in done["statuses"].items():
            assert status == "PASS_TARGET", case
            assert case not in records, case
            records[case] = collect(run, case, cases[case]["candidate"], book_hash, dll_hash)
    assert records.keys() == cases.keys() and len(records) == 26
    previous = sum(r["previous"]["analysis_seconds"] for r in records.values())
    current = sum(r["analysis_seconds"] for r in records.values())
    assert current < previous
    result = {
        "previous_workbook_sha256": base["actual_distribution_workbook_sha256"],
        "workbook_sha256": book_hash, "dll_sha256": dll_hash,
        "preset": "RPX_Speed2pctPreset", "gap_target": 0.02, "fs_tolerance": 0.0001,
        "previous_sum_seconds": round(previous, 3), "sum_seconds": round(current, 3),
        "cases": dict(sorted(records.items())),
    }
    if args.cancel:
        result["cancellation_test"] = check_cancellation(args.cancel, book_hash)
    args.out.write_text(json.dumps(result, ensure_ascii=False, indent=2, allow_nan=False) + "\n",
                        encoding="utf8", newline="\n")
    print(f"PASS 26 cases, total analysis seconds {previous:.3f} -> {current:.3f}")


if __name__ == "__main__":
    main()
