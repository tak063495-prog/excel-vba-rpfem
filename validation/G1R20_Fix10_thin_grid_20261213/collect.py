"""Compare verified 2% runs against #44, including search work and signed brackets."""
import argparse
import json
import math
import runpy
from pathlib import Path

HERE = Path(__file__).resolve().parent
PRIOR = HERE.parent / "G1R20_Fix10_speed_20261213"
checks = runpy.run_path(str(PRIOR / "collect.py"))
read, sha = checks["read"], checks["sha"]


def inspect_log(path, result):
    rows = [line.split("\t") for line in path.read_text(encoding="utf16").splitlines()[1:]]
    steps, trials = [], []
    for row in rows:
        event = row[6]
        if event not in ("thin_grid_trial", "thin_layer_step"):
            continue
        data = dict(part.split("=", 1) for part in row[-1].split(";") if "=" in part)
        if event == "thin_grid_trial":
            a, x, b = (float(data[k]) for k in ("a", "trial", "b"))
            assert 0 < a < x < b and math.isclose(x, float(row[5]), rel_tol=1e-12)
            assert data["accepted"] in ("True", "False")
            trials.append(dict(solve_id=int(row[2]), side=row[4], a=a, trial=x, b=b,
                               signed=data["accepted"] == "True"))
        elif data["reason"] == "valid":
            a, b = float(data["root_a"]), float(data["root_b"])
            assert data["q"] == "8" and 0 < a <= b
            assert b - a <= 0.0001 * max(1., (a + b) / 2) + 1e-14  # printed VBA coordinates
            assert float(data["Fs"]) == (a if data["side"] == "lower" else b)
            steps.append(dict(side=data["side"], round=int(data["round"]), elements=int(data["elements"]),
                              solves=int(data["fs_calls"]), seconds=float(data["seconds"]), a=a, b=b))
    result["thin_steps"] = steps
    result["grid_trials"] = trials


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("runs", nargs="+", type=Path)
    cli.add_argument("--delivery", type=Path, default=HERE.parents[1] / "versions/G1R20_Fix10/delivery")
    cli.add_argument("--cancel", type=Path, required=True, help="separate P10A cancellation run")
    cli.add_argument("--out", type=Path, default=HERE / "RESULTS.json")
    args = cli.parse_args()
    if not __debug__:
        raise RuntimeError("Run with Python assertions enabled")
    previous = read(PRIOR / "RESULTS.json")
    book = sha(args.delivery / "RPFEM_20261207_G1R20_Fix10.xlsm")
    dll = sha(args.delivery / "rpfem_native_x64.dll")
    assert dll == previous["dll_sha256"]
    results = {}
    for folder in args.runs:
        done = read(folder / "results/ALL_FINISHED.json")
        assert done["source_sha_unchanged"] and done["dll_sha_unchanged"]
        for case, status in done["statuses"].items():
            assert case not in results and status == "PASS_TARGET", case
            old = previous["cases"][case]
            result = checks["collect"](folder, case, {**old, "dll_sha256": dll}, book, dll)
            assert result["input_sha256"] == old["input_sha256"], case
            result["previous"].update(solve_count=old["solve_count"], element_counts=old["element_counts"],
                                      dll_calls=old["events"]["accuracy_dll_call"])
            inspect_log(folder / "cases" / case / "analysis.tsv", result)
            results[case] = result
    assert results.keys() == previous["cases"].keys() and len(results) == 26
    for case in ("P06N", "P06A"):
        result = results[case]
        assert result["grid_trials"] and result["thin_steps"]
        assert result["solve_count"] < result["previous"]["solve_count"]
        assert result["events"]["accuracy_dll_call"] < result["previous"]["dll_calls"]
    total = round(sum(r["analysis_seconds"] for r in results.values()), 3)
    record = dict(previous_workbook_sha256=previous["workbook_sha256"], workbook_sha256=book,
                  dll_sha256=dll, preset="RPX_Speed2pctPreset", gap_target=0.02, fs_tolerance=0.0001,
                  previous_sum_seconds=previous["sum_seconds"], sum_seconds=total,
                  cancellation_test=checks["check_cancellation"](args.cancel, book),
                  cases=dict(sorted(results.items())))
    args.out.write_text(json.dumps(record, ensure_ascii=False, allow_nan=False, indent=2) + "\n",
                        encoding="utf8", newline="\n")
    print("PASS 26 cases, analysis seconds", previous["sum_seconds"], "->", total)


if __name__ == "__main__":
    main()
