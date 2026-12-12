"""Verify a paired P06N run, including unrounded gap, saved fields and solver work."""
import argparse
import json
import runpy
from pathlib import Path

HERE = Path(__file__).resolve().parent
PRIOR = HERE.parent / "G1R20_Fix10_thin_grid_20261213"
grid = runpy.run_path(str(PRIOR / "collect.py"))
checks = grid["checks"]
read, sha = checks["read"], checks["sha"]


def verify(folder, book, dll, previous, isolated=True):
    done = read(folder / "results/ALL_FINISHED.json")
    assert done["source_sha_unchanged"] and done["dll_sha_unchanged"]
    assert done["statuses"] == {"P06N": "PASS_TARGET"}
    raw = read(folder / "results/P06N.json")
    assert not raw["timed_out"]
    if isolated:
        assert not raw["other_excel_pids_at_start"]
    record = checks["collect"](folder, "P06N", {**previous, "dll_sha256": dll}, book, dll)
    assert record["input_sha256"] == previous["input_sha256"]
    log = folder / "cases/P06N/analysis.tsv"
    grid["inspect_log"](log, record)
    assert record["thin_steps"] and record["grid_trials"]
    record.pop("previous")
    record["total_worker_seconds"] = round(raw["total_worker_seconds"], 3)
    record["other_excel_processes_at_start"] = len(raw["other_excel_pids_at_start"])
    record["workbook_sha256"] = book
    record["dll_sha256"] = dll
    lines = log.read_text(encoding="utf16").splitlines()
    for key in ("thin_dual_first", "thin_lower_direct_repair", "accuracy_dll_equality_direct"):
        record["events"][key] = sum(f"\t{key}\t" in row for row in lines)
    record["runner_wall_seconds"] = round(raw["runner_wall_seconds"], 3)
    record["fixed_load_projections"] = []
    record["dual_first_signs"] = []
    for line in lines:
        cells = line.split("\t")
        if cells[6] == "thin_lower_direct_repair" and "accepted=True" in cells[-1]:
            assert "load_fixed=1" in cells[-1]
            assert "original_q8_gate_required=1" in cells[-1]
            record["fixed_load_projections"].append(float(cells[5]))
        if cells[6] == "thin_dual_first":
            # Confirm the sign actually came from an audited original dual.
            ends = [s.split("\t")[-1] for s in lines
                    if "\tdirect_dll_end\t" in s and s.split("\t")[2] == cells[2]]
            if len(ends) == 1 and "accepted=True;kind=original_dual_helper;" in ends[0]:
                assert "dual_audited=True" in ends[0] and "primal_call_id=0;" in ends[0]
                record["dual_first_signs"].append(float(cells[5]))
    return record


def parallel_check(folders, prior, book, dll):
    records = {}
    for folder in folders:
        done = read(folder / "results/ALL_FINISHED.json")
        assert done["source_sha_unchanged"] and done["dll_sha_unchanged"]
        for case, status in done["statuses"].items():
            assert status == "PASS_TARGET" and case not in records
            old = prior["cases"][case]
            if case == "P06N":
                result = verify(folder, book, dll, old, isolated=False)
            else:
                result = checks["collect"](folder, case, {**old, "dll_sha256": dll}, book, dll)
                assert result["input_sha256"] == old["input_sha256"]
            records[case] = result
    assert records.keys() == prior["cases"].keys() and len(records) == 26
    return dict(sorted(records.items()))


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("baseline", type=Path, help="isolated #45 P06N batch")
    cli.add_argument("candidate", type=Path, help="isolated delivery P06N batch")
    cli.add_argument("--parallel", type=Path, nargs="+", help="parallel regression batches")
    cli.add_argument("--delivery", type=Path, default=HERE.parents[1] / "versions/G1R20_Fix10/delivery")
    cli.add_argument("--out", type=Path, default=HERE / "RESULTS.json")
    args = cli.parse_args()
    if not __debug__:
        raise RuntimeError("Run with Python assertions enabled")
    prior = read(PRIOR / "RESULTS.json")
    old = prior["cases"]["P06N"]
    dll = sha(args.delivery / "rpfem_native_x64.dll")
    assert dll == prior["dll_sha256"]
    book = sha(args.delivery / "RPFEM_20261207_G1R20_Fix10.xlsm")
    baseline = verify(args.baseline, prior["workbook_sha256"], dll, old)
    candidate = verify(args.candidate, book, dll, old)
    before = read(args.baseline / "results/P06N.json")
    after = read(args.candidate / "results/P06N.json")
    assert before["actual_settings"] == after["actual_settings"]
    assert before["runner_sha256"] == after["runner_sha256"]
    assert candidate["analysis_seconds"] <= 1200
    assert candidate["analysis_seconds"] < baseline["analysis_seconds"]
    assert candidate["solve_count"] < baseline["solve_count"]
    assert candidate["fixed_load_projections"] and candidate["dual_first_signs"]
    assert candidate["events"]["accuracy_dll_call"] < baseline["events"]["accuracy_dll_call"]
    result = dict(case="P06N", preset=after["preset_macro"], gap_target=0.02,
                  fs_tolerance=0.0001, analysis_limit_seconds=1200,
                  prior_batch_analysis_seconds=old["analysis_seconds"],
                  baseline=baseline, candidate=candidate)
    if args.parallel:
        result["parallel"] = parallel_check(args.parallel, prior, book, dll)
    args.out.write_text(json.dumps(result, indent=2, ensure_ascii=False, allow_nan=False) + "\n",
                        encoding="utf8", newline="\n")
    for row in (baseline, candidate):
        print(row["analysis_seconds"], row["total_worker_seconds"], row["relative_gap"],
              row["solve_count"], row["events"])


if __name__ == "__main__":
    main()
