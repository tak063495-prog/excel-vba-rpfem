"""Compare independent P06N solves. Require fresh audited q8 results and no DLL use in VBA."""
import argparse
import csv
import hashlib
import json
import math
from pathlib import Path
import sys

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
INPUT = ROOT / "docs/benchmarks/G1R17_native26_20261013/data/inputs/P06N.json"
# Use the repository's independent reader, never import code from the measurement folders.
sys.path.insert(0, str(ROOT / "validation/G1R20_Fix9rc9b_p06a_20261021/scripts"))
from audit_case import audit_case, read_state


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def check_workbook(path, settings, result):
    data = json.loads(INPUT.read_text(encoding="utf-8"))
    wb = load_workbook(path, read_only=True)
    try:
        config = {k: v for _, v, _, k in wb["設定"].iter_rows(
            min_row=4, max_row=400, max_col=4, values_only=True) if k}
        assert config == settings
        for sheet, start, col, width, key in [
            ("要素定義", 7, 1, 3, "points"), ("要素定義", 7, 5, 4, "regions"),
            ("要素定義", 7, 10, 11, "faces"), ("材料データ", 5, 1, 5, "materials")
        ]:
            rows = wb[sheet].iter_rows(min_row=start, max_row=start + 999, min_col=col,
                                       max_col=col + width - 1, values_only=True)
            assert [list(row) for row in rows if any(x is not None for x in row)] == data[key], key
        assert wb["浸透入力"]["D4"].value == data["water"]["coupling"] == 0
        cells = {c.coordinate: c.value for row in wb["解析結果"].iter_rows(max_row=12, max_col=3)
                 for c in row if c.value is not None}
        if result is None:
            assert "B4" not in cells and "C4" not in cells
        else:
            assert cells["A1"] == "解析完了" and cells["B8"] == settings["ANALYSIS_POLICY"]
            assert (cells["B4"], cells["C4"]) == (result["lower_fs"], result["upper_fs"])
            assert cells["B9"] == result["relative_gap"]
            assert [cells["B10"], cells["C10"]] == result["element_counts"]
            assert abs(cells["B12"] - result["root_width"]) < 1e-14
            assert 0 < cells["B11"] <= result["analysis_seconds"]
        return {"sha256": sha(path), "status": cells["A1"], "sheet_seconds": cells.get("B11")}
    finally:
        wb.close()


def parts(text):
    return dict(p.split("=", 1) for p in text.split(";") if "=" in p)


def check_batch(folder, native):
    result = json.loads((folder / "results/P06N.json").read_text(encoding="utf-8"))
    assert result["case"] == "P06N" and result["input_sha256"] == sha(INPUT)
    assert sha(folder / "inputs/P06N.json") == sha(INPUT)
    assert result["source_sha256"] == sha(next((folder / "product").glob("*.xlsm")))
    assert result["production_source_check"]["pass"] and result["preset_check"]["pass"]
    assert result["preset_macro"] == "RPX_Speed2pctPreset" and not result["extra_settings"]
    settings = result["actual_settings"]
    assert settings["GAP"] == 0.02 and settings["FS_TOL"] == 0.0001
    assert settings["ANALYSIS_POLICY"] == "DAVIS_EQUIVALENT" and settings["QUADRATURE"] == 8
    assert result["result_current"] and not result["timed_out"] and not result["error_number"]
    assert settings["VBA_HSD_SECONDS"] == 14400 and settings["VBA_THIN_SECONDS"] == 864000
    assert not result["water_on_at_finish"] and not result["pore_pressure"]
    workbook = folder / result["workbook"].replace(chr(92), "/")
    saved = check_workbook(workbook, settings, result)
    assert saved["sha256"] == result["workbook_sha256"]
    for key in ("native_start", "native_end"):
        counters = result[key].split(";")
        assert counters[0] == ("DLL_READY" if native else "DLL_NOT_FOUND")
        if not native:
            assert len(counters) > 1 and all(float(count.split("=")[1]) == 0 for count in counters[1:])
    if not native:
        assert not result["dll_sha256"] and not list(folder.rglob("*.dll"))
    else:
        assert sha(folder / "workbooks/rpfem_native_x64.dll") == result["dll_sha256"]
    case = folder / "cases/P06N"
    log = case / "analysis.tsv"
    assert sha(log) == result["log_summary"]["log_sha256"]
    assert sha(next((folder / "workbooks/RPFEM_logs").glob("*analysis.tsv"))) == sha(log)
    events = {}
    durations = []
    indicator_times = []
    budget_start = None
    peaks = dict.fromkeys(["private_bytes", "process_peak_commit_bytes", "working_set_bytes"], 0)
    brackets = {}
    with log.open(encoding="utf-16") as source:
        for row in csv.DictReader(source, delimiter="\t"):
            key = row["event"]
            events[key] = events.get(key, 0) + 1
            for name in peaks:
                peaks[name] = max(peaks[name], int(row[name]))
            detail = row["detail"]
            if not native:
                assert "HSD_SOLVE_BUDGET_EXCEEDED" not in detail and key != "hsd_budget"
                if key == "direct_dll_end":
                    assert parts(detail)["accepted"] == "False"
                if key == "vba_hsd_budget":
                    assert float(parts(detail)["floor_seconds"]) == settings["VBA_HSD_SECONDS"]
                    budget_start = float(row["elapsed_s"])
                if key == "vba_mesh_indicator":
                    assert parts(detail)["witness"] == "0" and parts(detail)["ok"] == "1"
                    assert budget_start is not None
                    indicator_times.append(float(row["elapsed_s"]) - budget_start)
            if key == "thin_layer_begin":
                nominal = float(parts(detail)["nominal_seconds"])
                assert nominal == (18171 if native else settings["VBA_THIN_SECONDS"])
            if key == "p4_final_bracket":
                data = parts(detail)
                side = data["mode"]
                endpoint = float(data["a" if side == "lower" else "b"])
                if abs(result[side + "_fs"] - endpoint) < 1e-14:
                    assert float(data["fa"]) >= 0 >= float(data["fb"]) and int(data["quadrature"]) == 8
                    a, b, width = (float(data[k]) for k in ("a", "b", "root_width"))
                    assert a < b and abs(b - a - width) < 1e-14
                    brackets[side] = dict(a=a, b=b, width=width)
            if key == "run_end":
                assert parts(detail)["status"] == "OPTIMAL"
                assert float(row["elapsed_s"]) == result["analysis_seconds"]
            if key == "solve_end":
                durations.append(float(parts(detail)["wall_seconds"]))
    assert events["run_start"] == events["run_end"] == 1
    assert events["solve_start"] == events["solve_end"] == result["log_summary"]["solve_count"]
    assert not result["log_summary"]["audit_rejections"]
    assert set(brackets) == {"lower", "upper"}
    assert abs(max(x["width"] for x in brackets.values()) - result["root_width"]) < 1e-14
    assert (events.get("accuracy_dll_call", 0) > 0) == native
    assert (events.get("vba_hsd_budget", 0) > 0) != native
    if not native:
        assert events["hsd_start"] == events["vba_hsd_budget"] == len(durations) + len(indicator_times)
    assert result["fs_obtained"] and result["independent_audit"]["pass"]
    replay = audit_case("P06N", case, json.loads(INPUT.read_text(encoding="utf-8")), result)
    assert replay["pass"] and len(replay["results"]) == 2
    assert result["witness_q"] == [8, 8]
    lo, hi = result["lower_fs"], result["upper_fs"]
    assert 0 < lo <= hi and math.isfinite(hi)
    gap = 2 * (hi - lo) / (hi + lo)
    assert abs(gap - result["relative_gap"]) < 1e-14
    for i, field in enumerate(replay["results"]):
        assert field["side"] == ("lower", "upper")[i]
        assert field["metadata"]["fs"] == (lo, hi)[i]
        assert field["metadata"]["elements"] == result["element_counts"][i]
        assert field["metadata"] == result["independent_audit"]["results"][i]["metadata"]
    record = {k: result[k] for k in (
        "status", "input_sha256", "source_sha256", "dll_sha256", "analysis_seconds",
        "lower_fs", "upper_fs", "relative_gap", "element_counts", "root_width",
        "root_search_incomplete", "witness_q", "independent_audit", "native_start", "native_end"
    )}
    record["fields"] = {s: sha(case / f"witness_{s}.bin") for s in ("lower", "upper")}
    record["event_counts"] = {k: events.get(k, 0) for k in (
        "solve_end", "accuracy_dll_call", "vba_hsd_budget", "hsd_budget", "vba_mesh_indicator",
        "thin_layer_step", "thin_layer_rejected", "audit"
    )}
    record.update(saved_workbook=saved, log_sha256=sha(log), peak_bytes=peaks, brackets=brackets,
                  nominal_thin_seconds=nominal, field_replay_pass=replay["pass"],
                  result_export_reattached=bool(result.get("export_recovery")))
    record["max_solve_wall_s"] = max(durations)
    record["max_indicator_elapsed_s"] = max(indicator_times, default=None)
    record["trials_over_300_s"] = sum(t > 300 for t in durations)
    record["concurrent_excel_at_start"] = len(result["other_excel_pids_at_start"])
    record["target_met"] = bool(result["status"] == "PASS_TARGET" and gap <= settings["GAP"]
                                and not result["root_search_incomplete"] and result["root_width"] <= settings["FS_TOL"])
    return settings, record


def triangles(folder, side):
    mesh, _, _ = read_state(folder / "cases/P06N" / f"witness_{side}.bin",
                            "DAVIS_EQUIVALENT", "reference_total")
    return {tuple(sorted(map(tuple, tri))) for tri in mesh.xy[mesh.tri].round(9)}


def main():
    if not __debug__:
        raise RuntimeError("Assertions must be enabled")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("dll", type=Path)
    parser.add_argument("vba", type=Path)
    parser.add_argument("--standalone", type=Path, help="Check published P06N workbooks as well")
    parser.add_argument("--out", type=Path, default=HERE / "RESULTS.json")
    args = parser.parse_args()
    config, dll = check_batch(args.dll, True)
    vba_config, vba = check_batch(args.vba, False)
    assert config == vba_config and dll["source_sha256"] == vba["source_sha256"]
    delta = {side: vba[side] - dll[side] for side in ("lower_fs", "upper_fs")}
    comparison = dict(delta_vba_minus_dll=delta, identical_endpoints=all(d == 0 for d in delta.values()),
                      within_fs_tolerance=all(abs(d) <= config["FS_TOL"] for d in delta.values()),
                      both_targets_met=dll["target_met"] and vba["target_met"])
    comparison["shared_triangles_1e_9m"] = {
        side: len(triangles(args.dll, side) & triangles(args.vba, side)) for side in ("lower", "upper")}
    output = dict(comparison=comparison, dll=dll, vba=vba)
    if args.standalone:
        assert not list(args.standalone.glob("*.dll"))
        output["standalone"] = {
            name: check_workbook(args.standalone / name, config, vba if "result" in name else None)
            for name in ("RPFEM_Fix10_P06N_VBA.xlsm", "RPFEM_Fix10_P06N_VBA_result.xlsm")}
    args.out.write_text(json.dumps(output,
                                   ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(comparison)


if __name__ == "__main__":
    main()
