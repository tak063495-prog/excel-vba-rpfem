"""Exercise the shipped VBA limits with and without the optional DLL in fresh Excel processes."""
import argparse
import gc
import json
from pathlib import Path
import shutil
import tempfile

import win32com.client
import win32event
import win32api
import win32con
import win32process

ROOT = Path(__file__).resolve().parents[1]
DLL = "rpfem_native_x64.dll"
# Attach a read-only probe in memory to reach the same private methods used in refinement.
PROBE = """
Public Function TestVbaTimeOptions() As Variant
    Dim opt As Fix9ThinOptions, details As String
    Fix9ReadOptions opt, details
    TestVbaTimeOptions = Array(RPX_VbaTimeProfile(), RPX_HsdOrdinaryLimit(1000), opt.nominalSeconds)
End Function
Public Function TestVbaInvalid(ByVal key As String, ByVal raw As Variant) As Boolean
    Dim v As Variant
    On Error GoTo BadValue
    v = RPX_ValidateSettingValue(key, raw)
    Exit Function
BadValue:
    TestVbaInvalid = (Err.Number = 5 And InStr(Err.Description, key) > 0)
End Function
"""


def exercise(source, native, folder):
    target = folder / source.name
    shutil.copy2(source, target)
    if native:
        shutil.copy2(ROOT / "delivery" / DLL, folder / DLL)
    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    process = win32api.OpenProcess(win32con.SYNCHRONIZE, False, pid)
    book = None
    try:
        book = app.Workbooks.Open(str(target), UpdateLinks=0)
        code = book.VBProject.VBComponents("RPX_Adapt").CodeModule
        code.InsertLines(code.CountOfLines + 1, PROBE)
        macro = "'" + book.Name + "'!"
        app.Run(macro + "RPX_Speed2pctPreset")
        info = app.Run(macro + "RPX_NativeInfo").split(";")[0]
        assert info == ("DLL_READY" if native else "DLL_NOT_FOUND"), info
        ws = book.Worksheets("設定")
        rows = {r[0]: i for i, r in enumerate(ws.Range("D4:D120").Value2, 4) if r[0]}
        assert ws.Cells(rows["GAP"], 2).Value2 == 0.02
        assert ws.Cells(rows["FS_TOL"], 2).Value2 == 0.0001

        def options():
            return tuple(app.Run(macro + "TestVbaTimeOptions"))

        initial = options()
        # The forecast includes the usual 50% endgame allowance.
        assert initial == ((False, 450, 18171) if native else (True, 21600, 864000)), initial
        ws.Cells(rows["VBA_HSD_SECONDS"], 2).Value2 = 0
        ws.Cells(rows["VBA_THIN_SECONDS"], 2).Value2 = 0
        assert options() == (not native, 450, 18171)
        ws.Cells(rows["VBA_HSD_SECONDS"], 2).Value2 = 120
        ws.Cells(rows["VBA_THIN_SECONDS"], 2).Value2 = 90000
        assert options() == (not native, 450, 18171 if native else 90000)
        free = next(i for i in range(4, 121) if i not in rows.values())
        ws.Cells(free, 4).Value2 = "ADAPT_THIN_NOMINAL_SECONDS"
        ws.Cells(free, 2).Value2 = 1234
        assert options() == (not native, 450, 1234)
        for key in ("VBA_HSD_SECONDS", "VBA_THIN_SECONDS"):
            for invalid in (-1, 31536001, "bad"):
                assert app.Run(macro + "TestVbaInvalid", key, invalid), (key, invalid)
        return process, dict(mode=info, default_limits=initial, overrides="PASS", invalid_values="PASS")
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--book", type=Path, default=next((ROOT / "delivery").glob("*.xlsm")))
    args = parser.parse_args()
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    for native in (False, True):
        with tempfile.TemporaryDirectory() as folder:
            process, result = exercise(args.book, native, Path(folder))
            print(json.dumps(result), flush=True)
            gc.collect()
            assert win32event.WaitForSingleObject(process, 30000) == win32event.WAIT_OBJECT_0
            process.Close()


if __name__ == "__main__":
    main()
