"""Compile the corrected solver into a fresh copy; verify the saved/reopened code."""
import argparse
import hashlib
import json
from pathlib import Path
import shutil

import win32com.client

ROOT = Path(__file__).resolve().parents[1]


def normalized(text):
    return '\n'.join(line.rstrip() for line in text.replace('\r', '').splitlines() if not line.startswith('Attribute VB_')).strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--book', type=Path, required=True)
    ap.add_argument('--out', type=Path, required=True)
    args = ap.parse_args()
    source = args.book.resolve(strict=True)
    digest = hashlib.sha256(source.read_bytes()).hexdigest()
    args.out.mkdir(parents=True, exist_ok=False)
    book = (args.out / source.name).resolve()
    shutil.copy2(source, book)
    code = (ROOT / 'src/vba/RPX_Solve.bas').read_text(encoding='utf-8-sig')
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx('Excel.Application')
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.AutomationSecurity = 1
    try:
        wb = app.Workbooks.Open(str(book), UpdateLinks=0)
        cm = wb.VBProject.VBComponents('RPX_Solve').CodeModule
        cm.DeleteLines(1, cm.CountOfLines)
        cm.AddFromString('\n'.join(line for line in code.splitlines() if not line.startswith('Attribute VB_')))
        compile_button = app.VBE.CommandBars.FindControl(1, 578)
        if compile_button.Enabled:
            compile_button.Execute()
        assert not app.VBE.CommandBars.FindControl(1, 578).Enabled, 'VBA compile failed'
        wb.Save()
        wb.Close(False)
        wb = app.Workbooks.Open(str(book), UpdateLinks=0, ReadOnly=True)
        cm = wb.VBProject.VBComponents('RPX_Solve').CodeModule
        assert normalized(cm.Lines(1, cm.CountOfLines)) == normalized(code)
        compile_button = app.VBE.CommandBars.FindControl(1, 578)
        if compile_button.Enabled:
            compile_button.Execute()
        assert not app.VBE.CommandBars.FindControl(1, 578).Enabled, 'Reopen compile failed'
        wb.Close(False)
    finally:
        app.Quit()
    assert hashlib.sha256(source.read_bytes()).hexdigest() == digest
    report = dict(status='PASS', compile='PASS', reopen_compile='PASS', embedded_solver='PASS',
                  source_book_sha256=digest, workbook_sha256=hashlib.sha256(book.read_bytes()).hexdigest(),
                  solver_sha256=hashlib.sha256((ROOT / 'src/vba/RPX_Solve.bas').read_bytes()).hexdigest())
    (args.out / 'issue40_validation.json').write_text(json.dumps(report, indent=2) + '\n')
    print(json.dumps(report, indent=2))


if __name__ == '__main__':
    main()
