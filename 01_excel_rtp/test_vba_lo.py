"""Smoke-test the VBA module inside LibreOffice (VBA compatibility mode).

Not identical to Excel, but it executes the same code paths: loads the workbook, injects the module
(with MsgBox removed so headless mode cannot block), runs SweepPay / SolveTargetRTP / MonteCarlo,
saves a copy and prints the results.
Usage: python test_vba_lo.py JadeDragon_RTP.xlsx vba/JadeDragon_utf8.bas out.xlsx
"""
import os
import re
import subprocess
import sys
import time

import uno
from com.sun.star.beans import PropertyValue

xlsx, bas, out = [os.path.abspath(p) for p in sys.argv[1:4]]
code = open(bas, encoding="utf-8").read()
code = re.sub(r'^Attribute VB_Name.*\n', "", code, flags=re.M)
# headless: drop message boxes (keep the logic around them)
code = re.sub(r'If MsgBox\(.*?vbYesNo\) = vbNo Then Exit Sub', "", code, flags=re.S)
code = re.sub(r'MsgBox [^\n:]*', "Debug.Print 0", code)
code = "Option VBASupport 1\n" + code
code = code.replace("    Set ws = Sh(SH_SIM)\n", "    On Error GoTo EH\n    Set ws = Sh(SH_SIM)\n",1)
code = code.replace("    Application.ScreenUpdating = True\nEnd Sub\n\nPrivate Sub PutRow", "    Application.ScreenUpdating = True\n    Exit Sub\nEH:\n    Sh(SH_SIM).Range(\"D1\").Value = \"ERR \" & Err.Number & \" \" & Err.Description & \" line \" & Erl\nEnd Sub\n\nPrivate Sub PutRow",1)

port = 2083
proc = subprocess.Popen(["soffice", "--headless", "--invisible", "--norestore",
                         f"--accept=socket,host=localhost,port={port};urp;"],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
ctx = None
local = uno.getComponentContext()
resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(60):
    try:
        ctx = resolver.resolve(f"uno:socket,host=localhost,port={port};urp;StarOffice.ComponentContext")
        break
    except Exception:
        time.sleep(0.5)
smgr = ctx.ServiceManager
desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)


def prop(n, v):
    p = PropertyValue()
    p.Name, p.Value = n, v
    return p


doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(xlsx), "_blank", 0,
                                   (prop("Hidden", True), prop("MacroExecutionMode", 4)))
libs = doc.BasicLibraries
if not libs.hasByName("Standard"):
    libs.createLibrary("Standard")
lib = libs.getByName("Standard")
if lib.hasByName("JadeDragon"):
    lib.removeByName("JadeDragon")
lib.insertByName("JadeDragon", code)
doc.calculateAll()

sp = doc.getScriptProvider()
for name in ["SweepPay", "SolveTargetRTP", "MonteCarlo"]:
    t = time.time()
    s = sp.getScript(f"vnd.sun.star.script:Standard.JadeDragon.{name}?language=Basic&location=document")
    s.invoke((), (), ())
    print(f"{name}: ok ({time.time() - t:.1f}s)")

sheets = doc.Sheets
sw = sheets.getByIndex(7)
print("--- 參數掃描")
for r in range(10, 17):
    print([sw.getCellByPosition(c, r).getString() or sw.getCellByPosition(c, r).getValue() for c in range(6)])
for r in range(2, 9):
    print(sw.getCellByPosition(7, r).getString(), sw.getCellByPosition(8, r).getValue())
sm = sheets.getByIndex(8)
print("--- 模擬結果", sheets.getByIndex(8).getCellRangeByName("D1").getString())
for r in range(6, 26):
    print(sm.getCellByPosition(0, r).getString(), "|", sm.getCellByPosition(1, r).getString())
print("restored L4 3-pay:", sheets.getByIndex(1).getCellRangeByName("B10").getValue())
doc.storeToURL(uno.systemPathToFileUrl(out), (prop("FilterName", "Calc MS Excel 2007 XML"),))
doc.close(True)
proc.terminate()
