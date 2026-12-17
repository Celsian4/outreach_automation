"""Find which procedure of a VBA module LibreOffice refuses to compile.

Usage: python3 scripts/vba_lo_bisect.py MODULE.bas [OTHER_MODULE_FILES...]
LibreOffice gives no compile errors headless; this loads each procedure alone.
"""
import re, subprocess, sys, shutil, os
src = open(sys.argv[1]).read().replace("\r\n","\n")
name = re.search(r'Attribute VB_Name = "([^"]+)"', src).group(1)
# split header and procedures
lines = src.split("\n")
procs=[]; header=[]; cur=None
for ln in lines:
    if re.match(r'(Public |Private )?(Function|Sub) ', ln):
        cur=[ln]; procs.append(cur); continue
    if cur is not None:
        cur.append(ln)
        if re.match(r'End (Function|Sub)', ln): cur=None
        continue
    header.append(ln)
extra = sys.argv[2:]  # other module dirs to include
bad=[]
for i,p in enumerate(procs):
    d=f"/tmp/bis{i}"; shutil.rmtree(d, ignore_errors=True); os.makedirs(d)
    for f in extra: shutil.copy(f, d)
    body="\n".join(header)+"\n"+"\n".join(p)+"\nPublic Function ZzPing() As String\n    ZzPing = \"ok\"\nEnd Function\n"
    open(f"{d}/{name}.bas","w").write(body)
    out=subprocess.run(["python3","scripts/run_vba_lo.py",d,"--entry",f"{name}.ZzPing"],capture_output=True,text=True,timeout=120).stdout.strip()
    if out!="ok": bad.append(p[0])
    print(("OK  " if out=="ok" else "BAD ")+p[0], flush=True)
