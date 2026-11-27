import json, sys, time, urllib.request, os, subprocess, signal, shutil
import tempfile
REL = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = sys.argv[2] if len(sys.argv) > 2 else tempfile.mkdtemp(prefix='tag_extractor_test_')
PORT = 18765
srv = subprocess.Popen([sys.executable, "-I", os.path.join(REL, "tag_helper.py"), "--no-browser", "--port", str(PORT)],
                       stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)
time.sleep(1.5)
H = {"Host": f"127.0.0.1:{PORT}"}
def call(path, body=None):
    req = urllib.request.Request(f"http://127.0.0.1:{PORT}{path}", data=None if body is None else json.dumps(body).encode(),
                                 headers={"Content-Type": "application/json"})
    try:
        return json.load(urllib.request.urlopen(req))
    except urllib.error.HTTPError as e:
        return {"http": e.code, **json.loads(e.read() or b"{}")}
def job(path, body):
    r = call(path, body); assert "error" not in r, r
    while True:
        s = call("/api/status")
        if s["state"] != "running": break
        time.sleep(0.3)
    assert s["state"] == "done", s
    return s["result"]
S = os.path.join(REL, "samples")
def p(n): return os.path.join(S, n)
LAY = dict(date_col=3, time_col=4, first_col=6, name_row=6, desc_row=7, unit_row=11, data_row=15)
checks = []
def ck(name, got, want):
    ok = got == want; checks.append(ok); print(("PASS " if ok else "FAIL ") + name, "" if ok else f"got={got} want={want}")
try:
    print("info:", call("/api/info"))
    # --- select test ---
    lay = dict(date_col=1, time_col=1, first_col=2, name_row=1, desc_row=2, unit_row=3, data_row=4)
    # layout of the test workbooks is unknown -> try default first
    r = job("/api/scan", dict(file1=p("test_file1_select_workbook.xlsx"), file2=p("test_file2_select_tags.xlsx"), out_dir=OUT+"/sel",
                              header2=False, ignore_case=False, layout=LAY, merge=False, file1_more=""))
    ck("select: total/found", (r["total"], r["found"]), (13, 11))
    r = job("/api/extract", dict(workers=2, keep_empty=False, use_range=False, start="", end="", only_tags=None))
    ck("select all: rows", r["n_rows"], 120)
    ok_tags = ["11FC001.PV","11FC002.PV","11FC003.PV","11FIC004.PV","12FC001.PV","12FC002.PV","12FC003.PV"]
    r = job("/api/extract", dict(workers=2, keep_empty=False, use_range=False, start="", end="", only_tags=ok_tags))
    ck("select FC.PV: rows/files", (r["n_rows"], len(r["files"])), (120, 1))
    # --- siblings ---
    r = job("/api/scan", dict(file1=p("test_file1_siblings_workbook.xlsx"), file2=p("test_file2_siblings_tags.xlsx"), out_dir=OUT+"/sib",
                              header2=False, ignore_case=False, layout=LAY, merge=False, file1_more=""))
    ck("siblings: total/found", (r["total"], r["found"]), (23, 9))
    r = job("/api/scan", dict(file1=p("test_file1_siblings_workbook.xlsx"), file2=p("test_file2_siblings_tags.xlsx"), out_dir=OUT+"/sib",
                              header2=False, ignore_case=True, layout=LAY, merge=False, file1_more=""))
    ck("siblings ignore-case: found", r["found"], 10)
    r = job("/api/scan", dict(file1=p("test_file1_siblings_workbook.xlsx"), file2=p("test_file2_siblings_tags.xlsx"), out_dir=OUT+"/sib",
                              header2=False, ignore_case=False, layout=LAY, merge=False, file1_more=""))
    r = job("/api/extract", dict(workers=2, keep_empty=False, use_range=False, start="", end="", only_tags=None))
    ck("siblings extract: rows", r["n_rows"], 120)
    # --- merge ---
    more = p("test_file1b_merge_book2.xlsx") + "\n" + p("test_file1c_merge_book3.xlsx")
    r = job("/api/scan", dict(file1=p("test_file1_workbook.xlsx"), file2=p("test_file2_tags_merge.xlsx"), out_dir=OUT+"/mrg",
                              header2=False, ignore_case=False, layout=LAY, merge=True, file1_more=more))
    ck("merge: total/found", (r["total"], r["found"]), (5, 4))
    r = job("/api/extract", dict(workers=2, keep_empty=False, use_range=False, start="", end="", only_tags=None))
    ck("merge extract: rows", r["n_rows"], 4670)
    r = job("/api/extract", dict(workers=2, keep_empty=False, use_range=True, start="01-01-2026 00:30:00", end="02-04-2026 00:00:00", only_tags=None))
    ck("merge time range: rows", r["n_rows"], 3200)
    more = p("test_file1b_merge_book2.xlsx") + "\n" + p("test_file1d_merge_book2_copy.xlsx")
    job("/api/scan", dict(file1=p("test_file1_workbook.xlsx"), file2=p("test_file2_tags_merge.xlsx"), out_dir=OUT+"/mrg3",
                          header2=False, ignore_case=False, layout=LAY, merge=True, file1_more=more))
    r = job("/api/extract", dict(workers=2, keep_empty=False, use_range=False, start="", end="", only_tags=None))
    ck("3-way overlap: rows", r["n_rows"], 4620)
    # --- host header protection ---
    req = urllib.request.Request(f"http://127.0.0.1:{PORT}/api/info", headers={"Host": "evil.example:80"})
    try: urllib.request.urlopen(req); code = 200
    except urllib.error.HTTPError as e: code = e.code
    ck("bad Host rejected", code, 403)
finally:
    srv.terminate(); srv.wait(10)
    err = srv.stderr.read().decode()
    if err.strip(): print("STDERR:", err[-1500:])
print(f"{sum(checks)}/{len(checks)} passed")
sys.exit(0 if all(checks) else 1)
