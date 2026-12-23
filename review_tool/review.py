"""Annotation review tool. Double-click start_review.bat, or run: python review.py
Every decision is saved at once to datasets/annotations/reviews.jsonl. Your original Excel file is never changed."""
import json, os, re, sys, webbrowser, threading, datetime, zipfile
from xml.sax.saxutils import escape
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler

HERE = os.path.dirname(os.path.abspath(__file__))
ANNOTATIONS = os.path.join(os.path.dirname(HERE), "datasets", "annotations")
CACHE = os.path.join(ANNOTATIONS, "review_cache")     # page files and images, made by build/
LOG = os.path.join(ANNOTATIONS, "reviews.jsonl")
OUT = os.path.join(ANNOTATIONS, "merged_annotation_reviewed.xlsx")
PORT = 8766
LOCK = threading.Lock()


def read_reviews():
    state = {}
    if os.path.exists(LOG):
        with open(LOG, encoding="utf-8") as f:
            for line in f:
                try:
                    r = json.loads(line)
                    state[r["k"]] = r
                except ValueError:
                    pass  # half-written last line after a crash
    return state


def write_xlsx(path, table):
    """Plain .xlsx writer, standard library only. First row is a bold, frozen header."""
    letters = []
    for i in range(len(table[0])):
        letters.append((chr(64 + i // 26) if i >= 26 else "") + chr(65 + i % 26))
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetData>']
    for n, row in enumerate(table, 1):
        out.append(f'<row r="{n}">')
        for col, v in zip(letters, row):
            if v is None or v == "":
                continue
            style = ' s="1"' if n == 1 else ""
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                out.append(f'<c r="{col}{n}"{style}><v>{v}</v></c>')
            else:
                text = escape(re.sub("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", str(v)))
                out.append(f'<c r="{col}{n}"{style} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>')
        out.append("</row>")
    out.append("</sheetData></worksheet>")
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    pkg = "http://schemas.openxmlformats.org/package/2006"
    ct = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", f'{head}<Types xmlns="{pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{ct}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{ct}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{ct}.styles+xml"/></Types>')
        z.writestr("_rels/.rels", f'{head}<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", f'{head}<workbook xmlns="{main}" xmlns:r="{rel}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'{head}<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{rel}/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/styles.xml", f'{head}<styleSheet xmlns="{main}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf fontId="0"/><xf fontId="1" applyFont="1"/></cellXfs></styleSheet>')
        z.writestr("xl/worksheets/sheet1.xml", "".join(out))
    os.replace(tmp, path)


DITTO = ["project_no", "project_name", "location", "owner_raw", "characteristics", "start_end_year"]
NUMBER = r"[\d\s.,xX\u2013-]"


def full_name(c):
    return c.replace("_raw", "") + "_full"


def is_mark(t):
    return bool(re.fullmatch("[\u00bb\u2033\u3003]+", t))


def has_mark(v):
    return any(is_mark(t) for t in str(v).split())


def meaning(c, v, prev):
    """What a cell with ditto marks stands for, given the value above it. Empty if it can't be worked out."""
    v = str(v).strip()
    t = v.split()
    if not has_mark(v):
        return v
    if not prev:
        return ""
    if all(is_mark(x) for x in t):
        return prev
    if c == "start_end_year":
        a, b = re.split(r"\s*[\u2013-]\s*", v), re.split(r"\s*[\u2013-]\s*", prev)
        if len(a) == 2 and len(b) == 2:
            return " \u2013 ".join(b[i] if is_mark(a[i]) else a[i] for i in range(2))
        return ""
    k = 0
    while is_mark(t[k]):
        k += 1
    if c == "characteristics":
        j = len(t)
        while is_mark(t[j - 1]):
            j -= 1
        lead, unit = " ".join(t[:j]), re.sub("^" + NUMBER + "+", "", prev)
        return lead + " " + unit if re.fullmatch(NUMBER + r"*\d", lead) and unit else ""
    if c == "project_name" and k and not has_mark(" ".join(t[k:])):
        b = prev.split()
        return " ".join(b[:k] + t[k:]) if len(b) >= k else ""
    return ""


def add_full(rows, year):
    """Adds the *_full columns to one page's rows, reading downward."""
    for c in DITTO:
        prev = ""
        for d in rows:
            v = d.get(c, "")
            got = meaning(c, v, prev) if year <= 1985 else str(v)
            if year <= 1985 and has_mark(v) and full_name(c) in d:
                got = str(d[full_name(c)])
            d[full_name(c)] = got
            if got and not got.startswith("[") and d.get("row_type") not in ("subtotal", "total", "heading"):
                prev = got


def export():
    state = read_reviews()
    with open(os.path.join(CACHE, "data", "index.json"), encoding="utf-8") as f:
        index = json.load(f)
    cols = index["columns"]
    extra = [full_name(c) for c in DITTO]
    table = [cols + extra + ["review_status", "auto_check"]]
    n = 0
    for pg in index["pages"]:
        with open(os.path.join(CACHE, "data", pg["id"] + ".json"), encoding="utf-8") as f:
            page = json.load(f)
        added = [r for r in state.values() if r.get("page") == pg["id"] and r.get("new")]
        rows = []
        for r in page["rows"]:
            rows.append((r["k"], dict(r["d"]), r["st"]))
            rows += [(a["k"], dict(year=pg["y"], pdf_page=pg["p"], record_key=a["k"]), "added") for a in added if a.get("after") == r["k"]]
        keep = []
        for k, d, st in rows:
            rv = state.get(k)
            status = "reviewed before tool" if d.get("reviewed") == 1 else ""
            if rv:
                d.update(rv.get("c", {}))
                status = {"ok": "correct", "edit": "corrected", "unsure": "unsure", "drop": "not on page", "todo": ""}[rv["s"]]
                d["reviewed"] = 1 if rv["s"] in ("ok", "edit") else ""
            if status == "not on page" or (st == "added" and not rv["s"] in ("ok", "edit", "unsure")):
                continue
            keep.append((d, status, st))
        add_full([x[0] for x in keep], pg["y"])
        for d, status, st in keep:
            table.append([d.get(c, "") for c in cols + extra] + [status, st])
            n += 1
    write_xlsx(OUT, table)
    return n


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *a, **k):
        super().__init__(*a, directory=HERE, **k)

    def translate_path(self, path):
        self.directory = CACHE if path.startswith(("/data/", "/pages/")) else HERE
        return super().translate_path(path)

    def log_message(self, *a):
        pass

    def reply(self, obj, code=200):
        b = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(b)))
        self.end_headers()
        self.wfile.write(b)

    def do_GET(self):
        if self.path == "/reviews":
            return self.reply(read_reviews())
        super().do_GET()

    def do_POST(self):
        if self.headers.get("Content-Type") != "application/json":
            return self.reply({"error": "bad request"}, 400)
        body = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
        try:
            if self.path == "/save":
                body["t"] = datetime.datetime.now().isoformat(timespec="seconds")
                with LOCK, open(LOG, "a", encoding="utf-8") as f:
                    f.write(json.dumps(body, ensure_ascii=False) + "\n")
                    f.flush()
                    os.fsync(f.fileno())
                return self.reply({"ok": 1})
            if self.path == "/export":
                with LOCK:
                    n = export()
                return self.reply({"ok": 1, "rows": n, "file": OUT})
        except PermissionError:
            return self.reply({"error": "Could not write the file. If merged_annotation_reviewed.xlsx is open in Excel, close it and try again."}, 500)
        except Exception as e:
            return self.reply({"error": str(e)}, 500)
        self.reply({"error": "unknown"}, 404)


if __name__ == "__main__":
    url = f"http://127.0.0.1:{PORT}/index.html"
    ThreadingHTTPServer.allow_reuse_address = os.name != "nt"  # on Windows, never share the port with an older copy
    try:
        srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    except OSError:
        print("The review tool is already running in another window. Close that window first, then start again.")
        sys.exit(1)
    print("Review tool running at", url, "\nKeep this window open while you review. Close it when done.")
    if "--no-browser" not in sys.argv:
        webbrowser.open(url)
    srv.serve_forever()
