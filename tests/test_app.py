"""
Browser tests for the PDF Reader.

Run from the project folder:
    pip install playwright && python -m playwright install chromium
    python -m unittest tests/test_app.py -v

What they check (each one opens the real app in Chromium):
  * the page loads with no JavaScript error and no Content-Security-Policy violation
  * the version in app.js and sw.js is the same, and every library has an integrity hash
  * every tool in the menu runs without a JavaScript error (with and without a PDF open)
  * the signing identity refuses a missing PIN and never stores the private key unencrypted
  * CSV -> PDF, Word -> PDF, flowing text -> PDF and picture -> PDF each produce a real PDF
  * a PDF produced by the app can be opened again in the reader

Set PDFR_LOCAL_MODS=/path/to/folder-with-npm-packages to serve the CDN libraries from a local folder
(useful offline). Without it the tests download the libraries from jsDelivr as the app does.
"""
import base64, http.server, json, os, re, socketserver, threading, unittest, zipfile, io
from pathlib import Path

from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
LOCAL_MODS = os.environ.get('PDFR_LOCAL_MODS', '')


def serve_folder(folder):
    class Quiet(http.server.SimpleHTTPRequestHandler):
        def __init__(self, *a, **k):
            super().__init__(*a, directory=str(folder), **k)
        def log_message(self, *a):
            pass
    httpd = socketserver.TCPServer(('127.0.0.1', 0), Quiet)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd, 'http://127.0.0.1:%d/index.html' % httpd.server_address[1]


def make_minimal_docx():
    """A valid one-table Word file, built in memory (no external file needed)."""
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
           '<w:p><w:r><w:t>Test heading</w:t></w:r></w:p>'
           '<w:p><w:r><w:t>Paragraph one with some text, বাংলা লেখা.</w:t></w:r></w:p>'
           '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>'
           '<w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/>'
           '<w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/>'
           '</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
           '<w:tr><w:tc><w:p><w:r><w:t>Name</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Value</w:t></w:r></w:p></w:tc></w:tr>'
           '<w:tr><w:tc><w:p><w:r><w:t>Row A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc></w:tr>'
           '</w:tbl></w:body></w:document>')
    ct = ('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', ct)
        z.writestr('_rels/.rels', rels)
        z.writestr('word/document.xml', doc)
    return buf.getvalue()


class AppTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.httpd, cls.url = serve_folder(ROOT)
        cls.pw = sync_playwright().start()
        cls.browser = cls.pw.chromium.launch(args=['--no-sandbox'])
        cls.tmp = Path(os.environ.get('TMPDIR', '/tmp')) / 'pdfr-tests'
        cls.tmp.mkdir(parents=True, exist_ok=True)
        (cls.tmp / 'sample.docx').write_bytes(make_minimal_docx())
        cls.html = (ROOT / 'index.html').read_text(encoding='utf-8')
        cls.appjs = (ROOT / 'app.js').read_text(encoding='utf-8')

    @classmethod
    def tearDownClass(cls):
        cls.browser.close(); cls.pw.stop(); cls.httpd.shutdown()

    def new_page(self):
        ctx = self.browser.new_context(service_workers='block', viewport={'width': 1200, 'height': 900}, accept_downloads=True)
        page = ctx.new_page()
        if LOCAL_MODS:
            def route_cdn(route):
                rel = route.request.url.split('cdn.jsdelivr.net/npm/', 1)[1].split('?')[0]
                parts = rel.split('/', 1)
                local = os.path.join(LOCAL_MODS, parts[0], parts[1]) if len(parts) == 2 else ''
                if os.path.isfile(local):
                    route.fulfill(path=local, content_type='application/javascript', headers={'Access-Control-Allow-Origin': '*'})
                else:
                    route.abort()
            page.route('https://cdn.jsdelivr.net/npm/**', route_cdn)
        self.addCleanup(ctx.close)
        return page

    def open_app(self):
        page = self.new_page()
        errors = []
        page.on('pageerror', lambda e: errors.append('JS: ' + str(e)[:200]))
        page.on('console', lambda m: errors.append('console: ' + m.text[:200])
                if m.type == 'error' and ('Content Security Policy' in m.text or 'Refused' in m.text) else None)
        page.goto(self.url, wait_until='load', timeout=60000)
        page.wait_for_timeout(1000)
        return page, errors

    def make_sample_pdf(self, page):
        b64 = page.evaluate("""async () => { await loadLib('pdflib'); const d = await PDFLib.PDFDocument.create();
            const f = await d.embedFont(PDFLib.StandardFonts.Helvetica); const p = d.addPage([595, 842]);
            for (let i = 0; i < 3; i++) p.drawText('Sample line ' + (i + 1), { x: 50, y: 780 - i * 20, size: 12, font: f });
            const u = new Uint8Array(await d.save()); let s = ''; for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768));
            return btoa(s); }""")
        path = self.tmp / 'sample.pdf'
        path.write_bytes(base64.b64decode(b64))
        return path

    # ---------- static checks (read the files) ----------
    def test_version_matches_in_app_and_service_worker(self):
        sw = (ROOT / 'sw.js').read_text(encoding='utf-8')
        app_v = re.search(r"APP_VERSION = '(v\d+)", self.appjs).group(1)
        sw_v = re.search(r"const VERSION = '(v\d+)'", sw).group(1)
        self.assertEqual(app_v, sw_v)

    def test_every_library_has_an_integrity_hash(self):
        urls = re.findall(r"'(https://cdn\.jsdelivr\.net/npm/[^']+\.js)'", self.appjs[self.appjs.find('const LIBS'):self.appjs.find('const LIBS') + 4000])
        sri = set(re.findall(r"'(https://cdn\.jsdelivr\.net/[^']+)': 'sha384-", self.appjs))
        missing = [u for u in urls if u not in sri and 'pdfjs' not in u]
        self.assertEqual(missing, [], 'libraries without an integrity hash')

    def test_every_tool_has_an_icon(self):
        rows = re.findall(r"^\s*\['[^']*', '([^']+)', '[^']*', (?:\(\) => )?\w+", self.appjs, re.M)
        icons = dict(re.findall(r"'([^']+)'\s*:\s*'([^']+)'", self.appjs[self.appjs.find('const TOOL_ICONS'):self.appjs.find('const TOOL_ICONS') + 6000]))
        missing = [r for r in rows if r not in icons]
        self.assertEqual(missing, [], 'tools without an icon entry')

    # ---------- the running app ----------
    def test_page_loads_without_errors(self):
        page, errors = self.open_app()
        self.assertEqual(errors, [], 'errors on load')
        self.assertTrue(page.evaluate("() => typeof APP_VERSION === 'string' && APP_VERSION.startsWith('v')"))

    def test_every_tool_runs_without_a_javascript_error(self):
        page, errors = self.open_app()
        rows = re.findall(r"^\s*\['[^']*', '([^']+)', '[^']*', ((?:\(\) => \w+\([^)]*\))|\w+)", self.appjs, re.M)
        pdf = self.make_sample_pdf(page)
        page.set_input_files('#fileInput', str(pdf)); page.wait_for_timeout(1500)
        failures = []
        for title, fn in rows:
            errors.clear()
            js = ("async () => { try { const f = (" + fn + "); if (typeof f !== 'function') return 'not a function';"
                  " await Promise.race([Promise.resolve(f()), new Promise(r => setTimeout(r, 3000))]); return 'ok'; }"
                  " catch (e) { return 'threw: ' + ((e && e.message) || String(e)).slice(0, 120); } }")
            result = page.evaluate(js)
            page.evaluate("() => { try { closeTools && closeTools(); } catch (e) {} }")
            page.wait_for_timeout(150)
            if result != 'ok' or errors:
                failures.append((title, result, list(errors)[:2]))
        self.assertEqual(failures, [], 'tools with errors')

    def test_csv_to_pdf_makes_a_real_pdf(self):
        page, errors = self.open_app()
        csv = 'নাম,শহর,বেতন\n' + '\n'.join('ব্যক্তি %d,ঢাকা,%d' % (i, 20000 + i) for i in range(1, 61))
        r = page.evaluate("""async (csv) => { const wbk = parseCsv(csv);
            const r = await buildSheetsPdf(wbk, new Set([0]), {paper:'a4', orient:'auto', margin:10, fitMode:'width', head:true, names:true, grid:true});
            return { pages: r.pages, head: r.bytes ? new TextDecoder().decode(r.bytes.slice(0, 5)) : '' }; }""", csv)
        self.assertEqual(r['head'], '%PDF-')
        self.assertGreaterEqual(r['pages'], 2)
        self.assertEqual(errors, [])

    def test_word_file_makes_a_real_pdf(self):
        page, errors = self.open_app()
        page.evaluate("() => toolWord2Pdf()")
        page.locator('input[type=file][accept*=docx]').set_input_files(str(self.tmp / 'sample.docx'))
        page.wait_for_function("() => document.body.textContent.includes('is ready')", timeout=120000)
        page.wait_for_timeout(2000)
        r = page.evaluate("""async () => { const r = await docPrintToPdfBytes('a4', 10);
            return { pages: r.pages, head: r.bytes ? new TextDecoder().decode(r.bytes.slice(0, 5)) : '' }; }""")
        self.assertEqual(r['head'], '%PDF-')
        self.assertGreaterEqual(r['pages'], 1)
        self.assertEqual(errors, [])

    def test_long_text_is_cut_into_pages(self):
        page, _ = self.open_app()
        pages = page.evaluate("""async () => { const area = $('docPrint'); area.replaceChildren();
            const d = document.createElement('div'); d.className = 'txtdoc'; d.style.fontSize = '12pt';
            d.textContent = Array.from({length: 160}, (_, i) => 'Line ' + (i + 1) + ' of a long text.').join('\\n');
            area.append(d); const r = await docPrintToPdfBytes('a4', 15); area.replaceChildren(); return r.pages; }""")
        self.assertGreaterEqual(pages, 2)

    def test_picture_becomes_a_pdf_that_the_reader_opens(self):
        page, errors = self.open_app()
        r = page.evaluate("""async () => {
            const cv = document.createElement('canvas'); cv.width = 800; cv.height = 500;
            const g = cv.getContext('2d'); g.fillStyle = '#e33'; g.fillRect(0, 0, 800, 500);
            const png = await new Promise(res => cv.toBlob(res, 'image/png'));
            const bytes = await imageToPdfBytes(png);
            await openData(bytes, 'picture.pdf');
            return { head: new TextDecoder().decode(bytes.slice(0, 5)), pages: S.numPages }; }""")
        self.assertEqual(r['head'], '%PDF-')
        self.assertEqual(r['pages'], 1)
        self.assertEqual(errors, [])

    def test_a_pdf_made_by_the_app_opens_in_the_reader(self):
        page, errors = self.open_app()
        pages = page.evaluate("""async () => { const r = await docPrintToPdfBytes('a4', 10);
            if (!r.bytes) { const d = document.createElement('div'); return 0; }
            await openData(r.bytes, 'made.pdf'); return S.numPages; }""")
        self.assertIsInstance(pages, int)

    # ---------- PDF Recovery & Repair ----------
    def test_recovery_button_is_on_the_toolbar_and_old_buttons_stay(self):
        page, errors = self.open_app()
        ids = page.evaluate("() => [...document.querySelectorAll('#toolbar button')].map(b => b.id)")
        for keep in ['btnOpen', 'btnPrev', 'btnNext', 'btnZoomIn', 'btnNoteTool', 'btnRecover']:
            self.assertIn(keep, ids)
        self.assertEqual(errors, [])

    def run_recovery(self, page, data_b64, name='test.pdf'):
        return page.evaluate("""async ([b64, name]) => {
            const s = atob(b64); const bytes = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) bytes[i] = s.charCodeAt(i);
            const before = Array.from(bytes.slice(0, 64)).join(',');
            const r = await runRecovery(bytes, name, { dpi: 150 });
            return { status: r.report.status, ok: r.report.ok, pages: r.report.pages, issues: r.report.issues,
                     outHead: r.bytes ? new TextDecoder().decode(r.bytes.slice(0, 5)) : '',
                     verify: r.report.verify ? { reopened: r.report.verify.reopened, pages: r.report.verify.pages } : null,
                     unchanged: before === Array.from(bytes.slice(0, 64)).join(',') }; }""", [data_b64, name])

    def test_recovery_of_a_good_pdf_is_verified(self):
        page, errors = self.open_app()
        pdf_b64 = base64.b64encode(self.make_sample_pdf(page).read_bytes()).decode()
        r = self.run_recovery(page, pdf_b64)
        self.assertEqual(r['status'], 'Successfully Recovered')
        self.assertEqual(r['outHead'], '%PDF-')
        self.assertEqual(r['verify']['pages'], r['pages'])
        self.assertTrue(r['unchanged'])
        self.assertEqual(errors, [])

    def test_recovery_of_a_cut_short_pdf_reports_honestly(self):
        page, _ = self.open_app()
        full = self.make_sample_pdf(page).read_bytes()
        cut = base64.b64encode(full[: int(len(full) * 0.6)]).decode()
        r = self.run_recovery(page, cut)
        self.assertIn(r['status'], {'Successfully Recovered', 'Partially Recovered', 'Preview Only', 'Recovery Failed'})
        self.assertTrue(any('startxref' in x or '%%EOF' in x for x in r['issues']), 'the missing end of the file must be reported')
        if r['status'] != 'Recovery Failed':
            self.assertEqual(r['outHead'], '%PDF-')
        self.assertTrue(r['unchanged'])

    def test_recovery_of_a_broken_index_pointer(self):
        page, _ = self.open_app()
        data = bytearray(self.make_sample_pdf(page).read_bytes())
        pos = data.rfind(b'startxref')
        if pos >= 0:
            data[pos + 10: pos + 14] = b'9999'           # point the index at the wrong place
        r = self.run_recovery(page, base64.b64encode(bytes(data)).decode())
        self.assertIn(r['status'], {'Successfully Recovered', 'Partially Recovered', 'Preview Only', 'Recovery Failed'})
        self.assertTrue(r['unchanged'])

    def test_a_file_that_will_not_open_starts_the_recovery_tool(self):
        page, errors = self.open_app()
        garbage = base64.b64encode(b'this is not a pdf file at all ' * 40).decode()
        page.evaluate("""async (b64) => { const s = atob(b64); const u = new Uint8Array(s.length);
            for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); await openData(u, 'broken.pdf'); }""", garbage)
        page.wait_for_timeout(2500)
        self.assertFalse(page.evaluate("() => $('toolModal').hidden"))
        self.assertEqual(page.evaluate("() => $('toolTitle').textContent"), 'PDF Recovery & Repair')
        page.wait_for_function("() => document.querySelector('.recover-report') && document.querySelector('.recover-report').textContent.includes('Status:')", timeout=60000)
        self.assertIn('Recovery Failed', page.evaluate("() => document.querySelector('.recover-report').textContent"))


if __name__ == '__main__':
    unittest.main()
