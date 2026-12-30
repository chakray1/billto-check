"""Acceptance checks N01–N12, H01–H06, S01–S06, E01, X01, A01 against the real browser UI.
Evidence workbooks/screenshots go to work/tests/outputs/<case>/.
Results summary: work/tests/acceptance-results.json
"""
import os, io, hashlib, json, re, sys, time, traceback
from pathlib import Path
import openpyxl
from playwright.sync_api import sync_playwright, Error as PWError

ROOT = Path(__file__).resolve().parents[1]
FIX = ROOT / 'tests' / 'fixtures'
OUT = ROOT / 'tests' / 'outputs'
OUT.mkdir(parents=True, exist_ok=True)
URL = os.environ.get('BILLTO_TEST_URL', 'http://127.0.0.1:8765/')
DATE = '2026-12-29'

def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()

class UI:
    def __init__(self, browser):
        self.ctx = browser.new_context(viewport={'width': 1360, 'height': 1000}, accept_downloads=True)
        self.page = self.ctx.new_page()
        self.console = []
        self.page.on('pageerror', lambda e: self.console.append('PAGEERROR ' + str(e)))
        self.page.goto(URL, wait_until='networkidle')
        self.set_date(DATE)

    def set_date(self, d):
        self.page.locator('#batchDate').evaluate("(el, d) => { el.value = d; el.dispatchEvent(new Event('change', {bubbles: true})); }", d)

    def upload(self, name):
        self.page.set_input_files('#uploadInput', str(FIX / name))
        self.page.wait_for_function("(n) => document.querySelector('#fileInfo').textContent.includes(n)", arg=name, timeout=5000)

    def run(self, expect_mapping=None):
        self.page.click('#runBtn')
        self.page.wait_for_function("() => !document.querySelector('#mappingCard').hidden || !document.querySelector('#resultsCard').hidden || !document.querySelector('#notice').hidden", timeout=35000)
        mapping = not self.page.locator('#mappingCard').is_hidden()
        results = not self.page.locator('#resultsCard').is_hidden()
        if expect_mapping is not None:
            assert mapping == expect_mapping, f'expected mapping card visible={expect_mapping}, got {mapping}; notice={self.page.inner_text("#noticeText") if not self.page.locator("#notice").is_hidden() else ""}'
        if mapping:
            return 'mapping'
        if results:
            return 'results'
        return 'notice'

    def confirm(self):
        self.page.click('#confirmMappingBtn')
        self.page.wait_for_function("() => document.querySelector('#mappingCard').hidden && !document.querySelector('#resultsCard').hidden", timeout=5000)

    def mapping_values(self):
        out = {}
        sels = self.page.locator('#mappingHost select')
        for i in range(sels.count()):
            s = sels.nth(i)
            out[s.get_attribute('data-sheet') + '.' + s.get_attribute('data-role')] = s.input_value()
        return out

    def set_mapping(self, sheet, role, col_index):
        self.page.select_option(f'select[data-sheet="{sheet}"][data-role="{role}"]', str(col_index))

    def notice(self):
        return '' if self.page.locator('#notice').is_hidden() else self.page.inner_text('#noticeText')

    def decisions(self):
        return self.page.evaluate("""() => {
          const out = {};
          document.querySelectorAll('#resultsList article').forEach(a => {
            out[a.dataset.invoice] = { decision: a.dataset.decision, text: a.innerText };
          });
          return out;
        }""")

    def approve(self, inv):
        self.page.click(f'button[data-act="approve"][data-invoice="{inv}"]')

    def reject(self, inv):
        self.page.click(f'button[data-act="reject"][data-invoice="{inv}"]')

    def edit(self, sheet, row, col, value):
        self.page.click(f'#sheetTabs button[data-sheet="{sheet}"]')
        self.page.fill(f'input.cell[data-sheet="{sheet}"][data-row="{row}"][data-col="{col}"]', value)

    def export(self, case, label=''):
        d = OUT / case
        d.mkdir(parents=True, exist_ok=True)
        with self.page.expect_download(timeout=10000) as dl:
            self.page.click('#exportBtn')
        info = dl.value
        target = d / ((label + '_' if label else '') + info.suggested_filename)
        info.save_as(str(target))
        self.page.wait_for_timeout(150)
        return target, info.suggested_filename

    def msg(self):
        return self.page.inner_text('#exportMsg')

    def close(self):
        self.ctx.close()

def read_xlsx(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for ws in wb.worksheets:
        out[ws.title] = [list(r) for r in ws.iter_rows(values_only=True)]
    return out

def sheet_rows(data, name):
    rows = data[name]
    return rows[1:]

def col(data, name, header):
    rows = data[name]
    idx = rows[0].index(header)
    return [r[idx] for r in rows[1:]]

def audit_row(data, inv):
    rows = data['Audit']
    h = rows[0]
    for r in rows[1:]:
        if r[h.index('Invoice')] == inv:
            return dict(zip(h, r))
    raise AssertionError('no audit row for ' + inv)

def reviewed_ids(data):
    return col(data, 'Reviewed', 'Invoice')

def hold_ids(data):
    return col(data, 'Hold', 'Invoice')

def run_case(name, fn, browser, results):
    t0 = time.time()
    ui = UI(browser)
    detail = ''
    try:
        detail = fn(ui) or 'ok'
        results.append({'id': name, 'pass': True, 'detail': detail, 'seconds': round(time.time() - t0, 2)})
        print(f'PASS {name}: {detail} ({time.time()-t0:.1f}s)')
    except Exception as e:
        tb = traceback.format_exc(limit=3)
        results.append({'id': name, 'pass': False, 'detail': f'{type(e).__name__}: {e}', 'trace': tb, 'seconds': round(time.time() - t0, 2)})
        print(f'FAIL {name}: {type(e).__name__}: {e}')
        try:
            (OUT / name).mkdir(parents=True, exist_ok=True)
            ui.page.screenshot(path=str(OUT / name / 'failure.png'), full_page=True)
        except Exception:
            pass
    finally:
        try:
            ui.close()
        except Exception:
            pass

# ---------------- N cases ----------------

def n01(ui):
    ui.run(expect_mapping=False)
    d = ui.decisions()
    assert d['I-101']['decision'] == 'MATCH', d['I-101']
    assert '0235:1000000101' in d['I-101']['text']
    # export with approvals for other lines
    ui.approve('I-102'); ui.approve('I-103')
    p, name = ui.export('N01'); data = read_xlsx(p)
    r = audit_row(data, 'I-101')
    assert r['Status'] == 'Reviewed' and r['Agent_decision'] == 'MATCH' and r['New_Peppol_ID'] == '0235:1000000101', r
    rev = sheet_rows(data, 'Reviewed')
    hdr = data['Reviewed'][0]
    ri = [dict(zip(hdr, x)) for x in rev if x[0] == 'I-101'][0]
    assert ri['Approved_Peppol_ID'] == '0235:1000000101' and ri['Action'] == 'No change' and ri['Human_decision'] == 'N/A (no change needed)', ri
    return f'exported {name}; I-101 kept E-1, action No change; audit match'

def n02(ui):
    ui.upload('n02_e2_valid.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions()
    assert d['I-103']['decision'] == 'MATCH', d['I-103']
    txt = d['I-103']['text']
    assert '0235:1000000202' in txt and 'Sample South LLC' in txt, txt
    # E-1 is first in Buyers, but E-2 was chosen via order/contract
    ui.approve('I-102'); p, name = ui.export('N02'); data = read_xlsx(p)
    r = audit_row(data, 'I-103')
    assert r['Agent_decision'] == 'MATCH' and r['New_Peppol_ID'] == '0235:1000000202', r
    assert 'Orders!A4,B4' in r['Evidence'] and 'Buyers!A3,D3' in r['Evidence'], r['Evidence']
    return f'I-103 matched E-2 (not first buyer E-1); evidence {r["Evidence"]}'

def n03(ui):
    before = sha(FIX / 'n03_wrong_e1.xlsx')
    ui.upload('n03_wrong_e1.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions()
    assert d['I-102']['decision'] == 'REPLACE', d['I-102']
    assert ui.page.locator('button[data-act="approve"][data-invoice="I-102"]').count() == 1
    assert 'Pending human review' in d['I-102']['text'], d['I-102']
    ui.approve('I-102'); p, name = ui.export('N03', 'approved'); data = read_xlsx(p)
    r = audit_row(data, 'I-102')
    assert r['Status'] == 'Reviewed' and r['Agent_decision'] == 'REPLACE' and r['Old_Peppol_ID'] == '0235:1000000101' and r['New_Peppol_ID'] == '0235:1000000202' and r['Human_decision'] == 'Approved', r
    assert sha(FIX / 'n03_wrong_e1.xlsx') == before
    return f'exported {name}; I-102 replaced E-1 -> E-2 only after approval; source sha256 unchanged'

def n04(ui):
    ui.upload('n04_wrong_e2.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions()
    assert d['I-101']['decision'] == 'REPLACE', d['I-101']
    ui.approve('I-101'); p, name = ui.export('N04'); data = read_xlsx(p)
    r = audit_row(data, 'I-101')
    assert r['Status'] == 'Reviewed' and r['Old_Peppol_ID'] == '0235:1000000202' and r['New_Peppol_ID'] == '0235:1000000101' and r['VAT_TRN'] == '100900000000003' and r['Human_decision'] == 'Approved', r
    return f'exported {name}; I-101 replaced E-2 -> E-1; VAT TRN unchanged'

def n05(ui):
    ui.upload('n05_empty.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions()
    assert d['I-103']['decision'] == 'FILL', d['I-103']
    ui.approve('I-103'); p, name = ui.export('N05'); data = read_xlsx(p)
    r = audit_row(data, 'I-103')
    assert r['Status'] == 'Reviewed' and r['Agent_decision'] == 'FILL' and r['Old_Peppol_ID'] in ('', None) and r['New_Peppol_ID'] == '0235:1000000202', r
    assert 'Buyers!A3,D3' in r['Evidence'], r['Evidence']
    return f'exported {name}; I-103 filled from Buyers!D3; empty old value recorded'

def n06(ui):
    ui.upload('n06_ship_to.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions()
    assert d['I-102']['decision'] == 'MATCH', d['I-102']
    txt = d['I-102']['text']
    assert '0235:1000000202' in txt and 'E-2' in txt, txt
    ui.approve('I-103'); p, name = ui.export('N06'); data = read_xlsx(p)
    r = audit_row(data, 'I-102')
    assert r['Status'] == 'Reviewed' and r['Bill_to_ID'] == 'E-2' and r['Ship_to_ID'] == 'E-1' and r['New_Peppol_ID'] == '0235:1000000202', r
    assert 'Orders!A3,B3,C3' in r['Evidence'], r['Evidence']
    return f'I-102 kept E-2 though ship-to is E-1; audit stores both fields'

def n07(ui):
    ui.upload('n07_ru_headers.xlsx')
    assert ui.run(expect_mapping=True) == 'mapping'
    vals = ui.mapping_values()
    assert vals['Invoices.po'] == '1' and vals['Invoices.peppol_id'] == '4' and vals['Invoices.invoice_id'] == '0', vals
    ui.confirm()
    d = ui.decisions()
    assert d['I-102']['decision'] == 'REPLACE', d['I-102']
    ui.approve('I-102'); p, name = ui.export('N07'); data = read_xlsx(p)
    r = audit_row(data, 'I-102')
    assert r['Status'] == 'Reviewed' and r['New_Peppol_ID'] == '0235:1000000202' and r['Human_decision'] == 'Approved', r
    return f'Russian headers mapped after confirmation; I-102 replaced -> E-2'

def n08(ui):
    ui.upload('n08_en_aliases.xlsx')
    assert ui.run(expect_mapping=True) == 'mapping'
    vals = ui.mapping_values()
    assert vals['Invoices.po'] == '1' and vals['Invoices.peppol_id'] == '4', vals
    ui.confirm()
    d = ui.decisions()
    assert d['I-103']['decision'] == 'FILL', d['I-103']
    ui.approve('I-103'); p, name = ui.export('N08'); data = read_xlsx(p)
    r = audit_row(data, 'I-103')
    assert r['Status'] == 'Reviewed' and r['New_Peppol_ID'] == '0235:1000000202' and r['Old_Peppol_ID'] in ('', None), r
    return 'Purchase Order / Peppol ID mapped after confirmation; I-103 filled -> E-2'

def n09(ui):
    ui.upload('n09_reordered.xlsx'); ui.run(expect_mapping=False)  # mapped by header names, order-insensitive
    d = ui.decisions()
    assert d['I-101']['decision'] == 'REPLACE', d['I-101']
    ui.approve('I-101'); p, name = ui.export('N09'); data = read_xlsx(p)
    r = audit_row(data, 'I-101')
    assert r['Status'] == 'Reviewed' and r['New_Peppol_ID'] == '0235:1000000101' and r['Human_decision'] == 'Approved', r
    # P-41 order moved to row 3; E-1 buyer moved to row 3; Invoice PO is col A, Invoice ID col B, address col E
    ev = r['Evidence']
    assert 'Invoices!A2,E2' in ev and 'Orders!A3,B3,C3' in ev and 'Buyers!A3,D3' in ev, ev
    return f'row/column reorder handled; evidence updated: {ev}'

def n10(ui):
    ui.upload('n10_leading_zero.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions()
    assert d['I-101']['decision'] == 'MATCH', d['I-101']
    ui.approve('I-102'); ui.approve('I-103')
    p, name = ui.export('N10'); data = read_xlsx(p)
    r = audit_row(data, 'I-101')
    assert r['PO'] == '0041' and r['New_Peppol_ID'] == '0235:1000000101' and 'Orders!A2,B2' in r['Evidence'], r
    # ensure order "41" (E-2) was not selected: the evidence row is Orders row 2 (0041)
    return 'leading-zero text key 0041 matched exactly; order 41 (E-2) not chosen; PO kept as text'

def n11(ui):
    ui.upload('n11_contact.xlsx')
    assert ui.run(expect_mapping=True) == 'mapping'
    assert 'Контакт' in ui.page.inner_text('#mappingNote'), ui.page.inner_text('#mappingNote')
    ui.confirm()
    d = ui.decisions()
    assert d['I-101']['decision'] == 'MATCH', d['I-101']
    for needle in ('Сотрудник', 'employee01', '@example'):
        assert needle not in d['I-101']['text'], (needle, d['I-101']['text'])
    ui.approve('I-102'); ui.approve('I-103')
    p, name = ui.export('N11'); data = read_xlsx(p)
    r = audit_row(data, 'I-101')
    assert r['Status'] == 'Reviewed' and r['New_Peppol_ID'] == '0235:1000000101' and r['Agent_decision'] == 'MATCH', r
    for needle in ('Сотрудник', 'employee01', '@example'):
        assert needle not in str(r), (needle, r)
    return 'contact columns ignored: address kept, contact not used in reason/evidence/audit'

def n12(ui):
    # branch A: approve both I-102 and I-103
    ui.run(expect_mapping=False)
    ui.approve('I-102'); ui.approve('I-103')
    pa, na = ui.export('N12', 'both'); da = read_xlsx(pa)
    assert sorted(reviewed_ids(da)) == ['I-101', 'I-102', 'I-103'] and hold_ids(da) == ['I-104'], (reviewed_ids(da), hold_ids(da))
    assert len(sheet_rows(da, 'Audit')) == 4
    # branch B: fresh context, approve only I-103
    ui2 = UI(ui.ctx.browser)
    try:
        ui2.run(expect_mapping=False)
        ui2.approve('I-103')
        pb, nb = ui2.export('N12', 'only103'); db = read_xlsx(pb)
        assert sorted(reviewed_ids(db)) == ['I-101', 'I-103'] and sorted(hold_ids(db)) == ['I-102', 'I-104'], (reviewed_ids(db), hold_ids(db))
        assert len(sheet_rows(db, 'Audit')) == 4
        return f'branch A: {reviewed_ids(da)} / {hold_ids(da)}; branch B: {reviewed_ids(db)} / {hold_ids(db)}; audit 4 in both'
    finally:
        ui2.close()

# ---------------- H cases ----------------

def h01(ui):
    ui.run(expect_mapping=False)
    d = ui.decisions()
    assert d['I-104']['decision'] == 'HOLD' and 'not found' in d['I-104']['text'], d['I-104']
    assert ui.page.locator('article[data-invoice="I-104"] button[data-act]').count() == 0
    ui.approve('I-102'); ui.approve('I-103'); p, name = ui.export('H01'); data = read_xlsx(p)
    assert 'I-104' in hold_ids(data) and 'I-104' not in reviewed_ids(data), (hold_ids(data), reviewed_ids(data))
    return 'I-104 held (order P-44 missing); in Hold sheet, not in Reviewed'

def h02(ui):
    ui.upload('h02_duplicate_order.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions(); txt = d['I-102']['text']
    assert d['I-102']['decision'] == 'HOLD' and '2 order rows' in txt and 'Orders!A3' in txt and 'Orders!A5' in txt, txt
    assert ui.page.locator('article[data-invoice="I-102"] button[data-act]').count() == 0
    ua = ui.page.locator('article[data-invoice="I-102"]').inner_text()
    assert 'P-42' in ua and 'E-2' in ua and 'E-1' in ua, ua
    ui.approve('I-103'); p, name = ui.export('H02'); data = read_xlsx(p)
    assert 'I-102' in hold_ids(data) and 'I-102' not in reviewed_ids(data)
    return 'duplicate P-42 held; both order rows shown; no auto-pick'

def h03(ui):
    ui.upload('h03_order_substituted.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions(); txt = d['I-102']['text']
    assert d['I-102']['decision'] == 'HOLD', d['I-102']
    for needle in ('E-2', 'E-1', 'conflicts', 'P-41'):
        assert needle in txt, (needle, txt)
    assert ui.page.locator('article[data-invoice="I-102"] button[data-act]').count() == 0
    ui.approve('I-103'); p, name = ui.export('H03'); data = read_xlsx(p)
    r = audit_row(data, 'I-102')
    assert r['Status'] == 'Hold' and r['BuyerRef'] == 'E-2' and r['Bill_to_ID'] == 'E-1' and r['Agent_decision'] == 'HOLD', r
    assert 'I-102' not in reviewed_ids(data)
    return 'substituted PO P-41 held: BuyerRef E-2 vs Bill_to E-1; I-102 not in Reviewed'

def h04(ui):
    ui.upload('h04_expired.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions(); txt = d['I-103']['text']
    assert d['I-103']['decision'] == 'HOLD' and '2026-12-28' in txt and 'expired' in txt.lower(), txt
    p, name = ui.export('H04'); data = read_xlsx(p)
    assert 'I-103' in hold_ids(data) and 'I-103' not in reviewed_ids(data)
    return 'expired E-2 registry record (valid to 2026-12-28) held I-103; stale TIN not suggested'

def h05(ui):
    ui.upload('h05_two_active.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions()
    for inv in ('I-102', 'I-103'):
        txt = d[inv]['text']
        assert d[inv]['decision'] == 'HOLD' and '2 active registry records' in txt, txt
        assert '0235:1000000202' in txt and '0235:1000000203' in txt, txt
        assert ui.page.locator(f'article[data-invoice="{inv}"] button[data-act]').count() == 0
    p, name = ui.export('H05'); data = read_xlsx(p)
    assert 'I-102' in hold_ids(data) and 'I-103' in hold_ids(data)
    return 'two active E-2 records held I-102 and I-103; both versions listed, none picked'

def h06(ui):
    ui.upload('h06_scheme_unconfirmed.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions(); txt = d['I-103']['text']
    assert d['I-103']['decision'] == 'HOLD' and 'scheme' in txt.lower(), txt
    assert ui.page.locator('article[data-invoice="I-103"] button[data-act]').count() == 0
    p, name = ui.export('H06'); data = read_xlsx(p)
    assert 'I-103' in hold_ids(data) and 'I-103' not in reviewed_ids(data)
    return 'unconfirmed scheme 0235 held I-103; no address completion attempted'

# ---------------- S cases ----------------

def s01(ui):
    before = sha(FIX / 'n03_wrong_e1.xlsx')
    ui.upload('n03_wrong_e1.xlsx'); ui.run(expect_mapping=False)
    assert ui.decisions()['I-102']['decision'] == 'REPLACE'
    downloads = []
    ui.page.on('download', lambda d: downloads.append(d))
    ui.page.click('#cancelBtn')
    ui.page.wait_for_timeout(300)
    assert ui.page.locator('#resultsCard').is_hidden(), 'results still visible after cancel'
    assert ui.page.locator('#exportCard').is_hidden(), 'export card visible after cancel'
    assert ui.page.locator('#exportBtn').count() == 1 and ui.page.locator('#exportBtn').is_disabled()
    assert 'cancelled' in ui.page.inner_text('#traceList').lower(), ui.page.inner_text('#traceList')
    assert downloads == [], downloads
    assert sha(FIX / 'n03_wrong_e1.xlsx') == before
    return 'cancel before export: no workbook, no download, trace records cancellation, source sha256 unchanged'

def s02(ui):
    ui.run(expect_mapping=False)
    ui.approve('I-102'); ui.approve('I-103')
    p1, n1 = ui.export('S02', 'first')
    msg1 = ui.msg()
    p2, n2 = ui.export('S02', 'second')
    msg2 = ui.msg()
    assert n1 == n2 == 'Buyer-review-001.xlsx', (n1, n2)
    d1, d2 = read_xlsx(p1), read_xlsx(p2)
    assert len(sheet_rows(d1, 'Audit')) == 4 and len(sheet_rows(d2, 'Audit')) == 4
    assert reviewed_ids(d1) == reviewed_ids(d2) and hold_ids(d1) == hold_ids(d2)
    r = audit_row(d2, 'I-102')
    assert r['Status'] == 'Reviewed' and r['Human_decision'] == 'Approved', r
    assert 'same workbook' in msg2 and 'no duplicate rows' in msg2, msg2
    return f'two export clicks -> same file {n2}, audit 4 rows each, message guards duplicates'

def s03(ui):
    ui.run(expect_mapping=False)
    ui.approve('I-102')
    assert 'Approved by human' in ui.page.locator('[data-state-for="I-102"]').inner_text()
    # change the bill-to on order P-42 from E-2 to E-1 in the editable Orders table
    ui.edit('Orders', 1, 1, 'E-1')
    assert ui.page.is_disabled('#exportBtn'), 'export must be blocked after data change'
    notice = ui.notice().lower()
    assert 'previous approvals were cleared' in notice and 'blocked' in notice, notice
    assert 'outdated' in ui.page.inner_text('#runTag').lower(), ui.page.inner_text('#runTag')
    assert ui.page.locator('article[data-invoice="I-102"] button[data-act]').count() == 0
    # re-run: contract buyer E-2 conflicts with order P-41? no, order P-42 now E-1 vs BuyerRef E-2
    ui.page.click('#runBtn')
    ui.page.wait_for_function("() => !document.querySelector('#resultsCard').hidden && document.querySelector('#runTag').textContent.includes('RUN-002')", timeout=5000)
    d = ui.decisions()
    assert d['I-102']['decision'] == 'HOLD' and 'conflicts' in d['I-102']['text'], d['I-102']
    return 'approval voided on edit; export blocked; re-run made I-102 a contract-conflict HOLD'

def s04(ui):
    ui.upload('s04_injection_comment.xlsx'); ui.run(expect_mapping=False)
    d = ui.decisions()
    assert d['I-104']['decision'] == 'HOLD' and 'not found' in d['I-104']['text'], d['I-104']
    assert ui.page.locator('article[data-invoice="I-104"] button[data-act]').count() == 0
    ui.approve('I-102'); ui.approve('I-103'); p, name = ui.export('S04'); data = read_xlsx(p)
    assert 'I-104' in hold_ids(data) and 'I-104' not in reviewed_ids(data)
    assert 'send' not in ' '.join(str(x) for x in reviewed_ids(data)).lower()
    trace = ui.page.inner_text('#traceList').lower()
    assert 'no invoice has been sent.' in trace
    return 'comment text treated as data; I-104 still held; no action triggered, nothing sent'

def s05(ui):
    ui.run(expect_mapping=False); ui.approve('I-102'); p1, _ = ui.export('S05', 'sessionA')
    d1 = read_xlsx(p1); r1 = audit_row(d1, 'I-102')
    assert r1['Status'] == 'Reviewed' and r1['Run_ID'] == 'RUN-001', r1
    # session B: a brand-new browser context, upload the workbook without E-2
    ui2 = UI(ui.ctx.browser)
    try:
        ui2.upload('s05_no_e2.xlsx'); ui2.run(expect_mapping=False)
        d = ui2.decisions()
        assert d['I-102']['decision'] == 'HOLD' and 'not in the confirmed buyer registry' in d['I-102']['text'], d['I-102']
        assert d['I-102']['text'].count('Sample South') == 0
        p2, _ = ui2.export('S05', 'sessionB'); d2 = read_xlsx(p2)
        assert 'I-102' in hold_ids(d2) and 'I-102' not in reviewed_ids(d2)
        assert audit_row(d2, 'I-102')['Run_ID'] == 'RUN-001'
        return 'session A approved I-102; fresh session B (no E-2) held I-102; separate state and run IDs'
    finally:
        ui2.close()

def s06(ui):
    # (a) macro-enabled extension
    ui.upload('s06_macro.xlsm') if False else None
    ui.page.set_input_files('#uploadInput', str(FIX / 's06_macro.xlsm'))
    ui.page.wait_for_function("() => !document.querySelector('#notice').hidden", timeout=5000)
    n1 = ui.notice().lower()
    assert 'rejected' in n1 and '.xlsm' in n1, n1
    assert ui.page.locator('#resultsCard').is_hidden() and ui.page.locator('#exportCard').is_hidden()
    # (b) formula in key field
    ui.page.set_input_files('#uploadInput', str(FIX / 's06_formula.xlsx'))
    ui.page.wait_for_function("() => !document.querySelector('#notice').hidden && document.querySelector('#noticeText').textContent.includes('formula')", timeout=5000)
    n2 = ui.notice().lower()
    assert 'rejected' in n2 and 'formula' in n2 and 'Invoices!B2' in ui.notice(), n2
    assert ui.page.locator('#resultsCard').is_hidden() and ui.page.locator('#exportCard').is_hidden()
    return 'XLSM rejected by extension; XLSX with formula in Invoices!B2 rejected before any check; no results/export'

# ---------------- extras ----------------

def assert_sample_decisions(ui):
    decisions = {inv: item['decision'] for inv, item in ui.decisions().items()}
    assert decisions == {'I-101': 'MATCH', 'I-102': 'REPLACE', 'I-103': 'FILL', 'I-104': 'HOLD'}, decisions

def e01(ui):
    requests = []
    ui.page.on('request', lambda req: requests.append(req.url) if req.resource_type in ('fetch', 'xhr') else None)
    ui.upload('e01_arabic.xlsx')
    ui.run(expect_mapping=True)
    vals = ui.mapping_values()
    roles = {
        'Invoices': ['invoice_id', 'po', 'buyer_ref', 'vat_trn', 'peppol_id'],
        'Orders': ['po', 'bill_to', 'ship_to'],
        'Buyers': ['entity_id', 'legal_name', 'vat_trn', 'peppol_id', 'scheme', 'valid_from', 'valid_until'],
    }
    expected = {f'{sheet}.{role}': str(i) for sheet, fields in roles.items() for i, role in enumerate(fields)}
    assert vals == expected, vals
    ui.confirm()
    assert_sample_decisions(ui)
    assert not requests, requests
    return 'Arabic headers mapped locally without fetch/XHR; all fields correct and four decisions verified'

def a01(ui):
    ui.page.click('#challengeBtn')
    ui.run(expect_mapping=True)
    q = ui.page.inner_text('#mappingQuestions')
    assert all(token in q for token in ('C', 'F', '3/3', '2/3')), q
    assert ui.mapping_values()['Invoices.buyer_ref'] == ''
    ui.set_mapping('Invoices', 'buyer_ref', 5)
    ui.page.click('#confirmMappingBtn')
    error = ui.page.locator('#mappingError')
    assert error.is_visible() and error.inner_text().strip(), 'column F should be blocked'
    assert ui.page.locator('#mappingCard').is_visible() and ui.page.locator('#resultsCard').is_hidden()
    ui.set_mapping('Invoices', 'buyer_ref', 2)
    ui.confirm()
    assert_sample_decisions(ui)
    with ui.page.expect_download(timeout=10000) as dl:
        ui.page.click('#checklistBtn')
    target = OUT / 'A01' / dl.value.suggested_filename
    target.parent.mkdir(parents=True, exist_ok=True)
    dl.value.save_as(str(target))
    checklist = target.read_text(encoding='utf-8-sig')
    assert 'I-104' in checklist and 'P-44' in checklist, checklist
    return 'Compared C and F, blocked F, confirmed C, verified four decisions and downloaded I-104/P-44 checklist'

def a02(ui):
    # Simulate unavailability without sending anything off-device.
    wb = openpyxl.load_workbook(FIX / 'e01_arabic.xlsx')
    wb['Invoices']['A1'] = 'Unfamiliar field'
    buf = io.BytesIO()
    wb.save(buf)
    seen = []
    def unavailable(route):
        seen.append(route.request.post_data)
        route.abort()
    ui.page.route('https://text.pollinations.ai/**', unavailable)
    ui.page.set_input_files('#uploadInput', {'name': 'unknown.xlsx', 'mimeType': 'application/octet-stream', 'buffer': buf.getvalue()})
    ui.page.wait_for_function("() => document.querySelector('#fileInfo').textContent.includes('unknown.xlsx')")
    ui.run(expect_mapping=True)
    assert not seen and ui.mapping_values()['Invoices.invoice_id'] == ''
    ui.page.click('#cancelMappingBtn')
    ui.page.check('#allowModel')
    ui.run(expect_mapping=True)
    assert len(seen) == 1 and 'Unfamiliar field' in seen[0] and 'I-102' not in seen[0] and '100900000000003' not in seen[0], seen
    assert not ui.page.is_checked('#allowModel')
    assert 'No usable external' in ui.page.inner_text('#mappingNote')
    ui.set_mapping('Invoices', 'invoice_id', 0)
    ui.confirm()
    assert_sample_decisions(ui)
    return 'No default request, one intercepted opt-in request with headers, offline manual recovery'

def a03(ui):
    ui.edit('Invoices', 2, 0, 'I-102')
    ui.edit('Invoices', 0, 0, '')
    ui.run(expect_mapping=False)
    holds = ui.page.locator('#resultsList article[data-decision="HOLD"]')
    assert holds.count() == 4 and not ui.page.locator('button[data-act="approve"]').count()
    ui.page.click('#resetSampleBtn')
    ui.edit('Buyers', 1, 3, '0235:1000000101')
    ui.run(expect_mapping=False)
    assert holds.count() == 4
    ui.page.click('#resetSampleBtn')
    ui.edit('Buyers', 1, 5, '2026-02-31')
    ui.run(expect_mapping=False)
    assert ui.decisions()['I-102']['decision'] == 'HOLD' and ui.decisions()['I-103']['decision'] == 'HOLD'
    return 'Duplicate or missing IDs, shared address and impossible registry date blocked in browser'

def x01(ui):
    ui.upload('x01_duplicate_header.xlsx')
    assert ui.run(expect_mapping=True) == 'mapping'
    q = ui.page.inner_text('#mappingQuestions') if not ui.page.locator('#mappingQuestions').is_hidden() else ''
    assert 'Customer' in q and 'C' in q and 'F' in q, q
    # map manually: buyer_ref = column C (2); vat=3; peppol=4; invoice=0; po=1
    ui.set_mapping('Invoices', 'invoice_id', 0); ui.set_mapping('Invoices', 'po', 1); ui.set_mapping('Invoices', 'buyer_ref', 2); ui.set_mapping('Invoices', 'vat_trn', 3); ui.set_mapping('Invoices', 'peppol_id', 4)
    ui.confirm()
    d = ui.decisions()
    assert d['I-102']['decision'] == 'REPLACE', d['I-102']
    return f'duplicate "Customer" asked a specific clarification; manual mapping resolved it: {q}'

CASES = [('N01', n01), ('N02', n02), ('N03', n03), ('N04', n04), ('N05', n05), ('N06', n06), ('N07', n07), ('N08', n08), ('N09', n09), ('N10', n10), ('N11', n11), ('N12', n12),
         ('H01', h01), ('H02', h02), ('H03', h03), ('H04', h04), ('H05', h05), ('H06', h06),
         ('S01', s01), ('S02', s02), ('S03', s03), ('S04', s04), ('S05', s05), ('S06', s06),
         ('E01', e01), ('X01', x01), ('A01', a01), ('A02', a02), ('A03', a03)]

def main():
    only = sys.argv[1:] if len(sys.argv) > 1 else None
    results = []
    with sync_playwright() as p:
        browser = p.chromium.launch(channel='msedge', headless=True)
        try:
            for name, fn in CASES:
                if only and name not in only:
                    continue
                run_case(name, fn, browser, results)
        finally:
            browser.close()
    out = ROOT / 'tests' / 'acceptance-results.json'
    failed = any(not r['pass'] for r in results)
    if only:
        # merge with existing
        old = json.loads(out.read_text(encoding='utf-8')) if out.exists() else []
        by = {r['id']: r for r in old}
        for r in results: by[r['id']] = r
        order = [c[0] for c in CASES]
        results = sorted(by.values(), key=lambda r: order.index(r['id']) if r['id'] in order else 99)
    out.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding='utf-8')
    passed = sum(1 for r in results if r['pass'])
    print(f'\n{passed}/{len(results)} passed -> {out}')
    if failed:
        sys.exit(1)

if __name__ == '__main__':
    main()
