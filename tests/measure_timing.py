"""Measure agent handling time on the sample batch (machine time only, no human review).
5 fresh runs: Run check -> results -> approve both proposals -> export download.
Writes tests/timing-agent.json
"""
import json, statistics, time
from pathlib import Path
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'tests' / 'outputs' / 'TIMING'
OUT.mkdir(parents=True, exist_ok=True)
URL = 'https://chakray1.github.io/billto-check/'
runs = []
with sync_playwright() as p:
    b = p.chromium.launch(channel='msedge', headless=True)
    for i in range(5):
        ctx = b.new_context(viewport={'width': 1360, 'height': 1000}, accept_downloads=True)
        page = ctx.new_page()
        page.goto(URL, wait_until='domcontentloaded', timeout=60000)
        page.wait_for_selector('#runBtn', timeout=30000)
        page.locator('#batchDate').evaluate("(el)=>{el.value='2026-12-29'; el.dispatchEvent(new Event('change',{bubbles:true}))}")
        t0 = time.perf_counter()
        page.click('#runBtn')
        page.wait_for_selector('#resultsList article', timeout=15000)
        t_results = time.perf_counter()
        page.click('button[data-act="approve"][data-invoice="I-102"]')
        page.click('button[data-act="approve"][data-invoice="I-103"]')
        with page.expect_download(timeout=15000) as dl:
            page.click('#exportBtn')
        dl.value.save_as(str(OUT / f'run-{i+1}.xlsx'))
        t1 = time.perf_counter()
        runs.append({'run': i + 1, 'run_to_results_s': round(t_results - t0, 3), 'run_to_export_s': round(t1 - t0, 3)})
        ctx.close()
    b.close()
summary = {
    'url': URL,
    'batch': '4 invoices (sample), approve 2 proposals, export reviewed workbook',
    'runs': runs,
    'median_run_to_results_s': round(statistics.median(r['run_to_results_s'] for r in runs), 3),
    'median_run_to_export_s': round(statistics.median(r['run_to_export_s'] for r in runs), 3),
    'note': 'Machine handling time measured in headless Edge via Playwright on the live site; excludes human review and reading time.',
}
(ROOT / 'tests' / 'timing-agent.json').write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding='utf-8')
print(json.dumps(summary, ensure_ascii=False, indent=2))
