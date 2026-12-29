import sys
from pathlib import Path
from playwright.sync_api import sync_playwright
ROOT = Path(__file__).resolve().parents[1]
FIX = ROOT / 'tests' / 'fixtures'
OUT = ROOT / 'tests' / 'outputs' / 'LIVE'
OUT.mkdir(parents=True, exist_ok=True)
URL = 'https://chakray1.github.io/billto-check/'
with sync_playwright() as p:
    b = p.chromium.launch(channel='msedge', headless=True)
    ctx = b.new_context(viewport={'width': 1360, 'height': 1000}, accept_downloads=True)
    page = ctx.new_page()
    errs = []
    page.on('pageerror', lambda e: errs.append(str(e)))
    page.goto(URL, wait_until='domcontentloaded', timeout=60000)
    page.wait_for_selector('#runBtn', timeout=30000)
    print('title:', page.title())
    page.locator('#batchDate').evaluate("(el)=>{el.value='2026-12-29'; el.dispatchEvent(new Event('change',{bubbles:true}))}")
    page.click('#runBtn')
    page.wait_for_selector('#resultsList article')
    print('decisions:', {a.get_attribute('data-invoice'): a.get_attribute('data-decision') for a in page.locator('#resultsList article').all()})
    page.click('button[data-act="approve"][data-invoice="I-102"]')
    page.click('button[data-act="approve"][data-invoice="I-103"]')
    with page.expect_download() as dl:
        page.click('#exportBtn')
    d = dl.value
    f = OUT / d.suggested_filename
    d.save_as(str(f))
    print('downloaded:', d.suggested_filename, f.stat().st_size)
    page.screenshot(path=str(OUT / 'live-run.png'), full_page=True)
    # unfamiliar headers path (model mapping) from live site
    page.set_input_files('#uploadInput', str(FIX / 'n08_en_aliases.xlsx'))
    page.wait_for_timeout(400)
    page.click('#runBtn')
    page.wait_for_function("() => !document.querySelector('#mappingCard').hidden || !document.querySelector('#resultsCard').hidden", timeout=30000)
    print('mapping shown:', not page.locator('#mappingCard').is_hidden())
    if not page.locator('#mappingCard').is_hidden():
        page.click('#confirmMappingBtn')
        page.wait_for_selector('#resultsList article')
        print('after confirm:', {a.get_attribute('data-invoice'): a.get_attribute('data-decision') for a in page.locator('#resultsList article').all()})
    print('errors:', errs)
    b.close()
