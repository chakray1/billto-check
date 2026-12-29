import sys, json
from pathlib import Path
from playwright.sync_api import sync_playwright

OUT = Path(r'C:\Users\Gleb\Documents\Codex\2026-12-29\new-chat-3\work\proto-preview')
OUT.mkdir(parents=True, exist_ok=True)

with sync_playwright() as p:
    b = p.chromium.launch(channel='msedge', headless=True)
    ctx = b.new_context(viewport={'width': 1360, 'height': 1000})
    page = ctx.new_page()
    logs = []
    page.on('console', lambda m: logs.append(f'{m.type}: {m.text}'))
    page.on('pageerror', lambda e: logs.append(f'PAGEERROR: {e}'))
    page.goto('http://127.0.0.1:8765/', wait_until='networkidle')
    page.screenshot(path=str(OUT / '01-home.png'), full_page=True)
    print('title:', page.title())
    print('tables:', page.locator('table.grid').count(), 'rows:', page.locator('input.cell').count())
    page.fill('#batchDate', '2026-12-29')
    page.click('#runBtn')
    page.wait_for_selector('#resultsList article')
    print('run tag:', page.inner_text('#runTag'))
    print('summary:', page.inner_text('#summaryStrip').replace('\n', ' | '))
    print('decisions:', page.locator('#resultsList article').count())
    for el in page.locator('#resultsList article').all():
        print(' -', el.get_attribute('data-invoice'), el.get_attribute('data-decision'), '|', el.inner_text().replace('\n', ' ')[:170])
    print('trace:', page.inner_text('#traceList').replace('\n', ' | ')[:600])
    print('export btn disabled:', page.is_disabled('#exportBtn'))
    page.screenshot(path=str(OUT / '02-run.png'), full_page=True)
    # approve I-102 and I-103
    page.click('button[data-act="approve"][data-invoice="I-102"]')
    page.click('button[data-act="approve"][data-invoice="I-103"]')
    print('export msg:', page.inner_text('#exportMsg'))
    with page.expect_download() as dl:
        page.click('#exportBtn')
    d = dl.value
    target = OUT / d.suggested_filename
    d.save_as(str(target))
    print('downloaded:', d.suggested_filename, target.stat().st_size)
    page.wait_for_timeout(300)
    print('export msg after:', page.inner_text('#exportMsg'))
    page.screenshot(path=str(OUT / '03-export.png'), full_page=True)
    # second click
    with page.expect_download() as dl2:
        page.click('#exportBtn')
    print('second download:', dl2.value.suggested_filename)
    page.wait_for_timeout(300)
    print('export msg 2:', page.inner_text('#exportMsg'))
    print('LOGS:', logs)
    b.close()
