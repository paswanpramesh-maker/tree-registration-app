"""End-to-end test of the field app in headless Chrome (phone size, mocked GPS). Map libraries are stubbed offline."""
import json, sys, pathlib
from playwright.sync_api import sync_playwright
HERE = pathlib.Path(__file__).resolve().parent
stub = (HERE / 'stubs.js').read_text()
SITE = (HERE.parent / 'site').as_uri() + '/'
OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/web_payload.json'
captured = {}
def route(r):
    u = r.request.url
    if 'cdnjs' in u:
        return r.fulfill(body=stub if u.endswith('.js') else '', content_type='application/javascript' if u.endswith('.js') else 'text/css')
    if 'backend.test' in u:
        captured['body'] = r.request.post_data; return r.fulfill(body='{"ok":true}')
    if u.endswith('config.js'):
        return r.fulfill(body="window.APP_CONFIG={backendUrl:'https://backend.test/exec',webFormKey:'k'};", content_type='application/javascript')
    return r.continue_()
def main_text(pg): return pg.inner_text('main')
with sync_playwright() as p:
    b = p.chromium.launch()
    ctx = b.new_context(viewport={'width': 390, 'height': 844}, geolocation={'latitude': 26.6612, 'longitude': 87.4352, 'accuracy': 4}, permissions=['geolocation'])
    pg = ctx.new_page(); errs = []
    pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
    pg.route('**/*', route)
    pg.goto(SITE + 'index.html'); pg.wait_for_timeout(400)
    pg.click('#bNext'); assert pg.locator('.err').count() > 0, 'login validation'
    pg.click('#bSample'); pg.fill('#f_user_email', 'farmer@example.com'); pg.dispatch_event('#f_user_email', 'input')
    pg.click('[data-lang=ne]'); assert 'निजी' in pg.inner_text('#hTitle'); pg.click('[data-lang=en]')
    for _ in range(3): pg.click('#bNext'); pg.wait_for_timeout(100)
    # boundary: GPS point
    pg.click('#bGps'); pg.wait_for_selector('#bConfirm', timeout=5000)
    assert 'UTM 45N' in pg.inner_text('#pend'), pg.inner_text('#pend')
    pg.click('#bConfirm'); pg.wait_for_timeout(150)
    assert 'Corners: 5' in main_text(pg), main_text(pg)[:300]
    # boundary: typed UTM point, then delete both extra corners
    pg.click('#manualBox summary'); pg.click('[data-mm=utm]'); pg.wait_for_timeout(100)
    pg.fill('#mE', '543300'); pg.fill('#mN', '2948950'); pg.click('#bManual'); pg.wait_for_selector('#bConfirm')
    pend_txt = pg.inner_text('#pend'); print('typed UTM ->', pend_txt.replace('\n', ' | ')[:160])
    assert '45N 543300 E 2948950 N' in pend_txt
    pg.click('#bConfirm'); pg.wait_for_timeout(150); assert 'Corners: 6' in main_text(pg)
    pg.click('[data-delbp="5"]'); pg.click('[data-delbp="4"]'); pg.wait_for_timeout(100); assert 'Corners: 4' in main_text(pg)
    # out-of-Nepal check
    pg.click('#manualBox summary'); pg.click('[data-mm=latlon]'); pg.fill('#mLat', '35.0'); pg.fill('#mLon', '87.0'); pg.click('#bManual')
    assert 'outside Nepal' in pg.inner_text('#pend') and pg.is_disabled('#bConfirm'); pg.click('#bCancelPend')
    pg.click('#bNext'); pg.wait_for_timeout(100)
    # trees: one more tree by GPS
    pg.click('#bGps'); pg.wait_for_selector('#bConfirm'); pg.click('#bConfirm'); pg.wait_for_timeout(150)
    pg.select_option('#spSel', 'other'); pg.dispatch_event('#spSel', 'change'); pg.fill('#spOther', 'Kimbu')
    pg.fill('#tSize', '10'); pg.click('[data-tseg=size_unit][data-v=inch]'); pg.fill('#tHeight', '20'); pg.click('[data-tseg=height_unit][data-v=ft]')
    print('calc', pg.inner_text('#tCalc'))
    pg.click('#bSaveTree'); pg.wait_for_timeout(150)
    print('trees', pg.locator('.list .pill').all_inner_texts())
    assert pg.locator('[data-edit]').count() == 7
    pg.click('#bNext'); pg.click('#bNext'); assert pg.locator('.err').count() > 0
    pg.click('#bGen'); assert 'Dataset ready' in main_text(pg)
    with pg.expect_download() as dl: pg.click('#bCsv')
    csv = open(dl.value.path(), encoding='utf-8-sig').read().splitlines(); print('csv head:', csv[0]); print('csv row :', csv[-1][:140])
    assert 'UTM zone' in csv[0] and ',45N,' in csv[-1]
    pg.click('#bNext'); pg.click('#bSubmit'); assert 'agreeing' in main_text(pg)
    pg.click('#bAgree'); pg.click('[data-seg=email_choice][data-v=other]'); pg.fill('#f_target_email', 'office@example.org'); pg.dispatch_event('#f_target_email', 'input')
    pg.click('#bSubmit'); pg.wait_for_timeout(800)
    print('done:', main_text(pg)[:160].replace('\n', ' | '))
    assert 'Sent to the registry' in main_text(pg)
    pg.screenshot(path=str(HERE / 'e2e_done.png'), full_page=True)
    open(OUT, 'w').write(captured['body'])
    pl = json.loads(captured['body'])
    print('payload trees', len(pl['trees']), 'sources', sorted({t['tree_src'] for t in pl['trees']}), 'atts', [a['filename'] for a in pl['_attachments']])
    pg.goto(SITE + 'dashboard.html'); pg.wait_for_timeout(500)
    print('dashboard:', pg.inner_text('#demo'), '| trees', pg.inner_text('#kTrees'), '| parcels', pg.inner_text('#kParcels'))
    assert pg.inner_text('#kTrees') == '7'
    # offline: submission is queued, then sent when back online
    pg.goto(SITE + 'index.html'); pg.wait_for_timeout(300)
    pg.click('#bNew') if pg.locator('#bNew').count() else None
    pg.click('#bSample'); 
    for _ in range(5): pg.click('#bNext'); pg.wait_for_timeout(80)
    pg.click('#bGen'); pg.click('#bNext'); pg.click('#bAgree')
    captured.clear(); ctx.set_offline(True); pg.click('#bSubmit'); pg.wait_for_timeout(500)
    assert 'saved on this phone' in main_text(pg), main_text(pg)[:200]
    ctx.set_offline(False); pg.wait_for_timeout(1200)
    assert 'body' in captured, 'outbox not flushed'
    print('offline queue flushed after reconnect: OK')
    print('errors', errs); b.close()
    assert not errs, errs
print('WEB E2E TEST PASSED')
