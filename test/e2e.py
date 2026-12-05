import json, sys, os, pathlib
from playwright.sync_api import sync_playwright
HERE=pathlib.Path(__file__).resolve().parent
stub=(HERE/'stubs.js').read_text()
SITE=(HERE.parent/'site').as_uri()+'/'
OUT=sys.argv[1] if len(sys.argv)>1 else '/tmp/web_payload.json'
captured={}
def route(r):
    u=r.request.url
    if 'cdnjs' in u: return r.fulfill(body=stub if u.endswith('.js') else '', content_type='application/javascript' if u.endswith('.js') else 'text/css')
    if 'backend.test' in u:
        captured['body']=r.request.post_data; return r.fulfill(body='{"ok":true}')
    if u.endswith('config.js'):
        return r.fulfill(body="window.APP_CONFIG={backendUrl:'https://backend.test/exec',webFormKey:'k'};", content_type='application/javascript')
    return r.continue_()
with sync_playwright() as p:
    b=p.chromium.launch(); ctx=b.new_context(viewport={'width':390,'height':844}, geolocation={'latitude':26.6612,'longitude':87.4352,'accuracy':4}, permissions=['geolocation'])
    pg=ctx.new_page(); errs=[]; pg.on('pageerror',lambda e:errs.append(str(e))); pg.on('dialog',lambda d:d.accept())
    pg.route('**/*',route)
    pg.goto(SITE+'index.html'); pg.wait_for_timeout(300)
    # validation blocks empty login
    pg.click('#bNext'); assert pg.locator('.err').count()>0, 'no validation'
    pg.click('#bSample'); pg.fill('#f_user_email','farmer@example.com'); pg.dispatch_event('#f_user_email','input')
    pg.click('[data-lang=ne]'); assert 'निजी' in pg.inner_text('#hTitle')
    pg.click('[data-lang=en]')
    for step in range(3): pg.click('#bNext'); pg.wait_for_timeout(100)
    # boundary step: add a real GPS point (geolocation mocked)
    pg.click('[data-gps=boundary]'); pg.wait_for_timeout(500)
    print('boundary pts', pg.locator('.list .item').count())
    pg.click('#bRmPt')   # remove it again to keep the sample rectangle
    pg.click('#bNext'); pg.wait_for_timeout(100)
    # trees step: add one more tree with GPS + other species
    pg.click('[data-gps=tree]'); pg.wait_for_timeout(500)
    pg.select_option('#spSel','other'); pg.dispatch_event('#spSel','change'); pg.fill('#spOther','Kimbu')
    pg.fill('#tSize','10'); pg.click('[data-tseg=size_unit][data-v=inch]'); pg.fill('#tHeight','20'); pg.click('[data-tseg=height_unit][data-v=ft]')
    print('calc', pg.inner_text('#tCalc'))
    pg.click('#bSaveTree'); pg.wait_for_timeout(100)
    print('trees', pg.locator('[data-edit]').count(), pg.locator('.list .pill').all_inner_texts())
    pg.click('#bNext'); pg.click('#bNext'); assert pg.locator('.err').count()>0  # must generate first
    pg.click('#bGen'); print(pg.inner_text('main')[:260].replace('\n',' | '))
    with pg.expect_download() as dl: pg.click('#bCsv')
    print('csv head:', open(dl.value.path(),encoding='utf-8-sig').read().splitlines()[0])
    pg.click('#bNext'); pg.click('#bSubmit'); assert 'agreeing' in pg.inner_text('main')
    pg.click('#bAgree'); pg.click('[data-seg=email_choice][data-v=other]'); pg.fill('#f_target_email','office@example.org'); pg.dispatch_event('#f_target_email','input')
    pg.click('#bSubmit'); pg.wait_for_timeout(800)
    print('done:', pg.inner_text('main')[:200].replace('\n',' | '))
    pg.screenshot(path=str(HERE/'e2e_done.png'), full_page=True)
    open(OUT,'w').write(captured['body'])
    pl=json.loads(captured['body']); print('payload keys', len(pl), 'trees', len(pl['trees']), 'atts', [a['filename'] for a in pl['_attachments']], 'email', pl['final_email'])
    pg.goto(SITE+'dashboard.html'); pg.wait_for_timeout(500)
    print('dashboard:', pg.inner_text('#demo'), '| trees', pg.inner_text('#kTrees'), '| parcels', pg.inner_text('#kParcels'), '| vol', pg.inner_text('#kVol'))
    print('errors', errs); b.close()
    assert not errs, errs
print('WEB E2E TEST PASSED')
