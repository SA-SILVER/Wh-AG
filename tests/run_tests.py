"""Automatic checks for "איפה הכסף". Uses only invented data.
Run from the repo folder:  python3 tests/run_tests.py
Needs: pip install playwright && playwright install chromium
"""
import functools, http.server, json, pathlib, sys, threading, socketserver
from playwright.sync_api import sync_playwright
from insights_demo import INS_DEMO

ROOT = pathlib.Path(__file__).resolve().parent.parent
FAILS, PASSES = [], []

def check(name, cond, info=''):
    (PASSES if cond else FAILS).append(name)
    print(('  ✓ ' if cond else '  ✗ ') + name + ('' if cond else f'   → {info}'))

SETUP = """
D = blank(); D.cfg.start='2026-09-01'; D.cfg.people=['שי','שיראל']; D.cfg.me='שי';
D.cfg.pays=['מזומן','ביט / פייבוקס','עו"ש (הו"ק / העברות)','אשראי שי כאל'];
D.cfg.groups=[{id:'g1',name:'שוטף'},{id:'g2',name:'הכנסות'},{id:'g3',name:'דיור'}];
D.cfg.cats=[{id:'c1',name:'סופר',group:'g1',budget:0,kind:'variable'},{id:'c3',name:'מסעדות',group:'g1',budget:0,kind:'variable'},
  {id:'c10',name:'פארם',group:'g1',budget:0,kind:'variable'},
  {id:'c2',name:'משכורת',group:'g2',budget:14000,kind:'income'},{id:'c23',name:'הכנסות נוספות',group:'g2',budget:0,kind:'income'},
  {id:'c4',name:'משכנתא',group:'g3',budget:0,kind:'fixed'}];
D.kw=[['שופרסל','c1'],['סופר','c1'],['סופר פארם','c10'],['פיצה','c3'],['משכורת','c2']];
D.fixed=[{id:'f1',name:'משכנתא',cat:'c4',amount:4200,day:10,freq:'m',from:'2026-09'}];
save(false);
"""
CHAT = "\n".join([
    "05/11/2026, 10:15 - שיראל אשתי: 350 שופרסל אשראי שי כאל",
    "06/11/2026, 11:00 - שיראל אשתי: 80 מאפייה",
    "07/11/2026, 12:00 - שי: 120 סופר פארם",
    "08/11/2026, 09:00 - שי: 2 פיצות 90",
    "10/11/2026, 08:00 - שי: התקבל משכורת 14000",
])

def wait_js(page, expr, tries=100):
    # polls from outside the page: the page's security policy blocks Playwright's own in-page polling
    import time
    for _ in range(tries):
        try:
            if page.evaluate(expr): return
        except Exception: pass
        time.sleep(0.1)
    raise AssertionError('timeout: ' + expr)

def serve():
    class Quiet(http.server.SimpleHTTPRequestHandler):
        def log_message(self, *a): pass
    handler = functools.partial(Quiet, directory=str(ROOT))
    httpd = socketserver.TCPServer(('127.0.0.1', 0), handler)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd

def main():
    httpd = serve(); url = f'http://127.0.0.1:{httpd.server_address[1]}/index.html'
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 390, 'height': 844}, has_touch=True)
        pg = ctx.new_page(); errs = []
        pg.on('pageerror', lambda e: errs.append(str(e)))
        pg.goto(url); wait_js(pg, 'typeof render === "function" && document.querySelector("#app").innerHTML.length > 0')
        ev = pg.evaluate
        def imp(txt): return ev("async t => { await importFile(new File([t], 'c.txt')); stack.slice().forEach(e => closeSheet(e)); return D.chat.map(i => i.id); }", txt)

        print('versions')
        appv = ev('APP_VERSION'); swv = (ROOT / 'sw.js').read_text(encoding='utf-8'); vj = json.loads((ROOT / 'version.json').read_text(encoding='utf-8'))
        check('same version in app.js, sw.js and version.json', f"kesef-{appv}'" in swv and vj['version'] == appv, (appv, vj['version']))

        ev(SETUP)
        print('parser')
        ids = imp(CHAT)
        check('5 lines read', len(ids) == 5, ids)
        get = lambda part: ev("p => D.chat.find(i => i.text.includes(p))", part)
        check('longest keyword wins ("סופר פארם" → פארם, not סופר)', get('סופר פארם')['cat'] == 'c10', get('סופר פארם')['cat'])
        check('"התקבל משכורת" goes to the salary section', get('משכורת')['cat'] == 'c2', get('משכורת')['cat'])
        check('a line with two numbers is flagged', bool(get('פיצות').get('multi')), get('פיצות'))

        print('ids stay the same')
        bake = [i for i in ids if '80' in i.split('|')[1]][0]
        ev("id => { D.ov[id] = {cat: 'c3'}; save(false); }", bake)
        ids2 = imp(CHAT.replace('שיראל אשתי', 'שיראל ❤️'))
        check('contact renamed in the phone: same ids', sorted(ids) == sorted(ids2), (ids, ids2))
        check('contact renamed: chosen section kept', ev("id => (D.ov[id] || {}).cat", bake) == 'c3')
        ids3 = imp(CHAT.replace('80 מאפייה', '85 מאפייה <ההודעה נערכה>'))
        check('message edited in WhatsApp: same id', bake in ids3, ids3)
        check('edited message: new amount, section kept', ev("id => D.chat.find(i => i.id === id).amount", bake) == 85 and ev("id => (D.ov[id] || {}).cat", bake) == 'c3')
        check('no duplicate lines after re-imports', len(ids3) == 5, ids3)

        old = ev("() => { D.chat.forEach((i, n) => { const o = i.id; i.id = `${i.date}T${i.time}|${i.sender}|${i.amount}|old${n}#1`; if (D.ov[o]) { D.ov[i.id] = D.ov[o]; delete D.ov[o]; } }); save(false); return D.chat.map(i => i.id); }")
        ids4 = imp(CHAT.replace('80 מאפייה', '85 מאפייה <ההודעה נערכה>'))
        check('lines saved by older versions keep their ids (no duplicates in Excel)', sorted(old) == sorted(ids4), (old, ids4))

        print('export')
        res = ev("""async () => { let wbRef = null; window.download = () => {}; const X = await loadXLSX(); const w = X.write;
            X.write = (wb, o) => { wbRef = wb; return w(wb, o); }; await doExport('2026-11', '2026-11', true); X.write = w;
            const s = X.utils.sheet_to_json(wbRef.Sheets['סיכום'], {header: 1}); return s; }""")
        check('summary sheet has the sections', len(res) > 2 and any(r[1] == 'סופר' for r in res[1:]), res)

        print('backup')
        enc = ev("async () => { S.bkPw = 'secret123'; const t = await backupText(); return t; }")
        check('backup is encrypted by default', '"kesefBackup":2' in enc and 'שופרסל' not in enc)
        dec = ev("async t => { const o = JSON.parse(t); return JSON.parse(await decryptText(o, 'secret123')).chat.length; }", enc)
        check('encrypted backup opens with the password', dec == 5, dec)
        bad = ev("async t => { try { await decryptText(JSON.parse(t), 'wrong-pass'); return 'opened'; } catch { return 'refused'; } }", enc)
        check('wrong password is refused', bad == 'refused')

        print('restore')
        ev("async t => { const f = new File([t], 'b.json'); const o = JSON.parse(t); confirmRestore(JSON.parse(await decryptText(o, 'secret123')), f); }", enc)
        pg.wait_for_timeout(300)
        check('restore asks before replacing', pg.locator('#rs-go').count() == 1)
        ev("stack.slice().forEach(e => closeSheet(e))")

        print('storage')
        n = ev("async () => { await new Promise(r => setTimeout(r, 300)); return JSON.parse(await IDB.get('D')).chat.length; }")
        check('data is kept in the browser database (IndexedDB)', n == 5, n)

        print('undo')
        # a new action (not grouped with the saves just before it, which one undo would also take back)
        ev("lastTapAt = Date.now(); tapNo++; setOv(D.chat[0].id, {skip: true});")   # tapNo: a real tap starts a new step
        pg.wait_for_timeout(100)
        check('a change offers "ביטול"', pg.locator('#toast .undo').count() == 1)
        ev("undoStep(true)")
        wait_js(pg, "D && D.chat && D.chat.length > 0")   # undo puts back a copy of the data; wait until it is in place
        check('undo brings it back', ev("!(D.ov[D.chat[0].id] || {}).skip"))

        print('excel file from the workbook')
        r = ev("""async () => { const X = await loadXLSX(); const mk = rows => X.utils.aoa_to_sheet(rows);
            const wb = X.utils.book_new();
            X.utils.book_append_sheet(wb, mk([['סעיף','קבוצה','סוג'],['סופר','שוטף','משתנה'],['מסעדות','שוטף','משתנה'],['פארם','שוטף','משתנה'],['משכורת','הכנסות','הכנסה'],['הכנסות נוספות','הכנסות','הכנסה'],['משכנתא','דיור','קבועה']]), 'סעיפים');
            X.utils.book_append_sheet(wb, mk([['מילה','סעיף'],['שופרסל','סופר']]), 'מילות מפתח');
            X.utils.book_append_sheet(wb, mk([['חודש','סעיף','סכום'],['9.26','סופר',3100],['9.26','משכנתא',4310]]), 'חודשים סגורים');
            X.utils.book_append_sheet(wb, mk([['שדה','ערך'],['פורמט',1]]), 'מידע');
            const buf = X.write(wb, {bookType: 'xlsx', type: 'array'});
            await importExcel(new File([buf], 'x.xlsx')); stack.slice().forEach(e => closeSheet(e));
            const ok1 = isClosed('2026-09') && monthData('2026-09').byCat['c4'] === 4310;
            const wb2 = X.utils.book_new(); X.utils.book_append_sheet(wb2, mk([['סעיף','קבוצה','סוג'],['סופר','שוטף','משתנה']]), 'סעיפים');
            X.utils.book_append_sheet(wb2, mk([['שדה','ערך'],['פורמט',99]]), 'מידע');
            const before = D.cfg.cats.length; await importExcel(new File([X.write(wb2, {bookType: 'xlsx', type: 'array'})], 'y.xlsx'));
            return {ok1, refusedNewer: D.cfg.cats.length === before}; }""")
        check('closed month amounts come from Excel', r['ok1'], r)
        check('a file from a newer Excel layout is refused, nothing changed', r['refusedNewer'], r)
        r = ev("""async () => { const X = await loadXLSX(); const mk = rows => X.utils.aoa_to_sheet(rows);
            const c = catByName('הכנסות נוספות'); c.name = 'הכנסות נוספות והחזרי הוצאות'; const id = c.id, n0 = D.cfg.cats.length;
            const wb = X.utils.book_new();
            X.utils.book_append_sheet(wb, mk([['סעיף','קבוצה','סוג'],['סופר','שוטף','משתנה'],['מסעדות','שוטף','משתנה'],['פארם','שוטף','משתנה'],['משכורת','הכנסות','הכנסה'],['הכנסות נוספות','הכנסות','הכנסה'],['משכנתא','דיור','קבועה']]), 'סעיפים');
            X.utils.book_append_sheet(wb, mk([['שדה','ערך'],['פורמט',1]]), 'מידע');
            await importExcel(new File([X.write(wb, {bookType: 'xlsx', type: 'array'})], 'z.xlsx'));
            await new Promise(r => setTimeout(r, 300)); const note = document.body.innerText;
            stack.slice().forEach(e => closeSheet(e));
            const c2 = catById(id);
            return {same: c2 && c2.name === 'הכנסות נוספות' && !c2.archived, noNew: D.cfg.cats.length === n0, note: note.includes('עודכן לשם שבאקסל')}; }""")
        check('a section renamed a little is renamed to the Excel name, not hidden (its lines stay)', r['same'] and r['noNew'], r)
        check('the rename is shown after loading the Excel file', r['note'], r)
        check('names that only look alike are not joined', ev("catLike('אחר') === null && catLike('סופר ') === catByName('סופר')"))
        r = ev("""async () => { const X = await loadXLSX(); const mk = rows => X.utils.aoa_to_sheet(rows);
            const keep = catByName('הכנסות נוספות').id;
            D.cfg.cats.push({id: 'cdup', name: 'הכנסות נוספות והחזרי הוצאות', group: catByName('הכנסות נוספות').group, kind: 'income', budget: 0});
            const cid = D.chat[0].id; D.ov[cid] = {...(D.ov[cid] || {}), cat: 'cdup'}; D.kw.push(['מתנה ליום הולדת', 'cdup']); save(); cacheClear();
            const wb = X.utils.book_new();
            X.utils.book_append_sheet(wb, mk([['סעיף','קבוצה','סוג'],['סופר','שוטף','משתנה'],['מסעדות','שוטף','משתנה'],['פארם','שוטף','משתנה'],['משכורת','הכנסות','הכנסה'],['הכנסות נוספות','הכנסות','הכנסה'],['משכנתא','דיור','קבועה']]), 'סעיפים');
            X.utils.book_append_sheet(wb, mk([['חודש','סעיף','סכום'],['9.26','',0],['9.26','סופר',430],['9.26','משכנתא',4000],['9.26','הכנסות נוספות',1400]]), 'חודשים סגורים');
            X.utils.book_append_sheet(wb, mk([['חודש','סעיף','סכום','הערה'],['9.26','סופר',200,'03/09 סופר שכונתי'],['9.26','סופר',150,'10/09 רמי לוי (שיראל)'],['9.26','הכנסות נוספות',1400,'21/09 מתנה ליום הולדת'],['9.26','סופר',80,'05/09 מכולת (מפירוט האשראי)'],['9.26','משכנתא',4000,'01/10 משכנתא חודשית (מהבנק)']]), 'פירוט חודשים סגורים');
            X.utils.book_append_sheet(wb, mk([['שדה','ערך'],['פורמט',1]]), 'מידע');
            await importExcel(new File([X.write(wb, {bookType: 'xlsx', type: 'array'})], 'w.xlsx'));
            const note = (await new Promise(r => setTimeout(r, 300)), document.body.innerText);
            stack.slice().forEach(e => closeSheet(e));
            return {gone: !catById('cdup'), moved: D.ov[cid].cat === keep, kw: D.kw.some(([w, c]) => w === 'מתנה ליום הולדת' && c === keep), note: note.includes('אוחד'),
                    det: (D.closedDet['2026-09'] || []).length === 5}; }""")
        check('a section written a little differently is merged into the Excel one (lines and keywords move)', r['gone'] and r['moved'] and r['kw'], r)
        check('the merge is shown after loading', r['note'], r)
        check('the Excel breakdown of closed months is kept', r['det'], r)
        ev("S.month = '2026-09'; catSheet(catByName('סופר').id)"); pg.wait_for_timeout(300)
        t = pg.locator('.sheet').last.inner_text()
        check('a section of a closed month shows Excel\'s lines with their notes', 'סופר שכונתי' in t and 'רמי לוי' in t and 'בדיוק מה שרשום' in t, t[:300])
        ev("stack.slice().forEach(e => closeSheet(e)); incDetailSheet()"); pg.wait_for_timeout(300)
        t = pg.locator('.sheet').last.inner_text()
        check('income of a closed month: Excel\'s lines, no "difference" lines', 'מתנה ליום הולדת' in t and 'נרשם באפליקציה ולא נכלל' not in t, t[:300])
        ev("stack.slice().forEach(e => closeSheet(e)); S.f.src = ''; ACT.view({dataset: {v: 'data'}})"); pg.wait_for_timeout(300)
        t = pg.locator('#app').inner_text()
        check('"כל התנועות" of a closed month lists Excel\'s lines from card, bank and the app together', '5 תנועות' in t and 'מכולת' in t and 'משכנתא חודשית' in t and 'רמי לוי' in t and 'נסגר באקסל' in t, t[:400])
        check('…by date, with the bank line of 1/10 in its own date', ev("xlTxs('2026-09').find(x => x.desc.includes('משכנתא חודשית')).date === '2026-10-01' && xlTxs('2026-09').find(x => x.desc.includes('רמי לוי')).person === 'שיראל'"))
        ev("ACT.f({dataset: {k: 'src', v: 'card'}})"); pg.wait_for_timeout(200)
        r = ev("""(() => { ACT.f({dataset: {k: 'src', v: ''}}); return {rows: [...document.querySelectorAll('.daytbl tbody tr')].map(tr => [...tr.cells].map(c => c.textContent)),
            foot: [...document.querySelector('.daytbl tfoot tr').cells].map(c => c.textContent), app: document.querySelector('#app').innerText}; })()""")
        import re as _re
        _n = lambda t: 0.0 if t.strip() in ('—', '') else float(t.replace(',', '').replace('−', '-'))
        r['sumE'] = sum(_n(x[2]) for x in r['rows']); r['footE'] = _n(r['foot'][2])
        _m = _re.search(r'([\d,]+(?:\.\d+)?)[\s\u00a0\u200f]*₪[\s\u00a0\u200f]*הוצאות', r['app']); r['head'] = _m.group(1).replace(',', '') if _m else '0'; del r['app']
        check('"פירוט" ends with a table by date whose total is the sum of its rows', len(r['rows']) >= 4 and abs(r['sumE'] - r['footE']) < 0.005, r)
        check('…and the same as the total at the top of the screen', abs(r['footE'] - float(r['head'])) < 0.005, r)
        check('…a date per row, in order', r['rows'][0][0].startswith('01.09') or r['rows'][0][0].startswith('03.09'), r['rows'])
        ev("ACT.f({dataset: {k: 'src', v: 'card'}})"); pg.wait_for_timeout(200)
        check('filter by source: only the card line', '1 תנועות' in pg.locator('#app').inner_text())
        check('the table follows the filter', ev("document.querySelector('.daytbl tfoot tr').cells[1].textContent") == '1')
        r = ev("""(() => { const d = dash('2026-09'), xs = xlTxs('2026-09'), sum = a => a.reduce((s, t) => s + t.amount, 0);
            return {spent: d.spent, lines: sum(xs.filter(isExpT)), inc: d.incIn, ilines: sum(xs.filter(isIncT)), groups: Object.values(d.byGroup).reduce((a, b) => a + b, 0), big: d.exp.every(t => t.xl)}; })()""")
        check('closed month: home expenses = sum of the lines in "כל התנועות" = sum of the groups', abs(r['spent'] - r['lines']) < 0.005 and abs(r['spent'] - r['groups']) < 0.005 and r['spent'] == 4430, r)
        check('closed month: home income = sum of the income lines', abs(r['inc'] - r['ilines']) < 0.005, r)
        check('closed month: the biggest expenses on the home screen are Excel lines', r['big'], r)
        ev("ACT.view({dataset: {v: 'home'}})"); pg.wait_for_timeout(200)
        check('closed month: home splits the expenses by source (card / bank / app)', 'לפי מקור' in pg.locator('#app').inner_text())
        ev("S.f.src = 'card'; ACT.view({dataset: {v: 'data'}})"); pg.wait_for_timeout(200)
        pg.locator('#app [data-act=xltx]').first.click(); pg.wait_for_timeout(300)
        check('an Excel line opens view only, with its note', 'לצפייה בלבד' in pg.locator('.sheet').last.inner_text() and 'מפירוט האשראי' in pg.locator('.sheet').last.inner_text())
        ev("stack.slice().forEach(e => closeSheet(e)); S.f.src = ''; ACT.view({dataset: {v: 'home'}}); D.closed = {}; delete D.closedDet; S.month = '2026-11'; save(); cacheClear()")
        check('prototype of objects is frozen (crafted files can\'t pollute it)', ev("Object.isFrozen(Object.prototype)"))

        print('closed month: view only')
        ev("D.closed = {'2026-09': {}}; D.manual.push({id: 'mlock1', date: '2026-09-15', amount: 50, cat: 'c1', desc: 'בדיקה', pay: '', person: 'שי', note: ''}); S.unlocked = {}; save(); cacheClear(); stack.slice().forEach(e => closeSheet(e)); txSheet('mlock1')")
        pg.wait_for_timeout(300)
        check('a line of a closed month says it is view only', 'לצפייה בלבד' in pg.locator('.sheet').last.inner_text())
        pg.locator('.sheet [data-act=m-del]').last.click(); pg.wait_for_timeout(300)
        check('changing it first asks (closed month warning)', pg.locator('#cw-go').count() == 1)
        pg.locator('.sheet [data-act=close]').last.click(); pg.wait_for_timeout(300)
        check('cancel changes nothing', ev("D.manual.some(x => x.id === 'mlock1')") and pg.locator('#cw-go').count() == 0)
        pg.locator('.sheet [data-act=m-del]').last.click(); pg.wait_for_timeout(300)
        pg.locator('#cw-go').click(); pg.wait_for_timeout(300)
        pg.locator('.sheet [data-act=m-del]').last.click(); pg.wait_for_timeout(200)
        check('after "לשנות בכל זאת" the action goes on (delete asks "בטוח?" then deletes)', ev("D.manual.some(x => x.id === 'mlock1')") and pg.locator('#cw-go').count() == 0)
        pg.locator('.sheet [data-act=m-del]').last.click(); pg.wait_for_timeout(200)
        check('deleted', not ev("D.manual.some(x => x.id === 'mlock1')"))
        check('the month stays open until the app is closed', ev("lockedMonths(['2026-09']).length === 0"))
        ev("S.unlocked = {}; stack.slice().forEach(e => closeSheet(e)); manualSheet(null, 'c1')"); pg.wait_for_timeout(300)
        pg.fill('#m-amt', '30'); pg.fill('#m-date', '2026-09-20'); pg.locator('#m-save').click(); pg.wait_for_timeout(300)
        check('a new manual line in a closed month asks first', pg.locator('#cw-go').count() == 1 and not ev("D.manual.some(x => x.date === '2026-09-20')"))
        pg.locator('#cw-go').click(); pg.wait_for_timeout(300)
        check('and is saved after confirming', ev("D.manual.some(x => x.date === '2026-09-20')"))
        check('an open month does not ask', ev("lockedMonths(['2026-11']).length === 0"))
        ev("D.manual = D.manual.filter(x => x.date !== '2026-09-20'); D.closed = {}; S.unlocked = {}; save(); cacheClear(); stack.slice().forEach(e => closeSheet(e))")

        print('review')
        ev("S.month = '2026-11'; S.rv = 'todo'; ACT.view({dataset: {v: 'review'}})")
        check('review has the two segments', pg.locator('.rvseg button').count() == 2)
        check('multi-number line asks to check the amount', pg.locator('[data-act=mn-ok]').count() >= 1)
        ev("ACT.rvseg({dataset: {v: 'fixed'}})")
        check('fixed segment lists the fixed charges', 'משכנתא' in pg.locator('#app').inner_text())
        ev("ACT.rvseg({dataset: {v: 'todo'}})")

        print('home')
        ev("S.month = '2026-09'; ACT.view({dataset: {v: 'home'}})")
        txt = pg.locator('#app').inner_text()
        check('closed month says עודף/חוסר, not "צפויה"', ('עודף' in txt or 'חוסר' in txt) and 'יתרה צפויה' not in txt, txt[:300])

        print('home: four boxes')
        ev("S.month = curMonth(); ACT.view({dataset: {v: 'home'}})"); pg.wait_for_timeout(200)
        h = ev("document.querySelector('h1.hero').textContent.replace(/\\s+/g, ' ').trim()")
        check('the title is the month and "עד היום" (no big amount)', h == ev("mName(curMonth())") + ' עד היום', h)
        boxes = ev("[...document.querySelectorAll('.stat.kpi.k2 > div > span:first-child')].map(e => e.textContent)")
        check('four boxes in order: income, expenses, balance, fixed (RTL: income right, expenses left)', boxes[0] == 'הכנסות' and boxes[1] == 'הוצאות' and boxes[2] in ('יתרה צפויה', 'חוסר צפוי') and boxes[3] == 'מתוכן קבועות', boxes)
        r = ev("(() => { const d = dash(curMonth()), b = [...document.querySelectorAll('.stat.kpi.k2 b')].map(e => e.textContent); return {b, spent: d.spent, inc: d.incExp}; })()")
        check('expenses box = what went out so far, with ₪', r['b'][1].replace(',', '').startswith(str(int(r['spent']))) and '₪' in r['b'][1], r)
        check('income box = expected income, with ₪', r['b'][0].replace(',', '').startswith(str(int(r['inc']))) and '₪' in r['b'][0], r)
        check('the expenses box opens "פירוט"', (pg.locator('.stat.kpi.k2 .exp').click(), pg.wait_for_timeout(200), ev("S.view"))[2] == 'data')
        ev("ACT.view({dataset: {v: 'home'}})")
        print('back button')
        ev("S.vhist = []; window.scrollTo(0, 0); document.body.style.minHeight = '3000px'; window.scrollTo(0, 400)"); pg.wait_for_timeout(100)
        y0 = ev("window.scrollY")
        ev("ACT.view({dataset: {v: 'data'}})"); pg.wait_for_timeout(100)
        ev("window.dispatchEvent(new PopStateEvent('popstate'))"); pg.wait_for_timeout(200)
        check('"הקודם" from "פירוט" goes back to the home screen at the same spot', ev("S.view") == 'home' and abs(ev("window.scrollY") - y0) <= 2 and y0 > 100, (ev("S.view"), ev("window.scrollY"), y0))
        ev("ACT.view({dataset: {v: 'data'}})"); ev("ACT.view({dataset: {v: 'review'}})")
        ev("window.dispatchEvent(new PopStateEvent('popstate'))"); pg.wait_for_timeout(100)
        check('…step by step: review → פירוט → home', ev("S.view") == 'data')
        ev("window.dispatchEvent(new PopStateEvent('popstate'))"); pg.wait_for_timeout(100)
        check('…and then home', ev("S.view") == 'home')
        ev("document.body.style.minHeight = ''; window.scrollTo(0, 0)")
        r = ev("""(() => { const e = openSheet(() => '<div style="height:3000px">x</div>', {live: true}); e.sh.scrollTop = 500; e.paint(); const y = e.sh.scrollTop; closeSheet(e); return y; })()""")
        check('a window that is drawn again keeps its scroll position', r >= 490, r)

        print('data')
        ev("S.month = '2026-11'; S.f.sort = 'amt'; ACT.view({dataset: {v: 'data'}})")
        amts = ev("[...document.querySelectorAll('#app .txline .a')].map(e => parseFloat(e.textContent.replace(/[^\\d.]/g, '')))")
        check('sort by amount', amts == sorted(amts, reverse=True), amts)
        ev("S.f.sort = ''")

        print('version history')
        ev("historySheet()"); pg.wait_for_timeout(500)
        first = pg.locator('.sheet .hist').first.inner_text() if pg.locator('.sheet .hist').count() else ''
        check('history lists the installed version first', f'גרסה {appv}' in first and 'מותקנת' in first, first[:120])
        hist = json.loads((ROOT / 'changelog.json').read_text(encoding='utf-8'))
        check('changelog has the current version on top', hist[0]['version'] == appv, hist[0])
        ev("stack.slice().forEach(e => closeSheet(e))")

        print('refunds')
        imp("\n".join([
            "03/11/2026, 10:00 - שי: 450 שח עבור השתלמות, צריך להתקבל החזר",
            "03/11/2026, 11:00 - שיראל: 1200 שח עבור משקפיים, יתקבל החזר מהביטוח",
            "04/11/2026, 11:00 - שי: 300 ציוד למשרד, צריך להתקבל החזר",
            "04/11/2026, 12:00 - שי: 200 מתנה לגננת, מגיע החזר מהוועד",
            "10/11/2026, 08:00 - שי: התקבל משכורת 14000",
            "12/11/2026, 09:00 - שי: התקבל 445 החזר",
            "15/11/2026, 09:00 - שיראל: התקבל 700 החזר משקפיים",
            "20/11/2026, 09:00 - שיראל: קיבלנו החזר 480 מהביטוח",
            "21/11/2026, 09:00 - שי: התקבל 150 החזר",
        ]))
        ev("() => { for (const it of D.chat) if (!it.incoming) D.ov[it.id] = {cat: /משקפיים/.test(it.text) ? 'c10' : /משכורת/.test(it.text) ? 'c2' : 'c3'}; D.ov[D.chat.find(i => /445/.test(i.text)).id] = {cat: 'c23'}; save(false); }")
        tx = lambda part: ev("p => { const t = chatTx(D.chat.find(i => i.text.includes(p))); return {amount: t.amount, cat: t.cat, done: t.refundDone, got: t.refundGot, ask: t.rfAsk, rfOf: t.rfOf}; }", part)
        r1 = tx('445')
        check('"צריך להתקבל החזר" marks the expense as waiting', tx('השתלמות')['got'] == 445, tx('השתלמות'))
        check('refund of a slightly different amount goes to the expense\'s section as a minus (even if it was put in income before)', r1['amount'] == -445 and r1['cat'] == 'c3', r1)
        check('…and closes that expense', tx('השתלמות')['done'], tx('השתלמות'))
        r2, r3 = tx('700'), tx('480')
        check('refund in two messages: both minus in the same section', r2['amount'] == -700 and r3['amount'] == -480 and r2['cat'] == r3['cat'] == 'c10', (r2, r3))
        check('expense closes only after most of it came back', tx('משקפיים')['got'] == 1180 and tx('משקפיים')['done'], tx('משקפיים'))
        check('"קיבלנו החזר" is money in', r3['amount'] < 0)
        r4 = tx('150')
        check('unclear refund is asked about, not guessed', r4['ask'] and not r4['rfOf'] and ev("rfAsks().length") == 1, r4)
        check('salary is not touched', tx('משכורת')['amount'] == 14000 and tx('משכורת')['cat'] == 'c2')
        ev("() => { const t = rfAsks()[0]; ACT['rf-link']({dataset: {id: t.id, e: D.chat.find(i => /גננת/.test(i.text)).id}}); }")
        r4 = tx('150')
        check('answering ties it: minus in that expense\'s section', r4['amount'] == -150 and r4['cat'] == 'c3' and ev("rfAsks().length") == 0, r4)
        ev("() => { const id = D.chat.find(i => i.text.includes('445')).id; ACT['rf-none']({dataset: {id}}); }"); pg.wait_for_timeout(300)
        allc = pg.locator('.sheet').last.locator('[data-pc]').evaluate_all("bs => bs.map(b => b.dataset.pc)")
        check('"לא קשור להוצאה" opens every section, income too', 'c23' in allc and 'c2' in allc and 'c1' in allc and '__skip' in allc, allc)
        check('…and nothing changes until a section is chosen', tx('445')['rfOf'], tx('445'))
        pg.locator('.sheet').last.locator('[data-pc=c1]').click(); pg.wait_for_timeout(300)
        check('choosing a section unties it and puts it there', not tx('445')['rfOf'] and tx('445')['cat'] == 'c1' and tx('445')['amount'] == -445, tx('445'))
        check('"not this expense" unties it', not tx('445')['rfOf'] and not tx('השתלמות')['done'], (tx('445'), tx('השתלמות')))
        ev("() => { const id = D.chat.find(i => i.text.includes('445')).id; ACT['t-reset']({dataset: {id}}); }")
        check('an expense and its refund on the same day are not called a double entry', ev("dupPairs().every(([a, b]) => !!a.incoming === !!b.incoming)"))
        ev("S.month = '2026-11'; S.rv = 'todo'; ACT.view({dataset: {v: 'review'}})")
        check('review shows what is still waiting for a refund', 'מחכות להחזר' in pg.locator('#app').inner_text())

        print('refund for an expense from before the budget start')
        imp("\n".join([
            "15/08/2026, 10:00 - שי: 380 שח עבור קורס עזרה ראשונה, צריך להתקבל החזר",
            "12/10/2026, 09:00 - שי: התקבל 380 החזר",
        ]))
        pre = ev("() => { const t = chatTx(D.chat.find(i => /380 החזר/.test(i.text))); return {amount: t.amount, cat: t.cat, rfPre: t.rfPre, pending: t.pending, inPend: pendingChat().some(x => x.id === t.id), inChat: D.chat.some(i => /קורס/.test(i.text))}; }")
        check('expense before the start is not counted, but kept aside', not pre['inChat'] and ev("(D.rfPre || []).length") == 1, pre)
        check('the refund is tied to it and asks for the expense section (not income)', pre['rfPre'] and pre['pending'] and pre['inPend'], pre)
        ev("() => { const g = pendGroups().find(g => g.items.some(t => t.rfPre)); groupPick(g.key, 'c3'); }")
        pre = ev("() => { const t = chatTx(D.chat.find(i => /380 החזר/.test(i.text))); const e = D.rfPre[0]; return {amount: t.amount, cat: t.cat, expCat: (D.ov[e.id] || {}).cat}; }")
        check('…then it comes off that expense section as a minus', pre['amount'] == -380 and pre['cat'] == 'c3' and pre['expCat'] == 'c3', pre)
        check('…and is not in the Excel export of the month before the start', ev("monthTx('2026-08').length") == 0)

        print('money in without "החזר"')
        imp("\n".join([
            "01/12/2026, 10:00 - שי: 260 שח ספרים לקורס, צריך להתקבל החזר",
            "05/12/2026, 10:00 - שי: התקבל 260",
            "06/12/2026, 10:00 - שי: התקבל 500 מתנה",
        ]))
        g = lambda part: ev("p => { const t = chatTx(D.chat.find(i => i.text.includes(p))); return {amount: t.amount, cat: t.cat, rfOf: !!t.rfOf, pending: t.pending, inc: isIncome(catById(t.cat))}; }", part)
        check('"התקבל 260" (no "החזר") comes off the expense that waited', g('התקבל 260')['rfOf'] and g('התקבל 260')['amount'] == -260, g('התקבל 260'))
        check('"התקבל" with no income word is not counted as income – asks for a section', g('500 מתנה')['pending'] and not g('500 מתנה')['inc'], g('500 מתנה'))
        qc = ev("() => quickCats(chatTx(D.chat.find(i => /500 מתנה/.test(i.text)))).map(c => [c.id, isIncome(c)])")
        check('…offering expense sections first and the income sections too, in one tap', qc and not qc[0][1] and any(x[1] for x in qc) and any(x[0] == 'c23' for x in qc), qc)
        ev("() => { const g = pendGroups().find(g => g.items.some(t => /500 מתנה/.test(t.text))); groupPick(g.key, 'c23'); }")
        check('picking an income section counts it as income', g('500 מתנה')['amount'] == 500 and g('500 מתנה')['cat'] == 'c23' and not g('500 מתנה')['pending'], g('500 מתנה'))
        ev("() => { const id = D.chat.find(i => /500 מתנה/.test(i.text)).id; delete D.ov[id]; D.kw = D.kw.filter(([k]) => k !== 'מתנה'); recategorize(); save(false); }")
        check('"התקבל משכורת" stays income', g('משכורת')['cat'] == 'c2' and g('משכורת')['amount'] == 14000)
        retro = ev("() => { const it = D.chat.find(i => /500 מתנה/.test(i.text)); it.cat = 'c23'; D.v = 5; migrate6(); return {cat: it.cat, v: D.v}; }")
        check('applied to lines already in the app (old "הכנסות נוספות" removed)', retro['cat'] == '' and retro['v'] == 6, retro)
        ev("() => { const id = D.chat.find(i => /500 מתנה/.test(i.text)).id; D.ov[id] = {cat: 'c23'}; save(false); }")
        check('income chosen by hand is kept', g('500 מתנה')['cat'] == 'c23' and g('500 מתנה')['amount'] == 500)

        print('income detail of a closed month')
        ev("() => { D.closed = D.closed || {}; D.closed['2026-11'] = {c2: 14000, c23: 2500}; save(false); S.month = '2026-11'; }")
        ev("incDetailSheet()"); pg.wait_for_timeout(300)
        it = pg.locator('.sheet').last.inner_text()
        check('closed month: each income section shows the lines it is made of', 'הכנסות נוספות' in it and 'התקבל משכורת' in it and 'אין פירוט באפליקציה' in it, it[:400])
        ev("stack.slice().forEach(e => closeSheet(e)); delete D.closed['2026-11']; save(false);"); pg.wait_for_timeout(250)

        print('money in, in a month closed in Excel')
        ev("() => { const id = D.chat.find(i => /500 מתנה/.test(i.text)).id; delete D.ov[id]; D.kw = D.kw.filter(([k]) => k !== 'מתנה'); recategorize(); D.closed = D.closed || {}; D.closed['2026-12'] = {c1: 100}; save(false); }")
        check('a "התקבל" line without a section in a closed month is asked about in review', ev("pendingChat().some(t => /500 מתנה/.test(t.text))"))
        ev("S.month = '2026-12'; S.rv = 'todo'; ACT.view({dataset: {v: 'review'}})")
        # the explanation is folded behind ⓘ – it is in the page, opened on a tap
        check('…marked as a closed month, with what to do next', 'חודש סגור' in pg.locator('#app').inner_text() and 'ייבוא מאיפה הכסף' in pg.locator('#app').text_content())
        ev("() => { const g = pendGroups().find(g => g.items.some(t => /500 מתנה/.test(t.text))); groupPick(g.key, 'c1'); }")
        ex = ev("""async () => { let wbRef = null; window.download = () => {}; const X = await loadXLSX(); const w = X.write;
            X.write = (wb, o) => { wbRef = wb; return w(wb, o); }; await doExport('2026-12', '2026-12', true); X.write = w;
            return X.utils.sheet_to_json(wbRef.Sheets['תנועות'], {header: 1}).filter(r => String(r[7] || '').includes('500 מתנה')).map(r => [r[3], r[5]]); }""")
        check('…and once it has a section it goes out in the Excel export of that month', ex == [['סופר', -500]], ex)
        ev("() => { delete D.closed['2026-12']; const id = D.chat.find(i => /500 מתנה/.test(i.text)).id; delete D.ov[id]; D.kw = D.kw.filter(([k]) => k !== 'מתנה'); recategorize(); save(false); }")

        print('"התקבל" with no amount (a reply in the group)')
        na0 = ev("() => { const L = refundLinks(); return Object.keys(L.byId).filter(id => !rfState(id).done); }")
        imp("\n".join([
            "20/12/2026, 10:00 - שי: התקבל",
            "03/01/2027, 10:00 - שי: 400 שח עבור לוחות שנה, צריך להתקבל החזר של 375",
            "10/01/2027, 10:00 - שיראל: התקבל ונמשך לבנק",
            "11/01/2027, 10:00 - שי: התקבל",
        ]))
        ev("() => { const e = D.chat.find(i => /לוחות שנה/.test(i.text)); D.ov[e.id] = {cat: 'c3'}; save(false); }")
        first = ev("() => { const t = chatTx(D.chat.find(i => i.text === 'התקבל ונמשך לבנק')); return t.rfAsk ? t.rfAsk[0] : 'linked'; }")
        check('with several expenses waiting it asks, newest first', first == ev("() => D.chat.find(i => /לוחות שנה/.test(i.text)).id"), first)
        ev("ids => { for (const id of ids) D.ov[id] = {...(D.ov[id] || {}), skip: true}; save(false); }", na0)
        na = ev("() => D.chat.filter(i => /^התקבל/.test(i.text)).map(i => { const t = chatTx(i); return {text: i.text, amount: t.amount, cat: t.cat, rfOf: !!t.rfOf, ask: t.rfAsk}; })")
        na = [x for x in na if x['text'] in ('התקבל ונמשך לבנק', 'התקבל')]
        check('"התקבל" lines without an amount are read, not dropped', len(na) == 3, na)
        nb = [x for x in na if x['text'] == 'התקבל ונמשך לבנק']
        check('…tied to the expense that waits, for the amount it waits for (375), as a minus in its section', nb and nb[0]['rfOf'] and nb[0]['amount'] == -375 and nb[0]['cat'] == 'c3', nb)
        check('…and the expense is closed', ev("() => chatTx(D.chat.find(i => /לוחות שנה/.test(i.text))).refundDone"))
        check('no amount and nothing waiting: asked in review, not guessed', any(x['text'] == 'התקבל' and x['ask'] == [] for x in na) and ev("rfAsks().some(t => t.noAmt)"), na)
        check('two "התקבל" without amount are not called a double entry', ev("dupPairs().every(([a, b]) => !/^התקבל$/.test(a.text) || !/^התקבל/.test(b.text))"))
        ev("() => D.chat.filter(i => i.text === 'התקבל').forEach(i => ACT['rf-skip']({dataset: {id: i.id}}))")
        check('"להתעלם" removes it from review', not ev("rfAsks().some(t => t.noAmt)"))
        ev("ids => { for (const id of ids) { delete D.ov[id].skip; } save(false); }", na0)

        print('home squares')
        ev("S.month = '2026-11'; ACT.view({dataset: {v: 'home'}})")
        pg.locator('[data-act=incdet]').click(); pg.wait_for_timeout(300)
        stxt = pg.locator('.sheet').last.inner_text() if pg.locator('.sheet').count() else ''
        check('tapping "הכנסות" opens the income detail', 'הכנסות –' in stxt and 'משכורת' in stxt, stxt[:200])
        ev("stack.slice().forEach(e => closeSheet(e))"); pg.wait_for_timeout(250)
        ev("S.month = '2026-10'; ACT.view({dataset: {v: 'home'}})")
        pg.locator('.kpi [data-rv=fixed]').click(); pg.wait_for_timeout(250)
        check('tapping "מתוכן קבועות" goes to the fixed charges', ev("S.view") == 'review' and ev("S.rv") == 'fixed')

        ev("S.month = curMonth(); ACT.view({dataset: {v: 'home'}})")
        pg.locator('[data-act=baldet]').click(); pg.wait_for_timeout(300)
        btxt = pg.locator('.sheet').last.inner_text() if pg.locator('.sheet').count() else ''
        check('tapping the balance shows how it is made (income − out − fixed still to come)', 'הכנסות' in btxt and 'קבועות שעוד צפויות' in btxt and 'לא נכללות' in btxt, btxt[:300])
        ev("stack.slice().forEach(e => closeSheet(e))"); pg.wait_for_timeout(250)
        sel = ev("({body: getComputedStyle(document.body).userSelect, inp: (() => { const i = document.createElement('input'); document.body.appendChild(i); const v = getComputedStyle(i).userSelect; i.remove(); return v; })()})")
        check('text on the screen can\'t be selected, typing fields can', sel['body'] == 'none' and sel['inp'] != 'none', sel)

        print('swipe between months')
        SW = """([sel, dx]) => { const el = sel === 'sheet' ? stack[stack.length - 1].sh.querySelector('.chip, h3, .card') : document.querySelector(sel);
            const r = el.getBoundingClientRect(), x = r.left + r.width / 2, y = r.top + Math.min(r.height / 2, 20);
            const T = (cx) => new Touch({identifier: 1, target: el, clientX: cx, clientY: y});
            el.dispatchEvent(new TouchEvent('touchstart', {bubbles: true, touches: [T(x)], changedTouches: [T(x)]}));
            el.dispatchEvent(new TouchEvent('touchend', {bubbles: true, touches: [], changedTouches: [T(x + dx)]}));
            return S.month; }"""
        ev("S.month = '2026-10'; S.rv = 'todo'; ACT.view({dataset: {v: 'review'}})")
        check('swipe right = next month (starting on a choice button too)', ev(SW, ['.chips button', 120]) == '2026-11')
        check('swipe left = previous month', ev(SW, ['#app .hero', -120]) == '2026-10')
        ev("ACT.view({dataset: {v: 'data'}})")
        check('swipe works on the details screen', ev(SW, ['#app .hero', 120]) == '2026-11')
        ev("groupSheet(D.cfg.groups[0].id)"); pg.wait_for_timeout(300)
        m = ev(SW, ['sheet', -120]); pg.wait_for_timeout(250)
        check('swipe works inside a window that shows a month, and the window follows', m == '2026-10' and 'אוקטובר' in pg.locator('.sheet').last.inner_text(), (m, pg.locator('.sheet').last.inner_text()[:80]))
        ev("stack.slice().forEach(e => closeSheet(e))"); pg.wait_for_timeout(250)
        ev("txSheet(D.chat[0].id)"); pg.wait_for_timeout(300)
        check('a window of one line does not change month', ev(SW, ['sheet', 120]) == '2026-10')
        ev("stack.slice().forEach(e => closeSheet(e))"); pg.wait_for_timeout(250)

        print('fits the phone')
        vp = pg.locator('meta[name=viewport]').get_attribute('content')
        check('zoom is turned off', 'user-scalable=no' in vp and 'maximum-scale=1' in vp, vp)
        pg.set_viewport_size({'width': 360, 'height': 760})
        wide = ev("""async () => { const out = []; const chk = n => { const w = document.documentElement.scrollWidth; if (w > innerWidth) out.push(n + ':' + w); };
            for (const m of ['2026-09', '2026-10', '2026-11']) for (const v of ['home', 'data', 'review']) { S.month = m; S.rv = 'todo'; ACT.view({dataset: {v}}); chk(v + m); }
            S.rv = 'fixed'; render(); chk('fixed');
            S.month = '2026-11'; ACT.view({dataset: {v: 'home'}}); incDetailSheet(); await new Promise(r => setTimeout(r, 300)); chk('incdet');
            stack.slice().forEach(e => closeSheet(e)); txSheet(D.chat.find(i => i.incoming).id); await new Promise(r => setTimeout(r, 300)); chk('tx');
            stack.slice().forEach(e => closeSheet(e)); return out; }""")
        check('no screen is wider than a 360px phone', not wide, wide)
        pg.set_viewport_size({'width': 390, 'height': 844})

        print('fixed expenses: clear parts')
        r = ev("""() => { S.month = curMonth(); const html = fixedByGroup(S.month); const d = dash(S.month);
            const rows = fixedRows(S.month); const exp = rows.filter(t => t.st === 'exp').reduce((s, t) => s + t.amount, 0);
            return {sameAsHome: Math.abs(exp - d.upc) < 0.01, hasParts: html.includes('כבר ירד') && html.includes('עוד צפוי לרדת')}; }""")
        check('"עוד צפוי לרדת" in the fixed list = the home screen number', r['sameAsHome'], r)
        check('the fixed list shows "כבר ירד" and "עוד צפוי לרדת"', r['hasParts'], r)
        r2 = ev("""() => { S.rv = 'todo'; S.view = 'review'; render(); const t = document.querySelector('#app').innerText;
            return {noConfirm: !document.querySelector('#app [data-act=fx-ok]'), note: t.includes('עוד לא נסגר') || t.includes('עוד לא נסגרו')}; }""")
        check('"לטיפול" has no "ירד ✓" buttons for fixed charges and incomes', r2['noConfirm'], r2)
        check('"לטיפול" notes the months not closed in Excel', r2['note'], r2)

        print('version 3.4: review, home, data, menu')
        ev("stack.slice().forEach(e => closeSheet(e)); S.month = '2026-11'; S.rv = 'todo'; ACT.view({dataset: {v: 'review'}})")
        seg = ev("(document.querySelector('.rvseg button').textContent.match(/\\((\\d+)\\)/) || [0, '0'])[1]")
        dot = ev("(document.querySelector('nav .dot') || {}).textContent || '0'")
        check('the badge and the "לטיפול" number are the same', seg == dot, (seg, dot))
        check('the badge counts choices, not lines', ev("reviewCount() < pendingChat().length + rfAsks().length + dupPairs().length + 1 || pendGroups().length === pendingChat().length"))
        ev("""async () => { await importFile(new File(['24/11/2026, 09:00 - שי: 3 חולצות 120'], 'm.txt')); stack.slice().forEach(e => closeSheet(e)); S.rv = 'todo'; S.view = 'review'; render(); }""")
        mid = ev("D.chat.find(i => /3 חולצות 120/.test(i.text)).id")
        cards = ev("id => [...document.querySelectorAll('#app .card.rv')].filter(c => c.textContent.includes('3 חולצות 120')).length", mid)
        check('a line with two numbers and no section shows up once', cards == 1, cards)
        check('…asking for the amount first, one chip per number', ev("[...document.querySelectorAll('[data-act=mn-set]')].some(b => b.dataset.v === '120')"))
        ev("id => ACT['mn-set']({dataset: {id, v: '120'}})", mid)
        t = ev("id => { const t = chatTx(D.chat.find(i => i.id === id)); return {a: t.amount, open: multiOpen(t)}; }", mid)
        check('…choosing 120 sets the amount, then the section is asked', t['a'] == 120 and not t['open'] and ev("id => !!document.querySelector('[data-act=rvg-cat]')", mid), t)
        qc = ev("() => quickCats({desc: 'קפה', text: 'קפה', incoming: false}).map(c => c.id)")
        check('a fixed-type section comes only after the ordinary ones in the quick choices', ('c4' not in qc or qc.index('c4') == len(qc) - 1) and len(qc) <= 4, qc)
        ev("stack.slice().forEach(e => closeSheet(e)); ACT.add()"); pg.wait_for_timeout(250)
        check('"+" opens the manual entry straight away', pg.locator('#m-amt').count() == 1)
        ev("stack.slice().forEach(e => closeSheet(e)); settingsSheet()"); pg.wait_for_timeout(250)
        check('the menu is in groups', pg.locator('.sheet .gname').count() == 5)
        ev("stack.slice().forEach(e => closeSheet(e)); S.month = curMonth(); ACT.view({dataset: {v: 'home'}})")
        check('home: fixed charges with no payment method are not a payment row', 'קבועות (בלי אמצעי תשלום)' not in pg.locator('#app').inner_text())
        ev("D.meta.lastImport = {...(D.meta.lastImport || {}), at: Date.now() - 5 * 864e5}; S.dismissed.delete('stale'); render()")
        check('home: an old import is pointed out', pg.locator('.banner.stale').count() == 1)
        ev("D.meta.lastImport.at = Date.now(); render()")
        check('…and not when it is fresh', pg.locator('.banner.stale').count() == 0)
        check('the section is not repeated when it is the description', ev("descCat({desc: 'משכנתא'}, {name: 'משכנתא'}) === 'משכנתא' && descCat({desc: 'שופרסל'}, {name: 'סופר'}) === 'שופרסל · סופר'"))
        ev("ACT.view({dataset: {v: 'data'}})")
        check('data: the filters sit behind one button', pg.locator('[data-fsel]').count() == 0 and pg.locator('[data-act=fopen]').count() == 1)
        ev("ACT.fopen()")
        check('…and open on a tap', pg.locator('[data-fsel]').count() == 3)
        ev("ACT.fopen()")
        print('keyword suggestions from the whole history')
        hist = "\n".join(["15/0%d/2025, 10:00 - שי: %d מאפיית הכיכר" % (m, 30 + m) for m in range(1, 6)] +
                         ["20/0%d/2025, 10:00 - שיראל אשתי: %d ירקן בשוק" % (m, 40 + m) for m in range(1, 5)] +
                         ["21/0%d/2025, 10:00 - שי: %d צעצוע" % (m, 50 + m) for m in range(1, 3)] +
                         ["25/11/2026, 09:00 - שי: 33 מאפיית הכיכר"])
        ev("stack.slice().forEach(e => closeSheet(e))")
        ev("async t => { await importFile(new File([t], 'h.txt')); }", hist); pg.wait_for_timeout(300)
        check('after an import, the result offers keyword suggestions', pg.locator('.sheet [data-act=kwsug]').count() == 1)
        ks = ev("() => kwSuggest(S.hist.items).map(x => [x.w, x.n])")
        check('words repeated 3+ times with no keyword are suggested, rare ones are not', any(w == 'מאפיית' and n == 6 for w, n in ks) and any(w == 'ירקן' for w, n in ks) and not any(w == 'צעצוע' for w, n in ks), ks)
        check('names and payment words are not suggested', not any(w in ('שי', 'שיראל', 'אשראי', 'כאל') for w, n in ks), ks)
        check('the old history is not saved with the data', ev("!JSON.stringify(D).includes('ירקן בשוק')"))
        ev("() => { const id = D.chat.find(i => /33 מאפיית/.test(i.text)).id; D.ov[id] = {cat: 'c1'}; save(false); }")
        check('the suggested section comes from lines already sorted in the app', ev("() => (kwSuggest(S.hist.items).find(x => x.w === 'מאפיית') || {}).cats[0] === 'c1'"))
        ev("stack.slice().forEach(e => closeSheet(e)); kwSuggestSheet()"); pg.wait_for_timeout(250)
        pg.fill('[data-kwv="מאפיית"]', 'מאפיי'); pg.click('[data-kp="מאפיית"][data-c="c1"]'); pg.wait_for_timeout(200)
        check('approving adds the (edited) word to the keywords', ev("D.kw.some(([k, c]) => k === 'מאפיי' && c === 'c1')"))
        check('…and the word leaves the list', not ev("kwSuggest(S.hist.items).some(x => x.w === 'מאפיית')"))
        pg.click('[data-kn^="ירקן"]'); pg.wait_for_timeout(200)
        check('"לא מילת מפתח" hides the word for good', not ev("kwSuggest(S.hist.items).some(x => x.w === 'ירקן')") and ev("(D.meta.kwNo || []).includes('ירקן')"))
        check('a two-letter word is saved as a whole word', ev("kwForm('גן') === ' גן ' && kwForm('דלק') === 'דלק'"))
        ev("stack.slice().forEach(e => closeSheet(e))")
        print('sharing: a picture or a PDF, made inside the phone')
        ev("stack.slice().forEach(e => closeSheet(e))"); ev(SETUP); imp(CHAT)
        ev("stack.slice().forEach(e => closeSheet(e)); S.view = 'home'; S.month = '2026-11'; render()")
        check('a share button on the month title', ev("!!document.querySelector('h1.hero .shbtn[data-act=share]')"))
        pg.click('h1.hero .shbtn'); wait_js(pg, "!!document.querySelector('.shprev img')", 200)
        sh = ev("""() => ({seg: [...document.querySelectorAll('.shseg button')].map(b => b.textContent.trim()), on: [...document.querySelectorAll('.shopt')].filter(b => b.getAttribute('aria-checked') === 'true').map(b => b.dataset.sho),
          off: [...document.querySelectorAll('.shopt')].filter(b => b.getAttribute('aria-checked') !== 'true').map(b => b.dataset.sho), go: !document.querySelector('#sh-go').disabled})""")
        check('the share window: month summary or PDF report', sh['seg'] == ['סיכום החודש', 'דוח PDF'], sh)
        check('details are off when it opens (no lines, no descriptions)', 'detail' in sh['off'] and 'desc' not in sh['on'], sh)
        check('the preview is ready and the share button works', sh['go'], sh)
        f = ev("async () => { const r = await shMake({type: 'sum', m: '2026-11', detail: false, desc: false, who: true, income: true, compare: true}, ''); return {name: r.file.name, type: r.file.type, size: r.file.size}; }")
        check('summary: a PNG picture named after the month', f['type'] == 'image/png' and f['name'] == 'איפה הכסף - סיכום נובמבר 2026.png' and f['size'] > 5000, f)
        w = ev("async () => { const b = (await shMake({type: 'sum', m: '2026-11', detail: false}, '')).prev; const im = await createImageBitmap(b); return im.width; }")
        check('the picture is 1080 px wide', w == 1080, w)
        rt = ev("() => { const t = {cat: 'c1', desc: 'שופרסל דיל'}; return [shRowText(t, {desc: false}, true), shRowText(t, {desc: true}, true)]; }")
        check('without descriptions a line shows only its section', rt[0] == 'סופר' and 'שופרסל' in rt[1], rt)
        pdf = ev("""async () => { const r = await shMake({type: 'pdf', m: '2026-11', detail: true, desc: false, who: true, income: true, compare: true}, '');
          const u = new Uint8Array(await r.file.arrayBuffer()), head = String.fromCharCode(...u.slice(0, 8)), tail = String.fromCharCode(...u.slice(-6));
          const txt = new TextDecoder('latin1').decode(u); return {type: r.file.type, head, tail, pages: (txt.match(/\/Type \/Page /g) || []).length, info: /\/Author|\/Producer|\/Creator|\/Title/.test(txt), name: r.file.name}; }""")
        check('PDF: a real PDF file with A4 pages', pdf['type'] == 'application/pdf' and pdf['head'] == '%PDF-1.4' and '%%EOF' in pdf['tail'] and pdf['pages'] >= 1, pdf)
        check('PDF: no metadata inside (no author, title or app name)', not pdf['info'], pdf)
        gid = ev("D.cfg.groups.find(g => g.name === 'שוטף').id")
        ev(f"stack.slice().forEach(e => closeSheet(e)); groupSheet('{gid}')"); pg.wait_for_timeout(250)
        check('a group window has a share button', ev("!!document.querySelector('.sh-acts [data-act=share]')"))
        pg.click('.sh-acts [data-act=share]'); wait_js(pg, "!!document.querySelector('.shprev img')", 200)
        seg = ev("[...document.querySelectorAll('.shseg button')].map(b => (b.classList.contains('on') ? '*' : '') + b.textContent.trim())")
        check('opened from a group: the group itself is chosen', seg == ['סיכום החודש', '*שוטף', 'דוח PDF'], seg)
        f = ev(f"async () => {{ const r = await shMake({{type: 'sec', k: 'g', id: '{gid}', m: '2026-11', detail: true, desc: false, who: true, compare: true}}, 'שוטף'); return {{name: r.file.name, type: r.file.type}}; }}")
        check('group picture named after the group and month', f['name'] == 'איפה הכסף - שוטף נובמבר 2026.png', f)
        ev("stack.slice().forEach(e => closeSheet(e))")
        print('choosing a design')
        ev("stack.slice().forEach(e => closeSheet(e)); S.view = 'home'; render(); ACT.settings()"); pg.wait_for_timeout(200)
        check('settings show the design row', 'עיצוב' in ev("document.querySelector('[data-act=themes]') ? document.querySelector('[data-act=themes]').textContent : ''"))
        check('the normal design is the default', ev("!document.documentElement.dataset.theme && curTheme() === 'today'"))
        pg.click('[data-act=themes]'); pg.wait_for_timeout(200)
        check('four designs to choose from', ev("document.querySelectorAll('.thopt').length") == 4)
        for t in ['grid', 'card', 'garden']:
            pg.click(f'.thopt[data-t="{t}"]'); pg.wait_for_timeout(150)
            st = ev("({t: document.documentElement.dataset.theme, ls: localStorage.getItem('kesef-theme'), on: document.querySelector('.thopt.on').dataset.t, meta: document.querySelector('meta[name=theme-color]').content})")
            check(f'design {t} is applied, marked and kept on the phone', st['t'] == t and st['ls'] == t and st['on'] == t, st)
        pg.click('.thopt[data-t="grid"]'); pg.wait_for_timeout(150)
        ev("stack.slice().forEach(e => closeSheet(e)); S.month = '2026-11'; S.view = 'home'; render()"); pg.wait_for_timeout(150)
        mk = ev("(() => { const b = document.querySelector('.stat.kpi.k2 div.exp b'); return {p: b.style.getPropertyValue('--p'), bar: getComputedStyle(document.querySelector('.stat.kpi.k2 .mbar')).display, font: getComputedStyle(document.querySelector('h1.hero .script')).fontFamily}; })()")
        check('notebook design: the marker carries the percentage, the old bar is hidden', mk['p'].endswith('%') and mk['bar'] == 'none', mk)
        pg.reload(); wait_js(pg, 'typeof render === "function" && !!D'); pg.wait_for_timeout(300)
        check('the chosen design stays after reopening', ev("document.documentElement.dataset.theme") == 'grid')
        st = ev("(() => { shTheme(); return {icon: document.querySelector('link[rel=icon]').getAttribute('href'), acc: SH_C.acc, flower: getComputedStyle(document.documentElement).getPropertyValue('--flower').trim()}; })()")
        check('notebook design: flower and shared pictures follow it, the app icon stays the same', st['icon'] == 'icon-192.png' and st['acc'] == '#2F4A7A' and st['flower'] == '#E4EFFA', st)
        ev("pinScreen({title: 'בדיקה'})"); pg.wait_for_timeout(100)
        check('the lock screen shows the one app icon', ev("document.querySelector('.lock .lock-ic').getAttribute('src')") == 'icon-192.png')
        ev("document.querySelectorAll('.lock').forEach(e => e.remove())")
        check('the flower is only in the "גינה קטנה" design', ev("document.querySelectorAll('.gardencard').length") == 0)
        ev("ACT.settheme({dataset: {t: 'garden'}}); stack.slice().forEach(e => closeSheet(e)); S.month = '2026-11'; S.view = 'home'; render()")
        gc = ev("(() => { const d = dash('2026-11'); return {n: document.querySelectorAll('.gardencard').length, st: gardenStage(d), exp: !d.incExp || d.bal <= 0 ? 0 : d.bal / d.incExp < .1 ? 1 : d.bal / d.incExp < .25 ? 2 : 3}; })()")
        check('"גינה קטנה": the flower grows with the surplus', gc['n'] == 1 and gc['st'] == gc['exp'], gc)
        check('flower stages: none, sprout, bud, flower', ev("[gardenStage({incExp: 0, bal: 5}), gardenStage({incExp: 100, bal: -5}), gardenStage({incExp: 100, bal: 5}), gardenStage({incExp: 100, bal: 15}), gardenStage({incExp: 100, bal: 40})].join()") == '0,0,1,2,3')
        ev("ACT.settheme({dataset: {t: 'today'}})")
        check('back to the normal design', ev("!document.documentElement.dataset.theme && localStorage.getItem('kesef-theme') === 'today'"))
        ev("stack.slice().forEach(e => closeSheet(e))")
        print('screens render without errors')
        for v in ['home', 'data', 'insights', 'review']:
            ev(f"ACT.view({{dataset: {{v: '{v}'}}}})")
        for m in ['2026-09', '2026-10', '2026-11']:
            ev(f"S.month = '{m}'; render()")
        check('no script errors', not errs, errs[:3])
        print('wipe keeps the section settings')
        nc = ev("D.cfg.cats.length"); nk = ev("D.kw.length")
        ev("stack.slice().forEach(e => closeSheet(e)); wipeSheet()"); pg.wait_for_timeout(250)
        pg.click('#w-go'); pg.wait_for_timeout(300)
        pg.fill('#pw1', 'keep-pass-1'); pg.fill('#pw2', 'keep-pass-1'); pg.click('#pw-ok'); pg.wait_for_timeout(1500)
        st = ev("async () => { const k = await IDB.get('keep'); return {D: D === null, keep: !!k, plain: k ? (k.includes('סופר') || k.includes('שופרסל')) : true, btn: !!document.querySelector('[data-act=keep-restore]')}; }")
        check('wipe deleted the data', st['D'], st)
        check('section settings kept, encrypted (no readable names)', st['keep'] and not st['plain'], st)
        check('the opening screen offers to bring the settings back', st['btn'], st)
        pg.click('[data-act=keep-restore]'); pg.wait_for_timeout(250)
        pg.fill('#pw1', 'keep-pass-1'); pg.click('#pw-ok'); pg.wait_for_timeout(1500)
        r = ev("async () => ({cats: D ? D.cfg.cats.length : -1, kw: D ? D.kw.length : -1, chat: D ? D.chat.length : -1, money: D ? D.cfg.cats.some(c => num(c.budget) > 0) : true, keepLeft: !!(await IDB.get('keep'))})")
        check('settings came back: same sections and keywords', r['cats'] == nc and r['kw'] == nk, (r, nc, nk))
        check('no amounts came back (no lines, no expected income)', r['chat'] == 0 and not r['money'], r)
        check('the kept copy is removed after use', not r['keepLeft'], r)
        ev(SETUP)

        print('insights')
        ctx4 = b.new_context(viewport={'width': 360, 'height': 780}, has_touch=True); p4 = ctx4.new_page(); e4 = []
        p4.on('pageerror', lambda e: e4.append(str(e))); p4.on('console', lambda m: e4.append(m.text) if m.type == 'error' else None)
        p4.clock.set_fixed_time('2026-12-22T12:00:00'); p4.goto(url); wait_js(p4, 'typeof render === "function" && document.querySelector("#app").innerHTML.length > 0')
        e = p4.evaluate; e(INS_DEMO)
        shut = lambda: (e("stack.slice().forEach(x => closeSheet(x))"), p4.wait_for_timeout(250))
        top = lambda: p4.locator('.sheet').last.inner_text()
        p4.click('nav [data-v=insights]'); p4.wait_for_timeout(100); t = p4.locator('#app').inner_text()
        check('order: saving first, then the end of the month together with what changed', 0 < t.find('לחסוך') < t.find('איך נסיים') < t.find('עוד תובנות'), t[:200])
        check('no sideways drag and the four tabs fit 360', e("document.documentElement.scrollWidth <= 360 && document.querySelector('nav.bottom').getBoundingClientRect().left >= 0 && document.querySelector('nav.bottom').getBoundingClientRect().right <= 360"))
        r = e("insClosed().map(m => { const M = insMonth(m); return Math.abs(M.fixed + M.vari + M.odd - dash(m).total) < .01 && Math.abs(Object.values(M.cat).reduce((a, b) => a + b, 0) - M.vari) < .01; })")
        check('the parts of every closed month add up to the total on the home screen', r == [True] * 3, r)
        r = e("(() => { const L = insLines('2026-11'); return {n: L.filter(t => t.fid).length, ins: L.find(t => t.desc.includes('ביטוח חיים')).fx, sup: L.filter(t => t.cat === 'c1').some(t => t.fx)}; })()")
        check('fixed charges are recognised in the closed months, and a monthly bank charge nobody listed', r == {'n': 5, 'ins': True, 'sup': False}, r)
        r = e("(() => { const F = insForecast('2026-12'), U = insUsual(); return {f: [F.day, r2(F.rest), r2(F.miss), r2(F.loose), r2(F.mid)], own: [18, Math.round(U.vari * 1.3 / 31) * 10, Math.round(U.miss * 1.8 / 31) * 10, 210, r2(14000 - F.d.spent - F.d.upc - Math.round(U.vari * 1.3 / 31) * 10 - Math.round(U.miss * 1.8 / 31) * 10 - 210)], ord: F.lo <= F.mid && F.mid <= F.hi}; })()")
        check('forecast: income less what went out, fixed to come, the usual rest and what is usually not written', r['f'] == r['own'] and r['ord'], r)
        r = e("insSavings().map(x => [x.k, Math.round(x.y)])"); d = dict((k, v) for k, v in r if k != 'gap')
        check('saving: price rise, fees, subscriptions and small purchases, by the year', d.get('up') == 240 and d.get('fee') == 239 and d.get('sub') == 1246 and 'small' in d, r)
        r = e("insChanges('2026-12').map(x => [x.c.name, x.k, x.why])")
        check('what changed this month, with the reason', r[0][0] == 'מסעדות' and r[0][1] == 'over' and 'מסעדה יום הולדת' in r[0][2], r)
        check('a price change of a fixed charge is shown', 'סלקום אינטרנט' in t and '99' in t)
        r = e("insMissing()"); check('share written in the group: only everyday expenses, by source', abs(r['p'] - r['app'] / (r['app'] + r['miss'])) < 1e-9 and r['rows'][0]['id'] == 'c5' and all(not x['fx'] for x in r['lines']), r['rows'])
        p4.click('.insend'); p4.wait_for_timeout(250); check('the forecast opens its calculation', 'שעוד יבואו' in top() and 'ולא ברשימת הקבועות' in top(), top()); shut()
        # a fixed charge marked to cancel, that is charged again
        e("insFxSheet('f4')"); p4.wait_for_timeout(250); p4.locator('.sheet [data-v=cancel]').click(); p4.wait_for_timeout(100)
        check('marked to cancel', e("D.ins.fx.f4.st") == 'cancel' and e("insSavings()[0].k") != 'still')
        e("D.fixed.find(f => f.id === 'f4').xlast = '2027-01'; cacheClear()"); check('charged after it was marked: first in the list', e("insSavings()[0].k") == 'still'); e("D.fixed.find(f => f.id === 'f4').xlast = '2026-11'; delete D.ins.fx.f4; save(false)"); shut()
        # exceptional
        v0 = e("insUsual().vari"); e("insBaseSheet()"); p4.wait_for_timeout(250); s = top(); p4.locator('.sheet [data-act=ins-oddtx]').first.click(); p4.wait_for_timeout(100)
        check('a fridge marked as exceptional leaves the usual, and the weekly shop is not offered', abs(v0 - e("insUsual().vari") - 3200 / 3) < .01 and 'מקרר' in s and 'שופרסל' not in s, s)
        p4.locator('.sheet .insagain').click(); p4.wait_for_timeout(250); check('"every year": the form is filled', e("[$('#ib-n').value, $('#ib-a').value, $('#ib-m').value].join()") == 'מקרר,3200,2027-09'); shut()
        check('home totals are not touched by the mark', abs(e("dash('2026-09').total") - 11510.7) < .01)
        # big expenses
        m0 = e("insForecast('2026-12').mid"); e("insBigEdit('', 'ביטוח רכב')"); p4.wait_for_timeout(250); p4.fill('#ib-a', '3600'); p4.fill('#ib-m', '2026-12'); p4.click('#ib-ok'); p4.wait_for_timeout(250)
        check('a big expense of this month enters its forecast', abs(m0 - 3600 - e("insForecast('2026-12').mid")) < .01)
        check('it comes back every year, once a year', e("insBigIn('2026-12', '2028-12').map(x => x.m).join()") == '2026-12,2027-12,2028-12')
        e("D.manual.push({id: 'mm', date: '2026-12-19', amount: 3500, cat: 'c5', desc: 'ביטוח רכב הראל', pay: '', person: 'שי'}); save(false)")
        check('once it was paid it is not counted twice', e("insForecast('2026-12').bigSum") == 0 and e("insBigIn('2026-12', '2026-12')[0].paid")); e("D.manual = []; D.ins.big = []; D.ins.oddTx = {}; save(false); render()"); shut()
        # summary, decision, picture
        e("ACT['ins-sum']({dataset: {id: '2026-10'}})"); p4.wait_for_timeout(250); p4.locator('.sheet [data-act=ins-setgoal]').first.click(); p4.wait_for_timeout(100); shut()
        e("ACT['ins-sum']({dataset: {id: '2026-11'}})"); p4.wait_for_timeout(250); s = top(); p4.locator('.sheet [data-act=ins-res][data-v=yes]').click(); p4.wait_for_timeout(100)
        check("last month's decision is asked about once", 'ההחלטה מאוקטובר' in s and e("D.ins.goal['2026-10'].res") == 'yes' and e("insGoalAsk('2026-11')") is None, s)
        p4.locator('.sheet [data-act=ins-share]').click(); p4.wait_for_timeout(1500)
        check('the summary is shared with what mattered in it', p4.locator('[data-sho=ins]').get_attribute('aria-checked') == 'true' and p4.locator('.shprev img').count() == 1); shut()
        e("S.month = '2026-11'; render(); shareSheet({})"); p4.wait_for_timeout(300); check('shared from the home screen: off until chosen', p4.locator('[data-sho=ins]').get_attribute('aria-checked') == 'false'); shut()
        # what if
        e("insWiSheet()"); p4.wait_for_timeout(250); p4.locator('.sheet [data-act=ins-wino]').click(); p4.wait_for_timeout(100); e("ACT['ins-wiadd']({dataset: {v: 'exp'}})"); p4.wait_for_timeout(250); p4.fill('#iw-a', '350'); p4.click('#iw-ok'); p4.wait_for_timeout(300)
        r = e("({a: D.ins.wi.map(x => [x.a, x.once]), y: insRound((insUsual().bal - 350) * 12 - 14000)})")
        check('"what if": a month without a salary and a new monthly expense', r['a'] == [[-14000, True], [-350, False]] and f"{abs(r['y']):,}" in top(), (r, top())); shut()
        # loading a newly closed month offers its summary
        r = e("""async () => { const X = await loadXLSX(), mk = x => X.utils.aoa_to_sheet(x), nm = id => catById(id).name, rows = [], det = [];
            for (const m in D.closed) for (const c in D.closed[m]) rows.push([sheetName(m), nm(c), D.closed[m][c]]);
            for (const m in D.closedDet) for (const x of D.closedDet[m]) det.push([sheetName(m), nm(x.c), x.a, x.n]);
            const wb = X.utils.book_new(), add = (n, h, r) => X.utils.book_append_sheet(wb, mk([h, ...r]), n);
            add('סעיפים', ['סעיף', 'קבוצה', 'סוג'], D.cfg.cats.map(c => [c.name, groupById(c.group).name, c.kind === 'income' ? 'הכנסה' : 'משתנה'])); add('חודשים סגורים', ['חודש', 'סעיף', 'סכום'], rows); add('פירוט חודשים סגורים', ['חודש', 'סעיף', 'סכום', 'הערה'], det);
            insS().oddTx[insOddKey('2026-09', insLines('2026-09').find(t => t.desc === 'מקרר'))] = true; const before = insUsual().vari;
            delete D.closed['2026-11']; delete D.closedDet['2026-11']; cacheClear();
            await importExcel(new File([X.write(wb, {bookType: 'xlsx', type: 'array'})], 'w.xlsx'));
            return {btn: !!document.querySelector('.sheet [data-act=ins-goto][data-id="2026-11"]'), odd: insMonth('2026-09').odd, goal: !!D.ins.goal['2026-10']}; }""")
        check('a month that was just closed offers its summary; marks and decisions stay after loading', r['btn'] and r['odd'] == 3200 and r['goal'], r)
        p4.wait_for_timeout(250); p4.locator('.sheet [data-act=ins-goto]').click(); p4.wait_for_timeout(300); check('…and opens it', 'נובמבר בסיכום' in top()); shut()
        # back, damaged or missing data, all designs
        e("ACT.view({dataset: {v: 'home'}})"); p4.click('nav [data-v=insights]'); p4.mouse.click(180, 130); p4.wait_for_timeout(100); e("history.back()"); p4.wait_for_timeout(400); check('"הקודם" returns from תובנות to the screen before', e("S.view") == 'home', e("S.view"))
        e("D.ins = {odd: 5, big: [null, {n: '<img src=x onerror=alert(1)>', a: 100, ym: '2027-01', ev: 12, id: 'z'}, {ym: 'x'}], fx: []}; save(false); S.view = 'insights'; render(); insBigSheet()"); p4.wait_for_timeout(250)
        check('a damaged or hostile backup part is cleaned and shown as text', e("document.querySelectorAll('.sheet img').length") == 0 and '<img' in top()); shut()
        e("delete D.ins; save(false)")
        for th in ['grid', 'card', 'garden', 'today']:
            for m in ['2026-09', '2026-11', '2026-12', '2027-01']: e(f"ACT.settheme({{dataset: {{t: '{th}'}}}}); S.month = '{m}'; render()")
        e("D.closedDet = {}; save(false); render(); insMissSheet(); insCatsSheet('2026-11'); insSumSheet('2026-11')"); check('months with totals only (an old Excel file) still work', 'NaN' not in p4.locator('body').inner_text() and 'undefined' not in p4.locator('body').inner_text()); shut()
        e("D.closed = {'2026-11': D.closed['2026-11']}; save(false); S.month = '2026-11'; render()"); check('one closed month: says there is nothing to compare with', 'אין למה להשוות' in p4.locator('#app').inner_text())
        e("D.closed = {}; save(false); render()"); check('no closed month: explains what to do', 'לטעינת קובץ מהאקסל' in p4.locator('#app').inner_text())
        e(SETUP); e("S.view = 'insights'; render()"); check('insights: no script errors', not e4, e4[:3]); ctx4.close()

        print('back and forward ("הקודם / הבא")')
        ctx5 = b.new_context(viewport={'width': 360, 'height': 780}, has_touch=True); p5 = ctx5.new_page(); e5 = []
        p5.on('pageerror', lambda x: e5.append(str(x))); p5.goto(url); wait_js(p5, 'typeof render === "function" && document.querySelector("#app").innerHTML.length > 0')
        e = p5.evaluate; e(SETUP); e("async t => { await importFile(new File([t], 'c.txt')); stack.slice().forEach(x => closeSheet(x)); undoClear(); S.month = '2026-11'; S.view = 'review'; S.rv = 'todo'; render(); }", CHAT); p5.wait_for_timeout(300)
        bar = lambda: p5.locator('.top .udbar').inner_text(); core = lambda: e("undoSig()")
        check('nothing was changed: the row is not shown', bar() == '' and not p5.locator('.top .udbar').is_visible())
        s0 = core(); p5.locator('[data-act=rvg-cat]').first.click(); p5.wait_for_timeout(100); s1 = core()
        check('a classification: the row says what it was', 'מאפייה' in bar() and s1 != s0, bar())
        e("ACT['t-note'] && setOv(D.chat[0].id, {note: 'בדיקה'})"); p5.mouse.click(5, 400); e("setOv(D.chat[0].id, {amount: 351})"); p5.wait_for_timeout(100); s2 = core()
        p5.wait_for_timeout(5200)
        p5.click('.top .udbar [data-act=undo]'); p5.wait_for_timeout(60); p5.click('.top .udbar [data-act=undo]'); p5.wait_for_timeout(60)
        while e("HIST.back.length"): p5.click('.top .udbar [data-act=undo]')
        check('several steps back, also after the message is gone: exactly as before', core() == s0)
        check('at the start: הקודם is off, הבא is on', e("document.querySelector('.top [data-act=undo]').disabled && !document.querySelector('.top [data-act=redo]').disabled"))
        while e("HIST.fwd.length"): p5.click('.top .udbar [data-act=redo]')
        check('all the way forward: exactly as it was', core() == s2)
        p5.click('.top .udbar [data-act=undo]'); p5.mouse.click(5, 400); e("setOv(D.chat[1].id, {amount: 90})"); check('a new change after going back: nothing to bring again', e("HIST.fwd.length") == 0)
        p5.wait_for_timeout(200); check('kept after closing the app: the state that was reached', e("async () => { while (writing) await writing; return JSON.stringify(JSON.parse(await IDB.get('D')).ov) === JSON.stringify(D.ov); }"))
        # the question after a choice, and windows
        e("undoClear(); render(); ACT.tx({dataset: {id: D.chat[0].id}})"); p5.wait_for_timeout(250); s0 = core(); p5.locator('.sheet [data-act=t-cat]').click(); p5.wait_for_timeout(250); p5.locator('.sheet [data-pc=c3]').click(); p5.wait_for_timeout(400)
        n = p5.locator('.sheet').count(); p5.locator('.sheet').last.locator('.udbar [data-act=undo]').click(); p5.wait_for_timeout(300)
        check('from inside the windows: the choice is taken back, the question closes and the line is drawn again', core() == s0 and p5.locator('.sheet').count() == 1 and 'סופר' in p5.locator('.sheet').inner_text(), (n, p5.locator('.sheet').count()))
        e("stack.slice().forEach(x => closeSheet(x))"); p5.wait_for_timeout(250)
        # a form that is open holds old data: it is closed by a step, so nothing is saved into the air
        e("undoClear(); setFixedM('f1|2026-11', {amount: 4300}); fixedEdit('f1')"); p5.wait_for_timeout(300); check('forms do not show the row', p5.locator('.sheet .udbar').count() == 0); e("undoStep(true)"); p5.wait_for_timeout(300); check('…and close when a step is taken', p5.locator('.sheet').count() == 0)
        # backup is not a change, and stays known after a step
        e("undoClear(); setOv(D.chat[0].id, {amount: 77}); backupDone()"); n = e("HIST.back.length"); lb = e("D.meta.lastBackup"); e("undoStep(true)"); check('a backup is not a step; after a step back it is still known, and the change since is marked', n == 1 and e("D.meta.lastBackup") == lb and e("D.meta.dirty"), n)
        e("undoClear(); incomeSheet()"); p5.wait_for_timeout(250); p5.locator('.sheet .bud').first.click(); p5.keyboard.type('123'); n = e("HIST.back.length"); check('typing in one field is one step', n == 1, n); e("stack.slice().forEach(x => closeSheet(x))"); p5.wait_for_timeout(250)
        e("undoClear(); for (let i = 0; i < 40; i++) { tapNo++; setOv(D.chat[0].id, {amount: 100 + i}); }"); check('at most 30 steps', e("HIST.back.length") == 30)
        # insights
        p5.clock.set_fixed_time('2026-12-22T12:00:00'); e(INS_DEMO); e("undoClear(); S.view = 'insights'; render(); insFxSheet('f4')"); p5.wait_for_timeout(250); s0 = core()
        p5.locator('.sheet [data-act=ins-mark][data-v=cancel]').click(); p5.wait_for_timeout(1000); t = p5.locator('.sheet .udbar').inner_text(); p5.locator('.sheet [data-act=ins-mark][data-v=keep]').click(); p5.wait_for_timeout(100)
        p5.locator('.sheet .udbar [data-act=undo]').click(); p5.wait_for_timeout(50); on = p5.locator('.sheet .seg .on').inner_text()
        check('תובנות: a wrong mark is taken back step by step', 'נטפליקס' in t and 'לבטל' in t and on == 'לבטל', (t, on))
        p5.locator('.sheet .udbar [data-act=undo]').click(); check('…to the start', core() == s0 and p5.locator('.sheet .seg .on').count() == 0); e("stack.slice().forEach(x => closeSheet(x))"); p5.wait_for_timeout(250)
        labels = e("""() => { const L = []; const go = f => { tapNo++; f(); L.push(undoLabel()); };
            go(() => { insS().odd['2026-09'] = true; save(); }); go(() => { insS().oddTx[insOddKey('2026-09', insLines('2026-09').find(t => t.desc === 'מקרר'))] = true; save(); }); go(() => { insS().big.push({id: 'b', n: 'טסט', a: 1000, ym: '2027-03', ev: 12}); save(); });
            go(() => { insS().goal['2026-11'] = {t: 'א'}; save(); }); go(() => { D.manual.push({id: 'mz', date: '2026-12-02', amount: 5, cat: 'c1', desc: 'חלב'}); save(); }); go(() => { D.manual = []; save(); }); go(() => { D.kw.push(['א', 'c1']); save(); }); return L; }""")
        check('each step is named', labels == ['ספטמבר: חודש חריג', 'מקרר: חריגה', 'נוסף: טסט', 'החלטה לחודש הבא', 'נוסף: חלב', 'נמחק: חלב', 'מילות מפתח'], labels)
        e("S.view = 'data'; render(); window.scrollTo(0, 300)"); p5.wait_for_timeout(100)
        r = e("""() => { undoClear(); render(); window.scrollTo(0, 300); const y = () => document.querySelector('#dq').getBoundingClientRect().top; const a = y(); setOv('q0', {note: 'x'}); return [a, y(), document.documentElement.scrollWidth, Math.min(...[...document.querySelectorAll('.top .udbar button')].map(b => b.getBoundingClientRect().height))]; }""")
        check('the list does not jump when the row appears, and nothing is wider than the screen', abs(r[0] - r[1]) < 1.5 and r[2] <= 360, r)
        r = e("(() => { undoClear(); S.view = 'data'; render(); setOv('q0', {note: 'מסעדה עם שם ארוך מאוד'}); D.chat[0].desc = 'תיאור ארוך מאוד של הוצאה שלא נכנס בשורה אחת'; tapNo++; setOv('q0', {cat: 'c3'}); window.scrollTo(0, 400); return 1; })()"); p5.wait_for_timeout(200)
        r = e("(() => { const b = document.querySelector('.top .udbar').getBoundingClientRect(); return [b.top, b.left, b.right, b.height]; })()")
        check('further down the page the row stays at the top of the screen, inside its width, also with a long name', 0 <= r[0] <= 12 and r[1] >= 0 and r[2] <= 360 and r[3] < 50, r)
        y = e("scrollY"); p5.locator('.top .udbar [data-act=undo]').click(); check('…and works there without moving the list', abs(e("scrollY") - y) < 1.5 and e("D.ov.q0.cat") is None, (y, e("scrollY")))
        check('back and forward: no script errors', not e5, e5[:3]); ctx5.close()

        print('lost group, backup check, reminder')
        import base64
        b9 = p.chromium.launch(channel='chromium')      # the full browser: the light one has no notifications
        ctx9 = b9.new_context(viewport={'width': 360, 'height': 780}, has_touch=True, permissions=['notifications']); p9 = ctx9.new_page(); e9 = []; p9.on('pageerror', lambda x: e9.append(str(x)))
        store = {}      # an invented GitHub
        def gh(route):
            rq = route.request; path = rq.url.split('/contents/')[1].split('?')[0]
            if rq.method == 'PUT': store[path] = base64.b64decode(json.loads(rq.post_data)['content']).decode(); return route.fulfill(status=201, json={})
            if path in store: return route.fulfill(status=200, body=store[path])
            l = [{'name': k.split('/')[-1], 'sha': 'x'} for k in store if k.startswith(path + '/')]
            return route.fulfill(status=200 if l else 404, json=l)
        ctx9.route('https://api.github.com/**', gh)
        p9.goto(url); wait_js(p9, 'typeof render === "function" && document.querySelector("#app").innerHTML.length > 0'); e = p9.evaluate
        CFG9 = "localStorage.setItem('attendanceSync_v1', JSON.stringify({owner: 'o', repo: 'r', token: 't', key: btoa('k'.repeat(32)), salt: btoa('salt')}))"
        e(CFG9); e(SETUP)
        IMP = "async t => { await importFile(new File([t], 'c.txt')); return D.chat.length; }"
        LONG = "\n".join([CHAT] + [f"{d}/11/2026, 09:00 - שי: {d} סופר" for d in range(11, 21)])
        n0 = e(IMP, LONG); e("stack.slice().forEach(x => closeSheet(x))")
        # a new group, opened in the middle of a day that already has lines
        NEW = "20/11/2026, 15:00 - שי יצר/ה את הקבוצה\n20/11/2026, 16:00 - שי: 44 פיצה\n22/11/2026, 10:00 - שי: 55 סופר"
        n1 = e(IMP, NEW); check('a new group: everything from the old one stays, also from the same day', n1 == n0 + 2 and p9.locator('#stay-card').count() == 0, (n0, n1)); e("stack.slice().forEach(x => closeSheet(x))")
        # WhatsApp back from an old backup: a hole in the middle of the chat
        HOLE = "\n".join(CHAT.split("\n")[:2] + ["23/11/2026, 10:00 - שי: 66 סופר"])
        n2 = e(IMP, HOLE); p9.wait_for_timeout(300); check('a chat with a hole: nothing is removed, and it says so', n2 == n1 + 1 and '15 שורות' in p9.locator('#stay-card').inner_text(), (n1, n2))
        e("stack.slice().forEach(x => closeSheet(x))")
        p9.wait_for_timeout(300); n3 = e(IMP, HOLE); check('importing it again: still there, and not asked twice', n3 == n2 and p9.locator('#stay-card').count() == 0, (n2, n3)); e("stack.slice().forEach(x => closeSheet(x))")
        n4 = e(IMP, LONG.replace("20/11/2026, 09:00 - שי: 20 סופר", "20/11/2026, 09:01 - שי: שלום") + "\n" + NEW.split("\n", 1)[1] + "\n23/11/2026, 10:00 - שי: 66 סופר"); check('the lines come back in a full chat: no duplicates', n4 == n3 and e("new Set(D.chat.map(i => i.id)).size") == n4, (n3, n4)); e("stack.slice().forEach(x => closeSheet(x))")
        n5 = e(IMP, "\n".join(x for x in (LONG + "\n" + NEW.split("\n", 1)[1] + "\n23/11/2026, 10:00 - שי: 66 סופר").split("\n") if '15 סופר' not in x)); check('one message deleted in the group: removed as before', n5 == n4 - 1, (n4, n5)); e("stack.slice().forEach(x => closeSheet(x))")
        # backup check: no file chosen, then a damaged and a good one (a real handle, from the browser's private folder)
        e("checkBackup()"); wait_js(p9, "!!document.querySelector('.sheet') && document.querySelector('.sheet').innerText.includes('בדיקת הגיבוי')"); tx = p9.locator('.sheet').last.inner_text()
        check('backup check: the GitHub copy is opened and is identical; no file is said plainly', 'העותק בגיטהאב: תקין' in tx and 'זהה בדיוק' in tx and 'הקובץ במכשיר: לא נבדק' in tx and 'עוד לא נבחר' in tx, tx)
        check('the copy in GitHub is not readable', store and all('סופר' not in v and '"amount"' not in v for v in store.values()))
        PUT9 = """async good => { const r = await navigator.storage.getDirectory(), h = await r.getFileHandle('g.json', {create: true}), w = await h.createWritable(); await w.write(good ? good : '{'); await w.close();
            const db = await new Promise(res => { const q = indexedDB.open('vault-files', 1); q.onsuccess = () => res(q.result); }); await new Promise(res => { const t = db.transaction('h', 'readwrite'); t.objectStore('h').put(h, 'kesef'); t.oncomplete = res; }); db.close(); }"""
        def bk():
            e("stack.slice().forEach(x => closeSheet(x))"); p9.wait_for_timeout(300); e("checkBackup()"); wait_js(p9, "!!document.querySelector('.sheet') && document.querySelector('.sheet').innerText.includes('בדיקת הגיבוי')"); return p9.locator('.sheet').last.inner_text()
        e(PUT9, ''); tx = bk(); check('a damaged file is reported', 'הקובץ במכשיר: לא תקין' in tx and 'פגום' in tx, tx)
        e(PUT9, list(store.values())[0]); tx = bk(); check('a good file: both copies are fine', tx.count('תקין') == 2, tx); p9.wait_for_timeout(300);
        # everything on the phone is gone, and comes back from GitHub
        want = e("undoSig()"); e("(() => { stack.slice().forEach(x => closeSheet(x)); wipeStore(); D = null; render(); })()"); p9.wait_for_timeout(300); p9.reload(); wait_js(p9, 'typeof render === "function" && !!document.querySelector("[data-act=autorestore]")')
        check('after a full wipe the app is empty and offers the automatic backup', e("D === null")); p9.locator('[data-act=autorestore]').click(); p9.locator('[data-av="0"]').click(); p9.locator('#rs-go').click(); p9.wait_for_timeout(400)
        check('restored from GitHub: identical', e("undoSig()") == want)
        # the reminder
        sw = lambda: e("caches.open('remind-kesef').then(c => c.match('./remind')).then(r => r.json())")
        e("remindSheet()"); wait_js(p9, "!!document.querySelector('#rm-state')"); check('the reminder is off until turned on', 'כבויה' in p9.locator('#rm-state').inner_text() and p9.locator('#rm-on').count() == 1, p9.locator('#rm-state').inner_text())
        p9.locator('#rm-on').click(); wait_js(p9, "!!document.querySelector('#rm-off')"); check('turned on: saved for the background check', sw()['on'] is True and sw()['days'] == 3, sw()); p9.wait_for_timeout(300);
        cdp = ctx9.new_cdp_session(p9); regs = []; cdp.on('ServiceWorker.workerRegistrationUpdated', lambda m: regs.extend(m['registrations'])); cdp.send('ServiceWorker.enable'); p9.wait_for_timeout(500)
        org = url.rsplit('/', 1)[0]
        def fire(): cdp.send('ServiceWorker.dispatchPeriodicSyncEvent', {'origin': org, 'registrationId': regs[-1]['registrationId'], 'tag': 'kesef-remind'}); p9.wait_for_timeout(700)
        notes = lambda: e("navigator.serviceWorker.ready.then(r => r.getNotifications()).then(l => l.map(n => n.body))")
        age = lambda d: e("async d => { D.meta.lastImport.at = Date.now() - d * 864e5; save(false); await new Promise(r => setTimeout(r, 200)); }", d)
        age(1); fire(); check('one day without an import: no notification', notes() == [], notes())
        age(3.2); fire(); check('three days: a notification, without amounts', notes() == ["3 ימים בלי ייבוא מהקבוצה. כדאי לייצא את הצ'אט לאפליקציה"], notes())
        e("navigator.serviceWorker.ready.then(r => r.getNotifications()).then(l => l.forEach(n => n.close()))"); fire(); check('not again on the same day', notes() == [], notes())
        e("caches.open('remind-kesef').then(c => c.put('./remind-log', new Response('{}')))"); fire(); check('…and again later', len(notes()) == 1); age(0); p9.wait_for_timeout(300); check('an import takes the notification away', notes() == [], notes())
        e("stack.slice().forEach(x => closeSheet(x))"); p9.wait_for_timeout(300); e("remindSheet()"); wait_js(p9, "!!document.querySelector('#rm-state')"); print('   state:', p9.locator('#rm-state').inner_text())
        check('nothing is wider than the screen', e("document.documentElement.scrollWidth") <= 360)
        # the backup is checked by itself
        def fireb(): cdp.send('ServiceWorker.dispatchPeriodicSyncEvent', {'origin': org, 'registrationId': regs[-1]['registrationId'], 'tag': 'kesef-backup'}); p9.wait_for_timeout(1500)
        log9 = lambda: e("bkLogGet()")
        e("caches.open('remind-kesef').then(c => c.delete('./backup-log'))"); p9.reload(); wait_js(p9, "typeof bkLog !== 'undefined' && !!bkLog && !!bkLog.at", 300)
        check('on opening: checked without a tap, and said on the home screen', log9()['git']['k'] == 'ok' and 'הגיבוי נבדק ותקין' in p9.locator('#bk-line').inner_text() and p9.locator('#bk-banner button').count() == 0, log9())
        check('…and it does not say at the same time that there are changes without a backup', 'שלא גובו' not in p9.locator('.fresh').inner_text())

        fireb(); l9 = log9(); check('in the background: checked, all is well, no notification', l9['git']['k'] == 'ok' and l9.get('bg') and notes() == [], (l9, notes()))
        keyx = e("IDB.get('gh').then(async g => { try { await crypto.subtle.exportKey('raw', g.key); return 'read'; } catch { return 'closed'; } })"); check('the lock key kept for the background check cannot be read out', keyx == 'closed')
        good = dict(store); p9.goto('about:blank')      # the app is closed
        p9.goto(org + '/version.json'); notes = lambda: e("navigator.serviceWorker.getRegistration('/').then(r => r.getNotifications()).then(l => l.map(n => n.body))")
        for k9 in store: store[k9] = store[k9][:-40] + '"}'
        fireb(); check('a damaged copy: a notification while the app is closed', notes() == ['הגיבוי בגיטהאב לא תקין. לחיצה פותחת את הפרטים'], notes())
        fireb(); check('…once a day, not every time', len(notes()) == 1)
        for k9 in list(store): del store[k9]
        e("navigator.serviceWorker.getRegistration('/').then(r => r.getNotifications()).then(l => l.forEach(n => n.close()))"); e("caches.open('remind-kesef').then(c => c.delete('./backup-log'))"); fireb(); check('no copy at all: a notification', len(notes()) == 1, notes())
        p9.goto(url + '?backup=1'); wait_js(p9, "!!document.querySelector('#bk-auto')"); wait_js(p9, "!!document.querySelector('#bk-banner button')"); check('opening from it: the backup window, and a red line at home', 'לא תקין' in p9.locator('#bk-banner').inner_text(), p9.locator('#bk-banner').inner_text())
        p9.wait_for_timeout(300);
        e("bkRun(false)"); wait_js(p9, "bkOk()", 300); p9.wait_for_timeout(300); check('a missing copy is made again by itself', len(store) == 1, list(store)); check('…and is not readable', all('סופר' not in v for v in store.values())); check('fixed: the warning and the notification go away', p9.locator('#bk-banner button').count() == 0 and notes() == [], notes())
        for k9 in store: store[k9] = store[k9][:-40] + '"}'
        e("bkRun(false)"); p9.wait_for_timeout(500); wait_js(p9, "!bkBusy", 300); check('a damaged copy is replaced by itself', log9()['git']['k'] == 'ok', log9()); good = dict(store)
        # an expired key, and no connection
        e("setOv(D.chat[0].id, {amount: 321})"); ctx9.unroute('https://api.github.com/**'); ctx9.route('https://api.github.com/**', lambda r: r.abort()); a9 = log9()['at']; fireb(); l9 = log9(); check('no connection: no alarm, the last real result stays', l9['git']['k'] == 'ok' and l9['at'] == a9 and notes() == [], l9)
        ctx9.unroute('https://api.github.com/**'); ctx9.route('https://api.github.com/**', gh); e("Vault.now()"); p9.wait_for_timeout(500)
        ctx9.unroute('https://api.github.com/**'); ctx9.route('https://api.github.com/**', lambda r: r.fulfill(status=401, json={})); fireb(); check('an expired access key: a notification', len(notes()) == 1 and log9()['git']['k'] == 'auth', log9())
        ctx9.unroute('https://api.github.com/**'); ctx9.route('https://api.github.com/**', gh); e("bkRun(false)"); p9.wait_for_timeout(1500); store.clear(); store.update(good); fireb(); check('a copy that is behind: no alarm on the first day', log9()['git']['k'] == 'diff' and notes() == [], log9())
        e("bkLogGet().then(l => caches.open('remind-kesef').then(c => c.put('./backup-log', new Response(JSON.stringify({...l, diffAt: Date.now() - 864e5})))))"); fireb(); check('…but it is told after a day', notes() == ['הגיבוי לא מעודכן כבר יותר מיום. כדאי לפתוח את האפליקציה'], notes())
        p9.goto(url + '?stale=1'); wait_js(p9, "!!document.querySelector('.sheet')"); check('a tap on the reminder opens the export steps', 'ייצוא צ\'אט' in p9.locator('.sheet').inner_text())
        check('lost group, backup check, reminder: no script errors', not e9, e9[:3]); b9.close()

        print('one icon for the phone, whatever the design')
        ctx3 = b.new_context(); p3 = ctx3.new_page(); p3.goto(url); p3.wait_for_timeout(1500); p3.reload(); p3.wait_for_timeout(1500)
        p3.evaluate("ACT.settheme({dataset: {t: 'card'}})"); p3.wait_for_timeout(400)
        mf = p3.evaluate("fetch('manifest.webmanifest').then(r => r.json()).then(m => ({bg: m.background_color, icons: m.icons.map(i => i.src), share: !!m.share_target}))")
        check('the manifest is the same in every design', mf['bg'] == '#FFFFFF' and mf['icons'][0] == 'icon-192.png' and mf['share'], mf)
        p3.evaluate("ACT.settheme({dataset: {t: 'today'}})"); ctx3.close()
        print('moving data from the old storage')
        ctx2 = b.new_context(); p2 = ctx2.new_page(); p2.goto(url); wait_js(p2, 'typeof render === "function"')
        p2.evaluate("async () => { const d = blank(); d.chat = [{id: 'x#1', date: '2026-11-01', time: '10:00', sender: 'a', person: 'a', text: '5 קפה', desc: 'קפה', amount: 5, cat: ''}]; await IDB.del('D'); localStorage.setItem(KEY, JSON.stringify(d)); }")
        p2.reload(); wait_js(p2, 'typeof render === "function" && !!D')
        moved = p2.evaluate("async () => ({n: D.chat.length, ls: localStorage.getItem(KEY), idb: !!(await IDB.get('D'))})")
        check('old data moved to the browser database, old copy removed', moved['n'] == 1 and moved['ls'] is None and moved['idb'], moved)
        ctx2.close()
        b.close()
    httpd.shutdown()
    print(f'\n{len(PASSES)} passed, {len(FAILS)} failed')
    sys.exit(1 if FAILS else 0)

if __name__ == '__main__':
    main()
