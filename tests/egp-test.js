/* เลข e-GP / GFMIS (#71): list of issued รย., status, typing, pasting a copied table, copy from the earlier installment,
   under 5,000 = no numbers, re-export keeps the numbers, two devices editing the same รย. (merge in shApply), print box.
   Made-up deliveries and made-up numbers only.
   Run: node egp-test.js */
const REPO = require('path').resolve(__dirname, '..');
const h = require(REPO + '/tests/harness');
let fails = 0, passes = 0;
const ok = (c, m) => { console.log((c ? '  ✓ ' : '  ✗ ') + m); if(c) passes++; else fails++; };
(async () => {
  const page = await h.load({ inside:true }), I = page.inside, w = page.window, d = page.document;
  w.HTMLElement.prototype.scrollIntoView = function(){};
  let printed = 0, classAtPrint = false;
  w.print = function(){ printed++; classAtPrint = d.body.classList.contains('egp-printing'); };
  const seed = I.get('memoSeed')();
  const rec = (no, rNo, kNo, inspect, total, kind) => ({ no, kind:kind || 'drug', rNo, kNo, kDate:'2026-11-01', company:'บริษัท ทดสอบ ' + no + ' จำกัด', bill:'B-' + no,
    inspect, committee:['', '', ''], skip:{}, skipId:{}, done:true, total, items:['TESTDRUG ' + no], issued:{ no:rNo, r:'รย', at:'2026-11-10T00:00:00.000Z', by:'' } });
  seed.ry = {
    P1:rec('P1', '0101/2569', '0040/2570', '2026-11-05', 12000),               /* ซอยบิล งวด 1 */
    P2:rec('P2', '0102/2569', '0040/2570', '2026-12-05', 12000),               /* ซอยบิล งวด 2 (ขย. เดียวกัน) */
    P3:rec('P3', '0103/2569', '0041/2570', '2026-12-06', 4999.99),             /* ต่ำกว่า 5,000 */
    P4:rec('P4', '0007/2569', '0003/2570', '2026-12-07', 25000, 'non')         /* รยว. */
  };
  seed.ry.P5 = Object.assign(rec('P5', '0104/2569', '0042/2570', '2026-12-08', 9000), { done:false });   /* ยังไม่ออก รย. */
  I.set('memoSet', seed);
  const $ = id => d.getElementById(id);
  const fire = (el, type) => el.dispatchEvent(new w.Event(type, { bubbles:true }));
  d.querySelector('#side-nav [data-go="egp"]').click();
  ok($('egp-panel').classList.contains('view-on'), 'menu "เลข e-GP / GFMIS" opens its own page');
  const listNos = () => [...$('egp-list').querySelectorAll('[data-egp]')].map(b => b.getAttribute('data-egp')).join();
  ok(listNos() === 'P4,P3,P2,P1', 'only issued รย. / รยว., newest inspection first (' + listNos() + ')');
  const rowOf = no => $('egp-list').querySelector('[data-egp="' + no + '"]').closest('tr');
  ok(/ไม่ต้องลง/.test(rowOf('P3').textContent), 'under 5,000 baht: no numbers needed');
  ok(/ยังไม่ลง/.test(rowOf('P1').textContent) && /รยว\.0007\/2569/.test(rowOf('P4').textContent), 'status "ยังไม่ลง" · รยว. labelled as รยว.');

  /* type into P1 */
  $('egp-list').querySelector('[data-egp="P1"]').click();
  const f = k => $('egp-edit').querySelector('[data-eg="' + k + '"]');
  ok(!!f('proj') && !!f('gfIn') && !!f('d14') && f('d14').type === 'date', '7 number boxes and 3 date boxes');
  f('proj').value = ' 6911 0000001 '; fire(f('proj'), 'input');
  ok(I.get('memoSet').ry.P1.egp.proj === '69110000001', 'saved at once, spaces removed');
  ok(!!I.get('memoSet').ry.P1.egp.at, 'edit time kept with the numbers');

  /* paste a copied 2-column table (label \t value), one label without a value */
  const paste = (el, text) => { const e = new w.Event('paste', { bubbles:true, cancelable:true }); e.clipboardData = { getData:() => text }; el.dispatchEvent(e); return e.defaultPrevented; };
  const table = ['เลขที่โครงการ\t69110000001', 'เลขคุมสัญญา\t691200000001', 'เลขคุมส่งมอบ\t 6912d100000001', 'เลขคุมตรวจรับ\t6912A100000001',
    'เลขคุมเบิกจ่ายเงิน\t6912F100000001', 'เลข GF\t4100000001', 'เลขตรวจรับ GF'].join('\r\n');
  ok(paste(f('proj'), table), 'pasting a whole table is taken over by the page');
  let e1 = I.get('memoSet').ry.P1.egp;
  ok(e1.contract === '691200000001' && e1.deliver === '6912D100000001' && e1.gf === '4100000001' && !e1.gfIn, 'each value goes to its labelled box (upper case), empty label skipped');
  ok(/ลงแล้ว 6\/7/.test(rowOf('P1').textContent), 'list shows 6 of 7');
  ok(paste(f('gf'), '4100000001\n6100000001'), 'pasting a plain column fills from the box pasted into');
  ok(I.get('memoSet').ry.P1.egp.gfIn === '6100000001' && /ครบ/.test(rowOf('P1').textContent), 'all 7 → "ครบ"');
  ok(!paste(f('pay'), '6912F100000009'), 'a single number pastes normally');

  /* installment: P2 has the same ขย. → copy project / contract only; GF is a new sub-PO each delivery (his answer 23 Dec 69, Q&A 2.80) */
  $('egp-list').querySelector('[data-egp="P2"]').click();
  const cp = $('egp-edit').querySelector('[data-egcopy]');
  ok(!!cp && cp.getAttribute('data-egcopy') === 'P1', 'second installment offers the numbers of the first (same ขย.)');
  cp.click();
  const e2 = I.get('memoSet').ry.P2.egp;
  ok(e2.proj === '69110000001' && e2.contract === '691200000001' && !e2.gf && !e2.deliver && !e2.insp && !e2.pay && !e2.gfIn, 'copies only project / contract (GF stays empty)');
  ok(!/เลข GF/.test(cp.textContent), 'copy button does not mention GF');
  ok(!$('egp-edit').querySelector('[data-egcopy]'), 'copy button gone once filled');

  /* under 5,000 can still be marked as needing numbers */
  $('egp-list').querySelector('[data-egp="P3"]').click();
  const need = $('egp-edit').querySelector('[data-egneed]');
  ok(!!need, 'under 5,000: "ต้องลงเลข" box shown');
  need.checked = true; fire(need, 'change');
  ok(/ยังไม่ลง/.test(rowOf('P3').textContent), 'ticked → counted as needing numbers');

  /* filter + search */
  const only = $('egp-only'); only.checked = true; fire(only, 'change');
  ok(listNos() === 'P4,P3,P2', 'unfinished only: ' + listNos());
  only.checked = false; fire(only, 'change');
  const q = $('egp-q'); q.value = '4100000001'; fire(q, 'input');
  ok(listNos() === 'P1', 'search by GF number (GF is per installment, so only P1 has it): ' + listNos());
  q.value = 'ขย.0040'; fire(q, 'input');
  ok(listNos() === 'P2,P1', 'search by ขย. number');
  q.value = ''; fire(q, 'input');

  /* re-exporting the รย. (stale copy on screen) keeps the numbers */
  const stale = JSON.parse(JSON.stringify(I.get('memoSet').ry.P1)); delete stale.egp; stale.bill = 'B-P1-new';
  I.get('ryStore')(stale);
  ok(I.get('memoSet').ry.P1.bill === 'B-P1-new' && I.get('memoSet').ry.P1.egp.gfIn === '6100000001', 'รย. saved again: numbers kept');

  /* print: selected boxes, one per sheet, page body hidden while printing */
  const tick = no => { const c = $('egp-list').querySelector('[data-egs="' + no + '"]'); c.checked = true; fire(c, 'change'); };
  tick('P1'); tick('P2');
  ok(!$('egp-print-sel').disabled && /2 ใบ/.test($('egp-print-sel').textContent), 'print button counts the ticked');
  $('egp-print-sel').click();
  const sheets = [...d.querySelectorAll('#egp-print .egp-sheet')];
  ok(printed === 1 && classAtPrint, 'browser print called with the print-only class on');
  ok(sheets.length === 2 && sheets[0].querySelectorAll('tr').length === 7, 'one box per sheet, 7 rows');
  ok(/^เลขที่โครงการ69110000001/.test(sheets[0].querySelector('tr').textContent) && /เลขตรวจรับ GF6100000001/.test(sheets[0].textContent), 'box rows = label + number, oldest first (P1)');
  ok(d.getElementById('egp-print').parentNode === d.body, 'print box is a direct child of body (only it prints)');
  const css = [...d.querySelectorAll('style')].map(x => x.textContent).join('\n');
  ok(/@page\{\s*size:A4;\s*margin:0;\s*\}/.test(css) && /#egp-print table\{[^}]*left:15mm;\s*bottom:15mm;/.test(css), 'page margin 0 (no browser date / URL on the back of the รย.), box still 15 mm from the bottom-left corner');
  await new Promise(r => setTimeout(r, 1100));
  ok(!d.body.classList.contains('egp-printing'), 'print class removed afterwards');

  /* two devices: the Sheet has a newer รย. (creditor report added elsewhere) while this device typed numbers */
  const SH = I.get('SH');
  SH.meta = I.get('shMetaSeed')();
  const mine = I.get('memoSet').ry.P2, sig = I.get('shSig');
  SH.meta.revs['ry|P2'] = { rev:3, sig:sig(Object.assign({}, mine, { egp:undefined })) };
  const srvData = JSON.parse(JSON.stringify(mine)); delete srvData.egp; srvData.cr = { no:'0050/2569', doc:'9', date:'2026-12-10' };
  I.get('shApply')({ records:[{ kind:'ry', id:'P2', rev:4, data:srvData }], counters:{} }, false);
  let m2 = I.get('memoSet').ry.P2;
  ok(m2.cr && m2.cr.no === '0050/2569' && m2.egp && m2.egp.proj === '69110000001', 'other device added the creditor report: kept, and this device’s numbers kept');
  ok(SH.meta.revs['ry|P2'].rev === 4 && SH.meta.revs['ry|P2'].sig !== sig(m2), 'merged record differs from the Sheet → goes up on the next push');
  const newer = JSON.parse(JSON.stringify(m2)); newer.egp = Object.assign({}, newer.egp, { pay:'6912F100000077', at:'2099-01-01T00:00:00.000Z', by:'อีกเครื่อง' });
  I.get('shApply')({ records:[{ kind:'ry', id:'P2', rev:5, data:newer }], counters:{} }, false);
  m2 = I.get('memoSet').ry.P2;
  ok(m2.egp.pay === '6912F100000077', 'numbers typed later on another device win');

  ok(page.errors.length === 0, 'no script errors' + (page.errors.length ? ': ' + page.errors.join(' | ').slice(0, 300) : ''));
  console.log(fails ? 'FAILED ' + fails + ' of ' + (passes + fails) + ' checks' : 'passed all ' + passes + ' checks');
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
