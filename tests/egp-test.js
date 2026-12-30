/* เลข e-GP / GFMIS (#71): list of issued รย., status, typing, pasting a copied table, copy from the earlier installment,
   under 5,000 = no numbers, re-export keeps the numbers, two devices editing the same รย. (merge in shApply), print box;
   step 1 (Q&A 2.82): project number entered against the exported ขย. / ย. and inherited by its รย. / รยว.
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
  seed.ry.P1.company = seed.ry.P2.company = 'บริษัท ทดสอบ ซอยบิล จำกัด';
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

  /* installment: P2 has the same ขย. → project, contract and GF stay the same, the other four change every time (his answer 24 Dec 69, Q&A 2.85) */
  $('egp-list').querySelector('[data-egp="P2"]').click();
  const cp = $('egp-edit').querySelector('[data-egcopy]');
  ok(!!cp && cp.getAttribute('data-egcopy') === 'P1', 'second installment offers the numbers of the first (same ขย.)');
  ok(/เลขที่โครงการ \/ เลขคุมสัญญา \/ เลข GF จาก/.test(cp.textContent) && !/ส่งมอบ|เบิกจ่าย|เลขตรวจรับ GF/.test(cp.textContent), 'copy button names the numbers it fills');
  cp.click();
  const e2 = I.get('memoSet').ry.P2.egp;
  ok(e2.proj === '69110000001' && e2.contract === '691200000001' && e2.gf === '4100000001', 'copies project / contract / GF');
  ok(!e2.deliver && !e2.insp && !e2.pay && !e2.gfIn, 'delivery, inspection, payment and GF receipt numbers stay empty');
  ok(!$('egp-edit').querySelector('[data-egcopy]'), 'copy button gone once filled');
  /* third installment newer than one with only a project number: the fuller installment is offered, a number already typed is kept */
  const ry3 = I.get('memoSet').ry;
  ry3.P6 = rec('P6', '0105/2569', '0040/2570', '2026-12-20', 12000); ry3.P6.egp = { gf:'4100000099' };
  ry3.P7 = rec('P7', '0106/2569', '0040/2570', '2026-12-19', 12000); ry3.P7.egp = { proj:'69110000001' };
  ry3.P6.company = ry3.P7.company = ry3.P1.company;
  I.get('egpListRender')(); $('egp-list').querySelector('[data-egp="P6"]').click();
  const cp6 = $('egp-edit').querySelector('[data-egcopy]');
  ok(!!cp6 && cp6.getAttribute('data-egcopy') === 'P2' && !/เลข GF/.test(cp6.textContent), 'skips an installment with fewer numbers, names only the empty ones');
  cp6.click();
  ok(ry3.P6.egp.gf === '4100000099' && ry3.P6.egp.contract === '691200000001', 'a number already typed is not overwritten');
  delete ry3.P6; delete ry3.P7; I.get('egpListRender')();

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
  ok(listNos() === 'P2,P1', 'search by GF number (same GF number on every installment: P1 and P2): ' + listNos());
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

  /* step 1 (his workflow 23 Dec 69, Q&A 2.82): the project number comes after ขย. / ย., before the รย.; kept with the quote, inherited by every รย. of that ย. */
  const qdoc = (no, series, kNo, at, qty, price, egp, opt) => Object.assign({ no, series, company:'บริษัท ทดสอบ ' + no + ' จำกัด', date:'2026-11-01', lines:[{ id:'X' + no, name:'TESTITEM ' + no, qty, price }],
    memo:{ kind:series === 'WM' ? 'non' : 'drug', kNo, kDate:'2026-11-02', yDate:'2026-11-03', auto:{ p:false, k:false }, issued:kNo && at ? { k:{ no:kNo, at } } : {} } }, egp ? { egp } : {}, opt || {});
  I.set('quoteHist', { slot:'_quotes', next:{}, docs:[
    qdoc('W043-70', 'W', '0043/2570', '2026-11-04T00:00:00.000Z', 100, 300),
    qdoc('W044-70', 'W', '0044/2570', '2026-11-05T00:00:00.000Z', 1, 4000),
    qdoc('W045-70', 'W', '0045/2570', '', 100, 300),
    qdoc('WM046-70', 'WM', '0043/2570', '2026-11-06T00:00:00.000Z', 100, 300, { proj:'69110000046', at:'2026-11-07T00:00:00.000Z' }) ] });
  const ms = I.get('memoSet');
  ms.ry.P6 = rec('P6', '0106/2569', '0043.1/2570', '2026-12-09', 15000);            /* installment 1 of ย.0043 */
  ms.ry.P7 = rec('P7', '0008/2569', '0043/2570', '2026-12-10', 15000, 'non');       /* รยว. of ยว.0043 (same number, other series) */
  ms.ry.P6.company = 'บริษัท ทดสอบ W043-70 จำกัด'; ms.ry.P7.company = 'บริษัท ทดสอบ WM046-70 จำกัด';
  ms.ry.P8 = rec('P8', '0107/2569', '0043/2570', '2026-11-01', 15000);              /* another company whose รย. cites ขย.0043 by mistake (#84) */
  $('egp-mode').querySelector('[data-egmode="k"]').click();
  const kNos = () => [...$('egp-list').querySelectorAll('[data-egq]')].map(b => b.getAttribute('data-egq')).join();
  ok(kNos() === 'WM046-70,W044-70,W043-70', 'step 1 lists only exported ขย. / ย., newest first (' + kNos() + ')');
  ok($('egp-print-sel').style.display === 'none' && $('egp-mode').querySelector('[data-egmode="k"]').className === 'btn-solid', 'step 1 on: its button lit, print button hidden');
  const kRow = key => $('egp-list').querySelector('[data-egq="' + key + '"]').closest('tr');
  ok(/ไม่ต้องลง/.test(kRow('W044-70').textContent), 'under 5,000: no project number needed');
  ok(/ยังไม่ลง/.test(kRow('W043-70').textContent) && /ขย\.0043\/2570/.test(kRow('W043-70').textContent) && /ย\.0043\/2570/.test(kRow('W043-70').textContent) && /รย\.0106\/2569/.test(kRow('W043-70').textContent),
    'row: status, ขย. and ย. number, รย. already inspected against it');
  ok(!/รย\.0107/.test(kRow('W043-70').textContent), 'รย. of another company citing the same ขย. number is not listed under it (#84)');
  ok(/ยว\.0043\/2570/.test(kRow('WM046-70').textContent) && /รยว\.0008\/2569/.test(kRow('WM046-70').textContent) && !/รย\.0106/.test(kRow('WM046-70').textContent), 'ยว. matched to its own รยว. only');
  $('egp-list').querySelector('[data-egq="W043-70"]').click();
  const fk = k => $('egp-edit').querySelector('[data-egk="' + k + '"]');
  ok(!!fk('proj') && fk('d14').type === 'date' && !$('egp-edit').querySelector('[data-eg]'), 'step 1 asks only the project number and the step 1–4 date');
  fk('proj').value = ' 6911 9999999 '; fire(fk('proj'), 'input'); fk('d14').value = '2026-11-08'; fire(fk('d14'), 'input');
  const q43 = () => I.get('qFind')('W043-70');
  ok(q43().egp.proj === '69119999999' && q43().egp.d14 === '2026-11-08' && !!q43().egp.at && !q43().memo.egp, 'kept with the quote (not inside the memo), spaces removed, edit time');
  ok(/มีเลขที่โครงการ/.test(kRow('W043-70').textContent) && /69119999999/.test(kRow('W043-70').textContent), 'list shows the number');
  ok(paste(fk('proj'), ['เลขที่โครงการ\t69118888888', 'เลขคุมสัญญา\t691200000009'].join('\n')) && q43().egp.proj === '69118888888', 'pasting the copied table takes the project number line');
  fk('proj').value = '69119999999'; fire(fk('proj'), 'input');
  only.checked = true; fire(only, 'change');
  ok(kNos() === '', 'unfinished only: none left in step 1 (' + kNos() + ')');
  only.checked = false; fire(only, 'change');
  q.value = 'ย.0043'; fire(q, 'input'); ok(kNos() === 'W043-70', 'search by ย. number: ' + kNos());
  q.value = '69110000046'; fire(q, 'input'); ok(kNos() === 'WM046-70', 'search by project number: ' + kNos());
  q.value = ''; fire(q, 'input');

  /* step 2: the รย. of that ย. shows the project number without typing it again */
  $('egp-mode').querySelector('[data-egmode="r"]').click();
  ok(/69119999999/.test(rowOf('P6').textContent) && /ลงแล้ว 2\/7/.test(rowOf('P6').textContent) === false && /ลงแล้ว 1\/7/.test(rowOf('P6').textContent), 'installment รย. (ย.0043.1) inherits the project number: 1 of 7');
  ok(/รย\.0107/.test(rowOf('P8').textContent) && !/69119999999/.test(rowOf('P8').textContent) && /ยังไม่ลง/.test(rowOf('P8').textContent), 'that รย. does not take the other company\'s project number (#84)');
  ok(/69110000046/.test(rowOf('P7').textContent) && !/69119999999/.test(rowOf('P7').textContent), 'รยว. takes the ยว. number, not the ย. of the same number');
  $('egp-list').querySelector('[data-egp="P6"]').click();
  ok(f('proj').value === '69119999999' && f('d14').value === '2026-11-08' && /มาจาก ขย\.0043\/2570/.test($('egp-edit').textContent), 'edit box shows the inherited number and says where it came from');
  f('contract').value = '691299999999'; fire(f('contract'), 'input');
  ok(ms.ry.P6.egp.contract === '691299999999' && !ms.ry.P6.egp.proj, 'numbers typed at the รย. stay with the รย.; the project number is not copied');
  $('egp-mode').querySelector('[data-egmode="k"]').click(); $('egp-list').querySelector('[data-egq="W043-70"]').click();
  fk('proj').value = '69117777777'; fire(fk('proj'), 'input');
  $('egp-mode').querySelector('[data-egmode="r"]').click();
  ok(/69117777777/.test(rowOf('P6').textContent), 'corrected in step 1 → every รย. of that ย. shows the new number');
  $('egp-list').querySelector('[data-egp="P6"]').click();
  f('proj').value = '69116666666'; fire(f('proj'), 'input');
  ok(ms.ry.P6.egp.proj === '69116666666' && /69116666666/.test(rowOf('P6').textContent) && q43().egp.proj === '69117777777', 'typed over at the รย.: that รย. only');
  f('proj').value = ''; fire(f('proj'), 'input');
  printed = 0; $('egp-edit').querySelector('[data-egprint]').click();
  ok(printed === 1 && /^เลขที่โครงการ69117777777/.test(d.querySelector('#egp-print .egp-sheet tr').textContent), 'print box carries the inherited project number');

  /* the number survives: memo page saving its copy, quote saved again, another device editing the same quote */
  I.get('memoOpen')('W043-70'); I.get('memoKeep')();
  ok(q43().egp && q43().egp.proj === '69117777777', 'memo page saving the memo keeps the project number');
  I.get('recordQuotes')([{ no:'W043-70', key:'W043-70', series:'W', company:'บริษัท ทดสอบ W043-70 จำกัด', items:[{ hospcode:'XW043-70' }], lines:[{ name:'TESTITEM W043-70', qty:120, price:300 }] }], 'x.xlsx');
  ok(q43().lines[0].qty === 120 && q43().egp && q43().egp.proj === '69117777777', 'quote reopened and saved again: project number kept');
  const mineQ = q43();
  SH.meta.revs['quote|W043-70'] = { rev:7, sig:sig(Object.assign({}, mineQ, { egp:undefined })) };
  const srvQ = JSON.parse(JSON.stringify(mineQ)); delete srvQ.egp; srvQ.memo.note = 'edited elsewhere';
  I.get('shApply')({ records:[{ kind:'quote', id:'W043-70', rev:8, data:srvQ }], counters:{} }, false);
  ok(q43().memo.note === 'edited elsewhere' && q43().egp && q43().egp.proj === '69117777777', 'other device edited the memo meanwhile: its edit kept, and this device’s project number kept');
  const newerQ = JSON.parse(JSON.stringify(q43())); newerQ.egp = { proj:'69115555555', at:'2099-01-01T00:00:00.000Z', by:'อีกเครื่อง' };
  I.get('shApply')({ records:[{ kind:'quote', id:'W043-70', rev:9, data:newerQ }], counters:{} }, false);
  ok(q43().egp.proj === '69115555555', 'project number typed later on another device wins');

  /* document search shows the project number under ขย. / ย. */
  d.querySelector('#side-nav [data-go="find"]').click();
  const fq = $('find-q'); fq.value = '69115555555'; fire(fq, 'input');
  const fr = [...$('find-table').querySelectorAll('tr')];
  ok(fr.length === 1 && /W043-70/.test(fr[0].textContent) && /โครงการ 69115555555/.test(fr[0].cells[2].textContent), 'document search: found by project number, shown under ขย. / ย.');

  ok(page.errors.length === 0, 'no script errors' + (page.errors.length ? ': ' + page.errors.join(' | ').slice(0, 300) : ''));
  console.log(fails ? 'FAILED ' + fails + ' of ' + (passes + fails) + ' checks' : 'passed all ' + passes + ' checks');
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
