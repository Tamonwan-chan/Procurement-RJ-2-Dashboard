/* PO_inven dropped again: only the dates in the new file are replaced (#87, Q&A 2.97). Made-up data.
   A file exported from mid-month used to wipe the earlier receipts of that month, so issued รย. vanished from the รย. page.
   Run: node po-merge-test.js */
const h = require('./harness'), XLSX = require('xlsx'), fs = require('fs'), os = require('os'), path = require('path');
let passes = 0, fails = 0; const ok = (c, m) => { console.log((c ? '  ✓ ' : '  ✗ ') + m); if(c) passes++; else fails++; };
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'rjpo-'));
const HEAD = ['minpdate', 'meditem', 'rcvqty', 'minpunitcost', 'unitcost', 'medname', 'company_dspname', 'note', 'name', 'packqty', 'invno', 'minpno', 'minptype'];
let n = 0;
const file = rows => { const wb = XLSX.utils.book_new(), d = path.join(dir, String(++n)); fs.mkdirSync(d);
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([HEAD].concat(rows.map(r => [r[0], '1000001', 1, r[2], r[2], 'DEMODRUG ' + r[1], 'บริษัท ทดสอบ จำกัด', '', 'BOX', 1, 'INV-' + r[1], r[1], '101']))), 'Sheet1');
  const p = path.join(d, 'PO_Inventory.xlsx'); XLSX.writeFile(wb, p); return p; };
(async () => {
  const page = await h.load({ inside:true }), I = page.inside, d = page.document;
  const nos = () => I.get('state').lookups.po.map(r => r.no).sort().join(), val = no => I.get('state').lookups.po.filter(r => r.no === no).map(r => r.value).join();
  await page.drop([file([['2026-11-20', 'R1', 10], ['2026-12-04', 'R2', 20], ['2026-12-18', 'R3', 30], ['2026-12-19', 'R4', 40], ['2026-12-15', 'R5', 50]])]);
  ok(nos() === 'R1,R2,R3,R4,R5', 'first file: every receipt (' + nos() + ')');
  /* 16–30 Dec: R3 has a new price, R4 was cancelled in HIS, R5 moved to 22 Dec */
  await page.drop([file([['2026-12-16', 'R6', 60], ['2026-12-18', 'R3', 33], ['2026-12-22', 'R5', 50], ['2026-12-30', 'R7', 70]])]);
  ok(/R2/.test(nos()), 'file from mid-month: the receipt of 4 Dec stays (' + nos() + ')');
  ok(val('R3') === '33' && !/R4/.test(nos()), 'inside the file\'s dates the new file wins: price updated, cancelled receipt gone');
  ok(val('R5') === '50', 'receipt whose date moved into the file is not counted twice (' + val('R5') + ')');
  const ms = I.get('memoSeed')(); ms.ry = { R2:{ no:'R2', kind:'drug', rNo:'0917/2569', kNo:'0028/2570', company:'บริษัท ทดสอบ จำกัด', inspect:'2026-12-04', committee:['', '', ''], skip:{}, skipId:{}, done:true } };
  I.set('memoSet', ms); I.get('ryState').open = true; I.get('ryState').q = '0917'; I.get('renderRy')();
  ok(/รย\.0917\/2569/.test(d.getElementById('ry-list').textContent), 'issued รย. of early December is found on the รย. page');
  await page.drop([file([['2026-12-01', 'R8', 80], ['2026-12-04', 'R2', 22], ['2026-12-10', 'R9', 90]])]);
  ok(/R6/.test(nos()) && /R7/.test(nos()) && val('R2') === '22' && /R8/.test(nos()), 'file that ends mid-month keeps the later receipts (' + nos() + ')');
  await page.drop([file([['2026-12-01', 'R8', 81], ['2026-12-31', 'RA', 5]])]);
  ok(nos() === 'R1,R8,RA', 'whole-month file still replaces the whole month, other months stay (' + nos() + ')');
  ok(!page.errors || !page.errors.length, 'no script errors');
  console.log(fails ? 'FAILED ' + fails + ' of ' + (passes + fails) + ' checks' : 'passed all ' + passes + ' checks'); process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
