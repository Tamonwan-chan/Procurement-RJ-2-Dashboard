/* Register export (#76, question 95 / Q&A 2.83): one row per ภย. / ภว., columns A–AN in the order of the hospital's
   spending register, ขย. and ย. in separate columns, GF number in the PO columns; dates carry the พ.ศ. year and
   numbers are real numbers, as in the register's own pharmacy rows. Made-up quotes, deliveries and numbers only.
   Run: node reg-test.js */
const REPO = require('path').resolve(__dirname, '..');
const h = require(REPO + '/tests/harness');
const ExcelJS = require('exceljs');
let fails = 0, passes = 0;
const ok = (c, m) => { console.log((c ? '  ✓ ' : '  ✗ ') + m); if(c) passes++; else fails++; };
const until = async (f, ms) => { for(let t = 0; t < (ms || 8000); t += 20){ if(f()) return true; await new Promise(r => setTimeout(r, 20)); } return false; };
(async () => {
  const page = await h.load({ inside:true }), I = page.inside, w = page.window, d = page.document, $ = id => d.getElementById(id);
  w.HTMLElement.prototype.scrollIntoView = function(){};
  w.ExcelJS = ExcelJS;
  const files = []; I.set('saveBlob', (blob, name) => files.push({ blob, name }));
  const at = '2026-11-10T00:00:00.000Z';
  const line = (id, name, qty, price) => ({ id, name, qty, price, unit:'กล่อง' });
  const quote = (no, series, company, memo, extra) => Object.assign({ no, series, company, date:'2026-11-01',
    lines:memo.lines.map(l => ({ id:l.id, name:l.name, qty:l.qty, price:l.price })), memo:Object.assign({ layout:'other', auto:{} }, memo) }, extra || {});
  I.set('quoteHist', { slot:'_quotes', next:{}, docs:[
    /* everything done: ภย. → ขย. → ย. → รย. → GF → creditor report */
    quote('W001-70', 'W', 'บริษัท ทดสอบ หนึ่ง จำกัด', { kind:'drug', pNo:'0601/2569', pDate:'2026-10-20', kNo:'0003/2570', kDate:'2026-11-09', yDate:'2026-11-10',
      lines:[line('A1', 'DRUG A 10 MG', 100, 50), line('A2', 'DRUG B 20 MG', 10, 100.5)], issued:{ p:{ no:'0601/2569', at }, k:{ no:'0003/2570', at }, y:{ no:'0003/2570', at } } }),
    /* only the ภย. is out; the ขย. number is one the program filled in by itself */
    quote('W002-70', 'W', 'บริษัท ทดสอบ สอง จำกัด', { kind:'drug', pNo:'0602/2569', pDate:'2026-10-21', kNo:'0099/2570', kDate:'', auto:{ k:true },
      lines:[line('B1', 'DRUG C (BRAND)', 120, 20)], issued:{ p:{ no:'0602/2569', at } } }),
    /* non-drug: ภว. / ขว., ย. not out yet */
    quote('WM001-70', 'WM', 'บริษัท ทดสอบ สาม จำกัด', { kind:'non', pNo:'0101/2569', pDate:'2026-10-22', kNo:'0003/2570', kDate:'2026-11-12', yDate:'2026-11-20',
      lines:[line('C1', 'KNEE SUPPORT', 8, 500)], issued:{ p:{ no:'0101/2569', at }, k:{ no:'0003/2570', at } } }),
    /* installments: two deliveries of one ย. */
    quote('W003-70', 'W', 'บริษัท ทดสอบ สี่ จำกัด', { kind:'drug', pNo:'0603/2569', pDate:'2026-11-02', kNo:'0030/2570', kDate:'2026-11-13', yDate:'2026-11-19', inst:true, calls:[{ qty:{ D1:10 } }, { qty:{ D1:10 } }],
      lines:[line('D1', 'DRUG D', 40, 1000)], issued:{ p:{ no:'0603/2569', at }, k:{ no:'0030/2570', at }, y:{ no:'0030/2570', at } } }),
    /* no ภย. issued (number only filled in by the program) → not a row */
    quote('W004-70', 'W', 'บริษัท ทดสอบ ห้า จำกัด', { kind:'drug', pNo:'0604/2569', pDate:'2026-11-03', auto:{ p:true, k:true }, lines:[line('E1', 'DRUG E', 1, 1)] }),
    /* last fiscal year */
    quote('W090-69', 'W', 'บริษัท ทดสอบ หก จำกัด', { kind:'drug', pNo:'0500/2569', pDate:'2026-09-15', lines:[line('F1', 'DRUG F', 1, 9000)], issued:{ p:{ no:'0500/2569', at } } })
  ] });
  const ry = (no, rNo, kNo, total, egp, cr, kind) => ({ no, kind:kind || 'drug', rNo, kNo, company:'x', bill:'B', inspect:'2026-12-01', committee:['', '', ''], skip:{}, skipId:{}, done:true, total, items:['X'], egp, cr, issued:{ no:rNo, r:'รย', at } });
  const seed = I.get('memoSeed')();
  seed.ry = {
    P1:ry('P1', '1391/2569', '0003/2570', 6005, { gf:'4100000001', gfIn:'6100000001' }, { no:'0091/2569', doc:'70', date:'2026-12-05', fund:'keep' }),
    P2:ry('P2', '1401/2569', '0030.1/2570', 10000, { gf:'4100000002', gfIn:'6100000002' }),
    P3:ry('P3', '1402/2569', '0030.2/2570', 10000, { gf:'4100000003' }),
    P4:Object.assign(ry('P4', '1403/2569', '0003/2570', 99, { gf:'4100000009' }), { done:false })   /* รย. not issued: ignored */
  };
  seed.ry.P1.company = 'บริษัท ทดสอบ หนึ่ง จำกัด'; seed.ry.P2.company = seed.ry.P3.company = 'บริษัท ทดสอบ สี่ จำกัด';
  seed.ry.P5 = ry('P5', '1404/2569', '0003/2570', 777, { gf:'4100000005' });   /* another company's รย. citing ขย.0003 by mistake: not on that row (#84) */
  I.set('memoSet', seed);
  I.set('todayIso', () => '2026-12-24');

  d.querySelector('#side-nav [data-go="reg"]').click();
  ok($('reg-panel').classList.contains('view-on'), 'menu "ทะเบียนคุมใช้จ่าย" opens its own page');
  ok($('reg-from').value === '2026-10-01', 'starts at the first day of this fiscal year: ' + $('reg-from').value);
  const shown = () => [...$('reg-list').querySelectorAll('[data-regs]')].map(x => x.closest('tr').querySelector('b').textContent);
  ok(shown().join() === 'ภย.0601/2569,ภย.0602/2569,ภว.0101/2569,ภย.0603/2569', 'one row per issued ภย. / ภว., oldest first: ' + shown().join());
  const fire = (el, type) => el.dispatchEvent(new w.Event(type, { bubbles:true }));

  const exp = async () => { const n = files.length; $('reg-export').click(); if(!await until(() => files.length > n)) throw new Error('no file: ' + $('reg-note').textContent);
    const f = files[files.length - 1], wb = new ExcelJS.Workbook(); await wb.xlsx.load(await new Promise((res, rej) => { const r = new w.FileReader(); r.onload = () => res(Buffer.from(new Uint8Array(r.result))); r.onerror = rej; r.readAsArrayBuffer(f.blob); })); return { name:f.name, ws:wb.worksheets[0] }; };
  const { ws, name } = await exp();
  const v = a => ws.getCell(a).value, iso = a => v(a) instanceof Date ? v(a).toISOString().slice(0, 10) : v(a);
  ok(/^ทะเบียนคุมใช้จ่าย.*\.xlsx$/.test(name), 'file name: ' + name);
  const head = c => String(v(c + '2') || '').replace(/\s+/g, ' ').trim();
  ok(['F:บันทึกที่', 'G:วันที่บันทึก', 'J:วงเงิน อนุมัติหลักการครั้งนี้', 'Q:วันที่รับบันทึก', 'T:เลขขออนุมัติ', 'V:สัญญา/ใบสั่ง', 'X:เลขที่ PO ระบบ New GFMIS', 'Y:เลขตรวจรับวัสดุ', 'Z:เลขตรวจรับ คลัง - ครุภัณฑ์', 'AC:วันที่ส่ง', 'AF:สัญญา/ใบสั่งเช่า', 'AG:เลขที่ PO ในระบบ New GFMIS', 'AK:วันที่ส่ง', 'AN:เลขที่ เอกสารการเงิน']
    .every(x => { const p = x.indexOf(':'), good = head(x.slice(0, p)) === x.slice(p + 1); if(!good) console.log('    ', x, '≠', head(x.slice(0, p))); return good; }), 'headers sit in the same column letters as the register');
  ok(ws.actualRowCount === 6 && !v('F7'), 'header rows 1–2, then one row each (4 rows)');

  ok(v('F3') === 'ภย.0601/2569' && v('T3') === 'ขย.0003/2570' && v('V3') === 'ย.0003/2570' && v('AF3') === 'ย.0003/2570', 'ภย. / ขย. / ย. each in its own column');
  ok(v('B3') === 'ค่าวัสดุ' && v('C3') === 'วัสดุเวชภัณฑ์ เภสัช' && v('D3') === 'แพทย์' && v('E3') === 'เภสัช', 'category columns as in the register');
  ok(v('H3') === 'ขอซื้อวัสดุเวชภัณฑ์ (เภสัช) จำนวน 2 รายการ' && v('H4') === 'ขอซื้อวัสดุเวชภัณฑ์ (เภสัช) DRUG C (BRAND) จำนวน 120 กล่อง', 'รายการ: count, or the name and quantity of a single item');
  ok(iso('G3') === '2569-10-20' && iso('U3') === '2569-11-09' && iso('W3') === '2569-11-10' && iso('AH3') === '2569-11-10', 'dates are real dates with the พ.ศ. year');
  ok(v('J3') === 6005 && v('R3') === 6005 && v('AI3') === 6005 && v('AA3') === 6005, 'amounts are numbers');
  ok(v('S3') === 'บริษัท ทดสอบ หนึ่ง จำกัด' && v('Y3') === 'รย.1391/2569', 'company and inspection number');
  ok(v('X3') === 4100000001 && v('AG3') === 4100000001 && v('Z3') === 6100000001, 'GF numbers as numbers in both PO columns');
  ok(v('AB3') === 'ส่งการเงิน' && v('AJ3') === 'ส่งการเงิน' && iso('AC3') === '2569-12-05' && iso('AK3') === '2569-12-05', 'in a creditor report → ส่งการเงิน with the report date');
  ok(['A', 'I', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'AD', 'AE', 'AL', 'AM', 'AN'].every(c => v(c + '3') == null), 'columns the program does not know stay empty');
  ok(v('F4') === 'ภย.0602/2569' && v('J4') === 2400 && ['Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'AA', 'AB', 'AF', 'AI'].every(c => v(c + '4') == null), 'only the ภย. is out → purchasing part empty (a number filled in by the program does not count)');
  ok(v('F5') === 'ภว.0101/2569' && v('C5') === 'วัสดุเวชภัณฑ์ไม่ใช่ยา' && v('H5') === 'ขอซื้อวัสดุเวชภัณฑ์ไม่ใช่ยา KNEE SUPPORT จำนวน 8 กล่อง', 'non-drug wording');
  ok(v('T5') === 'ขว.0003/2570' && v('V5') == null && v('W5') == null && v('Y5') == null, 'ยว. not issued → empty, and the รย. of ขย. with the same number is not mixed in');
  ok(v('F6') === 'ภย.0603/2569' && v('V6') === 'ย.0030/2570' && v('X6') === '4100000002\n4100000003' && v('Y6') === 'รย.1401/2569\nรย.1402/2569' && v('Z6') === 6100000002 && v('AA6') === 20000 && v('R6') === 40000,
    'installments: one row, numbers of every delivery in one cell, received amount summed');
  ok(v('AB6') == null, 'not in a creditor report yet → status empty');

  /* filters and ticks */
  $('reg-stage').value = 'gf'; fire($('reg-stage'), 'change');
  ok(shown().join() === 'ภย.0601/2569,ภย.0603/2569', 'filter: only rows that have a GF number');
  $('reg-stage').value = 'y'; fire($('reg-stage'), 'change');
  ok(shown().join() === 'ภย.0601/2569,ภย.0603/2569', 'filter: only rows whose ย. is issued');
  $('reg-stage').value = 'all'; fire($('reg-stage'), 'change');
  $('reg-from').value = '2026-09-01'; fire($('reg-from'), 'change');
  ok(shown()[0] === 'ภย.0500/2569', 'an earlier start date brings back older ภย.');
  $('reg-to').value = '2026-10-21'; fire($('reg-to'), 'change');
  ok(shown().join() === 'ภย.0500/2569,ภย.0601/2569,ภย.0602/2569', 'end date included');
  $('reg-list').querySelectorAll('[data-regs]')[2].click();
  ok(/1 แถวที่ติ๊ก/.test($('reg-export').textContent), 'button says how many rows: ' + $('reg-export').textContent);
  const one = await exp();
  ok(one.ws.getCell('F3').value === 'ภย.0602/2569' && !one.ws.getCell('F4').value, 'ticked rows only');
  ok(I.get('regDate')('2028-02-29') === '29/2/2571', '29 Feb has no date in the พ.ศ. year → written as text');
  I.set('quoteHist', { slot:'_quotes', next:{}, docs:[] }); I.get('regRender')();
  ok($('reg-export').disabled && /ยังไม่มี/.test($('reg-list').textContent), 'nothing to export → button off');
  ok(!page.errors.length, 'no script errors' + (page.errors.length ? ': ' + page.errors.join(' | ') : ''));
  console.log((fails ? 'FAILED ' + fails + ' of ' : 'passed all ') + (passes + fails) + ' checks');
  page.close(); process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e && e.stack || e); process.exit(1); });
