/* Creditor report (#55) from made-up deliveries: tick boxes, number checks, the .xlsx cells, reprint, cancel.
   Run: node creditor-test.js  (needs exceljs, the same 4.4.0 the page loads from cdnjs) */
const REPO = require('path').resolve(__dirname, '..'), OUT = require('os').tmpdir();
const h = require(REPO + '/tests/harness');
const ExcelJS = require('exceljs');
const fs = require('fs');
let fails = 0; const ok = (c, m) => { console.log((c ? '  ✓ ' : '  ✗ ') + m); if(!c) fails++; };
(async () => {
  const page = await h.load({ inside:true }), I = page.inside, w = page.window, d = page.document;
  w.ExcelJS = ExcelJS;
  const saved = [];
  I.set('saveBlob', function(blob, name){ saved.push({ blob, name }); });
  const st = I.get('state'); st.lookups = st.lookups || {};
  st.lookups.reg = st.lookups.reg || {}; st.lookups.med = st.lookups.med || {};
  st.lookups.po = [
    { no:'P001', date:20261102, company:'บริษัท ทดสอบหนึ่ง จำกัด', inv:'INV-1', id:'X1', name:'DRUG ALPHA 10 MG', qty:10, value:1000 },
    { no:'P001', date:20261102, company:'บริษัท ทดสอบหนึ่ง จำกัด', inv:'INV-1', id:'X2', name:'DRUG BETA', qty:5, value:250.5 },
    { no:'P002', date:20261103, company:'บริษัท ทดสอบสอง จำกัด', inv:'INV-2', id:'X3', name:'DRUG GAMMA', qty:1, value:999 },
    { no:'P003', date:20261104, company:'บริษัท ทดสอบสาม จำกัด', inv:'INV-3', id:'X4', name:'GLOVE', qty:1, value:50 },
    { no:'P004', date:20261105, company:'บริษัท ทดสอบสี่ จำกัด', inv:'INV-4', id:'X5', name:'DRUG DELTA', qty:1, value:10 }
  ];
  const seed = I.get('memoSeed')();
  seed.people = [{ id:'s1', name:'นางสาวทดสอบ ผู้ส่ง', pos:'เภสัชกร', sign:'เภสัชกรชำนาญการ', roles:{ crSend:true } }];
  const rec = (no, rNo, kNo, kind) => ({ no, kind:kind || 'drug', rNo, rDate:'2026-11-10', kNo, kDate:'2026-11-01', company:'บริษัท ' + no, bill:'B-' + no, billDate:'', inspect:'2026-11-10', subj:'', cat:'', committee:['', '', ''], skip:{}, done:true });
  seed.ry = { P001:rec('P001', '0012/2569', '0030/2570'), P002:rec('P002', '0011/2569', '0031/2570'), P003:rec('P003', '0005/2569', '0002/2570', 'non') };
  seed.ry.P002.skip = {};
  I.set('memoSet', seed);
  const ryState = I.get('ryState'); ryState.open = true; I.get('renderRy')();
  const box = d.getElementById('ry-box');
  const boxes = [...box.querySelectorAll('[data-cr]')];
  ok(boxes.length === 4, 'tick box on every delivery row (' + boxes.length + ')');
  ok(boxes.filter(b => !b.disabled).length === 3, 'only deliveries with รย. issued are tickable');
  ok(box.querySelector('thead th').textContent === 'เจ้าหนี้' && box.querySelectorAll('thead th')[1].textContent === 'สถานะ', 'tick + status columns at the front');
  const tick = no => { const b = box.querySelector('[data-cr="' + no + '"]'); b.checked = true; b.dispatchEvent(new w.Event('change', { bubbles:true })); };
  tick('P001'); tick('P003'); tick('P002');
  ok(/แยกใบตามหมวดพัสดุ/.test(d.getElementById('cr-panel').textContent), 'mixing รย. and รยว. is refused');
  ok(/ติ๊กทั้ง รย\. 2 ใบ และ รยว\. 1 ใบ .* เอาติ๊กออก: รยว\.0005\/2569 \(บริษัท P003\)/.test(d.getElementById('cr-panel').textContent), 'refusal names the delivery to untick (the smaller kind)');
  const un = box.querySelector('[data-cr="P003"]'); un.checked = false; un.dispatchEvent(new w.Event('change', { bubbles:true }));
  /* search by รย. / ขย. number, with or without the dot (#61, 1 Dec 2026) */
  const rq = d.getElementById('ry-q'), srch = q => { rq.value = q; rq.dispatchEvent(new w.Event('input', { bubbles:true })); return [...d.getElementById('ry-list').querySelectorAll('[data-cr]')].map(b => b.getAttribute('data-cr')).sort().join(); };
  ok(srch('รย.0012') === 'P001' && srch('รย0012/2569') === 'P001' && srch('0011/2569') === 'P002', 'search by รย. number finds the delivery (#61)');
  ok(srch('ขย.0031') === 'P002' && srch('รยว.0005') === 'P003', 'search by ขย. number and รยว. number');
  srch('');
  /* "เฉพาะที่ติ๊กทำรายงานเจ้าหนี้" (พี่โอม 1 Dec 2026): only ticked rows; nothing ticked = everything */
  const rowsShown = () => [...d.getElementById('ry-list').querySelectorAll('[data-cr]')].map(b => b.getAttribute('data-cr')).sort().join();
  const all4 = rowsShown();
  const pk = d.getElementById('cr-picked'); pk.checked = true; pk.dispatchEvent(new w.Event('change', { bubbles:true }));
  ok(rowsShown() === 'P001,P002' && /\(2 ใบ\)/.test(d.getElementById('cr-picked-n').textContent), 'ticked-only filter shows the 2 ticked deliveries (' + rowsShown() + ')');
  const unt = no => { const b = d.querySelector('#ry-list [data-cr="' + no + '"]'); b.checked = false; b.dispatchEvent(new w.Event('change', { bubbles:true })); };
  unt('P001');
  ok(rowsShown() === 'P002', 'unticking a row drops it from the ticked-only list');
  unt('P002');
  ok(rowsShown() === all4 && all4.split(',').length === 4 && /ยังไม่ได้ติ๊ก/.test(d.getElementById('cr-picked-n').textContent), 'nothing ticked: every delivery shows again');
  pk.checked = false; pk.dispatchEvent(new w.Event('change', { bubbles:true }));
  tick('P001'); tick('P002');
  const panel = d.getElementById('cr-panel');
  ok(/เลขชุด ภ- ควรเป็นรูปแบบ/.test(panel.textContent), 'first report asks for the ภ- number');
  const cs = I.get('crState');
  cs.no = '0091/2569'; cs.doc = '25'; cs.date = '2026-11-19'; cs.noAuto = false;
  cs.fine.P001 = '120';
  I.get('crPanel')();
  const order = [...panel.querySelectorAll('tbody tr')].slice(0, 2).map(tr => tr.children[7].textContent);
  ok(order.join() === 'รย.0011/2569,รย.0012/2569', 'rows ordered by รย. number (' + order.join() + ')');
  panel.querySelector('[data-cact="export"]').click();
  for(let i = 0; i < 50 && !saved.length; i++) await new Promise(r => setTimeout(r, 50));
  ok(saved.length === 1, 'one file saved');
  ok(saved[0] && saved[0].name === 'รายงานเจ้าหนี้การค้า.การเงิน -19.11.69 (25ภ.91).xlsx', 'file name: ' + (saved[0] && saved[0].name));
  const buf = Buffer.from(await new Promise((res, rej) => { const fr = new w.FileReader(); fr.onload = () => res(fr.result); fr.onerror = rej; fr.readAsArrayBuffer(saved[0].blob); }));
  fs.writeFileSync(OUT + '/creditor-test.xlsx', buf);
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf); const ws = wb.worksheets[0];
  const v = a => { const x = ws.getCell(a).value; return x && x.formula ? '=' + x.formula : (x && x.toISOString) ? x.toISOString().slice(0, 10) : x; };
  ok(v('I1') === 'ภ-0091/2569' && v('H1') === 'เลขชุด :', 'number cell');
  ok(v('B1') === '2026-11-19', 'print date');
  ok(v('B5') === 'เงินบำรุง โรงพยาบาลราชวิถี 2 (รังสิต) หมวดค่าวัสดุ' && v('H5') === 'เงินบำรุงโรงพยาบาลราชวิถี 2 (รังสิต)', 'fund lines');
  ok(v('H6') === 'วัสดุยาและเวชภัณฑ์' && v('D8') === 'วัสดุยาและเวชภัณฑ์', 'หมวดพัสดุ');
  ok(v('B8') === 'ขย.0031/2570' && v('I8') === 'รย.0011/2569' && v('B9') === 'ขย.0030/2570', 'memo and inspection numbers');
  ok(v('G9') === 1250.5 && v('G8') === 999, 'amounts from รย. rows');
  ok(['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'].every(c => { const b = ws.getCell(c + '10').border || {}; return b.top && b.left && b.bottom && b.right; }), 'total row: borders on every column (#62)');
  ok(v('H9') === 120, 'fine typed before export');
  ok(v('F9') === 'DRUG ALPHA 10 MG, DRUG BETA', 'item names');
  ok(v('C10') === 2 && v('D10') === 'ใบ' && v('E10') === 'รวมทั้งสิ้น' && v('G10') === '=SUM(G8:G9)', 'total row');
  ok(v('B12') === 'ผู้ส่ง' && v('G12') === 'ผู้รับ' && v('C13') === '(นางสาวทดสอบ ผู้ส่ง)' && v('C14') === 'เภสัชกรชำนาญการ', 'signatures');
  ok(ws.pageSetup.orientation === 'landscape' && ws.pageSetup.paperSize === 9, 'A4 landscape');
  ok(ws.getCell('A7').font.name === 'TH SarabunPSK' && ws.getCell('A7').border.top.style === 'thin', 'font and borders');
  const ms = I.get('memoSet');
  ok(ms.ry.P001.cr && ms.ry.P001.cr.no === '0091/2569' && ms.ry.P002.cr.order === 0, 'report stored on both deliveries');
  ok(ms.next['ภ'] === '0092/2569', 'next ภ- number ' + ms.next['ภ']);
  ok(/รายงาน 25ภ\.91/.test(box.querySelector('[data-cr="P001"]').closest('tr').lastElementChild.textContent), 'report number at the end of the row');
  ok(box.querySelector('[data-cr="P001"]').disabled, 'reported delivery no longer tickable');
  tick('P003');
  ok(I.get('crState').no === '0092/2569' && I.get('crState').doc === '26', 'next report pre-filled 0092/2569 · 26');
  ok(/วัสดุเวชภัณฑ์ไม่ใช่ยา/.test(d.querySelector('[data-cf="cat"]').value), 'รยว. report gets the non-drug หมวด');
  /* edit the open รย. after the report: the tag must survive */
  const rd = JSON.parse(JSON.stringify(I.get('memoSet').ry.P001)); delete rd.cr; I.get('ryState').d = rd; rd.subj = 'แก้'; I.get('ryStore')(rd);
  ok(I.get('memoSet').ry.P001.cr && I.get('memoSet').ry.P001.cr.no === '0091/2569', 'editing the รย. keeps the report tag');
  /* reprint */
  saved.length = 0; d.querySelector('[data-cact="again"]').click();
  for(let i = 0; i < 50 && !saved.length; i++) await new Promise(r => setTimeout(r, 50));
  ok(saved.length === 1 && saved[0].name === 'รายงานเจ้าหนี้การค้า.การเงิน -19.11.69 (25ภ.91).xlsx' && I.get('memoSet').next['ภ'] === '0092/2569', 'reprint keeps number and counter');
  /* ภ- restarts on 1 Jan (by พ.ศ., his answer to question 40) */
  ok(I.get('crNextNo')('2026-12-30') === '0092/2569' && I.get('crNextNo')('2027-01-04') === '0001/2570', 'ภ- restarts at 0001 in the new พ.ศ.');
  /* bill comes later: add a ticked delivery to the issued report (question 41) */
  const ms2 = I.get('memoSet'); ms2.ry.P004 = rec('P004', '0013/2569', '0032/2570'); I.get('renderRy')();
  tick('P004'); tick('P003');
  w.confirm = () => true; saved.length = 0;
  d.querySelector('[data-cact="add"]').click();
  ok(!saved.length && /ยังไม่ได้เพิ่ม/.test(d.getElementById('cr-panel').textContent) && !ms2.ry.P004.cr, 'adding a รยว. to a รย. report is refused');
  const un3 = box.querySelector('[data-cr="P003"]'); un3.checked = false; un3.dispatchEvent(new w.Event('change', { bubbles:true }));
  /* money before adding (his request 24 Nov 2026, Q&A 2.45): button, the → line in the report row, and the confirm */
  const addBtn = d.querySelector('[data-cact="add"]'), repRow = addBtn.closest('tr').textContent;
  ok(/เพิ่มที่ติ๊ก \(1 ใบ ฿10\.00\)/.test(addBtn.textContent) && /2 ใบ→ 3 ใบ/.test(repRow) && /2,249\.50→ 2,259\.50/.test(repRow), 'add button and report row show the money after adding');
  let asked = ''; w.confirm = m => { asked = m; return true; };
  d.querySelector('[data-cact="add"]').click();
  ok(/รายงานเดิม 2 ใบ ฿2,249\.50\nที่ติ๊กเพิ่ม 1 ใบ ฿10\.00\nหลังเพิ่ม 3 ใบ ฿2,259\.50 \(เพิ่มได้อีก 12 ใบ\)/.test(asked), 'confirm shows the totals');
  for(let i = 0; i < 50 && !saved.length; i++) await new Promise(r => setTimeout(r, 50));
  ok(ms2.ry.P004.cr && ms2.ry.P004.cr.no === '0091/2569' && ms2.ry.P004.cr.doc === '25' && ms2.ry.P004.cr.order === 2, 'added delivery joins the report at the end');
  ok(saved.length === 1 && saved[0].name === 'รายงานเจ้าหนี้การค้า.การเงิน -19.11.69 (25ภ.91).xlsx' && ms2.next['ภ'] === '0092/2569', 'whole report re-exported, same number, counter unchanged');
  if(saved.length){
    const b2 = Buffer.from(await new Promise((res, rej) => { const fr = new w.FileReader(); fr.onload = () => res(fr.result); fr.onerror = rej; fr.readAsArrayBuffer(saved[0].blob); }));
    const wb2 = new ExcelJS.Workbook(); await wb2.xlsx.load(b2); const ws2 = wb2.worksheets[0];
    const v2 = a => { const x = ws2.getCell(a).value; return x && x.formula ? '=' + x.formula : x; };
    ok(v2('I10') === 'รย.0013/2569' && v2('G10') === 10 && v2('C11') === 3 && v2('G11') === '=SUM(G8:G10)', 'added row and total in the file');
  }
  /* at most 15 deliveries per report, like his Excel form (24 Nov 2026) */
  const K = I.get('MEMO_KIND').drug, hOk = { no:'0200/2569', doc:'30', date:'2026-11-24', sender:'s1' };
  const fake = n => Array.from({ length:n }, (_, i) => ({ k:K, total:1, fine:'', ry:'รย.' + i }));
  ok(!I.get('crWarn')(fake(15), hOk).block.some(m => /ไม่เกิน 15/.test(m)) && I.get('crWarn')(fake(16), hOk).block.some(m => /ไม่เกิน 15 ใบ \(ติ๊กไว้ 16\)/.test(m)), '15 per report allowed, 16 refused');
  /* budget file name */
  ok(I.get('crFileName')({ fund:'budget', date:'2026-09-30', doc:'52', no:'0118/2569' }) === 'รายงานเจ้าหนี้การค้า. (งบประมาณ) 30.9.69 (52ภ.118).xlsx', 'budget file name');
  /* document number (front part) restarts at 1 with the new พ.ศ. on 1 Jan, like ภ- (question 47, 25 Nov 2026) */
  ok(I.get('crNextDoc')('2026-12-31') === '26' && I.get('crNextDoc')('2027-01-02') === '1', 'document number: 26 in 2569, back to 1 on 1 Jan 2570');
  /* funding source follows the ticked รย. (question 44): all budget = budget, otherwise เงินบำรุง; a mix or a mismatch is flagged */
  const cs2 = I.get('crState'); cs2.fundSet = false;
  ok(I.get('crHead')([{ k:K, fund:'budget' }, { k:K, fund:'budget' }]).fund === 'budget' && I.get('crHead')([{ k:K, fund:'keep' }, { k:K, fund:'budget' }]).fund === 'keep', 'report fund defaults from the ticked รย.');
  const wMix = I.get('crWarn')([{ k:K, total:1, fine:'', ry:'a', fund:'keep' }, { k:K, total:1, fine:'', ry:'b', fund:'budget' }], Object.assign({ fund:'keep' }, hOk));
  const wOff = I.get('crWarn')([{ k:K, total:1, fine:'', ry:'a', fund:'budget' }], Object.assign({ fund:'keep' }, hOk));
  ok(wMix.soft.some(m => /ทั้งเงินบำรุงและเงินงบประมาณ/.test(m)) && wOff.soft.some(m => /ไม่ตรงกับใน รย\./.test(m)), 'mixed or mismatched funds flagged');
  /* cancel */
  w.confirm = () => true; d.querySelector('[data-cact="cancel"]').click();
  ok(!I.get('memoSet').ry.P001.cr && !I.get('memoSet').ry.P002.cr && !I.get('memoSet').ry.P004.cr, 'cancel frees every delivery in the report');
  /* ใบแสดงรายละเอียดการส่งมอบ (ใบขวาง สย., question 76, 1 Dec 2026): installment order, every batch on one landscape sheet */
  {
    const syDoc = { no:'W200-70', series:'W', company:'บริษัท ทดสอบซอยบิล จำกัด', date:'2026-11-01', lines:[] };
    const syD = { kNo:'0030/2570', kDate:'2026-11-01', yDate:'2026-11-02', inst:true, instEnd:'', syNo:'001-70', amt:null, layout:'other',
      lines:[{ id:'F1', name:'DRUG ONE 2 ML INJECTION', unit:'กล่อง', pack:'1 กล่อง (10 AMP)', qty:100, price:160, gpu:'111111' },
             { id:'F2', name:'DRUG ONE 10 ML INJECTION', unit:'กล่อง', pack:'1 กล่อง (5 AMP)', qty:60, price:300, gpu:'222222' }],
      calls:[{ qty:{ F1:50, F2:30 }, date:'2026-11-02' }, { qty:{ F1:50 }, date:'2027-04-23' }] };
    I.get('memoSet').ry.P001.company = syDoc.company;   /* รย.0012 = this order; the other รย. with the same ขย. below is another company's (#84) */
    I.get('memoSet').ry.P0X = rec('P0X', '0099/2569', '0030/2570');
    const blob = await I.get('buildSy')(syDoc, syD);
    delete I.get('memoSet').ry.P0X;
    const sb = Buffer.from(await new Promise((res, rej) => { const fr = new w.FileReader(); fr.onload = () => res(fr.result); fr.onerror = rej; fr.readAsArrayBuffer(blob); }));
    fs.writeFileSync(OUT + '/sy-test.xlsx', sb);
    const swb = new ExcelJS.Workbook(); await swb.xlsx.load(sb); const sw = swb.worksheets[0];
    const sv = a => { const x = sw.getCell(a).value; return x && x.formula ? '=' + x.formula : x; };
    ok(sw.pageSetup.orientation === 'landscape' && sw.pageSetup.fitToWidth === 1, 'สย.: landscape, one page wide');
    ok(sv('P1') === 'สย.' && sv('Q1') === '001-70', 'สย.: number top right (' + sv('P1') + ' ' + sv('Q1') + ')');
    ok(/ส่งมอบเป็นงวด ๆ ตามความต้องการของโรงพยาบาล และเบิกจ่ายตามจริง/.test(sv('A2')) && sv('A3') === 'ชื่อบริษัท   บริษัท ทดสอบซอยบิล จำกัด', 'สย.: title and company');
    ok(sv('C4') === 'ย.0030/2570' && sv('F4') === '02/11/2569', 'สย.: main ย. number and date (' + sv('C4') + ' ' + sv('F4') + ')');
    ok(sv('C5') === 34000 && sv('E5') === '="("&BAHTTEXT(C5)&")"', 'สย.: budget 34,000 with BAHTTEXT');
    ok(sv('C6') === 'วันที่  30 กันยายน 2570', 'สย.: deadline = end of the fiscal year (' + sv('C6') + ')');
    ok(sv('A12') === 1 && sv('C12') === '111111' && sv('D12') === '100 กล่อง\n(10 AMP/กล่อง)' && sv('E12') === 160 && sv('F12') === 16000, 'สย.: item row with GPU, pack, price, amount');
    ok(sv('G9') === 'งวดที่ 1' && sv('G10') === 'วันที่ 02/11/2569' && sv('J9') === 'งวดที่ 2' && sv('J10') === 'วันที่ 23/04/2570' && sv('M9') === 'งวดที่ 3', 'สย.: batch headers with dates, one empty block after');
    ok(sv('G12') === 'ย.0030.1/2570' && sv('H12') === '50 กล่อง\n(10 AMP/กล่อง)' && sv('I12') === 8000 && sv('J12') === 'ย.0030.2/2570' && sv('L12') === 8000, 'สย.: batch order numbers, quantity, amount');
    ok(sv('G13') === 'ย.0030.1/2570' && sv('I13') === 9000 && !sv('J13') && !sv('M12'), 'สย.: item not ordered in a batch stays blank');
    ok(sv('P8') === 'ยอดรวมการสั่งซื้อทั้งหมด' && sv('P11') === 'จำนวน' && sv('Q11') === 'รวมเป็นเงิน' && sv('P12') === '100 กล่อง\n(10 AMP/กล่อง)' && sv('Q12') === 16000 && sv('Q13') === 9000,
      'สย.: total ordered so far per item (' + JSON.stringify([sv('P12'), sv('Q12'), sv('Q13')]) + ')');
    ok(sv('A15') === 'ตรวจรับครั้งที่ 1' && sv('D15') === 'รย.0012/2569' && sv('F15') === '10/11/2569' && sv('A16') === 'ตรวจรับครั้งที่ 2' && /^…/.test(sv('D16')), 'สย.: inspection rows from รย. citing this ขย. + blank row');
  }
  /* #67: ห้างหุ้นส่วนจำกัด has "จำกัด" at the front, the name used to be cut to the prefix alone (made-up names) */
  {
    const rc = I.get('ryCompany');
    ok(rc('ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา  Bill No.IV6800001') === 'ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา' && rc('ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา เลขที่ IV6800001') === 'ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา' &&
      rc('ห้างหุ้นส่วนจำกัด ทดสอบ ฟาร์มา S06800209') === 'ห้างหุ้นส่วนจำกัด ทดสอบ ฟาร์มา' && rc('ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา IV6800001 ย.0039/2570') === 'ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา',
      'ห้างหุ้นส่วนจำกัด: full name kept, bill number cut (#67)');
    ok(rc('บริษัท ทดสอบ จำกัด Bill No.1234') === 'บริษัท ทดสอบ จำกัด' && rc('บริษัท ทดสอบ จำกัด (มหาชน) INV 55') === 'บริษัท ทดสอบ จำกัด (มหาชน)' && rc('บริษัท ทดสอบ ฟาร์มา จำกัด') === 'บริษัท ทดสอบ ฟาร์มา จำกัด',
      'บริษัท … จำกัด names unchanged');
    st.lookups.po.push({ no:'P005', date:20261106, company:'ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา Bill No.IV6800001', inv:'IV6800001', id:'X6', name:'DRUG EPSILON', qty:1, value:20 });
    const ms5 = I.get('memoSet');
    ms5.ry.P005 = Object.assign(rec('P005', '0013/2569', '0032/2570'), { company:'ห้างหุ้นส่วนจำกัด' });
    ok(I.get('crRow')('P005').company === 'ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา', 'รย. saved with the cut name: creditor report uses the full name from PO_inven (#67)');
    I.get('ryPick')('P005');
    ok(I.get('ryState').d.company === 'ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา', 'reopening that รย. fills the full name (#67)');
    /* bill number in brackets: the opening bracket used to stay behind the name (made-up names) */
    ok(['(IV6900001)', '( Bill No.IV6900001 )', '(เลขที่ IV6900001)', '('].every(x => rc('ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา ' + x) === 'ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา') &&
      rc('ห้างหุ้นส่วนจำกัด ทดสอบ (รังสิต) IV6900001') === 'ห้างหุ้นส่วนจำกัด ทดสอบ (รังสิต)', 'ห้างหุ้นส่วนจำกัด: no bracket left behind when the bill number is in brackets, a bracketed name kept');
    ok(I.get('ryCo')('NOPO', { company:'ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา (' }) === 'ห้างหุ้นส่วนจำกัด ทดสอบฟาร์มา', 'รย. saved with the leftover bracket: shown and exported without it');
    ms5.ry.P005.company = 'หจก. ชื่อที่พิมพ์เอง';
    ok(I.get('crRow')('P005').company === 'หจก. ชื่อที่พิมพ์เอง', 'a name typed by hand is kept');
  }
  /* รย. page says why an issued รย. is missing: older PO_inven on this device (his question 29 Dec 69, Q&A 2.87, made-up data) */
  {
    const st = I.get('state'), ms = I.get('memoSeed')(), rs = I.get('ryState'), cs = I.get('crState');
    const po = (no, date) => ({ no, date, company:'บริษัท ทดสอบ ' + no + ' จำกัด', inv:'B-' + no, id:'1', name:'DRUG ' + no, qty:1, value:20 });
    const at = (no, rNo, inspect) => Object.assign(rec(no, rNo, '0099/2570'), { inspect });
    const keep = st.lookups.po;
    st.lookups.po = [po('N1', 20261215), po('N0', 20261103)];
    ms.ry = { N1:at('N1', '0901/2569', '2026-12-15'), N2:at('N2', '0902/2569', '2026-12-22'), N3:at('N3', '0903/2569', '2026-12-28'), OLD:at('OLD', '0500/2569', '2026-10-05') };
    I.set('memoSet', ms); rs.d = null; rs.q = ''; cs.only = false; cs.picked = false; rs.open = true; I.get('renderRy')();
    const miss = () => d.getElementById('ry-miss').textContent, find = q => { const b = d.getElementById('ry-q'); b.value = q; b.dispatchEvent(new w.Event('input', { bubbles:true })); };
    ok(/2 ใบ/.test(miss()) && /15 ธ\.ค\. 69/.test(miss()) && /ตั้งแต่ 1 ธ\.ค\. 69/.test(miss()), 'รย. page: 2 newer รย. not in PO_inven, last delivery date and export range named');
    find('0902');
    ok(/รย\.0902\/2569 ออกแล้ว/.test(miss()) && /22 ธ\.ค\. 69/.test(miss()), 'searching a รย. that is not in PO_inven says it is issued and what to drop');
    find('0500');
    ok(/รย\.0500\/2569 ออกแล้ว/.test(miss()) && /ตั้งแต่ 1 ต\.ค\. 69/.test(miss()), 'older missing รย.: export range starts at its own month');
    find('0901'); ok(miss() === '', 'nothing extra when the รย. is in the list');
    find('ไม่มีคำนี้'); ok(/ไม่พบ "ไม่มีคำนี้"/.test(d.getElementById('ry-list').textContent) && miss() === '', 'no match at all: the search text is named');
    cs.only = true; find('ไม่มีคำนี้'); ok(/ตัวกรอง/.test(d.getElementById('ry-list').textContent), 'no match with a filter ticked: says the filter is on');
    cs.only = false; find('');
    st.lookups.po.push(po('N2', 20261222), po('N3', 20261228)); I.get('renderRy')();
    ok(miss() === '' && /รย\.0903/.test(d.getElementById('ry-list').textContent), 'newer PO_inven dropped: notice gone, the รย. are in the list (an old missing one alone does not nag)');
    /* a gap inside the file: receipts of early Dec gone, later ones there (รย.1417 on one PC, 30 Dec 69, Q&A 2.97) */
    ms.ry.E1 = at('E1', '0890/2569', '2026-12-04'); ms.ry.NOV = at('NOV', '0880/2569', '2026-11-20'); I.get('renderRy')();
    ok(/2 ใบ/.test(miss()) && /28 ธ\.ค\. 69/.test(miss()) && /ตั้งแต่ 1 พ\.ย\. 69/.test(miss()), 'รย. of this and last month missing in the middle of the file are counted, export range covers them, the Oct one does not nag');
    delete ms.ry.NOV; I.get('renderRy')();
    ok(/1 ใบ/.test(miss()) && /ตั้งแต่ 1 ธ\.ค\. 69/.test(miss()), 'only early Dec missing: export from 1 Dec');
    st.lookups.po.push(po('J1', 20270104)); I.get('renderRy')();
    ok(/1 ใบ/.test(miss()) && /ตั้งแต่ 1 ธ\.ค\. 69/.test(miss()), 'file already in January: a missing Dec รย. is still counted');
    st.lookups.po.pop(); delete ms.ry.E1;
    st.lookups.po = []; I.get('renderRy')();
    ok(/เครื่องนี้ยังไม่มีไฟล์ PO_inven/.test(d.getElementById('ry-box').textContent) && /4 ใบ/.test(d.getElementById('ry-box').textContent), 'no PO_inven at all: says so and that 4 รย. are already issued');
    st.lookups.po = keep;
  }
  /* issued รย. / รยว. in their own groups by number, latest first (his request 30 Dec 69, Q&A 2.95, #85, made-up data) */
  {
    const st = I.get('state'), ms = I.get('memoSeed')(), rs = I.get('ryState'), cs = I.get('crState'), keep = st.lookups.po;
    const po = (no, date) => ({ no, date, company:'บริษัท ทดสอบ ' + no + ' จำกัด', inv:'B-' + no, id:'1', name:'DRUG ' + no, qty:1, value:20 });
    st.lookups.po = [po('A1', 20261228), po('A2', 20261225), po('A3', 20261230), po('A4', 20270104), po('A5', 20261226), po('A6', 20261201), po('A7', 20261220)];
    ms.ry = { A1:rec('A1', '0099/2569', '0001/2570'), A2:rec('A2', '0101/2569', '0002/2570'), A4:rec('A4', '0001/2570', '0003/2570'),
      A5:rec('A5', '0075/2569', '0004/2570', 'non'), A7:Object.assign(rec('A7', '0102/2569', '0005/2570'), { done:false }) };
    I.set('memoSet', ms); rs.d = null; rs.q = ''; rs.top = 'new'; cs.only = false; cs.picked = false; cs.pick = {}; rs.open = true; I.get('renderRy')();
    const L = () => d.getElementById('ry-list'), rows = () => [...L().querySelectorAll('[data-rp]')].map(b => b.getAttribute('data-rp')).join();
    const heads = () => [...L().querySelectorAll('[data-rgrp]')].map(x => x.textContent.replace(/\s+/g, ' ').trim()), jumps = () => [...d.querySelectorAll('#ry-groups [data-rgo]')];
    ok(rows() === 'A3,A7,A6,A4,A2,A1,A5', 'รย. menu: not issued first by delivery date, then รย. by number (new year on top), then รยว. (' + rows() + ')');
    ok(heads().length === 3 && /^ยังไม่ออก.*3/.test(heads()[0]) && /^ออกแล้ว รย\..*3/.test(heads()[1]) && /^ออกแล้ว รยว\..*1/.test(heads()[2]), 'each group has a heading with its count (' + heads().join(' | ') + ')');
    I.get('ryTop')('done');
    ok(rows() === 'A4,A2,A1,A5,A3,A7,A6', 'รายงานเจ้าหนี้ menu: issued first (' + rows() + ')');
    ok(jumps().map(b => b.getAttribute('data-rgo')).join() === 'r,rv,new' && /3/.test(jumps()[0].textContent), 'one jump button per group, in the order shown');
    L().scrollTop = 0; Object.defineProperty(L().querySelector('[data-rgrp="new"]'), 'offsetTop', { value:500 });
    jumps()[2].click(); ok(L().scrollTop > 300, 'jump button scrolls the list to its group (' + L().scrollTop + ')');
    const find = q => { const b = d.getElementById('ry-q'); b.value = q; b.dispatchEvent(new w.Event('input', { bubbles:true })); };
    find('0101'); ok(rows() === 'A2' && heads().length === 1 && !jumps().length, 'search: only the group that has a match, no jump buttons for one group');
    find('ไม่มีคำนี้'); ok(!heads().length && !jumps().length && /ไม่พบ/.test(L().textContent), 'no match: no empty headings');
    find(''); cs.only = true; I.get('renderRy')(); ok(rows() === 'A4,A2,A1,A5' && heads().length === 2, 'only-unreported filter: the not-issued group goes away');
    cs.only = false;
    for(let i = 0; i < 130; i++) st.lookups.po.push(po('Z' + i, 20261001));
    I.get('ryTop')('new'); I.get('renderRy')();
    ok(/ยังไม่ออก.*133/.test(heads()[0]) && L().querySelectorAll('[data-rp]').length === 104 && /แสดง 100/.test(L().textContent) && /A4/.test(rows()), 'long not-issued group is cut at 100 on its own, issued ones still listed');
    st.lookups.po = keep; rs.top = 'new';
  }
  /* "ดึงจากบันทึกในโปรแกรม" on the รย. page: only numbers really given out, searchable, warns on another company's number (his screenshot 30 Dec 69, Q&A 2.96, #86, made-up data) */
  {
    const st = I.get('state'), ms = I.get('memoSeed')(), rs = I.get('ryState'), cs = I.get('crState'), keep = st.lookups.po, keepQ = I.get('quoteHist');
    const q = (no, company, drug, memo) => ({ no, series:'W', company, date:'2026-12-01', lines:[{ id:no, name:drug, qty:1, price:10 }], memo:Object.assign({ kind:'drug', lines:[] }, memo) });
    I.set('quoteHist', { docs:[
      q('W901-70', 'บริษัท เอเอเอ จำกัด', 'DRUG ONE', { kNo:'0001/2570', kDate:'2026-11-08' }),
      q('W902-70', 'บริษัท บีบีบี จำกัด', 'DRUG TWO', { kNo:'0028/2570', kDate:'2026-11-19', auto:{ p:false, k:false }, issued:{ k:{ no:'0028/2570' } } }),
      q('W903-70', 'บริษัท ซีซีซี จำกัด', 'DRUG THREE', { kNo:'0100/2570', auto:{ p:false, k:true } }),
      q('W904-70', 'บริษัท ดีดีดี จำกัด', 'DRUG FOUR', { kNo:'0100/2570', auto:{ p:false, k:true } }),
      q('W905-70', 'บริษัท อีอีอี จำกัด', 'DRUG FIVE', { kNo:'0001/2570', kDate:'' }),
      q('W906-70', 'บริษัท เอเอเอ จำกัด', 'DRUG SIX', { kNo:'42/2570', kDate:'2026-11-20', auto:{ p:false, k:false }, committee:['c1', 'c2', 'c3'] }),
      q('WM901-70', 'บริษัท เอเอเอ จำกัด', 'GLOVE', { kind:'non', kNo:'0007/2570', kDate:'2026-11-20' })] });
    st.lookups.po = [{ no:'K1', date:20261118, company:'บริษัท เอเอเอ จำกัด', inv:'B1', id:'1', name:'DRUG ONE', qty:1, value:20 }];
    ms.ry = { K1:Object.assign(rec('K1', '0901/2569', '0028/2570'), { company:'บริษัท เอเอเอ จำกัด' }) };
    ms.people = ['c1', 'c2', 'c3'].map(id => ({ id, name:'ทดสอบ ' + id, roles:{ chair:true, committee:true } }));
    I.set('memoSet', ms); rs.q = ''; rs.top = 'new'; cs.only = false; cs.picked = false; cs.pick = {}; rs.open = true; I.get('ryPick')('K1');
    const H = () => d.getElementById('ry-hist'), opts = () => [...d.querySelectorAll('#ry-hist-opts option')].map(o => o.value), warn = () => d.getElementById('ry-kwarn').textContent;
    const type = (el, v) => { el.value = v; el.dispatchEvent(new w.Event('input', { bubbles:true })); }, kno = () => d.querySelector('#ry-box [data-rf="kNo"]');
    ok(!opts().some(o => /0100/.test(o)) && opts().length === 3, 'ขย. numbers only filled in by the program are not in the list (' + opts().length + ' listed)');
    ok(/^ขย\.0042\/2570 · บริษัท เอเอเอ/.test(opts()[0]) && /^ขย\.0001/.test(opts()[1]) && /^ขย\.0028/.test(opts()[2]), 'same company first, then latest number');
    ok(/DRUG ONE/.test(opts()[1]) && /W901-70/.test(opts()[1]), 'drug name and quote number are in the text, so typing them finds it');
    ok(H().value === '' && /0028\/2570/.test(warn()) && /บีบีบี/.test(warn()) && /W902-70/.test(warn()), 'number of another company: warned, names whose it is');
    type(kno(), '0001/2570');
    ok(warn() === '' && /W901-70/.test(H().value), 'number typed right: warning gone and the box shows the matching ขย.');
    type(kno(), '0777/2570'); ok(warn() === '' && H().value === '', 'number not in the program (issued outside): no warning');
    H().dispatchEvent(new w.FocusEvent('focusin', { bubbles:true })); type(H(), 'DRUG'); ok(rs.d.kNo === '0777/2570', 'half-typed search changes nothing');
    type(H(), opts()[1]);
    ok(rs.d.kNo === '0001/2570' && rs.d.kDate === '2026-11-08' && kno().value === '0001/2570' && /W901-70/.test(H().value), 'picking fills number and date, and the box keeps showing the pick');
    type(H(), opts()[0]); ok(rs.d.kNo === '0042/2570' && rs.d.committee.join() === 'c1,c2,c3', 'picking also takes that ขย. committee; short number padded');
    H().dispatchEvent(new w.FocusEvent('focusin', { bubbles:true })); const blank = H().value; H().dispatchEvent(new w.FocusEvent('focusout', { bubbles:true }));
    ok(blank === '' && /W906-70/.test(H().value), 'click empties the box to show the whole list, leaving without a pick puts it back');
    const enter = v => { const h = H(); h.value = v; h.dispatchEvent(new w.Event('change', { bubbles:true })); };
    enter('drug'); ok(rs.d.kNo === '0042/2570', 'Enter with several matches changes nothing');
    enter('drug one'); ok(rs.d.kNo === '0001/2570' && /W901-70/.test(H().value), 'Enter with a single match picks it');
    type(kno(), '0042.1/2570'); ok(/W906-70/.test(H().value) && warn() === '', 'installment number matches its main ขย.');
    st.lookups.po = keep; I.set('quoteHist', keepQ); rs.d = null;
  }
  console.log(fails ? fails + ' failed' : 'all passed'); process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
