/* ทดสอบหน้าโปรแกรมกับข้อมูลกลาง (#44): 2 เครื่องจำลอง + Code.gs บน Sheet จำลอง · ข้อมูลสมมติทั้งหมด
   ใช้: node shared-test.js   (ไม่ต้องใช้ไฟล์ HIS ไม่ต้องต่ออินเทอร์เน็ต) */
const assert = require('assert');
const h = require('./harness');
const srv = require('./gas-fake').create();
srv.ctx.setup();
const KEY = srv.props.ACCESS_KEY, URL = 'https://script.google.com/macros/s/TEST/exec';

const backup = { app: 'rj2-procurement-backup', version: 1, savedAt: '2026-11-17T00:00:00.000Z', localStorage: { 'rj2-quote-next-W': 'W003-70' },
  records: [
    { slot: '_quotes', next: { W: 'W003-70' }, docs: [
      { no: 'W002-70', series: 'W', company: 'บริษัท ทดสอบ ข จำกัด', date: '2026-11-02', at: '2026-11-02T03:00:00.000Z', file: 'x.xlsx', revisions: 1,
        lines: [{ id: 'T2', name: 'TESTDRUG B 10 MG', qty: 2, price: 107, unitS: 'เม็ด', unitP: 'กล่อง', pack: 10 }] },
      { no: 'W001-70', series: 'W', company: 'บริษัท ทดสอบ ก จำกัด', date: '2026-11-01', at: '2026-11-01T03:00:00.000Z', file: 'x.xlsx', revisions: 1,
        lines: [{ id: 'T1', name: 'TESTDRUG A 5 MG', qty: 3, price: 214, unitS: 'เม็ด', unitP: 'กล่อง', pack: 100 }] }] },
    { slot: '_memoset', people: [
        { id: 'pa', name: 'ผู้ทดสอบ หนึ่ง', pos: 'เภสัชกร', sign: '', roles: { committee: true, chair: true } },
        { id: 'pb', name: 'ผู้ทดสอบ สอง', pos: 'เภสัชกร', sign: '', roles: { committee: true } }],
      planRef: {}, next: { 'ภย': '0005/2569', 'ขย': '0003/2570' }, pick: {}, garuda: null, rolesV: 2,
      org: { hosp: 'โรงพยาบาลทดสอบ', dept: 'กลุ่มงานทดสอบ', lineP: 'บรรทัดทดสอบ', lineK: 'บรรทัดทดสอบ' } }
  ] };

const wait = ms => new Promise(r => setTimeout(r, ms));
function until(cond, ms, what){
  const t0 = Date.now();
  return new Promise((ok, no) => (function tick(){ if(cond()) return ok(); if(Date.now() - t0 > (ms || 8000)) return no(new Error('timed out: ' + what)); setTimeout(tick, 50); })());
}
function device(name){
  return h.load({ fetch: srv.fetch, inside: true }).then(p => {
    const w = p.window, d = p.document;
    p.downloads = [];
    w.URL.createObjectURL = () => 'blob:test'; w.URL.revokeObjectURL = () => {};
    w.Element.prototype.scrollIntoView = function(){};          /* jsdom ไม่มี */
    w.TextEncoder = w.TextEncoder || require('util').TextEncoder;
    w.HTMLAnchorElement.prototype.click = function(){ if(this.download) p.downloads.push(this.download); };
    p.name = name;
    p.$ = id => d.getElementById(id);
    p.click = el => (typeof el === 'string' ? p.$(el) : el).dispatchEvent(new w.MouseEvent('click', { bubbles: true }));
    p.set = (id, v) => { const el = p.$(id); el.value = v; el.dispatchEvent(new w.Event('input', { bubbles: true })); el.dispatchEvent(new w.Event('change', { bubbles: true })); };
    p.status = () => p.$('sh-status').textContent;
    p.connect = () => {
      p.click('btn-shared');
      p.set('sh-url', URL); p.set('sh-key', '  ' + KEY + '\n'); p.set('sh-by', name);
      p.click('sh-connect');
      return until(() => /เชื่อมต่อแล้ว|ไม่สำเร็จ/.test(p.status()), 8000, name + ' connect');
    };
    p.restore = data => {
      const input = p.$('backup-file'), f = new w.File([JSON.stringify(data)], 'backup.json');
      Object.defineProperty(input, 'files', { value: [f], configurable: true });
      input.dispatchEvent(new w.Event('change'));
      return until(() => /กู้คืน/.test(p.text('#importnote') + p.text('#errorbar')), 5000, 'restore');
    };
    p.openMemo = no => { p.set('quote-hist', no); p.click('quote-memo'); return until(() => p.$('memo-box').querySelector('[data-act="exp-p"]'), 3000, 'memo ' + no); };
    p.memoMsg = () => p.text('#memo-sum');
    p.sync = () => { const pulls = () => srv.calls.filter(c => c === 'pull').length, n = pulls(); p.click('sh-sync');
      return until(() => pulls() > n && !/กำลังซิงก์/.test(p.status()), 5000, name + ' sync').then(() => wait(50)); };
    p.exportP = () => { const n = p.downloads.length; p.click(p.$('memo-box').querySelector('[data-act="exp-p"]'));
      return until(() => p.downloads.length > n || /ยังไม่ได้ส่งออก|ไม่สำเร็จ/.test(p.memoMsg()), 5000, 'export p · ' + p.memoMsg().slice(-200) + ' · ' + p.errors.join(' | ').slice(0, 600)).then(() => p.downloads.length > n); };
    p.pNo = () => p.$('memo-box').querySelector('[data-f="pNo"]').value;
    return p;
  });
}
const rows = tab => srv.tab(tab).v.slice(1);
const counter = s => (rows('เลขที่').find(r => r[0] === s) || [])[1];
const quoteRow = no => { const t = srv.tab('ใบเสนอราคา'), head = t.v[0]; const r = rows('ใบเสนอราคา').find(x => x[head.indexOf('id')] === no); return r && Object.fromEntries(head.map((k, i) => [k, r[i]])); };

let A, B;
device('เครื่อง ก').then(p => { A = p; return A.restore(backup); }).then(() => {
  assert.ok(/กู้คืนข้อมูลแล้ว/.test(A.text('#importnote')), 'restore on A');
  assert.strictEqual(A.$('btn-shared').textContent, 'ข้อมูลกลาง');
  return A.connect();
}).then(() => {
  // 1. เครื่องแรก + Sheet ว่าง → ส่งข้อมูลตั้งต้นขึ้น (confirm = ตกลง)
  assert.ok(/ส่งข้อมูลของเครื่องนี้ขึ้น/.test(A.status()), A.status());
  assert.strictEqual(rows('ใบเสนอราคา').length, 2);
  assert.strictEqual(rows('รายชื่อ').length, 2);
  assert.strictEqual(counter('W'), 'W003-70'); assert.strictEqual(counter('ภย'), '0005/2569'); assert.strictEqual(counter('ขย'), '0003/2570');
  assert.strictEqual(quoteRow('W001-70')['บริษัท'], 'บริษัท ทดสอบ ก จำกัด');
  assert.ok(/เชื่อมต่อแล้ว/.test(A.$('btn-shared').textContent));
  return device('เครื่อง ข');
}).then(p => { B = p; return B.connect(); }).then(() => {
  // 2. เครื่องที่สองเข้าร่วม: ได้ข้อมูลกลางทั้งหมด เลขถัดไปตาม Sheet
  assert.ok(/ใช้ข้อมูลกลางแทน/.test(B.status()), B.status());
  B.click('btn-quote'); A.click('btn-quote');
  assert.deepStrictEqual([].map.call(B.$('quote-hist').options, o => o.value).filter(Boolean).sort(), ['W001-70', 'W002-70']);
  assert.strictEqual(B.$('quote-no-W').value, 'W003-70');
  // 3. B ออก ภย. ใบแรก: จองเลขที่ Sheet
  return B.openMemo('W001-70');
}).then(() => {
  assert.strictEqual(B.pNo(), '0005/2569');
  return B.exportP();
}).then(ok => {
  assert.ok(ok, 'B exported: ' + B.memoMsg());
  assert.strictEqual(counter('ภย'), '0006/2569');
  return until(() => (quoteRow('W001-70') || {})['เลข ภ.'] === 'ภย.0005/2569', 5000, 'issued pushed');
}).then(() => {
  // 4. A ยังไม่ซิงก์ (จำเลขถัดไปเดิม 0005): ออก ภย. ไม่ได้ เพราะ B ใช้เลขนั้นไปแล้ว
  return A.openMemo('W002-70');
}).then(() => {
  assert.strictEqual(A.pNo(), '0005/2569');
  return A.exportP();
}).then(ok => {
  assert.ok(!ok, 'A must not export a number B took');
  assert.ok(/เพิ่งออกเลข/.test(A.memoMsg()) && /0006\/2569/.test(A.memoMsg()), A.memoMsg());
  assert.ok(A.$('memo-sum').querySelector('.sh-refused'), 'refusal shown as a red box');
  assert.strictEqual(counter('ภย'), '0006/2569');
  return until(() => A.errors.some(e => /^alert: ยังไม่ได้ส่งออก/.test(e)), 2000, 'refusal pops up');
}).then(() => {
  assert.ok(A.$('memo-box').querySelector('[data-f="pNo"]').classList.contains('sh-flash'), 'number field flashes');
  // 5. A ซิงก์แล้วเปิดใหม่: เลขที่เติมอัตโนมัติขยับเป็นเลขถัดไป ส่งออกได้
  return A.sync();
}).then(() => A.openMemo('W002-70')).then(() => {
  assert.strictEqual(A.pNo(), '0006/2569');
  return A.exportP();
}).then(ok => {
  assert.ok(ok, 'A exported after sync: ' + A.memoMsg());
  assert.strictEqual(counter('ภย'), '0007/2569');
  // 6. A พิมพ์เลขของใบอื่นเอง: ไม่ให้ส่งออก
  const el = A.$('memo-box').querySelector('[data-f="pNo"]'); el.value = '0005/2569'; el.dispatchEvent(new A.window.Event('input', { bubbles: true }));
  return A.exportP();
}).then(ok => {
  assert.ok(!ok, 'A must not reuse W001-70 number');
  assert.ok(/ออกไปแล้วกับใบ W001-70/.test(A.memoMsg()), A.memoMsg());
  // 7. B พิมพ์ซ้ำใบเดิมของตัวเอง (เลขต่ำกว่าเลขถัดไป): ได้ ไม่จองเลขใหม่
  return B.sync().then(() => B.openMemo('W001-70'));
}).then(() => {
  assert.strictEqual(B.pNo(), '0005/2569');
  const before = srv.calls.filter(c => c === 'reserve').length;
  return B.exportP().then(ok => { assert.ok(ok, 'reprint: ' + B.memoMsg()); assert.strictEqual(srv.calls.filter(c => c === 'reserve').length, before); });
}).then(() => {
  // 8. ออฟไลน์: ออกเลขใหม่ไม่ได้ ปุ่มบอกสถานะ
  srv.offline = true;
  return A.openMemo('W002-70').then(() => {
    const el = A.$('memo-box').querySelector('[data-f="pNo"]'); el.value = '0007/2569'; el.dispatchEvent(new A.window.Event('input', { bubbles: true }));
    return A.exportP();
  });
}).then(ok => {
  assert.ok(!ok); assert.ok(/ติดต่อข้อมูลกลางไม่ได้/.test(A.memoMsg()), A.memoMsg());
  assert.ok(/ออฟไลน์/.test(A.$('btn-shared').textContent));
  srv.offline = false;
  // 9. เชื่อมต่ออยู่ กู้คืนจากไฟล์ไม่ได้
  const input = A.$('backup-file'); Object.defineProperty(input, 'files', { value: [new A.window.File([JSON.stringify(backup)], 'b.json')], configurable: true });
  input.dispatchEvent(new A.window.Event('change'));
  return until(() => /เชื่อมต่อข้อมูลกลางอยู่/.test(A.text('#errorbar')), 3000, 'restore blocked');
}).then(() => {
  // 10. รหัสผิด: เชื่อมต่อไม่สำเร็จ ไม่บันทึกค่า
  return device('เครื่อง ค').then(C => {
    C.click('btn-shared'); C.set('sh-url', URL); C.set('sh-key', 'wrong'); C.set('sh-by', 'ค'); C.click('sh-connect');
    return until(() => /ไม่สำเร็จ/.test(C.status()), 3000, 'bad key').then(() => {
      assert.ok(/รหัสเข้าถึงไม่ถูกต้อง/.test(C.status()), C.status());
      assert.strictEqual(C.window.localStorage.getItem('rj2-shared-key'), null);
      assert.deepStrictEqual(C.errors, []); C.close();
    });
  });
}).then(() => {
  // 11. ลบใบเสนอราคา (#47): ถามก่อน (มีเลขบันทึก = เตือน) · Sheet ทำเครื่องหมายลบ · อีกเครื่องหายตามเมื่อซิงก์
  let asked = ''; A.window.confirm = m => { asked = m; return true; };
  A.set('quote-hist', 'W002-70'); A.click('quote-delete');
  assert.ok(asked.indexOf("ลบใบ W002-70?") === 0 && asked.indexOf("มีเลขบันทึก ภย. 0006/2569") > 0 && asked.indexOf("ลบจากข้อมูลกลาง") > 0, asked);
  assert.ok(![].some.call(A.$('quote-hist').options, o => o.value === 'W002-70'), 'gone on A');
  return until(() => (quoteRow('W002-70') || {})['ลบแล้ว'] === 'ลบ', 5000, 'delete pushed');
}).then(() => B.sync()).then(() => {
  /* ข้อ 37 (19 พ.ย. 69): เลขของใบที่ลบกลับมาเป็นเลขว่าง ใช้ใหม่ได้ */
  assert.deepStrictEqual([].map.call(B.$('quote-hist').options, o => o.value).filter(Boolean), ['W001-70', '__head', 'gap:W002-70']);
  assert.strictEqual(counter('W'), 'W003-70', 'next number unchanged');
  assert.ok(rows('บันทึกการแก้').some(r => /เครื่อง ก ลบ quote W002-70/.test(r[1] + ' ' + r[2] + ' ' + r[3] + ' ' + r[4])), 'logged');
  // ผู้ดูแลกู้คืนใน Sheet (ลบคำว่า ลบ): ทุกเครื่องเห็นใบกลับมา
  const t = srv.tab('ใบเสนอราคา'), head = t.v[0], row = t.v.find(r => r[head.indexOf('id')] === 'W002-70'); row[head.indexOf('ลบแล้ว')] = '';
  return A.sync().then(() => assert.ok([].some.call(A.$('quote-hist').options, o => o.value === 'W002-70'), 'restored on A'));
}).then(() => {
  /* 12. ออกเลขล่วงหน้า (พี่โอม 29 พ.ย. 69 · PO ให้บริษัทที่ไม่ให้ยืมยา): ล็อกเลขไว้ เลขถัดไปใน Sheet ไม่กระโดด แล้วข้ามเลขที่ล็อกเมื่อเดินมาถึง */
  const reserves = () => srv.calls.filter(c => c === 'reserve').length;
  let asked = ''; B.window.confirm = m => { asked = m; return true; };
  return B.sync().then(() => B.openMemo('W001-70')).then(() => {
    const el = B.$('memo-box').querySelector('[data-f="pNo"]'); el.value = '9/2569'; el.dispatchEvent(new B.window.Event('input', { bubbles: true }));
    const before = reserves();
    return B.exportP().then(ok => {
      assert.ok(ok, 'advance number exported: ' + B.memoMsg());
      assert.ok(/^ออกเลขล่วงหน้า ภย\. 0009\/2569/.test(asked) && /เลขถัดไปยังเป็น 0007\/2569/.test(asked), 'asked first, padded to 4 digits: ' + asked);
      assert.strictEqual(B.pNo(), '0009/2569', 'field padded');
      assert.strictEqual(counter('ภย'), '0007/2569', 'counter does not jump');
      assert.strictEqual(reserves(), before, 'no reserve for an advance number');
      assert.ok(/เลขถัดไป ภย\. 0007\/2569/.test(B.memoMsg()), 'next number shown stays in sequence: ' + B.memoMsg());
      return until(() => (quoteRow('W001-70') || {})['เลข ภ.'] === 'ภย.0009/2569', 5000, 'advance number pushed');
    });
  }).then(() => A.sync()).then(() => A.openMemo('W002-70')).then(() => {
    const set = v => { const el = A.$('memo-box').querySelector('[data-f="pNo"]'); el.value = v; el.dispatchEvent(new A.window.Event('input', { bubbles: true })); };
    set('0007/2569');
    return A.exportP().then(ok => {
      assert.ok(ok, 'in-sequence number still works: ' + A.memoMsg());
      assert.strictEqual(counter('ภย'), '0008/2569');
      set('0009/2569');                                   /* เลขที่ล็อกไว้ของอีกใบ (สูงกว่าเลขถัดไป) */
      return A.exportP();
    }).then(ok => {
      assert.ok(!ok, 'locked number refused');
      assert.ok(/0009\/2569 ออกไปแล้ว \(ล่วงหน้า\) กับใบ W001-70/.test(A.memoMsg()) && /ใช้เลข 0008\/2569/.test(A.memoMsg()), A.memoMsg());
      set('0008/2569');
      return A.exportP();
    }).then(ok => {
      assert.ok(ok, A.memoMsg());
      assert.strictEqual(counter('ภย'), '0010/2569', 'counter skips the locked 0009');
      /* ผู้ดูแลตั้งเลขถัดไปใน Sheet เองไปตรงเลขที่ล็อก: ส่งออกเลขนั้นไม่ได้ */
      rows('เลขที่').find(r => r[0] === 'ภย')[1] = '0009/2569';
      return A.sync();
    }).then(() => A.openMemo('W002-70')).then(() => { set('0009/2569'); return A.exportP(); }).then(ok => {
      assert.ok(!ok, 'locked number refused at the counter too');
      assert.ok(/ใช้เลข 0010\/2569/.test(A.memoMsg()), A.memoMsg());
      return until(() => A.errors.filter(e => /^alert: ยังไม่ได้ส่งออก/.test(e)).length === 5, 2000, 'last refusal pops up');
    });
  });
}).then(() => {
  /* 13. รย. / รยว. คนละเล่ม (#69): เปลี่ยนชนิดของใบที่ออกแล้ว ต้องได้เลขถัดไปของเล่มใหม่ ไม่ใช่เลขเดิมของอีกเล่ม */
  const I = A.inside, w = A.window, box = A.$('ry-box'), q = s => box.querySelector(s);
  const add = (s, v) => srv.tab('เลขที่').v.push([s, v, '', 'ทดสอบ']);
  add('รย', '1403/2569'); add('รยว', '0073/2569');
  const kind = v => { const el = q('[data-rf="kind"]'); el.value = v; el.dispatchEvent(new w.Event('change', { bubbles: true })); };
  const no = () => q('[data-rf="rNo"]').value;
  const out = () => { A.click(q('[data-ract="export"]')); return until(() => /^(ส่งออกแล้ว|ยังไม่ได้ส่งออก)/.test(I.get('ryState').msg), 4000, 'export รย.').then(() => I.get('ryState').msg); };
  const saved = n => I.get('memoSet').ry[n];
  return A.sync().then(() => {
    const st = I.get('state'), row = (id, n) => ({ id: id, name: 'TEST ' + id, date: 20261211, ym: 202612, price: 10, qty: 1, value: 10, no: n, company: 'บริษัท ทดสอบ จำกัด', inv: 'IV1' });
    st.lookups = Object.assign({ med: {}, dc: {}, reg: {}, planByYear: {} }, st.lookups || {}, { po: [row('N1', 'PN1'), row('N2', 'PN2'), row('N3', 'PN3')] });
    I.get('ryState').open = true; w.confirm = () => { throw new Error('no question expected'); };
    I.get('ryPick')('PN1'); kind('drug'); assert.strictEqual(no(), '1403/2569');
    return out();
  }).then(m => {
    assert.ok(/^ส่งออกแล้ว: รย\.1403/.test(m), m); assert.strictEqual(counter('รย'), '1404/2569');
    kind('non');
    assert.strictEqual(no(), '0073/2569', 'type changed after export: next number of the รยว. book');
    assert.ok(/ยังเป็น รย\.1403\/2569 อยู่จนกว่าจะส่งออก/.test(q('#ry-sum').textContent), 'says it is not changed yet');
    assert.ok(saved('PN1').kind === 'drug' && saved('PN1').rNo === '1403/2569', 'saved record untouched before export');
    kind('drug'); assert.strictEqual(no(), '1403/2569', 'changed back: its own number again');
    kind('non'); return out();
  }).then(m => {
    assert.ok(/^ส่งออกแล้ว: รยว\.0073/.test(m) && /เลขถัดไป รยว\. 0074\/2569/.test(m), m);
    assert.strictEqual(counter('รยว'), '0074/2569'); assert.strictEqual(counter('รย'), '1404/2569', 'other book not moved');
    assert.ok(saved('PN1').kind === 'non' && saved('PN1').issued.r === 'รยว', 'record now in the รยว. book');
    I.get('ryPick')('PN2'); kind('non'); assert.strictEqual(no(), '0074/2569', 'next รยว.'); kind('drug'); assert.strictEqual(no(), '1404/2569', 'next รย.');
    return out();
  }).then(m => {
    assert.ok(/^ส่งออกแล้ว: รย\.1404/.test(m), m); assert.strictEqual(counter('รยว'), '0074/2569');
    /* เลขที่ล็อกไว้ของใบหนึ่งในเล่ม รย. ไม่ล็อกเลขเดียวกันในเล่ม รยว. ระหว่างเปลี่ยนชนิด */
    assert.ok(I.get('shUsedBy')('รย', '1404/2569', {}) && !I.get('shUsedBy')('รยว', '1404/2569', {}), 'number held in its own book only');
    /* ใบเก่าที่ไม่มีช่อง issued.r ใช้ชนิดที่บันทึกไว้ */
    delete saved('PN2').issued.r; I.get('ryPick')('PN2'); kind('non'); assert.strictEqual(no(), '0074/2569', 'older record without the book stamp');
  });
}).then(() => {
  /* 14. ขึ้นปี พ.ศ. ใหม่ (#70): เลข 0001 ของปีใหม่เป็นเลขใหม่ตามปกติ ไม่ใช่เลขล่วงหน้า · เลขปีเก่ายังออกต่อได้ */
  const I = A.inside, J = B.inside, asked = [], set = (p, v) => { const el = p.$('memo-box').querySelector('[data-f="pNo"]'); el.value = v; el.dispatchEvent(new p.window.Event('input', { bubbles: true })); };
  const day = iso => { [I, J].forEach(x => x.set('todayIso', () => iso)); }, real = I.get('todayIso'), start = '0021/2569'; rows('เลขที่').find(r => r[0] === 'ภย')[1] = start;
  const take = (p, s, no) => p.inside.get('shTake')(s, no, { doc: 'ไม่มีใบนี้' }).then(() => 'ok', e => e.message);
  [A, B].forEach(p => { p.window.confirm = m => { asked.push(p.name + ': ' + m); return false; }; });
  day('2026-12-30');
  return A.sync().then(() => B.sync()).then(() => take(A, 'ภย', '0001/2570')).then(m => {
    assert.ok(asked.length === 1 && /ออกเลขล่วงหน้า ภย\. 0001\/2570/.test(asked[0]) && counter('ภย') === start, 'before 1 Jan: still an advance number, book not moved · ' + m);
    asked.length = 0; day('2027-01-04');
    assert.strictEqual(I.get('memoNextNo')('ภย', 2570), '0001/2570');
    return take(A, 'ภย', '0001/2570');
  }).then(m => {
    assert.strictEqual(m, 'ok'); assert.deepStrictEqual(asked, [], 'first number of the year: no question');
    assert.strictEqual(counter('ภย'), '0002/2570', 'shared counter moves to the new year');
    assert.strictEqual(counter('ภย 2569'), start, 'last year kept in its own row');
    return take(B, 'ภย', '0001/2570');   /* เครื่อง ข ยังไม่ได้ดึงข้อมูล */
  }).then(m => {
    assert.ok(/เพิ่งออกเลข ภย\. · เลขถัดไปคือ 0002\/2570/.test(m), 'same first number on another device is refused · ' + m);
    return B.sync();
  }).then(() => {
    assert.strictEqual(J.get('memoNextNo')('ภย', 2570), '0002/2570');
    assert.strictEqual(J.get('memoNextNo')('ภย', 2569), start, 'a document still dated last year continues last year');
    return take(B, 'ภย', start);
  }).then(m => {
    assert.strictEqual(m, 'ok'); assert.deepStrictEqual(asked, []);
    assert.strictEqual(I.get('shNoCmp')(counter('ภย 2569'), start), 1, 'last year moved on'); assert.strictEqual(counter('ภย'), '0002/2570', 'this year not moved');
    return take(A, 'ภย', '0009/2570');
  }).then(m => {
    assert.ok(asked.length === 1 && /เลขถัดไปในข้อมูลกลางคือ 0002\/2570/.test(asked[0]) && counter('ภย') === '0002/2570', 'a skipped number still asks · ' + m); asked.length = 0;
    /* เล่มปีงบ (ขย.) ขึ้นปีใหม่ 1 ต.ค. ไม่ใช่ 1 ม.ค. */
    return take(A, 'ขย', '0001/2571').then(() => { assert.ok(asked.length === 1 && /\/2570$/.test(counter('ขย')), 'ขย. 2571 in January is an advance number'); asked.length = 0; day('2027-10-01'); return take(A, 'ขย', '0001/2571'); });
  }).then(m => {
    assert.strictEqual(m, 'ok'); assert.deepStrictEqual(asked, []); assert.strictEqual(counter('ขย'), '0002/2571'); assert.ok(/\/2570$/.test(counter('ขย 2570')));
    [I, J].forEach(x => x.set('todayIso', real));
  });
}).then(() => {
  /* 15. เลข ขก. (#68 · ข้อ 54): เล่มเดียวใช้ทุกเครื่อง จองก่อนสร้างไฟล์ เครื่องที่ช้ากว่าได้เลขถัดไป */
  const be = A.inside.get('memoBE')(), n = x => '00' + x + '/' + be, asked = [];
  srv.tab('เลขที่').v.push(['ขก', n(80), '', 'ทดสอบ']);
  const no = p => p.$('memo-over').querySelector('[data-gf="no"]'), msg = p => p.inside.get('memoState').msg;
  const out = p => { p.inside.get('memoState').msg = ''; p.click(p.$('memo-over').querySelector('[data-act="g-memo"]')); return until(() => /^(ส่งออกแล้ว|ยังไม่ได้ส่งออก)/.test(msg(p)), 4000, 'export ขก.').then(() => msg(p)); };
  [A, B].forEach((p, i) => { p.window.confirm = m => { asked.push(m); return p.say !== false; }; });
  return A.sync().then(() => B.sync()).then(() => {
    [[A, 'W900-70'], [B, 'W901-70']].forEach(x => { const I = x[0].inside; I.get('quoteHist').docs.unshift({ no: x[1], series: 'W', company: 'บริษัท ทดสอบ จำกัด', date: be - 543 + '-12-15', lines: [{ id: 'X' + x[1], name: 'DRUG', qty: 1000, price: 200 }] }); I.get('memoOpen')(x[1]); });
    assert.strictEqual(no(A).value, n(80)); assert.strictEqual(no(B).value, n(80));
    A.say = false; A.click(A.$('memo-over').querySelector('[data-act="g-memo"]')); return wait(100);
  }).then(() => {
    assert.strictEqual(counter('ขก'), n(80), 'cancelled at the ภย. question: number not used'); A.say = true; return out(A);
  }).then(m => {
    assert.ok(m.indexOf('ส่งออกแล้ว: ขก0080-' + be) === 0, m); assert.strictEqual(counter('ขก'), n(81)); return out(B);
  }).then(m => {
    assert.ok(/เพิ่งออกเลข ขก\./.test(m), m); assert.strictEqual(no(B).value, n(81), 'slower device gets the next number'); return out(B);
  }).then(m => {
    assert.ok(m.indexOf('ส่งออกแล้ว: ขก0081-' + be) === 0, m); assert.strictEqual(counter('ขก'), n(82)); return out(A);
  }).then(m => {
    assert.ok(m.indexOf('ส่งออกแล้ว: ขก0080-' + be) === 0, 'printing again keeps its number · ' + m); assert.strictEqual(counter('ขก'), n(82));
    assert.ok(asked.every(x => /^ยังไม่ได้ส่งออก ภย/.test(x)), asked.join('\n'));
    return wait(200);
  });
}).then(() => {
  /* ข้อ 4, 6, 8, 12 (2 ครั้ง) = ยังไม่ได้ส่งออก มีหน้าต่างแจ้ง 5 ครั้ง นอกนั้นต้องไม่มี error */
  const popups = A.errors.filter(e => /^alert: ยังไม่ได้ส่งออก/.test(e));
  assert.strictEqual(popups.length, 5, popups.join('\n'));
  assert.deepStrictEqual(A.errors.filter(e => popups.indexOf(e) < 0), []); assert.deepStrictEqual(B.errors.filter(e => !/เพิ่งออกเลข ขก\./.test(e)), []);
  const log = rows('บันทึกการแก้').map(r => r[1] + ' ' + r[2] + ' ' + r[3] + ' ' + r[4]);
  assert.ok(log.some(l => /^เครื่อง ข ออกเลข ภย 0006\/2569/.test(l)), log.join('\n'));
  console.log('all shared-store checks passed · Sheet log rows: ' + log.length + ' · downloads A ' + A.downloads.length + ', B ' + B.downloads.length);
  A.close(); B.close(); process.exit(0);
}).catch(err => {
  console.error(err && err.stack || err);
  [A, B].forEach(p => p && p.errors.length && console.error(p.name, p.errors));
  process.exit(1);
});
