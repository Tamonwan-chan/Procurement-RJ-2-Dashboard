/* Word memo exports (ภย. / ภว. · ขย. / ขว. · ย. / ยว. · รย. / รยว.): build each one from made-up people and items,
   unzip the .docx and check the layout rules พี่โอม asked for (table widths, alignment, spacing, signature blocks).
   No HIS files and no real names: runs anywhere.   Usage: node memo-test.js   (exits 1 on a failed check)
   When a rule changes on purpose, change the matching check here in the same commit. */
var h = require('./harness');
var XLSX = require('xlsx');

var fails = 0, passes = 0, scope = '';
function ok(cond, msg){ if(cond) passes++; else { fails++; console.log('  FAIL ' + scope + ': ' + msg); } }
function eq(a, b, msg){ ok(a === b, msg + ' (got ' + JSON.stringify(a) + ', want ' + JSON.stringify(b) + ')'); }

/* ---- made-up data ---- */
var PEOPLE = [
  { id:'a', name:'นางสาวทดสอบหนึ่ง    นามสกุลหนึ่ง', pos:'เภสัชกรชำนาญการ', roles:{ chair:1, committee:1 } },
  { id:'b', name:'นายทดสอบสอง     นามสกุลสอง', pos:'เภสัชกรชำนาญการ', roles:{ chair:1, committee:1 } },
  { id:'c', name:'นางทดสอบสาม      สาม', pos:'เจ้าพนักงานเภสัชกรรมชำนาญงาน', roles:{ committee:1 } },
  { id:'h', name:'นางสาวหัวหน้า   ทดสอบ   ', pos:'เภสัชกรชำนาญการพิเศษ', roles:{} },          /* trailing spaces on purpose */
  { id:'d', name:'นายผู้อำนวยการ   ทดสอบ', pos:'ผู้อำนวยการโรงพยาบาล', roles:{} }
];
var PNG = [137,80,78,71,13,10,26,10,0,0,0,13,73,72,68,82,0,0,0,1,0,0,0,1,8,6,0,0,0,31,21,196,137,0,0,0,13,73,68,65,84,120,156,99,248,15,0,0,1,1,0,5,24,216,77,0,0,0,0,73,69,78,68,174,66,96,130];
function lines(){
  return [1, 2, 3, 4].map(function(i){
    /* only item 4 is long (XML escaping): four long names in the narrow DKSH / Zuellig column fill the page and leave no filler row */
    return { id:'T000' + i, name:'TEST ITEM ' + i + (i === 4 ? ' "QUOTED" & <ANGLE> 15.5"-16.5"' : ''), unit:'ชิ้น', stock:i, rate:i * 3, pack:'1 ชิ้น',
      qty:i * 10, price:220, ref:i === 4 ? '' : 210, last:200, gpu:'G' + i, tpu:'T' + i, unspsc:'4214' + i };
  });
}
function memoData(layout){
  return { pNo:'0104/2569', pDate:'2026-10-27', kNo:'0005/2570', kDate:'2026-10-28', yDate:'2026-11-13', bill:'INV-1', billDate:'2026-11-10',
    lines:lines(), committee:['a', 'b', 'c'], head:'h', officer:'c', supHead:'h', exec:'h', director:'d', days:5, layout:layout, planRef:'ที่ ทด 1/2569' };
}
var WANT_TOTAL = '22,000.00';    /* (10 + 20 + 30 + 40) × 220 */

/* ---- reading the .docx ---- */
function blobBytes(w, blob){
  return new Promise(function(res, rej){
    var fr = new w.FileReader(); fr.onload = function(){ res(Buffer.from(fr.result)); }; fr.onerror = rej; fr.readAsArrayBuffer(blob);
  });
}
function unzip(buf){
  var cfb = XLSX.CFB.read(buf, { type:'buffer' }), out = {};
  cfb.FullPaths.forEach(function(p, i){ var e = cfb.FileIndex[i]; if(e.type === 2) out[p.replace(/^Root Entry\//, '')] = Buffer.from(e.content); });
  return out;
}
function kids(el, tag){ return [].filter.call(el.childNodes, function(n){ return n.nodeName === tag; }); }
function kid(el, tag){ return kids(el, tag)[0] || null; }
function attr(el, tag, a){ var n = el && el.getElementsByTagName(tag)[0]; return n ? n.getAttribute(a || 'w:val') : null; }
/* paragraph text with \t for tabs and \n for line breaks */
function ptext(p){
  var s = '';
  (function walk(n){ [].forEach.call(n.childNodes, function(c){
    if(c.nodeName === 'w:t') s += c.textContent; else if(c.nodeName === 'w:tab' && n.nodeName === 'w:r') s += '\t'; else if(c.nodeName === 'w:br') s += '\n'; else walk(c);
  }); })(p);
  return s;
}
function pInfo(p){
  var pPr = kid(p, 'w:pPr'), ind = pPr && kid(pPr, 'w:ind');
  return { text:ptext(p), jc:attr(pPr, 'w:jc'), left:ind && +ind.getAttribute('w:left') || 0, hang:ind && +ind.getAttribute('w:hanging') || 0,
    first:ind && +ind.getAttribute('w:firstLine') || 0, tabs:pPr ? [].map.call(pPr.getElementsByTagName('w:tab'), function(t){ return t.getAttribute('w:val') + ':' + t.getAttribute('w:pos'); }) : [],
    pageBreak:!!(pPr && kid(pPr, 'w:pageBreakBefore')), frame:pPr && kid(pPr, 'w:framePr') ? kid(pPr, 'w:framePr').getAttribute('w:yAlign') : '', el:p };
}
function tInfo(t){
  var pr = kid(t, 'w:tblPr'), grid = [].map.call(kid(t, 'w:tblGrid').getElementsByTagName('w:gridCol'), function(g){ return +g.getAttribute('w:w'); });
  return { el:t, w:+attr(pr, 'w:tblW', 'w:w'), ind:+(attr(pr, 'w:tblInd', 'w:w') || 0), grid:grid,
    rows:kids(t, 'w:tr').map(function(tr){
      return { head:!!tr.getElementsByTagName('w:tblHeader')[0], h:attr(tr, 'w:trHeight'),
        cells:kids(tr, 'w:tc').map(function(tc){
          var pr = kid(tc, 'w:tcPr');
          return { text:kids(tc, 'w:p').map(ptext).join('\n'), v:attr(pr, 'w:vAlign'), span:+(attr(pr, 'w:gridSpan') || 1),
            jc:kids(tc, 'w:p').map(function(p){ return pInfo(p).jc; })[0], noTop:!!(pr && pr.getElementsByTagName('w:top')[0]), paras:kids(tc, 'w:p').map(pInfo) };
        }) };
    }) };
}
function parse(w, files){
  var xml = files['word/document.xml'].toString('utf8'), dom = new w.DOMParser().parseFromString(xml, 'application/xml');
  ok(!dom.getElementsByTagName('parsererror').length, 'document.xml is well-formed XML');
  ['[Content_Types].xml', '_rels/.rels', 'word/styles.xml', 'word/settings.xml', 'word/_rels/document.xml.rels'].forEach(function(f){
    ok(!!files[f], 'has ' + f);
    if(files[f]) ok(!new w.DOMParser().parseFromString(files[f].toString('utf8'), 'application/xml').getElementsByTagName('parsererror').length, f + ' is well-formed');
  });
  var body = dom.getElementsByTagName('w:body')[0];
  return { xml:xml, paras:kids(body, 'w:p').map(pInfo), tables:kids(body, 'w:tbl').map(tInfo) };
}
function find(paras, re){ return paras.filter(function(p){ return re.test(p.text); })[0]; }
function sum(a){ return a.reduce(function(x, y){ return x + y; }, 0); }

/* ---- checks shared by ภย. and ขย. ---- */
function checkItemTable(t, layout){
  eq(t.w, 10916, 'item table width');
  eq(t.ind, -998, 'item table indent');
  eq(sum(t.grid), t.w, 'columns add up to the table width');
  var body = t.rows.filter(function(r){ return !r.head; }), items = body.slice(0, 4);
  ok(t.rows[0].head, 'first row repeats as the header');
  ok(t.rows[0].cells.every(function(c){ return c.v === 'center'; }), 'header cells centred vertically');
  ok(body.every(function(r){ return r.cells.every(function(c){ return c.v === 'top'; }); }), 'body cells aligned to the top');
  ok(items.every(function(r){ return r.cells.length === t.grid.length; }), 'item rows have one cell per column');
  var cols = t.rows[0].cells.length;
  eq(cols, 7 + 1 + 1 + (layout === 'other' ? 0 : 1) + 1, 'column count for layout ' + layout + ' (item 4 has no ราคากลาง, so the last-price column shows)');
  ok(items.every(function(r){ return r.cells.every(function(c, i){ return i === 1 || c.jc === 'center'; }); }), 'every cell except the item name is centred');
  eq(items[3].cells[1].text, 'TEST ITEM 4 "QUOTED" & <ANGLE> 15.5"-16.5"', 'item name survives XML escaping');
  ok(/วงเงิน\s*\((ไม่รวม|รวม) VAT\)/.test(t.rows[0].cells[cols - 1].text.replace(/\n/g, ' ')), 'last header is วงเงิน');
  if(layout === 'zuellig') ok(/ไม่รวม VAT/.test(t.rows[0].cells[cols - 1].text), 'Zuellig วงเงิน excludes VAT');
  else eq(find(body.map(function(r){ return { text:r.cells.map(function(c){ return c.text; }).join('|') }; }), /^รวมจำนวนเงินทั้งสิ้น/).text.split('|')[1], WANT_TOTAL, 'grand total');
  var words = body[body.length - 1].cells[0];
  ok(/^จำนวนรวม 4 รายการ รวมเป็นเงินทั้งสิ้น\t\(.+บาท.*\)$/.test(words.text), 'amount in words line');
  eq(words.paras[0].tabs.join(), 'right:' + (10916 - 160), 'amount in words tabbed to the right edge');
}
function checkCommittee(paras){
  var rows = paras.filter(function(p){ return /^\d\. .+\tตำแหน่ง/.test(p.text); });
  eq(rows.length, 3, 'three committee lines');
  if(rows.length !== 3) return;
  ok(rows.every(function(r){ return r.tabs.join() === rows[0].tabs.join() && r.left === rows[0].left; }), '"ตำแหน่ง" lines up on all three lines');
  eq(rows[0].tabs[1], 'right:' + (11906 - 2880), 'role tabbed to the right margin');
  ok(/^1\. .+\tตำแหน่ง {1,4}\S.*\tประธานกรรมการ$/.test(rows[0].text) && /\tกรรมการ$/.test(rows[2].text), 'roles: ประธานกรรมการ, กรรมการ, กรรมการ');
  ok(rows.every(function(r){ return !/ \t/.test(r.text); }), 'no space left before a tab (names trimmed)');
  ok(rows[0].left <= 1418, 'committee indent at most the paragraph indent');
}
function checkHead(paras, no, dateRe){
  var d = find(paras, /^ที่ /);
  ok(d && d.text.indexOf(no) >= 0, 'number ' + no + ' in the header');
  ok(d && dateRe.test(d.text), 'date spaced like a printed memo');
}

var GOT = {};
h.load({ inside:true }).then(function(p){
  var w = p.window, I = p.inside;
  if(!I) throw new Error('harness inside hook missing');
  w.TextEncoder = w.TextEncoder || require('util').TextEncoder;
  var set = I.get('memoSeed')();
  set.people = PEOPLE; set.garuda = { ext:'png', bytes:PNG, cx:914400, cy:914400 };
  I.set('memoSet', set);

  var jobs = [];
  [['W', 'drug'], ['WM', 'non']].forEach(function(sk){
    ['other', 'dksh', 'zuellig'].forEach(function(layout){
      var doc = { no:sk[0] + '009-70', series:sk[0], company:'บริษัท ทดสอบ จำกัด', lines:[] };
      ['P', 'K', 'Y'].forEach(function(m){
        var name = m + ' ' + sk[0] + ' ' + layout;
        jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemo' + m)(doc, memoData(layout))); })
          .then(function(buf){ GOT[name] = { m:m, kind:sk[1], layout:layout, files:unzip(buf) }; }, function(e){ GOT[name] = { err:e }; }));
      });
    });
  });
  /* รย. from one made-up delivery */
  var g = { no:'R001', date:20261115, company:'บริษัท ทดสอบ จำกัด', inv:'INV-9', rows:[
    { id:'T0001', name:'TEST ITEM 1', qty:10, value:1000.5 }, { id:'T0002', name:'TEST ITEM 2', qty:5, value:499.5 }, { id:'T0003', name:'SKIPPED', qty:1, value:999 }] };
  var ry = { no:'R001', kind:'drug', rNo:'0007/2569', rDate:'2026-11-16', kNo:'0005/2570', kDate:'2026-10-28', company:g.company, bill:g.inv, billDate:'2026-11-10',
    inspect:'2026-11-15', subj:'รายงานผลการตรวจรับยาและเวชภัณฑ์', cat:'หมวดค่าวัสดุ', committee:['a', 'b', 'c'], skip:{ 2:1 } };
  jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoR')(g, ry)); })
    .then(function(buf){ GOT.R = { m:'R', files:unzip(buf) }; }, function(e){ GOT.R = { err:e }; }));

  /* funding source (question 44, 25 Nov 2026): ขย. item 4 and the รย. body say เงินงบประมาณ when picked; default stays เงินบำรุง */
  var FUND = {}, kb = memoData('other'); kb.fund = 'budget';
  var rb = JSON.parse(JSON.stringify(ry)); rb.fund = 'budget';
  jobs.push(Promise.resolve().then(function(){ return Promise.all([blobBytes(w, I.get('buildMemoK')({ no:'W009-70', series:'W', company:'บริษัท ทดสอบ จำกัด', lines:[] }, kb)), blobBytes(w, I.get('buildMemoR')(g, rb))]); })
    .then(function(bufs){ FUND.k = unzip(bufs[0]); FUND.r = unzip(bufs[1]); }, function(e){ FUND.err = e; }));
  /* one item delivered in two lots = one item, quantities and values added (#57, 25 Nov 2026) */
  var LOT = {}, g2 = { no:'R002', date:20261125, company:'บริษัท ทดสอบ จำกัด', inv:'INV-8', rows:[
    { id:'T0001', name:'TEST ITEM 1', qty:200, value:3600 }, { id:'T0001', name:'TEST ITEM 1', qty:100, value:1800 }, { id:'T0002', name:'TEST ITEM 2', qty:15, value:2475 }] };
  var ry2 = JSON.parse(JSON.stringify(ry)); ry2.no = 'R002'; ry2.skip = {}; ry2.skipId = {};
  LOT.rows = I.get('ryRows')(g2, ry2); LOT.total = I.get('ryTotal')(g2, ry2);
  var ry3 = JSON.parse(JSON.stringify(ry2)); ry3.skipId = { 'id:T0001':1 }; LOT.skipped = I.get('ryRows')(g2, ry3);
  jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoR')(g2, ry2)); })
    .then(function(buf){ LOT.files = unzip(buf); }, function(e){ LOT.err = e; }));

  /* ย. to a state seller (#59): GPO / Red Cross order form + Garuda cover letter; drugs and non-drugs, plus budget money and 45 days */
  var GOV = {}, govDoc = function(series){ return { no:series + '011-70', series:series, company:'องค์การเภสัชกรรม', lines:[] }; };
  var gb = memoData('other'); gb.fund = 'budget'; gb.yDays = 45; gb.yOrg = 'ศูนย์บริการโลหิตแห่งชาติ สภากาชาดไทย';
  [['drug', govDoc('W'), memoData('other')], ['non', govDoc('WM'), memoData('other')], ['budget', govDoc('W'), gb]].forEach(function(x){
    jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoYGov')(x[1], x[2])); })
      .then(function(buf){ GOV[x[0]] = unzip(buf); }, function(e){ GOV[x[0]] = { err:e }; }));
  });
  GOV.form = ['องค์การเภสัชกรรม', 'ศูนย์บริการโลหิตแห่งชาติ สภากาชาดไทย', 'บริษัท ทดสอบ จำกัด'].map(I.get('memoYFormOf'));
  GOV.org = ['องค์การเภสัชกรรม', 'สภากาชาดไทย', 'ศูนย์บริการโลหิตแห่งชาติ สภากาชาดไทย'].map(I.get('memoYOrgOf'));
  /* ขย. to the Red Cross: "ซื้อจาก" takes the agency name of the ย. form, not the short company name (his note 22 Dec 69) */
  var rcD = memoData('other'); rcD.yForm = 'gov'; rcD.yOrg = I.get('memoYOrgOf')('สภากาชาดไทย');
  jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoK')({ no:'W013-70', series:'W', company:'สภากาชาดไทย', lines:[] }, rcD)); })
    .then(function(buf){ GOV.rcK = unzip(buf); }, function(e){ GOV.rcK = { err:e }; }));

  /* installment purchase (#60): ภย. / ขย. / main ย. say "ส่งมอบเป็นงวด ๆ" by the fiscal-year end; batch orders ย.<ขย. no>.1, .2 carry their own quantities */
  var INST = {}, instD = memoData('other'), instDoc = { no:'W012-70', series:'W', company:'บริษัท ทดสอบ จำกัด', lines:[] };
  instD.inst = true; instD.amt = { base:'stale', total:'1.00' };   /* a typed main-order total must not leak into a batch */
  instD.calls = [{ qty:{ T0001:4, T0003:10 }, date:'2026-12-02', days:5, signer:'h' }, { qty:{ T0002:20, T0001:6 }, days:7 }];
  INST.end = I.get('instEndOf')(instD); INST.noSlash = I.get('instNo')({ kNo:'0005' }, 1);
  INST.c1 = I.get('instCallD')(instD, 0); INST.c2 = I.get('instCallD')(instD, 1);
  INST.left = instD.lines.map(function(l){ return I.get('instLeft')(instD, l); });
  [['P', 'buildMemoP', instD], ['K', 'buildMemoK', instD], ['Y', 'buildMemoY', instD], ['C1', 'buildMemoY', INST.c1], ['C2', 'buildMemoY', INST.c2]].forEach(function(x){
    jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get(x[1])(instDoc, x[2])); })
      .then(function(buf){ INST[x[0]] = unzip(buf); }, function(e){ INST[x[0]] = { err:e }; }));
  });

  /* totals typed on the screen (question 48): an ex-VAT typed, VAT follows; a stale entry (items changed) falls back to the calculated values */
  var amtD = memoData('dksh'), amtAuto = I.get('memoTotalsAuto')(amtD), AMT = {};
  amtD.amt = { base:I.get('memoAmtBase')(amtAuto), ex:'20,561.00' };
  AMT.t = I.get('memoTotals')(amtD);
  var stale = memoData('dksh'); stale.amt = { base:'1|1', ex:'1' }; AMT.stale = I.get('memoTotals')(stale);
  jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoK')({ no:'W009-70', series:'W', company:'บริษัท ทดสอบ จำกัด', lines:[] }, amtD)); })
    .then(function(buf){ AMT.files = unzip(buf); }, function(e){ AMT.err = e; }));

  /* purchases over 100,000 / 500,000 (#68, v4.0): ขก. and the appointment order, samples ขก.0018/69, ขก.0076 and คำสั่งแต่งตั้ง; thresholds include the exact amount */
  var OVER = {}, overD = function(total, no, date){
    var d = memoData('other'); d.lines = [{ id:'T0001', name:'TEST ITEM 1', unit:'กล่อง', qty:100, price:total / 100, ref:210 }];
    d.officer = 'b'; d.g = { no:no || '', date:date || '', ref:['a', 'b', 'c'], spec:['b', 'a', 'c'], buy:['c', 'b', 'a'] }; return d;
  };
  OVER.lv = [99999.99, 100000, 499999.99, 500000].map(function(v){ return I.get('overLv')({ total:v }); });
  var overNon = overD(600000, '0076/2569', '2026-11-10'); overNon.fund = 'budget';
  [['g100', 'G', 'W', overD(150000)], ['g500', 'G', 'W', overD(600000, '0076/2569', '2026-11-10')], ['gnon', 'G', 'WM', overNon],
   ['o100', 'GO', 'W', overD(150000, '', '2026-11-10')], ['o500', 'GO', 'W', overD(600000, '', '2026-11-10')]].forEach(function(x){
    jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemo' + x[1])({ no:x[2] + '013-70', series:x[2], company:'บริษัท ทดสอบ จำกัด', lines:[] }, x[3])); })
      .then(function(buf){ OVER[x[0]] = unzip(buf); }, function(e){ OVER[x[0]] = { err:e }; }));
  });
  /* ขย. from 500,000 (his edited ขย.0103/2570, 29 Dec 69 · Q&A 2.93): new item 8 with the purchase committee; below that nothing changes */
  var K5 = {}, k5two = overD(600000), k5none = overD(600000), k5dk = overD(600000); k5none.g = null; k5dk.layout = 'dksh';
  k5two.lines = [k5two.lines[0], { id:'T0002', name:'TEST ITEM 2', unit:'กล่อง', qty:1, price:5 }];
  [['under', 'W', overD(499999)], ['one', 'W', overD(500000)], ['dksh', 'W', k5dk], ['two', 'W', k5two], ['non', 'WM', overD(600000)], ['none', 'W', k5none]].forEach(function(x){
    jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoK')({ no:x[1] + '014-70', series:x[1], company:'บริษัท ทดสอบ จำกัด', lines:[] }, x[2])); })
      .then(function(buf){ K5[x[0]] = unzip(buf); }, function(e){ K5[x[0]] = { err:e }; }));
  });
  /* long names wrap by whole words (#83): the estimate must not be short, or the last table row drops to a new page */
  scope = 'line estimate';
  eq(I.get('linesTw')('METFORMIN HYDROCHLORIDE 1 G + VILDAGLIPTIN 50 MG (DEMO BRAND)', 1500, 28), 6, 'six lines in a narrow column, as Word prints it');
  eq(I.get('linesTw')('TEST ITEM 1', 2100, 28), 1, 'short name stays on one line');
  /* ภย. from 500,000 (his ภย.0679/2569): page 2 with the 56 (2) (ค) reason and every committee; one list when price and specification have the same people */
  var P5 = {}, p5same = overD(600000), p5typed = overD(600000), p5none = overD(600000); p5same.g.spec = p5same.g.ref.slice(); p5typed.g.pWhy = 'เหตุผลพิมพ์เอง'; p5none.g = null;
  [['under', 'W', overD(499999)], ['apart', 'W', overD(500000)], ['same', 'W', p5same], ['non', 'WM', overD(600000)], ['typed', 'W', p5typed], ['none', 'W', p5none]].forEach(function(x){
    jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoP')({ no:x[1] + '015-70', series:x[1], company:'บริษัท ทดสอบ จำกัด', lines:[] }, x[2])); })
      .then(function(buf){ P5[x[0]] = unzip(buf); }, function(e){ P5[x[0]] = { err:e }; }));
  });
  /* ภ.พิเศษ (#68): samples 0018 ภ.พิเศษ/2569 (announced price) and 0042 ภ.พิเศษ/2569 (last purchase); mixed and no-price cases have no sample */
  var PP = {}, ppD = function(lines, g){
    var d = overD(150000); d.lines = lines.map(function(l, i){ return { id:'PP' + i, name:'ITEM ' + i, unit:'กล่อง', qty:100, price:500, ref:l[0], last:l[1], ppNo:l[2], ppDate:l[3], ppSrc:l[4] }; });
    Object.keys(g || {}).forEach(function(x){ d.g[x] = g[x]; }); return d;
  };
  var PPD = { ref:ppD([[600, 550]], { ppNo:'0018/2569', ppDate:'2026-03-05', ppAnn:'2025-09-18' }), last:ppD([['', 550, 'ย.817/2568', '2025-12-22']]),
    mix:ppD([[600, ''], ['', 550, '0817/2568', '2025-12-22'], ['', 520, '0817/2568', '2025-12-22'], [600, 510, '0901/2568', '2025-12-30', 'last']], { ppAnn:'2025-09-18' }), none:ppD([['', '']]),
    typed:ppD([['', '']], { ppOther:'ราคาที่ได้มาจากการสืบราคาจากท้องตลาด' }), reftyped:ppD([[600, ''], ['', '']], { ppAnn:'2025-09-18', ppOther:'ราคาที่ได้มาจากการสืบราคาจากท้องตลาด' }) };
  /* บก.06 (#68): same data as ภ.พิเศษ; samples PITAVASTATIN (1 item), CEFAZOLIN (7), GARDASIL (last purchase) */
  var BK = {}; PPD.ref.lines[0].pack = '1 กล่อง (100 เม็ด)'; PPD.mix.lines[1].pack = '1 กล่อง';
  Object.keys(PPD).forEach(function(key){
    jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoBK')({ no:'W014-70', series:'W', company:'บริษัท ทดสอบ จำกัด', lines:[] }, PPD[key])); })
      .then(function(buf){ BK[key] = unzip(buf); }, function(e){ BK[key] = { err:e }; }));
    jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoPP')({ no:'W014-70', series:'W', company:'บริษัท ทดสอบ จำกัด', lines:[] }, PPD[key])); })
      .then(function(buf){ PP[key] = unzip(buf); }, function(e){ PP[key] = { err:e }; }));
  });
  /* สย. (#68): sample สย.0019/2569; signed by the specification committee (set 2 of ขก.); the order cited defaults to the ภย. (question 60) */
  var SY = {}, syD = function(series, g){ var d = overD(150000); Object.keys(g || {}).forEach(function(x){ d.g[x] = g[x]; }); return [series, d]; };
  var SYD = { blank:syD('W'), typed:syD('W', { syNo:'0023/2570', syDate:'2026-12-20', syCmd:'ภย.0119/2570', syCmdDate:'2026-11-16' }), non:syD('WM') };
  Object.keys(SYD).forEach(function(key){
    jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoSY')({ no:SYD[key][0] + '015-70', series:SYD[key][0], company:'บริษัท ทดสอบ จำกัด', lines:[] }, SYD[key][1])); })
      .then(function(buf){ SY[key] = unzip(buf); }, function(e){ SY[key] = { err:e }; }));
  });

  /* แบบแสดงความบริสุทธิ์ใจ (#68): his 4 samples "07_…": with the ย. number for every purchase, price / specification committees from 100,000, buying committee from 500,000 (questions 57, 63) */
  var PU = {}, puD = function(series, total, g){ var d = overD(total); Object.keys(g || {}).forEach(function(x){ d.g[x] = g[x]; }); return [series, d]; };
  var PUD = { y:['y'].concat(puD('W', 5000)), ynon:['y'].concat(puD('WM', 5000)), ref:['ref'].concat(puD('W', 150000)), spec:['spec'].concat(puD('WM', 150000)), buy:['buy'].concat(puD('W', 600000)),
    typed:['ref'].concat(puD('W', 150000, { puWhat:'ซื้อหัวเรื่องพิมพ์เอง' })), empty:['ref'].concat(puD('W', 150000)) };
  PUD.y[2].kNo = '32/2570'; PUD.empty[2].g.ref = ['', '', '']; PUD.empty[2].officer = PUD.empty[2].supHead = '';
  Object.keys(PUD).forEach(function(key){
    jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoPU')({ no:PUD[key][1] + '017-70', series:PUD[key][1], company:'บริษัท ทดสอบ จำกัด', lines:[] }, PUD[key][2], PUD[key][0])); })
      .then(function(buf){ PU[key] = unzip(buf); }, function(e){ PU[key] = { err:e }; }));
  });

  /* สผ. (#68): sample สผ.0001/2569 (one item, price kept); from 500,000 only; offered / negotiated price per item (his note: default = old price, new price can be typed); both paragraphs can be typed */
  var SP = {}, spD = function(series, lines, g){
    var d = overD(600000); d.lines[0].pack = '1 กล่อง (30 SACHET)'; if(lines) d.lines = lines;
    Object.keys(g || {}).forEach(function(x){ d.g[x] = g[x]; }); return [series, d];
  };
  var two = function(){ return [{ id:'S1', name:'ITEM A', unit:'กล่อง', qty:100, price:3000 }, { id:'S2', name:'ITEM B', unit:'ขวด', qty:100, price:3000, spOld:'3000', spNew:'2900' }]; };
  var SPD = { same:spD('W', null, { spNo:'0001/2570', spDate:'2026-12-20' }), lower:spD('W'), two:spD('W', two()), typed:spD('W', null, { spP1:'ข้อความย่อหน้าแรกที่พิมพ์เอง', spP2:'ข้อความผลการต่อรองที่พิมพ์เอง' }), non:spD('WM') };
  SPD.lower[1].lines[0].spOld = '6000'; SPD.lower[1].lines[0].spNew = '5900';
  Object.keys(SPD).forEach(function(key){
    jobs.push(Promise.resolve().then(function(){ return blobBytes(w, I.get('buildMemoSP')({ no:SPD[key][0] + '016-70', series:SPD[key][0], company:'บริษัท ทดสอบ จำกัด', lines:[] }, SPD[key][1])); })
      .then(function(buf){ SP[key] = unzip(buf); }, function(e){ SP[key] = { err:e }; }));
  });

  return Promise.all(jobs).then(function(){
    Object.keys(GOT).forEach(function(name){
      var r = GOT[name]; scope = name;
      if(r.err){ ok(false, 'build threw: ' + (r.err.stack || r.err)); return; }
      var d = parse(w, r.files), P = d.paras;
      if(r.m !== 'Y'){
        ok(!!r.files['word/media/garuda.png'] && /media\/garuda\.png/.test(r.files['word/_rels/document.xml.rels'].toString()), 'Garuda image packed and linked');
      }
      if(r.m === 'P'){
        checkHead(P, (r.kind === 'drug' ? 'ภย' : 'ภว') + '.0104/2569', /วันที่ {7}27 {3}ตุลาคม {3}2569\t/);
        checkItemTable(d.tables[0], r.layout);
        checkCommittee(P);
        var hn = find(P, /^\t\(นางสาวหัวหน้า/);
        ok(hn && /ทดสอบ\)$/.test(hn.text), 'head of department name trimmed');
      }
      if(r.m === 'K'){
        checkHead(P, (r.kind === 'drug' ? 'ขย' : 'ขว') + '.0005/2570', /วันที่ {7}28 {3}ตุลาคม {3}2569\t/);
        var t = d.tables[0]; checkItemTable(t, r.layout);
        ok(t.rows.some(function(row){ return row.h && row.cells.every(function(c){ return c.noTop && c.text === ''; }); }), 'blank filler row (no top line) runs the table to the page end');
        var f4 = find(P, /^4\. วงเงิน/);
        ok(f4 && /\) เงินบำรุงโรงพยาบาล\S.* ปีงบประมาณ 2570$/.test(f4.text), 'item 4: เงินบำรุง by default');
        var buy = find(P, /^ซื้อจาก /); eq(buy && buy.left, 960, '"ซื้อจาก" lines up with the text after "2. "');
        ok(!!find(P.filter(function(x){ return x.pageBreak; }), /^3\. ราคากลาง/), 'item 3 starts a new page');
        checkCommittee(P);
        var sign = d.tables[1].rows[0].cells, right = sign[1].paras;
        ok(/^ลงชื่อ\.+\(เจ้าหน้าที่พัสดุ\)/.test(sign[0].text), 'left signature: เจ้าหน้าที่พัสดุ');
        eq(right[0].jc, 'center', 'right signature line centred in its cell');
        eq(right[1] && right[1].tabs.join(), 'center:1737', 'right name / position centred under the dotted line');
        ok(right[1] && /^\t\(นางสาวหัวหน้า {3}ทดสอบ\)\n\t\S/.test(right[1].text), 'right name trimmed, position below it');
        var dir = d.tables[2].rows[0].cells[1].text;
        ok(/^อนุมัติลงนามแล้ว\n{6}ลงนาม\.+\n\(นายผู้อำนวยการ {3}ทดสอบ\)/.test(dir), 'director block: ลงนาม on the 7th line');
      }
      if(r.m === 'Y'){
        var no = find(P, /^เลขที่  /); ok(no && no.text === 'เลขที่  ' + (r.kind === 'drug' ? 'ย' : 'ยว') + '.0005/2570', 'ย. number = ขย. number');
        var t = d.tables[0];
        eq(t.w, 10226, 'ย. table width'); eq(t.ind, -600, 'ย. table indent'); eq(sum(t.grid), 10226, 'ย. columns add up');
        var head = t.rows[0].cells.map(function(c){ return c.text.replace(/\n/g, ' '); });
        eq(head.some(function(x){ return /ไม่รวม VAT\)$/.test(x) && /^ราคาต่อ/.test(x); }), r.layout !== 'other', 'ex-VAT price column only for DKSH / Zuellig');
        ok(head[1] === (r.kind === 'drug' ? 'รายการยา' : 'รายการเวชภัณฑ์ที่มิใช่ยา'), 'item column title');
        var foot = t.rows[t.rows.length - 1].cells[0];
        eq(foot.paras[0].tabs.join(), 'right:' + (10226 - 160), 'amount in words tabbed to the right edge');
        ['2.1', '2.2'].forEach(function(n){
          var c = find(P, new RegExp('^' + n.replace('.', '\\.') + '\\t'));
          ok(c && c.left === 1620 && c.hang === 540, n + ': number, tab, wrapped lines in line with the first');
        });
        var dirCell = d.tables[1].rows[1].cells[0].text;
        ok(/^\n\nลงชื่อ\.+\n\(นายผู้อำนวยการ {3}ทดสอบ\)/.test(dirCell), 'director: two blank lines before ลงชื่อ');
        ok(/^\n\n\nลงชื่อ\.+ ผู้รับใบสั่งซื้อ/.test(d.tables[1].rows[1].cells[1].text), 'seller signature block');
        ok(!r.files['word/media/garuda.png'], 'no Garuda on ย.');
        ok(!!find(P, /ภายใน 5 วันทำการ โดยนับถัดจากวันที่ผู้ขายได้รับหนังสือสั่งซื้อนี้ ดังรายการต่อไปนี้$/), 'normal delivery: 5 working days');
      }
      if(r.m === 'R'){
        checkHead(P, 'รย.0007/2569', /วันที่ {7}16 {3}พฤศจิกายน {3}2569\t/);
        var body = find(P, /^ตามบันทึก/);
        ok(body && body.text.indexOf('ขย.0005/2570') >= 0 && body.text.indexOf('1,500.00') >= 0, 'refers to ขย. and totals only the ticked rows');
        ok(body && / รายการ ด้วยงบเงินบำรุงโรงพยาบาล\S.* ปีงบประมาณ 2570 หมวดงบดำเนินการ/.test(body.text), 'เงินบำรุง by default');
        ok(/\(นางสาวทดสอบหนึ่ง {4}นามสกุลหนึ่ง\)/.test(d.xml.replace(/<[^>]+>/g, '')), 'chair name in the signatures');
        eq(d.tables[0].ind, -431, 'payment box indent');
        ok(d.tables[0].rows.every(function(row){ return row.cells.every(function(c){ return c.v === 'top'; }); }), 'payment box cells aligned to the top');
      }
    });
    scope = 'funding source';
    if(FUND.err) ok(false, 'build threw: ' + (FUND.err.stack || FUND.err));
    else {
      var k4 = find(parse(w, FUND.k).paras, /^4\. วงเงิน/), rBody = find(parse(w, FUND.r).paras, /^ตามบันทึก/);
      ok(k4 && /\) ด้วยเงินงบประมาณ ปีงบประมาณ 2570$/.test(k4.text) && k4.text.indexOf('เงินบำรุง') < 0, 'ขย. item 4: "ด้วยเงินงบประมาณ ปีงบประมาณ …" like his sample');
      /* ตามแบบ รย.1384/2569 ที่พี่โอมส่ง (ตอบข้อ 50 · 29 พ.ย. 69): "ด้วยงบเงินงบประมาณ<ชื่อโรงพยาบาล> ปีงบประมาณ …" */
      ok(rBody && / รายการ ด้วยงบเงินงบประมาณโรงพยาบาล\S.* ปีงบประมาณ 2570 หมวดงบดำเนินการ/.test(rBody.text) && rBody.text.indexOf('เงินบำรุง') < 0, 'รย. body: ด้วยงบเงินงบประมาณ<hospital> like his รย.1384/2569');
    }
    scope = 'lots';
    eq(LOT.rows.length, 2, 'two lots of one item count as one item');
    ok(LOT.rows[0].qty === 300 && LOT.rows[0].value === 5400 && LOT.rows[0].lots === 2, 'quantity and value added across lots');
    eq(LOT.total, 7875, 'total unchanged');
    ok(LOT.skipped.length === 1 && LOT.skipped[0].id === 'T0002', 'unticking the item drops both lots');
    if(LOT.err) ok(false, 'build threw: ' + (LOT.err.stack || LOT.err));
    else { var lb = find(parse(w, LOT.files).paras, /^ตามบันทึก/); ok(lb && / จำนวน 2 รายการ /.test(lb.text), 'รย. body says 2 รายการ'); }
    scope = 'typed totals';
    eq(amtAuto.ex, 20560.75, 'DKSH ex-VAT = total ÷ 1.07 like the W sheet (his choice ข, question 48)');
    ok(AMT.t.ex === 20561 && AMT.t.vat === 1439 && AMT.t.total === 22000 && AMT.t.edited, 'typed ex-VAT used, VAT follows, total unchanged');
    ok(AMT.stale.ex === 20560.75 && !AMT.stale.edited, 'stale typed value ignored');
    if(AMT.err) ok(false, 'build threw: ' + (AMT.err.stack || AMT.err));
    else {
      var rowsT = parse(w, AMT.files).tables[0].rows.map(function(r){ return r.cells.map(function(c){ return c.text; }).join('|'); });
      ok(rowsT.indexOf('มูลค่าที่ไม่รวมภาษี|20,561.00') >= 0 && rowsT.indexOf('ภาษีมูลค่าเพิ่ม 7%|1,439.00') >= 0 && rowsT.indexOf('รวมจำนวนเงินทั้งสิ้น|22,000.00') >= 0, 'typed totals printed in the ขย. table');
    }
    scope = 'ย. state seller';
    eq(GOV.form.join(), 'gov,gov,co', 'form picked from the company name');
    eq(GOV.org.join(' | '), 'องค์การเภสัชกรรม | ศูนย์บริการโลหิตแห่งชาติ สภากาชาดไทย | ศูนย์บริการโลหิตแห่งชาติ สภากาชาดไทย', 'agency name from the company name');
    if(GOV.rcK.err) ok(false, 'Red Cross ขย. build threw: ' + (GOV.rcK.err.stack || GOV.rcK.err));
    else { var rcBuy = find(parse(w, GOV.rcK).paras, /^ซื้อจาก /); eq(rcBuy && rcBuy.text, 'ซื้อจาก ศูนย์บริการโลหิตแห่งชาติ สภากาชาดไทย', 'Red Cross ขย.: "ซื้อจาก" full agency name'); }
    ['drug', 'non', 'budget'].forEach(function(key){
      scope = 'ย. state seller ' + key;
      var f = GOV[key]; if(!f || f.err){ ok(false, 'build threw: ' + (f && f.err && (f.err.stack || f.err))); return; }
      var d = parse(w, f), P = d.paras, y = key === 'non' ? 'ยว' : 'ย', org = key === 'budget' ? 'ศูนย์บริการโลหิตแห่งชาติ สภากาชาดไทย' : 'องค์การเภสัชกรรม';
      var days = key === 'budget' ? 45 : 30, money = (key === 'budget' ? 'เงินงบประมาณ' : 'เงินบำรุง') + 'โรงพยาบาลราชวิถี 2 (รังสิต)';
      ok(!!f['word/media/garuda.png'] && /media\/garuda\.png/.test(f['word/_rels/document.xml.rels'].toString()), 'Garuda packed and linked');
      ok(/<wp:extent cx="1080000" cy="1080000"\/>/.test(d.xml), 'Garuda 3 cm high on the cover letter');
      var br = P.filter(function(p){ return p.pageBreak; });
      eq(br.length, 1, 'two pages: one page break');
      ok(br[0] && br[0].jc === 'center' && /<w:pageBreakBefore\/>.*?<w:drawing>/.test(d.xml), 'cover letter starts with the Garuda, centred');
      ok(!!find(P, new RegExp('^ใบสั่งซื้อยาและเวชภัณฑ์ ประเภท {10}' + (key === 'non' ? 'เวชภัณฑ์มิใช่ยา' : 'ยา') + '\\tเลขที่  ' + y + '\\.0005/2570\\t$')), 'order number = ขย. number');
      ok(!!find(P, /^ลงวันที่ {10}พฤศจิกายน {3}2569\tซื้อสำหรับ/), 'order date: month and year, day left blank');
      /* layout like the GPO order ย.0013/2570 that พี่โอม sent 4 Dec (#64) */
      var runs = function(p){ return [].map.call(p.el.getElementsByTagName('w:r'), function(r){
        var sz = r.getElementsByTagName('w:sz')[0], u = r.getElementsByTagName('w:u')[0], t = r.getElementsByTagName('w:t')[0];
        return { sz:sz ? +sz.getAttribute('w:val') : 0, b:!!r.getElementsByTagName('w:b')[0], u:u ? u.getAttribute('w:val') : '', t:t ? t.textContent : '', tab:!!r.getElementsByTagName('w:tab')[0] }; }); };
      ok(!!P[0].el.getElementsByTagName('w:drawing')[0] && /^ส่วนราชการ/.test(P[1].text), 'page 1 opens with the Garuda, then ส่วนราชการ');
      eq((d.xml.match(/<wp:docPr id="\d+"/g) || []).join(), '<wp:docPr id="2",<wp:docPr id="1"', 'two Garudas, unique picture ids');
      var hd = runs(P[1]);
      ok(hd[0].t === 'ส่วนราชการ' && hd[0].sz === 40 && hd[0].b, 'ส่วนราชการ bold size 20');
      ok(hd.slice(1).every(function(r){ return r.sz === 32 && r.u === 'dotted'; }) && hd[hd.length - 1].tab && P[1].tabs.join() === 'right:9617', 'ส่วนราชการ line: size 16, dotted to the right margin');
      ok([2, 3].every(function(i){ var r = runs(P[i]); return r.some(function(x){ return x.u === 'dotted'; }) && r.every(function(x){ return x.sz === 32 && (x.u === 'dotted' || x.b); }); }), 'ประเภท / เลขที่ / ลงวันที่ lines: bold labels, dotted values, size 16');
      var tot = find(P, /^รวมทั้งสิ้น  /); ok(tot && runs(tot).some(function(x){ return x.u === 'dotted' && /บาท/.test(x.t); }), 'รวมทั้งสิ้น: dotted line under the amount');
      var cond = P.filter(function(p){ return /^[1-4]\.\t/.test(p.text); });
      ok(cond.length === 4 && cond.every(function(p, i){ return p.text.charAt(0) === String(i + 1) && p.left === 720 && p.hang === 360; }), 'conditions numbered 1.–4. with hanging indent');
      ok(P.filter(function(p){ return !/^ส่วนราชการ/.test(p.text); }).every(function(p){ return runs(p).every(function(r){ return !r.t || r.sz === 32; }); }), 'all text outside the table is size 16 (both pages)');
      var foot = P.filter(function(p){ return p.frame; });
      ok(foot.length === 2 && foot.every(function(p){ return p.frame === 'bottom'; }) && /^กลุ่มงาน/.test(foot[0].text) && /^โทร\. /.test(foot[1].text), 'cover letter footer pinned to the bottom left');
      eq(P.filter(function(p){ return p.text === 'เรียน  ผู้อำนวยการ' + org; }).length, 2, 'addressed to the agency on both pages');
      var intro = find(P, /^ด้วย กลุ่มงาน/); ok(intro && intro.text.indexOf('โดยเงินประเภท ' + money + ' ') > 0, 'money type ' + money);
      var t = d.tables[0];
      eq(t.w, 10226, 'table width'); eq(sum(t.grid), 10226, 'columns add up'); eq(t.grid.length, 7, '7 columns like the sample');
      var head = t.rows[0].cells.map(function(c){ return c.text.replace(/\n/g, ' '); });
      eq(head.join('|'), 'ลำดับ ที่|รหัส GPU|รหัส UNSPSC|' + (key === 'non' ? 'รายการเวชภัณฑ์ที่มิใช่ยา' : 'รายการยา') + '|จำนวน|ราคาต่อหน่วย (รวม VAT)|วงเงิน (รวม VAT)', 'column order like the sample');
      var r1 = t.rows[1].cells.map(function(c){ return c.text; });
      ok(r1[1] === 'G1' && r1[2] === '42141' && r1[6] === '2,200.00', 'item row: GPU, UNSPSC, amount');
      var rowsT = t.rows.map(function(r){ return r.cells.map(function(c){ return c.text; }).join('|'); });
      ok(rowsT.indexOf('มูลค่าที่ไม่รวมภาษี|20,560.75') >= 0 && rowsT.indexOf('ภาษีมูลค่าเพิ่ม 7%|1,439.25') >= 0 && rowsT.indexOf('รวมจำนวนเงินทั้งสิ้น|' + WANT_TOTAL) >= 0, 'VAT = total ÷ 1.07 like the sample');
      ok(!!find(P, new RegExp('^รวมทั้งสิ้น  ' + WANT_TOTAL + ' บาท \\(')), 'total line under the table');
      ok(!!find(P, new RegExp('^2\\.\\tให้ส่งมอบภายในกำหนด ' + days + ' วัน นับตั้งแต่วันที่' + org + 'ได้รับใบสั่งซื้อ')), 'delivery ' + days + ' days, agency named');
      ok(!!find(P, new RegExp('^3\\.\\tรายการที่ไม่สามารถส่งมอบภายในกำหนด ' + days + ' วัน ' + org + 'ต้องแจ้ง')), 'late-item notice names the agency');
      ok(!!find(P, /^\t\(ลงนาม\)\.+ผู้สั่งซื้อ$/), 'orderer signature line');
      eq(P.filter(function(p){ return /^\t\(นายผู้อำนวยการ {3}ทดสอบ\)$/.test(p.text); }).length, 2, 'director signs both pages');
      ok(!!find(P, /^ที่ สธ 0332\/\tโรงพยาบาลราชวิถี 2 \(รังสิต\)$/), 'cover letter number left blank after "ที่ สธ 0332/"');
      ok(!!find(P, /^\tอำเภอธัญบุรี /), 'hospital address on two lines');
      ok(!!find(P, new RegExp('^เรื่อง  สั่งซื้อ' + (key === 'non' ? 'วัสดุเวชภัณฑ์ไม่ใช่ยา \\(เภสัช\\)' : 'ยา') + 'ด้วย' + money.replace(/[()]/g, '\\$&') + ' เลขที่ ' + y + '\\.0005/2570$')), 'cover letter subject');
      ok(!!find(P, /^สิ่งที่ส่งมาด้วย  ใบสั่งซื้อยาและเวชภัณฑ์ จำนวน 1 ฉบับ$/), 'enclosure line');
      ok(!!find(P, new RegExp('จำนวน 4 รายการ .*รวมเป็นเงินทั้งสิ้น ' + WANT_TOTAL + ' บาท')), 'cover letter: items and total');
      ok(!!find(P, /^โทร\. /), 'footer phone line');
    });

    /* installment purchase (#60) */
    scope = 'installment';
    var INST_TXT = 'โดยกำหนดส่งมอบภายในวันที่ 30 กันยายน 2570 ส่งมอบเป็นงวด ๆ ตามความต้องการของโรงพยาบาล และเบิกจ่ายตามจริง';
    eq(INST.end, '2027-09-30', 'deadline defaults to the fiscal-year end of the ขย. date');
    eq(INST.noSlash, '0005.2', 'batch number without a year part');
    eq(INST.left.join(), '0,0,20,40', 'left after both batches (10−4−6, 20−20, 30−10, 40)');
    ok(INST.c1.lines.length === 2 && INST.c1.yNo === '0005.1/2570' && INST.c1.director === 'h' && INST.c1.amt === null, 'batch 1: its items, number, signer; no typed total');
    ['P', 'K', 'Y', 'C1', 'C2'].forEach(function(key){
      scope = 'installment ' + key;
      var f = INST[key]; if(!f || f.err){ ok(false, 'build threw: ' + (f && f.err && (f.err.stack || f.err))); return; }
      var d = parse(w, f), P = d.paras, all = P.map(function(p){ return p.text; }).join('\n');
      if(key === 'P') ok(!!find(P, new RegExp('^รายละเอียดตามเอกสารที่แนบมา ' + INST_TXT + ' ทั้งนี้ขอเสนอแต่งตั้งคณะกรรมการ ดังต่อไปนี้$')), 'ภย.: delivery in batches by 30 Sep like ภย.0020');
      if(key === 'K'){
        ok(!!find(P, new RegExp('^5\\. กำหนดเวลา ' + INST_TXT + '$')), 'ขย. item 5 like ขย.0173');
        ok(!/วันทำการ โดยนับถัดจาก/.test(all), 'no "working days" deadline left in ขย.');
      }
      if(key === 'Y'){
        eq((find(P, /^เลขที่  /) || {}).text, 'เลขที่  ย.0005/2570', 'main order keeps the ขย. number');
        ok(!!find(P, new RegExp('^จำนวน 4 รายการ จึงให้ผู้ขายส่งของ ณ \\S+ \\S.* ' + INST_TXT + ' ดังรายการต่อไปนี้$')), 'main order: whole-year quantities, delivery in batches');
        ok(d.tables[0].rows.some(function(r){ return r.cells.map(function(c){ return c.text; }).join('|') === 'รวมจำนวนเงินทั้งสิ้น|' + WANT_TOTAL; }), 'main order total = whole year');
      }
      if(key === 'C1' || key === 'C2'){
        var one = key === 'C1', rowsT = d.tables[0].rows.map(function(r){ return r.cells.map(function(c){ return c.text; }).join('|'); });
        eq((find(P, /^เลขที่  /) || {}).text, 'เลขที่  ย.0005.' + (one ? 1 : 2) + '/2570', 'batch number ย.<ขย. no>.' + (one ? 1 : 2));
        if(one) ok(!!find(P, /^วันที่  2 ธันวาคม 2569$/), 'batch date');
        ok(!!find(P, new RegExp('^จำนวน 2 รายการ .* ภายใน ' + (one ? 5 : 7) + ' วันทำการ โดยนับถัดจากวันที่ผู้ขายได้รับหนังสือสั่งซื้อนี้ ดังรายการต่อไปนี้$')), 'batch: its own item count, normal working-day deadline');
        ok(all.indexOf('ส่งมอบเป็นงวด') < 0, 'batch does not repeat the whole-year wording');
        var items = d.tables[0].rows.slice(1).filter(function(r){ return /^\d+\.$/.test(r.cells[0].text); });
        eq(items.map(function(r){ return r.cells[1].text + ':' + r.cells[5].text.split('\n')[0]; }).join(),
          one ? 'TEST ITEM 1:4 ชิ้น,TEST ITEM 3:10 ชิ้น' : 'TEST ITEM 1:6 ชิ้น,TEST ITEM 2:20 ชิ้น', 'batch items and quantities in the main-order order');
        ok(rowsT.indexOf('รวมจำนวนเงินทั้งสิ้น|' + (one ? '3,080.00' : '5,720.00')) >= 0, 'batch total from its own quantities');
        var ref = find(P, /^ตามบันทึกเลขที่  /); ok(ref && ref.text.indexOf('ขย.0005/2570') > 0, 'batch refers to the same ขย.');
        var dirCell = d.tables[1].rows[1].cells[0].text;
        ok(one ? /\(นางสาวหัวหน้า/.test(dirCell) : /\(\.+\)\nผู้อำนวยการ/.test(dirCell), one ? 'batch signer picked for the batch' : 'no signer picked: blank name');
      }
    });

    /* "ใบที่ส่งออกแล้ว" search by memo number with the book name (#56, 25 Nov 2026) */
    scope = 'ซื้อเกิน 100,000';
    eq(OVER.lv.join(), '0,1,1,2', '100,000.00 and 500,000.00 exactly count as over');
    ['g100', 'g500', 'gnon', 'o100', 'o500'].forEach(function(key){
      scope = 'ซื้อเกิน 100,000 ' + key;
      var f = OVER[key]; if(f.err){ ok(false, 'build threw: ' + (f.err.stack || f.err)); return; }
      var P = parse(w, f).paras, big = key !== 'g100' && key !== 'o100', memo = key[0] === 'g';
      ok(!!f['word/media/garuda.png'], 'Garuda image packed');
      var rows = P.filter(function(x){ return /^\d\.\d .+\tตำแหน่ง/.test(x.text); }), heads = P.filter(function(x){ return /^\d\. คณะกรรมการ/.test(x.text); });
      eq(heads.length, big ? 3 : 2, 'number of committees'); eq(rows.length, big ? 9 : 6, 'three people in each');
      eq(rows.map(function(x){ return x.text.slice(0, 3); }).join(), '1.1,1.2,1.3,2.1,2.2,2.3' + (big ? ',3.1,3.2,3.3' : ''), 'members numbered by committee');
      ok(rows.every(function(x, i){ return (i % 3 ? /\tกรรมการ$/ : /\tประธานกรรมการ$/).test(x.text); }), 'first member chairs');
      ok(/ทดสอบหนึ่ง/.test(rows[0].text) && /ทดสอบสอง/.test(rows[3].text) && (!big || /ทดสอบสาม/.test(rows[6].text)), 'each committee keeps its own people');
      ok(/ราคาอ้างอิง\) \(ภายใน 5 วันทำการ\) ประกอบด้วย$/.test(heads[0].text) && /คุณลักษณะเฉพาะ \(ภายใน 5 วันทำการ\) ประกอบด้วย$/.test(heads[1].text), 'committees 1 and 2 within 5 working days');
      if(big) eq(heads[2].text, '3. คณะกรรมการซื้อโดยวิธีเฉพาะเจาะจง ประกอบด้วย', 'committee 3 only over 500,000');
      else ok(!P.some(function(x){ return /คณะกรรมการซื้อโดยวิธี/.test(x.text); }), 'no purchase committee under 500,000');
      var what = key === 'gnon' ? 'วัสดุเวชภัณฑ์ไม่ใช่ยา (เภสัช)' : 'ยา', money = big ? '600,000.00' : '150,000.00';
      ok(P.some(function(x){ return x.text.indexOf('คุณลักษณะเฉพาะการจัดซื้อ' + what) === 0; }), 'second subject line names what is bought');
      var b1 = find(P, memo ? /^ตามบันทึก/ : /^ด้วยโรงพยาบาล/);
      ok(b1 && b1.text.indexOf('จัดซื้อ' + what + ' จำนวน 1 รายการ ในวงเงิน ' + money + ' บาท (') > 0, 'items and amount from the ภย.');
      ok(b1 && b1.text.indexOf((key === 'gnon' ? 'ด้วยเงินงบประมาณ' : 'ด้วยเงินบำรุง') + 'ประจำปีงบประมาณ พ.ศ. 2570') > 0, 'funding source and fiscal year of the ภย. date');
      if(memo){
        ok(b1.text.indexOf('ที่ ' + (key === 'gnon' ? 'ภว' : 'ภย') + '.0104/2569 ลงวันที่ 27 ตุลาคม 2569 ผู้อำนวยการได้อนุมัติ') > 0, 'cites the ภย. number and date');
        if(key === 'g100') ok(/^ที่ {5,}\/25\d\d\tวันที่ {6,}[ก-๙.]+ {3}25\d\d\t$/.test(find(P, /^ที่ /).text), 'blank number and day left to fill in');
        else { var th = find(P, /^ที่ /).text; ok(/^ที่ {5,}\/2569\t/.test(th) && /วันที่ {7}10 {3}พฤศจิกายน {3}2569\t/.test(th) && th.indexOf('0076') < 0, 'number left blank even when the real one is noted (Q&A 2.76), date printed'); }
        ok(!/\t$/.test(find(P, /^เรื่อง/).text), 'full first subject line has no tab (it made an empty dotted line in Word)');
        var si = P.map(function(x){ return x.text; }).join('|');
        ok(/\(นายทดสอบสอง     นามสกุลสอง\)\|\tเภสัชกรชำนาญการ\|\tเจ้าหน้าที่พัสดุ\|/.test(si), 'signed by the procurement officer');
        ok(/\(นางสาวหัวหน้า   ทดสอบ\)\|\tเภสัชกรชำนาญการพิเศษ\|\tหัวหน้าเจ้าหน้าที่พัสดุ/.test(si), 'then the head of procurement');
      } else {
        ok(/^ที่ {5,}\/2569$/.test(find(P, /^ที่ /).text), 'order number left to fill in');
        ok(/^\tสั่ง  ณ วันที่ {6,}พฤศจิกายน  พ\.ศ\. 2569$/.test(find(P, /สั่ง  ณ/).text), 'day of the order left to fill in');
        ok(!!find(P, /กำหนดราคากลางให้เป็นไปตามหนังสือกรมบัญชีกลาง .*ว\.206/) && !!find(P, /กำหนดรายละเอียดคุณลักษณะเฉพาะให้แล้วเสร็จโดยเร็ว$/), 'duties of committees 1 and 2');
        var d3 = P.filter(function(x){ return x.text === 'โดยให้คณะกรรมการเจรจาตกลงราคากับผู้ประกอบการที่มีอาชีพขายหรือรับจ้างนั้นโดยตรง'; }).length;
        eq(d3, big ? 1 : 0, 'duty of committee 3 as in his HYRUAN order (Q&A 2.76), only over 500,000');
        ok(!!find(P, /^\t\(นายผู้อำนวยการ   ทดสอบ\)$/), 'signed by the director');
      }
    });

    Object.keys(PPD).forEach(function(key){
      scope = 'ภ.พิเศษ ' + key;
      var f = PP[key]; if(f.err){ ok(false, 'build threw: ' + (f.err.stack || f.err)); return; }
      var P = parse(w, f).paras, all = P.map(function(x){ return x.text; }).join('|').replace(/\u00a0/g, ' ');
      ok(!!f['word/media/garuda.png'], 'Garuda image packed');
      ok(/^ส่วนราชการ {2}คณะกรรมการกำหนดราคากลาง \(ราคาอ้างอิง\) กลุ่มงานเภสัชกรรม\t$/.test(find(P, /^ส่วนราชการ/).text), 'sent by the reference price committee');
      if(key === 'ref') ok(/^ที่ {2}0018 ภ\.พิเศษ\/2569\tวันที่ {7}5 {3}มีนาคม {3}2569\t$/.test(find(P, /^ที่ /).text), 'number before the book name, then the year');
      else ok(/^ที่ {5,}ภ\.พิเศษ\/25\d\d\tวันที่ {6,}[ก-๙.]+ {3}25\d\d\t$/.test(find(P, /^ที่ /).text), 'blank number and day left to fill in');
      ok(all.indexOf('รายงานกำหนดราคากลาง (ราคาอ้างอิง) ยา จำนวน ' + PPD[key].lines.length + ' รายการ') > 0, 'subject');
      ok(all.indexOf('ที่ ภย.0104/2569 ลงวันที่ 27 ตุลาคม 2569 ผู้อำนวยการได้อนุมัติให้ดำเนินการจัดซื้อยา') > 0 && all.indexOf('ด้วยเงินบำรุงประจำปีงบประมาณ พ.ศ. 2570 นั้น') > 0, 'cites the ภย. and its funding');
      ok(/ประธานกรรมการ\|\t\(นางสาวทดสอบหนึ่ง.*กรรมการ\|\t\(นายทดสอบสอง.*กรรมการ\|\t\(.*ทดสอบสาม.*ทราบ ดำเนินการ\|\tลงนาม\.+\|\t\(นายผู้อำนวยการ/.test(all), 'committee of ขก. item 1 signs, then the director');
      ok(all.indexOf('undefined') < 0, 'no undefined');
      var A = 'ราคาตามมาตรา 4 (3) ราคาตามประกาศราคากลางของคณะกรรมการพัฒนาระบบยาแห่งชาติ เรื่อง กำหนดราคากลาง ประกาศ ณ วันที่ 18 กันยายน 2568 ';
      var B = 'ราคาตามมาตรา 4 (5) ราคาที่เคยซื้อหรือจ้างครั้งหลังสุดภายในระยะเวลาสองปีงบประมาณ โดยใช้ราคาอ้างอิงจากใบสั่งซื้อ เลขที่ ย.0817/2568 ลงวันที่ 22 ธันวาคม 2568 ';
      if(key === 'ref') ok(all.indexOf('ในครั้งนี้ เนื่องจากไม่มีราคาตามมาตรา 4 (1) - (2) จึงใช้' + A + 'กำหนดราคากลาง เป็นเงิน 60,000.00 บาท (หกหมื่นบาทถ้วน) ตามแบบบก.06 ที่แนบมาพร้อมนี้') > 0, 'announced price: sentence as in 0018');
      if(key === 'last') ok(all.indexOf('ในครั้งนี้ เนื่องจากไม่มีราคาตามมาตรา 4 (1) - (4) จึงใช้' + B + 'กำหนดราคากลาง เป็นเงิน 55,000.00 บาท (ห้าหมื่นห้าพันบาทถ้วน) ตามแบบ') > 0, 'last purchase: sentence as in 0042, ย. number padded');
      if(key === 'mix'){
        ok(all.indexOf(A + 'จำนวน 1 รายการ เป็นเงิน 60,000.00 บาท และรายการที่ไม่มีราคาตามมาตรา 4 (1) - (4) จำนวน 3 รายการ ใช้' + B + 'และเลขที่ ย.0901/2568 ลงวันที่ 30 ธันวาคม 2568 เป็นเงิน 158,000.00 บาท รวมกำหนดราคากลาง เป็นเงิน 218,000.00 บาท') > 0, 'mixed: items and money of each source, one order cited once');
      }
      if(key === 'none') ok(/ในครั้งนี้ ใช้ราคาจาก \.+ กำหนดราคากลาง เป็นเงิน 50,000\.00 บาท/.test(all) && !/มาตรา 4 \([35]\)/.test(all), 'no price source: left to fill in, no section cited');
      if(key === 'typed') ok(all.indexOf('ในครั้งนี้ ใช้ราคาจาก ราคาที่ได้มาจากการสืบราคาจากท้องตลาด กำหนดราคากลาง เป็นเงิน 50,000.00 บาท') > 0, 'no price source: typed text printed (Q&A 2.76)');
      if(key === 'reftyped') ok(all.indexOf('เป็นเงิน 60,000.00 บาท และรายการที่ใช้ราคาจาก ราคาที่ได้มาจากการสืบราคาจากท้องตลาด จำนวน 1 รายการ เป็นเงิน 50,000.00 บาท รวมกำหนดราคากลาง เป็นเงิน 110,000.00 บาท') > 0, 'announced price + typed source: each with its money, then the total');
    });

    Object.keys(K5).forEach(function(key){
      scope = 'ขย. from 500,000: ' + key;
      var f = K5[key]; if(f.err){ ok(false, 'build threw: ' + (f.err.stack || f.err)); return; }
      var d = parse(w, f), P = d.paras, all = P.map(function(x){ return x.text; }).join('|'), mar = /<w:pgMar w:top="(\d+)"[^>]*w:bottom="(\d+)"/.exec(f['word/document.xml'].toString('utf8'));
      var com = P.filter(function(x){ return /^\d\. .*\tตำแหน่ง/.test(x.text); });
      ok(!/undefined|null|NaN/.test(all), 'no leftovers');
      if(key === 'under'){
        ok(/มาตรา ๕๖\(๒\)\(ข\)/.test(all) && /\|8\. ขออนุมัติแต่งตั้งคณะกรรมการตรวจรับพัสดุ ดังต่อไปนี้\|คณะกรรมการตรวจรับพัสดุ ประกอบด้วย\|/.test(all) && !/เชิญชวน/.test(all), 'below 500,000: old item 6 and 8');
        ok(com.length === 3 && /หากเห็นชอบขอได้โปรดอนุมัติให้ดำเนินการจัดซื้อ/.test(all) && mar[1] === '1247' && mar[2] === '1440', 'below 500,000: one committee, old closing and margins');
        return;
      }
      var what = key === 'non' ? 'วัสดุเวชภัณฑ์ไม่ใช่ยา (เภสัช)' : 'ยา', inv = 'รายละเอียดคุณลักษณะเฉพาะของ' + what + 'เอกสารประกอบหนังสือเชิญชวนและหนังสือเชิญชวนซื้อ' + what;
      ok(/มาตรา ๕๖\(๒\)\(ค\)/.test(all) && !/๕๖\(๒\)\(ข\)/.test(all), 'item 6 cites (ค)');
      ok(all.indexOf('|8. เอกสารประกอบหนังสือเชิญชวน|' + inv + '|' + (key === 'two' ? 'ยา จำนวน 2 รายการ' : 'TEST ITEM 1 จำนวน 100 กล่อง') + ' โดยวิธีเฉพาะเจาะจงเห็นควร' + inv +
        'ส่งให้ผู้ประกอบการผ่านทางระบบจัดซื้อจัดจ้างภาครัฐด้วยอิเล็กทรอนิกส์ (e-GP)|คณะกรรมการซื้อโดยวิธีเฉพาะเจาะจง ประกอบด้วย|1. ') > 0, 'item 8 as his yellow text');
      ok(/\|ขออนุมัติแต่งตั้งคณะกรรมการตรวจรับพัสดุ ดังต่อไปนี้\|1\. /.test(all), 'inspection committee follows, without a number');
      eq(com.length, 6, 'two committees');
      ok(/\tประธานกรรมการ$/.test(com[0].text) && /\tประธานกรรมการ$/.test(com[3].text), 'each has a chair');
      if(key === 'none') ok(/^1\. \.{5}/.test(com[0].text) && !/^1\. \.{5}/.test(com[3].text), 'nobody picked: dotted blanks');
      else ok(/ทดสอบสาม/.test(com[0].text) && /ทดสอบหนึ่ง/.test(com[2].text) && /ทดสอบหนึ่ง/.test(com[3].text), 'purchase committee from ขก., then the inspection committee');
      ok(/\|จึงเรียนมาเพื่อโปรดพิจารณา ให้ดำเนินการจัดซื้อตาม/.test(all) && mar[1] === '851' && mar[2] === '567', 'short closing and narrow margins');
    });
    Object.keys(P5).forEach(function(key){
      scope = 'ภย. from 500,000: ' + key;
      var f = P5[key]; if(f.err){ ok(false, 'build threw: ' + (f.err.stack || f.err)); return; }
      var P = parse(w, f).paras, all = P.map(function(x){ return x.text; }).join('|'), com = P.filter(function(x){ return /^\d\. .*\tตำแหน่ง/.test(x.text); }), pb = P.filter(function(x){ return x.pageBreak; });
      ok(!/undefined|null|NaN/.test(all), 'no leftovers');
      if(key === 'under'){ ok(com.length === 3 && !pb.length && /\|รายละเอียดตามเอกสารที่แนบมา ทั้งนี้ขอเสนอแต่งตั้ง/.test(all) && !/56 \(2\)/.test(all), 'below 500,000: unchanged'); return; }
      var what = key === 'non' ? 'วัสดุเวชภัณฑ์ไม่ใช่ยา (เภสัช)' : 'ยา';
      ok(pb.length === 1 && (key === 'typed' ? pb[0].text === 'เหตุผลพิมพ์เอง' : /^กำหนดส่งมอบภายใน \d+ วันทำการหลังจากผู้ขายได้รับใบสั่งซื้อ ด้วยจัดซื้อโดยวิธีเฉพาะเจาะจง มาตรา 56 \(2\) \(ค\) เนื่องจากเป็น/.test(pb[0].text) &&
        pb[0].text.indexOf('เนื่องจากเป็น' + what + 'ที่มีผู้ประกอบการ') > 0 && /และมีบริษัท ทดสอบ จำกัด เป็นผู้จำหน่ายแต่เพียงผู้เดียวในประเทศไทย$/.test(pb[0].text)), 'page 2 starts with delivery and reason');
      var one = key === 'same' || key === 'none';
      eq(com.length, one ? 9 : 12, 'committee lines');
      ok(one === /\|คณะกรรมการกำหนดราคากลาง \(ราคาอ้างอิง\) และคณะกรรมการกำหนดคุณลักษณะ \(ภายใน 5 วันทำการ\) ประกอบด้วย\|1\. /.test(all) && one !== /\|คณะกรรมการกำหนดคุณลักษณะ \(ภายใน 5 วันทำการ\) ประกอบด้วย\|/.test(all), 'one list only when the people are the same');
      ok(/\|คณะกรรมการซื้อโดยวิธีเฉพาะเจาะจง ประกอบด้วย\|1\. .*\|คณะกรรมการตรวจรับพัสดุ \(ภายใน \d+ วันทำการ\) ประกอบด้วย\|1\. .*\|จึงเรียนมาเพื่อโปรดพิจารณา และดำเนินการต่อไปด้วย/.test(all), 'purchase then inspection committee, closing');
      if(key !== 'none') ok(/ทดสอบสาม/.test(com[one ? 3 : 6].text), 'purchase committee as in ขย. item 8');
    });
    Object.keys(PUD).forEach(function(key){
      scope = 'แบบแสดงความบริสุทธิ์ใจ ' + key;
      var f = PU[key]; if(f.err){ ok(false, 'build threw: ' + (f.err.stack || f.err)); return; }
      var which = PUD[key][0], P = parse(w, f).paras, all = P.map(function(x){ return x.text; }).join('|'), who = P.filter(function(x){ return /^ข้าพเจ้า\t/.test(x.text); });
      ok(!f['word/media/garuda.png'], 'no Garuda (none in the samples)');
      ok(/ขอให้คำรับรองว่าไม่มีความเกี่ยวข้อง.*ประกาศกรมการแพทย์.*พ\.ศ\. 2560\|/.test(all) && /ที่เข้ามามีนิติสัมพันธ์ ข้าพเจ้าจะรายงานให้ทราบโดยทันที/.test(all), 'both statement paragraphs');
      eq(find(P, /^ขอให้คำรับรอง/).jc, 'thaiDistribute', 'statement justified');
      var W2 = [/^ข้าพเจ้า\t.*หัวหน้า.*\tหัวหน้าเจ้าหน้าที่พัสดุ$/, /^ข้าพเจ้า\t.*ทดสอบสอง.*\tเจ้าหน้าที่พัสดุ$/];
      if(which === 'y'){
        ok(all.indexOf('ความบริสุทธิ์ใจในการสั่งซื้อ\t' + (key === 'ynon' ? 'วัสดุวิทยาศาสตร์และการแพทย์' : 'ยา') + '\tเลขที่\t' + (key === 'ynon' ? 'ยว.0005/2570' : 'ย.0032/2570') + '\t|') === 0, 'heading with what is bought and the ย. / ยว. number, padded');
        ok(/\|ของหัวหน้าเจ้าหน้าที่พัสดุ และเจ้าหน้าที่พัสดุ\|/.test(all) && who.length === 2 && W2.every(function(re, i){ return re.test(who[i].text); }), 'head of supplies and supply officer declare');
        ok(!/กรรมการ/.test(all) && /ลงนาม[._]+หัวหน้าเจ้าหน้าที่พัสดุ\|\t\([^)|]*\)\|.*ลงนาม[._]+เจ้าหน้าที่พัสดุ\|\t\([^)|]*\)/.test(all), 'two signatures, no committee');
      } else {
        var t = { ref:'ของหัวหน้าพัสดุ เจ้าหน้าที่พัสดุ และคณะกรรมการกำหนดราคากลาง (ราคาอ้างอิง)', spec:'ของหัวหน้าพัสดุ เจ้าหน้าที่พัสดุ และคณะกรรมการกำหนดรายละเอียดคุณลักษณะเฉพาะ', buy:'ของคณะกรรมการซื้อโดยวิธีเฉพาะเจาะจง มาตรา 56 (2) ค' }[which];
        var what = key === 'typed' ? 'ซื้อหัวเรื่องพิมพ์เอง' : key === 'spec' ? 'ซื้อวัสดุวิทยาศาสตร์และการแพทย์' : 'ซื้อยา';
        eq(all.indexOf('แบบแสดงความบริสุทธิ์ใจในการจัดซื้อ|' + what + ' จำนวน 1 รายการ|ในการเปิดเผยข้อมูลความขัดแย้งทางผลประโยชน์|' + t + '|'), 0, 'four centred heading lines');
        ok(P.slice(0, 4).every(function(x){ return x.jc === 'center'; }), 'heading centred');
        var staff = which === 'buy' ? 0 : 2; eq(who.length, staff + 3, 'people declaring');
        ok(/\tประธานกรรมการ$/.test(who[staff].text) && /\tกรรมการ$/.test(who[staff + 1].text) && /\tกรรมการ$/.test(who[staff + 2].text), 'chair then two members');
        ok(/ลงนาม\.+หัวหน้าเจ้าหน้าที่พัสดุ/.test(all) === (staff > 0), 'supply staff sign except on the 56 (2) ค form');
        ok(/\|\t\(ลงชื่อ\)\.+ประธานกรรมการ\|/.test(all) && (all.match(/\(ลงชื่อ\)\.+กรรมการ/g) || []).length === 2, 'committee signatures');
        if(key === 'empty') ok(!/undefined|null/.test(all) && who.every(function(x){ return /^ข้าพเจ้า\t\t\S+$/.test(x.text); }) && (all.match(/\(\.{20,}\)/g) || []).length === 5, 'nobody picked: one dotted line to write on, dots under the signatures');
        else {
          ok(who[staff].text.indexOf({ ref:'ทดสอบหนึ่ง', spec:'ทดสอบสอง', buy:'ทดสอบสาม' }[which]) > 0, 'people of this committee, not another');
          if(staff) ok(W2.every(function(re, i){ return re.test(who[i].text); }), 'head of supplies and supply officer first');
          ok(/^ข้าพเจ้า\t\S+\t\S+\t/.test(who[staff].text) && who.every(function(x){ return x.tabs.join() === who[0].tabs.join(); }), 'first name and surname in their own columns, lined up');
        }
      }
    });
    Object.keys(SYD).forEach(function(key){
      scope = 'สย. ' + key;
      var f = SY[key]; if(f.err){ ok(false, 'build threw: ' + (f.err.stack || f.err)); return; }
      var P = parse(w, f).paras, all = P.map(function(x){ return x.text; }).join('|').replace(/\u00a0/g, ' '), what = key === 'non' ? 'วัสดุเวชภัณฑ์ไม่ใช่ยา (เภสัช)' : 'ยา';
      ok(!!f['word/media/garuda.png'], 'Garuda image packed');
      ok(/^ส่วนราชการ {2}คณะกรรมการกำหนดรายละเอียดคุณลักษณะเฉพาะ กลุ่มงานเภสัชกรรม\t$/.test(find(P, /^ส่วนราชการ/).text), 'sent by the specification committee');
      if(key === 'typed') ok(/^ที่ {2}สย\.0023\/2570\tวันที่ {7}20 {3}ธันวาคม {3}2569\t$/.test(find(P, /^ที่ /).text), 'number of its own book, fiscal year');
      else ok(/^ที่ {2}สย\. {6,}\/25\d\d\tวันที่ {6,}[ก-๙.]+ {3}25\d\d\t$/.test(find(P, /^ที่ /).text), 'blank number and day left to fill in');
      ok(all.indexOf('รายงานการกำหนดรายละเอียดคุณลักษณะเฉพาะซื้อ' + what + ' จำนวน 1 รายการ') > 0, 'subject');
      var cmd = key === 'typed' ? 'ภย.0119/2570 ลงวันที่ 16 พฤศจิกายน 2569' : (key === 'non' ? 'ภว' : 'ภย') + '.0104/2569 ลงวันที่ 27 ตุลาคม 2569';
      ok(new RegExp('\\|ตามคำสั่ง\\S.* ที่ ' + cmd.replace(/[.()\/]/g, '\\$&') + ' ผู้อำนวยการได้แต่งตั้งให้ผู้มีรายนามท้ายบันทึกนี้เป็นคณะกรรมการกำหนดรายละเอียดคุณลักษณะเฉพาะซื้อ').test(all), 'order cited: ' + (key === 'typed' ? 'typed' : 'the ภย. by default'));
      ok(all.indexOf(what + ' จำนวน 1 รายการ ในวงเงิน 150,000.00 บาท (หนึ่งแสนห้าหมื่นบาทถ้วน) ') > 0 && /ประจำปีงบประมาณ พ\.ศ\. 2570 นั้น\|/.test(all), 'amount, words and fiscal year');
      ok(all.indexOf('|ในการนี้ คณะกรรมการฯ ได้ดำเนินการกำหนดรายละเอียดคุณลักษณะเฉพาะซื้อ' + what + ' จำนวน 1 รายการ ดังกล่าวเสร็จเรียบร้อย ตามรายละเอียดที่แนบ|') > 0, 'second paragraph as in the sample');
      ok(!/จึงเรียนมา/.test(all), 'no closing line (none in the sample)');
      var raw = String(f['word/document.xml']).replace(/<w:tab\/>/g, '\t').replace(/<w:br\/>/g, '\n').replace(/<\/w:p>/g, '|').replace(/<[^>]+>/g, '');
      ok(/\|\(ลงชื่อ\)\.+ประธานกรรมการ\|\(นายทดสอบสอง[^)|]*\)\|\(ลงชื่อ\)\.+กรรมการ\n\(นางสาวทดสอบหนึ่ง[^)|]*\)\|\(ลงชื่อ\)\.+กรรมการ\n\([^)|]*ทดสอบสาม[^)|]*\)\|\tทราบ ดำเนินการ\|\tลงนาม\.+\|\t\(นายผู้อำนวยการ   ทดสอบ\)\|/.test(raw),
        'specification committee (chair, two members side by side) then the director');
      ok(all.indexOf('undefined') < 0, 'no undefined');
    });

    Object.keys(SPD).forEach(function(key){
      scope = 'สผ. ' + key;
      var f = SP[key]; if(f.err){ ok(false, 'build threw: ' + (f.err.stack || f.err)); return; }
      var P = parse(w, f).paras, all = P.map(function(x){ return x.text; }).join('|').replace(/\u00a0/g, ' '), non = key === 'non', what = non ? 'วัสดุเวชภัณฑ์ไม่ใช่ยา (เภสัช)' : 'ยา';
      ok(!!f['word/media/garuda.png'], 'Garuda image packed');
      ok(/^ส่วนราชการ {2}คณะกรรมการซื้อโดยวิธีเฉพาะเจาะจง กลุ่มงานเภสัชกรรม \S/.test(find(P, /^ส่วนราชการ/).text), 'sent by the purchase committee');
      if(key === 'same') ok(/^ที่ {2}สผ\.0001\/2570\tวันที่ {7}20 {3}ธันวาคม {3}2569\t$/.test(find(P, /^ที่ /).text), 'own book, fiscal year');
      else ok(/^ที่ {2}สผ\. {6,}\/25\d\d\tวันที่ {6,}[ก-๙.]+ {3}25\d\d\t$/.test(find(P, /^ที่ /).text), 'blank number and day left to fill in');
      ok(all.indexOf('รายงานการสรุปผลการพิจารณาราคาซื้อ จำนวน ' + SPD[key][1].lines.length + ' รายการ') > 0, 'subject as in the sample');
      if(key === 'typed') ok(all.indexOf('|ข้อความย่อหน้าแรกที่พิมพ์เอง|') > 0 && all.indexOf('|ข้อความผลการต่อรองที่พิมพ์เอง|') > 0 && !/ตามบันทึกข้อความขออนุมัติ|ต่อรองราคาแล้ว/.test(all), 'both paragraphs typed by hand replace the default text');
      else ok(new RegExp('\\|ตามบันทึกข้อความขออนุมัติซื้อ' + what.replace(/[()]/g, '\\$&') + 'ที่ ' + (non ? 'ขว' : 'ขย') + '\\.0005/2570 ลงวันที่ 28 ตุลาคม 2569 อนุมัติให้ดำเนินการจัดซื้อ' + what.replace(/[()]/g, '\\$&') +
        'จาก .*บริษัท ทดสอบ จำกัด.* ตามความในมาตรา 56 วรรคหนึ่ง \\(2\\) \\(ค\\) แห่งพระราชบัญญัติการจัดซื้อจัดจ้างและการบริหารพัสดุภาครัฐ พ\\.ศ\\. 2560 ดังรายการและราคาต่อไปนี้\\|').test(all), 'first paragraph from the ขย. (number, date, seller, section 56 (2) (ค))');
      if(key === 'two'){
        ok(all.indexOf('|1. ITEM A จำนวน 100 กล่อง ราคา 3,000.00 บาทต่อกล่อง เป็นเงิน 300,000.00 บาท (สามแสนบาทถ้วน)|2. ITEM B จำนวน 100 ขวด ราคา 3,000.00 บาทต่อขวด เป็นเงิน 300,000.00 บาท (สามแสนบาทถ้วน)|รวมเป็นเงินทั้งสิ้น 600,000.00 บาท (หกแสนบาทถ้วน)|') > 0, 'one line per item at the offered price, then the total');
        ok(all.indexOf('|ในการนี้ คณะกรรมการฯ ได้ดำเนินการต่อรองราคาแล้ว บริษัทยินดีลดราคาลงเหลือ เป็นเงินทั้งสิ้น 590,000.00 บาท (ห้าแสนเก้าหมื่นบาทถ้วน)|') > 0, 'one item lowered: new total');
      } else {
        ok(all.indexOf('|1. TEST ITEM 1 จำนวน 100 กล่อง (30 SACHET/กล่อง) ราคา 6,000.00 บาทต่อกล่อง เป็นเงิน 600,000.00 บาท (หกแสนบาทถ้วน)|') > 0 && !/รวมเป็นเงินทั้งสิ้น/.test(all), 'item line as in the sample (pack, unit price, amount in words)');
        if(key === 'lower') ok(all.indexOf('|ในการนี้ คณะกรรมการฯ ได้ดำเนินการต่อรองราคาแล้ว บริษัทยินดีลดราคาลงเหลือ 5,900.00 บาทต่อกล่อง เป็นเงิน 590,000.00 บาท (ห้าแสนเก้าหมื่นบาทถ้วน)|') > 0, 'price lowered: new unit price and total');
        else if(key !== 'typed') ok(all.indexOf('|ในการนี้ คณะกรรมการฯ ได้ดำเนินการต่อรองราคาแล้ว บริษัทไม่สามารถลดราคาลงได้อีก คงยืนยันราคาเดิม คือ 600,000.00 บาท (หกแสนบาทถ้วน)|') > 0, 'price kept: wording of the sample');
      }
      ok(/\|จึงเรียนมาเพื่อโปรดพิจารณา หากเห็นชอบขอได้โปรดอนุมัติให้ดำเนินการต่อไปด้วย จะเป็นพระคุณ\|\t\(ลงชื่อ\)\.+\|\t\(นางสาวหัวหน้า {3}ทดสอบ\s*\)\|\tเภสัชกรชำนาญการพิเศษ\|\tทราบ ดำเนินการ\|\tลงนาม\.+\|\t\(นายผู้อำนวยการ   ทดสอบ\)\|/.test(all),
        'closing, signed by the head (ภย. signer), then the director');
      ok(all.indexOf('undefined') < 0 && all.indexOf('NaN') < 0, 'no undefined / NaN');
    });

    Object.keys(PPD).forEach(function(key){
      scope = 'บก.06 ' + key;
      var f = BK[key]; if(f.err){ ok(false, 'build threw: ' + (f.err.stack || f.err)); return; }
      var txt = String(f['word/document.xml']).replace(/<w:tab\/>/g, '\t').replace(/<w:br\/>/g, '\n').replace(/<\/w:p>/g, '|').replace(/<[^>]+>/g, ''), D = PPD[key], n = D.lines.length;
      var has = function(s, msg){ ok(txt.indexOf(s) >= 0, msg); };
      ok(!f['word/media/garuda.png'], 'no Garuda on this form'); ok(txt.indexOf('undefined') < 0, 'no undefined');
      has('แบบ บก.06|ตารางแสดงวงเงินงบประมาณที่ได้รับจัดสรรและรายละเอียดค่าใช้จ่าย|การจัดซื้อจัดจ้างที่มิใช่งานก่อสร้าง|', 'form title');
      ok(txt.indexOf(n === 1 ? 'ซื้อยา ITEM 0 จำนวน 100 กล่อง โดยวิธีเฉพาะเจาะจง' : 'ซื้อยา จำนวน ' + n + ' รายการ โดยวิธีเฉพาะเจาะจง') > 0, 'project name: the item when there is one, else the count');
      ok(new RegExp('3\\.\\tวงเงินงบประมาณที่ได้รับจัดสรร +' + (n * 100 * 500).toLocaleString('en-US') + '\\.00 -\\tบาท').test(txt), 'budget = ภย. total');
      var sum = { ref:'60,000.00', last:'55,000.00', mix:'218,000.00', none:'50,000.00', typed:'50,000.00', reftyped:'110,000.00' }[key];
      ok(new RegExp('\\tเป็นเงิน +' + sum + ' -\\tบาท').test(txt), 'reference price total = ภ.พิเศษ');
      var rows = txt.split('ที่มาราคากลาง|')[1].split('6.\t')[0].match(/\d+\|ITEM \d[^|]*\|[^|]*\|[\d,.]+\|[\d,.]+\|[^|]*\|/g) || [];
      eq(rows.length, n, 'one row per item');
      var money = rows.reduce(function(a, r){ return a + Number(r.split('|')[4].replace(/,/g, '')); }, 0);
      eq(money, Number(sum.replace(/,/g, '')), 'rows add up to the total');
      ok(/6\.1 +นางสาวทดสอบหนึ่ง[^|]*\t[^|]+\t\|6\.2 +นายทดสอบสอง[^|]*\|6\.3 [^|]*ทดสอบสาม/.test(txt), 'reference price committee with positions');
      if(key === 'ref'){
        has('ณ วันที่  5 มีนาคม 2569', 'date of ภ.พิเศษ'); ok(/ราคา\/หน่วย \(ถ้ามี\) +600\.00 บาท \(100 เม็ด\/กล่อง\)\tบาท/.test(txt), 'unit price with pack for a single item');
        has('ราคาตามประกาศราคากลางของคณะกรรมการพัฒนาระบบยาแห่งชาติ เรื่อง กำหนดราคากลาง ลงวันที่ 18 กันยายน 2568\t|', 'source as in the samples');
        ok(/ราคากลางต่อหน่วย \(บาท\)/.test(txt) && /100 กล่อง\n\(100 เม็ด\/กล่อง\)\|600\.00\|60,000\.00\|ราคาตามประกาศฯ\|/.test(txt), 'item row');
      } else ok(/ณ วันที่ {8,}[ก-๙.]+ +25\d\d\t/.test(txt), 'day left to fill in');
      if(key === 'last'){
        has('ราคาที่เคยซื้อหรือจ้างครั้งหลังสุดภายในระยะเวลา 2 ปีงบประมาณ ตามหนังสือสั่งซื้อ เลขที่ ย.0817/2568 ลงวันที่ 22 ธันวาคม 2568 เนื่องจากไม่มีราคากลางตามประกาศคณะกรรมการพัฒนาระบบยาแห่งชาติ\t|', 'last purchase source');
        has('ราคาซื้อครั้งสุดท้ายต่อหน่วย (บาท)', 'column says last purchase'); ok(/\|ราคาซื้อครั้งหลังสุด\|/.test(txt) && !/ราคาตามประกาศฯ/.test(txt), 'row names the source really used');
      }
      if(key === 'mix'){ has('ลงวันที่ 18 กันยายน 2568 (1 รายการ) และราคาที่เคยซื้อ', 'mixed: count per source'); has('พัฒนาระบบยาแห่งชาติ (3 รายการ)\t|', 'mixed: second count'); ok(/ราคา\/หน่วย \(ถ้ามี\)\tบาท/.test(txt), 'no single unit price for several items'); }
      if(key === 'none') ok(!/ราคาตามประกาศ|ราคาที่เคยซื้อ/.test(txt), 'no source claimed');
      if(key === 'typed') ok(/อ้างอิง\)  ราคาที่ได้มาจากการสืบราคาจากท้องตลาด\t\|/.test(txt) && /\|ราคาที่ได้มาจากการสืบราคาจากท้องตลาด\|/.test(txt), 'typed source in item 5 and in the row (Q&A 2.76)');
      if(key === 'reftyped') ok(txt.indexOf('ลงวันที่ 18 กันยายน 2568 (1 รายการ) และราคาที่ได้มาจากการสืบราคาจากท้องตลาด (1 รายการ)') > 0, 'announced price + typed source, count each');
    });

    scope = 'history search';
    I.set('quoteHist', { slot:'_quotes', next:{}, docs:[
      { no:'W094-70', series:'W', company:'บริษัท เอ', date:'2026-11-20', lines:[{ id:'X1', name:'DRUG A' }], memo:{ kind:'drug', pNo:'0683/2569', kNo:'0032/2570', auto:{ p:false, k:false }, issued:{ p:{ no:'0683/2569' }, k:{ no:'0032/2570' } } } },
      { no:'WM010-70', series:'WM', company:'บริษัท บี', date:'2026-11-21', lines:[{ id:'X2', name:'GLOVE' }], memo:{ kind:'non', pNo:'0040/2569', kNo:'0012/2570', auto:{ p:false, k:true } } },
      { no:'W095-70', series:'W', company:'บริษัท ซี', date:'2026-11-22', lines:[{ id:'X3', name:'DRUG C' }], memo:{ kind:'drug', pNo:'0684/2569', kNo:'0033/2570', auto:{ p:true, k:true } } } ] });
    I.get('quoteHistFill')();
    var hs = p.document.getElementById('quote-hist'), hin = hs.parentNode.querySelector('input'), hl = hs.parentNode.querySelector('.combo-list');
    function hq(s){ hin.value = s; hin.dispatchEvent(new w.Event('input', { bubbles:true })); return [].map.call(hl.querySelectorAll('[data-i]'), function(x){ return x.textContent.split(' · ')[0]; }).join(); }
    ['ภย.0683', 'ภย0683', 'ภย 0683', 'ขย.0032', 'ย.0032'].forEach(function(s){ eq(hq(s), 'W094-70', s); });
    eq(hq('ภว.0040'), 'WM010-70', 'ภว. typed by hand');
    eq(hq('ขว.0012'), '', 'number filled in by the program, not exported: not matched');
    eq(hq('0684'), '', 'auto numbers never exported: not matched');
    ok(/ · ภย\.0683\/2569 · ขย\.0032\/2570$/.test(hs.options[0].textContent), 'memo numbers shown in the list');

    /* memo screen (#59): a GPO quote opens with the state-seller form; switching back shows the company fields */
    scope = 'memo screen state seller';
    I.get('quoteHist').docs.push({ no:'W096-70', series:'W', company:'องค์การเภสัชกรรม', date:'2026-12-01', lines:[{ id:'X4', name:'DRUG D', qty:2, price:10 }] });
    w.Element.prototype.scrollIntoView = w.Element.prototype.scrollIntoView || function(){};   /* jsdom has no scrolling */
    I.get('memoOpen')('W096-70');
    var mb = p.document.getElementById('memo-box'), sel = mb.querySelector('[data-f="yForm"]');
    ok(sel && sel.value === 'gov', 'GPO quote: state-seller form picked');
    ok(mb.querySelector('[data-f="yOrg"]') && mb.querySelector('[data-f="yOrg"]').value === 'องค์การเภสัชกรรม', 'agency field filled');
    ok(mb.querySelector('[data-f="yDays"]') && mb.querySelector('[data-f="yDays"]').value === '30', 'delivery 30 days');
    ok(!mb.querySelector('[data-f="bill"]'), 'company bill fields hidden');
    ok(/ใบสั่งซื้อ \+ หนังสือนำส่ง/.test(mb.querySelector('[data-act="exp-y"]').textContent), 'export button names both pages');
    sel.value = 'co'; sel.dispatchEvent(new w.Event('change', { bubbles:true }));
    ok(!!mb.querySelector('[data-f="bill"]') && !mb.querySelector('[data-f="yOrg"]'), 'switched to the company form');
    eq(I.get('qFind')('W096-70').memo.yForm, 'co', 'choice kept with the quote');

    /* memo screen (#60): tick "ส่งมอบเป็นงวด", type a batch, the left column and the batch total follow, over-ordering warns */
    scope = 'memo screen installment';
    I.get('quoteHist').docs.push({ no:'W097-70', series:'W', company:'บริษัท ทดสอบ จำกัด', date:'2026-12-01', lines:[{ id:'X5', name:'DRUG E', qty:100, price:10 }] });
    I.get('memoOpen')('W097-70');
    function fire(el, type){ el.dispatchEvent(new w.Event(type, { bubbles:true })); }
    ok(!mb.querySelector('[data-cq]') && !mb.querySelector('[data-f="instEnd"]'), 'off by default: no batch table');
    var cb = mb.querySelector('[data-f="inst"]'); cb.checked = true; fire(cb, 'change');
    var md = I.get('memoState').d, all1 = md.lines[0].qty;
    ok(md.inst && md.calls.length === 1, 'ticking adds the first batch');
    /* #63: a number the program filled in but nobody exported is not "already issued" (memo step 2 status, reuse / delete warnings) */
    scope = 'memo number status (#63)';
    var st = function(w2){ var el = mb.querySelector('.memo-st[data-st="' + w2 + '"]'); return el ? el.textContent : '(none)'; };
    eq(st('p'), 'ยังไม่ได้ส่งออก · เลขถัดไปที่โปรแกรมเติมให้', 'auto-filled ภย. number shows as not exported');
    ok(!/ออกบันทึกแล้ว/.test(I.get('quoteDocText')(I.get('qFind')('W097-70'))), 'reuse warning does not call an auto-filled number issued');
    var pn = mb.querySelector('[data-f="pNo"]'); pn.value = '0901/2569'; fire(pn, 'input');
    eq(st('p'), 'ยังไม่มีบันทึกว่าส่งออกเลขนี้', 'typed number: no export record yet');
    ok(/ภย\. 0901\/2569/.test(I.get('quoteDocText')(I.get('qFind')('W097-70'))), 'typed number still listed in the reuse warning (may be an old memo)');
    I.get('memoState').d.issued = { p:{ no:'0901/2569', at:'2026-12-02T03:00:00.000Z', by:'ทดสอบ' } }; I.get('memoStRefresh')();
    eq(st('p'), '✓ ส่งออกแล้ว 2 ธ.ค. 69 · ทดสอบ', 'exported number shows date and user');
    delete I.get('memoState').d.issued; scope = 'memo screen installment';
    ok(!!mb.querySelector('[data-act="exp-sy"]') && !!mb.querySelector('[data-f="syNo"]'), 'delivery-detail sheet (สย.) number field and export button in step 4');
    ok(mb.querySelector('[data-f="instEnd"]').value === '2027-09-30' || /-09-30$/.test(mb.querySelector('[data-f="instEnd"]').value), 'deadline field shows 30 Sep');
    var q0 = mb.querySelector('[data-cq="0"][data-li="0"]'); q0.value = '30'; fire(q0, 'input');
    eq(I.get('qFind')('W097-70').memo.calls[0].qty.X5, 30, 'batch quantity kept with the quote');
    ok(mb.querySelector('[data-left="0"]').textContent.indexOf(String(all1 - 30)) === 0, 'left = whole year − batch');
    eq(mb.querySelector('[data-ctot="0"]').textContent, '300.00', 'batch total');
    mb.querySelector('[data-act="call-add"]').click();
    var q1 = mb.querySelector('[data-cq="1"][data-li="0"]'); ok(!!q1 && /ย\.\S+\.2\//.test(mb.querySelector('[data-act="exp-c"][data-ci="1"]').textContent), 'second batch column, numbered .2');
    q1.value = String(all1); fire(q1, 'input');
    ok(/สั่งรวมทุกงวดเกินจำนวนที่ขอซื้อ/.test(p.document.getElementById('memo-sum').textContent), 'over-ordering warns');
    mb.querySelector('[data-act="call-del"]').click();
    eq(I.get('memoState').d.calls.length, 1, 'last batch removed');
    cb = mb.querySelector('[data-f="inst"]'); cb.checked = false; fire(cb, 'change');
    ok(!mb.querySelector('[data-cq]') && I.get('qFind')('W097-70').memo.calls.length === 1, 'unticking hides the table, batches kept');

    /* ขก. section on the memo screen (#68): appears at 100,000, third committee at 500,000, copy button, kept with the quote, people remembered for the next one */
    scope = 'memo screen ขก.';
    I.get('quoteHist').docs.push({ no:'W098-70', series:'W', company:'บริษัท ทดสอบ จำกัด', date:'2026-12-15', lines:[{ id:'X6', name:'DRUG F', qty:999, price:100 }] },
      { no:'W099-70', series:'W', company:'บริษัท ทดสอบ จำกัด', date:'2026-12-15', lines:[{ id:'X7', name:'DRUG G', qty:2000, price:100 }] });
    I.get('memoOpen')('W098-70');
    var ov = function(sel){ return mb.querySelector('#memo-over ' + sel); };
    ok(!!mb.querySelector('#memo-over') && !ov('*'), '99,900: no ขก. section');
    var qx = mb.querySelector('[data-l="qty"][data-i="0"]'); qx.value = '1000'; fire(qx, 'input');
    ok(!!ov('[data-act="g-memo"]') && !!ov('[data-act="g-order"]') && !ov('[data-gw="buy.0"]'), '100,000 typed: section appears with 2 committees');
    ok(mb.contains(qx), 'the box being typed in is not redrawn');
    qx.value = '5000'; fire(qx, 'input'); ok(!!ov('[data-gw="buy.0"]'), '500,000: third committee');
    ok(/ไม่ครบ 3 คน/.test(ov('#memo-over-warn').textContent) && /ยังไม่ได้ส่งออก ภย\./.test(ov('#memo-over-warn').textContent), 'warns: committees empty, ภย. not exported');
    ['a', 'b', 'c'].forEach(function(id, i){ var s1 = ov('[data-gw="ref.' + i + '"]'); s1.value = id; fire(s1, 'change'); });
    ok(/ภย\. \/ ภว\. และ ขย\. \/ ขว\. พิมพ์คณะกรรมการในส่วน ขก\./.test(p.document.getElementById('memo-sum').textContent) && !!ov('[data-gf="pWhy"]'), '500,000: warns that ภย. and ขย. print these committees, reason box shown');
    ov('[data-act="g-copy"]').click();
    ok(!/พิมพ์คณะกรรมการในส่วน ขก\./.test(p.document.getElementById('memo-sum').textContent), 'warning gone once every committee is filled');
    ok(ov('[data-gw="spec.1"]').value === 'b' && ov('[data-gw="buy.2"]').value === 'c', 'copy button fills the other committees');
    ok(!/ไม่ครบ 3 คน/.test(ov('#memo-over-warn').textContent), 'warning gone once filled');
    ok(ov('[data-gf="no"]').value === '' && /เว้นไว้เสมอ/.test(mb.textContent), 'no ขก. number filled in (Q&A 2.76)');
    var gn = ov('[data-gf="no"]'); gn.value = 'ขก.77/2569'; fire(gn, 'input');
    var saved = [], keepSave = I.get('saveBlob'); I.set('saveBlob', function(b, n){ saved.push(n); });
    ov('[data-act="g-memo"]').click(); ov('[data-act="g-order"]').click(); I.set('saveBlob', keepSave);
    ok(/^ขก0077-2569 ภย\S+ DRUG\.docx$/.test(saved[0]), 'ขก. file name: ' + saved[0]);
    ok(/^คำสั่งแต่งตั้งกรรมการ ภย\S+ DRUG\.docx$/.test(saved[1]), 'order file name: ' + saved[1]);
    var mg = I.get('qFind')('W098-70').memo.g;
    ok(mg.no === '0077/2569' && mg.issued && mg.oIssued && mg.ref.join() === 'a,b,c', 'number noted for search, export and people kept with the quote');
    ok(!I.get('memoSet').next['ขก'], 'ขก. number not counted in a book');
    ok(/✓ ขก\. ส่งออกแล้ว/.test(ov('#memo-over-warn').textContent), 'export shown on the screen');
    I.get('memoOpen')('W099-70');
    ok(ov('[data-gw="ref.0"]').value === 'a' && ov('[data-gf="no"]').value === '', 'next purchase: same people, no ขก. number');
    var gd = ov('[data-gf="date"]'); gd.value = '2031-01-05'; fire(gd, 'input'); ok(ov('[data-gf="no"]').value === '', 'date typed: still no number');

    /* ภ.พิเศษ section: source per item, receipt date only shown, ย. from the รย. of that delivery, announcement date remembered */
    scope = 'memo screen ภ.พิเศษ';
    var st = I.get('state'), L0 = st.lookups, ry0 = I.get('memoSet').ry, docs = I.get('quoteHist').docs;
    st.lookups = Object.assign({ med:{}, dc:{}, planByYear:{} }, L0 || {}, { po:[{ id:'Y1', name:'DRUG Y', date:20260319, ym:202603, price:900, qty:1, no:'PN-9' }, { id:'Y2', name:'DRUG Z', date:20230110, ym:202301, price:800, qty:1, no:'PN-8' }] });
    I.get('memoSet').ry = { 'PN-9':{ no:'PN-9', kind:'drug', kNo:'0030.1/2569' } };
    docs.push({ no:'W050-69', series:'W', company:'บริษัท ทดสอบ จำกัด', date:'2026-03-01', lines:[], memo:{ kind:'drug', kNo:'0030/2569', yDate:'2026-03-05', inst:true, calls:[{ date:'2026-03-11' }] } },
      { no:'W100-70', series:'W', company:'บริษัท ทดสอบ จำกัด', date:'2026-12-15', lines:[{ id:'Y1', name:'DRUG Y', qty:100, price:1000 }, { id:'Y2', name:'DRUG Z', qty:100, price:1000 }] },
      { no:'W101-70', series:'W', company:'บริษัท ทดสอบ จำกัด', date:'2026-12-15', lines:[{ id:'Y1', name:'DRUG Y', qty:200, price:1000 }] });
    I.get('memoOpen')('W100-70');
    var warnP = function(){ return ov('#memo-pp-warn').textContent; };
    ok(ov('[data-ppl="ppNo"][data-i="0"]').value === '0030.1/2569' && ov('[data-ppl="ppDate"][data-i="0"]').value === '2026-03-11', 'ย. number from the รย., date of that batch');
    ok(ov('[data-ppl="ppDate"][data-i="1"]').value === '' && /รับของ 10 ม\.ค\. 66/.test(ov('[data-ppl="ppDate"][data-i="1"]').closest('td').textContent), 'PO_inven receipt date shown, never used as the order date');
    ok(/ยังไม่มีเลขหรือวันที่ใบสั่งซื้อครั้งหลังสุด: DRUG Z/.test(warnP()) && /เกิน 2 ปีงบประมาณ[^:]*: DRUG Z/.test(warnP()), 'warns: order missing, purchase too old');
    ok(!/ขย\. ข้อ 3/.test(warnP()) && !ov('[data-gf="ppAnn"]'), 'total equals ขย. item 3; no announcement date without announced prices');
    var rf = mb.querySelector('[data-l="ref"][data-i="0"]'); rf.value = '1100'; fire(rf, 'input');
    ok(ov('[data-pps="0"]').value === 'ref' && !!ov('[data-gf="ppAnn"]') && /วันที่ประกาศราคากลาง/.test(warnP()), 'ราคากลาง typed: source becomes the announcement, date asked');
    var ps = ov('[data-pps="0"]'); ps.value = 'last'; fire(ps, 'change'); ok(/ไม่เท่า ขย\. ข้อ 3/.test(warnP()), 'other source picked: says the total differs from ขย. item 3');
    ps = ov('[data-pps="0"]'); ps.value = 'ref'; fire(ps, 'change');
    var an = ov('[data-gf="ppAnn"]'); an.value = '2026-11-16'; fire(an, 'input'); ok(mb.contains(an) && !/วันที่ประกาศราคากลาง/.test(warnP()), 'announcement date typed, box not redrawn');
    var pn = ov('[data-gf="ppNo"]'); pn.value = '19'; fire(pn, 'input'); var pd = ov('[data-gf="ppDate"]'); pd.value = '2026-12-16'; fire(pd, 'input');
    saved = []; I.set('saveBlob', function(b, n){ saved.push(n); }); ov('[data-act="g-pp"]').click(); I.set('saveBlob', keepSave);
    ok(/^ภ\.พิเศษ0019-2570 ภย\S+ DRUG\.docx$/.test(saved[0]), 'file name: ' + saved[0]);
    var pg2 = I.get('qFind')('W100-70').memo; ok(pg2.g.ppNo === '0019/2570' && pg2.g.ppIssued && !pg2.g.issued && pg2.lines[0].ppSrc === 'ref', 'year = fiscal year (Q&A 2.73), kept with the quote, ขก. not marked as exported');
    saved = []; I.set('saveBlob', function(b, n){ saved.push(n); }); ov('[data-act="g-bk"]').click(); I.set('saveBlob', keepSave);
    ok(/^บก06 ภย\S+ DRUG\.docx$/.test(saved[0]) && I.get('qFind')('W100-70').memo.g.bkIssued && /✓ ภ\.พิเศษ.*✓ บก\.06 ส่งออกแล้ว/.test(warnP()), 'บก.06 exported and shown: ' + saved[0]);
    /* สย. section: order cited defaults to the ภย., number typed, year = fiscal year */
    scope = 'memo screen สย.';
    var warnS = function(){ return ov('#memo-sy-warn').textContent; };
    ok(ov('[data-gf="syCmd"]').value === '' && /^ภย\.\d{4}\/\d{4}$/.test(ov('[data-gf="syCmd"]').placeholder) && ov('[data-gf="syCmdDate"]').value === I.get('memoState').d.pDate, 'order cited: ภย. number and date shown as the default');
    var sn = ov('[data-gf="syNo"]'); sn.value = 'สย.23'; fire(sn, 'input'); var sd = ov('[data-gf="syDate"]'); sd.value = '2026-12-01'; fire(sd, 'input');
    var sc = ov('[data-gf="syCmdDate"]'); sc.value = '2026-12-10'; fire(sc, 'input');
    ok(mb.contains(sn) && /วันที่ สย\. อยู่ก่อนวันที่คำสั่งที่อ้าง/.test(warnS()), 'date before the order: warned, box not redrawn');
    sd = ov('[data-gf="syDate"]'); sd.value = '2026-12-20'; fire(sd, 'input'); ok(!/อยู่ก่อน/.test(warnS()), 'warning gone once the date is later');
    saved = []; I.set('saveBlob', function(b, n){ saved.push(n); }); ov('[data-act="g-sy"]').click(); I.set('saveBlob', keepSave);
    ok(/^สย0023-2570 ภย\S+ DRUG\.docx$/.test(saved[0]), 'file name: ' + saved[0]);
    var sg = I.get('qFind')('W100-70').memo.g; ok(sg.syNo === '0023/2570' && sg.syIssued && sg.syCmdDate === '2026-12-10' && /✓ สย\. ส่งออกแล้ว/.test(warnS()), 'number padded, fiscal year, kept with the quote, export shown');
    ok(!ov('[data-act="g-sp"]'), 'สผ. not offered under 500,000');
    /* สผ. section (from 500,000): offered price kept when a negotiated price is typed, warning until ขย. / ย. carry the new price */
    scope = 'memo screen สผ.';
    docs.push({ no:'W102-70', series:'W', company:'บริษัท ทดสอบ จำกัด', date:'2026-12-15', lines:[{ id:'Y1', name:'DRUG Y', qty:600, price:1000 }] });
    I.get('memoOpen')('W102-70');
    var sw = function(){ return ov('#memo-sp-warn').textContent; };
    ok(!!ov('[data-act="g-sp"]') && ov('[data-ppl="spOld"][data-i="0"]').placeholder === '1,000.00' && !/ไม่เท่าวงเงิน/.test(sw()), 'step shown from 500,000: offered price defaults to the memo price, totals agree');
    var snw = ov('[data-ppl="spNew"][data-i="0"]'); snw.value = '950'; fire(snw, 'input');
    ok(I.get('memoState').d.lines[0].spOld === '1000' && ov('[data-ppl="spOld"][data-i="0"]').value === '1000', 'negotiated price typed: offered price stored as it was');
    ok(/ไม่เท่าวงเงินใน ขย\./.test(sw()) && ov('[data-sp-amt="all"]').textContent === '570,000.00' && mb.contains(snw), 'warns the ขย. / ย. still has the old price; total updated without redrawing the box');
    ok(/ลดราคาลงเหลือ 950\.00 บาทต่อ/.test(ov('textarea[data-gf="spP2"]').placeholder), 'result paragraph preview follows the price');
    var spn = ov('[data-gf="spNo"]'); spn.value = '1'; fire(spn, 'input'); var spd = ov('[data-gf="spDate"]'); spd.value = '2026-12-20'; fire(spd, 'input');
    saved = []; I.set('saveBlob', function(b, n){ saved.push(n); }); ov('[data-act="g-sp"]').click(); I.set('saveBlob', keepSave);
    var spg = I.get('qFind')('W102-70').memo;
    ok(/^สผ0001-2570 ภย\S+ DRUG\.docx$/.test(saved[0]) && spg.g.spNo === '0001/2570' && spg.g.spIssued && spg.lines[0].spNew === '950' && /✓ สผ\. ส่งออกแล้ว/.test(sw()), 'exported: ' + saved[0] + ', number padded, kept with the quote');
    /* แบบแสดงความบริสุทธิ์ใจ: 3 committee forms from 500,000, 2 from 100,000, the ย. form at every amount */
    scope = 'memo screen แบบแสดงความบริสุทธิ์ใจ';
    var puExp = function(id){ saved = []; I.set('saveBlob', function(b, n){ saved.push(n); }); var asked = 0, cf = w.confirm; w.confirm = function(){ asked++; return true; }; mb.querySelector('[data-act="pu-' + id + '"]').click(); w.confirm = cf; I.set('saveBlob', keepSave); return asked; };
    ok(['y', 'ref', 'spec', 'buy'].every(function(x){ return !!mb.querySelector('[data-act="pu-' + x + '"]'); }), 'from 500,000: all four');
    var pw = ov('[data-gf="puWhat"]'); ok(pw.value === '' && pw.placeholder === 'ซื้อยา', 'heading default shown (question 63)');
    pw.value = 'ซื้อวัสดุวิทยาศาสตร์และการแพทย์'; fire(pw, 'input');
    ok(puExp('y') === 1, 'ย. not exported yet: asks first');
    ok(/^ใบแสดงความบริสุทธิ์ใจ ย\S+ DRUG\.docx$/.test(saved[0]), 'file name: ' + saved[0]);
    puExp('ref'); ok(/^แบบแสดงความบริสุทธิ์ใจ กำหนดราคากลาง ภย\S+ DRUG\.docx$/.test(saved[0]), 'file name: ' + saved[0]);
    puExp('spec'); puExp('buy');
    var pug = I.get('qFind')('W102-70').memo.g;
    ok(pug.puWhat === 'ซื้อวัสดุวิทยาศาสตร์และการแพทย์' && ['y', 'ref', 'spec', 'buy'].every(function(x){ return pug.puIssued[x] && pug.puIssued[x].at; }), 'heading and exports kept with the quote');
    ok(/✓ ราคากลาง ส่งออกแล้ว/.test(ov('#memo-pu-warn').textContent) && /✓ ส่งออกแล้ว/.test(mb.querySelector('#memo-puy-warn').textContent), 'exports shown');
    I.get('memoOpen')('W102-70'); ok(ov('[data-gf="puWhat"]').value === 'ซื้อวัสดุวิทยาศาสตร์และการแพทย์' && I.get('memoState').d.g.puIssued.buy, 'still there when opened again');
    var so = mb.querySelector('[data-who="officer"]'), so0 = so.value; so.value = ''; fire(so, 'change'); ok(/เจ้าหน้าที่พัสดุ/.test(mb.querySelector('#memo-puy-warn').textContent), 'no supply officer: warned at the ย. form');
    I.get('memoState').d.officer = so0;
    I.get('memoOpen')('W101-70'); ok(!!mb.querySelector('[data-act="pu-ref"]') && !mb.querySelector('[data-act="pu-buy"]') && ov('[data-gf="puWhat"]').value === '', 'from 100,000: no 56 (2) ค form; heading back to the default');
    var qp = mb.querySelector('[data-l="qty"][data-i="0"]'), q0 = qp.value; qp.value = '1'; fire(qp, 'input'); ok(!mb.querySelector('[data-act="pu-ref"]') && !!mb.querySelector('[data-act="pu-y"]'), 'under 100,000: only the ย. form'); qp.value = q0; fire(qp, 'input');
    scope = 'memo screen สผ.';
    I.get('memoOpen')('W101-70'); ok(I.get('memoState').d.g.ppAnn === '2026-11-16' && I.get('memoState').d.g.ppNo === '', 'next purchase: last announcement date, no number');
    ok(I.get('memoState').d.g.syNo === '' && I.get('memoState').d.g.syCmd === '' && !I.get('memoState').d.g.syIssued, 'next purchase: no สย. number, order back to its ภย.');
    I.get('memoSet').pick.g.ppSheet = 'ราคากลาง 19-09-68'; delete I.get('qFind')('W101-70').memo; I.get('memoOpen')('W101-70');
    eq(I.get('memoState').d.g.ppAnn, '', 'another ราคากลาง sheet: date not carried over');
    st.lookups = L0; I.get('memoSet').ry = ry0;

    /* ค้นหาเอกสาร (พี่โอม 1 ธ.ค. 69 · ข้อ 2.56): one row per item, memo numbers, batches, รย., read-only */
    scope = 'document search';
    I.get('memoSet').ry = { 'PN-1':{ no:'PN-1', kind:'drug', rNo:'1400/2569', kNo:'ขย.0054/2570', company:'บริษัท เบอร์ลิน' } };
    I.set('quoteHist', { slot:'_quotes', next:{}, docs:[
      { no:'W313-69', series:'W', company:'บริษัท เบอร์ลิน', date:'2026-01-10', lines:[{ id:'A5', name:'AMLOPINE 5', qty:190, price:300 }, { id:'A10', name:'AMLOPINE 10', qty:100, price:600 }],
        memo:{ kind:'drug', pNo:'0020/2569', kNo:'0054/2570', auto:{ p:false, k:false }, issued:{ p:{ no:'0020/2569' }, k:{ no:'0054/2570' } },
          lines:[{ id:'A10', qname:'AMLOPINE 10', name:'AMLODIPINE 10 MG (AMLOPINE)', qty:100, price:600 }, { id:'A5', qname:'AMLOPINE 5', name:'AMLODIPINE 5 MG (AMLOPINE)', qty:180, price:300 }],
          inst:true, calls:[{ qty:{ A5:40, A10:20 }, issued:{ at:'x' } }, { qty:{ A5:10 } }] } },
      { no:'WM010-70', series:'WM', company:'บริษัท บี', date:'2026-11-21', lines:[{ id:'G1', name:'GLOVE', qty:5, price:100 }], memo:{ kind:'non', pNo:'0040/2569', kNo:'0012/2570', auto:{ p:false, k:true } } } ] });
    I.get('quoteHistFill')();
    p.document.querySelector('#side-nav [data-go="find"]').click();
    var fq = p.document.getElementById('find-q'), ft = p.document.getElementById('find-table');
    function fs(s){ fq.value = s; fire(fq, 'input'); return [].map.call(ft.querySelectorAll('tr'), function(tr){ return [].map.call(tr.cells, function(c){ return c.textContent; }); }); }
    function cnt(){ return p.document.getElementById('find-count').textContent; }
    function none(s){ var t = fs(s); return t.length === 1 && cnt().indexOf('ไม่พบเอกสาร') === 0; }
    var all = fs('');
    eq(all.length, 3, 'one row per item in every quote');
    eq(all[0][0].indexOf('WM010-70'), 0, 'newest quote first');
    ok(/^ทั้งหมด 3 รายการ ใน 2 ใบ/.test(cnt()), 'count of items and quotes');
    ['ภย.0020', 'ภย0020', 'ขย.0054', 'ย.0054', 'รย.1400', 'W313', 'amlopine', 'เบอร์ลิน'].forEach(function(s){ eq(fs(s).length, 2, s + ' finds both items of W313-69'); });
    eq(fs('glove ภว').length, 1, 'two words, both match');
    ok(none('glove ขย'), 'two words must both match');
    var r = fs('a5');
    eq(r.length, 1, 'hospcode finds one item');
    eq(r[0][0].indexOf('W313-69'), 0, 'first row of a document shows its quote number');
    eq(r[0][1], 'ภย.0020/2569', 'ภย. number');
    ok(r[0][2].indexOf('ขย.0054/2570') === 0 && r[0][2].indexOf('ย.0054/2570', 3) > 0, 'ขย. and ย. (same number)');
    eq(r[0][3], 'รย.1400/2569', 'รย. that cites this ขย.');
    ok(r[0][0].indexOf('บริษัท เบอร์ลิน') > 0, 'company under the quote number');
    ok(r[0][4].indexOf('A5') > 0 && r[0][4].indexOf('AMLODIPINE 5 MG (AMLOPINE)') > 0, 'generic name from the memo');
    ok(r[0][4].indexOf('งวด ย.0054.1/2570 · 40') > 0 && r[0][4].indexOf('ย.0054.2/2570 · 10 (ยังไม่ส่งออก)') > 0, 'installment batches with quantity, unexported marked');
    ok(/^180 /.test(r[0][5]) && r[0][7] === '54,000.00', 'quantity from the memo (edited), amount = qty × price');
    ok(none('ขว.0012'), 'number filled in by the program, not exported: not matched');
    eq(fs('ภว.0040')[0][1], 'ภว.0040/2569', 'ภว. typed by hand');
    ok(none('zzzz'), 'nothing found says so');
    ok(!p.document.getElementById('find-panel').querySelector('button'), 'read-only: no buttons on the page');

    /* รย. ที่ส่งออกแล้วแต่ ขย. ไม่มีใบเสนอราคาในประวัติ (ผู้พัฒนาเห็นเอง 29 ธ.ค. 69 · ข้อ 2.90 · #81) */
    scope = 'document search: รย. without a quote';
    var ryT = I.get('memoSet').ry;
    ryT['PN-2'] = { no:'PN-2', kind:'drug', rNo:'1401/2569', kNo:'0093/2569', company:'บริษัท ซี จำกัด', bill:'IV-77', inspect:'2026-12-15', done:true, total:12345.5, items:['TESTITEM C1', 'TESTITEM C2'] };
    ryT['PN-3'] = { no:'PN-3', kind:'non', rNo:'0051/2569', kNo:'', company:'บริษัท ดี จำกัด', inspect:'2026-10-02', done:true, total:500, items:['TESTITEM D'] };
    ryT['PN-4'] = { no:'PN-4', kind:'drug', rNo:'1402/2569', kNo:'0094/2569', company:'บริษัท อี จำกัด', inspect:'2026-12-16', done:false };
    ryT['PN-5'] = { no:'PN-5', kind:'drug', rNo:'1403/2569', kNo:'0054.1/2570', company:'บริษัท เบอร์ลิน', inspect:'2026-12-17', done:true, items:['AMLOPINE 5'] };
    r = fs('รย.1401');
    eq(r.length, 2, 'found by รย. number, one row per item received');
    ok(r[0][0].indexOf('ไม่มีใบเสนอราคา') === 0 && r[0][0].indexOf('บริษัท ซี จำกัด') > 0, 'says there is no quote, company shown');
    ok(r[0][1] === '' && r[0][2] === 'ขย.0093/2569ย.0093/2569' && r[0][3] === 'รย.1401/2569', 'its ขย. / ย. / รย. numbers');
    ok(r[0][4] === 'TESTITEM C1' && r[1][4] === 'TESTITEM C2', 'item names kept with the รย.');
    ok(r[0][5] === '' && r[0][6] === '' && /^12,345\.50/.test(r[0][7]) && r[1][7] === '', 'quantity and price blank, total of the รย. once');
    ['ขย.0093', 'ย0093', 'testitem c2', 'iv-77', 'PN-2'].forEach(function(s){ ok(fs(s)[0][3] === 'รย.1401/2569' || fs(s)[0][4] === 'TESTITEM C2', s + ' finds it too'); });
    r = fs('รยว.0051');
    ok(r.length === 1 && r[0][2] === '' && r[0][3] === 'รยว.0051/2569', 'รยว. with no ขว. number');
    ok(none('รย.1402'), 'รย. not exported yet: not shown');
    r = fs('รย.1403');
    ok(r.length === 2 && r[0][0].indexOf('W313-69') === 0 && r[0][3] === 'รย.1400/2569 · รย.1403/2569', 'รย. of one delivery batch (ย.0054.1) sits under the quote of the order');
    eq(fs('รย.1400').length, 2, 'รย. with a quote is not listed twice');
    all = fs('');
    ok(all.length === 6 && all[0][3] === 'รย.1401/2569' && all[2][0].indexOf('WM010-70') === 0 && all[3][3] === 'รยว.0051/2569' && all[4][0].indexOf('W313-69') === 0, 'sorted by date together with the quotes');
    ok(/^ทั้งหมด 6 รายการ ใน 4 ใบ/.test(cnt()), 'counted with the quotes');

    /* เลข ขย. ซ้ำกับใบของบริษัทอื่น (ผู้ใช้แจ้ง 30 ธ.ค. 69 · ข้อ 2.94 · #84): เดิมไปซ้อนใต้ใบเสนอราคาที่ไม่ใช่ของตัวเอง */
    scope = 'document search: รย. citing another company\'s ขย.';
    ryT['PN-6'] = { no:'PN-6', kind:'drug', rNo:'1404/2569', kNo:'0054/2570', company:'บริษัท เอฟ จำกัด', inspect:'2026-11-18', done:true, total:2000, items:['TESTITEM F'] };
    r = fs('รย.1404');
    ok(r.length === 1 && r[0][0].indexOf('ไม่มีใบเสนอราคา') === 0 && r[0][0].indexOf('บริษัท เอฟ จำกัด') > 0 && r[0][3] === 'รย.1404/2569' && r[0][4] === 'TESTITEM F', 'has its own row with its own company and item');
    ok(/เลข ขย\. ซ้ำกับ W313-69/.test(r[0][2]), 'the row says whose ขย. number it is');
    r = fs('W313');
    ok(r.some(function(x){ return x[3] === 'รย.1400/2569 · รย.1403/2569'; }) && !r.some(function(x){ return x[0].indexOf('W313-69') === 0 && /1404/.test(x[3]); }), 'not listed under the other company\'s quote');
    ryT['PN-6'].company = 'เบอร์ลิน (ประเทศไทย)'; ok(fs('รย.1404')[0][0].indexOf('W313-69') === 0, 'company typed a little differently: still the same quote');
    ryT['PN-6'].company = 'ผู้แทนจำหน่ายอื่น'; ryT['PN-6'].items = ['AMLOPINE 10']; ok(fs('รย.1404')[0][0].indexOf('W313-69') === 0, 'other company name but an item of the quote: still the same quote');
    delete ryT['PN-6'];

    I.set('quoteHist', { slot:'_quotes', next:{}, docs:[] });
    eq(fs('รย.1401').length, 2, 'found with no quote history at all');

    /* อ่านง่ายขึ้น + ซ่อนใบยืม WB (พี่โอม 29 ธ.ค. 69 · ข้อ 2.88 · รีวิวหน้าจอ F4–F12 · #82) */
    scope = 'document search: layout and loans';
    var fPan = p.document.getElementById('find-panel'), cEl = p.document.getElementById('find-count');
    I.get('memoSet').ry = {};
    I.set('quoteHist', { slot:'_quotes', next:{}, docs:[
      { no:'WB180-70', series:'W', company:'บริษัท เอ', date:'2026-12-28', lines:[{ id:'L1', name:'LOANITEM', qty:5, price:10 }] },
      { no:'WV003-70', series:'WM', company:'บริษัท เอ', date:'2026-12-27', lines:[{ id:'L2', name:'LOANGAUZE', qty:5, price:10 }] },
      { no:'WB012-69', series:'W', company:'บริษัท เอ', date:'2026-10-05', lines:[{ id:'L3', name:'OLDSERIES', qty:5, price:10 }], memo:{ kind:'drug', pNo:'0009/2569', kNo:'', auto:{ p:false }, issued:{ p:{ no:'0009/2569' } }, lines:[] } },
      { no:'W181-70', series:'W', company:'บริษัท เอ', date:'2026-12-20', lines:[{ id:'N1', name:'NORMALITEM', qty:5, price:10 }] } ] });
    all = fs('');
    ok(all.length === 2 && all[0][0].indexOf('W181-70') === 0 && all[1][0].indexOf('WB012-69') === 0, 'loan quotes hidden, a WB that already has a memo stays');
    ok(/^ทั้งหมด 2 รายการ ใน 2 ใบ/.test(cnt()) && /ไม่รวมใบยืม WB \/ WV 2 ใบ/.test(cnt()), 'loans not counted, and the page says how many are left out');
    eq(fs('wb').length, 2, 'typing WB shows them');
    ok(fs('WB180').length === 1 && !/ไม่รวมใบยืม/.test(cnt()), 'a WB number is found, nothing hidden then');
    eq(fs('wv003').length, 1, 'WV too');
    ok(none('loanitem') && /ใบยืม WB \/ WV ที่ตรงคำค้น 1 ใบ/.test(ft.textContent), 'an item only on a loan: says the loan exists and how to see it');
    ok(none('zz9 <b>') && cnt() === 'ไม่พบเอกสารที่ตรงกับ "zz9 <b>"' && /ต้องตรงทุกคำ/.test(ft.textContent) && ft.querySelectorAll('b').length === 0, 'not found: repeats the words typed, says what to try');
    ok(none('zz9') && !/ต้องตรงทุกคำ/.test(ft.textContent) && /เฉพาะตัวเลข/.test(ft.textContent), 'one word: no advice about several words');
    ok(cEl.getAttribute('role') === 'status' && (cEl.compareDocumentPosition(fPan.querySelector('table')) & 4) === 4, 'count is announced and sits above the table');
    ok(/ผู้ผลิต/.test(fPan.querySelector('thead').textContent) && fPan.querySelectorAll('thead th').length === 8 && fs('w181')[0].length === 8, 'maker under the item name: 8 columns');
    ok(fPan.querySelector('.desc').textContent.length < 90, 'one-sentence description');
    I.set('quoteHist', { slot:'_quotes', next:{}, docs:[] });
    fs('');
    ok(/ยังไม่มีเอกสาร/.test(ft.textContent), 'empty history says so');

    scope = 'page';
    ok(!p.errors.length, 'no script errors' + (p.errors.length ? ': ' + p.errors.join(' | ') : ''));
    console.log((fails ? 'FAILED ' + fails + ' of ' : 'passed all ') + (passes + fails) + ' checks on ' + Object.keys(GOT).length + ' documents');
    process.exit(fails ? 1 : 0);
  });
}).catch(function(e){ console.error(e && e.stack || e); process.exit(1); });
