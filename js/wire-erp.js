// 전선 연동단가 화면 4번: ERP(전산) 입고 엑셀의 단가 0원 줄에 넣을 단가를 붙인다.
//  - 비아이티(BIT E&M, LS 대리점)·명보: 2·3번 칸 품목 목록의 단가표로 계산 (입고월 = 달력 월)
//  - 경신전선: 단가표가 없어 같은 품목의 이전 마감월 단가를 참고값으로 (경신 마감 = 당월 26일~차월 25일)
// 품목 연결(ERP 품목 → 단가표 줄)은 이 PC 브라우저에 저장한다 (st.erpMap).
(function () {
  'use strict';
  var W = window.WirePrice;
  if (!W) return;
  var $ = function (id) { return document.getElementById(id); };
  var data = null; // { file, rows: [...] }

  var VENDORS = [
    { re: /비아이티|BIT/i, v: 'BIT E&M(LS)', cut: 0 },
    { re: /명보/, v: '명보케이블', cut: 0 },
    { re: /경신/, v: '경신전선', cut: 26 }
  ];
  var ALIAS = { VSF: 'KSIEC06' }; // 전산 VSF 0.5SQ = 단가표 KS IEC06-LF 1X0.5SQ (2026 입고 이력으로 확인)

  function vendorOf(name) { for (var i = 0; i < VENDORS.length; i++) if (VENDORS[i].re.test(name || '')) return VENDORS[i]; return null; }
  function seriesOf(name) {
    // 첫 낱말 기준 (DIWF 0.5SQ → DIWF, UL1015(FX)-LF → UL1015). "KS IEC06-LF"처럼 글자 낱말이 이어지면 붙인다.
    var t = String(name || '').toUpperCase().trim().replace(/^([A-Z]+)\s+([A-Z]+\d+)/, '$1$2');
    var m = t.match(/^[A-Z]+\d*/);
    var s = m ? m[0] : ''; return ALIAS[s] || s;
  }
  function sizeOf(s) {
    s = String(s || '').toUpperCase().replace(/\s+/g, '');
    var m = s.match(/#(\d+)/) || s.match(/(\d+)AWG/); if (m) return 'AWG' + m[1];
    m = s.match(/(\d+(?:\.\d+)?)SQ/); if (m) return (+m[1]) + 'SQ';
    return '';
  }
  function groupKey(vendor, name) { var se = seriesOf(name), sz = sizeOf(name); return vendor + '|' + (se && sz ? se + ' ' + sz : String(name).trim()); }
  function itemGroup(it) { return seriesOf(it.name) + ' ' + (sizeOf(it.spec) || sizeOf(it.name)); }

  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function toDate(v) {
    if (typeof v === 'number' && isFinite(v)) { var o = XLSX.SSF.parse_date_code(v); return o ? o.y + '-' + pad(o.m) + '-' + pad(o.d) : ''; }
    var m = String(v == null ? '' : v).match(/(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
    return m ? m[1] + '-' + pad(+m[2]) + '-' + pad(+m[3]) : '';
  }
  function priceMonth(date, cut) { // cut=26 이면 26일부터 다음 달 마감분
    var y = +date.slice(0, 4), mo = +date.slice(5, 7), d = +date.slice(8, 10);
    if (cut && d >= cut) { mo++; if (mo > 12) { mo = 1; y++; } }
    return y + '-' + pad(mo);
  }

  // ---- ERP 입고 엑셀 읽기 ----
  function parseErp(rows) {
    var h = -1, col = {};
    for (var r = 0; r < Math.min(rows.length, 15); r++) {
      var x = (rows[r] || []).map(function (c) { return String(c == null ? '' : c).replace(/[\s△]/g, ''); });
      if (x.indexOf('입고일자') >= 0 && x.indexOf('단가') >= 0 && x.some(function (c) { return /^품목명/.test(c); })) {
        h = r;
        x.forEach(function (c, i) { if (col[c] == null) col[c] = i; });
        col.품목명 = x.findIndex(function (c) { return /^품목명/.test(c); });
        break;
      }
    }
    if (h < 0) return null;
    var out = [];
    for (var j = h + 1; j < rows.length; j++) {
      var row = rows[j] || [], name = String(row[col.품목명] == null ? '' : row[col.품목명]).trim();
      var date = toDate(row[col.입고일자]);
      if (!name || !date) continue;
      out.push({
        line: j + 1, no: row[col.입고번호] || '', seq: row[col.순번] == null ? '' : row[col.순번], date: date, name: name,
        spec: String(row[col.규격] || '').trim(), qty: +row[col.입고수량] || 0, price: +row[col.단가] || 0,
        cust: String(row[col.거래처명] || '').trim(), po: row[col.발주번호] || ''
      });
    }
    return out;
  }

  // ---- 계산 ----
  function cuFor(m) { var st = W.state(); if (m === W.month()) { var c = W.cu(); if (isFinite(c) && c > 0) return c; } return st.hist[m]; }
  function candidates(vendor, gk) {
    var st = W.state(), g = gk.split('|')[1];
    return st.items.filter(function (it) { return it.vendor === vendor && itemGroup(it) === g; });
  }
  function autoPick(cands) { // 표에 일반 줄과 LS VN 줄이 함께 있으면 VN 줄 (전산은 VN 단가로 입고해 왔음)
    if (!cands.length) return null;
    var vn = cands.filter(function (it) { return /VN/i.test(it.note || ''); });
    return vn[0] || cands[0];
  }
  function pickItem(vendor, gk) {
    var st = W.state(), map = st.erpMap || {};
    if (map[gk] != null) {
      if (map[gk] === '') return { item: null, manual: true };
      var f = st.items.find(function (it) { return W.keyOf(it) === map[gk]; });
      if (f) return { item: f, manual: true };
    }
    return { item: autoPick(candidates(vendor, gk)), manual: false };
  }

  function compute() {
    if (!data) return null;
    var st = W.state(), groups = {}, res = [], last = {};
    data.rows.forEach(function (r) {
      var vd = vendorOf(r.cust); if (!vd) return;
      r.vendor = vd.v; r.pm = priceMonth(r.date, vd.cut); r.gk = groupKey(vd.v, r.name);
      if (r.price > 0) { // 같은 품목의 마감월별 실제 단가 (참고값용)
        var k = vd.v + '|' + r.name;
        (last[k] = last[k] || {})[r.pm] = r.price;
        (last[r.gk] = last[r.gk] || {})[r.pm] = r.price;
      }
    });
    function refPrice(r) { // 같은 마감월에 이미 들어온 단가 > 이전 마감월 마지막 단가
      var hs = [last[r.vendor + '|' + r.name], last[r.gk]];
      for (var i = 0; i < hs.length; i++) if (hs[i] && hs[i][r.pm] != null) return { v: hs[i][r.pm], why: '같은 ' + r.pm + ' 마감 다른 입고 단가' };
      for (var j = 0; j < hs.length; j++) {
        if (!hs[j]) continue;
        var ms = Object.keys(hs[j]).filter(function (m) { return m < r.pm; }).sort();
        if (ms.length) { var m = ms[ms.length - 1]; return { v: hs[j][m], why: m + ' 마감 단가 (동가 변동 미반영)' }; }
      }
      return null;
    }
    var nWire = 0, nZero = 0, nFill = 0, nRef = 0, nNone = 0, nBad = 0;
    data.rows.forEach(function (r) {
      if (!r.vendor) return;
      nWire++;
      var g = groups[r.gk] = groups[r.gk] || { gk: r.gk, vendor: r.vendor, names: {}, n: 0, zero: 0 };
      g.n++; g.names[r.name] = 1; if (!(r.price > 0)) g.zero++;
      var calc = null, why = '', kind = '';
      if (r.vendor === '경신전선') {
        var rp = refPrice(r); if (rp) { calc = rp.v; why = rp.why; kind = 'ref'; }
        else { why = '이전 단가 없음'; kind = 'none'; }
      } else {
        var pk = pickItem(r.vendor, r.gk), cu = cuFor(r.pm);
        g.item = pk.item; g.manual = pk.manual;
        if (!pk.item) { why = '단가표 품목 연결 안 됨'; kind = 'none'; }
        else if (!(cu > 0)) { why = r.pm + ' 내수동가 없음 (1번 칸에서 그 달 동가 입력)'; kind = 'none'; }
        else {
          var p = W.priceOf(pk.item, cu);
          if (!p || p.out) { why = '동가 ' + W.fmt(cu) + ' 이 구간표 밖'; kind = 'none'; }
          else { calc = p.v; why = pk.item.name + ' ' + (pk.item.spec || '') + (pk.item.note ? ' [' + pk.item.note + ']' : '') + ' · 동가 ' + W.fmt(cu); kind = 'calc'; }
        }
      }
      if (!(r.price > 0)) {
        nZero++;
        if (kind === 'calc') nFill++; else if (kind === 'ref') nRef++; else nNone++;
        res.push({ r: r, calc: calc, why: why, kind: kind, zero: true });
      } else if (kind === 'calc' && r.pm === W.month() && Math.abs(r.price - calc) > 1e-6) {
        nBad++; res.push({ r: r, calc: calc, why: why, kind: 'bad', zero: false });
      }
    });
    return { res: res, groups: groups, nWire: nWire, nZero: nZero, nFill: nFill, nRef: nRef, nNone: nNone, nBad: nBad };
  }

  // ---- 화면 ----
  function render() {
    var box = $('weOut'); if (!box) return;
    if (!data) { box.innerHTML = ''; return; }
    var c = compute(), st = W.state(), esc = W.esc, fmt = W.fmt;
    var s = '<div class="box"><b>' + esc(data.file) + '</b> · 전선 업체 입고 ' + c.nWire + '줄 중 단가 0원 <b>' + c.nZero + '</b>줄 → 단가표 계산 <b>' + c.nFill + '</b>줄';
    if (c.nRef) s += ' · <span class="warn">경신 참고값 ' + c.nRef + '줄 (확인 필요)</span>';
    if (c.nNone) s += ' · <span class="warn">못 붙임 ' + c.nNone + '줄</span>';
    if (c.nBad) s += ' · <span class="warn"><b>' + W.month() + ' 입고 단가가 계산과 다른 줄 ' + c.nBad + '개</b></span>';
    s += '</div>';
    // 품목 연결
    var gl = Object.keys(c.groups).map(function (k) { return c.groups[k]; }).filter(function (g) { return g.vendor !== '경신전선'; })
      .sort(function (a, b) { return a.gk < b.gk ? -1 : 1; });
    if (gl.length) {
      s += '<h3 style="margin:12px 0 4px">품목 연결 (ERP 품목 → 단가표 줄)</h3><div class="wpTbl"><table class="grid"><thead><tr><th>업체</th><th>ERP 품목</th><th>줄 수(0원)</th><th>단가표 줄</th></tr></thead><tbody>';
      gl.forEach(function (g) {
        var opts = '<option value="">(연결 안 함)</option>', sel = g.item ? W.keyOf(g.item) : '';
        st.items.filter(function (it) { return it.vendor === g.vendor; }).forEach(function (it) {
          var k = W.keyOf(it); opts += '<option value="' + esc(k) + '"' + (k === sel ? ' selected' : '') + '>' + esc(it.name + ' ' + (it.spec || '') + (it.note ? ' [' + it.note + ']' : '')) + '</option>';
        });
        var nm = Object.keys(g.names);
        s += '<tr' + (g.item ? '' : ' class="wpOut"') + '><td>' + esc(g.vendor) + '</td><td>' + esc(g.gk.split('|')[1]) + ' <span class="hint">' + esc(nm.slice(0, 3).join(', ') + (nm.length > 3 ? ' 외 ' + (nm.length - 3) : '')) + '</span></td><td class="n">' + g.n + ' (' + g.zero + ')</td>' +
          '<td><select class="weMap" data-g="' + esc(g.gk) + '">' + opts + '</select>' + (g.manual ? '' : ' <span class="hint">자동</span>') + '</td></tr>';
      });
      s += '</tbody></table></div>';
    }
    // 줄 목록
    s += '<h3 style="margin:12px 0 4px">넣을 단가</h3><div class="row"><button class="sm pri" id="weCopy">📋 복사</button><button class="sm" id="weXlsx">⬇ 엑셀 받기</button><span id="weMsg" class="hint"></span></div>';
    s += '<div class="wpTbl"><table class="grid"><thead><tr><th>입고번호</th><th>순번</th><th>입고일자</th><th>단가 월</th><th>업체</th><th>품목명</th><th>수량</th><th>현재 단가</th><th>넣을 단가</th><th>금액</th><th>근거</th></tr></thead><tbody>';
    c.res.forEach(function (x) {
      var r = x.r, cls = x.kind === 'calc' ? '' : x.kind === 'bad' ? 'wpBad' : 'wpOut';
      var dec = r.vendor === '명보케이블' ? 0 : 1;
      s += '<tr class="' + cls + '"><td>' + esc(r.no) + '</td><td class="c">' + esc(r.seq) + '</td><td>' + r.date + '</td><td class="c">' + r.pm + '</td><td>' + esc(r.vendor) + '</td><td>' + esc(r.name) + '</td><td class="n">' + fmt(r.qty) + '</td>' +
        '<td class="n">' + (r.price > 0 ? fmt(r.price, dec) : '0') + '</td><td class="n"><b>' + (x.calc == null ? '' : fmt(x.calc, dec)) + '</b></td><td class="n">' + (x.calc == null ? '' : fmt(Math.round(x.calc * r.qty))) + '</td>' +
        '<td>' + (x.kind === 'ref' ? '참고: ' : x.kind === 'bad' ? '입고 단가 ≠ 계산 · ' : '') + esc(x.why) + '</td></tr>';
    });
    if (!c.res.length) s += '<tr><td colspan="11">단가 0원인 전선 업체 입고 줄이 없습니다.</td></tr>';
    s += '</tbody></table></div>';
    box.innerHTML = s;
    box._c = c;
  }

  function outAoa(c) {
    var aoa = [['입고번호', '순번', '입고일자', '단가 월', '업체', '품목명', '규격', '수량', '현재 단가', '넣을 단가', '금액', '구분', '근거', '발주번호']];
    c.res.forEach(function (x) {
      var r = x.r;
      aoa.push([r.no, r.seq, r.date, r.pm, r.vendor, r.name, r.spec, r.qty, r.price, x.calc == null ? '' : x.calc, x.calc == null ? '' : Math.round(x.calc * r.qty),
        x.kind === 'calc' ? '계산' : x.kind === 'ref' ? '참고값' : x.kind === 'bad' ? '단가 다름' : '못 붙임', x.why, r.po]);
    });
    return aoa;
  }
  function copy() {
    var c = $('weOut')._c; if (!c) return;
    var t = outAoa(c).map(function (r) { return r.join('\t'); }).join('\n');
    var done = function () { $('weMsg').textContent = c.res.length + '줄 복사했습니다.'; };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(t).then(done, done); else done();
  }
  function xlsx() {
    var c = $('weOut')._c; if (!c) return;
    var ws = XLSX.utils.aoa_to_sheet(outAoa(c));
    ws['!cols'] = [{ wch: 15 }, { wch: 5 }, { wch: 11 }, { wch: 8 }, { wch: 13 }, { wch: 30 }, { wch: 8 }, { wch: 9 }, { wch: 9 }, { wch: 9 }, { wch: 11 }, { wch: 8 }, { wch: 44 }, { wch: 15 }];
    var wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, '넣을 단가');
    XLSX.writeFile(wb, '전선 입고단가_' + W.month().replace('-', '') + '.xlsx');
  }

  function readErp(file) {
    var fr = new FileReader();
    fr.onload = function () {
      var wb; try { wb = XLSX.read(new Uint8Array(fr.result), { type: 'array' }); } catch (e) { $('weMsgTop').textContent = file.name + ': 엑셀을 읽지 못했습니다.'; return; }
      var rows = null;
      for (var i = 0; i < wb.SheetNames.length && !rows; i++) rows = parseErp(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[i]], { header: 1, raw: true }));
      if (!rows) { $('weMsgTop').textContent = file.name + ': 품목명·입고일자·단가 머리글을 찾지 못했습니다. 전산 입고현황 엑셀을 넣어 주세요.'; return; }
      if (data && $('weAppend').checked) { data.file += ', ' + file.name; data.rows = data.rows.concat(rows); }
      else data = { file: file.name, rows: rows };
      $('weMsgTop').textContent = '';
      render();
    };
    fr.readAsArrayBuffer(file);
  }

  function init() {
    var drop = $('weDrop'), inp = $('weFiles'); if (!drop) return;
    drop.addEventListener('click', function () { inp.click(); });
    inp.addEventListener('change', function () { Array.prototype.forEach.call(inp.files, readErp); inp.value = ''; });
    drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('over'); });
    drop.addEventListener('dragleave', function () { drop.classList.remove('over'); });
    drop.addEventListener('drop', function (e) { e.preventDefault(); drop.classList.remove('over'); Array.prototype.forEach.call(e.dataTransfer.files, readErp); });
    $('weOut').addEventListener('change', function (e) {
      if (!e.target.classList.contains('weMap')) return;
      var st = W.state(); st.erpMap = st.erpMap || {}; st.erpMap[e.target.getAttribute('data-g')] = e.target.value; W.save(); render();
    });
    $('weOut').addEventListener('click', function (e) { if (e.target.id === 'weCopy') copy(); else if (e.target.id === 'weXlsx') xlsx(); });
    $('weClear').addEventListener('click', function () { data = null; render(); });
  }
  W.onChange = render;
  W.erp = { parseErp: parseErp, seriesOf: seriesOf, sizeOf: sizeOf, priceMonth: priceMonth, compute: compute, groupKey: groupKey, pickItem: pickItem, candidates: candidates };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();
