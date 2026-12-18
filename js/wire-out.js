// 전선 연동단가 화면 5번: LS(BIT E&M) 전선 태국 출고단가(USD)
//  출고단가 = 당월 원화 단가(4번과 같은 단가표 줄, 소수 첫째 자리) × (1 + 마진) ÷ 환율 → 소수 다섯째 자리 반올림
//  2026-12 출고내역(태국대아 USD)으로 대조: 내수동가 18,384 · 환율 1,340 · 마진 6% 로 모든 품목 일치.
//  입고 파일(전산 입고현황)이나 출고 파일(전산 출고현황)을 넣으면 품목별 출고단가를 보여 준다.
//  출고 파일이면 전산에 들어간 출고단가와 계산값이 같은지도 확인한다.
// 환율·마진은 달마다 이 PC 브라우저에 저장 (st.fx, st.outMargin).
(function () {
  'use strict';
  var W = window.WirePrice;
  if (!W || !W.erp) return;
  var E = W.erp, $ = function (id) { return document.getElementById(id); };
  var VENDOR = 'BIT E&M(LS)';
  var data = null; // { files: [], rows: [{code,name,date,qty,price,cur,who,kind}] }

  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function toDate(v) {
    if (typeof v === 'number' && isFinite(v)) { var o = XLSX.SSF.parse_date_code(v); return o ? o.y + '-' + pad(o.m) + '-' + pad(o.d) : ''; }
    var m = String(v == null ? '' : v).match(/(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
    return m ? m[1] + '-' + pad(+m[2]) + '-' + pad(+m[3]) : '';
  }
  // 전산 입고현황 / 출고현황 엑셀: 머리글 줄에서 열을 찾는다
  function parseRows(rows) {
    for (var r = 0; r < Math.min(rows.length, 15); r++) {
      var h = (rows[r] || []).map(function (c) { return String(c == null ? '' : c).replace(/[\s△]/g, ''); });
      var cName = h.findIndex(function (c) { return /^품목명/.test(c); }); if (cName < 0) continue;
      var out = h.indexOf('출고일자') >= 0, cDate = h.indexOf(out ? '출고일자' : '입고일자');
      var cPrice = h.indexOf(out ? '출고단가' : '단가');
      if (cDate < 0 || cPrice < 0) continue;
      var cCode = h.indexOf('품목코드'), cQty = h.indexOf(out ? '출고수량' : '입고수량'), cCur = h.indexOf('화폐단위');
      var cWho = out ? h.indexOf('출고처명') : h.indexOf('거래처명');
      var res = [];
      for (var j = r + 1; j < rows.length; j++) {
        var x = rows[j] || [], name = String(x[cName] == null ? '' : x[cName]).trim(), date = toDate(x[cDate]);
        if (!name || !date) continue;
        res.push({ code: cCode >= 0 ? String(x[cCode] || '').trim() : '', name: name, date: date, qty: +x[cQty] || 0, price: +x[cPrice] || 0,
          cur: cCur >= 0 ? String(x[cCur] || '').trim().toUpperCase() : '', who: cWho >= 0 ? String(x[cWho] || '').trim() : '', kind: out ? 'out' : 'in' });
      }
      return res;
    }
    return null;
  }

  function month() { return W.month(); }
  function cu() { var c = W.cu(); return isFinite(c) && c > 0 ? c : W.state().hist[month()]; }
  function fx() { return W.num($('woFx').value); }
  function margin() { return W.num($('woMargin').value); }
  function usdOf(krw) { return W.roundTo(krw * (1 + margin() / 100) / fx(), 5); }
  function krwOf(it) { var p = W.priceOf(it, cu()); return p && !p.out ? p.v : null; }
  function f5(v) { return v == null ? '' : v.toFixed(5); }

  function compute() {
    if (!data) return null;
    var groups = {}, list = [];
    data.rows.forEach(function (r) {
      if (r.kind === 'in' && !/비아이티|BIT/i.test(r.who)) return;        // 입고 파일: 비아이티(LS) 줄만
      if (r.kind === 'out' && r.cur && r.cur !== 'USD') return;            // 출고 파일: USD 출고만
      var gk = E.groupKey(VENDOR, r.name);
      if (r.kind === 'out' && !E.candidates(VENDOR, gk).length) return;    // 출고 파일: 단가표에 있는 전선만
      var k = r.code || r.name, g = groups[k];
      if (!g) { g = groups[k] = { code: r.code, name: r.name, gk: gk, n: 0, qty: 0, erp: {}, nOut: 0, last: '' }; list.push(g); }
      g.n++; g.qty += r.qty; if (r.date > g.last) g.last = r.date;
      if (r.kind === 'out' && r.price > 0 && r.date.slice(0, 7) === month()) { g.erp[r.price] = (g.erp[r.price] || 0) + 1; g.nOut++; }
    });
    var ok = isFinite(fx()) && fx() > 0 && isFinite(margin()) && cu() > 0, nBad = 0, nNone = 0;
    list.forEach(function (g) {
      var pk = E.pickItem(VENDOR, g.gk), cands = E.candidates(VENDOR, g.gk);
      g.item = pk.item; g.manual = pk.manual;
      g.krw = g.item && ok ? krwOf(g.item) : null;
      g.usd = g.krw == null ? null : usdOf(g.krw);
      g.alt = cands.filter(function (it) { return it !== g.item; }).map(function (it) { var k = ok ? krwOf(it) : null; return { item: it, krw: k, usd: k == null ? null : usdOf(k) }; });
      if (g.usd == null) nNone++;
      g.chk = Object.keys(g.erp).map(function (p) {
        p = +p; var how = '';
        if (g.usd != null && Math.abs(p - g.usd) < 1e-9) how = 'ok';
        else g.alt.forEach(function (a) { if (!how && a.usd != null && Math.abs(p - a.usd) < 1e-9) how = 'alt:' + (a.item.note || '일반') ; });
        if (!how) { how = 'bad'; nBad++; }
        return { p: p, n: g.erp[p], how: how };
      });
    });
    list.sort(function (a, b) { return a.gk < b.gk ? -1 : a.gk > b.gk ? 1 : (a.name < b.name ? -1 : 1); });
    return { list: list, ok: ok, nBad: nBad, nNone: nNone };
  }

  function itemLabel(it) { return it.name + ' ' + (it.spec || '') + (it.note ? ' [' + it.note + ']' : ''); }
  function render() {
    var box = $('woOut'); if (!box) return;
    var st = W.state(), esc = W.esc, fmt = W.fmt, m = month();
    $('woInfo').innerHTML = m + ' · 내수동가 ' + (cu() > 0 ? '<b>' + fmt(cu()) + '</b>원' : '<span class="warn">없음 (1번 칸)</span>') +
      ' · 출고단가 = 당월 원화 단가 × ' + (1 + (margin() || 0) / 100).toFixed(2) + ' ÷ ' + (fx() > 0 ? fmt(fx()) : '<span class="warn">환율?</span>') + ', 소수 5자리 반올림';
    if (!data) { box.innerHTML = ''; return; }
    var c = compute();
    var s = '<div class="box"><b>' + esc(data.files.join(', ')) + '</b> · LS 전선 품목 <b>' + c.list.length + '</b>개';
    if (!c.ok) s += ' · <span class="warn">내수동가 · 환율 · 마진을 넣으면 계산합니다</span>';
    if (c.nNone && c.ok) s += ' · <span class="warn">단가표 줄 없음 ' + c.nNone + '개</span>';
    if (data.rows.some(function (r) { return r.kind === 'out'; })) s += c.nBad ? ' · <span class="warn"><b>' + m + ' 전산 출고단가가 계산과 다른 값 ' + c.nBad + '개</b></span>' : ' · ' + m + ' 전산 출고단가 모두 계산과 같음';
    s += '</div>';
    s += '<div class="row"><button class="sm pri" id="woCopy">📋 출고단가 복사</button><button class="sm" id="woXlsx">⬇ 엑셀 받기</button><span id="woMsg" class="hint"></span></div>';
    s += '<div class="wpTbl"><table class="grid"><thead><tr><th>품목코드</th><th>품목명</th><th>줄</th><th>단가표 줄</th><th>원화 단가</th><th>출고단가 USD</th><th>다른 줄 USD</th><th>전산 출고단가 (' + m + ')</th></tr></thead><tbody>';
    c.list.forEach(function (g) {
      var opts = '<option value="">(연결 안 함)</option>', sel = g.item ? W.keyOf(g.item) : '';
      st.items.filter(function (it) { return it.vendor === VENDOR; }).forEach(function (it) {
        var k = W.keyOf(it); opts += '<option value="' + esc(k) + '"' + (k === sel ? ' selected' : '') + '>' + esc(itemLabel(it)) + '</option>';
      });
      var bad = g.chk.some(function (x) { return x.how === 'bad'; });
      var chk = g.chk.map(function (x) {
        return f5(x.p) + (x.n > 1 ? ' ×' + x.n : '') + ' ' + (x.how === 'ok' ? '✔' : x.how === 'bad' ? '<b class="warn">✖ 다름</b>' : '✔ <span class="hint">' + esc(x.how.slice(4)) + ' 줄 값</span>');
      }).join('<br>');
      var alt = g.alt.map(function (a) { return f5(a.usd) + ' <span class="hint">' + esc(a.item.note || '일반') + '</span>'; }).join('<br>');
      s += '<tr class="' + (bad ? 'wpBad' : g.usd == null && c.ok ? 'wpOut' : '') + '"><td>' + esc(g.code) + '</td><td>' + esc(g.name) + '</td><td class="n">' + g.n + '</td>' +
        '<td><select class="woMap" data-g="' + esc(g.gk) + '">' + opts + '</select>' + (g.manual ? '' : ' <span class="hint">자동</span>') + '</td>' +
        '<td class="n">' + (g.krw == null ? '' : fmt(g.krw, g.item.dec)) + '</td><td class="n woCp" data-cp="' + f5(g.usd) + '" title="눌러서 복사"><b>' + f5(g.usd) + '</b></td><td class="n">' + alt + '</td><td>' + chk + '</td></tr>';
    });
    if (!c.list.length) s += '<tr><td colspan="8">LS(비아이티) 전선 줄이 없습니다. 비아이티 입고 파일이나 태국 출고 파일을 넣어 주세요.</td></tr>';
    s += '</tbody></table></div>';
    box.innerHTML = s; box._c = c;
  }

  function aoaOut(c) {
    var aoa = [[month() + ' LS 전선 출고단가 (내수동가 ' + cu() + '원/kg · 환율 ' + fx() + ' · 마진 ' + margin() + '%)'], [],
      ['품목코드', '품목명', '단가표 줄', '원화 단가', '출고단가 USD', '다른 줄', '다른 줄 USD', '전산 출고단가', '확인']];
    c.list.forEach(function (g) {
      aoa.push([g.code, g.name, g.item ? itemLabel(g.item) : '', g.krw == null ? '' : g.krw, g.usd == null ? '' : g.usd,
        g.alt.map(function (a) { return a.item.note || '일반'; }).join(', '), g.alt.map(function (a) { return f5(a.usd); }).join(', '),
        g.chk.map(function (x) { return f5(x.p); }).join(', '), g.chk.map(function (x) { return x.how === 'ok' ? '같음' : x.how === 'bad' ? '다름' : x.how.slice(4) + ' 줄 값'; }).join(', ')]);
    });
    return aoa;
  }
  function copyText(t, msg) {
    var done = function () { $('woMsg').textContent = msg; };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(t).then(done, done); else done();
  }
  function xlsx() {
    var c = $('woOut')._c; if (!c) return;
    var ws = XLSX.utils.aoa_to_sheet(aoaOut(c));
    ws['!cols'] = [{ wch: 13 }, { wch: 32 }, { wch: 34 }, { wch: 9 }, { wch: 12 }, { wch: 8 }, { wch: 12 }, { wch: 14 }, { wch: 10 }];
    var wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'LS 출고단가');
    XLSX.writeFile(wb, 'LS 출고단가_' + month().replace('-', '') + '.xlsx');
  }

  function readFile(file) {
    var fr = new FileReader();
    fr.onload = function () {
      var wb; try { wb = XLSX.read(new Uint8Array(fr.result), { type: 'array' }); } catch (e) { $('woMsgTop').textContent = file.name + ': 엑셀을 읽지 못했습니다.'; return; }
      var rows = null;
      for (var i = 0; i < wb.SheetNames.length && !rows; i++) rows = parseRows(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[i]], { header: 1, raw: true }));
      if (!rows) { $('woMsgTop').textContent = file.name + ': 품목명·입고일자(출고일자)·단가 머리글을 찾지 못했습니다.'; return; }
      if (!data) data = { files: [], rows: [] };
      data.files.push(file.name); data.rows = data.rows.concat(rows);
      $('woMsgTop').textContent = '';
      render();
    };
    fr.readAsArrayBuffer(file);
  }

  function loadFx() {
    var st = W.state(), m = month(), fxs = st.fx || {};
    var v = fxs[m];
    if (v == null) { var ks = Object.keys(fxs).filter(function (k) { return k < m; }).sort(); v = ks.length ? fxs[ks[ks.length - 1]] : ''; $('woFxNote').textContent = v ? '이번 달 환율이 아직 없어 지난달 값을 넣어 두었습니다. 1일 공지 환율로 바꿔 주세요.' : '매월 1일 공지 환율(예: 1,340)을 넣어 주세요.'; }
    else $('woFxNote').textContent = '';
    $('woFx').value = v;
    $('woMargin').value = st.outMargin != null ? st.outMargin : 6;
  }
  function init() {
    var drop = $('woDrop'), inp = $('woFiles'); if (!drop) return;
    loadFx();
    $('wpMonth').addEventListener('change', function () { loadFx(); render(); });
    $('woFx').addEventListener('input', function () { var st = W.state(), v = W.num($('woFx').value); st.fx = st.fx || {}; if (v > 0) { st.fx[month()] = v; $('woFxNote').textContent = ''; } W.save(); render(); });
    $('woMargin').addEventListener('input', function () { var st = W.state(), v = W.num($('woMargin').value); if (isFinite(v)) { st.outMargin = v; W.save(); } render(); });
    drop.addEventListener('click', function () { inp.click(); });
    inp.addEventListener('change', function () { Array.prototype.forEach.call(inp.files, readFile); inp.value = ''; });
    drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('over'); });
    drop.addEventListener('dragleave', function () { drop.classList.remove('over'); });
    drop.addEventListener('drop', function (e) { e.preventDefault(); drop.classList.remove('over'); Array.prototype.forEach.call(e.dataTransfer.files, readFile); });
    $('woClear').addEventListener('click', function () { data = null; render(); });
    $('woOut').addEventListener('change', function (e) {
      if (!e.target.classList.contains('woMap')) return;
      var st = W.state(); st.erpMap = st.erpMap || {}; st.erpMap[e.target.getAttribute('data-g')] = e.target.value; W.save(); W.onChange && W.onChange();
    });
    $('woOut').addEventListener('click', function (e) {
      var c = $('woOut')._c;
      if (e.target.id === 'woCopy' && c) copyText(c.list.map(function (g) { return [g.code, g.name, f5(g.usd)].join('\t'); }).join('\n'), c.list.length + '개 복사했습니다 (품목코드 · 품목명 · 출고단가).');
      else if (e.target.id === 'woXlsx') xlsx();
      else { var td = e.target.closest('td.woCp'); if (td && td.getAttribute('data-cp')) copyText(td.getAttribute('data-cp'), td.getAttribute('data-cp') + ' 복사'); }
    });
    render();
  }
  // 1~4번 칸이 바뀌면 같이 다시 그림 (4번의 onChange 뒤에 이어서)
  var prev = W.onChange;
  W.onChange = function () { if (prev) prev(); render(); };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();
