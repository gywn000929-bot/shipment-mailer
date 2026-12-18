// 전선 연동단가 계산기 (wire-price.html)
// 내수동가 하나로 품목별 당월 단가를 계산한다.
//  - 공식형(LS/BIT E&M 단가표): 단가 = 기준단가 + (내수동가 - 기준동가) x 동량/1000 + 주석량 x 주석가/1000
//  - 구간형(명보 연동단가표): 내수동가가 속한 100원 구간의 단가
// 품목 목록·월별 동가는 이 PC 브라우저(localStorage)에 저장한다.
(function () {
  'use strict';
  var KEY = 'daea_wire_price_v1';
  var $ = function (id) { return document.getElementById(id); };

  // 저장소가 공개라 업체 단가 데이터는 코드에 넣지 않는다. 처음엔 3번 칸에 업체 단가표를 넣어 목록을 만든다.
  var DEFAULT_ITEMS = [];
  var DEFAULT_HIST = {};

  var st = load();
  function load() {
    try { var s = JSON.parse(localStorage.getItem(KEY) || 'null'); if (s && s.items) return s; } catch (e) {}
    return { items: JSON.parse(JSON.stringify(DEFAULT_ITEMS)), hist: JSON.parse(JSON.stringify(DEFAULT_HIST)), stmt: {} };
  }
  function save() { try { localStorage.setItem(KEY, JSON.stringify(st)); } catch (e) {} }

  // ---- 계산 ----
  function roundTo(v, d) { var p = Math.pow(10, d || 0); return Math.round(v * p + 1e-9) / p; }
  function cuFromLme(lme, tts, prem) { return Math.round((lme + prem) * tts / 1000); }
  function priceOf(it, cu) {
    if (!(cu > 0)) return null;
    var v;
    if (it.type === 'b') {
      var b = it.bands || []; if (!b.length) return null;
      var lo = Math.floor(cu / 100) * 100, hit = null;
      for (var i = 0; i < b.length; i++) if (b[i][0] === lo) hit = b[i];
      if (!hit) return { out: true, min: b[0][0], max: b[b.length - 1][0] + 99 };
      v = hit[1];
    } else {
      v = (+it.base || 0) + (cu - (+it.cuBase || 0)) * (+it.cu || 0) / 1000 + (+it.sn || 0) * (+it.snPrice || 0) / 1000;
    }
    return { v: roundTo(v, it.dec), raw: v };
  }
  function keyOf(it) { return [it.vendor, it.name, it.spec, it.note].join('|'); }
  function fmt(v, d) { return v == null ? '' : v.toLocaleString('ko-KR', { minimumFractionDigits: d || 0, maximumFractionDigits: d || 0 }); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function num(s) { var v = parseFloat(String(s == null ? '' : s).replace(/[,\s원\\]/g, '')); return isFinite(v) ? v : NaN; }
  function prevMonth(m) { var y = +m.slice(0, 4), mo = +m.slice(5, 7) - 1; if (mo < 1) { mo = 12; y--; } return y + '-' + (mo < 10 ? '0' : '') + mo; }

  // ---- 화면 ----
  function curMonth() { return $('wpMonth').value; }
  function curCu() { return num($('wpCu').value); }

  function render() {
    var m = curMonth(), cu = curCu(), pm = prevMonth(m), pcu = st.hist[pm];
    $('wpPrevInfo').textContent = pcu ? '전월(' + pm + ') 내수동가 ' + fmt(pcu) + '원 → 차이 ' + (isFinite(cu) ? (cu - pcu >= 0 ? '+' : '') + fmt(cu - pcu) + '원' : '-') : '전월 동가 기록 없음 (전월 단가 칸이 비어 있습니다)';
    var rows = '', nBad = 0, nChg = 0, nOut = 0;
    st.items.forEach(function (it, i) {
      var p = priceOf(it, cu), pp = pcu ? priceOf(it, pcu) : null, k = keyOf(it);
      var v = p && !p.out ? p.v : null, pv = pp && !pp.out ? pp.v : null;
      var sv = st.stmt[k], cls = '', mark = '';
      if (p && p.out) { nOut++; cls = 'wpOut'; mark = '구간 밖(' + fmt(p.min) + '~' + fmt(p.max) + ')'; }
      if (v != null && sv != null && sv !== '' && isFinite(+sv)) {
        if (Math.abs(+sv - v) > 1e-9) { nBad++; cls = 'wpBad'; mark = '명세서 ' + fmt(+sv, it.dec) + ' ≠ 계산 ' + fmt(v, it.dec) + (it.type === 'b' ? hintBand(it, +sv) : ''); }
        else mark = '✔ 일치';
      }
      if (v != null && pv != null && v !== pv) nChg++;
      var d = v != null && pv != null ? roundTo(v - pv, it.dec) : null;
      rows += '<tr class="' + cls + '"><td class="c">' + (i + 1) + '</td><td>' + esc(it.vendor) + '</td><td>' + esc(it.name) + '</td><td>' + esc(it.spec) + '</td><td class="c">' + esc(it.note) + '</td>' +
        '<td class="c">' + (it.type === 'b' ? '구간' : '공식') + '</td>' +
        '<td class="n">' + (pv == null ? '' : fmt(pv, it.dec)) + '</td><td class="n"><b>' + (v == null ? '' : fmt(v, it.dec)) + '</b></td>' +
        '<td class="n">' + (d == null ? '' : (d > 0 ? '+' : '') + fmt(d, it.dec)) + '</td>' +
        '<td><input class="q wpStmt" data-k="' + esc(k) + '" placeholder="명세서 단가" value="' + esc(sv == null ? '' : sv) + '"></td><td>' + esc(mark) + '</td>' +
        '<td class="c"><button class="sm wpEdit" data-i="' + i + '">수정</button> <button class="sm wpDel" data-i="' + i + '">삭제</button></td></tr>';
    });
    $('wpBody').innerHTML = rows || '<tr><td colspan="12">품목이 없습니다. 아래 3번에서 업체 단가표를 넣어 주세요.</td></tr>';
    var s = '품목 ' + st.items.length + '개';
    if (isFinite(cu)) s += ' · 내수동가 <b>' + fmt(cu) + '</b>원 기준 계산' + (pcu ? ' · 전월보다 단가 바뀐 품목 ' + nChg + '개' : '');
    else s += ' · 내수동가를 넣으면 계산합니다';
    if (nBad) s += ' · <span class="warn"><b>명세서와 다른 단가 ' + nBad + '개</b></span>';
    if (nOut) s += ' · <span class="warn">구간표 밖 ' + nOut + '개 (업체에 새 구간표 요청)</span>';
    $('wpSum').innerHTML = s;
    if (window.WirePrice && typeof window.WirePrice.onChange === 'function') { try { window.WirePrice.onChange(); } catch (e) { console.error(e); } }
  }
  function hintBand(it, sv) { // 명세서 단가가 어느 구간 값인지
    var b = it.bands || [];
    for (var i = 0; i < b.length; i++) if (roundTo(b[i][1], it.dec) === sv) return ' · 명세서 값은 ' + fmt(b[i][0]) + '~' + fmt(b[i][0] + 99) + ' 구간';
    return '';
  }

  function onCuInput() {
    var m = curMonth(), cu = curCu();
    if (m && isFinite(cu) && cu > 0) { st.hist[m] = cu; save(); }
    render();
  }
  function onMonth() {
    var m = curMonth(); $('wpCu').value = st.hist[m] != null ? st.hist[m] : '';
    render();
  }
  function calcLme() {
    var lme = num($('wpLme').value), tts = num($('wpTts').value), pr = num($('wpPrem').value);
    if (!(lme > 0 && tts > 0 && isFinite(pr))) { $('wpLmeOut').textContent = 'LME 평균, 환율(TT/S) 평균, 프리미엄을 모두 넣어 주세요.'; return; }
    var cu = cuFromLme(lme, tts, pr);
    $('wpLmeOut').innerHTML = '(' + fmt(lme, 2) + ' + ' + fmt(pr) + ') × ' + fmt(tts, 2) + ' ÷ 1000 = <b>' + fmt(cu) + '</b>원/kg';
    $('wpCu').value = cu; onCuInput();
  }

  // ---- 결과 내보내기 ----
  function outRows() {
    var cu = curCu(), out = [];
    st.items.forEach(function (it) { var p = priceOf(it, cu); out.push([it.vendor, it.name, it.spec, it.note, it.unit || 'M', p && !p.out ? p.v : '']); });
    return out;
  }
  function copyTsv() {
    if (!isFinite(curCu())) { alert('내수동가를 먼저 넣어 주세요.'); return; }
    var t = outRows().map(function (r) { return r.join('\t'); }).join('\n');
    var done = function () { $('wpCopyMsg').textContent = '복사했습니다. 엑셀이나 전산 표에 붙여 넣으세요 (업체 · 품명 · 규격 · 비고 · 단위 · 당월 단가).'; };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(t).then(done, function () { fallbackCopy(t); done(); });
    else { fallbackCopy(t); done(); }
  }
  function fallbackCopy(t) { var a = document.createElement('textarea'); a.value = t; document.body.appendChild(a); a.select(); try { document.execCommand('copy'); } catch (e) {} a.remove(); }
  function downloadXlsx() {
    if (!isFinite(curCu())) { alert('내수동가를 먼저 넣어 주세요.'); return; }
    var m = curMonth(), cu = curCu(), pm = prevMonth(m), pcu = st.hist[pm];
    var aoa = [[m + ' 전선 연동단가 (내수동가 ' + cu + '원/kg)'], [], ['업체', '품명', '규격', '비고', '단위', '방식', '전월 단가', '당월 단가', '차이', '명세서 단가', '확인']];
    st.items.forEach(function (it) {
      var p = priceOf(it, cu), pp = pcu ? priceOf(it, pcu) : null, v = p && !p.out ? p.v : '', pv = pp && !pp.out ? pp.v : '';
      var sv = st.stmt[keyOf(it)]; sv = sv == null || sv === '' ? '' : +sv;
      aoa.push([it.vendor, it.name, it.spec, it.note, it.unit || 'M', it.type === 'b' ? '구간' : '공식', pv, v, v !== '' && pv !== '' ? roundTo(v - pv, it.dec) : '', sv, sv === '' || v === '' ? '' : (sv === v ? '일치' : '다름')]);
    });
    var ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = [{ wch: 14 }, { wch: 26 }, { wch: 22 }, { wch: 8 }, { wch: 5 }, { wch: 6 }, { wch: 10 }, { wch: 10 }, { wch: 8 }, { wch: 10 }, { wch: 6 }];
    var wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, '연동단가');
    XLSX.writeFile(wb, '전선 연동단가_' + m.replace('-', '') + '_동가' + cu + '.xlsx');
  }

  // ---- 업체 단가표 읽기 ----
  function cellStr(v) { return String(v == null ? '' : v).replace(/\s+/g, ''); }
  function parseFormula(rows, vendor) { // LS/BIT 양식: 머리글에 동량·기준단가
    for (var r = 0; r < rows.length; r++) {
      var h = rows[r].map(cellStr), cCu = h.indexOf('동량'), cBase = h.indexOf('기준단가');
      if (cCu < 0 || cBase < 0) continue;
      var cName = h.findIndex(function (x) { return /^품명/.test(x); }), cSpec = h.findIndex(function (x) { return /^규격/.test(x); });
      var cSn = h.indexOf('주석량'), cSnFx = h.indexOf('주석영향'), cUnit = h.findIndex(function (x) { return /^단위/.test(x); }), cNote = h.indexOf('비고');
      var cNow = h.indexOf('당월단가'), cuNow = null;
      var cuBase = 7000, snPrice = 0, start = r + 1;
      for (var k = r + 1; k < Math.min(rows.length, r + 4); k++) { // 단위·구분 줄에 기준동가, 주석가
        var row = rows[k] || [];
        if (typeof row[cCu] === 'number') break; // 품목 줄 시작
        if (typeof row[cBase] === 'number') { cuBase = row[cBase]; if (cSnFx >= 0 && typeof row[cSnFx] === 'number') snPrice = row[cSnFx]; if (cNow >= 0 && typeof row[cNow] === 'number') cuNow = row[cNow]; }
        start = k + 1;
      }
      var items = [];
      for (var j = start; j < rows.length; j++) {
        var x = rows[j] || [], cu = x[cCu], base = x[cBase];
        if (typeof cu !== 'number' || typeof base !== 'number') continue;
        items.push({ vendor: vendor, name: String(x[cName] || '').trim(), spec: String(x[cSpec] || '').trim(), unit: String((cUnit >= 0 && x[cUnit]) || 'M').trim(), type: 'f', cu: cu, sn: cSn >= 0 ? (+x[cSn] || 0) : 0, base: base, cuBase: cuBase, snPrice: snPrice, dec: 1, note: cNote >= 0 ? String(x[cNote] || '').trim() : '' });
      }
      if (cuNow > 0) items.cuNow = cuNow; // 단가표에 적힌 당월 내수동가 (예: 18,384)
      return items;
    }
    return null;
  }
  function parseBands(rows, vendor) { // 명보 양식: 머리글에 "15,700~15,799" 같은 구간
    for (var r = 0; r < rows.length; r++) {
      var cols = [];
      (rows[r] || []).forEach(function (v, c) { var m = String(v == null ? '' : v).replace(/[\s,]/g, '').match(/^(\d{4,6})~(\d{4,6})$/); if (m) cols.push([c, +m[1]]); });
      if (cols.length < 3) continue;
      var h = (rows[r] || []).map(cellStr);
      var cName = h.findIndex(function (x) { return /제품명|품명|Name/i.test(x); }); if (cName < 0) cName = 1;
      var cUnit = h.findIndex(function (x) { return /^Unit$|^단위/i.test(x); });
      var items = [];
      for (var j = r + 1; j < rows.length; j++) {
        var x = rows[j] || [], bands = [];
        cols.forEach(function (cc) { if (typeof x[cc[0]] === 'number') bands.push([cc[1], Math.round(x[cc[0]] * 1000) / 1000]); });
        if (bands.length < 3 || !String(x[cName] || '').trim()) continue;
        items.push({ vendor: vendor, name: String(x[cName]).trim(), spec: '', unit: String((cUnit >= 0 && x[cUnit]) || 'M').trim(), type: 'b', bands: bands, dec: 0, note: '' });
      }
      return items;
    }
    return null;
  }
  function guessVendor(wb, fname) {
    var f = (fname || '').replace(/\.[^.]+$/, '');
    if (/명보/.test(f)) return '명보케이블';
    if (/BIT|비아이티|LS|내수동가/.test(f)) return 'BIT E&M(LS)';
    var t = '';
    wb.SheetNames.slice(0, 3).forEach(function (n) { t += JSON.stringify(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1 }).slice(0, 10)); });
    if (/명보/.test(t)) return '명보케이블';
    if (/비아이티|BIT/.test(t)) return 'BIT E&M(LS)';
    return f.replace(/\.[^.]+$/, '').slice(0, 20);
  }
  function readFile(file) {
    var fr = new FileReader();
    fr.onload = function () {
      var wb; try { wb = XLSX.read(new Uint8Array(fr.result), { type: 'array' }); } catch (e) { $('wpImpMsg').textContent = file.name + ': 엑셀을 읽지 못했습니다.'; return; }
      var vendor = guessVendor(wb, file.name), found = null, sheet = '';
      var names = wb.SheetNames.filter(function (n) { var s = (wb.Workbook && wb.Workbook.Sheets || []).find(function (x) { return x.name === n; }); return !(s && s.Hidden); });
      if (!names.length) names = wb.SheetNames;
      for (var i = names.length - 1; i >= 0 && !found; i--) {
        var rows = XLSX.utils.sheet_to_json(wb.Sheets[names[i]], { header: 1, raw: true });
        found = parseFormula(rows, vendor) || parseBands(rows, vendor); sheet = names[i];
        if (found && !found.length) found = null;
      }
      if (!found) { $('wpImpMsg').textContent = file.name + ': 동량·기준단가 또는 동가 구간(예: 15,700~15,799) 머리글을 찾지 못했습니다.'; return; }
      var replace = $('wpImpReplace').checked, before = st.items.length;
      if (replace) st.items = st.items.filter(function (it) { return it.vendor !== vendor; });
      var removed = before - st.items.length, keys = {};
      st.items.forEach(function (it) { keys[keyOf(it)] = 1; });
      var added = 0; found.forEach(function (it) { if (!keys[keyOf(it)]) { st.items.push(it); keys[keyOf(it)] = 1; added++; } });
      var cuMsg = '';
      if (found.cuNow > 0) { // 단가표의 당월 내수동가: 이번 달 칸이 비어 있으면 채운다
        if (!isFinite(curCu())) { $('wpCu').value = found.cuNow; st.hist[curMonth()] = found.cuNow; cuMsg = ' · 내수동가 ' + fmt(found.cuNow) + '원을 ' + curMonth() + ' 칸에 넣음'; }
        else if (curCu() !== found.cuNow) cuMsg = ' · <span class="warn">표의 내수동가 ' + fmt(found.cuNow) + '원 ≠ 1번 칸 ' + fmt(curCu()) + '원 (적용 월 확인)</span>';
      }
      save(); render();
      $('wpImpMsg').innerHTML = '<b>' + esc(file.name) + '</b> (' + esc(sheet) + ' 시트): ' + esc(vendor) + ' 품목 ' + found.length + '개 읽음' + (replace ? ' · 기존 ' + removed + '개 교체' : '') + ' · 추가 ' + added + '개' + (found[0].type === 'f' ? ' · 기준동가 ' + fmt(found[0].cuBase) + ', 주석가 ' + fmt(found[0].snPrice) : '') + cuMsg;
    };
    fr.readAsArrayBuffer(file);
  }

  // ---- 품목 수정 ----
  function editItem(i) {
    var it = st.items[i]; if (!it) return;
    if (it.type === 'b') {
      var v = prompt('업체 / 품명 / 단위 (| 로 구분)\n구간 단가는 업체 단가표를 다시 넣어 바꿉니다.', [it.vendor, it.name, it.unit].join(' | '));
      if (v == null) return; var p = v.split('|').map(function (s) { return s.trim(); });
      it.vendor = p[0] || it.vendor; it.name = p[1] || it.name; it.unit = p[2] || it.unit;
    } else {
      var w = prompt('업체 | 품명 | 규격 | 비고 | 동량(g/m) | 주석량(g/m) | 기준단가 | 기준동가 | 주석가 | 소수 자리', [it.vendor, it.name, it.spec, it.note, it.cu, it.sn, it.base, it.cuBase, it.snPrice, it.dec].join(' | '));
      if (w == null) return; var q = w.split('|').map(function (s) { return s.trim(); });
      if (q.length < 10 || [4, 5, 6, 7, 8, 9].some(function (n) { return !isFinite(num(q[n])); })) { alert('칸 수나 숫자를 확인해 주세요. 바꾸지 않았습니다.'); return; }
      it.vendor = q[0]; it.name = q[1]; it.spec = q[2]; it.note = q[3]; it.cu = num(q[4]); it.sn = num(q[5]); it.base = num(q[6]); it.cuBase = num(q[7]); it.snPrice = num(q[8]); it.dec = num(q[9]);
    }
    save(); render();
  }
  function addItem() {
    var w = prompt('새 공식형 품목\n업체 | 품명 | 규격 | 비고 | 동량(g/m) | 주석량(g/m) | 기준단가 | 기준동가 | 주석가 | 소수 자리', 'BIT E&M(LS) |  |  |  | 0 | 0 | 0 | 7000 | 18770 | 1');
    if (w == null) return; var q = w.split('|').map(function (s) { return s.trim(); });
    if (q.length < 10 || !q[1] || [4, 5, 6, 7, 8, 9].some(function (n) { return !isFinite(num(q[n])); })) { alert('품명과 숫자 칸을 확인해 주세요. 추가하지 않았습니다.'); return; }
    st.items.push({ vendor: q[0], name: q[1], spec: q[2], note: q[3], unit: 'M', type: 'f', cu: num(q[4]), sn: num(q[5]), base: num(q[6]), cuBase: num(q[7]), snPrice: num(q[8]), dec: num(q[9]) });
    save(); render();
  }

  function init() {
    var now = new Date(), m = now.getFullYear() + '-' + ('0' + (now.getMonth() + 1)).slice(-2);
    $('wpMonth').value = m; onMonth();
    $('wpMonth').addEventListener('change', onMonth);
    $('wpCu').addEventListener('input', onCuInput);
    $('wpLmeBtn').addEventListener('click', calcLme);
    $('wpCopy').addEventListener('click', copyTsv);
    $('wpXlsx').addEventListener('click', downloadXlsx);
    $('wpAdd').addEventListener('click', addItem);
    $('wpReset').addEventListener('click', function () {
      if (!confirm('품목 목록을 모두 비울까요? 월별 동가 기록은 그대로 둡니다.')) return;
      st.items = JSON.parse(JSON.stringify(DEFAULT_ITEMS)); st.stmt = {}; save(); render();
    });
    $('wpClearStmt').addEventListener('click', function () { st.stmt = {}; save(); render(); });
    $('wpBody').addEventListener('input', function (e) {
      if (!e.target.classList.contains('wpStmt')) return;
      var v = e.target.value.trim(), k = e.target.getAttribute('data-k');
      if (v === '') delete st.stmt[k]; else { var n = num(v); if (isFinite(n)) st.stmt[k] = n; }
      save(); clearTimeout(editItem.t); editItem.t = setTimeout(function () { var a = document.activeElement, ak = a && a.getAttribute('data-k'), pos = a && a.selectionStart; render(); if (ak) { var el = document.querySelector('.wpStmt[data-k="' + CSS.escape(ak) + '"]'); if (el) { el.focus(); try { el.setSelectionRange(pos, pos); } catch (e2) {} } } }, 500);
    });
    $('wpBody').addEventListener('click', function (e) {
      var t = e.target, i = +t.getAttribute('data-i');
      if (t.classList.contains('wpEdit')) editItem(i);
      else if (t.classList.contains('wpDel')) { if (confirm((st.items[i].name || '') + ' 품목을 목록에서 뺄까요?')) { st.items.splice(i, 1); save(); render(); } }
    });
    var drop = $('wpDrop'), inp = $('wpFiles');
    drop.addEventListener('click', function () { inp.click(); });
    inp.addEventListener('change', function () { Array.prototype.forEach.call(inp.files, readFile); inp.value = ''; });
    drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('over'); });
    drop.addEventListener('dragleave', function () { drop.classList.remove('over'); });
    drop.addEventListener('drop', function (e) { e.preventDefault(); drop.classList.remove('over'); Array.prototype.forEach.call(e.dataTransfer.files, readFile); });
  }
  window.WirePrice = { priceOf: priceOf, cuFromLme: cuFromLme, parseFormula: parseFormula, parseBands: parseBands,
    state: function () { return st; }, save: save, keyOf: keyOf, month: curMonth, cu: curCu, roundTo: roundTo, fmt: fmt, esc: esc, num: num, onChange: (window.WirePrice || {}).onChange };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();
