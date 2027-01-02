
/* ===== Xuất Word (.docx) thật cho văn bản hành chính — thể thức NĐ 30/2020/NĐ-CP =====
   Nhận HTML của văn bản (đúng chuỗi html mà phần mềm vẫn dùng để in), trả về Blob .docx.
   - Đầu văn bản / chữ ký dựng bằng ĐOẠN VĂN + DẤU TAB (p.tab), không dùng bảng bố cục.
   - Bảng dữ liệu thật (điểm danh, thống kê) vẫn là bảng Word.
   - Không phụ thuộc thư viện ngoài (tự ghi gói ZIP kiểu "store"). */
(function (G) {
  'use strict';
  var TW_CM = 567, TW_PT = 20;
  var esc = function (s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); };
  var NBSP = ' ';

  // ---------- đọc CSS rất nhỏ ----------
  function docKhai(s) { var o = {}; String(s || '').split(';').forEach(function (x) { var i = x.indexOf(':'); if (i > 0) o[x.slice(0, i).trim().toLowerCase()] = x.slice(i + 1).trim(); }); return o; }
  function laySheet(doc) {
    var t = Array.prototype.map.call(doc.querySelectorAll('style'), function (s) { return s.textContent; }).join('\n');
    t = t.replace(/\/\*[\s\S]*?\*\//g, '');
    var kq = {}, re = /([^{}@]+)\{([^{}]*)\}/g, m;
    while ((m = re.exec(t))) m[1].split(',').forEach(function (sel) { sel = sel.trim().toLowerCase(); if (sel) kq[sel] = Object.assign(kq[sel] || {}, docKhai(m[2])); });
    return kq;
  }
  function doDai(v) { // → twips; hỗ trợ cm, pt, mm
    if (v == null) return null; var m = /^(-?[\d.]+)\s*(cm|pt|mm)?$/i.exec(String(v).trim()); if (!m) return null;
    var n = parseFloat(m[1]), u = (m[2] || 'pt').toLowerCase();
    return Math.round(u === 'cm' ? n * TW_CM : u === 'mm' ? n * TW_CM / 10 : n * TW_PT);
  }
  function margin4(v) { // "a b c d" | "a b" | "a" → {t,r,b,l} (twips)
    var p = String(v || '').trim().split(/\s+/).map(doDai); if (!p.length || p[0] == null) return null;
    if (p.length === 1) p = [p[0], p[0], p[0], p[0]]; else if (p.length === 2) p = [p[0], p[1], p[0], p[1]]; else if (p.length === 3) p = [p[0], p[1], p[2], p[1]];
    return { t: p[0], r: p[1], b: p[2], l: p[3] };
  }

  // ---------- trạng thái chữ ----------
  function chuTuStyle(st, sty) {
    var n = Object.assign({}, st);
    if (sty['font-size']) { var m = /([\d.]+)pt/.exec(sty['font-size']); if (m) n.sz = Math.round(parseFloat(m[1]) * 2); }
    if (sty['font']) { var f = /([\d.]+)pt/.exec(sty['font']); if (f) n.sz = Math.round(parseFloat(f[1]) * 2); }
    if (sty['font-weight'] && /bold|[6-9]00/.test(sty['font-weight'])) n.b = true;
    if (sty['font-style'] === 'italic') n.i = true;
    if (sty['text-decoration'] && /underline/.test(sty['text-decoration'])) n.u = true;
    if (sty.color) { var c = /^#([0-9a-f]{6})$/i.exec(sty.color) || /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(sty.color); if (c) n.color = c.length === 2 ? c[1].toUpperCase() : (c[1] + c[1] + c[2] + c[2] + c[3] + c[3]).toUpperCase(); }
    return n;
  }
  function rPr(st) {
    var x = '';
    if (st.b) x += '<w:b/><w:bCs/>'; if (st.i) x += '<w:i/><w:iCs/>'; if (st.u) x += '<w:u w:val="single"/>';
    if (st.color) x += '<w:color w:val="' + st.color + '"/>';
    if (st.sz) x += '<w:sz w:val="' + st.sz + '"/><w:szCs w:val="' + st.sz + '"/>';
    if (st.sup) x += '<w:vertAlign w:val="superscript"/>'; else if (st.sub) x += '<w:vertAlign w:val="subscript"/>';
    return x ? '<w:rPr>' + x + '</w:rPr>' : '';
  }
  function run(text, st) { return text === '' ? '' : '<w:r>' + rPr(st) + '<w:t xml:space="preserve">' + esc(text) + '</w:t></w:r>'; }

  // ---------- chữ trong dòng ----------
  // Trả về chuỗi XML các <w:r>. Khoảng trắng HTML được gộp; NBSP được giữ.
  function noiDung(node, st, ctx) {
    var out = '';
    node.childNodes.forEach(function (c) {
      if (c.nodeType === 3) {
        var t = c.nodeValue.replace(/[ \t\r\n]+/g, ' ');
        out += run(t, st);
      } else if (c.nodeType === 1) {
        var tag = c.tagName.toLowerCase();
        if (tag === 'br') out += '<w:r><w:br/></w:r>';
        else if (tag === 'script' || tag === 'style') { }
        else {
          var n = Object.assign({}, st);
          if (tag === 'b' || tag === 'strong' || tag === 'th') n.b = true;
          if (tag === 'i' || tag === 'em') n.i = true;
          if (tag === 'u') n.u = true; if (tag === 'sup') n.sup = true; if (tag === 'sub') n.sub = true;
          n = chuTuStyle(n, docKhai(c.getAttribute('style')));
          out += noiDung(c, n, ctx);
        }
      }
    });
    return out;
  }
  // gọt khoảng trắng đầu/cuối của đoạn (chỉ ở dạng XML text đầu tiên / cuối cùng)
  function gotRuns(xml) {
    xml = xml.replace(/^(<w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:t xml:space="preserve">) +/, '$1');
    xml = xml.replace(/ +(<\/w:t><\/w:r>)$/, '$1');
    return xml;
  }

  // ---------- đoạn văn ----------
  function paraProps(el, ctx, op) {
    var cls = (el.getAttribute('class') || '').split(/\s+/), sty = docKhai(el.getAttribute('style'));
    var tag = el.tagName.toLowerCase();
    var cs = Object.assign({}, ctx.css[tag === 'p' ? 'p' : tag] || {});
    cls.forEach(function (k) { if (k) Object.assign(cs, ctx.css['p.' + k] || {}); });
    Object.assign(cs, sty);
    var jc = null, al = (el.getAttribute('align') || cs['text-align'] || '').toLowerCase();
    if (al === 'center') jc = 'center'; else if (al === 'right') jc = 'right'; else if (al === 'justify') jc = 'both'; else if (al === 'left') jc = 'left';
    var before = 0, after = 6 * TW_PT;
    var base = margin4(cs.margin); if (base) { before = base.t; after = base.b; }
    var mg = margin4(cs.margin), left = 0, right = 0;
    if (mg) { before = mg.t; after = mg.b; left = mg.l; right = mg.r; }
    if (cs['margin-top'] != null && doDai(cs['margin-top']) != null) before = doDai(cs['margin-top']);
    if (cs['margin-bottom'] != null && doDai(cs['margin-bottom']) != null) after = doDai(cs['margin-bottom']);
    if (cs['margin-left'] != null && doDai(cs['margin-left']) != null) left = doDai(cs['margin-left']);
    if (cs['margin-right'] != null && doDai(cs['margin-right']) != null) right = doDai(cs['margin-right']);
    var first = doDai(cs['text-indent']) || 0;
    var line = 0, rule = 'auto';
    var lh = cs['line-height'];
    if (lh) { var pm = /^([\d.]+)%$/.exec(lh); if (pm) line = Math.round(240 * parseFloat(pm[1]) / 100); else { var d = doDai(lh); if (d) { line = d; rule = 'exact'; } } }
    var x = '';
    if (op && op.keep || /avoid/.test(cs['page-break-after'] || '') || cls.indexOf('kn') >= 0) x += '<w:keepNext/>';
    if (/always|page/.test(cs['page-break-before'] || '') && !/avoid/.test(cs['page-break-before'])) x += '<w:pageBreakBefore/>';
    var khg = el.getAttribute && el.getAttribute('data-khung'); if (khg) { var ka = khg.split(';'); x += '<w:framePr w:w="' + doDai(ka[2] + 'cm') + '" w:hSpace="113" w:wrap="' + (ka[3] || 'around') + '" w:vAnchor="page" w:hAnchor="page" w:x="' + doDai(ka[0] + 'cm') + '" w:y="' + doDai(ka[1] + 'cm') + '"/>'; }
    if (cs['border-bottom'] && /solid/.test(cs['border-bottom'])) x += '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>';
    if (op && op.tabs) x += op.tabs;
    x += '<w:spacing w:before="' + before + '" w:after="' + after + '"' + (line ? ' w:line="' + line + '" w:lineRule="' + rule + '"' : '') + '/>';
    if (left || right || first) x += '<w:ind w:left="' + left + '" w:right="' + right + '"' + (first > 0 ? ' w:firstLine="' + first + '"' : first < 0 ? ' w:hanging="' + (-first) + '"' : '') + '/>';
    if (jc) x += '<w:jc w:val="' + jc + '"/>';
    return { x: '<w:pPr>' + x + '</w:pPr>', cs: cs };
  }
  function chuGoc(el, ctx) {
    var st = Object.assign({}, ctx.base);
    var cls = (el.getAttribute('class') || '').split(/\s+/), cs = {};
    cls.forEach(function (k) { if (k) Object.assign(cs, ctx.css['p.' + k] || {}); });
    st = chuTuStyle(st, cs);
    return chuTuStyle(st, docKhai(el.getAttribute('style')));
  }
  function para(el, ctx) {
    var tag = el.tagName.toLowerCase();
    var st = chuGoc(el, ctx);
    if (tag === 'h3' || tag === 'h2' || tag === 'h1') { st.b = true; var hs = ctx.css[tag]; if (hs) st = chuTuStyle(st, hs); }
    var cls = (el.getAttribute('class') || '').split(/\s+/);
    if (cls.indexOf('tab') >= 0) return paraTab(el, ctx, st);
    if (cls.indexOf('ngat-cot') >= 0) return '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:br w:type="column"/></w:r></w:p>';
    if (cls.indexOf('khung-anh') >= 0) { var kw = doDai(el.getAttribute('data-w') || '3cm') || 1701, kh = doDai(el.getAttribute('data-h') || '4cm') || 2268; return '<w:p><w:pPr><w:framePr w:w="' + kw + '" w:h="' + kh + '" w:hRule="exact" w:wrap="around" w:hSpace="170" w:vAnchor="text" w:hAnchor="text" w:x="1" w:y="1"/><w:pBdr><w:top w:val="single" w:sz="6" w:space="1" w:color="000000"/><w:left w:val="single" w:sz="6" w:space="4" w:color="000000"/><w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/><w:right w:val="single" w:sz="6" w:space="4" w:color="000000"/></w:pBdr><w:spacing w:before="900" w:after="0"/><w:jc w:val="center"/></w:pPr>' + run('Ảnh', st) + '</w:p>'; }
    var pp = paraProps(el, ctx);
    var body = gotRuns(noiDung(el, st, ctx));
    if (/font-size:\s*2pt/.test(el.getAttribute('style') || '')) body = '<w:r><w:rPr><w:sz w:val="4"/></w:rPr><w:t></w:t></w:r>';
    return '<w:p>' + pp.x + body + '</w:p>';
  }
  // p.tab: data-cols="7:c|9:c"  (độ rộng cm : c/l/r) — mỗi cột là <span class="t">
  function paraTab(el, ctx, st) {
    var cols = String(el.getAttribute('data-cols') || '').split('|').map(function (s) { var p = s.split(':'); return { w: parseFloat(p[0]) || 0, a: (p[1] || 'l').charAt(0), ld: p[2] === 'ld' }; });
    var spans = Array.prototype.filter.call(el.childNodes, function (n) { return n.nodeType === 1 && n.tagName.toLowerCase() === 'span'; });
    var tabs = '', pos = 0, body = '', mark = st;
    cols.forEach(function (c, i) {
      var p = pos + (c.a === 'c' ? c.w / 2 : c.a === 'r' ? c.w : 0);
      var can = !(i === 0 && c.a === 'l');
      var sp = spans[i], n = sp ? chuTuStyle(st, docKhai(sp.getAttribute('style'))) : st;
      if (sp && (sp.textContent || '').replace(/[\s\u00a0]/g, '')) { var sz0 = (sp.querySelector('[style*="font-size"]') || sp).getAttribute('style'); var m2 = chuTuStyle(st, docKhai(sz0)); if (m2.sz) mark = m2; }
      if (can) { tabs += '<w:tab w:val="' + (c.a === 'c' ? 'center' : c.a === 'r' ? 'right' : 'left') + (c.ld ? '" w:leader="dot' : '') + '" w:pos="' + Math.round(p * TW_CM) + '"/>'; body += '<w:r>' + rPr({ sz: (mark.sz || n.sz) }) + '<w:tab/></w:r>'; }
      if (sp && (sp.textContent || '').replace(/[\s\u00a0]/g, '')) body += gotRuns(noiDung(sp, n, ctx));
      pos += c.w;
    });
    var pp = paraProps(el, ctx, { tabs: tabs ? '<w:tabs>' + tabs + '</w:tabs>' : '' });
    return '<w:p>' + pp.x.replace('</w:pPr>', rPr({ sz: mark.sz }) + '</w:pPr>') + body + '</w:p>';
  }

  // ---------- bảng dữ liệu ----------
  function bang(el, ctx) {
    var hang = Array.prototype.slice.call(el.querySelectorAll('tr')).filter(function (r) { return r.closest('table') === el; });
    var coVien = /luoi/.test(el.getAttribute('class') || '') || (el.getAttribute('border') && el.getAttribute('border') !== '0') || /border:\s*1px/.test(el.getAttribute('style') || '');
    var soCot = 0; hang.forEach(function (r) { var n = 0; Array.prototype.forEach.call(r.children, function (c) { n += parseInt(c.getAttribute('colspan') || '1', 10); }); if (n > soCot) soCot = n; });
    if (!soCot) return '';
    var R = 9070 + 0; // 16 cm = 9072 twips
    var wTong = ctx.wTong || 9072, widths = [], r0 = hang[0], i, rest = [];
    if (r0) { var tot = 0, co = 0; Array.prototype.forEach.call(r0.children, function (c) { var w = c.getAttribute('width'); var cs = parseInt(c.getAttribute('colspan') || '1', 10); var pc = w && /%$/.test(w) ? parseFloat(w) : null; if (pc != null && cs === 1) { widths.push(pc); tot += pc; co++; } else for (var k = 0; k < cs; k++) widths.push(null); }); }
    var cg = Array.prototype.filter.call(el.querySelectorAll('col'), function (c) { return c.closest('table') === el; });
    if (cg.length) { widths = []; cg.forEach(function (c) { var w = c.getAttribute('width'), pc = w && /%$/.test(w) ? parseFloat(w) : null, sp = parseInt(c.getAttribute('span') || '1', 10); for (var k = 0; k < sp; k++) widths.push(pc); }); }
    var conLai = 100 - (widths.filter(function (w) { return w != null; }).reduce(function (a, b) { return a + b; }, 0)), thieu = widths.filter(function (w) { return w == null; }).length;
    widths = widths.map(function (w) { return Math.round((w != null ? w : (thieu ? Math.max(conLai, 5) / thieu : 100 / soCot)) / 100 * wTong); });
    while (widths.length < soCot) widths.push(Math.round(wTong / soCot));
    var vien = coVien ? '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideH w:val="' + (/\bcham\b/.test(el.getAttribute('class') || '') ? 'dotted' : 'single') + '" w:sz="4" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders>' : '';
    var x = '<w:tbl><w:tblPr><w:tblW w:w="' + wTong + '" w:type="dxa"/>' + (/\bo12\b/.test(el.getAttribute('class') || '') ? '<w:tblInd w:w="-80" w:type="dxa"/>' : '') + vien + '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>' + widths.map(function (w) { return '<w:gridCol w:w="' + w + '"/>'; }).join('') + '</w:tblGrid>';
    hang.forEach(function (tr, ri) {
      var trSty = docKhai(tr.getAttribute('style'));
      var trH = trSty.height != null ? doDai(trSty.height) : null, laThead = !!(tr.parentNode && tr.parentNode.tagName && tr.parentNode.tagName.toLowerCase() === 'thead');
      x += '<w:tr><w:trPr><w:cantSplit/>' + (trH ? '<w:trHeight w:val="' + trH + '" w:hRule="' + (/exact/i.test(trSty['mso-height-rule'] || '') ? 'exact' : 'atLeast') + '"/>' : '') + ((ri === 0 && tr.querySelector('th')) || laThead ? '<w:tblHeader/>' : '') + '</w:trPr>';
      var ci = 0;
      var tiep = function () { while (ci < soCot && rest[ci] && rest[ci].n > 0) { var rc = rest[ci], w0 = 0; for (var k0 = 0; k0 < rc.cs; k0++) w0 += widths[ci + k0] || 0; x += '<w:tc><w:tcPr><w:tcW w:w="' + w0 + '" w:type="dxa"/>' + (rc.cs > 1 ? '<w:gridSpan w:val="' + rc.cs + '"/>' : '') + '<w:vMerge/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p></w:tc>'; rc.n--; ci += rc.cs; } };
      Array.prototype.forEach.call(tr.children, function (td) {
        tiep();
        var cs = parseInt(td.getAttribute('colspan') || '1', 10), rs = parseInt(td.getAttribute('rowspan') || '1', 10), w = 0; for (var k = 0; k < cs; k++) w += widths[ci + k] || 0;
        if (rs > 1) rest[ci] = { n: rs - 1, cs: cs };
        ci += cs;
        var tsty = docKhai(td.getAttribute('style'));
        var st = Object.assign({}, ctx.base); st = chuTuStyle(st, ctx.css['td'] || {}); st = chuTuStyle(st, trSty); st = chuTuStyle(st, tsty);
        if (td.tagName.toLowerCase() === 'th') st.b = true;
        var al = (td.getAttribute('align') || tsty['text-align'] || trSty['text-align'] || '').toLowerCase();
        var tcp = '<w:tcW w:w="' + w + '" w:type="dxa"/>' + (cs > 1 ? '<w:gridSpan w:val="' + cs + '"/>' : '') + (rs > 1 ? '<w:vMerge w:val="restart"/>' : '');
        if (/(^|\s)o(\s|$)/.test(td.getAttribute('class') || '')) tcp += '<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders>';
        if (/\bcheo\b/.test(td.getAttribute('class') || '')) tcp += '<w:tcBorders><w:tl2br w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders>';
        var bg = /background(?:-color)?:\s*#([0-9a-f]{6})/i.exec(td.getAttribute('style') || ''); if (bg) tcp += '<w:shd w:val="clear" w:color="auto" w:fill="' + bg[1].toUpperCase() + '"/>';
        tcp += '<w:vAlign w:val="' + ((td.getAttribute('valign') || '').toLowerCase() === 'middle' ? 'center' : 'top') + '"/>';
        var inner = '';
        var blocks = td.querySelector('p') ? Array.prototype.filter.call(td.children, function (c) { return /^(p|div)$/i.test(c.tagName); }) : null;
        if (blocks && blocks.length) blocks.forEach(function (b) { inner += para(b, ctx); });
        else inner = '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>' + (al === 'center' ? '<w:jc w:val="center"/>' : al === 'right' ? '<w:jc w:val="right"/>' : '') + '</w:pPr>' + gotRuns(noiDung(td, st, ctx)) + '</w:p>';
        x += '<w:tc><w:tcPr>' + tcp + '</w:tcPr>' + inner + '</w:tc>';
      });
      tiep();
      x += '</w:tr>';
    });
    return x + '</w:tbl>' + (/\bsat\b/.test(el.getAttribute('class') || '') ? '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="40" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>' : '<w:p><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr></w:p>');
  }

  // ---------- thân văn bản ----------
  function khoi(node, ctx) {
    var x = '';
    node.childNodes.forEach(function (c) {
      if (c.nodeType !== 1) return;
      var tag = c.tagName.toLowerCase();
      if (tag === 'div' && /\bcot2\b/.test(c.getAttribute('class') || '')) { if (ctx.coND) x += '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>' + ctx.secDong() + '</w:pPr></w:p>'; ctx.sec = { cols: 2, type: 'nextPage' }; ctx.coND = true; ctx.sauCot2 = false; x += khoi(c, ctx); ctx.sauCot2 = true; return; }
      if (ctx.sauCot2 && !(tag === 'div' && /mau-wrap|khong-in/.test(c.getAttribute('class') || ''))) { ctx.sauCot2 = false; x += '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>' + ctx.secDong() + '</w:pPr></w:p>'; ctx.sec = { cols: 1, type: 'nextPage' }; }
      if (!(tag === 'div' && /mau-wrap|khong-in/.test(c.getAttribute('class') || ''))) ctx.coND = true;
      if (tag === 'p' || /^h[1-6]$/.test(tag)) x += para(c, ctx);
      else if (tag === 'table') x += bang(c, ctx);
      else if (tag === 'div') { var dc = c.getAttribute('class') || ''; if (/mau-wrap/.test(dc)) { Array.prototype.forEach.call(c.children, function (q) { ctx.hdr = (ctx.hdr || '') + para(q, ctx); }); } else if (!/khong-in/.test(dc)) x += khoi(c, ctx); }
      else if (tag === 'ul' || tag === 'ol') Array.prototype.forEach.call(c.children, function (li) { x += '<w:p><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr>' + run('- ', ctx.base) + noiDung(li, ctx.base, ctx) + '</w:p>'; });
    });
    return x;
  }

  var NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  var XMLH = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  function stylesXml(szHalf) {
    return XMLH + '<w:styles ' + NS + '><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="' + szHalf + '"/><w:szCs w:val="' + szHalf + '"/><w:lang w:val="vi-VN" w:eastAsia="vi-VN" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>';
  }
  function headerXml(coSo, them) {
    if (!coSo && them) return XMLH + '<w:hdr ' + NS + '>' + them + '</w:hdr>';
    return XMLH + '<w:hdr ' + NS + '><w:p><w:pPr>' + (coSo ? '<w:spacing w:before="340" w:after="0"/>' : '') + '<w:jc w:val="center"/></w:pPr>' + (coSo ? '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' : '') + '</w:p></w:hdr>';
  }

  // ---------- ZIP (store) ----------
  var CRC_T = null;
  function crc32(b) { if (!CRC_T) { CRC_T = new Uint32Array(256); for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; CRC_T[n] = c >>> 0; } } var c2 = 0xFFFFFFFF; for (var i = 0; i < b.length; i++) c2 = CRC_T[(c2 ^ b[i]) & 255] ^ (c2 >>> 8); return (c2 ^ 0xFFFFFFFF) >>> 0; }
  function zip(files) {
    var enc = new TextEncoder(), parts = [], central = [], off = 0;
    function u16(v) { return [v & 255, (v >>> 8) & 255]; } function u32(v) { return [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255]; }
    files.forEach(function (f) {
      var nm = enc.encode(f.name), data = enc.encode(f.data), crc = crc32(data);
      var lh = [0x50, 0x4b, 3, 4].concat(u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(data.length), u32(data.length), u16(nm.length), u16(0));
      parts.push(new Uint8Array(lh), nm, data);
      central.push([0x50, 0x4b, 1, 2].concat(u16(20), u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(data.length), u32(data.length), u16(nm.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(off)), nm);
      off += lh.length + nm.length + data.length;
    });
    var cs = 0, cparts = [];
    central.forEach(function (c) { var a = c instanceof Uint8Array ? c : new Uint8Array(c); cparts.push(a); cs += a.length; });
    var end = new Uint8Array([0x50, 0x4b, 5, 6].concat(u16(0), u16(0), u16(files.length), u16(files.length), u32(cs), u32(off), u16(0)));
    return parts.concat(cparts, [end]);
  }

  // ---------- chính ----------
  function htmlSangDocxParts(html, DOMParserCtor) {
    var doc = new (DOMParserCtor || G.DOMParser)().parseFromString(html, 'text/html');
    var css = laySheet(doc), bs = css['body'] || {};
    var szPt = /([\d.]+)pt/.exec(bs['font-size'] || ''), sz = szPt ? Math.round(parseFloat(szPt[1]) * 2) : 26;
    var ngang = !!doc.querySelector('meta[name="cskv-ngang"]'), vien = !!doc.querySelector('meta[name="cskv-vien"]'), a3 = /A3/i.test(((doc.querySelector('meta[name="cskv-kho"]') || {}).content) || '');
    var ctx = { css: css, base: {}, sz: sz, hdr: '', wTong: a3 ? 21543 : ngang ? 14570 : 9072, sec: { cols: 1, type: '' }, coND: false };
    ctx.secDong = function () { var dau = !ctx.daDongSec; ctx.daDongSec = true; return '<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/>' + (dau ? '<w:headerReference w:type="first" r:id="rIdH2"/>' : '') + ctx.sectCore(ctx.sec) + (dau ? '<w:titlePg/>' : '') + '</w:sectPr>'; };
    ctx.sectCore0 = function (sec) {
      return (sec && sec.type ? '<w:type w:val="' + sec.type + '"/>' : '') + (a3 ? '<w:pgSz w:w="23811" w:h="16838" w:orient="landscape"/><w:pgMar w:top="1134" w:right="1134" w:bottom="851" w:left="1134" w:header="255" w:footer="567" w:gutter="0"/>' : ngang ? '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1134" w:right="1134" w:bottom="851" w:left="1134" w:header="255" w:footer="567" w:gutter="0"/>' : '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="255" w:footer="567" w:gutter="0"/>') + (sec && sec.cols > 1 ? '<w:cols w:num="' + sec.cols + '" w:space="567"/>' : '');
    };
    var leM = (((doc.querySelector('meta[name="cskv-le"]') || {}).content) || '').split(/\s+/).map(parseFloat), coLe = leM.length === 4 && leM.every(function (x) { return !isNaN(x); });
    var twL = function (x) { return Math.round(x * 567); };
    if (coLe) ctx.wTong = (a3 ? 23811 : ngang ? 16838 : 11906) - twL(leM[1]) - twL(leM[3]);
    ctx.sectCore = function (sec) { var x = ctx.sectCore0(sec); return coLe ? x.replace(/<w:pgMar [^>]*\/>/, '<w:pgMar w:top="' + twL(leM[0]) + '" w:right="' + twL(leM[1]) + '" w:bottom="' + twL(leM[2]) + '" w:left="' + twL(leM[3]) + '" w:header="255" w:footer="567" w:gutter="0"/>') : x; };
    var goc = doc.querySelector('div.WordSection1') || doc.body;
    var thanh = khoi(goc, ctx);
    var secC = ctx.sectCore(ctx.sec), pgC = secC.replace(/<w:cols [^>]*\/>/, ''), colC = (/<w:cols [^>]*\/>/.exec(secC) || [''])[0];
    var sect = '<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/><w:headerReference w:type="first" r:id="rIdH2"/>' + pgC + (vien ? '<w:pgBorders w:offsetFrom="page"><w:top w:val="single" w:sz="18" w:space="28" w:color="000000"/><w:left w:val="single" w:sz="18" w:space="28" w:color="000000"/><w:bottom w:val="single" w:sz="18" w:space="28" w:color="000000"/><w:right w:val="single" w:sz="18" w:space="28" w:color="000000"/></w:pgBorders>' : '') + colC + (ctx.daDongSec ? '' : '<w:titlePg/>') + '</w:sectPr>';
    var documentXml = XMLH + '<w:document ' + NS + '><w:body>' + thanh + sect + '</w:body></w:document>';
    var title = (doc.querySelector('title') || {}).textContent || 'Văn bản';
    return [
      { name: '[Content_Types].xml', data: XMLH + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>' },
      { name: '_rels/.rels', data: XMLH + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>' },
      { name: 'docProps/core.xml', data: XMLH + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>' + esc(title) + '</dc:title><dc:creator>Quản lý địa bàn CSKV</dc:creator></cp:coreProperties>' },
      { name: 'word/_rels/document.xml.rels', data: XMLH + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rIdH2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/></Relationships>' },
      { name: 'word/document.xml', data: documentXml },
      { name: 'word/styles.xml', data: stylesXml(sz) },
      { name: 'word/header1.xml', data: headerXml(!doc.querySelector('meta[name="cskv-khongso"]')) },
      { name: 'word/header2.xml', data: headerXml(false, ctx.hdr) }
    ];
  }
  function htmlSangDocx(html) {
    return new Blob(zip(htmlSangDocxParts(html)), { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  }
  G.htmlSangDocx = htmlSangDocx; G.__nd30Docx = { parts: htmlSangDocxParts, zip: zip };
})(typeof window !== 'undefined' ? window : globalThis);
