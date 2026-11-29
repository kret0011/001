/* 사진대장 Excel(.xlsx) 생성기 - 외부 라이브러리 없음 (브라우저/Node 공용) */
(function (root) {
  'use strict';
  const REGIONS = ['중부산지사','영도지사','남부건설본부','동래지사','기장지사','남부산지사','부산본부','한림자재','서부산지사'];
  const BLOCK = 13, PER = 4, EMU = 9525, CW = 380, CH = 415; // 사진칸 px (맑은 고딕 기준)
  const esc = s => String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  const colL = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const p2 = n => String(n).padStart(2, '0');
  const hm = d => p2(d.getHours()) + ':' + p2(d.getMinutes());
  const ymd = d => d.getFullYear() + '/' + p2(d.getMonth() + 1) + '/' + p2(d.getDate());

  // ---- ZIP (무압축) ----
  const crcT = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc32 = u => { let c = 0xFFFFFFFF; for (let i = 0; i < u.length; i++) c = crcT[(c ^ u[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  function zip(files) {
    const enc = new TextEncoder(), parts = [], cen = []; let off = 0;
    for (const f of files) {
      const nm = enc.encode(f.name), crc = crc32(f.data), sz = f.data.length;
      const h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(12, 0x21, true);
      h.setUint32(14, crc, true); h.setUint32(18, sz, true); h.setUint32(22, sz, true); h.setUint16(26, nm.length, true);
      parts.push(new Uint8Array(h.buffer), nm, f.data);
      const c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(14, 0x21, true);
      c.setUint32(16, crc, true); c.setUint32(20, sz, true); c.setUint32(24, sz, true); c.setUint16(28, nm.length, true); c.setUint32(42, off, true);
      cen.push(new Uint8Array(c.buffer), nm);
      off += 30 + nm.length + sz;
    }
    const cs = cen.reduce((a, p) => a + p.length, 0);
    const e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, cs, true); e.setUint32(16, off, true);
    const all = [...parts, ...cen, new Uint8Array(e.buffer)], out = new Uint8Array(all.reduce((a, p) => a + p.length, 0));
    let o = 0; for (const p of all) { out.set(p, o); o += p.length; } return out;
  }

  // ---- 스타일 등록 ----
  function Styles() {
    const F = '<name val="맑은 고딕"/><family val="3"/><charset val="129"/>';
    const fonts = ['<font><sz val="11"/>' + F + '</font>'], borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'],
      xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'], map = {};
    const idx = (a, x) => { let i = a.indexOf(x); if (i < 0) { a.push(x); i = a.length - 1; } return i; };
    const side = (t, on) => on ? `<${t} style="thin"><color auto="1"/></${t}>` : `<${t}/>`;
    this.get = o => {
      const k = JSON.stringify(o); if (map[k] !== undefined) return map[k];
      const fi = idx(fonts, `<font>${o.b ? '<b/>' : ''}${o.u ? '<u/>' : ''}<sz val="${o.sz || 11}"/>${F}</font>`);
      const bi = idx(borders, `<border>${side('left', o.L)}${side('right', o.R)}${side('top', o.T)}${side('bottom', o.B)}<diagonal/></border>`);
      const al = `<alignment${o.h ? ` horizontal="${o.h}"` : ''}${o.v ? ` vertical="${o.v}"` : ''}${o.wrap ? ' wrapText="1"' : ''}${o.shrink ? ' shrinkToFit="1"' : ''}/>`;
      const xi = idx(xfs, `<xf numFmtId="${o.txt ? 49 : 0}" fontId="${fi}" fillId="0" borderId="${bi}" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1">${al}</xf>`);
      return (map[k] = xi);
    };
    this.xml = () => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
      `<borders count="${borders.length}">${borders.join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  }

  function rangeText(ts) {
    if (!ts.length) return '';
    const a = new Date(Math.min(...ts)), b = new Date(Math.max(...ts));
    if (ymd(a) + hm(a) === ymd(b) + hm(b)) return `(${ymd(a)} ${hm(a)})`;
    if (ymd(a) === ymd(b)) return `(${ymd(a)} ${hm(a)} ~ ${hm(b)})`;
    return `(${ymd(a)} ${hm(a)} ~ ${ymd(b)} ${hm(b)})`;
  }

  /** photos: [{jpeg:Uint8Array(칸 비율 732x800 로 맞춘 JPEG), time:ms}] (시간순) / meta: {region, no, title} → Uint8Array(.xlsx) */
  function buildXlsx(photos, meta) {
    const S = new Styles(), cells = {}, merges = [], rowH = {}, breaks = [], imgs = [];
    const put = (r, c, o, v, f) => { (cells[r] = cells[r] || {})[c] = { s: S.get(o), v, f }; };
    const box = (r1, c1, r2, c2, o, v) => {
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++)
        put(r, c, Object.assign({}, o, { L: c === c1, R: c === c2, T: r === r1, B: r === r2 }), r === r1 && c === c1 ? v : undefined);
      merges.push(colL(c1) + r1 + ':' + colL(c2) + r2);
    };
    const region = meta.region || '', no = meta.no || '', title = meta.title || '';
    const pages = Math.max(1, Math.ceil(photos.length / PER));
    const ctr = { h: 'center', v: 'center' };

    for (let pg = 0; pg < pages; pg++) {
      const s = pg * BLOCK + 1, chunk = photos.slice(pg * PER, (pg + 1) * PER), first = pg === 0;
      rowH[s] = 33.75; rowH[s + 1] = 24; rowH[s + 2] = 38; rowH[s + 3] = 28; rowH[s + 4] = 6;
      put(s, 1, Object.assign({ sz: 28, b: 1, u: 1 }, ctr), '사 진 대 장'); merges.push(`A${s}:N${s}`);
      for (let c = 5; c <= 10; c++) put(s + 1, c, { sz: 10, b: 1, h: 'center', v: 'top', B: 1 }, c === 5 ? rangeText(chunk.map(p => p.time)) : undefined);
      merges.push(`E${s + 1}:J${s + 1}`);
      const hd = Object.assign({ sz: 16, b: 1 }, ctr), r = s + 2;
      box(r, 1, r, 3, hd, '단순정비번호'); box(r, 8, r, 10, hd, '사업소');
      if (first) { box(r, 4, r, 7, Object.assign({ txt: 1 }, hd), no); box(r, 11, r, 14, hd, region); }
      else {
        box(r, 4, r, 7, hd); cells[r][4].f = 'IF($D$3="","",$D$3)'; cells[r][4].v = no;
        box(r, 11, r, 14, hd); cells[r][11].f = 'IF($K$3="","",$K$3)'; cells[r][11].v = region;
      }
      for (let c = 2; c <= 13; c++) put(s + 3, c, { sz: 12, b: 1, h: 'center', v: 'center', wrap: 1, T: 1, B: 1 }, c === 2 ? title : undefined);
      if (!first) { cells[s + 3][2].f = 'IF($B$4="","",$B$4)'; }
      merges.push(`B${s + 3}:M${s + 3}`);
      for (let rr = s + 4; rr <= s + 12; rr++) for (let c = 1; c <= 14; c++) put(rr, c, { L: c === 1, R: c === 14, T: rr === s + 4, B: rr === s + 12 });
      for (let g = 0; g < 2; g++) {
        const top = s + 5 + 4 * g, ph = top + 1, bot = top + 2;
        rowH[top] = 24; rowH[ph] = 311.25; rowH[bot] = 24; rowH[top + 3] = 6;
        [[2, 6], [9, 13]].forEach(([c0, c1], k) => {
          const it = chunk[g * 2 + k], n = pg * PER + g * 2 + k + 1;
          const cap = { h: 'center', v: 'center', shrink: 1 };
          box(top, c0, top, c1, Object.assign({ b: 1 }, cap), it ? `[${n}] ${hm(new Date(it.time))}` : undefined);
          box(ph, c0, ph, c1, {}); box(bot, c0, bot, c1, cap);
          if (!it) return;
          imgs.push({ data: it.jpeg, c0: c0 - 1, c1: c1, r0: ph - 1, r1: ph }); // 칸 전체에 맞춤
        });
      }
      if (pg < pages - 1) breaks.push(s + BLOCK - 1);
    }
    const last = pages * BLOCK;
    const widths = [[1, 1, 1.375], [2, 6, 9.5], [7, 8, 1.5], [9, 13, 9.5], [14, 14, 1.5]];
    let rows = '';
    Object.keys(cells).map(Number).sort((a, b) => a - b).forEach(r => {
      rows += `<row r="${r}"${rowH[r] ? ` ht="${rowH[r]}" customHeight="1"` : ''}>`;
      Object.keys(cells[r]).map(Number).sort((a, b) => a - b).forEach(c => {
        const x = cells[r][c], a = colL(c) + r;
        if (x.f) rows += `<c r="${a}" s="${x.s}" t="str"><f>${esc(x.f)}</f><v>${esc(x.v || '')}</v></c>`;
        else if (x.v !== undefined && x.v !== '') rows += `<c r="${a}" s="${x.s}" t="inlineStr"><is><t xml:space="preserve">${esc(x.v)}</t></is></c>`;
        else rows += `<c r="${a}" s="${x.s}"/>`;
      });
      rows += '</row>';
    });
    const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    const sheet = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>` +
      `<sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="16.5"/>` +
      `<cols>${widths.map(w => `<col min="${w[0]}" max="${w[1]}" width="${w[2]}" customWidth="1"/>`).join('')}</cols><sheetData>${rows}</sheetData>` +
      `<mergeCells count="${merges.length}">${merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` +
      `<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="지역 선택" error="목록에서 지역을 선택하세요." promptTitle="사업소" prompt="▼ 눌러서 지역을 선택하세요." sqref="K3"><formula1>"${REGIONS.join(',')}"</formula1></dataValidation></dataValidations>` +
      `<printOptions horizontalCentered="1"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>` +
      `<pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/>` +
      (breaks.length ? `<rowBreaks count="${breaks.length}" manualBreakCount="${breaks.length}">${breaks.map(b => `<brk id="${b}" max="16383" man="1"/>`).join('')}</rowBreaks>` : '') +
      (imgs.length ? '<drawing r:id="rId1"/>' : '') + '</worksheet>';
    const enc = new TextEncoder(), X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const files = [
      { name: '[Content_Types].xml', data: enc.encode(X + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + (imgs.length ? '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' : '') + '</Types>') },
      { name: '_rels/.rels', data: enc.encode(X + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT}/officeDocument" Target="xl/workbook.xml"/></Relationships>`) },
      { name: 'xl/workbook.xml', data: enc.encode(X + `<workbook ${NS}><bookViews><workbookView/></bookViews><sheets><sheet name="사진대장" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'사진대장'!$A$1:$N$${last}</definedName></definedNames></workbook>`) },
      { name: 'xl/_rels/workbook.xml.rels', data: enc.encode(X + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${RT}/styles" Target="styles.xml"/></Relationships>`) },
      { name: 'xl/styles.xml', data: enc.encode(S.xml()) },
      { name: 'xl/worksheets/sheet1.xml', data: enc.encode(sheet) },
    ];
    if (imgs.length) {
      let d = X + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + RT + '">', rel = '';
      imgs.forEach((m, i) => {
        d += `<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${m.c0}</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>${m.r0}</xdr:row><xdr:rowOff>9525</xdr:rowOff></xdr:from><xdr:to><xdr:col>${m.c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${m.r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${i + 2}" name="사진 ${i + 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId${i + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3619500" cy="3952875"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`;
        rel += `<Relationship Id="rId${i + 1}" Type="${RT}/image" Target="../media/image${i + 1}.jpeg"/>`;
        files.push({ name: `xl/media/image${i + 1}.jpeg`, data: m.data });
      });
      files.push({ name: 'xl/drawings/drawing1.xml', data: enc.encode(d + '</xdr:wsDr>') });
      files.push({ name: 'xl/drawings/_rels/drawing1.xml.rels', data: enc.encode(X + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel}</Relationships>`) });
      files.push({ name: 'xl/worksheets/_rels/sheet1.xml.rels', data: enc.encode(X + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`) });
    }
    return zip(files);
  }
  const api = { buildXlsx, REGIONS, PHOTO_W: 732, PHOTO_H: 800 };
  if (typeof module !== 'undefined') module.exports = api; else root.Ledger = api;
})(typeof self !== 'undefined' ? self : this);
