/* ส่งออก PDF และ Excel ในเบราว์เซอร์ ไม่ต้องใช้ไลบรารีภายนอก
   o = {file, title, filter, note, groups, pain:[ชื่อด้าน Pain Point]} โดย groups ใช้รูปแบบเดียวกับ GROUPS ใน index.html */
(function () {
  const OFFICE = 'กลุ่มยุทธศาสตร์พัฒนาการเกษตร สำนักงานเกษตรและสหกรณ์จังหวัดนครพนม';
  const ML = 'มกราคม กุมภาพันธ์ มีนาคม เมษายน พฤษภาคม มิถุนายน กรกฎาคม สิงหาคม กันยายน ตุลาคม พฤศจิกายน ธันวาคม'.split(' ');
  const enc = new TextEncoder(), p2 = n => String(n).padStart(2, '0');
  const num = n => Number(n).toLocaleString('en-US');
  const total = g => g.sales.reduce((s, r) => s + r[3], 0);
  const asOf = o => { const d = new Date(); return `ข้อมูล ณ วันที่ ${d.getDate()} ${ML[d.getMonth()]} ${d.getFullYear() + 543}  |  ${o.groups.length} กลุ่ม` + (o.filter ? `  |  เฉพาะ: ${o.filter}` : ''); };
  function save(blob, file, ext) {
    const d = new Date(), a = document.createElement('a'); a.href = URL.createObjectURL(blob);
    a.download = `${file}_${d.getFullYear() + 543}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}.${ext}`;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  }

  // ---------- Excel ----------
  const X = v => String(v ?? '').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const crcT = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xEDB88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  const crc = b => { let c = ~0; for (const x of b) c = crcT[(c ^ x) & 255] ^ (c >>> 8); return ~c >>> 0; };
  function zip(files) {
    const parts = [], dir = []; let at = 0, dirLen = 0;
    for (const [name, text] of files) {
      const n = enc.encode(name), d = enc.encode(text), h = new DataView(new ArrayBuffer(30)), c = new DataView(new ArrayBuffer(46)), k = crc(d);
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x800, true); h.setUint16(12, 0x21, true);
      h.setUint32(14, k, true); h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, n.length, true);
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x800, true); c.setUint16(14, 0x21, true);
      c.setUint32(16, k, true); c.setUint32(20, d.length, true); c.setUint32(24, d.length, true); c.setUint16(28, n.length, true); c.setUint32(42, at, true);
      parts.push(h.buffer, n, d); dir.push(c.buffer, n); at += 30 + n.length + d.length; dirLen += 46 + n.length;
    }
    const e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, dirLen, true); e.setUint32(16, at, true);
    return new Blob([...parts, ...dir, e.buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  window.exportXlsx = function (o) {
    const D = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', P = 'http://schemas.openxmlformats.org/package/2006', O = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
    const H0 = 4, col = i => String.fromCharCode(65 + i);
    const sheets = [
      { name: 'สรุปรายกลุ่ม', head: ['ที่', 'ชื่อกลุ่ม', 'ประเภทกลุ่ม', 'ผลผลิต', 'ผลิตภัณฑ์', 'ที่อยู่', 'ประธานกลุ่ม', 'จำนวนสมาชิก (ราย)', 'รายได้ปี 2569 (บาท)', 'ต้นทุนการผลิต', ...o.pain.map(p => 'Pain Point: ' + p)],
        widths: [6, 34, 16, 24, 30, 36, 24, 13, 16, 36, ...o.pain.map(() => 40)],
        rows: o.groups.map((g, i) => [i + 1, g.name, g.type, g.output, g.products, g.addr, g.head, g.members, total(g), g.sales.map(s => `${s[0]}: ${s[2]}`).join('\n'), ...o.pain.map((_, k) => g.pain[k] || '-')]) },
      { name: 'ต้นทุนและรายได้ 2569', head: ['ที่', 'ชื่อกลุ่ม', 'รายการ', 'ปริมาณ', 'ต้นทุนการผลิต', 'รายได้ปี 2569 (บาท)', 'หมายเหตุ'], widths: [6, 44, 28, 18, 20, 18, 44],
        rows: o.groups.flatMap((g, i) => g.sales.map(s => [i + 1, g.name, s[0], s[1], s[2], s[3], s[4] || ''])) }
    ];
    // ความกว้างโดยประมาณ ไม่นับสระและวรรณยุกต์ที่อยู่บนหรือล่างตัวอักษร
    const lines = (v, w) => String(v).split('\n').reduce((n, t) => n + (Math.ceil(t.replace(/[\u0E31\u0E34-\u0E3A\u0E47-\u0E4E]/g, '').length / (w * .85)) || 1), 0);
    const cell = (x, y, v, s) => typeof v === 'number' ? `<c r="${col(x)}${y}" s="${s}"><v>${v}</v></c>` : `<c r="${col(x)}${y}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${X(v)}</t></is></c>`;
    const line = (y, a, h) => `<row r="${y}" ht="${h}" customHeight="1">${a.join('')}</row>`;
    const xml = (sh, k) => {
      const body = [line(1, [cell(0, 1, o.title, 1)], 26), line(2, [cell(0, 2, asOf(o), 2)], 18), line(3, [cell(0, 3, o.note, 2)], 18), line(H0, sh.head.map((v, x) => cell(x, H0, v, 3)), 36),
        ...sh.rows.map((r, i) => line(H0 + 1 + i, r.map((v, x) => cell(x, H0 + 1 + i, v, x === 0 ? 5 : typeof v === 'number' ? 6 : 4)), Math.max(...r.map((v, x) => lines(v, sh.widths[x]))) * 15 + 4))].join('');
      return `${D}<worksheet xmlns="${M}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" workbookViewId="0"${k ? '' : ' tabSelected="1"'}><pane xSplit="2" ySplit="${H0}" topLeftCell="C${H0 + 1}" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><cols>${sh.widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${body}</sheetData><autoFilter ref="A${H0}:${col(sh.head.length - 1)}${H0 + sh.rows.length}"/><pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>`;
    };
    const font = (b, sz, c) => `<font>${b ? '<b/>' : ''}<sz val="${sz}"/><color rgb="FF${c}"/><name val="Tahoma"/></font>`, side = s => `<${s} style="thin"><color rgb="FFE6DCC6"/></${s}>`;
    const xf = (f, fill, b, al, nf = 0) => `<xf numFmtId="${nf}" fontId="${f}" fillId="${fill}" borderId="${b}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment ${al}/></xf>`;
    save(zip([
      ['[Content_Types].xml', `${D}<Types xmlns="${P}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${O}sheet.main+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${O}worksheet+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="${O}styles+xml"/></Types>`],
      ['_rels/.rels', `${D}<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
      ['xl/workbook.xml', `${D}<workbook xmlns="${M}" xmlns:r="${R}"><sheets>${sheets.map((s, i) => `<sheet name="${s.name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets><definedNames>${sheets.map((s, i) => `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${s.name}'!$A$${H0}:$${col(s.head.length - 1)}$${H0 + s.rows.length}</definedName>`).join('')}${sheets.map((s, i) => `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">'${s.name}'!$${H0}:$${H0}</definedName>`).join('')}</definedNames></workbook>`],
      ['xl/_rels/workbook.xml.rels', `${D}<Relationships xmlns="${P}/relationships">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId9" Type="${R}/styles" Target="styles.xml"/></Relationships>`],
      ['xl/styles.xml', `${D}<styleSheet xmlns="${M}"><fonts count="4">${font(0, 10, '1F2937')}${font(1, 15, '1B3F73')}${font(0, 9, '5B6472')}${font(1, 10, 'FFFFFF')}</fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1B3F73"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>${['left', 'right', 'top', 'bottom'].map(side).join('')}<diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${xf(1, 0, 0, 'vertical="center"')}${xf(2, 0, 0, 'vertical="center"')}${xf(3, 2, 1, 'vertical="center" wrapText="1"')}${xf(0, 0, 1, 'vertical="top" wrapText="1"')}${xf(0, 0, 1, 'horizontal="center" vertical="top"')}${xf(0, 0, 1, 'horizontal="right" vertical="top"', 3)}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
      ...sheets.map((s, i) => [`xl/worksheets/sheet${i + 1}.xml`, xml(s, i)])
    ]), o.file, 'xlsx');
  };

  // ---------- PDF สรุปสำหรับผู้บริหาร A4 แนวนอนหน้าเดียว วาดด้วย canvas เพื่อให้สระและวรรณยุกต์ไทยวางถูกตำแหน่ง ----------
  const W = 842, H = 595, S = 2.8, L = 32, R = W - 32, FF = 'Sarabun, "Noto Sans Thai", "Thonburi", "Tahoma", sans-serif';
  const C = { navy: '#1b3f73', gold: '#c99a3c', cream: '#fff8ea', ink: '#1f2937', mute: '#5b6472', line: '#e6dcc6' };
  const words = s => !(window.Intl && Intl.Segmenter) ? s.match(/\S+\s*/g) || [] : [...new Intl.Segmenter('th', { granularity: 'word' }).segment(s)].reduce((a, g) => {
    const t = g.segment; if (a.length && (t.trim().length < 3 || /[(\-.\/]$/.test(a[a.length - 1]))) a[a.length - 1] += t; else a.push(t); return a; }, []);
  // ย่อที่อยู่เหลือ ต. และ อ.
  const place = a => { const m = /ตำบล\s*(\S+)\s+อำเภอ\s*(\S+)/.exec(a || ''); return m ? `ต.${m[1]} อ.${m[2]}` : a || ''; };
  const COLS = [['ที่', 22], ['กลุ่ม', 176], ['ผลผลิต / ผลิตภัณฑ์', 140], ['สมาชิก', 58, 1], ['ต้นทุนการผลิต', 128], ['รายได้ปี 2569 (บาท)', 82, 1], ['ปัญหาหลัก (Pain Point)', 172]];
  window.exportPdf = async function (o) {
    await Promise.race([Promise.all([400, 600].map(w => document.fonts.load(`${w} 20px Sarabun`, 'กขค abc 123'))).catch(() => {}), new Promise(ok => setTimeout(ok, 5000))]);
    const c = document.createElement('canvas'), x = c.getContext('2d'), pages = [c]; c.width = Math.round(W * S); c.height = Math.round(H * S); x.scale(S, S);
    const text = (s, px, py, size, color, w = 400, al = 'left') => { x.fillStyle = color; x.textAlign = al; x.font = `${w} ${size}px ${FF}`; x.fillText(String(s), px, py); };
    const rect = (a, b, w, h, c) => { x.fillStyle = c; x.fillRect(a, b, w, h); };
    const wrap = (s, max, size, w = 400) => {
      x.font = `${w} ${size}px ${FF}`; const out = [], fit = t => x.measureText(t.trimEnd()).width <= max; let cur = '';
      const add = t => { if (fit(cur + t)) cur += t; else { if (cur.trim()) out.push(cur.trim()); cur = t.trimStart(); } };
      words(String(s ?? '')).forEach(t => fit(t) ? add(t) : [...t].forEach(add));
      if (cur.trim()) out.push(cur.trim()); return out;
    };
    const TOP = 74, HEAD = 34, FOOT = 40; let star = false;
    // แต่ละช่องเป็นรายการบรรทัด [ข้อความ, สี, น้ำหนัก]
    const layout = fs => o.groups.map((g, i) => {
      const cell = (k, parts) => parts.flatMap(([s, col = C.ink, w = 400]) => wrap(s, COLS[k][1] - 12, fs, w).map(t => [t, col, w]));
      const cells = [[[i + 1, C.mute]], cell(1, [[g.name, C.navy, 600], [`${g.type}  ${place(g.addr)}`, C.mute], [`ประธาน: ${g.head || '-'}`]]),
        cell(2, [[g.output || '-', C.ink, 600], [g.products]]), [[`${num(g.members)} ราย`]],
        cell(4, g.sales.map(s => { if (s[4]) star = true; return [`${s[0]} ${s[2] || '-'}${s[4] ? '*' : ''}`]; })), [[num(total(g)), C.navy, 600]],
        cell(6, [[g.brief || g.pain.filter(Boolean).slice(0, 2).join(' / ') || '-']])];
      return { cells, h: Math.max(...cells.map(a => a.length)) * fs * 1.36 + fs };
    });
    // ลดขนาดตัวอักษรจนทุกกลุ่มพอดีในหน้าเดียว
    let fs = 11, rows; const room = H - FOOT - TOP - HEAD - 24;
    do { fs -= .25; rows = layout(fs); } while (fs > 5 && rows.reduce((n, r) => n + r.h, 0) > room);

    rect(0, 0, W, H, '#fff'); rect(0, 0, W, 58, C.navy); rect(0, 58, W, 3, C.gold);
    text(o.title, L, 27, 18, '#fff', 600); text(OFFICE, L, 45, 10.5, '#f3e3bd'); text(asOf(o), R, 45, 10, '#dbe5f3', 400, 'right');
    const at0 = COLS.map((_, k) => L + COLS.slice(0, k).reduce((n, c) => n + c[1], 0)), put1 = (s, k, y, size, col, w) => COLS[k][2] ? text(s, at0[k] + COLS[k][1] - 10, y, size, col, w, 'right') : text(s, at0[k] + 6, y, size, col, w);
    let y = TOP; rect(L, y, R - L, HEAD, C.navy);
    COLS.forEach(([t, w], k) => { const a = wrap(t, w - 10, 10, 600); a.forEach((v, n) => put1(v, k, y + 21 - (a.length - 1) * 6.5 + n * 13, 10, '#fff', 600)); });
    y += HEAD;
    rows.forEach((r, i) => {
      if (i % 2) rect(L, y, R - L, r.h, C.cream);
      r.cells.forEach((a, k) => a.forEach(([s, col = C.ink, w = 400], n) => put1(s, k, y + fs * 1.45 + n * fs * 1.36, fs, col, w)));
      y += r.h; rect(L, y - .5, R - L, .5, C.line);
    });
    rect(L, y, R - L, 1.2, C.gold); y += 16;
    put1('รวม', 1, y, 11, C.navy, 600); put1(`${num(o.groups.reduce((n, g) => n + g.members, 0))} ราย`, 3, y, 11, C.navy, 600); put1(num(o.groups.reduce((n, g) => n + total(g), 0)), 5, y, 11, C.navy, 600);
    text(o.note, L, H - 26, 8.5, C.mute); if (star) text('* หน่วยของต้นทุนหรือรายละเอียดอื่น ดูหมายเหตุในหน้าเว็บหรือไฟล์ Excel', L, H - 14, 8.5, C.mute);

    // แปลงภาพเป็นไฟล์ PDF
    const out = [], pos = []; let at = 0;
    const put = b => { b = typeof b === 'string' ? enc.encode(b) : b; out.push(b); at += b.length; };
    const obj = (n, d, data) => { pos[n] = at; put(`${n} 0 obj\n${d}\n`); if (data) { put('stream\n'); put(data); put('\nendstream\n'); } put('endobj\n'); };
    put('%PDF-1.4\n%\u00e2\u00e3\n');
    const hex = '<FEFF' + [...o.title].map(c => c.charCodeAt(0).toString(16).padStart(4, '0')).join('').toUpperCase() + '>';
    obj(1, '<</Type/Catalog/Pages 2 0 R/Lang(th)/ViewerPreferences<</DisplayDocTitle true>>>>');
    obj(2, `<</Type/Pages/Count ${pages.length}/Kids[${pages.map((_, i) => `${4 + i * 3} 0 R`).join(' ')}]>>`);
    obj(3, `<</Title ${hex}>>`);
    for (let i = 0; i < pages.length; i++) {
      const c = pages[i], n = 4 + i * 3, jpg = new Uint8Array(await (await new Promise(ok => c.toBlob(ok, 'image/jpeg', .92))).arrayBuffer());
      const cmd = enc.encode(`q ${W} 0 0 ${H} 0 0 cm /I Do Q`);
      obj(n, `<</Type/Page/Parent 2 0 R/MediaBox[0 0 ${W} ${H}]/Resources<</XObject<</I ${n + 2} 0 R>>>>/Contents ${n + 1} 0 R>>`);
      obj(n + 1, `<</Length ${cmd.length}>>`, cmd);
      obj(n + 2, `<</Type/XObject/Subtype/Image/Width ${c.width}/Height ${c.height}/ColorSpace/DeviceRGB/BitsPerComponent 8/Filter/DCTDecode/Length ${jpg.length}>>`, jpg);
    }
    const N = 4 + pages.length * 3, xr = at;
    put(`xref\n0 ${N}\n0000000000 65535 f \n` + Array.from({ length: N - 1 }, (_, i) => String(pos[i + 1]).padStart(10, '0') + ' 00000 n \n').join('') + `trailer\n<</Size ${N}/Root 1 0 R/Info 3 0 R>>\nstartxref\n${xr}\n%%EOF`);
    save(new Blob(out, { type: 'application/pdf' }), o.file, 'pdf');
  };
})();
