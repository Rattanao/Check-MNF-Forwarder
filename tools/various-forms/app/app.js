// Check EDI Various Forms — รันโปรแกรม Python ตัวเดียวกับบนเครื่อง (scripts/bundle_edi.py + build_edi.py)
// ในเบราว์เซอร์ด้วย Pyodide; หน้าสแกน OCR ด้วย Tesseract.js (แทน OCR ของ Windows)
// หน้าตาเหมือนเว็บตรวจ EDI ของ forwarder เจ้าอื่น (M INTER ฯลฯ)
'use strict';
(() => {
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  let files = [];         // {name, size, kind: 'MANIFEST'|'ENTER'|null, file}
  let py = null;          // Pyodide
  let reportBytes = null;
  let table = null;       // {head, rows:[[{v,s,bad}]], vessel}
  let noteOpen = new Set();   // แถวที่เปิดช่องหมายเหตุอยู่ (ค่าเริ่มต้น = พับทุกแถว)

  // ---------- ไฟล์ ----------
  const kindOf = (f) => {
    const n = f.name.toLowerCase();
    if (/\.xlsx?$/.test(n)) return 'MANIFEST';
    if (/\.pdf$/.test(n)) return /^(mf|manifest)/.test(n) ? 'MANIFEST' : 'ENTER';
    return null;
  };
  function addFiles(list) {
    $('msg').textContent = '';
    for (const f of list) {
      if (files.some((x) => x.name === f.name && x.size === f.size)) continue;
      const kind = kindOf(f);
      // ได้หลายไฟล์ต่อชนิด (2026-11-30: MF-CFS + MF_CY, ENTER 2 ไฟล์) — MF รวมกัน, ENTER ต่อกันเป็นชุดเดียว
      files.push({ name: f.name, size: f.size, kind, file: f });
    }
    renderFiles();
  }
  function renderFiles() {
    $('files').innerHTML = files.map((f, i) =>
      `<span class="file">${esc(f.name)} <span class="k ${f.kind || 'NONE'}">${f.kind || 'ไม่รู้จัก'}</span>` +
      `<button class="x" data-i="${i}" title="เอาออก">×</button></span>`).join('');
    const has = (k) => files.some((f) => f.kind === k);
    $('run').disabled = !(has('MANIFEST') && has('ENTER'));
  }

  const setStatus = (t, pct) => {
    $('prog').classList.remove('hidden');
    $('status').textContent = t;
    if (pct !== undefined) $('bar').style.width = Math.max(0, Math.min(100, pct)) + '%';
  };

  // ไม่ตรวจ SHED แล้ว (ผู้ใช้ 2026-11-27) — ไม่มีช่องใส่ SHED

  // ---------- ตัวประมวลผล ----------
  // โหลดโปรแกรมตรวจ (scripts/*.py) ใหม่ทุกครั้งที่กดตรวจ — แท็บที่เปิดค้างไว้ก่อนอัปเดตเว็บจะได้ใช้รุ่นล่าสุด
  // ไม่ใช่รุ่นเก่าที่ค้างในหน่วยความจำ (ผู้ใช้เห็นผลต่างจากโปรแกรมในเครื่อง 2026-12-08) ; ไฟล์เปลี่ยน → import ใหม่
  let scriptSig = '';
  async function loadScripts() {
    const txt = {};
    for (const f of ['bundle_edi.py', 'build_edi.py']) {
      const r = await fetch('scripts/' + f + '?v=' + Date.now(), { cache: 'no-cache' });
      if (!r.ok) throw new Error('โหลด ' + f + ' ไม่ได้');
      txt[f] = new Uint8Array(await r.arrayBuffer());
    }
    const sig = Object.values(txt).map((b) => b.length + ':' + b.reduce((h, x) => (h * 31 + x) >>> 0, 7)).join('|');
    if (sig === scriptSig) return;
    for (const f in txt) py.FS.writeFile('/work/scripts/' + f, txt[f]);
    if (scriptSig) {
      py.runPython(`
import sys, importlib
importlib.invalidate_caches()
for _m in ('bundle_edi', 'build_edi'):
    sys.modules.pop(_m, None)
import bundle_edi as B
`);
    }
    scriptSig = sig;
  }

  async function boot() {
    if (py) return py;
    setStatus('กำลังโหลดตัวประมวลผล Python (ครั้งแรกใช้เวลาสักครู่)…', 5);
    py = await loadPyodide();
    setStatus('กำลังโหลดไลบรารีอ่าน PDF / Excel…', 15);
    await py.loadPackage(['pymupdf', 'xlrd', 'micropip']);
    await py.runPythonAsync("import micropip\nawait micropip.install(['openpyxl'])");
    setStatus('กำลังโหลดโปรแกรมตรวจ…', 25);
    py.FS.mkdirTree('/work/scripts');
    await loadScripts();
    await py.runPythonAsync(`
import sys, io, os, json
sys.path.insert(0, '/work/scripts')
import bundle_edi as B
def _run(argv):
    buf = io.StringIO(); old = sys.stdout; sys.stdout = buf
    try:
        try:
            B.main(list(argv))
        except SystemExit as e:
            if e.code not in (None, 0): print(e)
    finally:
        sys.stdout = old
    return buf.getvalue()
def _png(path, i, noink=False):
    import pymupdf
    d = pymupdf.open(path)
    pg = B.ocr_source(d[i])
    if noink:                      # รอบลบหมึกสี: เฉพาะหน้าที่มีกรอบ/เส้นปากกา
        return B.noink_pix(pg).tobytes('png') if B.ink_rects(d[i]) else None
    return pg.get_pixmap(dpi=300, colorspace=pymupdf.csGRAY).tobytes('png')
_FILL = {'FDD7D7': 'diff', 'FCE4D6': 'warn', 'FFF2CC': 'yel', 'FFD966': 'yeldk', 'C6EFCE': 'grn', '1F4E78': 'navy', '1F3864': 'navy'}
def _table(path):
    import openpyxl
    ws = openpyxl.load_workbook(path).active
    head = [ws.cell(4, c).value for c in range(1, ws.max_column + 1)]
    n = max(i for i, h in enumerate(head, 1) if h)
    rows = []
    for r in range(5, ws.max_row + 1):
        if not any(ws.cell(r, c).value not in (None, '') for c in range(1, n + 1)):
            continue
        cells = []
        for c in range(1, n + 1):
            x = ws.cell(r, c)
            rgb = (x.fill.fgColor.rgb or '')[-6:] if x.fill is not None and x.fill.fill_type == 'solid' and isinstance(x.fill.fgColor.rgb, str) else ''
            col = (x.font.color.rgb or '')[-6:] if x.font is not None and x.font.color is not None and isinstance(x.font.color.rgb, str) else ''
            cells.append({'v': '' if x.value is None else str(x.value), 's': _FILL.get(rgb.upper(), ''), 'bad': col.upper() == 'B00000', 'note': col.upper() == 'FF0000'})
        rows.append(cells)
    return json.dumps({'head': head[:n], 'rows': rows, 'vessel': ws.cell(2, 1).value or ''}, ensure_ascii=False)
`);
    return py;
  }

  // Tesseract รวมข้อความข้ามคอลัมน์เป็นบรรทัดเดียว ('MSC CO., LTD. : HASLK…') — OCR ของ Windows แยกเป็นชิ้นตามช่องว่าง
  // จึงตัดบรรทัดเมื่อช่องว่างระหว่างคำกว้างกว่าความสูงตัวอักษร และตัด ':' / '|' เดี่ยว (เส้นประแบ่งช่องของฟอร์ม)
  function tessLines(data) {
    const out = [];
    const clean = (t) => t.replace(/[©®]/g, '0').replace(/(\d)¢/g, (m, d) => d + '0').replace(/\s+/g, ' ').trim();
    const emit = (ws) => {
      const t = clean(ws.map((w) => w.text).join(' '));
      if (!t) return;
      out.push({ x: Math.min(...ws.map((w) => w.bbox.x0)), y: Math.min(...ws.map((w) => w.bbox.y0)),
                 x1: Math.max(...ws.map((w) => w.bbox.x1)), y1: Math.max(...ws.map((w) => w.bbox.y1)), t });
    };
    const line = (l) => {
      const words = (l.words || []).filter((w) => (w.text || '').trim());
      if (!words.length) { const t = clean(l.text || ''); if (t) out.push({ x: l.bbox.x0, y: l.bbox.y0, x1: l.bbox.x1, y1: l.bbox.y1, t }); return; }
      const h = Math.max(8, (l.bbox.y1 - l.bbox.y0));
      let seg = [];
      for (const w of words) {
        const sep = /^[:|¦!]+$/.test(w.text.trim());
        const prev = seg[seg.length - 1];
        if (sep || (prev && w.bbox.x0 - prev.bbox.x1 > 1.1 * h)) { if (seg.length) emit(seg); seg = []; }
        if (!sep) seg.push(w);
      }
      if (seg.length) emit(seg);
    };
    if (data.blocks) for (const b of data.blocks) for (const p of (b.paragraphs || [])) for (const l of (p.lines || [])) line(l);
    else if (data.lines) data.lines.forEach(line);
    return out;
  }

  // ---------- ตรวจ ----------
  async function check() {
    $('run').disabled = true; $('msg').textContent = ''; $('result').classList.add('hidden');
    reportBytes = null; table = null;
    const mfs = files.filter((f) => f.kind === 'MANIFEST'), ens = files.filter((f) => f.kind === 'ENTER');
    // ในโปรแกรมไฟล์ชื่อ MF1.xls, MF2.xlsx … → แสดงชื่อไฟล์จริงของผู้ใช้
    const realName = (t) => t.replace(/(?:\/work\/input\/)?\bMF(\d+)\.(?:xlsx?|pdf)\b/g, (m, n) => (mfs[n - 1] ? mfs[n - 1].name : m));
    try {
      await boot();
      await loadScripts();                     // เว็บอัปเดตระหว่างที่แท็บเปิดอยู่ → ใช้โปรแกรมรุ่นใหม่
      setStatus('กำลังอ่านไฟล์…', 30);
      for (const d of ['/work/input', '/work/output']) py.FS.mkdirTree(d);
      const clearDir = (d) => { for (const f of py.FS.readdir(d)) if (f !== '.' && f !== '..') py.FS.unlink(d + '/' + f); };
      clearDir('/work/output'); clearDir('/work/input');
      const mfPaths = [];
      for (let i = 0; i < mfs.length; i++) {
        const p = '/work/input/MF' + (i + 1) + mfs[i].name.slice(mfs[i].name.lastIndexOf('.')).toLowerCase();
        py.FS.writeFile(p, new Uint8Array(await mfs[i].file.arrayBuffer()));
        mfPaths.push(p);
      }
      if (ens.length === 1) {
        py.FS.writeFile('/work/input/ENTER.pdf', new Uint8Array(await ens[0].file.arrayBuffer()));
      } else {                                 // ENTER หลายไฟล์ → ต่อเป็น ENTER.pdf ไฟล์เดียว (เลขหน้า OCR ตรงกัน)
        for (let i = 0; i < ens.length; i++)
          py.FS.writeFile('/work/input/ENTER_' + (i + 1) + '.pdf', new Uint8Array(await ens[i].file.arrayBuffer()));
        py.runPython(`
import pymupdf
_m = pymupdf.open()
for _i in range(1, ${ens.length} + 1):
    _m.insert_pdf(pymupdf.open(f'/work/input/ENTER_{_i}.pdf'))
_m.save('/work/input/ENTER.pdf')
`);
      }
      const argv = ['--manifest', mfPaths.join('|'), '--enter', '/work/input/ENTER.pdf',
                    '--outdir', '/work/output', '--name', 'EDI.xlsx'];
      const run = py.globals.get('_run'), png = py.globals.get('_png'), B = py.pyimport('bundle_edi');

      // รอบ 1: แยกชนิดหน้า อ่านทุกฟอร์ม และจดหน้าที่ต้อง OCR
      setStatus('กำลังแยกชนิดหน้าและอ่านทุกฟอร์ม…', 35);
      await new Promise((r) => setTimeout(r, 30));
      B.BROWSER_OCR = py.toPy(new Map()); B.OCR_WANTED.clear();
      let out = run(py.toPy(argv));
      const wanted = [...B.OCR_WANTED.toJs()].sort((a, b) => a - b);

      if (wanted.length) {
        await py.loadPackage('numpy');         // ใช้ลบหมึกสีก่อน OCR รอบที่ 2
        const [worker, worker2] = await Promise.all([Tesseract.createWorker('eng'), Tesseract.createWorker('eng')]);
        const ocr = new Map();
        for (let k = 0; k < wanted.length; k++) {
          const i = wanted[k];
          setStatus(`OCR หน้าภาพสแกน ${k + 1}/${wanted.length} (หน้า ${i + 1})…`, 40 + 50 * k / wanted.length);
          const bytes = png(py.toPy('/work/input/ENTER.pdf'), i).toJs();
          const ni = png(py.toPy('/work/input/ENTER.pdf'), i, true);   // กรอบปากกาสี → OCR อีกรอบแบบลบหมึก (คีย์ติดลบ) พร้อมกัน
          const read = (w, b) => w.recognize(new Blob([b], { type: 'image/png' }), {}, { blocks: true });
          const [a, b] = await Promise.all([read(worker, bytes), ni ? read(worker2, ni.toJs()) : null]);
          ocr.set(i, tessLines(a.data));        // คีย์ = เลขหน้า 0-based (ตัวเลข)
          if (b) ocr.set(-(i + 1), tessLines(b.data));
        }
        await worker2.terminate();
        await worker.terminate();
        setStatus('กำลังเทียบกับ MANIFEST (รอบสุดท้าย)…', 92);
        await new Promise((r) => setTimeout(r, 30));
        B.BROWSER_OCR = py.toPy(ocr);
        clearDir('/work/output');
        out = run(py.toPy(argv));
      }
      out = realName(out);
      $('log').textContent = out.trim();
      $('msg').textContent = (out.match(/^ไม่ใช้ไฟล์ .*$/gm) || []).join('\n');
      if (!py.FS.analyzePath('/work/output/EDI.xlsx').exists) throw new Error(out.trim().split('\n').pop() || 'ไม่ได้รายงาน');
      reportBytes = py.FS.readFile('/work/output/EDI.xlsx');
      table = JSON.parse(py.globals.get('_table')('/work/output/EDI.xlsx'));
      renderResult(out);
      setStatus('เสร็จแล้ว', 100);
    } catch (e) {
      console.error(e);
      setStatus('ตรวจไม่สำเร็จ', 0);
      const t = realName(String(e.message || e)).trim();
      // ข้อความที่โปรแกรมแจ้งเอง ('!! …') แสดงตรง ๆ
      $('msg').textContent = /^!! /.test(t) ? '⚠ ' + t.slice(3) : 'เกิดข้อผิดพลาด: ' + t;
    } finally {
      renderFiles();
    }
  }

  // ---------- แสดงผล ----------
  const isTotal = (c) => /^TOTAL/.test(c[1].v);
  function renderResult(out) {
    const rows = table.rows.filter((c) => !isTotal(c));
    const total = table.rows.find(isTotal);
    const issues = rows.filter((c) => c[0].s !== 'grn').length;
    const m = (re) => (out.match(re) || [])[1];
    const vessel = (String(table.vessel).match(/Vessel\s+(.*?)\s*\|/) || [])[1] || '(ไม่ระบุ)';
    const skipped = m(/ไม่ลงผล (\d+) B\/L/);
    const unread = m(/หน้าภาพสแกน \(อ่านอัตโนมัติไม่ได้\): ([^\n]+)/);
    const ocr = m(/หน้าภาพสแกนที่อ่านด้วย OCR[^:]*: ([^\n]+)/);
    $('info').innerHTML =
      `<div class="k">VESSEL</div><div>${esc(vessel)}</div>` +
      `<div class="k">ENTER</div><div>${esc(files.filter((f) => f.kind === 'ENTER').map((f) => f.name).join(' + '))}</div>` +
      (ocr ? `<div class="k">OCR</div><div>หน้า ${esc(ocr.split(',').map((s) => s.split('=')[0].trim()).join(', '))}</div>` : '') +
      (unread ? `<div class="k">อ่านไม่ได้</div><div>หน้า ${esc(unread)}</div>` : '');
    const crit = rows.filter((c) => /ไม่มี M\/F/.test(c[0].v)).length;
    $('chips').innerHTML =
      `<span class="chip all">ทั้งหมด ${rows.length} B/L</span><span class="chip bad">⚠ ต้องตรวจ ${issues}</span>` +
      `<span class="chip ok">✔ ผ่าน ${rows.length - issues}</span>` +
      (crit ? `<span class="chip bad">⚠⚠ ไม่มี M/F ${crit}</span>` : '') +
      (skipped ? `<span class="chip warn">B/L ใน MF ที่ไม่มีใน ENTER ${skipped} (ไม่ลงผล)</span>` : '') +
      (total && total[0].s === 'grn' ? '<span class="chip ok">ยอดรวมตรงกัน</span>' : '<span class="chip bad">⚠ ยอดรวมไม่ตรง</span>');
    const NUM = /^(TOTAL PKG|G\.W\.|MEAS\.)/, WIDE = /MARKS|DESC|สรุปผล|CNEE|CNTRS/;
    table.noteCol = table.head.findIndex((h) => /หมายเหตุ/.test(h));
    noteOpen = new Set();
    $('thead').innerHTML = '<tr>' + table.head.map((h, i) => `<th class="${i < 2 ? 's' + i : ''}">${esc(h)}${i === table.noteCol ? ' <button type="button" id="noteAll" class="nbtn"></button>' : ''}</th>`).join('') + '</tr>';
    $('noteAll') && ($('noteAll').onclick = () => {
      const all = table.rows.filter((c) => !isTotal(c));
      noteOpen = noteOpen.size ? new Set() : new Set(all);
      drawRows();
    });
    table._cls = table.head.map((h, j) => [NUM.test(h) ? 'r' : '', WIDE.test(h) ? 'wide' : '', j < 2 ? 's' + j : ''].join(' '));
    drawRows();
    $('result').classList.remove('hidden');
    $('result').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  // ช่องหมายเหตุ: พับไว้ก่อน กดเพื่อเปิด / พับ (แถวยอดรวมแสดงตลอด)
  function noteCell(cells, c) {
    const i = table.rows.indexOf(cells);
    return `<details class="nt" data-i="${i}"${noteOpen.has(cells) ? ' open' : ''}><summary></summary><div>${esc(c.v)}</div></details>`;
  }
  function noteBtn() {
    if ($('noteAll')) $('noteAll').textContent = noteOpen.size ? 'พับทั้งหมด' : 'เปิดทั้งหมด';
  }
  function tr(cells, cls) {
    return `<tr class="${cls || ''}">` + cells.map((c, j) =>
      `<td class="${[c.s, c.bad ? 'bad' : '', c.note ? 'note' : '', table._cls[j]].join(' ').trim()}">${j === table.noteCol && !cls && c.v ? noteCell(cells, c) : esc(c.v)}</td>`).join('') + '</tr>';
  }
  function drawRows() {
    const q = $('search').value.trim().toLowerCase(), only = $('onlyBad').checked;
    const rows = table.rows.filter((c) => !isTotal(c));
    const total = table.rows.find(isTotal);
    const shown = rows.filter((c) => (!only || c[0].s !== 'grn') && (!q || c.map((x) => x.v).join(' ').toLowerCase().includes(q)));
    $('tbody').innerHTML = shown.map((c) => tr(c)).join('') + (total ? tr(total, 'total') : '');
    noteBtn();
  }

  function download() {
    if (!reportBytes) return;
    const en = files.find((f) => f.kind === 'ENTER');
    const base = en ? en.name.replace(/\.pdf$/i, '') : 'ENTER';
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([reportBytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    a.download = 'EDI ' + base.replace(/[^\w\-ก-๙ ]+/g, '_').slice(0, 40).trim() + '.xlsx';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }

  // ---------- events ----------
  const drop = $('drop');
  drop.onclick = () => $('file').click();
  $('file').onchange = (e) => { addFiles([...e.target.files]); e.target.value = ''; };
  drop.ondragover = (e) => { e.preventDefault(); drop.classList.add('over'); };
  drop.ondragleave = () => drop.classList.remove('over');
  drop.ondrop = (e) => { e.preventDefault(); drop.classList.remove('over'); addFiles([...e.dataTransfer.files]); };
  $('files').onclick = (e) => { const i = e.target.dataset.i; if (i !== undefined) { files.splice(+i, 1); renderFiles(); } };
  $('run').onclick = check;
  $('search').oninput = () => table && drawRows();
  $('onlyBad').onchange = () => table && drawRows();
  $('download').onclick = download;
  $('tbody').addEventListener('toggle', (e) => {
    if (!table || !e.target.matches('details.nt')) return;
    const row = table.rows[+e.target.dataset.i];
    if (e.target.open) noteOpen.add(row); else noteOpen.delete(row);
    noteBtn();
  }, true);

  // ใช้ทดสอบอัตโนมัติ: window.CheckVarious.run(mfFile, enterFile)
  window.CheckVarious = {
    py: () => py,
    boot: () => boot(),
    async run(mf, en, opt = {}) {
      const as = (x) => (Array.isArray(x) ? x : [x]);      // ไฟล์เดียว หรือรายการไฟล์
      files = [...as(mf).map((f) => ({ name: f.name, size: f.size, kind: 'MANIFEST', file: f })),
               ...as(en).map((f) => ({ name: f.name, size: f.size, kind: 'ENTER', file: f }))];
      renderFiles();
      await check(); return { ok: !!reportBytes, log: $('log').textContent, table };
    },
  };
})();
