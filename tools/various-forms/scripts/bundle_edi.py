#!/usr/bin/env python
"""ตรวจ EDI: MANIFEST × ENTER (ไฟล์ ENTER ชุดรวมหลาย forwarder)

ไฟล์ ENTER เป็น PDF ชุดรวม: ARRIVAL NOTICE/สำเนา B/L ของ Heung-A (+ ATTACHED RIDER),
ใบ MARK&NO./CNTR/B/L NO., ตาราง AMENDMENT (Cargoport / ASIA ATLANTIC / INITIAL / Handle ฯลฯ),
จดหมายแก้ไขแบบข้อความอิสระ, หน้าภาพสแกน และฟอร์มของ forwarder ที่ skill มีตัวอ่านอยู่แล้ว
(MAC-NELS, THE M CORP/CMS, DSV)

สคริปต์นี้แยกหน้า ENTER ตามชนิดฟอร์ม แล้วอ่านแต่ละชนิดด้วยตัวอ่านของตัวเอง — ฟอร์มที่ skill
manifest-enter-edi-check อ่านได้อยู่แล้วจะส่งเฉพาะหน้านั้นให้ build_edi.py ของ skill อ่าน (เรียกใช้
อย่างเดียว ไม่แก้ไขไฟล์ของ skill) จากนั้นใช้ parse_manifest()/build_report() ของ skill สร้าง EDI.xlsx
รูปแบบเดิม แล้วเติมเลขหน้า ENTER ของแต่ละ B/L และหมายเหตุหน้าภาพสแกนลงคอลัมน์หมายเหตุ

ใช้:  python bundle_edi.py                      (หาไฟล์ใน input/ ให้อัตโนมัติ, ผลอยู่ใน output/EDI.xlsx)
      python bundle_edi.py --manifest input/MANIFEST.xls --enter input/ENTER.pdf --shed 0141
"""
import argparse
import glob
import importlib.util
import io
import os
import re
import sys
import tempfile
from collections import Counter

import openpyxl
import pymupdf
from openpyxl.styles import PatternFill

# build_edi.py: ใช้สำเนาที่วางข้างไฟล์นี้ก่อน (ชุดที่แจกเพื่อน) ไม่มีจึงใช้ของ skill manifest-enter-edi-check
_HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_SCRIPT = next((p for p in (os.path.join(_HERE, 'build_edi.py'),
                                 os.path.join(os.path.expanduser('~'), '.claude', 'skills', 'manifest-enter-edi-check',
                                              'scripts', 'build_edi.py')) if os.path.exists(p)), '')


def _load_shared():
    if not SKILL_SCRIPT:
        sys.exit('!! ไม่พบ build_edi.py (วางไว้โฟลเดอร์เดียวกับ bundle_edi.py)')
    spec = importlib.util.spec_from_file_location('build_edi_shared', SKILL_SCRIPT)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


be = _load_shared()

# เลขตู้ ISO 6346: ตัวที่ 4 เป็น U/J/Z เสมอ — กันเลข SHIPMENT ID ('SSGN0000001') และส่วนท้ายของเลข B/L
CONT2_RE = re.compile(r'(?<![A-Z])[A-Z]{3}[UJZ]\d{7}')
BL_TXT_RE = re.compile(r'HASL[A-Z](?:\d[A-Z])?\d{8,}[A-Z]?')     # + 'HASLJ0J000000000' (รหัสท่าเรือญี่ปุ่น มีตัวอักษรคั่น)
BL_IN_TXT_RE = re.compile(r'HASL[A-Z](?:\d[A-Z])?\d{8,11}[A-Z]?(?![A-Za-z0-9])')   # ในข้อความที่มีช่องว่าง
# 'Confirmed CY.' FreeText สีแดงบน ARRIVAL NOTICE = STATUS CY (SWBT p.19 2026-12-02)
STATUS_KW = re.compile(r'STATUS|ลากตู้|ตู้ลาก|ลากตต|ลากต(?=[\s*.,)]|$)|เปิดตู้|ขนส่ง|\bCFS\b|\bCONFIRMED\s+(?:CY|CFS)\b'
                       r'|^\W*ENTER\s*[:=]\s*(?:CY|CFS|FCL|LCL)\b'
                       r'|^\W*(?:CY|CFS|FCL|LCL)\s+D\s*/\s*O\b|สถานะ\s*[:=]?\s*(?:CY|CFS|FCL|LCL)\b', re.I)      # 'ENTER : CY 21/12/26' (SWIC 2026-12-24)
PKG_WORD_RE = re.compile(r'^(?:WOODEN\s+)?(PALLETS?|PLTS?|CARTONS?|CTNS?|CASES?|BOX(?:ES)?|BOX\(ES\)|PACKAGES?|PKGS?|IBCS?|PAILS?|'
                         r'SETS?|ROLLS?|REELS?|DRUMS?|BAGS?|BALES?|CRATES?|UNITS?|PIECES?|BUNDLES?|SKIDS?|CANS?)\b', re.I)
REEFER_RE = re.compile(r'(?:MINUS|-)\s*(\d{1,2}(?:\.\d)?)\s*(?:DEG|DEGREES|°|\'\s*C)', re.I)


# ═══════════════ ตัวช่วยอ่านหน้า PDF ═══════════════
def page_rot(pg):
    """ทิศข้อความส่วนใหญ่ของหน้า — (0,-1)/(0,1) = เนื้อหาถูกวาดตะแคง 90° ทั้งที่ page.rotation เป็น 0
       (พบในฟอร์ม UNION WORLD ของ ENTER-SWSP) ต้องหมุนพิกัดกลับก่อนอ่านคอลัมน์ แบบ build_edi._page_lines"""
    dirs = Counter(tuple(round(v) for v in l['dir'])
                   for b in pg.get_text('dict')['blocks'] for l in b.get('lines', []))
    return dirs.most_common(1)[0][0] if dirs else (1, 0)


def _unrotate(pg, rot, x0, y0, x1, y1):
    """คืน bbox (x0, y0, x1, y1) ในแนวอ่านปกติ"""
    # พิกัดข้อความเป็นของหน้า "ก่อนหมุน" — หน้าที่ตั้ง /Rotate 90 ไว้ด้วย pg.rect กลับด้านกว้าง/สูง จึงใช้ cropbox
    # (ORIENT STAR AMENDMENT: Rotate 90 + เนื้อหาวาดตะแคง → x ติดลบ อ่านคอลัมน์ไม่ได้ — KMBK 2026-12-04 หน้า 15)
    W, H = pg.cropbox.width, pg.cropbox.height
    if rot == (0, -1):      # ข้อความวิ่งจากล่างขึ้นบน → หมุนตามเข็ม 90°
        return H - y1, x0, H - y0, x1
    if rot == (0, 1):       # ข้อความวิ่งจากบนลงล่าง → หมุนทวนเข็ม 90°
        return y0, W - x1, y1, W - x0
    return x0, y0, x1, y1


def page_lines(pg):
    rot = page_rot(pg)
    out = []
    dark = None
    for b in pg.get_text('dict')['blocks']:
        for l in b.get('lines', []):
            # ข้อความสีขาวบนพื้นขาว = มองไม่เห็น (CRANE WORLDWIDE: 'LIMITED / BANGKOK / PM…' ใต้ MARK — SWBT 2026-12-02)
            # ตัดทิ้ง ยกเว้นอยู่บนพื้นสีเข้ม (หัวตารางสีกรมท่า)
            if l['spans'] and all(sp.get('color') == 0xFFFFFF for sp in l['spans'] if sp['text'].strip()):
                if dark is None:
                    dark = [d['rect'] for d in pg.get_drawings() if d.get('fill') and sum(d['fill'][:3]) < 2.4]
                bx = l['bbox']
                cx, cy = (bx[0] + bx[2]) / 2, (bx[1] + bx[3]) / 2
                if not any(r.x0 <= cx <= r.x1 and r.y0 <= cy <= r.y1 for r in dark):
                    continue
            # '。' (U+3002) ใช้แทนช่องว่างใน PDF บางไฟล์ ('SHIPPER'S。LOAD') — ถือเป็นช่องว่าง
            t = ''.join(s['text'] for s in l['spans']).replace('。', ' ').strip()
            # ชั้นข้อความ OCR ของเครื่องสแกนอ่าน ' เป็น I ('SHIPPERIS LOAD') — ป้ายสำคัญของ ARRIVAL NOTICE
            t = re.sub(r"\bSHIPPER\s*I\s*S\s+LOAD\b", "SHIPPER'S LOAD", t)
            # ตัวอักษรควบ 'ti' ที่ฟอนต์แปลงเป็น '@' / '?' ('Descrip@on of goods' — H&FRIENDS HAHM 2026-12-11, job-01 'Descrip?on')
            t = re.sub(r'(?<=[a-z])[@?](?=(?:on|ons|ty|ties)\b)', 'ti', t)
            if t:
                x0, y0, x1, _ = _unrotate(pg, rot, *l['bbox'])
                # ข้อความเดียวกันวาดซ้ำตำแหน่งเดิม (ตัวหนาแบบพิมพ์ทับ — FUKUYAMA KMBK หน้า 47) → เก็บครั้งเดียว
                if any(o['t'] == t and abs(o['x'] - x0) < 1 and abs(o['y'] - y0) < 1 for o in out[-40:]):
                    continue
                out.append({'x': x0, 'y': y0, 'x1': x1, 't': t})
    # KUS 2026-11-30 (WIDE LOGISTICS): ลูกค้าวางภาพ (สกรีนช็อต B/L) ทับตาราง — ข้อความใต้ภาพเป็นของเก่าที่มองไม่เห็น
    # → ตัดบรรทัดที่อยู่ใต้ภาพที่วาด "หลัง" ข้อความ แล้วใช้ OCR ของภาพแทน (แถวนั้นเป็นสีส้ม ตรวจด้วยตา)
    cover = _covering_images(pg) if rot not in ((0, -1), (0, 1)) else []
    inside = lambda l, r: r.x0 - 1 <= (l['x'] + l['x1']) / 2 <= r.x1 + 1 and r.y0 - 1 <= l['y'] + 4 <= r.y1 + 1
    # นับเฉพาะภาพที่ทับ "ข้อมูลสินค้า" (น้ำหนัก / CBM / จำนวนหีบห่อ) — ภาพหัวจดหมาย/ลายเซ็นไม่นับ (HITACHI p.2)
    _cargo = re.compile(r'\d[\d,.]*\s*(?:KGS?|CBM|M3|PALLETS?|CARTONS?|CTNS?|PKGS?|PACKAGES?|CASES?|BAGS?|DRUMS?)\b', re.I)
    cover = [r for r in cover if any(inside(l, r) and _cargo.search(l['t']) for l in out)]
    if cover:
        # ภาพที่ "แสดงข้อความเดียวกับข้างใต้" (สแกนที่มีชั้นข้อความ) ไม่ได้บังอะไร — นับเฉพาะภาพที่ OCR ได้คำส่วนใหญ่
        # ไม่อยู่ในข้อความใต้ภาพ (สกรีนช็อตคนละ B/L วางทับ WIDE LOGISTICS) — job-06 p.271 2026-11-30
        ocr_all = ocr_page(pg)
        tok = lambda ts: {w for t in ts for w in re.findall(r'[A-Z]{3,}', t.upper())}
        def hides(r):
            ot = tok(l['t'] for l in ocr_all if inside(l, r))
            ut = tok(l['t'] for l in out if inside(l, r))
            return bool(ot) and len(ot & ut) / len(ot) < 0.6
        cover = [r for r in cover if hides(r)]
    if cover:
        out = [l for l in out if not any(inside(l, r) for r in cover)]
        ol = [l for l in ocr_all if any(inside(l, r) for r in cover)]
        out += [dict(l, t=_ocr_num(l['t']), img_ocr=True) for l in ol]
        IMG_OCR_PAGES.add(pg.number + 1)
    return out


IMG_OCR_PAGES = set()        # หน้า (1-based) ที่มีภาพวางทับข้อความ — ค่าในภาพอ่านด้วย OCR


_CARGO_NUM = re.compile(r'\d[\d,.]*\s*(?:KGS?|CBM|M3|PALLETS?|CARTONS?|CTNS?|PKGS?|PACKAGES?|CASES?|BAGS?|DRUMS?)\b', re.I)


def _img_red_rects(pg, dpi=150):
    """กรอบสีแดงสดที่อยู่ "ในภาพ" — จุดแดงที่ติดกันจริง (ไม่รวมกรอบที่อยู่ชิดกันแบบ ink_rects ซึ่งรวมกรอบ MARKS
       กับกรอบจำนวนหีบห่อที่ห่างกันไม่ถึง 4pt เป็นกรอบเดียว — SWVG 2026-12-17 หน้า 19) ; พิกัด pt"""
    try:
        pix = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB)
    except Exception:
        return []
    W, H, n, s = pix.width, pix.height, pix.n, pix.samples
    red = set()
    for y in range(H):
        row = y * pix.stride
        for x in range(W):
            i = row + x * n
            if s[i] > 170 and s[i + 1] < 110 and s[i + 2] < 110:
                red.add((x, y))
    seen, out, k = set(), [], 72 / dpi
    for p0 in red:
        if p0 in seen:
            continue
        st, cnt = [p0], 0
        seen.add(p0)
        x0 = x1 = p0[0]
        y0 = y1 = p0[1]
        while st:
            x, y = st.pop()
            cnt += 1
            x0, y0, x1, y1 = min(x0, x), min(y0, y), max(x1, x), max(y1, y)
            for dx in (-1, 0, 1):
                for dy in (-1, 0, 1):
                    q = (x + dx, y + dy)
                    if q in red and q not in seen:
                        seen.add(q)
                        st.append(q)
        r = pymupdf.Rect(x0 * k, y0 * k, (x1 + 1) * k, (y1 + 1) * k)
        if cnt >= 20 and r.width >= 30 and r.height >= 10:
            out.append(r)
    return out


def _img_letter_boxes(pg, ls, rec):
    """จดหมาย WIDE LOGISTICS (SWVG 2026-12-17 หน้า 17-20): ภาพตารางที่วางในจดหมายมีกรอบแดงของลูกค้า "ในภาพ"
       (ไม่ใช่ annotation / เส้นใน PDF) รอบ MARKS และบรรทัดชื่อสินค้า → ตรวจเฉพาะข้อความในกรอบ แบบกรอบแดงบน B/L
       (กรอบที่ครอบจำนวนหีบห่อ / น้ำหนัก / CBM ไม่ใช่กรอบ MARKS/DESC)"""
    img = [l for l in ls if l.get('img_ocr')]
    if not img:
        return
    rs = _img_red_rects(pg)
    # กลางบรรทัดต้องอยู่ในกรอบจริง (แนวตั้งไม่เผื่อ) — บรรทัด '2 PALLETS (32 C/T) OF' ชิดขอบบนกรอบชื่อสินค้า (หน้า 20)
    inr = lambda l, r: r.x0 - 2 <= (l['x'] + l['x1']) / 2 <= r.x1 + 2 and r.y0 <= l['y'] + 4 <= r.y1
    _unit = re.compile(r'\W*(?:PALLETS?|CARTONS?|CTNS?|KGS?|CBM|M3|PKGS?|PACKAGES?)\W*', re.I)
    rs = [r for r in rs if not any(inr(l, r) and (_CARGO_NUM.search(l['t']) or _unit.fullmatch(l['t'])) for l in img)]
    got = {}
    for k in ('marks', 'desc'):
        txt = rec.get(k) or ''
        bx = [r for r in rs if any(inr(l, r) and len(l['t'].strip()) >= 4 and l['t'] in txt for l in img)]
        lines = [l for l in sorted(img, key=lambda l: (l['y'], l['x'])) if any(inr(l, r) for r in bx)]
        if lines:
            rec[k + '_boxed'], rec[k + '_boxed_full'] = ' '.join(l['t'] for l in lines), txt
            got[k] = [tuple(r) for r in bx]
    if got:
        rec['boxed_letter'] = True
        rec['_imgbox'] = (pg.parent.name, pg.number, got)


def _imgbox_alts(src, k):
    """ข้อความในกรอบแดงของภาพ อ่านซ้ำด้วย OCR ที่ 200 / 400 dpi (OCR รอบแรกอ่านบางคำหาย เช่น '-TH-')"""
    if not src or BROWSER_OCR is not None or k not in src[2]:
        return []
    path, pno, got = src
    try:
        pg = pymupdf.open(path)[pno]
    except Exception:
        return []
    rs = [pymupdf.Rect(r) for r in got[k]]
    inr = lambda l, r: r.x0 - 2 <= (l['x'] + l['x1']) / 2 <= r.x1 + 2 and r.y0 <= l['y'] + 4 <= r.y1
    out = []
    for d in (200, 400):
        ol = [l for l in ocr_page(pg, d) if any(inr(l, r) for r in rs)]
        if ol:
            out.append(' '.join(_ocr_num(l['t']) for l in sorted(ol, key=lambda l: (l['y'], l['x']))))
    return out


def _covering_images(pg):
    """ภาพขนาดใหญ่ที่วาดหลังข้อความและทับบรรทัดข้อความอย่างน้อย 2 บรรทัด (ภาพพื้นหลัง/โลโก้ที่วาดก่อน = ไม่นับ)"""
    try:
        log = pg.get_bboxlog()
    except Exception:
        return []
    out = []
    for i, (kind, r) in enumerate(log):
        if 'image' not in kind:
            continue
        r = pymupdf.Rect(r)
        if r.width < 150 or r.height < 40:
            continue
        under = sum(1 for k2, r2 in log[:i] if 'text' in k2 and pymupdf.Rect(r2).intersects(r))
        if under >= 2:
            out.append(r)
    return out


def page_annots(pg):
    rot = page_rot(pg)
    out = []
    for a in pg.annots() or []:
        if a.type[1] != 'FreeText':
            continue
        txt = a.info.get('content', '') or ''
        parts = [re.sub(r'\s+', ' ', p).strip() for p in re.split(r'[\r\n]+', txt)]
        parts = [p for p in parts if p]
        if parts:
            r = a.rect if rot not in ((0, -1), (0, 1)) else pymupdf.Rect(_unrotate(pg, rot, *a.rect))
            out.append({'rect': r, 'lines': parts, 't': ' '.join(parts)})
    return out


def stamp_status(pg):
    """ตรายาง (Stamp annotation) ที่ Subject เป็น STATUS — ข้อความในตรายางเป็นภาพ: OCR เฉพาะกรอบนั้น (Windows)
       คืน (STATUS ที่อ่านได้ หรือ '', เจอตรายาง STATUS หรือไม่) — ภาษาไทยในตรายาง OCR ของ Windows อ่านไม่ได้ → ตรวจด้วยตา"""
    seen, out = False, ''
    for a in pg.annots() or []:
        if a.type[1] != 'Stamp':
            continue
        info = ' '.join(str(v) for v in (a.info.get('subject', ''), a.info.get('content', '')))
        try:
            info += ' ' + (pg.parent.xref_get_key(a.xref, 'ADBE_StampContent')[1] or '')
        except Exception:
            pass
        if not re.search(r'STATUS', info, re.I):
            continue
        seen = True
        txt = ' '.join(l['t'] for l in ocr_clip(pg, a.rect))
        txt = fix_thai_garble(re.sub(r'^.*?STATUS\s*[:=]?\s*', '', txt, flags=re.I)).strip(' :*')
        if re.search(r'\b(?:CY|CFS|LCL|FCL)\b|ลากตู้|เปิดตู้|ขนส่ง', txt, re.I):
            out = clean_status([txt])
    return out, seen


def image_status(pg):
    """STATUS ที่ลูกค้าแปะเป็นรูปภาพตัวหนังสือสีบนใบ ('Status : CY-CY' เป็น image ไม่ใช่ข้อความ, 2026-12-29)
       ดูเฉพาะภาพขนาดบรรทัดข้อความในครึ่งล่างของหน้าที่มีหมึกสี (ไม่ใช่โลโก้) แล้ว OCR — ใช้ได้ทั้งเครื่องและหน้าเว็บ"""
    rects = []
    for im in pg.get_image_info():
        r = pymupdf.Rect(im['bbox'])
        if not (35 <= r.width <= 320 and 8 <= r.height <= 130) or r.y0 < pg.rect.height * 0.33:
            continue
        px = pg.get_pixmap(dpi=72, clip=r & pg.rect, colorspace=pymupdf.csRGB)
        b = px.samples
        ink = sum(1 for i in range(0, len(b) - 2, 3) if max(b[i:i + 3]) - min(b[i:i + 3]) > 90)
        if ink * 3 > len(b) * 0.01:
            rects.append(r)
    if not rects:
        return ''
    for l in ocr_page(pg):
        cx, cy = (l['x'] + l['x1']) / 2, l['y'] + 4
        if not any(r.x0 - 2 <= cx <= r.x1 + 2 and r.y0 - 2 <= cy <= r.y1 + 2 for r in rects):
            continue
        m = re.match(r'^\W*(?:(?:STATUS|ENTER\s*B\s*/?\s*L)\s*[.:=;(]*\s*)?((?:CY|CFS|FCL|LCL)(?:\s*[-/]\s*(?:CY|CFS|FCL|LCL))?)\W*$', l['t'].strip(), re.I)
        if m:
            return clean_status([m.group(1).upper()])
    return ''


def ocr_clip(pg, rect, dpi=300):
    """OCR เฉพาะกรอบ (Windows) — หน้าเว็บไม่มี (คืน [])"""
    if BROWSER_OCR is not None or os.name != 'nt' or not os.path.exists(OCR_PS):
        return []
    import json
    import subprocess
    fd, png = tempfile.mkstemp(suffix='.png')
    os.close(fd)
    try:
        pg.get_pixmap(dpi=dpi, clip=pymupdf.Rect(rect) & pg.rect, colorspace=pymupdf.csGRAY, annots=True).save(png)
        r = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', OCR_PS, png],
                           capture_output=True, timeout=60)
        return [l for l in json.loads(r.stdout.decode('utf-8-sig') or '[]') if l.get('t')]
    except Exception:
        return []
    finally:
        try:
            os.remove(png)
        except OSError:
            pass


def nospace(s):
    return re.sub(r'\s+', '', s).upper()


_FORM_LABELS = {'SHIPPER', 'CONSIGNEE', 'NOTIFYPARTY'}


def in_annot(l, annots):
    """บรรทัดนี้เป็นข้อความที่ FreeText annotation วาดไว้บนหน้า (อยู่ในกรอบของมัน)
       ป้ายของฟอร์มเอง (Shipper / Consignee / Notify Party) ไม่ใช่ข้อความที่ลูกค้าพิมพ์ทับ แม้กรอบสีแดงจะชิดป้าย"""
    if nospace(l['t']) in _FORM_LABELS:
        return False
    # บรรทัดของฟอร์มที่กรอบ annotation บังบางส่วน แต่ไม่ใช่ข้อความของ annotation (RICH FREIGHT 'CNEE : …'
    # อยู่ใต้กรอบ CTN/STATUS ที่ลูกค้าแปะ, SWDN 2026-11-27) — ไม่นับเป็นข้อความ annotation
    lt = nospace(l['t'])
    return any(a['rect'].x0 - 3 <= l['x'] <= a['rect'].x1 and a['rect'].y0 - 3 <= l['y'] <= a['rect'].y1 + 1
               and (l['x'] >= a['rect'].x0 - 1 or len(lt) < 6 or lt[:6] in nospace(a['t']))
               # บรรทัดของใบที่อยู่เหนือขอบบนกรอบ ('UN 1234 CL9' เหนือกรอบที่พิมพ์เพิ่ม) ต้องเป็นข้อความของ annotation จริง 2026-12-25
               and (l['y'] >= a['rect'].y0 or len(lt) < 6 or l['x'] < a['rect'].x0 + 60 or lt[:6] in nospace(a['t']))
               for a in annots)


def conts_in(*txts):
    seen = []
    for t in txts:
        for c in CONT2_RE.findall(str(t or '').upper()):
            if c not in seen:
                seen.append(c)
    return seen


def split_pkg(s):
    """'38 BUNDLES' / '600BAGS' / '1 PALLET(S)' / '222 PLTS' -> (จำนวน, ชนิด)"""
    m = re.match(r'^\s*(\d[\d,]*)\s*([A-Za-z].*)?$', s or '')
    if not m:
        return None, ''
    return int(m.group(1).replace(',', '')), (m.group(2) or '').strip()


# ฟอนต์ไทยบางไฟล์ (UNION WORLD/AGN ที่วาดตะแคง) ถอดสระบน/ล่าง+วรรณยุกต์ออกมาเป็นอักษร ASCII คนละตัวในแต่ละไฟล์
# ('เร<งเป?ดตBCเขCาโกดHงด<วน', 'เร>งเปAดตDEเขEาโกดJงด>วน', 'ลากต?@') — จับกับวลี STATUS ที่รู้จัก
# โดยให้สระ/วรรณยุกต์แต่ละตัวแทนด้วยอักษรที่ไม่ใช่ไทยตัวใดก็ได้ 1 ตัว แล้วคืนวลีที่ถูกต้อง
_TH_MARKS = 'ัิีึืุู่้๊๋็์'
_TH_PHRASES = ['เร่งเปิดตู้เข้าโกดังด่วน', 'เปิดตู้เข้าโกดังด่วน', 'เปิดตู้เข้าโกดัง', 'เปิดตู้',
               'ขนส่งหน้าตู้แรงงานเรือ', 'ขนส่งแรงงานเรือ', 'ขนส่งหน้าตู้', 'ลากตู้ด่วน', 'ลากตู้']
_TH_GARBLE = [(re.compile(''.join(r'[!-~]' if ch in _TH_MARKS else re.escape(ch) for ch in ph)), ph)
              for ph in _TH_PHRASES]


# ฟอนต์ที่ถอดไทยออกมาเป็นอักษรซีริลลิกทั้งคำ (UNICORN: '***јѥдшѬҖ***' = ลากตู้) — จดเป็นคำ ๆ
_TH_LITERAL = {'јѥдшѬҖ': 'ลากตู้'}


def fix_thai_garble(s):
    s = re.sub(r'ลากต(?=[\s*.,)]|$)', 'ลากตู้', s or '')      # MuPDF รุ่นบนเว็บทำสระ ู/้ หาย ('*** ลากต ***' 2026-12-25)
    for k, v in _TH_LITERAL.items():
        s = (s or '').replace(k, v)
    if not s or not re.search(r'[฀-๿][!-~]|[!-~][฀-๿]', s):
        return s
    for rx, ph in _TH_GARBLE:
        s = rx.sub(ph, s)
    return s


def clean_status(parts):
    out = []
    for p in parts:
        p = fix_thai_garble(p.replace('ลากตต', 'ลากตู้').replace('ตู้ลาก', 'ลากตู้'))   # 'ตู้ลากค่ะ' = ลากตู้
        p = re.sub(r'^\s*(?:STATUS|REMARKS?)\s*\.?\s*[:=]?\s*', '', p, flags=re.I).strip(' *"“”:')   # 'Status.: CY-CY'
        p = re.sub(r'^\W*ENTER\s*[:=]\s*(CY|CFS|FCL|LCL)\b.*$', r'\1', p, flags=re.I)      # ตัดวันที่ท้ายคำสั่ง
        p = re.sub(r'^[=>\-\s]+', '', p)                                    # 'STATUS ===> ลากตู้ ด่วนมากค่ะ'
        if p and p not in out:
            out.append(p)
    return ' '.join(out)


def is_status_line(t):
    return bool(STATUS_KW.search(t))


def find_reefer(*txts):
    for t in txts:                      # 'MINUS 18 DEGREES' / 'TEMP : - 18'C' ก่อน — find_temp อ่านแบบมีช่องว่างไม่ออก
        m = REEFER_RE.search(t or '')
        if m:
            return f'-{m.group(1)}°C'
    for t in txts:                      # FreeText 'Temp -18.0' / '(Temp -18.0 / Vent Close)' ไม่มีหน่วย (DJCF 2026-12-17)
        m = re.match(r'^\(?\s*TEMP\.?\s*[:=]?\s*([-+]\s*\d{1,2}(?:\.\d)?)\s*(?:[/)]|$)', (t or '').strip(), re.I)
        if m:
            v = m.group(1).replace(' ', '').lstrip('+')
            return re.sub(r'\.0$', '', v) + '°C'
    for t in txts:                      # 'TEMP: 6 DEGREE C' (find_temp อ่าน DEGREE C ไม่ออก คืนทั้งก้อน)
        m = re.search(r'TEMP\w*\s*[:=]?\s*(\+?\s*\d{1,2}(?:\.\d)?)\s*DEG(?:REES?)?\.?\s*C\b', t or '', re.I)
        if m:
            return m.group(1).replace(' ', '').lstrip('+') + '°C'
    return be.find_temp(*txts)


def company_name(lines):
    """ชื่อบริษัทจากบล็อกชื่อ+ที่อยู่: เอาบรรทัดจนเจอคำลงท้ายบริษัท (ไม่เกิน 3 บรรทัด)"""
    lines = [l for l in lines if l.strip()]
    if not lines:
        return ''
    out = []
    for l in lines[:3]:
        out.append(l.strip())
        if re.search(r'\b(LTD|LIMITED|CORP(?:ORATION)?|INC|PLC|LLC|CO\.?,?\s*LTD)\b\.?\s*\*?$', l.strip(), re.I) \
                or re.search(r'\b(LTD|LIMITED)\b', l, re.I):
            break
    else:
        out = [lines[0].strip()]
    s = ' '.join(out)
    s = re.sub(r'\s+', ' ', s.replace(' D.', 'D.')).strip(' *')
    return re.sub(r'LT D\.', 'LTD.', s)


def blank(bl, page):
    return {'bl': bl, 'cons': '', 'cont': '', 'pkgs': None, 'pkgtype': '', 'gw': None, 'meas': None,
            'marks': '', 'desc': '', 'status_raw': '', 'transit_raw': '', 'dg': '', 'reefer': '',
            'low_confidence': False, 'pages': [page]}


def finish(rec, *extra_txt):
    blob = ' '.join([rec['marks'], rec['desc']] + [t for t in extra_txt if t])
    rec['dg'] = rec['dg'] or be.find_dg(blob)
    rec['reefer'] = rec['reefer'] or find_reefer(blob)
    if not rec['transit_raw'] and be.TRANSIT_RE.search(blob):
        rec['transit_raw'] = blob
    return rec


# ═══════════════ จำแนกชนิดหน้า ═══════════════
# ลายเซ็นหน้าของฟอร์ม forwarder ที่ build_edi.py มีตัวอ่านเฉพาะ (ตามตัวตรวจฟอร์มของเว็บแต่ละเจ้า)
# test(ns, lines): ns = ข้อความทั้งหน้าแบบไม่มีช่องว่าง ตัวพิมพ์ใหญ่ ; ลำดับสำคัญ (ตัวที่เจาะจงกว่ามาก่อน)
_has_line = lambda lines, rx: any(re.match(rx, l['t'], re.I) for l in lines)
FORWARDER_PAGES = [
    ('SHARED_SINOTRANS', lambda ns, ls: 'MB/LNO' in ns and 'ISSUEDD/OASFOLLOWING' in ns and 'MARKS&NOS' in ns),   # layout L
    ('SHARED_LXPANTOS', lambda ns, ls: 'LXPANTOS' in ns and 'AMENDMENTOFMANIFESTOF' in ns),                         # layout J
    ('SHARED_FREIGHTLINKS', lambda ns, ls: 'IMPORTCARGOMANIFEST' in ns and 'CUSTOMSB/LNO' in ns),                   # layout M
    ('SHARED_SHIPCO', lambda ns, ls: 'CUSTOMSIMPORTMANIFEST' in ns and 'ACTUALCONSIGNEE' in ns),                     # layout E
    ('SHARED_PLANET', lambda ns, ls: 'B/LCHANGENO' in ns and 'HB/LNO' in ns and _has_line(ls, r'^CNTR\s*NO\.?\s*:')),   # layout K
    ('SHARED_UNIONWORLD', lambda ns, ls: 'B/LCHANGENO' in ns and 'HB/LNO' in ns and _has_line(ls, r'^STATUS\s*=')),    # layout I
    ('SHARED_AGN', lambda ns, ls: 'B/LCHANGENO' in ns and 'HB/LNO' not in ns
                                  and 'UNICORNGLOBALLOGISTICS' not in ns
                                  # Intention Freight 'AMENDMENT' (HAHM VN 2026-12-11; หัวกระดาษเป็นภาพ) — ตารางป้าย/ค่า
                                  # 'QUANTITY' / 'Measurement' / 'CONT NO.' ทีละแถว → LETTER + โปรไฟล์
                                  and not (_has_line(ls, r'^QUANTITY$') and _has_line(ls, r'^MARKS$')
                                           and _has_line(ls, r'^CONT\s*NO\.?$'))),   # UNICORN = TABLE + โปรไฟล์ (SWDN 2026-11-27)                                     # layout D (AGN / Handle Inter)
    ('SHARED_LAYOUTB', lambda ns, ls: 'MARKS&NOS' in ns and 'DESCRIPTIONSOFGOODS' in ns and 'GROSSWT.&MEAS' in ns),  # layout B (Able / Quality)
]
# หน้าต่อเนื่อง/ใบปะหน้าของฟอร์มเดียวกัน (ลายเซ็นพิมพ์แค่หน้าแรก เช่นหน้า 2… ของ Able/Quality, ใบปะหน้า Freight Links)
# — หน้าที่ปกติจะเป็น LETTER แต่อยู่ติดกับหน้าของเจ้านั้นและผ่านเงื่อนไขนี้ ให้รวมกลุ่มเดียวกัน
FORWARDER_MEMBER = {
    'SHARED_LAYOUTB': lambda ns: 'CONSIGNEE' in ns and 'B/LNO' in ns and ('CONT.NO' in ns or 'CONTNO' in ns),
    'SHARED_FREIGHTLINKS': lambda ns: 'FREIGHTLINKS' in ns or 'IMPORTCARGOMANIFEST' in ns,
    'SHARED_SHIPCO': lambda ns: 'SHIPCO' in ns,
    'SHARED_SINOTRANS': lambda ns: 'SINOTRANS' in ns,
    'SHARED_LXPANTOS': lambda ns: 'LXPANTOS' in ns,
}


# ฟอร์มที่พิมพ์ลายเซ็น (หัวตาราง) เฉพาะหน้าแรกของเอกสาร — หน้าที่มีลายเซ็นเองเริ่มเอกสารใหม่เสมอ แม้หน้าก่อนเป็นฟอร์มเดียวกัน
# (ชุดรวมที่มี ENTER ของ Able ต่อด้วย Quality: ห้ามอ่านรวมเป็นเอกสารเดียว ไม่งั้น B/L แรกของ Quality ได้ข้อความท้ายหน้าของ Able)
DOC_HEADER_KINDS = {'SHARED_LAYOUTB'}


def join_forwarder_pages(kinds, L):
    """LETTER ที่อยู่ติดกลุ่มหน้าของ forwarder และเป็นส่วนหนึ่งของฟอร์มนั้น → ชนิดเดียวกับกลุ่ม (ทำซ้ำจนนิ่ง)"""
    changed = True
    while changed:
        changed = False
        for i, k in enumerate(kinds):
            if k != 'LETTER':
                continue
            ns = nospace(' '.join(l['t'] for l in L[i]))
            for j in (i - 1, i + 1):
                nk = kinds[j] if 0 <= j < len(kinds) else ''
                if nk in FORWARDER_MEMBER and FORWARDER_MEMBER[nk](ns):
                    kinds[i] = nk
                    changed = True
                    break
    return kinds


def scanner_text_only(pg):
    """หน้าสแกนที่เครื่องสแกนใส่ชั้นข้อความ OCR ล่องหน (render mode 3) และไม่มีข้อความที่มองเห็นเลย — HAHM VN 2026-12-11
       หน้า 55: ชั้นข้อความอ่าน B/L COPY ผิดเกือบหมด ('5LHIP.PER'S 4tg.4PjL') → ถือเป็นหน้าสแกน ให้ OCR ของเราอ่าน"""
    try:
        tr = pg.get_texttrace()
    except Exception:
        return False
    return bool(tr) and all(t.get('type') == 3 for t in tr) and len(pg.get_image_info()) >= 1


def _scan_text_no_bl(pg, lines, annots):
    """สแกนเต็มหน้าที่ข้อความของหน้าเป็น OCR ล่องหนของเครื่องสแกนล้วน (ไม่นับ FreeText ของลูกค้า) และไม่มีเลข B/L ที่ถูกรูป"""
    try:
        tr = pg.get_texttrace()
    except Exception:
        return False
    inv = sum(1 for t in tr if t.get('type') == 3)
    if not inv or len(tr) - inv > len(annots) or not pg.get_image_info():
        return False
    return not re.search(r'HASL[A-Z][A-Z0-9]\d{8,}', nospace(' '.join(l['t'] for l in lines if not in_annot(l, annots))))


def page_kind(pg, lines):
    # ชนิดหน้าดูจากข้อความของหน้าเอง — ไม่ใช่ข้อความ OCR ในภาพที่วางทับ (สกรีนช็อต B/L มี SHIPPER'S LOAD) KUS 2026-11-30
    ns = nospace(' '.join(l['t'] for l in lines if not l.get('img_ocr')))
    if not ns:
        # หน้าเปล่า (กระดาษคั่นในชุดสแกน) — ไม่ใช่ "หน้าที่อ่านไม่ได้"
        if not list(pg.annots() or []):
            pix = pg.get_pixmap(dpi=20, colorspace=pymupdf.csGRAY)
            if sum(1 for b in pix.samples if b < 200) <= 3:
                return 'BLANK'
        return 'SCAN'
    if 'MAC-NELS' in ns and 'ATTACHEDSHEETS' in ns:
        return 'SHARED_MACNELS'
    if 'INBOUNDCARGOMANIFEST' in ns:
        return 'SHARED_CMS'
    if 'AMENDMENTOFMANIFEST' in ns and 'B/LCHANGED' in ns:
        return 'SHARED_DSV'
    # ฟอร์มของ forwarder ที่มีตัวอ่านเฉพาะอยู่แล้วใน build_edi.py — เจอในชุดรวมเมื่อไรส่งให้ตัวอ่านนั้นอ่านอัตโนมัติ
    for kind, test in FORWARDER_PAGES:
        if test(ns, lines):
            return kind
    if 'ATTACHEDRIDER' in ns and ("SHIPPER'SLOAD" not in ns or
                                   ('ARRIVALNOTICE' not in ns and 'PORTOFLOADING' not in ns and 'B/LNO:' in ns)):
        return 'RIDER'                   # ใบแนบที่รายละเอียดมี 'SHIPPER'S LOAD, COUNT & SEAL' ก็ยังเป็น RIDER (SWIC p.7)
    if 'MARK&NO.' in ns and 'CNTR:' in ns and 'B/LNO.:' in ns:
        return 'MARKNO'
    # จดหมาย AMENDMENT OF MANIFEST ที่คำบรรยายสินค้ามี 'SHIPPER'S LOAD & COUNT' (Maxtop — SWBT 2026-12-02) ไม่ใช่ใบ B/L
    if "SHIPPER'SLOAD" in ns and not ('AMENDMENTOFMANIFEST' in ns and not any(
            k in ns for k in ('ARRIVALNOTICE', 'BILLOFLADING', 'PORTOFLOADING', 'PLACEOFRECEIPT'))):
        return 'BLFORM'
    # ใบ CARGO DELIVERY ORDER ของ Heung-A ที่ลูกค้าใช้แจ้ง ENTER — ช่องสินค้าเหมือนสำเนา B/L แต่ไม่มี SHIPPER'S LOAD (SWBT 2026-12-25)
    if 'CARGODELIVERYORDER' in ns and 'KINDOFPACKAGES' in ns and 'CONTAINERNO' in ns:
        return 'BLFORM'
    up = [l['t'].upper() for l in lines]
    _pf = _profile_for(lines)
    if _pf and (_pf.get('cells') or _pf.get('letter')):
        return 'LETTER'     # ตารางป้าย|ค่า ที่มีโปรไฟล์ (Intention Freight — ป้าย CONSIGNEE/QUANTITY/… ทีละแถว ไม่ใช่หัวตาราง)
    if any(u in ('CONSIGNEE',) for u in up) and any(u.startswith('QUANTITY') for u in up) \
            and any(u.startswith('DESCRIPTION') for u in up) \
            and any(u.startswith('GROSS WEIGHT') or u.startswith('WEIGHT/VOLUME') or u == 'G.W.' for u in up):
        # LEO GLOBAL: WEIGHT/VOLUME ; SHIP MASTER: 'G.W.'
        return 'TABLE'
    if len(lines) <= 3 and not BL_TXT_RE.search(ns):
        return 'SCAN'       # ภาพสแกนที่มีแค่ FreeText แปะทับ (เช่นเลขตู้)
    if scanner_text_only(pg):
        return 'SCAN'       # ชั้นข้อความ OCR ของเครื่องสแกนที่อ่านเป็นฟอร์มไม่ได้ (HAHM VN 2026-12-11 หน้า 55)
    return 'LETTER'


# ═══════════════ ARRIVAL NOTICE / สำเนา B/L ของ Heung-A ═══════════════
def _lab(lines, key):
    for l in lines:
        if nospace(l['t']).startswith(key):
            return l
    return None


def red_boxes(pg):
    """กรอบสี่เหลี่ยมสีแดงที่ลูกค้าวาดบน PDF (Square annotation เส้นแดง) — พิกัดแบบเดียวกับ page_lines"""
    rot = page_rot(pg)
    out = []
    for a in pg.annots() or []:
        st = (a.colors or {}).get('stroke') or []
        if a.type[1] == 'Square' and len(st) >= 3 and st[0] > 0.7 and st[1] < 0.4 and st[2] < 0.4:
            out.append(a.rect if rot not in ((0, -1), (0, 1)) else pymupdf.Rect(_unrotate(pg, rot, *a.rect)))
    # กรอบแดงที่ถูก "พิมพ์รวม" เป็นเส้นในหน้า (ไม่ใช่ annotation) — SWDN 2026-11-27 หน้า 21: เส้นแดงสี่เหลี่ยมไม่มีสีพื้น
    try:
        drs = pg.get_drawings()
    except Exception:
        drs = []
    for dr in drs:
        c = dr.get('color') or ()
        r = dr.get('rect')
        if len(c) >= 3 and c[0] > 0.7 and c[1] < 0.4 and c[2] < 0.4 and not dr.get('fill') and r is not None \
                and r.width > 25 and r.height > 6 \
                and {it[0] for it in dr.get('items') or []} <= {'re', 'l', 'qu'} \
                and not any(abs(r.x0 - o.x0) < 2 and abs(r.y0 - o.y0) < 2 for o in out):
            out.append(r if rot not in ((0, -1), (0, 1)) else pymupdf.Rect(_unrotate(pg, rot, *r)))
    return out


_INK = {}


def _ink_pixels(pg, dpi=72):
    """จุดหมึกปากกาสีน้ำเงิน/แดงในภาพหน้า (พิกัดพิกเซลที่ dpi) — เก็บแคชต่อหน้า"""
    key = (id(pg.parent), pg.number, dpi)
    if key in _INK:
        return _INK[key]
    try:
        pix = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB)
    except Exception:
        return set()
    W, H, n, s = pix.width, pix.height, pix.n, pix.samples
    ink, dark = set(), set()
    for y in range(H):
        row = y * pix.stride
        for x in range(W):
            i = row + x * n
            r, g, b = s[i], s[i + 1], s[i + 2]
            if r < 110 and g < 110 and b < 110 and max(r, g, b) - min(r, g, b) < 30:
                dark.add((x, y))                       # ตัวพิมพ์สีดำ
                continue
            # หมึกน้ำเงินจาง (80,80,140)–(140,140,180) ; ปากกาแดง/ชมพูจาง (240,190,200) — job-09 หน้าสแกน KR
            if (b > r + 30 and b > g + 20) or (r > g + 35 and r > b + 25):
                ink.add((x, y))
    if len(_INK) > 50:
        _INK.clear()
    _INK[key] = ink
    _INK[key + ('dark',)] = dark
    return ink


def handwritten(pg, l, dpi=72):
    """บรรทัด OCR นี้เป็น "ลายมือปากกา" (ตัวหนังสือเป็นหมึกสี) ไม่ใช่ตัวพิมพ์ — ดูพื้นที่ด้านในของบรรทัด (ตัดขอบ 25%)
       ที่เป็นหมึกสี ≥ 4% (ตัวพิมพ์สีดำในกรอบปากกา ด้านในแทบไม่มีหมึกสี) — VN 2026-11-30 หน้า 24 'ENTER ✓ ลาก'"""
    ink = _ink_pixels(pg, dpi)
    k = dpi / 72
    x0, x1 = l['x'], l['x1']
    y0, y1 = l['y'], l['y'] + 9
    w, h = x1 - x0, y1 - y0
    xs = range(int((x0 + w * .25) * k), int((x1 - w * .25) * k) + 1)
    ys = range(int((y0 + h * .25) * k), int((y1 - h * .25) * k) + 1)
    tot = max(len(xs) * len(ys), 1)
    hit = [(x, y) for x in xs for y in ys if (x, y) in ink]
    dk = _INK.get((id(pg.parent), pg.number, dpi, 'dark'), set())
    # ตัวพิมพ์สีดำในกรอบปากกา (ขอบกรอบทับตัวอักษร — job-07 หน้า 1) : จุดดำมากกว่าจุดหมึกสี = ไม่ใช่ลายมือ
    if sum((x, y) in dk for x in xs for y in ys) >= len(hit):
        return False
    # เส้นกรอบที่พาดผ่านบรรทัด = หมึกอยู่แค่ 1–2 แถว ; ลายมือ = หมึกกระจายหลายแถวและหลายคอลัมน์
    return len(hit) / tot >= 0.04 and len({y for _, y in hit}) >= 3 and len({x for x, _ in hit}) >= 0.3 * len(xs)


def ink_rects(pg, dpi=72):
    """กรอบ/เส้นปากกาสีน้ำเงินหรือแดงที่อยู่ "ในภาพสแกน" (VN 2026-11-30 หน้า 7, 19, 22: ลูกค้าพิมพ์ ARRIVAL NOTICE
       แล้วตีกรอบด้วยปากกา จากนั้นสแกน) — หาจุดหมึกสี แล้วรวมเป็นกลุ่มที่ติดกัน กลุ่มที่กว้าง ≥ 15pt สูง ≥ 6pt = กรอบหนึ่งอัน
       (ลายมือเขียนก็เป็นกลุ่มด้วย แต่ไม่ครอบบรรทัดพิมพ์ จึงไม่มีผล) ; พิกัด 1 จุด = 1pt"""
    ink = _ink_pixels(pg, dpi)
    rects, seen = [], set()
    k = 72 / dpi
    for p in ink:
        if p in seen:
            continue
        stack, x0, y0, x1, y1, cnt = [p], p[0], p[1], p[0], p[1], 0
        seen.add(p)
        while stack:
            x, y = stack.pop()
            cnt += 1
            x0, y0, x1, y1 = min(x0, x), min(y0, y), max(x1, x), max(y1, y)
            for dx in (-3, -2, -1, 0, 1, 2, 3):     # ช่องว่างเล็ก ๆ ในเส้นปากกา 3 จุด ยังนับว่าติดกัน
                for dy in (-3, -2, -1, 0, 1, 2, 3):
                    q = (x + dx, y + dy)
                    if q in ink and q not in seen:
                        seen.add(q)
                        stack.append(q)
        if cnt >= 8:
            rects.append(pymupdf.Rect(x0 * k, y0 * k, (x1 + 1) * k, (y1 + 1) * k))
    # เส้นกรอบที่ปากกาขาดเป็นช่วง ๆ (VN หน้า 22) → รวมชิ้นที่ทับ/ห่างกัน ≤ 4pt เป็นกรอบเดียว
    merged = True
    while merged:
        merged = False
        for i in range(len(rects)):
            for j in range(i + 1, len(rects)):
                a, b2 = rects[i], rects[j]
                if a.x0 - 4 <= b2.x1 and b2.x0 - 4 <= a.x1 and a.y0 - 4 <= b2.y1 and b2.y0 - 4 <= a.y1:
                    rects[i] = a | b2
                    del rects[j]
                    merged = True
                    break
            if merged:
                break
    out = [r for r in rects if r.width >= 15 and r.height >= 6]
    # เส้นใต้ปากกา (สูง < 6pt) ใต้คำสั้น ๆ ('AK' — job-07 หน้า 24) → ขยายขึ้นไปครอบตัวหนังสือเหนือเส้น แบบ mark_rects
    out += [pymupdf.Rect(r.x0, r.y1 - 12, r.x1, r.y1 + 1) for r in rects if r.height < 6 and r.width >= 8]
    return out


def mark_rects(pg):
    """ทุกเครื่องหมายที่ลูกค้าใช้บอก "ส่วนที่ ENTER" (ผู้ใช้ 2026-11-27, SWDN 1002637): กรอบแดง + ป้ายสี (Highlight)
       + ขีดเส้นใต้ (Underline / Squiggly) — ทั้งแบบ annotation และแบบที่พิมพ์รวมเป็นเส้น/พื้นสีในหน้า"""
    rot = page_rot(pg)
    fix = lambda r: r if rot not in ((0, -1), (0, 1)) else pymupdf.Rect(_unrotate(pg, rot, *r))
    out = list(red_boxes(pg))
    seen = lambda r: any(abs(r.x0 - o.x0) < 3 and abs(r.y0 - o.y0) < 3 and abs(r.x1 - o.x1) < 3 for o in out)
    for a in pg.annots() or []:
        if a.type[1] in ('Highlight', 'Underline', 'Squiggly', 'Ink'):       # Ink = เส้นปากกาที่ลูกค้าขีดใต้ข้อความ
            r = fix(pymupdf.Rect(a.rect))
            if a.type[1] != 'Highlight':                 # เส้นใต้: ขยายขึ้นไปครอบตัวหนังสือเหนือเส้น
                r = pymupdf.Rect(r.x0, min(r.y0, r.y1 - 12), r.x1, r.y1)
            if not seen(r):
                out.append(r)
    try:
        drs = pg.get_drawings()
    except Exception:
        drs = []
    for dr in drs:
        r = dr.get('rect')
        if r is None or r.width < 15:
            continue
        f, c = dr.get('fill'), dr.get('color')
        strong = lambda v: v and len(v) >= 3 and max(v) - min(v) > 0.45    # สีสด (ไม่ใช่ขาว/ดำ/เทา ของแบบฟอร์ม)
        if strong(f) and 6 < r.height < 25:                                 # พื้นสีป้ายทับตัวหนังสือ
            r2 = fix(r)
        elif strong(c) and r.height < 3 and not f:                         # เส้นใต้สีที่พิมพ์รวมในหน้า
            r2 = fix(pymupdf.Rect(r.x0, r.y1 - 12, r.x1, r.y1 + 1))
        else:
            continue
        if not seen(r2):
            out.append(r2)
    return out


def drop_struck(pg, lines, words, boxes):
    """ข้อความในช่องสินค้าที่ลูกค้าขีดฆ่าด้วยเส้นแดงพาดกลางตัวหนังสือ (หรือ StrikeOut) = ยกเลิก ไม่ใช่ข้อมูลที่ ENTER
       (SWIC 2026-12-24 หน้า 10, 12) — คืน (บรรทัด, คำ, กรอบ, ข้อความที่ถูกขีดฆ่า) ; เส้นใต้ (ต่ำกว่าตัวหนังสือ) ไม่นับ"""
    sl = next((l for l in lines if "SHIPPER'SLOAD" in nospace(l['t']).upper()), None)
    if words is None or sl is None:
        return lines, words, boxes, ''
    try:
        st = [pymupdf.Rect(d['rect']) for d in pg.get_drawings()
              if d.get('color') and len(d['color']) >= 3 and d['color'][0] > 0.7 and max(d['color'][1:3]) < 0.4 and not d.get('fill')
              and d['rect'].height < 3 and d['rect'].width >= 12 and {i[0] for i in d.get('items') or []} == {'l'}]
    except Exception:
        st = []
    so = [pymupdf.Rect(a.rect) for a in pg.annots() or [] if a.type[1] == 'StrikeOut']

    def hit(w):
        h, wd = w[3] - w[1], max(w[2] - w[0], 1)
        cov = lambda r: min(r.x1, w[2]) - max(r.x0, w[0]) >= 0.6 * wd
        return w[1] > sl['y'] + 3 and (any(w[1] + 0.25 * h < (r.y0 + r.y1) / 2 < w[1] + 0.72 * h and cov(r) for r in st)
                                       or any(r.y0 < (w[1] + w[3]) / 2 < r.y1 and cov(r) for r in so))
    bad = [w for w in words if hit(w)]
    if not bad:
        return lines, words, boxes, ''
    out = []
    for l in lines:
        t = l['t']
        for w in bad:
            if abs(w[1] - l['y']) < 3 and l['x'] - 2 <= w[0] <= l['x1']:
                t = re.sub(r'(?<!\S)' + re.escape(w[4]) + r'(?!\S)', ' ', t, count=1)
        t2 = re.sub(r'\s+', ' ', t).strip()
        if t == l['t']:
            out.append(l)
        elif t2:
            out.append(dict(l, t=t2))
    is_st = lambda b: any(abs(b.x0 - r.x0) < 1 and abs(b.x1 - r.x1) < 1 and abs(b.y1 - 1 - r.y1) < 1 for r in st
                          if any(w[1] + 0.25 * (w[3] - w[1]) < (r.y0 + r.y1) / 2 < w[1] + 0.72 * (w[3] - w[1])
                                 and w[0] < r.x1 and r.x0 < w[2] for w in bad))
    return out, [w for w in words if w not in bad], [b for b in boxes or [] if not is_st(b)], ' '.join(w[4] for w in bad)


def parse_blform(lines, annots, page, gap_cut=False, boxes=None, words=None):
    """gap_cut (OCR ของสแกน): ตัดพื้นที่สินค้าที่ช่องว่างแนวตั้ง > 70pt — ใต้นั้นคือโน้ตลายมือ/ตรายางของลูกค้า
       boxes: กรอบสีแดงของลูกค้า — MARKS/DESC ตรวจเฉพาะข้อความในกรอบ"""
    bl_line = next((l for l in lines if BL_TXT_RE.fullmatch(nospace(l['t'])) and l['x'] > 330 and l['y'] < 130), None)
    if not bl_line:
        return {}
    rec = blank(nospace(bl_line['t']), page)
    rec['src'] = 'BLFORM'
    body = [l for l in lines if not in_annot(l, annots)]

    sl = _lab(body, "SHIPPER'SLOAD")
    is_do = sl is None and _lab(body, 'CARGODELIVERYORDER') is not None
    if is_do:                            # ใบ D/O: ใช้แถวน้ำหนัก + ขอบซ้ายของหัวช่องรายละเอียด แทนแถว SHIPPER'S LOAD
        kd = _lab(body, 'KINDOFPACKAGES')
        kw = kd and next((l for l in sorted(body, key=lambda l: l['y']) if 0 < l['y'] - kd['y'] < 40
                          and re.fullmatch(r'[\d,.]+\s*KGS', l['t'].strip())), None)
        if not kw:
            return {}
        # กล่องข้อความใหญ่ของลูกค้าทับช่องสินค้า — ตัดเฉพาะบรรทัดที่เป็นข้อความของกล่องนั้น บรรทัดของฟอร์มที่ถูกบังยังอ่านอยู่
        body = [l for l in lines if not any(in_annot(l, [a]) and nospace(l['t'])[:12] in nospace(a['t']) for a in annots)]
        sl = dict(kd, y=kw['y'], t='')
    if sl is None:
        # จำนวนหีบห่อพิมพ์ติดป้ายเป็นบรรทัดเดียว ('8 TANK SHIPPER'S LOAD, COUNT & WEIGHT' — SAWASDEE MIMOSA 2611S)
        jl = next((l for l in body if "SHIPPER'S LOAD" in l['t'].upper()), None)
        if jl is None:
            return {}
        i = jl['t'].upper().find("SHIPPER'S LOAD")
        xs = jl['x'] + (jl['x1'] - jl['x']) * i / len(jl['t'])
        body = [o for o in body if o is not jl] + [dict(jl, x1=xs - 4, t=jl['t'][:i].strip()), dict(jl, x=xs, t=jl['t'][i:])]
        sl = body[-1]
    y_sl, x_sl = sl['y'], sl['x']
    tots = [l['y'] for l in (_lab(body, '(*)TOTALNO'), _lab(body, 'SAY:')) if l]
    # สแกน/OCR: '(*) Totar ilo. ...' / '(i) Total 16.' — บรรทัดรวมที่ขึ้นต้น '(x) TOTA'
    tots += [l['y'] for l in body if (re.match(r'^\(.\)TOTA', nospace(l['t'])) or re.search(r'TOTAL(NO|OF)', nospace(l['t'])))
             and l['y'] > y_sl]
    y_t = min(tots) if tots else y_sl + 230
    # น้ำหนัก = ตัวเลขติดหน่วย KGS ('25,040.000 KGS') — ไม่ใช่ '720 PKGS' ในช่องจำนวน (SAWASDEE MIMOSA 2611S หน้า 175)
    tol = 6 if gap_cut else 4            # ภาพสแกน (OCR) แถวเอียงได้ 4–5pt (SWDN 2026-11-27 หน้า 24)
    # OCR อาจตกตัว S ('11,827.600 KG' — VN หน้า 7) — สแกนรับ 'KG' ด้วย
    kgs = next((l for l in body if abs(l['y'] - y_sl) < tol and re.search(r'KGS' if not gap_cut else r'KGS|\d\s*KG\b', l['t'])
                and not re.search(r'PKGS?\b', l['t'])), None)
    cbm = next((l for l in body if abs(l['y'] - y_sl) < tol and re.search(r'CBM' if not gap_cut else r'CBM|\d\s*CB\b', l['t'])), None)
    if gap_cut and not cbm and kgs:      # OCR อ่านคำ CBM ไม่ออก: ตัวเลขทศนิยมขวาของน้ำหนักในแถวเดียวกัน = MEAS.
        cbm = next((l for l in body if abs(l['y'] - y_sl) < tol and l['x'] > kgs['x1']
                    and re.fullmatch(r'[\d,]+\.\d+', l['t'].strip()) and be.num(l['t']) < 1000), None)
        if not cbm:                      # '25 .eeøe' = 25.0000 (ศูนย์ 4 ตัวหลังจุด อ่านเป็น e/ø ล้วน)
            cbm = next((dict(l, t=re.match(r'\d+', l['t'].strip()).group(0) + '.0000') for l in body if abs(l['y'] - y_sl) < tol
                        and l['x'] > kgs['x1'] and re.fullmatch(r'\d{1,3}\s?\.[eoOøØ0]{4}', l['t'].strip())), None)
    if gap_cut and not kgs:              # สแกนเอียงมาก: 'n KGS … n CBM' ต่ำกว่า SHIPPER'S LOAD 6–9pt (เว็บ, KMBK 2026-12-29)
        kgs = next((l for l in body if abs(l['y'] - y_sl) < 10 and l['x'] > 380 and re.match(r'^[\d,]+\.\d+\s*KGS\b', l['t'])), None)
        cbm = cbm or (kgs if kgs and re.search(r'\d\s*CBM', kgs['t']) else next(
            (l for l in body if kgs and abs(l['y'] - kgs['y']) < 4 and re.match(r'^[\d,]+\.\d+\s*CBM\b', l['t'])), None))
    pkl = next((l for l in body if abs(l['y'] - y_sl) < 4 and l['x'] < x_sl - 2 and re.match(r'^\d', l['t'])), None)
    x_gw = (kgs['x'] if kgs else 420) - 6
    rec['gw'] = be.num(kgs['t']) if kgs else None
    rec['meas'] = be.num(cbm['t']) if cbm else None
    if cbm is not None and cbm is kgs:   # 'KGS 89.0000 CBM' / '41,000.000 KGS 41.000 CBM' ชิ้นเดียวกัน → ตัวเลขหลัง KGS
        mm = re.search(r'KGS\W*([\d,]+\.?\d*)', cbm['t'])
        rec['meas'] = be.num(mm.group(1)) if mm else None
    if pkl:
        # จำนวนพิมพ์เป็น 2 ชิ้น ('39' + '2 PIECES' — CHBA หน้า 21) → ต่อกัน
        pre = next((l for l in body if abs(l['y'] - pkl['y']) < 2 and l is not pkl and re.fullmatch(r'\d[\d,]*', l['t'].strip())
                    and 0 <= pkl['x'] - l['x1'] < 6), None)
        if pre:
            pkl = dict(pkl, x=pre['x'], t=pre['t'].strip() + pkl['t'].strip())
        rec['pkgs'], rec['pkgtype'] = split_pkg(pkl['t'])
        if not rec['pkgtype']:            # '7' กับ 'PALLETS' เป็นคนละชิ้นข้อความในแถวเดียวกัน
            pw = next((l for l in body if abs(l['y'] - y_sl) < 4 and pkl['x1'] - 2 <= l['x'] < x_sl - 2
                       and PKG_WORD_RE.match(l['t'].strip())), None)
            rec['pkgtype'] = pw['t'].strip() if pw else ''

    # ผู้รับ / ผู้รับแจ้ง: ใช้ป้าย Consignee / Notify Party / Pre Carriage ถ้ามี ไม่งั้นแบ่งบล็อกจากช่องว่างแนวตั้ง
    lc, ln, lp = _lab(body, 'CONSIGNEE'), _lab(body, 'NOTIFYPARTY') or (is_do and _lab(body, 'NOTIFY')) or None, _lab(body, 'PRECARRIAGE')
    left = sorted((l for l in body if l['x'] < 200 and l['y'] < y_sl - 30 and not BL_TXT_RE.search(nospace(l['t']))),
                  key=lambda l: l['y'])
    if lc and ln:
        y_end = lp['y'] if lp else ln['y'] + 100
        cons_lines = [l['t'] for l in left if lc['y'] + 3 < l['y'] < ln['y'] - 1]
        noti_lines = [l['t'] for l in left if ln['y'] + 3 < l['y'] < y_end - 1]
    else:
        blocks, cur = [], []
        for l in left:
            if cur and l['y'] - cur[-1]['y'] > 16:
                blocks.append(cur)
                cur = []
            cur.append(l)
        if cur:
            blocks.append(cur)
        cons_lines = [l['t'] for l in blocks[1]] if len(blocks) > 1 else []
        noti_lines = [l['t'] for l in blocks[2]] if len(blocks) > 2 else []
    _nolab = lambda ls_: [t for t in ls_ if not re.fullmatch(r'(?:Notify\s*Party|Consignee)\W*', t.strip(), re.I)]
    cons = company_name(_nolab(cons_lines))
    notify = company_name(_nolab(noti_lines))
    if re.match(r'^TO\s+(?:THE\s+)?ORDER', cons, re.I) and notify and not re.match(r'^SAME\s+AS', notify, re.I):
        rec['cons_note'] = f'ENTER Consignee = {cons} → ใช้ชื่อ Notify'
        cons = notify
    rec['cons'] = cons
    if notify and not re.match(r'^SAME\s+AS', notify, re.I):
        rec['notify'] = notify
    _co = r'\b(?:LTD|LIMITED|PARTNERSHIP|PLC|PCL|INC|CORP)\b'
    if gap_cut and boxes and not re.search(_co, rec['cons'] or '', re.I):    # ป้าย Consignee อ่านไม่ออก → ชื่อในกรอบแดงฝั่งซ้ายบน
        for b in boxes:
            bl_ = sorted((l for l in left if b.y0 - 2 <= l['y'] + 4 <= b.y1 + 2 and b.x0 - 2 <= l['x'] <= b.x1), key=lambda l: l['y'])
            if bl_ and b.y1 < (ln['y'] if ln else y_sl - 60) and b.width > 80 and re.search(_co, ' '.join(l['t'] for l in bl_), re.I):
                rec['cons'] = company_name([l['t'] for l in bl_])
                break

    # พื้นที่สินค้า: ใต้แถว SHIPPER'S LOAD ถึงบรรทัด (*) Total No.
    cargo = [l for l in body if y_sl + 3 < l['y'] < y_t - 1]
    if gap_cut and cargo:
        ys = sorted(l['y'] for l in cargo)
        cut = next((b for a, b in zip(ys, ys[1:]) if b - a > 70), None)
        if cut is not None:
            cargo = [l for l in cargo if l['y'] < cut]
    cont_line = lambda t: bool(CONT2_RE.search(t.upper())) and bool(
        re.match(r"^(?:R?\d{2}[A-Z]{0,3}'?)?\s*[A-Z]{3}[UJZ]\d{7}", nospace(t)))
    # จำนวนตู้ '40'HQX2' — OCR อาจอ่านเป็น '. HQX2' (ตกเลข) VN หน้า 7
    noise = lambda t: bool(re.match(r"^(?:\d{2}'?[A-Z]*X\d+/?)+$", nospace(t))) \
        or (gap_cut and bool(re.match(r"^\W*(?:\d{0,2}'?[A-Z]{0,3}X\d/?)+$", nospace(t)))) \
        or nospace(t).startswith('PARTICULARSFURNISHED') or nospace(t) in ('COC', 'SOC') \
        or nospace(t) in ("SAIDTOCONTAIN", "SHIPPER'SLOAD,COUNT&WEIGHT")
    marks, desc, typed = [], [], []
    box_of = lambda l: next((b for b in boxes or [] if b.x0 - 2 <= l['x'] and l['x1'] <= b.x1 + 2
                             and b.y0 - 2 <= l['y'] + 4 <= b.y1), None)
    # ใช้เฉพาะกรอบที่ครอบ "บรรทัดแรก" ของ MARKS/DESC — กรอบอื่นในช่องสินค้าคือโน้ตของลูกค้า ('PAY DO BKK')
    box_m = box_d = None
    in_box = lambda l: False
    bm, bd = [], []                         # บรรทัดที่อยู่ในกรอบสีแดงของลูกค้า
    _ovl0 = lambda l: any(b.x0 - 2 < l['x1'] and l['x'] < b.x1 + 2 and b.y0 - 3 <= l['y'] + 4 <= b.y1 + 3
                          and (min(l['x1'], b.x1) - max(l['x'], b.x0)) >= 0.6 * (l['x1'] - l['x']) for b in boxes or [])
    for l in sorted(cargo, key=lambda l: (l['y'], l['x'])):
        t = l['t']
        # 'SOC' ในช่อง MARKS ที่ลูกค้าตีกรอบ = MARKS จริง ไม่ใช่เศษของบรรทัดเลขตู้ (SWIC 2026-12-24)
        _soc = nospace(t).upper() == 'SOC' and l['x'] < x_sl - 10 and (box_of(l) is not None or _ovl0(l))
        if l is pkl or (noise(t) and not _soc):
            continue
        if is_status_line(t) and t != 'CY/CY':
            typed.append(t)
            continue
        if re.match(r'^\W*(?:จ่าย|รับ\s*ดีโอ|รับ\s*D\s*/?\s*O\b)', t):     # โน้ตมัดจำ / ที่รับ D/O ใต้ STATUS (2026-12-30)
            continue
        if l['x'] < x_sl - 10:
            if not cont_line(t):
                if not marks:
                    box_m = box_of(l)
                marks.append(t)
                if box_of(l) is not None or _ovl0(l):      # MARKS: ทุกบรรทัดที่มีเครื่องหมาย (2026-11-27)
                    bm.append(t)
        elif l['x'] < x_gw:
            if not desc:
                box_d = box_of(l)
            desc.append(t)
            if box_d is not None and box_of(l) is box_d:
                bd.append(t)
            elif bd and box_of(l) is not None:      # กรอบที่ 2, 3 ในช่องสินค้า (KMGY 2026-12-11 หน้า 12) — นับด้วย
                bd.append(t)
    rec['marks'] = ' '.join(marks)
    rec['desc'] = ' '.join(desc)
    # SWDN 2026-11-27 หน้า 9: ลูกค้าตีกรอบ "บางส่วนของบรรทัด" (ครึ่งบรรทัด + บรรทัดถัดไป) — บรรทัดแรกไม่อยู่ใน
    # กรอบทั้งบรรทัด จึงอ่านทีละคำ: คำที่จุดกลางอยู่ในกรอบแดงซึ่งทับบรรทัด DESC / MARKS
    if words and boxes:
        def _w_in(lo, hi, lns):
            bxs = [b for b in boxes if any(b.y0 - 2 <= l['y'] + 4 <= b.y1 + 2 and b.x0 < l['x1'] and l['x'] < b.x1
                                           for l in lns)]
            # คำต้องอยู่บนบรรทัด DESC/MARKS นั้นเอง (บรรทัด DESC ยาวเลยคอลัมน์ G.W. ได้ — KUS p.8) 2026-11-30
            on_line = lambda w: any(l['x'] - 2 <= (w[0] + w[2]) / 2 <= l['x1'] + 2 and abs((w[1] + w[3]) / 2 - l['y'] - 4) < 6
                                    for l in lns)
            out = [w for w in words if lo <= (w[0] + w[2]) / 2 and on_line(w) and y_sl + 3 < (w[1] + w[3]) / 2 < y_t
                   and any(b.x0 - 1 <= (w[0] + w[2]) / 2 <= b.x1 + 1 and b.y0 - 1 <= (w[1] + w[3]) / 2 <= b.y1 + 1
                           for b in bxs)]
            # VN 2026-11-30 หน้า 18: กรอบครอบแค่ 'BRAND' ของคำ 'BRAND/25KG/PR' — จุดกลางคำอยู่นอกกรอบ → ตัดคำตามตำแหน่ง
            # ตัวอักษร (ประมาณเท่ากันทุกตัว) เอาเฉพาะส่วนในกรอบ แล้วตัดที่ตัวคั่น ('/', '-', ',')
            for w in words:
                if w in out or not (lo <= (w[0] + w[2]) / 2 and on_line(w) and y_sl + 3 < (w[1] + w[3]) / 2 < y_t):
                    continue
                n = len(w[4])
                cw = (w[2] - w[0]) / max(n, 1)
                for b in bxs:
                    if not (b.y0 - 1 <= (w[1] + w[3]) / 2 <= b.y1 + 1):
                        continue
                    ins = [i for i in range(n) if b.x0 - 1 <= w[0] + cw * (i + 0.5) <= b.x1 + 1]
                    if len(ins) < 2:
                        continue
                    part = w[4][ins[0]:ins[-1] + 1]
                    SEP = '/-,;'
                    if len(ins) >= 0.7 * n:              # คำเกือบทั้งคำอยู่ในกรอบ (ตำแหน่งตัวอักษรเป็นค่าประมาณ — OCR)
                        out.append(w)
                        break
                    if ins[-1] < n - 1 and w[4][ins[-1] + 1] not in SEP:     # ตัดกลางคำท้าย → ถอยไปตัวคั่นสุดท้าย
                        k = max(part.rfind(c) for c in SEP)
                        part = part[:k] if k > 0 else ''
                    if ins[0] > 0 and w[4][ins[0] - 1] not in SEP:           # ตัดกลางคำหน้า → เริ่มหลังตัวคั่นแรก
                        ks = [part.find(c) for c in SEP if part.find(c) >= 0]
                        part = part[min(ks) + 1:] if ks else ''
                    part = part.strip(SEP + ' ')
                    if len(re.sub(r'[^A-Za-z0-9]', '', part)) >= 2:
                        out.append((w[0] + cw * ins[0], w[1], w[0] + cw * (ins[-1] + 1), w[3], part))
                    break
            return [w[4] for w in sorted(out, key=lambda w: (round(w[1] / 3), w[0]))]
        dl = [l for l in cargo if x_sl - 10 <= l['x'] < x_gw and l['t'] in desc]
        ml = [l for l in cargo if l['x'] < x_sl - 10 and l['t'] in marks]
        if not bd and dl:
            bd = _w_in(x_sl - 10, x_gw, dl)
        if not bm and ml:
            bm = _w_in(0, x_sl - 10, ml)
    # กฎผู้ใช้ (2026-11-25): ลูกค้าตีกรอบสีแดงที่ MARKS/DESC = ตรวจเฉพาะข้อความในกรอบ (SAWASDEE MIMOSA 2611S หน้า 138)
    if bd:
        rec['desc_boxed'], rec['desc_boxed_full'] = ' '.join(bd), rec['desc']
    if bm:
        rec['marks_boxed'], rec['marks_boxed_full'] = ' '.join(bm), rec['marks']
    # กฎผู้ใช้ (2026-11-27, SWDN 1100797): กรอบแดงครอบช่องตัวเลข (จำนวน / G.W. / MEAS.) = ลูกค้าแจ้งเฉพาะช่องในกรอบ —
    # ช่องตัวเลขที่ไม่อยู่ในกรอบ "ไม่ได้ใส่ข้อมูลนั้น" → ไม่ตรวจ (ตีกรอบแค่ Gross weight → MEAS. ไม่ตรวจ)
    # (2026-11-27 SWDN 1002637: ป้ายสี / ขีดเส้นใต้ นับเหมือนกรอบ และทับแค่บางส่วนของบรรทัดก็นับ — '1 FLEXIBAG,')
    # VN 2026-11-30 หน้า 6: ขอบขวากรอบ G.W. (x 508.7) แตะต้นตัวเลข MEAS. (x 508) — ต้องทับจริง ≥ 30% ของความกว้างบรรทัด
    _ovl = lambda l: any(b.x0 - 2 < l['x1'] and l['x'] < b.x1 + 2 and b.y0 - 3 <= l['y'] + 4 <= b.y1 + 3
                         and min(l['x1'], b.x1) - max(l['x'], b.x0) >= 0.3 * max(l['x1'] - l['x'], 1)
                         for b in boxes or [])
    _num = {'pkgs': pkl, 'gw': kgs, 'meas': cbm}
    if cbm is not None and cbm is kgs:
        # OCR อ่าน G.W. กับ MEAS. เป็นบรรทัดเดียว ('16,632.000 KGS 58.0000 CBM' — VN หน้า 19) → แบ่งบรรทัดตามตำแหน่งตัวอักษร
        _t = kgs['t']
        _mm = re.search(r'KGS?\W*([\d,]+\.?\d*)', _t)
        if _mm:
            _xs = kgs['x'] + (kgs['x1'] - kgs['x']) * _mm.start(1) / max(len(_t), 1)
            _num['gw'] = dict(kgs, x1=_xs - 2)
            _num['meas'] = dict(kgs, x=_xs)
    _in = {k for k, l in _num.items() if l is not None and (box_of(l) or _ovl(l))}
    cargo_marked = bool(_in or bd or bm)
    if cargo_marked:
        rec['cargo_marked'] = True
        rec['skip_fields'] = [k for k in _num if k not in _in and rec.get(k) is not None]
    # ผู้ใช้ 2026-11-27: "MARKS อยู่นอกกรอบ / ไม่ขีดเส้นใต้ / ไม่ป้ายสี ถือว่าลูกค้าไม่ได้แจ้ง ขึ้นเตือนด้วย" — ลูกค้าทำ
    # เครื่องหมายในช่องสินค้าแล้วแต่ไม่ได้ทำที่ MARKS → MARKS ไม่ได้แจ้ง (MF ต้องไม่มี MARKS)
    if cargo_marked and marks and not bm:
        rec['marks_unmarked'] = rec['marks']
    if rec['pkgs'] and not rec['pkgtype']:   # ชนิดหีบห่ออยู่ในรายละเอียด: '920 PACKAGES = 920 BASKETS'
        mp = re.search(rf"\b{rec['pkgs']}\s+([A-Z()]+)", rec['desc'], re.I)
        if mp and PKG_WORD_RE.match(mp.group(1)):
            rec['pkgtype'] = mp.group(1).upper()
    rec['cont'] = ';'.join(conts_in(*[l['t'] for l in cargo if l['x'] < x_sl - 10 and cont_line(l['t'])],
                                    *[a['t'] for a in annots]))

    # STATUS ที่ลูกค้าพิมพ์เพิ่ม (ทั้งข้อความแบนราบบนหน้า และ FreeText annotation)
    for l in body:
        if (l['y'] >= y_t - 1 or l['y'] <= y_sl + 3) and is_status_line(l['t']) and l['t'] != 'CY/CY':
            typed.append(l['t'])
        # VN 2026-11-30: 'CY/CY' ที่ฟอร์มพิมพ์ไว้ช่อง Collect — ลูกค้าตีกรอบ/ป้ายสี = ลูกค้าแจ้ง STATUS นี้
        elif re.fullmatch(r'(?:CY|CFS|FCL|LCL)\s*/\s*(?:CY|CFS|FCL|LCL)', l['t'].strip(), re.I) \
                and (box_of(l) is not None or _ovl0(l) or (not gap_cut and y_sl + 10 < l['y'] < y_t - 25)) \
                and l['t'].strip() not in typed:      # หรือพิมพ์ไว้กลางช่องสินค้า ไม่ใช่ CY/CY ของฟอร์มที่แถว Total (PGPO หน้า 22)
            typed.append(l['t'].strip())
    labelled = _apply_labelled_annots(rec, annots, lc, ln)
    for a in annots:
        if a['t'] in labelled:
            continue
        # FreeText สั้น ๆ ที่ลงท้ายด้วย CY / LCL / FCL ('CY', 'ตามหน้า BL  CY') = STATUS ที่ลูกค้าแจ้ง (SWDN 2026-11-27)
        # 'CY-BKK' = STATUS CY + ท่าที่รับตู้ (2026-12-30)
        typed += [m.group(1) for p in a['lines'] for m in [re.fullmatch(r'\W*(CY|CFS|FCL|LCL)\s*[-/]\s*(?:BKK|LCB|LCH|PAT)\W*', p.strip(), re.I)] if m]
        typed += [p for p in a['lines'] if is_status_line(p)
                  or (len(p.strip()) <= 30 and re.search(r'(?:^|[\s*])(?:CY(?:[/-]CY)?|FCL|LCL)[\s*]*$', p, re.I))]
        rec['dg'] = rec['dg'] or be.find_dg(a['t'])
        rec['reefer'] = rec['reefer'] or find_reefer(a['t'])
        if be.TRANSIT_RE.search(a['t']):
            rec['transit_raw'] = a['t']
    rec['status_raw'] = rec['status_raw'] or clean_status(typed)
    return {rec['bl']: finish(rec)}


def _apply_labelled_annots(rec, annots, lc, ln):
    """FreeText ที่ลูกค้าพิมพ์ทับ: ช่อง Consignee (แก้ชื่อผู้รับ) หรือข้อความมีป้าย 'QUANTITY PACKAGE:' ฯลฯ"""
    used = set()
    LBL = [('pkgs', r'(?:QUANTITY\s*PACKAGE|NO\.?\s*OF\s*PKGS?|PACKAGES?)'), ('desc', r'(?:CARGO\s*DESCRIPTION|DESCRIPTION)'),
           ('marks', r'MARKS?\s*&\s*NOS?\.?'), ('gw', r'GROSS\s*WEIGHT'), ('meas', r'(?:MEAS(?:UREMENT)?|CBM)'),
           ('status', r'STATUS')]
    for a in annots:
        hits = {}
        free = []
        more, last = [], None             # บรรทัดต่อของ 'Description: …' ที่ลูกค้าพิมพ์ (2026-12-25)
        for p in a['lines']:
            if last == 'desc' and not re.search(r'[\u0E00-\u0E7F]|^[A-Za-z .&/]+[:=]', p) and not is_status_line(p) \
                    and not CONT2_RE.search(p.upper()):
                more.append(p.strip())
            for k, pat in LBL:
                m = re.match(rf'^{pat}\s*[:=]\s*(.*)$', p, re.I)
                if m:
                    hits[k] = m.group(1).strip()
                    last = k
                    break
            else:
                free.append(p)
        in_cons_box = lc is not None and ln is not None and lc['y'] - 10 <= a['rect'].y0 < ln['y'] - 2
        if hits or in_cons_box:
            used.add(a['t'])
            # ชื่อผู้รับ = บรรทัดแรกที่ไม่มีป้าย เฉพาะเมื่อพิมพ์ทับช่อง Consignee หรือเป็นใบแก้ไขหลายช่อง (≥2 ป้าย)
            # 'ชื่อ-ที่อยู่ลูกค้าแก้ไขเป็น' + ชื่อหลายบรรทัด (CHBA หน้า 16) → ข้ามบรรทัดภาษาไทย ต่อชื่อที่เหลือ
            fr = [q for q in free if not re.search(r'[\u0E00-\u0E7F]', q)] if in_cons_box else free
            if fr and (in_cons_box or len(hits) >= 2) and not CONT2_RE.search(fr[0].upper()):
                rec['cons'] = company_name(fr) if in_cons_box and len(fr) > 1 else fr[0]
            if 'pkgs' in hits:
                rec['pkgs'], rec['pkgtype'] = split_pkg(hits['pkgs'])
            if hits.get('desc') and (more or rec.get('desc_boxed')):
                # ลูกค้าพิมพ์รายละเอียดเอง = สิ่งที่ลูกค้า ENTER (แทนข้อความในกรอบแดง) ; ข้อความเต็มของ B/L เก็บไว้หา DG
                rec['desc_boxed'], rec['desc_boxed_full'] = ' '.join([hits.pop('desc')] + more), rec['desc']
                rec['cons_note'] = (rec['cons_note'] + ' ; ' if rec.get('cons_note') else '') + \
                    'DESC. ใช้ข้อความ "Description:" ที่ลูกค้าพิมพ์บนใบ'
            for k in ('desc', 'marks'):
                if k in hits:
                    rec[k] = hits[k]
            if 'gw' in hits:
                rec['gw'] = be.num(hits['gw'])
            if 'meas' in hits:
                rec['meas'] = be.num(hits['meas'])
            if 'status' in hits:
                rec['status_raw'] = clean_status([hits['status']])
    return used


_TYPED_LBL = [('cons', r'(?:CONSIGNEE|CNEE)'), ('pkgs', r'(?:QUANTITY(?:\s*PACKAGE)?|NO\.?\s*OF\s*PKGS?|PACKAGES?)'),
              ('marks', r'(?:SHIPPING\s*)?MARKS?(?:\s*&\s*NOS?\.?)?'), ('desc', r'(?:CARGO\s*)?DESCRIPTION(?:\s*OF\s*GOODS)?'),
              ('gw', r'(?:GROSS\s*WEIGHT|G\.?W\.?)'), ('meas', r'(?:MEASUREMENT|MEAS\.?|CBM)'), ('status_raw', r'STATUS')]


def typed_sheet(annots):
    """FreeText ก้อนเดียวที่ลูกค้าพิมพ์ครบหลายช่องแบบ 'ป้าย: ค่า' ทับใบ B/L ('QUANTITY: … / CONSIGNEE: … / MARKS: …' ≥ 4 ป้าย)
       = สิ่งที่ลูกค้า ENTER จริง ใช้แทนค่าบน B/L (2026-12-25)"""
    for a in annots:
        v = {}
        for p in a['lines']:
            for k, pat in _TYPED_LBL:
                m = re.match(rf'^{pat}\s*[:=]\s*(\S.*)$', p.strip(), re.I)
                if m:
                    v.setdefault(k, m.group(1).strip())
                    break
        if len(v) >= 4:
            if 'pkgs' in v:
                v['pkgs'], v['pkgtype'] = split_pkg(v['pkgs'])
            for k in ('gw', 'meas'):
                if k in v:
                    v[k] = be.num(re.sub(r'[^\d.,]', '', v[k]))
            if 'status_raw' in v:
                v['status_raw'] = clean_status([v['status_raw']])
            return {k: x for k, x in v.items() if x not in (None, '')}
    return {}


def _ocr_letter_table(ol, bl, page):
    """จดหมายแก้ MANIFEST ที่เป็นภาพสแกน: ป้ายซ้าย–ค่าขวา ('CONSIGNEE :' …) แล้วตาราง SHIPPING MARK | QUANTITY | DESCRIPTION
       (SIMBA 2026-12-27) — คืนเฉพาะช่องที่อ่านได้; STATUS ภาษาไทยที่ OCR อ่านไม่ได้คืนแค่ป้าย (ให้ตรวจด้วยตา)"""
    ls = sorted(ol, key=lambda l: (l['y'], l['x']))
    hm = next((l for l in ls if re.match(r'^\W*SHIPPING\W?MARKS?\W*$', l['t'], re.I)), None)
    hd = hm and next((l for l in ls if abs(l['y'] - hm['y']) < 7 and l['x'] > hm['x1'] + 60 and re.match(r'^\W*DESCRIPT', l['t'], re.I)), None)
    if not hd:
        return {}
    val = lambda pat: next((v['t'].strip(' :•.') for l in ls if l['y'] < hm['y'] and re.match(pat, l['t'], re.I)
                            for v in sorted((x for x in ls if abs(x['y'] - l['y']) < 4 and x['x'] > l['x1']), key=lambda x: x['x'])), '')
    end = min([l['y'] for l in ls if l['y'] > hd['y'] + 8 and re.match(r'^\W*(THANK|YOURS)', l['t'], re.I)] or [1e9])
    body = [l for l in ls if hm['y'] + 8 < l['y'] < end]
    r = {'cons': val(r'^\W*CONSIGNEE\W*$'),
         'marks': ' '.join(l['t'] for l in body if l['x'] < hm['x1'] + 40 and l['x1'] < hd['x']),
         'desc': ' '.join(l['t'] for l in body if l['x'] > hd['x'] - 15)}
    st = next((l for l in ls if l['y'] < hm['y'] and re.match(r'^\W*STATUS\W*$', l['t'], re.I)), None)
    if st:
        v = val(r'^\W*STATUS\W*$')
        r['status_raw'] = v if re.search(r'\b(?:CY|CFS|LCL|FCL)\b', v, re.I) else 'STATUS:'
    return {k: v for k, v in r.items() if v}


def _ocr_callout_cons(ol, boxes):
    """ชื่อผู้รับที่ลูกค้าพิมพ์ในกล่องสีข้างช่อง Consignee (ขีดฆ่าชื่อเดิม แล้วกล่องถูกรวมเป็นภาพ) — 2026-12-27"""
    cl = next((l for l in ol if l['x'] < 90 and nospace(l['t']).upper() == 'CONSIGNEE'), None)
    nt = cl and next((l for l in ol if l['x'] < 90 and l['y'] > cl['y'] and re.match(r'^Notify', l['t'], re.I)), None)
    if not nt:
        return ''
    for a in sorted(ol, key=lambda l: l['x']):
        if a['x'] < 200 or not cl['y'] - 40 < a['y'] < nt['y'] or not any(
                b.x0 < a['x'] and b.y0 - 2 <= a['y'] + 4 <= b.y1 + 2 and b.width > 150 for b in boxes):
            continue
        row = sorted((l for l in ol if abs(l['y'] - a['y']) < 2 and l['x'] >= a['x']), key=lambda l: l['x'])
        t = ' '.join(l['t'] for l in row)
        if re.search(r'\bL\s*T\s*D\b', t, re.I) and len(t) > 15 and not re.search(r'HEUNG|LINE CO', t, re.I):
            return re.sub(r'\s+([.,])', r'\1', t).strip()
    return ''


def _rider_boxed(ls, boxes, an):
    """บรรทัดรายละเอียดในหน้า RIDER ที่อยู่ในกรอบแดงของลูกค้า (HAHM VN 2026-12-11 หน้า 34: 4 กรอบรอบบรรทัดชื่อสินค้า)
       = ตรวจเฉพาะข้อความในกรอบ แบบเดียวกับกรอบแดงในช่องรายละเอียดของ B/L"""
    _di = next((l for l in ls if 'DESCRIPTIONINFORMATION' in nospace(l['t'])), None)
    # กรอบของช่อง MARKS ที่ขอบขวาเลยเข้าช่อง DESC ไม่ใช่กรอบของ DESC
    return ' '.join(l['t'].strip() for l in sorted(ls, key=lambda l: (l['y'], l['x']))
                    if _di and l['y'] > _di['y'] + 3 and not in_annot(l, an) and l['x'] > _di['x'] - 20
                    and any(b.y0 - 2 <= l['y'] + 4 <= b.y1 + 2 and b.x0 - 2 < l['x1'] and l['x'] < b.x1 + 2
                            and min(l['x1'], b.x1) - max(l['x'], b.x0) >= 0.5 * max(l['x1'] - l['x'], 1)
                            # ขอบกรอบที่พาดกลางตัวอักษรบรรทัดถัดไป (บรรทัดขนาดบรรจุใต้กรอบ) = ไม่ได้อยู่ในกรอบ
                            and not any(l['y'] + 2 < e < l['y'] + 9.5 for e in (b.y0, b.y1))
                            for b in boxes))


def parse_rider(lines, page):
    """ATTACHED RIDER ของ B/L: คืน (bl, marks, typed status lines, desc)
       desc = รายละเอียดใต้ '<< Description Information >>' (แทน 'AS PER ATTACHED DESCRIPTIONS' ของ B/L)"""
    bl = next((nospace(l['t']) for l in lines if BL_TXT_RE.fullmatch(nospace(l['t']))), '') \
        or next((m.group(0) for l in lines for m in [re.search(r'HASL[A-Z0-9]{8,14}', nospace(l['t']))]
                 if m and nospace(l['t']).startswith('B/LNO')), '')       # 'B/L NO :HASLS2…' ในบรรทัดเดียว
    # 'Mark Information' — สแกนอ่านเป็น 'Mank Informati-on'
    mi = next((l for l in lines if re.search(r'MA.KINFORMATI', nospace(l['t']))), None)
    di = next((l for l in lines if 'DESCRIPTIONINFORMATION' in nospace(l['t'])), None)
    marks, typed, desc = [], [], []
    stop = None
    # ช่อง MARKS จบก่อนช่อง DESCRIPTION (ใบที่ช่อง DESC เริ่ม x≈235 เคยไหลเข้า MARKS — 2026-12-27)
    mx = 250
    if mi and di and mi is not di:
        dl = [l['x'] for l in lines if l['y'] > di['y'] + 3 and l['x'] > di['x'] - 20]
        if dl and di['x'] - mi['x'] > 60:
            mx = min(mx, min(dl) - 3)
    for l in sorted(lines, key=lambda l: (l['y'], l['x'])):
        if is_status_line(l['t']):
            typed.append(l['t'])
            continue
        if mi and l['y'] > mi['y'] + 3 and l['x'] < mx:
            marks.append(l['t'])
        if di and l['y'] > di['y'] + 3 and l['x'] > di['x'] - 20 and stop is None:
            # KUS 2026-11-30: '** 09-…' / '*** EMAIL : …' ใต้รายละเอียดเป็นส่วนหนึ่งของ DESC ใน MF ด้วย — ไม่หยุดที่ '*'
            # (ENTER ยาวกว่า MF ได้ตามกฎ "MF เป็นส่วนหนึ่งของ B/L") ; หยุดเฉพาะป้ายผู้ติดต่อ / ALSO NOTIFY / TAX CODE
            if re.match(r'^(CONTACT|ALSO\s+NOTIFY|TAX\s+CODE)', l['t'], re.I):
                stop = l['y']
            else:
                desc.append(l['t'])
    return bl, ' '.join(marks), typed, ' '.join(desc)


# ═══════════════ ใบ MARK&NO. / NO. OF PKGS / DESCRIPTION OF GOODS (2 B/L ต่อหน้า) ═══════════════
def parse_markno(lines, page):
    out = {}
    lbls = sorted((l for l in lines if nospace(l['t']) == 'B/LNO.:'), key=lambda l: l['y'])
    hdr = next((l for l in lines if nospace(l['t']) == 'MARK&NO.'), None)
    prev_y = (hdr['y'] + 5) if hdr else 0
    for lb in lbls:
        val = next((l for l in lines if abs(l['y'] - lb['y']) < 3 and l['x'] > lb['x'] + 20
                    and BL_TXT_RE.fullmatch(nospace(l['t']))), None)
        if not val:
            continue
        rec = blank(nospace(val['t']), page)
        blk = [l for l in lines if prev_y < l['y'] <= lb['y'] + 3]
        prev_y = lb['y'] + 3
        cl = next((l for l in blk if nospace(l['t']) == 'CNTR:'), None)
        y_cntr = cl['y'] if cl else lb['y'] - 20
        skip_y = [y_cntr, lb['y']]
        marks, desc, mid = [], [], []
        for l in sorted(blk, key=lambda l: (l['y'], l['x'])):
            t = l['t']
            if t.startswith('G.W.'):
                rec['gw'] = be.num(t)
            elif t.startswith('MEAS.'):
                rec['meas'] = be.num(t)
            elif any(abs(l['y'] - y) < 3 for y in skip_y) and l['x'] < 200:
                if abs(l['y'] - y_cntr) < 3:
                    rec['cont'] = ';'.join(conts_in(t)) or rec['cont']
            elif l['x'] < 200:
                marks.append(t)
            elif l['x'] < 340:
                mid.append(l)
            elif l['y'] < y_cntr:
                desc.append(t)
        cnt_l = next((l for l in mid if re.fullmatch(r'[\d,]+', l['t'])), None)
        if cnt_l:
            rec['pkgs'] = int(cnt_l['t'].replace(',', ''))
            pt = next((l for l in mid if l is not cnt_l and l['y'] < cnt_l['y'] + 30 and not re.fullmatch(r'[\d,]+', l['t'])), None)
            rec['pkgtype'] = pt['t'] if pt else ''
            rec['cons'] = ' '.join(l['t'] for l in mid if l is not cnt_l and l is not pt and l['y'] < y_cntr)
        rec['marks'] = ' '.join(marks)
        rec['desc'] = ' '.join(desc)
        out[rec['bl']] = finish(rec)
    return out


# ═══════════════ ตาราง AMENDMENT (Cargoport / ASIA ATLANTIC / INITIAL / Handle ฯลฯ) ═══════════════
def _status_value(lines, l):
    m = re.match(r'^[\s*]*STATUS\s*[:=]?\s*(.*)$', l['t'], re.I)
    v = (m.group(1) if m else l['t']).strip(' :')
    if not v:
        v = ' '.join(o['t'] for o in sorted(lines, key=lambda o: o['x'])
                     if o is not l and abs(o['y'] - l['y']) < 3 and o['x'] > l['x'] and o['t'].strip(' :'))
    return clean_status([v])


def parse_table_page(lines, annots, page):
    """คืน (rows:dict[bl->rec], page_status, page_conts)"""
    hdr = next(l for l in lines if l['t'].upper() == 'CONSIGNEE')
    hy = hdr['y']
    H = [l for l in lines if abs(l['y'] - hy) < 6]
    col = {}
    for l in H:
        u = l['t'].upper()
        if u.startswith('MARKS') or u.startswith('MARK &'):        # 'MARK & NUMBER' (BUGATTI)
            col['MARKS'] = l['x']
        elif u.startswith('QUANTITY'):
            col['QTY'] = l['x']
        elif u.startswith('DESCRIPTION'):
            col['DESC'] = l['x']
        elif u == 'CONSIGNEE':
            col['CONS'] = l['x']
        elif u.startswith('GROSS WEIGHT') or u.startswith('WEIGHT/VOLUME') or u == 'G.W.':
            col['GW'] = l['x']
        elif u.startswith('HB/L'):
            col['HBL'] = l['x']
        elif re.match(r'B\s*/\s*L\s+NO', u):
            # คอลัมน์ B/L อยู่ขวาของ CONSIGNEE (ORIENT STAR: CONSIGNEE | B/L NO. | MARK & NUMBERS … — KMBK หน้า 15)
            col['BL'] = l['x']
    if 'BL' in col and not ('CONS' in col and col['CONS'] < col['BL']):
        col.pop('BL')                   # B/L ซ้ายสุด = คอลัมน์ตั้งต้นเดิม
    bounds = sorted((x - 45, k) for k, x in col.items())

    def col_of(x):
        name = 'BL'
        for left, k in bounds:
            if x >= left:
                name = k
        return name

    tot = [l['y'] for l in lines if l['y'] > hy + 5 and (l['t'].upper() == 'TOTAL' or l['t'].upper().startswith('TOTAL ')
                                                       or l['t'].upper().startswith('CREATED BY'))]   # SHIP MASTER ท้ายตาราง
    # ('Page 1 of 1' ที่หัวกระดาษเหนือตาราง ไม่ใช่ท้ายตาราง — BUGATTI)
    pg_end = [l['y'] for l in lines if (re.match(r'^Page \d+ of \d+', l['t']) or l['t'].startswith('[FM-')) and l['y'] > hy]
    end_y = min(tot + pg_end + [1e9])

    anchors = []
    used = set()
    for l in sorted(lines, key=lambda l: l['y']):
        if l['y'] > hy + 5 and l['y'] < end_y and col_of(l['x']) == 'BL' and re.match(r'^HASL[A-Z0-9]+$', l['t']):
            bl = l['t']
            # ส่วนท้ายเลข B/L ที่ตัดขึ้นบรรทัดใหม่: '…104' + '9' หรือ 'HASLC0000000' + '2029A' (B/L ยังไม่ครบ 16 ตัว)
            suf = next((o for o in lines if o is not l and abs(o['x'] - l['x']) < 5 and 3 < o['y'] - l['y'] < 16
                        and (re.fullmatch(r'[A-Z0-9]{1,2}', o['t'])
                             or (len(bl) < 16 and re.fullmatch(r'\d[0-9]{0,5}[A-Z]?', o['t'])))), None)
            if suf:
                bl += suf['t']
                used.add(id(suf))
            used.add(id(l))
            anchors.append((l['y'], bl))
    rows = {}
    for i, (ay, bl) in enumerate(anchors):
        ny = anchors[i + 1][0] if i + 1 < len(anchors) else end_y
        rl = [l for l in lines if ay - 4 <= l['y'] < ny - 4 and id(l) not in used]
        rec = blank(bl, page)
        parts = {k: [] for k in ('BL', 'MARKS', 'QTY', 'DESC', 'CONS', 'GW', 'HBL')}
        st = []
        ann_ct = []
        for l in sorted(rl, key=lambda l: (l['y'], l['x'])):
            c = col_of(l['x'])
            # เลขตู้ / '40hq' ที่ลูกค้าพิมพ์สีแดงทับใต้ตาราง (ORIENT STAR — HAHM 2026-12-11 หน้า 3) ไม่ใช่ DESC
            if in_annot(l, annots) and (CONT2_RE.fullmatch(l['t'].strip()) or re.fullmatch(
                    r"(?:\d+\s*X\s*)?\d{2}\s*'?\s*(?:HQ|HC|GP|DC|DV|RF|RH|OT|FR)", l['t'].strip(), re.I)):
                ann_ct.append(l['t'])
                continue
            if re.match(r'^\s*STATUS\b', l['t'], re.I):
                st.append(_status_value(rl, l))
                continue
            # SHIP MASTER พิมพ์คำสั่งไว้ท้ายช่อง DESCRIPTION: '***ลากตู้***' / '1X20'DC' / 'CY/CY'
            # คำสั่งภาษาไทยล้วน ('ลากตู้' ใต้ช่อง MARK — ORIENT STAR KMBK หน้า 15) อยู่คอลัมน์ไหนก็เป็น STATUS
            if (c in ('DESC', 'QTY') or re.fullmatch(r'[฀-๿\s*"]+', l['t'].strip())) and (is_status_line(l['t']) or re.fullmatch(r"\d+\s*X\s*\d{2}'?\s*[A-Z]{0,4}|(?:CY|CFS)\s*/\s*(?:CY|CFS)",
                                                                       l['t'].strip(), re.I)):
                if is_status_line(l['t']) or '/' in l['t']:
                    st.append(clean_status([l['t'].strip('* ')]))
                continue
            parts[c].append(l['t'])
        # รายละเอียดสินค้าชิดซ้ายเกินเส้นแบ่งเข้าไปในคอลัมน์ QUANTITY (LEO GLOBAL: DESCRIPTION หัว x405 แต่ข้อมูล x357)
        # → ในคอลัมน์ QUANTITY เก็บเฉพาะตัวเลข/ชนิดหีบห่อ ที่เหลือย้ายไป DESC ตามลำดับ
        if parts['QTY']:
            keep = [t for t in parts['QTY'] if re.fullmatch(r'\d[\d,]*', t.strip()) or PKG_WORD_RE.fullmatch(t.strip())
                    or re.fullmatch(r'(?:WOODEN\s+)?[A-Z]+\(S\)', t.strip())
                    or (split_pkg(t)[0] and PKG_WORD_RE.match(split_pkg(t)[1] or '') and len(t.split()) <= 3)]
            if any(re.search(r'\d\s+[A-Z]', t) for t in keep):     # มี '1,234 CTNS' แล้ว → เลขล้วนยาว ('12345678') = HS CODE ใน DESC
                keep = [t for t in keep if not re.fullmatch(r'\d{6,10}', t.strip())]
            if keep and len(keep) < len(parts['QTY']):
                parts['DESC'] = [t for t in parts['QTY'] if t not in keep] + parts['DESC']
                parts['QTY'] = keep
        rec['marks'] = ' '.join(parts['MARKS'])
        rec['desc'] = ' '.join(parts['DESC'])
        rec['cons'] = ' '.join(parts['CONS'])
        rec['pkgs'], rec['pkgtype'] = split_pkg(' '.join(parts['QTY']))
        gwt = ' '.join(parts['GW'])
        mg = re.search(r'G\.?\s*W\.?\s*([\d,]+\.?\d*)', gwt) or re.search(r'([\d,]+\.\d+)\s*KGS', gwt)
        mm = re.search(r'([\d,]+\.?\d*)\s*(?:M3|CBM)', gwt)
        mm_v = None
        if not mm:   # '25.0000' / 'M3' แยกบรรทัด
            nums = [x for x in re.findall(r'[\d,]+\.\d+', gwt)]
            mm_v = be.num(nums[1]) if len(nums) > 1 else None
        rec['gw'] = be.num(mg.group(1)) if mg else None
        rec['meas'] = be.num(mm.group(1)) if mm else mm_v
        # UNION WORLD: เลขตู้อยู่ในคอลัมน์ HB/L ใต้เลข HB/L (คั่นด้วย , และอาจขึ้นบรรทัดกลางเลข)
        toks = [t for t in re.split(r'[,\s]+', ' '.join(parts['HBL'])) if t]
        hbl_conts = []
        for i, t in enumerate(toks):
            if CONT2_RE.fullmatch(t):
                hbl_conts.append(t)
            elif i + 1 < len(toks) and re.fullmatch(r'[A-Z]{3}[UJZ]?\d{0,6}', t) and CONT2_RE.fullmatch(t + toks[i + 1]):
                hbl_conts.append(t + toks[i + 1])
        rec['cont'] = ';'.join(conts_in(*parts['BL'], *parts['MARKS'], *parts['DESC'], ' '.join(hbl_conts), *ann_ct))
        rec['status_raw'] = ' '.join(st)
        rows[bl] = rec
    page_status = [_status_value(lines, l) for l in lines
                   if re.match(r'^[\s*]*STATUS\b', l['t'], re.I) and not any(ay - 4 <= l['y'] < end_y for ay, _ in anchors[:1])]
    # คำไทยล้วน ('ลากตู้') ที่พิมพ์ใต้ตาราง นอกแถวของ B/L (Unique Freight Services — HAHM VN 2026-12-11 หน้า 54)
    page_status += [clean_status([l['t'].strip(' *"')]) for l in lines if l['y'] > end_y
                    and re.fullmatch(r'[\u0E00-\u0E7F\s*"]+', l['t'].strip()) and is_status_line(l['t'])]
    page_conts = conts_in(*[l['t'] for l in lines if l['y'] < hy], *[a['t'] for a in annots])
    for a in annots:
        if is_status_line(a['t']):
            page_status.append(clean_status([a['t']]))
    return rows, [s for s in page_status if s], page_conts


# ═══════════════ จดหมายแก้ไขแบบข้อความอิสระ ═══════════════
_LETTER_STOP = re.compile(r'^(CONSIGNEE|CNEE|CONTAINER|CONT\.?\s*NO|\(?TOTAL|-{5,}|WE |YOUR|THANK|STATUS|REMARK|'
                          r'NOTIFY|PLACE OF|VESSEL|จ่าย|AS THE SHIPMENT TERM|D\s*/\s*O\s*NO)', re.I)   # '(TOTAL : …' WISMA, 'AS THE SHIPMENT TERM' Masterwork
_L_CONS = r'(?:CONSIGNEE\s*NAME|CONSIGNEE|CNEE)'
_L_CONT = r'(?:CONTAINER\s*NO\.?|CONT(?:R)?\.?\s*(?:NO\.?)?)'
_L_PKG = r'(?:PACKAGES?|NO\.\s*OF\s*PCS|QUANTITY\s*PACKAGE|NO\.?\s*OF\s*P[’\']?\s*KGS?|QUANTITY(?=\s*[:\d]|\s*$))'   # 'NO OF P’KGS: 80 DRUM(S)', 'Quantity : 1105 CARTONS'
_L_GW = r'(?:WEIGHT\s*&\s*CBM|GROSS\s*(?:WEIGHT|WT\.?)|G\.\s*W\.?)'
_L_MEAS = r'(?:GROSS\s*CBM|CBM\.?|MEASUREMENT|MEAS\.?)'
_L_MARKS = r'(?:MARKS?\s*(?:AND|&)\s*(?:NUMBERS?|NOS?\.?|NO\.?)|SHIPPING\s*MARKS?)'
_L_DESC = r'(?:CARGO\s*DESCRIPTION|DESCRIPTION(?:\s*OF\s*GOODS)?)'


def _label_value(lines, pat):
    for l in sorted(lines, key=lambda l: l['y']):
        m = re.match(rf'^{pat}\s*[:=]?\s*(.*)$', l['t'], re.I)
        if not m:
            continue
        v = m.group(1).strip(' :=')
        if not v:
            # ค่าทางขวาแถวเดียวกัน — ต้องอยู่ใกล้ป้าย ('CONSIGNEE:' x55 กับ 'QUANTITY 38 CASES' x303 คนละช่อง — ชื่อผู้รับอยู่บรรทัดล่าง)
            right = sorted((o for o in lines if o is not l and abs(o['y'] - l['y']) < 6 and o['x'] > l['x']
                            and o['x'] - l.get('x1', l['x']) < 100), key=lambda o: o['x'])
            v = ' '.join(o['t'] for o in right).strip(' :=')
        if not v:
            near = sorted((o for o in lines if o['x'] > l['x'] + 40 and o['t'].startswith(':')
                           and abs(o['y'] - l['y']) < 22), key=lambda o: abs(o['y'] - l['y']))
            if near:
                v = near[0]['t'].strip(' :=')
        if not v:
            # ค่าอยู่บรรทัดล่างชิดซ้ายเดียวกับป้าย ('DESCRIPTION OF GOODS :' / 'FRUCTOSE SYRUP' — ABC CHEMICAL)
            below = sorted((o for o in lines if 0 < o['y'] - l['y'] < 30 and abs(o['x'] - l['x']) < 6),
                           key=lambda o: o['y'])
            if not below and re.match(rf'^{_L_CONS}', l['t'], re.I):
                # 'CONSIGNEE NAME :' พิมพ์กึ่งกลาง ชื่ออยู่บรรทัดล่างแต่คนละ x (GENIUS INTERFREIGHT)
                below = sorted((o for o in lines if 0 < o['y'] - l['y'] < 25 and o['x'] < l.get('x1', l['x'] + 100)
                                and o.get('x1', o['x'] + 100) > l['x']), key=lambda o: o['y'])
            if below and not re.match(r"^[A-Z .&'/’()-]+\s*[:=]", below[0]['t']) and not _LETTER_STOP.match(below[0]['t']) \
                    and not re.search(r'GROSS\s*WEIGHT|MEASU|QUANTITY|NO\.?\s*OF\s*P', below[0]['t'], re.I):   # ไม่ใช่หัวตาราง
                v = below[0]['t'].strip(' :=')
        if v:
            return v, l
    return '', None


# ═══════════════ โปรไฟล์ฟอร์มของแต่ละเจ้า (ผู้ใช้ชี้ตำแหน่งให้ แล้วจดไว้ที่นี่ 1 รายการต่อ 1 ฟอร์ม) ═══════════════
# sig  = ข้อความที่มีเฉพาะฟอร์มของเจ้านั้น (regex บนข้อความทั้งหน้า)
# hdr  = ป้ายหัวคอลัมน์ตามที่พิมพ์บนฟอร์ม → ช่องในรายงาน (MARKS/PKG/DESC/GW/MEAS)
# stop = บรรทัดแรกใต้ตารางที่ไม่ใช่ข้อมูลสินค้าแล้ว
# แต่ละบรรทัดใต้หัวตารางลงคอลัมน์ตาม "จุดกึ่งกลาง" ของบรรทัด เทียบกับเส้นแบ่งกึ่งกลางระหว่างหัวคอลัมน์ที่ติดกัน
# (หัวคอลัมน์มักพิมพ์กึ่งกลางช่อง ส่วนข้อมูลชิดซ้าย — ใช้ x ซ้ายตรง ๆ จะตกผิดช่อง)
FORM_PROFILES = [
    # ── SAWASDEE BALTIC 2620S (SWBT, 2026-12-25) ──
    # LA ONG P LOGISTICS: ป้าย | ':' | ค่า (MB/L NO. / CNTR NO. / CONSIGNEE / STATUS) + ตาราง MARKS / NO.OF PKGS. /
    # DESCRIPTION OF GOODS / GROSS WEIGHT (CBM อยู่ใต้น้ำหนักคอลัมน์เดียวกัน)
    {'name': 'LA ONG P LOGISTICS', 'sig': r'LA\s+ONG\s+P\s+LOGISTICS', 'letter': True,
     'hdr': {'MARKS': 'MARKS', 'NO.OF PKGS.': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'GROSS WEIGHT': 'GW'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$', 'STATUS': r'^STATUS\s*:?\s*(\S.*)$'},
     'stop': r'^(YOURS|THANK|WE HEREBY)'},
    # OCEAN AIR INTERNATIONAL: STATUS พิมพ์ '** CY/CY **' ท้ายช่องรายละเอียด ; น้ำหนัก 'G.W. 1,000.000 KGS' / CBM คอลัมน์เดียว
    {'name': 'OCEAN AIR INTERNATIONAL', 'sig': r'OCEAN\s+AIR\s+INTERNATIONAL\s+CO', 'letter': True,
     'hdr': {'MARKS AND NUMBERS': 'MARKS', 'NO. OF PKGS': 'PKG', 'DESCRIPTION OF PACKAGES AND GOODS': 'DESC',
             'WEIGHT AND MEAS.': 'GW'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$', 'GW': r'G\.W\.\s*([\d,]+\.?\d*)\s*KGS?'},
     'status': r'^\*+\s*((?:CY|CFS|FCL|LCL)\s*[/-]\s*(?:CY|CFS|FCL|LCL))\s*\*+$',
     'skip': r'^\*+\s*(?:CY|CFS|FCL|LCL)\s*[/-]',
     'stop': r'^(CONTAINER NO|WE HEREBY|THANK)'},
    # ── PEGASUS PROTO 2615S (PGPO, 2026-12-22) ──
    # NAMYONG WORLDWIDE EXPRESS: กล่อง CONSIGNEE (ชื่ออยู่ใต้ป้าย) | BILL OF LADING NO. / CONTAINER STATUS 'CY---CY' / ช่อง DG
    # 'Class' 'UN' (ค่าอยู่แถวล่าง) ; ตาราง MARKS & NUMBERS / QUANTITY (จำนวน | ชนิด) / DESCRIPTION OF GOODS / GROSS WEIGHT /
    # MEASURMENT (ตัวเลขไม่มีหน่วย) — เลข B/L ไม่อยู่ในตาราง จึงอ่านเป็นจดหมาย ('letter')
    {'name': 'NAMYONG WORLDWIDE EXPRESS', 'sig': r'(?=[\s\S]*NAMYONG\s+LOGISTICS)(?=[\s\S]*MEASURMENT)', 'letter': True,
     'hdr': {'MARKS & NUMBERS': 'MARKS', 'QUANTITY': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'GROSS WEIGHT': 'GW',
             'MEASURMENT': 'MEAS'},
     'rx': {'STATUS': r'CONTAINER\s+STATUS\s+(\S.*)$'},
     'rx_ml': {'CONS': r'^CONSIGNEE\b[^\n]*\n(?:HASL\w+\n)?([^\n]+)',
               'DG': r'\bClass\s+UN\b[^\n]*\n(?:[^\n]*DG\)[^\n]*\n)?(\d[\d.]*\s+\d{4})\b'},
     'stop': r'^(AS THE SHIPMENT|MEANS THAT|WE HEREBY)'},
    # ── SAWASDEE VEGA 2615S ต้นทาง HO CHI MINH (SWVG VN, 2026-12-18) ──
    # DP WORLD จดหมาย: 'CNEE :' (ค่าสูงกว่าป้าย ~8pt) ; ตาราง Marks and Nos / DESCRIPTION OF GOODS (บรรทัดแรก = จำนวน
    # '1234 CASES') / Gross Weight / MEASUREMENT ; ใต้ตาราง 'HLHU…/seal/40HC' และ '"CY-CY"' ตัวใหญ่
    {'name': 'DP WORLD', 'sig': r'DP\s*World\s+Logistics\s+Solutions',
     'hdr': {'Marks and Nos': 'MARKS', 'DESCRIPTION OF GOODS': 'QTYDESC', 'Gross Weight': 'GW', 'MEASUREMENT': 'MEAS'},
     'row_tol': 10, 'rx': {'CONS': r'^CNEE\s*:\s*(.+)$', 'STATUS': r'^"?\s*(CY\s*-\s*CY|CFS\s*-\s*CFS|CY\s*-\s*CFS)\s*"?$'},
     'stop': r'^([A-Z]{3}[UJZ]\d{7}|"|Yours)'},
    # MTB LOGISTICS 'AMENDMENT': ป้ายซ้าย (x 52) ค่าขวา (x 300) แถวเดียวกัน — STATUS / NO. MARK & NUMBERS / QUANTITY /
    # DESCRIPTION (2 บรรทัด) / CONSIGNEE / GROSS WEIGHT / MEASUREMENT ; ไม่มีเลขตู้
    {'name': 'MTB LOGISTICS', 'sig': r'MTB\s+LOGISTICS\s+CO', 'hdr': {}, 'min_hdr': 1,
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$', 'PKG': r'^QUANTITY\s*:\s*(.+)$', 'GW': r'^GROSS\s*WEIGHT\s*:\s*([\d,]+\.?\d*)',
            'MEAS': r'^MEASUREMENT\s*:\s*([\d,]+\.?\d*)', 'MARKS': r'^NO\.?\s*MARKS?\s*&\s*NUMBERS\s*:\s*(.+)$',
            'STATUS': r'^STATUS\s*:\s*(\S.*)$'},
     'rx_ml': {'DESC': r'^DESCRIPTION\s*:\s*(.+?)\n(?=CONSIGNEE\b)'}},
    # MACPRO EXPRESS 'INWARD MANIFEST' (แนวนอน): ตาราง Shipper / Consignee ('S :' 'C : ชื่อ 3 บรรทัด' 'N:') / Packages
    # ('10' + 'PALLETS' คนละบรรทัด) / Marks and Nos / Description / Kg / M3 ; แถว 'CONTAINER: …/0 PACKAGES/0.000 KGS' ไม่ใช่ค่าสินค้า
    {'name': 'MACPRO INWARD MANIFEST', 'sig': r'^(?=[\s\S]*MACPRO\s+EXPRESS)(?=[\s\S]*INWARD\s+MANIFEST)',   # ลำดับบรรทัดในหน้าไม่แน่นอน
     'hdr': {'Shipper / Consignee': 'CONS', 'Packages': 'PKG', 'Marks and Nos': 'MARKS', 'Description / Remarks': 'DESC',
             'Kg': 'GW', 'M3': 'MEAS'},
     'xcuts': [(140, 'BL'), (320, 'CONS'), (390, 'PKG'), (525, 'MARKS'), (700, 'DESC'), (780, 'GW'), (1e9, 'MEAS')],
     'skip': r'^(OBL\s*:?|[SCN]\s*:|HASL\w+)$', 'stop': r'^(CONTAINER\s*:|TOTAL)'},
    # SAMSUNG SDS 'Amendment of Manifest': 'CONSIGNEE  :  ชื่อ' ; ตาราง Marks & Nos / No. of PKGS / Description of Goods /
    # Gross.W / Measurement ('1,234.000' 'KGS. 12.340' 'CBM.' แถวเดียวกัน) ; 'CONT:' + ตู้ ; 'STATUS : ลากตู้  D/O PAY …'
    {'name': 'SAMSUNG SDS', 'sig': r'SAMSUNG\s+SDS\s+GLOBAL\s+SCL',
     'hdr': {'Marks & Nos': 'MARKS', 'No. of PKGS': 'PKG', 'Description of Goods': 'DESC', 'Gross.W': 'GW', 'Measurement': 'MEAS'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$', 'GW': r'([\d,]+\.\d+)\s*KGS', 'MEAS': r'([\d,]+\.\d+)\s*CBM',
            'STATUS': r'^STATUS\s*:\s*(\S+)'},
     'skip': r'^(CONT\s*:|[A-Z]{3}[UJZ]\d{7}.*|KGS\.?\s*[\d,.]+|CBM\.?)$', 'stop': r'^STATUS\b'},
    # ── DONGJIN CONFIDENT 0155S (DJCF, 2026-12-17) ──
    # EXIM LOGISTICS 'AMENDMENT': ป้ายซ้าย ค่าขวา — CONSIGNEE / COMMODITY (2 บรรทัด, บรรทัดที่ 2 ชิดซ้ายใต้ป้าย) / QUANTITY /
    # G.W. / VOLUME / SHIPPING MARK ; FreeText '(Temp -18.0 / Vent Close)' ; 'ลากตู้' + 'STATUS : CY / CY'
    {'name': 'EXIM LOGISTICS', 'sig': r'EXIM\s+LOGISTICS\s+CO', 'hdr': {}, 'min_hdr': 1,
     'rx': {'CONS': r'^CONSIGNEE\s+(.+)$', 'PKG': r'^QUANTITY\s+(.+)$', 'GW': r'^G\.\s*W\.\s*([\d,]+\.?\d*)',
            'MEAS': r'^VOLUME\s+([\d,]+\.?\d*)', 'MARKS': r'^SHIPPING\s+MARKS?\s+(.+)$'},
     'rx_ml': {'DESC': r'^COMMODITY\s+(.+?)\n(?=QUANTITY\b)'}},
    # THE M CORP จดหมาย 'AMENDMENT OF MANIFEST' (ไม่ใช่ INBOUND CARGO MANIFEST): ตาราง MARKS / NO . OF P ' KGS /
    # DESCRIPTION OF PACKAGES AND GOODS / WEIGHT AND MEAS ; ใต้ตาราง 'CONSIGNEE :' / 'CONTAINER NO :' ; FreeText 'Temp -18.0'
    {'name': 'THE M CORP AMENDMENT', 'sig': r'THE\s+M\s+CORP[\s\S]*\bAMENDMENT\s+OF\s+MANIFEST',
     'hdr': {'MARKS': 'MARKS', "NO . OF P ' KGS": 'PKG', 'DESCRIPTION OF PACKAGES AND GOODS': 'DESC', 'WEIGHT AND MEAS': 'GW'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$'},
     'stop': r'^(CONSIGNEE|CONTAINER|WE\s)'},
    # SKY INTER FREIGHT (อีเมล skyinterfreight.com): ตาราง Marks & Nos. / P’Kgs / Description of goods ;
    # 'Total Gross Weight;    1,234.000KGS' ; 'Consignee’s name : …' ; FreeText ตู้ ; 'Status : ลากตู้'
    {'name': 'SKY INTER FREIGHT', 'sig': r'skyinterfreight\.com',
     'hdr': {'Marks & Nos.': 'MARKS', 'P’Kgs': 'PKG', "P'Kgs": 'PKG', 'Description of goods': 'DESC'}, 'min_hdr': 3,
     'rx': {'GW': r'Gross\s+Weight\s*[;:]\s*([\d,]+\.?\d*)', 'CONS': r'^Consignee\W{0,2}s\s+name\s*:\s*(.+)$'},
     'stop': r'^(Total|Consignee|We\s)'},
    # ── SAWASDEE BALTIC 2619S (SWBT, 2026-12-02, BKK) ──
    # Maxtop 'AMENDMENT OF MANIFEST': ตาราง MARKS / NO OF P’ KGS. / DESCRIPTION OF GOODS ; ใต้ตาราง 'CONSIGNEE NAME:' /
    # 'STATUS :' + 'CY/CY' (คนละบรรทัด) / 'CONTANIER NO.:' / 'GW : … KGS' / 'CBM : … CBM'
    # FUKUYAMA GRAND LOGISTICS ใบแนบ (Page 2/2): ตาราง MARKS / NO.OF PACKAGES / DESCRIPTION OF GOODS / GROSS WEIGHT /
    # MEASUERMENT (สะกดผิดในฟอร์ม) ; ใต้ตาราง 'CNEE : …' 'DO NO. : <B/L>' ; FreeText 'CTN. NO. : …' 'STATUS : …' — KMBK หน้า 47
    {'name': 'FUKUYAMA', 'sig': r'FUKUYAMA\s+GRAND\s+LOGISTICS',
     'hdr': {'MARKS': 'MARKS', 'NO.OF PACKAGES': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'GROSS WEIGHT': 'GW',
             'MEASUERMENT': 'MEAS'},
     'rx': {'CONS': r'^CNEE\s*:\s*(.+)$', 'STATUS': r'^STATUS\s*:\s*(.+)$', 'CONT': r'^CTN\.?\s*NO\.?\s*:\s*(.+)$'},
     'stop': r'^(CNEE\b|DO\s+NO|CTN\.?\s*NO|STATUS\b|WE\s+HEREBY)'},
    {'name': 'MAXTOP', 'sig': r'Maxtop\s+Logistics',
     'hdr': {'MARKS': 'MARKS', 'NO OF P’ KGS.': 'PKG', 'DESCRIPTION OF GOODS': 'DESC'},
     'rx': {'CONS': r'^CONSIGNEE\s*NAME\s*:\s*(.+)$', 'STATUS': r'^STATUS\s*:\s*(.+)$',
            'CONT': r'^CONTA\w*\s*NO\.?\s*:\s*(.+)$', 'GW': r'^GW\s*:\s*([\d,]+\.?\d*)', 'MEAS': r'^CBM\s*:\s*([\d,]+\.?\d*)'},
     'skip': r'^("?SHIPPER.S\s+LOAD|SAID\s+TO\s+CONTAIN)', 'stop': r'^CONSIGNEE\s*NAME'},
    # VELO GLOBAL 'AMEND MANIFEST' — ตาราง B/L NO. / MARKS & NOS. / PACKAGES / CONTENTS(DESCRIPTION) / CONSIGNEE / WEIGHT / MEAS.
    # ในคอลัมน์ CONSIGNEE มี 'CONTAINER NO : 1*40' + เลขตู้ ; 'STATUS : CY/CY' ในคอลัมน์ CONTENTS
    {'name': 'VELO GLOBAL', 'sig': r'VELO\s+GLOBAL\s+LOGISTICS',
     'hdr': {'B/L NO.': 'BL', 'MARKS & NOS.': 'MARKS', 'PACKAGES': 'PKG', 'CONTENTS': 'DESC', 'CONSIGNEE': 'CONS',
             'WEIGHT': 'GW', 'MEAS.': 'MEAS'},
     'rx': {'STATUS': r'^STATUS\s*:\s*(.+)$', 'CONT': r'^([A-Z]{3}[UJZ]\d{7})$'},
     'skip': r'^(CONTAINER\s*NO|[A-Z]{3}[UJZ]\d{7}$|DESCRIPTION$|KGS$|CBM$)', 'stop': r'^(STATUS|TOTAL)'},
    # CRANE WORLDWIDE 'แจ้ง ENTER' — ตาราง MARK / DESCRIPTION OF GOODS + NO.PACKAGES (คอลัมน์เดียว) / GROSS WEIGHT/MEAS /
    # CONSIGNEE ; '"STATUS : ลากตู้' ในตาราง ; เลขตู้เป็น FreeText สีแดงใต้ตาราง
    {'name': 'CRANE WORLDWIDE', 'sig': r'CRANE\s+WORLDWIDE\s+LOGISTICS',
     'hdr': {'MARK': 'MARKS', 'DESCRIPTION OF GOODS': 'QTYDESC', 'GROSS WEIGHT/MEAS': 'GW', 'CONSIGNEE': 'CONS'},
     'rx': {'STATUS': r'^"?\s*STATUS\s*:\s*(.+)$', 'MEAS': r'([\d,]+\.\d+)\s*CBM'},
     'skip': r'^NO\.\s*PACKAGES$', 'stop': r'^"?\s*(STATUS|จ่ายเงิน)'},
    # LOGWIN 'Sea Import Cargo Manifest' — ป้ายแถบเทา ค่าอยู่ใต้ป้าย (CONSIGNEE / GOODS DESCRIPTION / MARKS AND NUMBERS /
    # PACKAGES ซ้าย ; MBL Number / STATUS / WEIGHT / VOLUME ขวา) ; แถว CONTAINER อาจว่าง
    {'name': 'LOGWIN', 'sig': r'Sea\s+Import\s+Cargo\s+Manifest',
     'blocks': {'CONS': r'^CONSIGNEE$', 'DESC': r'^GOODS\s+DESCRIPTION$', 'MARKS': r'^MARKS\s+AND\s+NUMBERS$',
                'PKG': r'^PACKAGES$', 'STATUS': r'^STATUS$', 'GW': r'^WEIGHT$', 'MEAS': r'^VOLUME$',
                'CONT': r'^CONTAINER$', 'X1': r'^Carrier$', 'X2': r'^PLACE\s+OF\s+DELIVERY$', 'X3': r'^MBL\s+Number$',
                'X4': r'^(SEAL|TYPE|PACKS)$'},
     'split': 300, 'bstop': r'^Yours\s+Sincerely', 'bfirst': True},     # WEIGHT / VOLUME ซ้ำในแถว CONTAINER — ใช้ป้ายแรก
    # QUANTERM 'AMENDMENT OF MANIFEST' — 'CY/CY' ลอยมุมขวาบน ; 'CNEE' / ': CUSTOMER-Q …' บรรทัดเดียวกับ 'CBM. = 70.000'
    {'name': 'QUANTERM', 'sig': r'QUANTERM\s+LOGISTICS',
     'hdr': {'MARKS AND NOS.': 'MARKS', "NO.OF P'KGS": 'PKG', 'DESCRIPTION OF GOODS': 'DESC'},
     'rx': {'STATUS': r'^((?:CY|CFS)\s*/\s*(?:CY|CFS))$', 'CONS': r'^:\s*(.+?)\s*$', 'GW': r'GW\.?\s*=\s*([\d,.]+)',
            'MEAS': r'CBM\.?\s*=\s*([\d,.]+)', 'CONT': r'^CONTR\.?\s*(.+)$'},
     'skip': r'^(GW\.|CBM\.)', 'stop': r'^(CNEE|WE\s+HEREBY)'},
    # จดหมายที่ลูกค้าส่งเอง (ผู้รับสินค้า SWBT p.22) — ป้าย 'CONSIGNEE :' / 'MARK :' / 'QUANTITY :' / 'DESCRIPTION :' (หลายบรรทัด) /
    # 'GROSS WEIGHT : 14,812.000KGS / 25.0000CBM.' ; 'TERM : CY ลากตู้ SEGU… 20RF'
    {'name': 'ENTER CONSIGNEE LETTER', 'sig': r'\bENTER\s+CONSIGNEE\s*:.*\bTERM\s*:',
     'blocks': {'CONS': r'^CONSIGNEE\s*:', 'MARKS': r'^MARK\s*:', 'PKG': r'^QUANTITY\s*:', 'DESC': r'^DESCRIPTION\s*:',
                'GW': r'^GROSS\s+WEIGHT\s*:', 'STATUS': r'^TERM\s*:',
                'X1': r'^(ENTER\s+CONSIGNEE|VESSEL|DATE|TO|ATTN|FM)\b'},
     'rx': {'MEAS': r'([\d,]+\.\d+)\s*CBM'}},
    # ── TS CHIBA 2625S (CHBA, 2026-12-01, LCH) ──
    # H2O LOGISTICS 'AMENDMENT' (หน้าตาแบบ AGN แต่ช่อง B/L CHANGE NO. ว่าง — เลข B/L + ตู้อยู่ใน FreeText สีแดงใต้ตาราง)
    # ตาราง MARKS & NUMBERS / QUANTITY / DESCRIPTION / CONSIGNEE / GROSS WEIGHT ('G.W 15400 KGS.' + '24 M3.') ; '***CY/CY ***'
    {'name': 'H2O LOGISTICS', 'sig': r'H2O\s+LOGISTICS',
     'hdr': {'MARKS & NUMBERS': 'MARKS', 'QUANTITY': 'PKG', 'DESCRIPTION': 'DESC', 'CONSIGNEE': 'CONS',
             'GROSS WEIGHT': 'GW'},
     'rx': {'GW': r'G\.?W\.?\s*([\d,]+\.?\d*)\s*KGS', 'MEAS': r'([\d,]+\.?\d*)\s*M3',
            'STATUS': r'^\*+\s*((?:CY|CFS|FCL|LCL)\s*/\s*(?:CY|CFS|FCL|LCL))'},
     'skip': r'^G\.?W\.?\s*[\d,]', 'gap': 40, 'stop': r'^(TOTAL|\*\*\*)'},     # แถวยอดรวมห่างลงไป ~56pt
    # ASAP LOGISTICS — ป้ายซ้าย (CONSIGNEE NAME / DESCRIPTION OF GOODS / SHIPPING MARK) ค่าอยู่บรรทัดล่าง ;
    # ขวา 'NO. OF P'KGS: 2,520 CARTONS' / 'G.W. : … KGS.' / 'MEAS : … CBM.' / 'STATUS = CY' (สีแดง)
    {'name': 'ASAP LOGISTICS', 'sig': r'ASAP\s+LOGISTICS',
     'blocks': {'CONS': r'^CONSIGNEE\s*NAME', 'DESC': r'^DESCRIPTION\s*OF\s*GOODS', 'MARKS': r'^SHIPPING\s*MARK'},
     'split': 250, 'bstop': r'^(WE\s+HEREBY|FROM\s*:)',
     'rx': {'PKG': r"NO\.?\s*OF\s*P'?KGS\s*:\s*([\d,]+\s+[A-Z]+)", 'GW': r'G\.W\.\s*:\s*([\d,]+\.?\d*)',
            'MEAS': r'MEAS\s*:\s*([\d,]+\.?\d*)', 'STATUS': r'STATUS\s*=\s*(.+)$'},
     'hdr': {}, 'stop': r'^$'},
    # ITI LOGISTICS — ตาราง MARKS AND NUMBERS / No. of Pkg(s) / Description / Gross Weight / Volume ; แถว 'CONSIGNEE : …'
    # อยู่ใต้หัวตาราง ; '** STATUS : CY **' ในคอลัมน์รายละเอียด ; 'Container Number : SKLU…/…/20'GP(CY)'
    {'name': 'ITI LOGISTICS', 'sig': r'ITI\s+LOGISTICS\s+\(THAILAND\)',
     'hdr': {'MARKS AND NUMBERS': 'MARKS', 'No. of Pkg(s)': 'PKG', 'Description': 'DESC', 'Gross Weight': 'GW',
             'Volume': 'MEAS'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$', 'STATUS': r'\*\*\s*STATUS\s*:\s*(.+?)\s*\*\*',
            'CONT': r'^Container\s*Number\s*:\s*(.+)$'},
     'skip': r'^(CONSIGNEE|:\s|\*\*)', 'stop': r'^(Container\s*Number|Grand\s*Total)'},
    # ── SAWASDEE INCHEON 2613S จากโฮจิมินห์ (VN, 2026-11-30) ──
    # Konoike Asia 'ENTER MANIFEST DOCUMENT': 'GROSS WEIGHT 17,907.38 KGS' / 'MEASUREMENT 25.000 CBM' /
    # 'NO OF PACKAGES 998 CARTONS' แล้วหัว SHIPPING MARK (ซ้าย) / COMMODITY (ขวา) ; STATUS สีแดง 'STATUS : CY/CFS …'
    {'name': 'KONOIKE', 'sig': r'KONOIKE\s+ASIA|ENTER\s+MANIFEST\s+DOCUMENT',
     'hdr': {'SHIPPING MARK': 'MARKS', 'COMMODITY': 'DESC'}, 'min_hdr': 2,
     'rx': {'GW': r'^GROSS\s*WEIGHT\s+([\d,]+\.?\d*)', 'MEAS': r'^MEASUREMENT\s+([\d,]+\.?\d*)',
            'PKG': r'^NO\.?\s*OF\s*PACKAGES?\s+(\d[\d,]*\s+[A-Z]+)', 'CONS': r'^CONSIGNEE\s+(.+)$',
            'STATUS': r'STATUS\s*:\s*(.+)$'},
     'stop': r'^(\*\*|BEST\s+RE|ISSUE\s*:)'},
    # db group 'ENTER' — ตาราง 2 ช่อง ป้าย (ซ้าย) / ค่า (ขวา x ≥ 190) ; ป้ายอยู่กลางแนวตั้งของช่อง → แบ่งแถวด้วยเส้นตาราง
    {'name': 'DB GROUP', 'sig': r'D\.B\.\s*GROUP\s*\(THAILAND\)',
     'cells': {'CONS': r'^CONSIGNEE\s*NAME', 'STATUS': r'^STATUS\s*:', 'PKG': r'^NUMBER\s*OF\s*PACKAGE',
               'GW': r'^GROSS\s*WEIGHT', 'MEAS': r'^MEASUREMENT', 'MARKS': r'^MARKS\s*AND\s*NUMBERS',
               'DESC': r'^CARGO\s*DESCRIPTION', 'CONT': r'^CONTAINER\s*NO'},
     'vx': 190, 'hdr': {}, 'stop': r'^$'},
    # Expeditors — ตาราง CONSIGNEE NAME / SHIPPING MARK / NUMBER OF PACKAGES (S) / DESCRIPTION / TOTAL WEIGHT /
    # TOTAL MEASURMENT (ค่า x ≥ 260) ; กล่อง STATUS: ภาษาไทยสีแดงใต้ตาราง
    {'name': 'EXPEDITORS', 'sig': r'Please kindly amend manifest of mentioned B/L|Expeditors\s*\(Thailand\)',
     'cells': {'CONS': r'^CONSIGNEE\s*NAME', 'MARKS': r'^SHIPPING\s*MARK', 'PKG': r'^NUMBER\s*OF\s*PACKAGES?',
               'DESC': r'^DESCRIPTION', 'GW': r'^TOTAL\s*WEIGHT', 'MEAS': r'^TOTAL\s*MEASU?R', 'STATUS': r'^STATUS\s*:'},
     'vx': 150, 'hdr': {}, 'stop': r'^$'},        # ค่าในกล่อง STATUS เริ่ม x 175
    # SANKYU-THAI 'Amendment Letter' — ตาราง Marks / No of PKG's / Description of Goods / G/W & M3 ; ใต้ตาราง
    # 'Total : 8 PALLETS / 2,945.7800 KGS / 12.0000 M3', 'STATUS : CY/CY' (FreeText), 'CONTAINER NO. : 20GP …'
    {'name': 'SANKYU-THAI', 'sig': r'SANKYU-THAI',
     'hdr': {'Marks': 'MARKS', "No of PKG's": 'PKG', 'Description of Goods': 'DESC'},
     'rx': {'PKG': r'^Total\s*:\s*(\d[\d,]*\s+[A-Z]+)', 'GW': r'^Total\s*:.*?([\d,]+\.\d+)\s*KGS',
            'MEAS': r'^Total\s*:.*?([\d,]+\.\d+)\s*M3', 'CONS': r'^Consignee\s*:\s*(.+)$',
            'STATUS': r'^STATUS\s*:\s*(.+)$', 'CONT': r'^CONTAINER\s*NO\.?\s*:\s*(.+)$'},
     'skip': r'^[\d,]+\.\d+\s*(KGS|M3)$', 'stop': r'^(Original|Total|STATUS)'},
    # Worldwide Logistics 'AMENDMENT OF MANIFEST' (หลายหน้า) — MARKS AND NOS. / NO.OF P'KGS / DESCRIPTION OF GOODS ;
    # 'GROSS WT. = … KGS.' / 'CBM. = …' ท้ายหน้าสุดท้าย ('… ROLL/2,090.41 KGS' ในรายละเอียดไม่ใช่ G.W.)
    {'name': 'WORLDWIDE LOGISTICS', 'sig': r'Worldwide\s+Logistics\s+\(Thailand\)',
     'hdr': {'MARKS AND NOS.': 'MARKS', "NO.OF P'KGS": 'PKG', 'DESCRIPTION OF GOODS': 'DESC'},
     'rx': {'GW': r'GROSS\s*WT\.?\s*=\s*([\d,]+\.?\d*)', 'MEAS': r'CBM\.?\s*=\s*([\d,]+\.?\d*)',
            'CONS': r'^CNEE\s*:?\s*:?\s*(.+)$', 'STATUS': r'STATUS\s*:\s*(.+)$'},
     'rx_clear': ('GW', 'MEAS'),
     'stop': r'^(GROSS\s*WT|CBM\.?\s*=|CNEE|WE HEREBY)'},
    # ── SAWASDEE INCHEON 2613S (SWIC, 2026-11-30) ──
    # AC Service & Transport: ตาราง Marks / Packages / Description / G.W. / Measurement ('1,174.60 KGM' '20.000 CBM')
    {'name': 'AC SERVICE', 'sig': r'AC\s+Service\s+&\s+Transport',
     'hdr': {'Marks': 'MARKS', 'Packages': 'PKG', 'Description': 'DESC', 'G.W.': 'GW', 'Measurement': 'MEAS'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$'},
     'stop': r'^(We\s+will|Your\s+kind|Your\s+Faith)'},
    # G3 Glogistics 'AMENDMENT OF MANIFEST OF': MARK / NO PACKAGES / DESCRIPTION OF GOODS ;
    # น้ำหนัก/CBM ในวงเล็บ '( WEIGHT : 10,284.00 KGS. / MENS : 19.697 CBM. )'
    {'name': 'G3 GLOGISTICS', 'sig': r'G3\s+Glogistics',
     'hdr': {'MARK': 'MARKS', 'NO PACKAGES': 'PKG', 'DESCRIPTION OF GOODS': 'DESC'}, 'min_hdr': 3,
     'rx': {'GW': r'WEIGHT\s*:\s*([\d,]+\.?\d*)', 'MEAS': r'ME[AN]S\.?\s*:\s*([\d,]+\.?\d*)',
            'CONS': r'^CONSIGNEE\s*:\s*(.+)$'},
     'stop': r'^(TOTAL|\(\s*WEIGHT|CONSIGNEE)'},
    # ── KMTC ULSAN 2618S (KUS, 2026-11-30) ──
    # KODAI: จดหมายไทย 'ขอแก้ไขรายละเอียดในB/L' — บรรทัด 'MARKS.: … / NO. OF PACKAGES: … / DESCRIPTION: … / WEIGHT: …'
    {'name': 'KODAI', 'sig': r'ขอแก้ไขรายละเอียดใน\s*B/?L|KODAI\s*\(THAILAND\)',
     'hdr': {}, 'min_hdr': 99,
     'rx': {'MARKS': r'^MARKS?\.?\s*:\s*(.+)$', 'PKG': r'^NO\.?\s*OF\s*PACKAGES?\s*:\s*(.+)$',
            'DESC': r'^DESCRIPTION\s*:\s*(.+)$', 'CONS': r'^CONSIGNEE\s*:\s*(.+)$',
            'GW': r'^(?:GROSS\s*)?WEIGHT\s*:\s*(.+)$', 'MEAS': r'^(?:MEASUREMENT|CBM)\s*:\s*(.+)$',
            'STATUS': r'^STATUS\s*:\s*(.+)$'},
     'stop': r'^$'},
    # HITACHI TRANSPORT SYSTEM VANTEC: ตาราง MARK& NOS. / PACKAGES / DESCRIPTION OF GOODS / G.W. / CONSIGNEE ;
    # MEAS. อยู่ใต้ G.W. เป็น '(18.08M3)'
    {'name': 'HITACHI VANTEC', 'sig': r'HITACHI\s+TRANSPORT\s+SYSTEM\s+VANTEC',
     'hdr': {'MARK& NOS.': 'MARKS', 'MARK & NOS.': 'MARKS', 'PACKAGES': 'PKG', 'DESCRIPTION OF GOODS': 'DESC',
             'G.W.': 'GW', 'CONSIGNEE': 'CONS'},
     'rx': {'MEAS': r'\(\s*([\d.,]+)\s*M3\s*\)'}, 'skip': r'^\(\s*[\d.,]+\s*M3\s*\)$',
     'stop': r'^("|“|REMARK|YOURS)'},
    # WIDE LOGISTICS 'FOR AMENDMENT OF BILL OF LADING' — MARKS / PACKAGES / DESCRIPTION / WEIGHT / CBM
    # ('17,560.000KGS' '28.000CBM' ติดหน่วย) แล้ว CONSIGNEE : … / CONTAINER NO. / B/L NO.
    {'name': 'WIDE LOGISTICS', 'sig': r'\bWIDE\s+LOGISTICS',
     'hdr': {'MARKS': 'MARKS', 'PACKAGES': 'PKG', 'DESCRIPTION': 'DESC', 'WEIGHT': 'GW', 'CBM': 'MEAS'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+?)(?:\s+-\s*CY.*)?$'},
     'stop': r'^(-\s*CY|CONSIGNEE|CONTAINER)', 'img_table': True},
    # DSV AMENDMENT OF MANIFEST รุ่นใหม่: Mark & Numbers / PKGS TYPE / DESCRIPTION OF GOODS / WT & DIMS
    {'name': 'DSV WT&DIMS', 'sig': r'WT\s*&\s*DIMS',
     'hdr': {'Mark & Numbers': 'MARKS', 'PKGS TYPE': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'WT & DIMS': 'GW'},
     'xcuts': [(160, 'MARKS'), (232, 'PKG'), (445, 'DESC'), (1e9, 'GW')],
     # VN 2026-11-30 หน้า 21: MARKS ยาวลงไปต่ำกว่า 'SHIPMENT NO:' ของคอลัมน์รายละเอียด → ข้ามบรรทัดนั้น ไม่หยุดอ่าน
     'skip': r'^(SHIPMENT\s*NO|COST\s*CENTER)', 'stop': r'^(DSV\s+Standard|All\s+services)'},
    # MJ LOGISTICS 'Enter BL': ป้ายแล้วค่าอยู่บรรทัดถัดไป (Shipping Mark: / No. & Kind of Container / Packages : /
    # Description of Goods: / Gross Weight: / CBM: / Status:) — 2 คอลัมน์ (ขวา x ≥ 380: BL No. / Container No.)
    {'name': 'MJ LOGISTICS', 'sig': r'MJ\s+LOGISTICS',
     'blocks': {'CONS': r'^Consignee\s*Name', 'MARKS': r'^Shipping\s*Mark', 'PKG': r'^No\.?\s*&\s*Kind',
                'DESC': r'^Description\s*of\s*Goods', 'GW': r'^Gross\s*Weight', 'MEAS': r'^CBM\s*:',
                'STATUS': r'^Status\s*:', 'CONT': r'^Container\s*No'},
     'split': 380, 'hdr': {}, 'stop': r'^$'},
    # ── SAWASDEE DENEB 2612S (2026-11-27) ──
    # CK LINE 'AMENDMENT' — ตารางแถวเดียว B/L / D/O / CONSIGNEE / MARKS / QUANTITY / DESCRIPTION / G.W / Measurment
    # ค่าชิดซ้ายแต่หัวอยู่กลางคอลัมน์; แถวยอดรวมอยู่ห่างลงไป ~200pt → 'gap' หยุดอ่าน
    {'name': 'CK LINE', 'sig': r'CK\s+LINE\s+\(THAILAND\)',
     'hdr': {'B/L NO.': 'BL', 'D/O NO.': 'REMARK', 'CONSIGNEE': 'CONS', 'MARKS & NUMBER': 'MARKS', 'QUANTITY': 'PKG',
             'DESCRIPTION': 'DESC', 'G.W': 'GW', 'MEASURMENT': 'MEAS', 'MEASUREMENT': 'MEAS'},
     'gap': 60, 'stop': r'^(TOTAL|REMARK|THANK)'},
    # Top World Logistics 'AMENDMENT' (one B/L per page): MARKS & NO. / PACKAGES / DESCRIPTION OF GOODS /
    # 'G.W.  MEAS.' one title over '3,118.240 KGS.   6.000 M3' ('M3' may wrap to the next line);
    # 'STATUS :' + '"CFS/CFS"', 'CONSIGNEE :' under the table; container not given (2026-12-10)
    {'name': 'TOP WORLD', 'sig': r'Top\s+World\s+Logistics',
     'hdr': {'MARKS & NO.': 'MARKS', 'PACKAGES': 'PKG', 'DESCRIPTION OF GOODS': 'DESC'}, 'min_hdr': 3,
     'rx': {'GW': r'([\d,]+\.\d{3})\s*KGS\.', 'MEAS': r'\d\.\d{3}\s*KGS\.\s+([\d,]+\.\d+)',
            'CONS': r'^CONSIGNEE\s*:\s*(.+)$'},
     'skip': r'^([\d,]+\.\d+\s*KGS.*|M3)$',
     'stop': r'^(STATUS|CONSIGNEE|WE\s+HEREBY)'},
    # EXTRA MARITIME — 'Gross Weigh Volume' หัวเดียวคลุม 2 ค่า: '12,600.00' (ไม่มีหน่วย = G.W.) / '30.000 CBM'
    {'name': 'EXTRA MARITIME', 'sig': r'E\s*X\s*T\s*R\s*A\s+M\s*A\s*R\s*I\s*T\s*I\s*M\s*E',
     'hdr': {'MARKS & NUMBER': 'MARKS', 'NBR OF PKGS': 'PKG', 'DESCRIPTION OF GOODS': 'DESC',
             'GROSS WEIGH VOLUME': 'GW', 'GROSS WEIGHT VOLUME': 'GW'},
     'skip': r'^KGS\.?$', 'stop': r'^(CNEE|STATUS|B/L NO)'},
    # RICH FREIGHT 'ATTACHED LIST' (Page 2/2) — B/L อยู่ในบรรทัด 'DO NO. : …', CNEE/CTN/STATUS ใต้ตาราง
    {'name': 'RICH FREIGHT', 'sig': r'RICH\s+FREIGHT\s+FORWARDER',
     'hdr': {'MARKS': 'MARKS', 'NO.OF PACKAGES': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'GROSS WEIGHT': 'GW',
             'MEASUERMENT': 'MEAS', 'MEASUREMENT': 'MEAS'},
     'rx': {'CONS': r'^CNEE\s*:\s*(.+)$'},
     'stop': r'^(CNEE|DO NO|CTN|STATUS|\*\*\*)'},
    # สหไทย เทอร์มินอล (Sahathai) 'pre-lading manifest' — หัว Consignee Name / No of package / Description / G.W. /
    # Mark & No.; 'Meas.' พิมพ์แยกใต้ G.W. ค่าอยู่บรรทัดล่าง ('68.000CBM' = MEAS. ตามหน่วย)
    {'name': 'SAHATHAI TERMINAL', 'sig': r'Sahathai\s+Terminal',
     'hdr': {'CONSIGNEE NAME': 'CONS', 'NO OF PACKAGE': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'G.W.': 'GW',
             'MARK & NO.': 'MARKS'},
     'skip': r'^MEAS\.?$', 'stop': r'^(REMARK|THANK|YOURS)'},
    {'name': 'H & FRIENDS GTL', 'sig': r'H\s*&\s*FRIENDS\s+GTL',          # 2026-11-03 DONGJIN CONFIDENT 0153S
     'hdr': {'MARKS': 'MARKS', 'QUANTITY': 'PKG', 'DESCRIPTION': 'DESC', 'WEIGHT': 'GW', 'CBM': 'MEAS',
             'WEIGHT:': 'GW', 'CBM.:': 'MEAS',               # หัวที่มี ':' ; ค่า 'CBM' ใต้ตัวเลขไม่ใช่หัว → hdr_tol (SWBT 2026-12-25)
             # ฟอร์มรุ่นใหม่ (HAHM 2026-12-11 หน้า 6): 'Marks and Numbers' / 'Packages' / 'Description of goods' / 'CBM.'
             'Marks and Numbers': 'MARKS', 'Packages': 'PKG', 'Description of goods': 'DESC', 'CBM.': 'MEAS',
             'Number': 'PKG', 'or packages': 'PKG'},          # รุ่น job-01: หัว 2 ชั้น 'Number' / 'or packages'
     'hdr_tol': 20, 'desc_left': True,
     'stop': r'^(จ่ายเงิน|Consignee Name|Place Of Delivery|Status|Notify Party|WE HEREBY)'},
    # จำนวน+รายละเอียดอยู่คอลัมน์เดียว ('29 PALLETS' ชิดซ้าย รายละเอียดอยู่ขวา) → QTYDESC แยกเองทีละบรรทัด
    {'name': 'BILLION LOGISTICS', 'sig': r'BILLION\s+LOGISTICS',            # 2026-11-03 DONGJIN CONFIDENT 0153S
     'hdr': {'MARKS & NOS': 'MARKS', 'QUANTITY & DESCRIPTION OF GOOD': 'QTYDESC',
             'QUANTITY & DESCRIPTION OF GOODS': 'QTYDESC', 'GROSS WEIGHT': 'GW', 'MEAS': 'MEAS'},
     'stop': r'^(\*|CONTAINER NO|TOTAL\s*:|AS THE ORIGINAL)'},
    # LOGISALL (LAT) 'AMEND MANIFEST' — ตารางมีคอลัมน์ B/L และ CONSIGNEE; หัวบางคอลัมน์พิมพ์ 2 ชั้น
    # (PACKAGES/QUANTITY, CONTENTS/DESCRIPTION, WEIGHT/KGS). DESC อาจเป็น 'AS PER ATTACHED DESCRIPTIONS'
    # แล้วรายละเอียดจริงอยู่หน้า ATTACHED RIDER ถัดไป
    {'name': 'LOGISALL (LAT)', 'sig': r'KAE\s+LAT',                         # 2026-11-03 DONGJIN CONFIDENT 0153S
     'hdr': {'B/L': 'BL', 'MARKS & NOS.': 'MARKS', 'PACKAGES': 'PKG', 'QUANTITY': 'PKG', 'CONTENTS': 'DESC',
             'DESCRIPTION': 'DESC', 'CONSIGNEE': 'CONS', 'WEIGHT': 'GW', 'KGS': 'GW', 'CBM': 'MEAS',
             'REMARK': 'REMARK'},
     'stop': r'^(SAY\s*:|STATUS|TEMP\s*:|YOURS)'},
    # YOUR SHIPPING (โลโก้เป็นรูป) — หัวตารางและข้อมูลพิมพ์เป็นข้อความบรรทัดเดียวคั่นด้วยช่องว่างยาว
    # ('467 PACKAGES      PERSONAL EFFECT (HOUSEHOLD GOODS)      4,765.00 KGS') → mode 'spaced':
    # แยกด้วยช่องว่าง ≥2 ตัว แล้วจับคู่จากขวา (คอลัมน์ MARKS มักอยู่บรรทัดแยก)
    {'name': 'YOUR SHIPPING', 'sig': r'WE SHOULD VERY MUCH APPRECIATE.*PRINCIPALS MANIFEST',  # 2026-11-03 0153S
     'mode': 'spaced',
     'hdr': {'MARKS AND NOS.': 'MARKS', 'QUANTITY': 'PKG', 'DESCRIPTION OF GOODS': 'DESC',
             'GROSS WEIGHT': 'GW', 'MEASUREMENT': 'MEAS', 'CBM': 'MEAS'},
     'status': r'STATUS\s*:?\s*(\S.*)$',
     'stop': r'^(CONSIGNEE|NOTIFY|YOURS|THANK)'},
    # rx = ค่าที่พิมพ์แบบ 'ป้าย : ค่า' นอกตาราง (อ่านจากแถวที่รวมบรรทัดระดับเดียวกันแล้ว) — ใช้ทับค่าจากตาราง
    {'name': 'ACE INTER FREIGHT', 'sig': r'ACE\s+INTER\s+FREIGHT',          # 2026-11-03 DONGJIN CONFIDENT 0153S
     'hdr': {'MARK AND NOS.': 'MARKS', 'NO.OF PKGS. DESCRIPTION OF GOODS': 'QTYDESC'},
     'min_hdr': 2,
     'rx': {'GW': r'GROSS WEIGHT\s*=\s*([\d,]+\.?\d*)', 'MEAS': r'CBM\.?\s*=\s*([\d,]+\.?\d*)',
            'CONS': r'^CNEE\s*:\s*(.+)$', 'STATUS': r'\*\*\s*STATUS\s+(.+?)\s*\*\*'},
     'stop': r'^(GROSS WEIGHT|SHIPPER|CNEE|TOTAL QUANTITY)'},
    {'name': 'UNICORN GLOBAL LOGISTICS', 'sig': r'UNICORN\s+GLOBAL\s+LOGISTICS',   # 2026-11-03 0153S (หน้า TABLE)
     'hdr': {'B/L CHANGE NO.': 'BL', 'MARK & NUMBERS': 'MARKS', 'QUANTITY': 'PKG', 'DESCRIPTION': 'DESC',
             'CONSIGNEE': 'CONS', 'GROSS WEIGHT': 'GW'},
     'rx': {'STATUS': r'^STATUS\s*:\s*(.+)$'},
     'stop': r'^(TOTAL|\d[\d,]*\s+PACKAGES?\s*/|THANKS)'},
    # Gebruder Weiss — ชื่อบริษัทเป็นรูปโลโก้ จึงจับจากประโยคในจดหมาย; GWT/MEA อยู่ท้ายกรอบ ห่างจากตาราง
    {'name': 'GEBRUDER WEISS', 'sig': r'Should be amended as follow.*We further guarantee',   # 2026-11-03 0153S
     'hdr': {'MARKS': 'MARKS', "P'KGS": 'PKG', 'DESCRIPTION': 'DESC'},
     'rx': {'GW': r'GWT\s*:\s*([\d,]+\.?\d*)', 'MEAS': r'MEA\s*:\s*([\d,]+\.?\d*)',
            'CONS': r'^1\.\s*CONSIGNEE\s+(.+)$', 'STATUS': r'\*\*\s*STATUS\s*:\s*(.+?)\s*\*\*'},
     'stop': r'^(GWT|MEA|CTNR)'},
    # MARKS มีแค่บรรทัดใต้หัว 'MARKS AND NOS.' — บรรทัด 'CNEE : …' ด้านล่างไม่ใช่ marks
    {'name': 'VISION LOGISTICS', 'sig': r'VISION\s+LOGISTICS',              # 2026-11-03 DONGJIN CONFIDENT 0153S
     'hdr': {'MARKS AND NOS.': 'MARKS', "NO.OF P'KGS": 'PKG', 'DESCRIPTION OF GOODS': 'DESC'},
     'rx': {'GW': r'GROSS\s*WT\.?\s*=\s*([\d,]+\.?\d*)', 'MEAS': r'CBM\.?\s*=\s*([\d,]+\.?\d*)',
            'CONS': r'^CNEE\s*:\s*(.+)$', 'STATUS': r'\*\*\s*(.+?)\s*\*\*'},
     'stop': r'^(GROSS\s*WT|CBM\.?\s*=|CNEE|WE HEREBY)'},
    # T.V.L. ฟอร์มที่ 2 'INWARD FOREIGN MANIFEST' (หน้าแนวนอน) — ตาราง NEW HB/L | Shipper / Consignee ('C :' + ชื่อ) |
    # Packages | Marks and Nos | Description / Remarks | Kg | M3 ; ใต้ตาราง 'STATUS:  ลากตู้' และ 'CONT : ABCU0000000/20'GP'
    # (KMTC BANGKOK 2614S 2026-12-08 — ผู้ใช้ชี้ชื่อผู้รับ) ; ต้องอยู่ก่อนโปรไฟล์ T.V.L. เดิม (ชื่อบริษัทเดียวกัน)
    {'name': 'T.V.L. INWARD FOREIGN MANIFEST', 'sig': r'INWARD\s+FOREIGN\s+MANIFEST',
     'hdr': {'NEW HB/L': 'BL', 'Shipper / Consignee': 'CONS', 'Packages': 'PKG', 'Marks and Nos': 'MARKS',
             'Description / Remarks': 'DESC', 'Kg': 'GW', 'M3': 'MEAS'},
     'rx': {'STATUS': r'^STATUS\s*:\s*(.+)$', 'CONT': r'^CONT\s*:\s*(.+)$'},
     'skip': r'^[CN]\s*:$',
     'stop': r'^(CONT\s*:|STATUS\b|TOTAL\b)'},
    # Hellmann Worldwide Logistics (โลโก้เป็นภาพ) — จดหมาย 'PLEASE AMEND CONSIGNEE NAME AND DELIVERY ORDER COVERED' ;
    # ตาราง MARK (เป็นภาพ → OCR) | NO PACKAGES | DESCRIPTION OF GOODS ; ใต้ตาราง 'G.W: … KGS.  … CBM', 'CONSIGNEE :',
    # 'CONTAINER NO :', 'STATUS : CY' (KMTC BANGKOK 2614S 2026-12-08 — ผู้ใช้ชี้ '31 PLT(S)')
    # LPK GLOBAL TRADE 'AMENDMENT OF MANIFEST' (HAHM 2026-12-11 หน้า 16) — MARKS / NO.OF P'KGS / DESCRIPTION OF PACKAGES
    # AND GOODS / WEIGHT AND MEAS ('3,036.000 KGS.' + '11.326 CBM'), ใต้ตาราง 'CONSIGNEE :' และ 'CONTAINER NO:'
    # (ฟอร์ม LPK รุ่นเก่า MARKS / NO.OF PACKAGES / GROSS WEIGHT / MEASUERMENT + 'CNEE :' — job-06 หน้า 36 — อ่านด้วยตัวอ่านจดหมายเดิม)
    # RENOWN TRANSPORT (KMGY 2026-12-11 หน้า 25) — 'O B/L NO.' + ตาราง MARKS & NO. / NO. OF PKGS / DESCRIPTION OF GOODS /
    # GROSS WEIGHT / CBM ; ใต้ตาราง 'CY-CY ABCU0000000 20'' (STATUS + ตู้) และ 'CONSIGNEE: …'
    # Intention Freight 'AMENDMENT' (HAHM VN 2026-12-11 หน้า 25-26) — ตาราง 2 ช่อง ป้ายซ้าย (CONSIGNEE / MARKS / QUANTITY /
    # DESCRIPTION / GROSS WEIGHT / Measurement / STATUS / CONT NO.) ค่าขวา, DESCRIPTION หลายบรรทัด ; 'B/L Change no.' ไม่ใช่ฟอร์ม AGN
    {'name': 'INTENTION FREIGHT', 'vx': 140,
     'sig': r'B/L\s+Change\s+no\.(?=[\s\S]*\bQUANTITY\b)(?=[\s\S]*\bGROSS\s+WEIGHT\b)(?=[\s\S]*\bCONT\s+NO\.)',
     'cells': {'CONS': r'^CONSIGNEE$', 'MARKS': r'^MARKS$', 'PKG': r'^QUANTITY$', 'DESC': r'^DESCRIPTION$',
               'GW': r'^GROSS\s+WEIGHT$', 'MEAS': r'^Measurement$', 'STATUS': r'^STATUS$', 'CONT': r'^CONT\s*NO\.?$'}},
    # UNITED MARINE LOGISTIC (UMAC) 'AMENDMENT OF MANIFEST' (HAHM VN 2026-12-11 หน้า 28) — ตาราง MARKS / NO. OF PKGS /
    # DESCRIPTION OF GOODS / WEIGHT & MEAS. ('1,234.50 KGS.' + '12.000 CBM') ; ใต้ตาราง 'CONSIGNEE :' 'STATUS : CY / CY'
    {'name': 'UNITED MARINE LOGISTIC', 'sig': r'UNITED\s+MARINE\s+LOGISTIC',
     'hdr': {'MARKS': 'MARKS', 'NO. OF PKGS': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'WEIGHT & MEAS.': 'GW'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$', 'STATUS': r'^STATUS\s*:\s*(.+)$', 'CONT': r'^CONTAINER\s*:\s*(.+)$'},
     'stop': r'^(CONSIGNEE|STATUS|WE\s+HEREBY)'},
    # Scan Global Logistics 'CORRECTION INWARD MANIFEST' (HAHM VN 2026-12-11 หน้า 30, แนวนอน) — B/L ที่ 'OB/L NO.:' ;
    # ตาราง BL CHANGE NO. / CONSIGNEE NAME / PACKAGES ('2' + 'PACKAGES' ใต้กัน) / SHIPPING MARKS / DESCRIPTION OF GOODS /
    # G.W./KGS / M3/CBM ; '"ลากตู้"' สีแดงในแถว TOTAL ; ไม่มีเลขตู้ ; หัวตารางชั้นเดียว (คำ 'PACKAGES' ในช่องไม่ใช่หัว)
    {'name': 'SCAN GLOBAL LOGISTICS', 'sig': r'CORRECTION\s+INWARD\s+MANIFEST', 'hdr_tol': 10,
     'hdr': {'BL CHANGE NO.': 'BL', 'CONSIGNEE NAME': 'CONS', 'PACKAGES': 'PKG', 'SHIPPING MARKS': 'MARKS',
             'DESCRIPTION OF GOODS': 'DESC', 'G.W./KGS': 'GW', 'M3/CBM': 'MEAS'},
     'stop': r'^(TOTAL|KINDLY)'},
    # Vanguard Logistics 'Amendment Form' (HAHM VN 2026-12-11 หน้า 45; โลโก้เป็นภาพ — จับจาก 'vanguardlogistics.com') —
    # 'Consignee :' ซ้าย ชื่อตัวใหญ่ขวา ; ตาราง Marks & Nos. / Packages No. & Description of goods / G.W. & Meas(cbm) ;
    # 'STATUS:' + '** CY/CY **'
    {'name': 'VANGUARD LOGISTICS', 'sig': r'vanguardlogistics\.com',
     'hdr': {'Marks & Nos.': 'MARKS', 'Packages No.': 'QTYDESC', '& Description of goods': 'QTYDESC', 'G.W. &': 'GW',
             'Meas(cbm)': 'GW'},
     'rx': {'CONS': r'^Consignee\s*:\s*(.+)$', 'STATUS': r'^STATUS\s*:\s*\**\s*(.+?)\s*\**$'},
     'stop': r'^(STATUS|CONTAINER\s+DEPOSIT|We,|\*+\s*(?:CY|CFS|FCL|LCL)\b)'},
    {'name': 'RENOWN TRANSPORT', 'sig': r'RENOWN\s+TRANSPORT',
     'hdr': {'MARKS & NO.': 'MARKS', 'NO. OF PKGS': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'GROSS WEIGHT / CBM': 'GW'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$', 'STATUS': r'^((?:CY|CFS)\s*[-/]\s*(?:CY|CFS))\b',
            'CONT': r'^(?:CY|CFS)\s*[-/]\s*(?:CY|CFS)\s+(.+)$'},
     'stop': r'^((?:CY|CFS)\s*[-/]\s*(?:CY|CFS)\b|CONSIGNEE|THANKS)'},
    # All-Ways Logistics 'AMENDMENT OF MANIFEST' (KMGY 2026-12-11 หน้า 26) — ตาราง MARKS AND NOS. / NO OF PACKAGES /
    # DESCRIPTIONS / CONSIGNEE ; ใต้ตาราง 'TOTAL GROSS WEIGHT 1,234.00 KGS 12.00 CMB' และ 'STATUS: CY-CY' + ตู้ FreeText
    {'name': 'ALL-WAYS LOGISTICS', 'sig': r'All-?\s*Ways\s+Logistics',
     'hdr': {'MARKS AND NOS.': 'MARKS', 'NO OF': 'PKG', 'DESCRIPTIONS': 'DESC', 'CONSIGNEE': 'CONS'},
     'rx': {'GW': r'TOTAL\s+GROSS\s+WEIGHT\s+([\d,]+(?:\.\d+)?)\s*KGS', 'MEAS': r'KGS\s+([\d,]+(?:\.\d+)?)\s*C(?:BM|MB)\b',
            'STATUS': r'^STATUS\s*:\s*(\S+)'},
     'stop': r'^(TOTAL\s+GROSS|STATUS|In\s+consideration)'},
    {'name': 'LPK GLOBAL TRADE',
     'sig': r'(?=[\s\S]*AMEND\s+THE\s+FOLLOWING\s+MANIFEST\s+AS\s+PER\s+FOLLOWING\s+MARKS)(?=[\s\S]*WEIGHT\s+AND\s+MEAS)',
     'hdr': {'MARKS': 'MARKS', "NO.OF P'KGS": 'PKG', 'DESCRIPTION OF PACKAGES AND GOODS': 'DESC', 'WEIGHT AND MEAS': 'GW'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$', 'CONT': r'^CONTAINER\s*NO\.?\s*:\s*(.+)$'},
     'stop': r'^(CONSIGNEE|CONTAINER|SHIPMENT|WE\s+HEARBY)'},
    # DIMERCO 'AMENDMENT / CONFIRMATION D-O' (HAHM 2026-12-11 หน้า 19) — ช่อง 'Consignee’s Name' ซ้าย ชื่อตัวใหญ่ขวา,
    # ตาราง Marks & No. / Qty & Kind of Package / Description of Goods / G.W. / CBM, 'Container & Seal No.' ใต้ตาราง
    {'name': 'DIMERCO', 'sig': r'AMENDMENT\s*/\s*CONFIRMATION\s+D-?O',
     'hdr': {'Marks & No.': 'MARKS', 'Qty & Kind of': 'PKG', 'Package': 'PKG', 'Description of Goods': 'DESC', 'G.W.': 'GW',
             'CBM': 'MEAS'},
     'rx': {'CONS': r'^Consignee.?s\s+Name\s+(.+)$', 'STATUS': r'^STATUS\s*:\s*(.+)$',
            'CONT': r'^Container\s*&\s*Seal\s*No\.?\s+(.+)$'},
     'row_tol': 7,                   # ชื่อผู้รับตัวใหญ่สูงกว่าป้าย 'Consignee’s Name' 6pt
     # ขอบคอลัมน์ตายตัว: บรรทัดสั้นชิดซ้ายของ DESC ('A-BC') มีจุดกลางใกล้หัว Qty มากกว่า
     'xcuts': [(190, 'MARKS'), (258, 'PKG'), (425, 'DESC'), (485, 'GW'), (1e9, 'MEAS')],
     'stop': r'^(Container\s*&\s*Seal|WE\s+ARE\s+HOLDING)'},
    {'name': 'HELLMANN', 'sig': r'AMEND\s+CONSIGNEE\s+NAME\s+AND\s+DELIVERY\s+ORDER[\s\S]*\bNO\s+PACKAGES\b',
     # รุ่น 2026-12-30: '[ MARKS ]' '[ NO PACKAGES ]' '[ DESCRIPTION OF GOODS ]' และแถว 'GW. 1,234.000 KGS. MEAS 5.678 CBM'
     'hdr': {'MARK': 'MARKS', 'MARKS': 'MARKS', 'NO PACKAGES': 'PKG', 'DESCRIPTION OF GOODS': 'DESC'},
     'img_marks': True,
     'rx': {'GW': r'\bG\.?\s*W\.?\s*:?\s*([\d,]+\.?\d*)', 'MEAS': r'([\d,]+\.\d+)\s*CBM', 'CONS': r'^CONSIGNEE\s*:\s*(.+)$',
            'CONT': r'^CONTAINER\s*NO\.?\s*:\s*(.+)$', 'STATUS': r'^STATUS\s*:\s*(.+)$'},
     'stop': r'^(G\.?\s*W\b|[\d,.]+\s*CBM|CONSIGNEE|CONTAINER|STATUS)'},
    # CNEE/STATUS เป็นป้ายบนหัวจดหมาย; G.W./MEAS เป็นแถว 'G.W.: … KGS.  MEAS: … CBMS.' ใต้ตาราง
    {'name': 'T.V.L. GLOBAL LOGISTICS', 'sig': r'T\.V\.L\.\s*GLOBAL\s+LOGISTICS|\bMN\s+LOGISTICS\s+SOLUTION',   # 2026-11-03 DONGJIN 0153S
     'hdr': {'MARKS & NOS': 'MARKS', 'PACKAGES': 'PKG', 'DESCRIPTION': 'DESC'},
     'rx': {'GW': r'G\.W\.\s*:\s*([\d,]+\.?\d*)', 'MEAS': r'MEAS\s*:\s*([\d,]+\.?\d*)',
            'CONS': r'^CNEE\s*:\s*(.+)$', 'STATUS': r'^STATUS\s*:\s*(.+?)(?:\s+SHED\s*:.*)?$'},
     'stop': r'^(G\.W\.|MEAS|WE HE)'},
    # GEODIS 'Sea Freight Summary Manifest' (แนวนอน): Ship No / Wgt-Vol-Pkg / Consignee / Origin / Dest / Goods Description /
    # Marks & Numbers — ลำดับคอลัมน์ต่างจาก Star Concord ; STATUS เป็นบรรทัด "1 x 20'GP // ลากตู้ - CY" ใต้ตาราง (2026-12-30)
    {'name': 'GEODIS', 'sig': r'^(?=[\s\S]*\bGEODIS\b)(?=[\s\S]*Sea\s+Freight\s+Summary\s+Manifest)',
     'hdr': {'SHIP NO': 'REMARK', 'WGT / VOL / PKG': 'PKG', 'CONSIGNEE': 'CONS', 'GOODS DESCRIPTION': 'DESC', 'MARKS & NUMBERS': 'MARKS'},
     'xcuts': [(96, 'REMARK'), (201, 'PKG'), (353, 'CONS'), (435, 'REMARK'), (642, 'DESC'), (1e9, 'MARKS')],
     'stop': r'^(Received|Total)'},
    # NIMBLE 'CONFIRMATION D-O / AMENDMENT': ป้ายหัวจดหมาย REF BL NO. / STATUS / CONSIGNEE + ตาราง 5 ช่อง (น้ำหนัก/ปริมาตรไม่มีหน่วย)
    # MARKS มีบรรทัด 'G.W. :' / 'N.W. :' เป็นส่วนหนึ่งของเครื่องหมาย (2026-12-30)
    {'name': 'NIMBLE LOGISTICS', 'sig': r'NIMBLE\s+LOGISTICS',
     'hdr': {'MARK & NO.S': 'MARKS', 'NO.OF PACKAGES': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'GROSS WEIGHT': 'GW', 'MEASUREMENT': 'MEAS'},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$', 'STATUS': r'^STATUS\s*:\s*(.+)$'},
     'xcuts': [(197, 'MARKS'), (277, 'PKG'), (412, 'DESC'), (487, 'GW'), (1e9, 'MEAS')],
     'skip': r'^\((?:KGS?|CBM|M3)', 'stop': r'^(CONTAINER\s*NO|SEAL\s*NO)'},
    # Star Concord 'Sea Freight Summary Manifest' (แนวนอน) — ตาราง Bill Number / Wgt-Vol-Pkg / Consignee / Origin /
    # Dest / Mark / Goods Description ; ใต้ตาราง 'STATUS:CY/CY' และ 'Cargo movement = 7' แถวเดียวกัน
    {'name': 'STAR CONCORD', 'sig': r'Sea\s+Freight\s+Summary\s+Manifest',     # 2026-11-24 SAWASDEE VEGA 2614S
     'hdr': {'BILL NUMBER': 'BL', 'WGT / VOL / PKG': 'PKG', 'CONSIGNEE': 'CONS', 'ORIGIN': 'REMARK', 'DEST': 'REMARK',
             'MARK': 'MARKS', 'GOODS DESCRIPTION': 'DESC'},
     'rx': {'STATUS': r'STATUS\s*:\s*([A-Z]+(?:\s*/\s*[A-Z]+)?)', 'MOVEMENT': r'Cargo\s*movement\s*[=:]?\s*([0-9A-Z])\b'},
     'stop': r'^(Total Shipments|NOTIFY PARTY|Container No)'},
    # NEW HANYUAN — ตาราง MARKS / NO. OF PKGS. / DESCRIPTION ; ใต้ตาราง 'CNEE : …', 'G.W. : … KGS / … CBM', 'STATUS : …'
    {'name': 'NEW HANYUAN LOGISTICS', 'sig': r'NEW\s+HANYUAN\s+LOGISTICS',   # 2026-11-24 SAWASDEE VEGA 2614S
     'hdr': {'MARKS': 'MARKS', 'NO. OF PKGS.': 'PKG', 'DESCRIPTION': 'DESC'},
     'rx': {'CONS': r'^CNEE\s*:\s*(.+)$', 'GW': r'([\d,]+\.\d+)\s*KGS', 'MEAS': r'([\d,]+\.\d+)\s*CBM',
            'STATUS': r'^STATUS\s*:\s*(.+)$'},
     'stop': r'^(CNEE|G\.W\.|STATUS|WE HEREBY)'},
    # NIPPON EXPRESS — ตาราง SHIPPING MARKS / QUANTITY & DESCRIPTIONS / CONSIGNEE ; คอลัมน์กลางพิมพ์ป้าย 'PKG:' 'W/T:'
    # 'M/M:' กับตัวเลข/หน่วยเป็นชิ้นแยก (อ่านด้วย rx แล้วข้ามชิ้นเหล่านั้น) ; DESC 'DESCRIPTION AS PER ATTACHED' =
    # หน้า 'ATTACHED SHEET (DESCRIPTION)' ที่ตามมา ; B/L ย่อยลูกค้าพิมพ์ตัวอักษรสีแดงต่อท้าย M-B/L ('A')
    {'name': 'NIPPON EXPRESS', 'sig': r'NIPPON\s+EXPRESS\s+LOGISTICS',       # 2026-11-24 SAWASDEE VEGA 2614S
     'hdr': {'SHIPPING MARKS': 'MARKS', 'QUANTITY & DESCRIPTIONS': 'DESC', 'CONSIGNEE': 'CONS'},
     'skip': r'^((PKG|W/T|M/M)\s*:?|[\d,.]+|KGS?|M3|CBM|PACKAGES?|PALLETS?|CARTONS?|CASES?|BOX(ES)?)$',
     'rx': {'PKG': r'PKG\s*:\s*(\d[\d,]*\s+[A-Z]+)', 'GW': r'W/T\s*:\s*([\d,]+\.?\d*)',
            'MEAS': r'M/M\s*:\s*([\d,]+\.?\d*)', 'STATUS': r'^SERVICE TYPE\s*:\s*(.+)$'},
     'stop': r'^(TOTAL|WE HEREBY)'},
    # SINTOP — หัวตาราง 'MARKS : NO. OF PKGS. DESCRIPTION OF GOODS G.W.' เป็นข้อความบรรทัดเดียว → แบ่งด้วยขอบซ้าย x
    {'name': 'SINTOP INTERNATIONAL', 'sig': r'SINTOP\s+INTERNATIONAL',        # 2026-11-24 SAWASDEE VEGA 2614S
     'hdr': {},
     'bands': {'hdr': r'^MARKS\s*:', 'cols': [(110, 'MARKS'), (185, 'PKG'), (400, 'DESC'), (1e9, 'GWM')]},
     'rx': {'CONS': r'^CONSIGNEE\s*:\s*(.+)$', 'STATUS': r'^STATUS\s*:\s*(.+)$',
            'GW': r'([\d,]+\.\d+)\s*KGS', 'MEAS': r'([\d,]+\.\d+)\s*CBM'},
     'stop': r'^(CONSIGNEE|BEST REGARDS|_{5,})'},
    # Maxtop — 'AMENDMENT OF MANIFEST' หัว MBL NO / HBL NO ; ตาราง MARKS / NO OF P'KGS. / DESCRIPTION OF GOODS ;
    # ใต้ตาราง 'CONSIGNEE NAME:', 'STATUS : CY/CY', 'CONTAINER NO :', 'GW : … KGS', 'CBM : … CBM'
    {'name': 'MAXTOP LOGISTICS', 'sig': r'Maxtop\s+Logistics',               # 2026-11-24 DONGJIN CONFIDENT 0154S
     'hdr': {'MARKS': 'MARKS', "NO OF P’ KGS.": 'PKG', "NO OF P' KGS.": 'PKG', 'DESCRIPTION OF GOODS': 'DESC'},
     'rx': {'CONS': r'^CONSIGNEE\s*NAME\s*:\s*(.+)$', 'STATUS': r'^STATUS\s*:\s*(.+)$',
            'GW': r'^GW\s*:\s*([\d,]+\.?\d*)', 'MEAS': r'^CBM\s*:\s*([\d,]+\.?\d*)'},
     'stop': r'^(CONSIGNEE|STATUS|CONTAINER|GW\b|CBM\b|\*)'},
    # FUKUYAMA GRAND / INTERCOSPED (โปรแกรมเดียวกัน) — 'WE SHALL BE OBLIGED IF YOU KINDLY AMEND THE FOLLOWING MANIFEST';
    # ตาราง MARKS / NO.OF PACKAGES / DESCRIPTION OF GOODS / GROSS WEIGHT / MEASUERMENT ; 'CNEE :', 'STATUS * CY *'
    {'name': 'FUKUYAMA / INTERCOSPED', 'sig': r'KINDLY AMEND THE FOLLOWING MANIFEST AS PER FOLLOWING',  # 2026-11-24 SWMM 2611S
     'hdr': {'MARKS': 'MARKS', 'NO.OF PACKAGES': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'GROSS WEIGHT': 'GW',
             'MEASUERMENT': 'MEAS', 'MEASUREMENT': 'MEAS'},
     'rx': {'CONS': r'^CNEE\s*:?\s*(.+)$', 'STATUS': r'^STATUS\s*:?\s*\**\s*(.+?)\s*\**$'},
     'stop': r'^(CNEE|CTN|STATUS|WE HEREBY)'},
    # GENIUS INTERFREIGHT — 'CONSIGNEE NAME :' กึ่งกลาง ชื่ออยู่บรรทัดล่าง ; ตาราง MARKS / NO.OF PACKAGE /
    # DESCRIPTION OF GOODS (2 คอลัมน์ย่อย x266 และ x407) / WEIGHT ('3,783.00' 'KGS' / '27.600' 'CBM' เป็นชิ้นแยก)
    {'name': 'GENIUS INTERFREIGHT', 'sig': r'GENIUS\s+INTERFREIGHT',          # 2026-11-25 SWMM 2611S
     'hdr': {},
     'bands': {'hdr': r'^MARKS$', 'cols': [(160, 'MARKS'), (255, 'PKG'), (430, 'DESC'), (1e9, 'GWM')]},
     'skip': r'^(\*+|\*+\s*\S*\s*ช.*|GENIUS INTERFREIGHT.*)$',
     'rx': {'GW': r'([\d,]+\.\d+)\s*KGS', 'MEAS': r'([\d,]+\.\d+)\s*CBM'},
     'stop': r'^(แจ้ง|CTNR|Thanks)'},
    {'name': 'HIPPO LOGISTICS', 'sig': r'HIPPO\s+LOGISTICS',          # 2026-11-03 DONGJIN CONFIDENT 0153S
     'hdr': {'MARKS': 'MARKS', 'NO.OF PKGS.': 'PKG', 'DESCRIPTION OF GOODS': 'DESC', 'GROSS WEIGHT': 'GW'},
     'rx': {'STATUS': r'^STATUS\s*:\s*(.+)$', 'CONS': r'^CONSIGNEE\s*:\s*(.+)$'},
     'stop': r'^(YOURS|THANK)'},
]


def _rows(lines, tol=4):
    """รวมบรรทัดที่อยู่ระดับเดียวกัน (|Δy| ≤ tol) เป็นแถวข้อความเดียว เรียงซ้าย→ขวา"""
    out = []
    for l in sorted(lines, key=lambda l: (l['y'], l['x'])):
        if out and abs(l['y'] - out[-1][0]) <= tol:
            out[-1][1].append(l)
        else:
            out.append((l['y'], [l]))
    return [' '.join(re.sub(r'\s+', ' ', o['t']).strip() for o in sorted(ls, key=lambda o: o['x'])) for _, ls in out]


def _apply_rx(pf, rec, body):
    rows = _rows(body, pf.get('row_tol', 4))
    # ค่าหลายบรรทัด: regex บนทุกแถวต่อกันด้วย '\n' (EXIM 'COMMODITY' 2 บรรทัด — DJCF 2026-12-17)
    for k, pat in pf.get('rx_ml', {}).items():
        m = re.search(pat, '\n'.join(rows), re.I | re.M | re.S)
        if m:
            v = re.sub(r'\s+', ' ', m.group(1)).strip()
            if k == 'DG':                       # ช่อง 'Class' | 'UN' ของฟอร์ม → 'CLASS 9 UN 3082'
                rec['dg'] = be.find_dg('CLASS {} UN {}'.format(*v.split()))
                continue
            rec[{'DESC': 'desc', 'CONS': 'cons'}.get(k, 'marks')] = v
    for k, pat in pf.get('rx', {}).items():
        v = next((m.group(1).strip() for r in rows for m in [re.search(pat, r, re.I)] if m), None)
        if not v:
            # ป้ายนี้ไม่อยู่ในหน้านี้ — ค่าที่ตัวอ่านจดหมายทั่วไปเดาไว้ (เช่น '… ROLL/2,090.41 KGS' ในรายละเอียด) ไม่ใช่ค่าจริง
            # ล้างทิ้งให้หน้าถัดไปของ B/L เดียวกันเติม (Worldwide Logistics, VN 2026-11-30)
            if k in pf.get('rx_clear', ()):
                rec['gw' if k == 'GW' else 'meas'] = None
            continue
        if k in ('GW', 'MEAS'):
            rec['gw' if k == 'GW' else 'meas'] = be.num(v)
        elif k == 'CONS':
            rec['cons'] = v
        elif k == 'STATUS':
            rec['status_raw'] = clean_status([v])
        elif k == 'PKG':
            rec['pkgs'], rec['pkgtype'] = split_pkg(v)
        elif k == 'MOVEMENT':                              # 'Cargo movement = 7' (Star Concord)
            rec['movement_raw'] = v.upper()
        elif k == 'MARKS':                                 # KUS 2026-11-30 (KODAI)
            rec['marks'] = v
        elif k == 'DESC':
            rec['desc'] = v
        elif k == 'CONT':
            c = conts_in(v)
            if c:
                rec['cont'] = ';'.join(c)


def _e0(t):
    """OCR อ่านเลข 0 เป็น 'e' ในรหัสที่มีตัวเลข ('ABC1234567e1', 'INV2611-1e4F') → 0"""
    return re.sub(r'(?<=\d)[eo](?=\d)', '0', t)


def _apply_img_table(rec, body):
    """ตารางสินค้าที่ลูกค้าวางเป็น "ภาพ" (สกรีนช็อต B/L) ทับจดหมาย — อ่านจาก OCR ของภาพ (WIDE LOGISTICS, KUS 2026-11-30)
       คอลัมน์ตามสัดส่วนความกว้างภาพ: MARKS ซ้าย ~25% / จำนวน+รายละเอียด กลาง / G.W. (KGS) / MEAS. (CBM) ขวา"""
    il = [l for l in body if l.get('img_ocr')]
    if not il:
        return
    x0 = min(l['x'] for l in il)
    x1 = max(l['x1'] for l in il)
    w = max(x1 - x0, 1)
    txt = [l['t'] for l in il]
    # OCR ในภาพ: 0 → e/o/O/D, 5 → s/S ('40. esecBM' = 40.050 CBM)
    for f, rx in (('gw', r'([\d,]+\.\s*[\deoODsS]+?)\s*KG'), ('meas', r'([\d,]+\.\s*[\deoODsS]+?)\s*c?C?BM')):
        v = next((m.group(1) for t in txt for m in [re.search(rx, t)] if m), None)
        if v:
            rec[f] = be.num(re.sub(r'[eoOD]', '0', re.sub(r'[sS]', '5', v.replace(' ', ''))))
    mid = sorted((l for l in il if x0 + 0.25 * w <= l['x'] < x0 + 0.72 * w), key=lambda l: (round(l['y']), l['x']))
    left = sorted((l for l in il if l['x'] < x0 + 0.25 * w and l['y'] > min(o['y'] for o in il) + 3),
                  key=lambda l: (round(l['y']), l['x']))
    pk = next((m for l in mid for m in [_OCR_PKG_RE.search(l['t'])] if m), None)
    if pk:
        rec['pkgs'], rec['pkgtype'] = split_pkg(f'{pk.group(1)} {pk.group(2)}')
    # VN 2026-11-30 หน้า 40 (ภาพ ARRIVAL NOTICE ทั้งช่องสินค้า): หัวช่องเล็ก ('Kind of packages description of goods',
    # 'NO of contai ners or pkgs'), '& WEIGHT', โน้ตลูกค้า 'PICK UP D/O BKK', ช่องจำนวนที่ OCR อ่านเลขผิด ('1k PALLET')
    _dhdr = re.compile(r"SHIPPER|SAID\s*TO|AID\s*TO|^INV\s*NO|\bOF\s*$|COUNT|KIND\s*OF\s*PACK|CONTAI\s*$|NERS\s*OR|"
                       r"^\W*&?\s*WEIGHT\s*$|PICK\s*UP|^\W*\S{1,3}\s+(?:PALLETS?|CARTONS?|CTNS?|PACKAGES?|PKGS?|CASES?|BAGS?)\s*$", re.I)
    desc = [_e0(l['t']).lstrip(': ') for l in mid if not _dhdr.search(l['t'])
            and not _OCR_PKG_RE.match(l['t']) and len(re.sub(r'[^A-Z0-9]', '', l['t'].upper())) >= 3]
    if desc:
        rec['desc'] = ' '.join(desc)
    marks = []
    for l in left:
        if re.match(r'^\s*//|CONTAINER\s*NO', l['t'], re.I):
            break
        if CONT2_RE.search(l['t'].upper()) or re.search(r'SEAL\s*NO|MAR\w*\s*AND|RUNBER|NUMBER', l['t'], re.I) \
                or re.fullmatch(r"[0-9EOLI]{1,2}X[0-9EOLI]{1,2}\W*(?:DC|GP|HC|HQ)", nospace(l['t']).upper()):
            continue                    # แถวตู้ 'HALU… 404486 COC' / หัว 'Marks and numbers' / '01X20'DC'
        if re.search(r'MAR?[KH]S?\s*AN|NUMBE', l['t'], re.I) or re.fullmatch(r"\S*[GH][PQ]?X\d+(?:,\s*\S*X\d+)*", nospace(l['t'])) \
                or re.fullmatch(r'\S{0,4}\s*(?:PALLETS?|CARTONS?|CTNS?|PACKAGES?|PKGS?|CASES?|BAGS?|DRUMS?|ROLLS?)',
                                l['t'].strip(), re.I):
            continue                    # หัวคอลัมน์ / '40HQX1' / ช่องจำนวนที่ล้นเข้ามา ('5 PALLETS')
        marks.append(l['t'])
    if marks:
        rec['marks'] = ' '.join(marks)


def _apply_blocks(pf, rec, body):
    """ป้าย + ค่าใต้ป้าย (MJ LOGISTICS, KUS 2026-11-30): ค่าของป้าย = ข้อความหลังป้ายในบรรทัดเดียวกัน + บรรทัดใต้ป้าย
       จนถึงป้ายถัดไปในคอลัมน์เดียวกัน (คอลัมน์ขวา = x ≥ pf['split'])"""
    split = pf.get('split', 10 ** 6)
    col = lambda l: l['x'] >= split
    labs = sorted(((k, l) for l in body for k, rx in pf['blocks'].items() if re.match(rx, l['t'].strip(), re.I)),
                  key=lambda kl: kl[1]['y'])
    allrx = list(pf['blocks'].values())
    is_lab = lambda l: any(re.match(rx, l['t'].strip(), re.I) for rx in allrx)
    got = {}
    # 'bstop' = บรรทัดที่เลิกอ่านค่า (ท้ายจดหมาย 'WE HEREBY…' — ASAP, CHBA 2026-12-01)
    bstop = min((l['y'] for l in body if pf.get('bstop') and re.match(pf['bstop'], l['t'].strip(), re.I)), default=10 ** 6)
    for k, lab in labs:
        nxt = min([o['y'] for _, o in labs if col(o) == col(lab) and o['y'] > lab['y'] + 2] + [bstop])
        vals = []
        after = re.sub(pf['blocks'][k], '', lab['t'].strip(), flags=re.I).strip(' :')
        if after:
            vals.append(after)
        for o in sorted(body, key=lambda o: (round(o['y']), o['x'])):
            if o is lab or is_lab(o) or col(o) != col(lab):
                continue
            same_row = abs(o['y'] - lab['y']) <= 6 and o['x'] > lab['x']
            if same_row or (lab['y'] + 2 < o['y'] < nxt - 2 and o['x'] >= lab['x'] - 5):
                vals.append(o['t'].strip())
        if vals and not (pf.get('bfirst') and k in got):
            got[k] = vals
    if got.get('CONS'):
        rec['cons'] = company_name(got['CONS'])
    if got.get('MARKS'):
        rec['marks'] = ' '.join(got['MARKS'])
    if got.get('DESC'):
        rec['desc'] = ' '.join(got['DESC'])
    if got.get('PKG'):
        m = re.search(r'([\d,]+)\s*([A-Z()\']+[A-Z()])\s*$', ' '.join(got['PKG']), re.I)
        if m:
            rec['pkgs'], rec['pkgtype'] = split_pkg(f'{m.group(1)} {m.group(2)}')
    for k, f in (('GW', 'gw'), ('MEAS', 'meas')):
        n = next((m.group(0) for t in got.get(k, []) for m in [re.search(r'[\d,]+(?:\.\d+)?', t)] if m), None)
        if n:
            rec[f] = be.num(n)
    if got.get('STATUS'):
        rec['status_raw'] = clean_status([' '.join(got['STATUS'])])
    if got.get('CONT'):
        c = conts_in(*got['CONT'])
        if c:
            rec['cont'] = ';'.join(c)
    return bool(got)


CUR_DOC = [None]              # เอกสาร ENTER ที่กำลังอ่าน (โปรไฟล์ 'cells' ใช้เส้นตารางของหน้า)


def _hrules(page_no):
    """ตำแหน่ง y ของเส้นแนวนอนยาว (เส้นตาราง) ในหน้า"""
    doc = CUR_DOC[0]
    if doc is None or not page_no:
        return []
    ys = []
    try:
        for dr in doc[page_no - 1].get_drawings():
            for it in dr.get('items') or []:
                if it[0] == 'l' and abs(it[1].y - it[2].y) < 1 and abs(it[1].x - it[2].x) > 80:
                    ys.append(it[1].y)
                elif it[0] == 're' and it[1].width > 80:
                    r = it[1]
                    ys += [r.y0, r.y1] if r.height > 2 else [(r.y0 + r.y1) / 2]
    except Exception:
        return []
    return sorted(set(round(y, 1) for y in ys))


def _apply_cells(pf, rec, body):
    """ตาราง 2 ช่อง 'ป้าย | ค่า' (db group, Expeditors — VN 2026-11-30): ป้ายอยู่ซ้าย (x < vx) กลางแนวตั้งของช่อง,
       ค่าหลายบรรทัดอยู่ขวา — ค่าของป้าย = บรรทัดขวาที่อยู่ระหว่างเส้นตารางเส้นเดียวกับป้าย
       (ไม่มีเส้นตาราง: แบ่งกลุ่มบรรทัดขวาด้วยช่องว่าง > 15pt แล้วใช้กลุ่มที่คร่อมแนวป้าย) ; ค่าที่พิมพ์ต่อท้ายป้ายในบรรทัดเดียวกันก็นับ"""
    vx = pf.get('vx', 190)
    hr = _hrules((rec.get('pages') or [None])[0])
    labs = [(k, l) for l in body if l['x'] < vx for k, rx in pf['cells'].items() if re.match(rx, l['t'].strip(), re.I)]
    vals = sorted((l for l in body if l['x'] >= vx), key=lambda l: (l['y'], l['x']))
    groups, cur = [], []
    for l in vals:
        if cur and l['y'] - cur[-1]['y'] > 15:
            groups.append(cur)
            cur = []
        cur.append(l)
    if cur:
        groups.append(cur)
    got = {}
    for k, lab in labs:
        cy = lab['y'] + 4
        out = []
        after = re.sub(pf['cells'][k], '', lab['t'].strip(), flags=re.I).strip(' :')
        if after:
            out.append(after)
        up = max((y for y in hr if y < cy - 1), default=None)
        dn = min((y for y in hr if y > cy + 1), default=None)
        # ช่องสูงเกิน 300pt ใช้ได้ถ้าไม่มีป้ายอื่นอยู่ในช่องเดียวกัน (Expeditors SHIPPING MARK 40 บรรทัด, SWVG 2026-12-18)
        if up is not None and dn is not None and (dn - up < 300 or not any(
                o is not lab and up < o['y'] + 4 < dn for _, o in labs)):
            out += [l['t'].strip() for l in vals if up < l['y'] + 4 < dn]
        else:
            g = next((g for g in groups if g[0]['y'] - 6 <= lab['y'] <= g[-1]['y'] + 6), None)
            if g:
                out += [l['t'].strip() for l in g]
        if out:
            got.setdefault(k, out)
    if got.get('CONS'):
        rec['cons'] = company_name(got['CONS'])
    if got.get('MARKS'):
        rec['marks'] = ' '.join(got['MARKS'])
    if got.get('DESC'):
        rec['desc'] = ' '.join(got['DESC'])
    if got.get('PKG'):
        m = re.search(r'([\d,]+)\s*([A-Z()\']+[A-Z()])', ' '.join(got['PKG']), re.I)
        if m:
            rec['pkgs'], rec['pkgtype'] = split_pkg(f'{m.group(1)} {m.group(2)}')
    for k, f in (('GW', 'gw'), ('MEAS', 'meas')):
        n = next((m.group(0) for t in got.get(k, []) for m in [re.search(r'\d[\d,]*(?:\.\d+)?', t)] if m), None)
        if n:
            rec[f] = be.num(n)
    if got.get('STATUS'):
        rec['status_raw'] = clean_status([' '.join(got['STATUS'])])
    if got.get('CONT'):
        c = conts_in(*got['CONT'])
        if c:
            rec['cont'] = ';'.join(c)
    return bool(got)


def _apply_spaced(pf, rec, body):
    labels = {k.upper(): v for k, v in pf['hdr'].items()}
    split = lambda t: [s.strip() for s in re.split(r'\s{2,}', t) if s.strip()]
    hl = next((l for l in body if sum(s.upper() in labels for s in split(l['t'])) >= 3), None)
    if not hl:
        return False
    cols = [labels[s.upper()] for s in split(hl['t']) if s.upper() in labels]
    parts = {}
    for l in sorted((o for o in body if o['y'] > hl['y'] + 3), key=lambda o: (round(o['y']), o['x'])):
        if re.match(pf['stop'], l['t'].strip(), re.I):
            break
        toks = split(l['t'])
        if len(toks) == 1 and l['x'] < hl['x'] + 30 and not parts.get('PKG'):
            parts.setdefault('MARKS', []).append(toks[0])     # MARKS บรรทัดแยก ชิดซ้าย
            continue
        for k, t in zip(cols[-len(toks):], toks):              # จับคู่จากขวา
            parts.setdefault(k, []).append(t)
    if parts.get('MARKS'):
        rec['marks'] = ' '.join(parts['MARKS'])
    if parts.get('DESC'):
        rec['desc'] = ' '.join(parts['DESC'])
    if parts.get('PKG'):
        rec['pkgs'], rec['pkgtype'] = split_pkg(parts['PKG'][0])
    for k, f in (('GW', 'gw'), ('MEAS', 'meas')):
        n = next((m.group(0) for t in parts.get(k, []) for m in [re.match(r'^[\d,]+(?:\.\d+)?', t)] if m), None)
        if n:
            rec[f] = be.num(n)
    return True


def _assign_parts(rec, parts):
    """ค่าที่แยกตามคอลัมน์ของโปรไฟล์ → ช่องของ rec"""
    if parts.get('CONS'):
        cl = []
        for t in parts['CONS']:                      # ชื่อตัดคำท้ายบรรทัด ('…SYSTEM' + 'S') ต่อกลับไม่เว้นวรรค
            if cl and len(t) <= 2 and t.isalpha():
                cl[-1] += t
            elif cl and re.fullmatch(r'\((?:HEAD\s*OFFICE|BRANCH[^)]*|สำนักงานใหญ่)\)', t, re.I):
                cl[-1] += t                          # '…CO., LTD.' + '(HEAD OFFICE)' (Sahathai, SWDN 2026-11-27)
            else:
                cl.append(t)
        rec['cons'] = company_name(cl)
    if parts.get('MARKS'):
        rec['marks'] = ' '.join(parts['MARKS'])
    if parts.get('DESC'):
        rec['desc'] = ' '.join(parts['DESC'])
        # เลขตู้ในคอลัมน์รายละเอียด 'SKLU0000000 (20GP)' (DSV WT & DIMS, KUS 2026-11-30) → ย้ายไปช่องตู้
        cm = re.findall(r'[A-Z]{3}[UJZ]\d{7}(?=\s*\(\d{2}[A-Z]{0,2}\))', rec['desc'])
        if cm:
            rec['desc'] = re.sub(r'\s*[A-Z]{3}[UJZ]\d{7}\s*\(\d{2}[A-Z]{0,2}\)', '', rec['desc']).strip()
            rec['cont'] = ';'.join(dict.fromkeys([c for c in (rec.get('cont') or '').split(';') if c] + cm))
    if parts.get('PKG'):
        rec['pkgs'], rec['pkgtype'] = split_pkg(' '.join(parts['PKG']))
    for k, f in (('GW', 'gw'), ('MEAS', 'meas')):
        n = next((m.group(0) for t in parts.get(k, []) for m in [re.match(r'^[\d,]+(?:\.\d+)?', t.strip())] if m), None)
        if n:
            rec[f] = be.num(n)


def _profile_for(lines):
    txt = ' '.join(l['t'] for l in lines)
    return next((pf for pf in FORM_PROFILES if re.search(pf['sig'], txt, re.I)), None)


_AS_ATT_ONLY = re.compile(r'[\s*=.\-–]*AS\s*PER\s*ATTACHED(?:\s*SHEETS?)?[\s*=.\-–]*', re.I)


def _attached_sheet_text(lines, bl):
    """ใบแนบ '== AS PER ATTACHED SHEET ==' แผ่นเดียวของ B/L เดียว: หัวเรื่อง + 'B/L NO …' (+ CNEE / MARK) แล้วเป็นข้อความล้วน
       (ไม่มีหัวตาราง) — คืนข้อความใต้หัว หรือ '' ถ้าไม่ใช่ใบแบบนี้ (KMBK 2026-12-29)"""
    ls = sorted(lines, key=lambda l: (round(l['y'] / 4), l['x']))
    ti = next((l for l in ls[:8] if re.fullmatch(r'[\s*=\-–]*(?:AS\s*PER\s*)?ATTACHED\s*SHEET[\s*=\-–]*', l['t'], re.I)), None)
    bi = next((l for l in ls[:8] if re.match(r'\W*B\s*/?\s*L\s*NO', l['t'], re.I) and bl in nospace(l['t'])), None)
    if not ti or not bi or any(re.match(r'\W*(?:DESCRIPTION|GROSS|QUANTITY|NO\.?\s*OF|MEAS)', l['t'], re.I) for l in ls):
        return ''
    y = max(ti['y'], bi['y'])
    hd = [l['y'] for l in ls if re.fullmatch(r'\W*(?:SHIPPING\s*)?MARKS?(?:\s*(?:&|AND)\s*N(?:O|UMBER)S?\.?)?\W*', l['t'], re.I)]
    y = max([y] + [h for h in hd if h - y < 200])
    return ' '.join(l['t'].strip() for l in ls if l['y'] > y + 4 and not re.match(r'\W*(?:CNEE|CONSIGNEE|PAGE)\b', l['t'], re.I))


def _use_attached_sheet(e, txt, p, mf=None):
    """แทน 'AS PER ATTACHED SHEET' ใน MARKS (หรือ DESC) ด้วยข้อความของใบแนบ ; mf = ใบสแกน (OCR): ใช้เฉพาะเมื่อ 30 ตัวแรก
       ตรงกับ MF — ไม่ตรงอาจเป็น OCR อ่านเพี้ยน จึงคงสีส้มให้ตรวจใบแนบด้วยตา"""
    k = next((k for k in ('marks', 'desc') if _AS_ATT_ONLY.fullmatch(str(e.get(k) or ''))), None)
    if not txt or not k:
        return
    if mf is not None:
        an = lambda s: re.sub(r'[^A-Z0-9]', '', str(s or '').upper())
        pre = an(re.split(r'\*?\s*AS\s*PER\s*A', str(mf.get(k) or ''), flags=re.I)[0])[:30]
        if len(pre) < 6 or not an(txt).startswith(pre):
            return
    e[k] = txt
    e['pages'] = sorted(set(e['pages'] + [p]))
    e['cons_note'] = (e.get('cons_note', '') + ' ; ' if e.get('cons_note') else '') + \
        f"{'MARKS' if k == 'marks' else 'DESC.'} ใช้ข้อความในใบแนบ หน้า {p}" + (' (สแกน อ่านด้วย OCR)' if mf is not None else '')


def _attached_img_desc(e, lines, ol, p):
    """ใบแนบ 'ATTACHED SHEET' ที่หัว DESCRIPTION เป็นข้อความ แต่รายละเอียดเป็นภาพ (ASIA FORWARDING — HAHM 2026-12-11
       หน้า 8): ENTER พิมพ์ DESC 'AS PER ATTACHED SHEET' → ใช้ OCR ของภาพใต้หัว DESCRIPTION แทน (แถวสีส้ม ตรวจด้วยตา)"""
    if not re.match(r'\*?\s*AS\s*PER\s*ATTACHED', e.get('desc') or '', re.I):
        return
    if not any(re.fullmatch(r'ATTACHED\s+SHEETS?', l['t'].strip(), re.I) for l in lines):
        return
    hd = next((l for l in lines if re.fullmatch(r'DESCRIPTIONS?(?:\s+OF\s+GOODS)?\s*:?', l['t'].strip(), re.I)), None)
    if not hd:
        return
    body = [l for l in sorted(ol, key=lambda l: (round(l['y']), l['x'])) if l['y'] > hd['y'] + 8]
    txt = ' '.join(re.sub(r'\s+', ' ', l['t']).strip() for l in body).strip()
    if not txt:
        return
    e['attached_text'] = e.get('desc')
    e['desc'] = txt
    e.pop('desc_full', None)
    IMG_OCR_PAGES.add(p)


def _img_marks_lines(pg, lines, pf):
    """MARKS ที่ลูกค้าวางเป็นภาพ (Hellmann 2026-12-08): OCR ภาพที่อยู่ในคอลัมน์ MARKS ใต้หัวตาราง เป็นบรรทัด img_ocr
       — หน้านั้นเข้า IMG_OCR_PAGES (แถวสีส้ม ตรวจด้วยตา)."""
    _sp = lambda s: re.sub(r'\s+', ' ', s).strip().upper()
    labels = {_sp(k): v for k, v in pf['hdr'].items()}
    hdr = {}
    for l in sorted(lines, key=lambda l: l['y']):
        k = labels.get(_sp(l['t']))
        if k and k not in hdr:
            hdr[k] = l
    if 'MARKS' not in hdr or len(hdr) < 2:
        return []
    hy = hdr['MARKS']['y']
    cen = {k: (h['x'] + h['x1']) / 2 for k, h in hdr.items()}
    stop_y = min((l['y'] for l in lines if l['y'] > hy + 3 and re.match(pf['stop'], l['t'].strip(), re.I)), default=1e9)
    rects = []
    for im in pg.get_image_info():
        r = pymupdf.Rect(im['bbox'])
        cx = (r.x0 + r.x1) / 2
        if r.y0 > hy and r.y1 < stop_y + 5 and min(cen, key=lambda k: abs(cen[k] - cx)) == 'MARKS':
            rects.append(r)
    if not rects:
        return []
    ol = [l for l in ocr_page(pg) if any(r.x0 - 2 <= (l['x'] + l['x1']) / 2 <= r.x1 + 2 and r.y0 - 2 <= l['y'] + 4 <= r.y1 + 2
                                         for r in rects)]
    if ol:
        IMG_OCR_PAGES.add(pg.number + 1)
    return [dict(l, img_ocr=True) for l in ol]


def apply_profile(rec, lines, annots):
    """อ่านตารางสินค้าตามโปรไฟล์ของเจ้านั้น แล้วเขียนทับค่าที่ตัวอ่านจดหมายทั่วไปอ่านได้"""
    pf = _profile_for(lines)
    if not pf:
        return rec
    body = [l for l in lines if not in_annot(l, annots)]
    if pf.get('status'):
        st = next((m.group(1) for l in body for m in [re.search(pf['status'], l['t'].strip(), re.I)] if m), None)
        if st:
            rec['status_raw'] = clean_status([st])
    if pf.get('img_table') and any(l.get('img_ocr') for l in body):
        _apply_img_table(rec, body)
        _apply_rx(pf, rec, body)
        rec['combined_text'] = False
        rec['profile'] = pf['name']
        return rec
    if pf.get('blocks'):
        if _apply_blocks(pf, rec, body):
            rec['combined_text'] = False
            rec['profile'] = pf['name']
        if pf.get('rx'):
            _apply_rx(pf, rec, body)
        return rec
    if pf.get('cells'):
        if _apply_cells(pf, rec, body):
            rec['combined_text'] = False
            rec['profile'] = pf['name']
        return rec
    if pf.get('mode') == 'spaced':
        if _apply_spaced(pf, rec, body):
            rec['combined_text'] = False
            rec['profile'] = pf['name']
        return rec
    if pf.get('bands'):
        # หัวตารางพิมพ์เป็นข้อความบรรทัดเดียว (SINTOP) — แบ่งคอลัมน์ด้วยขอบซ้าย x ที่กำหนดในโปรไฟล์
        bd = pf['bands']
        hl0 = next((l for l in sorted(body, key=lambda l: l['y']) if re.match(bd['hdr'], l['t'].strip(), re.I)), None)
        if hl0:
            parts = {}
            for l in sorted((o for o in body if o['y'] > hl0['y'] + 3), key=lambda o: (round(o['y']), o['x'])):
                if re.match(pf['stop'], l['t'].strip(), re.I):
                    break
                if pf.get('skip') and re.match(pf['skip'], l['t'].strip(), re.I):
                    continue
                k = next(k for lim, k in bd['cols'] if l['x'] < lim)
                parts.setdefault(k, []).append(l['t'].strip())
            _assign_parts(rec, parts)
            rec['combined_text'] = False
            rec['profile'] = pf['name']
        _apply_rx(pf, rec, body)
        return rec
    # ช่องว่างซ้อนไม่นับ: PyMuPDF บนเว็บ (1.26) อ่าน 'Gross Weigh  Volume' มี 2 ช่องว่าง ส่วนในเครื่อง (1.28) มี 1 (2026-11-27)
    _sp = lambda s: re.sub(r'\s+', ' ', re.sub(r'^\[\s*(.*?)\s*\]$', r'\1', s.strip())).strip().upper()
    labels = {_sp(k): v for k, v in pf['hdr'].items()}
    hdr, hl = {}, []
    for l in sorted(body, key=lambda l: l['y']):
        k = labels.get(_sp(l['t']))
        if k and (not hl or l['y'] - hl[0]['y'] < pf.get('hdr_tol', 30)):      # หัวตาราง 1–2 ชั้นแรกเท่านั้น
            hl.append(l)
            hdr.setdefault(k, l)
    if len(hdr) < pf.get('min_hdr', 3):
        _apply_rx(pf, rec, body)
        return rec
    hy = max(h['y'] for h in hl)
    cols = sorted(((h['x'] + h['x1']) / 2, k) for k, h in hdr.items())
    cuts = [((a[0] + b[0]) / 2, a[1]) for a, b in zip(cols, cols[1:])] + [(1e9, cols[-1][1])]
    if pf.get('xcuts'):                  # ขอบคอลัมน์ตายตัว (ค่าชิดซ้ายใต้หัวที่อยู่กลาง — DSV WT & DIMS, KUS 2026-11-30)
        cuts = list(pf['xcuts'])
    parts = {k: [] for _, k in cols}
    last_y = hy
    for l in sorted((o for o in body if o['y'] > hy + 3), key=lambda o: (round(o['y']), o['x'])):
        if re.match(pf['stop'], l['t'], re.I):
            break
        if pf.get('gap') and l['y'] - last_y > pf['gap']:   # แถวยอดรวมที่อยู่ห่างลงไป (CK LINE)
            break
        last_y = l['y']
        c = (l['x'] + l['x1']) / 2
        k = next(k for lim, k in cuts if c < lim)
        # บรรทัดสั้นชิดซ้ายช่อง DESC ('27 BUNDLES OF') ที่จุดกลางยังไม่ถึงเส้นแบ่ง แต่เริ่มหลังหัวช่องจำนวนไปแล้ว = DESC
        if pf.get('desc_left') and k == 'PKG' and 'DESC' in hdr and l['x'] > hdr['PKG']['x1'] + 2:
            k = 'DESC'
        t = l['t'].strip()
        if pf.get('skip') and re.match(pf['skip'], t, re.I):   # ป้าย/ชิ้นตัวเลขที่ rx อ่านแทน (NIPPON 'PKG:' '12' 'KG')
            continue
        if re.fullmatch(r'[\d,]+\.?\d*\s*(?:CBMS?|M3)\.?', t, re.I):     # ค่าที่มีหน่วยกำกับ ไม่ว่าอยู่คอลัมน์ไหน
            k = 'MEAS'
        elif re.fullmatch(r'[\d,]+\.?\d*\s*KGS?\.?', t, re.I):
            k = 'GW'
        elif k == 'QTYDESC':
            pk = split_pkg(t)
            k = 'PKG' if pk[0] and PKG_WORD_RE.match(pk[1] or '') and not parts.get('PKG') else 'DESC'
        elif k == 'BL':                                   # 'HASLK00000000000 ABC PHARMA' = B/L + marks บรรทัดแรก
            t = BL_IN_TXT_RE.sub('', t).strip()
            k = 'MARKS'
            if not t or CONT2_RE.search(t) or re.match(r'^(CNTR\b|H?B\s*/?\s*L\s*:?$)', t, re.I):   # 'CNTR :' / 'HLHU…/40'HQ' / 'HBL :'
                continue
        if k == 'MARKS' and not parts.get('PKG'):        # 'ABC FOOD … LIMITED 1,234 CARTONS' = marks + จำนวน
            mp = re.match(r'^(.*\S)\s+(\d[\d,]*\s+\S+)$', t)
            if mp and PKG_WORD_RE.match(split_pkg(mp.group(2))[1] or ''):
                parts.setdefault('MARKS', []).append(mp.group(1))
                parts.setdefault('PKG', []).append(mp.group(2))
                continue
        parts.setdefault(k, []).append(t)
    _assign_parts(rec, parts)
    _apply_rx(pf, rec, body)
    # ค่า STATUS ที่ลูกค้าพิมพ์เป็น FreeText ข้างป้าย 'STATUS :' (SANKYU-THAI, VN 2026-11-30) — body ตัด annotation ออกไปแล้ว
    if 'STATUS' in pf.get('rx', {}) and not rec.get('status_raw'):
        sl = next((l for l in body if re.fullmatch(r'STATUS\s*:?', l['t'].strip(), re.I)), None)
        if sl:
            st = [p for a in annots if abs(a['rect'].y0 - sl['y']) < 10 and a['rect'].x0 > sl['x'] for p in a['lines']]
            if st:
                rec['status_raw'] = clean_status(st)
    rec['combined_text'] = False
    rec['profile'] = pf['name']
    # DG ในรายละเอียดที่โปรไฟล์อ่านได้ ('(HZ-UN NO. 3082 / CLASS 9)' บรรทัดที่ 3 ของ DESC — MAXTOP KMBK หน้า 34)
    if not rec.get('dg'):
        rec['dg'] = be.find_dg(' '.join(x for x in (rec.get('marks'), rec.get('desc')) if x))
    return rec


# ═══════════════ KUEHNE + NAGEL 'CORRECTION MANIFEST' (ตัวอักษรความกว้างเท่ากัน คอลัมน์คั่นด้วยช่องว่างยาว) ═══════════════
# หน้า 1: 'MBL NO. : HASL…', ป้าย CONSIGNEE + ชื่อบรรทัดล่าง, 'MOVEMENT : CY/CY', แถว '4 40' HC  AS PER ATTACHED  33223.217  264.396'
# หน้า ATTACHMENT: ทีละตู้ — 'SKHU0000000  1 40' HC  CONTAINER SAID TO CONTAIN:  8214.350  66.514' /
#   'SEAL NO. …  1730 CARTON(S)' / 'ABC  ABC ARTICLES' / 'HS CODE: …' ; 'TOTAL: 13252 CARTONS' ; แถวรวม '4 40' HC … น้ำหนัก ปริมาตร'
# (SAWASDEE MIMOSA 2611S, HASLS00000000000 — ผู้ใช้ชี้ตำแหน่ง 2026-11-25)
def _is_kn(lines):
    ns = nospace(' '.join(l['t'] for l in lines))
    return 'CORRECTIONMANIFEST' in ns and ('KNACCOUNTINGNO' in ns or 'KUEHNE+NAGEL' in ns)


def parse_kn_page(lines, annots, page, last, put):
    ns = nospace(' '.join(l['t'] for l in lines))
    rows = [re.split(r'\s{2,}', l['t'].strip()) for l in sorted(lines, key=lambda l: (round(l['y']), l['x']))]
    bl = None
    for l in lines:
        if re.match(r'^MBL\s*NO\.?$', l['t'].strip(), re.I):
            v = next((o['t'] for o in lines if abs(o['y'] - l['y']) < 3 and o['x'] > l['x'] + 20), '')
            mb = BL_IN_TXT_RE.search(v.replace(' ', ''))
            bl = mb.group(0) if mb else bl
    if bl:                                         # ใบหลัก
        rec = blank(bl, page)
        cl = next((l for l in lines if l['t'].strip().upper() == 'CONSIGNEE'), None)
        if cl:
            nxt = min((o for o in lines if 0 < o['y'] - cl['y'] < 30 and abs(o['x'] - cl['x']) < 10),
                      key=lambda o: o['y'], default=None)
            rec['cons'] = nxt['t'].strip() if nxt else ''
        mv = next((o['t'] for l in lines if re.match(r'^MOVEMENT$', l['t'].strip(), re.I)
                   for o in lines if abs(o['y'] - l['y']) < 3 and o['x'] > l['x'] + 20), '')
        rec['status_raw'] = clean_status([mv.strip(' :')]) if mv.strip(' :') else ''
        tot = next((r for r in rows if len(r) >= 3 and re.match(r"^\d+\s+\d{2}'", r[0])
                    and re.fullmatch(r'[\d,.]+', r[-1]) and re.fullmatch(r'[\d,.]+', r[-2])), None)
        if tot:
            rec['gw'], rec['meas'] = be.num(tot[-2]), be.num(tot[-1])
        rec['combined_text'] = False
        put({bl: finish(rec)})
        return rec
    if last is not None and 'ATTACHMENT' in ns:     # หน้าแนบของใบหลักก่อนหน้า
        conts, marks, desc = [], [], []
        for r in rows:
            for c in r:
                c = c.strip()
                if CONT2_RE.fullmatch(c):
                    conts.append(c)
        in_tbl = False
        for r in rows:
            if r[0].upper().startswith('MARKS & NOS'):
                in_tbl = True
                continue
            if not in_tbl or r[0].upper().startswith('TOTAL'):
                if r[0].upper().startswith('TOTAL'):
                    in_tbl = False
                continue
            first = r[0].strip()
            if len(r) >= 2 and not CONT2_RE.fullmatch(first) and not re.match(r'^(SEAL\s*NO|HS\s*CODE)', first, re.I):
                marks.append(first)
            for c in r[1:]:
                c = c.strip()
                if re.fullmatch(r"[\d,.]+|\d+\s+\d{2}'\s*\w+|CONTAINER SAID TO CONTAIN:?|\d[\d,]*\s+\w+\(S\)", c, re.I):
                    continue
                desc.append(c)
        mt = next((re.search(r'TOTAL\s*:\s*([\d,]+\s+\w+)', l['t'], re.I) for l in lines if re.match(r'^TOTAL\s*:', l['t'], re.I)), None)
        tot = next((r for r in rows if len(r) >= 3 and re.match(r"^\d+\s+\d{2}'", r[0])
                    and re.fullmatch(r'[\d,.]+', r[-1]) and re.fullmatch(r'[\d,.]+', r[-2])), None)
        last['cont'] = ';'.join(dict.fromkeys(conts_in(*[c for c in conts]))) or last['cont']
        last['marks'] = ' '.join(dict.fromkeys(marks))
        last['desc'] = ' '.join(dict.fromkeys(desc))
        if mt:
            last['pkgs'], last['pkgtype'] = split_pkg(mt.group(1))
        if tot:
            last['gw'], last['meas'] = be.num(tot[-2]), be.num(tot[-1])
        last['pages'] = sorted(set(last['pages'] + [page]))
        finish(last)
        return None
    return last


def _letter_blocks(lines):
    """จดหมายที่มีหลาย B/L ในหน้าเดียว (แต่ละ B/L มีป้ายผู้รับของตัวเอง) → แบ่งเป็นช่วงตาม y ของบรรทัดแรกของแต่ละ B/L
       (SAWASDEE MIMOSA 2611S หน้า 20: 'ENTER B/L …5764' … '____' … 'ENTER B/L …5764A'); หน้าปกติคืน [lines]"""
    first = {}
    for l in sorted(lines, key=lambda l: l['y']):
        for b in BL_IN_TXT_RE.findall(l['t'].upper()):
            first.setdefault(b, l['y'])
    n_cons = sum(1 for l in lines if re.match(rf'^{_L_CONS}\s*[:=]', l['t'], re.I))
    if len(first) < 2 or n_cons < 2:
        return [lines]
    ys = sorted(first.values())
    cuts = [y for y in ys[1:] if y - ys[0] > 60]
    if not cuts:
        return [lines]
    edges = [-1e9] + [c - 2 for c in cuts] + [1e9]
    return [[l for l in lines if a <= l['y'] < b] for a, b in zip(edges, edges[1:])]


def parse_label_attached(lines, annots, page):
    """Uni-Global 'ATTACHED SHEETS' (HAHM VN 2026-12-11 หน้า 44): หลาย B/L ต่อหน้า — แต่ละช่วงมีแถวสินค้า
       MARKS NO. | PACKAGES ('122' + 'PACKAGES') | DESCRIPTION OF GOODS แล้วตามด้วย 'CONSIGNEE [n] : …', 'CTRN NO : ตู้/ขนาด'
       + 'G.W.: … KGS.', 'B/L NO : HASL…' + 'MEAS: … CBMS.' ; STATUS เป็น FreeText 'STATUS: CY' ใต้แถวสินค้า
       — ช่วงของ B/L = ระหว่างบรรทัด B/L NO ก่อนหน้าถึงบรรทัด B/L NO ของตัวเอง"""
    # หัวเอกสาร/หัวตารางวาดเป็นเส้น ไม่มีข้อความ (CPS Shipping — PGPO 2026-12-22 หน้า 4) → ใช้ป้าย 'CONSIGNEE [n]' + 'CTRN NO' แทน
    lab_only = any(re.match(r'^CONSIGNEE\s*\[\d+\]', l['t'].strip(), re.I) for l in lines) \
        and any(re.match(r'^CTRN\s*NO', l['t'].strip(), re.I) for l in lines)
    if not lab_only and not any(re.fullmatch(r'ATTACHED\s+SHEETS?', l['t'].strip(), re.I) for l in lines):
        return {}
    hdr = next((l for l in lines if re.fullmatch(r'MARKS?\s*(?:NO\.?|&\s*NOS?\.?)', l['t'].strip(), re.I)), None)
    labs = sorted((l for l in lines if re.fullmatch(r'B\s*/\s*L\s*NO\.?', l['t'].strip(), re.I)), key=lambda l: l['y'])
    if not labs:
        return {}
    row = lambda y, x0: [o for o in lines if abs(o['y'] - y) < 3 and o['x'] > x0 and o['t'].strip() != ':']
    if not all(any(BL_TXT_RE.fullmatch(nospace(o['t'])) for o in row(lb['y'], lb['x'])) for lb in labs) \
            or not any(re.match(r'^CTRN\s*NO|^CONSIGNEE\s*\[', l['t'].strip(), re.I) for l in lines):
        return {}
    if hdr:
        xs = {k: next((o['x'] for o in lines if abs(o['y'] - hdr['y']) < 3 and re.match(rx, o['t'].strip(), re.I)), None)
              for k, rx in (('PKG', r'^PACKAGES?'), ('DESC', r'^DESCRIPTION'))}
    else:                               # แนวคอลัมน์จากแถวสินค้าแรก: '123 CARTONS' และข้อความทางขวาของแถวนั้น
        pl = next((l for l in sorted(lines, key=lambda l: l['y']) if l['y'] < labs[0]['y']
                   and PKG_WORD_RE.match(split_pkg(l['t'].strip())[1] or '') and split_pkg(l['t'].strip())[0]), None)
        if not pl:
            return {}
        xs = {'PKG': pl['x'], 'DESC': min((o['x'] for o in row(pl['y'], pl['x1'])), default=None)}
        hdr = {'y': pl['y'] - 12}
    if None in xs.values():
        return {}
    out, prev = {}, hdr['y'] + 5
    for lb in labs:
        bl = next(nospace(o['t']) for o in row(lb['y'], lb['x']) if BL_TXT_RE.fullmatch(nospace(o['t'])))
        blk = [l for l in lines if prev < l['y'] <= lb['y'] + 3 and not in_annot(l, annots)]
        ab = [a for a in annots if prev < a['rect'].y0 <= lb['y'] + 3]
        prev = lb['y'] + 3
        rec = blank(bl, page)
        cl = next((l for l in blk if re.match(r'^CONSIGNEE', l['t'].strip(), re.I)), None)
        gy = cl['y'] - 3 if cl else lb['y']
        goods = sorted((l for l in blk if l['y'] < gy and not is_status_line(l['t'])), key=lambda l: (round(l['y']), l['x']))
        rec['marks'] = ' '.join(l['t'].strip() for l in goods if l['x'] < xs['PKG'] - 10)
        rec['desc'] = ' '.join(l['t'].strip() for l in goods if l['x'] >= xs['DESC'] - 10)
        pk = ' '.join(l['t'].strip() for l in goods if xs['PKG'] - 10 <= l['x'] < xs['DESC'] - 10)
        if pk:
            rec['pkgs'], rec['pkgtype'] = split_pkg(pk)
        if cl:
            rec['cons'] = ' '.join(o['t'].strip() for o in row(cl['y'], cl['x'] + 20))
        for l in blk:
            t = l['t'].strip()
            m = re.match(r'^G\.?\s*W\.?\s*:\s*([\d,]+(?:\.\d+)?)', t, re.I)
            if m:
                rec['gw'] = be.num(m.group(1))
            m = re.match(r'^MEAS\.?\s*:\s*([\d,]+(?:\.\d+)?)', t, re.I)
            if m:
                rec['meas'] = be.num(m.group(1))
        rec['cont'] = ';'.join(conts_in(*[l['t'] for l in blk if re.match(r'^[A-Z]{4}\d{7}', l['t'].strip())]))
        st = [q for a in ab for q in a['lines'] if is_status_line(q)] + [l['t'] for l in blk if is_status_line(l['t'])]
        if st:
            rec['status_raw'] = clean_status(st)
        rec['combined_text'] = False
        rec['attached_sheet'] = True
        rec['_yr'] = (blk[0]['y'] if blk else 0, lb['y'])
        out[bl] = finish(rec)
    return out


def _letter_change(rec, body):
    """จดหมายขอแก้ผู้รับ 'CONSIGNEE จากเดิม: ก … เปลี่ยนเป็น: ข' (UNITHAI 2026-12-25) — ผู้รับ = ชื่อหลัง 'เปลี่ยนเป็น'
       และช่อง 'MARKS:' / 'PKGS: n CARTONS  n KGS  n CBM' ในจดหมายเดียวกัน (ฟอนต์ไทยบางไฟล์ถอด ่ เป็นอักษรอื่น)"""
    if not re.match(r'^จากเดิม', rec.get('cons') or ''):
        return
    new = next((m.group(1) for l in body for m in [re.match(r'^\W*เปล\S{1,3}ยนเป\S{1,2}น\s*[:=]?\s*(\S.*)$', l['t'])] if m), None)
    if not new:
        return
    rec['cons'] = new.strip()
    val = lambda pat: next((m.group(1).strip() for l in body for m in [re.match(pat + r'\s*[:=]\s*(\S.*)$', l['t'], re.I)] if m), '')
    if not rec['marks']:
        rec['marks'] = val(r'^MARKS?')
    pk = val(r'^(?:PKGS?|PACKAGES?|QUANTITY)')
    m = re.match(r'([\d,]+)\s*([A-Za-z()]+)', pk)
    if m and not rec['pkgs']:
        rec['pkgs'], rec['pkgtype'] = int(m.group(1).replace(',', '')), m.group(2).upper()
    for k, u in (('gw', r'KG[SM]?'), ('meas', r'(?:CBM|M3)')):
        m = re.search(r'([\d,]+\.?\d*)\s*' + u + r'\b', pk, re.I)
        if m and rec[k] is None:
            rec[k] = be.num(m.group(1))


def parse_letter(lines, annots, page, allow_no_bl=False):
    body = [l for l in lines if not in_annot(l, annots)]
    txt = ' '.join(l['t'] for l in body)
    bls = BL_IN_TXT_RE.findall(txt)
    if not bls:
        if not (allow_no_bl and re.search(rf'\b{_L_CONS}\s*[:=]', txt, re.I)):
            return {}
        bls = ['']
    bl0 = bls[0]
    # B/L ย่อย: ลูกค้าพิมพ์ตัวอักษรเดียวสีแดง (FreeText) ต่อท้ายเลข B/L บนบรรทัดเดียวกัน ('HASLS…966' + 'A')
    bl_line = next((l for l in body if bl0 in nospace(l['t'])), None)
    if bl_line:
        suf = next((a['t'] for a in annots if re.fullmatch(r'[A-Z]', a['t'])
                    and abs(a['rect'].y0 - bl_line['y']) < 8 and a['rect'].x0 > bl_line['x']), None)
        if suf:
            bl0 += suf
    rec = blank(bl0, page)
    if re.search(r'ATTACHED\s+SHEET\s*\(\s*DESCRIPTION\s*\)', txt, re.I):
        # หน้ารายละเอียดแนบ (NIPPON) — เอาเฉพาะบรรทัดใต้หัวเอกสาร (ป้าย M-B/L / HOUSE-B/L / M/M) เป็น DESC
        hy = max((l['y'] for l in body if re.match(r'^(HOUSE-B/L NO|M/M|M-B/L NO|W/T|PKG)\s*:?', l['t'], re.I)), default=0)
        rec['desc'] = ' '.join(l['t'] for l in sorted(body, key=lambda l: (round(l['y']), l['x'])) if l['y'] > hy + 10)
        rec['attached_desc'] = True
        return {rec['bl']: rec}

    cons, _ = _label_value(body, _L_CONS)
    rec['cons'] = cons
    rec['as_per_attached'] = bool(re.search(r'AS\s*PER\s*ATTACHED', cons, re.I))
    rec['cont'] = ';'.join(conts_in(txt, *[a['t'] for a in annots]))

    # ตารางที่มีหัว MARKS ... DESCRIPTION บนแถวเดียวกัน
    # หัวตารางจริงไม่มี ':' (ต่างจากป้าย 'Marks and Number : ABC' ที่มีค่าต่อท้าย)
    hm = next((l for l in body if re.match(_L_MARKS, l['t'], re.I) and ':' not in l['t'] and
               any(re.search(r'DESCRIP', o['t'], re.I) and ':' not in o['t'] and abs(o['y'] - l['y']) < 8
                   for o in body)), None)
    if hm:
        hrow = [o for o in body if abs(o['y'] - hm['y']) < 10]
        hx = {}
        for o in hrow:
            u = o['t'].upper()
            if re.match(_L_MARKS, u):
                hx.setdefault('MARKS', o['x'])
            if re.search(r'NUMBER$|NO\.?\s*OF\s*P|PKGS|PACKAGES', u) and not re.match(_L_MARKS, u):
                hx.setdefault('PKG', o['x'])
            if 'DESCRIP' in u and not re.match(_L_MARKS, u):
                hx.setdefault('DESC', o['x'])
            if 'WEIGHT' in u and not re.match(_L_MARKS, u):
                hx.setdefault('GW', o['x'])
        single = len(hrow) == 1          # หัวตารางพิมพ์เป็นข้อความบรรทัดเดียว (ไม่รู้ตำแหน่งคอลัมน์)
        rows, last_y = [], max(o['y'] for o in hrow)
        for l in sorted((o for o in body if o['y'] > last_y + 3), key=lambda o: (o['y'], o['x'])):
            if rows and l['y'] - max(r['y'] for r in rows) > 45:
                break
            # หัวตารางบรรทัดที่ 2 ('WEIGHT(KGS.)  MEAS.(CBM)' / 'GOODS  (KGS)  (M3)') และเศษจุด '.'
            if not re.search(r'[^\W_]', l['t']) or (l['y'] - last_y < 25 and all(re.fullmatch(   # (บรรทัดภาษาไทยไม่ใช่เศษ)
                    r'WEIGHT\S*|MEAS\S*|GOODS|PACKAGES?|\((?:KGS?|M3|CBM)\)', w, re.I) for w in l['t'].split())):
                continue
            # บรรทัดขึ้นต้น ':' = ค่าของป้ายทางซ้าย (': ABC TRADING …' ของ 'CNEE' — y น้อยกว่าป้ายเล็กน้อยจึงมาก่อน)
            # เลข B/L ที่เป็นค่าของป้าย 'D/O No.:' แถวเดียวกัน = ใต้ตารางแล้ว
            if _LETTER_STOP.match(l['t']) or is_status_line(l['t']) or (rows and l['t'].startswith(':')) \
                    or (rows and nospace(l['t']) == bl0 and any(re.match(r'D\s*/\s*O\s*NO', o['t'], re.I) and abs(o['y'] - l['y']) < 4 for o in body)):
                if rows:
                    break
                continue
            rows.append(l)
        marks, desc, gwm, nums_only = [], [], [], []
        pkg_l = next((r for r in rows if PKG_WORD_RE.match(split_pkg(r['t'])[1] or '') or
                      (re.fullmatch(r'\d[\d,]*', r['t']) and 'PKG' in hx and abs(r['x'] - hx['PKG']) < 40)), None)
        if pkg_l is None:
            # ตัวเลขล้วนที่มีชนิดหีบห่ออยู่บรรทัดล่าง ('5,251' / 'CARTONS', '19' / 'Pallets') — หัวคอลัมน์จำนวน
            # หาตำแหน่งไม่ได้ (พิมพ์รวมบรรทัดเดียวกับ MARKS หรือแยก 2 บรรทัด 'NO.OF' / 'PACKAGES') — SWMM 2611S
            pkg_l = next((r for r in rows if re.fullmatch(r'\d[\d,]*', r['t'].strip()) and any(
                PKG_WORD_RE.fullmatch(o['t'].strip()) and 0 < o['y'] - r['y'] < 25 and abs(o['x'] - r['x']) < 40
                for o in rows)), None)
        if pkg_l:
            rec['pkgs'], rec['pkgtype'] = split_pkg(pkg_l['t'])
            if not rec['pkgtype']:
                pw = next((r for r in rows if PKG_WORD_RE.fullmatch(r['t'].strip()) and abs(r['x'] - pkg_l['x']) < 40), None)
                rec['pkgtype'] = pw['t'].upper() if pw else ''
        pkg_x = pkg_l['x'] if pkg_l else hx.get('PKG', 200)
        desc_x = hx.get('DESC')
        gw_x = hx.get('GW')
        for r in rows:
            t = r['t']
            if r is pkg_l or (PKG_WORD_RE.fullmatch(t.strip()) and abs(r['x'] - pkg_x) < 40):
                continue
            if re.fullmatch(r'[\d,]+\.\d+', t):
                nums_only.append(r)
            elif re.fullmatch(r'(KG[SM]?|CBM|M3)\.?', t.strip(), re.I):
                continue                              # หน่วยแยกบรรทัด — จับคู่กับตัวเลขด้านล่าง
            elif re.search(r'\d\s*(?:KG[SM]?|CBMS?|M3)\b\.?$', t, re.I) or (gw_x and r['x'] >= gw_x - 30) \
                    or re.match(r'^(?:GROSS\s*(?:WT|WEIGHT)|G\.?\s*W|CBM|MEAS)\S*\s*[:=]', t, re.I):   # 'CBM. = 40.000'
                # (เฉพาะค่าที่ลงท้ายด้วยหน่วย — 'ANTIOXIDANT … IN 900KG (NET)' เป็นรายละเอียด ไม่ใช่น้ำหนัก)
                gwm.append(t)
            elif r['x'] < pkg_x - 5:
                marks.append(t)
            elif single or desc_x is None or r['x'] >= (pkg_x + desc_x) / 2:
                desc.append(t)
        rec['marks'] = ' '.join(marks)
        rec['desc'] = ' '.join(desc)
        # ตัวเลขล้วน ('10,774.40') กับหน่วยที่พิมพ์บรรทัดล่าง ('KGS') — จับคู่ตามคอลัมน์ (x ใกล้กัน)
        for r in nums_only:
            # หน่วยอยู่บรรทัดล่าง ('10,774.40' / 'KGS') หรือชิ้นถัดไปทางขวาในแถวเดียวกัน ('9,390.000' 'KGS.' — EXTRA MARITIME)
            unit = next((u for u in rows if re.fullmatch(r'(KG[SM]?|CBM|M3)\.?', u['t'].strip(), re.I)
                         and ((0 < u['y'] - r['y'] < 30 and abs(u['x'] - r['x']) < 25)
                              or (abs(u['y'] - r['y']) < 3 and 0 <= u['x'] - r['x1'] < 40))), None)
            gwm.append(f"{r['t']} {unit['t'] if unit else ''}".strip())
        g = ' '.join(gwm)
        mg = re.search(r'([\d,]+\.?\d*)\s*KG[SM]?', g, re.I)          # 'KGM.' (WISMA) เท่ากับ KGS
        mm = re.search(r'([\d,]+\.?\d*)\s*(?:CBM|M3)', g, re.I) or re.search(r'CBM\.?\s*=?\s*([\d,]+\.?\d*)', g, re.I)
        nums = re.findall(r'\d[\d,]*\.\d+', g)
        rec['gw'] = be.num(mg.group(1)) if mg else (be.num(nums[0]) if nums else None)
        rec['meas'] = be.num(mm.group(1)) if mm else (be.num(nums[1]) if len(nums) > 1 else None)
        # น้ำหนัก/ปริมาตรที่พิมพ์แบบมีป้ายใต้ตาราง ('GROSS WT. = 9,550.000 KGS.' / 'CBM. = …') ชนะค่าที่เดาจากตาราง
        for k, pat in (('gw', r'GROSS\s*(?:WEIGHT|WT\.?)\s*[:=]'), ('meas', r'CBM\.?\s*[:=]')):
            lv = next((m.group(1) for l in body for m in [re.search(pat + r'\s*([\d,]+\.?\d*)', l['t'], re.I)] if m), None)
            if lv:
                rec[k] = be.num(lv)
        if rec['gw'] is None:
            v, _ = _label_value(body, _L_GW)
            rec['gw'] = be.num(v) if v else None
        if rec['meas'] is None:
            v, _ = _label_value(body, _L_MEAS)
            rec['meas'] = be.num(v) if v else None
        if rec['pkgs'] is None:                       # 'Quantity : 1105 CARTONS' นอกตาราง (Masterwork)
            v, _ = _label_value(body, _L_PKG)
            pk = split_pkg(v) if v else (None, '')
            if pk[0]:
                rec['pkgs'], rec['pkgtype'] = pk
    else:
        v, _ = _label_value(body, _L_PKG)
        if v:
            rec['pkgs'], rec['pkgtype'] = split_pkg(v)
        v, _ = _label_value(body, _L_GW)
        if v:
            rec['gw'] = be.num(v)
            mm = re.search(r'([\d,]+\.?\d*)\s*(?:M3|CBM)', v, re.I)
            if mm:
                rec['meas'] = be.num(mm.group(1))
        if rec['meas'] is None:
            v, _ = _label_value(body, _L_MEAS)
            rec['meas'] = be.num(v) if v else None
        for key, pat in (('marks', _L_MARKS), ('desc', _L_DESC)):
            v, l = _label_value(body, pat)
            if l is not None:
                vx = l['x'] + 60
                more = []
                for o in sorted((o for o in body if l['y'] + 5 < o['y'] < l['y'] + 60 and o['x'] >= vx),
                                key=lambda o: o['y']):
                    if _LETTER_STOP.match(o['t']) or re.match(r'^[A-Z .&\'/-]+\s*:', o['t']) or o['t'].startswith(':') \
                            or any(p['x'] < vx and abs(p['y'] - o['y']) < 4 for p in body):
                        break                 # ค่าของป้ายถัดไป (มีป้ายอยู่ทางซ้ายแถวเดียวกัน)
                    more.append(o['t'])
                rec[key] = ' '.join([v] + more).strip()
    _letter_change(rec, body)
    typed = [l['t'] for l in body if is_status_line(l['t']) and not re.match(_L_DESC, l['t'], re.I)]
    if not typed:        # '**CY/CY**' / 'CY/CY  ขอคืนตู้…' ลอยมุมขวาบน ไม่มีคำว่า STATUS (GLOBAL BANGKOK TRANSPORT 2026-12-25)
        typed = [m.group(1) for l in body for m in [re.match(
            r'^\W*((?:CY|CFS|FCL|LCL)\s*[/-]\s*(?:CY|CFS|FCL|LCL))(?=\W*(?:$|[\u0E00-\u0E7F]))', l['t'], re.I)] if m][:1]
    rec['status_raw'] = clean_status(typed + [p for a in annots for p in a['lines'] if is_status_line(p)
                                              or re.fullmatch(r'(?:CY|CFS)\s*/\s*(?:CY|CFS)', p.strip(), re.I)])
    rec['combined_text'] = True           # ข้อความอิสระ — MARKS/DESC ไม่ตรงให้เป็นสีส้ม (ให้คนยืนยัน)
    for a in annots:
        rec['dg'] = rec['dg'] or be.find_dg(a['t'])
        rec['reefer'] = rec['reefer'] or find_reefer(a['t'])
    return {rec['bl']: finish(rec, *[a['t'] for a in annots])}


# ═══════════════ ฟอร์มที่ skill อ่านได้อยู่แล้ว: ส่งเฉพาะหน้านั้นให้ build_edi.py ═══════════════
def parse_shared(doc, pages, bl_re, man_bls=()):
    sub = pymupdf.open()
    for p in pages:
        sub.insert_pdf(doc, from_page=p - 1, to_page=p - 1, annots=True)
    fd, tmp = tempfile.mkstemp(suffix='.pdf')
    os.close(fd)
    try:
        sub.save(tmp)
        sub.close()
        ent, declared = be.parse_enter(tmp, bl_re)
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass
    page_bls = {}
    page_ns = {p: nospace(doc[p - 1].get_text()) for p in pages}
    for p in pages:
        for bl in BL_IN_TXT_RE.findall(doc[p - 1].get_text()):
            page_bls.setdefault(bl, []).append(p)
    man_set = set(man_bls)
    out = {}
    for bl, rec in ent.items():
        # เลข B/L บางฟอร์มพิมพ์แยก 2 บรรทัด ('…2381' + '3A') หรือรูปแบบอื่น จึงหาในข้อความหน้าไม่เจอตรง ๆ —
        # รับเมื่อเป็น B/L ของ MF หรือเลขฐาน (ตัดท้าย ≤3 ตัว) อยู่ในหน้า ; อย่างอื่นถือเป็นขยะจากการอ่าน
        hit = page_bls.get(bl) or [p for p in pages if any(bl[:len(bl) - k] in page_ns[p] for k in range(0, 4))]
        if not hit and bl not in man_set:
            continue
        rec['pages'] = sorted(set(hit or pages))
        out[bl] = rec
    return out, declared


# ═══════════════ อ่าน ENTER ทั้งชุด ═══════════════
def _revised_markno(ol, p, L, kinds, ENT):
    """หน้าสแกนประทับ 'REVISED' ของใบ MARK&NO. (Gateway) — เลข B/L ใน OCR มักเพี้ยน ('I-IASI-KOI 2609069031-1')
       จึงจับคู่กับหน้าข้อความ MARK&NO. ที่ผังตรงกัน (บรรทัด G.W. อยู่ระดับเดียวกันและตัวเลขเท่ากัน) แล้วใช้เลข B/L
       ของหน้านั้นตามตำแหน่ง ; คืน {bl: rec ใหม่} หรือ None (SWIC 2026-11-30 หน้า 27 แก้หน้า 32)"""
    if not any(re.search(r'\bREVISED\b', l['t'], re.I) for l in ol) or \
            not any('MARK&NO' in nospace(l['t']).upper() for l in ol):
        return None
    gw_of = lambda ls: [(l['y'], be.num(m.group(1))) for l in ls
                        for m in [re.search(r'G\.?\s*W\.?\s*:?\s*([\d,]+\.?\d*)', l['t'], re.I)] if m]
    og = gw_of(ol)
    if not og:
        return None
    best = None
    for q, k in enumerate(kinds, 1):
        if k != 'MARKNO' or q == p:
            continue
        tg = gw_of(L[q - 1])
        hit = sum(1 for y, v in og if any(abs(y - y2) < 5 and v == v2 for y2, v2 in tg))
        if hit == len(og) and len(tg) == len(og) and (best is None or hit > best[1]):
            best = (q, hit)
    if not best:
        return None
    tl = L[best[0] - 1]
    fixed = []
    for l in ol:
        t = l['t']
        if re.fullmatch(r'\W*REVISED\W*', t, re.I):       # ตราประทับ ไม่ใช่ MARKS
            continue
        src = next((o for o in tl if abs(o['y'] - l['y']) < 4 and abs(o['x'] - l['x']) < 25
                    and (re.search(r'HASL[A-Z0-9]{10,14}', nospace(o['t'])) or nospace(o['t']).upper() == 'B/LNO.:')), None)
        if src:
            t = src['t']
        fixed.append(dict(l, t=t))
    out = parse_markno(fixed, p)
    return {b: r for b, r in out.items() if b in ENT} or None


def parse_enter_bundle(path, bl_re, man_bls=()):
    IMG_OCR_PAGES.clear()                 # ทุกงานเริ่มใหม่ (หน้าเว็บรันหลายไฟล์ในหน้าเดียว)
    doc = pymupdf.open(path)
    CUR_DOC[0] = doc
    kinds, L, A = [], [], []
    garbled = set()                       # หน้าที่ชั้นข้อความเป็น OCR ของเครื่องสแกน (เลข B/L มี '■')
    for i in range(doc.page_count):
        pg = doc[i]
        ls, an = page_lines(pg), page_annots(pg)
        if _fix_garbled_bl(ls, man_bls):
            garbled.add(i + 1)
            ls = _fix_an_labels(ls)
        L.append(ls)
        A.append(an)
        k = page_kind(pg, ls)
        if k == 'LETTER' and _garbled_text(ls):
            k = 'SCAN'                    # ชั้นข้อความเป็นรหัสฟอนต์ ('!"#!' — ARRIVAL NOTICE ฟอนต์ Type3, HAHM 2026-12-11 หน้า 20)
        if k in ('LETTER', 'RIDER', 'BLFORM') and i + 1 not in garbled and _scan_text_no_bl(pg, ls, an):
            k = 'SCAN'                    # สแกนเต็มหน้าที่ชั้นข้อความล่องหนไม่มีเลข B/L ที่อ่านได้ ('HAS1S000…') 2026-12-25
        if i + 1 not in garbled and _needs_ocr(k, ls, man_bls):
            k = 'SCAN'                    # ชั้นข้อความของสแกนอ่านไม่ได้ → อ่านภาพด้วย OCR แทน (DONGJIN CONFIDENT 0154S หน้า 10)
        kinds.append(k)
    direct = list(kinds)                 # ชนิดที่หน้านั้นแสดงเอง (ก่อนรวมหน้าต่อเนื่อง)
    join_forwarder_pages(kinds, L)

    ENT, LETTERS, scans = {}, {}, []
    info = {'kinds': kinds, 'scans': scans, 'groups': []}

    def put(recs):
        for bl, rec in recs.items():
            if bl in ENT:
                ENT[bl]['pages'] = sorted(set(ENT[bl]['pages'] + rec['pages']))
                for k, v in rec.items():
                    if k != 'pages' and v not in (None, '') and ENT[bl].get(k) in (None, ''):
                        ENT[bl][k] = v
            else:
                ENT[bl] = rec

    # กลุ่มหน้าที่ติดกันชนิดเดียวกัน
    groups, i = [], 0
    while i < len(kinds):
        j = i
        while j + 1 < len(kinds) and kinds[j + 1] == kinds[i] and kinds[i].startswith('SHARED') \
                and not (kinds[i] in DOC_HEADER_KINDS and direct[j + 1] == kinds[i]):
            j += 1
        groups.append((kinds[i], list(range(i + 1, j + 2))))
        i = j + 1
    info['groups'] = groups

    table_doc = None                      # ตาราง AMENDMENT หลายหน้า: STATUS/เลขตู้ระบุครั้งเดียวทั้งฉบับ
    table_docs = []
    pending_rider = None                  # (หน้า, rec) ใบแก้ไขที่รอรายละเอียดจากหน้า RIDER ถัดไป
    ocr_todo = []                         # หน้าที่ไม่มีตัวอักษร → อ่านด้วย OCR ตอนท้าย
    no_bl = []                            # จดหมายที่ไม่มีเลข B/L (ช่อง B/L NO. ว่าง)
    kn_last = None                        # KUEHNE + NAGEL: ใบหลักล่าสุด รอหน้า ATTACHMENT
    for kind, pages in groups:
        p = pages[0]
        ls, an = L[p - 1], A[p - 1]
        if kind.startswith('SHARED'):
            recs, _ = parse_shared(doc, pages, bl_re, man_bls)
            # VN 2026-11-30 หน้า 13 (Consol Link/AGN): FreeText สีแดงเป็น "รายการเลขตู้" ข้างป้าย ATTN แต่ตัวอ่านเดิมเอาไปเป็น
            # STATUS — STATUS ที่มีแต่เลขตู้ = ไม่ใช่ STATUS ; ใช้ค่าหลังป้าย 'STATUS :' ของหน้านั้นแทน (เลขตู้เข้าช่องตู้)
            for r in recs.values():
                st = r.get('status_raw') or ''
                # (CHBA หน้า 31: FreeText 'HASLC… HALU0000000 20ล' = เลข B/L + ตู้ + ขนาด ไม่ใช่ STATUS)
                if st and conts_in(st) and not re.sub(r'[A-Z]{3}[UJZ]\d{7}|HASL[A-Z0-9]+|\b\d{2}\S?(?=\s|$)|\(.*?\)|[=\s]', '',
                                                      st.upper()):
                    r['cont'] = ';'.join(dict.fromkeys([c for c in (r.get('cont') or '').split(';') if c] + conts_in(st)))
                    r['status_raw'] = ''
                    for q in r.get('pages') or []:
                        sl = next((l for l in L[q - 1] if re.fullmatch(r'STATUS\s*:?', l['t'].strip(), re.I)), None)
                        if sl:
                            v = ' '.join(o['t'] for o in sorted(L[q - 1], key=lambda o: o['x'])
                                         if abs(o['y'] - sl['y']) < 4 and o['x'] > sl['x'] + 5 and o['t'].strip(' :'))
                            if v.strip(' :'):
                                r['status_raw'] = clean_status([v.strip(' :')])
                                break
            # AGN 'Temp -18C' สีแดง (FreeText) ในคอลัมน์ DESCRIPTION = คำสั่ง REEFER ของลูกค้า ไม่ใช่รายละเอียดสินค้า (VN หน้า 3)
            for r in recs.values():
                for q in r.get('pages') or []:
                    for a in A[q - 1]:
                        if REEFER_RE.search(a['t']) or re.search(r'TEMP\w*\s*[:=]?\s*[-+]?\s*\d', a['t'], re.I):
                            if a['t'] in (r.get('desc') or ''):
                                r['desc'] = re.sub(r'\s+', ' ', r['desc'].replace(a['t'], ' ')).strip()
                            r['reefer'] = r.get('reefer') or find_reefer(a['t']) or ''
            if kind == 'SHARED_DSV':
                _fix_dsv(recs, doc)
                # FreeText ที่ไม่ใช่ STATUS ('GRAND TOTAL 100 PKG …', '(ลูกค้าแนบ BL …)') ทับค่า 'STATUS: "ลากตู้" CY' ของฟอร์ม (2026-12-30)
                for r in recs.values():
                    if r.get('status_raw') and not re.search(r'\b(?:CY|CFS|FCL|LCL)\b|ลากต|ตู้ลาก|เปิดตู้|ขนส่ง', r['status_raw'], re.I):
                        _q = next((m.group(1) for q in r.get('pages') or [] for l in L[q - 1] if not in_annot(l, A[q - 1])
                                   for m in [re.match(r'^STATUS\s*:\s*(\S.*)$', l['t'].strip(), re.I)] if m), '')
                        r['status_raw'] = clean_status([_q]) if _q else ''
            if True:
                # ตัวอ่านเดิมอ่านจำนวน/น้ำหนักไม่ได้ (DSV 'WT & DIMS' — KUS 2026-11-30 ; H2O LOGISTICS หน้าแบบ AGN ที่ช่อง
                # B/L ว่าง — CHBA 2026-12-01) → ใช้โปรไฟล์ของหน้านั้นแทน
                for r in recs.values():
                    # DSV 'PKGS TYPE' (SWVG VN 2026-12-18): ตัวอ่านเดิมได้จำนวนจากรายละเอียดแต่ไม่ได้น้ำหนัก → ใช้โปรไฟล์ด้วย
                    if r.get('cons') and kind == 'SHARED_DSV':      # ชื่อผู้รับติดป้ายฝั่งขวา 'HOUSE B/L NO. MB/L NUMBER : …'
                        r['cons'] = re.split(r'\s+(?:HOUSE\s+B/L|DATE\s+OF\s+ISSUE|MB/L\s+NUMBER)\b', r['cons'])[0].strip()
                    if r.get('gw') is None and r.get('pages'):
                        q = r['pages'][0]
                        if _profile_for(L[q - 1]):
                            apply_profile(r, L[q - 1], A[q - 1])
                            r['dg'] = r.get('dg') or be.find_dg(r.get('desc') or '')   # '*CLASS 3/UN1866/…'
            if kind in dict(FORWARDER_PAGES):
                for r in recs.values():
                    # จำฟอร์มได้จากลายเซ็นแล้ว — ไม่ใช่ "ความมั่นใจต่ำ" แม้หน้านั้นมี B/L น้อยกว่า 3 ตัว (ไม่ให้แดงกลายเป็นส้ม)
                    r['low_confidence'] = False
                    # หน้าที่มี B/L เดียว: เลขตู้ทุกตัวที่พิมพ์บนหน้าเป็นของ B/L นี้ (Handle Inter พิมพ์ตู้ต่อบรรทัดใต้ 'Cont No :')
                    one = [q for q in r['pages'] if sum(1 for o in recs.values() if q in o['pages']) == 1]
                    extra = conts_in(*[doc[q - 1].get_text() for q in one])
                    if one and len(extra) > len(conts_in(r.get('cont') or '')):
                        r['cont'] = ';'.join(extra)
            # FreeText STATUS ที่หัวใบแรก (เหนือ B/L แรก) = คำสั่งของทั้งชุด ไม่ใช่แค่ B/L แรก
            top = min((l['y'] for l in ls if BL_TXT_RE.search(nospace(l['t']))), default=0)
            head_st = clean_status([q for a in an if a['rect'].y0 < top for q in a['lines'] if is_status_line(q)])
            if head_st:
                for r in recs.values():
                    if not r.get('status_raw'):
                        r['status_raw'] = head_st
                        r['pages'] = sorted(set(r['pages'] + [p]))      # หน้าที่มีคำสั่ง STATUS
            if kind == 'SHARED_CMS':
                # บล็อกคร่อมหน้า: สินค้าอยู่ท้ายหน้าก่อน แต่ D/O No. (เลข B/L) อยู่หัวหน้าถัดไป — ใส่หน้าก่อนด้วย
                for r in recs.values():
                    q = min(r['pages'])
                    ql = L[q - 1]
                    do_y = next((l['y'] for l in ql if r['bl'] in nospace(l['t'])), None)
                    if q > pages[0] and do_y is not None and not any('KGS' in l['t'] and l['y'] < do_y for l in ql):
                        r['pages'] = sorted(set(r['pages'] + [q - 1]))
            put(recs)
            continue
        if kind != 'TABLE':
            table_doc = None
        if kind == 'BLFORM':
            _pg = doc[p - 1]
            # ผู้ใช้ 2026-11-27 ลำดับความสำคัญ: (1) มีกรอบแดง / ป้ายสี / ขีดเส้นใต้ในช่องสินค้า → ตรวจตามเครื่องหมายก่อนเสมอ
            # (แม้จะเขียน "ENTER ตามหน้า BL") ; (2) ไม่มีเครื่องหมาย + "ENTER ตามหน้า BL" → แจ้งทุกอย่างตามหน้า ตรวจทุกช่อง
            _all = re.search(r'ตามหน้า\s*(?:B\s*/?\s*L|บี\s*แอล|เอกสาร)|AS\s*PER\s*(?:THE\s*)?(?:B\s*/\s*L|BILL\s*OF\s*LADING)\b',
                             ' '.join([l['t'] for l in ls] + [a['t'] for a in an]), re.I)
            _ls, _wd, _bx, _struck = drop_struck(
                _pg, ls, _pg.get_text('words') if page_rot(_pg) not in ((0, -1), (0, 1)) else None, mark_rects(_pg))
            recs = parse_blform(_ls, an, p, boxes=_bx, words=_wd)
            if _struck:
                for _r in recs.values():
                    _r['struck'] = _struck
            # MARKS ที่ลูกค้าพิมพ์เองเป็นตัวแดง (ขีดฆ่า 'N/M' แล้วพิมพ์ชื่อแทน) = แจ้ง MARKS แล้ว แม้ไม่ได้ตีกรอบ (2026-12-30)
            for _r in recs.values():
                if _r.get('marks_unmarked'):
                    _rd = [sp['text'].strip() for _b in _pg.get_text('dict')['blocks'] for _l in _b.get('lines', []) for sp in _l['spans']
                           if sp['text'].strip() and (sp['color'] >> 16) > 180 and (sp['color'] >> 8 & 255) < 90 and (sp['color'] & 255) < 90]
                    _rd = [t for t in _rd if nospace(t) in nospace(_r['marks_unmarked'])]
                    if _rd and len(nospace(' '.join(_rd))) >= 4:
                        _r.pop('marks_unmarked')
                        _r['marks_boxed'], _r['marks_boxed_full'] = ' '.join(_rd), _r['marks']
            if _all:
                for _r in recs.values():
                    if not _r.get('cargo_marked'):
                        _r['as_per_bl'] = _all.group(0)       # อันดับ 2: ไม่มีเครื่องหมายในช่องสินค้า
            if p in garbled:
                for r in recs.values():
                    r['ocr'] = True               # ค่าจากชั้นข้อความ OCR ของสแกน — ขึ้นสีส้ม ตรวจด้วยตา
                    r['low_confidence'] = True
            if len(recs) == 1:
                _r = next(iter(recs.values()))
                # ตรายาง STATUS ที่ลูกค้าประทับ (Stamp annotation เป็นภาพ 'STATUS : ลากตู้' — KMGY 2026-12-11 หน้า 2)
                if not _r.get('status_raw'):
                    _st, _seen = stamp_status(_pg)
                    if _st:
                        _r['status_raw'] = _st
                    elif _seen:
                        _r['stamp_status'] = p
                    else:
                        _r['status_raw'] = image_status(_pg) or _r.get('status_raw')
                # 'AS PER ATTACHED CONTAINER' แต่ไม่มีใบแนบเลขตู้ (KMGY หน้า 2) — จดจำนวนตู้จาก '20'X10' ไว้เทียบกับ MF
                _pt = ' '.join(l['t'] for l in ls)
                if not _r.get('cont') and re.search(r'AS\s+PER\s+ATTACHED\s+(?:CONTAINER|CNTR)', _pt, re.I):
                    _say = re.search(r'SAY\s*:?.*?\(([^)]*)\)', _pt, re.I)
                    _n = sum(int(q) for q in re.findall(r"\d{2}\s*'?\s*[A-Z]{0,3}\s*X\s*(\d{1,3})\b",
                                                         _say.group(1) if _say else '', re.I))
                    _r['cont_attached'] = _n or None
            put(recs)
        elif kind == 'RIDER':
            # ใบแก้ไขตามโปรไฟล์ที่ DESC = 'AS PER ATTACHED DESCRIPTIONS' → รายละเอียดจริงคือหน้า RIDER ที่ตามมาทันที
            if pending_rider and pending_rider[0] == p - 1:
                prec = pending_rider[1]
                top = max((l['y'] for l in ls if re.search(r'Vessel/Voy|B/L No\.?:|ATTACHED RIDER', l['t'], re.I)), default=0)
                rl = [l['t'] for l in sorted(ls, key=lambda l: (l['y'], l['x'])) if l['y'] > top + 3
                      and not in_annot(l, an) and not re.match(r'^(Page\s*:|\*\s*INVOICE)', l['t'], re.I)]
                if rl:
                    prec['desc_attached_text'] = prec['desc']
                    prec['desc'] = ' '.join(rl)
                    prec['pages'] = sorted(set(prec['pages'] + [p]))
                pending_rider = None
                continue
            bl, marks, typed, rdesc = parse_rider(ls, p)
            if bl:
                ENT.setdefault(bl, blank(bl, p))
                r = ENT[bl]
                r['pages'] = sorted(set(r['pages'] + [p]))
                if marks:
                    r['rider_marks'] = marks
                if rdesc:
                    r['rider_desc'] = rdesc
                    _in = _rider_boxed(ls, red_boxes(doc[p - 1]), an)
                    if _in:
                        r['rider_desc_boxed'] = _in
                if typed and not r['status_raw']:
                    r['status_raw'] = clean_status(typed)
                rc =conts_in(*[l['t'] for l in ls])          # << Container Information >> (KUS 2026-11-30)
                if rc:
                    r['rider_cont'] = ';'.join(rc)
        elif kind == 'MARKNO':
            put(parse_markno(ls, p))
        elif kind == 'TABLE':
            is_head = any('WE WOULD LIKE TO REQUEST' in l['t'].upper() or l['t'].upper() == 'AMENDMENT' for l in ls)
            if is_head or table_doc is None:
                table_doc = {'rows': {}, 'status': [], 'conts': [], 'st_pages': [], 'ct_pages': []}
                table_docs.append(table_doc)
            rows, st, cs = parse_table_page(ls, an, p)
            if len(rows) == 1 and _profile_for(ls):        # ฟอร์มที่จดโปรไฟล์ไว้ (เช่น UNICORN) — 1 B/L ต่อหน้า
                apply_profile(next(iter(rows.values())), ls, an)
            table_doc['rows'].update(rows)
            table_doc['status'] += st
            table_doc['conts'] += [c for c in cs if c not in table_doc['conts']]
            if st:
                table_doc['st_pages'].append(p)
            if cs:
                table_doc['ct_pages'].append(p)
        elif kind == 'LETTER' and _is_kn(ls):
            kn_last = parse_kn_page(ls, an, p, kn_last, put)
        elif kind == 'LETTER':
            recs = parse_label_attached(ls, an, p)      # ใบแนบหลาย B/L แบบป้าย (Uni-Global — HAHM VN 2026-12-11)
            for r in recs.values():
                _yr = r.pop('_yr', None)
                # STATUS ที่วาดเป็นเส้น ไม่มีข้อความ ('TERM CY/CY' สีแดง — PGPO หน้า 4) → OCR เฉพาะช่วงของ B/L นั้น
                if _yr and not r.get('status_raw'):
                    _s = next((m.group(0) for l in ocr_page(doc[p - 1]) if _yr[0] <= l['y'] <= _yr[1]
                               for m in [re.search(r'\b(?:CY|CFS)\s*/\s*(?:CY|CFS)\b', l['t'], re.I)] if m), None)
                    if _s:
                        r['status_raw'] = clean_status([_s.upper()])
            for blk in _letter_blocks(ls) if not recs else ():   # จดหมายเดียวหลาย B/L (ENTER B/L … / ____ / ENTER B/L …A)
                recs.update(parse_letter(blk, an, p))
            if not recs:
                nr = parse_letter(ls, an, p, allow_no_bl=True)
                if nr:
                    no_bl.append(next(iter(nr.values())))   # จดหมายที่ลูกค้าไม่ได้ใส่เลข B/L — จับคู่กับ MF ตอนท้าย
                else:
                    # หน้า 2 ของจดหมาย ('Page 2 of 2', ไม่มีเลข B/L) — STATUS/เลขตู้ในหน้านั้นเป็นของ B/L หน้าก่อน
                    mpg = re.search(r'Page\s+(\d+)\s+of\s+\d+', ' '.join(l['t'] for l in ls), re.I)
                    prev = next((r for r in list(LETTERS.values()) + list(ENT.values()) if p - 1 in r['pages']), None)
                    # หน้า 2 ที่ไม่มี 'Page 2 of 2' แต่เป็นฟอร์มเดียวกับหน้าก่อน (Expeditors: กล่อง STATUS อยู่หน้า 2 — SWVG 2026-12-18)
                    _pp = _profile_for(ls)
                    _same = prev is not None and _pp is not None and prev.get('profile') == _pp['name']
                    if prev is not None and ((mpg and int(mpg.group(1)) > 1) or _same):
                        prev['pages'] = sorted(set(prev['pages'] + [p]))
                        st = clean_status([l['t'] for l in ls if is_status_line(l['t'])]
                                          + [q for a in an for q in a['lines'] if is_status_line(q)])
                        if st and not prev.get('status_raw'):
                            prev['status_raw'] = st
                        cs = conts_in(*[l['t'] for l in ls], *[a['t'] for a in an])
                        if cs and not prev.get('cont'):
                            prev['cont'] = ';'.join(cs)
                        continue
            _pf = _profile_for(ls) if recs else None
            if _pf and _pf.get('img_marks'):              # MARKS เป็นภาพ → OCR (Hellmann 2026-12-08)
                ls = ls + _img_marks_lines(doc[p - 1], ls, _pf)
            for bl, rec in recs.items():
                if rec.get('attached_desc'):
                    # หน้ารายละเอียดแนบของ B/L ที่อ่านไปแล้ว: แทน 'AS PER ATTACHED' — ไม่เขียนทับใบหลักทั้งใบ
                    lr = LETTERS.get(bl)
                    if lr is not None:
                        if not lr.get('desc') or re.search(r'AS\s*PER\s*ATTACHED', lr['desc'], re.I):
                            lr['desc'] = rec['desc']
                        lr['pages'] = sorted(set(lr['pages'] + rec['pages']))
                        continue
                    rec.pop('attached_desc', None)
                if not rec.get('attached_sheet'):
                    apply_profile(rec, ls, an)
                if p in IMG_OCR_PAGES and len(recs) == 1:
                    _img_letter_boxes(doc[p - 1], ls, rec)
                    # ผู้รับ / เลขตู้ ที่อ่านจากข้อความจริงของจดหมาย (ไม่ใช่ในภาพ) → ตรงกันแสดง '-' (ผู้ใช้ 2026-12-17)
                    _txt = [l for l in ls if not l.get('img_ocr')]
                    _nz = lambda v: re.sub(r'[^A-Z0-9]', '', str(v or '').upper())
                    rec['text_fields'] = [f for f in ('cons', 'cont') if rec.get(f) and any(
                        _nz(rec[f].split(';')[0]) in _nz(l['t']) for l in _txt)]
                    if not rec.get('dg'):
                        # DG ในภาพ ('ABC - DANGEROUS GOODS UN NO/CLASS:1234/3' — SWVG หน้า 18) — เดิม ENTER ไม่มี DG
                        rec['dg'] = be.find_dg(rec.get('desc_boxed') or rec.get('desc') or '')
                    if rec.get('pkgs') is None:
                        # OCR แยก '18' กับ 'PALLETS' เป็น 2 บรรทัด (SWVG หน้า 18) → รวมบรรทัดแนวเดียวกันแล้วหาจำนวนหีบห่อ
                        for _row in _ocr_rows([l for l in ls if l.get('img_ocr')]):
                            _m = _OCR_PKG_RE.search(_ocr_num(_row).replace('(S)', 'S'))
                            if _m:
                                rec['pkgs'], rec['pkgtype'] = int(_m.group(1).replace(',', '')), _m.group(2)
                                break
                if bl in LETTERS:              # B/L เดียวกันหลายหน้า: เติมช่องที่ยังว่าง ไม่ทับของเดิม
                    lr = LETTERS[bl]
                    lr['pages'] = sorted(set(lr['pages'] + rec['pages']))
                    if rec.pop('attached_sheet', None):
                        # ใบแนบรายละเอียดราย B/L (Uni-Global) ชัดกว่าจดหมายหน้าแรก ('AS PER ATTACHED SHEET' + ตู้ของ B/L อื่น)
                        for k in ('cons', 'cont', 'pkgs', 'pkgtype', 'gw', 'meas', 'marks', 'desc', 'status_raw'):
                            if rec.get(k) not in (None, ''):
                                lr[k] = rec[k]
                        lr['dg'], lr['reefer'] = rec['dg'] or lr.get('dg', ''), rec['reefer'] or lr.get('reefer', '')
                        continue
                    for k, v in rec.items():
                        if k != 'pages' and v not in (None, '') and lr.get(k) in (None, ''):
                            lr[k] = v
                    continue
                rec.pop('attached_sheet', None)
                LETTERS[bl] = rec
                if rec.get('profile') and re.match(r'AS\s*PER\s*ATTACHED', rec.get('desc') or '', re.I):
                    pending_rider = (p, rec)
            if not recs and sum(not in_annot(l, an) for l in ls) < 5:
                ocr_todo.append(p)        # ข้อความถูกแปลงเป็นเส้น: เหลือแต่ FreeText ที่ลูกค้าพิมพ์ทับ
        elif kind == 'SCAN':
            scans.append({'page': p, 'conts': conts_in(*[a['t'] for a in an])})
            ocr_todo.append(p)

    for td in table_docs:
        for bl, rec in td['rows'].items():
            # STATUS/เลขตู้ที่ระบุครั้งเดียวทั้งฉบับ — ใส่หน้าที่มาด้วย เพื่อย้อนตรวจได้
            if not rec['status_raw'] and td['status']:
                rec['status_raw'] = ' '.join(dict.fromkeys(td['status']))
                rec['pages'] = sorted(set(rec['pages'] + td['st_pages']))
            if not rec['cont'] and td['conts']:
                rec['cont'] = ';'.join(td['conts'])
                rec['pages'] = sorted(set(rec['pages'] + td['ct_pages']))
            put({bl: finish(rec)})

    # ATTACHED RIDER: แทนคำ 'AS PER ATTACHED RIDER' ใน MARKS ด้วยเครื่องหมายจริงจาก RIDER
    for rec in ENT.values():
        rm = rec.pop('rider_marks', '')
        if rm:
            if re.search(r'AS\s*PER\s*ATTACHED\s*RIDER', rec['marks'], re.I):
                rec['marks'] = re.sub(r'AS\s*PER\s*ATTACHED\s*RIDER', rm, rec['marks'], flags=re.I).strip()
            elif not rec['marks']:
                rec['marks'] = rm
        rcn = rec.pop('rider_cont', '')
        if rcn:
            rec['cont'] = ';'.join(dict.fromkeys([c for c in (rec.get('cont') or '').split(';') if c] + rcn.split(';')))
        rd = rec.pop('rider_desc', '')
        rdb = rec.pop('rider_desc_boxed', '')
        if rd and (not rec['desc'] or re.search(r'AS\s*PER\s*ATTACHED', rec['desc'], re.I)):
            rec['desc'] = rd
            if rdb and not rec.get('desc_boxed'):
                rec['desc_boxed'], rec['desc_boxed_full'] = rdb, rd

    # จดหมาย: B/L ที่มีฟอร์มโครงสร้างอยู่แล้ว ใช้จดหมายเติมเฉพาะช่องว่าง (STATUS ฯลฯ);
    # จดหมาย 'CONSIGNEE AS PER ATTACHED SHEET' ส่ง STATUS ให้ B/L ย่อยทุกตัวของ B/L นั้นด้วย
    for bl, lr in LETTERS.items():
        sibs = [b for b in ENT if b == bl or (lr.get('as_per_attached') and re.fullmatch(re.escape(bl) + r'[A-Z]?', b))]
        if sibs:
            for b in sibs:
                e = ENT[b]
                e['pages'] = sorted(set(e['pages'] + lr['pages']))
                if not e['status_raw'] and lr['status_raw']:
                    e['status_raw'] = lr['status_raw']
                if b == bl:
                    for k in ('cont', 'dg', 'reefer', 'transit_raw'):
                        if not e.get(k) and lr.get(k):
                            e[k] = lr[k]
        else:
            lr.pop('as_per_attached', None)
            ENT[bl] = lr
    for rec in ENT.values():
        rec.pop('as_per_attached', None)

    # OCR: เฉพาะ B/L ที่ยังไม่มีข้อความ ENTER จริง — ไม่เขียนทับค่าที่อ่านจากข้อความ
    # ใบแนบ '== AS PER ATTACHED SHEET ==' เป็นข้อความ (KMBK 2026-12-29 หน้า 14)
    for p, ls in enumerate(L, 1):
        _hd = sorted(ls, key=lambda l: (round(l['y'] / 4), l['x']))[:8]      # 8 บรรทัดบนสุดของหน้า ไม่ใช่ลำดับในไฟล์
        if any('ATTACHED' in l['t'].upper() for l in _hd):
            _t = [nospace(l['t']) for l in _hd]              # ทีละบรรทัด: 'B/L NO: HASL…' ต่อด้วย 'SHIPPING MARK' ห้ามติดกัน
            for bl in [b for b in ENT if any(re.search(re.escape(b) + r'(?![A-Z0-9])', t) for t in _t)]:
                _use_attached_sheet(ENT[bl], _attached_sheet_text(ls, bl), p)

    info['ocr'] = []
    if ocr_todo and man_bls:
        OCR = {}
        OL = {}
        # ใบแนบหลาย B/L ต่อหน้าที่เป็นภาพสแกน (Quality / Globelink) — อ่านก่อน เพื่อให้ใบปะหน้าที่เป็นสแกนผูกกับ B/L เหล่านี้ได้
        for p in list(ocr_todo):
            ol = OL[p] = ocr_page(doc[p - 1])
            pool = {b: (man_bls[b] if isinstance(man_bls, dict) else {}) for b in man_bls}
            mr = _ocr_multi_layoutb(ol, pool) or _ocr_multi_globelink(ol, pool)
            mr = {b: r for b, r in mr.items() if b not in ENT}
            if len(mr) < 1:
                continue
            for b, r in mr.items():
                r['pages'] = [p]
                r['ocr'] = True
                r['low_confidence'] = True
                ENT[b] = finish(r)
                info['ocr'].append((p, b))
            ocr_todo.remove(p)
            scans[:] = [s for s in scans if s['page'] != p]
        for p in ocr_todo:
            ol = _ocr_join_sl(_ocr_fill_ink(doc[p - 1], OL.get(p) or ocr_page(doc[p - 1])))
            pool = {b: (man_bls[b] if isinstance(man_bls, dict) else {}) for b in man_bls}
            bl = _ocr_bl(ol, pool)                     # เทียบกับ MF ทุก B/L แล้วค่อยดูว่ามี ENTER จากข้อความแล้วหรือยัง
            done = bl if bl in ENT else None
            if bl in ENT:
                bl = None
            if not bl and not done:
                # สำเนาสแกนของใบแนบหลาย B/L ที่ได้ไฟล์ข้อความมาแล้ว (Quality ใบแนบ A–K สแกนตะแคง — SWIC 2026-11-30 หน้า 21-24)
                ons = nospace(' '.join(l['t'] for l in ol)).upper()
                # (+ ใบปะหน้าของ master B/L ที่ MF มีแต่ B/L ย่อย …903B,C… — Gateway หน้า 26)
                hits = [b for b in ENT if len(b) > 12 and (b in ons or (b[-1].isalpha() and b[:-1] in ons
                                                                         and b[:-1] not in ENT))]
                if hits:
                    for b2 in hits[1:]:
                        ENT[b2]['pages'] = sorted(set(ENT[b2]['pages'] + [p]))
                    done = hits[0]
            rv = _revised_markno(ol, p, L, kinds, ENT) if not bl else None
            if rv:
                # หน้าสแกนประทับ REVISED ของใบ MARK&NO. ที่มีหน้าข้อความอยู่แล้ว → ค่าใหม่แทนค่าเดิม (SWIC 2026-11-30 หน้า 27)
                for b2, r2 in rv.items():
                    e = ENT[b2]
                    for k in ('marks', 'desc', 'pkgs', 'pkgtype', 'gw', 'meas', 'cont'):
                        if r2.get(k) not in (None, ''):
                            e[k] = r2[k]
                    e['pages'] = sorted(set(e['pages'] + [p]))
                    e['ocr'] = True
                    e['cons_note'] = (e.get('cons_note', '') + ' ; ' if e.get('cons_note') else '') + \
                        f'ใช้ค่าจากหน้า {p} (สแกน ประทับ REVISED — แก้ไขแทนหน้าข้อความเดิม) อ่านด้วย OCR ตรวจด้วยตา'
                    info['ocr'].append((p, b2))
                scans[:] = [s for s in scans if s['page'] != p]
                continue
            if not bl:
                # สำเนาภาพของ B/L ที่อ่านจากข้อความได้แล้ว (ARRIVAL NOTICE ที่ลูกค้าเขียนกำกับแล้วสแกนแนบ)
                # → ใส่เลขหน้าให้ B/L นั้น ไม่นับเป็นหน้าที่อ่านไม่ได้ (ค่าใช้จากหน้าข้อความ)
                # หน้าต่อของเอกสารหลายหน้า ('2/3' 'MARKS (ต่อ)') — เป็นของ B/L ที่อยู่หน้าก่อน
                top = next((l['t'] for l in sorted(ol, key=lambda l: l['y'])), '')
                mpg = re.fullmatch(r'\s*(\d+)\s*/\s*(\d+)\s*', top)
                if not done and mpg and int(mpg.group(1)) > 1:
                    done = next((b for b, r in ENT.items() if p - 1 in r['pages']), None)
                if done:
                    _attached_img_desc(ENT[done], L[p - 1], ol, p)
                    _use_attached_sheet(ENT[done], _attached_sheet_text(ol, done), p,
                                        (man_bls.get(done) if isinstance(man_bls, dict) else None) or {})
                    ENT[done]['pages'] = sorted(set(ENT[done]['pages'] + [p]))
                    st = clean_status([a['t'] for a in A[p - 1] if is_status_line(a['t'])])
                    if st and not ENT[done].get('status_raw'):
                        ENT[done]['status_raw'] = st
                    info.setdefault('ocr_copy', []).append((p, done))
                    scans[:] = [s for s in scans if s['page'] != p]
                continue
            r = parse_ocr_page(ol, A[p - 1], p)
            if any(re.search(r'ATTACHED\s*RIDER', l['t'], re.I) for l in ol)                     and not any("SHIPPER'S LOAD" in l['t'].upper() for l in ol):
                # ATTACHED RIDER ที่เป็นภาพสแกน (SWDN 2026-11-27 หน้า 18) — รายละเอียดแทน 'AS PER ATTACHED DESCRIPTIONS'
                _rb, rmk, _rt, rdesc = parse_rider([dict(l, t=_ocr_num(l['t'])) for l in ol], p)
                if rdesc:
                    r['rider_desc'] = rdesc
                    r['rider_desc_boxed'] = _rider_boxed(ol, ink_rects(doc[p - 1]), A[p - 1])
                if rmk:
                    r['rider_marks'] = rmk
            if bl and not any("SHIPPER'S LOAD" in l['t'].upper() for l in ol)                     and not any(re.search(r'ATTACHED\s*RIDER', l['t'], re.I) for l in ol):
                # จดหมายแก้ MANIFEST ที่เป็นภาพสแกน (NEXUS: CNEE : / MARKS&NO. / DESCRIPTION OF GOODS — KMBK หน้า 39)
                # → ตัวอ่านจดหมายตัวเดียวกับหน้าที่มีข้อความ ใช้เมื่ออ่านได้ทั้งผู้รับและน้ำหนัก/จำนวน
                _np = _ocr_nippon_lines(doc[p - 1], ol)
                _lt = _np or [dict(l, t=_ocr_num(l['t'])) for l in ol]
                _lr = parse_letter(_lt, A[p - 1], p).get(bl) or next(iter(parse_letter(_lt, A[p - 1], p).values()), None)
                if _lr and _np:
                    apply_profile(_lr, _np, [])
                # ตารางแนวนอน (PHOENIX job-06 หน้า 59) ตัวอ่านจดหมายได้หัวคอลัมน์เป็นชื่อผู้รับ / B/L ปนใน MARKS → ไม่ใช้
                _bad = re.search(r'GROSS|WEIGHT|DESCRIPTION|MARKS|QUANTITY', _lr.get('cons') or '', re.I) if _lr else True
                if _lr and _lr.get('cons') and not _bad and 'HASL' not in (_lr.get('marks') or '').upper()                         and (_lr.get('gw') or _lr.get('pkgs')) and not r.get('cons'):
                    for k in ('cons', 'cont', 'pkgs', 'pkgtype', 'gw', 'meas', 'marks', 'desc', 'status_raw'):
                        if _lr.get(k) not in (None, ''):
                            r[k] = _lr[k]
            if any("SHIPPER'S LOAD" in l['t'].upper() for l in ol):
                # ARRIVAL NOTICE สแกน: ใช้ตัวอ่าน BLFORM ตัวเดียวกับหน้าที่มีข้อความ (OCR มีพิกัดครบ)
                # — ใช้เมื่ออ่านจำนวนหีบห่อและน้ำหนักได้ (ภาพเอียงจะอ่านคอลัมน์ไม่ได้ → ใช้ตัวอ่าน OCR เดิม)
                def _rb_of(_ol):
                    _bl_l = _ocr_blform_lines(_ol, bl)
                    # ลายมือปากกา ไม่ใช่ข้อความพิมพ์ — แต่ตัวพิมพ์สีแดงที่อ่านเป็น STATUS ได้ ('CY/CY' job-07 หน้า 1) เก็บไว้
                    # ช่อง Consignee ที่ลูกค้าป้ายสี / ตีกรอบ: ตัวพิมพ์ใหญ่ยาว ๆ ใต้ป้ายคือชื่อที่พิมพ์บนใบ ไม่ใช่ลายมือ (2026-12-25)
                    _cl = next((l for l in _bl_l if l['x'] < 90 and nospace(l['t']) == 'CONSIGNEE'), None)
                    _keep = lambda l: _cl is not None and (l is _cl or (l['x'] < 90 and 0 < l['y'] - _cl['y'] < 25 and re.fullmatch(
                        r"[A-Z0-9 .,()&'/-]{8,}", l['t'])))
                    _bl_l = [l for l in _bl_l if _keep(l) or not handwritten(doc[p - 1], l) or is_status_line(l['t'])
                             or re.fullmatch(r'(?:CY|CFS|FCL|LCL)\s*/\s*(?:CY|CFS|FCL|LCL)', l['t'].strip(), re.I)]
                    # VN 2026-11-30: กรอบปากกาในภาพสแกน = เครื่องหมายของลูกค้าแบบเดียวกับกรอบแดงบน PDF ; คำ (สำหรับกรอบที่ครอบ
                    # บางส่วนของบรรทัด) แบ่งจากบรรทัด OCR ตามสัดส่วนตัวอักษร
                    _words = []
                    for _l in _bl_l:
                        _cw = (_l['x1'] - _l['x']) / max(len(_l['t']), 1)
                        for _m in re.finditer(r'\S+', _l['t']):
                            _words.append((_l['x'] + _cw * _m.start(), _l['y'], _l['x'] + _cw * _m.end(), _l['y'] + 8, _m.group(0)))
                    return parse_blform(_bl_l, A[p - 1], p, gap_cut=True, boxes=ink_rects(doc[p - 1]), words=_words).get(bl)
                rb = _rb_of(ol)
                if BROWSER_OCR is not None:
                    # หน้าเว็บ: อ่านทั้งรอบลบหมึก (ol) และรอบปกติ → ใช้รอบที่อ่านได้ครบช่องกว่า แล้วเติมช่องที่ว่างจากอีกรอบ
                    _fk = ('cons', 'pkgs', 'pkgtype', 'gw', 'meas', 'marks', 'desc', 'dg')
                    _sc0 = lambda x: sum(x.get(k) not in (None, '') for k in _fk) if x else -1
                    _r0 = _rb_of(_ocr_join_sl(ocr_page(doc[p - 1])))
                    if _sc0(_r0) > _sc0(rb):
                        rb, _r0 = _r0, rb
                    for k in _fk if rb and _r0 else ():
                        if rb.get(k) in (None, '') and _r0.get(k) not in (None, ''):
                            rb[k] = _r0[k]
                # ตัวเลขที่ OCR อ่านแล้วไม่ตรง MF: อ่านซ้ำที่ 200 / 400 dpi แล้วใช้ค่าที่อ่านได้ตรงกันอย่างน้อย 2 ครั้ง
                # (เลข 0 มีขีดที่ 300 dpi อ่านเป็น 9: '12,39ø' — KMGY 2026-12-11 หน้า 9) ; หน้าเว็บ OCR ครั้งเดียว
                _mf = man_bls.get(bl) if isinstance(man_bls, dict) else None
                if rb and _mf and BROWSER_OCR is None:
                    _mv = {'gw': be.num(_mf.get('gw')), 'meas': be.num(_mf.get('meas')), 'pkgs': be.pkgnum(_mf.get('pkg_hdr'))}
                    _bad = [k for k in _mv if rb.get(k) is not None and _mv[k] is not None and abs(rb[k] - _mv[k]) > 0.001]
                    _lack = [k for k, on in (('pkgtype', rb.get('pkgs') and not rb.get('pkgtype')),
                                             ('dg', be.find_dg(str(_mf.get('desc') or '')) and not rb.get('dg'))) if on]
                    if _bad or _lack:
                        _alt = [x for x in (_rb_of(_ocr_join_sl(_ocr_fill_ink(doc[p - 1], ocr_page(doc[p - 1], dpi=d), d)))
                                            for d in (200, 400)) if x]
                        for k in _bad:
                            _vs = Counter(v for v in [rb.get(k)] + [x.get(k) for x in _alt] if v is not None)
                            _v, _c = _vs.most_common(1)[0] if _vs else (None, 0)
                            if _c >= 2 and _v != rb[k]:
                                rb[k] = _v
                        # ชนิดหีบห่อ / DG ที่รอบแรกอ่านไม่ออก (เส้นปากกา/กรอบชิดตัวหนังสือ) → เอาจากรอบที่อ่านได้ (2026-12-25)
                        if 'pkgtype' in _lack:
                            rb['pkgtype'] = next((x['pkgtype'] for x in _alt if x.get('pkgtype') and x.get('pkgs') == rb['pkgs']), '') \
                                or next((m.group(1) for d in (200, 400) for l in ocr_page(doc[p - 1], dpi=d) for m in [re.match(
                                    r"^(?:[\d.,]+\s*)?([A-Z]{3,}(?:\(S\))?)\W*SHIPPER'S LOAD", l['t'])] if m and PKG_WORD_RE.match(m.group(1))), '')
                        if 'dg' in _lack:
                            _dx = next((x for x in _alt if re.search(r'UN\D{0,5}\d{4}', x.get('dg') or '')
                                        and 'CLASS' in x['dg'].upper()), None)
                            if _dx:
                                rb.update({k: _dx[k] for k in ('dg', 'desc', 'desc_boxed', 'desc_boxed_full') if _dx.get(k)})
                if rb and rb.get('gw'):         # อ่านคอลัมน์น้ำหนักได้ = จับแนวฟอร์มได้ (จำนวนหีบห่ออาจว่างถ้าเลขเลอะ)
                    for k, v in r.items():      # ช่องที่ BLFORM ว่าง (เช่น STATUS CY/CY ที่พิมพ์บนฟอร์ม) เติมจากตัวอ่านเดิม
                        if k != 'pages' and v not in (None, '') and rb.get(k) in (None, ''):
                            rb[k] = v
                    r = rb
            if bl:
                for k, v in _ocr_letter_table(ol, bl, p).items():
                    # ป้ายช่องถัดไปที่ถูกอ่านเป็นชื่อผู้รับ ('GROSS WT.') ไม่ใช่ค่า
                    if r.get(k) in (None, '') or (k == 'cons' and re.match(r'^\W*(GROSS|MEASURE|STATUS|SHIPPING)', r[k], re.I)):
                        r[k] = v.lstrip(' .:') if k in ('marks', 'desc') else v
                _co = _ocr_callout_cons(ol, ink_rects(doc[p - 1]))
                if _co:
                    r['cons'] = _co
                    r['cons_note'] = ((r.get('cons_note') or '') + ' ; ' if r.get('cons_note') else '') + \
                        'CONSIGNEE ใช้ชื่อในกล่องที่ลูกค้าพิมพ์แก้บนใบ'
            _ts = typed_sheet(A[p - 1])
            if _ts:
                r.update(_ts)
                for k in ('marks', 'desc'):     # รอยขีดฆ่าสีแดงทับค่าเดิมไม่ใช่กรอบแดงของลูกค้า — ใช้ค่าที่พิมพ์ / ใบแนบ
                    r.pop(k + '_boxed', None)
                    r.pop(k + '_boxed_full', None)
                r['text_fields'] = sorted(set(r.get('text_fields') or []) | {k for k in ('cons',) if k in _ts})
                _sc = [c for c in conts_in(*[a['t'] for a in A[p - 1]]) if c]      # เลขตู้ที่ลูกค้าพิมพ์ = ข้อความจริง
                if _sc and set((r.get('cont') or '').split(';')) - set(_sc) and len(_sc) >= 2:
                    r['cont'] = _ocr_cont_mf(conts_in(r.get('cont') or '', *_sc), man_bls.get(bl) if isinstance(man_bls, dict) else None)
                r['cons_note'] = ((r.get('cons_note') or '') + ' ; ' if r.get('cons_note') else '') + \
                    'ใช้ค่าที่ลูกค้าพิมพ์ทับบนใบ (' + ', '.join(k for k in ('cons', 'pkgs', 'marks', 'gw', 'meas') if k in _ts).upper() + ')'
            # อ่านได้แต่ป้าย 'ENTER B/L STATUS :' ส่วนค่าเป็นภาษาไทยที่ OCR อ่านไม่ได้ → แจ้งให้ตรวจด้วยตา ไม่ใช่ค่า STATUS
            if re.fullmatch(r'\W*(?:ENTER\s*)?(?:B\s*/?\s*L\s*)?STATUS\W*', r.get('status_raw') or '', re.I):
                r['status_raw'] = ''
                r['stamp_status'] = p
            # '03 PIECE' = เลขตัวหน้าหาย (ปากกาชิดเลข) — ไม่ใช่จำนวนจริง
            _cut = next((m.group(1) for l in ol for m in [re.match(r'^0(\d{1,4})\s+[A-Z]{3,}', l['t'])] if m), None)
            if _cut and r.get('pkgs') == int(_cut):
                r['pkgs_cut'] = _cut
            if isinstance(man_bls, dict) and man_bls.get(bl):
                r['cont'] = _ocr_cont_missing(ol, r.get('cont'), man_bls[bl])
            # เลขตู้เดียวกันที่อ่านสองแบบ (6 เป็น 8): ตัวที่ check digit ผิดและต่างจากตู้ที่ถูกแค่หลักเดียว = อ่านเพี้ยน
            _cs = [c for c in (r.get('cont') or '').split(';') if c]
            r['cont'] = ';'.join(c for c in _cs if _iso6346_ok(c) or not any(
                _iso6346_ok(g) and sum(a != b for a, b in zip(c, g)) == 1 for g in _cs))
            info['ocr'].append((p, bl))
            scans[:] = [s for s in scans if s['page'] != p]     # OCR อ่านได้แล้ว — ไม่ใช่ "หน้าที่อ่านไม่ได้"
            if bl not in OCR:
                r['bl'] = bl
                OCR[bl] = r
                continue
            o = OCR[bl]                       # หน้าที่ 2 ของ B/L เดียวกัน (เช่น ATTACHED RIDER)
            o['pages'] = sorted(set(o['pages'] + [p]))
            o['cont'] = ';'.join(dict.fromkeys([c for c in (o['cont'] + ';' + r['cont']).split(';') if c]))
            for k, v in r.items():
                if k not in ('pages', 'bl') and v not in (None, '') and o.get(k) in (None, ''):
                    o[k] = v
        for bl, r in OCR.items():
            r['ocr'] = True
            r['low_confidence'] = True
            rd = r.pop('rider_desc', '')
            rdb = r.pop('rider_desc_boxed', '')
            if rd and (not r.get('desc') or re.search(r'AS\s*PER\s*ATTACHED', r['desc'], re.I)):
                r['desc'] = rd
                if rdb and not r.get('desc_boxed'):
                    r['desc_boxed'], r['desc_boxed_full'] = rdb, rd
            _cut = r.pop('pkgs_cut', None)
            if r.get('pkgs') is None and _cut is None:      # อ่านจำนวนในแถวไม่ได้ → ยอดที่พิมพ์ไว้ใน DESC เอง
                _mt = re.search(r'\bTOTAL\s*PACKAGES?\s*:?\s*([\d,]+)\s+((?:TIN\s+)?[A-Z]{3,})', r.get('desc') or '', re.I)
                if _mt:
                    r['pkgs'], r['pkgtype'] = int(_mt.group(1).replace(',', '')), _mt.group(2)
            if _cut:                    # ใช้ยอด 'TOTAL: 123 PIECES' ของใบแนบ ถ้าลงท้ายด้วยเลขที่อ่านได้ ; ไม่มี = เว้นว่าง
                _mt = re.search(r'\bTOTAL\s*:?\s*([\d,]+)\s+[A-Z]{3,}', r.get('desc') or '', re.I)
                _tv = int(_mt.group(1).replace(',', '')) if _mt else None
                r['pkgs'] = _tv if _tv and str(_tv).endswith(_cut) else None
            rm = r.pop('rider_marks', '')     # หน้า ATTACHED RIDER ที่เป็นภาพสแกนด้วย
            if rm and re.search(r'AS\s*PER\s*ATTACHED\s*RIDER', r['marks'] or '', re.I):
                r['marks'] = re.sub(r'AS\s*PER\s*ATTACHED\s*RIDER', rm, r['marks'], flags=re.I).strip()
            elif rm and not r['marks']:
                r['marks'] = rm
            ENT[bl] = finish(r)

    # จดหมายที่ช่อง B/L NO. ว่าง: จับคู่กับ B/L ใน MF ที่ยังไม่มี ENTER — G.W. ตรง และ (จำนวนหีบห่อหรือชื่อผู้รับ) ตรง
    # ต้องได้ตัวเดียวเท่านั้น; แถวเป็นสีส้ม พร้อมหมายเหตุให้ตรวจด้วยตา (SAWASDEE MIMOSA 2611S หน้า 30)
    if no_bl and isinstance(man_bls, dict):
        def _n(v):
            try:
                return be.num(re.sub(r'[^\d.,]', '', str(v or '')) or None)
            except Exception:
                return None
        for r in no_bl:
            if r.get('gw') is None:
                continue
            cw = set(re.findall(r'[A-Z]{3,}', (r.get('cons') or '').upper())) - {'CO', 'LTD', 'COMPANY', 'LIMITED', 'THE'}
            cand = []
            for b, m in man_bls.items():
                if b in ENT or _n(m.get('gw')) is None or abs(_n(m.get('gw')) - r['gw']) > 0.5:
                    continue
                mw = set(re.findall(r'[A-Z]{3,}', str(m.get('cons') or '').upper()))
                mp = _n((str(m.get('pkg_hdr') or '').split() or [''])[0])       # '18 PX (PALLET(s))'
                if (r.get('pkgs') and mp == r['pkgs']) or len(cw & mw) >= 2:
                    cand.append(b)
            if len(cand) == 1:
                r['bl'] = cand[0]
                r['low_confidence'] = True
                r['cons_note'] = (r.get('cons_note', '') + ' ; ' if r.get('cons_note') else '') + \
                    'ENTER ไม่มีเลข B/L — จับคู่กับ MF จาก G.W./จำนวน/ผู้รับ ตรวจด้วยตา'
                ENT[cand[0]] = r
                info.setdefault('no_bl', []).append((r['pages'][0], cand[0]))
    # หน้าที่มีภาพวางทับข้อความ (ค่าจากภาพอ่านด้วย OCR) → แถวสีส้ม ตรวจด้วยตา (KUS 2026-11-30)
    for r in ENT.values():
        if set(r.get('pages') or []) & IMG_OCR_PAGES:
            r['ocr'] = True
    info['img_ocr'] = sorted(IMG_OCR_PAGES)
    return ENT, info


# ═══════════════ OCR สำรอง สำหรับหน้าที่ไม่มีตัวอักษร (ภาพสแกน / ข้อความถูกแปลงเป็นเส้น) ═══════════════
# ใช้ Windows.Media.Ocr ผ่าน win_ocr.ps1 (มีใน Windows 10/11 ไม่ต้องติดตั้ง). ค่าที่ได้ "ไม่น่าเชื่อถือเต็มที่"
# (ฟอร์ม Heung-A ใช้เลข 0 มีขีด → OCR อ่านเป็น Ø/ø/e) — B/L ที่ได้จาก OCR จึงขึ้นสีส้ม ตรวจด้วยตาเสมอ
OCR_PS = os.path.join(_HERE, 'win_ocr.ps1')
_OCR_DIGIT = str.maketrans({'Ø': '0', 'ø': '0', 'e': '0', 'o': '0', 'O': '0', 'D': '0', 'Q': '0',
                            'g': '9', 'l': '1', 'I': '1', '|': '1', 'B': '8'})
_OCR_PKG_RE = re.compile(r'\b(\d[\d,]*)\s+(CASES?|CARTONS?|CTNS?|PALLETS?|PLTS?|PKGS?|PACKAGES?|BAGS?|DRUMS?|'
                         r'ROLLS?|PIECES?|PCS|SETS?|BOX(?:ES)?|BUNDLES?|UNITS?)\b', re.I)


# หน้าเว็บ (Pyodide ในเบราว์เซอร์): ไม่มี OCR ของ Windows — รอบแรกจด "หน้าที่ต้อง OCR" ไว้ใน OCR_WANTED,
# หน้าเว็บ OCR ด้วย Tesseract.js แล้วใส่ผลใน BROWSER_OCR {เลขหน้า 0-based: [{x,y,x1,y1,t} พิกเซลที่ 300 dpi]} แล้วรันรอบสอง
BROWSER_OCR = None
OCR_WANTED = set()


def ocr_source(pg):
    """หน้าที่จะส่งเข้า OCR: ถ้าลูกค้าพิมพ์ครบหลายช่องทับใบสแกน (typed_sheet) ให้ซ่อนกล่องที่พิมพ์นั้นก่อน — ค่าที่พิมพ์อ่านจาก
       PDF ตรง ๆ อยู่แล้ว แต่ตัวใหญ่ที่อยู่ระดับเดียวกับแถวเลขตู้ทำให้ OCR (โดยเฉพาะ Tesseract บนเว็บ) อ่านแถวนั้นไม่ออก"""
    if not typed_sheet(page_annots(pg)):
        return pg
    d = pymupdf.open()
    d.insert_pdf(pg.parent, from_page=pg.number, to_page=pg.number, annots=True)
    q = d[0]
    for a in list(q.annots() or []):
        t = [re.sub(r'\s+', ' ', x).strip() for x in re.split(r'[\r\n]+', a.info.get('content', '') or '')]
        if a.type[1] == 'FreeText' and typed_sheet([{'lines': t}]):
            q.delete_annot(a)
    q._keep_doc = d
    return q


def noink_pix(pg, dpi=300):
    """ภาพขาวดำของหน้าที่ลบหมึกปากกาสี (จุดที่สีจัด) ออกแล้ว — ใช้ทั้งในเครื่องและหน้าเว็บ"""
    import numpy as np
    pix = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
    rgb = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB)
    a = np.frombuffer(rgb.samples, dtype=np.uint8).reshape(rgb.height, rgb.stride)[:, :rgb.width * 3]
    a = a.reshape(rgb.height, rgb.width, 3).astype(np.int16)
    g = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.stride)[:, :pix.width].copy()
    g[(a.max(axis=2) - a.min(axis=2)) > 60] = 255
    return pymupdf.Pixmap(pymupdf.csGRAY, pix.width, pix.height, g.tobytes(), False)


def ocr_page(pg, dpi=300, noink=False):
    """คืนบรรทัด OCR แบบเดียวกับ page_lines (พิกัด pt) — ไม่มี OCR (ไม่ใช่ Windows) คืน []
       noink: ลบหมึกปากกาสี (จุดที่สีจัด) ออกก่อน OCR — กรอบปากกาที่ตีชิดบรรทัดทำให้ OCR อ่านบรรทัดนั้นไม่ออก"""
    if BROWSER_OCR is not None:
        raw = BROWSER_OCR.get(-(pg.number + 1) if noink else pg.number)      # คีย์ลบ = รอบลบหมึกสีของหน้านั้น (2026-12-25)
        if raw is None and noink:
            return []
        if raw is None:
            OCR_WANTED.add(pg.number)
            return []
        k = 72 / dpi
        return [{'x': l['x'] * k, 'y': l['y'] * k, 'x1': l['x1'] * k, 't': l['t']} for l in raw if l.get('t')]
    if os.name != 'nt' or not os.path.exists(OCR_PS):
        return []
    import json
    import subprocess
    import hashlib
    pg = ocr_source(pg)
    # แคชผล OCR ตามเนื้อภาพ (ชุดใหญ่ 300 หน้า/สแกน 100 หน้า รันซ้ำไม่ต้อง OCR ใหม่) — อยู่ในโฟลเดอร์ temp ของเครื่อง
    pix = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
    if noink:
        try:
            pix = noink_pix(pg, dpi)
        except Exception:
            return []
    cdir = os.path.join(tempfile.gettempdir(), 'bundle_enter_ocr_cache')
    cfile = os.path.join(cdir, hashlib.md5(pix.samples).hexdigest() + '.json')
    raw = None
    if os.path.exists(cfile):
        try:
            with open(cfile, encoding='utf-8') as f:
                raw = json.load(f)
        except Exception:
            raw = None
    if raw is None:
        fd, png = tempfile.mkstemp(suffix='.png')
        os.close(fd)
        try:
            pix.save(png)
            r = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', OCR_PS, png],
                               capture_output=True, timeout=120)
            raw = json.loads(r.stdout.decode('utf-8-sig') or '[]')
            try:
                os.makedirs(cdir, exist_ok=True)
                with open(cfile, 'w', encoding='utf-8') as f:
                    json.dump(raw, f, ensure_ascii=False)
            except OSError:
                pass
        except Exception:
            return []
        finally:
            try:
                os.remove(png)
            except OSError:
                pass
    k = 72 / dpi
    return [{'x': l['x'] * k, 'y': l['y'] * k, 'x1': l['x1'] * k, 't': l['t']} for l in raw if l.get('t')]


def _ocr_fill_ink(pg, ol, dpi=300):
    """บรรทัดพิมพ์ที่ลูกค้าตีกรอบ/ขีดด้วยปากกาสีก่อนสแกน: OCR อ่านบรรทัดในกรอบหาย/ผิด (HAHM VN 2026-12-11 หน้า 37:
       กรอบปากกาน้ำเงินรอบบรรทัดชื่อสินค้า หายทั้งบรรทัด) → OCR อีกรอบแบบลบหมึกสี
       แล้วใช้บรรทัดของรอบนั้นแทนบรรทัดที่อยู่ในกรอบปากกา (หน้าเว็บไม่มีรอบนี้)"""
    if BROWSER_OCR is not None and ol:
        # หน้าเว็บ (Tesseract): กรอบปากกาทำให้บรรทัดรอบ ๆ หายหรือติดกันทั้งแถว → ใช้รอบลบหมึกเป็นหลัก
        # แล้วเติมบรรทัดที่มีเฉพาะรอบปกติ (ข้อความพิมพ์สี เช่น 'STATUS : CY')
        ni = ocr_page(pg, dpi, noink=True)
        _sl = lambda ls: any("SHIPPER'S LOAD" in l['t'].upper() for l in ls)
        if len(ni) < 0.6 * len(ol) or (_sl(ol) and not _sl(ni)):    # แถวหลักของฟอร์มหายในรอบลบหมึก = ใช้รอบปกติ
            return ol
        # ป้ายสี (ไฮไลต์): รอบลบหมึกลบตัวหนังสือไปด้วย → บรรทัดที่รอบปกติอ่านได้ครบกว่าชัดเจนใช้ของรอบปกติ
        _n = lambda l: len(re.sub(r'[^A-Z0-9]', '', l['t']))
        for l in ol:
            hit = [a for a in ni if abs(a['y'] - l['y']) < 5 and a['x'] >= l['x'] - 5 and a['x1'] <= l['x1'] + 5]
            if _n(l) >= 8 and hit and sum(map(_n, hit)) < 0.7 * _n(l):
                ni = [a for a in ni if a not in hit] + [l]
        return ni + [l for l in ol if re.search(r'[A-Za-z0-9]{2}', l['t']) and not any(
            abs(a['y'] - l['y']) < 8 and min(a['x1'], l['x1']) - max(a['x'], l['x']) > -5 for a in ni) and l not in ni]
    if not ol:
        return ol
    rs = ink_rects(pg)
    if not rs:
        return ol
    inr = lambda l: any(r.x0 - 2 <= (l['x'] + l['x1']) / 2 <= r.x1 + 2 and r.y0 - 2 <= l['y'] + 4 <= r.y1 + 2 for r in rs)
    add = [l for l in ocr_page(pg, dpi, noink=True) if inr(l)]
    if not add:
        return ol
    ov = lambda a, b: abs(a['y'] - b['y']) < 5 and min(a['x1'], b['x1']) - max(a['x'], b['x']) > 0
    an = lambda l: len(re.sub(r'[^A-Za-z0-9]', '', l['t']))
    # ใช้รอบลบหมึกเฉพาะ (1) บรรทัดที่รอบปกติอ่านไม่เจอเลย หรือ (2) อ่านได้ยาวกว่าชัดเจน (≥ 3 ตัวอักษร/ตัวเลข) —
    # รอบลบหมึกอ่านบรรทัดอื่นผิดได้ (ลบสีของตัวพิมพ์สีด้วย) จึงไม่ใช้แทนทั้งกรอบ
    out, used = [], set()
    for l in ol:
        best = max((a for a in add if ov(l, a)), key=an, default=None) if inr(l) else None
        # ตัวเลขที่รอบปกติอ่านได้ต้องยังอยู่ครบในรอบลบหมึก — ไม่ให้รอบลบหมึกเปลี่ยนเลข (job-06 หน้า 141: 'UN:3082' → 'UN:3982')
        nums = lambda l: re.findall(r'\d+', l['t'])
        if best is not None and an(best) >= an(l) + 3 and id(best) not in used \
                and all(n in nums(best) for n in nums(l)):
            out.append(best)
            used.add(id(best))
        else:
            out.append(l)
    # บรรทัดใหม่ต้องไม่ซ้อนบรรทัดเดิมเลย (ห่างแนวตั้ง ≥ 8pt หรือไม่ทับแนวนอน) — กันข้อความซ้ำ 'MODIFIED) MODIFIED)'
    near = lambda a, b: abs(a['y'] - b['y']) < 8 and min(a['x1'], b['x1']) - max(a['x'], b['x']) > -5
    return out + [a for a in add if id(a) not in used and not any(near(a, l) for l in ol)]


def _ocr_num(t):
    """แก้ตัวที่ OCR อ่านเลข 0 มีขีดผิด เฉพาะคำที่เป็นตัวเลขเป็นหลัก ('2eø.øeee' → '200.0000')"""
    def fix(w):
        if re.search(r'\d', w) and re.fullmatch(r'[\dØøeoODQgIl|B,./:\-]+', w):     # '2B.eeøe' = 28.0000
            return w.translate(_OCR_DIGIT)
        return w
    # ตัวเลขที่ OCR แยกด้วยช่องว่างหลังจุด/จุลภาค ('55. eoeo', '49, øee' — SWDN 2026-11-27) → ต่อกลับ
    t = re.sub(r'(\d[.,])\s+(?=[\dØøeoOD]{2,}(?![A-Za-z]))', r'\1', t)
    # ทศนิยมที่ขึ้นต้นด้วย l / I (= 1) หลังช่องว่าง ('5,752. lee' — HAHM 2026-12-11 หน้า 5)
    t = re.sub(r'(\d\.)\s+(?=[lI][\dØøeoOD]{1,3}\b)', r'\1', t)
    # น้ำหนักที่หลักร้อยอ่านเป็นตัวอักษรทั้งก้อน ('12, gee. eee KGS' = 12,900.000) / 'TEMP:-e.5' = -0.5 (2026-12-25)
    t = re.sub(r'\b(\d{1,3}),\s*([\dgØøeoOD]{3})\.\s*([\dØøeoOD]{2,4})(?=\s*KGS?\b)',
               lambda m: f'{m.group(1)},{m.group(2)}.{m.group(3)}'.translate(_OCR_DIGIT), t)
    t = re.sub(r'(TEMP\s*:?\s*[-+]?\s*)[eoøØ](?=\.\d)', r'\g<1>0', t)
    # 'UN: 3077' ที่ OCR อ่านเป็น 'IJN: 3077' (SWDN p.1 2026-12-03)
    t = re.sub(r'\bI[JIl]N[\s:•.]*(?=\d{4}\b)', 'UN: ', t)
    # น้ำหนักติดหน่วย ('le,000KG' = 10,000KG)
    t = re.sub(r'\b(?=[^\s]*\d)[\dØøeoOlI]{1,3},[\dØøeoO]{3}(?=KGS?\b)', lambda m: m.group(0).translate(_OCR_DIGIT), t)
    # หลักพันคั่นด้วยช่องว่าง ('17 760.eae KGS' = 17,760.000 — SWBT p.6)
    t = re.sub(r'\b(\d{1,3})\s(?=[\dØøeoOD]{3}[.,][\dØøeoOD])', r'\1,', t)
    return ' '.join(fix(w) for w in t.split())


_OCR_LOOKALIKE = {frozenset(p) for p in ('08', '06', '68', '38', '56', '17', '09', '35')}


def _lev(a, b):
    """ระยะแก้ไข — ตัวเลขที่ OCR สับสนบ่อย (0/8, 6/8, 1/7 …) คิด 0.5 ('HASLC00000000000' ↔ HASLC00000000000)"""
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            sub = 0 if ca == cb else (0.5 if frozenset((ca, cb)) in _OCR_LOOKALIKE else 1)
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + sub))
        prev = cur
    return prev[-1]


def _ocr_plain(t):
    """ตัดเครื่องหมายเหนือ/ใต้ตัวอักษรละติน ('HÄSL' → 'HASL') แต่คง Ø/ø ไว้ (เลข 0 มีขีด)"""
    import unicodedata
    return ''.join(c if c in 'Øø' else unicodedata.normalize('NFKD', c)[0] for c in t)


def _bl_other_cargo(conts, cons_txt, m):
    """หน้า ENTER มีเลขตู้ (check digit ถูก) แต่ไม่ตรงตู้ใดของ B/L นี้ใน MF และไม่มีชื่อผู้รับของ MF เลย = คนละ B/L
       (ENTER รวม 2 ลำเรือ: เลข B/L ของอีกลำต่างจาก B/L ใน MF แค่ 1–2 ตัว — 2026-12-25)"""
    mc = set(re.findall(r'[A-Z]{3}[UJZ]\d{7}', str((m or {}).get('cont') or '')))
    conts = {c for c in conts if _iso6346_ok(c)}
    if not mc or not conts or mc & conts:
        return False
    page = re.sub(r'[^A-Z0-9]', '', str(cons_txt or '').upper())
    key = re.sub(r'[^A-Z0-9]', '', str((m or {}).get('cons') or '').upper())[:8]
    return not (len(key) >= 4 and key in page)


def _ocr_bl(lines, man_bls):
    """เลข B/L ใน MF ที่ใกล้เลขบนหน้านี้ที่สุด — ไม่รับตัวที่เลขต่างกันและสินค้าบนหน้าเป็นของ B/L อื่นชัดเจน"""
    b = _ocr_bl_near(lines, man_bls)
    if b and isinstance(man_bls, dict):
        ns = nospace(' '.join(l['t'] for l in lines))
        if b not in ns and _bl_other_cargo(conts_in(_ocr_cont_fix(' '.join(_ocr_num(l['t']) for l in lines))), ns, man_bls[b]):
            return None
    return b


def _ocr_bl_near(lines, man_bls):
    """เลข B/L จาก OCR ('HASLKØ226egee795') → B/L ใน MANIFEST ที่ใกล้ที่สุด (ต่างไม่เกิน 2 ตัว และไม่กำกวม)"""
    best = []
    for l in lines:
        # ตัวอักษรหลัง HASL อาจหาย ('HASL1022611øe793' = HASLK00000000000) หรือเลขถูกอ่านเป็น O/L ('HASLKO000LOO00L0')
        # ตัวพิมพ์เล็กก็ได้ ('HASLce1261e17675', 'HAsL01261ee4eee' — SAWASDEE MIMOSA 2611S)
        # 'HÄSLK01260000000' (OCR ใส่จุดบนตัว A — KMBK หน้า 4) → ตัดเครื่องหมายเหนือตัวอักษรก่อน
        for m in re.finditer(r'HAS[Ll]([A-Za-z0-9])([0-9A-Za-zØø]{8,14})', _ocr_plain(l['t']).replace(' ', ''), re.I):
            g1 = m.group(1).upper() if m.group(1).isalpha() else m.group(1).translate(_OCR_DIGIT)
            cand = 'HASL' + g1 + m.group(2).translate(_OCR_DIGIT).upper().replace('L', '1')
            for b in man_bls:
                # OCR อาจอ่านเลข B/L ติดกับข้อความถัดไป ('HASLC0000000000THSC' = HASLC00000000000 + 'THS C…')
                d = min(_lev(cand, b), _lev(cand[:len(b)], b) + 0.5 if len(cand) > len(b) else 99)
                # ตัวอักษรท้าย B/L ย่อยที่ OCR อ่านเป็นตัวเลข ('…2727I' → '…27271' — SWVG 2026-12-17 หน้า 5)
                # = ตรงพอดี (เดิมได้ B/L หลัก '…2727' ระยะ 0.5 จึงถูกนับเป็นสำเนาของ B/L หลัก)
                if _ocr_suffix_eq(cand, b):
                    d = 0
                if d <= 2:
                    best.append((d, b))
    cset = set()
    if isinstance(man_bls, dict):
        # เลขตู้บนหน้า (OCR อ่านเลขตู้ได้ดีกว่าเลข B/L) → B/L ใน MF ที่มีตู้นั้น
        pconts = set(conts_in(_ocr_cont_fix(' '.join(_ocr_num(l['t']) for l in lines))))
        if pconts:
            cset = {b for b, m in man_bls.items() if pconts & set(re.findall(r'[A-Z]{3}[UJZ]\d{7}', str(m.get('cont') or '')))}
    if not best:
        # เลข B/L อ่านไม่ออก ('HASLce1261æe11e') แต่เลขตู้ชี้ B/L ได้ตัวเดียว (SAWASDEE MIMOSA 2611S หน้า 143)
        return cset.pop() if len(cset) == 1 else None
    dmin = min(d for d, _ in best)
    top = {b for d, b in best if d == dmin}
    if len(top) > 1 and cset and len(top & cset) == 1:
        return (top & cset).pop()
    if len(cset) == 1 and not (top & cset) and dmin > 1:      # เลข B/L ใกล้ตัวอื่นแบบหลวม ๆ แต่เลขตู้ชัด → เชื่อเลขตู้
        return cset.pop()
    if len(top) > 1 and isinstance(man_bls, dict):
        # เลขกำกวม: เลือกตัวที่ชื่อผู้รับใน MF ปรากฏบนหน้านั้น ('…1077' + 'THS CO., LTD.' = HASLC00000000000)
        page = re.sub(r'[^A-Z0-9]', '', ' '.join(l['t'] for l in lines).upper())
        key = lambda b: re.sub(r'[^A-Z0-9]', '', str(man_bls[b].get('cons') or '').upper())[:8]
        top = {b for b in top if len(key(b)) >= 4 and key(b) in page}
    return top.pop() if len(top) == 1 else None


def _ocr_rows(ls, tol=5):
    """บรรทัด OCR ที่อยู่แนวเดียวกัน (y ต่างไม่เกิน tol) รวมเป็นแถว เรียงซ้าย→ขวา"""
    rows = []
    for l in sorted(ls, key=lambda l: l['y']):
        if rows and abs(l['y'] - rows[-1][0]['y']) <= tol:
            rows[-1].append(l)
        else:
            rows.append([l])
    return [' '.join(x['t'].strip() for x in sorted(r, key=lambda x: x['x'])) for r in rows]


def _ocr_kgs(t):
    """'457 200 KGS' (OCR ทำจุดหาย) → 457.200 ; '1, 006 .400 KGS' → 1006.400"""
    t = re.sub(r'(\d)\s*([,.])\s*(\d)', r'\1\2\3', _ocr_num(t))
    t = re.sub(r'\b(\d[\d,]*)\s+(\d{3})(?=\s*(?:KGS?|RGS|CBM)\b)', r'\1.\2', t)
    return t


def _ocr_suffix_eq(cand, b):
    """B/L ย่อยที่ตัวอักษรท้ายถูก OCR อ่านเป็นเลขที่หน้าตาเหมือนกัน ('…2727I' อ่านได้ '…27271' — SWVG 2026-12-17
       หน้า 5) = ตรงพอดี (ระยะ 0) ; เดิมได้ระยะ 1 เท่ากับ B/L ย่อยทุกตัว (…2727A–I) และ B/L หลัก จึงเลือกไม่ได้"""
    return len(b) > 1 and b[-1].isalpha() and len(cand) == len(b) and cand[:-1] == b[:-1] \
        and cand[-1] == {'I': '1', 'L': '1', 'O': '0', 'S': '5', 'B': '8', 'G': '6', 'Z': '2'}.get(b[-1])


def _ocr_bl_pick(val, blk_txt, pool, taken=()):
    """เลข B/L ในใบแนบหลาย B/L (OCR อาจทำตัวท้ายหาย/อ่าน I เป็น 1, O เป็น 0: '…0000' '…00001' '…00000')
       → B/L ใน MF ที่ใกล้ที่สุด ถ้าใกล้พอ ๆ กันหลายตัว เลือกตัวที่ชื่อผู้รับใน MF อยู่ในชุดนั้น"""
    cands = {}
    for l in val:
        for m in re.finditer(r'HAS[Ll]([A-Za-z0-9])([0-9A-Za-zØø]{8,14})', _ocr_plain(l['t']).replace(' ', ''), re.I):
            g1 = m.group(1).upper() if m.group(1).isalpha() else m.group(1).translate(_OCR_DIGIT)
            raw = m.group(2).upper()
            for cand in {'HASL' + g1 + raw.translate(_OCR_DIGIT).replace('L', '1'),
                         'HASL' + g1 + raw[:-1].translate(_OCR_DIGIT).replace('L', '1') + raw[-1]}:
                for b in pool:
                    d = 0 if _ocr_suffix_eq(cand, b) else _lev(cand, b)
                    if d <= 2 and b not in taken:
                        cands[b] = min(d, cands.get(b, 9))
    if not cands:
        return None
    dmin = min(cands.values())
    near = [b for b, d in cands.items() if d <= dmin + 1]
    if len(near) > 1 and isinstance(pool, dict):
        page = re.sub(r'[^A-Z0-9]', '', blk_txt.upper())
        def ov(b):
            ws = [w for w in re.findall(r'[A-Z0-9]{3,}', str((pool.get(b) or {}).get('cons') or '').upper())
                  if w not in ('LTD', 'THE', 'COMPANY', 'LIMITED', 'THAILAND', 'INTERNATIONAL', 'CORPORATION')]
            return sum(w in page for w in ws) / max(len(ws), 1)
        sc = {b: ov(b) for b in near}
        best = max(sc.values())
        top = [b for b in near if sc[b] == best]
        if best > 0 and len(top) == 1:
            return top[0]
    top = [b for b, d in cands.items() if d == dmin]
    return top[0] if len(top) == 1 else None


def _ocr_cont_mf(conts, m):
    """เลขตู้ OCR ที่ check digit ผิด ('ALHU0000000' — H อ่านเป็น A) ต่างจากตู้ของ B/L นี้ใน MF 1 ตัว → ใช้เลขตู้ใน MF"""
    mf = re.findall(r'[A-Z]{3}[UJZ]\d{7}', str((m or {}).get('cont') or ''))
    if isinstance(conts, str):
        # อ่านเป็นเลขตู้ไม่ได้เลย ('HLHU12345i7/4ö' 'HLHU123ii67') → เทียบกับตู้ของ B/L นี้ใน MF ต่างไม่เกิน 2 ตัว และไม่กำกวม
        tk = re.search(r'([A-Z]{4})([0-9A-Za-zÖöØø]{7})', conts)
        near = [x for x in mf if tk and sum(a != b for a, b in zip(x, tk.group(1) + tk.group(2))) <= 2]
        return near[0] if len(near) == 1 else ''
    out = []
    for c in conts:
        if not _iso6346_ok(c):
            near = [x for x in mf if len(x) == len(c) and sum(a != b for a, b in zip(x, c)) == 1]
            c = near[0] if len(near) == 1 else c
        out.append(c)
    return ';'.join(dict.fromkeys(out))


def _ocr_cont_missing(ol, cont, m):
    """ตู้ใน MF ที่ยังไม่พบบนหน้า แต่ OCR มีเลขตู้ที่บางหลักอ่านเป็นตัวอักษร ('ABCU1te4567') — รับเมื่อหลักที่อ่านเป็นตัวเลขได้
       ตรงกันทุกตัว (ตัวเลขต่างแม้ตัวเดียว = ไม่รับ จึงไม่กลบเลขตู้ที่ผิดจริง) ตัวที่อ่านไม่ออกไม่เกิน 3 หลัก และตรง MF ตู้เดียว"""
    have = [c for c in (cont or '').split(';') if c]
    miss = [c for c in re.findall(r'[A-Z]{3}[UJZ]\d{7}', str((m or {}).get('cont') or '')) if c not in have]
    if not miss:
        return cont
    for l in ol:
        for t in re.findall(r'(?=([A-Z]{3}[UJZ][0-9A-Za-zØø]{7}))', l['t'].replace(' ', '')):
            bad = sum(not (ch.isascii() and ch.isdigit()) for ch in t[4:])
            if not 1 <= bad <= 3:
                continue
            hit = [c for c in miss if c[:4] == t[:4] and all(a == b or not (a.isascii() and a.isdigit()) for a, b in zip(t[4:], c[4:]))]
            if len(hit) == 1:
                have.append(hit[0])
                miss.remove(hit[0])
    return ';'.join(have)


def _ocr_multi_layoutb(ol, pool):
    """ใบแนบหลาย B/L แบบ Quality/Able ที่เป็นภาพสแกน: แต่ละชุด = จำนวน/น้ำหนัก/CBM บนสุด → MARKS (ซ้าย) + DESC (กลาง)
       → CONSIGNEE : / CONT.NO. : / B/L NO. : (ล่างสุด, ค่าอยู่คอลัมน์กลาง) — KMBK 2026-12-04 หน้า 5-9
       ยึดบรรทัดเลข B/L ในคอลัมน์ค่า (ป้าย 'B/L NO.' อาจหายจาก OCR)"""
    if not any(re.match(r'CONSIGNEE', l['t'].strip(), re.I) and l['x'] < 150 for l in ol) or \
            not any(re.match(r'CONT\s*\.?\s*N[O0]', l['t'].strip(), re.I) and l['x'] < 150 for l in ol):
        return {}
    anchors = sorted([l for l in ol if 150 < l['x'] < 400 and re.match(r'\s*HAS[Ll]\w{9,}', l['t'].replace(' ', ''))],
                     key=lambda l: l['y'])
    if not anchors:
        return {}
    vx = sorted(a['x'] for a in anchors)[len(anchors) // 2]
    out, taken = {}, set()
    top = min((l['y'] + 8 for l in ol if re.search(r'GROSS\s*WT|DESCRIPTIONS?\s+OF\s+GOODS|MARKS\s*&', l['t'], re.I)),
              default=0)
    for an in anchors:
        valcol = [l for l in ol if abs(l['x'] - vx) < 25 and l is not an]
        ctv = next((l for l in sorted(valcol, key=lambda l: -l['y']) if 4 < an['y'] - l['y'] < 22), None)
        con = next((l for l in ol if re.match(r'CONSIGNEE', l['t'].strip(), re.I) and l['x'] < 150
                    and 0 < an['y'] - l['y'] < 50), None)
        ybase = ctv['y'] if ctv else an['y'] - 12
        cy0 = (con['y'] - 9) if con else ybase - 22
        consl = [l for l in ol if l['x'] >= vx - 25 and cy0 <= l['y'] < ybase - 3 and l['y'] > top]
        cons = ' '.join(_ocr_rows(consl))
        body = [l for l in ol if top < l['y'] < min([cy0] + [l2['y'] for l2 in consl]) - 1
                and not re.match(r'TOTAL\b', l['t'].strip(), re.I)]
        bl = _ocr_bl_pick([an], cons + ' ' + ' '.join(l['t'] for l in body), pool, taken)
        top = an['y'] + 6
        if not bl:
            continue
        taken.add(bl)
        rec = blank(bl, 0)
        rec['cons'] = cons
        if ctv:
            _cs = conts_in(_ocr_cont_fix(_ocr_num(ctv['t'])))
            _m = pool.get(bl) if isinstance(pool, dict) else None
            rec['cont'] = _ocr_cont_mf(_cs, _m) if _cs else _ocr_cont_mf(ctv['t'], _m)
        # คอลัมน์ GROSS WT.& MEAS อยู่ขวา (x>380) — 'XM3108ZM 100.000 KG' ในรายละเอียดสินค้าไม่ใช่น้ำหนัก
        right = [l for l in body if l['x'] > 380 and (re.search(r'KGS?|RGS|CBM', l['t'], re.I) or
                                                      re.fullmatch(r'[\d,.\s]+', l['t'].strip()))]
        rt = _ocr_kgs(' '.join(_ocr_rows(right)))
        mg = re.search(r'([\d,]+\.\d+)\s*(?:KGS?|RGS)\b', rt, re.I)
        mm = re.search(r'([\d,]+\.\d+)\s*CBM\b', rt, re.I)
        rec['gw'] = be.num(mg.group(1)) if mg else None
        rec['meas'] = be.num(mm.group(1)) if mm else None
        rest = [l for l in body if l not in right]
        mid = [l for l in rest if l['x'] >= vx - 25]
        pk = next((l for l in sorted(mid, key=lambda l: l['y']) if _OCR_PKG_RE.search(_ocr_num(l['t']).replace('(S)', 'S'))), None)
        if pk:
            m = _OCR_PKG_RE.search(_ocr_num(pk['t']).replace('(S)', 'S'))
            rec['pkgs'], rec['pkgtype'] = int(m.group(1).replace(',', '')), m.group(2)
        rec['marks'] = ' '.join(_ocr_rows([l for l in rest if l['x'] < vx - 25]))
        rec['desc'] = ' '.join(_ocr_rows([l for l in mid if l is not pk]))
        out[bl] = rec
    return out


def _ocr_multi_globelink(ol, pool):
    """IMPORT MANIFEST แบบตาราง 'Import N | Markings | Packages | Description | WT/M3' หลาย B/L ต่อหน้า
       แต่ละชุดเริ่มที่ 'DO No.: <B/L>' ชื่อผู้รับตัวใหญ่อยู่ล่างซ้ายของชุด — ภาพสแกน (KMBK 2026-12-04 หน้า 37-38)"""
    hd = {k: next((l for l in ol if re.fullmatch(rx, l['t'].strip(), re.I)), None)
          for k, rx in (('mk', r'Markings?'), ('pk', r'Packages'), ('ds', r'Description'), ('wt', r'WT\s*/\s*M3'))}
    dos = [l for l in ol if re.match(r'DO\s*No\.?\s*:?', l['t'].strip(), re.I) and l['x'] < 60]
    if not all(hd.values()) or not dos:
        return {}
    hy = hd['mk']['y']
    head = ' '.join(l['t'] for l in ol if l['y'] < hy - 5)
    head = re.sub(r'\b([A-Z]{4})\s+(\d{7})\b', r'\1\2', _ocr_cont_fix(head))
    conts = ';'.join(conts_in(head))
    end = min((l['y'] for l in ol if l['y'] > hy and re.match(r'(Total\s+(Packages|Weight)|Page\s+\d)', l['t'].strip(), re.I)),
              default=1e9)
    dos.sort(key=lambda l: l['y'])
    out = {}
    for i, d in enumerate(dos):
        y0, y1 = d['y'] - 4, (dos[i + 1]['y'] - 4 if i + 1 < len(dos) else end - 4)
        val = [l for l in ol if abs(l['y'] - d['y']) < 6 and l['x'] < hd['mk']['x'] - 30
               and re.search(r'HAS|DO\s*No', l['t'], re.I)]
        blk = [l for l in ol if y0 <= l['y'] < y1 and l not in val and not re.fullmatch(r'C?gnee\s*:?', l['t'].strip(), re.I)]
        bl = _ocr_bl_pick(val, ' '.join(l['t'] for l in blk), pool, set(out))
        if not bl:
            continue
        xm, xp = hd['mk']['x'] - 45, hd['pk']['x'] - 20
        xd = hd['ds']['x'] - 60
        rec = blank(bl, 0)
        rec['cont'] = conts
        # ชื่อผู้รับ = แถวล่างสุดของชุดที่ชิดซ้าย (ตัวใหญ่) ; เครื่องหมายอาจเริ่มซ้ายกว่าหัว Markings (หน้า 38)
        lefts = [l for l in blk if l['x'] < 90]
        cy = max((l['y'] for l in lefts), default=None)
        crow = [l for l in lefts if cy is not None and abs(l['y'] - cy) < 6]
        rec['cons'] = ' '.join(_ocr_rows(crow))
        rec['marks'] = ' '.join(_ocr_rows([l for l in blk if 90 <= l['x'] < xp and l not in crow]))
        pk = ' '.join(_ocr_rows([l for l in blk if xp <= l['x'] < xd and l['x1'] < hd['ds']['x'] + 10]))
        m = _OCR_PKG_RE.search(_ocr_num(pk).replace('(S)', 'S'))
        if m:
            rec['pkgs'], rec['pkgtype'] = int(m.group(1).replace(',', '')), m.group(2)
        nums = [re.sub(r'\s', '', _ocr_num(l['t'])) for l in sorted(blk, key=lambda l: l['y']) if l['x'] > hd['wt']['x'] - 40]
        nums = [n for n in nums if re.fullmatch(r'[\d,]+\.\d+', n)]
        rec['gw'] = be.num(nums[0]) if nums else None
        rec['meas'] = be.num(nums[1]) if len(nums) > 1 else None
        rec['desc'] = ' '.join(_ocr_rows([l for l in blk if l['x'] >= xd and l['x'] < hd['wt']['x'] - 40
                                          or (l['x'] >= xd and l['x1'] < hd['wt']['x'] - 5)]))
        out[bl] = rec
    return out


def _iso6346_ok(c):
    """เลขตู้ 11 ตัวที่ check digit (ตัวสุดท้าย) ถูกต้องตาม ISO 6346"""
    v = {ch: n for ch, n in zip('ABCDEFGHIJKLMNOPQRSTUVWXYZ', [10, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 23, 24, 25, 26,
                                                               27, 28, 29, 30, 31, 32, 34, 35, 36, 37, 38])}
    if not re.fullmatch(r'[A-Z]{4}\d{7}', c):
        return False
    tot = sum((v.get(ch) if ch.isalpha() else int(ch)) * 2 ** i for i, ch in enumerate(c[:10]))
    return tot % 11 % 10 == int(c[10])


# ตัวที่ OCR อ่านเลขผิดได้หลายแบบ — เลือกแบบที่ check digit ถูก ('ABCU00S000ø' = TRHU0000000, S คือ 6 — job-06 หน้า 179)
_OCR_CONT_ALT = {'S': '56', 's': '56', 'B': '86', 'g': '96', 'G': '60', 'Z': '27'}


def _ocr_cont_fix(t):
    """เลขตู้จาก OCR ที่เลข 0 มีขีดถูกอ่านเป็น e/ø ('JPHU25eø588' → 'JPHU0000000')"""
    def fix(m):
        d = m.group(2).replace('@', '0').translate(_OCR_DIGIT)   # Tesseract บนเว็บอ่าน 0 เป็น @ ('ABCU@123456' — HAHM หน้า 20)
        alts = [_OCR_CONT_ALT.get(ch, ch) for ch in d]
        if all(len(a) == 1 for a in alts):
            return m.group(1) + d
        import itertools
        ok = [m.group(1) + ''.join(c) for c in itertools.product(*alts) if _iso6346_ok(m.group(1) + ''.join(c))]
        return ok[0] if len(ok) == 1 else m.group(0)
    return re.sub(r'([A-Z]{3}[UJZ])([0-9eoOØøDQIl|SsBgGZ@]{7})(?![0-9A-Za-z])', fix, t)


def _garbled_text(lines):
    """ชั้นข้อความที่เป็นรหัสฟอนต์ ไม่ใช่ตัวอักษรจริง ('!"#!', '$  #" #!') — ตัวอักษร/ตัวเลขไม่ถึง 60% ของทั้งหน้า
       (หน้าปกติ ~90%; หน้า 20 ของ HAHM 46%)"""
    t = ''.join(''.join(l['t'].split()) for l in lines)
    return len(t) >= 40 and sum(ch.isalnum() for ch in t) < 0.6 * len(t)


def _needs_ocr(kind, lines, man_bls):
    """ฟอร์มพิมพ์ของ Heung-A (ARRIVAL NOTICE / RIDER) ที่ชั้นข้อความเป็น OCR คุณภาพต่ำของเครื่องสแกน:
       ไม่มีเลข B/L ของ MF ตรงตัวเลย แต่มีเลขที่ใกล้ B/L ใน MF ตัวเดียว ('HASLKO000LOO00L0') → อ่านหน้านี้ด้วย OCR ใหม่
       (ฟอร์มพิมพ์จากระบบพิมพ์เลข B/L ผิดไม่ได้ จึงไม่ใช่กรณีลูกค้าพิมพ์เลขผิด)"""
    if kind not in ('BLFORM', 'RIDER') or not man_bls:
        return False
    ns = nospace(' '.join(l['t'] for l in lines))
    if any(b in ns for b in man_bls):
        return False
    return _ocr_bl(lines, man_bls) is not None


def _fix_garbled_bl(lines, man_bls):
    """ชั้นข้อความ OCR ของเครื่องสแกนมีตัวที่อ่านไม่ออกเป็น '■' ('HASLS0000■000000')
       → เทียบกับ B/L ใน MF ทีละตัว ('■' = ตัวใดก็ได้ 1 ตัว) ถ้าตรงตัวเดียวพอดีให้แทนเลขนั้น คืน True ถ้าแก้"""
    fixed = False
    for l in lines:
        m = re.search(r'HASL[A-Z0-9■]{8,14}', nospace(l['t']))
        if not m or '■' not in m.group(0):
            continue
        rx = re.compile(re.escape(m.group(0)).replace('■', '.') + r'$')
        hit = [b for b in man_bls if rx.match(b)]
        if len(hit) == 1:
            l['t'] = l['t'].replace(m.group(0), hit[0]) if m.group(0) in l['t'] else hit[0]
            fixed = True
    return fixed


def _ocr_join_sl(ol):
    """'SHIPPER '' + 'S LOAD, COUNT & WEIGHT' ที่ OCR ตัดเป็นสองชิ้น (สแกน ARRIVAL NOTICE — HAHM 2026-12-11 หน้า 5)
       → ชิ้นขวาเป็น "SHIPPER'S LOAD, …" ให้ตัวอ่าน BLFORM จับแนวฟอร์มได้"""
    if any("SHIPPER'S LOAD" in l['t'].upper() for l in ol):
        return ol
    out = [dict(l) for l in ol]
    for l in out:
        if re.match(r"^'?S\s+LOAD\b", l['t'], re.I) and any(
                re.search(r"SHIPPER\s*'?$", o['t'], re.I) and abs(o['y'] - l['y']) < 6 and 0 <= l['x'] - o['x1'] < 30
                for o in out):
            l['t'] = "SHIPPER'" + l['t'].lstrip("'")
    return out


def _ocr_nippon_lines(pg, ol):
    """จดหมาย NIPPON EXPRESS ที่ตัวหนังสือเป็นเส้น (ไม่มีชั้นข้อความ — SWIC 2026-12-24 หน้า 6): OCR ตัดหัวจดหมายเป็นหลายชิ้น
       และบางรอบอ่าน 'W/T:' / เลข M/M หาย → เติมชิ้นที่ 200 และ 400 dpi อ่านได้ตรงกัน แล้วเติมป้าย W/T ที่แถวกลาง"""
    ns = nospace(' '.join(l['t'] for l in ol)).upper()
    if 'EXPRESSLOGISTICS' not in ns or 'NIPPON' not in ns or 'QUANTITY&DESCRIPTIONS' not in ns:
        return None
    out = [dict(l, t=_ocr_num(l['t'])) for l in ol]
    if BROWSER_OCR is None:
        a, b = ([dict(l, t=_ocr_num(l['t'])) for l in ocr_page(pg, dpi=q)] for q in (200, 400))
        hit = lambda l, ls: any(abs(o['y'] - l['y']) < 5 and min(o['x1'], l['x1']) > max(o['x'], l['x']) for o in ls)
        out += [l for l in a if not hit(l, out) and any(o['t'] == l['t'] and abs(o['y'] - l['y']) < 4
                                                        and abs(o['x'] - l['x']) < 6 for o in b)]
    pk = next((l for l in out if re.match(r'^PKG\s*:', l['t'], re.I)), None)
    mm = next((l for l in out if re.match(r'^M/M\s*:', l['t'], re.I)), None)
    if pk and mm and not any(re.match(r'^W/T\s*:', l['t'], re.I) for l in out):
        wv = next((l for l in out if pk['y'] + 5 < l['y'] < mm['y'] - 5 and pk['x'] < l['x'] < pk['x'] + 60
                   and re.fullmatch(r'[\d,.]+', l['t'])), None)
        if wv:
            out.append({'x': pk['x'], 'x1': pk['x1'], 'y': wv['y'], 't': 'W/T:'})
    # รายละเอียดใต้แถว M/M ที่ OCR ตัดเป็นสองชิ้น ('… (ABC' + '200)') → ต่อกลับ
    if mm:
        low, rest = [], [l for l in out if l['y'] <= mm['y'] + 5]
        for l in sorted((l for l in out if l['y'] > mm['y'] + 5), key=lambda l: (round(l['y'] / 3), l['x'])):
            if low and abs(low[-1]['y'] - l['y']) < 2 and 0 <= l['x'] - low[-1]['x1'] < 9:
                low[-1] = dict(low[-1], x1=l['x1'], t=low[-1]['t'] + ' ' + l['t'])
            else:
                low.append(l)
        out = rest + low
    top = min(l['y'] for l in out)
    return [{'x': 40, 'x1': 300, 'y': top - 10, 't': 'NIPPON EXPRESS LOGISTICS'}] + out


def _ocr_blform_lines(ol, bl):
    """บรรทัด OCR ของ ARRIVAL NOTICE → รูปแบบที่ parse_blform อ่านได้: แก้เลข 0 มีขีด, เลข B/L = B/L ใน MF ที่จับคู่แล้ว,
       ป้ายช่องที่ OCR อ่านเพี้ยน ('Cons i onee', 'btlfy Party'), แยก 'PACKAGESi SHIPPER'S LOAD' ที่ติดกันเป็นสองชิ้น"""
    # ชิ้นที่อยู่แถวเดียวกันและห่างกันไม่ถึง 12pt = คำเดียวกันที่ OCR ตัดเป็นสองชิ้น ('ABC FOODS CO.' + 'LTD.')
    merged = []
    for l in sorted(ol, key=lambda l: (round(l['y']), l['x'])):
        p = merged[-1] if merged else None
        if p and abs(p['y'] - l['y']) < 2 and 0 <= l['x'] - p['x1'] < 12 and re.match(r'[A-Za-z(]', l['t']):
            # (ไม่รวมชิ้นที่ขึ้นต้นด้วยตัวเลข: '15,333.000 KGS' กับ '42.5000 CBM' เป็นคนละคอลัมน์)
            merged[-1] = dict(p, x1=l['x1'], t=p['t'] + ' ' + l['t'])
            continue
        # ชิ้นขวาที่อยู่สูงกว่าชิ้นซ้าย 2pt จึงเรียงมาก่อน ('LTD.' y133 + 'ABC KNITS (THAILAND) CO.,' y135 — HAHM หน้า 5)
        q = next((o for o in merged[-3:] if 0 < l['y'] - o['y'] < 3 and 0 <= o['x'] - l['x1'] < 12
                  and re.match(r'[A-Za-z(]', o['t']) and re.search(r'[.,]$', l['t'])), None)
        if q:
            q.update(x=l['x'], y=l['y'], t=l['t'] + ' ' + q['t'])
        else:
            merged.append(dict(l))
    out = []
    for l in merged:
        t = _ocr_num(l['t']).replace('Ø', '0').replace('ø', '0')     # 'R4ØH SKRU0000000'
        if BROWSER_OCR is not None:              # เส้นแบ่งคอลัมน์ที่ Tesseract อ่านเป็นเครื่องหมายหน้าบรรทัด ('{ FRESH …', "' HS CODE")
            t = re.sub(r"^[\"'‘’“”{}\[\]|;+=~<>\\]+\s*(?=[A-Z0-9(])", '', t)
            # เศษขอบกรอบปากกา: 'Ts' / 'E' เดี่ยว ๆ และ 'I ' หน้าชื่อสินค้าในช่องสินค้า ; "20'X20" ที่อ่านเป็น '. 20°X20' (2026-12-29)
            if l['y'] > 280 and (re.fullmatch(r'[A-Z][a-z]', t.strip()) or (l['x'] > 200 and re.fullmatch(r'[A-Za-z]', t.strip()))):
                continue
            if l['y'] > 280 and l['x'] > 200:
                t = re.sub(r'^I (?=[A-Z]{3})', '', t)
            if l['y'] > 280:
                t = re.sub(r"^\W*(\d{2})\W{1,2}X(\d{1,2})(?=\W|$)", r"\1'X\2", t)
        t = re.sub(r'(?<=[A-Z]{4})[a-z]\b', '', t)                     # 'PACKAGESi' → 'PACKAGES'
        t = _ocr_cont_fix(t)
        # 'KGS' ของน้ำหนักติดหน้าเลข CBM ('KGSX25.e000 CBM' — HAHM 2026-12-11 หน้า 5) → ตัด KGS ไปต่อท้ายเลขน้ำหนัก
        mkg = re.match(r'^KGS\s*[Xx×:;]?\s*(?=[\dØøeoO][\dØøeoO,]*\.[\dØøeoO]+\s*CBM)', t)
        if mkg:
            t = _ocr_num(t[mkg.end():]).replace('Ø', '0').replace('ø', '0')
            w = next((o for o in reversed(out) if abs(o['y'] - l['y']) < 5 and re.fullmatch(r'[\d,]+\.\d+', o['t'])), None)
            if w:
                w['t'] += ' KGS'
            else:
                l = dict(l, kgs_next=True)
        if re.fullmatch(r'[\d,]+\.\d+', t) and any(o.get('kgs_next') and abs(o['y'] - l['y']) < 5 for o in out):
            t += ' KGS'
        # เลข 0 ที่ OCR อ่านเป็น e/ø ระหว่างขีด/ตัวเลขกับตัวเลข ('ABCD-A123456-e33' — HAHM หน้า 5)
        t = re.sub(r'(?<=[-\d])[eøØ](?=\d)', '0', t)
        # เลข 1 เดี่ยวหน้าขีดที่ OCR อ่านเป็น I ('BANGKOK 1-UP' → 'I-UP' — HAHM หน้า 20)
        t = re.sub(r'(?<![A-Za-z0-9])I(?=-UP\b)', '1', t)
        # ขีดปากกาที่ลูกค้าติ๊กท้ายบรรทัด ('LTD. '/'', '(8 PKG) /')
        t = re.sub(r"\s+'/'?\s*$|\s+/'\s*$", '', t)
        # ขนาด×จำนวนตู้ใต้จำนวนหีบห่อ ("20'X2" ที่ OCR อ่านเป็น '20 •x2' — HAHM หน้า 20) ไม่ใช่ MARKS
        if re.fullmatch(r"\d{2}\s*\W?\s*[Xx×]\s*\d{1,2}", t.strip()):
            continue
        # เส้นแบ่งคอลัมน์ของฟอร์มที่ OCR อ่านเป็น ':' ท้าย/หน้าชิ้น ('24,016.000 KGS :', SWDN 2026-11-27)
        t = re.sub(r'^[:;|]\s+|\s+[:;|]$', '', t)
        if re.fullmatch(r'(?:COUNT\s*)?&\s*WEIGHT', t.strip(), re.I):   # ท้าย "SHIPPER'S LOAD, COUNT & WEIGHT" ที่ OCR ตัดแยก
            continue
        # จำนวนหีบห่อที่ถูกวง/ไฮไลต์: '1±350 CTNS' / '1:800 BAGS' (จุลภาคหลักพันอ่านเป็นตัวอื่น)
        t = re.sub(r'^(\d)[:;±•·.](\d{3})(?=\s+[A-Z])', r'\1\2', t)
        t = re.sub(r'^[lI|][dDoOØø](?=\s+[A-Z]{3})', '10', t)          # 'ld PALLETS' = 10 PALLETS
        if l['y'] < 130 and l['x'] > 330 and re.search(r'HASL', t.replace(' ', ''), re.I):
            t = bl
        mc = re.search(r'[A-Z]{3}[UJZ]\d{7}', t)
        if mc and mc.start() > 0 and l['x'] < 120:          # '2el SKLU0000000' / 'aeH JPHU0000000' — เศษขนาดตู้หน้าเลขตู้
            t = t[mc.start():]
        # 'G.W. KGS : 72.0000' — ปากกาไฮไลต์กลบคำ CBM → ตัวเลขหลัง KGS ในแถวเดียวกันคือ MEAS
        mk = re.match(r'^([\d,]+\.\d+\s*KGS)\s*[:;]?\s*([\d,]+\.\d+)$', t)
        if mk:
            xs = l['x'] + (l['x1'] - l['x']) * mk.start(2) / len(t)
            out.append(dict(l, x1=xs - 2, t=mk.group(1)))
            out.append(dict(l, x=xs, t=mk.group(2) + ' CBM'))
            continue
        t = re.sub(r'^[sS](?=[\dØøeoO]{0,2}\.[\dØøeoO]+\s*CBM)', '5', t)      # 'sø.øeøø CBM' = 50.0000 (PGPO หน้า 18)
        if re.fullmatch(r'[\d,]+\.\d{4}', t) and any(re.search(r'\d\s*KGS\W*$', _ocr_num(o['t'])) and abs(o['y'] - l['y']) < 4
                                                    and 0 < l['x'] - o['x1'] < 40 for o in merged):
            t += ' CBM'                 # คำ CBM หายไป แต่อยู่แถวเดียวกันทางขวาของ G.W. (PGPO หน้า 1)
        l = dict(l, t=t)
        # แยกชิ้นที่ OCR ต่อกันข้ามคอลัมน์: 'PACKAGESi SHIPPER'S LOAD', '40RHX1 SAID TO CONTAIN'
        for key in ("SHIPPER'S LOAD", 'SAID TO CONTAIN'):
            i = l['t'].upper().find(key)
            if i > 0:
                xs = l['x'] + (l['x1'] - l['x']) * i / len(l['t'])
                left = l['t'][:i].strip()
                # ขนาด×จำนวนตู้หน้า SAID TO CONTAIN ('40 'HQXI :', '2eix1') ไม่ใช่ MARKS
                # ("20'X2" ที่ OCR อ่านเป็น '20 •x2' — HAHM 2026-12-11 หน้า 20)
                if not (key == 'SAID TO CONTAIN' and re.fullmatch(r"[\w' ]{2,9}X[\dIl1]\s*:?|\d{2}\s*\W{0,2}\s*X\s*[\dIl1]\s*:?",
                                                                  left, re.I)):
                    out.append(dict(l, x1=xs - 2, t=left))
                l = dict(l, x=xs, t=l['t'][i:])
        out.append(l)
    # ขอบซ้ายคอลัมน์รายละเอียด: x ของชิ้นที่แยกได้เป็นค่าประมาณ — ใช้ค่าน้อยสุดของ SHIPPER'S LOAD / SAID TO CONTAIN
    sl = next((o for o in out if o['t'].upper().startswith("SHIPPER'S LOAD")), None)
    sd = next((o for o in out if o['t'].upper().startswith('SAID TO CONTAIN')), None)
    if sl and sd and 0 < sd['y'] - sl['y'] < 25 and sd['x'] < sl['x']:
        sl['x'] = sd['x']
    # '(UN 0000 CLASS 0)' ที่อยู่ขวาของชื่อสินค้าแถวเดียวกันแต่ y สูงกว่าเล็กน้อย → เรียงต่อท้ายชื่อสินค้า (SWIC 2026-12-24)
    for o in out:
        if re.match(r'^\(\s*UN\b', o['t'], re.I):
            q = next((r for r in out if r is not o and 0 <= r['y'] - o['y'] < 2 and 0 < o['x'] - r['x1'] < 60), None)
            if q:
                o['y'] = q['y']
    return _fix_an_labels(out)


def _fix_an_labels(lines):
    """ARRIVAL NOTICE จากสแกน: ป้ายช่องที่อ่านเพี้ยน ('Cons i onee', 'Corel!re', 'btlfy Party') → ป้ายจริง
       ให้ parse_blform แบ่งช่อง Consignee / Notify ได้; ทิ้งบรรทัดที่ไม่มีตัวอักษรละติน/ตัวเลข (เศษสแกน)
       และเศษท้ายบรรทัด ('ABC TRADING CO., LTD -')"""
    out = []
    for l in lines:
        t = l['t']
        if not re.search(r'[A-Za-z0-9]', t):
            continue
        t = re.sub(r"[\s\-‐_′″`´]+$", '', t)
        t = re.sub(r'(LTD\.?|LIMITED)\s+(?:[7/vV✓]|[a-z]{1,2})$', r'\1', t)    # เครื่องหมาย ✓ ที่ลูกค้าติ๊กท้ายชื่อ (OCR อ่านเป็น 7 หรือ /)
        if l['x'] < 90 and 100 < l['y'] < 140 and len(nospace(t)) <= 12 and re.match(r'^(Co|I\s*gn)', t, re.I) \
                and not re.match(r'^CO\W+L', t, re.I):          # 'CO., LTD.' ท้ายชื่อผู้รับ ไม่ใช่ป้าย
            t = 'Consignee'                                       # 'Cons i onee' / 'Corel!re' / 'I gn•e' (ไม่ใช่ 'TO THE ORDER')
        elif l['x'] < 90 and re.search(r'par[tl]y$', t, re.I) and len(t) < 16:
            t = 'Notify Party'
        elif l['x'] < 90 and re.match(r'^pr[eo]\s*carr', t, re.I):
            t = 'Pre Carriage by'
        out.append(dict(l, t=t))
    # OCR ไม่เห็นป้าย 'Consignee' (ป้ายสี/กรอบทับ): ป้ายอยู่เหนือ E.T.A ราว 16pt เสมอ และชื่อผู้รับอยู่ใต้ป้ายไม่เกิน 12pt (2026-12-25)
    eta = next((l for l in out if l['x'] > 250 and l['y'] < 190 and re.fullmatch(r'\W*E\.?\s*T\.?\s*A\W*', l['t'], re.I)), None)
    ntf = next((l for l in out if l['x'] < 90 and l['t'] == 'Notify Party'), None)
    if ntf and not any(l['x'] < 90 and nospace(l['t']) == 'CONSIGNEE' for l in out):
        # ไม่เห็นทั้ง E.T.A: ชื่อผู้รับ = บรรทัดแรกในช่วง 55–68pt เหนือป้าย Notify Party
        top = min((l['y'] for l in out if l['x'] < 90 and 55 <= ntf['y'] - l['y'] <= 68 and len(nospace(l['t'])) > 5), default=ntf['y'] - 60)
        y = eta['y'] - 16 if eta else top - 9
        nm = next((l for l in out if l['x'] < 90 and 4 < l['y'] - y < 13 and len(nospace(l['t'])) > 5), None)
        if nm:
            out.append(dict(nm, y=y, t='Consignee', x1=nm['x'] + 30))
            out.sort(key=lambda l: (l['y'], l['x']))
    return out


def parse_ocr_page(lines, annots, page):
    """อ่านค่าจากบรรทัด OCR ของ ARRIVAL NOTICE / ATTACHED RIDER (ไม่ผูกกับตำแหน่งคอลัมน์ — ภาพเอียงได้)"""
    rec = blank('', page)
    norm = [dict(l, t=_ocr_cont_fix(_ocr_num(l['t']))) for l in sorted(lines, key=lambda l: (round(l['y'] / 4), l['x']))]
    txt = ' '.join(l['t'] for l in norm)
    rec['cont'] = ';'.join(conts_in(txt, *[a['t'] for a in annots]))
    m = _OCR_PKG_RE.search(txt)
    if m:
        rec['pkgs'], rec['pkgtype'] = int(m.group(1).replace(',', '')), m.group(2)
    gw = [l for l in norm if re.search(r'[\d,]+\.\d+\s*KGS?\b', l['t'], re.I) and 'NET' not in l['t'].upper()]
    if gw:
        rec['gw'] = be.num(re.search(r'([\d,]+\.\d+)\s*KGS?', gw[0]['t'], re.I).group(1))
    mm = re.search(r'([\d,]+\.\d+)\s*(?:CBM|M3)\b', txt, re.I)
    if mm:
        rec['meas'] = be.num(mm.group(1))
    st = next((l['t'].strip().upper() for l in norm
               if re.fullmatch(r'(CY/CY|CFS/CFS|CY/CFS|CFS/CY|CY|CFS|LCL|FCL)', l['t'].strip(), re.I)), '')
    st = st or clean_status([a['t'] for a in annots if is_status_line(a['t'])])
    rec['status_raw'] = st
    lab = next((l for l in norm if re.match(r'CONS\s*I\s*GNEE$', l['t'].strip(), re.I)), None)
    if lab:
        nxt = next((l for l in norm if 0 < l['y'] - lab['y'] < 16 and abs(l['x'] - lab['x']) < 15), None)
        rec['cons'] = nxt['t'] if nxt else ''
    di = next((l for l in norm if re.search(r'Description\s+Information', l['t'], re.I)), None)
    if di:                                    # ATTACHED RIDER: รายละเอียดสินค้าใต้หัว Description Information
        desc = []
        for l in norm:
            if l['y'] <= di['y'] + 3:
                continue
            if re.match(r'(NET\s*WEIGHT|TEMP|\*|CONTACT|TEL|FAX)', l['t'], re.I) or CONT2_RE.search(l['t']):
                break
            desc.append(l['t'])
        rec['desc'] = ' '.join(desc)
    mi = next((l for l in norm if re.search(r'Mark\s+Information', l['t'], re.I)), None)
    if mi:                                    # ATTACHED RIDER: เครื่องหมายใต้หัว Mark Information (แทน 'AS PER ATTACHED RIDER')
        rec['rider_marks'] = ' '.join(l['t'] for l in norm if l['y'] > mi['y'] + 3 and l['x'] < 250)
    # 'TEMP : -25'C' / OCR: ': -25 •c' (บรรทัด TEMP กับค่าอาจสลับลำดับ) — ไม่ใช้ be.find_temp (คืนทั้งก้อนข้อความ)
    mt = re.search(r"(?:TEMP\s*:?\s*)?(-\s*\d{1,2}(?:\.\d)?)\s*['’•°º]?\s*[cC]\b", txt + ' ' + ' '.join(a['t'] for a in annots))
    rec['reefer'] = f"{mt.group(1).replace(' ', '')}°C" if mt and re.search(r'TEMP', txt + ' '.join(a['t'] for a in annots), re.I) else ''
    return rec


def _fix_dsv(recs, doc):
    """DSV หน้ากว้าง (737pt) มีหลายตู้แบบ 'HLHU0000000 (40HC)' — layout G อ่านได้ตู้เดียว/ปนใน DESC"""
    for rec in recs.values():
        txt = ' '.join(doc[p - 1].get_text() for p in rec['pages'])
        cs = conts_in(txt)
        if cs:
            rec['cont'] = ';'.join(cs)
        rec['desc'] = ' '.join(w for w in re.split(r'(?<=\))\s+|\s{2,}', rec['desc'] or '')
                               if not re.fullmatch(r"[A-Z]{3}[UJZ]\d{7}\s*\(?[^)]*\)?", w.strip()))
        rec['desc'] = re.sub(r"\s*[A-Z]{3}[UJZ]\d{7}\s*\(\d{2}[A-Z]{0,2}\)", '', rec['desc']).strip()
        # เลขอ้างอิงภายในของ DSV ท้ายช่องสินค้า ไม่ใช่รายละเอียดสินค้า (SAWASDEE VEGA 2614S)
        rec['desc'] = re.sub(r"\s*\b(?:SHIPMENT\s*NO|COST\s*CENTER)\s*:\s*\S+", '', rec['desc'], flags=re.I).strip()
        # MARKS ยาวลงไปต่ำกว่าบรรทัดสุดท้ายของรายละเอียด (หลายชุด '(C/ORDER NO: …)') — ตัวอ่านเดิมหยุดเร็ว
        # → อ่านคอลัมน์ 'Mark & Numbers' ใหม่ทั้งคอลัมน์ จนถึง 'DSV Standard Terms' (VN 2026-11-30 หน้า 21)
        if len(rec['pages']) == 1:
            ls = page_lines(doc[rec['pages'][0] - 1])
            h = next((l for l in ls if re.fullmatch(r'Mark\s*&\s*Numbers', l['t'].strip(), re.I)), None)
            pk = next((l for l in ls if h and abs(l['y'] - h['y']) < 4 and re.match(r'PKGS', l['t'].strip(), re.I)), None)
            if h and pk:
                end = min((l['y'] for l in ls if l['y'] > h['y'] and re.match(r'DSV\s+Standard', l['t'], re.I)), default=1e9)
                col = [l['t'].strip() for l in sorted(ls, key=lambda l: (l['y'], l['x']))
                       if h['y'] + 3 < l['y'] < end - 2 and l['x'] < pk['x'] - 5]
                _a = lambda t: re.sub(r'[^A-Z0-9]', '', (t or '').upper())
                # ใช้เมื่อ "ต่อยาว" จากค่าเดิมเท่านั้น (job-01: บรรทัด 'ABC MOTOR 1,600 BALE(S)' ปนช่องจำนวน — ไม่แทน)
                if col and len(_a(' '.join(col))) > len(_a(rec.get('marks'))) and _a(' '.join(col)).startswith(_a(rec.get('marks'))):
                    rec['marks'] = ' '.join(col)


# ═══════════════ กฎของ ENTER ชุดรวมก่อนเทียบ ═══════════════
_ASPER_RE = re.compile(r'\*?\s*' + r'\s*'.join('ASPERATTACHED') + r'\s*(?:' + r'\s*'.join('SHEET') + '|'
                       + r'\s*'.join('RIDER') + r')?\s*\*?', re.I)   # 'AS PER ATTACHE D SHEET' (ช่องว่างกลางคำ)


def _subseq_extra(m_txt, e_txt):
    """MANIFEST เป็นส่วนหนึ่งของข้อความ B/L ใน ENTER (ตัวอักษร/ตัวเลขต่อกันตามลำดับ ไม่นับช่องว่าง)?
       คืนข้อความส่วนเกินของ ENTER หรือ None ถ้าไม่ใช่"""
    m_core = re.sub(r'[^A-Z0-9]', '', _ASPER_RE.sub(' ', str(m_txt or '').upper()))
    e_words = str(e_txt or '').split()
    if not m_core or not e_words:
        return None
    e_core = re.sub(r'[^A-Z0-9]', '', str(e_txt).upper())
    if m_core not in e_core:
        # ข้อความ MANIFEST อาจข้ามบรรทัดของ B/L (เช่นตัด 'HS CODE' ตรงกลาง) — ยอมให้เป็นลำดับย่อยทีละคำ
        it = iter(re.findall(r'[A-Z0-9]+', str(e_txt).upper()))
        if not all(any(w == x for x in it) for w in re.findall(r'[A-Z0-9]+', _ASPER_RE.sub(' ', str(m_txt).upper()))):
            return None
    extra = []
    rest = m_core
    for w in e_words:
        c = re.sub(r'[^A-Z0-9]', '', w.upper())
        if c and rest.startswith(c):
            rest = rest[len(c):]
        elif c:
            extra.append(w)
    return ' '.join(extra)


# ข้อความ DG ใน DESC (ตรวจในช่อง DG แล้ว) — 'UN 3077' 'UN NO: 2265' 'UN NO.: 2922' 'CLASS: 3' 'CLASS:8+6.1' 'CL9' '9/3082'
# CLASS+ : DG ที่สะกดผิด (CLASSS) ก็ตัดออกจาก DESC — เตือนในช่อง DG แทน (SWVG 2026-12-17)
_DG_TOK = (r"(?<=[A-Z])UN\s*\d{4}(?=\s*,?\s*CLASS)|"      # MF ต่อ UN ติดคำสุดท้าย ('… ABCUN 1234 CLASS 9') 2026-12-25
           r"(?:\b|(?<=\d))UN\s*(?:NO\.?)?\s*[-:.]?\s*\d{4}\b|\bCLASS+\s*:?\s*\d(?:\.\d)?(?:\s*\+\s*\d(?:\.\d)?)*"
           r"|\bCL\.?\s?\d(?:\.\d)?\b|\b\d(?:\.\d)?\s*/\s*\d{4}\b")
# ประโยค transit ท้าย DESC ('IN TRANSIT SHIPMENT FROM … TO MYANMAR …') — ตรวจในช่อง TRANSIT แล้ว
_TR_TOK = r"\b(?:CARGO\s+)?(?:IN\s*-?\s*TRANSIT|TRANS-?S?HIPMENT|CARGO\s+TRANSIT\s+TO)\b.*$"   # 'CARGO TRANSIT TO MYANMAR …' CHBA
# คำสั่งอุณหภูมิตู้เย็นใน DESC — ตรวจในช่อง REEFER TEMP แล้ว
# 'TEMPERATURE OF -18 DEGREES OF CELSIUS.' (SWBT p.22 2026-12-02)
_TEMP_TOK = (r"(?:(?:CONTAINER\s+)?TO\s+BE\s+SET\s+AT|TEMP(?:ERATURE)?\.?\s*(?:[:=]|OF)?|SET\s+AT)\s*(?:MINUS|-|\+)?\s*\d+(?:\.\d+)?"
             r"(?:\s*['°]\s*C(?=\s+DEG))?\s*(?:DEG(?:REES?)?\.?|°|')?\s*(?:(?:OF\s+)?C(?:ELSIUS)?\.?)?(?![A-Z])")


# ค่าอุณหภูมิจริง ('-18°C' '+5 C' 'MINUS 18 DEG C') — ไม่ใช่ 'HIGH TEMP. TYPE)(W85)' ในชื่อสินค้า
_TEMP_VAL = r"[-+]?\s*\d+(?:\.\d+)?\s*(?:°|º|DEG\w*\.?|'|’)?\s*C\b|°C"


def apply_bundle_rules(MAN, ENT):
    for bl, m in MAN.items():
        # MANIFEST 'TEMP : - 18'C' (มีช่องว่างหลังเครื่องหมายลบ) — find_temp ของ skill อ่านไม่ออก
        if m.get('reefer') and '°C' not in m['reefer'] or (not m.get('reefer') and REEFER_RE.search(m.get('desc') or '')):
            m['reefer'] = find_reefer(m.get('reefer') or '', m.get('desc') or '') or m.get('reefer') or ''
    for e in ENT.values():
        if e.get('reefer') and not re.search(_TEMP_VAL, str(e['reefer']), re.I):
            e['reefer'] = ''            # 'HIGH TEMP. TYPE' ในชื่อสินค้าฝั่ง ENTER (KMBK p.16)
    for bl, m in MAN.items():
        # 'SYC HIGH TEMP. TYPE' ในชื่อสินค้า ไม่ใช่อุณหภูมิตู้เย็น (ไม่มีตัวเลของศา — KMBK p.16)
        if m.get('reefer') and not re.search(_TEMP_VAL, m['reefer'], re.I):
            m['reefer'] = ''
        # กฎผู้ใช้ (2026-11-25): MF พิมพ์ STATUS ไว้หน้ารายละเอียด 'LCL AGENT'S LABOUR …' = STATUS LCL
        # (ช่อง STATUS ของ MF ว่าง) — ย้ายเป็น STATUS แล้วตัดออกจาก DESC
        ml = re.match(r"^\s*(LCL|CFS|CY)\s+AGENT['’]?S\s+LABOU?R\s*", m.get('desc') or '', re.I)
        if ml:
            if not (m.get('status') or '').strip():
                m['status'] = ml.group(1).upper()
            m['desc'] = m['desc'][ml.end():]
        # MF บางลำ (SWDN 2026-11-27) พิมพ์จำนวนตู้ 'X2' เป็นบรรทัดแรกของช่องรายละเอียด (ใต้ STATUS) —
        # ไม่ใช่รายละเอียดสินค้า ตัดออกเมื่อเลขเท่ากับจำนวนตู้ของ B/L นั้น
        mx = re.match(r'^\s*X\s?(\d{1,3})\s+', m.get('desc') or '')
        if mx and int(mx.group(1)) == max(1, len(m.get('cont') or [])):
            m['desc'] = m['desc'][mx.end():]
        # รหัสหีบห่อของ MF กำกวม: 'PL' ปกติ = PALLET แต่ MF เขียนชื่อเต็มกำกับ '240 PL (PAIL(s))' → ใช้ชื่อเต็ม
        mp = re.match(r'^\s*([\d,]+)\s+(\S+)\s+\(([A-Z ]+)\(s\)\)', m.get('pkg_hdr') or '', re.I)
        if mp and be.PKG_KIND.get(mp.group(2).upper(), mp.group(3).upper()) != mp.group(3).upper() \
                and mp.group(3).upper() != 'REEL':                   # REEL = ROLL อยู่แล้ว (กฎเดิม)
            m['pkg_hdr'] = f"{mp.group(1)} {mp.group(3).upper()} ({mp.group(3)}(s))"
    _an = lambda s: re.sub(r'[^A-Z0-9]', '', str(s or '').upper())
    for bl, e in ENT.items():
        # ENTER เขียนแค่ '-AS PER ATTACHED SHEET-' / '********* AS ATTN' และ MF ก็ '… *AS PER ATTACHED SHEET*' — ทั้ง 2 ฝั่ง
        # อ้างใบแนบที่ไม่อยู่ในชุด ENTER → เทียบไม่ได้ ไม่ใช่ "ไม่ตรง" : ส้ม ตรวจใบแนบด้วยตา (SWIC 2026-11-30)
        _mf = MAN.get(bl) or {}
        # กฎผู้ใช้ (2026-12-04, KMBK 0493): MF มี '?' (ตัวอักษรเสีย เช่น 'ABC?XYZ') แต่ ENTER ไม่มี ('ABC-XYZ')
        # = ไม่ตรง — การเทียบปกติตัดเครื่องหมายทิ้งจึงผ่าน ; เก็บค่า ENTER เดิมไว้ก่อนถูกแทนด้วยค่า MF ด้านล่าง
        for k in ('cons', 'marks', 'desc'):
            if str(_mf.get(k) or '').count('?') > str(e.get(k + '_full') or e.get(k) or '').count('?'):
                e.setdefault('qmark', {})[k] = e.get(k + '_full') or e.get(k) or ''
        for k in ('marks', 'desc'):
            et = re.sub(r'[\s*=\-–.]+', ' ', str(e.get(k) or '')).strip()
            if re.fullmatch(r'AS\s*(?:PER\s*)?ATT(?:N|ACHED)?(?:\s*SHEETS?)?', et, re.I) \
                    and re.search(r'AS\s*PER\s*A\s*T\s*T\s*A\s*C\s*H\s*E\s*D', str(_mf.get(k) or ''), re.I):
                e.setdefault('attached_review', {})[k] = e[k]
                e[k] = _mf[k]
        # ลูกค้าพิมพ์ 'Enter BL cargo movement 7 /cy' บนหน้า B/L (ไปลาว) → CARGO MOVEMENT ของ ENTER (KUS 2026-11-30)
        if not e.get('movement_raw'):
            _mv = re.search(r'CARGO\s*MOVE?MENT\s*[:=]?\s*([7L])\b',
                            ' '.join(str(e.get(k) or '') for k in ('marks', 'desc', 'status_raw', 'transit_raw')), re.I)
            if _mv:
                e['movement_raw'] = _mv.group(1).upper()
        # MF ใส่ที่อยู่ต่อท้ายชื่อ CONSIGNEE (B/L transit ไปพม่า: 'ABC CO.,LTD. (street, town, MYANMAR) …') ส่วน ENTER อ่านได้แค่ชื่อ
        # → ชื่อ ENTER เป็นต้นข้อความของ MF = ตรงกัน (KUS 2026-11-30)
        _mc = str((MAN.get(bl) or {}).get('cons') or '')
        if e.get('cons') and _mc and _an(_mc) == _an(e['cons']):      # 'A B C TRADING CO LTD' = 'ABC TRADING CO., LTD.'
            e['cons'] = _mc
        if e.get('cons') and len(_an(e['cons'])) >= 6 and _an(_mc).startswith(_an(e['cons'])) and _an(_mc) != _an(e['cons']):
            e['cons_note'] = (e.get('cons_note', '') + ' ; ' if e.get('cons_note') else '') + \
                f"CONSIGNEE ตรง — MF ใส่ที่อยู่ต่อท้ายชื่อ ({_mc[len(e['cons']):].strip()[:60]}…)"
            e['cons'] = _mc
        # 'AS PER ATTACHED CONTAINER' ไม่มีใบแนบ: จำนวนตู้ตาม SAY (20'X10) = จำนวนตู้ใน MF → ใช้เลขตู้ MF (ส้ม ตรวจด้วยตา)
        if e.get('cont_attached') and not e.get('cont') and MAN.get(bl) \
                and len(MAN[bl].get('cont') or []) == e['cont_attached']:
            e['cont'] = ';'.join(MAN[bl]['cont'])
            e['cont_att_ok'] = e['cont_attached']
        # ENTER ไม่บอก MEAS. และ MF = 0.000 → ตรงกัน (ไม่มีทั้ง 2 ฝั่ง) — KODAI KUS 2026-11-30
        if e.get('meas') is None and MAN.get(bl) and be.num(MAN[bl].get('meas')) == 0:
            e['meas'] = 0.0
        # กฎผู้ใช้ (2026-11-27, SWDN 1002364): 'CL9' / 'CL 9' / 'CL.9' = 'CLASS 9' — แทนเฉพาะเมื่อ MF ของ B/L นั้น
        # เขียน CLASS เลขเดียวกัน (กัน 'CL1' ที่เป็นรหัสสินค้า) ; DG ของ ENTER อ่านใหม่ให้ได้ CLASS ด้วย
        mt = ' '.join(str((MAN.get(bl) or {}).get(k) or '') for k in ('desc', 'marks')).upper()   # ไม่ใช้ dg (MF CL9 → dg CLASS 9)
        for k in ('desc', 'desc_boxed', 'desc_boxed_full', 'marks', 'marks_boxed', 'marks_boxed_full'):
            if isinstance(e.get(k), str) and e[k]:
                e[k] = re.sub(r'\bCL\.?\s?(\d(?:\.\d)?)\b',
                              lambda q: f'CLASS {q.group(1)}' if re.search(rf'\bCLASS\s*{re.escape(q.group(1))}\b', mt)
                              else q.group(0), e[k], flags=re.I)
        _dt = ' '.join(str(e.get(k) or '') for k in ('desc', 'desc_boxed', 'desc_boxed_full'))
        if e.get('dg') and 'CLASS' not in e['dg'].upper() and re.search(r'\bCLASS\s*\d', _dt, re.I):
            e['dg'] = be.find_dg(_dt) or e['dg']
        # ENTER พิมพ์ DG ไว้ในรายละเอียดเอง ('CLASS NO.:6.1  UN NO.:1234' ในกรอบแดง — job-06 หลังแก้ DG_RE 2026-12-18)
        if not e.get('dg'):
            e['dg'] = be.find_dg(e.get('desc_boxed') or '', e.get('desc') or '') or ''
        if re.search(r'\bREELS?\b', e.get('pkgtype') or '', re.I):
            e['pkgtype'] = 'REEL (ROLL)'
        # ผู้ใช้ 2026-11-27 (SWDN 1002637): FLEXIBAG ≠ FLEXITANK (เหมือน WOODEN CASE ≠ CASE) — เดิมแปลงเป็น TANK ทั้งคู่ (ผิด)
        if re.search(r'FLEXI\s*-?\s*BAG|^\s*FLEXI\b(?!\s*-?\s*TANK)', e.get('pkgtype') or '', re.I):
            e['pkgtype'] = 'FLEXIBAG'
        elif re.search(r'FLEXI\s*-?\s*TANK', e.get('pkgtype') or '', re.I):
            e['pkgtype'] = 'FLEXITANK'
        # STATUS พิมพ์สระผิด 'ลากตุ้' (ุ แทน ู) / ฟอนต์ถอดเป็นซีริลลิก — ซ่อมก่อนแปลงเป็น CY
        if e.get('status_raw'):
            e['status_raw'] = fix_thai_garble(e['status_raw'].replace('ตุ้', 'ตู้'))
        m = MAN.get(bl)
        # ข้อความอุณหภูมิใน DESC ('CONTAINER TO BE SET AT -18 DEGREES CELSIUS' ใน MF / 'Temp -18C' ใน ENTER) ตรวจในช่อง
        # REEFER TEMP แล้ว — ตัดออกทั้ง 2 ฝั่งก่อนเทียบ DESC ; ที่เหลือเท่ากัน = ตรง (VN 2026-11-30 AGN หน้า 3)
        if m and e.get('desc') and m.get('desc') and be.same_detail(e['desc'], m['desc']) is False:
            _tt = lambda s: _an(re.sub(_TEMP_TOK, ' ', str(s), flags=re.I))
            if _tt(e['desc']) and _tt(e['desc']) == _tt(m['desc']):
                e['desc'] = m['desc']
        # ประโยค transit ท้าย DESC ('“ INTRANSIT CARGO TO LAOS VIA …”' / 'IN TRANSIT SHIPMENT FROM … TO LAOS …') ตรวจในช่อง
        # TRANSIT / CARGO MOVEMENT แล้ว — ตัดออกทั้ง 2 ฝั่ง ; ส่วนสินค้าที่เหลือเท่ากัน = ตรง (SWVG VN 2026-12-18 หน้า 34)
        if m and e.get('desc') and m.get('desc') and be.same_detail(e['desc'], m['desc']) is False:
            _tr = lambda s_: _an(re.sub(r'[“”"]', ' ', re.sub(_TR_TOK, ' ', re.sub(r'[“”"]', ' ', str(s_)), flags=re.I)))
            if _tr(e['desc']) and _tr(e['desc']) == _tr(m['desc']) and _tr(e['desc']) != _an(e['desc']):
                e['desc_transit_full'] = e['desc']
                e['desc'] = m['desc']
        # กฎผู้ใช้ (2026-11-03): MANIFEST '<ข้อความ> *AS PER ATTACHED SHEET*' — ถ้าทุกตัวอักษรก่อนคำนั้นตรงกับ
        # ต้นข้อความ ENTER (ไม่นับช่องว่าง/เครื่องหมาย) ถือว่าตรง ส่วนที่เหลือของ ENTER อยู่ใน ATTACHED SHEET
        for k in ('marks', 'desc') if m else ():
            ma = re.search(r'\*?\s*AS\s*PER\s*A\s*T\s*T\s*A\s*C\s*H\s*E\s*D\s*S\s*H\s*E\s*E\s*T\s*S?\s*\*?', m.get(k) or '', re.I)
            if not ma or e.get(k + '_full'):
                continue
            # กฎผู้ใช้ (2026-11-25): ตรวจแค่ 30 ตัวอักษรแรกก่อน AS PER ATTACHED SHEET — ตรงกันถือว่าถูก ไม่ต้องเตือน
            pre = _an(m[k][:ma.start()])[:30]
            if pre and _an(e.get(k)).startswith(pre) and _an(e.get(k)) != _an(m[k]):
                e[k + '_full'] = e[k]
                e[k + '_attached'] = True
                e[k] = m[k]
        m = MAN.get(bl)
        _ib = e.pop('_imgbox', None)
        if not m or (e.get('src') != 'BLFORM' and not e.pop('boxed_letter', None)):
            continue
        # กรอบสีแดงของลูกค้า: ตรวจเฉพาะข้อความในกรอบ — ถ้า MF มีข้อความนั้นครบถือว่าตรง
        for k in ('marks', 'desc'):
            bx = e.pop(k + '_boxed', None)
            full = e.pop(k + '_boxed_full', None)
            if not bx:
                continue
            e[k + '_full'] = full
            e[k + '_inbox'] = bx
            # ผู้ใช้ 2026-11-27 (SWDN 1002618): ข้อความในกรอบ = สิ่งที่ลูกค้า ENTER → MF ต้องเท่ากับข้อความในกรอบ
            # (เดิม: แค่ MF มีข้อความในกรอบก็ถือว่าตรง) ; ไม่นับ TEMP / VENT / HS CODE ที่ MF ต่อท้ายไว้
            # (ไม่นับ UN / CLASS ด้วย — ตรวจในช่อง DG แล้ว)
            _mk = str(m.get(k) or '')
            # _TEMP_TOK หลังแบบเดิม: 'TEMPERATURE OF -18 DEGREES OF CELSIUS' (DJCF 2026-12-17 1101962) ; ถ้าใช้ก่อน
            # จะเหลือ 'C' ของ "TEMP:0'CVENT:20CBM/H" (ไม่มีช่องว่าง — job-02/07/11/13/17)
            for _rx in (r"(?:SET\s+AT\s+)?TEMP(?:ERATURE)?\s*[:=]?\s*[-+]?\s*\d+(?:\.\d+)?\s*['°]?\s*C?", _TEMP_TOK,
                        r"VENT(?:ILATION)?\s*[:=]?\s*(?:CLOSED?|OPEN|[\d.]+\s*(?:CBM\s*/\s*H(?:R)?|%)?)",
                        r"\bHS\s*(?:CODE)?\s*[:.]?\s*[\d.]+", _DG_TOK, r"^\s*\([\d,]+\s+[A-Z][A-Z() ]*\)", _TR_TOK):
                _mk = re.sub(_rx, ' ', _mk, flags=re.I)
            _bk = re.sub(_TR_TOK, ' ', re.sub(_DG_TOK, ' ', bx, flags=re.I), flags=re.I)
            # MF '… *AS PER ATTACHED SHEET*' → กฎ 30 ตัวอักษรแรก (2026-11-25) ใช้กับข้อความในกรอบด้วย
            _ap = re.search(r'\*?\s*AS\s*PER\s*A\s*T\s*T\s*A\s*C\s*H\s*E\s*D\s*S\s*H\s*E\s*E\s*T\s*S?\s*\*?', str(m.get(k) or ''), re.I)
            _pre = _an(str(m.get(k) or '')[:_ap.start()])[:30] if _ap else ''
            # ข้อความในกรอบที่อ่านด้วย OCR: Ø = 0 และตัวที่ OCR สลับกัน (O/0, I/l/1) ถือว่าเหมือนกัน ; ถ้ายังไม่ตรง
            # อ่านกรอบซ้ำที่ 200 / 400 dpi — รอบไหนตรง MF ถือว่าตรง (แถวยังเป็นสีส้ม "อ่านด้วย OCR — ตรวจด้วยตา")
            # ('ABC1234566e1' / 'INV2611-1e4F' — e ระหว่างตัวเลข = 0, job-10 หน้า 40)
            _on = lambda s: _an(re.sub(r'(?<=\d)[eoøØO](?=\d)', '0', str(s or '')).replace('Ø', '0').replace('ø', '0')
                                ).translate(str.maketrans('OIL', '011'))
            _eq = lambda t: _an(t) and (_an(t) == _an(_mk) or (_pre and _an(t).startswith(_pre))
                                        or (e.get('ocr') and _on(t) == _on(_mk)))
            _ok = _eq(_bk) or (_ib and e.get('ocr') and any(_eq(t) for t in _imgbox_alts(_ib, k)))
            e[k] = m[k] if _ok else bx
        if e.get('src') != 'BLFORM':
            continue
        # MARKS ไม่ได้ทำเครื่องหมาย (ลูกค้าทำที่ช่องอื่นแล้ว) = ไม่ได้แจ้ง → MF ต้องไม่มี MARKS (ว่าง / N/M) ; มี = เตือน
        um = e.pop('marks_unmarked', None)
        if um is not None and not e.get('marks_inbox') \
                and not re.search(r'AS\s*PER\s*ATTA|SEE\s*ATTA|ATTACHED\s*(?:RIDER|SHEET)', um, re.I):   # MARKS อยู่ใน RIDER
            e['marks_nodecl'] = um
            e['marks'] = m['marks'] if re.fullmatch(r'\s*(?:N\s*/\s*M|NO\s*MARKS?|-)?\s*', m.get('marks') or '') \
                else '(ลูกค้าไม่ได้แจ้ง MARKS)'
        # MARKS ถูกขีดฆ่าหมด = ลูกค้าไม่มี MARKS ; MF ว่าง / N/M / NO MARKS ถือว่าตรง
        if e.get('struck') and not e.get('marks') and re.fullmatch(
                r'\s*(?:N\s*/\s*M|NO\s*MARKS?(?:\s*(?:&|AND)?\s*NO\s*NUMBERS?)?|-)?\s*', m.get('marks') or '', re.I):
            e['marks'] = m.get('marks') or ''
        # ช่องตัวเลขนอกกรอบแดง (ลูกค้าตีกรอบช่องอื่นในแถวเดียวกัน) = ไม่ได้แจ้ง → ใช้ค่า MF (ไม่ตรวจ) บอกค่าเดิมในหมายเหตุ
        _mfv = {'pkgs': lambda: be.pkgnum(m.get('pkg_hdr')), 'gw': lambda: be.num(m.get('gw')),
                'meas': lambda: be.num(m.get('meas'))}
        # ผู้ใช้ 2026-12-24: ไม่ได้ตีกรอบทั้ง G.W. และ MEAS. = เอาทั้งสองช่องตามหน้า B/L เสมอ → ตรวจกับ MF ทั้งคู่ ;
        # G.W. ต้องมีแน่ → ตรวจทุกครั้งแม้อยู่นอกกรอบ (กฎ MEAS. = 0.000 เหลือเฉพาะเมื่อตีกรอบ G.W. แต่เว้น MEAS.)
        _skip = e.pop('skip_fields', None) or []
        if 'gw' in _skip:
            e['per_bl_num'] = [k for k in ('gw', 'meas') if k in _skip]
            _skip = [k for k in _skip if k not in ('gw', 'meas')]
        for k in _skip:
            v = _mfv[k]()
            if k == 'meas':
                # ผู้ใช้ 2026-11-27 (SWDN 1002364): MEAS. นอกกรอบ = ลูกค้าไม่แจ้ง MEAS. → MF ต้องเป็น 0.000 ;
                # MF มีค่า (60.000) = ผิด ต้องเตือน (ENTER = 0 เทียบกับ MF)
                e.setdefault('unboxed', {})[k] = e.get(k)
                e[k] = 0.0
            elif v is not None:
                e.setdefault('unboxed', {})[k] = e.get(k)
                e[k] = v
        # ARRIVAL NOTICE/สำเนา B/L ของ Heung-A เอง: MANIFEST ตัดข้อความ B/L บางส่วนออก (HS CODE, ที่อยู่ '*…',
        # TEL ฯลฯ) — ถ้า MANIFEST เป็นส่วนหนึ่งของ ENTER ตามลำดับ ถือว่าตรง แต่บอกส่วนเกินไว้ในหมายเหตุ
        for k in ('marks', 'desc'):
            if be.same_detail(e[k], m[k]) is False:
                extra = _subseq_extra(m[k], e[k])
                # ชื่อสินค้าในกรอบแดงมีคำมากกว่า MF ('ABC SCRAP' ≠ 'ABC' — SWIC 2026-12-24) = MF ขาดคำ ต้องเตือน ;
                # เฉพาะคำล้วน 1–3 คำต่อท้าย/นำหน้าชื่อ (ไม่ใช่จำนวน น้ำหนัก ป้าย หรือยอดรวม ที่ MF ตัดออกได้)
                _bx = e.get('desc_inbox') if k == 'desc' else None
                if extra and _bx and _an(_bx) in (_an(m[k]) + _an(extra), _an(extra) + _an(m[k])) \
                        and re.fullmatch(r'[A-Za-z]+(?:\s+[A-Za-z]+){0,2}', extra) and not re.search(
                            r'\b(?:SAY|TOTAL|ONLY|ENTER|STATUS|CY|FCL|LCL|DESCRIPTION|OF|GOODS|SURRENDERED|COPY|FREIGHT|PREPAID|COLLECT|PAY|DO)\b',
                            extra, re.I) \
                        and not set(extra.upper().split()) <= set(re.findall(r'[A-Z]+', str(m[k]).upper())):
                    e[k] = _bx
                    continue
                if extra is not None:
                    e[k + '_full'] = e[k]
                    e[k + '_extra'] = extra
                    e[k] = m[k]


def _one_edit(a, b):
    """a กับ b ต่างกันแค่ 1 ตัวอักษร (เพิ่ม/ขาด/ผิด 1 ตัว)"""
    if abs(len(a) - len(b)) > 1 or a == b:
        return False
    if len(a) == len(b):
        return sum(x != y for x, y in zip(a, b)) == 1
    s, l = (a, b) if len(a) < len(b) else (b, a)
    return any(l[:i] + l[i + 1:] == s for i in range(len(l)))


def note_other_vessel(MAN, ENT, vessel):
    """B/L ที่ไม่มีใน MF และหน้า ENTER พิมพ์เที่ยวเรืออื่น (ENTER รวม 2 ลำเรือ — 2026-12-25) → หมายเหตุบอกว่าเป็นของเรือไหน"""
    voy = set(re.findall(r'\d{4}[NSEW]\b', str(vessel or '').upper()))
    out = {}
    if not voy or CUR_DOC[0] is None:
        return out
    for bl, r in ENT.items():
        if bl in MAN:
            continue
        txt = ' '.join(CUR_DOC[0][p - 1].get_text() for p in r.get('pages') or []).upper()
        seen = set(re.findall(r'(?<!\d)\d{4}[NSEW]\b', txt))
        if seen and not seen & voy:
            out[bl] = '/'.join(sorted(seen))
            r['cons_note'] = (r['cons_note'] + ' ; ' if r.get('cons_note') else '') + \
                f"ใบนี้เป็นเรือเที่ยว {out[bl]} คนละลำกับ MF ({'/'.join(sorted(voy))}) — ใช้ MF ของเรือนั้นตรวจ"
    return out


def pair_bl_typos(MAN, ENT):
    """B/L ใน ENTER ที่ไม่มีใน MANIFEST แต่ต่างจาก B/L ใน MANIFEST (ที่ยังไม่มี ENTER) แค่ 1 ตัวอักษร
       = ลูกค้าพิมพ์เลข B/L ผิด (เช่น 'HASLK0000000000' ขาด 0 จาก HASLK00000000000) — ย้ายไปเทียบกับ
       B/L ที่ถูก และจำเลขที่พิมพ์ผิดไว้แจ้งในรายงาน. จับคู่เฉพาะเมื่อมีตัวเลือกเดียว ไม่เดาถ้ากำกวม"""
    pairs = []
    for bad in [b for b in ENT if b not in MAN]:
        cand = [m for m in MAN if m not in ENT and _one_edit(bad, m)
                and not _bl_other_cargo((ENT[bad].get('cont') or '').split(';'), ENT[bad].get('cons'), MAN[m])]
        if len(cand) == 1:
            good = cand[0]
            rec = ENT.pop(bad)
            rec['bl'] = good
            rec['bl_typo'] = bad
            ENT[good] = rec
            pairs.append((good, bad))
    return pairs


def use_shed_by_status(ENT, shed_lcl, shed_other):
    """SHED ตาม STATUS: LCL / LCL/CFS → shed_lcl, อื่น ๆ (CY) → shed_other.
       STATUS ที่ใช้ = คำสั่งใน ENTER ถ้ามี (ลูกค้าสั่งจริง) ไม่มีจึงใช้ STATUS ของ MANIFEST"""
    orig = be.compute_extra_checks

    def wrapped(m, e):
        st = be.canon_status((e or {}).get('status_raw') or '') or be.canon_status(m.get('status') or '')
        be.EXPECTED_SHED = shed_lcl if st in ('LCL', 'LCL/CFS') else shed_other
        return orig(m, e)
    be.compute_extra_checks = wrapped


def mf_without_rule_lines(MAN):
    """MF ที่ส่งออกมาแบบไม่มีคอลัมน์ '1) SHED NO. / 2) ประเทศปลายทาง / 3) CARGO MOVEMENT' เลยสักบรรทัด (mf.xls ของ
       SAWASDEE VEGA 2614S) — ช่องว่าง ≠ ผิด: SHED/ประเทศ/MOVEMENT เป็นส้ม 'ไม่มีใน MF ฉบับนี้ — ตรวจในระบบ' ไม่ใช่แดง"""
    if not MAN or any(m.get('shed_no') or m.get('dest_code_raw') or m.get('movement_raw') for m in MAN.values()):
        return False
    for m in MAN.values():
        m['no_rule_lines'] = True
    orig = be.compute_extra_checks

    def wrapped(m, e):
        out = orig(m, e)
        sh = out['shed']
        if sh['ok'] is False and not (m.get('shed_no') or '').strip():
            exp = re.search(r'ต้องเป็น (\d{4})', sh['note'] or sh['text'] or '')
            exp = exp.group(1) if exp else ''
            out['shed'] = {'ok': 'review', 'text': f'ไม่มีใน MF ฉบับนี้  (ต้องเป็น {exp})',
                           'note': f'SHED NO. — MF ฉบับนี้ไม่มีบรรทัด 1) SHED NO. ต้องตรวจในระบบว่าเป็น {exp}'}
        for k in ('dest', 'mv'):
            for f in ('text', 'note'):
                if out[k].get(f):
                    out[k][f] = out[k][f].replace('MANIFEST PDF', 'MF ฉบับนี้')
        return out
    be.compute_extra_checks = wrapped
    return True


# ═══════════════ เติมเลขหน้า ENTER / หน้าสแกน ลงรายงาน ═══════════════
def annotate_report(outpath, MAN, ENT, info):
    wb = openpyxl.load_workbook(outpath)
    ws = wb.active
    head = [c.value for c in ws[4]]
    c_bl = head.index('B/L NO.') + 1
    c_note = len(head)
    c_full = {'marks': head.index('MARKS (ENTER)') + 1, 'desc': head.index('DESC. (ENTER)') + 1}
    c_sum = 1
    f_org = PatternFill('solid', fgColor='FCE4D6')
    scan_pages = [s['page'] for s in info['scans']]
    by_cont = {}
    for s in info['scans']:
        for c in s['conts']:
            for bl, m in MAN.items():
                if c in m['cont']:
                    by_cont.setdefault(bl, []).append(s['page'])
    for r in range(5, ws.max_row + 1):
        mbl = BL_TXT_RE.search(str(ws.cell(r, c_bl).value or ''))   # แถวเตือนขึ้นต้นด้วย '⚠ '
        if not mbl:
            continue
        bl = mbl.group(0)
        note = ws.cell(r, c_note)
        prefix = ''
        if bl in ENT and ENT[bl].get('xlsx'):
            _xp = ENT[bl].get('xlsx_pages')
            prefix = f"[ENTER ไฟล์ Excel {ENT[bl]['xlsx']}" + (f" (หน้าสแกน {', '.join(map(str, _xp))} ใน PDF)" if _xp else '') + "] "
        elif bl in ENT and ENT[bl].get('pages'):
            pg = ENT[bl]['pages']
            prefix = f"[ENTER หน้า {', '.join(map(str, pg))}] "
            if ENT[bl].get('ocr'):
                # ค่าฝั่ง ENTER อ่านจากภาพด้วย OCR — ห้ามขึ้นเขียว/แดงแบบมั่นใจ: ทั้งแถวเป็นส้ม ตรวจด้วยตา
                prefix += "[ENTER อ่านด้วย OCR จากภาพ — ตัวเลขอาจผิด ตรวจกับหน้า PDF ด้วยตา] "
                for c in range(1, c_note + 1):
                    ws.cell(r, c).fill = f_org
                s = ws.cell(r, c_sum)
                s.value = "⚠ อ่านด้วย OCR — ตรวจด้วยตา" + (f" ; {s.value}" if s.value and 'ผ่าน' not in str(s.value) else '')
            if ENT[bl].get('stamp_status') and not ENT[bl].get('status_raw'):
                c_st = head.index('STATUS (ENTER)') + 1
                ws.cell(r, c_st).value = '⚠ ตรายาง STATUS (อ่านไม่ได้)'
                ws.cell(r, c_st).fill = f_org
                prefix += (f"⚠ STATUS เป็นตรายาง (ภาพ) ที่หน้า {ENT[bl]['stamp_status']} — อ่านอัตโนมัติไม่ได้ "
                           f"ตรวจด้วยตากับ MF ({(MAN.get(bl) or {}).get('status') or '-'}) ; ")
                s = ws.cell(r, c_sum)
                s.value = "⚠ STATUS ตรายาง — ตรวจด้วยตา" + (f" ; {s.value}" if s.value and 'ผ่าน' not in str(s.value) else '')
                if 'ไม่ตรง' not in str(s.value):
                    s.fill = f_org
            if ENT[bl].get('cont_att_ok'):
                c_ct = head.index('CNTRS NO. (ENTER)') + 1
                ws.cell(r, c_ct).value = f"AS PER ATTACHED CONTAINER ({ENT[bl]['cont_att_ok']} ตู้ — ไม่มีใบแนบ)"
                ws.cell(r, c_ct).fill = f_org
                prefix += (f"CONTAINER: ENTER เขียน AS PER ATTACHED CONTAINER แต่ไม่มีใบแนบเลขตู้ — จำนวนตู้ "
                           f"{ENT[bl]['cont_att_ok']} ตู้ตรงกับ MF ตรวจเลขตู้ด้วยตา ; ")
            elif ENT[bl].get('cont_attached') is not None and not ENT[bl].get('cont'):
                prefix += "CONTAINER: ENTER เขียน AS PER ATTACHED CONTAINER แต่ไม่มีใบแนบเลขตู้ ; "
            if ENT[bl].get('bl_typo'):
                prefix += f"⚠ เลข B/L ใน ENTER พิมพ์เป็น {ENT[bl]['bl_typo']} (ผิด 1 ตัว) — เทียบกับ {bl} แทน ; "
                s = ws.cell(r, c_sum)
                s.value = f"⚠ เลข B/L ใน ENTER ผิด ({ENT[bl]['bl_typo']})" + (f" ; {s.value}" if s.value and 'ผ่าน' not in str(s.value) else '')
                s.fill = PatternFill('solid', fgColor='FDD7D7')
            if ENT[bl].get('cons_note'):
                prefix += ENT[bl]['cons_note'] + ' ; '
            for k, lbl in (('marks', 'MARKS'), ('desc', 'DESC.')):
                if ENT[bl].get(k + '_full'):
                    if ws.cell(r, c_full[k]).value != '-':      # ตรงกัน = '-' คงไว้ (ผู้ใช้ 2026-11-27)
                        ws.cell(r, c_full[k]).value = ENT[bl][k + '_full']
                    if ENT[bl].get(k + '_attached'):
                        prefix += f"{lbl} ตรง (30 ตัวอักษรแรกก่อน *AS PER ATTACHED SHEET* ใน MANIFEST ตรงกับต้นข้อความ ENTER) ; "
                    if ENT[bl].get(k + '_extra'):
                        prefix += f"{lbl} ตรง (MANIFEST เป็นส่วนหนึ่งของ B/L) — ENTER มีเพิ่ม: {ENT[bl][k + '_extra']} ; "
                    if ENT[bl].get(k + '_inbox'):
                        prefix += f"{lbl} ตรวจเฉพาะในกรอบแดงของลูกค้า: {ENT[bl][k + '_inbox']} ; "
            for k, orig in (ENT[bl].get('attached_review') or {}).items():
                lbl = 'MARKS' if k == 'marks' else 'DESC.'
                ce, cm = ws.cell(r, c_full[k]), ws.cell(r, c_full[k] + 1)
                ce.value, cm.value = orig, (MAN.get(bl) or {}).get(k)
                for cc in (ce, cm):
                    cc.fill = PatternFill('solid', fgColor='FCE4D6')
                prefix += f"{lbl}: ทั้ง ENTER และ MF อ้างใบแนบ (AS PER ATTACHED SHEET) ที่ไม่อยู่ในชุด ENTER — ตรวจใบแนบด้วยตา ; "
                s = ws.cell(r, c_sum)
                if 'ผ่าน' in str(s.value) or not s.value:
                    s.value = f'⚠ ต้องตรวจสอบ: {lbl} (ใบแนบ)'
                    s.fill = PatternFill('solid', fgColor='FCE4D6')
                elif 'ใบแนบ' not in str(s.value):
                    s.value = f'{s.value} ; ⚠ {lbl} ตามใบแนบ'
            for k, orig in (ENT[bl].get('qmark') or {}).items():
                lbl = {'cons': 'CONSIGNEE', 'marks': 'MARKS', 'desc': 'DESC.'}[k]
                c0 = head.index('CNEE. (ENTER)') + 1 if k == 'cons' else c_full[k]
                mv = str((MAN.get(bl) or {}).get(k) or '')
                ce, cm = ws.cell(r, c0), ws.cell(r, c0 + 1)
                # ENTER อาจพิมพ์ soft hyphen (\xad) / no-break space — แสดงเป็น '-' / ' ' ; ตัดข้อความจดหมายที่ต่อท้ายชื่อ
                o = str(orig or '').replace('\xad', '-').replace('\xa0', ' ')
                am = re.sub(r'[^A-Z0-9]', '', mv.upper())
                if am and re.sub(r'[^A-Z0-9]', '', o.upper()).startswith(am):
                    n = 0
                    for i, ch in enumerate(o):
                        n += ch.upper().isascii() and ch.upper().isalnum()
                        if n == len(am):
                            o = o[:i + 1] + re.match(r'\S*', o[i + 1:]).group(0)   # เก็บ '.' ท้ายชื่อ
                            break
                ce.value, cm.value = o or '(ไม่ระบุใน ENTER)', mv
                for cc in (ce, cm):
                    cc.fill = PatternFill('solid', fgColor='FDD7D7')
                words = ', '.join(dict.fromkeys(re.findall(r'\S*\?\S*', mv)))[:80]
                prefix += f"⚠ {lbl} ไม่ตรง: MF มีเครื่องหมาย ? ({words}) แต่ ENTER ไม่มี — ตัวอักษรใน MF เสีย ; "
                s = ws.cell(r, c_sum)
                if not s.value or 'ผ่าน' in str(s.value):
                    s.value = f'⚠ ไม่ตรง: {lbl}'
                elif str(s.value).startswith('⚠ ไม่ตรง:') and lbl not in str(s.value):
                    s.value = re.sub(r'^⚠ ไม่ตรง:', f'⚠ ไม่ตรง: {lbl},', str(s.value))
                elif lbl not in str(s.value):
                    s.value = f'{s.value} ; ⚠ ไม่ตรง: {lbl}'
                s.fill = PatternFill('solid', fgColor='FDD7D7')
            if ENT[bl].get('as_per_bl'):
                prefix += f"ลูกค้าแจ้ง \"{ENT[bl]['as_per_bl']}\" = ตรวจทุกช่องตามหน้า B/L (ไม่ใช้กฎเครื่องหมาย) ; "
            if ENT[bl].get('marks_nodecl'):
                prefix += (f"MARKS ไม่ได้ทำเครื่องหมาย (กรอบแดง / ป้ายสี / ขีดเส้นใต้) = ลูกค้าไม่ได้แจ้ง → MF ต้องไม่มี MARKS "
                           f"(ENTER พิมพ์: {ENT[bl]['marks_nodecl']}) ; ")
            if ENT[bl].get('struck'):
                prefix += f"ลูกค้าขีดฆ่า: {ENT[bl]['struck']} (ไม่นำมาตรวจ) ; "
            _lb = {'pkgs': 'TOTAL PKG', 'gw': 'G.W.', 'meas': 'MEAS.'}
            if ENT[bl].get('per_bl_num'):
                prefix += f"{' / '.join(_lb[k] for k in ENT[bl]['per_bl_num'])} ไม่ได้ตีกรอบ = ใช้ตามหน้า B/L (ตรวจกับ MF) ; "
            for k, v in (ENT[bl].get('unboxed') or {}).items():
                if k == 'meas':
                    prefix += (f"MEAS. ไม่อยู่ในกรอบแดงของลูกค้า = ไม่ได้แจ้ง → MF ต้องเป็น 0.000 "
                               f"(ENTER พิมพ์ {v:,.3f}) ; ")
                else:
                    prefix += f"{_lb[k]} ไม่อยู่ในกรอบแดงของลูกค้า = ไม่ได้แจ้ง ไม่ตรวจ (ENTER พิมพ์ {v:,.3f}) ; "
        elif bl in MAN and bl not in ENT:
            if bl in by_cont:
                pg = by_cont[bl]
                msg = (f"ENTER น่าจะเป็นหน้า {', '.join(map(str, pg))} (ภาพสแกน อ่านอัตโนมัติไม่ได้ — เลขตู้ที่พิมพ์ทับตรงกับ "
                       f"MANIFEST) — ตรวจด้วยตา")
            elif scan_pages:
                msg = (f"ไม่พบในข้อความ ENTER — มีหน้าภาพสแกนที่อ่านอัตโนมัติไม่ได้: หน้า {', '.join(map(str, scan_pages))} "
                       f"— ตรวจด้วยตา")
            else:
                msg = ''
            if msg:
                prefix = f'[{msg}] '
                # ผู้ใช้ 2026-11-27: B/L ที่ไม่มี ENTER = เหลืองเฉพาะช่อง B/L NO. ; ส้มทั้งแถวเฉพาะเมื่อเลขตู้ชี้ไปที่หน้าสแกน
                if bl in by_cont:
                    for c in range(1, c_note + 1):
                        if c != 2:
                            ws.cell(r, c).fill = f_org
                s = ws.cell(r, c_sum)
                s.value = f"⚠ ENTER เป็นภาพสแกน — ตรวจด้วยตา" if bl in by_cont else s.value
        if prefix:
            note.value = prefix + (note.value or '')
    # ผู้ใช้ 2026-12-24: สรุปผลสั้น ๆ — 'ไม่มี M/F' / 'ไม่มี ENTER' / 'อ่านด้วย OCR/ตรวจด้วยตา' ; ข้อความที่เหลือย้ายไปต้นหมายเหตุ
    _short = (('แต่ไม่มีใน MANIFEST', '⚠ ไม่มี M/F', '⚠ มีใน ENTER แต่ไม่มีใน MANIFEST — เสี่ยงตกหล่นจากใบขน'),
              ('ไม่มีเอกสาร ENTER เทียบ', '⚠ ไม่มี ENTER', '⚠ ไม่มีเอกสาร ENTER เทียบ'),
              ('อ่านด้วย OCR — ตรวจด้วยตา', '⚠ อ่านด้วย OCR/ตรวจด้วยตา', '⚠ อ่านด้วย OCR — ตรวจด้วยตา'))
    for r in range(5, ws.max_row + 1):
        s = ws.cell(r, c_sum)
        v = str(s.value or '')
        hit = next((h for h in _short if h[0] in v), None)
        if not hit or str(ws.cell(r, 2).value or '').startswith('TOTAL'):
            continue
        rest = ' ; '.join(t for t in v.split(' ; ') if t.strip() != hit[2])
        s.value = hit[1]
        if rest:
            nt = ws.cell(r, c_note)
            nt.value = f"สรุป: {rest} ; {nt.value or ''}"
    # ข้อความที่ขึ้นต้นด้วย '=' (ลูกค้าพิมพ์ 'STATUS ===> ลากตู้') openpyxl เขียนเป็นสูตร → Excel เปิดแล้วต้อง Repair
    # และลบค่าทิ้ง — บังคับเป็นข้อความ (รายงานนี้ไม่มีสูตรจริง)
    for wsx in wb.worksheets:
        for row in wsx.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith('='):
                    c.data_type = 's'
    wb.save(outpath)


# ═══════════════ main ═══════════════
def _find_one(patterns, folder):
    for pat in patterns:
        hits = glob.glob(os.path.join(folder, pat))
        if hits:
            return hits[0]
    return None


# ENTER แบบ Excel: ใบ "= AS PER ATTACHED SHEET =" ของ Quality (SWVG 2026-12-18, "AMENDMENT # <MB/L>.xlsx") — แต่ละ B/L
# เป็นก้อน: แถวจำนวน (B = จำนวน, C = หน่วย, D = น้ำหนัก, E = KGS) / แถว CBM / MARKS (คอลัมน์ A) + DESC (คอลัมน์ B–C)
# แล้วปิดก้อนด้วย CONSIGNEE : / CONT.NO.: / B/L NO.: — ค่าจาก Excel ตรงตัว ใช้แทนค่าที่ OCR จากหน้าสแกนของชุดเดียวกัน
_XL_LBL = re.compile(r'^\s*(CONSIGNEE|CONT(?:AINER)?\.?\s*NO|B\s*/\s*L\s*NO)\.?\s*:?', re.I)


def is_edi_report(path):
    """ไฟล์ Excel ที่เป็นรายงานผลตรวจ (EDI.xlsx ที่โปรแกรมนี้สร้าง) — ไม่ใช่ MANIFEST"""
    if not path.lower().endswith(('.xls', '.xlsx')):
        return False
    try:
        import openpyxl
        with open(path, 'rb') as f:
            b = f.read()
        if b[:4] != b'PK\x03\x04':
            return False
        ws = openpyxl.load_workbook(io.BytesIO(b), read_only=True).worksheets[0]
        for row in ws.iter_rows(min_row=1, max_row=6, values_only=True):
            t = [str(v or '') for v in row]
            if any('สรุปผล' in v for v in t) and any('B/L' in v for v in t):
                return True
    except Exception:
        pass
    return False


def is_xlsx_attached(path):
    if not path.lower().endswith('.xlsx'):
        return False
    try:
        ws = openpyxl.load_workbook(path, data_only=True, read_only=True).worksheets[0]
        txt = ' '.join(str(c) for r in ws.iter_rows(max_row=80, values_only=True) for c in r if c is not None).upper()
    except Exception:
        return False
    return bool(re.search(r'B\s*/\s*L\s*NO\.?\s*:', txt) and 'CONSIGNEE' in txt and 'BILL OF LANDING NO' not in txt)


def parse_xlsx_attached(path):
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    recs, blk, lab = {}, [], {}
    cell = lambda v: '' if v is None else (f'{v:g}' if isinstance(v, float) else str(v)).strip()
    for row in ws.iter_rows(values_only=True):
        row = [cell(v) for v in (list(row) + [None] * 5)[:5]]
        if not any(row):
            continue
        a0 = row[0]
        mlab = _XL_LBL.match(a0)
        if mlab:
            k = mlab.group(1).upper()[:4]
            lab[k] = ' '.join(x for x in row[1:] if x).strip()
            if k == 'B/L' or k.startswith('B'):
                bl = re.sub(r'\s+', '', lab[k]).upper()
                rec = {'bl': bl, 'cons': lab.get('CONS', ''), 'cont': ';'.join(dict.fromkeys(
                       re.findall(r'[A-Z]{3}[UJZ]\d{7}', lab.get('CONT', '').upper()))),
                       'pkgs': None, 'pkgtype': '', 'gw': None, 'meas': None, 'status_raw': '', 'transit_raw': '',
                       'dg': '', 'reefer': '', 'low_confidence': False, 'pages': [], 'xlsx': os.path.basename(path)}
                marks, desc = [], []
                for r in blk:
                    if re.search(r'AS\s*PER\s*ATTACHED|MARKS\s*&\s*NOS', ' '.join(r), re.I):
                        continue
                    if rec['gw'] is None and re.fullmatch(r'KGS?|KGM', r[4], re.I) and be.num(r[3]) is not None:
                        rec['gw'] = be.num(r[3])
                        if re.fullmatch(r'[\d,]+', r[1]):
                            rec['pkgs'], rec['pkgtype'] = int(r[1].replace(',', '')), r[2]
                        continue
                    if rec['meas'] is None and re.fullmatch(r'CBM|M3|MTQ', r[4], re.I) and be.num(r[3]) is not None:
                        rec['meas'] = be.num(r[3])
                        continue
                    if r[0]:
                        marks.append(r[0])
                    desc += [x for x in r[1:3] if x]
                rec['marks'], rec['desc'] = ' '.join(marks), ' '.join(desc)
                rec['dg'] = be.find_dg(rec['desc'])
                recs[bl] = rec
                blk, lab = [], {}
            continue
        blk.append(row)
    return recs


def main(argv=None):
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--manifest', default=None)
    ap.add_argument('--enter', default=None)
    ap.add_argument('--indir', default='.', help='โฟลเดอร์งาน (มี input/) — ค่าเริ่มต้น: โฟลเดอร์ปัจจุบัน')
    ap.add_argument('--outdir', default=None)
    ap.add_argument('--shed', default='', help='SHED NO. เดียวทุก B/L เช่น 0141')
    ap.add_argument('--shed-lcl', default='', help='SHED ของ B/L ที่ STATUS เป็น CFS/LCL เช่น 0141')
    ap.add_argument('--shed-other', default='', help='SHED ของ B/L ที่เหลือ (CY) เช่น 0122')
    ap.add_argument('--name', default='EDI.xlsx', help='ชื่อไฟล์รายงาน (ค่าเริ่มต้น EDI.xlsx)')
    ap.add_argument('--all-mf', action='store_true', help='(ค่าเริ่มต้นอยู่แล้ว) แสดงทุก B/L ของ MF ตามลำดับใน MF')
    ap.add_argument('--enter-only', action='store_true', help='แบบเดิม: ลงผลเฉพาะ B/L ที่มีใน ENTER')
    ap.add_argument('--check-shed', action='store_true', help='แบบเดิม: ตรวจ SHED กับ --shed / กฎ SHED ของ MF')
    ap.add_argument('--skip-bl', default='', help='ไม่ตรวจ B/L ที่ขึ้นต้นด้วยคำนี้ ทั้งใน ENTER และ MF (คั่นด้วย ,) เช่น HASLS '
                    '= ไม่ตรวจต้นทาง HO CHI MINH ; HASLK00000000000 = ทั้งชุดใบหลัก + A–I')
    a = ap.parse_args(argv)
    # ผู้ใช้ 2026-11-27: "การตรวจ m/f แยกละฟอร์ม เราจะไม่ตรวจจับ SHED และหาก BL ไหนไม่มี ENTER ให้ใส่สีเหลืองช่อง
    # B/L NO. เรียงลำดับตาม m/f" → ค่าเริ่มต้น: ไม่ตรวจ SHED, แสดงทุก B/L ของ MF ตามลำดับ MF, ไม่มี ENTER = B/L เหลือง
    be.CHECK_SHED = a.check_shed
    be.MF_ORDER = True
    a.all_mf = not a.enter_only
    _s = lambda v: (lambda m: m.group(0).zfill(4) if m else '')(re.search(r'\d{3,4}', v or ''))
    if a.check_shed:
        be.EXPECTED_SHED = _s(a.shed)
        if _s(a.shed_lcl) or _s(a.shed_other):
            use_shed_by_status(None, _s(a.shed_lcl), _s(a.shed_other))
    elif a.shed or a.shed_lcl or a.shed_other:
        print('(ไม่ตรวจ SHED แล้ว — ช่อง SHED แสดงค่าใน MF เฉย ๆ ; ใช้ --check-shed ถ้าต้องการตรวจแบบเดิม)')

    dirs = [os.path.join(a.indir, 'input'), a.indir]
    # หลายไฟล์ (2026-11-30 SAWASDEE INCHEON 2613S: MF-CFS_FORWARDER.xls + MF_CY.xls, ENTER 2 ไฟล์) — MF ทุกไฟล์รวมกัน
    # (เรียงตามชื่อไฟล์ ลำดับ B/L ในแต่ละไฟล์คงเดิม) ; ENTER ทุกไฟล์ต่อกันเป็นชุดเดียว
    indir = next((d for d in dirs if glob.glob(os.path.join(d, '*.pdf')) or glob.glob(os.path.join(d, '*.xls*'))), dirs[0])
    mfs = [p for p in (a.manifest or '').split('|') if p] or \
        sorted(glob.glob(os.path.join(indir, '*.xls')) + glob.glob(os.path.join(indir, '*.xlsx')))
    # (เว็บส่งทุกไฟล์ .xls/.xlsx มาเป็น --manifest — แยก ENTER Excel ออกจากรายการนั้นด้วย)
    xl_ents = [p for p in dict.fromkeys(mfs + sorted(glob.glob(os.path.join(indir, '*.xlsx')))) if is_xlsx_attached(p)]
    mfs = [p for p in mfs if p not in xl_ents]
    reps = [p for p in mfs if is_edi_report(p)]  # รายงานผลตรวจที่ใส่ปนมา → ไม่ใช้เป็น MF
    mfs = [p for p in mfs if p not in reps]
    for p in reps:
        print(f'ไม่ใช้ไฟล์ {os.path.basename(p)} — เป็นรายงานผลตรวจ EDI ไม่ใช่ MANIFEST')
    pdfs = sorted(glob.glob(os.path.join(indir, '*.pdf')))
    if not mfs:                                  # MF แบบ PDF (ชื่อขึ้นต้น MF / MANIFEST)
        mfs = [p for p in pdfs if re.match(r'(MF|MANIFEST)', os.path.basename(p), re.I)]
    ents = [p for p in (a.enter or '').split('|') if p]
    xl_ents += [p for p in ents if is_xlsx_attached(p) and os.path.abspath(p) not in map(os.path.abspath, xl_ents)]  # ENTER Excel ใน --enter
    ents = [p for p in ents if p not in xl_ents and not p.lower().endswith('.xlsx')] or [p for p in pdfs if p not in mfs]
    if not mfs and reps:
        sys.exit(f'!! ไม่พบไฟล์ MANIFEST — {os.path.basename(reps[0])} เป็นรายงานผลตรวจ EDI ไม่ใช่ MF ; ใส่ไฟล์ MF (.xls / .xlsx) ของเรือ')
    if not mfs or not ents:
        sys.exit('!! ไม่พบไฟล์ MANIFEST (.xls) หรือ ENTER (.pdf) — วางไว้ใน input/ หรือระบุ --manifest/--enter')
    manifest, enter = mfs[0], ents[0]
    enter_map = []
    if len(ents) > 1:                            # ต่อ ENTER หลายไฟล์ → ไฟล์ชั่วคราว (เลขหน้าในรายงาน = หน้าของชุดที่ต่อแล้ว)
        merged, start = pymupdf.open(), 1
        for p in ents:
            d = pymupdf.open(p)
            enter_map.append((os.path.basename(p), start, start + len(d) - 1))
            start += len(d)
            merged.insert_pdf(d)
        fd, enter = tempfile.mkstemp(suffix='.pdf')
        os.close(fd)
        merged.save(enter)
    outdir = a.outdir or os.path.join(a.indir, 'output')
    os.makedirs(outdir, exist_ok=True)
    outpath = os.path.join(outdir, a.name)
    if os.path.exists(outpath):
        sys.exit(f'!! มีไฟล์ {outpath} อยู่แล้ว — ไม่เขียนทับ ใช้ --name ชื่อใหม่')
    print('MANIFEST : ' + ' + '.join(mfs))
    print('ENTER    : ' + (' + '.join(f'{n} (หน้า {s}-{e})' for n, s, e in enter_map) if enter_map else enter))

    MAN, vessel, man_declared, bl_re = be.parse_manifest(manifest)
    if not MAN and len(mfs) == 1:
        sys.exit(f'!! ไม่พบ B/L ในไฟล์ {os.path.basename(manifest)} — ไฟล์นี้ไม่ใช่ CARGO MANIFEST ; ตรวจว่าใส่ไฟล์ MF ถูกไฟล์')
    for extra_mf in mfs[1:]:
        M2, v2, d2, re2 = be.parse_manifest(extra_mf)
        for k, v in M2.items():
            MAN.setdefault(k, v)
        vessel = vessel or v2
        if man_declared and d2:
            man_declared = {k: (man_declared.get(k) or 0) + (d2.get(k) or 0) for k in set(man_declared) | set(d2)}
        if re2 is not None and bl_re is not None and re2.pattern != bl_re.pattern:
            bl_re = re.compile(f'(?:{bl_re.pattern})|(?:{re2.pattern})')
    if mf_without_rule_lines(MAN):
        print('⚠️  MF ฉบับนี้ไม่มีบรรทัด 1) SHED NO. / 2) ประเทศปลายทาง / 3) CARGO MOVEMENT — 3 ช่องนี้เป็นสีส้ม '
              '"ไม่มีใน MF ฉบับนี้" ต้องตรวจในระบบ (ใช้ MF ฉบับที่มีคอลัมน์นี้จะตรวจได้ครบ)')
    ENT, info = parse_enter_bundle(enter, bl_re, MAN)       # dict: ใช้เป็นรายการ B/L และใช้จับคู่จดหมายที่ไม่มีเลข B/L
    for xp in xl_ents:
        XR = parse_xlsx_attached(xp)
        for bl, r in XR.items():
            old = ENT.get(bl) or {}
            for k in ('status_raw', 'transit_raw', 'dg', 'reefer'):
                r[k] = r[k] or old.get(k, '')
            r['xlsx_pages'] = old.get('pages') or []
            ENT[bl] = r
        info['ocr'] = [(p_, b_) for p_, b_ in (info.get('ocr') or []) if b_ not in XR]
        print(f'ENTER Excel: {os.path.basename(xp)} — {len(XR)} B/L (ใช้แทนค่าที่ OCR จากหน้าสแกน): {", ".join(XR)}')
    # ผู้ใช้ 2026-12-17 (SAWASDEE VEGA 2615S): "HO CHI MINH ไม่ต้องตรวจ" — ENTER รวมทั้งลำ แต่ MF มีแค่ต้นทาง BUSAN
    skip = tuple(x.strip().upper() for x in a.skip_bl.split(',') if x.strip())
    # ผู้ใช้ 2026-12-17 (SWVG): "HASLK00000000000 ไม่ต้องตรวจ" — ชุดนั้น (ใบหลัก + A–I) ตรวจเองด้วยเว็บ edi-Quality
    # → ตัดออกทั้งจาก ENTER และ MF (ไม่ขึ้นในรายงานเลย) ; อ่าน ENTER ด้วย MF เต็มก่อน เพื่อให้หน้าสแกนจับคู่ B/L ได้ถูก
    if skip:
        gone = [b for b in list(ENT) + list(MAN) if b.upper().startswith(skip)]
        gone = list(dict.fromkeys(gone))
        for b in gone:
            ENT.pop(b, None)
            MAN.pop(b, None)
        if gone:
            print(f'ไม่ตรวจ B/L ที่ขึ้นต้น {", ".join(skip)} ตามที่สั่ง ({len(gone)}): {", ".join(gone)}')
    typos = pair_bl_typos(MAN, ENT)
    other_vsl = note_other_vessel(MAN, ENT, vessel)

    # MANIFEST พิมพ์จำนวน/ชนิดหีบห่อซ้ำในวงเล็บต้น DESCRIPTION ('(5 WOODEN CASE) ...') — เหมือน build_edi.main()
    _n = lambda s: re.sub(r'[^A-Z0-9]', '', str(s).upper())
    for bl, e in ENT.items():
        mm = re.match(r'^(\([^()]*\))\s*', (MAN.get(bl) or {}).get('desc') or '')
        if mm and e.get('pkgs') and _n(mm.group(1)) == _n(f"{e['pkgs']}{e.get('pkgtype', '')}") \
                and not (e.get('desc') or '').startswith('('):
            e['desc'] = f"{mm.group(1)} {e.get('desc') or ''}".strip()

    apply_bundle_rules(MAN, ENT)
    # กฎผู้ใช้: ลงผลเฉพาะ B/L ที่มีใน ENTER (MF ทั้งลำมี B/L อื่นไม่ต้องลงผล) — B/L ที่มีใน ENTER แต่ไม่มีใน MF
    # ยังขึ้นแถววิกฤตเหมือนเดิม ; GRAND TOTAL ของ MF ทั้งลำจึงไม่ใช้เทียบ ; --all-mf = แสดงทุก B/L ของ MF แบบเดิม
    mf_skipped = []
    if not a.all_mf:
        mf_skipped = [b for b in MAN if b not in ENT]
        MAN = {b: m for b, m in MAN.items() if b in ENT}
        man_declared = None
    stats = be.build_report(MAN, ENT, vessel, man_declared, {}, outpath)
    annotate_report(outpath, MAN, ENT, info)

    kinds = info['kinds']
    print('=' * 70)
    print('ชนิดหน้า ENTER:', ', '.join(f'{k}×{kinds.count(k)}' for k in dict.fromkeys(kinds)))
    if info.get('ocr'):
        print('หน้าภาพสแกนที่อ่านด้วย OCR (สีส้ม ตรวจด้วยตา):', ', '.join(f'{p} = {b}' for p, b in info['ocr']))
    if info.get('ocr_copy'):
        print('หน้าสแกนที่เป็นสำเนาของ B/L ที่อ่านจากข้อความแล้ว:', ', '.join(f'{p} = {b}' for p, b in info['ocr_copy']))
    if 'BLANK' in kinds:
        print('หน้าว่าง (ข้าม):', ', '.join(str(i + 1) for i, k in enumerate(kinds) if k == 'BLANK'))
    if info['scans']:
        print('หน้าภาพสแกน (อ่านอัตโนมัติไม่ได้):', ', '.join(str(s['page']) for s in info['scans']))
    print(f'บันทึกแล้ว: {outpath}')
    print(f'B/L ทั้งหมด {stats["bl"]} | จุดต้องตรวจ {stats["issue_rows"]} แถว | STATUS ไม่ตรง {stats["st_bad"]} | '
          f'DG {stats["dg"]} | REEFER {stats["reefer"]} | TRANSIT {stats["transit"]}')
    print(f'SHED NO. ไม่ตรง {stats["shed_bad"]} | '  + f'ประเทศปลายทาง ไม่ตรง {stats["dest_bad"]} | '
          f'CARGO MOVEMENT ไม่ตรง {stats["mv_bad"]} | TAX ID ไม่ตรง NOTIFY {stats["tax_bad"]}')
    for good, bad in typos:
        print(f'⚠️  เลข B/L ใน ENTER พิมพ์ผิด: {bad} → น่าจะเป็น {good} (เทียบค่ากับ {good} แล้ว)')
    missing = [b for b in MAN if b not in ENT]
    if missing:
        print(f'⚠️  B/L ของ MF ที่ไม่มี ENTER ({len(missing)}, ช่อง B/L สีเหลือง): {", ".join(missing)}')
    if mf_skipped:
        print(f'(ไม่ลงผล {len(mf_skipped)} B/L ของ MF ที่ไม่มีใน ENTER — ใช้ --all-mf ถ้าต้องการเห็นทั้งหมด)')
        if info['scans']:
            print(f'⚠️  มีหน้า ENTER ที่อ่านไม่ได้ (หน้า {", ".join(str(s["page"]) for s in info["scans"])}) — '
                  f'B/L ในหน้านั้นอาจอยู่ในกลุ่มที่ไม่ลงผล ตรวจด้วยตา')
    extra =[b for b in ENT if b not in MAN]
    if extra:
        print(f'⚠️  B/L ที่มีใน ENTER แต่ไม่มีใน MANIFEST ({len(extra)}): {", ".join(extra)}')
    if other_vsl:
        print(f'⚠️  ในกลุ่มนี้เป็นคนละลำเรือกับ MF {len(other_vsl)} B/L: ' + ', '.join(f'{b} ({v})' for b, v in other_vsl.items()))
    # CONSIGNEE/MARKS/DESC ที่ MF มี '?' แต่ ENTER ไม่มี (annotate_report) — เพิ่มในรายการสรุปด้วย
    _ql = {'cons': 'CONSIGNEE', 'marks': 'MARKS', 'desc': 'DESC'}
    for bl, e in ENT.items():
        if not e.get('qmark'):
            continue
        add = [_ql[k] for k in e['qmark']]
        i = next((j for j, x in enumerate(stats['crit']) if str(x).startswith(bl + ':')), None)
        if i is None:
            stats['crit'].append(f"{bl}: ไม่ตรง {', '.join(add)} (MF มีเครื่องหมาย ?)")
        else:
            stats['crit'][i] = re.sub(r': ไม่ตรง ', ': ไม่ตรง ' + ', '.join(add) + ', ', stats['crit'][i], count=1) + ' (MF มีเครื่องหมาย ?)'
    if stats['crit']:
        print('\nจุดที่ต้องตรวจสอบ:')
        for x in stats['crit']:
            print('  -', x)
    print('=' * 70)


if __name__ == '__main__':
    main()
