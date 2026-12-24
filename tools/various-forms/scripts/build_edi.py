#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_edi.py — เทียบ MANIFEST (สายเรือ) กับ ENTER (เอกสารลูกค้า) แล้วสร้าง EDI.xlsx
ก่อนจัดทำใบขนสินค้าขาเข้า (Thailand ocean import).

ใช้งาน:
    python build_edi.py --manifest MANIFEST.xls --enter ENTER.pdf --outdir .
    python build_edi.py                                   # หาไฟล์ .xls/.xlsx และ .pdf ในโฟลเดอร์
                                                            # input/ (หรือโฟลเดอร์ปัจจุบัน) อัตโนมัติ

รูปแบบไฟล์ที่รองรับ (ดู references/format-notes.md ในสกิลนี้สำหรับรายละเอียด):
  MANIFEST.xls  — รายงานอิสระ (free-form) 1 บล็อกต่อ 1 B/L ย่อย
                  col0=B/L (แถวหัว) / "S :" "C :" "N :" | col5-6=marks+container (เดาอัตโนมัติจาก
                  แพทเทิร์นเลขตู้ "1. XXXX000000" ด้วย detect_marks_col() — บางไฟล์เลื่อนไป 1 ช่องเพราะ
                  ขอบเขต merge เซลล์หัวตารางไม่ตรงกับคอลัมน์ข้อมูลจริง)
                  col10=จำนวนหีบห่อ+STATUS+รายละเอียดสินค้า(+DG/REEFER/TRANSIT ถ้ามี)
                  col16=น้ำหนัก(แถวหัว)/ปริมาตร(MTQ)
                  ปรับเลขคอลัมน์ในฟังก์ชัน parse_manifest() ถ้าพบว่าไฟล์คาร์เรียร์อื่นเรียงคอลัมน์ต่างไป
  ENTER.pdf     — เอกสารยืนยัน/แก้ไขจากลูกค้า 1 บล็อกต่อ 1 B/L (MARK&NO. / NO. OF PKGS /
                  DESCRIPTION OF GOODS / CNTR : / B/L NO. : / ชื่อผู้รับ) — อาจมีข้อความ
                  สีแดงที่พิมพ์เพิ่ม (FreeText annotation) เหนือแต่ละบล็อก เช่น STATUS ที่แก้ไข,
                  INTRANSIT/TRANSHIPMENT, DG CLASS/UN, REEFER TEMP — ดึงอัตโนมัติตามตำแหน่ง y
                  ในหน้า (ครึ่งบนของหน้า = บล็อกแรก, ครึ่งล่าง = บล็อกที่สอง)

จุดที่ตรวจ: CONSIGNEE, CONTAINER NO., STATUS (CY/LCL/LCL-CFS), TOTAL PACKAGE, PACKAGING
(ชนิดบรรจุภัณฑ์), GROSS WEIGHT, MEASUREMENT, MARKS, DESCRIPTION, REEFER TEMP, DG (CLASS/UN),
TRANSIT/TRANSHIPMENT, และยอดรวมทั้งฉบับเทียบกับยอดที่เอกสารต้นฉบับระบุเอง.

ต้องมี: openpyxl, xlrd>=2.0, pymupdf
"""
from __future__ import annotations
import argparse, glob, os, re, sys
from collections import Counter

import xlrd, pymupdf, openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ENTER บางไฟล์ (เช่น THE M CORP 'INBOUND CARGO MANIFEST') ใช้อักขระควบคุม (\x04/\x05/\x07/\x08) แทนช่องว่าง
# ระหว่างคำ — anchor ทุกตัว (CONSIGNEE / CNTR NO: / D/O No.) จะไม่ตรง และ openpyxl จะ error
# IllegalCharacterError ตอนเขียนชีต — แปลงเป็นช่องว่างครั้งเดียวที่ต้นทาง (ทุกจุดที่อ่านข้อความจาก PDF)
_CTRL_RE = re.compile(r'[\x00-\x08\x0b-\x1f\x7f]')
_orig_get_text = pymupdf.Page.get_text


def _clean_get_text(self, *a, **k):
    r = _orig_get_text(self, *a, **k)
    if isinstance(r, str):
        return _CTRL_RE.sub(' ', r)
    if isinstance(r, dict):
        for b in r.get('blocks', []):
            for l in b.get('lines', []):
                for sp in l.get('spans', []):
                    sp['text'] = _CTRL_RE.sub(' ', sp.get('text', ''))
    return r


pymupdf.Page.get_text = _clean_get_text

# ═══════════════════════════ regex / ตัวช่วยที่ใช้ร่วมกัน ═══════════════════════════
CONT_RE    = re.compile(r'[A-Z]{4}\d{6,7}')                      # เลขตู้ ISO 6346
TRANSIT_RE = re.compile(r'IN[\s-]?TRANSIT|TRANS[\s-]?S?HIP(?:MENT)?|TRANSIT\s*PORT', re.I)
# [bundle-enter-check] 2026-11-27: MF 'CLASS: 9, UN: 3077HS CODE' (มี ':' และ HS ติดท้าย) ก็เป็น DG
# [bundle-enter-check] MF พิมพ์ติดกัน 'H1234UN 3077' (KMGY 2026-12-11) — UN หลังตัวเลขก็นับ
# [bundle-enter-check] MF 'UN NO: 1234CLASS 8' (CLASS ติดเลข UN, มี 'NO:') ก็เป็น DG (SWVG VN 2026-12-18)
DG_RE      = re.compile(r'(?:\b|(?<=\d))CLASS+\s*(?:NO\.?\s*)?:?\s*[0-9]|(?:\b|(?<=\d))UN\s*(?:NO\.?\s*)?[-: ]?\s*\d{4}(?!\d)', re.I)


def find_dg(*txts):
    for t in txts:
        if t and DG_RE.search(t):
            # [bundle-enter-check] 'UN NO/CLASS:1993/3' = UN 1993 CLASS 3 (WIDE LOGISTICS, SWVG 2026-12-17 หน้า 18)
            # — เดิมอ่าน CLASS เป็น '1' (ตัวแรกของ 1993) และหาเลข UN ไม่เจอ
            uc = re.search(r'UN\s*NO\.?\s*/\s*CLASS\s*:?\s*(\d{4})\s*/\s*([0-9](?:\.[0-9])?)', t, re.I)
            if uc:
                return f'CLASS {uc.group(2)} UN {uc.group(1)}'
            # [bundle-enter-check] ผู้ใช้ 2026-12-17 (SWVG 1101258 'CLASSS 3 / UN 1234'): ต้องเป็น CLASS เท่านั้น —
            # สะกดผิด (CLASSS) เก็บคำที่พิมพ์ไว้ตามจริง แล้ว build_report เตือนในช่อง DG
            bad = re.search(r'\bCLAS{3,}\s*:?\s*([0-9](?:\.[0-9])?)', t, re.I)
            if bad:
                un = re.search(r'UN\s*(?:NO\.?\s*)?[-: ]?\s*(\d{4})(?!\d)', t, re.I)
                return ' '.join(x for x in (re.sub(r'\s*:?\s*$', '', bad.group(0).upper().split(bad.group(1))[0]) + ' ' + bad.group(1),
                                            (f'UN {un.group(1)}' if un else '')) if x)
            # [bundle-enter-check] 'CLASS NO.:6.1' (job-06 MF) = CLASS 6.1
            cl = re.search(r'CLASS\s*(?:NO\.?\s*)?:?\s*([0-9](?:\.[0-9])?)', t, re.I) \
                or re.search(r'\bCL\.?\s?([0-9](?:\.[0-9])?)\b', t, re.I)   # [bundle-enter-check] CL9 = CLASS 9 (2026-11-27)
            # [bundle-enter-check] 'UN NO. 3082' / 'UN NO.: 2922' = เลข UN (ผู้ใช้ยืนยัน 2026-12-04 KMBK หน้า 34)
            un = re.search(r'UN\s*(?:NO\.?\s*)?[-: ]?\s*(\d{4})(?!\d)', t, re.I) or re.search(r'UN\s*[- ]?\s*(\d{3,4})', t, re.I)
            return ' '.join(x for x in ((f'CLASS {cl.group(1)}' if cl else ''),
                                        (f'UN {un.group(1)}' if un else '')) if x) or t.strip()
    return ''


def find_temp(*txts):
    for t in txts:
        if not t:
            continue
        if re.search(r'REEFER|TEMP|อุณหภูมิ', t, re.I):
            # [bundle-enter-check] MF พิมพ์ติดกัน 'TEMP: +2CVENT: 25 CBM/H' — ยอม C ที่ตามด้วย VENT
            m = re.search(r"(-?\d{1,2}(?:\.\d)?)\s*['°]?\s*(?:deg\.?)?\s*C(?:\b|(?=VENT))", t, re.I)
            return (m.group(1).lstrip('+') + '°C') if m else re.sub(r'\s+', ' ', t).strip()
    return ''


def extract_transit_phrase(txt):
    """ดึงเฉพาะใจความสำคัญ 'INTRANSIT TO <ปลายทาง>' / 'TRANSHIPMENT TO <ปลายทาง>' ออกจากประโยคเต็ม —
       บางเอกสารเขียนยาว เช่น 'IN TRANSIT CARGO FROM HOCHIMINH PORT, VIETNAM VIA LAEM CHABANG PORT
       BY SEA TO MYWADDY, MYANMAR BY TRUCK' ซึ่งมีรายละเอียดเส้นทางที่ไม่จำเป็นต้องขึ้นจอ ตัดเหลือแค่
       คำสำคัญ + ปลายทางจริง (คำ TO ตัวสุดท้ายก่อนเจอ VIA/BY/FROM หรือจบประโยค)."""
    if not txt:
        return ''
    txt = re.sub(r'\bLAO\s*P\.?\s*D\.?\s*R\.?', 'LAO PDR', txt, flags=re.I)   # จุดใน P.D.R. ไม่ใช่จบประโยค
    # TRANSHIPMENT มาก่อนเสมอถ้ามีทั้งสองคำ (เช่น "SHIP'S SPARE PART IN TRANSIT FOR M/V ... TRANSSHIPMENT
    # CARGO FROM BUSAN TO RABAUL") — ตรงกับกฎ CARGO MOVEMENT (3-TRANSHIPMENT) ที่ให้ TRANSHIPMENT ชนะ
    m = re.search(r'TRANS[\s-]?S?HIP(?:MENT)?', txt, re.I) or re.search(r'IN\s*TRANSIT', txt, re.I)
    if not m:
        return re.sub(r'\s+', ' ', txt).strip()
    kw = 'INTRANSIT' if 'TRANSIT' in m.group(0).upper().replace(' ', '') else 'TRANSHIPMENT'
    rest = txt[m.end():]
    tos = list(re.finditer(r'\bTO\s+([A-Za-z][A-Za-z,.\s]*?)(?=\s+(?:VIA|BY|FROM)\b|["\.\-]|$)', rest, re.I))
    if tos:
        dest = re.sub(r'\s+', ' ', tos[-1].group(1)).strip(' ,.')
        return f'{kw} TO {dest}'
    return kw


# ═══════════════════ 4 กฎเพิ่มเติม: SHED NO. / ประเทศปลายทาง / CARGO MOVEMENT / TAX ID ═══════════════════
# ทั้ง 4 ค่านี้พิมพ์อยู่คอลัมน์เดียวกัน (col 15 ของ MANIFEST.xls) เป็น 4 บรรทัดต่อ B/L block เรียงกัน:
#   "1) SHED NO. 0141" / "2) ประเทศปลายทาง (TH)" / "3) CARGO MOVEMENT (7-TRANSIT)" / "4) TAX ID: (ชื่อ)"
# ดู parse_manifest() ที่ดึงเก็บเป็น rec['shed_no']/rec['dest_code_raw']/rec['movement_raw']/rec['tax_id_raw']
DEST_CODE = {'LAOS': 'LA', 'LAO PDR': 'LA', 'LAO': 'LA', 'MYANMAR': 'MM', 'CHINA': 'CN',
             'MALAYSIA': 'MY', 'PHILIPPINES': 'PH', 'CAMBODIA': 'KH',
             'MARSHALL ISLAND': 'MH', 'MARSHALL ISLANDS': 'MH', 'INDIA': 'IN'}
LAOS_NAMES = ('LAOS', 'LAO PDR', 'LAO')


def find_dest_country(txt):
    """หาชื่อประเทศปลายทาง (ตามคีย์ของ DEST_CODE) จากประโยค transit/transhipment ของ MANIFEST —
       คืนสตริงว่างถ้าไม่มีข้อความ transit หรือไม่เจอชื่อประเทศที่รู้จัก."""
    if not txt:
        return ''
    u = txt.upper()
    for name in sorted(DEST_CODE, key=len, reverse=True):   # ชื่อยาวก่อน กัน 'LAO' บังตัว 'LAO PDR'
        if name in u:
            return name
    return ''


# SHED NO. ที่ผู้ใช้แจ้งมาตอนสั่งตรวจ (--shed เช่น 0141) — ถ้ามีค่า ทุก B/L ต้องตรงกับเลขนี้ ยกเว้น LAOS
# ที่ยังใช้กฎเดิม (0124 เมื่อ DISCHARGE BANGKOK). ถ้าไม่แจ้ง ใช้กฎ 7 หมวดเดิมทั้งหมด
EXPECTED_SHED = ''
# [bundle-enter-check] ผู้ใช้ 2026-11-27: ENTER ชุดรวม (แยกละฟอร์ม) ไม่ตรวจ SHED — ช่อง SHED แสดงค่าใน MF เฉย ๆ
CHECK_SHED = True
# [bundle-enter-check] เรียงแถวตามลำดับใน MF (B/L แตก …A/…B ต่อท้าย B/L หลักเสมอ) และ B/L ที่ไม่มี ENTER
# ใส่สีเหลืองเฉพาะช่อง B/L NO. ; ยอดรวม MF ในแถว TOTAL ไม่รวม B/L ที่ไม่มี ENTER
MF_ORDER = False


def check_shed(port_discharge, has_dg, has_used_engine, dest_country, shed_raw):
    """กฎ 1) SHED NO. — คืน (ok, expected, label). ok: None=ไม่มีเงื่อนไขต้องตรวจ (ไม่ใช่ 7 หมวดนี้),
       True/False=ตรง/ไม่ตรง. เฉพาะ 7 หมวดนี้เท่านั้นที่มีเลข SHED บังคับ นอกเหนือจากนี้ไม่ตรวจ.
       ถ้ามี EXPECTED_SHED (ผู้ใช้แจ้ง) ทุก B/L ที่ไม่ใช่ LAOS ต้องตรงกับเลขนั้นแทน."""
    pd = (port_discharge or '').upper()
    m = re.search(r'\d{3,4}', shed_raw or '')
    actual = m.group(0).zfill(4) if m else ''
    expected, label = '', ''
    if EXPECTED_SHED and dest_country not in LAOS_NAMES:
        return (actual == EXPECTED_SHED), EXPECTED_SHED, 'SHED ที่แจ้ง'
    if 'THLKR' in pd:
        expected, label = '0332', 'THLKR'
    elif 'BMT' in pd:
        expected, label = '0110', 'BMT'
    elif 'SCT' in pd:
        expected, label = '0302', 'SCT'
    elif 'UNITHAI' in pd:
        expected, label = '0113', 'UNITHAI'
    elif 'LAEM CHABANG' in pd and has_dg:
        expected, label = '2826', 'DG ที่ DISCHARGE LAEM CHABANG'
    elif 'BANGKOK' in pd and dest_country in LAOS_NAMES:
        expected, label = '0124', 'LAOS ที่ DISCHARGE BANGKOK'
    elif 'BANGKOK' in pd and has_used_engine:
        expected, label = '0126', 'USED ENGINE ที่ DISCHARGE BANGKOK'
    if not expected:
        return None, '', ''
    return (actual == expected), expected, label


def check_dest_code(transit_text, dest_code_raw):
    """กฎ 2) ประเทศปลายทาง (XX) กรณี TRANSIT/TRANSSHIPMENT — คืน (ok, expected_code, actual_code).
       ok=None ถ้าไม่มีข้อความ transit หรือประเทศปลายทางไม่อยู่ใน DEST_CODE (ไม่รู้ค่าที่ถูกต้อง ไม่ตัดสิน)."""
    country = find_dest_country(transit_text)
    if not country:
        return None, '', ''
    expected = DEST_CODE.get(country, '')
    if not expected:
        return None, '', ''
    m = re.search(r'\(([A-Za-z]{2})\)', dest_code_raw or '')
    actual = m.group(1).upper() if m else ''
    return (actual == expected), expected, actual


TRANSHIP_RE = re.compile(r'TRANS[\s-]?S?HIP', re.I)


def check_movement(transit_text, dest_country, movement_manifest_raw, movement_enter_raw, enter_transit_text=''):
    """กฎ 3) CARGO MOVEMENT — คืน (ok, expected_display, actual_code).
       ok=None: ไม่มี transit เลย (STATUS อื่น เช่น O-OTHER/5-CONSOLIDATE ถือว่าถูกต้องเสมอ ไม่ตรวจ).
       ok='review': ไปลาว แต่ไม่พบค่า CARGO MOVEMENT ใน ENTER ให้เทียบ — ต้องให้คนตรวจสอบเอง (ส้ม).
       TRANSHIPMENT (พบใน MANIFEST หรือ ENTER ก็ตาม): ต้องเป็น '3-TRANSHIPMENT' เสมอ ทุกปลายทาง รวมลาว.
       INTRANSIT ไม่ใช่ลาว: ต้องเป็น '7-TRANSIT' เสมอ. ไปลาว: ต้องตรงกับที่ ENTER ระบุ (7 หรือ L) เท่านั้น."""
    mv = (movement_manifest_raw or '').strip().upper()
    if TRANSHIP_RE.search(transit_text or '') or TRANSHIP_RE.search(enter_transit_text or ''):
        return mv.startswith('3'), '3-TRANSHIPMENT', mv
    if not transit_text:
        return None, '', ''
    if dest_country in LAOS_NAMES:
        exp = (movement_enter_raw or '').strip().upper()
        if not exp:
            return 'review', '', mv
        ok = (exp == '7' and mv.startswith('7')) or (exp.startswith('L') and mv.startswith('L'))
        return ok, f'ตาม ENTER = {exp}', mv
    ok = mv.startswith('7')
    return ok, '7-TRANSIT', mv


def check_taxid(tax_id_raw, notify_name, enter_notify=None):
    """กฎ 4) TAX ID: (ชื่อ) ต้องตรงกับ N:/NOTIFY PARTY — คืน (ok, tax_id_name, notify_name).
       ok=None ถ้าช่อง TAX ID ว่างเปล่า (ไม่มีชื่อให้เทียบเลย, พบบ่อยในไฟล์จริงว่าง '()').
       ปกติ CNEE./NOTIFY ต้องเหมือนกัน (เทียบกับ N:/NOTIFY PARTY ของ MANIFEST เองเท่านั้น) ยกเว้น B/L ที่
       เป็น TRANSIT/TRANSHIPMENT — กรณีนั้น NOTIFY ที่ถูกต้องอาจเป็นผู้รับช่วงขนส่งที่ ENTER ระบุแยกไว้เอง
       (ไม่ใช่ N: ของ MANIFEST) จึงรับ enter_notify มาเทียบเพิ่มด้วย (ผู้เรียกส่งมาเฉพาะตอนมี transit
       เท่านั้น — ดู compute_extra_checks())."""
    m = re.search(r'\(([^)]*)\)', tax_id_raw or '')
    name = (m.group(1) if m else '').strip()
    if not name:
        return None, '', notify_name or ''
    a, b = norm_co(name), norm_co(notify_name or '')
    ok = bool(a and b and comatch(a, b))
    if not ok and enter_notify:
        c = norm_co(enter_notify)
        if a and c and comatch(a, c):
            ok = True
    return ok, name, notify_name or ''


def compute_extra_checks(m, e):
    """เรียก check_shed/check_dest_code/check_movement/check_taxid ให้ครบ 4 ข้อในทีเดียว แปลงผลเป็นข้อความ
       สำหรับใส่เซลล์รายงาน — คืน dict คีย์ shed/dest/mv/tax แต่ละอันเป็น {'ok':…, 'text':…, 'note':…}.
       ok: None=ไม่มีเงื่อนไขต้องตรวจ (โชว์ '-' ไม่ไฮไลต์) ; 'review'=ต้องเทียบ ENTER ด้วยคน (ส้ม, เฉพาะ
       MOVEMENT กรณีไปลาว) ; True/False=ตรง/ไม่ตรง (note=None เมื่อ True)."""
    desc_u = (m['desc'] or '').upper()
    has_used_engine = 'USED ENGINE' in desc_u
    dest_country = find_dest_country(m['transit'])
    out = {}

    ok, exp, lbl = check_shed(m.get('port_discharge', ''), bool(m['dg']), has_used_engine, dest_country,
                               m.get('shed_no', ''))
    raw = m.get('shed_no') or ''
    if not CHECK_SHED:
        # ผู้ใช้ 2026-11-27: ENTER ชุดรวมไม่ตรวจ SHED ทั่วไป ; ผู้ใช้ 2026-12-03 ตรวจเฉพาะ 6 กรณีนี้ (นอกนั้นเว้นว่าง):
        #   THLKR 0332 / BMT 0110 / SCT 0302 / DG ที่ DISCHARGE LAEM CHABANG 2826 (MF มี CLASS/UN) /
        #   LAOS 0124 และ USED ENGINE 0126 เฉพาะ DISCHARGE BANGKOK  (UNITHAI 0113 ไม่ตรวจ)
        pd = (m.get('port_discharge') or '').upper()
        mm_ = re.search(r'\d{3,4}', raw)
        act = mm_.group(0).zfill(4) if mm_ else ''
        exp2, lbl2 = '', ''
        if 'THLKR' in pd:
            exp2, lbl2 = '0332', 'THLKR'
        elif 'BMT' in pd:
            exp2, lbl2 = '0110', 'BMT'
        elif 'SCT' in pd:
            exp2, lbl2 = '0302', 'SCT'
        elif 'LAEM CHABANG' in pd and re.search(r'CLASS|UN\s*\d', m.get('dg') or '', re.I):
            exp2, lbl2 = '2826', 'DG LAEM CHABANG'
        elif 'BANGKOK' in pd and dest_country in LAOS_NAMES:
            exp2, lbl2 = '0124', 'LAOS ที่ DISCHARGE BANGKOK'
        elif 'BANGKOK' in pd and has_used_engine:
            exp2, lbl2 = '0126', 'USED ENGINE ที่ DISCHARGE BANGKOK'
        if exp2:
            ok = act == exp2
            out['shed'] = {'ok': ok, 'text': '-' if ok else (raw.strip() or '(ว่าง)') + f'  (ต้องเป็น {exp2} — {lbl2})',
                           'note': None if ok else f"SHED NO. ไม่ตรง — {lbl2} ต้องเป็น {exp2} "
                                                   f"(MANIFEST: {raw.strip() or '(ว่าง)'})"}
        else:
            out['shed'] = {'ok': None, 'text': '', 'note': None}
    elif ok is None:
        out['shed'] = {'ok': None, 'text': '-', 'note': None}
    elif ok and lbl == 'SHED ที่แจ้ง':
        out['shed'] = {'ok': True, 'text': '-', 'note': None}   # ตรงกับที่แจ้ง → '-'
    else:
        txt = raw + ('' if ok else f'  (ต้องเป็น {exp})' if lbl == 'SHED ที่แจ้ง'
                     else f'  (ต้องเป็น {exp} — {lbl})')
        note = None if ok else f"SHED NO. ไม่ตรง — {lbl} ต้องเป็น {exp} (MANIFEST: {raw or '(ว่าง)'})"
        out['shed'] = {'ok': ok, 'text': txt, 'note': note}

    ok, exp, act = check_dest_code(m['transit'], m.get('dest_code_raw', ''))
    no_rule = m.get('no_rule_lines')   # MANIFEST แบบ PDF ไม่พิมพ์บรรทัด 1)-4) เลย — ว่าง ≠ ผิด ต้องดูในระบบเอง
    if ok is None:
        out['dest'] = {'ok': None, 'text': '-', 'note': None}
    elif not ok and no_rule and not act:
        out['dest'] = {'ok': 'review', 'text': f'ไม่มีใน MANIFEST PDF  (ต้องเป็น ({exp}) — {dest_country})',
                       'note': f'ประเทศปลายทาง — MANIFEST PDF ไม่พิมพ์ช่องนี้ ต้องตรวจในระบบว่าเป็น ({exp})'}
    else:
        disp = f'({act})' if act else '(ว่าง)'
        txt = '-' if ok else disp + f'  (ต้องเป็น ({exp}) — {dest_country})'   # ตรง → '-' เหมือน SHED
        note = None if ok else f"ประเทศปลายทางไม่ตรง — {dest_country} ต้องเป็น ({exp}) (MANIFEST: {disp})"
        out['dest'] = {'ok': ok, 'text': txt, 'note': note}

    ok, exp, act = check_movement(m['transit'], dest_country, m.get('movement_raw', ''),
                                   (e or {}).get('movement_raw', ''), (e or {}).get('transit_raw', ''))
    raw_mv = m.get('movement_raw') or ''
    ent_mv = (e or {}).get('movement_raw', '')
    if ok is None:
        out['mv'] = {'ok': None, 'text': '-', 'note': None}
    elif not ok and no_rule and not raw_mv:
        exp_d = exp or f'ตาม ENTER = {ent_mv or "?"}'
        out['mv'] = {'ok': 'review',
                     'text': f'ไม่มีใน MANIFEST PDF  (ต้องเป็น {exp_d}' + (f' ; ENTER = {ent_mv})' if ent_mv else ')'),
                     'note': f'CARGO MOVEMENT — MANIFEST PDF ไม่พิมพ์ช่องนี้ ต้องตรวจในระบบว่าเป็น {exp_d}'}
    elif ok == 'review':
        out['mv'] = {'ok': 'review', 'text': (raw_mv or '(ว่าง)') + '  (ต้องเทียบ ENTER)',
                     'note': 'CARGO MOVEMENT ไปลาว — ไม่พบค่า CARGO MOVEMENT ใน ENTER ของ B/L นี้ ต้องตรวจสอบด้วยคน'}
    else:
        txt = '-' if ok else (raw_mv or '(ว่าง)') + f'  (ต้องเป็น {exp})'   # ตรง → '-' เหมือน SHED
        note = None if ok else f"CARGO MOVEMENT ไม่ตรง — ต้องเป็น {exp} (MANIFEST: {raw_mv or '(ว่าง)'})"
        out['mv'] = {'ok': ok, 'text': txt, 'note': note}

    # CNEE./NOTIFY ต้องเหมือนกัน (เทียบกับ N: ของ MANIFEST เองเท่านั้น) ยกเว้น B/L ที่มี TRANSIT/
    # TRANSHIPMENT — กรณีนั้นให้ตรวจตามทั้ง MANIFEST และ ENTER (NOTIFY ที่ ENTER ระบุแยกอาจเป็นผู้รับ
    # ช่วงขนส่งที่ถูกต้องกว่า ไม่ใช่ N: ของ MANIFEST เพียงอย่างเดียว)
    enter_notify = (e or {}).get('notify') if m['transit'] else None
    ok, name, notify = check_taxid(m.get('tax_id_raw', ''), m['notify'], enter_notify)
    if ok is None:
        out['tax'] = {'ok': None, 'text': '-', 'note': None}
    else:
        txt = '-' if ok else name + f'  (N:/NOTIFY = {notify or "(ว่าง)"})'   # ตรง → '-' (ผู้ใช้กำหนด 2026-10-09)
        note = None if ok else (f"TAX ID ไม่ตรงกับ N:/NOTIFY PARTY — TAX ID: {name} / N: {notify or '(ว่าง)'}"
                                 + (f" / ENTER NOTIFY: {enter_notify}" if enter_notify else ''))
        out['tax'] = {'ok': ok, 'text': txt, 'note': note}

    return out


PKG_KIND = {'CS': 'CASE', 'PX': 'PALLET', 'PL': 'PALLET', 'PLT': 'PALLET', 'CT': 'CARTON', 'CTN': 'CARTON',
            'BX': 'BOX', 'PK': 'PACKAGE', 'PKG': 'PACKAGE', 'SX': 'SET', 'DR': 'DRUM',
            'RO': 'ROLL', 'RL': 'ROLL', 'BG': 'BAG', 'BE': 'BALE', 'BL': 'BALE',
            'CR': 'CRATE', 'UN': 'UNIT', 'PC': 'PIECE'}


def canon_pkg(s):
    """ชนิดบรรจุภัณฑ์มาตรฐาน — ตัดตัวเลข/รหัสย่อ/'(s)' ออก ('5 PX (PALLET(s))' -> 'PALLET')."""
    if not s:
        return ''
    u = re.sub(r'\bPKGS?\b', 'PACKAGE', re.sub(r'\bCTNS?\b', 'CARTON', s.upper()))
    u = re.sub(r'\bPLTS?\b', 'PALLET', u)   # MAC-NELS: '2 PLTS'
    # [bundle-enter-check] MF '10 WA (INTERMEDIATE BULK CONTAINER(s))' = ENTER '10 IBCS' (เดิมได้ 'S') — 2026-11-25
    u = re.sub(r'INTERMEDIATE\s+BULK\s+CONTAINERS?', 'IBC', u)
    # [bundle-enter-check] + PAIL / TRAY / TANK (SAWASDEE MIMOSA 2611S: ENTER '240 PAILS' = MF '240 PL (PAIL(s))',
    # ENTER '4 TRAYS' = MF TRAY) — 2026-11-25
    # [bundle-enter-check] FLEXIBAG ≠ FLEXITANK (ผู้ใช้ 2026-11-27, SWDN 1002637: ENTER 1 FLEXIBAG / MF 1 FE (FLEXITANK(s)))
    for w in ('FLEXIBAG', 'FLEXITANK'):
        if re.sub(r'[\s-]', '', u).find(w) >= 0:
            return w
    for w in ('WOODEN CASE', 'PALLET', 'CARTON', 'PACKAGE', 'CASE', 'BOX', 'SET', 'DRUM',
              'ROLL', 'BAG', 'BALE', 'CRATE', 'UNIT', 'PIECE', 'SKID', 'BUNDLE', 'PAIL', 'TRAY', 'TANK', 'IBC'):
        if w in u:
            return w   # WOODEN CASE ≠ CASE — ผู้ใช้ยืนยัน 2026-11-06 (933329J: ENTER 2 WOODEN CASES / M/F CASE)
    if re.search(r'\bCANS?\b', u):       # '100 CA (CAN, RECTANGULAR(s))' = 'TIN CANS' (เดิมได้ 'S') — SWIC 2026-12-24
        return 'CAN'
    m = re.match(r'^\s*[\d,]*\s*([A-Z]{2,3})\b', u)
    if m and m.group(1) in PKG_KIND:
        return PKG_KIND[m.group(1)]
    m = re.search(r'\(([A-Z]+?)\(S\)\)', u) or re.search(r'\(([A-Z ]+?)\)', u)
    if m:
        return (m.group(1).strip().rstrip('S')) or m.group(1).strip()
    return re.sub(r'[\d,()]', '', u).strip()


def canon_status(s):
    """คืน CY / LCL / LCL/CFS.
       CY,CY/CY,FCL,ลากตู้=CY | LCL,ขน(ส่ง)=LCL | CFS,LCL/CFS,เปิดตู้=LCL/CFS.
       ปรับ 3 เงื่อนไข if แรกได้ถ้าลูกค้าใช้คำไทยอื่นสำหรับ STATUS."""
    if not s:
        return ''
    th = str(s)
    if 'เปิดตู้' in th:
        return 'LCL/CFS'
    if 'ลากตู้' in th:
        return 'CY'
    if 'ขน' in th:
        return 'LCL'
    u = re.sub(r'STATUS', '', th, flags=re.I)
    u = re.sub(r'[^A-Za-z/]', '', u).upper()
    if not u:
        return th.strip()
    if 'CFS' in u:
        return 'LCL/CFS'
    if u == 'LCL':
        return 'LCL'
    if 'LCL' in u and 'CFS' in u:
        return 'LCL/CFS'
    if 'CY' in u or 'FCL' in u:
        return 'CY'
    if 'LCL' in u:
        return 'LCL'
    return u


def num(s):
    # \d นำหน้าบังคับให้ต้องมีตัวเลขจริงอย่างน้อย 1 ตัว — ถ้าใช้ [\d,]+ เฉยๆ สตริงที่มีแต่ "," ลอยๆ
    # (ไม่มีเลขเลย) จะแมตช์ติดแล้ว float('') พังตอน replace(',', '') เหลือสตริงว่าง
    m = re.search(r'-?\d[\d,]*\.?\d*', str(s or ''))
    return float(m.group(0).replace(',', '')) if m else None


def pkgnum(s):
    m = re.search(r'\d[\d,]*', str(s or ''))
    return int(m.group(0).replace(',', '')) if m else None


def norm_co(s):
    s = re.sub(r'[^A-Z0-9 ]', ' ', str(s or '').upper())
    s = re.sub(r'\b(CO|LTD|COMPANY|LIMITED|PUBLIC|CORP|CORPORATION|INC|GROUP|THE)\b', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()


def comatch(a, b):
    """ตรงกันเมื่อ: ชื่อเหมือน / ฝั่งสั้นเป็นส่วนย่อยของฝั่งยาว (≥2 คำ) / คำซ้ำ ≥2."""
    sa, sb = set(a.split()), set(b.split())
    if not sa or not sb:
        return False
    if sa == sb:
        return True
    inter = sa & sb
    if inter and (sa <= sb or sb <= sa) and min(len(sa), len(sb)) >= 2:
        return True
    return len(inter) >= 2


_DTL_STOP = {'MADE', 'KOREA', 'THAILAND', 'ATTACHED', 'SHEET', 'PER', 'NOS', 'NUMBER', 'MARK',
             'MARKS', 'PLT', 'PLTS', 'BANGKOK', 'GROSS', 'NET', 'WEIGHT', 'MADEIN', 'AND',
             'THE', 'FOR', 'OF', 'PALLET', 'PALLETS', 'CARTON', 'CARTONS', 'CASE', 'CASES',
             'BOX', 'BOXES', 'PACKAGE', 'PACKAGES', 'SET', 'SETS', 'WOODEN', 'DRUM', 'ROLL',
             'BAG', 'BALE', 'PCS', 'PIECE', 'CTNO', 'CNO', 'PONO', 'PO', 'INV', 'ITEM',
             'COLOR', 'QTY', 'SIZE', 'DIA', 'CONSIGNEE', 'SHIPPER', 'NAME', 'PRODUCT', 'LOT'}


def toks(s):
    s = re.sub(r'[^A-Z0-9 ]', ' ', str(s or '').upper())
    return {w for w in s.split() if len(w) > 2 and w not in _DTL_STOP and not w.isdigit()}


def same_detail(a, b):
    """เทียบ MARKS/DESCRIPTION แบบเข้ม — ต่างกันแม้แต่นิดเดียวต้องเตือน.
       ยอมให้ต่างได้เฉพาะช่องว่าง/เครื่องหมายวรรคตอน (กัน MANIFEST ตัดคำขึ้นบรรทัดใหม่).
       True = ตรงกัน ; False = ไม่ตรง (เตือน) ; None = ไม่มีข้อความทั้งคู่."""
    # 'CARGO MOVEMENT n' เป็นรหัสศุลกากร ไม่ใช่รายละเอียดสินค้า — ENTER ตัดออกจาก DESC แต่ MANIFEST บางไฟล์พิมพ์ไว้
    # ท้าย DESC ('*CARGO MOVEMENT 7*') จึงไม่นับในการเทียบ (ยังแสดงในเซลล์ตามต้นฉบับ)
    mv = lambda s: re.sub(r'\*?\s*CARGO\s*MOVEMENT\s*[:=]?\s*[0-9A-Z][0-9A-Z\-]*\s*\*?', ' ', str(s or '').upper())
    na = re.sub(r'[^A-Z0-9]', '', mv(a))
    nb = re.sub(r'[^A-Z0-9]', '', mv(b))
    if not na and not nb:
        return None
    return na == nb


def same_bag(a, b):
    """เทียบชุดคำแบบไม่สนใจลำดับ — ใช้เฉพาะตอนเทียบข้อความรวม MARKS+DESCRIPTION ของ ENTER
       เลย์เอาต์ที่ไม่มีคอลัมน์แยก (combined_text) กับ MARKS+DESCRIPTION ของ MANIFEST ที่ถูกแบ่ง
       เป็น 2 คอลัมน์ตามตำแหน่งการตัดบรรทัดของ Excel ไม่ใช่ลำดับจริงของเอกสารต้นฉบับ — ยังต้องมี
       คำครบเหมือนกันทุกคำ (นับซ้ำด้วย) เพียงแต่ไม่สนใจว่าใครมาก่อนมาหลัง.
       True = ตรงกัน ; False = ไม่ตรง (ให้ผู้ตรวจสอบคนดูเอง) ; None = ไม่มีข้อความทั้งคู่."""
    wa = sorted(re.sub(r'[^A-Z0-9]', ' ', str(a or '').upper()).split())
    wb = sorted(re.sub(r'[^A-Z0-9]', ' ', str(b or '').upper()).split())
    if not wa and not wb:
        return None
    return wa == wb


# ═══════════════════════════ 1) MANIFEST.xls ═══════════════════════════
def detect_bl_prefix(rows):
    """เดา prefix ของเลข B/L จากคอลัมน์ 0 (เช่น 'HASL' ของ Heung-A) โดยหาสตริงรูปแบบ
       ตัวอักษรนำ+ตัวเลข ที่ซ้ำกันบ่อยที่สุด ไม่ต้องแก้โค้ดเองเมื่อเปลี่ยนสายเรือ.
       คืน compiled regex ที่แมตช์ B/L ของไฟล์นี้."""
    cand = []
    for row in rows:
        v = row[0] if row else ''
        if isinstance(v, float):
            continue
        s = str(v).strip()
        # ต้องมีตัวเลขอย่างน้อย 5 ตัว — คำล้วน ('DESCRIPTION' จากหน้า ATTACHED SHEET ใน MF แบบ PDF)
        # ทำให้ LCP เหลือ '' แล้วตกไปใช้ prefix ที่ฮิตสุดตัวเดียว (HASLS) จน B/L HASLK หายทั้งกลุ่ม
        m = re.match(r'^([A-Z]{3,8})(?=(?:[A-Z]*\d){5})[A-Z0-9]{5,}$', s)
        if m:
            cand.append(m.group(1))
    if cand:
        # ใช้ longest-common-prefix ของตัวอักษรนำทุกตัวที่เจอ แทนตัวที่ซ้ำมากที่สุดตัวเดียว —
        # สายเรือเดียวกันมักมีรหัสบริการย่อยต่อท้าย prefix จริงหลายแบบ (เช่นของ Heung-A: HASLK,
        # HASLC, HASLJ, HASLS ล้วนใช้ prefix จริงร่วมกันแค่ 'HASL') ถ้าเลือกตัวที่ฮิตสุดตัวเดียว
        # (regex เดิม) B/L ที่ใช้รหัสย่อยอื่นจะไม่แมตช์และหลุดจากการตรวจไปเงียบๆ ทั้งกลุ่ม
        lcp = re.match(r'^[A-Z]*', os.path.commonprefix(cand)).group(0)
        prefix = lcp if len(lcp) >= 3 else Counter(cand).most_common(1)[0][0]
        return re.compile(rf'^{re.escape(prefix)}[A-Z0-9]{{5,}}$')
    return re.compile(r'^[A-Z]{3,8}[A-Z0-9]{6,}$')   # fallback ทั่วไป


_MARKS_COL_LINE_RE = re.compile(r'^\d+\.\s*[A-Z]{4}\d{6,7}')


def detect_marks_col(rows):
    """เดาคอลัมน์ marks+container number จากตำแหน่งที่พบแพทเทิร์นเลขตู้ '1. HALU0000000' บ่อยที่สุด —
       บางไฟล์ (แม้เทมเพลตหน้าตาเดียวกัน) คอลัมน์นี้เลื่อนไป 1 ช่องจากที่คอมเมนต์เดิมไว้ (5) เพราะขอบเขต
       merge เซลล์หัวตาราง 'MARKS AND NUMBERS'/'CONTAINER NO.' ไม่ตรงกับคอลัมน์ข้อมูลจริงเป๊ะเสมอไป —
       เดาจากข้อมูลจริงแทนเดาจากตำแหน่งหัวตาราง กันพังเงียบๆ เมื่อเจอไฟล์ที่เลื่อนคอลัมน์."""
    counts = Counter()
    for row in rows:
        for idx, v in enumerate(row):
            if _MARKS_COL_LINE_RE.match(str(v).strip()):
                counts[idx] += 1
    return counts.most_common(1)[0][0] if counts else 5


# คอลัมน์ข้อมูลอื่นของ MANIFEST ก็เลื่อนได้เหมือน MARKS — เช่น MANIFEST ของ SAWASDEE SPICA 2610S (Union World
# 2026-11-02) พิมพ์ PKGS/DESC ที่คอลัมน์ 6 (ปกติ 10), 1)…4) กฎเพิ่มเติมที่ 11 (ปกติ 15), KGM/MTQ ที่ 12 (ปกติ 16)
# เดาจากข้อมูลจริงทีละคอลัมน์ ถ้าไม่พบแพทเทิร์นเลยใช้ค่าเดิม
_DESC_COL_LINE_RE = re.compile(r'^[\d,]+\s+[A-Z]{2}\s*\(')            # '143 RO (ROLL(s))'
_WT_COL_LINE_RE = re.compile(r'^[\d,]+\.?\d*\s*(KGM|MTQ)$', re.I)     # '6,953.000 KGM' / '16.000 MTQ'
_RULE_COL_LINE_RE = re.compile(r'^[1-4]\)\s*(SHED|ประเทศ|CARGO\s*MOVEMENT|TAX\s*ID)', re.I)


def _detect_col(rows, pat, default):
    counts = Counter()
    for row in rows:
        for idx, v in enumerate(row):
            if pat.match(str(v).strip()):
                counts[idx] += 1
    return counts.most_common(1)[0][0] if counts else default


def _cell(row, i):
    if i >= len(row):
        return ''
    v = row[i]
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    # แทนที่ (ไม่ใช่ลบทิ้ง) อักขระควบคุม/บรรทัดใหม่ในเซลล์ด้วยช่องว่าง — กันคำสองบรรทัดใน
    # เซลล์ที่ตัดคำ (word-wrap) ถูกเชื่อมติดกัน เช่น 'DP-14\nMODEL' กลายเป็น 'DP-14MODEL'
    # (same_detail() เทียบแบบตัดช่องว่างทิ้งอยู่แล้วจึงไม่กระทบ, แต่ same_bag() เทียบทีละคำต้องการช่องว่างนี้)
    return re.sub(r'[\x00-\x1f]+', ' ', str(v)).strip()


# MANIFEST แบบ PDF (CARGO MANIFEST พิมพ์แนวนอน, page.rotation 90) — แปลงเป็นแถว/คอลัมน์เลขเดียวกับ .xls
# ด้วยขอบซ้ายของแต่ละบรรทัดบนหน้าที่แสดงผล (x ซ้าย): B/L,S:,C:,N: ≈35 | ค่าหัวตาราง ≈123 | MARKS ≈219 |
# NO. OF PKGS/DESC ≈390 | KGM/MTQ ≈638 ; บรรทัดที่ขอบบน (y) ห่างกัน ≤5pt ถือเป็นแถวเดียวกัน (Able 2026-10-15)
_PDF_MAN_COLS = ((82, 0), (202, 1), (322, 5), (592, 10), (702, 16), (1e9, 18))
# ป้ายหัวตาราง — MF แบบ UNITHAI พิมพ์ '2) CONSIGNEE' / 'CONTAINER NO.' ห่างจาก
# บรรทัด B/L แรกของหน้า ≤5pt จนรวมเป็นแถวเดียว ('2) CONSIGNEE HASLK…') แล้ว B/L แรกทุกหน้าหาย — ตัดทิ้ง
_PDF_MAN_HDR = re.compile(r'^(?:BILL OF LAN?DING NO\.?|[123]\) (?:SHIPPER|CONSIGNEE|NOTIFY PARTY)|MARKS AND NUMBERS|'
                          r'CONTAINER NO\.?|NO\. OF PKGS\s+DESCRIPTION OF GOODS|PREPAID|COLLECT|FREIGHT|'
                          r'1\) GROSS WEIGHT \(KGM\)|2\) MEASUREMENT \(MTQ\))$', re.I)
_PDF_MAN_RULE = re.compile(r'^[1-4]\)\s*(?:SHED NO|ประเทศ|CARGO MOVEMENT|TAX ID)', re.I)


def _pdf_manifest_rows(path):
    rows = []
    for page in pymupdf.open(path):
        items = []
        for b in page.get_text('dict')['blocks']:
            for l in b.get('lines', []):
                t = ''.join(s['text'] for s in l['spans']).strip()
                if t and not _PDF_MAN_HDR.match(t):
                    r = pymupdf.Rect(l['bbox']) * page.rotation_matrix
                    if _PDF_MAN_RULE.match(t):      # บรรทัด 1)…4) อยู่คอลัมน์ 15 เสมอ (เหมือน .xls)
                        items.append((r.y0, -1, t))
                        continue
                    items.append((r.y0, r.x0, t))
        items.sort()
        groups = []
        for y, x, t in items:
            if groups and y - groups[-1][0] <= 5:
                groups[-1][1].append((x, t))
            else:
                groups.append((y, [(x, t)]))
        for _, its in groups:
            row = [''] * 19
            for x, t in sorted(its):
                col = 15 if x == -1 else next(c for lim, c in _PDF_MAN_COLS if x < lim)
                row[col] = (row[col] + ' ' + t).strip()
            rows.append(row)
    return rows


def _xlsx_rows(path):
    """[bundle-enter-check] MANIFEST แบบ .xlsx (xlrd อ่านได้เฉพาะ .xls) — คืนแถวแบบเดียวกับ _xls_rows
       (ตัวเลขเป็น float, เซลล์ว่างเป็น '')"""
    import openpyxl
    from openpyxl.utils.datetime import to_excel
    import io
    with open(path, 'rb') as f:                  # เปิดจากเนื้อไฟล์ — ไฟล์ .xlsx ที่ถูกตั้งชื่อเป็น .xls ก็อ่านได้
        ws = openpyxl.load_workbook(io.BytesIO(f.read()), data_only=True).worksheets[0]
    rows = []
    for cells in ws.iter_rows():
        vals = []
        for x in cells:
            v, fmt = x.value, str(x.number_format or '')
            if v is None:
                v = ''
            elif isinstance(v, bool):
                v = int(v)
            elif isinstance(v, (int, float)):
                v = float(v)
                if '%' in fmt:
                    v = f'{v * 100:g}%'
                elif re.fullmatch(r'0{2,}', fmt.strip()) and v == int(v) and v >= 0:
                    v = str(int(v)).zfill(len(fmt.strip()))
            elif not isinstance(v, str):
                try:
                    v = float(to_excel(v))
                except Exception:
                    v = str(v)
            vals.append(v)
        while vals and vals[-1] == '':
            vals.pop()
        rows.append(vals)
    return rows


def _xls_rows(path):
    """แถวของชีตแรก. เซลล์ตัวเลขที่จัดรูปแบบเป็น % (เช่น MARKS '100%' ที่ Excel เก็บเป็น 1.0)
       แปลงกลับเป็นข้อความตามที่แสดงในไฟล์ — ไม่งั้น '100%' กลายเป็น '1' (M INTER 2026-11-25)."""
    with open(path, 'rb') as f:
        if f.read(4) == b'PK\x03\x04':          # เนื้อไฟล์เป็น .xlsx
            return _xlsx_rows(path)
    try:
        book = xlrd.open_workbook(path, ragged_rows=True, formatting_info=True)
    except Exception:
        book = xlrd.open_workbook(path, ragged_rows=True)
    sh = book.sheet_by_index(0)
    rows = []
    for r in range(sh.nrows):
        vals = sh.row_values(r)
        if book.formatting_info:
            for c, v in enumerate(vals):
                if not isinstance(v, float):
                    continue
                try:
                    fmt = book.format_map[book.xf_list[sh.cell_xf_index(r, c)].format_key].format_str
                except Exception:
                    continue
                if '%' in fmt:
                    vals[c] = f'{v * 100:g}%'
                elif re.fullmatch(r'0{2,}', fmt.strip()) and v == int(v) and v >= 0:
                    # [bundle-enter-check] เลขที่ Excel แสดงเติม 0 ข้างหน้า (รูปแบบ '0000000'):
                    # เซลล์เก็บ 123456 แต่ MF แสดง '0123456' (เลข PO ต่อบรรทัด, KMBK 2026-12-04)
                    vals[c] = str(int(v)).zfill(len(fmt.strip()))
        rows.append(vals)
    return rows


def parse_manifest(path):
    """คืน (records:dict[bl->rec], vessel:str, declared:dict).
       ปรับเลขคอลัมน์ตรงนี้ถ้าไฟล์คาร์เรียร์อื่นจัดหน้าต่างจากที่คอมเมนต์ไว้ด้านบน."""
    if path.lower().endswith('.pdf'):
        rows = _pdf_manifest_rows(path)
    else:
        rows = _xls_rows(path)
    BL_RE = detect_bl_prefix(rows)
    MARKS_COL = detect_marks_col(rows)
    DESC_COL = _detect_col(rows, _DESC_COL_LINE_RE, 10)
    WT_COL = _detect_col(rows, _WT_COL_LINE_RE, 16)
    RULE_COL = _detect_col(rows, _RULE_COL_LINE_RE, 15)

    vessel = ''
    declared = {}   # ยอดรวมที่ MANIFEST ระบุเอง (GRAND TOTAL: ...) ถ้ามี
    MAN, i, n = {}, 0, len(rows)
    END = re.compile(r'^(PORT TOTAL|GRAND TOTAL|TOTAL\b|PortOfDischarge)', re.I)
    END_CARGO = re.compile(r'^(PORT TOTAL|GRAND TOTAL|TOTAL\s*(PACK|GROSS\s*WEIGHT|MEASUREMENT)\b|PortOfDischarge)', re.I)
    ST_TOK = ('CY/CY', 'CY-CY', 'LCL/CFS', 'CFS/CFS', 'FCL/CFS', 'CY', 'LCL', 'CFS', 'FCL')

    # PORT OF DISCHARGE ต่อ 'หน้า' (พิมพ์ซ้ำในหัวตารางทุกหน้า อาจเปลี่ยนค่าได้ระหว่างไฟล์) — ใช้ตอน
    # ตรวจกฎ SHED NO. (ข้อ 1 ด้านล่าง) ว่า B/L แต่ละตัวอยู่ใต้หัวตารางไหน เก็บเป็นค่า ณ แต่ละแถวไว้ล่วงหน้า
    port_discharge_at = [''] * n
    cur_pd = ''
    for ridx, row in enumerate(rows):
        v0 = _cell(row, 0)
        if v0.upper() == 'VESSEL & VOYAGE' and not vessel:
            for c in row[1:]:
                cs = str(c).strip()
                if cs:
                    vessel = cs
                    break
        for k in range(len(row)):
            if _cell(row, k).upper() == 'PORT OF DISCHARGE':
                for k2 in range(k + 1, len(row)):
                    v = _cell(row, k2)
                    if v:
                        cur_pd = v
                        break
                break
        port_discharge_at[ridx] = cur_pd
        row_txt = ' '.join(_cell(row, k) for k in range(len(row)))
        if re.search(r'GRAND TOTAL', row_txt, re.I):
            joined = ' '.join(' '.join(_cell(r2, k) for k in range(len(r2)))
                               for r2 in rows[ridx:ridx + 4])
            mpk = re.search(r'TOTAL PACK\s*:\s*([\d,]+)', joined, re.I)
            mgw = re.search(r'TOTAL GROSSWEIGHT\s*:\s*([\d,.]+)', joined, re.I)
            mme = re.search(r'TOTAL MEASUREMENT\s*:\s*([\d,.]+)', joined, re.I)
            if mpk: declared['pkg'] = int(mpk.group(1).replace(',', ''))
            if mgw: declared['gw'] = float(mgw.group(1).replace(',', ''))
            if mme: declared['meas'] = float(mme.group(1).replace(',', ''))

    while i < n:
        bl = _cell(rows[i], 0)
        if not BL_RE.match(bl):
            i += 1
            continue
        rec = {'bl': bl, 'pkg_hdr': _cell(rows[i], DESC_COL), 'gw': _cell(rows[i], WT_COL),
               'cons': '', 'notify': '', 'cont': [], 'status': '', 'meas': '',
               'marks': [], 'desc': [], 'transit': '', 'dg': '', 'reefer': '',
               'port_discharge': port_discharge_at[i],
               'shed_no': '', 'dest_code_raw': '', 'movement_raw': '', 'tax_id_raw': '',
               'no_rule_lines': path.lower().endswith('.pdf')}
        h5 = _cell(rows[i], MARKS_COL)
        if h5 and not re.match(r'^\d+\.\s*([A-Z]{4}\d{6,7}|\s*$)', h5):
            rec['marks'].append(h5)
        transit_open = False   # true ตั้งแต่พบคำ transit ในบล็อกนี้ครั้งแรก — ข้อความบรรทัดต่อจากนั้น
                                # (คำอธิบายท่า/ประเทศปลายทางที่พิมพ์ต่อลงมาหลายบรรทัด) ให้ต่อเข้า transit
                                # แทนที่จะตกไปเป็น description
        j = i + 1
        while j < n:
            a = _cell(rows[j], 0)
            if BL_RE.match(a):
                break
            # END ปกติอยู่คอลัมน์ 0 (เช่น 'PortOfDischarge: ...' ท้ายทุกหน้า) แต่ตัวสรุปยอดรวมทั้งฉบับ
            # ท้ายไฟล์จริง ('PORT TOTAL:' / 'TOTAL MEASUREMENT:' ฯลฯ) บางไฟล์พิมพ์เยื้องไปคอลัมน์ 1 แทน
            # — เช็คทุกคอลัมน์ในแถว ไม่งั้นบล็อก B/L สุดท้ายจะดูดข้อความสรุปยอดปนเข้า marks ไปเงียบๆ
            # คอลัมน์ MARKS / DESCRIPTION (10) ใช้แบบเข้มกว่า (END_CARGO): ข้อความสินค้าจริงขึ้นต้นด้วย TOTAL ได้
            # (เช่น marks 'TOTAL 4 CTNS ONLY') — ถ้านับเป็นท้ายบล็อก บรรทัดที่เหลือรวมเลขตู้ '1. HLHU...' จะหายเงียบๆ
            if any((END_CARGO if k in (MARKS_COL, DESC_COL) else END).match(_cell(rows[j], k))
                   for k in range(len(rows[j]))):
                j += 1
                break
            if a.startswith('C :'):
                rec['cons'] = a[3:].strip()
            elif a.startswith('N :'):
                rec['notify'] = a[3:].strip()
            elif a.startswith('S :'):
                pass
            elif rec['cons'] and not rec['notify'] and not a.startswith(('1.', '2.', '3.')):
                rec['cons'] += ' ' + a
            elif rec['notify'] and not a.startswith(('1.', '2.', '3.')):
                rec['notify'] += ' ' + a
            c5 = _cell(rows[j], MARKS_COL)
            if c5:
                mm = re.match(r'^\d+\.\s*([A-Z]{4}\d{6,7})', c5)
                if mm:
                    rec['cont'].append(mm.group(1))
                elif not re.match(r'^\d+\.\s*$', c5):
                    rec['marks'].append(c5)
            for cc in (_cell(rows[j], MARKS_COL), _cell(rows[j], DESC_COL)):
                if cc and DG_RE.search(cc) and not rec['dg']:
                    rec['dg'] = find_dg(cc)
                    rec['_dgt'] = cc
                elif cc and DG_RE.search(cc) and rec.get('_dgt') and not ('CLASS' in rec['dg'] and 'UN' in rec['dg']):
                    # [bundle-enter-check] UN กับ CLASS อยู่คนละบรรทัด ('…H1234UN 3077' / 'CLASS 9', KMGY 2026-12-11)
                    rec['_dgt'] += ' ' + cc
                    rec['dg'] = find_dg(rec['_dgt'])
                if cc and re.search(r'REEFER|TEMP|อุณหภูมิ', cc, re.I) and not rec['reefer']:
                    rec['reefer'] = find_temp(cc)
            c10 = _cell(rows[j], DESC_COL)
            if c10:
                u = c10.upper()
                # DG/REEFER/TRANSIT ถูกดึงไปเก็บเป็นช่องแยกไว้แล้ว (ใช้ตรวจ/ไฮไลต์เฉพาะจุด) แต่ "ห้าม
                # ตัดออกจาก DESCRIPTION" ทุกกรณี — ต้องเห็น DESCRIPTION (MANIFEST) เหมือนข้อความจริงที่
                # อยู่ในคอลัมน์ "NO. OF PKGS DESCRIPTION OF GOODS" ของ MANIFEST ทุกตัวอักษร ส่วนที่ตัด
                # ทิ้งจริง ๆ มีแค่ตัวเลข/รหัสโครงสร้างที่ไม่ใช่ "รายละเอียดสินค้า" เลย (STATUS, รหัสชนิดตู้)
                if DG_RE.search(c10) or re.search(r'REEFER|TEMP|อุณหภูมิ', c10, re.I):
                    rec['desc'].append(c10)
                elif transit_open or TRANSIT_RE.search(u):
                    # ประโยค transit มักพิมพ์ต่อกันหลายบรรทัด (เช่น "IN TRANSIT CARGO FROM ...
                    # PORT," / "VIETNAM VIA ... TO" / "MYANMAR BY TRUCK") และมักเป็นเนื้อหาท้ายสุด
                    # ของบล็อกก่อนขึ้น B/L ถัดไป — เมื่อเจอคำ transit ครั้งแรกแล้ว ให้ถือว่าบรรทัด
                    # ที่เหลือในบล็อกนี้เป็นส่วนต่อของประโยคเดียวกันทั้งหมด ไม่ใช่ description ใหม่
                    rec['transit'] = (rec['transit'] + ' ' + c10).strip()
                    transit_open = True
                    rec['desc'].append(c10)
                # Union World job: บรรทัด STATUS อาจมีคำกำกับต่อท้าย ("LCL CONSIGNEE'S LABOUR") — ยังเป็น STATUS
                elif not rec['status'] and (u in ST_TOK or (u.split()[0] in ST_TOK
                                                             and re.fullmatch(r"\S+\s+CONSIGNEE'?S\s+LABOU?R", u))):
                    rec['status'] = c10
                # รหัสประเภทตู้ ISO (45G0X1, 22G1) สั้นไม่เกิน 6 ตัว — ห้ามกินเลข invoice อย่าง 'V266411' (DSV)
                # และต้องขึ้นต้นด้วยเลขขนาดตู้ 2 หลักเสมอ — บรรทัดสินค้าอย่าง 'W560 EFA-V5ST …' (Freight Links) เคยหลุดหาย
                elif re.match(r'^\d{2}[A-Z]\d[A-Z0-9]{1,3}(?:\s|$)', u) or 'PART CNTR' in u \
                        or re.match(r'^[\d,]+\s*(PK|CS|PX|CT|BX|SX|BE|DR|RO|BG)\b', u):
                    pass
                else:
                    rec['desc'].append(c10)
            c16 = _cell(rows[j], WT_COL)
            if c16 and 'MTQ' in c16.upper() and not rec['meas']:
                rec['meas'] = c16
            # 4 ช่องกฎเพิ่มเติม (col 15): "1) SHED NO. ####" / "2) ประเทศปลายทาง (XX)" /
            # "3) CARGO MOVEMENT (X)" / "4) TAX ID: (ชื่อ)" — พิมพ์เป็น 4 บรรทัดเรียงกันในบล็อกเดียวกัน
            c15 = _cell(rows[j], RULE_COL)
            if c15:
                if c15.startswith('1)') and not rec['shed_no']:
                    msh = re.search(r'\d{3,4}', c15)
                    rec['shed_no'] = msh.group(0) if msh else ''
                elif c15.startswith('2)') and not rec['dest_code_raw']:
                    rec['dest_code_raw'] = c15
                elif c15.startswith('3)') and not rec['movement_raw']:
                    mmv = re.search(r'\(([^)]*)\)', c15)
                    rec['movement_raw'] = mmv.group(1).strip() if mmv else ''
                elif c15.startswith('4)') and not rec['tax_id_raw']:
                    rec['tax_id_raw'] = c15
            j += 1
        rec['marks'] = ' '.join(rec['marks'])
        rec['desc'] = ' '.join(rec['desc'])
        rec['cont'] = sorted(set(rec['cont']))
        MAN[bl] = rec
        i = j
    return MAN, vessel, declared, BL_RE


# ═══════════════════════════ 2) ENTER.pdf ═══════════════════════════
JUNK = {'MARK&NO.', 'PACKAGES', 'DESCRIPTION OF GOODS', 'NO. OF PKGS'}
_PAGELN = re.compile(r'^Page \d+ of \d+$')
PKG_WORDS = ('WOODEN CASE', 'WOODEN BOX', 'PALLET', 'CARTON', 'PACKAGE', 'CASE', 'BOX', 'SET',
             'DRUM', 'ROLL', 'BAG', 'BALE', 'CRATE', 'UNIT', 'PIECE')


def parse_enter(path, bl_re):
    """คืน (records:dict[bl->rec], declared:dict).
       ข้อความสีแดงที่พิมพ์เพิ่ม (FreeText annotation) ถูกผูกกับ B/L ที่ใกล้ที่สุด "ด้านล่าง"
       ตำแหน่ง y ของมันในหน้าเดียวกัน (แต่ละหน้ามักมี 2 บล็อก บนกับล่าง)."""
    doc = pymupdf.open(path)

    # 1) ดึงข้อความพิมพ์เพิ่ม (FreeText) ผูกกับ B/L ตามตำแหน่ง y
    ent_annot = {}
    # ค่า "CARGO MOVEMENT <รหัส>" ที่พิมพ์เป็นข้อความปกติ (ไม่ใช่ FreeText annotation) ใต้ DESCRIPTION ของ
    # แต่ละบล็อก — ใช้เทียบกับ rec['movement_raw'] ของ MANIFEST เฉพาะกรณีปลายทางเป็นลาว (ดู check_movement())
    ent_movement = {}
    annot_raw = []   # (page_idx, ข้อความดิบเต็ม) ของทุก FreeText annotation — ใช้กรองไม่ให้ปนเข้า
                      # marks/desc ทีหลัง เก็บเลขหน้าไว้ด้วยเพื่อกรองแค่บรรทัดในหน้าเดียวกัน (ดูจุดใช้งาน
                      # ด้านล่าง — คำสั้นๆ ที่บังเอิญไปซ้ำกับคำในเนื้อความ annotation ของ B/L อื่นคนละหน้า
                      # ไม่ควรโดนกรองทิ้งไปด้วย)
    for p in range(doc.page_count):
        pg = doc[p]
        anchors = []
        for b in pg.get_text('dict')['blocks']:
            for l in b.get('lines', []):
                t = ''.join(s['text'] for s in l['spans']).strip()
                # layout F (CMS 'INBOUND CARGO MANIFEST') พิมพ์เลข B/L ต่อท้ายป้าย 'D/O No.' บรรทัดเดียวกัน
                # ('D/O No. HASLK...A') ไม่มีบรรทัดที่ขึ้นต้นด้วยเลข B/L เลย — ถ้าไม่ตัดป้ายนี้ออกก่อน หน้านั้น
                # จะไม่มี anchor เลยสักตัว แล้ว FreeText annotation ทั้งหน้าจะถูกข้ามทิ้งเงียบ ๆ
                t = _LF_DO_RE.sub('', t)
                if bl_re.match(t):
                    anchors.append((l['bbox'][1], t))
        anchors.sort()
        if not anchors:
            continue
        for b in pg.get_text('dict')['blocks']:
            for l in b.get('lines', []):
                t = ''.join(s['text'] for s in l['spans']).strip()
                mmv = re.match(r'^CARGO\s*MOVEMENT\s*[:=]?\s*([0-9A-Za-z][0-9A-Za-z\-]*)$', t, re.I)   # 'CARGO MOVEMENT 7' / ': 7' / '= 7'
                if mmv:
                    y = l['bbox'][1]
                    # ต่างจาก FreeText annotation (ผูกกับ anchor "ด้านล่าง") — ข้อความ "CARGO MOVEMENT n"
                    # เป็นเนื้อหาปกติที่พิมพ์อยู่ *ใต้* เลข B/L ของบล็อกตัวเอง (ซึ่งมักอยู่กลาง/ท้ายบล็อก
                    # ก่อนบล็อกถัดไป) จึงต้องผูกกับ anchor ที่อยู่ "เหนือ" มันที่ใกล้ที่สุดแทน มิฉะนั้นจะ
                    # เผลอไปแมตช์กับ B/L ของบล็อกถัดไปที่ยังไม่เจอ (ดู references/format-notes.md)
                    cand = [(yy, blx) for yy, blx in anchors if yy <= y + 5] or anchors
                    ent_movement[max(cand)[1]] = mmv.group(1).upper()
        def _apply_annot(bl, txt):
            rec = ent_annot.setdefault(bl, {'status': '', 'transit': '', 'dg': '', 'reefer': '', 'notify': ''})
            if DG_RE.search(txt):
                rec['dg'] = find_dg(txt)
            elif re.search(r'REEFER|TEMP|อุณหภูมิ', txt, re.I):
                rec['reefer'] = find_temp(txt)
            elif TRANSIT_RE.search(txt):
                rec['transit'] = txt
            elif re.match(r'^NOTIFY\s*:?\s*', txt, re.I):
                # เอกสาร AGN (layout D) บางฉบับมี FreeText annotation ซ้ำเนื้อหากับที่พิมพ์ไว้แล้วใน
                # คอลัมน์ CONSIGNEE/NOTIFY ของตาราง — ไม่ใช่ STATUS อย่ากลืนเข้าไปปนกับ STATUS annotation
                # อื่นของบล็อกเดียวกัน (เช่นแอนโนเทชันช่วง B/L ที่ประกาศ STATUS ให้ทั้งฐาน B/L ถึงตัวจบ)
                rec['notify'] = re.sub(r'^NOTIFY\s*:?\s*', '', txt, flags=re.I).strip()
            else:
                rec['status'] = (rec['status'] + ' ' + txt).strip()

        # บางครั้งลูกค้าพิมพ์ข้อความเดียวครอบคลุมทั้งช่วง B/L ย่อย เช่น
        # "HASL000000000000-T    STATUS :เปิดตู้เข้าโกดัง" หมายถึงตั้งแต่ B/L ฐาน (682) ถึงตัวอักษร
        # ต่อท้าย T (682A,682B,...,682T) ทั้งหมด ไม่ใช่แค่บล็อกที่อยู่ใกล้ตำแหน่งนั้นที่สุด — บางครั้งก็
        # เขียนกลับด้าน คือคำสั่งมาก่อน แล้วค่อยตามด้วย "ฐาน-ตัวอักษรจบ" ท้ายสุด เช่น
        # "เปิดตู้เข้าโกดัง HASL000000000000-S" (หมายถึง 400 ถึง 400S ทั้งหมด) จับทั้งสองทิศ
        RANGE_RE = re.compile(r'^([A-Z0-9]{6,}?)-([A-Z])\s+(.+)$', re.S)
        RANGE_RE2 = re.compile(r'^(.+?)\s+([A-Z0-9]{6,}?)-([A-Z])$', re.S)

        for a in (pg.annots() or []):
            if a.type[1] != 'FreeText':
                continue
            txt = re.sub(r'\s+', ' ', a.info.get('content', '')).strip()
            if not txt:
                continue
            rm = RANGE_RE.match(txt)
            rm2 = None if rm else RANGE_RE2.match(txt)
            if rm or (rm2 and bl_re.match(rm2.group(2))):
                # เก็บไว้กรองแค่ส่วนคำสั่ง (rest) ไม่เอาทั้งข้อความดิบที่ขึ้นต้นด้วยเลข B/L จริง —
                # ถ้าเอาทั้งก้อนไปกรอง บรรทัดเลข B/L ตัวจริงในเอกสาร (เช่น 'HASLK...682' เฉยๆ) จะโดน
                # กรองทิ้งไปด้วยเพราะมันเป็นสับสตริงของข้อความช่วงนี้พอดี (ไม่ว่าจะอยู่หัวหรือท้ายข้อความ)
                if rm:
                    base, end_letter, rest = rm.group(1), rm.group(2), rm.group(3)
                else:
                    rest, base, end_letter = rm2.group(1), rm2.group(2), rm2.group(3)
                annot_raw.append((p, rest))
                for c in [''] + [chr(x) for x in range(ord('A'), ord(end_letter) + 1)]:
                    _apply_annot(base + c, rest)
                continue
            annot_raw.append((p, txt))
            ay = a.rect.y0
            cand = [(y, bl) for y, bl in anchors if y > ay - 5] or anchors
            bl = min(cand)[1]
            _apply_annot(bl, txt)

    # 2) ดึงยอดรวมที่เอกสารระบุเอง (มักอยู่หน้าสุดท้าย: "PACKAGES :", "KGS :", "CBM :" — บาง
    #    เลย์เอาต์ค่าตัวเลขมาก่อนป้ายกำกับของมันเอง เช่น "...KGS : 36,190.15 91.255 CBM :" จึงลองจับ
    #    ทั้งบล็อกก่อน แล้วค่อย fallback ไปจับทีละฟิลด์ถ้ารูปแบบไม่ตรง)
    declared = {}
    full_text = '\n'.join(doc[p].get_text() for p in range(doc.page_count))
    # บางเลย์เอาต์ (ไม่มีคอลัมน์ MARK&NO./DESCRIPTION OF GOODS แยก) เขียนยอดรวมแบบ
    # 'GRAND TOTAL' ตามด้วยตัวเลขก่อนป้ายกำกับของมันเองทุกฟิลด์ ('102 PACKAGES ... KGS ... CBM')
    # — ลองจับรูปแบบนี้ก่อนเพราะเฉพาะเจาะจงกว่า แล้วค่อย fallback ไปแบบอื่น
    # NUM ต้องมีเลขอย่างน้อย 1 ตัว (ไม่ใช่แค่ "." ลอยๆ) และ .{0,200}? จำกัดระยะไม่ให้ข้ามบล็อก
    # B/L อื่นที่อยู่ไกลออกไปหลายหน้า — เอกสาร ENTER บางฉบับเป็นชุดจดหมายแก้ไขหลาย B/L ต่อกัน
    # (ไม่มียอดรวมทั้งฉบับจริงๆ) ถ้าปล่อยให้ข้ามได้ไม่จำกัดจะจับเลขจากคนละบล็อกมาปนกัน
    NUM = r'\d[\d,.]*'
    gt = re.search(rf'GRAND\s+TOTAL\s*({NUM})\s*PACKAGES\s*({NUM})\s*KGS.{{0,200}}?({NUM})\s*CBM',
                    full_text, re.I | re.S)
    blk = None if gt else re.search(
        rf'PACKAGES\s*:?\s*({NUM}).{{0,200}}?KGS\s*:?\s*({NUM})\s+({NUM})\s*CBM', full_text, re.I | re.S)
    # เลย์เอาต์ 3 (Cargoport AMENDMENT) เขียนยอดรวมแบบ 'TOTAL <n> PACKAGE(S) ... G.W <n> KGS. <n> M3.'
    # แทนคำว่า PACKAGES/CBM ของแบบฟอร์มอื่น
    tot3 = None if (gt or blk) else re.search(
        rf'\bTOTAL\s*({NUM})\s*PACKAGE\(S\).{{0,150}}?G\.W\.?\s*({NUM})\s*KGS.{{0,150}}?({NUM})\s*M3',
        full_text, re.I | re.S)
    # เลย์เอาต์ F (CMS 'INBOUND CARGO MANIFEST'): 'TOTAL QUANTITY 167 PACKAGES  G.W. 34,127.260 KGS.
    # MEAS. 94.125 CBM.' ท้ายหน้าสุดท้าย
    tot4 = None if (gt or blk or tot3) else re.search(
        rf'TOTAL\s+QUANTITY\s*({NUM})\s*PACKAGES?.{{0,150}}?G\.W\.?\s*({NUM})\s*KGS.{{0,150}}?MEAS\.?\s*({NUM})\s*CBM',
        full_text, re.I | re.S)
    # Penanshin ใช้ฟอร์มเดียวกันแต่เขียนยอดรวม 3 บรรทัด: 'TOTAL PKGS: 27 PACKAGES' / 'TOTAL G.W.: 19,823.000 KGS.' /
    # 'TOTAL MEAS: 30.125 CBMS.'
    if not (gt or blk or tot3 or tot4):
        tot4 = re.search(rf'TOTAL\s*PKGS\s*:?\s*({NUM}).{{0,150}}?TOTAL\s*G\.?\s*W\.?\s*:?\s*({NUM})'
                         rf'.{{0,150}}?TOTAL\s*MEAS\.?\s*:?\s*({NUM})', full_text, re.I | re.S)
    # Able: 'TOTAL' / '119 PACKAGES' / '47,948.880' / 'KGS.' / '109.940' / 'CBM' ท้ายหน้าสุดท้าย
    if not (gt or blk or tot3 or tot4):
        tot4 = re.search(rf'\bTOTAL\s*({NUM})\s*PACKAGES\s*({NUM})\s*KGS\.?\s*({NUM})\s*CBM', full_text, re.I)
    # Union World: 'TOTAL' / '216 PACKAGE(S)' / 'G.W 261,498.000 KGS.' / '506.487 M3.'
    if not (gt or blk or tot3 or tot4):
        tot4 = re.search(rf'\bTOTAL\s*({NUM})\s*PACKAGE\(?S?\)?\s*G\.?\s*W\.?\s*({NUM})\s*KGS\.?\s*({NUM})\s*M3',
                         full_text, re.I)
    # Freight Links: 'Total Packages  : 433 PACKAGES' / 'Total Weight Kg : 24307.75 KG' / 'Total Volume m3 : 56.700 M3'
    if not (gt or blk or tot3 or tot4):
        tot4 = re.search(rf'Total\s+Packages\s*:\s*({NUM}).{{0,150}}?Total\s+Weight\s*Kg\s*:\s*({NUM})'
                         rf'.{{0,150}}?Total\s+Volume\s*m3\s*:\s*({NUM})', full_text, re.I | re.S)
    if tot4:
        tot3 = tot4
    if gt:
        declared['pkg'] = int(float(gt.group(1).replace(',', '')))
        declared['gw'] = float(gt.group(2).replace(',', ''))
        declared['meas'] = float(gt.group(3).replace(',', ''))
    elif blk:
        declared['pkg'] = int(float(blk.group(1).replace(',', '')))
        declared['gw'] = float(blk.group(2).replace(',', ''))
        declared['meas'] = float(blk.group(3).replace(',', ''))
    elif tot3:
        declared['pkg'] = int(float(tot3.group(1).replace(',', '')))
        declared['gw'] = float(tot3.group(2).replace(',', ''))
        declared['meas'] = float(tot3.group(3).replace(',', ''))
    else:
        # ต้องเจอครบทั้ง 3 ฟิลด์ถึงจะถือว่าเป็นยอดรวมทั้งฉบับจริง — ถ้าเจอแค่ฟิลด์เดียวลอยๆ
        # มีโอกาสสูงว่าเป็นตัวเลขของ B/L ย่อยตัวใดตัวหนึ่ง ไม่ใช่ยอดรวมทั้งฉบับ
        mpk = re.search(rf'PACKAGES\s*:\s*({NUM})', full_text, re.I)
        mgw = re.search(rf'KGS\s*:\s*({NUM})', full_text, re.I)
        mme = re.search(rf'CBM\s*:\s*({NUM})', full_text, re.I)
        if mpk and mgw and mme:
            declared['pkg'] = int(float(mpk.group(1).replace(',', '')))
            declared['gw'] = float(mgw.group(1).replace(',', ''))
            declared['meas'] = float(mme.group(1).replace(',', ''))

    # 3) ดึง marks/pkgs/desc/gw/meas/consignee/container ต่อบล็อก B/L
    # ใช้ get_text('dict') แทน get_text() ธรรมดา เพื่อเก็บพิกัด x0 ของแต่ละบรรทัดไว้คู่กับข้อความ —
    # เลย์เอาต์แบบที่ 2 (ไม่มี anchor 'B/L NO. :' เว้นวรรค) ยังอาจมีคอลัมน์ MARKS & NOS /
    # DESCRIPTIONS OF GOODS แยกจริงตามภาพ (แค่ anchor คนละแบบ) — x0 บอกได้ชัดว่าบรรทัดไหนอยู่
    # คอลัมน์ซ้าย (MARKS) กับคอลัมน์ขวา (DESCRIPTION) โดยไม่ต้องเดาจากลำดับบรรทัด
    lines = []
    xs = []
    # กรองด้วยข้อความ annotation ดิบ (annot_raw) เทียบทั้งสองทาง เพราะข้อความช่วง B/L (เช่น
    # "HASLK...-T    STATUS :...") ถูกเก็บใน ent_annot เป็นแค่ส่วน "rest" (ตัดคำนำหน้าช่วงออกแล้ว)
    # ซึ่งสั้นกว่าบรรทัดจริงในหน้า PDF — เทียบแบบ substring ทั้งสองทิศจึงจะจับได้ครบ
    # สำคัญ: กรองแค่ "หน้าเดียวกัน" กับ annotation นั้นเท่านั้น (ไม่ใช่ทั้งเอกสาร) — ไม่งั้นคำสั้นๆ ที่
    # บังเอิญซ้ำกับข้อความ annotation ของ B/L อื่นคนละหน้า (เช่น ประเทศปลายทาง "THAILAND" ที่เป็น
    # บรรทัดจริงของบล็อกหนึ่ง แต่ก็บังเอิญเป็นส่วนหนึ่งของประโยค annotation ยาวๆ ของอีกบล็อกในหน้าอื่น)
    # จะโดนกรองทิ้งไปทั้งเอกสารทั้งที่ไม่เกี่ยวข้องกันเลย
    annot_texts_by_page = {}
    for p, txt in annot_raw:
        annot_texts_by_page.setdefault(p, set()).add(txt)
    for p in range(doc.page_count):
        annot_texts = annot_texts_by_page.get(p, set())
        # ข้อความที่พิมพ์เพิ่มทีหลัง (เช่น '" CARGO MOVEMENT = 7 "' ของ Able) อยู่ท้ายสตรีมของหน้า แต่บนกระดาษ
        # อยู่กลางบล็อกของ B/L ตัวเอง — ย้ายบรรทัดหมายเหตุ MOVEMENT ที่ y ถอยหลังเกิน 20pt กลับไปตามตำแหน่ง y จริง
        # (เฉพาะหมายเหตุนี้เท่านั้น — ย้ายทุกบรรทัดทำให้ Gateway/ENTER ชุดรวม เพี้ยน)
        page_lines = []
        for b in doc[p].get_text('dict')['blocks']:
            for l in b.get('lines', []):
                y = l['bbox'][1]
                # Able: บรรทัด MARKS ที่ PDF รวมข้อความคอลัมน์ DESCRIPTION (x≈217) ไว้ในบรรทัดเดียวกัน
                # ('SENDER : YM CO., LTD.' + 'HEADING PUNCH') — แยกเป็น 2 บรรทัดตามคอลัมน์
                sp = l['spans']
                cut = next((k for k in range(1, len(sp)) if l['bbox'][0] < 150 and sp[k]['text'].strip()
                            and 200 <= sp[k]['bbox'][0] <= 230), None)
                if cut is not None:
                    for part in (sp[:cut], sp[cut:]):
                        bb = (part[0]['bbox'][0], y, part[-1]['bbox'][2], l['bbox'][3])
                        page_lines.append((y, {'spans': part, 'bbox': bb}))
                    continue
                if page_lines and y < max(it[0] for it in page_lines) - 20 and re.search(
                        r'"\s*.*(CARGO\s*MOVEMENT|\bCODE\s*\d)', ''.join(s['text'] for s in sp), re.I):
                    at = next(k for k, it in enumerate(page_lines) if it[0] > y)
                    page_lines.insert(at, (y, l))
                else:
                    page_lines.append((y, l))
        for _, l in page_lines:
                s = ''.join(sp['text'] for sp in l['spans']).rstrip()
                st = s.strip()
                if not st or st in JUNK or _PAGELN.match(st):
                    continue
                if re.fullmatch(r'\d+\s*/\s*\d+', st) and l['bbox'][0] > 400:
                    continue                                  # เลขหน้า '3/10' มุมขวาบน (Able)
                # บรรทัดที่เป็นเลข B/L จริง (ตรง bl_re) ห้ามโดนกรองทิ้งเด็ดขาด แม้จะบังเอิญเป็น
                # substring ของข้อความ annotation อื่นในหน้าเดียวกัน (เช่น annotation ช่วง B/L ที่พิมพ์
                # กลับด้าน "<คำสั่ง> HASLK...400-S" ซึ่งมี "HASLK...400" ฝังอยู่ท้ายข้อความพอดี) — บรรทัด
                # นี้เป็นจุดยึด (anchor) ของขอบเขตบล็อกที่ codeต้องใช้ตัดบล็อก ถ้าหายไปบล็อกทั้งก้อนจะ
                # เพี้ยน/หายไปทั้งบล็อก
                if not bl_re.match(st) and \
                        any(st == v or st in v or (len(v) >= 8 and v in st) for v in annot_texts):
                    continue                                  # ตัดข้อความ FreeText ที่ปนมาท้ายหน้า
                lines.append(s)
                xs.append(l['bbox'][0])

    # anchor คำว่า 'B/L NO. :' / 'CONSIGNEE :' ฯลฯ เป็นแค่ป้ายกำกับสั้น ๆ ที่บังเอิญไปปรากฏในแบบฟอร์ม
    # อื่นที่ไม่ใช่ layout A/B จริงได้ง่าย (เอกสารรวมจดหมายจากหลาย forwarder มักมีคำว่า "B/L NO." ซ้ำ
    # กันในหลายสิบหน้าโดยที่โครงสร้างจริงไม่ใช่ layout A/B เลยสักหน้า) — นับจำนวน anchor ที่เจอเฉย ๆ
    # จึงหลอกได้ง่าย ต้องดูอัตราความสำเร็จ (กี่ anchor ที่ parse ออกมาเป็น B/L ที่ถูกต้องจริง) แทน —
    # layout ที่ใช่จริงทั้งฉบับควรสำเร็จแทบทุก anchor ที่เจอ ไม่ใช่แค่ไม่กี่เปอร์เซ็นต์
    LAYOUT_TRUST_MIN_N, LAYOUT_TRUST_MIN_RATE = 3, 0.5

    def _trusted(n_success, n_anchor):
        return n_success >= LAYOUT_TRUST_MIN_N and n_anchor > 0 and (n_success / n_anchor) >= LAYOUT_TRUST_MIN_RATE

    ENT = {}
    ENT_A = {}
    idx = [k for k, l in enumerate(lines) if l.strip() == 'B/L NO. :']
    if idx:
        # เลย์เอาต์เดิม: ค่า B/L มาก่อนป้ายกำกับ 'B/L NO. :' ของมันเอง (มีคอลัมน์ MARK&NO./
        # DESCRIPTION OF GOODS แยกกันชัดเจน — ดู references/format-notes.md)
        prev = 0
        for k in idx:
            blk = lines[prev:k + 2]
            prev = k + 2
            cons = blk[-1].strip()
            try:
                bi = len(blk) - 1 - blk[::-1].index('B/L NO. :')
            except ValueError:
                continue
            bl = blk[bi - 1].strip()
            if not bl_re.match(bl):
                continue
            try:
                ci = len(blk) - 1 - blk[::-1].index('CNTR :')
            except ValueError:
                continue
            cm = CONT_RE.search(blk[ci - 1])
            cont = cm.group(0) if cm else ''
            gi = next((x for x in range(len(blk) - 1, -1, -1) if blk[x].strip().startswith('G.W')), None)
            mi = next((x for x in range(len(blk) - 1, -1, -1) if blk[x].strip().startswith('MEAS')), None)
            gw = num(blk[gi]) if gi is not None else None
            meas = num(blk[mi]) if mi is not None else None
            pkgtype, pt_i = '', None
            for x in range((gi or len(blk)) - 1, -1, -1):
                if blk[x].strip().upper() in PKG_WORDS:
                    pkgtype, pt_i = blk[x].strip(), x
                    break
            cnt, cnt_i = None, None
            for x in range((pt_i or gi or len(blk)) - 1, -1, -1):
                if re.fullmatch(r'[\d,]+', blk[x].strip()):
                    cnt = int(blk[x].strip().replace(',', ''))
                    cnt_i = x
                    break
            desc = ' '.join(l.strip() for l in blk[cnt_i + 1:pt_i] if l.strip()) if (cnt_i is not None and pt_i) else ''
            marks = ' '.join(l.strip() for l in blk[:cnt_i]
                              if l.strip() and l.strip() not in JUNK) if cnt_i is not None else ''
            ENT_A[bl] = {'bl': bl, 'cons': cons, 'cont': cont, 'pkgs': cnt, 'pkgtype': pkgtype,
                         'gw': gw, 'meas': meas, 'marks': marks, 'desc': desc,
                         'status_raw': ent_annot.get(bl, {}).get('status', ''),
                         'transit_raw': ent_annot.get(bl, {}).get('transit', ''),
                         'dg': ent_annot.get(bl, {}).get('dg', '') or find_dg(marks, desc),
                         'reefer': ent_annot.get(bl, {}).get('reefer', '') or find_temp(marks, desc)}
        # ไม่ return ที่นี่แม้ layout A จะแมตช์ได้บ้าง — เอกสาร ENTER บางฉบับเป็นการรวมจดหมายจาก
        # freight forwarder หลายรายในไฟล์เดียว แต่ละรายใช้ layout ต่างกัน (บางหน้า layout A, บางหน้า
        # layout B, บางหน้าไม่ตรงทั้งคู่) ต้องลองทุกวิธีทั่วทั้งเอกสารแล้วรวมผลลัพธ์ ไม่ใช่หยุดแค่วิธีแรก
        # ที่เจอ B/L สักตัว มิฉะนั้น B/L ส่วนใหญ่ในเอกสารผสมแบบนี้จะหลุดจากการตรวจไปเงียบ ๆ ทั้งหมด
    layout_a_trusted = _trusted(len(ENT_A), len(idx))
    for bl, rec in ENT_A.items():
        rec['low_confidence'] = not layout_a_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ 2: ไม่มีคอลัมน์ MARK&NO./DESCRIPTION OF GOODS แยกกัน — แต่ละบล็อกคือ
    # [จำนวน+ชนิดหีบห่อ] / [น้ำหนัก KGS] / [ปริมาตร CBM] / ข้อความอิสระ (marks+desc ปนกัน) /
    # 'CONSIGNEE :' + ชื่อ / 'CONT.NO.:' + เลขตู้ / 'B/L NO.:' + เลข B/L (ป้ายกำกับมาก่อนค่าเสมอ)
    anchor_re = re.compile(r'^B\s*/\s*L\s*NO\.?\s*:?\s*$', re.I)
    cons_re = re.compile(r'^CONSIGNEE\s*:?\s*$', re.I)
    contlbl_re = re.compile(r'^CONT\.?\s*NO\.?\s*:?\s*$', re.I)
    pkg_re = re.compile(r'^([\d,]+)\s+([A-Za-z].*)$')
    idx2 = [k for k, l in enumerate(lines) if anchor_re.match(l.strip())]
    ENT_B = {}
    prev = 0
    notify_re = re.compile(r'^NOTIFY\s*PARTY\s*:?\s*$', re.I)
    # หมายเหตุ CARGO MOVEMENT ที่พิมพ์ในเนื้อบล็อก: '" CARGO MOVEMENT = 7 "' หรือท้ายประโยค '... CODE 7 "' (Able)
    mvnote_re = re.compile(r'CARGO\s*MOVEMENT\s*=?\s*([0-9A-Z])\b|\bCODE\s*([0-9])\b', re.I)
    for k in idx2:
        end = k + 2
        # Able พิมพ์ตัวอักษรต่อท้าย B/L แยกเป็นอีกข้อความ ('HASL000000000000' แล้ว 'A' แถวเดียวกัน)
        if end < len(lines) and re.fullmatch(r'[A-Z]{1,2}', lines[end].strip()) \
                and k + 1 < len(lines) and bl_re.match(lines[k + 1].strip()):
            end += 1
        blk = lines[prev:end]
        blk_xs = xs[prev:end]
        prev = end
        if not blk:
            continue
        bl = blk[-1].strip()
        if end == k + 3:
            bl = blk[-2].strip() + bl
        if not bl_re.match(bl):
            continue
        if end == k + 3:
            blk, blk_xs = blk[:-1], blk_xs[:-1]
        cont_li = next((x for x in range(len(blk) - 1, -1, -1) if contlbl_re.match(blk[x].strip())), None)
        notify_li = next((x for x in range(len(blk) - 1, -1, -1) if notify_re.match(blk[x].strip())), None)
        if notify_li is not None and cont_li is not None and notify_li < cont_li:
            notify = ' '.join(l.strip() for l in blk[notify_li + 1:cont_li] if l.strip())
        else:
            notify, notify_li = '', None
        cont = ''
        if cont_li is not None and cont_li + 1 < len(blk):
            cm = CONT_RE.search(blk[cont_li + 1])
            cont = cm.group(0) if cm else blk[cont_li + 1].strip()
        cons_li = next((x for x in range(len(blk) - 1, -1, -1) if cons_re.match(blk[x].strip())), None)
        # ชื่อผู้รับบางรายยาวจนตัดขึ้นบรรทัดที่ 2 ในฟอร์ม (เช่น "...(THAILAND)" / "PUBLIC COMPANY
        # LIMITED." คนละบรรทัด) — รวมทุกบรรทัดตั้งแต่หลังป้าย 'CONSIGNEE :' ไปจนถึงป้าย 'CONT.NO.:'
        # ถัดไป ไม่ใช่หยิบมาแค่บรรทัดแรกบรรทัดเดียว
        cons_end = cont_li if (cont_li is not None and cons_li is not None and cont_li > cons_li) \
            else (cons_li + 2 if cons_li is not None else None)
        if notify_li is not None and cons_li is not None and cons_li < notify_li < (cons_end or 0):
            cons_end = notify_li
        cons = ' '.join(l.strip() for l in blk[cons_li + 1:cons_end] if l.strip()) \
            if cons_li is not None and cons_end is not None else ''
        end_i = min(x for x in (cons_li, cont_li) if x is not None) if (cons_li is not None or cont_li is not None) \
            else max(len(blk) - 2, 0)
        cnt, pkgtype, gw, meas, pkg_i = None, '', None, None, None
        for x in range(end_i):
            m0 = pkg_re.match(blk[x].strip())
            if m0:
                pkg_i = x
                cnt = int(m0.group(1).replace(',', ''))
                pkgtype = re.sub(r'\bPLTS?\b', 'PALLET', m0.group(2).strip(), flags=re.I)
                pkgtype = re.sub(r'\bPKGS?\b', 'PACKAGE', pkgtype, flags=re.I)
                if x + 1 < end_i:
                    gw = num(blk[x + 1])
                if x + 2 < end_i:
                    meas = num(blk[x + 2])
                break
        desc_start = pkg_i + 3 if pkg_i is not None else 0
        # Able พิมพ์หน่วยแยกบรรทัด ('3,700.000' / 'KGS.' / '10.390' / 'CBM') — ข้ามป้ายหน่วยแล้วหยิบตัวเลข 2 ตัวแรก
        if pkg_i is not None and pkg_i + 2 < end_i and blk[pkg_i + 2].strip().upper() in ('KGS', 'KGS.'):
            nums_i = [x for x in range(pkg_i + 1, min(pkg_i + 6, end_i))
                      if re.fullmatch(r'[\d,]+(\.\d+)?', blk[x].strip())][:2]
            if len(nums_i) == 2:
                gw, meas = num(blk[nums_i[0]]), num(blk[nums_i[1]])
                desc_start = nums_i[1] + 1
                if desc_start < end_i and blk[desc_start].strip().upper() in ('CBM', 'CBM.'):
                    desc_start += 1
        # เอกสารนี้บางครั้งก็ยังมีคอลัมน์ MARKS & NOS (ซ้าย) กับ DESCRIPTIONS OF GOODS (ขวา) แยกจริง
        # ตามภาพ (แค่ anchor 'B/L NO.:' เป็นแบบไม่เว้นวรรค คนละจุดกับเลย์เอาต์แบบที่ 1) — ใช้ x0 ของ
        # แต่ละบรรทัด (บันทึกไว้คู่กับ lines ตอนดึงข้อความ) แยกว่าบรรทัดไหนอยู่คอลัมน์ไหน แทนการเดา
        # จากลำดับบรรทัด/จำนวนบรรทัด ซึ่งกลับกันได้ระหว่างบล็อก (ดู format-notes.md)
        LEFT_X_MAX = 150   # x0 < 150 = คอลัมน์ MARKS & NOS (ซ้าย, ชิดขอบเดียวกับป้าย CONSIGNEE/CONT.NO./B/L NO.)
        body = [(t.strip(), x) for t, x in zip(blk[desc_start:end_i], blk_xs[desc_start:end_i])
                if t.strip() and t.strip() not in JUNK]
        # บรรทัดหมายเหตุ CARGO MOVEMENT (เช่นใต้ NOTIFY) ที่หลุดไปอยู่ระหว่าง CONSIGNEE ถึง CONT NO. ก็นับด้วย
        if notify_li is not None:
            body += [(blk[x].strip(), blk_xs[x]) for x in range(notify_li + 1, cont_li)
                     if mvnote_re.search(blk[x]) and '"' in blk[x]]
            notify = ' '.join(blk[x].strip() for x in range(notify_li + 1, cont_li)
                              if blk[x].strip() and not (mvnote_re.search(blk[x]) and '"' in blk[x]))
        movement = ''
        body2 = []
        for t, x in body:
            mv = mvnote_re.search(t) if '"' in t else None
            if mv:
                movement = (mv.group(1) or mv.group(2)).upper()
                t = re.sub(r'^"\s*"$', '', re.sub(r'\s+', ' ', mvnote_re.sub('', t)).strip())
                if not t.strip('" '):
                    continue
            body2.append((t, x))
        body = body2
        marks = ' '.join(t for t, x in body if x < LEFT_X_MAX)
        desc = ' '.join(t for t, x in body if x >= LEFT_X_MAX)
        combined = f'{marks} {desc}'.strip()
        # ยังตั้ง combined_text=True ไว้ (เทียบแบบ word-bag/ส้ม ไม่ใช่แดง) เพราะแม้แยกคอลัมน์ในเอกสาร
        # ENTER เองได้แม่นแล้ว แต่จุดตัด MARKS/DESCRIPTION ของ MANIFEST อาจไม่ตรงกับจุดตัดนี้เป๊ะ
        ENT_B[bl] = {'bl': bl, 'cons': cons, 'cont': cont, 'pkgs': cnt, 'pkgtype': pkgtype,
                     'gw': gw, 'meas': meas, 'marks': marks, 'desc': desc, 'combined_text': True,
                     **({'notify': notify} if notify else {}),
                     **({'movement_raw': movement} if movement else {}),
                     'status_raw': ent_annot.get(bl, {}).get('status', ''),
                     'transit_raw': ent_annot.get(bl, {}).get('transit', ''),
                     'dg': ent_annot.get(bl, {}).get('dg', '') or find_dg(combined),
                     'reefer': ent_annot.get(bl, {}).get('reefer', '') or find_temp(combined)}
    layout_b_trusted = _trusted(len(ENT_B), len(idx2))
    for bl, rec in ENT_B.items():
        rec['low_confidence'] = not layout_b_trusted
        ENT[bl] = rec   # layout B ทับ layout A ถ้าเจอ B/L เดียวกันทั้งสองวิธี (โครงสร้างเฉพาะกว่า A)

    # เลย์เอาต์แบบที่ 3 ("AMENDMENT" ของ Cargoport): ตารางจริงมีคอลัมน์ HB/L NO / MARKS & NUMBERS /
    # QUANTITY / DESCRIPTION / CONSIGNEE / GROSS WEIGHT+MEASUREMENT / D/O NO. แยกกันชัดเจนตามตำแหน่ง
    # x0 — แต่เลข B/L ย่อยถูกพิมพ์เป็น "เลขฐาน" กับ "ตัวอักษรต่อท้าย" คนละบรรทัดในคอลัมน์เดียวกัน
    # (เช่น 'HASL000000000000' บรรทัดหนึ่ง แล้ว 'A' อีกบรรทัดถัดมา) ไม่มี anchor 'B/L NO. :' หรือ
    # 'CONSIGNEE :' แบบ layout A/B เลย ต้องตรวจจาก x0 ของคอลัมน์ HB/L NO โดยตรง — ดู
    # parse_enter_layout_c() และ references/format-notes.md
    ENT_C = parse_enter_layout_c(doc, bl_re, ent_annot)
    layout_c_trusted = _trusted(ENT_C[1], ENT_C[2])
    for bl, rec in ENT_C[0].items():
        rec['low_confidence'] = not layout_c_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ 4 ("AMENDMENT" ของ AGN International Logistics): ตารางจริงมีเส้นคั่นคอลัมน์
    # ชัดเจนแบบเดียวกับ layout C (B/L CHANGE NO. / MARKS & NUMBERS / QUANTITY / DESCRIPTION /
    # CONSIGNEE / GROSS WEIGHT) แต่ต่างจาก C ตรงที่เลข B/L ย่อยพิมพ์เต็มบรรทัดเดียว (ไม่ตัดฐาน/ตัวอักษร
    # คนละบรรทัด) และมีคอลัมน์ CONSIGNEE ที่ซ้อน 'NOTIFY:' ไว้ใต้ชื่อผู้รับในคอลัมน์เดียวกัน — ดู
    # parse_enter_layout_d() และ references/format-notes.md
    ENT_D = parse_enter_layout_d(doc, bl_re, ent_annot)
    layout_d_trusted = _trusted(ENT_D[1], ENT_D[2])
    for bl, rec in ENT_D[0].items():
        rec['low_confidence'] = not layout_d_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ 6 ('INBOUND CARGO MANIFEST' ของ CMS Logistics): ดู parse_enter_layout_f()
    ENT_F = parse_enter_layout_f(doc, bl_re, ent_annot)
    layout_f_trusted = _trusted(ENT_F[1], ENT_F[2])
    for bl, rec in ENT_F[0].items():
        rec['low_confidence'] = not layout_f_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ 7 ('AMENDMENT OF MANIFEST' ของ DSV): หน้าละ 1 B/L — ดู parse_enter_layout_g()
    ENT_G = parse_enter_layout_g(doc, bl_re, ent_annot)
    layout_g_trusted = _trusted(ENT_G[1], ENT_G[2])
    for bl, rec in ENT_G[0].items():
        rec['low_confidence'] = not layout_g_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ 8 ('ATTACHED SHEETS' ของ MAC-NELS SHIPPING): ดู parse_enter_layout_h()
    ENT_H = parse_enter_layout_h(doc, bl_re, ent_annot)
    layout_h_trusted = _trusted(ENT_H[1], ENT_H[2])
    for bl, rec in ENT_H[0].items():
        rec['low_confidence'] = not layout_h_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ 9 ('AMENDMENT' ของ UNION WORLD — หัว B/L CHANGE NO. + คอลัมน์ HB/L NO): ทับผล
    # layout D ที่อ่านหัวตารางเดียวกันได้แต่ตำแหน่งคอลัมน์ผิด — ดู parse_enter_layout_i()
    ENT_I = parse_enter_layout_i(doc, bl_re, ent_annot)
    # layout C/fallback จับเลขฐานที่ขาดบรรทัดท้าย ('...1463' ของ '...14638A') เป็น B/L ขยะ — ตัดเฉพาะเลขที่เป็น
    # ส่วนต้นของ B/L ที่ layout I อ่านได้ (ENTER ที่รวมหลายฟอร์ม เช่น ENTER ชุดรวม ต้องเก็บ B/L ของฟอร์มอื่นไว้)
    _li_junk = lambda k: any(k != b and b.startswith(k) for b in ENT_I[0])
    for k in [k for k in ENT if _li_junk(k)]:
        del ENT[k]
    layout_i_trusted = _trusted(ENT_I[1], ENT_I[2])
    for bl, rec in ENT_I[0].items():
        rec['low_confidence'] = not layout_i_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ 10 ('AMENDMENT OF MANIFEST OF' ของ LX PANTOS): หน้าละ 1 B/L — ดู parse_enter_layout_j()
    ENT_J = parse_enter_layout_j(doc, bl_re, ent_annot)
    layout_j_trusted = _trusted(ENT_J[1], ENT_J[2])
    for bl, rec in ENT_J[0].items():
        rec['low_confidence'] = not layout_j_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ 11 ('AMENDMENT' ฟอร์ม FM-CSI-01 ของ UNITEX/Planet): หัว B/L CHANGE NO. + HB/L NO
    # แต่ CNTR NO./STATUS อยู่ในคอลัมน์ MARKS และเลข B/L แยก 2 บรรทัด ('HASLC0000000' + '9665A') — ดู parse_enter_layout_k()
    ENT_K = parse_enter_layout_k(doc, bl_re, ent_annot)
    _lk_junk = lambda k: any(k != b and b.startswith(k) for b in ENT_K[0])
    for k in [k for k in ENT if _lk_junk(k)]:
        del ENT[k]
    layout_k_trusted = _trusted(ENT_K[1], ENT_K[2])
    for bl, rec in ENT_K[0].items():
        rec['low_confidence'] = not layout_k_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ 12 (จดหมายแก้ MANIFEST ของ SINOTRANS): หน้าละ 1 B/L หัว 'MB/L NO. :' — ดู parse_enter_layout_l()
    ENT_L = parse_enter_layout_l(doc, bl_re, ent_annot)
    layout_l_trusted = _trusted(ENT_L[1], ENT_L[2])
    for bl, rec in ENT_L[0].items():
        rec['low_confidence'] = not layout_l_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ 13 ('IMPORT CARGO MANIFEST' ของ FREIGHT LINKS EXPRESS): ดู parse_enter_layout_m()
    ENT_M = parse_enter_layout_m(doc, bl_re, ent_annot)
    layout_m_trusted = _trusted(ENT_M[1], ENT_M[2])
    for bl, rec in ENT_M[0].items():
        rec['low_confidence'] = not layout_m_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ E ('CUSTOMS IMPORT MANIFEST' ของ Shipco Transport) — ดู parse_enter_layout_e()
    ENT_E = parse_enter_layout_e(doc, bl_re, ent_annot)
    layout_e_trusted = _trusted(ENT_E[1], ENT_E[2])
    if ENT_E[3]:    # ยอดรวมของเอกสาร Shipco รวมทุกตู้ในไฟล์ (ตู้ละ 1 ครั้ง) แทน regex ทั่วไปที่จับได้แค่เอกสารแรก
        declared = ENT_E[3]
    for bl, rec in ENT_E[0].items():
        rec['low_confidence'] = not layout_e_trusted
        ENT[bl] = rec

    # เลย์เอาต์แบบที่ N (ฟอร์ม D/O NO. ของ LEO GLOBAL LOGISTICS) — ดู parse_enter_layout_n()
    ENT_N = parse_enter_layout_n(doc, bl_re, ent_annot)
    _ln_junk = lambda k: any(k != b and b.startswith(k) for b in ENT_N[0])
    for k in [k for k in ENT if _ln_junk(k)]:
        del ENT[k]
    layout_n_trusted = _trusted(ENT_N[1], ENT_N[2])
    if ENT_N[3]:
        declared = ENT_N[3]
    for bl, rec in ENT_N[0].items():
        rec['low_confidence'] = not layout_n_trusted
        ENT[bl] = rec

    # เติมด้วยตัวอ่านสำรองทั่วไปสำหรับ B/L ที่ layout A/B/C/D ที่รู้จักหาไม่เจอ (ทั้งเอกสาร ไม่ใช่แค่ตอน
    # ENT ว่างเปล่าทั้งหมด) — เอกสารผสมหลาย layout ต้องพึ่ง fallback เฉพาะหน้าที่ไม่ตรงทั้ง 4 แบบ
    for bl, rec in parse_enter_generic(doc, bl_re, ent_annot).items():
        if bl not in ENT and not any(k.startswith(bl) or bl.startswith(k) for k in ENT) \
                and not _li_junk(bl) and not _lk_junk(bl) and not _ln_junk(bl):
            ENT[bl] = rec

    for rec in ENT.values():
        if not rec.get('_mv_local'):   # ค่าที่อ่านจากบล็อกของ B/L เอง (layout F) แม่นกว่าการผูกตามตำแหน่ง
            rec['movement_raw'] = ent_movement.get(rec['bl'], '') or rec.get('movement_raw', '')
    return ENT, declared


# ═══════════════ 2c) ENTER.pdf — เลย์เอาต์แบบที่ 3: ตาราง Cargoport 'AMENDMENT' ═══════════════
# คอลัมน์ (x0 โดยประมาณ, มี margin กันความคลาดเคลื่อนของฟอนต์/บรรทัด):
#   HB/L NO ~46   | MARKS & NUMBERS ~143 | QUANTITY ~277 | DESCRIPTION ~363 |
#   CONSIGNEE ~505 | GROSS WEIGHT ~605-635 | MEASUREMENT ~660-665 | D/O NO. ~708-720
_LC_BL_X_MAX = 95
_LC_MARKS_MAX, _LC_QTY_MAX, _LC_DESC_MAX, _LC_CONS_MAX, _LC_GW_MAX, _LC_MEAS_MAX = 240, 320, 470, 590, 650, 690
_LC_PKG_RE = re.compile(r'^([\d,]+)\s+([A-Za-z].*)$')


def parse_enter_layout_c(doc, bl_re, ent_annot):
    """คืน (records:dict[bl->rec], n_success, n_anchor).
       เลย์เอาต์นี้ไม่มี anchor คำ ('B/L NO. :' ฯลฯ) เหมือน layout A/B — คอลัมน์ HB/L NO คือคอลัมน์
       ซ้ายสุดของตาราง (x0 < 95) แต่ละบล็อกพิมพ์เลข B/L ฐานเต็ม แล้วถ้ามีบล็อกย่อยจะพิมพ์ตัวอักษร
       ต่อท้าย 1 ตัวเป็นอีกบรรทัดถัดมาในคอลัมน์เดียวกัน (บล็อกฐานที่ไม่มีตัวต่อท้ายจะไม่มีบรรทัดนี้).
       ไม่มีคอลัมน์ CONTAINER แยกต่อแถว (ของ LCL รวมกันในตู้เดียว) — เลขตู้พิมพ์ครั้งเดียวที่ป้าย
       'CONT NO.' ในหัวเอกสาร ใช้ค่านี้กับทุก B/L ย่อย. STATUS ก็มักพิมพ์ครั้งเดียวท้ายตาราง
       (แถว TOTAL) ครอบคลุมทั้งฉบับแทนที่จะพิมพ์ซ้ำทุกบล็อก."""
    # การ์ดกัน false-positive: anchor (x0<95 + bl_re) ตรงกับเลข B/L ชิดซ้ายของ layout A/B ได้ จนทับข้อมูลถูกด้วยข้อมูลมั่ว
    # layout C จริงต้องมีหัวตาราง 'MARKS & NUMBERS' และ 'HB/L NO' (ดู references/format-notes.md)
    full_text_upper = '\n'.join(doc[p].get_text() for p in range(doc.page_count)).upper()
    if 'MARKS & NUMBERS' not in full_text_upper or 'HB/L NO' not in full_text_upper:
        return {}, 0, 0
    # เลขตู้ระดับเอกสาร: หาแถวป้าย 'CONT NO.' แล้วอ่านค่าที่อยู่แถวเดียวกันทางขวา (ก่อนตาราง B/L)
    master_cont = ''
    lines0 = [(l['bbox'][1], l['bbox'][0], ''.join(s['text'] for s in l['spans']).strip())
              for b in doc[0].get_text('dict')['blocks'] for l in b.get('lines', [])]
    lines0 = [x for x in lines0 if x[2]]
    cont_lbl = next(((y, x) for y, x, t in lines0 if re.match(r'^CONT\s*NO\.?$', t, re.I)), None)
    if cont_lbl:
        ly, lx = cont_lbl
        val = next((t for y, x, t in lines0 if abs(y - ly) < 3 and x > lx), '')
        cm = CONT_RE.search(val)
        master_cont = cm.group(0) if cm else ''

    ENT, n_anchor, summary_lines = {}, 0, []
    for p in range(doc.page_count):
        pg = doc[p]
        raw, hit_total = [], False
        for b in pg.get_text('dict')['blocks']:
            for l in b.get('lines', []):
                t = ''.join(s['text'] for s in l['spans']).strip()
                if not t or _PAGELN.match(t):
                    continue
                if hit_total:
                    summary_lines.append(t)   # แถวยอดรวม/STATUS ท้ายตาราง — เก็บไว้ใช้แยกต่างหาก
                    continue
                if t.upper() == 'TOTAL':
                    hit_total = True
                    summary_lines.append(t)
                    continue
                raw.append((l['bbox'][1], l['bbox'][0], t))
        raw.sort(key=lambda x: (round(x[0], 1), x[1]))

        starts = []   # (bl, raw_index ที่บล็อกเริ่ม)
        idxs = [i for i, (_, x, t) in enumerate(raw)
                if x < _LC_BL_X_MAX and (bl_re.match(t) or re.fullmatch(r'[A-Z]', t))]
        k = 0
        while k < len(idxs):
            i0 = idxs[k]
            base = raw[i0][2]
            if not bl_re.match(base):
                k += 1
                continue
            n_anchor += 1
            bl = base
            if k + 1 < len(idxs):
                letter = raw[idxs[k + 1]][2]
                if re.fullmatch(r'[A-Z]', letter) and bl_re.match(base + letter):
                    bl = base + letter
                    k += 1
            starts.append((bl, i0))
            k += 1

        for si, (bl, i0) in enumerate(starts):
            end_i = starts[si + 1][1] if si + 1 < len(starts) else len(raw)
            body = [(x, t) for _, x, t in raw[i0:end_i] if x >= _LC_BL_X_MAX]
            marks = ' '.join(t for x, t in body if x < _LC_MARKS_MAX)
            qty_line = next((t for x, t in body if _LC_MARKS_MAX <= x < _LC_QTY_MAX), '')
            desc = ' '.join(t for x, t in body if _LC_QTY_MAX <= x < _LC_DESC_MAX)
            cons = ' '.join(t for x, t in body if _LC_DESC_MAX <= x < _LC_CONS_MAX)
            gw_txt = ' '.join(t for x, t in body if _LC_CONS_MAX <= x < _LC_GW_MAX)
            meas_txt = ' '.join(t for x, t in body if _LC_GW_MAX <= x < _LC_MEAS_MAX)
            do_txt = ' '.join(t for x, t in body if x >= _LC_MEAS_MAX)
            pm = _LC_PKG_RE.match(qty_line)
            cnt = int(pm.group(1).replace(',', '')) if pm else None
            pkgtype = pm.group(2).strip() if pm else ''
            combined = f'{marks} {desc}'
            rec = ent_annot.get(bl, {})
            ENT[bl] = {'bl': bl, 'cons': cons, 'cont': master_cont, 'pkgs': cnt, 'pkgtype': pkgtype,
                       'gw': num(gw_txt), 'meas': num(meas_txt), 'marks': marks, 'desc': desc,
                       'status_raw': rec.get('status', ''), 'transit_raw': rec.get('transit', ''),
                       'dg': rec.get('dg', '') or find_dg(combined),
                       'reefer': rec.get('reefer', '') or find_temp(combined), '_do': do_txt}

    # STATUS มักพิมพ์ครั้งเดียวท้ายตาราง (แถว TOTAL) ครอบคลุมทั้งฉบับ ไม่ได้ซ้ำทุกบล็อก — ใช้เป็นค่า
    # ตั้งต้นเฉพาะ B/L ที่ยังไม่มี status_raw ของตัวเอง (เช่น จาก FreeText annotation เฉพาะจุด)
    summary_txt = ' '.join(summary_lines)
    sm = re.search(r'STATUS\s*:?\s*([A-Z/]+)', summary_txt, re.I)
    if sm:
        for rec in ENT.values():
            if not rec['status_raw']:
                rec['status_raw'] = sm.group(1).strip()
    return ENT, len(ENT), n_anchor


# ═══════════ 2d) ENTER.pdf — เลย์เอาต์แบบที่ 4: ตาราง AGN International Logistics 'AMENDMENT' ═══════════
# คอลัมน์ (x0 โดยประมาณ, มี margin กันความคลาดเคลื่อนของฟอนต์/บรรทัด):
#   B/L CHANGE NO. ~38-71 | MARKS & NUMBERS ~182 | QUANTITY ~324 | DESCRIPTION ~395-435 |
#   CONSIGNEE (+ 'NOTIFY:' ซ้อนอยู่ใต้ชื่อผู้รับในคอลัมน์เดียวกัน) ~549-593 | GROSS WEIGHT (KGS แล้ว
#   CBM คนละบรรทัด) ~727-765
_LD_BL_X_MAX = 95
_LD_MARKS_MAX, _LD_QTY_MAX, _LD_DESC_MAX, _LD_CONS_MAX = 300, 390, 545, 710
# ฟอร์ม AMENDMENT ของ H.I.T. INTERCON (Handle Inter, [FM-CS-01-05]) หัวตารางเหมือน AGN แต่คอลัมน์ขยับซ้าย:
#   MARKS ~166 | QUANTITY ~308 | DESCRIPTION ~383 | CONSIGNEE ~535 | GROSS WEIGHT ~704-749
# ถ้าใช้ขอบของ AGN — DESCRIPTION ตกไปอยู่ QUANTITY และชื่อผู้รับตกไปอยู่ DESCRIPTION
# ขอบวัดเมื่อหัว 'QUANTITY' อยู่ที่ x=312.6 — บางไฟล์ทั้งหน้าเลื่อนซ้าย ~6pt (หน้า Handle ใน ENTER ชุดรวม) จึงเลื่อนตามหัวนี้
_LD_HANDLE_EDGES = (300, 375, 530, 700)
_LD_HANDLE_QTY_X = 312.6
# เช็คทีละหน้าจากรหัสฟอร์มท้ายหน้า (มีทุกหน้า; ชื่อบริษัทมีแค่หน้าแรก) — ENTER ชุดรวม (ENTER ชุดรวม) มีหน้า
# Handle ปนกับหน้า AGN ในไฟล์เดียว จึงห้ามเหมาทั้งไฟล์
_LD_HANDLE_RE = re.compile(r'\[FM-CS-01-05\]')
_LD_HDR_RE = re.compile(r'^B\s*/\s*L\s*CHANGE\s*NO\.?$', re.I)
_LD_QTY_RE = re.compile(r'^([\d,]+)\s+(.*)$')
# ฟอนต์ไทยบางไฟล์ของ AGN ถอดข้อความออกมาเป็นอักขระแทน (เช่น '*** เร=งเป@ดตCDเขDาโกดIงด=วน ***' =
# 'เร่งเปิดตู้เข้าโกดังด่วน') — แปลงกลับเฉพาะข้อความ STATUS ที่หัวเอกสาร (มีอักษรไทยปนอยู่) เท่านั้น
_LD_TH_FIX = str.maketrans({'=': '่', '@': 'ิ', 'C': 'ู', 'D': '้', 'I': 'ั'})


def _page_lines(page):
    """คืน [(y, x, text)] ของทุกบรรทัดในหน้า — ถ้าข้อความทั้งหน้าถูกวาดแบบหมุน 90° (หน้า portrait แต่
       เนื้อหาเป็นแนวนอน, page.rotation ยังเป็น 0 — พบใน ENTER ของ AGN บางไฟล์) จะหมุนพิกัดกลับให้เป็น
       แนวอ่านปกติก่อน ไม่งั้นคอลัมน์ตาม x0 จะสลับเป็นแนว y ทั้งหมด."""
    # พิกัดข้อความของ PyMuPDF อยู่บนหน้า "ก่อนหมุน" เสมอ — ต้องใช้ขนาด mediabox ไม่ใช่ page.rect ที่หมุนตาม
    # /Rotate แล้ว (ไฟล์ AGN บางไฟล์ตั้ง /Rotate 90 ด้วย นอกเหนือจากวาดข้อความแนวตั้ง — 2026-11-06)
    W, H = page.mediabox.width, page.mediabox.height
    lines = [l for b in page.get_text('dict')['blocks'] for l in b.get('lines', [])]
    dirs = Counter(tuple(round(v) for v in l['dir']) for l in lines)
    rot = dirs.most_common(1)[0][0] if dirs else (1, 0)
    out = []
    for l in lines:
        t = ''.join(s['text'] for s in l['spans']).strip()
        if not t:
            continue
        x0, y0, x1, y1 = l['bbox']
        if rot == (0, -1):      # ข้อความวิ่งจากล่างขึ้นบน → หมุนตามเข็ม 90°
            out.append((x0, H - y1, t))
        elif rot == (0, 1):     # ข้อความวิ่งจากบนลงล่าง → หมุนทวนเข็ม 90°
            out.append((W - x1, y0, t))
        else:
            out.append((y0, x0, t))
    return out


# ═══════════ 2f) ENTER.pdf — เลย์เอาต์แบบที่ 6: 'INBOUND CARGO MANIFEST' ของ CMS Logistics ═══════════
# หน้า 1 เป็นจดหมายปะหน้า (ยอดรวม + 'AS PER ATTACHED SHEET') หน้าถัดไปเป็นตารางแนวตั้ง A4 ต่อบล็อก:
#   [Marks and Numbers ~42 | No. of Pkgs ~160 | Description ~262 | Weight and Meas ~488 (KGS. แล้ว CBM)]
#   'CONSIGNEE : <ชื่อ>' (ค่า x0 ~108) + 'D/O No. <เลข B/L>' (x0 ~411) แถวเดียวกัน
#   'CNTR NO: <เลขตู้>/<ขนาด>'  ← จบบล็อก
# บล็อกเริ่มหลังแถว CNTR NO: ของบล็อกก่อน (หรือหลังหัวตาราง). STATUS มักเป็น FreeText ครั้งเดียว
# ครอบคลุมทั้งฉบับ ('เปิดตู้เข้าโกดัง-ทุกBL') เหมือน layout E.
_LF_DO_RE = re.compile(r'^D\s*/\s*O\s*No\s*\.?\s*', re.I)   # 'D/O No.' หรือ 'D / O No .'
_LF_CONT_LINE = re.compile(r"^[A-Z]{4}\d{7}\s*/\s*\d{2}'")      # M INTER: ตู้ที่ 2.. ของ B/L ใต้แถว CNTR NO:
_LF_STATUS_LINE = re.compile(r'^\*+\s*STATUS\s*:\s*(.+?)\s*\*+$', re.I)   # M INTER: '** STATUS: CY/CY **'
_LF_MARKS_MAX, _LF_PKG_MAX, _LF_DESC_MAX = 155, 255, 480
_LF_CONS_VAL_MAX = 400


def parse_enter_layout_f(doc, bl_re, ent_annot):
    """คืน (records:dict[bl->rec], n_success, n_anchor)."""
    full_text_upper = '\n'.join(doc[p].get_text() for p in range(doc.page_count)).upper()
    if not re.search(r'INBOUND\s+CARGO\s+MANIFEST', full_text_upper) or \
            not re.search(r'D\s*/\s*O\s*NO\s*\.', full_text_upper):
        return {}, 0, 0

    global_status = ''
    for rec in ent_annot.values():
        st = rec.get('status', '')
        gm = re.search(r'^(.*?)[\s\-]*(?:ทุก\s*B\s*/?\s*L|ALL\s*B\s*/?\s*L|EVERY\s*B\s*/?\s*L)\b', st, re.I)
        if gm:
            global_status = gm.group(1).strip() or st.strip()
            break
    # FreeText ที่พิมพ์ไว้ "ใต้" บรรทัด TOTAL QUANTITY (ท้ายเอกสาร ไม่อยู่เหนือบล็อกใด) = คำสั่ง STATUS ของทั้งฉบับ
    # (THE M CORP: 'เปิดตู้เข้าโกดัง' ใต้ยอดรวมหน้าสุดท้าย) — ไม่งั้นจะถูกผูกกับ B/L บนสุดของหน้าตัวเดียว
    if not global_status:
        for p in range(doc.page_count):
            pg = doc[p]
            tot = [l['bbox'][1] for b in pg.get_text('dict')['blocks'] for l in b.get('lines', [])
                   if re.match(r'^TOTAL\s+QUANTITY\b', ''.join(s['text'] for s in l['spans']).strip(), re.I)]
            if not tot:
                continue
            for a in (pg.annots() or []):
                txt = re.sub(r'\s+', ' ', a.info.get('content', '') or '').strip()
                if a.type[1] == 'FreeText' and txt and a.rect.y0 > min(tot) and \
                        not (DG_RE.search(txt) or TRANSIT_RE.search(txt) or
                             re.search(r'REEFER|TEMP|อุณหภูมิ|NOTIFY', txt, re.I)):
                    global_status = txt
                    break

    ENT, n_anchor = {}, 0
    # บล็อกที่ตัดข้ามหน้า: แถวสินค้า (marks/pkgs/desc/weight) อยู่ท้ายหน้าหนึ่ง แต่แถว CONSIGNEE/D/O No./
    # CNTR NO: ของมันไปพิมพ์ต้นหน้าถัดไป — เก็บแถวที่เหลือหลัง CNTR NO: สุดท้ายของหน้าไว้ (carry) แล้ว
    # ยกไปต่อหน้าบล็อกแรกของหน้าถัดไป (y ติดลบให้เรียงอยู่ก่อนเนื้อหาของหน้าใหม่)
    carry = []
    for p in range(doc.page_count):
        items = [(l['bbox'][1], l['bbox'][0], ''.join(s['text'] for s in l['spans']).strip())
                 for b in doc[p].get_text('dict')['blocks'] for l in b.get('lines', [])]
        # ท้ายหน้า 'Print(ed) Date/Time:' + วันที่ (Penanshin พิมพ์วันที่เป็นข้อความแยก) และ ':' ลอย ๆ ของป้าย ไม่ใช่เนื้อหา
        foot_y = min((y for y, x, t in items if re.match(r'^Print(?:ed)?\s+Date', t, re.I)), default=1e9)
        items = sorted(x for x in items if x[2] and x[2] != ':' and x[0] < foot_y - 3)
        hdr_y = next((y for y, x, t in items if re.match(r'^Marks\s+and\s+Numbers$', t, re.I)), None)
        if hdr_y is None:
            carry = []
            continue
        # ขอบซ้ายคอลัมน์ Weight and Meas ต่างกันตามฟอร์ม (CMS ~488, Penanshin ~460) — อ่านจากหัวตารางของหน้า
        wx = next((x for y, x, t in items if abs(y - hdr_y) < 3 and re.match(r'^Weight\b', t, re.I)), None)
        desc_max = (wx - 5) if wx is not None else _LF_DESC_MAX
        items = carry + [(y, x, t) for y, x, t in items if y > hdr_y + 2]
        carry = []
        # Penanshin: ป้าย 'CONSIGNEE [n]' / 'CTRN NO' / ยอดรวม 'TOTAL PKGS:' (CMS: 'CONSIGNEE' / 'CNTR NO:' / 'TOTAL QUANTITY')
        tot_y = min((y for y, x, t in items if re.match(r'^TOTAL\s+(?:QUANTITY|PKGS)\b', t, re.I)), default=1e9)
        cons_rows = [y for y, x, t in items if x < 60 and re.match(r'^CONSIGNEE(?:\s*\[\d+\])?\s*:?$', t, re.I)]
        cntr_rows = [y for y, x, t in items if x < 60 and re.match(r'^C(?:NTR|TRN)\s*NO\s*:?$', t, re.I)]
        # แถว CONSIGNEE จริงของบล็อกต้องมีแถว CNTR NO ของตัวเองตามมาก่อนเจอ CONSIGNEE แถวถัดไป — 'CONSIGNEE:'
        # ที่เป็นส่วนหนึ่งของ MARKS (Eastern Air: 'SHIPPER : ESA' / 'CONSIGNEE:' / 'J & U COMPANY LIMITED' ใน marks)
        # ไม่ใช่หัวบล็อก ถ้านับเป็นหัวบล็อก เนื้อหาทั้งบล็อกจะถูกกินหายไปทั้ง B/L
        cons_rows = [cy for i, cy in enumerate(cons_rows)
                     if any(cy < y < (cons_rows[i + 1] if i + 1 < len(cons_rows) else 1e9) for y in cntr_rows)]
        # M INTER-CORP: B/L หลายตู้ พิมพ์ตู้ถัดไปเป็นบรรทัดใต้แถว CNTR NO: ('HALU0000000/20'/7PALLETS/...KGS/...CBM')
        # ผูกกับแถว CNTR NO ด้านบนที่ใกล้สุด และเอาออกจาก items — ไม่งั้นไปปนใน MARKS ของบล็อกถัดไป
        extra_cont = {}
        if cntr_rows:
            keep = []
            for y, x, t in items:
                above = [cy_ for cy_ in cntr_rows if cy_ < y - 2]
                if x > 60 and above and _LF_CONT_LINE.match(t) and not any(abs(y - cy_) < 3 for cy_ in cntr_rows):
                    extra_cont.setdefault(max(above), []).extend(CONT_RE.findall(t))
                else:
                    keep.append((y, x, t))
            items = keep
        start = -1e9
        last_end = max(cntr_rows, default=-1e9)
        if tot_y == 1e9:
            carry = [(y - 2000, x, t) for y, x, t in items if y > last_end + 2]
        for cy in cons_rows:
            n_anchor += 1
            row = [(x, t) for y, x, t in items if abs(y - cy) < 3]
            do = next((t for x, t in row if _LF_DO_RE.match(t)), '')
            bl = _LF_DO_RE.sub('', do).strip()
            ny = min((y for y in cntr_rows if y > cy), default=None)
            # Penanshin: 'D/O No.' กับเลข B/L เป็นคนละข้อความ และอยู่แถว CTRN NO (ไม่ใช่แถว CONSIGNEE) —
            # หาเลข B/L ในช่วงตั้งแต่แถว CONSIGNEE ถึงแถวเลขตู้ ทางขวาของหน้า
            if not bl_re.match(bl):
                band_end = (ny if ny is not None else cy) + 3
                bl = next((t.split()[0] for y, x, t in items
                           if cy - 3 <= y < band_end and x >= _LF_CONS_VAL_MAX - 30 and bl_re.match(t)), bl)
            # ชื่อผู้รับอาจยาวหลายบรรทัด (Penanshin พิมพ์ชื่อ+ที่อยู่ใต้กันจนถึงแถว CTRN NO)
            cons_end = (ny - 2) if ny is not None else cy + 3
            cons = ' '.join(t for y, x, t in items if cy - 3 <= y < cons_end and 105 <= x < _LF_CONS_VAL_MAX - 30
                            and t != ':' and not _LF_DO_RE.match(t) and not bl_re.match(t))
            cont = ''
            if ny is not None:
                cval = ' '.join(t for y, x, t in items if abs(y - ny) < 3 and x > 60)
                cm = CONT_RE.search(cval)
                cont = cm.group(0) if cm else ''
                if extra_cont.get(ny):
                    cont = ', '.join(dict.fromkeys(([cont] if cont else []) + extra_cont[ny]))
            body = [(y, x, t) for y, x, t in items if start <= y < cy - 2 and y < tot_y]
            start = (ny if ny is not None else cy) + 2
            if not bl_re.match(bl):
                continue
            marks = ' '.join(t for y, x, t in body if x < _LF_MARKS_MAX)
            qty_line = next((t for y, x, t in body if _LF_MARKS_MAX <= x < _LF_PKG_MAX), '')
            # M INTER-CORP พิมพ์ '** STATUS: CY/CY **' ในช่อง DESCRIPTION — เป็น STATUS ไม่ใช่รายละเอียดสินค้า
            desc_lines, printed_status = [], ''
            for y, x, t in body:
                if _LF_PKG_MAX <= x < desc_max:
                    sm = _LF_STATUS_LINE.match(t)
                    if sm:
                        printed_status = sm.group(1).strip()
                    else:
                        desc_lines.append(t)
            desc = ' '.join(desc_lines)
            wm = [t for y, x, t in body if x >= desc_max]
            gw = next((num(t) for t in wm if 'KG' in t.upper()), None)
            meas = next((num(t) for t in wm if 'CBM' in t.upper() or 'M3' in t.upper()), None)
            mq = re.match(r'^([\d,]+)\s+(.*)$', qty_line)
            pkgs = int(mq.group(1).replace(',', '')) if mq else None
            pkgtype = mq.group(2).strip() if mq else ''
            rec = ent_annot.get(bl, {})
            combined = f'{marks} {desc}'.strip()
            # 'CARGO MOVEMENT: L' / 'CARGO MOVEMENT: 7' พิมพ์อยู่ในบล็อกสินค้าของ B/L เอง (เหนือแถว D/O No.) —
            # ตัวสแกนรวมใน parse_enter() ผูกกับ B/L "ด้านบน" ซึ่งผิดสำหรับฟอร์มนี้ และไม่รับเครื่องหมาย ':'
            mvm = re.search(r'CARGO\s*MOVEMENT\s*:?\s*([0-9A-Za-z][0-9A-Za-z\-]*)', combined, re.I)
            ENT[bl] = {
                'bl': bl, 'cons': cons.strip(), 'cont': cont, 'pkgs': pkgs, 'pkgtype': pkgtype,
                'gw': gw, 'meas': meas, 'marks': marks.strip(), 'desc': desc.strip(),
                'status_raw': rec.get('status', '') or global_status or printed_status,
                'transit_raw': rec.get('transit', '') or (combined if TRANSIT_RE.search(combined) else ''),
                'dg': rec.get('dg', '') or find_dg(combined),
                'reefer': rec.get('reefer', '') or find_temp(combined),
                'movement_raw': mvm.group(1).upper() if mvm else '', '_mv_local': bool(mvm),
            }
    # annotation 'ทุกBL' ที่ถูกผูกกับ B/L ใกล้สุดตัวเดียว — ตัดคำกำกับขอบเขตออกให้เหลือแต่คำสั่ง STATUS
    if global_status:
        for rec in ENT.values():
            if re.search(r'ทุก\s*B\s*/?\s*L|ALL\s*B\s*/?\s*L|EVERY\s*B\s*/?\s*L', rec['status_raw'], re.I):
                rec['status_raw'] = global_status
    return ENT, len(ENT), n_anchor


# ═══════════ 2g) ENTER.pdf — เลย์เอาต์แบบที่ 7: 'AMENDMENT OF MANIFEST' ของ DSV ═══════════
# หน้าละ 1 B/L (A4 แนวตั้ง). หัวเอกสาร: 'Consignee' (x~33) ชื่ออยู่บรรทัดถัดลงมา จนถึง 'Notify party';
# 'B/L CHANGED:' (x~260) เลข B/L ย่อยอยู่แถวเดียวกันที่ x~375; 'STATUS: "..." CY ...' (x~292, y~367).
# ตารางสินค้าใต้หัว 'Mark & Numbers' / 'PKGS TYPE' / 'DESCRIPTION OF GOODS' / 'WT & DIMS':
#   Marks x<175 | Pkgs 175-255 ('40   Carton') | Desc 255-495 | KGS แล้ว CBM x>=495
# บรรทัดเลขตู้ 'SKHU0000000 / 40'HC' อยู่ท้ายคอลัมน์ Desc — แยกออกเป็น cont ไม่นับเป็น desc.
# ตัดท้ายหน้าที่ 'DSV Standard Terms and Conditions'.
_LG_MARKS_MAX, _LG_PKG_MAX, _LG_DESC_MAX = 175, 255, 495
_LG_CONT_LINE = re.compile(r'^[A-Z]{4}\d{7}\s*/\s*\d{2}\'?\s*[A-Z]{0,2}\s*$')


def parse_enter_layout_g(doc, bl_re, ent_annot):
    """คืน (records:dict[bl->rec], n_success, n_anchor)."""
    full_text_upper = '\n'.join(doc[p].get_text() for p in range(doc.page_count)).upper()
    if 'AMENDMENT OF MANIFEST' not in full_text_upper or 'B/L CHANGED' not in full_text_upper:
        return {}, 0, 0
    ENT, n_anchor = {}, 0
    for p in range(doc.page_count):
        items = sorted((y, x, t) for y, x, t in _page_lines(doc[p]))
        lbl = next(((y, x) for y, x, t in items if re.match(r'^B/L\s*CHANGED\s*:?$', t, re.I)), None)
        if not lbl:
            continue
        n_anchor += 1
        bl = next((t.split()[0] for y, x, t in items if abs(y - lbl[0]) < 3 and x > lbl[1] + 20
                   and bl_re.match(t)), '')
        if not bl_re.match(bl):
            # [bundle-enter-check] ช่อง B/L CHANGED ว่าง — เลข B/L อยู่ที่ 'MB/L NUMBER :' แทน (SAWASDEE VEGA 2614S)
            mlb = next(((y, x) for y, x, t in items if re.match(r'^MB/L\s*NUMBER\s*:?$', t, re.I)), None)
            if mlb:
                bl = next((t.split()[0] for y, x, t in items if abs(y - mlb[0]) < 3 and x > mlb[1] + 20
                           and bl_re.match(t)), '')
        if not bl_re.match(bl):
            continue
        foot_y = min((y for y, x, t in items if re.match(r'^DSV Standard Terms', t, re.I)), default=1e9)
        cy = next((y for y, x, t in items if x < 100 and t.lower() == 'consignee'), None)
        ny = next((y for y, x, t in items if x < 100 and t.lower().startswith('notify party')), None)
        cons = ' '.join(t for y, x, t in items if cy is not None and ny is not None
                        and cy + 3 < y < ny - 2 and x < 250) if cy is not None else ''
        status = next((t for y, x, t in items if re.match(r'^STATUS\s*:', t, re.I)), '')
        status = re.sub(r'^STATUS\s*:\s*', '', status, flags=re.I).replace('"', ' ')
        status = re.sub(r'\s+', ' ', status).strip()
        hdr_y = next((y for y, x, t in items if re.match(r'^Mark\s*&\s*Numbers$', t, re.I)), None)
        if hdr_y is None:
            continue
        body = [(y, x, t) for y, x, t in items if hdr_y + 5 < y < foot_y - 3]
        marks = ' '.join(t for y, x, t in body if x < _LG_MARKS_MAX)
        qty_line = next((t for y, x, t in body if _LG_MARKS_MAX <= x < _LG_PKG_MAX), '')
        desc_lines = [t for y, x, t in body if _LG_PKG_MAX <= x < _LG_DESC_MAX]
        cont = ''
        for t in desc_lines:
            if _LG_CONT_LINE.match(t):
                cm = CONT_RE.search(t)
                cont = cm.group(0) if cm else cont
        desc = ' '.join(t for t in desc_lines if not _LG_CONT_LINE.match(t))
        wm = [t for y, x, t in body if x >= _LG_DESC_MAX]
        gw = next((num(t) for t in wm if 'KG' in t.upper()), None)
        meas = next((num(t) for t in wm if 'CBM' in t.upper() or 'M3' in t.upper()), None)
        mq = re.match(r'^([\d,]+)\s+(.*)$', qty_line)
        pkgs = int(mq.group(1).replace(',', '')) if mq else None
        pkgtype = mq.group(2).strip() if mq else ''
        rec = ent_annot.get(bl, {})
        combined = f'{marks} {desc}'.strip()
        ENT[bl] = {
            'bl': bl, 'cons': cons.strip(), 'cont': cont, 'pkgs': pkgs, 'pkgtype': pkgtype,
            'gw': gw, 'meas': meas, 'marks': marks.strip(), 'desc': desc.strip(),
            'status_raw': rec.get('status', '') or status,
            'transit_raw': rec.get('transit', '') or (combined if TRANSIT_RE.search(combined) else ''),
            'dg': rec.get('dg', '') or find_dg(combined),
            'reefer': rec.get('reefer', '') or find_temp(combined),
        }
    return ENT, len(ENT), n_anchor


# ═══════════ 2j) ENTER.pdf — เลย์เอาต์แบบที่ 10: 'AMENDMENT OF MANIFEST OF' ของ LX PANTOS ═══════════
# หน้าละ 1 B/L (ลูกค้ามักส่งไฟล์ละ 1 หน้า — รวมเป็น PDF เดียวก่อนรัน). ต่อหน้า:
#   'B/L NO.' (x~40) ': HASL000000000000' (x~88, ขึ้นต้นด้วย ': ')
#   หัว 'MARK' (x~40) / 'NO PACKAGES' (x~200) / 'DESCRIPTION OF GOODS' (x~340)
#   แถวสินค้า: marks x<195 | '10 PACKAGES' 195–335 | desc ≥335
#   แถว '(W:' : G.W. '8,086.000' อยู่ระหว่าง '(W:' กับ 'KGS./M :' และ MEAS '8.000' อยู่ก่อน 'CBM.)'
#   'TOTAL' / 'CONSIGNEE' / 'NOTIFY PARTY' / 'SHIPPER' / 'CONTAINER NO' / 'STATUS' : ค่าอยู่ x≥130
# STATUS เช่น '***CY ลากตู้*** D/O รับแหลมฉบัง'. NOTIFY 'SAME AS ABOVE' = ผู้รับรายเดียวกัน.
_LJ_MARKS_MAX, _LJ_PKG_MAX = 195, 335


def parse_enter_layout_j(doc, bl_re, ent_annot):
    """คืน (records:dict[bl->rec], n_success, n_anchor)."""
    full_text_upper = '\n'.join(doc[p].get_text() for p in range(doc.page_count)).upper()
    if 'LX PANTOS' not in full_text_upper or 'AMENDMENT OF MANIFEST OF' not in full_text_upper:
        return {}, 0, 0
    ENT, n_anchor = {}, 0
    for p in range(doc.page_count):
        items = sorted((y, x, t) for y, x, t in _page_lines(doc[p]))
        lbl = next(((y, x) for y, x, t in items if x < 80 and re.match(r'^B/L\s*NO\.?$', t, re.I)), None)
        hdr_y = next((y for y, x, t in items if x < 80 and t.upper() == 'MARK'), None)
        w_row = next(((y, x) for y, x, t in items if t.upper().startswith('(W:')), None)
        if not lbl or hdr_y is None or not w_row:
            continue
        n_anchor += 1
        bl = next((re.sub(r'^:\s*', '', t).split()[0] for y, x, t in items
                   if abs(y - lbl[0]) < 3 and x > lbl[1] + 20 and re.sub(r'^:\s*', '', t)), '')
        if not bl_re.match(bl):
            continue

        def val(label):
            # x < 100: ป้าย CONSIGNEE เยื้องขวา (x 83) — SWIC 2026-12-24
            ly = next((y for y, x, t in items if x < 100 and re.match(rf'^{label}\s*:?$', t, re.I)), None)
            if ly is None:
                return ''
            v = ' '.join(t for y, x, t in items if abs(y - ly) < 4 and x >= 130 and t != ':')
            # ค่าที่พิมพ์สูงกว่าป้าย ~6pt (': *** ลากตู้ ***' เหนือ 'STATUS :' — KMBK หน้า 16) ใส่ไว้หน้าค่าที่อยู่แนวเดียวกัน
            up = ' '.join(t for y, x, t in items if 4 <= ly - y < 8 and x >= 130 and t.startswith(':')
                          and not any(abs(y2 - y) < 3 and x2 < 80 for y2, x2, t2 in items))
            return (up + ' ' + v).strip() if up else v

        body = [(y, x, t) for y, x, t in items if hdr_y + 5 < y < w_row[0] - 3]
        # เส้นแบ่งคอลัมน์จากหัวตารางจริง (KMBK 2026-12-04: DESCRIPTION OF GOODS อยู่ x312 ไม่ใช่ x340 → DESC หาย)
        hx = {t.upper(): x for y, x, t in items if abs(y - hdr_y) < 3}
        mmax = min(_LJ_MARKS_MAX, hx.get('NO PACKAGES', 1e9) - 5)
        pmax = min(_LJ_PKG_MAX, hx.get('DESCRIPTION OF GOODS', 1e9) - 5)
        # [bundle-enter-check] จำนวนชิดขวาเลยหัว 'NO PACKAGES' ไปทางซ้าย ('123' x192 / หัว x210 — SWVG VN 2026-12-18 หน้า 36)
        # → ตัวเลขล้วนที่อยู่ติดขอบคอลัมน์ (ห่าง ≤ 45pt) และมีข้อความในคอลัมน์จำนวนแถวเดียวกัน = จำนวน ไม่ใช่ MARKS
        _qrow = [y for y, x, t in body if mmax <= x < pmax]
        body = [(y, (mmax if (mmax - 45 <= x < mmax and re.fullmatch(r'[\d,]+', t.strip())
                              and any(abs(y - qy) < 3 for qy in _qrow)) else x), t) for y, x, t in body]
        marks = ' '.join(t.strip() for y, x, t in body if x < mmax)
        # [bundle-enter-check] จำนวนกับชนิดหีบห่อเป็น 2 ข้อความที่ y ต่างกันเล็กน้อย ('CARTONS' y346.5 มาก่อน '3' y347.2
        # — SWVG 2026-12-17 หน้า 12, 38 ได้แค่ 'CARTONS') → รวมทุกข้อความในคอลัมน์ที่อยู่แถวเดียวกัน เรียงซ้าย→ขวา
        _q0 = next(((y, x, t) for y, x, t in body if mmax <= x < pmax), None)
        qty_line = ' '.join(t.strip() for y, x, t in sorted((it for it in body if mmax <= it[1] < pmax
                                                              and abs(it[0] - _q0[0]) < 3), key=lambda it: it[1])) if _q0 else ''
        desc = ' '.join(t.strip() for y, x, t in body if x >= pmax)
        wrow = sorted((x, t) for y, x, t in items if abs(y - w_row[0]) < 4)
        kgs_x = next((x for x, t in wrow if t.strip().upper().startswith('KGS')), 1e9)
        cbm_x = next((x for x, t in wrow if t.strip().upper().startswith('CBM')), 1e9)
        gw = next((num(t) for x, t in wrow if w_row[1] < x < kgs_x and re.match(r'^[\d,.]+$', t.strip())), None)
        meas = next((num(t) for x, t in wrow if kgs_x < x < cbm_x and re.match(r'^[\d,.]+$', t.strip())), None)
        mq = re.match(r'^([\d,]+)\s+(.*)$', qty_line)
        pkgs = int(mq.group(1).replace(',', '')) if mq else None
        pkgtype = mq.group(2).strip() if mq else ''
        cons = val('CONSIGNEE').strip()
        notify = val('NOTIFY PARTY').strip()
        if re.match(r'^SAME\s+AS\s+(ABOVE|CONSIGNEE)', notify, re.I):
            notify = cons
        cm = CONT_RE.search(val('CONTAINER NO'))
        cont = cm.group(0) if cm else ''
        status = re.sub(r'\s+', ' ', val('STATUS')).strip()
        # [bundle-enter-check] ไม่มีป้าย STATUS — 'ลากตู้' พิมพ์ในแถว CONTAINER NO (SWVG VN 2026-12-18 หน้า 36)
        if not status and re.search(r'ลากตู้|เปิดตู้|\bCY\b|\bCFS\b', val('CONTAINER NO')):
            status = re.sub(r'\s+', ' ', CONT_RE.sub(' ', val('CONTAINER NO'))).strip(' :')
            status = re.sub(r"\s*:?\s*\(\d+\s*X\s*\d+'?\)\s*", ' ', status, flags=re.I).strip(' :')
        rec = ent_annot.get(bl, {})
        combined = f'{marks} {desc}'.strip()
        ENT[bl] = {
            'bl': bl, 'cons': cons, 'cont': cont, 'pkgs': pkgs, 'pkgtype': pkgtype,
            'gw': gw, 'meas': meas, 'marks': marks, 'desc': desc,
            **({'notify': notify} if notify else {}),
            'status_raw': rec.get('status', '') or status,
            'transit_raw': rec.get('transit', '') or (combined if TRANSIT_RE.search(combined) else ''),
            'dg': rec.get('dg', '') or find_dg(combined),
            'reefer': rec.get('reefer', '') or find_temp(combined),
        }
    return ENT, len(ENT), n_anchor


# ═══════════ 2l) ENTER.pdf — เลย์เอาต์แบบที่ 12: จดหมายแก้ MANIFEST ของ SINOTRANS ═══════════
# หน้าละ 1 B/L (มีหน้าว่างคั่น). ต่อหน้า:
#   'MB/L NO. :    HASL0000000000000' (x~22) / 'CNEE :  <ชื่อ>' (x~29) / 'ISSUED D/O AS FOLLOWING:'
#   หัว 'MARKS & NOS.' (x~24) / 'QUANTITY' (x~169) / 'DESCRIPTION OF GOODS' (x~275)
#   แถวสินค้า: marks x<165 | '6  PALLETS' 165–265 | desc ≥265 — ลงไปถึงแถว 'CONTR NO.'
#   'SKHU0000000 / 40' HQ' (x~101 แถว CONTR NO.) / 'G.W.     :     670.00     KGS' (x~326)
#   'CBM      :' (x~327) แล้วค่า '6.00    CBM' (x~381) / 'STATUS      :' + 'CY/CY' (x~101)
# เลข B/L บางหน้าพิมพ์ตัวนำซ้ำ ('HHASLC...') — ตัดตัวอักษรนำทิ้งจนแมตช์ bl_re.
_LL_MARKS_MAX, _LL_PKG_MAX = 165, 265


def parse_enter_layout_l(doc, bl_re, ent_annot):
    """คืน (records:dict[bl->rec], n_success, n_anchor)."""
    full_text_upper = '\n'.join(doc[p].get_text() for p in range(doc.page_count)).upper()
    if 'MB/L NO' not in full_text_upper or 'ISSUED D/O AS FOLLOWING' not in full_text_upper \
            or 'CONTR NO' not in full_text_upper:
        return {}, 0, 0
    ENT, n_anchor = {}, 0
    for p in range(doc.page_count):
        items = sorted((y, x, t.strip()) for y, x, t in _page_lines(doc[p]))
        # บางหน้า 'V.2609S' ของ FEEDER VESSEL ตกมาอยู่หน้าป้าย ('V.2609S MB/L NO. :  HASLC...') — หาป้ายกลางบรรทัด
        blm = next((re.search(r'\bMB/L\s*NO\.?\s*:?\s*(\S+)', t, re.I) for y, x, t in items
                    if re.search(r'\bMB/L\s*NO', t, re.I)), None)
        hdr_y = next((y for y, x, t in items if re.match(r'^MARKS\s*&\s*NOS', t, re.I)), None)
        ct = next(((y, x) for y, x, t in items if re.match(r'^CONTR\s*NO', t, re.I)), None)
        if not blm or hdr_y is None or not ct:
            continue
        n_anchor += 1
        bl = blm.group(1).upper()
        while bl and not bl_re.match(bl) and len(bl) > 10:
            bl = bl[1:]
        if not bl_re.match(bl):
            continue
        cons = next((re.sub(r'^CNEE\s*:\s*', '', t, flags=re.I) for y, x, t in items
                     if re.match(r'^CNEE\s*:', t, re.I)), '')
        body = [(y, x, t) for y, x, t in items if hdr_y + 5 < y < ct[0] - 8]
        marks = ' '.join(t for y, x, t in body if x < _LL_MARKS_MAX)
        qty_line = ' '.join(t for y, x, t in body if _LL_MARKS_MAX <= x < _LL_PKG_MAX)
        desc = ' '.join(t for y, x, t in body if x >= _LL_PKG_MAX)
        cm = next((CONT_RE.search(t) for y, x, t in items if abs(y - ct[0]) < 6 and x > ct[1] + 50
                   and CONT_RE.search(t)), None)
        cont = cm.group(0) if cm else ''
        gw = next((num(re.sub(r'^G\.W\.\s*:', '', t)) for y, x, t in items if re.match(r'^G\.W\.', t)), None)
        meas = next((num(t) for y, x, t in items if re.match(r'^[\d,.]+\s*CBM', t, re.I)), None)
        st = next(((y, x) for y, x, t in items if re.match(r'^STATUS\s*:?$', t, re.I)), None)
        status = ' '.join(t for y, x, t in items if st and abs(y - st[0]) < 4 and st[1] + 50 < x < 300)
        mq = re.match(r'^([\d,]+)\s+(.*)$', qty_line)
        pkgs = int(mq.group(1).replace(',', '')) if mq else None
        pkgtype = re.sub(r'\s+', ' ', mq.group(2)).strip() if mq else ''
        rec = ent_annot.get(bl, {})
        combined = f'{marks} {desc}'.strip()
        ENT[bl] = {
            'bl': bl, 'cons': cons.strip(), 'cont': cont, 'pkgs': pkgs, 'pkgtype': pkgtype,
            'gw': gw, 'meas': meas, 'marks': marks, 'desc': desc,
            'status_raw': rec.get('status', '') or re.sub(r'\s+', ' ', status).strip(),
            'transit_raw': rec.get('transit', '') or (combined if TRANSIT_RE.search(combined) else ''),
            'dg': rec.get('dg', '') or find_dg(combined),
            'reefer': rec.get('reefer', '') or find_temp(combined),
        }
    return ENT, len(ENT), n_anchor


# ═══════════ 2n) ENTER.pdf — เลย์เอาต์แบบที่ N: ฟอร์ม D/O NO. ของ LEO GLOBAL LOGISTICS ═══════════
# (เพิ่ม 2026-11-18, SAWASDEE MIMOSA 2611S) หัวกระดาษ 'LEO GLOBAL LOGISTICS' + 'MB/L :' + 'STATUS : ** … **'
# (ภาษาไทยจริง ใช้กับทุก B/L) + 'CONTAINER NO. : <ตู้>' ทั้งหน้า. หัวตาราง D/O NO. | MARKS & NUMBERS | QUANTITY |
# DESCRIPTION | CONSIGNEE | WEIGHT/VOLUME | HB/L NO. — คอลัมน์ตาม x0:
#   B/L <90 | marks 90-270 | qty 270-356 ('4' แล้ว 'PALLET(S)' บรรทัดล่าง) | desc 356-520 | cons 520-636 |
#   KGS./M3 636-722 | HB/L >=722.  เลข B/L แยก 2 บรรทัด ('HASLC000000000' / '29A') ต้องต่อกัน.
#   บล็อกเริ่มที่แถวเลข B/L (ข้อความ marks/desc/cons อาจสูงกว่า ~2pt) จบก่อนบล็อกถัดไปหรือ 'TOTAL' (หน้าสุดท้าย:
#   'TOTAL' / '460' 'PACKAGE(S)' / '16,861.490 KGS.' / '64.252 M3').
_LN_BL_MAX, _LN_MARKS_MAX, _LN_QTY_MAX, _LN_DESC_MAX, _LN_CONS_MAX, _LN_WT_MAX = 90, 270, 356, 520, 636, 722


def parse_enter_layout_n(doc, bl_re, ent_annot):
    """คืน (records:dict[bl->rec], n_success, n_anchor, declared)."""
    if doc.page_count == 0 or 'LEO GLOBAL LOGISTICS' not in doc[0].get_text().upper():
        return {}, 0, 0, {}
    ENT, n_anchor, declared = {}, 0, {}
    for p in range(doc.page_count):
        items = sorted(set((round(y, 1), round(x, 1), t.strip()) for y, x, t in _page_lines(doc[p])))
        hdr = next((y for y, x, t in items if t.upper() == 'D/O NO.' and x < _LN_BL_MAX), None)
        if hdr is None or not any(t.upper().startswith('HB/L NO') for y, x, t in items):
            continue
        st = next((re.sub(r'^STATUS\s*:\s*', '', t, flags=re.I) for y, x, t in items
                   if re.match(r'^STATUS\s*:', t, re.I)), '')
        st = re.sub(r'\s+', ' ', st.replace('*', ' ')).strip()
        cm = next((CONT_RE.search(t) for y, x, t in items if re.match(r'^CONTAINER\s*NO', t, re.I)
                   and CONT_RE.search(t)), None)
        cont = cm.group(0) if cm else ''
        body = [(y, x, t) for y, x, t in items if y > hdr + 8]
        tot_y = next((y for y, x, t in body if t.upper() == 'TOTAL' and x < _LN_QTY_MAX), None)
        if tot_y is not None:
            tl = [(x, t) for y, x, t in body if abs(y - tot_y) < 16]   # '64.252 M3' อยู่ใต้ TOTAL ~12pt
            mp = next((t for x, t in tl if _LN_MARKS_MAX <= x < _LN_QTY_MAX and re.match(r'^[\d,]+$', t)), None)
            mg = next((t for x, t in tl if re.search(r'KGS', t, re.I)), None)
            mm = next((t for x, t in tl if re.search(r'M3', t, re.I)), None)
            if mp and mg and mm:
                declared = {'pkg': int(mp.replace(',', '')), 'gw': num(mg), 'meas': num(mm)}
            body = [(y, x, t) for y, x, t in body if y < tot_y - 4]
        starts = [(y, t) for y, x, t in body if x < _LN_BL_MAX and bl_re.match(t)]
        for i, (y0, base) in enumerate(starts):
            n_anchor += 1
            y1 = starts[i + 1][0] - 4 if i + 1 < len(starts) else 1e9
            blk = [(y, x, t) for y, x, t in body if y0 - 4 <= y < y1]
            tail = next((t for y, x, t in blk if x < _LN_BL_MAX and 0 < y - y0 < 20
                         and re.match(r'^\d{0,3}[A-Z]{0,2}$', t)), '')
            bl = (base + tail).upper()
            col = lambda lo, hi: [t for y, x, t in blk if lo <= x < hi]
            marks = ' '.join(col(_LN_BL_MAX, _LN_MARKS_MAX))
            qty = ' '.join(col(_LN_MARKS_MAX, _LN_QTY_MAX))
            desc = ' '.join(col(_LN_QTY_MAX, _LN_DESC_MAX))
            cons = ' '.join(col(_LN_DESC_MAX, _LN_CONS_MAX))
            wt = col(_LN_CONS_MAX, _LN_WT_MAX)
            mq = re.match(r'^([\d,]+)\s+(.*)$', qty)
            pkgs = int(mq.group(1).replace(',', '')) if mq else None
            pkgtype = mq.group(2).strip() if mq else ''
            gw = next((num(t) for t in wt if re.search(r'KGS', t, re.I)), None)
            meas = next((num(t) for t in wt if re.search(r'M3', t, re.I)), None)
            rec = ent_annot.get(bl, {})
            combined = f'{marks} {desc}'.strip()
            ENT[bl] = {
                'bl': bl, 'cons': cons, 'cont': cont, 'pkgs': pkgs, 'pkgtype': pkgtype,
                'gw': gw, 'meas': meas, 'marks': marks, 'desc': desc,
                'status_raw': rec.get('status', '') or st,
                'transit_raw': rec.get('transit', '') or (combined if TRANSIT_RE.search(combined) else ''),
                'dg': rec.get('dg', '') or find_dg(combined),
                'reefer': rec.get('reefer', '') or find_temp(combined),
            }
    return ENT, len(ENT), n_anchor, declared


# ═══════════ 2m) ENTER.pdf — เลย์เอาต์แบบที่ 13: 'IMPORT CARGO MANIFEST' ของ FREIGHT LINKS EXPRESS ═══════════
# หน้า 1 = จดหมายปะหน้า ('OBL NO : <master B/L>') มีช่องติ๊ก [ X ] CY / UNSTUFFING INTO GODOWN / … และ
# FreeText STATUS ('**เร่งเปิดตู้เข้าโกดัง', 'จ่ายเงินกทม. Do รับแหลม') ที่ใช้กับทุก B/L — หน้านี้ไม่มี anchor
# เลข B/L ตัวสแกน annotation ทั่วไปจึงข้ามทิ้ง ต้องอ่านเองที่นี่.
# หน้าถัดไป: หัว 'Container No' : 'SKHU0000000 - 40 FT' (x~99, ใช้ทั้งหน้า), หัวตาราง 'MARKINGS & NOS' (x~37) /
# 'NO OF PACKAGES' (x~230) / 'DESCRIPTION OF GOODS' (x~388). ต่อบล็อก: แถวสินค้า แล้ว
#   'CUSTOMS B/L NO <B/L>' / 'CONSIGNEE :' + ชื่อ (x~125) / 'GROSS WEIGHT : 103.00 KG' + 'MEASUREMENT :' + '0.940 M3'
#   แล้วเส้น '_____' ปิดบล็อก. ยอดรวม 'Total Packages : n PACKAGES' / 'Total Weight Kg' / 'Total Volume m3'.
# '2 BAGS (1 PALLET)' — วงเล็บหลังหน่วยถูกยกไปต้น desc ให้ตรงกับที่ MANIFEST เขียน ('(1 PALLET) THERMOPLASTIC…').
def parse_enter_layout_m(doc, bl_re, ent_annot):
    """คืน (records:dict[bl->rec], n_success, n_anchor)."""
    full_text_upper = '\n'.join(doc[p].get_text() for p in range(doc.page_count)).upper()
    if 'IMPORT CARGO MANIFEST' not in full_text_upper or 'CUSTOMS B/L NO' not in full_text_upper \
            or 'MARKINGS & NOS' not in full_text_upper:
        return {}, 0, 0
    # STATUS ทั้งฉบับจากจดหมายปะหน้า: ช่องที่ติ๊ก X + FreeText ทุกอันที่ยาวกว่า 1 ตัวอักษร
    doc_status = []
    for p in range(doc.page_count):
        pg = doc[p]
        items = _page_lines(pg)
        if not any(re.match(r'^OBL\s*NO', t, re.I) for y, x, t in items):
            continue
        marks_x = [(y, x) for y, x, t in items if t.strip().upper() == 'X']
        for y, x, t in items:
            if x > 110 and any(abs(y - my) < 5 and 57 < mx < 110 for my, mx in marks_x) \
                    and re.match(r'^[A-Z][A-Z ]+$', t.strip()):
                doc_status.append(t.strip())
        for a in (pg.annots() or []):
            if a.type[1] == 'FreeText':
                txt = re.sub(r'\s+', ' ', a.info.get('content', '')).strip()
                if len(txt) > 1:
                    doc_status.append(txt)
    ENT, n_anchor, carry = {}, 0, []
    block_annot = {}   # bl -> FreeText บนหน้าตารางที่อยู่ในช่วงบล็อกของ B/L นั้น
    for p in range(doc.page_count):
        # FreeText ถูกวาดเป็นข้อความบนหน้าด้วย — ตัดออกจากเนื้อหาตาราง แล้วอ่านแยกจาก annots()
        annots = [(a.rect.y0, re.sub(r'\s+', ' ', a.info.get('content', '')).strip())
                  for a in (doc[p].annots() or []) if a.type[1] == 'FreeText']
        annots = [(y, t) for y, t in annots if len(t) > 1]
        ann_txt = {t for y, t in annots}
        items = sorted((y, x, t.strip()) for y, x, t in _page_lines(doc[p])
                       if re.sub(r'\s+', ' ', t).strip() not in ann_txt)
        hdr_y = next((y for y, x, t in items if re.match(r'^MARKINGS\s*&\s*NOS', t, re.I)), None)
        if hdr_y is None:
            carry = []
            continue
        pkg_x = next((x for y, x, t in items if abs(y - hdr_y) < 3 and t.upper().startswith('NO OF PACK')), 225)
        desc_x = next((x for y, x, t in items if abs(y - hdr_y) < 3 and t.upper().startswith('DESCRIPTION')), 380)
        cy = next((y for y, x, t in items if re.match(r'^Container\s*No$', t, re.I)), None)
        cm = next((CONT_RE.search(t) for y, x, t in items if cy is not None and abs(y - cy) < 3
                   and CONT_RE.search(t)), None)
        cont = cm.group(0) if cm else ''
        is_sep = lambda t: re.match(r'^_{5,}$', t)
        # บล็อกที่แถวสินค้าค้างท้ายหน้าก่อน ('CONTINUE NEXT PAGE') ยกมาต่อหน้าบล็อกแรกของหน้านี้
        items = carry + [r for r in items if r[0] > hdr_y + 3]
        carry = []
        start = -1e9
        anchors = [r for r in items if re.match(r'^CUSTOMS\s+B/L\s+NO\b', r[2], re.I)]
        last_sep = -1e9
        for by, bx, bt in anchors:
            n_anchor += 1
            bl = re.sub(r'^CUSTOMS\s+B/L\s+NO\s*:?\s*', '', bt, flags=re.I).split()
            bl = bl[0].upper() if bl else ''
            body = [(y, x, t) for y, x, t in items if start < y < by - 2 and not is_sep(t)]
            sep_y = min((y for y, x, t in items if y > by and is_sep(t)), default=by + 40)
            blk_start, start, last_sep = start, sep_y + 2, sep_y
            # FreeText ที่อยู่ในช่วงบล็อกนี้ (ตั้งแต่เส้นคั่นก่อนหน้าถึงเส้นคั่นของบล็อกเอง) เป็นของ B/L นี้ —
            # เช่นน้ำหนักที่ลูกค้าแก้ด้วยสีแดง '70.915 KG' ข้างแถว GROSS WEIGHT
            block_annot.setdefault(bl, []).extend(t for y, t in annots if blk_start < y < sep_y)
            if not bl_re.match(bl):
                continue
            tail = [(y, x, t) for y, x, t in items if by + 2 < y < sep_y - 2]
            cons = ' '.join(t for y, x, t in tail if x >= 100 and x < 260
                            and any(abs(y - yy) < 3 and re.match(r'^CONSIGNEE\s*:?$', tt, re.I) for yy, xx, tt in tail))
            gw = next((num(re.sub(r'^GROSS\s+WEIGHT\s*:', '', t, flags=re.I)) for y, x, t in tail
                       if re.match(r'^GROSS\s+WEIGHT', t, re.I)), None)
            # 'MEASUREMENT :' กับ '0.940 M3' อาจแยกกันหรือรวมเป็นบรรทัดเดียว ('MEASUREMENT : 1.000 M3')
            mm = next((re.search(r'([\d,.]+)\s*M3\b', t, re.I) for y, x, t in tail
                       if re.search(r'[\d,.]+\s*M3\b', t, re.I)), None)
            meas = num(mm.group(1)) if mm else None
            marks = ' '.join(t for y, x, t in body if x < pkg_x - 5)
            qty_line = ' '.join(t for y, x, t in body if pkg_x - 5 <= x < desc_x - 5)
            desc = ' '.join(t for y, x, t in body if x >= desc_x - 5)
            mq = re.match(r'^([\d,]+)\s*([A-Za-z]+)\s*(.*)$', qty_line)
            pkgs = int(mq.group(1).replace(',', '')) if mq else None
            pkgtype = mq.group(2) if mq else ''
            if mq and mq.group(3):
                desc = f'{mq.group(3)} {desc}'.strip()
            ENT[bl] = {'bl': bl, 'cons': cons.strip(), 'cont': cont, 'pkgs': pkgs, 'pkgtype': pkgtype,
                       'gw': gw, 'meas': meas, 'marks': marks, 'desc': desc}
        # FreeText ใต้เส้นคั่นสุดท้ายของหน้า (ข้างยอด Total) = ของทั้งฉบับ: ข้อความ STATUS ใช้กับทุก B/L,
        # ตัวเลขน้ำหนัก/ปริมาตรที่แก้ยอดรวมไม่ใช่ของ B/L ใด
        for y, t in annots:
            if y > last_sep and not re.match(r'^[\d,.]+\s*(KGS?|KGM|M3|CBM|MTQ)\.?$', t, re.I) and t not in doc_status:
                doc_status.append(t)
        # แถวที่เหลือหลังเส้นคั่นสุดท้าย (ยังไม่มี CUSTOMS B/L NO) ยกไปหน้าถัดไป — ยกเว้นหน้าที่มียอด Total แล้ว
        if not any(re.match(r'^Total\s+Packages', t, re.I) for y, x, t in items):
            carry = [(y - 5000, x, t) for y, x, t in items
                     if y > last_sep + 2 and not re.match(r'^CONTINUE\s+NEXT\s+PAGE', t, re.I)]
    doc_status = ' '.join(doc_status)
    for bl, r in ENT.items():
        rec = dict(ent_annot.get(bl, {}))
        for t in block_annot.get(bl, []):
            mw = re.match(r'^([\d,.]+)\s*(KGS?|KGM)\.?$', t, re.I)
            mv = re.match(r'^([\d,.]+)\s*(M3|CBM|MTQ)\.?$', t, re.I)
            if mw:
                r['gw'] = num(mw.group(1))     # น้ำหนักที่ลูกค้าแก้ด้วยสีแดง ทับค่าที่พิมพ์ไว้
            elif mv:
                r['meas'] = num(mv.group(1))
            elif DG_RE.search(t):
                rec['dg'] = find_dg(t)
            elif re.search(r'REEFER|TEMP|อุณหภูมิ', t, re.I):
                rec['reefer'] = find_temp(t)
            elif TRANSIT_RE.search(t):
                rec['transit'] = t
            else:
                rec['status'] = (rec.get('status', '') + ' ' + t).strip()
        combined = f"{r['marks']} {r['desc']}".strip()
        r.update({
            'status_raw': rec.get('status', '') or doc_status,
            'transit_raw': rec.get('transit', '') or (combined if TRANSIT_RE.search(combined) else ''),
            'dg': rec.get('dg', '') or find_dg(combined),
            'reefer': rec.get('reefer', '') or find_temp(combined),
        })
    return ENT, len(ENT), n_anchor


# ═══════════ 2h) ENTER.pdf — เลย์เอาต์แบบที่ 8: 'ATTACHED SHEETS' ของ MAC-NELS SHIPPING ═══════════
# หัวตาราง 'MARKS NO.' (x~26) / 'PACKAGES' (x~217) / 'DESCRIPTION OF GOODS' (x~330). ต่อบล็อก:
#   แถวสินค้า (marks / '4 BOXES' / desc) แล้ว
#   'CONSIGNEE [n]' : <ชื่อ x~136>
#   'CTRN NO'       : <เลขตู้>/<ขนาด>       'G.W.:  477.000 KGS.' (x~439)
#   'B/L NO'        : <เลข B/L>              'MEAS:   1.814 CBMS.' (x~439)  ← จบบล็อก
# ต่างจาก layout F ตรงที่ B/L อยู่แถวของตัวเองใต้ CTRN NO และ G.W./MEAS อยู่ข้างแถวป้าย ไม่ใช่คอลัมน์สินค้า.
# ขอบคอลัมน์อ่านจากหัวตารางของแต่ละหน้า. บล็อกที่แถวสินค้าค้างท้ายหน้าจะถูกยกไปหน้าถัดไป (carry).
def parse_enter_layout_h(doc, bl_re, ent_annot):
    """คืน (records:dict[bl->rec], n_success, n_anchor)."""
    full_text_upper = '\n'.join(doc[p].get_text() for p in range(doc.page_count)).upper()
    if 'ATTACHED SHEETS' not in full_text_upper or not re.search(r'^CTRN\s*NO\s*$', full_text_upper, re.M) \
            or not re.search(r'^B/L\s*NO\s*$', full_text_upper, re.M):
        return {}, 0, 0
    ENT, n_anchor, carry = {}, 0, []
    for p in range(doc.page_count):
        items = sorted((y, x, t) for y, x, t in _page_lines(doc[p]))
        foot_y = min((y for y, x, t in items if re.match(r'^Page\s+\d+\s+of\s+\d+$', t, re.I)), default=1e9)
        hdr_y = next((y for y, x, t in items if re.match(r'^MARKS\s+NO\.?$', t, re.I)), None)
        if hdr_y is None:
            carry = []
            continue
        pkg_x = next((x for y, x, t in items if abs(y - hdr_y) < 3 and t.upper() == 'PACKAGES'), 210)
        desc_x = next((x for y, x, t in items if abs(y - hdr_y) < 3 and t.upper().startswith('DESCRIPTION')), 320)
        items = carry + [(y, x, t) for y, x, t in items if hdr_y + 2 < y < foot_y - 3 and t != ':']
        carry = []
        tot_y = min((y for y, x, t in items if re.match(r'^TOTAL\s+PKGS\b', t, re.I)), default=1e9)
        cons_rows = [y for y, x, t in items if x < 60 and re.match(r'^CONSIGNEE(?:\s*\[\d+\])?$', t, re.I)]
        cntr_rows = [y for y, x, t in items if x < 60 and re.match(r'^CTRN\s*NO$', t, re.I)]
        bl_rows = [y for y, x, t in items if x < 60 and re.match(r'^B/L\s*NO$', t, re.I)]
        start = -1e9
        for cy in cons_rows:
            n_anchor += 1
            ny = min((y for y in cntr_rows if y > cy), default=None)
            by = min((y for y in bl_rows if y > cy), default=None)
            if ny is None or by is None:
                continue
            right = lambda yy: [t for y, x, t in items if abs(y - yy) < 3 and x > 60]
            bl = next((t.split()[0] for t in right(by) if bl_re.match(t)), '')
            cons = ' '.join(t for y, x, t in items if cy - 3 <= y < ny - 2 and 100 <= x < 400)
            cm = CONT_RE.search(' '.join(right(ny)))
            cont = cm.group(0) if cm else ''
            gw = next((num(t) for t in right(ny) + right(by) if t.upper().startswith('G.W')), None)
            meas = next((num(t) for t in right(ny) + right(by) if t.upper().startswith('MEAS')), None)
            body = [(y, x, t) for y, x, t in items if start <= y < cy - 2]
            start = by + 2
            if not bl_re.match(bl):
                continue
            marks = ' '.join(t for y, x, t in body if x < pkg_x - 5)
            qty_line = next((t for y, x, t in body if pkg_x - 5 <= x < desc_x - 5), '')
            desc = ' '.join(t for y, x, t in body if x >= desc_x - 5)
            mq = re.match(r'^([\d,]+)\s+(.*)$', qty_line)
            pkgs = int(mq.group(1).replace(',', '')) if mq else None
            pkgtype = mq.group(2).strip() if mq else ''
            rec = ent_annot.get(bl, {})
            combined = f'{marks} {desc}'.strip()
            ENT[bl] = {
                'bl': bl, 'cons': cons.strip(), 'cont': cont, 'pkgs': pkgs, 'pkgtype': pkgtype,
                'gw': gw, 'meas': meas, 'marks': marks.strip(), 'desc': desc.strip(),
                'status_raw': rec.get('status', ''),
                'transit_raw': rec.get('transit', '') or (combined if TRANSIT_RE.search(combined) else ''),
                'dg': rec.get('dg', '') or find_dg(combined),
                'reefer': rec.get('reefer', '') or find_temp(combined),
            }
        if tot_y == 1e9:
            last_end = max(bl_rows, default=-1e9)
            carry = [(y - 2000, x, t) for y, x, t in items if y > last_end + 2]
    return ENT, len(ENT), n_anchor


def parse_enter_layout_d(doc, bl_re, ent_annot):
    """คืน (records:dict[bl->rec], n_success, n_anchor).
       ต่างจาก layout C ตรงที่เลข B/L ย่อยพิมพ์เต็มบรรทัดเดียว (ไม่ตัดฐาน/ตัวอักษรต่อท้ายคนละบรรทัด)
       และคอลัมน์ซ้ายสุดชื่อ 'B/L CHANGE NO.' — เช็คหา anchor นี้ก่อนถึงจะเดินคอลัมน์ต่อ กันไปแมตช์มั่ว
       กับเอกสารอื่นที่ไม่ใช่เลย์เอาต์นี้จริง ๆ."""
    pages = [_page_lines(doc[p]) for p in range(doc.page_count)]
    if not any(_LD_HDR_RE.match(t) for items in pages for _, _, t in items):
        return {}, 0, 0

    # STATUS ที่หัวเอกสาร ('STATUS : ...') ครอบคลุมทุก B/L — ใช้เมื่อ B/L นั้นไม่มี annotation STATUS เอง
    head_status = ''
    for items in pages:
        lbl = next(((y, x) for y, x, t in items if re.fullmatch(r'STATUS', t, re.I)), None)
        if lbl:
            val = [t for y, x, t in sorted(items, key=lambda i: i[1])
                   if abs(y - lbl[0]) < 3 and x > lbl[1] and t != ':']
            if val:
                v = val[0].strip('* ').strip()
                head_status = v.translate(_LD_TH_FIX) if re.search('[฀-๿]', v) else v
                # ฟอนต์บางไฟล์เพี้ยนอีกแบบ ('เรรงเปปดตตเขตาโกดดงดรวน') — จับจากโครงพยัญชนะแทน
                if re.search(r'เร.งเป.ดต.{1,2}เข.าโกด.งด.วน', head_status):
                    head_status = 'เร่งเปิดตู้เข้าโกดังด่วน'
                # '*** ลากตู้ ***' ถอดออกมาเป็น 'ลากตต' / 'ลากตตต' (Handle Inter)
                elif re.fullmatch(r'ลาก\s*ต{1,3}', head_status):
                    head_status = 'ลากตู้'
            break

    ENT, n_anchor = {}, 0
    for items in pages:
        handle = any(_LD_HANDLE_RE.search(t) for _, _, t in items)
        if handle:
            qx = next((x for y, x, t in items if re.fullmatch(r'QUANTITY', t, re.I)), _LD_HANDLE_QTY_X)
            MARKS_MAX, QTY_MAX, DESC_MAX, CONS_MAX = (e + qx - _LD_HANDLE_QTY_X for e in _LD_HANDLE_EDGES)
        else:
            MARKS_MAX, QTY_MAX, DESC_MAX, CONS_MAX = _LD_MARKS_MAX, _LD_QTY_MAX, _LD_DESC_MAX, _LD_CONS_MAX
        items = sorted(i for i in items if not _PAGELN.match(i[2]))   # ตัดบรรทัด 'Page n of m' ท้ายหน้า
        anchors = []
        for y, x, t in items:
            if x < _LD_BL_X_MAX and bl_re.match(t):
                # เลข B/L ย่อยที่ยาว (เช่น '...790ZZZ' + 'ZB') ถูกตัดขึ้นบรรทัดใหม่ในคอลัมน์เดียวกัน —
                # ต่อท่อนตัวอักษรล้วนที่อยู่ใต้ anchor ทันที (x เดียวกัน) กลับเข้าไป
                tail = next((t2 for y2, x2, t2 in items if 0 < y2 - y < 16 and abs(x2 - x) < 4
                             and re.fullmatch(r'[A-Z0-9]{1,4}', t2)), '')
                anchors.append((y, t + tail))
        anchors.sort()
        if not anchors:
            continue
        # แถวยอดรวมท้ายตาราง 'TOTAL 205 PACKAGES' — ต้องมีตัวเลขตามหลัง ไม่งั้นไปตัดที่ MARKS 'TOTAL QUANTITY:'
        tot_y = min((y for y, x, t in items if re.match(r'^TOTAL\s+[\d,.]+\s', t, re.I)), default=None)
        for idx, (ay, bl) in enumerate(anchors):
            n_anchor += 1
            y_end = anchors[idx + 1][0] if idx + 1 < len(anchors) else 1e9
            if tot_y is not None and ay < tot_y < y_end:
                # Handle Inter: ยอดรวม '12,437.740 KGS.' อยู่สูงกว่าบรรทัด TOTAL ~4pt — ตัดก่อนถึง 6pt
                y_end = tot_y - 6 if handle else tot_y
            # เผื่อ 2 pt ทั้งต้นและท้ายบล็อก — บรรทัดแรกของบล็อกถัดไปอยู่ y เดียวกับเลข B/L ของมัน ต่างกันแค่ทศนิยม
            band = [(y, x, t) for y, x, t in items if ay - 2 <= y < y_end - 2]

            marks = ' '.join(t for y, x, t in band if _LD_BL_X_MAX <= x < MARKS_MAX)
            # QUANTITY อาจถูกตัดเป็น 2 บรรทัด ('203' / 'CARTONS') — ต่อทุกบรรทัดในคอลัมน์ก่อนแยกจำนวน/ชนิด
            qty_line = ' '.join(t for y, x, t in band if MARKS_MAX <= x < QTY_MAX)
            # 'CARGO MOVEMENT n' ตัดออกจาก DESCRIPTION — เป็นรหัสศุลกากรล้วนๆ ไม่ใช่ "รายละเอียดสินค้า"
            # และมีคอลัมน์ CARGO MOVEMENT ของตัวเองอยู่แล้ว (ดึงแยกไว้ที่ ent_movement ข้างบน) เข้าเกณฑ์
            # เดียวกับที่ตัด STATUS/รหัสชนิดตู้ออกจาก DESCRIPTION (MANIFEST) ฝั่งเดียวกัน
            desc = ' '.join(t for y, x, t in band if QTY_MAX <= x < DESC_MAX
                             and not re.match(r'^CARGO\s*MOVEMENT\s*[:=]?\s*[0-9A-Za-z][0-9A-Za-z\-]*$', t, re.I))
            cont_line = next((t for y, x, t in band if x < _LD_BL_X_MAX and re.search(r'Cont\s*No', t, re.I)), '')

            # CONSIGNEE และ 'NOTIFY:' ซ้อนอยู่คอลัมน์เดียวกัน — ตัดที่บรรทัด 'NOTIFY:' เอง
            cons_col = sorted((y, t) for y, x, t in band if DESC_MAX <= x < CONS_MAX)
            ni = next((i for i, (y, t) in enumerate(cons_col) if re.match(r'^NOTIFY\s*:?$', t, re.I)), None)
            cons = ' '.join(t for _, t in (cons_col[:ni] if ni is not None else cons_col))
            notify = ' '.join(t for _, t in cons_col[ni + 1:]) if ni is not None else ''

            gw_lines = [t for y, x, t in band if x >= CONS_MAX]
            gw = next((num(t) for t in gw_lines if 'KGS' in t.upper()), None)
            meas = next((num(t) for t in gw_lines if 'CBM' in t.upper() or 'M3' in t.upper()), None)

            # QUANTITY แบบ '255 BAGS (7 PALLETS)' — ชนิดหีบห่อจริงคือท่อนแรก ส่วนในวงเล็บ MANIFEST พิมพ์ไว้
            # ต้น DESCRIPTION ('(7 PALLETS) MULTIAA-ZN ...') จึงย้ายไปนำหน้า desc ให้เทียบกันได้ตรง
            mp = re.match(r'^(.*?)\s*(\([^()]*\))\s*$', qty_line)
            if mp and _LD_QTY_RE.match(mp.group(1)):
                qty_line, desc = mp.group(1), f'{mp.group(2)} {desc}'
            mq = _LD_QTY_RE.match(qty_line)
            pkgs = int(mq.group(1).replace(',', '')) if mq else None
            pkgtype = mq.group(2).strip() if mq else ''
            # ตู้ที่ 2 ขึ้นไปพิมพ์ใต้ 'Cont No :' บรรทัดละตู้ (AGN job-06 หน้า 28) — เก็บทุกตู้ในคอลัมน์เดียวกัน
            cy = next((y for y, x, t in band if x < _LD_BL_X_MAX and re.search(r'Cont\s*No', t, re.I)), None)
            cs = list(dict.fromkeys(c for y, x, t in sorted(band) if cy is not None and y >= cy - 1
                                    and x < _LD_BL_X_MAX for c in CONT_RE.findall(t)))
            cont = ';'.join(cs)

            rec = ent_annot.get(bl, {})
            combined = f'{marks} {desc}'.strip()
            ENT[bl] = {
                'bl': bl, 'cons': cons.strip(), 'notify': notify.strip(), 'cont': cont,
                'pkgs': pkgs, 'pkgtype': pkgtype, 'gw': gw, 'meas': meas,
                'marks': marks.strip(), 'desc': desc.strip(),
                'status_raw': rec.get('status', '') or head_status,
                'transit_raw': rec.get('transit', '') or (desc if TRANSIT_RE.search(desc) else ''),
                'dg': rec.get('dg', '') or find_dg(combined),
                'reefer': rec.get('reefer', '') or find_temp(combined),
            }
    return ENT, len(ENT), n_anchor


# ═══════════ 2i) ENTER.pdf — เลย์เอาต์แบบที่ 9: 'AMENDMENT' ของ UNION WORLD SHIPPING ═══════════
# หัวตารางเหมือน AGN (B/L CHANGE NO.) แต่มีคอลัมน์ 'HB/L NO' ขวาสุด และตำแหน่งคอลัมน์ต่างกัน:
#   B/L ~32 (ฐาน 'HASL00000000000' + ท้าย '8A' บรรทัดล่าง) | MARKS ~116 | QUANTITY ~263 |
#   DESCRIPTION ~348 | CONSIGNEE ~490 | KGS/M3 ~617-642 | HB/L ~692: เลข HB/L แล้วเลขตู้ (คั่นด้วย ','
#   และตัดบรรทัดกลางเลขตู้ได้) แล้ว 'STATUS = CY' (บางบล็อกค่า STATUS เป็นภาษาไทยบรรทัดถัดไป)
# ยอดรวมท้ายเอกสาร: 'TOTAL' / '216 PACKAGE(S)' / 'G.W 261,498.000 KGS.' / '506.487 M3.'
_LI_BL_X_MAX, _LI_MARKS_MAX, _LI_QTY_MAX, _LI_DESC_MAX, _LI_CONS_MAX, _LI_GW_MAX = 100, 255, 340, 485, 610, 688


def parse_enter_layout_i(doc, bl_re, ent_annot):
    # ตรวจทีละหน้า: ต้องมีทั้ง 'B/L CHANGE NO.' (ซ้ายสุด) และ 'HB/L NO' (ขวาสุด x>650) ในหน้าเดียวกัน —
    # ENTER ที่รวมหลายฟอร์ม (ENTER ชุดรวม) มี HB/L NO ของ Cargoport อยู่คนละหน้า ห้ามจับปนกัน
    pages = [_page_lines(doc[p]) for p in range(doc.page_count)]
    pages = [it for it in pages if any(_LD_HDR_RE.match(t) and x < _LI_BL_X_MAX for _, x, t in it)
             and any(re.fullmatch(r'HB\s*/\s*L\s*NO\.?', t, re.I) and x > 650 for _, x, t in it)
             # และมี 'STATUS = ..' ในคอลัมน์ HB/L (ฟอร์ม ASIA ATLANTIC ใน ENTER ชุดรวม หัวเหมือนกันแต่ STATUS อยู่ใน DESCRIPTION)
             and any(re.match(r'^STATUS\s*=', t, re.I) and x > _LI_GW_MAX for _, x, t in it)]
    ENT, n_anchor = {}, 0
    for items in pages:
        items = sorted(i for i in items if not _PAGELN.match(i[2]))
        hdr_y = max((y for y, x, t in items if _LD_HDR_RE.match(t)), default=0)
        anchors = []
        for y, x, t in items:
            if y > hdr_y and x < _LI_BL_X_MAX and re.fullmatch(r'[A-Z]{4,5}\d{8,}', t):
                tail = next((t2 for y2, x2, t2 in items if 0 < y2 - y < 16 and abs(x2 - x) < 4
                             and re.fullmatch(r'[A-Z0-9]{1,4}', t2)), '')
                if bl_re.match(t + tail):
                    anchors.append((y, t + tail))
        anchors.sort()
        tot_y = min((y for y, x, t in items if re.fullmatch(r'TOTAL', t, re.I)), default=None)
        for idx, (ay, bl) in enumerate(anchors):
            n_anchor += 1
            y_end = anchors[idx + 1][0] if idx + 1 < len(anchors) else 1e9
            # 'G.W … KGS.' ของแถว TOTAL อยู่สูงกว่าคำ 'TOTAL' ~3pt — ตัดบล็อกสุดท้ายก่อนถึง TOTAL 8pt
            # ไม่งั้นยอดรวมทั้งฉบับไหลเข้าช่อง CONSIGNEE ของ B/L สุดท้าย (SAWASDEE SPICA 2610S, 2026-11-02)
            if tot_y is not None and ay < tot_y < y_end:
                y_end = tot_y - 8
            band = [(y, x, t) for y, x, t in items if ay - 2 <= y < y_end]
            col = lambda lo, hi: [t for y, x, t in band if lo <= x < hi]
            marks = ' '.join(col(_LI_BL_X_MAX, _LI_MARKS_MAX))
            qty_line = ' '.join(col(_LI_MARKS_MAX, _LI_QTY_MAX))
            desc = ' '.join(col(_LI_QTY_MAX, _LI_DESC_MAX))
            cons = ' '.join(col(_LI_DESC_MAX, _LI_CONS_MAX))
            gw_lines = col(_LI_CONS_MAX, _LI_GW_MAX)
            gw = next((num(t) for t in gw_lines if 'KGS' in t.upper()), None)
            meas = next((num(t) for t in gw_lines if re.search(r'CBM|M3', t, re.I)), None)
            hbl = col(_LI_GW_MAX, 1e9)
            si = next((i for i, t in enumerate(hbl) if re.match(r'^STATUS\s*=?', t, re.I)), None)
            status = ''
            if si is not None:
                status = re.sub(r'^STATUS\s*=?\s*', '', hbl[si], flags=re.I).strip() or ' '.join(hbl[si + 1:])
                status = status.replace('ҟ', '้').replace(' ', '') if re.search('[฀-๿]', status) else status
            # เลขตู้อยู่ระหว่างเลข HB/L กับ STATUS — เริ่มที่บรรทัดแรกที่ขึ้นต้นเป็นเลขตู้ (เลข HB/L ลงท้ายได้หลายแบบ
            # เช่น '...UW'+'S' หรือ '...-AU'+'WS') ต่อบรรทัดก่อน (เลขตู้ถูกตัดกลาง) แล้วค่อยแยกด้วย ','
            pre = hbl[:si] if si is not None else hbl
            ci = next((i for i, t in enumerate(pre) if re.match(r'^[A-Z]{4}\d', t)), len(pre))
            cont_txt = ''.join(pre[ci:])
            conts = [c for c in cont_txt.split(',') if CONT_RE.fullmatch(c.strip())]
            mq = _LD_QTY_RE.match(qty_line)
            rec = ent_annot.get(bl, {})
            combined = f'{marks} {desc}'.strip()
            ENT[bl] = {
                'bl': bl, 'cons': cons.strip(), 'cont': ', '.join(c.strip() for c in conts),
                'pkgs': int(mq.group(1).replace(',', '')) if mq else None,
                'pkgtype': mq.group(2).strip() if mq else '',
                'gw': gw, 'meas': meas, 'marks': marks.strip(), 'desc': desc.strip(),
                'status_raw': rec.get('status', '') or status,
                'transit_raw': rec.get('transit', '') or (desc if TRANSIT_RE.search(desc) else ''),
                'dg': rec.get('dg', '') or find_dg(combined),
                'reefer': rec.get('reefer', '') or find_temp(combined),
            }
    return ENT, len(ENT), n_anchor


# ═══════════════ 2k) ENTER.pdf — เลย์เอาต์แบบที่ 11: 'AMENDMENT' FM-CSI-01 (UNITEX / Planet) ═══════════════
# หัวตาราง: B/L CHANGE NO. ~31 | MARKS & NUMBERS ~118 | QUANTITY ~263 | DESCRIPTION ~349 | CONSIGNEE ~490 |
#           GROSS WEIGHT ~606-636 (KGS. แล้ว M3 บรรทัดล่าง) | HB/L NO ~694
# คอลัมน์ MARKS = เครื่องหมาย แล้ว 'CNTR NO.:' / "SKLU0000000/20'GP" / 'STATUS: CY' ต่อท้าย (ไม่ใช่ marks)
_LK_BL_X_MAX, _LK_MARKS_MAX, _LK_QTY_MAX, _LK_DESC_MAX, _LK_CONS_MAX, _LK_GW_MAX = 100, 255, 340, 485, 600, 688


def parse_enter_layout_k(doc, bl_re, ent_annot):
    pages = [_page_lines(doc[p]) for p in range(doc.page_count)]
    pages = [it for it in pages if any(_LD_HDR_RE.match(t) and x < _LK_BL_X_MAX for _, x, t in it)
             and any(re.fullmatch(r'HB\s*/\s*L\s*NO\.?', t, re.I) and x > 650 for _, x, t in it)
             and any(re.match(r'^CNTR\s*NO\.?\s*:', t, re.I) and _LK_BL_X_MAX <= x < _LK_MARKS_MAX for _, x, t in it)]
    ENT, n_anchor = {}, 0
    for items in pages:
        items = sorted(i for i in items if not _PAGELN.match(i[2]))
        hdr_y = max((y for y, x, t in items if _LD_HDR_RE.match(t)), default=0)
        anchors = []
        for y, x, t in items:
            if y > hdr_y and x < _LK_BL_X_MAX and re.fullmatch(r'[A-Z]{4,5}\d{6,}', t):
                tail = next((t2 for y2, x2, t2 in items if 0 < y2 - y < 16 and abs(x2 - x) < 4
                             and re.fullmatch(r'[A-Z0-9]{1,6}', t2)), '')
                if bl_re.match(t + tail):
                    anchors.append((y, t + tail))
        anchors.sort()
        # บรรทัดยอดรวมท้ายเอกสาร ('TOTAL' / '952 PACKAGE(S)' / 'G.W 37,142.000 KGS.' ซึ่งลอยสูงกว่า TOTAL ~3pt)
        tot_y = min((y for y, x, t in items if re.fullmatch(r'TOTAL', t.strip(), re.I)), default=None)
        for idx, (ay, bl) in enumerate(anchors):
            n_anchor += 1
            y_end = anchors[idx + 1][0] if idx + 1 < len(anchors) else 1e9
            if tot_y is not None and ay < tot_y < y_end:
                y_end = tot_y - 6
            band = [(y, x, t.strip()) for y, x, t in items if ay - 2 <= y < y_end and t.strip()]
            col = lambda lo, hi: [t for y, x, t in band if lo <= x < hi]
            mcol = col(_LK_BL_X_MAX, _LK_MARKS_MAX)
            ci = next((i for i, t in enumerate(mcol) if re.match(r'^CNTR\s*NO', t, re.I)), len(mcol))
            marks = ' '.join(mcol[:ci])
            conts, status = [], ''
            for t in mcol[ci:]:
                ms = re.match(r'^STATUS\s*:?\s*(.*)$', t, re.I)
                if ms:
                    status = ms.group(1).strip()
                else:
                    conts += CONT_RE.findall(t)
            qty_line = ' '.join(col(_LK_MARKS_MAX, _LK_QTY_MAX))
            desc = ' '.join(col(_LK_QTY_MAX, _LK_DESC_MAX))
            cons = ' '.join(col(_LK_DESC_MAX, _LK_CONS_MAX))
            gw_lines = col(_LK_CONS_MAX, _LK_GW_MAX)
            gw = next((num(t) for t in gw_lines if 'KGS' in t.upper()), None)
            meas = next((num(t) for t in gw_lines if re.search(r'CBM|M3', t, re.I)), None)
            mq = _LD_QTY_RE.match(qty_line)
            rec = ent_annot.get(bl, {})
            combined = f'{marks} {desc}'.strip()
            ENT[bl] = {
                'bl': bl, 'cons': cons.strip(), 'cont': ', '.join(conts),
                'pkgs': int(mq.group(1).replace(',', '')) if mq else None,
                'pkgtype': mq.group(2).strip() if mq else '',
                'gw': gw, 'meas': meas, 'marks': marks.strip(), 'desc': desc.strip(),
                'status_raw': rec.get('status', '') or status,
                'transit_raw': rec.get('transit', '') or (desc if TRANSIT_RE.search(desc) else ''),
                'dg': rec.get('dg', '') or find_dg(combined),
                'reefer': rec.get('reefer', '') or find_temp(combined),
            }
    return ENT, len(ENT), n_anchor


# ═══════════ 2e) ENTER.pdf — เลย์เอาต์แบบที่ E: 'CUSTOMS IMPORT MANIFEST' ของ Shipco Transport ═══════════
# คอลัมน์ (x0 โดยประมาณ): ACTUAL CONSIGNEE ~16 | CUSTOMS BL/ARN NUMBER/DESTINATION (เลข B/L ย่อย) ~138 |
# MARKS & NUMBERS ~206 | PIECES (จำนวน) ~277 | PACKAGING+DESCRIPTION OF GOODS ~320 | WEIGHT ~455 | VOLUME ~519.
# จุดสำคัญ: เลข B/L ทุกบล็อก (รวมบล็อกฐาน) ถูกพิมพ์แยกเป็น "ท่อนฐานที่ขาดตัวท้าย" กับ "ตัวท้าย 1-2 ตัว" คนละบรรทัด
# ในคอลัมน์เดียวกันเสมอ (เช่น 'HASL00000000000' แล้ว '0' บรรทัดถัดไปสำหรับบล็อกฐาน, '0A' สำหรับบล็อกย่อยแรก)
# — ต้องต่อ 2 บรรทัดแรกของคอลัมน์นี้เข้าด้วยกันเสมอ ตัว fallback ทั่วไปมองทีละบรรทัดจึงต่อไม่ได้
_LE_CONS_MAX = 130   # x0 < 130 = คอลัมน์ ACTUAL CONSIGNEE
_LE_BL_MAX = 195     # 130-195 = คอลัมน์ CUSTOMS BL / ARN NUMBER / DESTINATION
_LE_MARKS_MAX, _LE_PIECES_MAX, _LE_DESC_MAX, _LE_WEIGHT_MAX = 265, 310, 448, 512
_LE_ANCHOR_RE = re.compile(r'^CUSTOMS\s*BL$', re.I)
_LE_CONS_LBL_RE = re.compile(r'^ACTUAL\s*CONSIGNEE$', re.I)
_LE_ARN_LBL_RE = re.compile(r'^ARN\s*NUMBER$', re.I)
_LE_DEST_LBL_RE = re.compile(r'^DESTINATION$', re.I)


def parse_enter_layout_e(doc, bl_re, ent_annot):
    """คืน (records:dict[bl->rec], n_success, n_anchor, declared). anchor = คำว่า 'CUSTOMS BL' ที่พิมพ์ซ้ำทุกบล็อก
       (อยู่แถวบนสุดของบล็อก ก่อนบรรทัด 'ACTUAL CONSIGNEE' ของบล็อกเดียวกันเล็กน้อย).
       ไฟล์ ENTER หนึ่งไฟล์อาจรวมหลายเอกสาร (หลายตู้ ต่อกันหลายหน้า และอาจมีสำเนาซ้ำ/ฉบับ REVISED ของเอกสารเดิม)
       — เลขตู้พิมพ์ครั้งเดียวที่หัวหน้าแรกของแต่ละเอกสาร ('CONTAINER NUMBER' + ค่าอยู่บรรทัดถัดลงมา) ใช้กับทุก
       B/L ของเอกสารนั้นจนกว่าจะเจอหัวเอกสารใหม่ ; ยอดรวมท้ายเอกสาร ('TOTAL' ที่คอลัมน์ซ้ายสุด) รวมเฉพาะ
       "ตู้ละ 1 ครั้ง" (สำเนาซ้ำของตู้เดิมไม่นับซ้ำ). STATUS มักเป็น FreeText ครั้งเดียวทั้งฉบับ ('...-ทุกBL')
       ซึ่งจัดการใน parse_enter() ผ่าน doc_wide แล้ว."""
    full_text_upper = '\n'.join(doc[p].get_text() for p in range(doc.page_count)).upper()
    if 'ACTUAL CONSIGNEE' not in full_text_upper or 'ARN NUMBER' not in full_text_upper:
        return {}, 0, 0, {}

    ENT, n_anchor, n_ok = {}, 0, 0
    cur_cont = ''
    doc_totals = {}     # ตู้ -> (จำนวนชิ้น, น้ำหนัก, ปริมาตร) ของเอกสารนั้น (ตู้ละ 1 ครั้ง)
    for p in range(doc.page_count):
        # PyMuPDF ดึงข้อความของ FreeText annotation (ที่ลูกค้าเขียนทับ เช่น '***as attn***', '**REVISED**', เลขลำดับเอกสาร)
        # ปนมากับข้อความหน้ากระดาษด้วย — ตัดบรรทัดที่อยู่ในกรอบ annotation ออก ไม่ให้ไปปนใน MARKS/DESCRIPTION
        ann = [(a.rect, re.sub(r'\s+', ' ', a.info.get('content', '')).strip()) for a in (doc[p].annots() or [])
               if a.type[1] == 'FreeText']

        def _in_annot(y, x, t):
            return any(r.x0 - 2 <= x <= r.x1 + 2 and r.y0 - 2 <= y <= r.y1 + 2 and t in txt for r, txt in ann if txt)

        raw = [(y, x, t) for y, x, t in _page_lines(doc[p])
               if not re.search(r'©|All rights reserved', t, re.I) and not _in_annot(y, x, t)]
        raw.sort(key=lambda r: (round(r[0], 1), r[1]))

        cont_lbl = next(((y, x) for y, x, t in raw if re.match(r'^CONTAINER\s*NUMBER$', t, re.I)), None)
        if cont_lbl:    # หน้าแรกของเอกสารใหม่ — เปลี่ยนตู้
            ly, lx = cont_lbl
            below = sorted((y, t) for y, x, t in raw if abs(x - lx) < 5 and y > ly)
            cm = CONT_RE.search(below[0][1]) if below else None
            cur_cont = cm.group(0) if cm else ''

        # 'TOTAL' ของแถวยอดรวมท้ายเอกสารอยู่คอลัมน์ซ้ายสุดเท่านั้น — คำว่า TOTAL ในคอลัมน์ MARKS ของบล็อกใดบล็อกหนึ่ง
        # ('TOTAL G.W/T : ... KGS') ต้องไม่ถูกตัดเป็นท้ายเอกสาร ไม่งั้นบล็อกที่เหลือใต้มันหายไปทั้งหมด
        tot_i = next((i for i, (_, x, t) in enumerate(raw) if x < _LE_CONS_MAX and t.strip().upper() == 'TOTAL'), None)
        if tot_i is not None:
            foot = [t for _, _, t in raw[tot_i:]]
            raw = raw[:tot_i]    # แถวยอดรวมท้ายเอกสาร ต้องไม่ปนเข้าบล็อกสุดท้าย
            ftxt = ' '.join(foot)
            mp = next((t for t in foot if re.fullmatch(r'[\d,]+', t)), None)
            mm_ = re.search(r'([\d,.]+)\s*CBM', ftxt, re.I)
            mg_ = re.search(r'([\d,.]+)\s*KGS', ftxt, re.I)
            if mp and mm_ and mg_ and cur_cont not in doc_totals:
                doc_totals[cur_cont] = (int(mp.replace(',', '')), float(mg_.group(1).replace(',', '')),
                                        float(mm_.group(1).replace(',', '')))
        starts = [i for i, (_, x, t) in enumerate(raw)
                  if _LE_CONS_MAX <= x < _LE_BL_MAX and _LE_ANCHOR_RE.match(t)]
        for si, i0 in enumerate(starts):
            end_i = starts[si + 1] if si + 1 < len(starts) else len(raw)
            band = raw[i0:end_i]
            n_anchor += 1
            bl_col = [t for _, x, t in band if _LE_CONS_MAX <= x < _LE_BL_MAX
                      and not _LE_ANCHOR_RE.match(t) and not _LE_ARN_LBL_RE.match(t) and not _LE_DEST_LBL_RE.match(t)]
            if len(bl_col) < 2:
                continue
            bl = (bl_col[0] + bl_col[1]).strip()
            if not bl_re.match(bl):
                continue
            n_ok += 1
            cons = ' '.join(t for _, x, t in band if x < _LE_CONS_MAX and not _LE_CONS_LBL_RE.match(t))
            marks = ' '.join(t for _, x, t in band if _LE_BL_MAX <= x < _LE_MARKS_MAX)
            pieces_line = next((t for _, x, t in band if _LE_MARKS_MAX <= x < _LE_PIECES_MAX), '')
            pkg_desc = [t for _, x, t in band if _LE_PIECES_MAX <= x < _LE_DESC_MAX]
            pkgtype = pkg_desc[0] if pkg_desc else ''
            desc = ' '.join(pkg_desc[1:])
            weight_line = next((t for _, x, t in band if _LE_DESC_MAX <= x < _LE_WEIGHT_MAX), '')
            meas_line = next((t for _, x, t in band if x >= _LE_WEIGHT_MAX), '')
            rec = ent_annot.get(bl, {})
            combined = f'{marks} {desc}'.strip()
            if bl in ENT:       # สำเนาซ้ำ/ฉบับแก้ไขของ B/L เดิม — ใช้ฉบับแรกที่พบ
                continue
            ENT[bl] = {
                'bl': bl, 'cons': cons.strip(), 'cont': cur_cont, 'pkgs': pkgnum(pieces_line), 'pkgtype': pkgtype,
                'gw': num(weight_line), 'meas': num(meas_line), 'marks': marks.strip(), 'desc': desc.strip(),
                'status_raw': rec.get('status', ''),
                'transit_raw': rec.get('transit', '') or (desc if TRANSIT_RE.search(desc) else ''),
                'dg': rec.get('dg', '') or find_dg(combined),
                'reefer': rec.get('reefer', '') or find_temp(combined),
            }
    declared = {}
    if doc_totals:
        declared = {'pkg': sum(v[0] for v in doc_totals.values()), 'gw': round(sum(v[1] for v in doc_totals.values()), 3),
                    'meas': round(sum(v[2] for v in doc_totals.values()), 3)}
    return ENT, n_ok, n_anchor, declared


# ═══════════════════ 2b) ENTER.pdf — fallback ทั่วไปเมื่อไม่ตรงทั้ง layout A และ B ═══════════════════
_GEN_PKG_WORD = r'(?:PALLETS?|PLTS?|CARTONS?|CTNS?|CASES?|BOXES?|PACKAGES?|PKGS?|SETS?|ROLLS?|DRUMS?|BAGS?|BALES?|CRATES?|UNITS?|PIECES?)'
# (?<![A-Za-z0-9]) กันแมตช์เลขที่ฝังอยู่กลางโทเคนอื่น (เช่น ท่อนท้ายของเลข B/L "...S21260701163" เอง
# บังเอิญตามด้วยคำหีบห่อของบล็อกถัดไปพอดีเพราะต่อบรรทัดกันด้วย \n ซึ่ง \s ก็นับเป็นช่องว่าง) — ต้อง
# เป็นตัวเลขที่ "เริ่มต้นใหม่จริง ๆ" (หน้ามันไม่ใช่ตัวอักษร/ตัวเลข) เท่านั้นถึงจะนับเป็นค่าจริง
_GEN_GW_RE = re.compile(r'(?<![A-Za-z0-9])([\d][\d,]*\.?\d*)\s*KGS?\.?\b', re.I)
_GEN_MEAS_RE = re.compile(r'(?<![A-Za-z0-9])([\d][\d,]*\.?\d*)\s*(?:CBM|M3\.?|MTQ)\b', re.I)
_GEN_PKGCNT_RE = re.compile(rf'(?<![A-Za-z0-9])([\d]{{1,6}}(?:,\d{{3}})*)\s+{_GEN_PKG_WORD}', re.I)
_GEN_CONS_LBL = re.compile(r'^CONSIGNEE\b', re.I)
_GEN_STATUS_LBL = re.compile(r'^STATUS\b', re.I)
# บรรทัดป้ายกำกับ/หัวคอลัมน์/ข้อความมาตรฐานที่พบซ้ำในแบบฟอร์มต่าง ๆ (ไม่ใช่เนื้อหาสินค้าจริง) — ตัด
# ออกจาก DESCRIPTION ที่รวบรวมแบบทั่วไป กันไม่ให้ป้ายฟอร์มมาปนกับคำอธิบายสินค้าจริง
_GEN_NOISE_RE = re.compile(
    r'^(BILL OF LADING|COPY|NON.?NEGOTIABLE|SHIPPER.?S LOAD,? COUNT (?:AND|&) WEIGHT|SAID TO CONTAIN|'
    r'FREIGHT (?:PREPAID|COLLECT)|PARTICULARS FURNISHED BY MERCHANT|AS CARRIER|ALL TERMS,? CONDITIONS.*|'
    r'AND EXCEPTIONS AS PER.*|ORIGINAL BILL OF LADING.*|PAGE \d+ OF \d+|AMEND(?:MENT)?( MANIFEST)?|'
    r'WE WOULD LIKE TO REQUEST.*|B\s*/?\s*L\s*(?:NO\.?|CHANGE NO\.?)\s*:?.*|CNTR\.?\s*NO\.?\s*:?.*|'
    r'CONT\.?\s*NO\.?\s*:?.*|D\s*/\s*O\s*NO\.?.*|CONSIGNEE\s*:?.*|NOTIFY PARTY\s*:?.*|SAME AS CONSIGNEE|'
    r'STATUS\s*:?.*|VESSEL\s*:?.*|ETD\s*:?.*|ETA\s*:?.*|DATE\s*:?.*|TO\s*:?|FROM\s*:?|ATTN\s*:?.*|'
    r'IMPORT DEPT\.?|MARKS?\s*(?:AND|&)\s*NUMBERS?|MARK&NO\.?|QUANTITY(?: AND KIND)?|OF PACKAGE|'
    r'DESCRIPTION(?: OF (?:PACKAGE|GOODS))?|AND GOODS|GROSS WEIGHTS?|MEASUREMENT|M3\.?|KIND OF PACKAGES.*|'
    r'NO\.? OF (?:CONTAI\s*NERS? )?(?:OR )?PKGS.*|SEAL NO\.?|CONTAINER NO\.?|PLACE OF (?:RECEIPT|LOADING|DELIVERY)|'
    r'PORT OF (?:LOADING|DISCHARGE)|FINAL DESTINATION.*|PRE CARRIAGE BY|OCEAN VESSEL|VOY NO\.?|TOTAL|'
    r'G\.W[\d\s.,]*KGS?\.?|\*{2,}.*\*{2,}|FM-CSI.*|SHED\s*:?.*|FEEDER\s*:?.*|M B/L\s*:?.*|MASTER JOB NO\.?\s*:?.*|'
    r'COMPANY|AGENT|AGN|EXCH\. RATE\s*:?.*|TRANSIT PORT\s*:?.*)$', re.I)


def parse_enter_generic(doc, bl_re, ent_annot):
    """ตัวอ่านสำรองแบบทั่วไป (best-effort) — ใช้เมื่อ ENTER.pdf ไม่ตรงกับ layout A หรือ B ที่รู้จัก
       (พบได้บ่อยเมื่อเอกสารเป็นการรวมจดหมายแก้ไขจาก freight forwarder หลายรายที่ใช้แบบฟอร์มต่างกัน
       ในไฟล์เดียว). หาเลข B/L จากทุกบรรทัดในทุกหน้า (ไม่ใช้ anchor ตายตัว) แล้วดึงฟิลด์รอบ ๆ ด้วย
       regex ทั่วไป — แม่นยำน้อยกว่า layout A/B มาก จึงทำเครื่องหมาย generic_layout=True ให้ build_report
       ลดระดับทุกจุดที่ไม่ตรงกันเป็น "ส้ม = ต้องตรวจสอบด้วยคน" แทนที่จะฟันธง "แดง = ผิดแน่นอน"."""
    bl_search = re.compile(bl_re.pattern.strip('^$'))

    # หน้าเดียวกันบางครั้งมีเลข B/L ถูกตัดขึ้นบรรทัดใหม่กลางคัน (เช่น "HASLS0000000" / "2092" คนละ
    # บรรทัด) ทำให้ regex จับได้แค่ท่อนสั้น ๆ ที่ไม่ใช่เลข B/L จริง — เดาความยาวเลข B/L ที่ถูกต้องจาก
    # ความยาวที่พบบ่อยที่สุดในเอกสารก่อน (เลขจริงมักยาวเท่ากันแทบทั้งฉบับ ต่างกันแค่ตัวอักษรต่อท้าย
    # sub-B/L 0-2 ตัว) แล้วค่อยกรองท่อนสั้นผิดปกติทิ้งในรอบจริง กัน false-positive "มีใน ENTER แต่ไม่มี
    # ใน MANIFEST" จากขยะการตัดบรรทัด ไม่ใช่ B/L ที่ตกหล่นจริง
    page_raw = []
    all_lens = []
    for p in range(doc.page_count):
        pg = doc[p]
        raw = []
        for b in pg.get_text('dict')['blocks']:
            for l in b.get('lines', []):
                t = ''.join(s['text'] for s in l['spans']).strip()
                if t:
                    raw.append((l['bbox'][1], l['bbox'][0], t))
        raw.sort(key=lambda x: (round(x[0], 1), x[1]))
        page_raw.append(raw)
        for _, _, t in raw:
            m = bl_search.search(t)
            if m:
                all_lens.append(len(m.group(0)))
    base_len = Counter(all_lens).most_common(1)[0][0] if all_lens else 0
    valid_len = set(range(base_len, base_len + 3)) if base_len else None   # ฐาน / +1-2 ตัวอักษร sub-B/L

    ENT = {}
    for p in range(doc.page_count):
        raw = page_raw[p]
        if not raw:
            continue
        anchors = [(i, m.group(0)) for i, (_, _, t) in enumerate(raw)
                   for m in [bl_search.search(t)] if m]
        if not anchors:
            continue
        for k, (ai, bl) in enumerate(anchors):
            if not bl_re.match(bl):
                continue
            if valid_len and len(bl) not in valid_len:
                continue   # ท่อนสั้นผิดปกติ — น่าจะเป็นเลข B/L ที่ถูกตัดขึ้นบรรทัดใหม่กลางคัน ไม่ใช่ของจริง
            lo = 0 if k == 0 else (anchors[k - 1][0] + ai) // 2 + 1
            hi = (len(raw) - 1) if k == len(anchors) - 1 else (ai + anchors[k + 1][0]) // 2
            blk = [t for _, _, t in raw[lo:hi + 1]]
            blk_text = '\n'.join(blk)

            cons = ''
            ci = next((i for i, t in enumerate(blk) if _GEN_CONS_LBL.match(t.strip())), None)
            if ci is not None:
                after = re.sub(r'^CONSIGNEE\s*:?\s*', '', blk[ci].strip(), flags=re.I)
                nxt = blk[ci + 1].strip() if ci + 1 < len(blk) else ''
                prv = blk[ci - 1].strip() if ci > 0 else ''
                cons = after or nxt or prv

            status_raw = ''
            si = next((i for i, t in enumerate(blk) if _GEN_STATUS_LBL.match(t.strip())), None)
            if si is not None:
                after = re.sub(r'^STATUS\s*:?\s*', '', blk[si].strip(), flags=re.I)
                status_raw = after or (blk[si + 1].strip() if si + 1 < len(blk) else '')

            cm = CONT_RE.search(blk_text)
            cont = cm.group(0) if cm else ''
            gm = _GEN_GW_RE.search(blk_text)
            gw = num(gm.group(1)) if gm else None
            mm2 = _GEN_MEAS_RE.search(blk_text)
            meas = num(mm2.group(1)) if mm2 else None
            pm = _GEN_PKGCNT_RE.search(blk_text)
            cnt = pkgnum(pm.group(1)) if pm else None
            pkgtype = pm.group(0) if pm else ''

            desc = ' '.join(re.sub(r'\s+', ' ', t).strip() for t in blk
                             if t.strip() and not _GEN_NOISE_RE.match(t.strip())
                             and t.strip() != bl and not bl_re.match(t.strip()))

            rec = ent_annot.get(bl, {})
            prev = ENT.get(bl, {})
            ENT[bl] = {
                'bl': bl,
                'cons': prev.get('cons') or cons,
                'cont': prev.get('cont') or cont,
                'pkgs': prev.get('pkgs') if prev.get('pkgs') is not None else cnt,
                'pkgtype': prev.get('pkgtype') or pkgtype,
                'gw': prev.get('gw') if prev.get('gw') is not None else gw,
                'meas': prev.get('meas') if prev.get('meas') is not None else meas,
                'marks': prev.get('marks') or desc,
                'desc': prev.get('desc') or desc,
                'combined_text': True,
                'generic_layout': True,
                'status_raw': prev.get('status_raw') or rec.get('status', '') or status_raw,
                'transit_raw': prev.get('transit_raw') or rec.get('transit', '') or (blk_text if TRANSIT_RE.search(blk_text) else ''),
                'dg': prev.get('dg') or rec.get('dg', '') or find_dg(blk_text),
                'reefer': prev.get('reefer') or rec.get('reefer', '') or find_temp(blk_text),
            }
    return ENT


# ═══════════════════════════ 3) สร้างรายงาน EDI.xlsx ═══════════════════════════
FN, FS = 'Aptos Narrow', 9
WHITE, GREEN, RED, ORANGE, YEL, NAVY, DKRED = 'FFFFFF', 'C6EFCE', 'FDD7D7', 'FCE4D6', 'FFF2CC', '1F4E78', 'B00000'
f_ok = PatternFill('solid', start_color=WHITE, end_color=WHITE)     # ไม่ผิด = พื้นขาว
f_grn = PatternFill('solid', start_color=GREEN, end_color=GREEN)    # ช่องสรุป "ผ่าน" = เขียว
f_red = PatternFill('solid', start_color=RED, end_color=RED)
f_org = PatternFill('solid', start_color=ORANGE, end_color=ORANGE)
f_yel = PatternFill('solid', start_color=YEL, end_color=YEL)
# [bundle-enter-check] ผู้ใช้ 2026-11-27: ช่อง B/L NO. ที่ไม่มี ENTER = เหลืองเข้ม
f_yel_dk = PatternFill('solid', start_color='FFD966', end_color='FFD966')
f_hdr = PatternFill('solid', start_color=NAVY, end_color=NAVY)
F_base = Font(name=FN, size=FS)
F_hdr = Font(name=FN, size=FS, bold=True, color='FFFFFF')
F_bad = Font(name=FN, size=FS, bold=True, color=DKRED)
F_ttl = Font(name=FN, size=FS, bold=True)
thin = Side(style='thin', color='BFBFBF')
BORD = Border(left=thin, right=thin, top=thin, bottom=thin)
WARN, OK = '⚠', '✔'

# หมายเหตุ: ลำดับคอลัมน์ "แสดงผลจริง" ในรายงาน (HEAD/NUMCOL/WIDE ด้านล่าง) ไม่ตรงกับเลขคอลัมน์ที่ใช้
# ภายในฟังก์ชัน build_report() (mk()/cs[...]/COL_SHED ฯลฯ) โดยตั้งใจ — ตรรกะการตรวจทั้งหมดยังเขียนโดย
# อ้างอิงเลขคอลัมน์ "เดิม" (ก่อนย้าย TAX ID vs NOTIFY มาไว้หลัง CNEE.(MANIFEST) ตามที่ผู้ใช้ขอ) เพื่อไม่
# ต้องไล่แก้เลขคอลัมน์หลายสิบจุดทั่วฟังก์ชัน แล้วค่อย "สลับตำแหน่งจริง" ครั้งเดียวตอนเขียนลงชีตแต่ละแถว
# ด้วย _OLD_TO_NEW/_NEW_TO_OLD ด้านล่าง — ถ้าจะย้ายคอลัมน์อีกในอนาคต แก้แค่ HEAD + mapping นี้พอ
HEAD = ['สรุปผลเร่งด่วน', 'B/L NO.',
        'CNEE. (ENTER)', 'CNEE. (MANIFEST)', 'TAX ID vs NOTIFY',
        'CNTRS NO. (ENTER)', 'CNTRS NO. (MANIFEST)',
        'STATUS (ENTER)', 'STATUS (MANIFEST)',
        'TOTAL PKG (ENTER)', 'PKG. (ENTER)',
        'TOTAL PKG (MANIFEST)', 'PKG. (MANIFEST)',
        'G.W. KGM (ENTER)', 'G.W. KGM (MANIFEST)',
        'MEAS. MTQ (ENTER)', 'MEAS. MTQ (MANIFEST)',
        'MARKS (ENTER)', 'MARKS (MANIFEST)',
        'DESC. (ENTER)', 'DESC. (MANIFEST)',
        'REEFER TEMP', 'SHED (M/F)', 'DG', 'TRANSIT/TRANSHIPMENT',
        'ประเทศปลายทาง', 'CARGO MOVEMENT',
        'หมายเหตุ / จุดที่ไม่ตรงกัน']
NC = len(HEAD)
# เลขคอลัมน์ "เดิม" ที่ตรรกะการตรวจในฟังก์ชันนี้ใช้อ้างอิงตลอด (mk()/cs[...]/row เรียงตามนี้)
COL_SHED, COL_DESTCODE, COL_MOVEMENT, COL_TAXID, COL_NOTE = 24, 25, 26, 27, 28
# แม็ปเลขคอลัมน์เดิม -> ตำแหน่งจริงในชีต: 1-4 เท่าเดิม, TAX ID (เดิม 27) ย้ายมาเป็น 5, 5-26 เดิมเลื่อน
# ขวาไป 1 ช่อง (6-27), 28 (หมายเหตุ) เท่าเดิม (นับสุทธิพอดีเพราะแทรก 1 ช่องแล้วก็ตัดออกไป 1 ช่อง)
_OLD_TO_NEW = {1: 1, 2: 2, 3: 3, 4: 4, 27: 5, 28: 28}
_OLD_TO_NEW.update({old: old + 1 for old in range(5, 27)})
# [bundle-enter-check] ผู้ใช้ 2026-11-27: ย้าย SHED (MANIFEST) (เดิม 24) มาไว้ก่อน DG — REEFER, SHED, DG, TRANSIT
_OLD_TO_NEW.update({24: 23, 22: 24, 23: 25})
_NEW_TO_OLD = {v: k for k, v in _OLD_TO_NEW.items()}


def _reorder(lst):
    """เรียง list ที่ประกอบตามเลขคอลัมน์ 'เดิม' (ยาว NC) ให้เป็นลำดับ 'จริง' ตาม HEAD ก่อนเขียนลงชีต."""
    return [lst[_NEW_TO_OLD[j] - 1] for j in range(1, NC + 1)]


def _remap_cols(d):
    """แปลง dict ที่ใช้เลขคอลัมน์ 'เดิม' เป็นคีย์ (เช่น cs, extra_ok) ให้เป็นเลขคอลัมน์ 'จริง'."""
    return {_OLD_TO_NEW[k]: v for k, v in d.items()}


NUMCOL = {_OLD_TO_NEW[c] for c in (13, 14, 15, 16)}   # G.W./MEAS. (ENTER+MANIFEST) = ชิดขวา
WIDE = {_OLD_TO_NEW[c] for c in (17, 18, 19, 20)}     # MARKS / DESC. ให้กว้างอ่านได้เต็ม


TOTAL_NOTE = '*หากคุณไม่ตรวจซ้ำ ความผิดพลาดเกิดจากตัวคุณ*'


def build_report(MAN, ENT, vessel, man_declared, ent_declared, outpath):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'EDI'

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NC)
    ws.cell(1, 1, 'รายงานตรวจสอบเอกสารขาเข้าเรือ  EDI  —  เทียบ ENTER (เอกสารลูกค้า) กับ MANIFEST (สายเรือ)  |  '
                   'จุดสำคัญที่มีผลกับใบขนสินค้าขาเข้า').font = F_ttl
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=NC)
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=NC)
    for j, h in enumerate(HEAD, 1):
        c = ws.cell(4, j, h)
        c.font = F_hdr
        c.fill = f_hdr
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
    ws.freeze_panes = 'C5'   # ตรึงคอลัมน์ สรุปผลเร่งด่วน + B/L NO.
    ws.row_dimensions[4].height = 30

    r = 5
    issue_rows = 0
    crit = []
    TOT = {'pe': 0, 'pm': 0, 'ge': 0.0, 'gm': 0.0, 'me': 0.0, 'mm': 0.0,
           'pke': {}, 'pkm': {}, 'cte': {}, 'ctm': {}, 'st_bad': 0, 'transit': 0, 'dg': 0, 'reefer': 0,
           'shed_bad': 0, 'dest_bad': 0, 'mv_bad': 0, 'mv_review': 0, 'tax_bad': 0}
    # [bundle-enter-check] B/L แตก (split) ต้องเรียงต่อกัน: HASLS00000000000 แล้วตามด้วย …664A–L ทันที
    # (เดิมเรียงตามความยาวก่อน ทำให้ B/L ย่อยไปกองท้ายรายงาน — ผู้ใช้แจ้ง 2026-11-25)
    sub = sorted(MAN)
    if MF_ORDER:
        _ix = {b: i for i, b in enumerate(MAN)}
        def _key(b):
            base = next((b[:k] for k in range(len(b) - 1, len(b) - 3, -1)
                         if b[:k] in _ix and re.fullmatch(r'[A-Z]{1,2}', b[k:])), None)
            return (_ix[base], 1, _ix[b]) if base else (_ix[b], 0, 0)
        sub = sorted(MAN, key=_key)

    for bl in sub:
        m = MAN[bl]
        e = ENT.get(bl)
        notes, urgent, cs = [], [], {}

        def mk(col, ok):
            cs[col] = 'ok' if ok else 'diff'

        if not e:
            _pm, _gm, _mm = pkgnum(m['pkg_hdr']), num(m['gw']), num(m['meas'])
            xc = compute_extra_checks(m, None)
            extra_notes = [xc[k]['note'] for k in ('shed', 'dest', 'mv', 'tax') if xc[k]['note']]
            note_txt = 'ไม่พบ B/L นี้ในเอกสาร ENTER' + (' ; ' + ' ; '.join(extra_notes) if extra_notes else '')
            vals = [f'{WARN} ไม่มีเอกสาร ENTER เทียบ',
                    f'{WARN} {bl}', '—', m['cons'] or m['notify'], '—', ';'.join(m['cont']),
                    '—', canon_status(m['status']) or m['status'] or '(ว่าง)',
                    '—', '—', _pm if _pm is not None else (m['pkg_hdr'] or '-'), canon_pkg(m['pkg_hdr']) or '-',
                    '—', f'{_gm:,.3f}' if _gm is not None else '-',
                    '—', f'{_mm:,.3f}' if _mm is not None else '-',
                    '—', m['marks'], '—', m['desc'], '-', '-',
                    extract_transit_phrase(m['transit']) or '-',
                    xc['shed']['text'], xc['dest']['text'], xc['mv']['text'], xc['tax']['text'],
                    note_txt]
            extra_ok = {COL_SHED: xc['shed']['ok'], COL_DESTCODE: xc['dest']['ok'],
                        COL_MOVEMENT: xc['mv']['ok'], COL_TAXID: xc['tax']['ok']}
            if xc['shed']['ok'] is False: TOT['shed_bad'] += 1
            if xc['dest']['ok'] is False: TOT['dest_bad'] += 1
            if xc['mv']['ok'] is False: TOT['mv_bad'] += 1
            if xc['mv']['ok'] == 'review': TOT['mv_review'] += 1
            if xc['tax']['ok'] is False: TOT['tax_bad'] += 1
            vals = _reorder(vals)
            extra_ok = _remap_cols(extra_ok)
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                okx = extra_ok.get(j)
                if okx is False:
                    c.fill = f_red
                elif okx == 'review':
                    c.fill = f_org
                elif not MF_ORDER or j == 2:
                    c.fill = f_yel_dk if MF_ORDER else f_yel
                c.border = BORD
                c.font = F_bad if (j in (1, 2, COL_NOTE) or okx in (False, 'review')) else F_base
                c.alignment = Alignment(wrap_text=True, vertical='top',
                                         horizontal=('right' if j in NUMCOL else 'left'))
            if not MF_ORDER:
                if _pm: TOT['pm'] += _pm
                if _gm: TOT['gm'] += _gm
                if _mm: TOT['mm'] += _mm
            else:
                TOT['no_ent'] = TOT.get('no_ent', 0) + 1
            r += 1
            issue_rows += 1
            crit.append(f'{bl}: ไม่มีเอกสาร ENTER')
            if extra_notes:
                crit.append(f'{bl}: ' + ' ; '.join(extra_notes))
            continue

        # CONSIGNEE (เทียบ ENTER กับ consignee + notify ของ MANIFEST)
        ne = norm_co(e['cons'])
        mc, mn = norm_co(m['cons']), norm_co(m['notify'])
        hit_c = bool(ne and mc and comatch(ne, mc))
        hit_n = bool(ne and mn and comatch(ne, mn))
        cons_ok = bool(hit_c or hit_n)
        mk(3, cons_ok); mk(4, cons_ok)
        if not cons_ok:
            notes.append(f"CONSIGNEE ไม่ตรง (ENTER: {e['cons']} / MANIFEST C:{m['cons']} N:{m['notify']})")
        elif hit_n and not hit_c:
            cs[3] = 'warn'
            notes.append(f"CONSIGNEE(MANIFEST) ช่อง C: = '{m['cons']}' ไม่ครบ — ชื่อเต็มตรงกับ Notify")

        # CONTAINER
        # ENTER บางฟอร์ม (Union World) ระบุหลายตู้ต่อ B/L — ถ้ามีมากกว่า 1 ตู้ต้องตรงกับ MANIFEST ครบทุกตู้
        e_cs = sorted(set(CONT_RE.findall(e['cont'] or '')))
        e_c = ';'.join(e_cs)
        # จำนวนตู้ต้องเท่ากันด้วย — ENTER 1 ตู้ แต่ MF 2 ตู้ = ไม่ตรง (ผู้ใช้ 2026-12-01, CHBA HASLC00000000000)
        cont_ok = bool(e_cs) and set(e_cs) == set(m['cont'])
        mk(5, cont_ok); mk(6, cont_ok)
        if not cont_ok:
            notes.append(f"CONTAINER ไม่ตรง (ENTER: {e_c or ('ไม่ระบุใน ENTER' if MF_ORDER else '-')} / "
                         f"MANIFEST: {';'.join(m['cont']) or '-'})")

        # STATUS
        se_raw, sm_raw = e['status_raw'] or '', m['status'] or ''
        se, sm = canon_status(se_raw), canon_status(sm_raw)
        st_ok = (se == sm) if (se and sm) else True
        mk(7, st_ok); mk(8, st_ok)
        disp_e = (se_raw + (f'  (= {se})' if se and se_raw.strip() != se else '')) if se_raw else '(ไม่ระบุใน ENTER)'
        disp_m = (sm_raw + (f'  (= {sm})' if sm and sm_raw != sm else '')) if sm_raw else '(ว่าง)'
        if MF_ORDER and se and sm and se == sm:   # ผู้ใช้ 2026-11-27: STATUS ตรงกัน (ลากตู้/CY = CY ฯลฯ) → '-' ทั้ง 2 ช่อง
            disp_e = disp_m = '-'
            if se_raw.strip() != se:              # คำของลูกค้า (ด่วน / HOT BOX / เร่งเปิดตู้) ยังเก็บไว้ในหมายเหตุ
                notes.append(f"STATUS ตรง ({se}) — ENTER: {se_raw.strip()}")
        if not st_ok:
            TOT['st_bad'] += 1
            notes.append(f"STATUS ไม่ตรง (ENTER {se_raw} = {se} / MANIFEST {sm_raw} = {sm})")

        # TOTAL PACKAGE
        pe, pm = e['pkgs'], pkgnum(m['pkg_hdr'])
        pk_ok = (pe is not None and pm is not None and pe == pm)
        mk(9, pk_ok); mk(11, pk_ok)
        if not pk_ok:
            notes.append(f"TOTAL PACKAGE ไม่ตรง (ENTER {pe if pe is not None else '-'} / "
                         f"MANIFEST {pm if pm is not None else '(ไม่มี)'})")

        # PACKAGING (ชนิดบรรจุภัณฑ์)
        ke, km = canon_pkg(e['pkgtype']), canon_pkg(m['pkg_hdr'])
        pg_ok = bool(ke and km and (ke == km or ((ke in km or km in ke)
                                                  and ('WOODEN' in ke) == ('WOODEN' in km))))
        mk(10, pg_ok); mk(12, pg_ok)
        if not pg_ok:
            notes.append(f"PACKAGING ไม่ตรง (ENTER {ke or e['pkgtype'] or '-'} / "
                         f"MANIFEST {km or m['pkg_hdr'] or '(ไม่มี)'})")

        # GROSS WEIGHT
        ge, gm = e['gw'], num(m['gw'])
        gw_ok = (ge is not None and gm is not None and round(ge, 2) == round(gm, 2))
        if (gm in (0, None)) and ge:
            gw_ok = False
        mk(13, gw_ok); mk(14, gw_ok)
        if not gw_ok:
            extra = ' — MANIFEST = 0.000 (ค่าหาย) แต่ ENTER มีค่าจริง' if (gm in (0, None) and ge) else ''
            notes.append(f"GROSS WEIGHT ไม่ตรง (ENTER {ge} / MANIFEST {gm}){extra}")

        # MEASUREMENT
        me_, mm = e['meas'], num(m['meas'])
        ms_ok = (me_ is not None and mm is not None and round(me_, 3) == round(mm, 3))
        if (mm in (0, None)) and me_:
            ms_ok = False
        mk(15, ms_ok); mk(16, ms_ok)
        if not ms_ok:
            extra = ' — MANIFEST = 0.000 (ค่าหาย) แต่ ENTER มีค่าจริง' if (mm in (0, None) and me_) else ''
            notes.append(f"MEASUREMENT ไม่ตรง (ENTER {me_} / MANIFEST {mm}){extra}")

        # MARKS / DESCRIPTION — เตือนทุก B/L ที่ข้อมูลไม่เหมือนกัน (เข้มงวด ไม่ตัดทอนข้อความ)
        if e.get('combined_text'):
            # ENTER เอกสารนี้แยกคอลัมน์ MARKS & NOS / DESCRIPTIONS OF GOODS ตามตำแหน่ง x0 ในหน้า PDF
            # ได้แล้ว (e['marks'] / e['desc'] จริง ไม่ใช่บล็อกเดียวกันซ้ำสองช่อง) แต่จุดตัด MARKS/DESC
            # ของ MANIFEST มาจากตำแหน่งตัดบรรทัดของ Excel ซึ่งอาจไม่ตรงกับจุดตัดของ ENTER เป๊ะ — เทียบ
            # ทั้งก้อน (marks+desc รวมกัน) ด้วย same_detail (ตัวหนังสือ/ตัวเลขล้วน ไม่สนใจช่องว่าง/
            # เครื่องหมายวรรคตอนเลย ไม่จับผิดกรณี PDF/Excel แทรกช่องว่างกลางคำผิดที่ เช่น "CO." เป็น
            # "C O.") แต่ยังต้องเตือนทุกครั้งที่เนื้อหาจริงต่างกัน (คำ/ประโยคเพิ่มหรือขาดหาย) ทุก B/L —
            # เทียบทีละคอลัมน์ (MARKS กับ MARKS, DESC กับ DESC) ไม่ใช่เหมารวมเทียบทั้งก้อนแล้วเตือนทั้ง
            # 4 ช่องพร้อมกัน เพราะถ้าคอลัมน์หนึ่งเหมือนกันเป๊ะอยู่แล้ว (เช่น MARKS ตรงกันทุกตัวอักษร)
            # แต่ดันโดนเตือนไปด้วยเพราะอีกคอลัมน์ต่าง คนตรวจจะงงว่าช่องที่เหมือนกันมันผิดตรงไหน
            if same_detail(e['marks'], m['marks']) is False:
                cs[17] = cs[18] = 'warn'
                notes.append(f"MARKS ไม่ตรงกัน (ไม่นับช่องว่าง) — (ENTER: {e['marks'] or '(ว่าง)'} / "
                             f"MANIFEST: {m['marks'] or '(ว่าง)'})")
            else:
                mk(17, True); mk(18, True)
            if same_detail(e['desc'], m['desc']) is False:
                cs[19] = cs[20] = 'warn'
                notes.append(f"DESCRIPTION ไม่ตรงกัน (ไม่นับช่องว่าง) — (ENTER: {e['desc'] or '(ว่าง)'} / "
                             f"MANIFEST: {m['desc'] or '(ว่าง)'})")
            else:
                mk(19, True); mk(20, True)
        else:
            if same_detail(e['marks'], m['marks']) is False:
                mk(17, False); mk(18, False)
                notes.append(f"MARKS ไม่เหมือนกัน (ENTER: {e['marks'] or '(ว่าง)'} / MANIFEST: {m['marks'] or '(ว่าง)'})")
            else:
                mk(17, True); mk(18, True)
            if same_detail(e['desc'], m['desc']) is False:
                mk(19, False); mk(20, False)
                notes.append(f"DESCRIPTION ไม่เหมือนกัน (ENTER: {e['desc'] or '(ว่าง)'} / MANIFEST: {m['desc'] or '(ว่าง)'})")
            else:
                mk(19, True); mk(20, True)

        # REEFER TEMP / DG (CLASS/UN) — พบที่ฝั่งใดก็ต้องเตือนเสมอ (มีผลทางกฎหมาย)
        re_e, re_m = e['reefer'] or '', m['reefer'] or ''
        dg_e, dg_m = e['dg'] or '', m['dg'] or ''
        reefer = ' | '.join(p for p in ((f'ENTER: {re_e}' if re_e else ''),
                                        (f'MANIFEST: {re_m}' if re_m else '')) if p) or '-'
        dg = ' | '.join(p for p in ((f'ENTER: {dg_e}' if dg_e else ''),
                                    (f'MANIFEST: {dg_m}' if dg_m else '')) if p) or '-'
        # [bundle-enter-check] ผู้ใช้ 2026-11-27: TEMP ตรงกันทั้ง 2 ฝั่ง ไม่ต้องเตือน — แต่ MF ไม่มี VENT ต้องเตือน ;
        # DG ที่ UN ตรงกัน (และ CLASS ตรงกันเมื่อมีทั้ง 2 ฝั่ง) ไม่ต้องเตือน
        _mf_txt = ' '.join(str(m.get(k) or '') for k in ('desc', 'reefer', 'marks', 'transit')).upper()
        _vent = re.search(r'VENT(?:ILATION)?\s*[:=]?\s*([A-Z0-9./ ]{0,12}?)(?=\s|$|HS\b)', _mf_txt)
        _t = lambda s: (lambda q: float(q.group(0)) if q else None)(re.search(r'[-+]?\d+(?:\.\d+)?', s or ''))
        _un = lambda s: set(re.findall(r'UN\s*(\d{4})', s or '', re.I))
        _cl = lambda s: set(re.findall(r'CLASS\s*(\d(?:\.\d)?)', s or '', re.I))
        reefer_ok = bool(re_e and re_m and _t(re_e) is not None and _t(re_e) == _t(re_m))
        # ผู้ใช้ 2026-11-27: ENTER ต้องระบุ CLASS และ UN ครบตามที่ MF มี — ขาด = เตือน
        dg_ok = bool(dg_e and dg_m and (_un(dg_m) or _cl(dg_m)) and _un(dg_e) == _un(dg_m)
                     and (not _cl(dg_m) or _cl(dg_e) == _cl(dg_m)))
        _dg_typo = [f'{w} {x}' for w, x in (('ENTER', dg_e), ('MANIFEST', dg_m)) if re.search(r'\bCLAS{3,}', x, re.I)]
        if _dg_typo:
            dg_ok = False     # ผู้ใช้ 2026-12-17: CLASS เท่านั้น — 'CLASSS' = สะกดผิด ต้องเตือน
        _dg_miss = [x for x, f in (('CLASS', _cl), ('UN', _un)) if f(dg_m) and not f(dg_e)] if dg_m else []
        if reefer_ok and MF_ORDER:
            if _vent:
                mk(21, True)
                reefer = '-'      # ผู้ใช้ 2026-11-27: TEMP ตรงกันและ MF มี VENT = '-'
            else:
                cs[21] = 'diff'
                TOT['reefer'] += 1
                reefer = f"{re_m}  (MF ไม่มี VENT)"
                notes.append(f"REEFER TEMP ตรงกัน ({re_m}) แต่ MANIFEST ไม่ระบุ VENT — ต้องเพิ่ม/ยืนยัน VENT")
                urgent.append(f"{WARN} MF ไม่มี VENT")
        elif re_e or re_m:
            mk(21, False)
            TOT['reefer'] += 1
            tail = 'อีกฝั่งไม่ระบุ ; ' if bool(re_e) != bool(re_m) else ''
            notes.append(f"REEFER TEMP {reefer} — {tail}ต้องสำแดงตู้เย็น/ยืนยันอุณหภูมิในใบขน")
            urgent.append(f"{WARN} REEFER {re_e or re_m}")
        else:
            mk(21, True)
        if dg_ok and MF_ORDER:
            mk(22, True)
            dg = '-'          # ผู้ใช้ 2026-11-27: ถูกต้องและตรงกัน = '-' (ไม่ตรง = เตือน)
        elif dg_e or dg_m:
            mk(22, False)
            TOT['dg'] += 1
            tail = 'อีกฝั่งไม่ระบุ ; ' if bool(dg_e) != bool(dg_m) else ''
            if MF_ORDER and _dg_miss:
                tail = f"ENTER ไม่ระบุ {' / '.join(_dg_miss)} ; "
            if _dg_typo:
                tail = f"สะกดผิด ต้องเป็น CLASS ({' / '.join(_dg_typo)}) ; "
            notes.append(f"DG {dg} — {tail}ต้องสำแดงวัตถุอันตราย (CLASS/UN) + แนบ MSDS/DGD")
            urgent.append(f"{WARN} DG สะกดผิด (ต้องเป็น CLASS)" if _dg_typo
                          else f"{WARN} DG ENTER ไม่ระบุ {' / '.join(_dg_miss)}" if MF_ORDER and _dg_miss
                          else f"{WARN} DG {dg_e or dg_m}")
        else:
            mk(22, True)

        # TRANSIT / TRANSHIPMENT — โชว์เฉพาะใจความ "INTRANSIT TO x" / "TRANSHIPMENT TO x" สั้น ๆ
        # (ไม่เอาป้าย ENTER:/MANIFEST: หรือรายละเอียดเส้นทางอ้อมมาปนในคอลัมน์)
        te, tm = e['transit_raw'] or '', m['transit'] or ''
        te_p, tm_p = extract_transit_phrase(te), extract_transit_phrase(tm)
        parts = [p for p in (te_p, tm_p) if p]
        transit_disp = ' / '.join(dict.fromkeys(parts)) if parts else '-'
        # [bundle-enter-check] ผู้ใช้ 2026-11-27: TRANSIT/TRANSHIPMENT ถูกต้องตามกฎ = '-' — ทั้ง 2 ฝั่งระบุตรงกัน
        # และประเทศปลายทาง / CARGO MOVEMENT ของ MF ถูกต้อง → ไม่เตือน (ค่าจริงแสดงเฉพาะตอนไม่ตรง/ต้องตรวจ)
        _xt = compute_extra_checks(m, e) if (MF_ORDER and te_p and tm_p) else None
        transit_ok = bool(_xt and re.sub(r'[^A-Z]', '', te_p.upper()) == re.sub(r'[^A-Z]', '', tm_p.upper())
                          and _xt['dest']['ok'] is True and _xt['mv']['ok'] in (True, None))
        if transit_ok:
            mk(23, True)
            notes.append(f"TRANSIT ตรงกันและถูกต้องตามกฎ ({transit_disp})")
            transit_disp = '-'
        elif parts:
            mk(23, False)
            TOT['transit'] += 1
            notes.append(f"พบคำ transit/transhipment — {transit_disp} (ไม่ใช่ LOCAL, ตรวจประเภทใบขน: ถ่ายลำ/ผ่านแดน)")
            urgent.append(f"{WARN} {transit_disp}")
        else:
            mk(23, True)

        # ── กฎเพิ่มเติม 4 ข้อ: SHED NO. / ประเทศปลายทาง / CARGO MOVEMENT / TAX ID vs NOTIFY ──
        # ตรวจจากข้อมูลภายใน MANIFEST เองเป็นหลัก (ไม่ต้องพึ่ง ENTER) ยกเว้น CARGO MOVEMENT กรณีปลายทาง
        # เป็นลาวที่ต้องเทียบกับ ENTER เท่านั้น (ดู check_movement())
        xc = compute_extra_checks(m, e)
        for col, key, tag in ((COL_SHED, 'shed', 'SHED'), (COL_DESTCODE, 'dest', 'ปลายทาง'),
                               (COL_MOVEMENT, 'mv', 'MOVEMENT'), (COL_TAXID, 'tax', 'TAX ID')):
            okx = xc[key]['ok']
            if okx is None:
                mk(col, True)
            elif okx == 'review':
                cs[col] = 'warn'
                TOT['mv_review'] += 1
                notes.append(xc[key]['note'])
                urgent.append(f"{WARN} {tag} ต้องตรวจสอบด้วยคน")
                crit.append(f"{bl}: {tag} ต้องตรวจสอบด้วยคน — {xc[key]['note']}")
            else:
                mk(col, okx)
                if not okx:
                    if key == 'shed': TOT['shed_bad'] += 1
                    elif key == 'dest': TOT['dest_bad'] += 1
                    elif key == 'mv': TOT['mv_bad'] += 1
                    elif key == 'tax': TOT['tax_bad'] += 1
                    notes.append(xc[key]['note'])
                    urgent.append(f"{WARN} {tag} {xc[key]['text']}")
                    crit.append(f"{bl}: {xc[key]['note']}")

        # เอกสาร ENTER ที่ parse ด้วย fallback ทั่วไป (layout ที่ไม่รู้จัก) หรือด้วย layout A/B ที่รู้จัก
        # แต่พบ anchor น้อยเกินกว่าจะเชื่อว่าเป็น layout หลักของทั้งฉบับจริง (low_confidence) แม่นยำน้อย
        # กว่ามาก — ลดระดับทุกจุดที่ไม่ตรงกัน (ยกเว้น DG/REEFER/TRANSIT ที่ต้องเตือนเสมอเมื่อพบคำเหล่านี้
        # ไม่ว่าจะมั่นใจแค่ไหน) จาก "แดง=ผิดแน่นอน" เป็น "ส้ม=ต้องตรวจสอบด้วยคน" แทน
        if e.get('generic_layout') or e.get('low_confidence'):
            for c in list(cs):
                if cs[c] == 'diff' and c not in (21, 22, 23, COL_SHED, COL_DESTCODE, COL_TAXID):
                    cs[c] = 'warn'
            notes.append('ENTER เอกสารนี้ดึงข้อมูลด้วยความมั่นใจต่ำ (layout ไม่ชัดเจน/พบ anchor น้อยเกินไป) — '
                          'ตรวจสอบทุกช่องที่ไฮไลต์ส้มด้วยคน')

        diff = [c for c, s in cs.items() if s == 'diff']
        warn_cols = [c for c, s in cs.items() if s == 'warn']
        if diff or warn_cols:
            issue_rows += 1
        LBL = {3: 'CONSIGNEE', 4: 'CONSIGNEE', 5: 'CONTAINER', 6: 'CONTAINER', 7: 'STATUS', 8: 'STATUS',
               9: 'PACKAGE', 11: 'PACKAGE', 10: 'PACKAGING', 12: 'PACKAGING', 13: 'G.W.', 14: 'G.W.',
               15: 'MEAS.', 16: 'MEAS.', 17: 'MARKS', 18: 'MARKS', 19: 'DESC', 20: 'DESC',
               21: 'REEFER', 22: 'DG', 23: 'TRANSIT',
               COL_SHED: 'SHED', COL_DESTCODE: 'ปลายทาง', COL_MOVEMENT: 'MOVEMENT', COL_TAXID: 'TAX ID'}
        # REEFER/DG/TRANSIT และ 4 คอลัมน์ใหม่ (SHED/ปลายทาง/MOVEMENT/TAX ID) ผูก urgent.append() ของตัวเอง
        # ไว้แล้วข้างบน (มีรายละเอียดมากกว่าป้ายชื่อคอลัมน์เฉย ๆ) ตัดออกจาก tags/wtags กันข้อความซ้ำ
        _OWN_URGENT = (21, 22, 23, COL_SHED, COL_DESTCODE, COL_MOVEMENT, COL_TAXID)
        if diff:
            tags = sorted({LBL[c] for c in diff if c not in _OWN_URGENT})
            if tags:
                urgent.insert(0, f"{WARN} ไม่ตรง: " + ', '.join(tags))
                crit.append(f"{bl}: ไม่ตรง " + ', '.join(tags))
        elif warn_cols:
            # ไม่มีจุดที่ฟันธงว่าผิด (แดง) แต่มีจุดที่ต้องให้คนยืนยัน (ส้ม เช่น ดึงข้อมูลด้วยความมั่นใจ
            # ต่ำ) — ห้ามให้คอลัมน์สรุปผลเร่งด่วนขึ้นว่า "ผ่าน" เฉย ๆ ไม่งั้นคนตรวจจะข้ามแถวนี้ไปทั้งที่
            # ยังมีช่องส้มให้ตรวจอยู่
            wtags = sorted({LBL[c] for c in warn_cols if c in LBL and c not in _OWN_URGENT})
            urgent.insert(0, f"{WARN} ต้องตรวจสอบ: " + ', '.join(wtags) if wtags else f'{WARN} ต้องตรวจสอบด้วยคน')
        if urgent and not urgent[0].startswith(WARN):
            urgent[0] = f'{WARN} {urgent[0]}'
        urgent_txt = ' ; '.join(dict.fromkeys(urgent)) if urgent else f'{OK} ผ่าน'

        if pe is not None: TOT['pe'] += pe
        if pm is not None: TOT['pm'] += pm
        if ge is not None: TOT['ge'] += ge
        if gm is not None: TOT['gm'] += gm
        if me_ is not None: TOT['me'] += me_
        if mm is not None: TOT['mm'] += mm
        if ke: TOT['pke'][ke] = TOT['pke'].get(ke, 0) + (pe or 0)
        if km: TOT['pkm'][km] = TOT['pkm'].get(km, 0) + (pm or 0)
        for x in e_cs: TOT['cte'][x] = TOT['cte'].get(x, 0) + 1
        for x in m['cont']: TOT['ctm'][x] = TOT['ctm'].get(x, 0) + 1

        row = [urgent_txt, bl,
               e['cons'], m['cons'] or m['notify'],
               e_c or ('(ไม่ระบุใน ENTER)' if MF_ORDER else ''), ';'.join(m['cont']),   # ผู้ใช้ 2026-11-27
               disp_e, disp_m,
               pe if pe is not None else '-', ke or e['pkgtype'] or '-',
               pm if pm is not None else '(ไม่มี)', km or m['pkg_hdr'] or '(ไม่มี)',
               f'{ge:,.3f}' if ge is not None else '-', f'{gm:,.3f}' if gm is not None else '-',
               f'{me_:,.3f}' if me_ is not None else '-', f'{mm:,.3f}' if mm is not None else '-',
               e['marks'], m['marks'],
               e['desc'], m['desc'],
               reefer, dg, transit_disp,
               xc['shed']['text'], xc['dest']['text'], xc['mv']['text'], xc['tax']['text'],
               ' ; '.join(notes) if notes else '-']
        # [bundle-enter-check] ผู้ใช้ 2026-11-27: "ช่องที่ตรงกันอื่น ๆ ให้ใส่ - ด้วย" — คู่ ENTER/MANIFEST ที่ตรงกัน
        # (CNEE, CNTR, TOTAL PKG, PKG., G.W., MEAS., MARKS, DESC.) แสดง '-' ทั้ง 2 ช่อง ; ไม่ตรง = ค่าจริง + แดง/ส้ม.
        # แถวที่อ่านด้วย OCR คงค่าไว้ (ต้องตรวจด้วยตา)
        # [bundle-enter-check] ผู้ใช้ 2026-12-17 (SWVG WIDE LOGISTICS): ช่องที่อ่านจากข้อความจริงของหน้า (ไม่ใช่ OCR ของภาพ)
        # เช่น 'CONSIGNEE : …' ใต้ภาพตาราง ตรงกัน = '-' เหมือนแถวปกติ ; ช่องที่มาจากภาพยังคงค่าไว้ให้ตรวจด้วยตา
        _pairs = ((3, 4), (5, 6), (9, 11), (10, 12), (13, 14), (15, 16), (17, 18), (19, 20))
        if MF_ORDER and e.get('ocr') and e.get('text_fields'):
            _fc = {'cons': (3, 4), 'cont': (5, 6)}
            _pairs = tuple(_fc[f] for f in e['text_fields'] if f in _fc)
        if MF_ORDER and (not e.get('ocr') or e.get('text_fields')):
            for a_, b_ in _pairs:
                if cs.get(a_) == 'ok' and cs.get(b_) == 'ok' and row[a_ - 1] not in (None, '') \
                        and row[b_ - 1] not in (None, ''):
                    row[a_ - 1] = row[b_ - 1] = '-'
        # สลับลำดับคอลัมน์จาก "เดิม" (ที่ใช้อ้างอิงในตรรกะข้างบนทั้งหมด) เป็นลำดับ "จริง" ตาม HEAD —
        # ดูคอมเมนต์ตรง _OLD_TO_NEW ด้านบนไฟล์
        row = _reorder(row)
        cs = _remap_cols(cs)
        has_diff = bool(diff)
        has_warn = any(s == 'warn' for s in cs.values())
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v)
            s = cs.get(j, 'ok')
            c.fill = {'ok': f_ok, 'diff': f_red, 'warn': f_org}[s]
            c.font = F_bad if s in ('diff', 'warn') else F_base
            c.alignment = Alignment(wrap_text=True, vertical='top',
                                     horizontal=('right' if j in NUMCOL else 'left'))
            c.border = BORD
            if j == 1:
                if has_diff:
                    c.font = F_bad; c.fill = f_red
                elif has_warn:
                    c.font = F_bad; c.fill = f_org
                else:
                    c.font = Font(name=FN, size=FS, bold=True, color='006100'); c.fill = f_grn
            if j == COL_NOTE:
                c.font = F_bad if (has_diff or has_warn) else F_base
                c.fill = f_red if has_diff else (f_org if has_warn else f_ok)
                if v in (None, '-', ''):
                    c.fill = f_ok
                elif (has_diff or has_warn) and not str(v).startswith(WARN):
                    c.value = f'{WARN} {v}'
        for j, s in cs.items():
            if s in ('diff', 'warn'):
                cc = ws.cell(r, j)
                if cc.value not in (None, '') and not str(cc.value).startswith(WARN):
                    cc.value = f'{WARN} {cc.value}'
        r += 1

    # B/L ที่มีอยู่ใน ENTER แต่ไม่มีใน MANIFEST เลย — วิกฤต: สินค้าอาจตกหล่นจากใบขนทั้งรายการ
    # (ตรงข้ามกับกรณี "ไม่มี ENTER เทียบ" ด้านบน ซึ่งอย่างน้อยยังมีของอยู่ใน MANIFEST)
    extra_bls = sorted((b for b in ENT if b not in MAN), key=lambda b: (len(b), b))
    for bl in extra_bls:
        e = ENT[bl]
        pe, ge, me_ = e['pkgs'], e['gw'], e['meas']
        # แถวที่มาจาก fallback ทั่วไป หรือ layout A/B ที่พบ anchor น้อยเกินไปจะเชื่อได้เต็มร้อย มีโอกาส
        # เป็นขยะจากการอ่านข้อความผิด (เช่น เลข B/L ที่ตัดขึ้นบรรทัดใหม่กลางคันแล้วจับได้แค่บางส่วน)
        # มากกว่าจะเป็น B/L ที่ตกหล่นจริง — ทำเป็นส้ม "ต้องตรวจสอบด้วยคน" แทนแดง "วิกฤต" เพื่อไม่ให้
        # ตื่นตระหนกเกินจริงจากความไม่แม่นยำของตัวอ่านเอง (ต่างจาก layout A/B ที่พบ anchor มากพอ ซึ่ง
        # ความมั่นใจสูงกว่ามากจึงยังคงแดง)
        is_generic = bool(e.get('generic_layout') or e.get('low_confidence'))
        headline = (f'{WARN} พบข้อความคล้ายเลข B/L นี้ใน ENTER (ความมั่นใจต่ำ) แต่ไม่มีใน MANIFEST — '
                    f'ตรวจสอบด้วยคนว่าเป็น B/L จริงหรือขยะจากการอ่านข้อความ' if is_generic
                    else f'{WARN} มีใน ENTER แต่ไม่มีใน MANIFEST — เสี่ยงตกหล่นจากใบขน')
        note = (f'{WARN} B/L นี้ไม่พบใน MANIFEST — ดึงข้อมูลมาด้วยความมั่นใจต่ำ ตรวจสอบด้วยคนก่อนแจ้งสายเรือ/ลูกค้า'
                if is_generic else
                f'{WARN} B/L นี้ไม่มีอยู่ใน MANIFEST เลย — ของอาจตกหล่นจากใบขนทั้งรายการ ต้องแจ้งสายเรือ/ลูกค้าด่วน')
        vals = [headline,
                f'{WARN} {bl}', e['cons'], '—', e['cont'] or '', '—',
                e['status_raw'] or '(ไม่ระบุใน ENTER)', '—',
                pe if pe is not None else '-', canon_pkg(e['pkgtype']) or e['pkgtype'] or '-', '—', '—',
                f'{ge:,.3f}' if ge is not None else '-', '—',
                f'{me_:,.3f}' if me_ is not None else '-', '—',
                e['marks'], '—', e['desc'], '—',
                e['reefer'] or '-', e['dg'] or '-',
                extract_transit_phrase(e['transit_raw']) or '-',
                '—', '—', '—', '—',
                note]
        vals = _reorder(vals)
        fill = f_org if is_generic else f_red
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.fill = fill
            c.border = BORD
            c.font = F_bad
            c.alignment = Alignment(wrap_text=True, vertical='top',
                                     horizontal=('right' if j in NUMCOL else 'left'))
        if pe: TOT['pe'] += pe
        if ge: TOT['ge'] += ge
        if me_: TOT['me'] += me_
        r += 1
        issue_rows += 1
        crit.insert(0, f'{bl}: ' + ('⚠ อยู่ใน ENTER (layout ไม่รู้จัก) แต่ไม่มีใน MANIFEST — ตรวจสอบด้วยคน' if is_generic
                                     else '⚠⚠ อยู่ใน ENTER แต่ไม่มีใน MANIFEST เลย (วิกฤต)'))

    data_last = r - 1

    # ───────── แถวยอดรวม ─────────
    pe_ok = TOT['pe'] == TOT['pm']
    ge_ok = round(TOT['ge'], 2) == round(TOT['gm'], 2)
    me_ok = round(TOT['me'], 3) == round(TOT['mm'], 3)
    _pk = lambda dd: ' / '.join(f'{k} {v}' for k, v in sorted(dd.items())) or '-'
    _ct = lambda dd: ', '.join(sorted(dd)) or '-'          # ตู้เหมือนกันนับเป็น 1
    na = len(sub)
    _all_ok = (pe_ok and ge_ok and me_ok and not TOT['st_bad'] and not TOT['transit']
               and not TOT['dg'] and not TOT['reefer'] and not TOT['shed_bad'] and not TOT['dest_bad']
               and not TOT['mv_bad'] and not TOT['mv_review'] and not TOT['tax_bad'])

    decl_bits = []
    if ent_declared:
        decl_bits.append('ENTER: ' + ' / '.join(
            f"{ent_declared[k]:,.3f}" if isinstance(ent_declared[k], float) else str(ent_declared[k])
            for k in ('pkg', 'gw', 'meas') if k in ent_declared))
    if man_declared:
        decl_bits.append('MANIFEST(GRAND TOTAL): ' + ' / '.join(
            f"{man_declared[k]:,.3f}" if isinstance(man_declared[k], float) else str(man_declared[k])
            for k in ('pkg', 'gw', 'meas') if k in man_declared))
    decl_txt = ('ยอดที่ระบุในเอกสาร — ' + '  |  '.join(decl_bits) + '  ||  ') if decl_bits else ''

    # ยอดรวมตรงกันแต่มีจุดอื่นต้องตรวจ (TRANSIT/DG/...) — อย่าเขียนว่า "ยอดรวมไม่ตรง" ให้เข้าใจผิด บอกให้ชัดว่าเป็นเรื่องอะไร
    _flags = [f'{lbl} {TOT[k]} B/L' for k, lbl in (('st_bad', 'STATUS ไม่ตรง'), ('transit', 'TRANSIT'), ('dg', 'DG'),
              ('reefer', 'REEFER'), ('shed_bad', 'SHED ไม่ตรง'), ('dest_bad', 'ปลายทางไม่ตรง'), ('mv_bad', 'MOVEMENT ไม่ตรง'),
              ('mv_review', 'MOVEMENT ต้องตรวจ'), ('tax_bad', 'TAX ID ไม่ตรง')) if TOT[k]]
    _tot_ok = pe_ok and ge_ok and me_ok
    trow = [(f'{OK} ยอดรวม ENTER = MANIFEST' if _all_ok
             else f'{WARN} ยอดรวมตรงกัน แต่มีจุดต้องตรวจ: ' + ', '.join(_flags) if _tot_ok
             else f'{WARN} ยอดรวมไม่ตรง — ตรวจด่วน'),
            'TOTAL / ยอดรวม',
            f'{na} B/L ย่อย', f'{na} B/L ย่อย',
            # ผู้ใช้ 2026-12-01: แถวยอดรวมแสดงแค่จำนวนตู้ ไม่ต้องกระจายเลขตู้
            f"{len(TOT['cte'])} ตู้", f"{len(TOT['ctm'])} ตู้",
            f"STATUS ไม่ตรง {TOT['st_bad']} B/L", f"STATUS ไม่ตรง {TOT['st_bad']} B/L",
            TOT['pe'], '',                     # ผู้ใช้ 2026-12-01: ช่อง PKG. (ชนิดหีบห่อ) ในแถวยอดรวมเว้นว่าง
            TOT['pm'], '',
            f"{TOT['ge']:,.3f}", f"{TOT['gm']:,.3f}",
            f"{TOT['me']:,.3f}", f"{TOT['mm']:,.3f}",
            '', '', '', '',
            f"{TOT['reefer']} B/L", f"{TOT['dg']} B/L", f"{TOT['transit']} B/L",
            f"SHED ไม่ตรง {TOT['shed_bad']} B/L", f"ปลายทางไม่ตรง {TOT['dest_bad']} B/L",
            f"MOVEMENT ไม่ตรง {TOT['mv_bad']} / ต้องตรวจ {TOT['mv_review']} B/L",
            f"TAX ID ไม่ตรง {TOT['tax_bad']} B/L",
            # ผู้ใช้ 2026-12-01: หมายเหตุแถวยอดรวม = ข้อความเตือนถาวร ตัวหนาสีแดง (ยอดไม่ตรงยังเห็นจากช่องแดงในแถวนี้)
            TOTAL_NOTE]
    trow = _reorder(trow)
    topb = Border(left=thin, right=thin, bottom=thin, top=Side(style='medium', color=NAVY))
    for j, v in enumerate(trow, 1):
        c = ws.cell(r, j, v)
        c.border = topb
        c.alignment = Alignment(wrap_text=True, vertical='center',
                                 horizontal=('right' if j in NUMCOL else 'left'))
        if j == 2:
            c.font = Font(name=FN, size=FS, bold=True, color='FFFFFF'); c.fill = f_hdr
        else:
            c.font = Font(name=FN, size=FS, bold=True); c.fill = f_ok
    for cols, ok in ((9, pe_ok), (11, pe_ok), (13, ge_ok), (14, ge_ok), (15, me_ok), (16, me_ok)):
        if not ok:
            cc = ws.cell(r, _OLD_TO_NEW[cols])
            cc.fill = f_red; cc.font = Font(name=FN, size=FS, bold=True, color=DKRED)
            if not str(cc.value).startswith(WARN): cc.value = f'{WARN} {cc.value}'
    if TOT['st_bad']:
        for cc in (ws.cell(r, _OLD_TO_NEW[7]), ws.cell(r, _OLD_TO_NEW[8])):
            cc.fill = f_red; cc.font = Font(name=FN, size=FS, bold=True, color=DKRED); cc.value = f'{WARN} {cc.value}'
    for cc, cnt in ((ws.cell(r, _OLD_TO_NEW[21]), TOT['reefer']), (ws.cell(r, _OLD_TO_NEW[22]), TOT['dg']),
                    (ws.cell(r, _OLD_TO_NEW[23]), TOT['transit']),
                    (ws.cell(r, _OLD_TO_NEW[COL_SHED]), TOT['shed_bad']),
                    (ws.cell(r, _OLD_TO_NEW[COL_DESTCODE]), TOT['dest_bad']),
                    (ws.cell(r, _OLD_TO_NEW[COL_MOVEMENT]), TOT['mv_bad'] + TOT['mv_review']),
                    (ws.cell(r, _OLD_TO_NEW[COL_TAXID]), TOT['tax_bad'])):
        if cnt:
            cc.fill = f_red; cc.font = Font(name=FN, size=FS, bold=True, color=DKRED); cc.value = f'{WARN} {cc.value}'
    ws.cell(r, 1).fill = f_grn if _all_ok else f_red
    ws.cell(r, 1).font = Font(name=FN, size=FS, bold=True, color=('006100' if _all_ok else DKRED))
    cn = ws.cell(r, COL_NOTE)
    cn.fill = PatternFill('solid', fgColor='FFFF00')          # ผู้ใช้ 2026-12-01: พื้นเหลือง
    cn.font = Font(name=FN, size=10, bold=True, color='FF0000')       # ผู้ใช้ 2026-12-01: ขนาด 10
    cn.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
    # ผู้ใช้ 2026-12-01: ความสูงแถวยอดรวมพอดีตัวหนังสือ (เดิม 99) — ประมาณจำนวนบรรทัดของช่องที่ยาวที่สุด
    import math
    def _nl(cc):
        t = str(cc.value or '')
        if not t:
            return 0
        sz = (cc.font.sz if cc.font is not None and cc.font.sz else FS)
        w = ws.column_dimensions[get_column_letter(cc.column)].width or 10
        n = len(re.sub(r'[ัิ-ฺ็-๎]', '', t))          # สระบน/ล่าง ไม่กินที่
        return math.ceil(n * sz / 11.0 * 0.95 / max(w - 1, 1)) * sz * 1.4
    _tot_r, _tot_n = r, len(trow)        # ตั้งความสูงหลังกำหนดความกว้างคอลัมน์ (ท้ายฟังก์ชัน)
    r += 1

    # ───────── แถวสรุป (row 2) + legend (row 3) ─────────
    master_bl = min(sub, key=len) if sub else ''
    c2 = ws.cell(2, 1, f'Vessel {vessel or "(ไม่ระบุ)"} | Master B/L {master_bl}')
    c2.font = Font(name=FN, size=FS, bold=True, color='000000')      # แถว 2 = สีดำ
    c2.alignment = Alignment(wrap_text=True, vertical='center')
    c3 = ws.cell(3, 1, "สี: ขาว=ไม่ผิด | เขียว=ผ่าน (ช่องสรุป) | แดง ⚠=ไม่ตรง/จุดเร่งด่วน | ส้ม=ต้องยืนยัน | "
                        + ("เหลืองเข้ม (ช่อง B/L NO.)=ไม่มี ENTER เทียบ ; เรียงตาม MF" if MF_ORDER else "เหลือง=ไม่มี ENTER เทียบ") + "    ||    "
                        "STATUS: CY,CY/CY,FCL,ลากตู้=CY ; LCL,ขน(ส่ง)=LCL ; CFS,LCL/CFS,เปิดตู้=LCL/CFS    ||    "
                        + ("SHED: ตรวจเฉพาะ THLKR=0332, BMT=0110, SCT=0302, DG ที่ DISCHARGE LAEM CHABANG=2826, LAOS/USED ENGINE ที่ DISCHARGE BANGKOK=0124/0126 ; DG: CLASS/UN ตรงกันครบ = ไม่เตือน (ENTER ไม่ระบุ CLASS/UN = เตือน) ; REEFER: TEMP ตรงกัน = ไม่เตือน "
                           "แต่ MF ไม่มี VENT = เตือน    ||    " if not CHECK_SHED else
                           f"SHED NO.: ต้องเป็น {EXPECTED_SHED} ทุก B/L (ตรง = -) ยกเว้น LAOS=0124 "
                           "(DISCHARGE BANGKOK)    ||    " if EXPECTED_SHED else
                           "SHED NO.: USED ENGINE/LAOS=0126/0124 (เฉพาะ DISCHARGE BANGKOK), DG=2826 (เฉพาะ LAEM "
                           "CHABANG), THLKR/BMT/SCT/UNITHAI=0332/0110/0302/0113    ||    ") +
                        "CARGO MOVEMENT: TRANSHIPMENT ต้องเป็น (3-TRANSHIPMENT) เสมอ ; TRANSIT ต้องเป็น (7-TRANSIT) เสมอ ยกเว้นไปลาวต้องตรงกับ ENTER เท่านั้น")
    c3.font = Font(name=FN, size=FS, bold=True, color=DKRED)         # แถวที่ 3 = สีแดง
    c3.alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 32

    width = [(32 if (j + 1) in WIDE else max(len(h) + 2, 9)) for j, h in enumerate(HEAD)]
    width[1] = 14   # B = B/L NO.
    for j, w in enumerate(width, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[_tot_r].height = max(18, max(_nl(ws.cell(_tot_r, j)) for j in range(1, _tot_n + 1)) + 4)
    ws.auto_filter.ref = f'A4:{get_column_letter(NC)}{data_last}'
    for rr in range(5, data_last + 1):
        ws.row_dimensions[rr].height = 26
    wb.save(outpath)
    return {'bl': len(sub), 'issue_rows': issue_rows, 'st_bad': TOT['st_bad'],
            'transit': TOT['transit'], 'dg': TOT['dg'], 'reefer': TOT['reefer'],
            'shed_bad': TOT['shed_bad'], 'dest_bad': TOT['dest_bad'],
            'mv_bad': TOT['mv_bad'], 'mv_review': TOT['mv_review'], 'tax_bad': TOT['tax_bad'], 'crit': crit}


# ═══════════════════════════ main ═══════════════════════════
def _find_one(patterns, folder):
    for pat in patterns:
        hits = glob.glob(os.path.join(folder, pat))
        if hits:
            return hits[0]
    return None


def main(argv=None):
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--manifest', default=None, help='พาธไฟล์ MANIFEST .xls/.xlsx (ค่าเริ่มต้น: หาให้อัตโนมัติ)')
    ap.add_argument('--enter', default=None, help='พาธไฟล์ ENTER .pdf (ค่าเริ่มต้น: หาให้อัตโนมัติ)')
    ap.add_argument('--indir', default='.', help='โฟลเดอร์ที่ใช้หาไฟล์อัตโนมัติ (ค่าเริ่มต้น: โฟลเดอร์ปัจจุบัน)')
    ap.add_argument('--outdir', default=None, help='โฟลเดอร์ผลลัพธ์ (ค่าเริ่มต้น: โฟลเดอร์เดียวกับ --indir)')
    ap.add_argument('--shed', default='', help='SHED NO. ที่ต้องเป็นสำหรับงานนี้ เช่น 0141 (ทุก B/L ยกเว้น LAOS)')
    ap.add_argument('--only-enter', action='store_true',
                    help='(ค่าเริ่มต้นแล้ว ตั้งแต่ 2026-11-06) รายงานเฉพาะ B/L ที่อยู่ใน ENTER')
    ap.add_argument('--all', action='store_true',
                    help='แสดงทุก B/L ใน M/F (ค่าเริ่มต้น: เฉพาะ B/L ที่มีใน ENTER)')
    a = ap.parse_args(argv)
    global EXPECTED_SHED
    ms = re.search(r'\d{3,4}', a.shed or '')
    EXPECTED_SHED = ms.group(0).zfill(4) if ms else ''

    indir = a.indir
    search_dirs = [os.path.join(indir, 'input'), indir]
    man_pats = ['MANIFEST*.xls', 'MANIFEST*.xlsx', '*.xls', '*.xlsx', 'MANIFEST*.pdf']
    manifest = a.manifest or next((_find_one(man_pats, d)
                                    for d in search_dirs if _find_one(man_pats, d)), None)
    ent_pats = ['ENTER*.pdf', '*.pdf']
    enter = a.enter or next((h for d in search_dirs for pat in ent_pats
                             for h in glob.glob(os.path.join(d, pat))
                             if not (manifest and os.path.samefile(h, manifest))), None)
    if not manifest or not os.path.exists(manifest):
        sys.exit(f'!! ไม่พบไฟล์ MANIFEST (.xls/.xlsx) — ระบุด้วย --manifest หรือวางไว้ในโฟลเดอร์นี้/input/')
    if not enter or not os.path.exists(enter):
        sys.exit(f'!! ไม่พบไฟล์ ENTER (.pdf) — ระบุด้วย --enter หรือวางไว้ในโฟลเดอร์นี้/input/')
    # ค่าเริ่มต้น: โฟลเดอร์ output/ ข้างโฟลเดอร์ input/ (หรือใน --indir) — ผู้ใช้ต้องการผลไว้ใน output ทุกครั้ง
    mdir = os.path.dirname(os.path.abspath(manifest))
    outdir = a.outdir or os.path.join(os.path.dirname(mdir) if os.path.basename(mdir).lower() == 'input' else mdir, 'output')
    os.makedirs(outdir, exist_ok=True)
    outpath = os.path.join(outdir, 'EDI.xlsx')

    print(f'MANIFEST : {manifest}')
    print(f'ENTER    : {enter}')

    MAN, vessel, man_declared, bl_re = parse_manifest(manifest)
    ENT, ent_declared = parse_enter(enter, bl_re)

    # MANIFEST บางรายการพิมพ์จำนวน/ชนิดหีบห่อเดิมซ้ำไว้ในวงเล็บต้น DESCRIPTION ('(2 WOODEN CASES) ...')
    # ซึ่งฝั่ง ENTER อยู่ในคอลัมน์ QUANTITY — ถ้าตรงกับ QUANTITY ของ ENTER พอดี ให้เติมวงเล็บเดียวกันนำหน้า
    # DESC ของ ENTER เพื่อไม่ให้ถูกนับเป็น DESCRIPTION ไม่ตรง
    _n = lambda s: re.sub(r'[^A-Z0-9]', '', str(s).upper())
    for bl, e in ENT.items():
        mm = re.match(r'^(\([^()]*\))\s*', (MAN.get(bl) or {}).get('desc') or '')
        if mm and e.get('pkgs') and _n(mm.group(1)) == _n(f"{e['pkgs']}{e.get('pkgtype', '')}") \
                and not (e.get('desc') or '').startswith('('):
            e['desc'] = f"{mm.group(1)} {e.get('desc') or ''}".strip()

    if not MAN:
        sys.exit('!! อ่าน B/L จาก MANIFEST ไม่ได้เลย — ตรวจว่ารูปแบบไฟล์ตรงกับที่ parse_manifest() คาดไว้หรือไม่')

    # กฎผู้ใช้ (2026-11-06, ทุกงาน EDI/check MF): แจ้งผลเฉพาะ B/L ที่มีในเอกสาร ENTER — B/L อื่นใน M/F
    # (MANIFEST ทั้งลำ) ไม่ต้องลงผลการตรวจ และไม่ใช้ GRAND TOTAL ทั้งลำ (B/L ที่มีใน ENTER แต่ไม่มีใน M/F ยังขึ้น
    # แถวแดงวิกฤตตามเดิม) — ใช้ --all เพื่อแสดงทั้งลำ
    if ENT and not a.all:
        hidden = [bl for bl in MAN if bl not in ENT]
        MAN = {bl: rec for bl, rec in MAN.items() if bl in ENT}
        if hidden:
            man_declared = None
            print(f'ℹ️  แสดงเฉพาะ B/L ที่มีใน ENTER — ไม่ลงผล B/L อื่นใน M/F {len(hidden)} ใบ (ใช้ --all เพื่อแสดงทั้งลำ)')

    stats = build_report(MAN, ENT, vessel, man_declared, ent_declared, outpath)

    print('=' * 70)
    print(f'บันทึกแล้ว: {outpath}')
    print(f'B/L ทั้งหมด {stats["bl"]} | จุดต้องตรวจ {stats["issue_rows"]} แถว | '
          f'STATUS ไม่ตรง {stats["st_bad"]} | DG {stats["dg"]} | REEFER {stats["reefer"]} | TRANSIT {stats["transit"]}')
    print(f'SHED NO. ไม่ตรง {stats["shed_bad"]} | ประเทศปลายทาง ไม่ตรง {stats["dest_bad"]} | '
          f'CARGO MOVEMENT ไม่ตรง {stats["mv_bad"]} (ต้องตรวจ ENTER {stats["mv_review"]}) | '
          f'TAX ID ไม่ตรง NOTIFY {stats["tax_bad"]}')
    missing = [b for b in MAN if b not in ENT]
    if missing:
        print(f'⚠️  B/L ที่ไม่มีเอกสาร ENTER เทียบ ({len(missing)}): {", ".join(missing)}')
    extra = [b for b in ENT if b not in MAN]
    if extra:
        print(f'⚠️  B/L ที่มีใน ENTER แต่ไม่มีใน MANIFEST ({len(extra)}): {", ".join(extra)}')
    if stats['crit']:
        print('\nจุดที่ต้องตรวจสอบ:')
        for x in stats['crit']:
            print('  -', x)
    print('=' * 70)


if __name__ == '__main__':
    main()
