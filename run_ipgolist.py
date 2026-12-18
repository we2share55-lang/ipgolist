#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ipgolist 자동화 스크립트
사용법: python run_ipgolist.py
- 같은 폴더에 아래 4개 파일이 있어야 합니다:
  1. 입고리스트 xlsx (제품사진 포함)
  2. 주문내역 xlsx (오더내용 시트)
  3. DMGLS 이미지 파일 (jpg/png)
  4. 정산서 PDF 파일
- 출력: ipgolist.xlsx (같은 폴더에 생성)

[파일 자동 판별 기준]
- 입고리스트: xlsx 중 '입고리스트' 시트 포함
- 주문내역: '오더내용' 시트 포함
- DMGLS 이미지: jpg/png
- 정산서 PDF: pdf
"""

import os, sys, re, math, shutil, copy, json, base64, subprocess, urllib.request, urllib.error, argparse
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, numbers as xl_numbers
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from io import BytesIO
from PIL import Image as PILImage
from pdfminer.high_level import extract_text

# ──────────────────────────────────────────
# 0. 설정
# ──────────────────────────────────────────
SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
BOKKWAN_DIR = os.path.join(SCRIPT_DIR, '보관용')       # 장군몰 목록, 정산서상품매칭
UPLOAD_DIR  = os.path.join(SCRIPT_DIR, '시작전업로드')  # 입력 파일 폴더

# 장군몰 상품목록 (보관용/장군몰 상품목록.xlsx, A열에 상품명)
JANGUN_XLSX = os.path.join(BOKKWAN_DIR, '장군몰 상품목록.xlsx')

# 정산서상품매칭 파일 (보관용 우선)
MATCHING_XLSX_PATH = os.path.join(BOKKWAN_DIR, '정산서상품매칭.xlsx')

# 규칙1(발송완료 처리) 중복 집계 방지용 상태 파일: NO별로 '지난 실행에서 이미 카운트한
# 발송완료 최신 날짜'를 기록해둔다. 입고리스트 G열에는 지난 실행 이전의 발송완료 기록이
# 계속 누적되어 남아있으므로, 이 baseline보다 최신인 날짜만 '이번에 새로 발송된 것'으로
# 집계해야 매번 실행할 때마다 과거 발송분이 중복 계산되지 않는다.
SHIPPED_STATE_PATH = os.path.join(BOKKWAN_DIR, '발송완료_처리기록.json')

# DMGLS 비용 기본값 (이미지 파싱 실패 시 fallback)
DMGLS_COSTS_FALLBACK = {
    '해상운임':   575260,
    'PSS':        27257,
    'LSS':        18171,
    '내륙운송료': 90000,
    'D/O FEE':    25000,
    'C/O FEE':    35000,
    '픽업비':     32000,
    '관세':       426730,
    '부가세':     1769770,
    '통관수수료': 30000,
    '그외부가세': 12000,
}

# 관세 그룹 매핑: 패킹리스트 F열(영문명) → 수입내역 D열 키워드 목록
# 새 상품 입고 시 여기에 추가
CUSTOMS_GROUP_MAP = {
    'shoes':        {'packing_f': ['shoes'],       'suip_d_keywords': ['화', '신발']},
    'cloth':        {'packing_f': ['cloth'],       'suip_d_keywords': ['복', '가드', '장화', 'H18', '비옷']},
    'pants':        {'packing_f': ['pants'],       'suip_d_keywords': ['바지', '팬츠', '진']},
    'bag':          {'packing_f': ['bag'],          'suip_d_keywords': ['가방', '케이스', '파우치', '바구니']},
    'storage box':  {'packing_f': ['storage box'], 'suip_d_keywords': ['파우치', '박스', '케이스']},
}

# 실리콘물막이(사이즈별로 주문내역 NO가 나뉘는 품목) 사이즈→길이환산 배수
SILICONE_NAMES = {'실리콘물막이', '실리콘물막이 3cm'}
SILICONE_SIZE_MULT_MAP = {
    '50cm': 0.5, '100cm': 1.0, '150cm': 1.5, '200cm': 2.0, '300cm': 3.0,
}

# 관세0원 D열 키워드
ZERO_TAX_D_KEYWORDS = ['브라운 면도기 날', '일회용 신발봉투', 'PT-19', '마그네틱 카라비너 홀더']
# 관세0원 판별 추가: PDF에서 세율=0인 품목의 F열 키워드
ZERO_TAX_PDF_NAMES = ['shaver replacement head', 'pet brush', 'shoes cover']

# PDF 거래품명 오타/이형 → 패킹리스트 F열 정규화 매핑
LAN_NAME_ALIASES = {
    'sohes cover':  'shoe cover',
    'shoes cover':  'shoe cover',
}

# PDF 거래품명 하나가 정산서상품매칭.xlsx의 여러 카테고리를 함께 포괄하는 경우.
# 이 거래품명(예: 'plastic accessories')은 회차마다 섞이는 카테고리 구성이 달라지므로
# (한 회차는 DECORATION/ACCESSORIES/PATCH/STORAGE BOX, 다른 회차는 STORAGE BOX/HOLDER/
#  DECORATION 등), fill_customs_p_column에서 그 란의 33 (NO.) 항목 설명을 소문자화해
# 정산서상품매칭 카테고리와 대조하는 방식으로 실제 구성을 도출한다. 여기 값은 항목
# 도출에 실패했을 때만 쓰는 폴백 목록이다. 또한 이 키에 등록된 거래품명은 spec_match의
# 느슨한 부분일치(예: 'accessories' ⊂ 'plastic accessories')를 건너뛰고 도출된 카테고리
# 정확 일치만 사용한다 — 안 그러면 엉뚱한 카테고리에 관세가 새어나간다.
PDF_SPEC_CATEGORY_ALIASES = {
    'plastic accessories': ['accessories', 'storage box', 'decoration', 'patch', 'holder'],
}

# 위안화(CNY) → 원화(KRW) 환율. 수입내역 G열(상품 원화가) = F열(조정된 위안화금액) × 이 값.
# 사용자가 별도로 요청할 때까지 이 값을 그대로 사용 (변경 시 여기 한 곳만 고치면 됨).
CNY_TO_KRW_RATE = 210

# 벽콘센트가리개(사업자통관 별도 CBM 배분) 대상 품명
WALL_COVER_NAMES = {'벽콘센트가리개 소형', '벽콘센트가리개 중형', '벽콘센트가리개 대형'}
# CBM 비율로 배분하는 DMGLS 비용 항목 (나머지 항목은 기존처럼 전체 비중으로 배분)
CBM_SPLIT_COST_KEYS = ['해상운임', 'PSS', 'LSS', '내륙운송료']

# ── 특정 회차 전용 수동 오버라이드 (사용자가 별도로 요청한 경우에만 값 채움) ──
# 평소엔 None/0으로 두어 기존 자동 계산(사업자통관 파일/DMGLS Vision 추출) 그대로 사용.
# '사업자통관' 파일이 없을 때 벽콘센트가리개 CBM 그룹 배분을 수동 값으로 강제하려면
# {'total': 총CBM, 'wall': 벽콘센트가리개CBM} 형태로 채운다. 사용 후 다시 None으로 되돌릴 것.
MANUAL_CBM_OVERRIDE = None
# DMGLS 이미지에서 추출된 내륙운송료에 추가로 더할 금액(원). 사용 후 다시 0으로 되돌릴 것.
EXTRA_INLAND_FREIGHT = 0
# DMGLS 청구내역 항목별 Vision 추출값을 강제로 덮어쓸 때 사용 (예: {'해상운임': 1944320}).
# Vision이 같은 행의 환율/단가 열을 공급가로 잘못 읽는 등 오독이 반복 확인됐을 때,
# 또는 Vision 인증 실패로 하드코딩 fallback(이전 회차 값)이 쓰일 때 채운다.
# 사용 후 다시 {}로 되돌릴 것.
# 입력자의 입고상태(G열) 표기 실수로 규칙1~8이 수량을 확정하지 못하는 특정 NO의
# 1회성 수동 보정. {NO(str): 입고수량}. 원인(오표기)이 사라지면 이 회차 값은 제거할 것.
MANUAL_QTY_OVERRIDE = {}

MANUAL_DMGLS_OVERRIDE = {}

# 정산서 PDF가 텍스트 없는 스캔본이라 수입신고필증 란 파싱이 안 될 때, 사람이 직접 읽은
# 란 정보로 대체한다. [{'page': 란번호, 'name': 거래품명, 'kwan_rate': 세율, 'kwan_se': 관세,
# 'items': [{'no': N, 'desc': 설명, 'qty': 수량}, ...]}, ...]. 사용 후 다시 None으로 되돌릴 것.
MANUAL_CUSTOMS_OVERRIDE = None

FONT_BASE = Font(name='맑은 고딕', size=10)
FONT_BOLD = Font(name='맑은 고딕', size=10, bold=True)


# ──────────────────────────────────────────
# 1. 파일 자동 판별
# ──────────────────────────────────────────
def xls_to_xlsx(xls_path):
    """구형 .xls 파일을 xlrd로 읽어 .xlsx로 변환하여 경로 반환"""
    import xlrd
    out_dir  = os.path.dirname(xls_path)
    base     = os.path.splitext(xls_path)[0]
    out_path = base + '.xlsx'

    if os.path.exists(out_path):
        os.remove(out_path)

    wb_xls = xlrd.open_workbook(xls_path, formatting_info=False)
    wb_new = openpyxl.Workbook()
    wb_new.remove(wb_new.active)

    for sheet_name in wb_xls.sheet_names():
        ws_xls = wb_xls.sheet_by_name(sheet_name)
        ws_new = wb_new.create_sheet(title=sheet_name)
        for r in range(ws_xls.nrows):
            for c in range(ws_xls.ncols):
                cell = ws_xls.cell(r, c)
                ctype = cell.ctype
                val   = cell.value
                # xlrd date type → python datetime
                if ctype == xlrd.XL_CELL_DATE:
                    try:
                        dt_tuple = xlrd.xldate_as_tuple(val, wb_xls.datemode)
                        from datetime import datetime, date
                        if dt_tuple[3:] == (0, 0, 0):
                            val = date(*dt_tuple[:3])
                        else:
                            val = datetime(*dt_tuple)
                    except Exception:
                        pass
                ws_new.cell(r + 1, c + 1, val)

    wb_new.save(out_path)
    print(f"  .xls → .xlsx 변환 완료: {os.path.basename(out_path)}")
    return out_path


def _load_jangun_set():
    """보관용/장군몰 상품목록.xlsx A열에서 상품명 목록 로드"""
    if not os.path.exists(JANGUN_XLSX):
        print(f"  [경고] 장군몰 상품목록 파일 없음: {JANGUN_XLSX}")
        return set()
    wb = openpyxl.load_workbook(JANGUN_XLSX, data_only=True)
    ws = wb.active
    result = set()
    for r in range(1, ws.max_row + 1):
        val = ws.cell(r, 1).value
        if val:
            result.add(str(val).strip())
    wb.close()
    return result


def find_biz_customs_file(folder):
    """파일명에 '사업자통관'이 포함된 xlsx 파일을 시작전업로드 폴더에서 탐색"""
    search_dir = UPLOAD_DIR if os.path.isdir(UPLOAD_DIR) else folder
    for fname in os.listdir(search_dir):
        if fname.startswith('~') or fname.startswith('.'):
            continue
        if '사업자통관' in fname and fname.lower().endswith(('.xlsx', '.xls')):
            return os.path.join(search_dir, fname)
    return None


def sum_wall_cover_cbm(biz_customs_path):
    """사업자통관 파일의 '인보이스' 시트에서 오더 품명(E열)에 '벽콘센트가리개'가
    포함된 행의 CBM(m³)(P열) 값을 소수점까지 모두 합산"""
    wb = openpyxl.load_workbook(biz_customs_path, data_only=True)
    ws = wb['인보이스']
    total = 0.0
    matched = 0
    for r in range(4, ws.max_row + 1):
        e = str(ws.cell(r, 5).value or '')
        if '벽콘센트가리개' in e:
            p = ws.cell(r, 16).value
            if isinstance(p, (int, float)):
                total += p
            matched += 1
    wb.close()
    print(f"  사업자통관: 벽콘센트가리개 {matched}행, CBM 합계 {total}")
    return total


def _normalize_order_file(fpath):
    """order 파일의 첫 시트명을 '오더내용'으로 통일하고, 수식 셀을 캐시된 계산값으로
    리터럴화한다. openpyxl로 수식 있는 워크북을 그냥 열었다 저장하면 캐시된 계산값이
    사라져 이후 data_only 읽기에서 None이 되는 문제가 있어, 저장 전 값을 고정해둔다."""
    wb_vals = openpyxl.load_workbook(fpath, data_only=True)
    ws_vals = wb_vals[wb_vals.sheetnames[0]]
    cached = {}
    for row in ws_vals.iter_rows():
        for cell in row:
            cached[cell.coordinate] = cell.value
    wb_vals.close()

    wb = openpyxl.load_workbook(fpath, data_only=False)
    ws = wb[wb.sheetnames[0]]
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith('='):
                cell.value = cached.get(cell.coordinate)
    ws.title = '오더내용'
    wb.save(fpath)


def detect_files(folder):
    # 입력 파일은 '시작전업로드' 폴더에서 탐색
    search_dir = UPLOAD_DIR if os.path.isdir(UPLOAD_DIR) else folder
    xlsx_files, xls_files, img_files, pdf_files = [], [], [], []
    for fname in os.listdir(search_dir):
        fpath = os.path.join(search_dir, fname)
        ext = fname.lower().rsplit('.', 1)[-1]
        if not fname.startswith('~'):
            if ext == 'xlsx' and '_converted' not in fname and '_processed' not in fname and '_tmp_' not in fname:
                xlsx_files.append(fpath)
            elif ext == 'xls' and '_converted' not in fname and '_processed' not in fname:
                xls_files.append(fpath)
        if ext in ('jpg', 'jpeg', 'png'):
            img_files.append(fpath)
        elif ext == 'pdf':
            pdf_files.append(fpath)

    result = {'ipgolist': None, 'order': None, 'image': None, 'pdf': None}

    for fpath in xlsx_files:
        try:
            fname = os.path.basename(fpath)
            wb = openpyxl.load_workbook(fpath, read_only=True)
            sheets = wb.sheetnames
            wb.close()
            if '오더내용' in sheets:
                result['order'] = fpath
            elif '입고리스트' in sheets:
                result['ipgolist'] = fpath
            elif '입출금명세서' in fname:
                # 주문내역 파일이 표준 시트명이 아닌 경우 자동으로 '오더내용'으로 리네임
                # (수식 캐시값을 고정한 뒤 저장하여 data_only 읽기 시 값 유실을 방지)
                _normalize_order_file(fpath)
                result['order'] = fpath
                print(f"  [감지] '{fname}' → 시트명을 '오더내용'으로 자동 변경 (수식 값 고정)")
        except Exception:
            pass

    # .xls 파일 처리: LibreOffice로 xlsx 변환 후 시트 확인
    for fpath in xls_files:
        try:
            print(f"[감지] .xls 파일 발견: {os.path.basename(fpath)} → xlsx 변환 중...")
            xlsx_path = xls_to_xlsx(fpath)
            wb_chk = openpyxl.load_workbook(xlsx_path, read_only=True)
            sheets  = wb_chk.sheetnames
            wb_chk.close()
            if '오더내용' in sheets:
                if result['order'] is None:
                    result['order'] = xlsx_path
            else:
                if result['ipgolist'] is None:
                    result['ipgolist'] = xlsx_path
        except Exception as e:
            print(f"  [경고] .xls 파일 처리 실패: {os.path.basename(fpath)} ({e})")

    if img_files:
        result['image'] = img_files[0]

    # PDF 종류 판별: 포워더 INVOICE(판월드 등) / 통관자금청구서 / 수입신고필증(정산서)
    result['freight_inv'] = None
    result['customs_bill'] = None
    customs_decl_pdfs = []
    for fpath in sorted(pdf_files):
        try:
            txt = extract_text(fpath, maxpages=1) or ''
        except Exception:
            txt = ''
        compact = re.sub(r'\s+', '', txt)
        if '통관자금청구서' in compact:
            result['customs_bill'] = fpath
        elif 'INVOICE' in txt and 'OCEANFREIGHT' in compact:
            result['freight_inv'] = fpath
        else:
            customs_decl_pdfs.append(fpath)
    if customs_decl_pdfs:
        result['pdf'] = customs_decl_pdfs[0]

    # 판월드 형식(이미지 대신 INVOICE PDF)이면 이미지/수입신고필증은 필수가 아님
    if result['freight_inv']:
        if result['image'] is None:
            result.pop('image')
        if result['pdf'] is None:
            result.pop('pdf')
    else:
        result.pop('freight_inv')
        if result['customs_bill'] is None:
            result.pop('customs_bill')

    return result


def _parse_amount(s):
    return int(round(float(s.replace(',', '').strip())))


def parse_freight_invoice_pdf(inv_path, bill_path=None):
    """판월드 로지스틱스 형식 INVOICE PDF + 이든관세사무소 통관자금청구서 PDF에서
    DMGLS와 같은 키의 비용 dict를 만든다.

    INVOICE 매핑:  OCEAN FREIGHT → 해상운임, CN ADDITIONAL SERVICE → D/O FEE (사용자 지정 2026-11-09),
                   그 외 항목도 D/O FEE에 합산(로그 출력)
    통관자금청구서: 관세/부가세/통관수수료/운송료(→내륙운송료)/창고료(→D/O FEE)/선박운임(→해상운임 가산)"""
    import fitz
    costs = {k: 0 for k in DMGLS_COSTS_FALLBACK}
    print(f"[운임 INVOICE] PDF 파싱 중: {os.path.basename(inv_path)}")
    lines = [l.strip() for l in fitz.open(inv_path)[0].get_text().splitlines() if l.strip()]

    # 항목명 뒤 '0(VAT), 금액(KRW), ...' 패턴이 PyMuPDF 텍스트 순서상 '항목명' 앞에 위치:
    # [VAT, Amount(KRW), Amount, Unit Price, QTY, Unit, Curr, 항목명]
    num_re = re.compile(r'^-?[\d,]+(\.\d+)?$')
    inv_items = {}
    for i, l in enumerate(lines):
        if i >= 7 and lines[i - 1] in ('KRW', 'USD', 'CNY') and num_re.match(lines[i - 6]) \
                and not l.startswith('S u b') and l not in ('Total Amount',):
            name = re.sub(r'\s+', ' ', l).strip().upper()
            inv_items[name] = inv_items.get(name, 0) + _parse_amount(lines[i - 6])
    print(f"  INVOICE 항목: {inv_items}")
    for name, amt in inv_items.items():
        if 'OCEAN FREIGHT' in name:
            costs['해상운임'] += amt
        else:
            costs['D/O FEE'] += amt
            print(f"  '{name}' {amt:,}원 → D/O FEE 열에 합산")

    m = re.search(r'([\d.]+)\s*CBM', '\n'.join(lines))
    if m:
        costs['총CBM'] = float(m.group(1))

    if bill_path:
        print(f"[통관자금청구서] PDF 파싱 중: {os.path.basename(bill_path)}")
        bl = [l.strip() for l in fitz.open(bill_path)[0].get_text().splitlines() if l.strip()]
        # 비용명 다음 3줄: 공급가 / 부가세 / 합계
        bill_map = {'관세': '관세', '부가세': '부가세', '통관수수료': '통관수수료',
                    '운송료': '내륙운송료', '창고료': 'D/O FEE', '선박운임': '해상운임',
                    '항공운임': '해상운임', '기타세': '그외부가세'}
        seen = set()
        for i, l in enumerate(bl):
            key = l.replace(' ', '')
            if key in bill_map and key not in seen and i + 3 < len(bl) \
                    and all(num_re.match(x) for x in bl[i + 1:i + 4]):
                seen.add(key)
                supply, vat = _parse_amount(bl[i + 1]), _parse_amount(bl[i + 2])
                if key in ('관세', '부가세', '기타세'):
                    amt = _parse_amount(bl[i + 3])  # 세금은 합계 그대로
                    costs[bill_map[key]] += amt
                else:
                    costs[bill_map[key]] += supply
                    if vat:
                        costs['그외부가세'] += vat
                print(f"  {key}: 공급가 {supply:,} / 부가세 {vat:,}")
    return costs


def redistribute_wall_cover_domestic_freight(order_path):
    """주문내역(오더내용) 파일에서 품명(C열)에 '벽콘센트가리개'가 포함된 행들의
    중국국내운임(I열)을 같은 주문일자(B열)끼리만 묶어 오더 제품대금(H열) 비중으로 재분배한다.
    중국국내운임은 뱃치(주문일자)별로 별도 청구되는 운임이므로, 서로 다른 주문일자의 행을
    함께 묶으면 한 뱃치의 운임이 무관한 다른 날짜 주문으로 새어나가 뱃치 합계가 깨진다
    (예: 2026.06.17 뱃치의 2400위안이 2026.01.27/05.09 뱃치와 섞여 2237.16으로 줄어드는 문제
    발생 → 주문일자별 그룹으로 분리해 각 그룹 내 합계가 보존되도록 수정).
    대행수수료(J열)=(H+I)*0.08, 총금액(CNY)(K열)=H+I+J도 함께 재계산해 저장한다.
    이후 규칙5(주문내역 H/I 룩업) 등에서 갱신된 값을 사용하도록 입고리스트 처리 전에 호출한다.

    주의: H열(오더 제품대금)이 파일에 따라 수식(예: =F*G)으로 들어있는 경우가 있어, 수식 텍스트가
    아니라 캐시된 계산값을 읽기 위해 data_only=True로 별도 로드해서 판별·합계에 사용한다
    (수식 모드로 열면 문자열이 반환되어 isinstance 체크에 걸려 조용히 스킵되는 문제가 있었음).

    추가 주의: openpyxl은 워크북을 저장할 때 손대지 않은 수식 셀이라도 캐시된 계산값(<v> 태그)을
    보존하지 않고 수식만 남긴다. I/J/K열 몇 개 셀만 수정해서 save()해도 '오더내용' 시트의 다른
    모든 수식 셀(예: 벽콘센트가리개가 아닌 상품들의 H/K열)이 캐시값을 잃어, 이후 규칙5가
    data_only=True로 다시 읽을 때 그 상품들의 총금액(CNY)이 전부 None/0으로 빠지는 문제가
    있었다. 그래서 저장 전에 '오더내용' 시트 전체의 수식 셀을 캐시된 계산값으로 리터럴화한다."""
    wb_vals = openpyxl.load_workbook(order_path, data_only=True)
    ws_vals = wb_vals['오더내용']
    cached = {}
    for row_cells in ws_vals.iter_rows():
        for cell in row_cells:
            cached[cell.coordinate] = cell.value

    wb = openpyxl.load_workbook(order_path)
    ws = wb['오더내용']
    for row_cells in ws.iter_rows():
        for cell in row_cells:
            if isinstance(cell.value, str) and cell.value.startswith('='):
                cell.value = cached.get(cell.coordinate)

    from collections import defaultdict
    date_groups = defaultdict(list)
    for r in range(2, ws.max_row + 1):
        name = str(ws_vals.cell(r, 3).value or '')
        if '벽콘센트가리개' in name:
            h = ws_vals.cell(r, 8).value
            if isinstance(h, (int, float)):
                order_date = str(ws_vals.cell(r, 2).value or '').strip()
                date_groups[order_date].append(r)

    if not date_groups:
        wb_vals.close()
        return

    any_applied = False
    for order_date, rows in date_groups.items():
        total_i = sum(ws_vals.cell(r, 9).value or 0 for r in rows if isinstance(ws_vals.cell(r, 9).value, (int, float)))
        total_h = sum(ws_vals.cell(r, 8).value for r in rows)
        print(f"[주문내역 정리] 벽콘센트가리개 {order_date} {len(rows)}행: 중국국내운임 합계={total_i}, 오더제품대금 합계={total_h}")

        if total_h <= 0:
            print("  [경고] 오더 제품대금(H열) 합계가 0이라 이 날짜 그룹은 재분배를 건너뜁니다")
            continue

        any_applied = True
        for r in rows:
            h = ws_vals.cell(r, 8).value
            new_i = total_i * h / total_h
            new_j = (h + new_i) * 0.08
            new_k = h + new_i + new_j
            ws.cell(r, 9).value = new_i
            ws.cell(r, 10).value = new_j
            ws.cell(r, 11).value = new_k
            print(f"  NO={ws.cell(r, 1).value} {ws.cell(r, 3).value}: H비중={h/total_h:.4f} → I={new_i:.4f}")

    wb_vals.close()
    if not any_applied:
        return
    wb.save(order_path)
    print("  주문내역 파일 저장 완료")


# ──────────────────────────────────────────
# 2. 입고리스트 처리 (규칙 1~8)
# ──────────────────────────────────────────
def roundup(val, decimals=0):
    factor = 10 ** decimals
    return math.ceil(val * factor) / factor

def parse_dates_from_text(text):
    return re.findall(r'(\d{2,4}[./]\d{1,2}[./]\d{1,2})', str(text))

def date_key(d):
    parts = [int(p) for p in re.split(r'[./]', d)]
    if parts[0] < 100:
        parts[0] += 2000
    return tuple(parts)

def normalize_date_str(d):
    """날짜 문자열(2자리/4자리 연도 혼용, 예: '26.07.21' / '2026.07.21')을
    'YYYY.MM.DD' 형태로 정규화"""
    y, m, day = date_key(d)
    return f"{y:04d}.{m:02d}.{day:02d}"


def load_shipped_state():
    """발송완료_처리기록.json 로드 (NO(str) → 마지막으로 집계한 발송완료 날짜 'YYYY.MM.DD')"""
    if not os.path.exists(SHIPPED_STATE_PATH):
        return {}
    try:
        with open(SHIPPED_STATE_PATH, encoding='utf-8') as f:
            return json.load(f)
    except Exception as e:
        print(f"  [경고] 발송완료_처리기록.json 로드 실패: {e}")
        return {}


def save_shipped_state(state):
    os.makedirs(BOKKWAN_DIR, exist_ok=True)
    with open(SHIPPED_STATE_PATH, 'w', encoding='utf-8') as f:
        json.dump(state, f, ensure_ascii=False, indent=2, sort_keys=True)

def process_ipgolist(ipgolist_path, order_path):
    """규칙 1~8 + 주문내역 룩업 → 수정_발송완료반영 시트 반환"""
    print(f"[입고리스트] 처리 중: {os.path.basename(ipgolist_path)}")
    wb = openpyxl.load_workbook(ipgolist_path)
    ws_orig = None
    for sname in wb.sheetnames:
        ws_orig = wb[sname]
        break  # 첫 번째 시트 = 입고리스트

    # 수정 시트 생성 (원본 복사)
    ws_src = wb[wb.sheetnames[0]]
    ws = wb.copy_worksheet(ws_src)
    ws.title = '수정_발송완료반영'
    ws._print_rows = None
    ws._print_cols = None

    # 이미지 복사 (행 삭제 후 위치가 달라지므로 생략, 원본 시트에 이미지 유지)
    ws._images = []

    # 헤더 H1, I1
    ws['H1'] = '총수량'
    ws['I1'] = '총금액(CNY)'

    # === 규칙 5: 주문내역 H/I 룩업 ===
    wb_order = openpyxl.load_workbook(order_path, data_only=True)
    ws_order = wb_order['오더내용']
    order_map = {}  # NO → (수량, 총금액CNY)
    # 실리콘물막이/실리콘물막이 3cm은 사이즈별로 오더내역 NO가 나뉘어 있으므로(예: 100cm=NO7293,
    # 150cm=NO7294, 200cm=NO7295, 300cm=NO7296 모두 같은 주문일자), 일부 사이즈만 부분입고된
    # 경우에도 '총수량/총금액'은 이 전체 그룹(같은 주문일자+품명)을 합산한 값을 써야 실제
    # 발송된 물량 대비 정확한 비율이 나온다 (규칙6과 같은 원리: 사이즈 구분 없이 주문일자+품명
    # 기준으로 합산). 국내운임이 특정 사이즈 줄에만 몰려 있어도 그룹 전체 금액을 합산하면
    # 자동으로 상쇄되므로 별도 재분배가 필요 없다.
    silicone_group_map = {}  # (주문일자, 품명) → [길이환산 총수량 합계, 총금액CNY 합계]
    for row in ws_order.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:
            try:
                no = str(int(row[0]))
                qty = row[5]
                total_cny = row[10]
                order_map[no] = (qty, total_cny)
            except Exception:
                pass

        name = str(row[2] or '').strip()
        if name in SILICONE_NAMES and isinstance(row[5], (int, float)) and isinstance(row[10], (int, float)):
            size_text = str(row[4] or '')
            mult = None
            for size_key, m in SILICONE_SIZE_MULT_MAP.items():
                if re.search(r'(?<!\d)' + re.escape(size_key), size_text, re.IGNORECASE):
                    mult = m
                    break
            if mult is not None:
                key = (str(row[1] or '').strip(), name)
                grp = silicone_group_map.setdefault(key, [0.0, 0.0])
                grp[0] += mult * row[5]
                grp[1] += row[10]

    for r in range(2, ws.max_row + 1):
        no_val = ws.cell(r, 1).value
        if no_val is None:
            continue
        no_str = str(no_val).strip()
        name = str(ws.cell(r, 3).value or '').strip()
        grp = silicone_group_map.get((str(ws.cell(r, 2).value or '').strip(), name)) if name in SILICONE_NAMES else None
        if grp:
            ws.cell(r, 8).value = grp[0]
            ws.cell(r, 9).value = grp[1]
        elif no_str in order_map:
            ws.cell(r, 8).value = order_map[no_str][0]
            ws.cell(r, 9).value = order_map[no_str][1]

    # === 위해(Weihai) 출고 형식: 규칙1~4 대신 G열 출고내용 기준으로 처리 ===
    if '위해' in str(ws_src.cell(1, 7).value or ''):
        _process_weihai_format(wb, ws)
        return wb, ws, load_shipped_state()

    # === 예외 (규칙 1~3보다 먼저 적용): 실리콘물막이 사이즈→수량 배수 적용 ===
    # G열 상태(ok/발송완료 등)와 무관하게 품명이 실리콘물막이/실리콘물막이 3cm이면
    # 항상 size(E열)에 매칭되는 배수를 원래 F열 값에 곱해 갱신한다 (예: 50cm, 원래 F=10 → 0.5*10=5).
    # 이후 규칙1~3은 이 행들을 건너뛰어 값을 덮어쓰지 않되, 규칙4(행 삭제)·규칙6(그룹 합산) 등은 정상 진행된다.
    for r in range(2, ws.max_row + 1):
        name = str(ws.cell(r, 3).value or '').strip()
        if name not in SILICONE_NAMES:
            continue
        size_text = str(ws.cell(r, 5).value or '')
        mult = None
        for size_key, m in SILICONE_SIZE_MULT_MAP.items():
            if re.search(r'(?<!\d)' + re.escape(size_key), size_text, re.IGNORECASE):
                mult = m
                break
        if mult is None:
            continue
        orig_f = ws.cell(r, 6).value
        if not isinstance(orig_f, (int, float)):
            # F열이 아직 '/' 등 미확정 상태면, 규칙3과 동일한 방식으로 G열 ok 표기에서
            # 기준수량을 먼저 추출한 뒤 배수를 곱한다 (실리콘물막이는 규칙1~3을 건너뛰므로
            # 이 예외 블록 안에서 직접 처리해야 함).
            g = str(ws.cell(r, 7).value or '')
            resolved = None
            if 'ok' in g.lower() and '불량' not in g:
                colon_total = 0
                colon_found = False
                for line in g.split('\n'):
                    if 'ok' not in line.lower():
                        continue
                    ok_idx = line.lower().find('ok')
                    before_ok = line[:ok_idx]
                    colon_nums = re.findall(r':\s*(\d+)', before_ok)
                    if colon_nums:
                        colon_total += sum(int(n) for n in colon_nums)
                        colon_found = True
                if colon_found:
                    resolved = colon_total
                else:
                    ok_idx = g.lower().find('ok')
                    before_ok = g[:ok_idx]
                    m_num = re.search(r'(\d+)', before_ok)
                    if m_num:
                        resolved = int(m_num.group(1))
            orig_f = resolved
        if isinstance(orig_f, (int, float)):
            ws.cell(r, 6).value = mult * orig_f
        # H열(총수량)은 위 규칙5 단계에서 이미 '주문일자+품명' 그룹 전체(사이즈 무관, 각 사이즈에
        # 자기 배수를 적용해 합산한 값)로 채워져 있으므로 여기서 이 행의 배수를 다시 곱하지 않는다
        # (다시 곱하면 그룹 전체 총수량이 이 행의 사이즈 배수만큼 잘못 부풀려짐). I열(총금액CNY)도
        # 그룹 전체 실제 지불 금액 합계이므로 그대로 둔다.

    # === 예외: 부족/불량 개수 차감 ===
    # G열(입고상태)에 '부족' 또는 '불량'이 표기되어 있으면, 원래 F열(수량)에서 해당
    # 부족/불량 개수를 뺀 나머지를 F열에 기입한다. 아래 표기 형태를 지원:
    #   - "N개 부족" (예: "19개 ok, 1개 부족", "XXL 1개 부족\n나머지 다 ok")
    #   - "불량" 뒤 사이즈별 콜론 목록, 같은 줄 콜론(":")이든 다음 줄부터 콜론 목록이든 모두 지원
    #     (예: "불량:\nL:2\nXL:2\nXXL:1\n나머지 다 ok", "불량\nXL:1개\nXXL:2개\n나머지 다 ok",
    #          "불량(화이트만 검품)\nXL:1\n2XL:1\n나머지 다 ok" — 괄호 주석 있어도 지원)
    #   - "N개 불량" 인라인 표기 (콜론 목록이 아닌 경우)
    #   - "불량 <색상/설명> N개" 인라인 표기, 불량이 숫자보다 먼저 오는 경우
    #     (예: "불량 핑크 1개\n나머지 다 ok")
    # F열이 숫자가 아닌 행(예: '/' 표기)은 다른 규칙(2/3)에서 처리하므로 건너뛴다.
    for r in range(2, ws.max_row + 1):
        orig_f = ws.cell(r, 6).value
        if not isinstance(orig_f, (int, float)):
            continue
        g = str(ws.cell(r, 7).value or '')
        if '부족' not in g and '불량' not in g:
            continue

        defect_qty = 0
        for m in re.finditer(r'(\d+)\s*개?\s*부족', g):
            defect_qty += int(m.group(1))
        for bm in re.finditer(r'불량[^\n]*\n((?:.|\n)*?)(?=\n\s*나머지|\Z)', g):
            # 라벨:숫자(콜론) 뿐 아니라 "라벨 - 숫자"(대시) 구분자도 지원
            # (예: "불량:\n핑크 - 30\n실버 - 35\n나머지 다 ok")
            colon_nums = re.findall(r'[:\-]\s*(\d+)', bm.group(1))
            defect_qty += sum(int(n) for n in colon_nums)
        for m in re.finditer(r'(\d+)\s*개\s*불량(?!\s*[:：])', g):
            defect_qty += int(m.group(1))
        for m in re.finditer(r'불량(?!\s*[:：])\s*[^\d:：\n]{0,10}(\d+)\s*개', g):
            defect_qty += int(m.group(1))
        # 사이즈 간 수량 바뀜: "45사이즈 1개 부족,46사이즈 1개 여유" → 여유분은 다시 더한다
        for m in re.finditer(r'(\d+)\s*개?\s*여유', g):
            defect_qty -= int(m.group(1))

        if defect_qty != 0:
            ws.cell(r, 6).value = orig_f - defect_qty

    # === 규칙 1: 발송완료 처리 ===
    # 가장 최근 날짜 이후 텍스트(그 날짜에 대한 발송완료 문구가 있는 줄까지)에서
    # "N개" 패턴을 모두 찾아 합산한다. 사이즈별로 나뉘어 있는 경우
    # (예: "M:100개 L:219개 XL:150개 발송완료")도 총 발송 수량이 되도록 전부 더한다.
    #
    # G열에는 지난 실행 이전의 발송완료 기록이 계속 누적되어 남아있으므로,
    # 발송완료_처리기록.json에 NO별로 저장된 baseline(지난 실행에서 이미 집계한 최신 날짜)보다
    # 더 최신인 날짜만 '이번에 새로 발송된 것'으로 집계한다. baseline이 없는 NO(처음 처리하는
    # 행)는 기존처럼 G열의 가장 최근 날짜 1개만 집계한다. baseline은 있지만 그보다 최신인
    # 날짜가 없으면(=이번엔 새로 발송된 게 없음) F열=0으로 두고 규칙4에서 행을 삭제한다.
    shipped_state = load_shipped_state()
    rule1_no_new_shipment_rows = set()
    for r in range(2, ws.max_row + 1):
        name = str(ws.cell(r, 3).value or '').strip()
        if name in SILICONE_NAMES:
            continue
        g = str(ws.cell(r, 7).value or '')
        if '발송완료' in g or '발송 완료' in g or '출고완료' in g or '출고 완료' in g:
            dates = parse_dates_from_text(g)
            if dates:
                latest = max(dates, key=date_key)
                no_key = str(ws.cell(r, 1).value or '').strip()
                baseline = shipped_state.get(no_key)
                baseline_k = date_key(baseline) if baseline else None

                if baseline_k is None:
                    # 처음 처리하는 행: 기존 동작 유지 (가장 최근 날짜 1개만 집계)
                    target_dates = [latest]
                else:
                    # baseline보다 최신인 날짜만 '새 발송'으로 집계 (여러 개일 수 있음)
                    seen = set()
                    target_dates = [
                        d for d in dates
                        if date_key(d) > baseline_k and not (d in seen or seen.add(d))
                    ]

                # 같은 날짜가 여러 줄에 반복될 수 있으므로(예: 사이즈별로 같은 날짜가
                # 여러 번 등장) 모든 occurrence를 순회하며 각각 "발송완료"까지만 숫자를
                # 합산한다. 콤마 뒤 "보관중" 등 다른 수량이 같은 줄에 있어도 "발송완료"
                # 문구 이후 텍스트는 포함하지 않는다.
                # 날짜와 수량의 등장 순서는 줄마다 다를 수 있다 — 보통은 "날짜 N개 발송완료"
                # (수량이 날짜 뒤)지만, "라벨:N개 날짜발송완료"처럼 수량이 날짜 앞에 붙는
                # 줄도 있다(예: "XXL:30개 2026.08.19발송완료"). 그래서 날짜 뒤(같은 줄, 발송완료
                # 전까지)뿐 아니라 같은 줄에서 날짜 앞쪽(직전 줄바꿈부터 날짜 위치까지)의 "N개"도
                # 함께 합산한다.
                total = 0
                found = False
                for target in target_dates:
                    search_pos = 0
                    while True:
                        idx = g.find(target, search_pos)
                        if idx == -1:
                            break
                        after = g[idx + len(target):]
                        after_nl = after.find('\n')
                        after_line = after if after_nl == -1 else after[:after_nl]
                        comp_m = re.search(r'(?:발송|출고)\s*완료', after_line)
                        if comp_m:
                            line_start = g.rfind('\n', 0, idx) + 1
                            before_line = g[line_start:idx]
                            forward_segment = after_line[:comp_m.end()]
                            nums = re.findall(r'(\d+)\s*개', before_line) + re.findall(r'(\d+)\s*개', forward_segment)
                            if nums:
                                total += sum(int(n) for n in nums)
                                found = True
                        search_pos = idx + len(target)

                if found:
                    ws.cell(r, 6).value = total
                elif baseline_k is not None:
                    # baseline은 있지만 새로 집계된 발송완료가 없음 = 이번엔 신규 발송 없음
                    ws.cell(r, 6).value = 0
                    rule1_no_new_shipment_rows.add(r)

                if no_key:
                    shipped_state[no_key] = normalize_date_str(latest)

    # === 규칙 2: ok + 불량 ===
    # 사이즈별로 "N개 ok"가 여러 번 나올 수 있으므로(예: "L 4개 ok\nXXXL 1개 ok,1개 불량")
    # 모든 "N개 ok" 값을 합산한다. 불량 개수는 이미 ok 표기에서 제외되어 있으므로 별도로
    # 빼지 않는다(=무시).
    for r in range(2, ws.max_row + 1):
        name = str(ws.cell(r, 3).value or '').strip()
        if name in SILICONE_NAMES:
            continue
        g = str(ws.cell(r, 7).value or '')
        if 'ok' in g.lower() and '불량' in g:
            matches = re.findall(r'(\d+)\s*개?\s*ok', g, re.IGNORECASE)
            if matches:
                ws.cell(r, 6).value = sum(int(x) for x in matches)

    # === 규칙 3: F열 "/" + ok ===
    # 사이즈별 "라벨:N개 ok" 표기가 여러 줄에 걸쳐 나오는 경우(예: "41:3개 ok\n43:1개 ok")
    # 각 줄마다 독립적으로 ok 앞 콜론 숫자를 합산한다. 이 콜론 표기가 있으면 F열이
    # '/'가 아니라 이미 다른 숫자(예: 원래 재고 수량)가 들어있어도 실제 ok 합계로 덮어쓴다
    # (콜론 표기 자체가 사이즈별 확정 수량을 의미하므로). 콜론 표기가 없는 단순 "N개 ok"는
    # 기존처럼 F열에 '/'가 있을 때만(=아직 수량 미확정) 처리한다.
    # '부족' 포함 행은 위 예외 블록에서 이미 F를 확정했으므로 건너뛴다 — 안 그러면
    # "42:1개 부족\n나머지 다 ok"처럼 사이즈라벨:개수 형태의 부족 표기를 아래 콜론 목록
    # 합산 폴백이 사이즈별 ok 수량으로 오인해(예: NO 7543, 콜론 뒤 "1"을 수량으로 읽어
    # F=125를 1로 덮어씀) 이미 계산된 값을 잘못 되돌린다.
    for r in range(2, ws.max_row + 1):
        name = str(ws.cell(r, 3).value or '').strip()
        if name in SILICONE_NAMES:
            continue
        g = str(ws.cell(r, 7).value or '')
        if 'ok' not in g.lower() or '불량' in g or '부족' in g:
            continue

        colon_total = 0
        colon_found = False
        for line in g.split('\n'):
            if 'ok' not in line.lower():
                continue
            ok_idx = line.lower().find('ok')
            before_ok = line[:ok_idx]
            colon_nums = re.findall(r':\s*(\d+)', before_ok)
            if colon_nums:
                colon_total += sum(int(n) for n in colon_nums)
                colon_found = True

        if colon_found:
            ws.cell(r, 6).value = colon_total
            continue

        # 콜론:숫자 목록이 여러 줄에 걸쳐 있는데, ok는 마지막 줄에 "이상 다 ok"/"나머지 다 ok"처럼
        # 요약 문구로만 표기되어 각 줄 자체에는 'ok'가 없는 경우(위 줄별 검사로는 못 찾음) —
        # 전체 텍스트의 콜론:숫자 패턴을 모두 합산한다.
        # (예: "XL:1\n2XL:1\n3XL:3\n4XL:2\n이상 다 ok" → 1+1+3+2=7)
        all_colon_nums = re.findall(r':\s*(\d+)', g)
        if all_colon_nums:
            ws.cell(r, 6).value = sum(int(n) for n in all_colon_nums)
            continue

        # 색상/라벨별 "N개"가 쉼표·줄바꿈으로 나열된 뒤 ok가 붙는 경우 전부 합산한다
        # (예: NO 7606 "블랙5개,브라운 20개 \nok" → 5+20=25). ok마다 직전 ok 이후 구간의
        # "N개"만 더하므로 "L 4개 ok\nXL 2개 ok" 같은 사이즈별 ok도 그대로 합산된다.
        # '개'가 붙은 숫자만 인정해 "41사이즈 10개 ok"의 사이즈 라벨(41)은 제외된다.
        ok_seg_total = 0
        ok_seg_found = False
        seg_start = 0
        for okm in re.finditer(r'ok', g, re.IGNORECASE):
            seg_nums = re.findall(r'(\d+)\s*개', g[seg_start:okm.start()])
            if seg_nums:
                ok_seg_total += sum(int(n) for n in seg_nums)
                ok_seg_found = True
            seg_start = okm.end()

        f_val = str(ws.cell(r, 6).value or '')
        if '/' in f_val:
            if ok_seg_found:
                ws.cell(r, 6).value = ok_seg_total
                continue
            ok_idx = g.lower().find('ok')
            before_ok = g[:ok_idx]
            # 일반: ok 바로 앞(가장 마지막) 숫자 = 실제 수량. 앞쪽에 사이즈 라벨 숫자가
            # 먼저 나올 수 있으므로(예: "41사이즈 10개 ok" → 수량은 "41"이 아니라 "10")
            # before_ok에서 첫 번째가 아니라 ok에 가장 가까운 마지막 숫자를 사용한다.
            nums_before_ok = re.findall(r'(\d+)', before_ok)
            if nums_before_ok:
                ws.cell(r, 6).value = int(nums_before_ok[-1])
        elif not re.search(r'(?:발송|출고)\s*완료', g):
            # F열에 주문수량(숫자)이 있어도 G열에 "N개 ok"로 실제 입고수량이 명시되면 그 값을 쓴다
            # (부분 입고, 예: NO 7575 F=280 / G="134개 ok" → 134). 사이즈별로 여러 번 나오면 합산.
            if ok_seg_found:
                ws.cell(r, 6).value = ok_seg_total

    # === 규칙 4: 불필요한 행 삭제 ===
    keep_rows = set()
    for r in range(2, ws.max_row + 1):
        g = str(ws.cell(r, 7).value or '')
        f = str(ws.cell(r, 6).value or '')
        g_orig = str(ws_src.cell(r, 7).value or '')
        if 'ok' in g.lower():
            keep_rows.add(r)
        elif ('발송완료' in g or '발송 완료' in g or '출고완료' in g or '출고 완료' in g) and r not in rule1_no_new_shipment_rows:
            keep_rows.add(r)
        elif 'ok' in g_orig.lower() and '불량' in g_orig:
            keep_rows.add(r)
        elif '/' in str(ws_src.cell(r, 6).value or '') and 'ok' in g_orig.lower():
            keep_rows.add(r)

    delete_rows = sorted(
        [r for r in range(2, ws.max_row + 1)
         if ws.cell(r, 1).value is not None and r not in keep_rows],
        reverse=False
    )
    _delete_rows_with_image_shift(ws, delete_rows)

    _finish_rules_6_to_8(wb, ws)
    return wb, ws, shipped_state


def _weihai_qty_from_g(text):
    """위해쪽 출고내용(G열)에서 '라벨 - 수량' 줄의 수량을 모두 합산. 숫자 줄이 없으면 None."""
    total, found = 0, False
    for line in str(text).splitlines():
        m = re.search(r'[-:]\s*(\d+)\s*개?\s*$', line.strip())
        if m:
            total += int(m.group(1))
            found = True
    return total if found else None


def _process_weihai_format(wb, ws):
    """위해(Weihai) 출고 형식: G열 '위해쪽 출고내용'에 내용이 있으면 그 행이 이번에 입고된 것.
    입고수량 = G열 사이즈별 수량 합계. G가 비었으면 입고 없음 → 행 삭제. 발송완료 baseline은 건드리지 않음."""
    print("  [위해 형식] G열 '위해쪽 출고내용' 기준으로 입고수량 산정")
    delete_rows = []
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value is None:
            continue
        g = ws.cell(r, 7).value
        if g is None or not str(g).strip():
            delete_rows.append(r)
            continue
        qty = _weihai_qty_from_g(g)
        if qty is None:
            print(f"  [경고] NO {ws.cell(r, 1).value} G열에서 수량을 못 읽음 → F열 {ws.cell(r, 6).value!r} 유지")
            continue
        print(f"  NO {ws.cell(r, 1).value} {ws.cell(r, 3).value}: F {ws.cell(r, 6).value!r} → G합계 {qty}")
        ws.cell(r, 6).value = qty
    _delete_rows_with_image_shift(ws, delete_rows)
    _finish_rules_6_to_8(wb, ws)


def _finish_rules_6_to_8(wb, ws):
    # === 규칙 6: 동일 주문일자+품명 그룹 합치기 ===
    EXCEPTION_NAMES_6 = ['브라운 면도기 날']
    _merge_groups(ws, key_cols=[2, 3], sum_cols=[6, 8, 9], exceptions=EXCEPTION_NAMES_6)

    # === 규칙 7: 특정 키워드 포함 그룹 합치기 ===
    KEYWORD_GROUPS_7 = ['SH91 헤드', '리코 가죽케이스']
    _merge_keyword_groups(ws, keywords=KEYWORD_GROUPS_7, date_col=2, name_col=3, sum_cols=[6, 8, 9])

    # === 규칙 8: 날짜 비교 후 오래된 행 삭제 ===
    _rule8_delete_old_dates(ws)

    # === 1회성 수동 수량 보정 (입력자 G열 오표기 대응) ===
    if MANUAL_QTY_OVERRIDE:
        for r in range(2, ws.max_row + 1):
            no_key = str(ws.cell(r, 1).value or '').strip()
            if no_key in MANUAL_QTY_OVERRIDE:
                before = ws.cell(r, 6).value
                ws.cell(r, 6).value = MANUAL_QTY_OVERRIDE[no_key]
                print(f"  [수동 수량 보정] NO {no_key} F열 {before!r} → {MANUAL_QTY_OVERRIDE[no_key]}")

    import tempfile as _tempfile
    wb.save(os.path.join(_tempfile.gettempdir(), 'ipgo_processed.xlsx'))


def _delete_rows_with_image_shift(ws, delete_rows):
    delete_set = set(delete_rows)
    new_images = []
    for img in ws._images:
        orig_row = img.anchor._from.row + 1
        if orig_row in delete_set:
            continue
        shift = sum(1 for r in delete_rows if r < orig_row)
        img.anchor._from.row -= shift
        if hasattr(img.anchor, '_to') and img.anchor._to:
            img.anchor._to.row -= shift
        new_images.append(img)
    ws._images = new_images
    for r in sorted(delete_rows, reverse=True):
        ws.delete_rows(r, 1)


def _merge_groups(ws, key_cols, sum_cols, exceptions):
    from collections import defaultdict
    groups = defaultdict(list)
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value is None:
            continue
        name = str(ws.cell(r, key_cols[1]).value or '')
        if any(exc in name for exc in exceptions):
            continue
        key = tuple(str(ws.cell(r, c).value or '') for c in key_cols)
        groups[key].append(r)

    to_delete = []
    for key, rows in groups.items():
        if len(rows) < 2:
            continue
        top = rows[0]
        for col in sum_cols:
            total = sum(
                (ws.cell(r, col).value or 0) for r in rows
                if isinstance(ws.cell(r, col).value, (int, float))
            )
            ws.cell(top, col).value = total
        to_delete.extend(rows[1:])

    _delete_rows_with_image_shift(ws, sorted(to_delete))


def _merge_keyword_groups(ws, keywords, date_col, name_col, sum_cols):
    from collections import defaultdict
    for kw in keywords:
        groups = defaultdict(list)
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, 1).value is None:
                continue
            name = str(ws.cell(r, name_col).value or '')
            if kw in name:
                date_key_val = str(ws.cell(r, date_col).value or '')
                groups[date_key_val].append(r)
        to_delete = []
        for _, rows in groups.items():
            if len(rows) < 2:
                continue
            top = rows[0]
            for col in sum_cols:
                total = sum(
                    (ws.cell(r, col).value or 0) for r in rows
                    if isinstance(ws.cell(r, col).value, (int, float))
                )
                ws.cell(top, col).value = total
            to_delete.extend(rows[1:])
        _delete_rows_with_image_shift(ws, sorted(to_delete))


def _rule8_delete_old_dates(ws):
    row_latest = {}
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value is None:
            continue
        g = str(ws.cell(r, 7).value or '')
        dates = parse_dates_from_text(g)
        if dates:
            row_latest[r] = max(dates, key=date_key)

    if not row_latest:
        return
    global_latest = max(row_latest.values(), key=date_key)
    to_delete = [r for r, d in row_latest.items() if date_key(d) < date_key(global_latest)]
    _delete_rows_with_image_shift(ws, sorted(to_delete))


# ──────────────────────────────────────────
# 3. DMGLS 시트 생성 (Claude Vision API)
# ──────────────────────────────────────────
CREDS_PATH = os.path.join(os.path.expanduser('~'), '.claude', '.credentials.json')


def _find_claude_cmd():
    """claude CLI 실행 파일 경로 반환"""
    # Windows: npm 전역 설치 경로 우선
    npm_cmd = os.path.join(os.path.expanduser('~'), 'AppData', 'Roaming', 'npm', 'claude.cmd')
    if os.path.exists(npm_cmd):
        return npm_cmd
    return 'claude'  # PATH에 있는 경우


def _warm_up_cli_token():
    """claude CLI를 더미 실행해 OAuth 토큰을 갱신하고 credentials 파일에 저장"""
    try:
        cmd = _find_claude_cmd()
        subprocess.run(
            [cmd, '-p', '.'],
            capture_output=True, timeout=30, cwd=SCRIPT_DIR
        )
        print("  claude CLI 실행으로 토큰 갱신 완료")
        return True
    except Exception as e:
        print(f"  [경고] CLI 토큰 갱신 실패: {e}")
        return False


DMGLS_PROMPT = (
    "이 DMGLS 청구서 이미지를 분석해주세요.\n\n"
    "1) '청구내역' 표 (열 구조: 항목 | (단가) | CBM | 외화금액 | 환율 | 공급가(W) | 부가세(W)):\n"
    "- 해상운임/PSS/LSS/내륙운송료/D/O FEE/C/O FEE/픽업비: 해당 항목 행의 '공급가(W)' 열\n"
    "- 관세: 표 하단 '관세' 행의 '공급가(W)' 열 (이 값은 JSON에 포함하세요)\n"
    "- 부가세: '관세' 행 바로 아래 '부가세' 행의 '공급가(W)' 열 (관세 값과 다름)\n"
    "- 통관수수료: '부가세' 행 아래 '통관수수료' 행의 '공급가(W)' 열\n"
    "- 그외부가세: '부가세(W)' 열에 숫자가 있는 행들(내륙운송료, 통관수수료 등)의 부가세(W) 값 합계\n\n"
    "2) '선적내역' 표 하단 '합 계' 행의 '체적(CBM)' 열 값 (소수점 이하까지 정확히)\n\n"
    "JSON만 출력하세요. 항목 없으면 0:\n"
    '{"해상운임":숫자,"PSS":숫자,"LSS":숫자,"내륙운송료":숫자,'
    '"D/O FEE":숫자,"C/O FEE":숫자,"픽업비":숫자,'
    '"관세":숫자,"부가세":숫자,"통관수수료":숫자,"그외부가세":숫자,"총CBM":숫자}'
)


def _make_sdk_client():
    """anthropic.Anthropic 클라이언트 생성 (API키 → OAuth 토큰 순)"""
    import anthropic
    api_key = os.environ.get('ANTHROPIC_API_KEY')
    if api_key:
        return anthropic.Anthropic(api_key=api_key)
    if not os.path.exists(CREDS_PATH):
        raise RuntimeError("credentials 파일 없음")
    with open(CREDS_PATH, encoding='utf-8') as f:
        token = json.load(f).get('claudeAiOauth', {}).get('accessToken')
    if not token:
        raise RuntimeError("accessToken 없음")
    return anthropic.Anthropic(
        auth_token=token,
        default_headers={'anthropic-beta': 'oauth-2025-04-20'},
    )


def _call_sdk_vision(client, image_path):
    """SDK 클라이언트로 이미지 Vision 호출"""
    ext = image_path.lower().rsplit('.', 1)[-1]
    media_type = {'jpg': 'image/jpeg', 'jpeg': 'image/jpeg', 'png': 'image/png'}.get(ext, 'image/png')
    with open(image_path, 'rb') as f:
        img_b64 = base64.standard_b64encode(f.read()).decode('utf-8')
    resp = client.messages.create(
        model='claude-haiku-4-5-20251001',
        max_tokens=512,
        messages=[{
            'role': 'user',
            'content': [
                {'type': 'image', 'source': {'type': 'base64', 'media_type': media_type, 'data': img_b64}},
                {'type': 'text', 'text': DMGLS_PROMPT},
            ],
        }],
    )
    return resp.content[0].text.strip()


def _extract_dmgls_costs_via_claude(image_path):
    """Claude Vision으로 DMGLS 청구서 이미지에서 항목별 금액 추출.
    1차: SDK → 실패 시(토큰 만료/누락 등 원인 불문) CLI로 토큰 갱신 → 2차 SDK 재시도"""
    text = None

    try:
        text = _call_sdk_vision(_make_sdk_client(), image_path)
        print("  [SDK] 이미지 분석 완료")
    except Exception as e:
        print(f"  [SDK 실패] {e} → claude CLI로 토큰 갱신 시도...")
        if _warm_up_cli_token():
            try:
                text = _call_sdk_vision(_make_sdk_client(), image_path)
                print("  [SDK 재시도] 이미지 분석 완료")
            except Exception as e2:
                print(f"  [SDK 재시도 실패] {e2}")

    if text is None:
        return None

    m = re.search(r'\{[\s\S]+\}', text)
    if not m:
        print(f"  [경고] Claude 응답에서 JSON 추출 실패: {text[:200]}")
        return None

    try:
        raw = json.loads(m.group())
        costs = {k: (float(v) if k == '총CBM' else int(v)) for k, v in raw.items()}
        print(f"  Claude Vision 추출 성공: {costs}")
        return costs
    except Exception as e:
        print(f"  [경고] JSON 파싱 오류: {e}")
        return None


def create_dmgls_sheet(wb, image_path, preset_costs=None):
    """DMGLS 청구내역 이미지에서 값 추출 후 시트 생성. 추출된 costs dict 반환.
    preset_costs가 주어지면(판월드 INVOICE PDF 형식) 이미지/Vision 없이 그 값을 사용."""
    if preset_costs is not None:
        costs = dict(preset_costs)
    else:
        print(f"[DMGLS] 이미지 처리 중: {os.path.basename(image_path)}")
        costs = _extract_dmgls_costs_via_claude(image_path)

    if costs is None:
        print("  [fallback] 하드코딩 기본값 사용")
        costs = dict(DMGLS_COSTS_FALLBACK)

    if MANUAL_DMGLS_OVERRIDE:
        print("  " + "!" * 60)
        print("  [경고] MANUAL_DMGLS_OVERRIDE가 비어있지 않습니다. 이번 회차 전용 값이")
        print("  맞는지 확인하고, 이번 회차 처리가 끝나면 반드시 {}로 되돌리세요.")
        print("  " + "!" * 60)
        for k, v in MANUAL_DMGLS_OVERRIDE.items():
            before = costs.get(k)
            costs[k] = v
            print(f"  [수동 오버라이드] {k} {before} → {v} (Vision 오독 확인되어 강제 지정)")

    if EXTRA_INLAND_FREIGHT:
        before = costs.get('내륙운송료', 0)
        costs['내륙운송료'] = before + EXTRA_INLAND_FREIGHT
        print(f"  [수동 추가] 내륙운송료 {before} + {EXTRA_INLAND_FREIGHT} = {costs['내륙운송료']}")

    # 시트 생성
    if 'DMGLS' in wb.sheetnames:
        del wb['DMGLS']
    ws = wb.create_sheet('DMGLS')
    ws._print_rows = None
    ws._print_cols = None

    # 이미지 삽입 (이미지 형식일 때만)
    if image_path:
        xl_img = XLImage(image_path)
        xl_img.anchor = 'A1'
        xl_img.width = 800
        xl_img.height = 600
        ws.add_image(xl_img)

    # 추출된 값 테이블 출력 (이미지 옆)
    ws.cell(1, 12, '항목').font = FONT_BOLD
    ws.cell(1, 13, '공급가(W)').font = FONT_BOLD
    row_idx = 2
    for item, amount in costs.items():
        ws.cell(row_idx, 12, item).font = FONT_BASE
        cell = ws.cell(row_idx, 13, amount)
        cell.font = FONT_BASE
        cell.number_format = '0.000' if item == '총CBM' else '#,##0'
        row_idx += 1

    print(f"  DMGLS 시트 생성 완료")
    return ws, costs


# ──────────────────────────────────────────
# 4. PDF 관세 파싱 (하이브리드: pdfminer 구조 + Vision 품명)
#    - pdfminer: 수입신고필증 판별, 란번호, 세율, 세액 (숫자는 텍스트가 정확)
#    - Vision:   거래품명·모델규격 영역 (텍스트 추출이 깨지는 부분만)
# ──────────────────────────────────────────

PRODUCT_REGION = (0.20, 0.68)  # 거래품명·모델규격 테이블 y 비율

PRODUCT_VISION_PROMPT = """\
이미지는 한국 수입신고필증의 '거래품명·모델·규격' 테이블 영역입니다.

다음 두 가지를 JSON으로 추출하세요.

1. product_name: "31 거래품명" 칸의 영문 품명 (소문자)
   - (NO.XX), 한글, 수량, 단위는 포함하지 말 것
   - 예: "pet brush", "shaver replacement head", "pants of synthetic fibres"

2. items: "33 모델ㆍ규격" 열에서 (NO. XX) 항목 목록
   - no: (NO. XX)의 번호
   - desc: 해당 줄의 한국어 또는 영문 설명 (있으면)
   - qty: 같은 행 수량 열의 숫자 (없으면 0)
   예) (NO. 01) 슬림 빗  500 PC → {"no":1,"desc":"슬림 빗","qty":500}

JSON만 출력 (설명 없이):
{"product_name":"영문품명","items":[{"no":번호,"desc":"설명","qty":수량},...]}
항목이 없으면 items는 빈 배열 []
"""


def _crop_b64(page, y0r, y1r, x0r=0.0, x1r=1.0, dpi=300):
    """pymupdf 페이지의 비율 좌표 영역을 크롭 후 base64 PNG 반환"""
    import fitz
    w, h = page.rect.width, page.rect.height
    clip = fitz.Rect(w * x0r, h * y0r, w * x1r, h * y1r)
    mat = fitz.Matrix(dpi / 72, dpi / 72)
    pix = page.get_pixmap(matrix=mat, clip=clip, colorspace=fitz.csRGB)
    return base64.standard_b64encode(pix.tobytes('png')).decode('utf-8')


def _vision_product_and_items(client, page):
    """거래품명+모델규격 영역을 Vision으로 분석해 (product_name, items) 반환"""
    img_b64 = _crop_b64(page, *PRODUCT_REGION)
    resp = client.messages.create(
        model='claude-haiku-4-5-20251001',
        max_tokens=512,
        messages=[{'role': 'user', 'content': [
            {'type': 'image', 'source': {'type': 'base64', 'media_type': 'image/png', 'data': img_b64}},
            {'type': 'text', 'text': PRODUCT_VISION_PROMPT},
        ]}],
    )
    text = resp.content[0].text.strip()
    m = re.search(r'\{[\s\S]+\}', text)
    if not m:
        return '', []
    data = json.loads(m.group())
    name  = str(data.get('product_name') or '').lower().strip()
    items = data.get('items') or []
    # items 각 요소 정규화
    clean = []
    for it in items:
        if isinstance(it, dict):
            clean.append({
                'no':   int(it.get('no') or 0),
                'desc': str(it.get('desc') or '').strip(),
                'qty':  int(it.get('qty') or 0),
            })
    return name, clean


#   란번호/총란수 값이 콜론 바로 뒤가 아니라, pdfminer 추출 순서가 뒤틀려 그 사이에
#   품명ㆍ상표 등 다른 라벨/텍스트가 끼어드는 페이지가 있다(예: '...란번호/총란수 :\n
#   PAPER STICKER\nSTICKER\n\n30 품    명\n31 거래품명\n\n008/010  )'). 콜론 뒤 최대
#   300자 이내에서 'NNN/NNN' 패턴을 비탐욕적으로 찾아 이런 경우도 지원한다.
LAN_HEADER_RE = re.compile(r'품명ㆍ규격\s*\(\s*란번호/총란수\s*:.{0,300}?(\d+)\s*/\s*(\d+)', re.DOTALL)


def _fallback_lan_name(seg_text):
    """세그먼트(란 1개분) 텍스트에서 pdfminer 기반 거래품명 폴백 추출.
    '32 상표' 라벨 바로 앞에 오는 마지막 줄이 거래품명(값-먼저) 또는 마지막 (NO.) 항목
    설명(라벨-먼저)으로 안정적으로 나타나므로 이를 사용한다."""
    head_m = LAN_HEADER_RE.search(seg_text)
    tag_m = re.search(r'32\s*상표', seg_text)
    if not (head_m and tag_m and tag_m.start() > head_m.end()):
        return ''
    section = seg_text[head_m.end():tag_m.start()]
    lines = [l.strip() for l in section.split('\n') if l.strip()]
    lines = [
        l for l in lines
        if not re.match(r'\(NO\.\s*\d+\)', l)
        and not re.match(r'^\d+\s*(품\s*명|거래품명|모델[ㆍ·]?\s*규격)', l)
        and l != ')'
    ]
    if len(lines) >= 2:
        return lines[-1].lower()
    return ''


def _text_parse_page(page_text):
    """pdfminer 텍스트에서 수입신고필증 구조 데이터 추출.
    한 물리적 페이지에 란(품명ㆍ규격 블록)이 여러 개 들어있는 경우(예: 소량 품목이 몰려
    마지막 페이지 등에 2개 란이 함께 인쇄되는 경우)를 지원하기 위해, 페이지 텍스트를
    '품명ㆍ규격(란번호/총란수:...)' 마커 기준으로 란 단위 세그먼트로 분리한 뒤 각각
    독립적으로 파싱한다. 비해당 페이지 또는 란 마커가 없으면 빈 리스트 반환."""
    if '수   입   신   고   필   증' not in page_text and '수입신고필증' not in page_text:
        return []

    matches = list(LAN_HEADER_RE.finditer(page_text))
    if not matches:
        return []

    results = []
    for i, m in enumerate(matches):
        # 보통은 각 란의 '품명ㆍ규격(란번호/총란수:...)' 헤더가 그 란의 (NO.) 항목 목록·
        # 세율 라벨보다 먼저 나오지만, 드물게(예: 마지막 란이 있는 페이지) PDF 레이아웃
        # 특이사항으로 항목 목록/세율 라벨이 헤더보다 먼저 추출되는 페이지가 있다. 이 경우
        # 페이지의 첫 번째 매치는 seg_start를 페이지 맨 앞(0)으로 잡아 그 앞쪽 내용도
        # 포함시킨다 (페이지 내 이전 란이 없으므로 다른 란과 겹칠 위험이 없다). 두 번째
        # 이후 매치(한 페이지에 란이 여러 개인 경우)는 기존처럼 자기 헤더 위치부터 자른다.
        seg_start = m.start() if i > 0 else 0
        seg_end = matches[i + 1].start() if i + 1 < len(matches) else len(page_text)
        seg_text = page_text[seg_start:seg_end]

        # 세율
        kwan_rate = 0.0
        rate_m = re.search(r'50 세율\(구분\)(.*?)51 감면율', seg_text, re.DOTALL)
        if rate_m:
            r_m = re.search(r'([\d.]+)\s*\(', rate_m.group(1)) or re.search(r'([\d.]+)', rate_m.group(1))
            if r_m:
                kwan_rate = float(r_m.group(1))
        else:
            # 폴백: 한 페이지에 란이 2개 이상일 때, '49 세종 50 세율(구분)' 라벨 텍스트가
            # pdfminer 추출 순서상 자기 란이 아니라 다음 란 쪽으로 밀려나 라벨 자체가
            # 이 세그먼트에 없는 경우가 있다(값 '관\n부\n<세율> (...)' 자체는 정상적으로
            # 이 세그먼트 안에 남아있음). 라벨 없이 값 패턴만으로 세율을 직접 찾는다.
            fb_m = re.search(r'관\s*부\s*([\d.]+)\s*\(', seg_text)
            if fb_m:
                kwan_rate = float(fb_m.group(1))

        # 세액 (세율>0일 때만) — 세그먼트 내부로 범위를 한정했으므로 같은 페이지의
        # 다른 란 세액과 섞이지 않는다.
        kwan_se = 0
        if kwan_rate > 0.0:
            se_m = re.search(r'\*내국세종부호(.*?)(?:54 결제금액|발 행 번 호|\Z)', seg_text, re.DOTALL)
            if se_m:
                for token in re.findall(r'[\d,]+(?:\.\d+)?', se_m.group(1)):
                    if '.' not in token:
                        kwan_se = int(token.replace(',', ''))
                        break

        # 세그먼트 내 (NO. XX) 패턴 + 바로 뒤 설명 텍스트 추출
        items = []
        parts = re.split(r'\(NO\.?\s*(\d+)\)', seg_text)
        # parts: [앞텍스트, 번호1, 내용1, 번호2, 내용2, ...]
        j = 1
        while j + 1 < len(parts):
            no_str = parts[j].strip()
            raw_desc = parts[j + 1]
            # 설명 추출: 첫 번째 의미있는 텍스트 줄 (숫자·단위·빈 줄 제외)
            desc_lines = []
            for line in raw_desc.split('\n'):
                line = line.strip()
                if not line:
                    continue
                if re.match(r'^[\d,.\s]+$', line):
                    break  # 수량/단가 숫자가 나오면 설명 끝
                if re.match(r'^(PC|PCS|KG|SET|EA|BOX|PAIR|CBM)S?$', line, re.IGNORECASE):
                    break
                desc_lines.append(line)
            desc = ' '.join(desc_lines).strip()
            try:
                no = int(no_str)
                items.append({'no': no, 'desc': desc, 'qty': 0})
            except ValueError:
                pass
            j += 2

        results.append({
            'lan_no':    int(m.group(1)),
            'lan_total': int(m.group(2)),
            'kwan_rate': kwan_rate,
            'kwan_se':   kwan_se,
            'items':     items,
            'seg_text':  seg_text,
        })

    return results


def parse_customs_pdf(pdf_path):
    """정산서 PDF 하이브리드 파싱:
    pdfminer로 수입신고필증 감지 + 세율/세액 추출,
    Vision으로 거래품명(텍스트 깨지는 부분)만 보완"""
    import fitz
    from collections import OrderedDict
    from pdfminer.high_level import extract_text as pm_extract
    print(f"[PDF] 정산서 파싱 중 (하이브리드): {os.path.basename(pdf_path)}")
    if MANUAL_CUSTOMS_OVERRIDE:
        print("  [경고] MANUAL_CUSTOMS_OVERRIDE 사용 (스캔본 PDF 수동 입력값). 처리 후 반드시 None으로 되돌리세요.")
        for p in MANUAL_CUSTOMS_OVERRIDE:
            print(f"  란 {p['page']}: {p['name']}, 관세={p['kwan_se']:,}원 (세율{p['kwan_rate']}%), 모델항목 {len(p['items'])}개 [수동]")
        return [dict(p, items=[dict(it) for it in p['items']]) for p in MANUAL_CUSTOMS_OVERRIDE]

    # pdfminer: 전체 텍스트 → 페이지 분리
    full_text = pm_extract(pdf_path)
    text_pages = full_text.split('\x0c')

    # Vision 클라이언트
    try:
        client = _make_sdk_client()
    except Exception as e:
        print(f"  [경고] Vision SDK 초기화 실패 ({e}), 거래품명은 텍스트 폴백 사용")
        client = None

    doc = fitz.open(pdf_path)
    customs_by_page = []

    for page_idx, page_text in enumerate(text_pages):
        segments = _text_parse_page(page_text)
        if not segments:
            continue  # 수입신고필증 아닌 페이지

        # 한 물리적 페이지에 란이 2개 이상 있으면 Vision의 고정 비율 크롭이 두 란의
        # 거래품명을 뒤섞어버리므로(예: VEST란과 BAG란이 한 페이지에 같이 있는 경우),
        # 이런 페이지는 Vision을 건너뛰고 란별 텍스트 폴백만 사용한다.
        multi_lan = len(segments) > 1

        # 거래품명(31열)은 항상 ASCII 영문이라 pdfminer 텍스트 폴백만으로도 안정적으로
        # 추출된다(_fallback_lan_name). Vision은 텍스트 폴백이 비어있을 때만 보조로 쓴다
        # (Vision은 호출마다 결과가 달라질 수 있어(비결정적), 33 모델ㆍ규격 열의 여러
        # (NO.) 항목 설명 중 하나 — 또는 여러 개를 콤마로 이어붙인 것 — 을 거래품명으로
        # 잘못 뽑아오는 경우가 실제로 있었다: "decoration, accessories, patch, storage box"
        # 또는 그중 하나인 "decoration"만 단독으로 반환하는 등. 텍스트 폴백을 우선시하면
        # 이런 비결정적 오류를 원천적으로 피할 수 있다).
        fallback_names = {seg['lan_no']: _fallback_lan_name(seg['seg_text']) for seg in segments}
        need_vision = not multi_lan and any(not n for n in fallback_names.values())

        vision_name = ''
        if need_vision and client is not None and page_idx < len(doc):
            for attempt in range(2):
                try:
                    vision_name, _ = _vision_product_and_items(client, doc[page_idx])
                    break
                except Exception as e:
                    err = str(e)
                    if attempt == 0 and ('401' in err or 'authentication' in err.lower()):
                        print(f"  토큰 만료 → 갱신 후 재시도...")
                        _warm_up_cli_token()
                        client = _make_sdk_client()
                    else:
                        print(f"  [경고] Vision 추출 실패: {e}")
                        break
            if vision_name and ',' in vision_name:
                # 31 거래품명은 항상 단일 짧은 영문구(콤마 없음)이므로, Vision이 33 모델ㆍ규격
                # 열의 여러 (NO.) 항목 설명을 거래품명으로 잘못 추출한 경우로 판단해 폐기한다.
                print(f"  [경고] Vision 거래품명 '{vision_name}'이 콤마 목록(항목 나열)로 보여 폐기")
                vision_name = ''

        for seg in segments:
            lan_no    = seg['lan_no']
            lan_total = seg['lan_total']
            kwan_rate = seg['kwan_rate']
            kwan_se   = seg['kwan_se']
            items     = seg['items']  # pdfminer 텍스트에서 직접 추출 (ASCII라 정확함)

            # 텍스트 폴백 우선, 비어있을 때만 Vision 결과 사용
            name = fallback_names[lan_no] or vision_name

            no_summary = f", 모델항목 {len(items)}개" if items else ""
            multi_tag = " [페이지 내 복수 란]" if multi_lan else ""
            print(f"  란 {lan_no}/{lan_total}: {name}, 관세={kwan_se:,}원 (세율{kwan_rate}%){no_summary}{multi_tag}")

            customs_by_page.append({
                'page': lan_no,
                'name': name,
                'items': items,
                'kwan_rate': kwan_rate,
                'kwan_se':   kwan_se,
            })

    doc.close()

    # 하나의 란(lan_no)이 항목 수가 많아 물리적으로 여러 페이지에 걸치는 경우,
    # 관세/부가세는 마지막 페이지에만 표시되고 앞 페이지는 0으로 잡히므로 란 단위로 병합
    merged = OrderedDict()
    for page in customs_by_page:
        ln = page['page']
        if ln not in merged:
            merged[ln] = {'page': ln, 'name': '', 'items': [], 'kwan_rate': 0.0, 'kwan_se': 0}
        m = merged[ln]
        if page['name'] and not m['name']:
            m['name'] = page['name']
        m['items'].extend(page['items'])
        if page['kwan_rate']:
            m['kwan_rate'] = page['kwan_rate']
        m['kwan_se'] += page['kwan_se']

    merged_list = list(merged.values())
    if len(merged_list) != len(customs_by_page):
        print(f"  [병합] 물리적으로 나뉜 란 {len(customs_by_page)}개 → {len(merged_list)}개 란으로 병합")

    return merged_list


# ──────────────────────────────────────────
# 5. 패킹리스트 처리
# ──────────────────────────────────────────
def process_packing(packing_path, customs_pages):
    """패킹리스트 E/F/K 그룹화 + PDF 매칭 → {F열그룹: 관세액} 반환"""
    print(f"[패킹리스트] 처리 중: {os.path.basename(packing_path)}")
    from collections import OrderedDict
    wb = openpyxl.load_workbook(packing_path, data_only=True)
    ws = wb['인보이스']

    # 데이터 읽기 (row 4부터, 헤더는 보통 1~3행)
    rows = []
    for r in range(4, ws.max_row + 1):
        e_kor  = ws.cell(r, 5).value   # E열: 제품명(한국어)
        f_eng  = ws.cell(r, 6).value   # F열: 제품명(영문)
        j_qty  = ws.cell(r, 10).value  # J열: 총수량
        k_price= ws.cell(r, 11).value  # K열: 단가($)
        l_total= ws.cell(r, 12).value  # L열: 총액($)

        if not (e_kor or f_eng):
            continue

        rows.append({
            'e': str(e_kor or '').strip(),
            'f': str(f_eng or '').strip().lower(),
            'j': j_qty  if isinstance(j_qty,  (int, float)) else 0,
            'k': k_price,
            'l': l_total if isinstance(l_total,(int, float)) else 0,
        })

    # E열(한국어) + F열(영문) + K열(단가) 기준 그룹화 → J열/L열 합산
    groups = OrderedDict()
    for row in rows:
        key = (row['e'], row['f'], str(row['k'] or ''))
        if key not in groups:
            groups[key] = {'e': row['e'], 'f': row['f'], 'k': row['k'], 'j': 0, 'l': 0}
        groups[key]['j'] += row['j']
        groups[key]['l'] += row['l']

    grouped_data = list(groups.values())
    print(f"  그룹화 완료: {len(grouped_data)}개 품목")

    # PDF 매칭: 거래품명(PDF name) ↔ 패킹리스트 F열(영문)
    f_to_customs = {}
    for page in customs_pages:
        pname    = page['name'].lower()   # PDF에서 추출한 영문 품명
        kwan_se  = page['kwan_se']
        if kwan_se == 0:
            continue
        for gd in grouped_data:
            f_lower = gd['f']
            if f_lower and (pname in f_lower or f_lower in pname):
                f_to_customs[f_lower] = kwan_se
                break

    print(f"  패킹리스트 그룹-관세 매핑: {f_to_customs}")
    return f_to_customs, grouped_data


# ──────────────────────────────────────────
# 5-2. 관세정리 시트 생성
# ──────────────────────────────────────────
def create_customs_summary_sheet(wb, customs_pages):
    """관세정리 시트 - PDF 관세 페이지 기준 (NO.) 항목별 행 생성"""
    from collections import OrderedDict
    print("[관세정리] 시트 생성 중...")
    if '관세정리' in wb.sheetnames:
        del wb['관세정리']
    ws = wb.create_sheet('관세정리')
    ws._print_rows = None
    ws._print_cols = None

    packing_rows = []  # 패킹리스트 없으므로 빈 목록으로 처리

    # 헤더
    headers = ['모델ㆍ규격', '제품명(영문)', '제품명(한국어)', '단가($)', '세율(%)', '총수량', '관세(원)']
    header_fill  = PatternFill("solid", fgColor="D4E2F4")
    center_align = Alignment(horizontal='center')
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font      = FONT_BOLD
        cell.fill      = header_fill
        cell.alignment = center_align

    row_excel = 2

    for page in customs_pages:
        raw_lan     = page['name']
        lan_name    = LAN_NAME_ALIASES.get(raw_lan, raw_lan)
        tax_rate    = page.get('kwan_rate', 0)
        lan_customs = page.get('kwan_se',   0)
        pdf_items   = page.get('items', [])   # Vision으로 추출한 (NO. XX) 목록

        # 패킹리스트에서 이 란과 매칭되는 행 찾기
        matched_rows = [
            r for r in packing_rows
            if r['eng'] and (lan_name in r['eng'] or r['eng'] in lan_name)
        ]
        # 대표 영문/한국어 이름 (매칭 첫 번째 행 기준)
        rep_eng = matched_rows[0]['eng'].upper() if matched_rows else raw_lan.upper()
        rep_kor = matched_rows[0]['kor']         if matched_rows else ''

        # ── 경로 A: Vision에서 (NO. XX) 항목을 읽었으면 그대로 사용 ──────
        if pdf_items:
            total_qty = sum(it['qty'] for it in pdf_items) or 1
            remaining = lan_customs
            for i, it in enumerate(pdf_items):
                no_label = f"(NO. {it['no']:02d}) {it['desc']}".strip()
                qty      = it['qty']
                # 관세 비례 배분 (마지막 항목이 오차 흡수)
                if i == len(pdf_items) - 1:
                    customs = remaining
                else:
                    customs = round(lan_customs * qty / total_qty) if total_qty else 0
                    remaining -= customs

                ws.cell(row_excel, 1, no_label).font  = FONT_BASE
                ws.cell(row_excel, 2, rep_eng).font   = FONT_BASE
                ws.cell(row_excel, 3, rep_kor).font   = FONT_BASE
                ws.cell(row_excel, 4, None).font      = FONT_BASE   # 단가는 항목별 미상
                ws.cell(row_excel, 5, tax_rate).font  = FONT_BASE
                ws.cell(row_excel, 6, qty).font       = FONT_BASE
                c7 = ws.cell(row_excel, 7, customs)
                c7.font = FONT_BASE; c7.number_format = '#,##0'
                row_excel += 1
            continue

        # ── 경로 B: items 없음 → 패킹리스트 단가별 그룹 폴백 ────────────
        if not matched_rows:
            ws.cell(row_excel, 1, raw_lan).font        = FONT_BASE
            ws.cell(row_excel, 2, raw_lan.upper()).font = FONT_BASE
            ws.cell(row_excel, 5, tax_rate).font       = FONT_BASE
            c7 = ws.cell(row_excel, 7, lan_customs)
            c7.font = FONT_BASE; c7.number_format = '#,##0'
            row_excel += 1
            continue

        price_groups = OrderedDict()
        for r in matched_rows:
            p = r['price']
            if p not in price_groups:
                price_groups[p] = []
            price_groups[p].append(r)

        group_totals = {}
        for price, rows in price_groups.items():
            tqty = sum(r['qty'] for r in rows)
            group_totals[price] = {'qty': tqty, 'amount': tqty * price}
        total_amount = sum(g['amount'] for g in group_totals.values())

        prices_list = list(price_groups.keys())
        group_customs = {}
        remaining = lan_customs
        for i, price in enumerate(prices_list):
            if i == len(prices_list) - 1:
                group_customs[price] = remaining
            else:
                share = round(lan_customs * group_totals[price]['amount'] / total_amount) if total_amount > 0 else 0
                group_customs[price] = share
                remaining -= share

        for price, rows in price_groups.items():
            total_qty = int(group_totals[price]['qty'])
            customs   = group_customs[price]
            kor_name  = rows[0]['kor']
            spec      = rows[0]['spec']
            eng_name  = rows[0]['eng'].upper()

            ws.cell(row_excel, 1, spec if spec else raw_lan).font = FONT_BASE
            ws.cell(row_excel, 2, eng_name).font   = FONT_BASE
            ws.cell(row_excel, 3, kor_name).font   = FONT_BASE
            ws.cell(row_excel, 4, price).font      = FONT_BASE
            ws.cell(row_excel, 5, tax_rate).font   = FONT_BASE
            ws.cell(row_excel, 6, total_qty).font  = FONT_BASE
            c7 = ws.cell(row_excel, 7, customs)
            c7.font = FONT_BASE; c7.number_format = '#,##0'
            row_excel += 1

    print(f"  관세정리 시트 완료 ({row_excel - 2}행)")


# ──────────────────────────────────────────
# 6. 수입내역 시트 생성
# ──────────────────────────────────────────
def create_suip_sheet(wb, ws_mod, order_path, dmgls_costs=None, wall_cover_split=None):
    """수정_발송완료반영 시트 기반으로 수입내역 시트 생성 (수식 유지 + 장군몰 음영)

    wall_cover_split: {'wall_ratio': float, 'other_ratio': float} 또는 None.
    주어지면 CBM_SPLIT_COST_KEYS(해상운임/PSS/LSS/내륙운송료)는 벽콘센트가리개 그룹과
    비벽콘센트가리개 그룹으로 먼저 CBM 비율로 나눈 뒤, 그룹 내 G값(상품원화가) 비중으로
    재배분한다. 그 외 비용 항목(D/O FEE, C/O FEE, 픽업비, 부가세, 통관수수료, 그외부가세)과
    관세(P열)는 기존과 동일하게 전체 비중/매칭 기준으로 계산한다."""
    if dmgls_costs is None:
        dmgls_costs = DMGLS_COSTS_FALLBACK
    print("[수입내역] 시트 생성 중...")

    if '수입내역' in wb.sheetnames:
        del wb['수입내역']
    ws = wb.create_sheet('수입내역')
    ws._print_rows = None
    ws._print_cols = None

    # 장군몰 목록 로드 (보관용/장군몰 상품목록.xlsx A열)
    jangun_set = _load_jangun_set()

    fill_red  = PatternFill("solid", fgColor="EAA4A4")
    fill_gray = PatternFill("solid", fgColor="D9D9D9")

    # 헤더
    headers = ['입고날짜', '분류코드', '주문날짜', '상품명', '입고수량',
               '조정된 위안화금액', '상품 원화가', '비중(수식)',
               '해상운임', 'PSS', 'LSS', '내륙운송료', 'D/O FEE', 'C/O FEE', '픽업비',
               '관세', '부가세', '통관수수료', '그외부가세', '총 매입금액', '개당 매입원가',
               '관세매칭 모델ㆍ규격']
    header_fill  = PatternFill("solid", fgColor="D4E2F4")
    center_align = Alignment(horizontal='center')
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font      = FONT_BOLD
        cell.fill      = header_fill
        cell.alignment = center_align

    # 주문내역 파일에서 NO별 (총수량, 총금액CNY) 읽기
    wb_order = openpyxl.load_workbook(order_path, data_only=True)
    ws_order = wb_order['오더내용']
    order_cny_map = {}
    for row in ws_order.iter_rows(min_row=2, values_only=True):
        if row[0]:
            try:
                order_cny_map[str(int(row[0]))] = (row[5], row[10])
            except Exception:
                pass

    from datetime import date
    today_str = str(date.today())

    # 수정 시트에서 행 읽기
    data_rows = []
    for r in range(2, ws_mod.max_row + 1):
        if ws_mod.cell(r, 1).value is None:
            continue
        no        = str(ws_mod.cell(r, 1).value)
        order_date= ws_mod.cell(r, 2).value
        name      = str(ws_mod.cell(r, 3).value or '')
        qty_recv  = ws_mod.cell(r, 6).value or 0
        if not isinstance(qty_recv, (int, float)):
            # 규칙1~3에서 처리되지 못한 미확정 수량('/' 등)이 남은 경우.
            # 조용히 0으로 뭉개지 말고 어느 NO인지 경고를 남긴 뒤 0으로 처리한다.
            print(f"  [경고] NO {no} F열(수량)이 숫자가 아님({qty_recv!r}) → 0으로 처리, 규칙 확인 필요")
            qty_recv = 0
        qty_total = ws_mod.cell(r, 8).value
        cny_total = ws_mod.cell(r, 9).value

        if not qty_total or not cny_total:
            om = order_cny_map.get(no)
            if om:
                qty_total, cny_total = om

        data_rows.append({
            'no': no, 'order_date': order_date, 'name': name,
            'qty_recv': qty_recv,
            'qty_total': qty_total or 1,
            'cny_total': cny_total or 0,
        })

    last_row = len(data_rows) + 1  # 마지막 데이터 행 번호

    # 벽콘센트가리개 CBM 그룹 배분을 위한 G(상품원화가) 사전 계산
    wall_sum_g = other_sum_g = None
    if wall_cover_split:
        wall_sum_g = 0
        other_sum_g = 0
        for dr in data_rows:
            f_val = roundup(dr['qty_recv'] / dr['qty_total'] * dr['cny_total'], 2)
            g_val = round(f_val * CNY_TO_KRW_RATE)
            if dr['name'].strip() in WALL_COVER_NAMES:
                wall_sum_g += g_val
            else:
                other_sum_g += g_val
        print(f"  CBM 그룹 배분: 벽콘센트가리개 G합계={wall_sum_g:,} (비율{wall_cover_split['wall_ratio']:.4f}), "
              f"비벽콘센트가리개 G합계={other_sum_g:,} (비율{wall_cover_split['other_ratio']:.4f})")

    # 데이터 행 기록
    for i, dr in enumerate(data_rows):
        row_excel = i + 2

        # 장군몰 여부
        name = dr['name']
        is_jangun = name.strip() in jangun_set
        fill = fill_red if is_jangun else fill_gray

        def sc(cell):
            """스타일 공통 적용"""
            cell.font = FONT_BASE
            cell.fill = fill
            return cell

        # A: 입고날짜
        c = sc(ws.cell(row_excel, 1, today_str))
        c.alignment = center_align

        sc(ws.cell(row_excel, 2, dr['no']))
        sc(ws.cell(row_excel, 3, str(dr['order_date'] or '')))
        sc(ws.cell(row_excel, 4, name))
        sc(ws.cell(row_excel, 5, dr['qty_recv']))

        # F: 조정된 위안화금액 = ROUNDUP(E / 총수량 * 총CNY, 2)  ← 수식
        qt = dr['qty_total']
        ct = dr['cny_total']
        f_cell = sc(ws.cell(row_excel, 6,
                            f'=ROUNDUP(E{row_excel}/{qt}*{ct},2)'))
        f_cell.number_format = '¥#,##0.00'

        # G: 상품 원화가 = F * 환율(CNY_TO_KRW_RATE)  ← 수식
        g_cell = sc(ws.cell(row_excel, 7, f'=F{row_excel}*{CNY_TO_KRW_RATE}'))
        g_cell.number_format = '₩#,##0'

        # H: 비중 = G / SUM(전체G)  ← 수식
        h_cell = sc(ws.cell(row_excel, 8,
                            f'=G{row_excel}/SUM($G$2:$G${last_row})'))
        h_cell.number_format = '0.00%'

        # I~O: 고정비 × 비중  ← 수식 (비용은 숫자 하드코딩)
        # 단, CBM_SPLIT_COST_KEYS(해상운임/PSS/LSS/내륙운송료)이고 wall_cover_split이 있으면
        # 벽콘센트가리개/비벽콘센트가리개 그룹으로 먼저 CBM 비율로 나눈 뒤 그룹 내 G값 비중으로 배분
        fixed_keys = ['해상운임', 'PSS', 'LSS', '내륙운송료', 'D/O FEE', 'C/O FEE', '픽업비']
        is_wall = name.strip() in WALL_COVER_NAMES
        for j, key in enumerate(fixed_keys):
            cost = dmgls_costs.get(key, 0)
            formula = None
            if wall_cover_split and key in CBM_SPLIT_COST_KEYS:
                if is_wall and wall_sum_g:
                    formula = f"=ROUND({cost}*{wall_cover_split['wall_ratio']}*G{row_excel}/{wall_sum_g},0)"
                elif not is_wall and other_sum_g:
                    formula = f"=ROUND({cost}*{wall_cover_split['other_ratio']}*G{row_excel}/{other_sum_g},0)"
            if formula is None:
                formula = f'=ROUND({cost}*H{row_excel},0)'
            c2 = sc(ws.cell(row_excel, 9 + j, formula))
            c2.number_format = '₩#,##0'

        # P: 관세 (fill_customs_p_column 에서 채움)
        sc(ws.cell(row_excel, 16, None))

        # Q~S: 부가세, 통관수수료, 그외부가세 × 비중  ← 수식
        for j, key in enumerate(['부가세', '통관수수료', '그외부가세']):
            cost = dmgls_costs.get(key, 0)
            c3 = sc(ws.cell(row_excel, 17 + j,
                            f'=ROUND({cost}*H{row_excel},0)'))
            c3.number_format = '₩#,##0'

        # T: 총 매입금액  ← 수식
        t_cell = sc(ws.cell(row_excel, 20,
                            f'=G{row_excel}+SUM(I{row_excel}:S{row_excel})'))
        t_cell.font = FONT_BOLD
        t_cell.fill = fill
        t_cell.number_format = '₩#,##0'

        # U: 개당 매입원가  ← 수식
        u_cell = sc(ws.cell(row_excel, 21,
                            f'=IF(E{row_excel}>0,T{row_excel}/E{row_excel},0)'))
        u_cell.number_format = '₩#,##0'

        # V: 관세매칭 모델ㆍ규격 (fill_customs_p_column 에서 채움)
        sc(ws.cell(row_excel, 22, None))

    print(f"  수입내역 {len(data_rows)}행 생성")
    return ws, data_rows


# ──────────────────────────────────────────
# 7. 관세(P열) 계산
# ──────────────────────────────────────────
def load_product_matching():
    """정산서상품매칭.xlsx 읽기 → ({모델규격_lower: [상품명, ...]}, {모델규격_lower: 모델ㆍ규격 원본표기(A열)})
    위치: 보관용/정산서상품매칭.xlsx"""
    path = MATCHING_XLSX_PATH if os.path.exists(MATCHING_XLSX_PATH) else None
    if path is None:
        print("  [경고] 정산서상품매칭.xlsx 파일을 찾을 수 없음 → 관세 배분 불가")
        return {}, {}
    print(f"  정산서상품매칭 로드: {os.path.basename(path)}")
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    mapping = {}
    spec_orig = {}
    for r in range(2, ws.max_row + 1):
        spec = ws.cell(r, 1).value
        name = ws.cell(r, 2).value
        if not (spec and name):
            continue
        key = str(spec).strip().lower()
        mapping.setdefault(key, []).append(str(name).strip())
        spec_orig.setdefault(key, str(spec).strip())
    wb.close()
    return mapping, spec_orig


def fill_customs_p_column(ws, data_rows, customs_pages, product_matching):
    """수입내역 P열(관세) 채우기 - 정산서상품매칭 기반 배분"""
    print("[관세] P열 계산 중...")

    def is_zero_tax(name):
        return any(kw in name for kw in ZERO_TAX_D_KEYWORDS)

    def get_g(idx):
        dr = data_rows[idx]
        e  = dr['qty_recv'] or 0
        qt = dr['qty_total'] or 1
        ct = dr['cny_total'] or 0
        return round(roundup(e / qt * ct, 2) * CNY_TO_KRW_RATE)

    def spec_match(pdf_spec, sheet_spec):
        """대소문자 무시, 부분 일치 허용"""
        a, b = pdf_spec.lower().strip(), sheet_spec.lower().strip()
        return a == b or a in b or b in a

    # P열 전체 0으로 초기화
    for i in range(len(data_rows)):
        cell = ws.cell(i + 2, 16, 0)
        cell.font = FONT_BASE
        cell.number_format = '₩#,##0'

    if not product_matching:
        print("  [경고] 매칭 데이터 없음 - 관세 전체 0 처리")
        return

    # PDF 각 란의 관세 → 수입내역 행에 비율 배분
    for page in customs_pages:
        kwan_se  = page.get('kwan_se', 0)
        pdf_spec = page.get('name', '').lower().strip()

        if not pdf_spec:
            continue

        # 매칭 시트에서 상품명 목록 조회
        alias_fallback = PDF_SPEC_CATEGORY_ALIASES.get(pdf_spec)
        matched_names = []

        # 1순위: 33 모델ㆍ규격 (NO.) 항목 설명이 정산서상품매칭 A열과 일치하면 그 카테고리들로
        # 배분한다. 거래품명(31)만으로 부분일치하면 'cloth' ⊂ 'winter work clothes'처럼 한 상품에
        # 란 관세가 몰리거나, 'silicone tube'처럼 매칭이 없어 관세가 누락된다(2026-11-20 회차).
        # 공백 차이는 무시(예: 'RUBBERRING' ↔ 'rubber ring'). pdfminer가 마지막 desc 뒤에 양식
        # 텍스트를 붙이는 경우를 위해 '카테고리 + 공백' 접두 일치도 허용한다.
        def _n(s):
            # 매칭 시트 A열에 전각 괄호（）가 섞여 있어(예: 'outlet cover \n（large size）')
            # PDF의 'OUTLET COVER (LARGE SIZE)'와 맞도록 반각으로 통일한다.
            s = str(s).replace('（', '(').replace('）', ')')
            return re.sub(r'\s+', ' ', s).strip().lower()
        item_specs = set()
        for it in page.get('items', []):
            d = _n(it.get('desc') or '')
            if not d:
                continue
            for cat in product_matching:
                c = _n(cat)
                if c and (d == c or d.startswith(c + ' ') or d.replace(' ', '') == c.replace(' ', '')):
                    item_specs.add(cat)

        if item_specs:
            print(f"  '{pdf_spec}' 모델ㆍ규격 항목 기준 → 카테고리 {sorted(item_specs)}")
            for sheet_spec, names in product_matching.items():
                if sheet_spec in item_specs:
                    matched_names.extend(names)
        elif alias_fallback is not None:
            # 여러 카테고리가 섞인 란: 이 란의 33 (NO.) 항목 설명에서 실제 카테고리를
            # 도출(회차마다 구성이 다름). 도출 실패 시에만 상수 폴백 목록 사용.
            # spec_match 부분일치는 쓰지 않는다(예: 'accessories' ⊂ 'plastic accessories'로
            # 무관한 카테고리에 관세가 배분되는 것을 방지).
            # pdfminer 텍스트 추출은 마지막 항목 desc에 뒤따르는 양식 텍스트가 붙는다
            # (예: 'DECORATION 38 세번부호 3926.90-9000 ...'). 그래서 정확 일치가 아니라
            # desc가 카테고리명으로 시작하는지로 판별한다.
            resolved_specs = set()
            for it in page.get('items', []):
                d = str(it.get('desc') or '').strip().lower()
                if not d:
                    continue
                for cat in product_matching:
                    if re.match(re.escape(cat) + r'(?:\s|$)', d):
                        resolved_specs.add(cat)
            resolved_specs = resolved_specs or set(alias_fallback)
            print(f"  '{pdf_spec}' 혼합 란 → 카테고리 {sorted(resolved_specs)}")
            for sheet_spec, names in product_matching.items():
                if sheet_spec in resolved_specs:
                    matched_names.extend(names)
        else:
            for sheet_spec, names in product_matching.items():
                if spec_match(pdf_spec, sheet_spec):
                    matched_names.extend(names)

        if not matched_names:
            print(f"  [경고] '{pdf_spec}' → 정산서상품매칭에 없음")
            continue

        # 수입내역 D열에서 매칭 행 찾기 (정확히 일치, 개행·연속공백 정규화)
        def norm(s):
            return re.sub(r'\s+', ' ', str(s)).strip()
        matched_set = {norm(m) for m in matched_names}
        group_idxs = []
        for i, dr in enumerate(data_rows):
            if is_zero_tax(dr['name']):
                continue
            if norm(dr['name']) in matched_set:
                group_idxs.append(i)

        if not group_idxs:
            print(f"  [경고] '{pdf_spec}' → {matched_names} 수입내역 D열 매칭 없음")
            continue

        # G열 합계 및 관세 비례 배분 (마지막 행에 오차 흡수)
        g_vals   = {i: get_g(i) for i in group_idxs}
        total_g  = sum(g_vals.values()) or 1
        remaining = kwan_se
        p_vals    = {}
        for j, i in enumerate(group_idxs):
            if j == len(group_idxs) - 1:
                p_vals[i] = remaining
            else:
                share = round(kwan_se * g_vals[i] / total_g)
                p_vals[i] = share
                remaining -= share

        # P열 입력 (여러 란이 같은 D열 행에 배분될 경우 합산)
        for i in group_idxs:
            existing = ws.cell(i + 2, 16).value or 0
            cell = ws.cell(i + 2, 16, existing + p_vals[i])
            cell.font = FONT_BASE
            cell.number_format = '₩#,##0'

        print(f"  '{pdf_spec}' 관세 {kwan_se:,}원 → {len(group_idxs)}개 행 배분")

    print("  P열 관세 입력 완료")


def fill_matched_spec_column(ws, data_rows, product_matching, spec_orig):
    """수입내역 V열(관세매칭 모델ㆍ규격) 채우기.
    PDF 관세 매칭/금액 여부와 무관하게, 정산서상품매칭.xlsx B열(상품명)과 수입내역
    D열(상품명)이 일치하면 해당 A열(모델ㆍ규격) 원본 표기를 그대로 기록한다."""
    print("[V열] 정산서상품매칭 기준 모델ㆍ규격 기록 중...")

    def norm(s):
        return re.sub(r'\s+', ' ', str(s)).strip()

    name_to_specs = {}
    for sheet_spec, names in product_matching.items():
        spec_text = spec_orig.get(sheet_spec, sheet_spec)
        for nm in names:
            name_to_specs.setdefault(norm(nm), set()).add(spec_text)

    matched = 0
    for i, dr in enumerate(data_rows):
        specs = name_to_specs.get(norm(dr['name']))
        if not specs:
            continue
        cell = ws.cell(i + 2, 22, ', '.join(sorted(specs)))
        cell.font = FONT_BASE
        matched += 1

    print(f"  V열 매칭 완료: {matched}행")


# ──────────────────────────────────────────
# 8. 주문내역 시트 추가
# ──────────────────────────────────────────
def create_order_sheet(wb, order_path):
    """오더내용 → 주문내역 시트 (장군몰 색상 포함)"""
    print("[주문내역] 시트 생성 중...")
    if '주문내역' in wb.sheetnames:
        del wb['주문내역']
    ws_new = wb.create_sheet('주문내역')
    ws_new._print_rows = None
    ws_new._print_cols = None

    # 장군몰 목록 로드 (보관용/장군몰 상품목록.xlsx A열)
    jangun_set = _load_jangun_set()

    fill_red  = PatternFill('solid', fgColor='EAA4A4')
    fill_gray = PatternFill('solid', fgColor='D9D9D9')

    wb_order = openpyxl.load_workbook(order_path, data_only=True)
    ws_order = wb_order['오더내용']

    for col_letter, col_dim in ws_order.column_dimensions.items():
        ws_new.column_dimensions[col_letter].width = max(col_dim.width or 0, 8)

    for r_idx, row in enumerate(ws_order.iter_rows(values_only=True), start=1):
        if r_idx == 1:
            font = FONT_BOLD
            fill = None
        else:
            font = FONT_BASE
            # C열(품명)+D열(모델코드) 또는 C열 단독으로 jangun_set 매칭
            c_val = str(row[2]).strip() if len(row) > 2 and row[2] else ''
            d_val = str(row[3]).strip() if len(row) > 3 and row[3] else ''
            cd_combined = f"{c_val} {d_val}".strip()
            is_jangun = (c_val in jangun_set or cd_combined in jangun_set)
            fill = fill_red if is_jangun else fill_gray
        for c_idx, val in enumerate(row, start=1):
            cell = ws_new.cell(r_idx, c_idx, val)
            cell.font = font
            if fill:
                cell.fill = fill

    print(f"  주문내역 시트 완료")


# ──────────────────────────────────────────
# 메인
# ──────────────────────────────────────────
def main(wall_cbm=None, other_cbm=None, extra_inland=None, sea_freight=None):
    global MANUAL_CBM_OVERRIDE, EXTRA_INLAND_FREIGHT, MANUAL_DMGLS_OVERRIDE
    if wall_cbm is not None and other_cbm is not None:
        MANUAL_CBM_OVERRIDE = {'total': wall_cbm + other_cbm, 'wall': wall_cbm}
        print(f"[CLI 인자] CBM 수동 오버라이드: 벽콘센트가리개={wall_cbm} / 나머지={other_cbm} (총={wall_cbm + other_cbm})")
    if extra_inland is not None:
        EXTRA_INLAND_FREIGHT = extra_inland
        print(f"[CLI 인자] 내륙운송료 추가: +{extra_inland}원")
    if sea_freight is not None:
        MANUAL_DMGLS_OVERRIDE = dict(MANUAL_DMGLS_OVERRIDE, **{'해상운임': sea_freight})
        print(f"[CLI 인자] 해상운임 수동 지정: {sea_freight}원 (Vision 오독 시 사용)")

    print("=" * 50)
    print("ipgolist 자동화 처리 시작")
    print("=" * 50)

    folder = SCRIPT_DIR
    files = detect_files(folder)

    missing = [k for k, v in files.items() if v is None]
    if missing:
        print(f"[오류] 다음 파일을 찾을 수 없습니다: {missing}")
        for k, v in files.items():
            print(f"  {k}: {v}")
        sys.exit(1)

    print("파일 감지:")
    for k, v in files.items():
        print(f"  {k}: {os.path.basename(v) if v else None}")

    # 판월드 형식: INVOICE PDF(+통관자금청구서)에서 비용 추출
    preset_costs = None
    if files.get('freight_inv'):
        preset_costs = parse_freight_invoice_pdf(files['freight_inv'], files.get('customs_bill'))

    # 0. 주문내역: 벽콘센트가리개 중국국내운임 재분배 (입고리스트 처리보다 먼저 적용)
    redistribute_wall_cover_domestic_freight(files['order'])

    # 1. 입고리스트 처리
    wb, ws_mod, shipped_state = process_ipgolist(files['ipgolist'], files['order'])

    # 2. DMGLS 시트
    _, dmgls_costs = create_dmgls_sheet(wb, files.get('image'), preset_costs=preset_costs)

    # 3. PDF 관세 파싱 (수입신고필증이 없는 판월드 형식이면 건너뜀)
    customs_pages = parse_customs_pdf(files['pdf']) if files.get('pdf') else []

    # 4. 관세정리 시트
    create_customs_summary_sheet(wb, customs_pages)

    # 4.5. 벽콘센트가리개 CBM 그룹 배분 계산 (해당 품목이 있는 경우에만)
    wall_cover_split = None
    has_wall_cover = any(
        str(ws_mod.cell(r, 3).value or '').strip() in WALL_COVER_NAMES
        for r in range(2, ws_mod.max_row + 1)
    )
    if has_wall_cover:
        biz_customs_path = find_biz_customs_file(folder)
        dmgls_total_cbm = dmgls_costs.get('총CBM')
        if biz_customs_path is None and MANUAL_CBM_OVERRIDE:
            wall_cbm = MANUAL_CBM_OVERRIDE['wall']
            dmgls_total_cbm = MANUAL_CBM_OVERRIDE['total']
            print(f"  [수동 입력] '사업자통관' 파일 없음 → CBM 수동값 사용: 벽콘센트가리개={wall_cbm} / 총CBM={dmgls_total_cbm}")
            if wall_cbm <= 0 or wall_cbm >= dmgls_total_cbm:
                print(f"  [경고] 수동 입력 CBM 값이 비정상적입니다 → CBM 그룹 배분을 건너뜁니다")
            else:
                wall_ratio = wall_cbm / dmgls_total_cbm
                other_ratio = 1 - wall_ratio
                wall_cover_split = {'wall_ratio': wall_ratio, 'other_ratio': other_ratio}
                print(f"  벽콘센트가리개 CBM 그룹 배분 적용: 비율 {wall_ratio:.4f} : {other_ratio:.4f}")
        elif biz_customs_path is None:
            print("  [경고] 벽콘센트가리개 품목이 있으나 '사업자통관' 파일을 찾을 수 없어 CBM 그룹 배분을 건너뜁니다")
        elif not dmgls_total_cbm:
            print("  [경고] DMGLS 이미지에서 총CBM(체적)을 추출하지 못해 CBM 그룹 배분을 건너뜁니다")
        else:
            wall_cbm = sum_wall_cover_cbm(biz_customs_path)
            if wall_cbm <= 0 or wall_cbm >= dmgls_total_cbm:
                print(f"  [경고] 벽콘센트가리개 CBM({wall_cbm})이 비정상적입니다 (총CBM={dmgls_total_cbm}) → CBM 그룹 배분을 건너뜁니다")
            else:
                wall_ratio = wall_cbm / dmgls_total_cbm
                other_ratio = 1 - wall_ratio
                wall_cover_split = {'wall_ratio': wall_ratio, 'other_ratio': other_ratio}
                print(f"  벽콘센트가리개 CBM 그룹 배분 적용: 벽콘센트가리개={wall_cbm} / 총CBM={dmgls_total_cbm} → 비율 {wall_ratio:.4f} : {other_ratio:.4f}")

    # 5. 수입내역 시트
    ws_suip, data_rows = create_suip_sheet(
        wb, ws_mod, files['order'], dmgls_costs=dmgls_costs, wall_cover_split=wall_cover_split
    )

    # 6. 관세 P열 (정산서상품매칭 기반) + V열 (매칭된 모델ㆍ규격)
    product_matching, spec_orig = load_product_matching()
    fill_customs_p_column(ws_suip, data_rows, customs_pages, product_matching)
    fill_matched_spec_column(ws_suip, data_rows, product_matching, spec_orig)
    # 수입신고필증 없이 통관자금청구서에 관세 총액만 있는 경우: 전체 비중(H열)으로 배분
    if not customs_pages and dmgls_costs.get('관세'):
        kwan = dmgls_costs['관세']
        print(f"  [관세] 수입신고필증 없음 → 청구서 관세 {kwan:,}원을 비중(H열)으로 배분")
        for i in range(len(data_rows)):
            c = ws_suip.cell(i + 2, 16, f'=ROUND({kwan}*H{i + 2},0)')
            c.font = FONT_BASE
            c.number_format = '₩#,##0'

    # 7. 주문내역 시트
    create_order_sheet(wb, files['order'])

    # print_titles 충돌 방지 + 이미지 오류 방지
    for ws_iter in wb.worksheets:
        ws_iter._print_rows = None
        ws_iter._print_cols = None
        if ws_iter.title != 'DMGLS':
            ws_iter._images = []

    # 저장 (Excel에서 열려있으면 임시 파일로 저장)
    output_xlsx = os.path.join(folder, 'ipgolist.xlsx')
    try:
        wb.save(output_xlsx)
    except PermissionError:
        tmp_xlsx = os.path.join(folder, 'ipgolist_new.xlsx')
        wb.save(tmp_xlsx)
        print(f"\n[주의] ipgolist.xlsx가 Excel에서 열려있어 {os.path.basename(tmp_xlsx)}로 저장했습니다.")
        print("       Excel을 닫은 후 파일 이름을 변경하거나 다시 실행하세요.")
        output_xlsx = tmp_xlsx

    # 최종 저장이 성공한 뒤에만 발송완료 처리기록(baseline)을 갱신한다.
    # (중간에 실패하면 이번 실행에서 새로 집계한 날짜가 기록되지 않아 다음 실행에서 재시도됨)
    save_shipped_state(shipped_state)

    print(f"\n[완료] {output_xlsx}")
    print("=" * 50)


if __name__ == '__main__':
    _parser = argparse.ArgumentParser(description='ipgolist 자동화 처리')
    _parser.add_argument('--wall-cbm', type=float, default=None,
                          help='벽콘센트가리개 제품 CBM (사업자통관 파일이 없을 때 수동 입력 — 해상운임/PSS/LSS/내륙운송료 CBM 그룹 배분에 사용)')
    _parser.add_argument('--other-cbm', type=float, default=None,
                          help='벽콘센트가리개 외 나머지 제품 CBM (사업자통관 파일이 없을 때 수동 입력)')
    _parser.add_argument('--extra-inland', type=float, default=None,
                          help='DMGLS 이미지에서 추출된 내륙운송료에 추가로 더할 금액(원)')
    _parser.add_argument('--sea-freight', type=float, default=None,
                          help='DMGLS 해상운임 Vision 추출값을 강제로 덮어씀 (오독이 반복 확인됐을 때만 사용)')
    _args = _parser.parse_args()
    main(wall_cbm=_args.wall_cbm, other_cbm=_args.other_cbm, extra_inland=_args.extra_inland,
         sea_freight=_args.sea_freight)
