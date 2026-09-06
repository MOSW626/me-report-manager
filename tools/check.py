#!/usr/bin/env python3
"""학생회 회계 서류 기계 검산.
사용: python3 tools/check.py <폴더 또는 파일>... [--html 결과.html]
파일 역할은 이름이 아니라 내용으로 판별한다(시트 헤더, docx 첫 줄, pdf 줄 패턴). 폴더 구조·파일명이 달라도 같은 결과.
출력: 인식된 파일 표 → 검사별 [OK]/[FAIL]/[SKIP] → 코드별·자료별 수정 목록 → 심각도 요약 → CHECK COMPLETE
"""
import glob, os, re, sys, traceback, zipfile, datetime, unicodedata, tempfile
from collections import Counter, defaultdict
import openpyxl, docx  # pdfplumber 는 필요할 때만 지연 import (브라우저에서는 <pdf>.txt 사이드카 사용)
import logging; logging.getLogger("pdfminer").setLevel(logging.ERROR)  # 영수증 pdf 폰트 경고 억제

FAILS = []
ERRORS = []
SKIPS = []
CHECK_COUNT = 0
FINDINGS = []          # dict(target, sev, rule, code, item, msg)  — 코드별·자료별 목록과 심각도 요약의 원천
TARGET = "공통"        # 현재 실행 중인 검사 섹션의 제출처: 감사원 | 총학 | 교차 | 공통
DOCNO = re.compile(r"\((예산안|결산안?|사업계획서|사업보고서|심의요구|선집행예산 심의요구|추가경정예산 심의요구)-[^)]+-(\d{4})-(\d{3})\)")
FUNDS = ["학생회비", "본회계", "자치"]
WEEKDAY = "월화수목금토일"
FORMS = {"공금카드결제", "계좌이체", "현금거래", "사비집행"}  # 회장 결정 2026-09-04: 기타·개인카드 불인정
PDF_LINE = re.compile(r"(\d{4})\.(\d{2})\.(\d{2}) \d{2}:\d{2}:\d{2} ")
SEV_NAME = {1: "제출 불가·필수 수정", 2: "감점 위험", 3: "권고"}
NFC = lambda s: unicodedata.normalize("NFC", s)  # macOS 파일명(NFD) 대비


def out(tag, msg):
    """[OK]/[FAIL]/[SKIP] 한 줄 출력, FAIL 은 집계."""
    print(f"[{tag}] {msg}")
    if tag == "FAIL":
        FAILS.append(msg)
    elif tag == "ERROR":
        ERRORS.append(msg)
    elif tag == "SKIP":
        SKIPS.append(msg)


def note(sev, rule, code, item, msg):
    """코드별·자료별 수정 목록에 들어갈 개별 지적. sev 1=필수 2=감점 3=권고."""
    FINDINGS.append(dict(target=TARGET, sev=sev, rule=rule, code=code, item=item, msg=msg))
    return f"{code} {item}: {msg} [{rule}]" if item else f"{code}: {msg} [{rule}]"


# ---------------------------------------------------------------- 공통 파서
def num(v):
    """셀 값을 숫자로, 아니면 None ('-' 포함)."""
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str):
        try:
            return float(v.replace(",", "").replace("₩", "").strip())
        except ValueError:
            return None
    return None


def code_of(v):
    """코드 셀 → '401' / '6AA' 문자열, 코드가 아니면 None."""
    if v is None or (isinstance(v, str) and v.strip() in ("", "-", "코드")):
        return None
    n = num(v)
    return str(int(n)) if n is not None and n == int(n) else str(v).strip()


def find_header(ws, *texts, rows=15):
    """첫 rows 행에서 texts 로 시작하는 셀을 모두 가진 행 → (row, {text: col}) 또는 None."""
    for r in range(1, rows + 1):
        found = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str):
                for t in texts:
                    if t not in found and v.replace(" ", "").startswith(t):
                        found[t] = c
        if len(found) == len(texts):
            return r, found
    return None


def parse_budget(wsv, wsf, path=""):
    """예산안/예결산안 서식 시트 → dict(items, subs, totals, blocks, hdr, cc, basis_col). 서식 아니면 None."""
    h = find_header(wsv, "코드")
    if not h:
        return None
    hr, cc = h[0], h[1]["코드"]
    if cc < 6:
        return None
    hdr = [wsv.cell(hr, cc + 1).value, wsv.cell(hr, cc + 2).value]
    basis = next((c for c in range(cc + 3, min(cc + 8, wsv.max_column) + 1) if isinstance(wsv.cell(hr, c).value, str) and "근거" in wsv.cell(hr, c).value), None)
    p = dict(items=[], subs=[], totals={}, blocks={}, hdr=hdr, cc=cc, name=wsv.title, file=os.path.basename(path), path=path, basis_col=basis)
    p["is_actual"] = any(isinstance(x, str) and "결산" in x for x in hdr[1:2])
    kind, fund, last_e, block, first = None, 0, "", None, True
    for r in range(1, wsv.max_row + 1):
        B, C, D, E, F, G = (wsv.cell(r, c).value for c in (cc - 5, cc - 4, cc - 3, cc - 2, cc - 1, cc))
        vals = [num(wsv.cell(r, cc + 1).value), num(wsv.cell(r, cc + 2).value)]
        isf = isinstance(wsf.cell(r, cc + 1).value, str) and str(wsf.cell(r, cc + 1).value).startswith("=")
        if isinstance(B, str) and B.replace(" ", "") in ("수입", "지출"):
            kind, fund, first = B.replace(" ", ""), 0, True
        elif isinstance(B, str) and "총계" in B:
            p["totals"][B[:2]] = dict(row=r, vals=vals, formula=isf)
        elif isinstance(D, str) and D.endswith("소계"):
            p["subs"].append(dict(row=r, kind=D[:2], fund=fund, vals=vals, formula=isf))
            fund += 1
            first = True
        elif isinstance(G, str) and G.strip() in ["총계"] + FUNDS and isinstance(wsv.cell(r, cc + 1).value, str):
            block = G.strip()
            p["blocks"][block] = {}
        elif block and isinstance(G, str) and G.strip() in ("수입", "지출", "잔액"):
            p["blocks"][block][G.strip()] = dict(row=r, vals=vals)
        elif code_of(G) and kind:
            if E:
                last_e = str(E).strip()
            name = last_e + (f"/{F}" if F and kind == "지출" else "")
            ratio = wsv.cell(r, cc + 3).value
            p["items"].append(dict(row=r, code=code_of(G), name=name, kind=kind, fund=fund, vals=vals, first=first,
                                   fund_cell=B, cls_cell=C, remark=wsv.cell(r, cc + 4).value if p["is_actual"] else None,
                                   ratio=ratio, basis=wsv.cell(r, basis).value if basis else None))
            first = False
    return p


def cell(p, r, i):
    """(시트, 행, 값열 인덱스) → 'A1' 좌표 문자열."""
    return f"{p['name']}!{openpyxl.utils.get_column_letter(p['cc'] + 1 + i)}{r}"


def parse_bank(ws):
    """통장거래내역 시트 → 행 리스트 [dict(row, date, bizdate, code, form, inc, exp, bal, desc, receipt)]."""
    h = find_header(ws, "통장거래일", "수입", "지출", "잔액", "코드", "집행내용")
    if not h:
        return None
    hr, col = h
    opt = {k: next((c for c in range(1, ws.max_column + 1) if isinstance(ws.cell(hr, c).value, str) and ws.cell(hr, c).value.replace(" ", "").startswith(k)), None)
           for k in ("사업일", "영수증", "거래형태", "결제")}
    rows = []
    for r in range(hr + 1, ws.max_row + 1):
        d = ws.cell(r, col["통장거래일"]).value or (ws.cell(r, opt["사업일"]).value if opt["사업일"] else None)
        if d is None:
            continue
        norm = lambda v: str(int(v)) if num(v) is not None else re.sub(r"\D", "", str(v))[:8]
        bd = ws.cell(r, opt["사업일"]).value if opt["사업일"] else None
        rows.append(dict(row=r, date=norm(d), bizdate=norm(bd) if bd is not None else None, code=code_of(ws.cell(r, col["코드"]).value),
                         inc=num(ws.cell(r, col["수입"]).value) or 0, exp=num(ws.cell(r, col["지출"]).value) or 0,
                         bal=num(ws.cell(r, col["잔액"]).value), desc=ws.cell(r, col["집행내용"]).value,
                         form=(ws.cell(r, opt["거래형태"] or opt["결제"]).value if (opt["거래형태"] or opt["결제"]) else None),
                         receipt=(str(ws.cell(r, opt["영수증"]).value).strip().upper() if opt["영수증"] and ws.cell(r, opt["영수증"]).value is not None else None)))
    return rows


def validate_amount_cache(wsv, wsf, columns):
    """An unevaluated formula must never be interpreted as a zero amount."""
    for row in wsf.iter_rows():
        for c in row:
            if c.column not in columns:
                continue
            value = wsv[c.coordinate]
            if value.data_type == "e" or (c.data_type == "f" and num(value.value) is None):
                raise ValueError(f"{wsf.title}!{c.coordinate}: 금액 수식 계산값 없음 또는 오류 — Excel에서 재계산 후 저장 필요")


def pdf_row(line):
    """'날짜 시각 적요 이름 출금 입금 잔액 …' 한 줄 → dict 또는 None."""
    m = PDF_LINE.match(line)
    tok = line.split()
    nums = [i for i, t in enumerate(tok) if re.fullmatch(r"[\d,]+", t)]
    if not m or len(nums) < 3 or nums[-3:] != list(range(nums[-3], nums[-3] + 3)) or nums[-3] < 3:
        return None
    g = lambda i: int(tok[i].replace(",", ""))
    return dict(date=m[1] + m[2] + m[3], desc=" ".join(tok[2:nums[-3]]), exp=g(nums[-3]), inc=g(nums[-2]), bal=g(nums[-1]))


def pdf_pages(path, limit=None):
    """pdf → 페이지 텍스트 리스트. <path>.txt 사이드카가 있으면 그것을 쓴다."""
    if os.path.exists(path + ".txt"):
        t = open(path + ".txt", encoding="utf-8").read()
        pages = t.split("\f") if "\f" in t else [t]  # 웹 사이드카는 페이지를 \f 로 구분
        return pages[:limit] if limit else pages
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        return [pg.extract_text() or "" for pg in (pdf.pages[:limit] if limit else pdf.pages)]


def parse_pdf(path):
    """거래명세조회서 pdf → (거래 리스트, 은행 명시 총입금/총출금)."""
    txs, tot = [], {}
    for t in pdf_pages(path):
        m = re.search(r"총 입금금액\s+([\d,]+)원\s+총 출금금액\s+([\d,]+)원", t)
        if m:
            tot = dict(inc=int(m[1].replace(",", "")), exp=int(m[2].replace(",", "")))
        txs += [r for r in map(pdf_row, t.splitlines()) if r]
    return txs, tot


def docx_text(path):
    """docx 문단+표를 문서 순서대로. 콘텐츠컨트롤(w:sdt) 안에 중첩된 표도 잡는다."""
    d = docx.Document(path)
    T = lambda el: "".join(n.text or "" for n in el.iter() if n.tag.endswith("}t"))

    def in_tbl(el):
        a = el.getparent()
        while a is not None:
            if a.tag.endswith("}tbl"):
                return True
            a = a.getparent()
        return False
    out_ = []
    for el in d.element.body.iter():
        tag = el.tag.split("}")[-1]
        if tag == "p" and not in_tbl(el):
            s = T(el)
            if s.strip():
                out_.append(s)
        elif tag == "tbl" and not in_tbl(el):
            for row in el.iter():
                if row.tag.endswith("}tr"):
                    out_.append(" | ".join(T(c).strip() for c in row.iterchildren() if c.tag.endswith("}tc")))
    return "\n".join(out_)


def pdf_images(path):
    """pdf 페이지별 첨부 이미지 수. 페이지 과반에 같은 크기로 반복되는 이미지(양식 배경·로고)는 제외. 사이드카/pdfplumber 없음 → None."""
    if os.path.exists(path + ".txt"):
        return None
    try:
        import pdfplumber
    except ImportError:
        return None
    with pdfplumber.open(path) as pdf:
        sizes = [[(round(i["width"]), round(i["height"])) for i in pg.images] for pg in pdf.pages]
    cnt = Counter(sz for pg in sizes for sz in set(pg))
    bg = {sz for sz, k in cnt.items() if len(sizes) >= 3 and k > len(sizes) / 2}
    return [sum(1 for sz in pg if sz not in bg) for pg in sizes]


def doc_text(path):
    """docx 또는 pdf 본문 텍스트 (AI 입력용). 텍스트 없는 pdf 는 그 사실을 적는다."""
    if path.lower().endswith(".pdf"):
        t = "\n".join(pdf_pages(path)).replace("\u200b", "")
        return t if t.strip() else "[텍스트 없는 이미지 pdf — 내용 판독 불가]"
    return docx_text(path)


def docx_blocks(path):
    """지출내역증빙자료(docx 또는 pdf) → 자료 블록 리스트 [dict(n, form, date, wd, real_wd, amt, purpose, transit, checks, images)]."""
    if path.lower().endswith(".pdf"):
        pages = [pg.replace("\u200b", "") for pg in pdf_pages(path)]
        parts = "\n".join(pages).split("지출 내역 요약")[1:]
        starts = [i for i, pg in enumerate(pages) if "지출 내역 요약" in pg]
        imgs = pdf_images(path)
        per = [sum(imgs[a:b]) for a, b in zip(starts, starts[1:] + [len(pages)])] if imgs and len(starts) == len(parts) else [None] * len(parts)
    else:
        txt = docx_text(path)
        parts = txt.split("지출 내역 요약")[1:]
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf8", "ignore")
        xparts = xml.split("지출 내역 요약")[1:]
        per = [xparts[i].count("<w:drawing>") if i < len(xparts) else 0 for i in range(len(parts))]
    blocks = []
    for i, part in enumerate(parts, 1):
        g = lambda k: (re.search(k + r"\s*:\s*([^|\n]*)", part) or [None, ""])[1].strip()
        m = re.search(r"(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일\s*(?:\(\s*([월화수목금토일])?\s*\))?", part)
        date = wd = real = None
        if m:
            try:
                dt = datetime.date(int(m[1]), int(m[2]), int(m[3]))
                date, real = dt.strftime("%Y%m%d"), WEEKDAY[dt.weekday()]
            except ValueError:
                date = "INVALID"
            wd = m[4]
        amt = num((re.search(r"거래금액\s*:?\s*(?:KRW|₩)?\s*(-?[\d,]+)", part) or [None, None])[1])
        chk = re.search(r"개별 증빙 자료 여부[^\n]*", part)
        checks = re.findall(r"☑\s*([^☐☑\n|]+)", chk.group()) if chk else None
        transit = "예" if re.search(r"☑\s*예", part.split("개별 증빙")[0]) else "아니요"
        blocks.append(dict(n=i, form=g("거래형태"), date=date, wd=wd, real_wd=real, amt=amt, purpose=g("거래 내용 목적"), transit=transit,
                           checks=[re.sub(r"\s+", "", c) for c in checks] if checks is not None else None, images=per[i - 1]))
    return blocks


# ---------------------------------------------------------------- 파일 탐색 (내용 기반)
CODE_RE = re.compile(r"^(\d{3}|\d[A-Z]{2})_")


def zip_name(i):
    """zip 항목 이름 (UTF-8 플래그 없이 저장된 한글 파일명 복원)."""
    try:
        return NFC(i.filename.encode("cp437").decode("utf8"))
    except (UnicodeEncodeError, UnicodeDecodeError):
        return NFC(i.filename)


def is_bundle(path):
    """xlsx 가 든 zip = 6종 전체 묶음."""
    with zipfile.ZipFile(path) as z:
        return any(n.lower().endswith(".xlsx") for n in z.namelist())


def unzip_all(path):
    """묶음 zip 전체를 임시 폴더에 풀고 그 폴더 경로를 돌려준다 (잡파일 제외)."""
    d = tempfile.mkdtemp(prefix="check_bundle_")
    with zipfile.ZipFile(path) as z:
        for i in z.infolist():
            n = zip_name(i).replace("\\", "/")
            if i.is_dir() or "__MACOSX" in n or os.path.basename(n).startswith("."):
                continue
            _extract_member(z, i, d)
    return d


def _extract_member(z, info, directory):
    """Keep archive directories; reject traversal, links, and duplicate destinations."""
    import ntpath, stat
    name = zip_name(info).replace("\\", "/")
    if (not name or name.startswith("/") or ntpath.splitdrive(name)[0]
            or ".." in name.split("/") or stat.S_ISLNK(info.external_attr >> 16)):
        raise ValueError(f"안전하지 않은 ZIP 경로: {name}")
    destination = os.path.abspath(os.path.join(directory, name))
    if os.path.commonpath([os.path.abspath(directory), destination]) != os.path.abspath(directory):
        raise ValueError(f"안전하지 않은 ZIP 경로: {name}")
    os.makedirs(os.path.dirname(destination), exist_ok=True)
    with open(destination, "xb") as stream:
        stream.write(z.read(info))
    return destination


def unzip_members(path):
    """제출 zip(3_·5_) 안의 pdf/docx/이미지를 임시 폴더에 풀어 경로 목록으로. xlsx 가 든 zip 은 전체 묶음이라 풀지 않는다."""
    with zipfile.ZipFile(path) as z:
        infos = [i for i in z.infolist() if not i.is_dir()]
        if any(i.filename.lower().endswith(".xlsx") for i in infos):
            return []  # 묶음 zip 은 unzip_all 담당
        d, out_ = tempfile.mkdtemp(prefix="check_"), []
        for i in infos:
            n = zip_name(i).replace("\\", "/").split("/")[-1]
            if "__MACOSX" in i.filename or n.startswith(".") or not n.lower().endswith((".pdf", ".docx", ".jpg", ".jpeg", ".png", ".heic")):
                continue
            out_.append(_extract_member(z, i, d))
    return out_


def discover(roots, force=None):
    """폴더/파일 목록 → 역할별 사전. 역할은 내용으로, 제출처(감사원/총학)는 문서번호 파일명과 같은 폴더의 동반 파일로 판별한다."""
    inv = dict(actual=[], budget=[], bank=[], bank_pdf=[], evidence=[], receipt_conf=[], checklist=[], plan=[], report=[], review_req=[],
               receipt_file=[], receipt_img=[], zips=[], other=[], errors=[])
    files = []
    for r in roots:
        if os.path.isfile(r) and r.lower().endswith(".zip") and is_bundle(r):
            r = unzip_all(r)  # 6종 전체 묶음 zip 을 그대로 받으면 임시 폴더에 풀어 폴더처럼 본다
        if os.path.isfile(r):
            files.append(r)
        else:
            files += [os.path.join(d, f) for d, _, fs in os.walk(r) for f in fs]
    files = sorted(f for f in files if not os.path.basename(f).startswith((".", "~$")) and not f.endswith(".pdf.txt"))
    for z in [f for f in files if f.lower().endswith(".zip") and not os.path.isdir(f[:-4])]:  # 묶음 zip(xlsx 포함) → 통째로 풀어 파일 목록에 추가. 웹이 미리 푼 폴더(<zip이름>/)가 있으면 생략
        if is_bundle(z):
            files += [os.path.join(d, n) for d, _, fs in os.walk(unzip_all(z)) for n in fs if not n.startswith(".")]
    files += [m for f in files if f.lower().endswith(".zip") and not os.path.isdir(f[:-4]) for m in unzip_members(f)]
    inv["all_names"] = [NFC(os.path.basename(f)) for f in files]
    for f in files:
        ext = os.path.splitext(f)[1].lower()
        base = NFC(os.path.basename(f))
        try:
            if ext == ".xlsx":
                wbv, wbf = openpyxl.load_workbook(f, data_only=True), openpyxl.load_workbook(f)
                got = False
                for ws in wbv:
                    p = parse_budget(ws, wbf[ws.title], f)
                    if p and p["items"]:
                        validate_amount_cache(ws, wbf[ws.title], {p["cc"] + 1, p["cc"] + 2})
                        inv["actual" if p["is_actual"] else "budget"].append(p)
                        got = True
                    elif find_header(ws, "통장거래일", "잔액"):
                        h = find_header(ws, "수입", "지출", "잔액")
                        if h:
                            validate_amount_cache(ws, wbf[ws.title], set(h[1].values()))
                        rows = parse_bank(ws)
                        if rows:
                            inv["bank"].append(dict(file=base, path=f, sheet=ws.title, rows=rows))
                            got = True
                if not got:
                    inv["other"].append(f)
                for p in inv["actual"] + inv["budget"]:
                    if p["path"] == f:
                        p["docno"] = bool(DOCNO.search(base))
            elif ext == ".docx":
                full = docx_text(f); head = full[:300]
                if "Check List" in head or "제출서류" in head.split("\n")[0]:
                    inv["checklist"].append(dict(file=base, path=f))
                elif "지출 내역 요약" in full or head.lstrip().startswith("지출내역증빙자료"):
                    m = CODE_RE.match(base)
                    code = m[1] if m else (re.search(r"코드\s*:\s*(\S+)", full) or [None, "?"])[1]
                    inv["evidence"].append(dict(file=base, path=f, code=code))
                elif "상품수령확인서" in head or "상품확인서" in head:
                    inv["receipt_conf"].append(dict(file=base, path=f, code=(CODE_RE.match(base) or [None, "?"])[1]))
                elif "심의요구" in head or "심의요구" in base:
                    inv["review_req"].append(dict(file=base, path=f))
                elif "사업계획서" in head:
                    inv["plan"].append(dict(file=base, path=f))
                elif "사업보고서" in head:
                    inv["report"].append(dict(file=base, path=f))
                else:
                    inv["other"].append(f)
            elif ext == ".pdf":
                try:
                    t = "\n".join(pdf_pages(f, limit=2))
                except ImportError:  # 브라우저(Pyodide)에서 사이드카 없는 pdf → 영수증으로 간주
                    t = ""
                t = t.replace("\u200b", ""); head = t[:300]
                if len(PDF_LINE.findall(t)) >= 5:
                    inv["bank_pdf"].append(dict(file=base, path=f))
                elif "Check List" in head or "제출서류" in head.split("\n")[0]:
                    inv["checklist"].append(dict(file=base, path=f))
                elif "지출 내역 요약" in t:
                    m = CODE_RE.match(base)
                    inv["evidence"].append(dict(file=base, path=f, code=m[1] if m else (re.search(r"코드\s*:\s*(\S+)", t) or [None, "?"])[1]))
                elif "상품수령확인서" in head or "상품확인서" in head:
                    inv["receipt_conf"].append(dict(file=base, path=f, code=(CODE_RE.match(base) or [None, "?"])[1]))
                elif "심의요구" in head or "심의요구" in base:
                    inv["review_req"].append(dict(file=base, path=f))
                elif "사업계획서" in head:
                    inv["plan"].append(dict(file=base, path=f))
                elif "사업보고서" in head:
                    inv["report"].append(dict(file=base, path=f))
                elif not t.strip() and "지출내역증빙자료" in base:  # 이미지로만 저장된 pdf → 파일명으로 역할, 블록 검사는 불가
                    inv["evidence"].append(dict(file=base, path=f, code=(CODE_RE.match(base) or [None, "?"])[1], notext=True))
                elif not t.strip() and "확인서" in base:
                    inv["receipt_conf"].append(dict(file=base, path=f, code=(CODE_RE.match(base) or [None, "?"])[1], notext=True))
                else:
                    inv["receipt_file"].append(f)
            elif ext in (".heic", ".jpg", ".jpeg", ".png"):
                inv["receipt_img"].append(f)
            elif ext == ".zip":
                with zipfile.ZipFile(f) as z:
                    inv["zips"].append(dict(file=base, path=f, names=z.namelist()))
            else:
                inv["other"].append(f)
        except Exception as e:
            inv["errors"].append(f"{base}: {type(e).__name__} {e}")
    # 예산안 역할 배정: 예결산안 코드와 가장 많이 겹치는 예산안 = 당기, 나머지 = 차기(하반기)
    act = inv["actual"][0] if inv["actual"] else None
    if act:
        amap = {it["code"]: it["vals"][0] for it in act["items"]}  # 예결산안의 '예산' 열
        for p in inv["budget"]:
            hit = sum(1 for it in p["items"] if it["code"] in amap and abs((amap[it["code"]] or 0) - (it["vals"][1] or 0)) < 0.5)
            p["overlap"] = hit / max(1, len(p["items"]))
        inv["budget"].sort(key=lambda p: -p["overlap"])
    inv["current_budget"] = [p for p in inv["budget"] if p.get("overlap", 1) >= 0.5]
    inv["next_budget"] = [p for p in inv["budget"] if p.get("overlap", 1) < 0.5]
    # 제출처 판별: 폴더별 동반 파일 신호 → 감사원(증빙 docx·거래명세·상품수령·체크리스트) / 총학(사업계획서·사업보고서·심의요구·문서번호 파일명)
    def folder(x): return os.path.dirname(x["path"] if isinstance(x, dict) else x)
    sig = defaultdict(lambda: Counter())
    for k in ("evidence", "receipt_conf", "checklist", "bank_pdf"):
        for x in inv[k]: sig[folder(x)]["감사원"] += 1
    for k in ("plan", "report", "review_req"):
        for x in inv[k]: sig[folder(x)]["총학"] += 1
    for p in inv["actual"] + inv["budget"]:
        if p.get("docno"): sig[folder(p)]["총학"] += 1
    def target_of(x, default):
        if force: return force
        d = folder(x); c = sig[d]
        while not c and len(d) > 1:  # 상위 폴더 신호까지 본다
            d = os.path.dirname(d); c = sig.get(d, Counter())
        if c["감사원"] and not c["총학"]: return "감사원"
        if c["총학"] and not c["감사원"]: return "총학"
        return default
    for p in inv["actual"]:
        p["target"] = force or ("총학" if p.get("docno") else target_of(p, "감사원"))
    for p in inv["budget"]:
        p["target"] = force or ("총학" if p.get("docno") else target_of(p, "감사원" if p in inv["current_budget"] else "총학"))
    for k in ("evidence", "receipt_conf", "checklist", "bank_pdf"):
        for x in inv[k]: x["target"] = force or "감사원"
    for k in ("plan", "report", "review_req"):
        for x in inv[k]: x["target"] = force or "총학"
    for b in inv["bank"]:
        b["target"] = force or next((p["target"] for p in inv["actual"] if p["path"] == b["path"]), target_of(b, "감사원"))
    inv["targets"] = sorted({x["target"] for k in ("actual", "budget", "evidence", "receipt_conf", "checklist", "bank_pdf", "plan", "report", "review_req") for x in inv[k]})
    return inv


def print_inventory(inv):
    print("=== 0. 인식된 파일 (내용 기준) ===")
    lab = dict(actual="예결산안(결산)", current_budget="당기 예산안", next_budget="차기 예산안", bank="통장거래내역 시트", bank_pdf="거래명세조회서 pdf",
               evidence="지출내역증빙자료", receipt_conf="상품수령확인서", checklist="체크리스트", plan="사업계획서", report="사업보고서", zips="zip")
    for k, l in lab.items():
        v = inv.get(k, [])
        if v:
            names = [f"[{x.get('target', '?')}] {x['file']}{' / ' + x['name'] if 'name' in x else ''}{' / ' + x['sheet'] if 'sheet' in x else ''}{' (' + x['code'] + ')' if 'code' in x else ''}" for x in v]
            print(f"  {l:<14} {len(v):>3}개  " + "; ".join(names[:6]) + (" …" if len(names) > 6 else ""))
    print(f"  {'영수증 파일':<14} {len(inv['receipt_file']) + len(inv['receipt_img']):>3}개  (pdf {len(inv['receipt_file'])}, 이미지 {len(inv['receipt_img'])})")
    if inv["other"]:
        print(f"  {'미인식':<14} {len(inv['other']):>3}개  " + "; ".join(os.path.basename(x) for x in inv["other"][:8]))
        for path in inv["other"]:
            if path.lower().endswith((".xlsx", ".docx", ".pdf")):
                out("SKIP", f"문서 형식 미인식: {os.path.basename(path)}")
    for e in inv["errors"]:
        out("ERROR", f"읽기 실패: {e}")
    print(f"  제출처 판정: {', '.join(inv['targets']) or '판별 불가'}  (감사원 = A 규칙 / 총학 = B 규칙. --target 감사원|총학 으로 강제 가능)")
    if "감사원" in inv["targets"]:
        missing = [l for k, l in [("actual", "예결산안(2_회계감사자료)"), ("bank", "통장거래내역 시트"), ("bank_pdf", "거래명세조회서 pdf"), ("evidence", "지출내역증빙자료 docx")] if not [x for x in inv[k] if x.get("target") == "감사원"]]
        if missing:
            out("SKIP", "[감사원] 다음 자료가 없어 관련 검사를 건너뜀: " + ", ".join(missing))


# ---------------------------------------------------------------- 검사
def check_sums(p):
    """검사1: 소계/총계/하단 요약 블록을 항목 행 합으로 재계산."""
    bad, n = [], 0

    def cmp(r, i, got, exp, desc, formula=False):
        nonlocal n
        n += 1
        if abs((got or 0) - exp) > 0.5:
            bad.append(f"{cell(p, r, i)} 셀={got if got is not None else '-'} 재계산={exp:,.0f} ({desc}{', 수식' if formula else ''})")
    for s in p["subs"]:
        for i in range(2):
            items = [it for it in p["items"] if it["kind"] == s["kind"] and it["fund"] == s["fund"] and it["code"].isdigit()]  # 마이너스 함수(3AA 등)는 소계에서 빠지는 게 정상
            exp = sum(it["vals"][i] or 0 for it in items)
            cmp(s["row"], i, s["vals"][i], exp, f"{s['kind']} 소계 #{s['fund']+1} 항목합(마이너스 함수 제외)", s["formula"])
    minus = {k: sum(it["vals"][1] or 0 for it in p["items"] if it["kind"] == k and not it["code"].isdigit()) for k in ("수입", "지출")}
    if abs(minus["수입"] - minus["지출"]) > 0.5:
        bad.append(note(2, "A-16", "예결산안" if p["is_actual"] else "예산안", "마이너스 함수", f"문자 코드 수입 합 {minus['수입']:,.0f} ≠ 지출 합 {minus['지출']:,.0f} — 취소·반환 쌍이 안 맞음"))
    for k, t in p["totals"].items():
        for i in range(2):
            cmp(t["row"], i, t["vals"][i], sum(s["vals"][i] or 0 for s in p["subs"] if s["kind"] == k), f"{k} 총계=소계합", t["formula"])
    for label, b in p["blocks"].items():
        for k in ("수입", "지출"):
            if k in b:
                src = p["totals"].get(k) if label == "총계" else next((s for s in p["subs"] if s["kind"] == k and s["fund"] == FUNDS.index(label)), None)
                if src:
                    for i in range(2):
                        cmp(b[k]["row"], i, b[k]["vals"][i], src["vals"][i] or 0, f"{label} {k}")
        if all(k in b for k in ("수입", "지출", "잔액")):
            for i in range(2):
                cmp(b["잔액"]["row"], i, b["잔액"]["vals"][i], (b["수입"]["vals"][i] or 0) - (b["지출"]["vals"][i] or 0), f"{label} 잔액=수입-지출")
    out("FAIL" if bad else "OK", f"합계 검산 {p['file']} / {p['name']}: {n}개 셀 중 {len([b for b in bad if not b.startswith('  ↳')])}개 불일치 (열: {p['hdr']})")
    for b in bad:
        print("       " + b)
    if bad:
        note(1, "A-15", "예결산안" if p["is_actual"] else "예산안", p["name"], f"소계·총계 수식 불일치 {len([b for b in bad if not b.startswith('  ↳')])}개 셀 ({p['file']})")


def check_form_cells(p):
    """검사1b: 재원(장)·분류(관) 칸 공란(A-62/B-37), 비율 서식, 결산 비고 필수(B-36)."""
    bad = []
    for it in p["items"]:
        if it["first"] and (it["fund_cell"] in (None, "") or it["cls_cell"] in (None, "")):
            bad.append(note(1, "A-62" if p.get("target") == "감사원" else "B-37", ("예결산안" if p["is_actual"] else "예산안") if p.get("target") == "감사원" else ("결산" if p["is_actual"] else "예산안"), f"{it['kind']} 코드 {it['code']} 행",
                            f"재원(장)/분류(관) 칸 비어 있음 ({p['name']}!{openpyxl.utils.get_column_letter(p['cc']-5)}{it['row']}:{openpyxl.utils.get_column_letter(p['cc']-4)}{it['row']})"))
        no_remark = not (isinstance(it["remark"], str) and it["remark"].strip())
        if p["is_actual"] and p.get("target") == "총학" and it["kind"] == "지출" and (it["vals"][1] or 0) and no_remark:
            bad.append(note(2, "B-36", "결산", f"코드 {it['code']}", f"지출 비고란 공란 (총학 결산 매뉴얼 2026-08-13 변경: 모든 지출 비고 필수) {cell(p, it['row'], 3)}"))
        if p["is_actual"] and p.get("target") == "감사원" and not it["code"].isdigit() and no_remark:
            bad.append(note(2, "A-16", "예결산안", f"코드 {it['code']}", f"회계실수/마이너스 함수 항목인데 비고 공란 → 사유·승인 기재 {cell(p, it['row'], 3)}"))
        if p["is_actual"] and p.get("target") == "총학" and isinstance(it["ratio"], str) and it["ratio"].strip() not in ("-", "-%", "") and not re.fullmatch(r"-?\d+\.\d{2}%", it["ratio"].strip()):
            bad.append(note(3, "B-11", "결산", f"코드 {it['code']}", f"비율 '{it['ratio']}' 가 소수점 두 자리 백분율 형식이 아님 {cell(p, it['row'], 2)}"))
    out("FAIL" if bad else "OK", f"{p['file']} / {p['name']} 서식 칸 검사: 문제 {len(bad)}건" + "".join("\n       " + b for b in bad[:30]) + ("\n       …" if len(bad) > 30 else ""))


def check_budget_vs_actual(buds, act):
    """검사2: 예산안 항목(당해 예산) vs 예결산안(예산/결산) 대응, 예산 없는 지출, 집행률 범위."""
    bitems = {}
    for p in buds:
        for it in p["items"]:
            bitems[it["code"]] = (p, it)
    aitems = {it["code"]: it for it in act["items"]}
    bad = []
    for c, (p, it) in bitems.items():
        if c not in aitems:
            bad.append(f"예산안 코드 {c} ({it['name']}) 이 예결산안에 없음 [A-14]")
        elif abs((it["vals"][1] or 0) - (aitems[c]["vals"][0] or 0)) > 0.5:
            bad.append(f"코드 {c} 예산 불일치: 예산안 {cell(p, it['row'], 1)}={it['vals'][1]} vs 예결산안 {cell(act, aitems[c]['row'], 0)}={aitems[c]['vals'][0]} [A-10][B-33]")
        elif it["name"] != aitems[c]["name"]:
            bad.append(f"코드 {c} 명칭 다름: '{it['name']}' vs '{aitems[c]['name']}' [B-71]")
    for c, it in aitems.items():
        if c not in bitems and c.isdigit():
            bad.append(f"예결산안 코드 {c} ({it['name']}) 이 예산안에 없음 [A-10]")
    out("FAIL" if bad else "OK", f"예산안↔예결산안 항목 대응: 예산 {len(bitems)}개, 결산 {len(aitems)}개, 불일치 {len(bad)}건" + "".join("\n       " + b for b in bad))
    over, nobud, under = [], [], []
    for it in act["items"]:
        if it["kind"] != "지출":
            continue
        b, a = it["vals"]
        if not it["code"].isdigit():  # 마이너스 함수: 예산 없음이 정상, 있으면 문제
            if b:
                nobud.append(note(2, "A-17", "예결산안", f"코드 {it['code']}", f"마이너스 함수 항목에 예산 {b:,.0f} 이 있음 → 예산 칸 '-' ({cell(act, it['row'], 0)})"))
            continue
        if not b and a:
            nobud.append(note(2, "B-41", "예결산안", f"코드 {it['code']}", f"예산 없는 지출 {a:,.0f} — 비고에 소명 필수 ({cell(act, it['row'], 1)})"))
        elif b and a and a / b > 1.5:
            over.append(note(2, "A-13", "예결산안", f"코드 {it['code']}", f"집행률 {a/b*100:.1f}% (예산 {b:,.0f} → 결산 {a:,.0f}) 150% 초과 → 비고 소명 필수 ({cell(act, it['row'], 1)})"))
        elif b and (a or 0) < b * 0.5:
            under.append(note(3, "B-39", "예결산안", f"코드 {it['code']}", f"집행률 {(a or 0)/b*100:.1f}% (50% 미만) → 비고 소명 ({cell(act, it['row'], 1)})"))
    out("FAIL" if nobud else "OK", f"예산 없는 지출 항목 {len(nobud)}건" + "".join("\n       " + x for x in nobud))
    out("FAIL" if over else "OK", f"집행률 150% 초과 지출 항목 {len(over)}건 (100~150% 는 정상)" + "".join("\n       " + x for x in over))
    out("OK", f"집행률 50% 미만 지출 항목 {len(under)}건 (소명 권고)" + "".join("\n       " + x for x in under))


def check_bank(bank, pdf_path, act):
    """검사3: 통장거래내역 시트 vs pdf (날짜, 방향, 금액) 다중집합 대조 + 잔액 정합."""
    txs, tot = parse_pdf(pdf_path)
    if not txs:
        return out("SKIP", "pdf 에서 거래 행을 파싱하지 못함")
    carry = [it["code"] for it in act["items"] if "이월금" in it["name"]] if act else []
    key = lambda d, inc, exp: (d, "입금", inc) if inc else (d, "출금", exp)
    xk = Counter(key(r["date"], r["inc"], r["exp"]) for r in bank if r["code"] not in carry)
    pk = Counter(key(t["date"], t["inc"], t["exp"]) for t in txs)
    matched = sum((xk & pk).values())
    only_x, only_p = xk - pk, pk - xk
    out("OK" if not only_x and not only_p else "FAIL",
        f"통장시트 {sum(xk.values())}건(이월 {len(bank)-sum(xk.values())}건 제외) vs pdf {len(txs)}건: 매칭 {matched}건 ({matched/len(txs)*100:.1f}%), 시트만 {sum(only_x.values())}건, pdf만 {sum(only_p.values())}건 [A-21]")
    for k, n in sorted(only_x.items()):
        rows = [f"{r['row']}행 {r['desc']}" for r in bank if key(r["date"], r["inc"], r["exp"]) == k][:n]
        print(f"       시트만: {k[0]} {k[1]} {k[2]:,.0f} x{n} ← {rows}")
        note(1, "A-21", "통장거래내역", f"{rows[0].split('행')[0]}행" if rows else "", f"거래명세조회서에 없는 거래 {k[0]} {k[1]} {k[2]:,.0f}")
    for k, n in sorted(only_p.items()):
        descs = [t["desc"] for t in txs if key(t["date"], t["inc"], t["exp"]) == k][:n]
        print(f"       pdf만 : {k[0]} {k[1]} {k[2]:,.0f} x{n} ← {descs}")
        note(1, "A-21", "통장거래내역", "", f"거래명세조회서에만 있는 거래 {k[0]} {k[1]} {k[2]:,.0f} {descs} — 시트에 추가")
    p_open = txs[0]["bal"] - txs[0]["inc"] + txs[0]["exp"]
    x_open = sum(r["inc"] for r in bank if r["code"] in carry)
    x_close = bank[-1]["bal"]
    out("OK" if abs(p_open - x_open) < 0.5 else "FAIL", f"기초잔액: pdf 역산 {p_open:,} vs 시트 이월금 행 합 {x_open:,.0f} (코드 {carry}) [A-23]")
    out("OK" if abs(txs[-1]["bal"] - (x_close or 0)) < 0.5 else "FAIL", f"기말잔액: pdf {txs[-1]['bal']:,} vs 시트 마지막 잔액 {x_close:,.0f} ({bank[-1]['row']}행) [A-20]")
    xi, xe = sum(r["inc"] for r in bank if r["code"] not in carry), sum(r["exp"] for r in bank)
    pi, pe = sum(t["inc"] for t in txs), sum(t["exp"] for t in txs)
    out("OK" if xi == pi and xe == pe else "FAIL", f"pdf 거래행 합 입금 {pi:,}/출금 {pe:,} vs 시트(이월 제외) 입금 {xi:,.0f}/출금 {xe:,.0f}")
    if tot and (tot["inc"] != pi or tot["exp"] != pe):
        print(f"       참고: 은행 명시 총입금 {tot['inc']:,}/총출금 {tot['exp']:,} 는 거래행 합과 {pi-tot['inc']:,}/{pe-tot['exp']:,} 차이 (취소 거래 제외 등)")
    bad = [f"{r['row']}행 잔액={r['bal']} 재계산={prev+r['inc']-r['exp']}" for prev, r in zip([0] + [r["bal"] or 0 for r in bank], bank) if abs((r["bal"] or 0) - (prev + r["inc"] - r["exp"])) > 0.5]
    out("FAIL" if bad else "OK", f"시트 잔액 누계 재계산 불일치 {len(bad)}건 [A-20]" + "".join("\n       " + b for b in bad[:20]))
    nocode = [f"{r['row']}행 {r['date']} {r['desc']} {'출금 ' + format(r['exp'], ',.0f') if r['exp'] else '입금 ' + format(r['inc'], ',.0f')}" for r in bank if not r["code"]]
    out("FAIL" if nocode else "OK", f"코드 없는 통장 행 {len(nocode)}건 [A-19]" + "".join("\n       " + b for b in nocode[:20]))


def check_evidence(inv, act, bank):
    """검사4: 코드별 증빙 docx 존재·금액합, 자료 블록별 요약·체크박스·첨부·통장 전수 대조."""
    ev = defaultdict(list)
    for e in inv["evidence"]:
        ev[e["code"]].append(e)
    codes = {it["code"]: it for it in act["items"] if it["kind"] == "지출"} if act else {}
    bad = []
    for c, it in codes.items():
        a = it["vals"][1] or 0
        if c not in ev and a:
            bad.append(note(1, "A-25", c, "", f"지출내역증빙자료 docx 없음 (결산 {a:,.0f}, {cell(act, it['row'], 1)})"))
    for c in ev:
        if codes and c not in codes:
            bad.append(note(2, "A-25", c, "", f"예결산안 지출 항목에 없는 코드의 docx: {[e['file'] for e in ev[c]]}"))
    out("FAIL" if bad else "OK", f"증빙 docx {len(inv['evidence'])}개 vs 결산 지출 코드 {len(codes)}개: 문제 {len(bad)}건" + "".join("\n       " + b for b in bad))
    # 블록 단위
    bad, total = [], 0
    for c, es in sorted(ev.items()):
        blocks = []
        if any(e.get("notext") for e in es):
            bad.append(note(3, "A-05", c, "", f"{es[0]['file']}: 텍스트 없는 이미지 pdf(다른 프로그램으로 인쇄됨) — 기계 대조 불가, 페이지가 세로로 뒤집혔을 수 있음 → 문제는 아니나 다른 코드처럼 Word/브라우저에서 pdf 저장하면 좋음"))
            continue
        for e in es:
            try:
                blocks += docx_blocks(e["path"])
            except Exception as ex:
                bad.append(note(1, "A-05", c, "", f"docx 파싱 실패 {e['file']}: {ex}"))
        total += len(blocks)
        rows = [r for r in (bank or []) if r["code"] == c and r["exp"]]
        used = set()
        amt_sum = sum(b["amt"] or 0 for b in blocks)
        if c in codes and blocks and abs(amt_sum - (codes[c]["vals"][1] or 0)) > 0.5:
            bad.append(note(1, "A-26", c, "", f"docx 거래금액 합 {amt_sum:,.0f} ({len(blocks)}블록) ≠ 결산 {codes[c]['vals'][1] or 0:,.0f} ({cell(act, codes[c]['row'], 1)})"))
        for b in blocks:
            tag = f"자료{b['n']}"
            if b["date"] is None:
                bad.append(note(1, "A-26", c, tag, "사업일 없음/파싱 실패"))
            elif b["date"] == "INVALID":
                bad.append(note(1, "A-26", c, tag, "존재하지 않는 날짜"))
            elif not b["wd"]:
                bad.append(note(3, "A-54", c, tag, f"요일 미표기 → ({b['real_wd']}) 로 기재"))
            elif b["wd"] != b["real_wd"]:
                bad.append(note(3, "A-54", c, tag, f"요일 오기 ({b['wd']}) → 실제 ({b['real_wd']})"))
            if b["form"] not in FORMS:
                bad.append(note(2, "A-55", c, tag, f"거래형태 '{b['form']}' 은 선택지(공금카드결제/계좌이체/개인카드/사비집행/기타) 밖"))
            if b["images"] == 0:
                bad.append(note(1, "A-27", c, tag, "첨부 이미지 0장 — 영수증·전표 미첨부"))
            if b["checks"] is None:
                bad.append(note(1, "A-27", c, tag, "'개별 증빙 자료 여부' 표 없음"))
            elif not b["checks"]:
                bad.append(note(1, "A-56", c, tag, "증빙 체크박스 전부 미표시 → 실제 첨부한 것에 ☑"))
            elif b["form"] == "공금카드결제" and not any("카드매출전표" in x or "출금명세서" in x for x in b["checks"]):
                bad.append(note(2, "A-57", c, tag, "공금카드결제인데 카드매출전표·출금명세서 둘 다 미체크(미첨부 의심)"))
            elif b["form"] == "사비집행" and not any("이체명세서" in x for x in b["checks"]):
                bad.append(note(2, "A-56", c, tag, "사비집행인데 이체명세서 미체크"))
            if re.search(r"택시|버스|교통|주유|톨게이트|KTX|SRT|기차", b["purpose"]) and b["transit"] != "예":
                bad.append(note(2, "A-60", c, tag, "교통비로 보이는데 교통비 해당 '아니요' → 교통비 요약란 작성"))
            hit = next((r for r in rows if r["row"] not in used and b["amt"] is not None and abs(r["exp"] - b["amt"]) < 0.5), None)
            if hit:
                used.add(hit["row"])
                if hit["bizdate"] and b["date"] and hit["bizdate"] != b["date"]:
                    bad.append(note(2, "A-26", c, tag, f"사업일 {b['date']} ≠ 통장 {hit['row']}행 사업일 {hit['bizdate']}"))
                if re.search(r"환급|이체|사비|개인", str(hit["desc"] or "")) and b["form"] != "사비집행":
                    bad.append(note(2, "A-55", c, tag, f"통장 {hit['row']}행 '{hit['desc']}' 는 환급/이체 성격인데 거래형태 '{b['form']}' → 사비집행"))
                if hit.get("receipt") == "X" and c.isdigit():
                    if b["checks"] and any("영수증" in x and "현금영수증" not in x for x in b["checks"]):
                        bad.append(note(3, "A-22", c, tag, f"통장 {hit['row']}행 영수증 X 인데 블록은 영수증 ☑ → 통장 O 로 (실제 영수증이 붙어 있을 때만)"))
                    elif re.search(r"영수증.{0,12}(미발급|발급.{0,6}(안|않|불가)|없)", b["purpose"]):  # 매장 미발급을 적어 둔 건 — 감점은 남을 수 있으나 할 일은 없음
                        pass
                    else:
                        bad.append(note(2, "A-22", c, tag, f"통장 {hit['row']}행 영수증 X — 구매 영수증 없음(2025 하반기 C1 실제 감점 사례). 매장이 안 준 건이면 목적란에 '영수증 미발급' 사유를 적을 것"))
                bf = {"공금카드": "공금카드결제", "현금결제": "현금거래", "현금": "현금거래", "개인카드": "사비집행"}.get(str(hit["form"] or "").strip(), str(hit["form"] or "").strip())
                if bf and bf != b["form"]:
                    bad.append(note(2, "A-55", c, tag, f"통장 {hit['row']}행 거래형태 '{hit['form']}' ≠ 블록 거래형태 '{b['form']}' → 둘을 같게 (개인이 먼저 결제하고 환급받았으면 둘 다 사비집행)"))
            elif rows or bank:
                bad.append(note(1, "A-25", c, tag, f"금액 {b['amt']:,.0f} 인 통장 {c} 출금 행 없음 — 공금 지출이 아니면 삭제, 맞으면 통장·결산 누락" if b["amt"] is not None else "거래금액 칸 공란"))
        for r in rows:
            if r["row"] not in used:
                bad.append(note(1, "A-25", c, "", f"통장 {r['row']}행 {r['date']} '{r['desc']}' {r['exp']:,.0f} 에 대응하는 자료 블록 없음 → 블록 추가"))
    out("FAIL" if bad else "OK", f"자료 블록 {total}개 검사: 문제 {len(bad)}건" + "".join("\n       " + b for b in bad))
    priv = [(c, b) for c, es in sorted(ev.items()) for e in es if not e.get("notext") for b in docx_blocks(e["path"]) if b["form"] == "사비집행"]
    if priv:
        lst = ", ".join(f"{c} 자료{b['n']}({(b['date'] or '')[4:6]}/{(b['date'] or '')[6:8]} {b['amt'] or 0:,.0f})" for c, b in priv)
        note(3, "A-50", "사비집행", "", f"사비집행 {len(priv)}건 — 사유서를 사업일 72시간 내 감사원 구글폼으로 냈는지 확인 (패키지로는 확인 불가): {lst}")
        print(f"       참고: 사비집행 {len(priv)}건 사유서 제출 여부 확인 필요 [A-50]")


def check_receipt_marks(bank, inv):
    """검사5: 통장 영수증 O/X 표기 vs 영수증 파일(파일명 날짜·금액) 존재, 이체확인증 금액 대조, 파일 인벤토리."""
    files = inv["receipt_file"] + inv["receipt_img"]
    ext = Counter(os.path.splitext(f)[1].upper() for f in files)
    sub = Counter(NFC(os.path.basename(os.path.dirname(f))) for f in files)
    slips = [f for f in files if re.search(r"매출전표|거래명세표|승인전표", NFC(os.path.basename(f)))]
    out("OK", f"영수증 파일 {len(files)}개: 확장자 {dict(ext)} / 폴더별 {dict(sub)} / 전표성 파일 {len(slips)}개")
    if ext.get(".HEIC"):
        print(f"       경고: HEIC {ext['.HEIC']}개 — 감사원 열람용 JPG/PDF 변환 권장 [A-05]")
    bad, n = [], 0
    for f in files:
        m = re.search(r"^(?!IMG)\S+?_(\d{3,})(?:_|$)", NFC(os.path.splitext(os.path.basename(f))[0]))
        if not m:
            continue
        n += 1
        amt = int(m[1])
        if not any(r["exp"] == amt or r["inc"] == amt for r in bank or []):
            bad.append(note(2, "A-38", "영수증", os.path.basename(f), f"파일명 금액 {amt:,} 이 통장시트에 없음"))
    out("FAIL" if bad else "OK", f"파일명 금액 이체확인증 {n}개 중 통장시트 미대응 {len(bad)}개" + "".join("\n       " + b for b in bad))
    if not bank or not any(r["receipt"] for r in bank):
        return out("SKIP", "통장시트에 영수증 O/X 열이 없어 표기 대조 생략")
    names = [NFC(os.path.basename(f)) for f in files]
    bad = []
    for r in bank:
        if not r["exp"] or not r["code"]:
            continue
        mmdd = r["date"][4:8]
        cand = [f for f in names if (mmdd in f or format(int(r["exp"]), ",") in f or str(int(r["exp"])) in f) and not re.search(r"이체확인|송금|입금확인", f)]  # 이체확인증은 영수증 아님
        if r["receipt"] == "X" and cand:
            bad.append(note(3, "A-22", r["code"], f"통장 {r['row']}행", f"영수증 표기 X 인데 파일 후보 있음 {cand[:2]} → O 로 수정"))
        if r["receipt"] not in ("O", "X", None):
            bad.append(note(3, "A-22", r["code"], f"통장 {r['row']}행", f"영수증 표기 '{r['receipt']}' 는 O/X 가 아님"))
    out("FAIL" if bad else "OK", f"통장 영수증 O/X 표기 대조: 문제 {len(bad)}건" + "".join("\n       " + b for b in bad))


def check_receipt_conf(inv):
    """검사6: 상품수령확인서 — 수령인 서명 공란, 동일인 중복."""
    if not inv["receipt_conf"]:
        return out("SKIP", "상품수령확인서 docx 없음 (상품비 지출이 없으면 정상)")
    bad = []
    for rc in inv["receipt_conf"]:
        if rc.get("notext"):
            bad.append(note(3, "A-05", rc["code"], "상품수령확인서", f"{rc['file']}: 텍스트 없는 이미지 pdf — 수령인·학번 기계 검사 불가(수동 확인) → Word/브라우저에서 pdf 저장하면 좋음"))
            continue
        if rc["path"].lower().endswith(".pdf"):  # 서명은 이미지 → 이름 중복만 검사, 서명은 수동
            txt = "\n".join(pdf_pages(rc["path"])).replace("\u200b", "")
            rows_ = re.findall(r"^([가-힣]{2,4})\s+\S+\s+(\d{7,9})\s+(\S+)", txt, re.M)
            names = [r_[0] for r_ in rows_]
            print(f"       {rc['file']}: 수령인 {len(names)}명 — 서명은 pdf 이미지라 수동 확인 [A-31]")
            for nm, sid, dt in rows_:
                if len(sid) != 8:
                    bad.append(note(3, "A-31", rc["code"], "상품수령확인서", f"{nm} 학번 '{sid}' {len(sid)}자리 → 8자리"))
                if not re.fullmatch(r"\d{4}\.\d{2}\.\d{2}\.", dt):
                    bad.append(note(3, "A-31", rc["code"], "상품수령확인서", f"{nm} 수령일자 '{dt}' → YYYY.MM.DD. 형식"))
            dup = [k for k, v in Counter(names).items() if v > 1]
            sec = txt.split("수령인 목록")[-1]
            remark = [l for l in sec.splitlines() if l.strip() and not re.match(r"^[가-힣]{2,4}\s+\S+\s+\d{7,8}\s", l) and not re.search(r"성\s*명|귀하|KAIST|BAI", l)]
            if dup and not remark:  # 비고(표 밖 줄)에 사유가 있으면 정상
                bad.append(note(2, "A-31", rc["code"], "상품수령확인서", f"동일인 중복 {dup} → 실제 수령인 명단으로, 사실이면 비고에 사유"))
            if re.search(r"양식", rc["file"]):
                bad.append(note(2, "A-63", rc["code"], "상품수령확인서", f"양식 파일 '{rc['file']}' 은 제출 zip 에서 제외"))
            continue
        d = docx.Document(rc["path"])
        for t in d.tables:
            hdr = [re.sub(r"\s+", "", c.text) for c in t.rows[0].cells]
            if not any("서명" in h for h in hdr) or not any("성명" in h or "이름" in h for h in hdr):
                continue
            ci = next(i for i, h in enumerate(hdr) if "성명" in h or "이름" in h)
            cs = next(i for i, h in enumerate(hdr) if "서명" in h)
            names = [row.cells[ci].text.strip() for row in t.rows[1:] if row.cells[ci].text.strip()]
            blank = [row.cells[ci].text.strip() for row in t.rows[1:] if row.cells[ci].text.strip() and not row.cells[cs].text.strip()]
            if blank:
                bad.append(note(1, "A-31", rc["code"], "상품수령확인서", f"수령인 서명 공란 {len(blank)}/{len(names)}명 → 자필 서명 후 pdf"))
            dup = [k for k, v in Counter(names).items() if v > 1]
            rk = next((i for i, h in enumerate(hdr) if "비고" in h), None)
            remark = rk is not None and any(row.cells[ci].text.strip() in dup and row.cells[rk].text.strip() for row in t.rows[1:])
            if dup and not remark:
                bad.append(note(2, "A-31", rc["code"], "상품수령확인서", f"동일인 중복 {dup} → 실제 수령인 명단으로, 사실이면 비고에 사유"))
        txt = docx_text(rc["path"])
        if re.search(r"양식", rc["file"]):
            bad.append(note(2, "A-63", rc["code"], "상품수령확인서", f"양식 파일 '{rc['file']}' 은 제출 zip 에서 제외"))
    out("FAIL" if bad else "OK", f"상품수령확인서 {len(inv['receipt_conf'])}개: 문제 {len(bad)}건" + "".join("\n       " + b for b in bad))


def check_checklist(inv):
    """검사7: Check List 표에서 제출여부 비어 있는 항목."""
    if not inv["checklist"]:
        return out("SKIP", "체크리스트 없음")
    path = inv["checklist"][0]["path"]
    if path.lower().endswith(".pdf"):
        rows = [m for l in "\n".join(pdf_pages(path)).replace("\u200b", "").splitlines() if (m := re.match(r"\s*\d{1,2}\s+(\S.*?)\s*([Vv✓√])?\s*$", l))]  # 순번 1~2자리 (제목의 2026 제외)
        missing = [m[1] for m in rows if not m[2] and not m[1].startswith("기타")]
        if missing:
            note(1, "A-03", "체크리스트", "", f"미체크 {len(missing)}건: {missing} → 전부 V 후 pdf 변환")
        return out("FAIL" if missing else "OK", f"체크리스트(pdf) {len(rows)}행 중 미체크 {len(missing)}건: {missing}")
    tbl = docx.Document(path).tables[0]
    hdr = [c.text.strip() for c in tbl.rows[0].cells]
    try:
        ci, cj = next(i for i, h in enumerate(hdr) if "제출서류" in h), next(i for i, h in enumerate(hdr) if "제출여부" in h)
    except StopIteration:
        return out("SKIP", f"체크리스트 표 헤더 인식 실패: {hdr}")
    missing = [row.cells[ci].text.strip() for row in tbl.rows[1:] if row.cells[ci].text.strip() and not row.cells[cj].text.strip() and not row.cells[ci].text.strip().startswith("기타")]
    if missing:
        note(1, "A-03", "체크리스트", "", f"미체크 {len(missing)}건: {missing} → 전부 V 후 pdf 변환")
    out("FAIL" if missing else "OK", f"체크리스트 미체크 항목 {len(missing)}건: {missing}")


def check_package(inv, roots):
    """검사8: 제출 패키지 — 6종 파일 존재(zip/pdf 여부), zip 내부 잡파일, docx 미변환."""
    tops = inv["all_names"]  # 어느 깊이에 있든 파일명으로 판단 (웹 업로드는 /work 아래 한 단계 더 들어감)
    want = [("1_", ".xlsx", "예산안"), ("2_", ".xlsx", "회계감사자료"), ("3_", ".zip", "지출내역증빙자료"), ("4_", ".pdf", "거래명세조회서"), ("5_", ".zip", "상품수령확인서"), ("6_", ".pdf", "Check List")]
    miss = [f"{p}…{lab}{ext}" for p, ext, lab in want if not any(t.startswith(p) and t.lower().endswith(ext) for t in tops)]
    if miss:
        note(1, "A-01", "제출 패키지", "", f"최종 제출 형식 파일 없음: {miss} (제출 직전 기준. 5_ 는 상품비 지출 없으면 비고 사유)")
    out("FAIL" if miss else "OK", f"제출 6종 파일명·형식: 없음 {len(miss)}건 {miss} [A-01][A-02]")
    bad = []
    for z in inv["zips"]:
        junk = [n for n in z["names"] if "__MACOSX" in n or n.split("/")[-1].startswith(".")]
        dx = [n for n in z["names"] if n.lower().endswith((".docx", ".hwp"))]
        if any(n.lower().endswith(".xlsx") for n in z["names"]):  # 6종 전체 묶음 zip 은 xlsx 가 정상
            dx = []
        if junk:
            bad.append(note(2, "A-28", "제출 패키지", z["file"], f"zip 안 잡파일 {len(junk)}개 (__MACOSX/._*) → 제거"))
        if dx:
            bad.append(note(1, "A-25", "제출 패키지", z["file"], f"zip 안에 pdf 아닌 문서 {dx[:3]} → pdf 로 변환"))
    if inv["zips"]:
        out("FAIL" if bad else "OK", f"zip {len(inv['zips'])}개 내부 검사: 문제 {len(bad)}건" + "".join("\n       " + b for b in bad))


def ver_no(name):
    m = re.search(r"-(\d{3})\)", name)
    return int(m[1]) if m else -1


def check_next_budget(inv, act):
    """검사9: 차기(하반기) 예산안 — 합계, 버전 diff, 산출근거 재계산, 사업계획서 대응, 이월금 정합."""
    nb = inv["next_budget"]
    if not nb:
        return out("SKIP", "차기(하반기) 예산안 없음")
    nb = sorted(nb, key=lambda p: ver_no(p["file"]))
    main = nb[-1]
    check_sums(main)
    check_form_cells(main)
    vers = {ver_no(p["file"]) or i: {it["code"]: it for it in p["items"]} for i, p in enumerate(nb)}
    if len(vers) > 1:
        codes = sorted({c for v in vers.values() for c in v}, key=lambda c: (len(c), c))
        diff = []
        for c in codes:
            vals = [vers[v][c]["vals"][1] if c in vers[v] else None for v in sorted(vers)]
            if len(set(vals)) > 1:
                name = next(vers[v][c]["name"] for v in sorted(vers) if c in vers[v])
                diff.append(f"{c:<5} {name[:22]:<22} " + " | ".join(f"{v:>12,.0f}" if v is not None else f"{'(없음)':>12}" for v in vals))
        print(f"[OK] 차기 예산안 버전 diff (버전 {sorted(vers)}): 변경 {len(diff)}건" + "".join("\n       " + d for d in diff))
    # 산출근거 재계산
    bad, n = [], 0
    for it in main["items"]:
        if it["kind"] != "지출" or not isinstance(it["basis"], str):
            continue
        prods = re.findall(r"([\d,]+)\s*원?\s*[x×X\*]\s*([\d,]+)\s*(?:[가-힣]*\s*)?(?:[x×X\*]\s*([\d,]+))?", it["basis"])
        if not prods:
            if it["vals"][1] and not re.search(r"전년도|참조|동일|결산 금액", it["basis"]):
                bad.append(note(3, "B-22", "차기 예산안", f"코드 {it['code']}", f"산출근거에 단가×수량 식이 없음: '{it['basis'][:40]}'"))
            continue
        n += 1
        tot = sum(int(a.replace(",", "")) * int(b.replace(",", "")) * (int(c.replace(",", "")) if c else 1) for a, b, c in prods)
        if abs(tot - (it["vals"][1] or 0)) > 0.5:
            bad.append(note(3, "B-22", "차기 예산안", f"코드 {it['code']}", f"산출근거의 단가×수량 합 {tot:,} ≠ 예산 {it['vals'][1] or 0:,.0f} — 근거에 모든 품목을 식으로 ({cell(main, it['row'], 1)}) 근거: '{it['basis'][:60]}'"))
        if re.search(r"전년도 결산과 동일|전년도와 동일", it["basis"]) and act:
            pass
    for it in main["items"]:
        if it["kind"] == "수입" and isinstance(it["basis"], str) and re.search(r"전년도 결산과 동일|동일하게", it["basis"]) and it["vals"][0] is not None and it["vals"][1] is not None and abs(it["vals"][0] - it["vals"][1]) > 0.5:
            bad.append(note(2, "B-22", "차기 예산안", f"코드 {it['code']}", f"근거는 '전년도와 동일' 인데 금액 {it['vals'][1]:,.0f} ≠ 전년도 {it['vals'][0]:,.0f} → 근거 문구 수정 ({cell(main, it['row'], 1)})"))
    out("FAIL" if bad else "OK", f"차기 예산안 산출근거 재계산 {n}건 중 문제 {len(bad)}건" + "".join("\n       " + b for b in bad))
    # 사업계획서
    if inv["plan"]:
        plan = sorted(inv["plan"], key=lambda p: ver_no(p["file"]))[-1]
        txt = doc_text(plan["path"])
        names = sorted({it["name"].split("/")[0] for it in main["items"] if it["kind"] == "지출"})
        miss = [x for x in names if x not in txt]
        if miss:
            note(1, "B-71", "사업계획서", plan["file"], f"예산안 사업명이 계획서에 없음: {miss}")
        out("FAIL" if miss else "OK", f"사업계획서 {plan['file']} 에 없는 예산안 사업명 {len(miss)}건: {miss} [B-24][B-71]")
    else:
        out("SKIP", "사업계획서 docx 없음 → 사업명 대응 생략")
    # 이월금
    if act:
        for it in main["items"]:
            if "이월금" in it["name"]:
                fund = FUNDS[it["fund"]] if it["fund"] < 3 else "?"
                b = act["blocks"].get(fund, {}).get("잔액")
                if b:
                    ok = abs((b["vals"][1] or 0) - (it["vals"][1] or 0)) < 0.5
                    if not ok:
                        note(1, "B-16", "차기 예산안", f"코드 {it['code']}", f"{fund} 이월금 {it['vals'][1]:,.0f} ≠ 직전 결산 잔액 {b['vals'][1]:,.0f}")
                    out("OK" if ok else "FAIL", f"{fund} 이월금: 차기 {cell(main, it['row'], 1)}={it['vals'][1]:,.0f} vs 결산 잔액 {cell(act, b['row'], 1)}={b['vals'][1]:,.0f} [B-16][B-73]")


def check_submit_info(p):
    """[총학] 제출 정보(기구명·반기·기구장·제출연월일)·파일명 문서번호 형식 (B-03/B-04/B-07)."""
    ws = openpyxl.load_workbook(p["path"], data_only=True)[p["name"]]
    vals = {}
    for r in range(1, 9):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str):
                key = v.replace(" ", "")
                if key in ("기구명", "반기", "기구장", "제출연월일"):
                    nxt = next((ws.cell(r, cc).value for cc in range(c + 1, c + 5) if ws.cell(r, cc).value not in (None, "")), None)
                    vals[key] = nxt
    bad = []
    for k in ("기구명", "반기", "기구장", "제출연월일"):
        if vals.get(k) in (None, ""):
            bad.append(note(1, "B-07", "결산" if p["is_actual"] else "예산안", "제출 정보", f"'{k}' 칸 공란"))
    if vals.get("기구장") and not re.search(r"(학생회장|부학생회장|회장)\s*\S+", str(vals["기구장"])):
        bad.append(note(3, "B-07", "결산" if p["is_actual"] else "예산안", "제출 정보", f"기구장 '{vals['기구장']}' → '소속기구+직책+이름' 형식"))
    if vals.get("제출연월일") and isinstance(vals["제출연월일"], str) and not re.fullmatch(r"20\d\d\. \d{1,2}\. \d{1,2}\.", vals["제출연월일"].strip()):
        bad.append(note(3, "B-02", "결산" if p["is_actual"] else "예산안", "제출 정보", f"제출연월일 '{vals['제출연월일']}' → '20YY. M. D.' 형식(한 칸 띄움)"))
    m = DOCNO.search(p["file"])
    if not m:
        bad.append(note(3, "B-04", "결산" if p["is_actual"] else "예산안", "파일명", f"'{p['file']}' 에 문서번호 (서식명-기구명-연도-번호) 없음"))
    elif not re.match(r"^20\d\d년도 (상|하)반기 ", p["file"]):
        bad.append(note(3, "B-04", "결산" if p["is_actual"] else "예산안", "파일명", f"'{p['file']}' → '20YY년도 상/하반기 서식명 (문서번호)' 형식 (기구명 접두 없이)"))
    must = bool(bad) and any(f["sev"] == 1 for f in FINDINGS[-len(bad):])
    out("FAIL" if must else "OK", f"{p['file']} 제출 정보·파일명: 문제 {len(bad)}건" + "".join("\n       " + b for b in bad))


def plan_amounts(path, label):
    """사업계획서/사업보고서 docx → [(사업명, 금액합)] : 개요표의 사업명 순서와 '4) 사업 예산/결산' 줄을 순서대로 짝짓는다."""
    lines = doc_text(path).splitlines()
    names, amts = [], []
    in_tbl = False
    for ln in lines:
        cells = [c.strip() for c in ln.split(" | ")]
        if len(cells) >= 2 and cells[0] == "사업번호" and cells[1] == "사업명":
            in_tbl = True; continue
        if in_tbl:
            if len(cells) >= 2 and re.fullmatch(r"\d+", cells[0]):
                names.append(cells[1])
            elif not ln.strip() or len(cells) < 2:
                in_tbl = False
        if re.match(r"4\)\s*사업 (예산|결산)", ln):
            amts.append(sum(int(x.replace(",", "")) for x in re.findall(r"₩\s*([\d,]+)", ln)))
    return names, amts


def check_plan_vs_budget(plan, budget, kind):
    """[총학] 사업계획서 사업 예산 = 예산안 사업별 세부항목 합 (B-48) / 사업보고서 사업 결산 = 결산 합 (B-57), 사업명·순서 (B-47/B-56)."""
    names, amts = plan_amounts(plan["path"], kind)
    if not names:
        return out("SKIP", f"{plan['file']}: 사업 개요표를 찾지 못함")
    by = defaultdict(float)
    order = []
    for it in budget["items"]:
        if it["kind"] == "지출":
            n = it["name"].split("/")[0]
            if n not in by: order.append(n)
            by[n] += (it["vals"][1] or 0)
    bad = []
    rule_name, rule_amt = ("B-47", "B-48") if kind == "예산" else ("B-56", "B-57")
    doc = "사업계획서" if kind == "예산" else "사업보고서"
    for n in order:
        if n not in names and by[n]:
            bad.append(note(1, rule_name, doc, plan["file"], f"{'예산안' if kind == '예산' else '결산'} 사업명 '{n}' 이 {doc} 개요표에 없음"))
    for n in names:
        if n not in by:
            bad.append(note(2, rule_name, doc, plan["file"], f"{doc} 사업 '{n}' 이 {'예산안' if kind == '예산' else '결산'} 지출 사업명에 없음 (무예산 사업이면 맨 뒤에·표기)"))
    common = [n for n in order if n in names]
    if common and [n for n in names if n in by] != common:
        bad.append(note(3, rule_name, doc, plan["file"], f"사업 순서가 {'예산안' if kind == '예산' else '결산'} 순서와 다름: {doc} {names} vs {order}"))
    if len(amts) == len(names):
        for n, a in zip(names, amts):
            if n in by and abs(by[n] - a) > 0.5:
                bad.append(note(1, rule_amt, doc, f"사업 '{n}'", f"'4) 사업 {kind}' ₩{a:,.0f} ≠ {'예산안' if kind == '예산' else '결산'} 세부항목 합 ₩{by[n]:,.0f}"))
    else:
        bad.append(note(3, rule_amt, doc, plan["file"], f"사업 {len(names)}개인데 '4) 사업 {kind}' 줄 {len(amts)}개 → 금액 대조 불가, 수동 확인"))
    out("FAIL" if bad else "OK", f"{doc} {plan['file']} ↔ {'예산안' if kind == '예산' else '결산'} {budget['file']}: 사업 {len(names)}개, 문제 {len(bad)}건" + "".join("\n       " + b for b in bad))


def check_cross_actuals(a, b):
    """[교차] 감사원 예결산안 vs 총학 결산 — 같은 양식·같은 수치여야 함 (B-70)."""
    bad = []

    def label(key):
        kind, fund, code = key
        fund_name = FUNDS[fund] if isinstance(fund, int) and 0 <= fund < len(FUNDS) else str(fund)
        return f"{kind} / {fund_name} / 코드 {code}"

    def index(p, source):
        grouped = defaultdict(list)
        for it in p["items"]:
            grouped[(it["kind"], it["fund"], it["code"])].append(it)
        for key, items in grouped.items():
            if len(items) > 1:
                rows = ", ".join(str(it["row"]) for it in items)
                bad.append(note(1, "B-70", "교차", label(key), f"{source} {p['file']} / {p['name']} 동일 항목 중복 ({rows}행) — 금액 대조 불가, 항목 구분 확인"))
        return grouped

    ai, bi = index(a, "감사원본"), index(b, "총학본")
    for c in sorted(set(ai) | set(bi), key=lambda key: (str(key[0]), str(key[1]), len(key[2]), key[2])):
        if c not in ai or c not in bi:
            bad.append(note(1, "B-70", "교차", label(c), f"{'감사원본에만' if c in ai else '총학본에만'} 있음"))
            continue
        if len(ai[c]) != 1 or len(bi[c]) != 1:
            continue
        ait, bit = ai[c][0], bi[c][0]
        for i, lab in ((0, "예산"), (1, "결산")):
            if abs((ait["vals"][i] or 0) - (bit["vals"][i] or 0)) > 0.5:
                bad.append(note(1, "B-70", "교차", label(c), f"{lab} 불일치: 감사원 {cell(a, ait['row'], i)}={ait['vals'][i]} vs 총학 {cell(b, bit['row'], i)}={bit['vals'][i]}"))
        if ait["name"] != bit["name"]:
            bad.append(note(2, "B-70", "교차", label(c), f"항목명 다름: 감사원 '{ait['name']}' vs 총학 '{bit['name']}'"))
    out("FAIL" if bad else "OK", f"감사원 예결산안({a['file']}) vs 총학 결산({b['file']}) 항목 {len(set(ai)|set(bi))}개: 불일치 {len(bad)}건 [B-70]" + "".join("\n       " + x for x in bad))


def check_summary(act, bank):
    """검사10: 결산 총계 요약 + 기초+수입-지출=기말 정합."""
    b = act["blocks"].get("총계")
    if not b or not all(k in b for k in ("수입", "지출", "잔액")):
        return out("SKIP", "예결산안 총계 블록 없음")
    inc, exp, bal = (b[k]["vals"][1] or 0 for k in ("수입", "지출", "잔액"))
    opening = sum(it["vals"][1] or 0 for it in act["items"] if "이월금" in it["name"])
    print(f"[OK] 결산 요약: 총수입 {inc:,.0f} ({cell(act, b['수입']['row'], 1)}, 이월 {opening:,.0f} 포함) / 총지출 {exp:,.0f} ({cell(act, b['지출']['row'], 1)}) / 기말잔액 {bal:,.0f} ({cell(act, b['잔액']['row'], 1)})")
    calc = inc - exp
    out("OK" if abs(calc - bal) < 0.5 else "FAIL", f"정합식 수입 {inc:,.0f} - 지출 {exp:,.0f} = {calc:,.0f} vs 기말 {bal:,.0f} [B-43]")
    if bank and bank[-1]["bal"] is not None:
        out("OK" if abs(bank[-1]["bal"] - bal) < 0.5 else "FAIL", f"기말잔액 vs 통장시트 마지막 잔액 {bank[-1]['bal']:,.0f} ({bank[-1]['row']}행) [A-20]")


# ---------------------------------------------------------------- 실행·출력
def run(title, fn, *a):
    global TARGET, CHECK_COUNT
    CHECK_COUNT += 1
    TARGET = "감사원" if title.startswith("[감사원]") else "총학" if title.startswith("[총학]") else "교차" if title.startswith("[교차]") else "공통"
    print(f"\n=== {title} ===")
    try:
        return fn(*a)
    except Exception as e:
        out("ERROR", f"{title}: 예외 {type(e).__name__}: {e} @ {traceback.extract_tb(e.__traceback__)[-1].lineno}행")


def print_findings():
    """제출처별 → 코드별·자료별 수정 목록 + 심각도 요약 (회장 지적 예시 형식)."""
    order = lambda c: (0 if c in ("제출 패키지", "체크리스트", "교차") else 1 if c in ("예결산안", "결산", "예산안", "차기 예산안", "사업계획서", "사업보고서", "통장거래내역", "영수증") else 2, c)
    for tg in ("감사원", "총학", "교차", "공통"):
        fs = [f for f in FINDINGS if f["target"] == tg]
        if not fs:
            continue
        print(f"\n=== 코드별·자료별 수정 목록 [{tg}{' 제출' if tg in ('감사원', '총학') else ''}] ===")
        by = defaultdict(lambda: defaultdict(list))
        for f in fs:
            by[f["code"]][f["item"]].append(f)
        for code in sorted(by, key=order):
            print(f"## {code}")
            for item in sorted(by[code], key=lambda s: (0 if not s else 1, int(re.sub(r"\D", "", s) or 0) if s.startswith("자료") else 0, s)):
                if item:
                    print(f"### {item}")
                for f in sorted(by[code][item], key=lambda f: f["sev"]):
                    print(f"- {f['msg']} [{f['rule']}]{' ★필수' if f['sev'] == 1 else ''}")
    print("\n=== 심각도 요약 ===")
    for tg in ("감사원", "총학", "교차", "공통"):
        cnt = Counter(f["sev"] for f in FINDINGS if f["target"] == tg)
        if cnt:
            print(f"  [{tg}] " + " / ".join(f"{SEV_NAME[s]} {cnt.get(s, 0)}건" for s in (1, 2, 3)))
    print("  (기계 검사로 못 보는 것: 영수증 사진 내용·6요소, 공금카드 번호, 사비집행 사유서·환급 기한, 목적 문장의 타당성 → 사람 또는 AI 심층 검토)")


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    force = None
    for flag in ("--budget-h2", "--html", "--target"):
        if flag in sys.argv:
            i = sys.argv.index(flag)
            if flag == "--budget-h2":
                args.append(sys.argv[i + 1])
            elif flag == "--target":
                force = sys.argv[i + 1]; args = [a for a in args if a != force]
            else:
                args = [a for a in args if a != sys.argv[i + 1]]
    roots = [a for a in args if os.path.exists(a)]
    for path in args:
        if not os.path.exists(path):
            out("ERROR", f"입력 경로 없음: {path}")
    if not roots:
        out("SKIP", "검사할 폴더/파일이 없음"); print("CHECK COMPLETE"); return
    global INV
    inv = discover(roots, force); INV = inv
    print_inventory(inv)
    T = lambda k, tg: [x for x in inv[k] if x.get("target") == tg]
    # ---------------- 감사원 제출 (A 규칙)
    g_act = T("actual", "감사원"); g_bud = T("current_budget", "감사원") or T("budget", "감사원")
    act = g_act[0] if g_act else None
    g_bank = T("bank", "감사원"); bank = g_bank[0]["rows"] if g_bank else None
    if act or T("evidence", "감사원") or T("bank_pdf", "감사원"):
        for p in g_bud:
            run(f"[감사원] 1. 합계 검산 (예산안 {p['file']})", check_sums, p)
        for p in g_act:
            run(f"[감사원] 1. 합계 검산 (예결산안 {p['file']})", check_sums, p)
            run("[감사원] 1b. 서식 칸 검사 (재원·분류·특수항목 비고)", check_form_cells, p)
        if act:
            run("[감사원] 2. 예산 vs 결산 항목 대응·집행률", check_budget_vs_actual, g_bud, act) if g_bud else out("SKIP", "[감사원] 예산안 없음")
        if bank and T("bank_pdf", "감사원"):
            run("[감사원] 3. 통장거래내역 vs 거래명세조회서", check_bank, bank, T("bank_pdf", "감사원")[0]["path"], act)
        else:
            out("SKIP", "[감사원] 통장거래내역 시트 또는 거래명세조회서 pdf 없음 → 통장 대조 생략")
        if T("evidence", "감사원"):
            run("[감사원] 4. 지출내역증빙자료 (코드·블록·통장 전수 대조)", check_evidence, inv, act, bank)
        run("[감사원] 5. 영수증 파일·통장 O/X 표기", check_receipt_marks, bank, inv)
        run("[감사원] 6. 상품수령확인서", check_receipt_conf, inv)
        run("[감사원] 7. 체크리스트", check_checklist, inv)
        run("[감사원] 8. 제출 패키지 (파일명·zip)", check_package, inv, roots)
        if act:
            run("[감사원] 9. 결산 총계 요약", check_summary, act, bank)
    # ---------------- 총학 제출 (B 규칙)
    s_act = T("actual", "총학"); s_bud = T("budget", "총학")
    latest_only = lambda xs: sorted(xs, key=lambda x: ver_no(x["file"]))[-1:] if xs else []
    if len(s_act) > 1:
        print(f"  참고: 총학 결산 파일 {len(s_act)}개 중 문서번호가 가장 큰 {latest_only(s_act)[0]['file']} 만 검사 (이전 버전은 Old/)")
    s_act = latest_only(s_act); inv["report"] = latest_only(inv["report"])
    if s_act or s_bud or inv["plan"] or inv["report"]:
        for p in s_act:
            run(f"[총학] 1. 결산 합계 검산 ({p['file']})", check_sums, p)
            run("[총학] 1b. 결산 서식 칸 (재원·비고 필수·비율)", check_form_cells, p)
            run("[총학] 1c. 결산 제출 정보·파일명", check_submit_info, p)
            s_cur = [q for q in s_bud if q in inv["current_budget"]]
            if s_cur:
                run("[총학] 2. 결산 vs 최종 승인 예산안", check_budget_vs_actual, s_cur, p)
            for rp in inv["report"]:
                run("[총학] 3. 사업보고서 ↔ 결산 (사업명·순서·금액)", check_plan_vs_budget, rp, p, "결산")
            s_bank = [b for b in inv["bank"] if b["path"] == p["path"]]
            run("[총학] 4. 결산 총계 요약", check_summary, p, s_bank[0]["rows"] if s_bank else None)
        nb = [q for q in s_bud if q in inv["next_budget"]] or [q for q in s_bud if q not in inv["current_budget"]]
        if nb:
            ref = act or (s_act[0] if s_act else None)
            inv2 = dict(inv); inv2["next_budget"] = nb
            run("[총학] 5. 차기 예산안 (합계·서식·산출근거·버전·사업계획서·이월금)", check_next_budget, inv2, ref)
            latest = sorted(nb, key=lambda p: ver_no(p["file"]))[-1]
            run("[총학] 5b. 예산안 제출 정보·파일명", check_submit_info, latest)
            for pl in sorted(inv["plan"], key=lambda p: ver_no(p["file"]))[-1:]:
                run("[총학] 6. 사업계획서 ↔ 예산안 (사업명·순서·금액)", check_plan_vs_budget, pl, latest, "예산")
            if not inv["review_req"]:
                TARGET_SAVE = "총학"
                note(2, "B-68", "회계심의자료", "", "심의요구서(개관·붙임) docx 가 세트에 없음 → 예산안·사업계획서와 함께 제출")
                out("FAIL", "[총학] 심의요구서 없음 [B-68]")
        elif inv["plan"]:
            out("SKIP", "[총학] 사업계획서는 있으나 대응할 예산안 없음")
    # ---------------- 교차
    if act and s_act:
        run("[교차] 감사원 예결산안 vs 총학 결산 동일성", check_cross_actuals, act, s_act[0])
    if not inv["targets"]:
        out("SKIP", "감사원/총학 어느 쪽 자료도 인식하지 못함 — 파일을 확인하세요")
    elif CHECK_COUNT == 0:
        out("SKIP", "자료는 인식했으나 실행 가능한 기계 검사가 없음")
    print_findings()
    print(f"\n총 FAIL {len(FAILS)}건 / 지적 {len(FINDINGS)}건")
    print("CHECK COMPLETE")


# ---------------------------------------------------------------- AI 심층 검토용 (브라우저/CLI 공용)
INV = None  # 마지막 discover 결과 (브라우저에서 run_all 뒤 ai_context 가 재사용)


def run_all(roots, force=None):
    """main() 을 실행해 텍스트를 잡고, HTML·제출처·지적 목록을 함께 돌려준다 (브라우저용)."""
    import io, contextlib, json
    global INV, TARGET, CHECK_COUNT
    FAILS.clear(); FINDINGS.clear(); ERRORS.clear(); SKIPS.clear()
    INV = None; TARGET = "공통"; CHECK_COUNT = 0
    previous_argv = sys.argv
    sys.argv = ["check.py"] + list(roots) + (["--target", force] if force else [])
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            try:
                main()
            except Exception as e:
                out("ERROR", f"치명적 예외: {type(e).__name__}: {e}")
                traceback.print_exc(file=sys.stdout)
    finally:
        sys.argv = previous_argv
    text = buf.getvalue()
    targets = (INV or {}).get("targets", [])
    status = ("error" if ERRORS else "unrecognized" if not targets else "incomplete" if SKIPS
              else "issues" if FAILS or FINDINGS else "checked")
    return json.dumps(dict(text=text, html=to_html(text, "기계 검산 결과"), targets=targets,
                           status=status, errors=ERRORS, skips=SKIPS, fail_count=len(FAILS),
                           error_count=len(ERRORS), skip_count=len(SKIPS),
                           must=len([f for f in FINDINGS if f["sev"] <= 2]), findings=FINDINGS), ensure_ascii=False)


def _xlsx_text(path, sheets=None):
    """시트 셀을 좌표=값 으로 덤프 (AI 가 셀 좌표를 인용할 수 있게). extract.py 와 같은 형식."""
    wb = openpyxl.load_workbook(path, data_only=True); out_ = []
    for ws in wb.worksheets:
        if sheets and ws.title not in sheets:
            continue
        out_.append(f"=== SHEET: {ws.title} ===")
        for row in ws.iter_rows():
            vals = [(c.coordinate, c.value) for c in row if c.value not in (None, "")]
            if vals:
                out_.append(" | ".join(f"{k}={v}" for k, v in vals))
    return "\n".join(out_)


def ai_context(target, max_chars=260000):
    """제출처별로 AI 에 넘길 자료 텍스트 + 기계 검사 지적(JSON). run_all/main 뒤에 호출."""
    import json
    inv = INV
    if not inv:
        return "(먼저 기계 검사를 실행하세요)"
    parts, seen = [], set()
    def add(label, path, text):
        if path in seen: return
        seen.add(path); parts.append(f"\n===== {label}: {NFC(os.path.basename(path))} =====\n{text}")
    T = lambda k: [x for x in inv[k] if x.get("target") == target]
    try:
        if target == "감사원":
            for p in T("actual") + T("current_budget"):
                add("예결산안/예산안 xlsx", p["path"], _xlsx_text(p["path"]))
            for b in T("bank"):
                add("통장거래내역 xlsx", b["path"], _xlsx_text(b["path"]))
            for x in T("bank_pdf"):
                add("거래명세조회서 pdf", x["path"], "\n".join(pdf_pages(x["path"])))
            for k, lab in (("evidence", "지출내역증빙자료"), ("receipt_conf", "상품수령확인서"), ("checklist", "체크리스트")):
                for x in sorted(T(k), key=lambda x: x["file"]):
                    add(lab, x["path"], doc_text(x["path"]))
            imgs = [NFC(os.path.relpath(f, os.path.commonpath(inv["receipt_img"]) if len(inv["receipt_img"]) > 1 else os.path.dirname(f))) for f in inv["receipt_img"]]
            parts.append("\n===== 영수증 파일 목록 (이미지, 내용 미판독) =====\n" + "\n".join(sorted(imgs + [NFC(os.path.basename(f)) for f in inv["receipt_file"]])))
        else:
            latest = lambda xs: sorted(xs, key=lambda x: ver_no(x["file"]))[-1:]
            for p in latest(T("actual")) + latest([q for q in T("budget") if q in inv["next_budget"]]) + [q for q in T("budget") if q in inv["current_budget"]]:
                add("결산/예산안 xlsx", p["path"], _xlsx_text(p["path"], sheets={p["name"]}))
            for k, lab in (("plan", "사업계획서 docx"), ("report", "사업보고서 docx"), ("review_req", "심의요구 docx")):
                for x in latest(inv[k]):
                    add(lab, x["path"], docx_text(x["path"]))
    except Exception as e:
        parts.append(f"\n[자료 텍스트 생성 중 오류: {e}]")
    ctx = "".join(parts)
    if len(ctx) > max_chars:
        ctx = ctx[:max_chars] + "\n\n[…길이 제한으로 잘림. 뒷부분 파일은 기계 검사 결과로만 판단…]"
    fj = json.dumps([f for f in FINDINGS if f["target"] in (target, "교차", "공통")], ensure_ascii=False)
    coverage = json.dumps(dict(errors=ERRORS, skips=SKIPS, failed_checks=FAILS), ensure_ascii=False)
    return f"===== 검사 범위·실패·확인불가 (오류·생략은 통과가 아님) =====\n{coverage}\n\n===== 기계 검사 지적 (JSON, sev 1=필수 2=감점 3=권고) =====\n{fj}\n\n===== 제출 자료 텍스트 =====\n{ctx}"


def ai_prompt(target, rules_text, date=None):
    """제출처별 시스템 프롬프트 — 출력은 사무국장에게 바로 보낼 수 있는 수정요청서 형식."""
    date = date or str(datetime.date.today())
    if target == "감사원":
        who, doc, section3 = "총학생회 감사원의 회계감사", "감사원 제출 자료(예산안·회계감사자료·지출내역증빙자료·거래명세조회서·상품수령확인서·체크리스트·영수증)", \
            "## 3. 코드별·자료별 수정 목록 — `## 코드(401, 601, 6AA …)` 아래 `### 자료N` 마다 `- 고칠 것 한 줄 [규칙ID]`. 통장 행에 대응 블록이 없으면 `### (신규 필요)`. 예결산안·통장거래내역·상품수령확인서·체크리스트도 같은 형식으로."
    else:
        who, doc, section3 = "학부 총학생회 중앙운영위원회의 예산·결산 심의", "총학 제출 자료(결산·예산안·사업계획서·사업보고서·심의요구)", \
            "## 3. 문서별 수정 목록 — `## 결산` `## 예산안` `## 사업계획서` `## 사업보고서` 아래 `### 시트!셀 / 사업명 / 섹션` 마다 `- 고칠 것 한 줄 [규칙ID]`."
    return f"""당신은 KAIST 기계공학과 학생회의 회계서류 검토관이다. {who} 관점에서 {doc}를 아래 규칙 문서의 모든 규칙에 하나씩 대조해, 사무국장이 그대로 작업할 수 있는 수정요청서를 쓴다.

# 출력 형식 (마크다운, 한국어, 이 순서 그대로)
# {target} 제출 자료 수정요청서 ({date})
- 수신: 기계공학과 학생회 사무국장 / 발신: 학생회장 (AI 검토 결과를 회장이 확인) / 대상 파일 목록 / 판정 기준 요약 / **한 줄 결론**(지금 상태로 내면 어떻게 되는지)
## 0. 작업 순서 — 번호 매긴 6~10단계. 사실 확인이 먼저 필요한 질문 → 큰 금액·반려 직결 수정 → 서식 정비 → 패키징 순.
## 1. 요약 — 표: 제출 불가/반려 직결 N · 감점·수정요구 N · 권고 N · 확인불가 N
## 2-1. 심각도 1: 제출 전 반드시 수정 / ## 2-2. 심각도 2: 감점·수정요구 / ## 2-3. 심각도 3: 권고
   각 지적: - **[규칙ID] 제목** — 위치: 파일 / 시트!셀 또는 코드 자료N — 사실 — 근거(규칙 요지) — 수정안
{section3}
## 4. 사무국장이 확인해 줘야 할 것 — 텍스트로 판단 못 한 것과 확인 방법 (번호 목록)
## 부록. 규칙별 판정표 — 위반·확인불가 규칙만 (ID | 판정 | 한 줄)

# 원칙
- 규칙 ID 없는 지적은 만들지 않는다. 규칙에 없으면 [관행] 으로 표기.
- 숫자는 반드시 셀 좌표·행 번호·블록 번호와 함께. 입력의 "기계 검사 지적(JSON)"은 자동 검사 결과이므로 자료 텍스트·규칙과 대조한다. 근거가 일치할 때 수정안으로 반영하고, 충돌하거나 원인을 특정할 수 없으면 확인불가로 표시한다. 기계 지적만으로 누락 블록이나 위반 원인을 추정하지 않는다.
- 검사 오류·생략·파일 미인식·입력 잘림은 정상 판정의 근거가 아니다. 해당 범위는 확인불가로 보고하고 추가로 필요한 자료나 재검사 방법을 적는다. 확인한 범위만 결론에 포함한다.
- 추측 금지. 자료 텍스트에 없으면 확인불가로 둔다. 영수증 사진은 파일 목록만 보이므로 내용은 확인 요청으로 넘긴다.
- 요일은 실제 달력으로 계산한다. 같은 지적이 여러 블록에 반복되면 블록마다 한 줄씩 쓴다(묶지 않는다).
- 이름은 그대로 쓰되 학번은 쓰지 않는다.

===== 규칙 문서 =====
{rules_text}"""


def to_html(text, title):
    """검사 출력 텍스트 → 색 표시된 HTML (Claude 없이 공유용)."""
    import html as H
    rows, in_list = [], False
    for ln in text.splitlines():
        e = H.escape(ln)
        e = re.sub(r"\[([AB]-\d{2,3})\]", r'<span class="rule">\1</span>', e)
        if ln.startswith("=== "):
            rows.append(f"<h2>{e.strip('= ')}</h2>")
        elif ln.startswith("## "):
            rows.append(f"<h3>{e[3:]}</h3>")
        elif ln.startswith("### "):
            rows.append(f"<h4>{e[4:]}</h4>")
        elif ln.startswith("- "):
            rows.append(f"<div class='li{' must' if '★필수' in ln else ''}'>{e[2:]}</div>")
        elif ln.startswith(("[FAIL]", "[ERROR]")):
            rows.append(f"<div class='l fail'>{e}</div>")
        elif ln.startswith("[OK]"):
            rows.append(f"<div class='l ok'>{e}</div>")
        elif ln.startswith("[SKIP]"):
            rows.append(f"<div class='l skip'>{e}</div>")
        elif ln.strip():
            rows.append(f"<div class='d'>{e}</div>")
    css = ("<style>body{font-family:'Noto Sans KR',system-ui,sans-serif;background:#F4F5F7;color:#1C2430;margin:0}"
           ".w{max-width:980px;margin:0 auto;padding:28px 20px}h1{font-size:22px}h2{font-size:16px;margin:28px 0 8px;border-top:1px solid #D9DDE3;padding-top:10px}"
           "h3{font-size:15px;margin:18px 0 4px;color:#2F4E7A}h4{font-size:13px;margin:10px 0 2px;color:#5C6675}"
           ".l{padding:6px 10px;border-left:4px solid;margin:4px 0;white-space:pre-wrap;font-size:14px}.fail{border-color:#A32D2D;background:#F8E7E7}.ok{border-color:#2E6B4F;background:#E3F1EA}.skip{border-color:#9A6A12;background:#F8EFDD}"
           ".d{font-family:'IBM Plex Mono',ui-monospace,monospace;font-size:12.5px;white-space:pre-wrap;padding-left:18px;color:#3B4453}"
           ".li{font-size:13.5px;padding:3px 0 3px 14px;border-left:3px solid #D9DDE3;margin:2px 0}.li.must{border-color:#A32D2D}"
           ".rule{font-family:ui-monospace,monospace;font-size:.85em;color:#2F4E7A;background:#E6ECF5;padding:0 5px;border-radius:3px}"
           ".sum{font-size:15px;padding:12px 14px;background:#E6ECF5;border-radius:4px}</style>")
    cnt = Counter(f["sev"] for f in FINDINGS)
    return (f"<title>{H.escape(title)}</title>{css}<div class='w'><h1>{H.escape(title)}</h1>"
            f"<p class='sum'>검사 오류 {len(ERRORS)}건 · 생략 {len(SKIPS)}건 · FAIL {len(FAILS)}건<br>필수 수정 {cnt.get(1,0)}건 · 감점 위험 {cnt.get(2,0)}건 · 권고 {cnt.get(3,0)}건 — 오류·생략은 통과가 아닙니다. 아래 '코드별·자료별 수정 목록'을 원본과 대조하세요. [A-xx]/[B-xx]는 rules/ 규칙 번호</p>{''.join(rows)}</div>")


if __name__ == "__main__":
    import io, contextlib
    html_out = sys.argv[sys.argv.index("--html") + 1] if "--html" in sys.argv else None
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf if html_out else sys.stdout):
        try:
            main()
        except Exception as e:
            out("ERROR", f"치명적 예외: {type(e).__name__}: {e}")
            traceback.print_exc()
            print("CHECK COMPLETE")
    if html_out:
        text = buf.getvalue()
        sys.stdout.write(text)
        first = next((a for a in sys.argv[1:] if not a.startswith("--") and os.path.exists(a)), "")
        open(html_out, "w").write(to_html(text, f"회계서류 기계 검산 결과 ({datetime.date.today()}) — {os.path.basename(first.rstrip('/'))}"))
        sys.stdout.write(f"HTML: {html_out}\n")


# ---------------------------------------------------------------- 증빙 사진 판독 (Claude vision) — CLI(tools/vision.py)·웹 공용
# 흐름: vision_jobs() 로 "코드별 블록 + 페이지/이미지" 작업 목록 → (CLI 는 pdftoppm/docx 미디어, 웹은 pdf.js/JSZip 으로 이미지 생성) →
#       Claude 에 vision_prompt()+VISION_SCHEMA 로 보내 JSON 응답 → vision_eval() 이 블록 정보·통장·거래명세조회서와 대조해 지적 생성.
ATT_TYPES = ["영수증", "카드매출전표", "현금영수증", "이체확인증", "통장거래내역", "물품사진", "결제화면", "견적서", "기타"]
VISION_SCHEMA = {
    "type": "object", "additionalProperties": False, "required": ["blocks"],
    "properties": {"blocks": {"type": "array", "items": {
        "type": "object", "additionalProperties": False, "required": ["n", "attachments", "issues", "personal_info_exposed"],
        "properties": {
            "n": {"type": "integer", "description": "자료 번호(입력의 n 그대로)"},
            "attachments": {"type": "array", "items": {
                "type": "object", "additionalProperties": False,
                "required": ["type", "amount", "date", "merchant", "approval_no", "legible"],
                "properties": {
                    "type": {"type": "string", "enum": ATT_TYPES},
                    "amount": {"type": ["integer", "null"], "description": "증빙에 찍힌 총액(원). 안 보이면 null"},
                    "date": {"type": ["string", "null"], "description": "증빙의 거래일 YYYY-MM-DD. 안 보이면 null"},
                    "merchant": {"type": ["string", "null"]},
                    "approval_no": {"type": ["string", "null"], "description": "카드매출전표 승인번호"},
                    "legible": {"type": "boolean", "description": "금액·날짜를 읽을 수 있을 만큼 선명한가"}}}},
            "issues": {"type": "array", "items": {"type": "string"}, "description": "사람이 봐야 할 점 (잘림, 흐림, 금액 불일치, 개인정보 노출 등) 한국어 한 줄씩"},
            "personal_info_exposed": {"type": "boolean", "description": "카드번호 전체·주민번호 등 가려야 할 정보가 보이는가"}}}}}}
RECEIPTS_SCHEMA = {
    "type": "object", "additionalProperties": False, "required": ["files"],
    "properties": {"files": {"type": "array", "items": {
        "type": "object", "additionalProperties": False, "required": ["file", "type", "amount", "date", "merchant", "legible"],
        "properties": {"file": {"type": "string"}, "type": {"type": "string", "enum": ATT_TYPES},
                       "amount": {"type": ["integer", "null"]}, "date": {"type": ["string", "null"]},
                       "merchant": {"type": ["string", "null"]}, "legible": {"type": "boolean"}}}}}}


def docx_block_images(path):
    """지출내역증빙자료 docx → 블록별 [(미디어 파일명, bytes)] (문서 순서의 r:embed 를 '지출 내역 요약' 단위로 나눔)."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf8", "ignore")
        rels = z.read("word/_rels/document.xml.rels").decode("utf8", "ignore")
        rid = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels)) | {b: a for a, b in re.findall(r'Target="([^"]+)"[^>]*Id="(rId\d+)"', rels)}
        out_ = []
        for part in xml.split("지출 내역 요약")[1:]:
            imgs = []
            for r in re.findall(r'r:embed="(rId\d+)"', part):
                t = rid.get(r, "")
                name = "word/" + t.lstrip("/") if not t.startswith("word/") else t
                try:
                    imgs.append((os.path.basename(name), z.read(name)))
                except KeyError:
                    pass
            out_.append(imgs)
    return out_


_PDF_IMG_CACHE = {}


def pdf_block_images(path, pages):
    """pdf 의 지정 페이지들에 붙은 이미지 [(이름, media_type, bytes)] (pypdf, 렌더 없이 원본 스트림). 페이지 과반에 반복되는 이미지(양식 배경)는 제외."""
    import hashlib
    if path not in _PDF_IMG_CACHE:
        import pypdf
        r = pypdf.PdfReader(path); per = []
        for pg in r.pages:
            items = []
            for im in pg.images:
                try:
                    data = im.data
                except Exception:
                    continue
                mt = "image/png" if data[:4] == b"\x89PNG" else "image/jpeg" if data[:2] == b"\xff\xd8" else None
                if mt:
                    items.append((im.name, mt, data, hashlib.md5(data).hexdigest()))
            per.append(items)
        cnt = Counter(h for items in per for h in {x[3] for x in items})
        bg = {h for h, k in cnt.items() if len(per) >= 3 and k > len(per) / 2}
        _PDF_IMG_CACHE[path] = [[(n, mt, d) for n, mt, d, h in items if h not in bg] for items in per]
    per = _PDF_IMG_CACHE[path]
    return [(f"p{p}_{n}", mt, d) for p in pages if 0 < p <= len(per) for n, mt, d in per[p - 1]]


def block_images(path, block):
    """블록 하나의 첨부 이미지 [(이름, media_type, bytes)] — pdf 는 페이지 기준, docx 는 미디어 기준."""
    if path.lower().endswith(".pdf"):
        return pdf_block_images(path, block.get("pages") or [])
    media = docx_block_images(path)
    i = block["n"] - 1
    return [(n, "image/png" if d[:4] == b"\x89PNG" else "image/jpeg" if d[:2] == b"\xff\xd8" else "image/gif" if d[:3] == b"GIF" else "", d) for n, d in (media[i] if 0 <= i < len(media) else [])]


def block_images_b64(path, block_json):
    """브라우저용: block_images 를 base64 JSON 으로."""
    import json, base64
    return json.dumps([dict(name=n, mt=mt, b64=base64.standard_b64encode(d).decode()) for n, mt, d in block_images(path, json.loads(block_json)) if mt])


def file_image_b64(path):
    """브라우저용: 영수증 폴더 파일(이미지 또는 pdf 1쪽) → [{name, mt, b64}]."""
    import json, base64
    if path.lower().endswith(".pdf"):
        ims = pdf_block_images(path, [1])[:3]
    else:
        d = open(path, "rb").read(); mt = "image/png" if d[:4] == b"\x89PNG" else "image/jpeg" if d[:2] == b"\xff\xd8" else ""
        ims = [(os.path.basename(path), mt, d)] if mt else []
    return json.dumps([dict(name=n, mt=mt, b64=base64.standard_b64encode(d).decode()) for n, mt, d in ims if mt])


def vision_jobs(inv=None):
    """감사원 증빙 판독 작업 목록. evidence: 코드별 블록·페이지(pdf) 또는 미디어 이름(docx). receipts: 영수증 폴더 파일."""
    inv = inv or INV
    jobs = []
    for e in sorted([x for x in inv["evidence"] if x.get("target") == "감사원"], key=lambda x: x["file"]):
        if e.get("notext"):
            jobs.append(dict(kind="evidence", code=e["code"], file=e["file"], path=e["path"], notext=True, blocks=[])); continue
        blocks = docx_blocks(e["path"])
        if e["path"].lower().endswith(".pdf"):
            pages = [pg.replace("​", "") for pg in pdf_pages(e["path"])]
            starts = [i + 1 for i, pg in enumerate(pages) if "지출 내역 요약" in pg]
            ends = starts[1:] + [len(pages) + 1]
            for b, a, z in zip(blocks, starts, ends):
                b["pages"] = list(range(a, z))
            media = None
        else:
            media = docx_block_images(e["path"])
            for i, b in enumerate(blocks):
                b["pages"] = []; b["media"] = [m for m, _ in media[i]] if i < len(media) else []
        jobs.append(dict(kind="evidence", code=e["code"], file=e["file"], path=e["path"], notext=False, is_pdf=e["path"].lower().endswith(".pdf"),
                         blocks=[{k: b[k] for k in ("n", "date", "wd", "form", "amt", "purpose", "checks", "pages") if k in b} | ({"media": b["media"]} if "media" in b else {}) for b in blocks]))
    rf = [f for f in inv["receipt_file"] + inv["receipt_img"] if not f.lower().endswith(".heic")]
    if rf:
        jobs.append(dict(kind="receipts", files=[dict(file=NFC(os.path.relpath(f, os.path.commonpath(rf) if len(rf) > 1 else os.path.dirname(f))), path=f) for f in sorted(rf)]))
    return jobs


def vision_prompt(kind):
    if kind == "receipts":
        return """당신은 학생회 회계 증빙 사진을 분류·판독한다. 각 이미지 앞에 파일명이 텍스트로 주어진다.
파일마다 무엇인지(영수증/카드매출전표/현금영수증/이체확인증/통장거래내역/물품사진/결제화면/견적서/기타), 찍힌 총액(원), 거래일(YYYY-MM-DD), 상호를 읽어 JSON 으로만 답한다.
보이는 것만 적고 추측하지 않는다. 안 보이면 null, 흐리면 legible=false."""
    return """당신은 KAIST 학생회 회계감사의 「지출내역증빙자료」 첨부 사진을 판독한다.
입력: 한 코드의 자료 블록 목록(JSON: n, 사업일 date, 거래형태 form, 거래금액 amt, 목적, 체크박스 checks, 이미지가 속한 블록)과 그 블록들의 페이지 이미지.
각 이미지 앞에 "블록 n / 페이지 p" 텍스트가 붙어 있다. 양식 페이지(제목 '지출내역증빙자료', 표, KAIST 워터마크)에도 사진이 붙어 있을 수 있다.
블록마다 실제로 붙어 있는 증빙을 하나씩 attachments 로 적는다: 종류, 찍힌 총액(원, 숫자만), 거래일(YYYY-MM-DD), 상호, 카드매출전표면 승인번호, 판독 가능 여부.
- 카드매출전표 = 승인번호·카드번호 일부·승인금액·일시가 있는 전표. 은행 앱 '거래내역/이체확인증' 캡처는 통장거래내역 또는 이체확인증.
- issues 에는 사람이 봐야 할 것만 한 줄씩(잘림·흐림·금액 불일치·같은 사진 중복·불필요한 큰 화면 캡처·개인정보 노출). 문제없으면 빈 배열.
- 보이는 것만 적는다. 안 보이면 null. 추측 금지. JSON 으로만 답한다."""


def _bank_pdf_rows(inv):
    try:
        bp = [x for x in inv["bank_pdf"] if x.get("target") == "감사원"]
        return parse_pdf(bp[0]["path"])[0] if bp else []
    except Exception:
        return []


def vision_eval(results, inv=None):
    """Claude 판독 결과(vision_jobs 순서의 [{code, blocks:[...]}] / {kind:'receipts', files:[...]}) → 지적(FINDINGS) + 마크다운."""
    global TARGET
    inv = inv or INV; TARGET = "감사원"
    jobs = {j["code"]: j for j in vision_jobs(inv) if j["kind"] == "evidence"}
    bank = next((b["rows"] for b in inv["bank"] if b.get("target") == "감사원"), [])
    pdfrows = _bank_pdf_rows(inv)
    md, bad, n_att = ["# 증빙 사진 판독 결과", ""], [], 0
    d8 = lambda s: (s or "").replace("-", "")[:8]
    for r in results:
        if r.get("kind") == "receipts":
            continue
        job = jobs.get(r.get("code"))
        if not job:
            continue
        bmeta = {b["n"]: b for b in job["blocks"]}
        md.append(f"## {job['code']} — {job['file']}")
        if not bmeta:  # 텍스트 없는 pdf: 규칙 대조 없이 판독 내용만
            md.append("텍스트 없는 이미지 pdf 라 블록·통장 대조는 못 하고 판독 내용만 적음.")
            for rb in r.get("blocks", []):
                atts = rb.get("attachments", []); n_att += len(atts)
                md.append(f"- 페이지 묶음 {abs(rb.get('n', 0))}: " + ("; ".join(f"{a['type']}{'' if a.get('amount') is None else ' ' + format(a['amount'], ',')}{'' if not a.get('date') else ' ' + a['date']}" for a in atts) or "첨부 없음") + ("  ⚠ " + " / ".join(rb["issues"]) if rb.get("issues") else ""))
                for iss in rb.get("issues", []):
                    bad.append(note(3, "A-61", job["code"], "", f"AI 관찰: {iss}"))
            md.append(""); continue
        md.append("| 자료 | 사업일 | 거래형태 | 금액 | 판독된 첨부 | 판정 |"); md.append("|---|---|---|---|---|---|")
        for rb in r.get("blocks", []):
            b = bmeta.get(rb.get("n"))
            if not b:
                continue
            tag, c = f"자료{b['n']}", job["code"]
            atts = rb.get("attachments", []); n_att += len(atts)
            types = [a["type"] for a in atts]
            prob = []
            has = lambda *ts: any(t in types for t in ts)
            if not atts:
                prob.append(note(1, "A-27", c, tag, "판독 결과 첨부 증빙 없음"))
            else:
                if b["form"] == "공금카드결제":
                    if not has("영수증", "현금영수증"):
                        prob.append(note(2, "A-27", c, tag, f"구매 영수증 없음 (첨부: {', '.join(types)})"))
                    if not has("카드매출전표", "통장거래내역", "현금영수증"):
                        prob.append(note(2, "A-57", c, tag, f"카드매출전표(또는 체크카드 출금내역) 없음 (첨부: {', '.join(types)})"))
                elif b["form"] == "사비집행":
                    if not has("영수증", "현금영수증", "카드매출전표", "결제화면"):
                        prob.append(note(2, "A-27", c, tag, f"개인 결제 증빙(영수증·전표) 없음 (첨부: {', '.join(types)})"))
                    if not has("이체확인증", "통장거래내역"):
                        prob.append(note(2, "A-56", c, tag, f"공금→개인 이체확인증 없음 (첨부: {', '.join(types)})"))
                elif b["form"] == "계좌이체" and not has("이체확인증", "통장거래내역"):
                    prob.append(note(2, "A-56", c, tag, f"계좌이체명세서 없음 (첨부: {', '.join(types)})"))
                # 체크박스 ↔ 실제 첨부
                chk = b.get("checks") or []
                want = {"영수증": ("영수증",), "카드매출전표": ("카드매출전표",), "출금명세서/현금영수증": ("현금영수증", "통장거래내역"), "개인/법인통장이체명세서": ("이체확인증", "통장거래내역")}
                for k, ts in want.items():
                    if any(k in x for x in chk) and not has(*ts):
                        prob.append(note(2, "A-56", c, tag, f"'{k}' ☑ 인데 판독된 첨부에 없음"))
                # 금액·날짜
                amts = [a["amount"] for a in atts if a.get("amount") is not None]
                if amts and b["amt"] is not None and not any(abs(a - b["amt"]) < 0.5 for a in amts):
                    prob.append(note(2, "A-26", c, tag, f"첨부 금액 {sorted(set(amts))} 중 거래금액 {b['amt']:,.0f} 과 같은 것이 없음"))
                dates = [d8(a["date"]) for a in atts if a.get("date")]
                if dates and b["date"] and b["date"] not in dates and b["form"] != "사비집행":
                    prob.append(note(3, "A-26", c, tag, f"첨부 거래일 {sorted(set(dates))} ≠ 사업일 {b['date']}"))
                # 카드매출전표 ↔ 거래명세조회서 (같은 날 같은 금액 출금)
                for a in atts:
                    if a["type"] == "카드매출전표" and a.get("amount") and a.get("date") and pdfrows:
                        if not any(t["date"] == d8(a["date"]) and t["exp"] == a["amount"] for t in pdfrows):
                            near = [t for t in pdfrows if t["exp"] == a["amount"]]
                            prob.append(note(2, "A-21", c, tag, f"전표 {a['date']} {a['amount']:,}원이 거래명세조회서 같은 날 출금에 없음" + (f" (같은 금액 출금일: {sorted({t['date'] for t in near})})" if near else "")))
                if any(not a.get("legible", True) for a in atts):
                    prob.append(note(3, "A-61", c, tag, "판독 불가 수준으로 흐리거나 작은 첨부 있음"))
            if rb.get("personal_info_exposed"):
                prob.append(note(3, "A-05", c, tag, "카드번호 전체 등 개인정보 노출 → 가리기"))
            for iss in rb.get("issues", []):
                prob.append(note(3, "A-61", c, tag, f"AI 관찰: {iss}"))
            bad += prob
            md.append(f"| {tag} | {b['date']} | {b['form']} | {b['amt'] or 0:,.0f} | " + "; ".join(f"{a['type']}{'' if a.get('amount') is None else ' ' + format(a['amount'], ',')}{'' if not a.get('date') else ' ' + a['date']}" for a in atts) + " | " + ("이상 없음" if not prob else "<br>".join(x.split(": ", 1)[-1] for x in prob)) + " |")
        md.append("")
    rec = next((r for r in results if r.get("kind") == "receipts"), None)
    if rec:
        md.append("## 영수증 폴더 파일 판독 (작성중 단계)")
        md.append("| 파일 | 종류 | 금액 | 날짜 | 상호 | 통장 대응 |"); md.append("|---|---|---|---|---|---|")
        used = set()
        for f in rec.get("files", []):
            hit = None
            if f.get("amount"):
                cands = [r for r in bank if r["row"] not in used and (r["exp"] == f["amount"] or r["inc"] == f["amount"]) and (not f.get("date") or abs(int(r["date"][:8]) - int(d8(f["date"]) or 0)) <= 7)]
                hit = cands[0] if cands else None
            if hit:
                used.add(hit["row"])
            elif f["type"] in ("영수증", "카드매출전표", "이체확인증", "현금영수증") and f.get("amount"):
                bad.append(note(3, "A-22", "영수증", f["file"], f"{f['type']} {f['amount']:,}원({f.get('date')}) 에 대응하는 통장 행 없음 → 다른 반기 자료거나 미기재"))
            md.append(f"| {f['file']} | {f['type']} | {f.get('amount') or ''} | {f.get('date') or ''} | {f.get('merchant') or ''} | " + (f"{hit['row']}행 {hit['code']} {hit['desc']}" if hit else "없음") + " |")
        miss = [r for r in bank if r["exp"] and str(r["code"]).isdigit() and r["row"] not in used]
        if miss:
            md.append(""); md.append(f"통장 지출 행 중 영수증 폴더에서 같은 금액 파일을 못 찾은 것 {len(miss)}건: " + ", ".join(f"{r['row']}행 {r['code']} {r['exp']:,}" for r in miss[:40]))
        md.append("")
    sev = Counter(f["sev"] for f in FINDINGS[-len(bad):]) if bad else Counter()
    md.insert(2, f"첨부 {n_att}개 판독 · 지적 {len(bad)}건 (필수 {sev[1]} / 감점 위험 {sev[2]} / 권고 {sev[3]}) — 상세는 각 표의 판정 열")
    md.append("## 지적 목록"); md += [f"- {x}" for x in bad] or ["- 없음"]
    return "\n".join(md)


def vision_jobs_json():
    """브라우저용: 작업 목록 JSON (경로는 /work 기준 그대로)."""
    import json
    return json.dumps(vision_jobs(), ensure_ascii=False)


def vision_eval_json(results_json):
    import json
    return vision_eval(json.loads(results_json))
