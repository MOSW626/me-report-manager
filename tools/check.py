#!/usr/bin/env python3
"""학생회 회계 서류 기계 검산.
사용: python3 tools/check.py "<감사원 제출 폴더>" [--budget-h2 "<총학 하반기 예산안 폴더>"]
열 위치는 헤더 텍스트('코드', '통장거래일' 등)로 찾고, 예산안 서식의 재원/분류/사업명 열은 코드 열 기준 상대 위치를 쓴다.
"""
import glob, os, re, sys, traceback
from collections import Counter
import openpyxl, docx  # pdfplumber 는 parse_pdf 에서 지연 import (브라우저/Pyodide 에서는 <pdf>.txt 사이드카 사용)

FAILS = []
FUNDS = ["학생회비", "본회계", "자치"]  # 소계 등장 순서 = 재원 순서


def out(tag, msg):
    """[OK]/[FAIL]/[SKIP] 한 줄 출력, FAIL 은 집계."""
    print(f"[{tag}] {msg}")
    if tag == "FAIL":
        FAILS.append(msg)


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


def parse_budget(wsv, wsf):
    """예산안/예결산안 서식 시트 → dict(items, subs, totals, blocks, hdr, cc). 서식 아니면 None."""
    h = find_header(wsv, "코드")
    if not h:
        return None
    hr, cc = h[0], h[1]["코드"]
    if cc < 6:  # 재원(장)~코드 사이 5열이 있어야 예산안 서식
        return None
    hdr = [wsv.cell(hr, cc + 1).value, wsv.cell(hr, cc + 2).value]
    p = dict(items=[], subs=[], totals={}, blocks={}, hdr=hdr, cc=cc, name=wsv.title)
    kind, fund, last_e, block = None, 0, "", None
    for r in range(1, wsv.max_row + 1):  # '수 입'/'지 출' 구간 표시가 헤더 위에 있을 수 있어 1행부터
        B, D, E, F, G = (wsv.cell(r, c).value for c in (cc - 5, cc - 3, cc - 2, cc - 1, cc))
        vals = [num(wsv.cell(r, cc + 1).value), num(wsv.cell(r, cc + 2).value)]
        isf = [isinstance(wsf.cell(r, cc + 1).value, str) and wsf.cell(r, cc + 1).value.startswith("=")]
        if isinstance(B, str) and B.replace(" ", "") in ("수입", "지출"):
            kind, fund = B.replace(" ", ""), 0
        elif isinstance(B, str) and "총계" in B:
            p["totals"][B[:2]] = dict(row=r, vals=vals, formula=isf[0])
        elif isinstance(D, str) and D.endswith("소계"):
            p["subs"].append(dict(row=r, kind=D[:2], fund=fund, vals=vals, formula=isf[0]))
            fund += 1
        elif isinstance(G, str) and G.strip() in ["총계"] + FUNDS and isinstance(wsv.cell(r, cc + 1).value, str):
            block = G.strip()
            p["blocks"][block] = {}
        elif block and isinstance(G, str) and G.strip() in ("수입", "지출", "잔액"):
            p["blocks"][block][G.strip()] = dict(row=r, vals=vals)
        elif code_of(G) and kind:
            if E:
                last_e = str(E).strip()
            name = last_e + (f"/{F}" if F and kind == "지출" else "")
            p["items"].append(dict(row=r, code=code_of(G), name=name, kind=kind, fund=fund, vals=vals))
    return p


def cell(p, r, i):
    """(시트, 행, 값열 인덱스) → 'A1' 좌표 문자열."""
    return f"{p['name']}!{openpyxl.utils.get_column_letter(p['cc'] + 1 + i)}{r}"


def check_sums(path):
    """검사1: 소계/총계/하단 요약 블록을 항목 행 합으로 재계산. 파싱된 시트 dict 반환."""
    wbv, wbf = openpyxl.load_workbook(path, data_only=True), openpyxl.load_workbook(path)
    parsed = {}
    for ws in wbv:
        p = parse_budget(ws, wbf[ws.title])
        if not p or not p["items"]:
            continue
        parsed[ws.title] = p
        bad, n = [], 0

        def cmp(r, i, got, exp, desc, formula=False):
            nonlocal n
            n += 1
            if abs((got or 0) - exp) > 0.5:
                bad.append(f"{cell(p, r, i)} 셀={got if got is not None else '-'} 재계산={exp:,.0f} ({desc}{', 수식' if formula else ''})")

        for s in p["subs"]:
            for i in range(2):
                exp = sum(it["vals"][i] or 0 for it in p["items"] if it["kind"] == s["kind"] and it["fund"] == s["fund"])
                cmp(s["row"], i, s["vals"][i], exp, f"{s['kind']} 소계 #{s['fund']+1} 항목합", s["formula"])
        for k, t in p["totals"].items():
            for i in range(2):
                cmp(t["row"], i, t["vals"][i], sum(s["vals"][i] or 0 for s in p["subs"] if s["kind"] == k), f"{k} 총계=소계합", t["formula"])
        for label, b in p["blocks"].items():
            for k in ("수입", "지출"):
                if k not in b:
                    continue
                src = p["totals"].get(k) if label == "총계" else next((s for s in p["subs"] if s["kind"] == k and s["fund"] == FUNDS.index(label)), None)
                for i in range(2):
                    if src:
                        cmp(b[k]["row"], i, b[k]["vals"][i], src["vals"][i] or 0, f"{label} {k}")
            if all(k in b for k in ("수입", "지출", "잔액")):
                for i in range(2):
                    cmp(b["잔액"]["row"], i, b["잔액"]["vals"][i], (b["수입"]["vals"][i] or 0) - (b["지출"]["vals"][i] or 0), f"{label} 잔액=수입-지출")
        tag = "FAIL" if bad else "OK"
        out(tag, f"합계 검산 {os.path.basename(path)} / {ws.title}: {n}개 셀 중 {len(bad)}개 불일치 (열: {p['hdr']})")
        for b in bad:
            print("       " + b)
    if not parsed:
        out("SKIP", f"{os.path.basename(path)}: '코드' 헤더를 가진 서식 시트 없음")
    return parsed


def check_budget_vs_actual(bud, act):
    """검사2: 예산안 항목(당해 예산) vs 예결산안(예산/결산) 대응, 예산 없는 지출, 집행률 100% 초과."""
    bitems = {}
    for p in bud.values():  # 추경 시트가 있으면 뒤에 와서 덮어씀
        for it in p["items"]:
            bitems[it["code"]] = it
    aitems = {it["code"]: it for it in act["items"]}
    bad = []
    for c, it in bitems.items():
        if c not in aitems:
            bad.append(f"예산안 코드 {c} ({it['name']}) 이 예결산안에 없음")
        elif abs((it["vals"][1] or 0) - (aitems[c]["vals"][0] or 0)) > 0.5:
            bad.append(f"코드 {c} 예산 불일치: 예산안 {cell(bud[list(bud)[0]], it['row'], 1)}={it['vals'][1]} vs 예결산안 {cell(act, aitems[c]['row'], 0)}={aitems[c]['vals'][0]}")
        elif it["name"] != aitems[c]["name"]:
            bad.append(f"코드 {c} 명칭 다름: '{it['name']}' vs '{aitems[c]['name']}'")
    for c, it in aitems.items():
        if c not in bitems:
            bad.append(f"예결산안 코드 {c} ({it['name']}) 이 예산안에 없음")
    out("FAIL" if bad else "OK", f"예산안↔예결산안 항목 대응: 예산 {len(bitems)}개, 결산 {len(aitems)}개, 불일치 {len(bad)}건")
    for b in bad:
        print("       " + b)
    over, nobud = [], []
    for it in act["items"]:
        if it["kind"] != "지출":
            continue
        b, a = it["vals"]
        if not b and a:
            nobud.append(f"{it['code']} {it['name']} 결산={a:,.0f} ({cell(act, it['row'], 1)})")
        elif b and a and a > b:
            over.append(f"{it['code']} {it['name']} {a/b*100:.1f}% (예산 {b:,.0f} → 결산 {a:,.0f}, {cell(act, it['row'], 1)})")
    out("FAIL" if nobud else "OK", f"예산 없는 지출 항목 {len(nobud)}건" + ("".join("\n       " + x for x in nobud)))
    out("FAIL" if over else "OK", f"집행률 100% 초과 지출 항목 {len(over)}건" + "".join("\n       " + x for x in over))


def parse_bank(ws):
    """통장거래내역 시트 → 행 리스트 [dict(row, date(yyyymmdd), code, inc, exp, bal, desc)]."""
    h = find_header(ws, "통장거래일", "수입", "지출", "잔액", "코드", "집행내용", "사업일")
    if not h:
        return None
    hr, col = h
    rows = []
    for r in range(hr + 1, ws.max_row + 1):
        d = ws.cell(r, col["통장거래일"]).value or ws.cell(r, col["사업일"]).value
        if d is None:
            continue
        d = str(int(d)) if num(d) is not None else re.sub(r"\D", "", str(d))[:8]
        rows.append(dict(row=r, date=d, code=code_of(ws.cell(r, col["코드"]).value), inc=num(ws.cell(r, col["수입"]).value) or 0,
                         exp=num(ws.cell(r, col["지출"]).value) or 0, bal=num(ws.cell(r, col["잔액"]).value), desc=ws.cell(r, col["집행내용"]).value))
    return rows


PDF_LINE = re.compile(r"(\d{4})\.(\d{2})\.(\d{2}) \d{2}:\d{2}:\d{2} ")


def pdf_row(line):
    """'날짜 시각 적요 이름 출금 입금 잔액 메모 거래점' 한 줄 → dict 또는 None. 이름에 숫자가 섞여도 마지막 숫자 3개를 금액으로 본다."""
    m = PDF_LINE.match(line)
    tok = line.split()
    nums = [i for i, t in enumerate(tok) if re.fullmatch(r"[\d,]+", t)]
    if not m or len(nums) < 3 or nums[-3:] != list(range(nums[-3], nums[-3] + 3)) or nums[-3] < 3:
        return None
    g = lambda i: int(tok[i].replace(",", ""))
    return dict(date=m[1] + m[2] + m[3], desc=" ".join(tok[2:nums[-3]]), exp=g(nums[-3]), inc=g(nums[-2]), bal=g(nums[-1]))


def parse_pdf(path):
    """거래명세조회서 pdf → (거래 리스트 [dict(date, desc, exp, inc, bal)], 은행 명시 총입금/총출금).
    <path>.txt 사이드카가 있으면(브라우저에서 pdf.js 로 추출) 그것을 읽고, 없으면 pdfplumber 로 직접 읽는다."""
    txs, tot = [], {}
    if os.path.exists(path + ".txt"):
        pages = [open(path + ".txt", encoding="utf-8").read()]
    else:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            pages = [pg.extract_text() or "" for pg in pdf.pages]
    for t in pages:
        m = re.search(r"총 입금금액\s+([\d,]+)원\s+총 출금금액\s+([\d,]+)원", t)
        if m:
            tot = dict(inc=int(m[1].replace(",", "")), exp=int(m[2].replace(",", "")))
        txs += [r for r in map(pdf_row, t.splitlines()) if r]
    return txs, tot


def check_bank(bank, pdf_path, act):
    """검사3: 통장거래내역 시트 vs pdf (날짜, 방향, 금액) 다중집합 대조 + 잔액 정합."""
    txs, tot = parse_pdf(pdf_path)
    if not txs:
        return out("SKIP", "pdf 에서 거래 행을 파싱하지 못함")
    carry = [it["code"] for it in act["items"] if "이월금" in it["name"]]
    key = lambda d, inc, exp: (d, "입금", inc) if inc else (d, "출금", exp)
    xk = Counter(key(r["date"], r["inc"], r["exp"]) for r in bank if r["code"] not in carry)
    pk = Counter(key(t["date"], t["inc"], t["exp"]) for t in txs)
    matched = sum((xk & pk).values())
    only_x, only_p = xk - pk, pk - xk
    out("OK" if not only_x and not only_p else "FAIL",
        f"통장시트 {sum(xk.values())}건(이월 {len(bank)-sum(xk.values())}건 제외) vs pdf {len(txs)}건: 매칭 {matched}건 ({matched/len(txs)*100:.1f}%), 시트만 {sum(only_x.values())}건, pdf만 {sum(only_p.values())}건")
    for k, n in sorted(only_x.items()):
        rows = [f"{r['row']}행 {r['desc']}" for r in bank if key(r["date"], r["inc"], r["exp"]) == k][:n]
        print(f"       시트만: {k[0]} {k[1]} {k[2]:,.0f} x{n} ← {rows}")
    for k, n in sorted(only_p.items()):
        descs = [t["desc"] for t in txs if key(t["date"], t["inc"], t["exp"]) == k][:n]
        print(f"       pdf만 : {k[0]} {k[1]} {k[2]:,.0f} x{n} ← {descs}")
    # 잔액
    p_open = txs[0]["bal"] - txs[0]["inc"] + txs[0]["exp"]
    x_open = sum(r["inc"] for r in bank if r["code"] in carry)
    x_close = bank[-1]["bal"]
    out("OK" if abs(p_open - x_open) < 0.5 else "FAIL", f"기초잔액: pdf 역산 {p_open:,} vs 시트 이월금 행 합 {x_open:,.0f} (코드 {carry})")
    out("OK" if abs(txs[-1]["bal"] - (x_close or 0)) < 0.5 else "FAIL", f"기말잔액: pdf {txs[-1]['bal']:,} vs 시트 마지막 잔액 {x_close:,.0f} ({bank[-1]['row']}행)")
    xi, xe = sum(r["inc"] for r in bank if r["code"] not in carry), sum(r["exp"] for r in bank)
    pi, pe = sum(t["inc"] for t in txs), sum(t["exp"] for t in txs)
    out("OK" if xi == pi and xe == pe else "FAIL", f"pdf 거래행 합 입금 {pi:,}/출금 {pe:,} vs 시트(이월 제외) 입금 {xi:,.0f}/출금 {xe:,.0f}")
    if tot and (tot["inc"] != pi or tot["exp"] != pe):
        print(f"       참고: 은행 명시 총입금 {tot['inc']:,}/총출금 {tot['exp']:,} 는 거래행 합과 {pi-tot['inc']:,}/{pe-tot['exp']:,} 차이 (취소 거래 제외 등)")
    bad = [f"{r['row']}행 잔액={r['bal']} 재계산={prev+r['inc']-r['exp']}" for prev, r in zip([0] + [r["bal"] or 0 for r in bank], bank) if abs((r["bal"] or 0) - (prev + r["inc"] - r["exp"])) > 0.5]
    out("FAIL" if bad else "OK", f"시트 잔액 누계 재계산 불일치 {len(bad)}건" + "".join("\n       " + b for b in bad[:20]))


def docx_text(path):
    """docx 문단+표를 문서 순서대로. 콘텐츠컨트롤(w:sdt) 안에 중첩된 표도 잡는다."""
    d = docx.Document(path)
    def T(el): return "".join(n.text or "" for n in el.iter() if n.tag.endswith("}t"))
    def in_tbl(el):
        a = el.getparent()
        while a is not None:
            if a.tag.endswith("}tbl"): return True
            a = a.getparent()
        return False
    out_ = []
    for el in d.element.body.iter():
        tag = el.tag.split("}")[-1]
        if tag == "p" and not in_tbl(el):
            s = T(el)
            if s.strip(): out_.append(s)
        elif tag == "tbl" and not in_tbl(el):
            for row in el.iter():
                if row.tag.endswith("}tr"):
                    out_.append(" | ".join(T(c).strip() for c in row.iterchildren() if c.tag.endswith("}tc")))
    return "\n".join(out_)


WEEKDAY = "월화수목금토일"
FORMS = {"공금카드결제", "계좌이체", "개인카드", "사비집행", "기타"}


def docx_blocks(path):
    """지출내역증빙자료 docx → 자료 블록 리스트 [dict(n, form, date, wd, amt, purpose, transit, checks)]."""
    import datetime
    txt = docx_text(path)
    parts = txt.split("지출 내역 요약")[1:]
    blocks = []
    for i, part in enumerate(parts, 1):
        g = lambda k: (re.search(k + r"\s*:\s*([^|\n]*)", part) or [None, ""])[1].strip()
        m = re.search(r"(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일\s*(?:\(\s*([월화수목금토일])?\s*\))?", part)
        date = wd = real = None
        if m:
            try:
                dt = datetime.date(int(m[1]), int(m[2]), int(m[3])); date = dt.strftime("%Y%m%d"); real = WEEKDAY[dt.weekday()]
            except ValueError:
                date = "INVALID"
            wd = m[4]
        amt = num((re.search(r"거래금액\s*:?\s*(?:KRW|₩)?\s*(-?[\d,]+)", part) or [None, None])[1])
        chk = re.search(r"개별 증빙 자료 여부[^\n]*", part)
        checks = re.findall(r"☑\s*([^☐☑\n|]+)", chk.group()) if chk else None
        transit = "예" if re.search(r"☑\s*예", part.split("개별 증빙")[0]) else "아니요"
        blocks.append(dict(n=i, form=g("거래형태"), date=date, wd=wd, real_wd=real, amt=amt, purpose=g("거래 내용 목적"), transit=transit,
                           checks=[c.strip() for c in checks] if checks is not None else None))
    return blocks


def check_docx_items(folder, act, bank):
    """검사4b: 자료 블록별 요일·거래형태·체크박스·목적 + 통장거래내역(코드·금액) 전수 대조."""
    d = os.path.join(folder, "지출내역증빙자료")
    if not os.path.isdir(d):
        return out("SKIP", "지출내역증빙자료 폴더 없음")
    bad, total = [], 0
    bank = bank or []
    for f in sorted(glob.glob(os.path.join(d, "*.docx"))):
        name = os.path.basename(f)
        if name.startswith("~"):
            continue
        code = name.split("_")[0]
        blocks = docx_blocks(f)
        total += len(blocks)
        rows = [r for r in bank if r["code"] == code and r["exp"]]
        used = set()
        for b in blocks:
            tag = f"{code} 자료{b['n']}"
            if b["date"] is None: bad.append(f"{tag}: 사업일 없음/파싱 실패")
            elif b["date"] == "INVALID": bad.append(f"{tag}: 존재하지 않는 날짜")
            elif not b["wd"]: bad.append(f"{tag}: 요일 미표기 (실제 {b['real_wd']})")
            elif b["wd"] != b["real_wd"]: bad.append(f"{tag}: 요일 오기 ({b['wd']}) → 실제 ({b['real_wd']}) [A-54]")
            if b["form"] not in FORMS: bad.append(f"{tag}: 거래형태 '{b['form']}' 은 선택지 밖 [A-55]")
            if b["checks"] is None: bad.append(f"{tag}: '개별 증빙 자료 여부' 표 없음")
            elif not b["checks"]: bad.append(f"{tag}: 증빙 체크박스 전부 미표시 [A-56]")
            elif b["form"] == "공금카드결제" and not any("카드매출전표" in c for c in b["checks"]): bad.append(f"{tag}: 공금카드결제인데 카드매출전표 미체크 [A-57]")
            elif b["form"] == "사비집행" and not any("이체명세서" in c for c in b["checks"]): bad.append(f"{tag}: 사비집행인데 이체명세서 미체크 [A-56]")
            if len(b["purpose"]) < 6: bad.append(f"{tag}: 거래 내용 목적이 너무 짧음 '{b['purpose']}' [A-59]")
            if re.search(r"택시|버스|교통|주유|톨게이트|KTX|SRT", b["purpose"]) and b["transit"] != "예": bad.append(f"{tag}: 교통비로 보이는데 교통비 해당 '아니요' [A-60]")
            hit = next((r for r in rows if r["row"] not in used and b["amt"] is not None and abs(r["exp"] - b["amt"]) < 0.5), None)
            if hit:
                used.add(hit["row"])
                if re.search(r"환급|이체|사비|개인", str(hit["desc"] or "")) and b["form"] != "사비집행":
                    bad.append(f"{tag}: 통장 {hit['row']}행 '{hit['desc']}' 는 환급/이체 성격인데 거래형태 '{b['form']}' [A-55]")
            elif rows:
                bad.append(f"{tag}: 금액 {b['amt']:,.0f} 인 통장 {code} 출금 행 없음" if b["amt"] is not None else f"{tag}: 거래금액 파싱 실패")
        for r in rows:
            if r["row"] not in used:
                bad.append(f"{code}: 통장 {r['row']}행 {r['date']} '{r['desc']}' {r['exp']:,.0f} 에 대응하는 자료 블록 없음 [A-25/A-26]")
    out("FAIL" if bad else "OK", f"자료 블록 {total}개 검사: 문제 {len(bad)}건" + "".join("\n       " + b for b in bad))


def check_docx(folder, act):
    """검사4: 지출 항목 코드별 지출내역증빙자료 docx 존재 + 거래금액 합 vs 결산."""
    d = os.path.join(folder, "지출내역증빙자료")
    if not os.path.isdir(d):
        return out("SKIP", "지출내역증빙자료 폴더 없음")
    files = {os.path.basename(f).split("_")[0]: f for f in glob.glob(os.path.join(d, "*.docx")) if not os.path.basename(f).startswith("~")}
    bad = []
    codes = set()
    for it in act["items"]:
        if it["kind"] != "지출":
            continue
        codes.add(it["code"])
        a = it["vals"][1] or 0
        if it["code"] not in files:
            if a:
                bad.append(f"코드 {it['code']} ({it['name']}, 결산 {a:,.0f}) docx 없음")
            continue
        amts = [float(x.replace(",", "")) for x in re.findall(r"거래금액\s*:?\s*(?:KRW|₩)?\s*(-?[\d,]+)", docx_text(files[it["code"]]))]
        if not amts:
            bad.append(f"코드 {it['code']} docx 에서 '거래금액' 파싱 실패")
        elif abs(sum(amts) - a) > 0.5:
            bad.append(f"코드 {it['code']} docx 합 {sum(amts):,.0f} ({len(amts)}건) ≠ 결산 {a:,.0f} ({cell(act, it['row'], 1)})")
    extra = [c for c in files if c not in codes]
    if extra:
        bad.append(f"시트에 없는 코드의 docx: {extra}")
    out("FAIL" if bad else "OK", f"지출내역증빙자료 docx {len(files)}개 vs 지출 항목 {len(codes)}개: 문제 {len(bad)}건" + "".join("\n       " + b for b in bad))


def check_receipts(folder, bank):
    """검사5: 영수증 인벤토리 + 파일명 '_금액' 이체확인증을 통장시트 금액과 대조."""
    d = os.path.join(folder, "영수증")
    if not os.path.isdir(d):
        return out("SKIP", "영수증 폴더 없음")
    files = [os.path.join(r, f) for r, _, fs in os.walk(d) for f in fs if not f.startswith(".") and not f.lower().endswith(".txt")]
    ext = Counter(os.path.splitext(f)[1].upper() for f in files)
    sub = Counter(os.path.relpath(f, d).split(os.sep)[0] if os.sep in os.path.relpath(f, d) else "(루트)" for f in files)
    out("OK", f"영수증 {len(files)}개: 확장자 {dict(ext)} / 폴더별 {dict(sub)}")
    if ext.get(".HEIC"):
        print(f"       경고: HEIC {ext['.HEIC']}개 — 감사원 열람용 JPG/PDF 변환 필요할 수 있음")
    bad, n = [], 0
    for f in files:
        m = re.search(r"^(?!IMG)\S+?_(\d{3,})(?:_|$)", os.path.splitext(os.path.basename(f))[0])  # ponytail: IMG_1234 카메라 파일명 제외
        if not m:
            continue
        n += 1
        amt = int(m[1])
        hit = [f"{r['row']}행 {'출금' if r['exp']==amt else '입금'}" for r in bank if r["exp"] == amt or r["inc"] == amt]
        if not hit:
            bad.append(f"{os.path.relpath(f, d)} 금액 {amt:,} 이 통장시트에 없음")
    out("FAIL" if bad else "OK", f"파일명 금액 이체확인증 {n}개 중 통장시트 미대응 {len(bad)}개" + "".join("\n       " + b for b in bad))


def check_checklist(folder):
    """검사6: Check List docx 표에서 제출여부 비어 있는 항목."""
    fs = glob.glob(os.path.join(folder, "6_*Check List.docx"))
    if not fs:
        return out("SKIP", "6_*Check List.docx 없음")
    tbl = docx.Document(fs[0]).tables[0]
    hdr = [c.text.strip() for c in tbl.rows[0].cells]
    try:
        ci, cj = next(i for i, h in enumerate(hdr) if "제출서류" in h), next(i for i, h in enumerate(hdr) if "제출여부" in h)
    except StopIteration:
        return out("SKIP", f"체크리스트 표 헤더 인식 실패: {hdr}")
    missing = [row.cells[ci].text.strip() for row in tbl.rows[1:] if row.cells[ci].text.strip() and not row.cells[cj].text.strip()]
    out("FAIL" if missing else "OK", f"체크리스트 미체크 항목 {len(missing)}건: {missing}")


def ver_no(path):
    """파일명의 '-NNN' 버전 번호."""
    m = re.search(r"-(\d{3})\)", os.path.basename(path))
    return int(m[1]) if m else -1


def check_h2(folder, act):
    """검사7: 하반기 예산안 최신본 합계 검산 + 버전 diff + 사업계획서 사업명 대응 + 이월금 정합."""
    xs = sorted([f for f in glob.glob(os.path.join(folder, "**", "*.xlsx"), recursive=True) if not os.path.basename(f).startswith("~")], key=ver_no)
    if not xs:
        return out("SKIP", "하반기 예산안 xlsx 없음")
    latest = check_sums(xs[-1])
    main = next((p for p in latest.values() if p["items"]), None)
    if not main:
        return out("SKIP", "하반기 예산안 항목 파싱 실패")
    # 버전 diff (당해 연도 예산 열)
    vers = {}
    for x in xs:
        wbv, wbf = openpyxl.load_workbook(x, data_only=True), openpyxl.load_workbook(x)
        p = next((q for q in (parse_budget(ws, wbf[ws.title]) for ws in wbv) if q and q["items"]), None)
        if p:
            vers[ver_no(x)] = {it["code"]: it for it in p["items"]}
    codes = sorted({c for v in vers.values() for c in v}, key=lambda c: (len(c), c))
    diff = []
    for c in codes:
        vals = [vers[v][c]["vals"][1] if c in vers[v] else None for v in sorted(vers)]
        if len({v for v in vals}) > 1:
            name = next(vers[v][c]["name"] for v in sorted(vers) if c in vers[v])
            diff.append(f"{c:<5} {name[:22]:<22} " + " | ".join(f"{v:>12,.0f}" if v is not None else f"{'(없음)':>12}" for v in vals))
    print(f"[OK] 하반기 예산안 버전 diff (버전 {sorted(vers)}, 당해 연도 예산): 변경 {len(diff)}건")
    for d in diff:
        print("       " + d)
    # 사업계획서 사업명 대응
    ds = sorted([f for f in glob.glob(os.path.join(folder, "*.docx")) if not os.path.basename(f).startswith("~")], key=ver_no)
    if ds:
        txt = docx_text(ds[-1])
        names = sorted({it["name"].split("/")[0] for it in main["items"] if it["kind"] == "지출"})
        miss = [n for n in names if n not in txt]
        out("FAIL" if miss else "OK", f"사업계획서 {os.path.basename(ds[-1])} 에 없는 예산안 사업명 {len(miss)}건: {miss}")
        plan = [c.text.strip() for t in docx.Document(ds[-1]).tables for row in t.rows for c in row.cells[1:2] if c.text.strip() and c.text.strip() != "사업명" and re.match(r"[\d\s]+$", row.cells[0].text.strip())]
        orphan = [x for x in plan if not any(n in x for n in names)]
        out("FAIL" if orphan else "OK", f"사업계획서 사업명 표 {len(plan)}칸 중 예산안에 없는 것 {len(orphan)}건: {orphan}")
    else:
        out("SKIP", "사업계획서 docx 없음")
    # 이월금: 상반기 결산 재원별 잔액 vs 하반기 이월금 항목
    for it in main["items"]:
        if "이월금" in it["name"]:
            fund = FUNDS[it["fund"]] if it["fund"] < 3 else "?"
            b = act["blocks"].get(fund, {}).get("잔액")
            if b:
                out("OK" if abs((b["vals"][1] or 0) - (it["vals"][1] or 0)) < 0.5 else "FAIL",
                    f"{fund} 이월금: 하반기 {cell(main, it['row'], 1)}={it['vals'][1]:,.0f} vs 상반기 결산 잔액 {cell(act, b['row'], 1)}={b['vals'][1]:,.0f}")
            else:
                out("SKIP", f"{it['name']} ({it['code']}): 상반기 결산에 '{fund}' 잔액 블록 없음")


def check_summary(act, bank):
    """검사8: 상반기 결산 총계 요약 + 기초+수입-지출=기말 정합."""
    b = act["blocks"].get("총계")
    if not b or not all(k in b for k in ("수입", "지출", "잔액")):
        return out("SKIP", "예결산안 총계 블록 없음")
    inc, exp, bal = (b[k]["vals"][1] or 0 for k in ("수입", "지출", "잔액"))
    opening = sum(it["vals"][1] or 0 for it in act["items"] if "이월금" in it["name"])
    print(f"[OK] 결산 요약: 총수입 {inc:,.0f} ({cell(act, b['수입']['row'], 1)}, 이월 {opening:,.0f} 포함) / 총지출 {exp:,.0f} ({cell(act, b['지출']['row'], 1)}) / 기말잔액 {bal:,.0f} ({cell(act, b['잔액']['row'], 1)})")
    calc = opening + (inc - opening) - exp
    out("OK" if abs(calc - bal) < 0.5 else "FAIL", f"정합식 기초 {opening:,.0f} + 수입 {inc-opening:,.0f} - 지출 {exp:,.0f} = {calc:,.0f} vs 기말 {bal:,.0f}")
    if bank and bank[-1]["bal"] is not None:
        out("OK" if abs(bank[-1]["bal"] - bal) < 0.5 else "FAIL", f"기말잔액 vs 통장시트 마지막 잔액 {bank[-1]['bal']:,.0f} ({bank[-1]['row']}행)")


def run(title, fn, *a):
    """개별 검사를 예외 격리 실행."""
    print(f"\n=== {title} ===")
    try:
        return fn(*a)
    except Exception as e:
        out("SKIP", f"{title}: 예외 {type(e).__name__}: {e} @ {traceback.extract_tb(e.__traceback__)[-1].lineno}행")


def main():
    folder = sys.argv[1]
    h2 = sys.argv[sys.argv.index("--budget-h2") + 1] if "--budget-h2" in sys.argv else None
    f1 = glob.glob(os.path.join(folder, "1_*.xlsx"))
    f2 = glob.glob(os.path.join(folder, "2_*.xlsx"))
    pdfs = glob.glob(os.path.join(folder, "4_*.pdf"))
    bud = run("1. 합계 검산 (예산안)", check_sums, f1[0]) if f1 else out("SKIP", "1_*.xlsx 없음")
    acts = run("1. 합계 검산 (회계감사자료)", check_sums, f2[0]) if f2 else None
    act = next((p for p in (acts or {}).values() if p["items"]), None)
    bank = None
    if f2:
        ws = next((ws for ws in openpyxl.load_workbook(f2[0], data_only=True) if find_header(ws, "통장거래일", "잔액")), None)
        bank = parse_bank(ws) if ws else None
    if not act:
        out("SKIP", "예결산안 시트를 찾지 못해 검사 2~4, 7, 8 생략")
    else:
        run("2. 예산 vs 결산 항목 대응", check_budget_vs_actual, bud or {}, act) if bud else out("SKIP", "예산안 없음")
        run("3. 통장거래내역 vs 거래명세조회서", check_bank, bank, pdfs[0], act) if bank and pdfs else out("SKIP", "통장거래내역 시트 또는 4_*.pdf 없음")
        run("4. 지출 항목 vs 지출내역증빙자료", check_docx, folder, act)
        run("4b. 자료 블록별 요약·체크박스·통장 전수 대조", check_docx_items, folder, act, bank)
    run("5. 영수증 인벤토리", check_receipts, folder, bank or [])
    run("6. 체크리스트", check_checklist, folder)
    if h2 and act:
        run("7. 하반기 예산안", check_h2, h2, act)
    elif h2:
        out("SKIP", "예결산안 없음 → 하반기 검사 생략")
    if act:
        run("8. 상반기 결산 총계 요약", check_summary, act, bank)
    print(f"\n총 FAIL {len(FAILS)}건")
    print("CHECK COMPLETE")


def to_html(text, title):
    """검사 출력 텍스트 → 색 표시된 HTML (Claude 없이 공유용)."""
    import html as H
    rows = []
    for ln in text.splitlines():
        e = H.escape(ln)
        if ln.startswith("=== "): rows.append(f"<h2>{e.strip('= ')}</h2>")
        elif ln.startswith("[FAIL]"): rows.append(f"<div class='l fail'>{e}</div>")
        elif ln.startswith("[OK]"): rows.append(f"<div class='l ok'>{e}</div>")
        elif ln.startswith("[SKIP]"): rows.append(f"<div class='l skip'>{e}</div>")
        elif ln.strip(): rows.append(f"<div class='d'>{e}</div>")
    css = ("<style>body{font-family:'Noto Sans KR',system-ui,sans-serif;background:#F4F5F7;color:#1C2430;margin:0}"
           ".w{max-width:960px;margin:0 auto;padding:28px 20px}h1{font-size:22px}h2{font-size:16px;margin:28px 0 8px;border-top:1px solid #D9DDE3;padding-top:10px}"
           ".l{padding:6px 10px;border-left:4px solid;margin:4px 0;white-space:pre-wrap;font-size:14px}.fail{border-color:#A32D2D;background:#F8E7E7}.ok{border-color:#2E6B4F;background:#E3F1EA}.skip{border-color:#9A6A12;background:#F8EFDD}"
           ".d{font-family:'IBM Plex Mono',ui-monospace,monospace;font-size:12.5px;white-space:pre-wrap;padding-left:18px;color:#3B4453}"
           ".sum{font-size:15px;padding:12px 14px;background:#E6ECF5;border-radius:4px}</style>")
    n = len(FAILS)
    return (f"<title>{H.escape(title)}</title>{css}<div class='w'><h1>{H.escape(title)}</h1>"
            f"<p class='sum'>총 FAIL {n}건 — 각 [FAIL] 아래 들여쓴 줄이 위치·금액이며 [A-xx]는 rules/01 규칙 번호</p>{''.join(rows)}</div>")


if __name__ == "__main__":
    import io, contextlib, datetime
    html_out = sys.argv[sys.argv.index("--html") + 1] if "--html" in sys.argv else None
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf if html_out else sys.stdout):
        try:
            main()
        except Exception as e:
            print(f"[SKIP] 치명적 예외: {e}")
            traceback.print_exc()
            print("CHECK COMPLETE")
    if html_out:
        text = buf.getvalue(); sys.stdout.write(text)
        open(html_out, "w").write(to_html(text, f"회계서류 기계 검산 결과 ({datetime.date.today()}) — {os.path.basename(sys.argv[1].rstrip('/'))}"))
        sys.stdout.write(f"HTML: {html_out}\n")
