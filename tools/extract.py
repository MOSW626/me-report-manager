#!/usr/bin/env python3
"""database/ 아래 pdf/docx/xlsx/pptx 를 텍스트로 뽑아 extracted/ 에 같은 경로로 저장.
이미 최신이면 건너뜀. 이미지(HEIC/jpg/png)는 목록만 남김. 사용: python3 tools/extract.py [--force]"""
import sys, subprocess, pathlib, zipfile, io
ROOT = pathlib.Path(__file__).resolve().parent.parent
SRC, OUT = ROOT / "database", ROOT / "extracted"
FORCE = "--force" in sys.argv

def docx_text(p):
    """문단·표를 문서 순서대로. 표는 콘텐츠컨트롤(w:sdt) 안에 중첩돼도 잡는다."""
    import docx
    d = docx.Document(p); out = []
    def T(el): return ''.join(n.text or '' for n in el.iter() if n.tag.endswith('}t'))
    def in_tbl(el):
        a = el.getparent()
        while a is not None:
            if a.tag.endswith('}tbl'): return True
            a = a.getparent()
        return False
    for el in d.element.body.iter():
        tag = el.tag.split('}')[-1]
        if tag == 'p' and not in_tbl(el):
            t = T(el)
            if t.strip(): out.append(t)
        elif tag == 'tbl' and not in_tbl(el):
            for row in el.iter():
                if row.tag.endswith('}tr'):
                    out.append(' | '.join(T(c).strip() for c in row.iterchildren() if c.tag.endswith('}tc')))
            out.append('')
    return '\n'.join(out)

def xlsx_text(p):
    import openpyxl
    wb = openpyxl.load_workbook(p, data_only=True); out = []
    for ws in wb.worksheets:
        out.append(f"=== SHEET: {ws.title} (dims {ws.dimensions}) ===")
        for row in ws.iter_rows():
            vals = [(c.coordinate, c.value) for c in row if c.value not in (None, '')]
            if vals: out.append(' | '.join(f"{k}={v}" for k, v in vals))
    # formulas too (for sum checks)
    wb2 = openpyxl.load_workbook(p, data_only=False)
    fl = []
    for ws in wb2.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith('='):
                    fl.append(f"{ws.title}!{c.coordinate}: {c.value}")
    if fl: out += ["", "=== FORMULAS ==="] + fl
    return '\n'.join(out)

def pdf_text(p):
    r = subprocess.run(["pdftotext", "-layout", str(p), "-"], capture_output=True, text=True)
    t = r.stdout
    if len(t.strip()) < 50:  # scanned pdf -> note
        t += "\n[extract.py] 텍스트 거의 없음 — 스캔/이미지 PDF 가능성. 페이지수 확인 필요.\n"
    return t

def pptx_text(p):
    from pptx import Presentation
    out = []
    for i, s in enumerate(Presentation(p).slides, 1):
        out.append(f"--- slide {i} ---")
        for sh in s.shapes:
            if sh.has_text_frame: out.append(sh.text_frame.text)
    return '\n'.join(out)

def zip_list(p):
    """목록 + zip 안 pdf/docx 본문 (최종 제출 3_·5_ zip 은 pdf 만 들어 있으므로 여기서 읽는다)."""
    import tempfile
    out = []
    with zipfile.ZipFile(p) as z:
        for i in z.infolist():
            try: name = i.filename.encode('cp437').decode('utf8')
            except (UnicodeEncodeError, UnicodeDecodeError): name = i.filename
            out.append(f"{name}\t{i.file_size}")
            ext = pathlib.Path(name).suffix.lower()
            if ext in ('.pdf', '.docx', '.xlsx', '.zip') and '__MACOSX' not in name:
                tmp = pathlib.Path(tempfile.mkdtemp()) / pathlib.Path(name).name
                tmp.write_bytes(z.read(i))
                out.append(f"\n=== MEMBER: {name} ===\n" + HANDLERS[ext](tmp))
    return '\n'.join(out)

HANDLERS = {'.docx': docx_text, '.xlsx': xlsx_text, '.pdf': pdf_text, '.pptx': pptx_text, '.zip': zip_list}
IMG = {'.heic', '.jpg', '.jpeg', '.png'}

def main():
    done = skipped = failed = 0; images = []
    for p in sorted(SRC.rglob('*')):
        if not p.is_file() or p.name.startswith('.') or p.name.startswith('~$'): continue
        rel = p.relative_to(SRC); ext = p.suffix.lower()
        if ext in IMG: images.append(str(rel)); continue
        h = HANDLERS.get(ext)
        if not h: continue
        o = OUT / rel.parent / (rel.name + '.txt'); o.parent.mkdir(parents=True, exist_ok=True)
        if not FORCE and o.exists() and o.stat().st_mtime >= p.stat().st_mtime: skipped += 1; continue
        try:
            o.write_text(h(p)); done += 1
        except Exception as e:
            o.write_text(f"[extract.py FAILED] {e}"); failed += 1; print("FAIL", rel, e)
    (OUT / "_image_inventory.txt").write_text('\n'.join(images))
    print(f"extracted={done} skipped={skipped} failed={failed} images={len(images)}")

if __name__ == '__main__':
    main()
