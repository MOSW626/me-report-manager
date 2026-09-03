#!/usr/bin/env python3
"""증빙 사진 판독 — 지출내역증빙자료 pdf/docx 의 첨부 사진(영수증·전표·이체확인증)을 Claude 에 보여 주고 블록 정보·통장·거래명세조회서와 대조.
사용: python3 tools/vision.py <폴더|묶음zip> [--model claude-opus-5] [--out reviews/vision_<날짜>.md] [--dry-run] [--codes 401,608]
키: ANTHROPIC_API_KEY 환경변수. --dry-run 은 API 없이 작업 목록·이미지 수만 보여준다."""
import sys, os, json, base64, io, datetime, contextlib
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import check

MAX_IMG = 40  # 요청당 이미지 수 상한 (블록 단위로 끊는다; API 한도 100)


def to_jpeg(name, data):
    """docx 미디어/영수증 파일 → (media_type, bytes). PIL 로 JPEG 통일, 너무 크면 축소. 못 읽으면 None."""
    try:
        from PIL import Image
        im = Image.open(io.BytesIO(data)); im.thumbnail((1400, 1400)); buf = io.BytesIO()
        im.convert("RGB").save(buf, "JPEG", quality=82); return "image/jpeg", buf.getvalue()
    except Exception:
        return None


def build_requests(jobs, codes=None):
    """작업 → [(job, chunk_blocks, [content blocks])]. 이미지 앞에 '블록 n / 페이지 p' 텍스트."""
    reqs = []
    for job in jobs:
        if job["kind"] == "evidence":
            if codes and job["code"] not in codes:
                continue
            if job["notext"]:
                # 텍스트 없는 pdf 도 페이지 전체를 보여 줄 수는 있으나 블록 경계를 모름 → 페이지 전부를 한 블록(n=0)으로
                n = len(check.pdf_pages(job["path"])) if job["path"].lower().endswith(".pdf") else 0
                job["blocks"] = [dict(n=-(i // 10 + 1), date=None, wd=None, form="?", amt=None, purpose="(텍스트 없는 pdf — 블록 경계 모름, 페이지 묶음)", checks=None, pages=list(range(i + 1, min(i + 10, n) + 1))) for i in range(0, n, 10)]
            chunk, imgs = [], []
            def flush():
                if chunk:
                    meta = [{k: b.get(k) for k in ("n", "date", "wd", "form", "amt", "purpose", "checks")} for b in chunk]
                    reqs.append((job, list(chunk), [{"type": "text", "text": "블록 목록(JSON): " + json.dumps(meta, ensure_ascii=False)}] + imgs))
                chunk.clear(); imgs.clear()
            for b in job["blocks"]:
                items = []
                for name, mt, data in check.block_images(job["path"], b):
                    j = to_jpeg(name, data)
                    if j: items.append((f"블록 {b['n']} / 이미지 {name}", j[0], j[1]))
                if imgs and sum(1 for x in imgs if x["type"] == "image") + len(items) > MAX_IMG:
                    flush()
                chunk.append(b)
                for label, mt, data in items:
                    imgs.append({"type": "text", "text": label})
                    imgs.append({"type": "image", "source": {"type": "base64", "media_type": mt, "data": base64.standard_b64encode(data).decode()}})
            flush()
        else:  # receipts
            files = job["files"]
            for i in range(0, len(files), MAX_IMG):
                content = [{"type": "text", "text": "영수증 폴더 파일들. 각 이미지 앞 텍스트가 파일명이다."}]
                for f in files[i:i + MAX_IMG]:
                    srcs = check.pdf_block_images(f["path"], [1])[:3] if f["path"].lower().endswith(".pdf") else [(f["file"], "", open(f["path"], "rb").read())]
                    for name, _, data in srcs:
                        j = to_jpeg(name, data)
                        if j:
                            content += [{"type": "text", "text": f["file"]}, {"type": "image", "source": {"type": "base64", "media_type": j[0], "data": base64.standard_b64encode(j[1]).decode()}}]
                reqs.append((job, files[i:i + MAX_IMG], content))
    return reqs


def call(client, model, system, content, schema):
    kw = dict(model=model, max_tokens=16000, system=system, messages=[{"role": "user", "content": content}],
              output_config={"format": {"type": "json_schema", "schema": schema}})
    try:
        resp = client.beta.messages.create(betas=["server-side-fallback-2026-07-01"], fallbacks="default", **kw)
    except Exception as e:  # fallbacks 미지원 환경이면 일반 호출
        if "fallback" not in str(e).lower(): raise
        resp = client.messages.create(**kw)
    if resp.stop_reason == "refusal":
        raise RuntimeError("모델이 응답을 거부함 (refusal)")
    text = next(b.text for b in resp.content if b.type == "text")
    return json.loads(text), resp.usage


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    opt = lambda k, d=None: sys.argv[sys.argv.index(k) + 1] if k in sys.argv else d
    model, dry = opt("--model", "claude-opus-5"), "--dry-run" in sys.argv
    codes = set(opt("--codes", "").split(",")) - {""}
    root = [a for a in args if os.path.exists(a) and a != opt("--model") and a != opt("--out") and a != opt("--codes")]
    if not root:
        print(__doc__); return
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        check.run_all(root)  # INV·통장·거래명세 채우기 (기계 검사 출력은 버림)
    check.FINDINGS.clear()
    jobs = check.vision_jobs()
    reqs = build_requests(jobs, codes)
    n_img = sum(1 for _, _, c in reqs for x in c if x["type"] == "image")
    print(f"작업 {len(reqs)}건 (코드 {len([j for j in jobs if j['kind']=='evidence'])}개, 영수증 파일 {sum(len(j['files']) for j in jobs if j['kind']=='receipts')}개), 이미지 {n_img}장, 모델 {model}")
    if dry:
        for job, chunk, c in reqs:
            print(f"  {job.get('code', '영수증')}: 블록 {[b['n'] for b in chunk] if job['kind']=='evidence' else len(chunk)} 이미지 {sum(1 for x in c if x['type']=='image')}장")
        return
    import anthropic
    client = anthropic.Anthropic()
    results, merged, usage_in, usage_out = [], {}, 0, 0
    for job, chunk, content in reqs:
        label = job.get("code", "영수증")
        print(f"  → {label} ({sum(1 for x in content if x['type']=='image')}장) …", end="", flush=True)
        try:
            data, usage = call(client, model, check.vision_prompt(job["kind"]), content, check.VISION_SCHEMA if job["kind"] == "evidence" else check.RECEIPTS_SCHEMA)
        except Exception as e:
            print(f" 실패: {e}"); continue
        usage_in += usage.input_tokens; usage_out += usage.output_tokens
        print(f" 완료 (입력 {usage.input_tokens:,} / 출력 {usage.output_tokens:,} 토큰)")
        if job["kind"] == "evidence":
            merged.setdefault(job["code"], dict(code=job["code"], blocks=[]))["blocks"] += data.get("blocks", [])
        else:
            merged.setdefault("__receipts__", dict(kind="receipts", files=[]))["files"] += data.get("files", [])
    results = list(merged.values())
    md = check.vision_eval(results)
    out = opt("--out", f"reviews/vision_{datetime.date.today()}.md")
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    open(out, "w").write(md + f"\n\n---\n모델 {model}, 입력 {usage_in:,} / 출력 {usage_out:,} 토큰\n")
    json.dump(results, open(out[:-3] + ".json", "w"), ensure_ascii=False, indent=1)
    print(f"\n{md.split(chr(10))[2]}\n저장: {out} (원 응답 {out[:-3]}.json)")


if __name__ == "__main__":
    main()
