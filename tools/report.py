#!/usr/bin/env python3
"""reviews/_summary_<날짜>.md + draft_감사원.md + draft_총학.md → reviews/<날짜>_검토보고서.md
사용: python3 tools/report.py 2026-09-03"""
import re, sys, pathlib
ROOT = pathlib.Path(__file__).resolve().parent.parent / "reviews"
date = sys.argv[1]
def demote(md):  # 초안의 '## ' 를 한 단계 내림 (최종 보고서에서 '## N.' 은 대상 구분용)
    return re.sub(r'^(#{1,4}) ', lambda m: '#' + m.group(1) + ' ', md, flags=re.M)
def split_sections(md):  # '## ' 기준으로 (제목, 본문) 리스트
    parts = re.split(r'^(?=## )', md, flags=re.M)
    return [(p.splitlines()[0], p) for p in parts if p.startswith('## ')]
summary = (ROOT / f"_summary_{date}.md").read_text()
a = (ROOT / "draft_감사원.md").read_text()
b = (ROOT / "draft_총학.md").read_text()
bs = split_sections(b)
pick = lambda pred: ''.join(body for title, body in bs if pred(title))
sec2 = pick(lambda t: t.startswith('## 1'))                       # 1. 결산, 1b. 사업보고서
sec3 = pick(lambda t: t.startswith('## 2') or t.startswith('## 3'))  # 하반기 예산안·사업계획서
sec4 = pick(lambda t: t[3:4].isdigit() and int(t[3:4]) >= 4)       # 교차정합·재검산·판정표·보완제안
out = f"""# 기계공학과 학생회 회계서류 검토보고서 ({date})

{summary}

---
## 1. 감사원 제출 자료 — 2026 상반기 (작성중)
{demote(a.split('\n', 1)[1] if a.startswith('# ') else a)}

---
## 2. 총학 제출 — 2026 상반기 결산·사업보고서
{demote(sec2)}

---
## 3. 총학 제출 — 2026 하반기 예산안·사업계획서
{demote(sec3)}

---
## 4. 총학 교차 정합·재검산·규칙별 판정·규칙 보완 제안
{demote(sec4)}
"""
(ROOT / f"{date}_검토보고서.md").write_text(out)
print("written", ROOT / f"{date}_검토보고서.md", len(out), "chars")
