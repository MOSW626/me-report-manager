#!/usr/bin/env python3
"""reviews/*.md → 공유용 HTML (인쇄·카톡 링크용). 사용: python3 tools/md2html.py <md> [<out.html>]
규칙 ID [A-xx]/[B-xx] 는 배지로, '심각도 1/2/3' 섹션은 색 띠로 표시."""
import re, sys, pathlib, html, markdown
src = pathlib.Path(sys.argv[1]); out = pathlib.Path(sys.argv[2]) if len(sys.argv) > 2 else src.with_suffix('.html')
md = src.read_text()
title = re.match(r'#\s+(.*)', md).group(1).strip()
body = markdown.markdown(md, extensions=['tables', 'sane_lists', 'toc'], extension_configs={'toc': {'toc_depth': '2'}})
body = re.sub(r'\[([AB]-\d{2,3})\]', r'<span class="rule">\1</span>', body)
body = re.sub(r'<h2([^>]*)>(2-1\.[^<]*)', r'<h2\1 class="sev sev1">\2', body)
body = re.sub(r'<h2([^>]*)>(2-2\.[^<]*)', r'<h2\1 class="sev sev2">\2', body)
body = re.sub(r'<h2([^>]*)>(2-3\.[^<]*)', r'<h2\1 class="sev sev3">\2', body)
body = body.replace('<table>', '<div class="tw"><table>').replace('</table>', '</table></div>')
toc = re.findall(r'<h2 id="([^"]+)"[^>]*>(.*?)</h2>', body)
nav = ''.join(f'<a href="#{i}">{re.sub("<[^>]+>","",t)}</a>' for i, t in toc)
css = """
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Serif+KR:wght@600;700&family=Noto+Sans+KR:wght@400;500;700&family=IBM+Plex+Mono:wght@400;500&display=swap">
<style>
:root{--bg:#F4F5F7;--paper:#FFFFFF;--ink:#1C2430;--muted:#5C6675;--line:#D9DDE3;--accent:#2F4E7A;--accent-soft:#E6ECF5;
 --sev1:#A32D2D;--sev1-soft:#F8E7E7;--sev2:#9A6A12;--sev2-soft:#F8EFDD;--sev3:#2E6B4F;--sev3-soft:#E3F1EA;--code:#EEF0F3;
 --serif:"Noto Serif KR",serif;--sans:"Noto Sans KR",system-ui,sans-serif;--mono:"IBM Plex Mono",ui-monospace,monospace}
@media (prefers-color-scheme: dark){:root:not([data-theme="light"]){--bg:#121821;--paper:#1A212C;--ink:#E4E8EE;--muted:#9AA5B4;--line:#2C3644;--accent:#8FB0E0;--accent-soft:#1F2C3F;
 --sev1:#F08A8A;--sev1-soft:#3A1F22;--sev2:#E8B95C;--sev2-soft:#3A2F17;--sev3:#7FCBA4;--sev3-soft:#17301F;--code:#232C39}}
:root[data-theme="dark"]{--bg:#121821;--paper:#1A212C;--ink:#E4E8EE;--muted:#9AA5B4;--line:#2C3644;--accent:#8FB0E0;--accent-soft:#1F2C3F;
 --sev1:#F08A8A;--sev1-soft:#3A1F22;--sev2:#E8B95C;--sev2-soft:#3A2F17;--sev3:#7FCBA4;--sev3-soft:#17301F;--code:#232C39}
body{background:var(--bg);color:var(--ink);font-family:var(--sans);font-size:15px;line-height:1.7;margin:0}
.wrap{max-width:880px;margin:0 auto;padding:0 20px 80px}
.sheet{background:var(--paper);border:1px solid var(--line);padding:40px 44px;margin-top:20px}
@media (max-width:640px){.sheet{padding:24px 18px}}
h1{font-family:var(--serif);font-size:26px;line-height:1.35;margin:0 0 18px;text-wrap:balance;letter-spacing:-.01em}
h2{font-family:var(--serif);font-size:19px;margin:44px 0 14px;padding-top:14px;border-top:1px solid var(--line);text-wrap:balance}
h3{font-size:16px;margin:26px 0 8px;font-weight:700}
h4{font-size:14px;margin:16px 0 4px;color:var(--muted);font-weight:700;letter-spacing:.02em}
h2.sev{border-top:none;padding:10px 14px;border-left:5px solid}
h2.sev1{border-color:var(--sev1);background:var(--sev1-soft)}h2.sev2{border-color:var(--sev2);background:var(--sev2-soft)}h2.sev3{border-color:var(--sev3);background:var(--sev3-soft)}
p,li{max-width:72ch}
ul,ol{padding-left:1.3em}li{margin:.35em 0}li>ul{margin-top:.2em}
code{font-family:var(--mono);font-size:.86em;background:var(--code);padding:1px 5px;border-radius:3px}
.rule{font-family:var(--mono);font-size:.8em;font-weight:500;color:var(--accent);background:var(--accent-soft);padding:1px 6px;border-radius:3px;margin-right:2px;white-space:nowrap}
.tw{overflow-x:auto;margin:12px 0}table{border-collapse:collapse;font-size:13px;min-width:100%}
th,td{border:1px solid var(--line);padding:6px 9px;text-align:left;vertical-align:top;font-variant-numeric:tabular-nums}
th{background:var(--accent-soft);font-weight:700;white-space:nowrap}
blockquote{margin:0 0 20px;padding:10px 16px;border-left:3px solid var(--accent);color:var(--muted);background:var(--accent-soft)}
hr{border:0;border-top:1px solid var(--line);margin:30px 0}
nav.toc{position:sticky;top:0;background:var(--bg);padding:10px 0 12px;border-bottom:1px solid var(--line);display:flex;gap:6px 14px;flex-wrap:wrap;font-size:12.5px;z-index:2}
nav.toc a{color:var(--muted);text-decoration:none;white-space:nowrap}nav.toc a:hover,nav.toc a:focus{color:var(--accent);outline:none;text-decoration:underline}
.meta{font-size:12.5px;color:var(--muted);margin-top:40px}
@media print{nav.toc{display:none}.sheet{border:none;padding:0}body{background:#fff;color:#000}}
</style>"""
doc = f"<title>{html.escape(title)}</title>{css}<div class='wrap'><nav class='toc'>{nav}</nav><div class='sheet'>{body}<p class='meta'>생성: tools/md2html.py · 원본 {html.escape(src.name)}</p></div></div>"
out.write_text(doc); print("written", out, len(doc))
