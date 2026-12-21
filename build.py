#!/usr/bin/env python3
"""도재우 홈페이지 생성기

content.xlsx 한 파일을 읽어 site/ 폴더에 정적 홈페이지(index.html, sitemap.xml, robots.txt)를 만듭니다.
사용법:  python build.py            (content.xlsx -> site/)
        python build.py content.xlsx .   (저장소 맨 위에 바로 생성, GitHub Pages용)
필요한 것: Python 3.9+ 와 openpyxl  (pip install openpyxl)
"""
import datetime as dt
import html
import json
import re
import shutil
import sys
from collections import Counter, defaultdict
from pathlib import Path
from urllib.parse import quote

import hashlib

import openpyxl

ROOT = Path(__file__).resolve().parent
SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "content.xlsx"
OUT = Path(sys.argv[2]) if len(sys.argv) > 2 else ROOT / "site"

e = lambda s: html.escape("" if s is None else str(s), quote=True)


def rows(ws, n):
    """Sheet rows after the note line and the header line, cut to n columns."""
    out = []
    for r in ws.iter_rows(min_row=3, values_only=True):
        r = list(r[:n]) + [None] * (n - len(r[:n]))
        if any(c not in (None, "") for c in r):
            out.append([("" if c is None else (str(c).strip() if not isinstance(c, (int, float)) else c)) for c in r])
    return out


def num(v, d=0):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return d


wb = openpyxl.load_workbook(SRC, data_only=True)
B = {k: v for k, v in rows(wb["기본정보"], 2)}
topics = rows(wb["강연주제"], 3)
keyacts = defaultdict(list)
for t, y, d in rows(wb["주요활동"], 3):
    keyacts[t].append((y, d))
talks = sorted(rows(wb["대표강연"], 5), key=lambda t: str(t[0]), reverse=True) if "대표강연" in wb.sheetnames else []
papers = sorted(rows(wb["논문"], 7), key=lambda p: -num(p[0]))
books = sorted(rows(wb["저서"], 4), key=lambda b: -num(b[0]))
reports = sorted(rows(wb["보고서"], 5), key=lambda r: -num(r[0]))
comms = rows(wb["위원회"], 3)
career = rows(wb["경력"], 6)
media = sorted(rows(wb["언론"], 5), key=lambda m: str(m[0]), reverse=True)
videos = [v for v in rows(wb["영상"], 2) if v[0]]
photos = [r for r in rows(wb["사진"], 3) if r[0] and (ROOT / r[0]).exists()] if "사진" in wb.sheetnames else []
hero_photo = next((r for r in photos if r[2] == "대표"), None)
gallery = [r for r in photos if r[2] == "현장"]

today = dt.date.today()


def ver(path):
    """Image URL with a content hash, so browsers fetch a changed photo at once."""
    f = ROOT / path
    return f"{path}?v={hashlib.md5(f.read_bytes()).hexdigest()[:8]}" if f.exists() else path

name, ename = B.get("이름", ""), B.get("영문이름", "")
site_url = (B.get("사이트주소") or "").rstrip("/") + "/"
keywords = [k.strip() for k in str(B.get("키워드", "")).split(",") if k.strip()]

intl = [p for p in papers if str(p[4]).upper() == "Y"]
indexed = [p for p in papers if p[5] in ("SSCI", "SCOPUS")]
kci = [p for p in papers if p[5] == "KCI 등재"]


# ---------- pieces ----------
def paper_li(p):
    yr, au, ti, ve, it, ix, ln = p
    link = ln or f"https://scholar.google.com/scholar?q={quote(str(ti))}"
    au_h = re.sub(r"(도재우|Do, J\.?)", r"<b>\1</b>", e(au))
    tag = f'<em class="tg">{e(ix)}</em>' if ix else ""
    return (f'<li data-intl="{"Y" if str(it).upper() == "Y" else "N"}" data-q="{e((str(ti) + " " + str(ve) + " " + str(au)).lower())}">'
            f'<span class="y">{e(yr)}</span><div><a href="{e(link)}" rel="noopener">{e(ti)}</a>'
            f'<p>{au_h} · <i>{e(ve)}</i> {tag}</p></div></li>')


def career_rows(kind):
    return "".join(
        f'<li><span class="y">{e(s)}{" – " + e(t) if t else ""}</span><div><strong>{e(o)}</strong> {e(p)}'
        f'{"<p>" + e(d) + "</p>" if d else ""}</div></li>'
        for s, t, k, o, p, d in career if k == kind)


photo = B.get("사진파일") or ""
has_photo = bool(photo) and (ROOT / photo).exists()
avatar = (f'<img class="av" src="{e(ver(photo))}" alt="{e(name)} 사진" width="132" height="132">' if has_photo
          else f'<div class="av" aria-hidden="true">{e(name[:1])}</div>')

jsonld = {
    "@context": "https://schema.org", "@type": "Person", "name": name, "alternateName": ename,
    "jobTitle": B.get("직함"), "description": B.get("한줄소개"), "url": site_url, "email": B.get("이메일"),
    "worksFor": {"@type": "CollegeOrUniversity", "name": "공주교육대학교"},
    "alumniOf": {"@type": "CollegeOrUniversity", "name": "The University of Tennessee, Knoxville"},
    "knowsAbout": keywords,
    "sameAs": [v for k, v in B.items() if k in ("구글스칼라", "KCI", "DBpia", "예스24 저자", "교보문고 저자", "기존사이트") and v],
}
desc = f'{name}({ename}) {B.get("직함")}. {B.get("한줄소개")}. 강연·자문, 논문, 저서, 연구보고서, 언론 활동.'
verify = "".join([
    f'<meta name="naver-site-verification" content="{e(B["네이버인증코드"])}">' if B.get("네이버인증코드") else "",
    f'<meta name="google-site-verification" content="{e(B["구글인증코드"])}">' if B.get("구글인증코드") else "",
])

page = f'''<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{e(name)} {e(ename)} | {e(B.get("직함"))}</title>
<meta name="claude:search" content="교육학자 개인 홈페이지. 소개, 전문 분야별 대표 활동, 논문·저서·연구보고서, 언론·방송 출연, 연락처를 한 페이지에 정리한 학술 프로필 사이트. 짙은 청록 첫 화면에 전문 분야 네 가지가 띠처럼 놓여 있습니다.">
<meta name="description" content="{e(desc)}">
<meta name="keywords" content="{e(", ".join([name, ename] + keywords))}">
<meta name="author" content="{e(name)}">
<link rel="canonical" href="{e(site_url)}">
<meta property="og:type" content="profile"><meta property="og:title" content="{e(name)} | {e(B.get("직함"))}">
<meta property="og:description" content="{e(B.get("한줄소개"))}"><meta property="og:url" content="{e(site_url)}">
{f'<meta property="og:image" content="{e(site_url + photo)}">' if has_photo else ""}
{verify}
<script type="application/ld+json">{json.dumps(jsonld, ensure_ascii=False)}</script>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/pretendard@1.3.9/dist/web/variable/pretendardvariable-dynamic-subset.min.css">
<style>
:root{{color-scheme:light dark;--bg:light-dark(#ffffff,#08140d);--ink:light-dark(#0f1f16,#e9f2ec);--mute:light-dark(#4f6357,#a3b8aa);
--sea:#14532d;--sea2:light-dark(#eaf4ec,#0f2a1b);--line:light-dark(#d6e5da,#1f3b2a);--acc:#e0702e;--k0:#ff5a4e;--k1:light-dark(#0b4f6c,#8fd3ff);--k2:light-dark(#5fb2d3,#3d86a6);--k3:light-dark(#b6cdd6,#5b6f78)}}
:root[data-theme=light]{{color-scheme:light}}:root[data-theme=dark]{{color-scheme:dark}}
*{{box-sizing:border-box;min-width:0}}
html{{scroll-padding-top:64px;scroll-behavior:smooth}}
body{{margin:0;background:var(--bg);color:var(--ink);font:16.5px/1.65 "Pretendard Variable",Pretendard,"Apple SD Gothic Neo","Noto Sans KR",sans-serif;overflow-x:clip;word-break:keep-all}}
a{{color:inherit}}
.w{{max-width:1180px;margin:0 auto}}
.band{{padding:clamp(40px,6vw,88px) max(5vw,16px)}}
nav{{position:sticky;top:0;z-index:5;background:var(--sea);color:#fff;padding:0 max(5vw,16px)}}
nav .w{{display:flex;gap:4px 20px;align-items:center;overflow-x:auto;white-space:nowrap;height:56px}}
nav a{{text-decoration:none;font-size:15px;opacity:.85;padding:12px 0}}nav a:hover,nav a:focus-visible{{opacity:1;text-decoration:underline}}
nav .me{{font-weight:800;opacity:1;margin-right:auto;font-size:17px}}
header{{background:var(--sea);color:#fff;padding-top:clamp(24px,4vw,56px)}}
header .w{{display:grid;grid-template-columns:minmax(0,1.05fr) minmax(0,1fr);gap:clamp(24px,4vw,56px) clamp(28px,5vw,72px);align-items:center}}
.panel{{grid-column:1/-1}}
.ta{{grid-template-columns:repeat(auto-fit,minmax(min(100%,200px),1fr))}}
@media(min-width:1000px){{.ta{{grid-template-columns:repeat(5,minmax(0,1fr))}}}}
.av{{width:96px;height:96px;border-radius:50%;object-fit:cover;background:#ffffff1f;display:grid;place-items:center;font-size:44px;font-weight:800;border:3px solid #ffffff40}}
h1{{font-size:clamp(40px,6vw,64px);line-height:1.05;margin:20px 0 4px;letter-spacing:-.02em}}
h1 small{{display:block;font-size:.36em;font-weight:500;opacity:.8;letter-spacing:0;margin-top:10px}}
.lead{{font-size:clamp(18px,2vw,21px);line-height:1.5;margin:18px 0 22px;max-width:30em}}
.kw{{display:flex;flex-wrap:wrap;gap:8px;list-style:none;padding:0;margin:0 0 26px}}
.kw li{{border:1px solid #ffffff55;border-radius:99px;padding:4px 12px;font-size:14px}}
.cta{{display:flex;flex-wrap:wrap;gap:10px}}
.btn{{display:inline-flex;align-items:center;min-height:46px;padding:0 20px;border-radius:8px;font-weight:700;text-decoration:none;background:var(--acc);color:#fff}}
.btn.o{{background:transparent;border:1.5px solid #ffffffaa}}
.btn:focus-visible,button:focus-visible,input:focus-visible,summary:focus-visible{{outline:3px solid #f0c060;outline-offset:2px}}
.hp{{margin:0;border-radius:14px;overflow:hidden;position:relative}}.hr{{width:100%}}.hp img{{display:block;width:100%;height:auto}}.hp figcaption{{position:static;margin-top:8px;background:none;padding:0;background:#0d3b20cc;padding:3px 10px;border-radius:6px;font-size:13.5px}}
.gl{{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,300px),1fr));gap:18px;list-style:none;padding:0;margin:0 0 34px}}.gl figure{{margin:0}}.gl img{{width:100%;height:auto;aspect-ratio:16/10;object-fit:cover;border-radius:10px;display:block}}.gl figcaption{{font-size:14.5px;color:var(--mute);margin-top:8px}}
img{{max-width:100%;height:auto}}
.panel{{background:#0d3b20;border-radius:14px 14px 0 0;padding:24px 22px 20px}}
.pt{{margin:0 0 16px;font-size:17px;line-height:1.55}}
.ta{{list-style:none;padding:0;margin:0;display:grid;gap:8px}}
.ta a{{display:grid;gap:2px;text-decoration:none;background:#14532d;border-radius:10px;padding:14px 16px;border-left:4px solid #f0a35e}}
.ta li{{display:flex}}.ta a{{flex:1;align-content:start}}.ta a:hover{{background:#1b6b3a}}.ta span{{font-weight:700;font-size:17px;line-height:1.35}}.ta small{{opacity:.8;font-size:14px}}
.orgs{{list-style:none;padding:0;margin:16px 0 0;display:flex;flex-wrap:wrap;gap:6px}}.orgs li{{font-size:13.5px;border:1px solid #ffffff40;border-radius:99px;padding:3px 10px}}
.ka{{list-style:none;padding:0;margin:0 0 14px;font-size:15px}}.ka li{{padding:7px 0;border-top:1px solid var(--line)}}.ka b{{color:var(--acc);margin-right:8px;font-variant-numeric:tabular-nums}}
.chart{{margin:0;background:#06364a;border-radius:14px 14px 0 0;padding:22px 20px 16px}}
.chart figcaption{{display:flex;align-items:baseline;gap:12px;flex-wrap:wrap}}
.chart figcaption strong{{font-size:clamp(44px,6vw,68px);line-height:1;font-weight:800;color:#fff}}
.chart figcaption span{{opacity:.85}}
.bars{{display:grid;grid-template-columns:repeat(12,minmax(0,1fr));gap:6px;height:190px;margin-top:18px;align-items:end}}
.col{{display:grid;grid-template-rows:1fr auto auto;height:100%;text-align:center;font-size:13px}}
.col b{{font-weight:600;opacity:.9}}.col span{{opacity:.65}}
.stk{{display:flex;flex-direction:column-reverse;justify-content:flex-start;height:100%}}
.stk i{{display:block;border-radius:2px;margin-top:2px}}
header .x0{{background:#ff6b5e}}header .k1{{background:#ffffff}}header .k2{{background:#8fd3ff}}header .k3{{background:#4c8ea8}}
.lg{{display:flex;flex-wrap:wrap;gap:6px 16px;font-size:13.5px;margin-top:12px;opacity:.95}}
.lg i{{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:6px}}
.k0{{background:var(--k0)}}.k1{{background:var(--k1)}}.k2{{background:var(--k2)}}.k3{{background:var(--k3)}}
h2{{font-size:clamp(30px,4vw,44px);line-height:1.1;margin:0 0 10px;letter-spacing:-.015em}}
.sub{{color:var(--mute);margin:0 0 34px;max-width:46em}}
h3{{font-size:21px;margin:34px 0 14px}}
.g2{{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,380px),1fr));gap:24px 48px}}
.bio{{font-size:18px;max-width:40em}}
.tl{{list-style:none;padding:0;margin:0}}
.tl li{{display:grid;grid-template-columns:8.5em minmax(0,1fr);gap:12px;padding:12px 0;border-top:1px solid var(--line)}}
.tl .y,.pl .y{{color:var(--mute);font-variant-numeric:tabular-nums;font-size:15px}}
.tl p{{margin:2px 0 0;color:var(--mute);font-size:15px}}
.cm{{list-style:none;padding:0;margin:0;columns:2 320px;column-gap:40px}}
.cm li{{break-inside:avoid;padding:7px 0;border-top:1px solid var(--line);font-size:15.5px}}
.cm em{{font-style:normal;font-weight:700;color:var(--acc);margin-right:8px}}.cm .was em{{color:var(--mute)}}
.alt{{background:var(--sea2)}}
.tp{{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,420px),1fr));gap:18px}}
.tp article{{background:var(--bg);border-radius:12px;padding:22px;border:1px solid var(--line)}}
.tp h3{{margin:0 0 8px;font-size:19px}}.tp p{{margin:0 0 12px}}.tp small{{color:var(--mute);font-size:14px}}
.ask{{margin-top:26px;display:flex;flex-wrap:wrap;gap:12px 28px;align-items:center;background:var(--sea);color:#fff;border-radius:12px;padding:22px 24px}}
.ask p{{margin:0;flex:1 1 320px}}
.stats{{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;margin-bottom:34px}}
.stats div{{border-top:3px solid var(--sea);padding-top:10px}}.stats div:first-child{{border-color:var(--acc)}}
.stats b{{display:block;font-size:clamp(34px,4vw,46px);line-height:1.05;font-weight:800}}.stats span{{color:var(--mute);font-size:15px}}
.yrs{{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,300px),1fr));gap:20px 40px}}
.yr h4{{margin:0 0 6px;font-size:18px}}
.yb{{display:grid;grid-template-columns:6.2em minmax(0,1fr) 2.4em;gap:10px;align-items:center;font-size:14.5px;padding:3px 0}}
.yb div{{background:var(--line);border-radius:3px;height:12px}}.yb i{{display:block;height:100%;border-radius:3px}}.yb b{{text-align:right}}
.rg{{display:flex;flex-wrap:wrap;gap:8px;list-style:none;padding:0}}
.rg li{{background:var(--sea2);border-radius:6px;padding:4px 10px;font-size:14.5px}}.rg b{{color:var(--acc);margin-left:4px}}
.hlg{{list-style:none;padding:0;display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,260px),1fr));gap:10px}}
.hlg li{{border-left:3px solid var(--acc);padding:4px 0 4px 12px}}.hlg small{{display:block;color:var(--mute)}}
details{{border-top:1px solid var(--line);padding:6px 0}}
summary{{cursor:pointer;font-weight:700;font-size:17px;min-height:44px;display:flex;align-items:center;gap:8px}}
summary small{{color:var(--mute);font-weight:500}}
.months{{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,260px),1fr));gap:4px 32px;padding-bottom:16px}}
.mo h4{{margin:12px 0 4px;color:var(--sea);font-size:15px}}
.mo ul{{margin:0;padding-left:18px;font-size:15px}}.mo .hl{{font-weight:700}}
.up{{list-style:none;padding:0;margin:0 0 10px;display:flex;flex-wrap:wrap;gap:10px}}
.up li{{border:1.5px solid var(--acc);border-radius:8px;padding:8px 14px}}.up b{{color:var(--acc);margin-right:8px}}
.tools{{display:flex;flex-wrap:wrap;gap:8px;margin:0 0 14px}}
.tools button{{min-height:44px;padding:0 16px;border-radius:8px;border:1.5px solid var(--line);background:var(--bg);color:var(--ink);font:inherit;font-size:15px;cursor:pointer}}
.tools button[aria-pressed=true]{{background:var(--sea);border-color:var(--sea);color:#fff}}
.tools input{{flex:1 1 220px;min-height:44px;font:inherit;font-size:16px;padding:0 14px;border-radius:8px;border:1.5px solid var(--line);background:var(--bg);color:var(--ink)}}
.pl{{list-style:none;padding:0;margin:0}}
.pl li{{display:grid;grid-template-columns:3.4em minmax(0,1fr);gap:12px;padding:12px 0;border-top:1px solid var(--line)}}
.tk strong,.tk a{{font-size:17px}}.tk li{{grid-template-columns:5em minmax(0,1fr)}}
.cum{{list-style:none;border-left:4px solid var(--acc);padding:4px 0 4px 14px;margin:0 0 24px;font-size:17.5px;font-weight:600;max-width:52em}}.cum li{{padding:3px 0}}
.pl a{{font-weight:600;text-decoration:none}}.pl a:hover{{text-decoration:underline}}
.pl p{{margin:3px 0 0;font-size:14.5px;color:var(--mute)}}.pl p b{{color:var(--ink)}}
.tg{{font-style:normal;font-size:12.5px;font-weight:700;background:var(--sea);color:#fff;border-radius:4px;padding:1px 6px;margin-left:4px}}
.bk{{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,200px),1fr));gap:16px;list-style:none;padding:0}}
.bk li{{background:var(--sea);color:#fff;border-radius:4px 10px 10px 4px;padding:18px 16px 16px 20px;min-height:170px;display:flex;flex-direction:column;justify-content:space-between;box-shadow:inset 6px 0 0 #0d3b20}}
.bk a{{text-decoration:none;font-weight:700;line-height:1.35}}.bk small{{opacity:.8}}
.ml{{list-style:none;padding:0;margin:0}}
.ml li{{display:grid;grid-template-columns:6.5em 7em minmax(0,1fr);gap:10px;padding:12px 0;border-top:1px solid var(--line)}}
.ml .y{{color:var(--mute);font-size:15px}}.ml .src{{font-weight:700}}
.vd{{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,220px),1fr));gap:14px;list-style:none;padding:0;margin-top:20px}}
.vd a{{display:block;aspect-ratio:16/9;border-radius:10px;background:#0d3b20 center/cover;position:relative;color:#fff;text-decoration:none}}
.vd a::after{{content:"▶";position:absolute;inset:auto auto 10px 12px;font-size:20px;background:var(--acc);border-radius:50%;width:40px;height:40px;display:grid;place-items:center}}
.vd span{{display:block;font-size:14px;margin-top:6px}}
footer{{background:var(--sea);color:#fff}}
footer .g2 a{{font-weight:600}}footer ul{{list-style:none;padding:0;margin:0}}footer li{{padding:5px 0}}
footer .fine{{opacity:.75;font-size:14px;margin-top:30px}}
@media(max-width:860px){{header .w{{grid-template-columns:minmax(0,1fr)}}.chart{{border-radius:14px 14px 0 0}}}}
@media(max-width:600px){{.ml li{{grid-template-columns:minmax(0,1fr)}}.tl li{{grid-template-columns:minmax(0,1fr);gap:2px}}.bars{{gap:3px;height:150px}}}}
@media(prefers-reduced-motion:reduce){{html{{scroll-behavior:auto}}}}
</style>
</head>
<body>
<nav aria-label="주요 메뉴"><div class="w">
<a class="me" href="#top">{e(name)}</a><a href="#about">소개</a><a href="#topics">전문 분야</a><a href="#talks">강연</a><a href="#research">연구</a><a href="#media">언론</a><a href="#contact">연락</a>
</div></nav>
<header id="top" class="band" style="padding-bottom:0"><div class="w">
<div>
{avatar}
<h1>{e(name)}<small>{e(ename)} · {e(B.get("직함"))}</small></h1>
<p class="lead">{e(B.get("한줄소개"))}</p>
<ul class="kw">{"".join(f"<li>{e(k)}</li>" for k in keywords)}</ul>
<div class="cta"><a class="btn" href="#topics">강연·자문 요청</a><a class="btn o" href="#research">논문·저서 보기</a></div>
</div>
<div class="hr">{f'<figure class="hp"><img src="{e(ver(hero_photo[0]))}" alt="{e(name)} {e(hero_photo[1])}" width="1290" height="708"><figcaption>{e(hero_photo[1])}</figcaption></figure>' if hero_photo else ""}
</div>
<div class="panel" aria-label="전문 분야">
<ul class="ta">{"".join(f'<li><a href="#t{i}"><span>{e(t)}</span><small>{e(a)}</small></a></li>' for i, (t, d, a) in enumerate(topics))}</ul>
<ul class="orgs">{"".join(f"<li>{e(o.strip())}</li>" for o in str(B.get("협력기관", "")).split(",") if o.strip())}</ul>
</div>
</div></header>

<section id="about" class="band"><div class="w">
<h2>소개</h2>
<div class="g2">
<div><p class="bio">{e(B.get("소개글"))}</p>
<h3>위원회</h3>
<ul class="cm">{"".join(f'<li class="{"now" if s == "현" else "was"}"><em>{e(s)}</em>{e(t)} <small>({e(p)})</small></li>' for s, t, p in comms)}</ul></div>
<div><h3 style="margin-top:0">학력</h3><ul class="tl">{career_rows("학력")}</ul>
<h3>경력</h3><ul class="tl">{career_rows("경력")}</ul></div>
</div></div></section>

<section id="topics" class="band alt"><div class="w">
<h2>전문 분야와 활동</h2>
<p class="sub">{e(B.get("활동소개"))} 분야마다 대표적인 연구, 강연, 자문을 모았습니다.</p>
<div class="tp">{"".join(f'''<article id="t{i}"><h3>{e(t)}</h3><p>{e(d)}</p>
<ul class="ka">{"".join(f"<li>{f'<b>{e(y)}</b>' if y else ''}{e(x)}</li>" for y, x in sorted(keyacts.get(t, []), key=lambda k: -num(k[0], 9999)))}</ul>
<small>주요 대상 · {e(a)}</small></article>''' for i, (t, d, a) in enumerate(topics))}</div>
<div class="ask"><p><strong>강연·자문 요청</strong> 일시, 대상과 인원, 원하는 주제, 형식(대면/온라인)을 적어 메일로 보내 주시면 답을 드립니다.</p>
<a class="btn" href="mailto:{e(B.get("이메일"))}">{e(B.get("이메일"))}</a></div>
</div></section>

{f'''<section id="talks" class="band"><div class="w">
<h2>대표 강연</h2>
<p class="sub">학회와 정책포럼, 교육부·교육청과 연수기관, 대학에서 맡았던 주요 강연입니다.</p>
{'<ul class="cum">' + "".join(f"<li>{e(x.strip())}</li>" for x in str(B["강연누적"]).splitlines() if x.strip()) + "</ul>" if B.get("강연누적") else ""}
<ol class="pl tk">{"".join(f'<li><span class="y">{e(y)}</span><div>{f"<a href={chr(34)}{e(l)}{chr(34)} rel=noopener>{e(t)}</a>" if l else f"<strong>{e(t)}</strong>"}<p>{e(o)}{" · " + e(a) if a else ""}</p></div></li>' for y, t, o, a, l in talks)}</ol>
</div></section>
''' if talks else ""}
<section id="research" class="band alt"><div class="w">
<h2>연구</h2>
<p class="sub">논문 제목을 누르면 원문 링크나 구글 학술검색으로 이동합니다. 전체 인용 정보는 <a href="{e(B.get("구글스칼라"))}">Google Scholar</a>와 <a href="{e(B.get("KCI"))}">KCI</a>에서 볼 수 있습니다.</p>
<div class="stats">
<div><b>{len(papers)}</b><span>학술논문</span></div><div><b>{len(intl)}</b><span>국제 학술지·저서</span></div>
<div><b>{len(indexed)}</b><span>SSCI·SCOPUS</span></div><div><b>{len(kci)}</b><span>KCI 등재지</span></div><div><b>{len(books)}</b><span>저서</span></div>
</div>
<h3>저서</h3>
<ul class="bk">{"".join(f'<li><a href="{e(l)}">{e(t)}</a><small>{e(p)} · {e(y)}</small></li>' for y, t, p, l in books)}</ul>
<h3>학술논문</h3>
<div class="tools" role="group" aria-label="논문 필터">
<button type="button" id="f-all" data-f="" aria-pressed="true">전체</button><button type="button" id="f-intl" data-f="Y" aria-pressed="false">국제</button><button type="button" id="f-dom" data-f="N" aria-pressed="false">국내</button>
<input id="pq" type="search" placeholder="제목, 학술지, 공저자 검색" aria-label="논문 검색"></div>
<ol class="pl" id="papers">{"".join(paper_li(p) for p in papers)}</ol>
<details><summary>연구보고서 <small>{len(reports)}건</small></summary>
<ol class="pl">{"".join(f'<li><span class="y">{e(y)}</span><div>{f"<a href={chr(34)}{e(l)}{chr(34)}>{e(t)}</a>" if l else e(t)}<p>{e(o)}{" · " + e(r) if r else ""}</p></div></li>' for y, t, o, r, l in reports)}</ol></details>
</div></section>

<section id="media" class="band"><div class="w">
<h2>언론·방송</h2>
{'<ul class="gl">' + "".join(f'<li><figure><img src="{e(ver(f))}" alt="{e(d)}" loading="lazy" width="1600" height="1000"><figcaption>{e(d)}</figcaption></figure></li>' for f, d, u in gallery) + "</ul>" if gallery else ""}
<ul class="ml">{"".join(f'<li><span class="y">{e(d)}</span><span class="src">{e(s)} <small>{e(k)}</small></span>{f"<a href={chr(34)}{e(l)}{chr(34)} rel=noopener>{e(t)}</a>" if l else f"<span>{e(t)}</span>"}</li>' for d, s, k, t, l in media)}</ul>
{'<ul class="vd">' + "".join(f'<li><a href="https://www.youtube.com/watch?v={e(v)}" style="background-image:url(https://i.ytimg.com/vi/{e(v)}/hqdefault.jpg)" aria-label="{e(t)} 유튜브에서 보기"></a><span>{e(t)}</span></li>' for v, t in videos) + "</ul>" if videos else ""}
</div></section>

<footer id="contact" class="band"><div class="w">
<h2>연락</h2>
<div class="g2"><ul>
<li>이메일 <a href="mailto:{e(B.get("이메일"))}">{e(B.get("이메일"))}</a></li>
<li>연구실 {e(B.get("연구실전화"))}</li>
<li>{e(B.get("직함"))}</li></ul>
<ul>{"".join(f'<li><a href="{e(B[k])}" rel="me noopener">{k}</a></li>' for k in ("구글스칼라", "KCI", "DBpia", "예스24 저자", "교보문고 저자") if B.get(k))}</ul></div>
<p class="fine">최종 업데이트 {today.year}년 {today.month}월 {today.day}일</p>
</div></footer>
<script>
{{
const list=document.getElementById('papers'),q=document.getElementById('pq'),bs=[...document.querySelectorAll('[data-f]')];
let f='';
const run=()=>{{const s=q.value.trim().toLowerCase();for(const li of list.children)li.hidden=(f&&li.dataset.intl!==f)||(s&&!li.dataset.q.includes(s));}};
bs.forEach(b=>b.addEventListener('click',()=>{{f=b.dataset.f;bs.forEach(x=>x.setAttribute('aria-pressed',x===b));run();}}));
q.addEventListener('input',run);
}}
</script>
</body>
</html>
'''

OUT.mkdir(parents=True, exist_ok=True)
(OUT / "index.html").write_text(page, encoding="utf-8")
if OUT.resolve() != ROOT.resolve() and (ROOT / "images").exists():
    shutil.copytree(ROOT / "images", OUT / "images", dirs_exist_ok=True)
(OUT / "robots.txt").write_text(f"User-agent: *\nAllow: /\nSitemap: {site_url}sitemap.xml\n", encoding="utf-8")
(OUT / "sitemap.xml").write_text(
    f'<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">'
    f"<url><loc>{site_url}</loc><lastmod>{today.isoformat()}</lastmod></url></urlset>\n", encoding="utf-8")
print(f"완료: {OUT / 'index.html'}  (논문 {len(papers)}, 주요활동 {sum(len(v) for v in keyacts.values())})")
