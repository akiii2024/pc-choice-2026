#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pc-choice-2026 の index.html を xlsx から再生成する。
   template.html の {{TBODY}} / {{PICKS}} / {{DATA}} / {{CARDS}} / {{N}} を差し替える。
   使い方: python3 gen.py [xlsxパス]
"""
import json, html, os, sys, datetime
import openpyxl

REPO = os.path.dirname(os.path.abspath(__file__))
XLSX = sys.argv[1] if len(sys.argv) > 1 else "/home/ubuntu/windows-share/pc_office2024_比較表_v11最終版.xlsx"
ASSETS = os.path.join(REPO, "assets")

def j(v): return html.escape(str(v if v is not None else ""))
def sfmt(g):
    return f"{int(g)//1000}TB" if g and g >= 1000 else f"{g}GB"
def wtxt(w): return f"{w}kg" if isinstance(w, (int, float)) else "—"

# ---------- データ ----------
wb = openpyxl.load_workbook(XLSX)
ws = wb["比較表"]
ROWS = []
for r in ws.iter_rows(min_row=3, values_only=True):
    if r[0] is None:
        continue
    ROWS.append(dict(no=r[0], price=r[1], maker=r[3], model=r[4], name=r[5], yr=r[6], cpu=r[7],
                     pm=r[8], rank=r[9], wt=r[10], inch=r[11], mem=r[12], ssd=r[13], office=r[14],
                     ver=r[15], note=r[16], store=r[17], judge=r[19], url=r[21],
                     kid=r[22] if len(r) > 22 and r[22] else "",
                     stock=(r[23] if len(r) > 23 and r[23] else "未確認"),
                     n_in=(r[24] if len(r) > 24 and r[24] is not None else ""),
                     major=(r[25] if len(r) > 25 and r[25] else "")))
ROWS.sort(key=lambda x: x["price"])

# 価格.com ID（xlsx に無い場合は既存 index.html から引き継ぐ）
try:
    old = open(os.path.join(REPO, "index.html"), encoding="utf-8").read()
    s = old.index("const DATA = ") + len("const DATA = ")
    e = old.index("};", s) + 1
    prev = json.loads(old[s:e])
    for row in ROWS:
        if not row["kid"]:
            row["kid"] = prev.get(str(row["no"]), {}).get("kid", "")
except Exception as ex:
    print("warn: prev data not reused:", ex)

N = len(ROWS)

def tr(r):
    cls = "ra" if r["rank"] == "A" else ("rb" if r["rank"] == "B" else "rc")
    w = r["wt"] if isinstance(r["wt"], (int, float)) else ""
    thumb = (f'<img src="assets/thumb/{r["no"]}.jpg" alt="" loading="lazy">'
             if os.path.exists(os.path.join(ASSETS, "thumb", f"{r['no']}.jpg")) else '<span class="noimg"></span>')
    return f"""      <tr class="row{'' if r['stock']=='あり' else ' oos-row'}" data-no="{r['no']}" data-stock="{r['stock']}" data-rank="{r['rank']}" data-price="{r['price']}" data-pm="{r['pm'] or 0}" data-wt="{w or 99}" data-ssd="{r['ssd']}" data-judge="{j(r['judge'])}">
        <td class="img-cell">{thumb}</td>
        <td class="price-cell">¥{r['price']:,}</td>
        <td class="name-cell"><b>{j(r['maker']).upper()}</b> {j(r['name'])}{'' if r['stock']=='あり' else ('<span class="oos">'+('販売終了' if '販売終了' in str(r['judge']) else '在庫なし')+'</span>' if r['stock']=='なし' else '<span class="unk">在庫未確認</span>')}<span class="m">{j(r['model'])}</span></td>
        <td class="cpu-cell">{j(r['cpu'])}</td>
        <td class="pm-cell"><span class="badge {cls}">{j(r['rank'])}</span> {r['pm'] and f"{r['pm']:,}" or "—"}</td>
        <td>{wtxt(r['wt'])}</td>
        <td>{j(r['inch'])}″</td>
        <td>{sfmt(r['ssd'])}</td>
        <td class="store-cell">{j(r['store'])}</td>
      </tr>"""

TBODY = "\n".join(tr(r) for r in ROWS)

# ---------- ピックアップ ----------
BY = {r["no"]: r for r in ROWS}
PICKS = [
    dict(no=28, tag="総合いちばん", color="a", cap="",
         plain="速さ：2番目。1.52kgで持ち歩けて、14型で画面も見やすい。値段・速さ・容量のバランスがいちばんいい。",
         why="Dell 14 Plus (DB14255)。14型1.52kgでPassMark 19,649、512GB。ディーライズ 149,800で在庫あり（楽天は「問合せ」表示のみ）。迷ったらこれ。"),
    dict(no=25, tag="性能がいちばん・軽い", color="a", cap="",
         plain="速さ：30台中いちばん。1.18kgで軽い。ただし保存容量が256GB（写真中心なら十分、動画を入れるなら外付けが必要）。",
         why="1.18kgでPassMark 22,118は最強。OCNオンライン 144,800で在庫あり。SSDが256GBなので外付けSSD（1万円）前提。"),
    dict(no=33, tag="いちばん安い・15.6型", color="b", cap="",
         plain="いちばん安い119,800円なのに、15.6型で1.44kg・512GB。ただし頭の回転（CPU）は遅め。",
         why="ジョーシン 119,800で在庫あり。Office・ネット・レポート・動画視聴は余裕だが、動画編集やゲームは厳しい。"),
    dict(no=31, tag="軽い×512GB", color="b", cap="",
         plain="1.46kgで512GB。軽いのに容量もあって、14型で持ち歩きやすい。",
         why="ASUS Vivobook 14 M1407。ディーライズ 139,800で在庫あり。性能はB（12,721）だが、軽さと容量のバランスは良好。"),
]

MAKER_DISP = {"acer": "acer", "dell": "Dell", "nec": "NEC", "asus": "ASUS",
              "lenovo": "Lenovo", "hp": "HP", "fujitsu": "富士通", "apple": "Apple"}

def title_of(r):
    mk = MAKER_DISP.get(str(r["maker"]).lower(), str(r["maker"]))
    nm = str(r["name"])
    return nm if nm.lower().startswith(mk.lower()) else f"{mk} {nm}"

def card(p):
    r = BY[p["no"]]
    img = (f'<div class="pimg"><img src="assets/card/{r["no"]}.jpg" alt="{j(title_of(r))}" loading="lazy"></div>'
           if os.path.exists(os.path.join(ASSETS, "card", f"{r['no']}.jpg")) else '<div class="pimg"><span class="noimg big">画像なし</span></div>')
    cap = f'<div class="pcap">{j(p["cap"])}</div>' if p.get("cap") else ""
    return f"""    <article class="pick {p['color']}" data-no="{r['no']}" role="button" tabindex="0">
      <div class="tag">{j(p['tag'])}</div>
      {img}{cap}
      <h3>{j(title_of(r))}</h3>
      <div class="model">{j(r['model'])}</div>
      <div class="price"><span>¥</span>{r['price']:,}<small>税込</small></div>
      <div class="specs">{j(r['cpu'])} / 性能{r['rank']}({r['pm']:,}) / {r['mem']}GB / {sfmt(r['ssd'])} / {r['inch']}型 / {wtxt(r['wt'])}</div>
      <p class="plain">{j(p['plain'])}</p>
      <p class="why">{j(p['why'])}</p>
    </article>"""

PICKS_HTML = "\n".join(card(p) for p in PICKS)

DATA_JSON = json.dumps({str(r["no"]): r for r in ROWS}, ensure_ascii=False).replace("</", "<\\/")
CARDS = sorted(int(f.split(".")[0]) for f in os.listdir(os.path.join(ASSETS, "card"))
               if f.endswith(".jpg") and os.path.getsize(os.path.join(ASSETS, "card", f)) > 5000)

# ---------- テンプレートへ流し込み ----------
tpl = open(os.path.join(REPO, "template.html"), encoding="utf-8").read()
out = (tpl.replace("{{TBODY}}", TBODY)
          .replace("{{PICKS}}", PICKS_HTML)
          .replace("{{DATA}}", DATA_JSON)
          .replace("{{CARDS}}", json.dumps(CARDS).replace(",", ", "))
          .replace("{{N}}", str(N)))
open(os.path.join(REPO, "index.html"), "w", encoding="utf-8").write(out)
print(f"rows={N} picks={len(PICKS)} cards={len(CARDS)} bytes={len(out)}")
