import json,re,collections,html,glob,os
J=r"D:/HLO/HolyLand/engine/HLO/Assets/AddressablesAssets/Json/"
L=lambda n: json.load(open(J+n,encoding="utf-8"))
css=re.search(r"<style>(.*?)</style>",open("mock.html",encoding="utf-8").read(),re.S).group(1)
css+="""
.tile{border-radius:8px;display:grid;place-items:center;font-weight:700;color:#16171b}
.grid6{display:grid;grid-template-columns:repeat(6,1fr);gap:8px}
.tog{transform:scale(.9)}.tog.off{background:#3a3d46}.tog.off:after{right:auto;left:2px;background:#8a8e99}
table{border-collapse:separate;border-spacing:0 3px;width:100%}
th{font-weight:400;font-size:11.5px;color:#8a8e99;text-align:left;padding:2px 10px;white-space:nowrap}
td{background:#24262d;padding:6px 10px;white-space:nowrap}td:first-child{border-radius:8px 0 0 8px}td:last-child{border-radius:0 8px 8px 0}
td.z{color:#555963}td.k{color:#c9ccd4;background:#2a2c35}
td.gh{background:transparent;color:#8a8e99;font-size:12px;padding:10px 4px 2px}
.cols3{column-count:3;column-gap:10px;flex:1;overflow:hidden}
.tl{break-inside:avoid;display:flex;gap:12px;padding:8px 12px;border-radius:8px;margin-bottom:3px;background:#22242a}
.tl .id{width:190px;flex:none;color:#8a8e99;font-size:12px}.tl .tx{font-size:13.5px}
.tl.ed{box-shadow:inset 0 0 0 1.5px #7c8cf8;background:#24262d}
.note{color:#8a8e99;font-size:12px}
.stk{background:#202228;border-radius:10px;padding:10px 12px}
.stk .h{display:flex;font-size:12px;color:#8a8e99;margin-bottom:4px;align-items:center}
.pill{font-size:11.5px;padding:3px 10px;border-radius:10px;border:1px solid #30333b;color:#b7bac3}
.lines div{padding:6px 12px;background:#24262d;border-radius:8px;margin-bottom:3px;display:flex;gap:12px}.lines em{font-style:normal;color:#6f7380;font-size:11.5px;width:210px;flex:none}
"""
BS=chr(92)
def page(fn,tab,body):
    return f'''<!doctype html><html><head><meta charset="utf-8"><style>{css}</style></head><body><div class="top"><div class="logo">{{}}</div><b>JsonEditor</b><div class="file"><span class="dot"></span>{fn}</div><div class="gb" style="border:0">＋</div><div class="tabs"><div class="on">{tab}</div></div><div class="sp"></div><div class="gb">搜尋　Ctrl+F</div><div class="gb">健檢</div><div class="gb">驗證規則</div><div class="gb">更多 ▾</div><div class="pb">儲存</div></div><div class="main">{body}</div><div class="status">已儲存<span class="sp"></span>{J.replace("/",BS)}{fn}</div></body></html>'''
E=html.escape
view=lambda cur: f'<div class="gb">檢視：{cur} ▾</div>'
# 1 文字清單
jt=L("JobText.json")
rows="".join(f'<div class="tl{" ed" if i==7 else ""}"><div class="id">{x["TextID"]}</div><div class="tx">{E(x["TextContent"])}</div></div>' for i,x in enumerate(jt[:75]))
open("m_textlist.html","w",encoding="utf-8").write(page("JobText.json","JobText",f'<div class="pane det" style="padding:12px 14px;gap:10px"><div class="search" style="margin:0"><div class="inp">搜尋 ID 或內容…</div>{view("清單")}<div class="gb" style="color:#7c8cf8;border-color:#3b4170">＋ 新增</div></div><div class="note" style="padding:0 4px">{len(jt)} 筆　·　ID 前綴分不出組，自動用清單；內容都很短，自動排成 3 欄</div><div class="cols3">{rows}</div></div>'))
# 2 整張格子
sf=L("StatusFormula.json"); cols=list(sf[0])
def td(v,k=False):
    z = (v==0 and not isinstance(v,bool))
    return f'<td class="{"k" if k else ("z" if z else "")}">{v}</td>'
body=""; last=None
for r in sf[:24]:
    if r[cols[0]]!=last:
        last=r[cols[0]]; n=sum(1 for x in sf if x[cols[0]]==last)
        body+=f'<tr><td class="gh" colspan="{len(cols)}">{last}　<span style="color:#6f7380">{n} 列</span></td></tr>'
    body+="<tr>"+"".join(td(r[c],i<2) for i,c in enumerate(cols))+"</tr>"
open("m_grid.html","w",encoding="utf-8").write(page("StatusFormula.json","StatusFormula",f'<div class="pane det" style="padding:12px 14px;gap:8px"><div class="search" style="margin:0"><div class="inp">搜尋…</div><div class="gb">分組：{cols[0]} ▾</div>{view("格子")}<div class="gb" style="color:#7c8cf8;border-color:#3b4170">＋ 新增一列</div></div><div class="note" style="padding:0 4px">{len(sf)} 列 × {len(cols)} 欄　·　沒有子表、欄位少，自動用整張格子；第一欄有重複值，自動照它分組；0 變淡</div><div style="overflow:hidden;flex:1"><table><tr>{"".join(f"<th>{c}</th>" for c in cols)}</tr>{body}</table></div></div>'))
# 3 沒設定過的表 + 很寬的子表
w=L("Weapon.json"); cur=w[0]; sub="ForgeConfigList"
cnt=collections.OrderedDict()
for x in w: cnt[x["TypeID"]]=cnt.get(x["TypeID"],0)+1
pal=["#f5b84a","#a78bfa","#60a5fa","#f87171","#5ec27a","#fb923c"]
left="".join(f'<div class="job{" on" if a==cur["TypeID"] else ""}">{a}<b>{n}</b></div>' for a,n in cnt.items())
lst="".join(f'<div class="row{" on" if x is cur else ""}" style="height:34px"><div class="n"><div>{x["CodeID"]}</div></div></div>' for x in w[:22])
flds=[(k,v) for k,v in cur.items() if k not in (sub,"CodeID")]
nz=[(k,v) for k,v in flds if not (v==0 and not isinstance(v,bool))]
zs=[k for k,v in flds if (v==0 and not isinstance(v,bool))]
cells="".join(f'<div class="f"><label>{k}</label>'+(f'<span class="tog{"" if v else " off"}"></span>' if isinstance(v,bool) else f'<span>{v}</span>')+'</div>' for k,v in nz)
fr=cur[sub]; fc=[c for c in fr[0] if c!="CodeID"]
allz=[c for c in fc if all((r[c]==0) for r in fr)]
show=[c for c in fc if c not in allz]
trs="".join("<tr>"+"".join(td(r[c],i==0) for i,c in enumerate(show))+"</tr>" for r in fr)
open("m_weapon.html","w",encoding="utf-8").write(page("Weapon.json","Weapon",f'''<div class="pane jobs" style="width:190px"><div class="h mut sm">TypeID<span class="sp"></span>{len(w)} 筆</div>{left}</div>
<div class="pane list" style="width:230px"><div class="search"><div class="inp">搜尋…</div><div class="gb" style="color:#7c8cf8;border-color:#3b4170">＋</div></div>{lst}</div>
<div class="pane det" style="gap:12px"><div class="hd"><div><h1>{cur["CodeID"]}</h1><div class="note" style="margin-top:6px">這張表沒有設定過：標題用第一欄、欄名用原始名稱、文字代號不會查成中文</div></div><div class="sp"></div><div class="gb">複製　Ctrl+D</div><div class="gb">更多 ▾</div></div>
<div><div class="sec">欄位　<span class="sm">{len(flds)} 欄，其中 {len(nz)} 欄有值</span></div><div class="grid6">{cells}</div></div>
<div class="fold">▸ 值為 0 的 {len(zs)} 欄　<span class="sm">{"、".join(zs)}</span></div>
<div style="flex:1;min-height:0"><div class="et"><div class="on">{sub}　{len(fr)}</div><span class="sp"></span><div class="pill">整欄為 0 的 {len(allz)} 欄已收起</div><div class="gb">放大</div><div class="gb" style="color:#7c8cf8;border-color:#3b4170">＋ 新增一列</div></div>
<table><tr>{"".join(f"<th>{c}</th>" for c in show)}</tr>{trs}</table></div></div>'''))
# 4 多張子表攤開
q=L("Quest.json"); qt={x["TextID"]:x["TextContent"] for x in L("QuestText.json")}
cur=[x for x in q if x["QuestID"]=="QuestID_02"][0]
subs=[k for k,v in cur.items() if isinstance(v,list) and v and isinstance(v[0],dict)]
allsubs=["PrerequisiteList","QuestConditionList","QuestFinishList","QuestRewardList"]
lst="".join(f'<div class="row{" on" if x is cur else ""}"><div class="n"><div>{E(qt.get(x["QuestName"],x["QuestName"]))}</div><div class="mut sm">{x["QuestID"]}</div></div></div>' for x in q[:19])
simple=[(k,v) for k,v in cur.items() if not isinstance(v,list) and k not in ("QuestID","QuestName")]
cells="".join(f'<div class="f"><label>{k}</label><span>{v}</span></div>' for k,v in simple)
chat="".join(f'<div><em>{t}</em><span>{E(qt.get(t,"（找不到文字）"))}</span></div>' for t in cur["QuestChatContent"])
def subblock(name):
    rows=cur.get(name) or []
    if not rows: return f'<div class="stk"><div class="h">{name}　0<span class="sp"></span><span style="color:#7c8cf8">＋ 新增一列</span></div><div class="note" style="padding:4px 2px">（沒有資料）</div></div>'
    cs=[c for c in rows[0] if c!="QuestID"]
    def cell(v):
        if isinstance(v,list): return "<td>"+"<br>".join(f'{E(qt.get(t,t))} <span style="color:#6f7380;font-size:11.5px">{t}</span>' for t in v)+"</td>"
        return f"<td>{v}</td>"
    return f'<div class="stk"><div class="h">{name}　{len(rows)}<span class="sp"></span><span style="color:#7c8cf8">＋ 新增一列</span></div><table><tr>{"".join(f"<th>{c}</th>" for c in cs)}</tr>{"".join("<tr>"+"".join(cell(r[c]) for c in cs)+"</tr>" for r in rows)}</table></div>'
open("m_quest.html","w",encoding="utf-8").write(page("Quest.json","Quest",f'''<div class="pane list" style="width:290px"><div class="search"><div class="inp">搜尋名稱或 ID…</div><div class="gb" style="color:#7c8cf8;border-color:#3b4170">＋ 新增</div></div>{lst}</div>
<div class="pane det" style="gap:12px"><div class="hd"><div><h1>{E(qt.get(cur["QuestName"]))}</h1><div style="margin-top:8px"><span class="chip">{cur["QuestID"]}</span></div></div><div class="sp"></div><div class="gb">複製　Ctrl+D</div><div class="gb">更多 ▾</div></div>
<div class="grid6">{cells}</div>
<div><div class="sec">QuestChatContent　<span class="sm">{len(cur["QuestChatContent"])} 項，文字直接顯示、可以原地改</span></div><div class="lines">{chat}</div></div>
<div class="sec" style="margin:0">子表　<span class="sm">4 張，每張列數很少，自動全部攤開</span><span class="sp"></span><span class="pill">改用分頁</span></div>
{"".join(subblock(s) for s in allsubs)}</div>'''))
print("weapon nz",len(nz),"zs",len(zs),"forge show",len(show),"allz",len(allz)); print(simple); print({s:len(cur.get(s) or []) for s in allsubs})
