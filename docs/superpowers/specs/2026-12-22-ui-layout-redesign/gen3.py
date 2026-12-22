import json,re,collections,html
J=r"D:/HLO/HolyLand/engine/HLO/Assets/AddressablesAssets/Json/"
st=json.load(open(J+"SkillText.json",encoding="utf-8"))
css=re.search(r"<style>(.*?)</style>",open("mock.html",encoding="utf-8").read(),re.S).group(1)
css+="""
.cards{column-count:2;column-gap:10px;flex:1;overflow:hidden}
.card{break-inside:avoid;background:#24262d;border-radius:10px;padding:10px 14px 12px;margin-bottom:10px}
.card.ed{box-shadow:inset 0 0 0 1.5px #7c8cf8}
.card .k{font-size:11.5px;color:#6f7380;margin-bottom:6px;display:flex}
.ln{display:flex;gap:12px;padding:3px 0;line-height:1.6}
.ln label{width:44px;flex:none;color:#8a8e99;font-size:12px;padding-top:1px}
.ln div{flex:1;font-size:13.5px}
.ebox{background:#16171b;border-radius:7px;padding:6px 10px}
"""
def hl(t):
    t=html.escape(t)
    return re.sub(r"\{([^{}:]+):([^{}]+)\}",r'<span class="r">{</span><span class="d">\1</span><span class="r">:\2}</span>',t)
grp=collections.OrderedDict()
for x in st:
    k=x["TextID"]; a,_,b=k.rpartition("_")
    grp.setdefault(a or k,[]).append((b,x["TextContent"]))
top2=collections.OrderedDict()
for g,rows in grp.items():
    a=g.rpartition("_")[0] or g
    top2.setdefault(a,[]).append(g)
print(len(st),len(grp),len(top2)); print([(k,len(v)) for k,v in list(top2.items())[:8]])
sizes=collections.Counter(len(v) for v in grp.values()); print(sizes)
sel="TM_Paladin"
left="".join(f'<div class="job{" on" if a==sel else ""}">{a}<b>{len(v)}</b></div>' for a,v in list(top2.items())[:26])
cards=""
for g in top2[sel][:16]:
    ed= g=="TM_Paladin_5"
    lines=""
    for b,t in grp[g]:
        box=' class="ebox"' if ed and b=="Intro" else ""
        lines+=f'<div class="ln"><label>{b}</label><div{box}>{hl(t)}</div></div>'
    use='<span class="sp"></span><span>1 個地方在用</span>' if ed else ""
    cards+=f'<div class="card{" ed" if ed else ""}"><div class="k">{g}{use}</div>{lines}</div>'
BS=chr(92)
h=f'''<!doctype html><html><head><meta charset="utf-8"><style>{css}</style></head><body>
<div class="top"><div class="logo">{{}}</div><b>JsonEditor</b><div class="file"><span class="dot"></span>SkillText.json</div><div class="gb" style="border:0">＋</div><div class="tabs"><div class="on">SkillText</div></div><div class="sp"></div><div class="gb">搜尋　Ctrl+F</div><div class="gb">健檢</div><div class="gb">驗證規則</div><div class="gb">更多 ▾</div><div class="pb">儲存</div></div>
<div class="main"><div class="pane jobs" style="width:200px"><div class="h mut sm">TextID 前綴<span class="sp"></span>{len(st)} 筆</div>{left}</div>
<div class="pane det" style="padding:12px 14px;gap:10px"><div class="search" style="margin:0"><div class="inp">搜尋 ID 或內容…</div><div class="gb">分組：照 ID 前綴 ▾</div><div class="gb">格子檢視</div><div class="gb" style="color:#7c8cf8;border-color:#3b4170">＋ 新增</div></div>
<div class="cards">{cards}</div>
<div class="mk" style="left:-10px;top:60px">2</div><div class="mk" style="left:560px;top:10px">3</div>
</div></div><div class="status">已儲存<span class="sp"></span>{J.replace("/",BS)}SkillText.json</div>
<div class="mk" style="left:196px;top:62px">1</div></body></html>'''
open("mock_textA.html","w",encoding="utf-8").write(h)
