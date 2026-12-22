import json,re,collections,html,glob,os
J=r"D:/HLO/HolyLand/engine/HLO/Assets/AddressablesAssets/Json/"
L=lambda n: json.load(open(J+n,encoding="utf-8"))
css=re.search(r"<style>(.*?)</style>",open("mock.html",encoding="utf-8").read(),re.S).group(1)
css+="""
.tile{border-radius:8px;display:grid;place-items:center;font-weight:700;color:#16171b}
.grid6{display:grid;grid-template-columns:repeat(6,1fr);gap:8px}
.tog.off{background:#3a3d46}.tog.off:after{right:auto;left:2px;background:#8a8e99}
table{border-collapse:separate;border-spacing:0 4px;width:100%}
th{font-weight:400;font-size:11.5px;color:#8a8e99;text-align:left;padding:2px 12px}
td{background:#24262d;padding:7px 12px}td:first-child{border-radius:8px 0 0 8px;color:#8a8e99;width:44px}td:last-child{border-radius:0 8px 8px 0}
.trow{display:flex;align-items:center;gap:16px;padding:9px 14px;border-radius:9px}
.trow .id{width:300px;color:#8a8e99;font-size:12px;flex:none}.trow .tx{flex:1;font-size:14px}
.trow:nth-child(even){background:#202228}
.trow.ed{background:#24262d;box-shadow:inset 0 0 0 1.5px #7c8cf8;align-items:flex-start;padding:12px 14px}
.grp{padding:14px 14px 6px;color:#8a8e99;font-size:12px;display:flex;gap:8px}
"""
top=lambda fn,tabs:f'''<div class="top"><div class="logo">{{}}</div><b>JsonEditor</b><div class="file"><span class="dot"></span>{fn}</div><div class="gb" style="border:0">＋</div><div class="tabs">{"".join(f'<div class="{"on" if i==0 else ""}">{t}</div>' for i,t in enumerate(tabs))}</div><div class="sp"></div><div class="gb">搜尋　Ctrl+F</div><div class="gb">健檢</div><div class="gb">驗證規則</div><div class="gb">更多 ▾</div><div class="pb">儲存</div></div>'''
texts={}
for f in glob.glob(J+"*Text.json"):
    for x in L(os.path.basename(f)):
        if "TextID" in x: texts[x["TextID"]]=x.get("TextContent","")
T=lambda k: texts.get(k,k)
cfg=json.load(open("config.json",encoding="utf-8"))
mk=[k for k in cfg if "Monster.json" in k and "HolyLand" in k][0]; mc=cfg[mk]["Monster"]["columns"]
cols=["#5ec27a","#f5b84a","#60a5fa","#f87171","#a78bfa","#fb923c"]
d=L("Monster.json"); cur=[x for x in d if x["MonsterCodeID"]=="Monster_Origin_1"][0]
cnt=collections.OrderedDict()
for x in d: cnt[x["AreaID"]]=cnt.get(x["AreaID"],0)+1
jobs="".join(f'<div class="job{" on" if a==cur["AreaID"] else ""}"><i style="background:{cols[i%6]}"></i>{html.escape(T("TM_"+a+"_Name")) if ("TM_"+a+"_Name") in texts else a}<b>{n}</b></div>' for i,(a,n) in enumerate(cnt.items()))
rows=""
for i,x in enumerate(d[2:19]):
    nm=T(x["Name"]); on=x is cur
    rows+=f'<div class="row{" on" if on else ""}"><div class="tile" style="width:32px;height:32px;background:{cols[list(cnt).index(x["AreaID"])%6]}">{nm[0]}</div><div class="n"><div>{nm}</div><div class="mut sm">{x["MonsterCodeID"]}</div></div><span class="lv">Lv {x["Lv"]}</span></div>'
skip={"MonsterCodeID","Name","Area","AreaID","Lv","Class","ClassID","Type","TypeID","MonsterSpawnPosList","MonsterSkillList"}
cells=""
for k,v in cur.items():
    if k in skip: continue
    note=(mc.get(k,{}).get("note") or "").split("\n")[0].strip()
    lab=note if note else k
    val=f'<span class="tog{"" if v else " off"}"></span>' if isinstance(v,bool) else f'<span>{v}</span>'
    cells+=f'<div class="f"><label>{html.escape(lab)}</label>{val}</div>'
sp=cur["MonsterSpawnPosList"]; sk=cur.get("MonsterSkillList",[])
trs="".join(f'<tr><td>{i+1}</td><td>{p["SpawnPosX"]}</td><td>{p["SpawnPosY"]}</td><td>{p["SpawnPosZ"]}</td></tr>' for i,p in enumerate(sp[:6]))
BS=chr(92)
mon=f'''<!doctype html><html><head><meta charset="utf-8"><style>{css}</style></head><body>{top("Monster.json",["怪物資料"])}
<div class="main"><div class="pane jobs"><div class="h mut sm">區域<span class="sp"></span>{len(d)} 隻</div>{jobs}</div>
<div class="pane list"><div class="search"><div class="inp">搜尋名稱或 ID…</div><div class="gb">條件</div><div class="gb" style="color:#7c8cf8;border-color:#3b4170">＋ 新增</div></div>{rows}</div>
<div class="pane det"><div class="hd"><div class="tile" style="width:68px;height:68px;border-radius:12px;font-size:28px;background:#5ec27a">{T(cur["Name"])[0]}</div><div><h1>{T(cur["Name"])}</h1><div style="margin-top:8px"><span class="chip">{cur["MonsterCodeID"]}</span><span class="chip">{T(cur["Area"])}</span><span class="chip">Lv {cur["Lv"]}</span><span class="chip">{T(cur["Class"])}</span><span class="chip">{T(cur["Type"])}</span></div></div><div class="sp"></div><div class="gb">複製　Ctrl+D</div><div class="gb">更多 ▾</div></div>
<div><div class="sec">欄位　<span class="sm">{len(cur)-len(skip)} 欄，一個畫面放完</span></div><div class="grid6">{cells}</div></div>
<div style="flex:1;min-height:0"><div class="et"><div class="on">生怪點　{len(sp)}</div><div>怪物技能　{len(sk)}</div><span class="sp"></span><div class="gb" style="color:#7c8cf8;border-color:#3b4170">＋ 新增一列</div></div>
<table><tr><th>#</th><th>SpawnPosX</th><th>SpawnPosY</th><th>SpawnPosZ</th></tr>{trs}</table><div class="mut sm" style="padding:8px 12px">還有 {len(sp)-6} 列…</div></div>
<div class="mk" style="left:-4px;top:8px">1</div><div class="mk" style="left:-4px;top:112px">2</div><div class="mk" style="left:-4px;top:500px">3</div>
</div></div><div class="status">已儲存<span class="sp"></span>{J.replace("/",BS)}Monster.json</div></body></html>'''
open("mock_monster.html","w",encoding="utf-8").write(mon)
st=L("SkillText.json")
def hl(t):
    t=html.escape(t)
    return re.sub(r"\{([^{}:]+):([^{}]+)\}",r'<span class="r">{</span><span class="d">\1</span><span class="r">:\2}</span>',t)
i0=[i for i,x in enumerate(st) if x["TextID"]=="TM_Paladin_1_Name"][0]
body=""
for x in st[i0:i0+34]:
    ed = x["TextID"]=="TM_Paladin_5_Intro"
    extra='<div class="mut sm" style="margin-top:8px">用在：技能資料 › Paladin_5 › 說明　·　只有這 1 筆在用</div>' if ed else ""
    body+=f'<div class="trow{" ed" if ed else ""}"><div class="id">{x["TextID"]}</div><div class="tx">{hl(x["TextContent"])}{extra}</div></div>'
txt=f'''<!doctype html><html><head><meta charset="utf-8"><style>{css}</style></head><body>{top("SkillText.json",["技能文字"])}
<div class="main"><div class="pane det" style="padding:14px 18px;gap:8px"><div class="search" style="margin:0"><div class="inp">搜尋 ID 或內容…　例：聖騎士、Paladin_5、傷害</div><div class="gb">只看空白</div><div class="gb">只看沒被用到</div><div class="gb" style="color:#7c8cf8;border-color:#3b4170">＋ 新增</div></div>
<div class="grp"><span style="width:300px">文字 ID</span><span>內容</span><span class="sp"></span><span>{len(st)} 筆</span></div><div style="overflow:hidden;flex:1">{body}</div>
<div class="mk" style="left:-4px;top:8px">1</div><div class="mk" style="left:-4px;top:330px">2</div>
</div></div><div class="status">已儲存<span class="sp"></span>{J.replace("/",BS)}SkillText.json</div></body></html>'''
open("mock_text.html","w",encoding="utf-8").write(txt)
print(len(sp),len(sk),len(st),T(cur["Area"]),T(cur["Class"]),T(cur["Type"]))
