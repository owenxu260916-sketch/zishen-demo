#!/usr/bin/env python3
"""解析锦意千川逐条报表 -> data.json，并生成单文件版 index-standalone.html（内嵌数据）。
用法: python3 build_data.py <推直播xlsx> [推商品xlsx]
同步任务每2小时导出新报表后调用本脚本，再推送 data.json+index.html 到托管。"""
import openpyxl, json, sys, os, datetime
def num(v):
    try: return float(str(v).replace(",","").replace("%","") or 0)
    except: return 0.0
def parse(fn):
    wb=openpyxl.load_workbook(fn); ws=wb.active
    rows=list(ws.iter_rows(values_only=True)); hdr=rows[0]
    idx={h:i for i,h in enumerate(hdr) if h}
    out=[]
    for r in rows[1:]:
        name=r[idx["素材名称"]]
        if not name or "全部" in str(name): continue
        cost=num(r[idx["整体消耗"]]); amt=num(r[idx["整体成交金额"]]); ords=num(r[idx["整体成交订单数"]])
        net=num(r[idx["净成交金额"]]) if "净成交金额" in idx else 0
        netord=num(r[idx["净成交订单数"]]) if "净成交订单数" in idx else 0
        settle=num(r[idx["7日结算金额"]]) if "7日结算金额" in idx else None
        out.append({"name":str(name),"id":str(r[idx["素材ID"]] or ""),"source":str(r[idx["素材来源"]] or ""),
          "cost":round(cost,2),"amount":round(amt,2),"orders":int(ords),
          "roi":round(amt/cost,2) if cost else 0,"net":round(net,2),"netOrders":int(netord),
          "netRoi":round(net/cost,2) if cost else 0,"settle7d":round(settle,2) if settle is not None else None,
          "plays":int(num(r[idx["视频播放数"]])) if "视频播放数" in idx else None})
    return out
live=parse(sys.argv[1]); prod=parse(sys.argv[2]) if len(sys.argv)>2 else []
def agg(m):
    c=sum(x["cost"] for x in m); a=sum(x["amount"] for x in m); o=sum(x["orders"] for x in m)
    return {"count":len(m),"deal":sum(1 for x in m if x["orders"]>0),"zero":sum(1 for x in m if x["orders"]==0),
      "cost":round(c,2),"amount":round(a,2),"orders":o,"roi":round(a/c,2) if c else 0,
      "settle7d":round(sum(x["settle7d"] or 0 for x in m),2),"avgCost":round(c/o,2) if o else 0}
data={"shop":"锦意丝盛高专卖店","period":"2026-12-01 至 2026-12-30","updated":"2026-12-31 22:12",
 "breakeven":3.10,"live":agg(live),"product":agg(prod),
 "today":{"cost":1244.74,"net":1856,"netOrders":14,"netRoi":1.49,"balance":4329.25,
   "compassAmount":2134,"compassOrders":16,"refund":2935.88,"refundOrders":24,"experience":90},
 "month30":{"amount":200513,"orders":1553,"settle":65424.10,"refundRate":67.98},
 "materials":sorted(live,key=lambda x:-x["cost"])}
here=os.path.dirname(os.path.abspath(__file__))
json.dump(data,open(os.path.join(here,"data.json"),"w"),ensure_ascii=False)
tpl=open(os.path.join(here,"index.html")).read()
standalone=tpl.replace("/*__DATA__*/null",json.dumps(data,ensure_ascii=False))
open(os.path.join(here,"index-standalone.html"),"w").write(standalone)
print(json.dumps({"live":data["live"],"product":data["product"]},ensure_ascii=False))

# --- 同步机制: 生成内嵌版 index.html (客户打开必看, 不依赖 fetch) ---
def build_embedded():
    import pathlib
    base=pathlib.Path(__file__).parent
    tpl=(base/'index.html').read_text()
    data=(base/'data.json').read_text().replace('</','<\\/')
    import re
    tpl=re.sub(r'const EMBED=.*?;\nasync function load', 'const EMBED='+data+';\nasync function load', tpl, count=1, flags=re.S)
    (base/'index.html').write_text(tpl)
    (base/'index-standalone.html').write_text(tpl)
