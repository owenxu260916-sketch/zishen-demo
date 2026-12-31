#!/usr/bin/env python3
"""自审外部完整版数据构建：解析锦意千川逐条报表 -> data.json + 内嵌首屏 index.html。
用法: python3 build_data.py <推直播xlsx> [推商品xlsx] [上期推直播xlsx]
每2小时同步导出新报表后调用，再推送 index.html+data.json 到 zishen-demo main，Pages 自动更新，链接不变。
金额单位人民币元。"""
import openpyxl, json, sys, os

def num(v):
    try: return float(str(v).replace(",", "").replace("%", "") or 0)
    except Exception: return 0.0

def parse(fn):
    wb = openpyxl.load_workbook(fn); ws = wb.active
    rows = list(ws.iter_rows(values_only=True)); hdr = rows[0]
    idx = {h: i for i, h in enumerate(hdr) if h}
    def g(r, name, default=None):
        return r[idx[name]] if name in idx else default
    out = []
    for r in rows[1:]:
        name = g(r, "素材名称")
        if not name or "全部" in str(name): continue
        cost = num(g(r, "整体消耗")); amt = num(g(r, "整体成交金额")); ords = num(g(r, "整体成交订单数"))
        net = num(g(r, "净成交金额")); netord = num(g(r, "净成交订单数"))
        settle = g(r, "7日结算金额")
        out.append({
            "name": str(name), "id": str(g(r, "素材ID") or ""), "source": str(g(r, "素材来源") or ""),
            "duration": str(g(r, "素材时长") or ""), "created": str(g(r, "素材创建时间") or ""),
            "cost": round(cost, 2), "amount": round(amt, 2), "orders": int(ords),
            "roi": round(amt / cost, 2) if cost else 0,
            "net": round(net, 2), "netOrders": int(netord),
            "netRoi": round(net / cost, 2) if cost else 0,
            "netCost": round(cost / netord, 2) if netord else None,
            "settle7d": round(num(settle), 2) if settle is not None else None,
            "plays": int(num(g(r, "视频播放数"))), "ctr": round(num(g(r, "整体点击率")), 2),
            "completion": round(num(g(r, "视频完播率")), 2), "play2s": round(num(g(r, "2秒播放率")), 2),
            "likes": int(num(g(r, "视频点赞数"))), "comments": int(num(g(r, "视频评论数"))),
            "refund1hRate": round(num(g(r, "1小时内退款率")), 2),
        })
    return out

def agg(m):
    c = sum(x["cost"] for x in m); a = sum(x["amount"] for x in m); o = sum(x["orders"] for x in m)
    n = sum(x["net"] for x in m)
    return {"count": len(m), "deal": sum(1 for x in m if x["orders"] > 0),
            "zero": sum(1 for x in m if x["orders"] == 0),
            "cost": round(c, 2), "amount": round(a, 2), "orders": o,
            "roi": round(a / c, 2) if c else 0, "net": round(n, 2),
            "netOrders": sum(x["netOrders"] for x in m),
            "settle7d": round(sum(x["settle7d"] or 0 for x in m), 2),
            "avgCost": round(c / o, 2) if o else 0,
            "plays": sum(x["plays"] for x in m)}

def weekly(m):
    # 周度口径：按素材创建时间归周（cohort），报表为30天聚合、无逐日消耗字段，
    # 故不是日历周消耗；各周之和+无日期AIGC=月度总盘。真实导出按周报表后可替换为日历周。
    ranges=[("12-01~12-07","2026-12-01","2026-12-07"),("12-08~12-14","2026-12-08","2026-12-14"),
            ("12-15~12-21","2026-12-15","2026-12-21"),("12-22~12-28","2026-12-22","2026-12-28"),
            ("12-29~12-30","2026-12-29","2026-12-30")]
    out=[]
    for label,a,b in ranges:
        g=[x for x in m if a<=str(x["created"])[:10]<=b]
        w=agg(g); w["label"]=label; out.append(w)
    g=[x for x in m if not str(x["created"]).startswith("2026")]
    w=agg(g); w["label"]="无创建日期(AIGC)"; out.append(w)
    for i,w in enumerate(out):
        prev=out[i-1] if 0<i<5 else None
        w["costWow"]=round((w["cost"]/prev["cost"]-1)*100,1) if prev and prev["cost"] else None
        w["roiWow"]=round(w["roi"]-prev["roi"],2) if prev else None
    return out

live = parse(sys.argv[1])
prod = parse(sys.argv[2]) if len(sys.argv) > 2 else []
prev = parse(sys.argv[3]) if len(sys.argv) > 3 else []
prev_by_key = {(x["id"] if x["id"] not in ("", "-") else x["source"] + "|" + x["name"]): x for x in prev}
total_cost = sum(x["cost"] for x in live) or 1
for x in live:
    key = x["id"] if x["id"] not in ("", "-") else x["source"] + "|" + x["name"]
    p = prev_by_key.get(key)
    x["costShare"] = round(x["cost"] / total_cost * 100, 2)
    if p is None:
        x["lifecycle"] = "首次出现"; x["prevRoi"] = None; x["roiChange"] = None; x["prevCost"] = None
    else:
        x["prevRoi"] = p["roi"]; x["prevCost"] = p["cost"]
        x["roiChange"] = round(x["roi"] - p["roi"], 2)
        x["lifecycle"] = "连续走弱" if x["roi"] < p["roi"] - 0.05 else ("再次投放·走强" if x["roi"] > p["roi"] + 0.05 else "再次投放")
    x["status"] = "达标" if x["roi"] >= 3.10 else ("零成交" if x["orders"] == 0 else "低于保本")

data = {
    "shop": "锦意丝盛高专卖店", "period": "2026-12-01 至 2026-12-30",
    "prevPeriod": "2026-11-27 至 2026-12-26", "updated": "2026-12-31 22:12",
    "breakeven": 3.10, "live": agg(live), "product": agg(prod), "prev": agg(prev) if prev else None,
    "today": {"cost": 1244.74, "net": 1856, "netOrders": 14, "netRoi": 1.49, "balance": 4329.25,
              "liveCost": 1018.97, "liveNetRoi": 1.82, "prodCost": 225.73, "prodNet": 0,
              "compassAmount": 2134, "compassOrders": 16, "refund": 2935.88, "refundOrders": 24, "experience": 90},
    "month30": {"amount": 200513, "orders": 1553, "settle": 65424.10, "refundRate": 67.98},
    "dailyTrend": [
        {"date": "12-26", "roi": 2.42}, {"date": "12-27", "roi": 2.97},
        {"date": "12-28", "roi": 2.43, "cost": 1976.58}, {"date": "12-29", "roi": 2.78, "cost": 1003.26},
        {"date": "12-30", "roi": 2.42, "cost": 1376.71}, {"date": "12-31", "roi": 1.49, "cost": 1244.74}],
    "weekly": weekly(live),
    "materials": sorted(live, key=lambda x: -x["cost"]),
}
here = os.path.dirname(os.path.abspath(__file__))
json.dump(data, open(os.path.join(here, "data.json"), "w"), ensure_ascii=False)
tpl_path = os.path.join(here, "template.html")
if os.path.exists(tpl_path):
    tpl = open(tpl_path).read()
    embedded = tpl.replace("/*__DATA__*/null", json.dumps(data, ensure_ascii=False))
    open(os.path.join(here, "index.html"), "w").write(embedded)
    open(os.path.join(here, "index-standalone.html"), "w").write(embedded)
print(json.dumps({"live": data["live"], "product": data["product"], "prev": data["prev"]}, ensure_ascii=False))
