# -*- coding: utf-8 -*-
"""数据一致性检查（第 2 轮核价）。运行：py consistency_check.py"""
import importlib.util, json, os, collections, io

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("tool", os.path.join(HERE, "plus.py"))
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)

table = json.load(io.open(os.path.join(HERE, "prices.json"), encoding="utf-8"))
issues = []
stats = {}

# 1) 内嵌价 vs prices.json
for label, items in m.PRICE_TABLES:
    sec = table.get(label, {})
    for it in items:
        if sec.get(it["name"]) != it["price"]:
            issues.append("内外价不一致 %s/%s: %s vs %s" % (label, it["name"], it["price"], sec.get(it["name"])))
    for name in sec:
        if name not in {x["name"] for x in items}:
            issues.append("prices.json 多余条目 %s/%s" % (label, name))
    stats[label] = len(items)

# 2) 重名
for label, items in m.PRICE_TABLES:
    dup = [n for n, c in collections.Counter(x["name"] for x in items).items() if c > 1]
    for n in dup:
        issues.append("重名 %s/%s" % (label, n))

# 3) 必填字段与类型
REQ = {
    "CPU": ("name", "socket", "tdp", "price"),
    "主板": ("name", "socket", "form", "ram", "price"),
    "内存": ("name", "type", "capacity", "sticks", "price"),
    "显卡": ("name", "tdp", "length", "price", "tags"),
    "硬盘": ("name", "capacity", "kind", "price"),
    "电源": ("name", "watt", "price"),
    "散热器": ("name", "type", "max_tdp", "height", "radiator", "price"),
    "机箱": ("name", "forms", "max_gpu", "max_cooler", "max_radiator", "price"),
}
for label, items in m.PRICE_TABLES:
    for it in items:
        for k in REQ[label]:
            if k not in it:
                issues.append("缺字段 %s/%s: %s" % (label, it["name"], k))
        if not isinstance(it.get("price"), int):
            issues.append("价格非整数 %s/%s" % (label, it["name"]))
for c in m.SIM_COOLERS:
    if c["type"] not in ("air", "liquid"):
        issues.append("散热器 type 非法 %s" % c["name"])
    if c["type"] == "liquid" and (c["radiator"] not in (120, 240, 280, 360, 420) or c["height"] != 0):
        issues.append("水冷字段异常 %s: radiator=%s height=%s" % (c["name"], c["radiator"], c["height"]))
    if c["type"] == "air" and (c["radiator"] != 0 or c["height"] <= 0):
        issues.append("风冷字段异常 %s: radiator=%s height=%s" % (c["name"], c["radiator"], c["height"]))

# 4) 价格库（界面 1）与内嵌表同价
for row in m.get_catalog_items():
    hit = m.item_of(row["category"], row["name"])
    if hit is None or hit["price"] != row["price"]:
        issues.append("价格库取价异常 %s/%s" % (row["category"], row["name"]))

# 5) 预算生成器（界面 3）报告里的配件价与价格表一致，且总价=配件和
import re
samples = [(3000, "办公/家用", "不限（均衡）"), (8000, "主流3A游戏", "优先A卡"),
           (12000, "2K高刷游戏", "优先N卡"), (25000, "视频剪辑/生产力", "优先I卡"),
           (5000, "主流3A游戏", "优先核显")]
for b, u, p in samples:
    r = m.generate_budget_build(b, u, p)
    if "总价核对：" not in r:
        stats.setdefault("skip_no_solution", []).append((b, u, p))
        continue
    line = [l for l in r.splitlines() if l.startswith("总价核对：")][0]
    nums = [int(x) for x in re.findall(r"\d+", line.split("=")[0])]
    total = int(re.search(r"整机参考总价：￥(\d+)", r).group(1))
    if sum(nums) != total or int(line.split("=")[1].strip()) != total:
        issues.append("总价核对失败 %s/%s/%s" % (b, u, p))
    for l in r.splitlines():
        mm = re.match(r"^(CPU|主板|内存|显卡|硬盘|电源|散热|机箱)：.*参考价：￥(\d+)$", l)
        if mm:
            cat = mm.group(1) if mm.group(1) != "散热" else "散热器"
            if cat in table and str(mm.group(2)) not in {str(v) for v in table[cat].values()}:
                issues.append("报告配件价不在价格表 %s" % l[:50])

# 6) 装机模拟器（界面 2）兼容性函数对新散热器/机箱不报错
for c in m.SIM_EXTRA_COOLERS[:5]:
    for case in m.SIM_EXTRA_CASES[:2]:
        try:
            m.check_sim_build(m.SIM_CPUS[0], m.SIM_BOARDS[0], m.SIM_RAMS[0], m.SIM_GPUS[0],
                              m.SIM_SSDS[0], m.SIM_PSUS[0], c, case)
        except Exception as exc:
            issues.append("兼容性函数崩溃 cooler=%s case=%s: %s" % (c["name"], case["name"], exc))

# 7) 同芯片显卡价格分布（异常倒挂只报告，不算错误）
chip_groups = collections.defaultdict(list)
for g in m.SIM_GPUS:
    if g.get("chip") and g.get("price", 0) > 0:
        chip_groups[g["chip"]].append(g["price"])
wide = {c: (min(v), max(v)) for c, v in chip_groups.items() if len(v) > 2 and max(v) > min(v) * 2.5}
stats["chip_price_wide"] = wide

# 8) 桌面副本 vs 软件目录
desk = r"C:/Users/LCY/Desktop/prices.json"
if os.path.exists(desk):
    d = json.load(io.open(desk, encoding="utf-8"))
    diff = sum(1 for k in table if k != "_info" and k in d
               for n, v in table[k].items() if d[k].get(n) != v)
    stats["desktop_price_diff_before_sync"] = diff

print(json.dumps({"stats": stats, "issues": issues}, ensure_ascii=False, indent=2))
