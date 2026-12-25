#!/usr/bin/env python3
"""gen_budget_todos.py — 由 HouseSpec 生成装修工作台的预算草案 + 待办初始清单

作者：腾哥（house-workbench 技能）

用法:
    python scripts/gen_budget_todos.py <spec.json> <输出目录> [--start-date 2027-03-01] [--name 户型名]

输出:
    <输出目录>/budget_draft.json   预算草案（工作台数据表结构，备注均带"自动草案"）
    <输出目录>/budget_draft.csv    同内容 CSV（Excel 可开）
    <输出目录>/todos_draft.json    待办初始清单（挂施工阶段、按开工日推建议时间）
    <输出目录>/todos_draft.csv     同内容 CSV
    控制台打印汇总，供智能体向用户报告。

逻辑: 房间面积/墙长/门窗数/家具数 → 八大施工阶段工程量 × reference/budget-prices.json 参考单价。
估算口径保守取中值，写入工作台后用户可逐条改单价；不想要的条目按备注"自动草案"筛选整批删除。
"""
import argparse
import csv
import json
import math
import os
import sys
from datetime import date, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
PRICES_PATH = os.path.join(HERE, "..", "reference", "budget-prices.json")

WET_KW = ("厨", "卫", "浴", "阳台")
BATH_KW = ("卫", "浴")


def load_prices():
    with open(PRICES_PATH, encoding="utf-8") as f:
        return json.load(f)


def room_area(r):
    """房间面积（㎡）：优先显式 area，其次 w*d，缺失返回 0"""
    a = r.get("area")
    if a:
        return float(a)
    w, d = r.get("w"), r.get("d")
    if w and d:
        return float(w) * float(d) / 1e6  # mm → ㎡
    return 0.0


def is_wet(r):
    return any(k in (r.get("name") or "") for k in WET_KW)


def is_bath(r):
    return any(k in (r.get("name") or "") for k in BATH_KW)


def wall_len_m(w):
    """墙长（米）：兼容 spec 的 pts/from-to 和识别草稿的 a/b 端点（mm 坐标）"""
    for keys in (["pts"], ["from", "to"], ["a", "b"]):
        pts = [w.get(k) for k in keys]
        if all(pts):
            break
    else:
        pts = None
    try:
        (x1, y1), (x2, y2) = [(float(p[0]), float(p[1])) for p in pts]
        return math.hypot(x2 - x1, y2 - y1) / 1000.0
    except (TypeError, ValueError, IndexError):
        return 0.0


def collect(spec):
    rooms = spec.get("rooms", []) or []
    total = sum(room_area(r) for r in rooms)
    if total <= 0:
        # 兜底1：外框字段
        o = spec.get("outline") or {}
        if o.get("w") and o.get("d"):
            total = float(o["w"]) * float(o["d"]) / 1e6
    if total <= 0:
        # 兜底2：墙段端点外框（mm 坐标）
        xs, ys = [], []
        for w in spec.get("walls", []):
            for k in ("pts", "from", "to", "a", "b"):
                p = w.get(k)
                if isinstance(p, (list, tuple)) and len(p) == 2:
                    try:
                        xs.append(float(p[0])); ys.append(float(p[1]))
                    except (TypeError, ValueError):
                        pass
        if xs and ys:
            total = (max(xs) - min(xs)) * (max(ys) - min(ys)) / 1e6
    wet = sum(room_area(r) for r in rooms if is_wet(r))
    bath = sum(room_area(r) for r in rooms if is_bath(r))
    if total > 0 and wet <= 0:
        # 兜底：房间没写面积/尺寸时按常规比例估（湿区≈15%、卫生间≈8%）
        wet = total * 0.15
        bath = total * 0.08
    interior = sum(wall_len_m(w) for w in spec.get("walls", []) if not w.get("bearing"))
    n_doors = len(spec.get("doors", []) or [])
    n_windows = len(spec.get("windows", []) or [])
    if not n_doors and not n_windows:
        # 墙 openings 格式：door / window 都挂在墙上
        for w in spec.get("walls", []):
            for op in w.get("openings", []) or []:
                t = (op.get("type") or "").lower()
                if t == "door":
                    n_doors += 1
                elif t == "window":
                    n_windows += 1
    n_furn = len(spec.get("furn", []) or spec.get("furniture", []) or [])
    return dict(total=total, wet=wet, bath=bath, interior=interior,
                doors=n_doors, windows=n_windows, furn=n_furn)


def budget_items(spec, P, name):
    m = collect(spec)
    area = round(m["total"], 1)
    items = []

    def add(nm, cat, stage, amount, note):
        items.append(dict(name=nm, category=cat, stage=stage,
                          budget=round(amount), actual=0, note=note))

    add("设计费（按面积估算）", "其他", "design",
        area * P["design_fee_per_m2"], f"自动草案：{area}㎡ × {P['design_fee_per_m2']}元/㎡")
    add("拆墙 + 垃圾清运", "人工", "demo",
        m["interior"] * P["demo_demo_per_m"] + P["demo_trash"],
        f"自动草案：非承重墙约 {m['interior']:.0f}m × {P['demo_demo_per_m']}元/m + 清运 {P['demo_trash']}元")
    add("水电改造（含材料）", "人工", "mep",
        area * P["mep_per_m2"],
        f"自动草案：{area}㎡ × {P['mep_per_m2']}元/㎡（点位确认后按米数重估）")
    add("卫生间 + 阳台防水", "辅材", "mason",
        max(m["bath"] * 2.2, 8) * P["mason_waterproof_per_m2"],
        f"自动草案：湿区地面+墙面约 {max(m['bath'] * 2.2, 8):.0f}㎡")
    add("厨卫阳台墙地砖 + 美缝", "主材", "mason",
        max(m["wet"], 5) * P["mason_tile_per_m2"],
        f"自动草案：湿区贴砖面积约 {max(m['wet'], 5):.0f}㎡ × {P['mason_tile_per_m2']}元/㎡")
    add("全屋墙面腻子 + 乳胶漆", "辅材", "paint",
        area * P["paint_wall_factor"] * P["paint_per_m2_wall"],
        f"自动草案：墙面约 {area * P['paint_wall_factor']:.0f}㎡（套内×{P['paint_wall_factor']}）")
    add(f"室内门 {m['doors']} 樘", "主材", "install",
        m["doors"] * P["install_door_each"],
        f"自动草案：识别到 {m['doors']} 个门 × {P['install_door_each']}元/樘（含门套）")
    add("灯具 / 洁具 / 五金安装辅材", "辅材", "install",
        P["install_misc"], "自动草案：安装阶段杂项参考值")
    add("软装家具（沙发床柜窗帘等）", "家具", "soft",
        area * P["soft_furn_per_m2"],
        f"自动草案：按 {area}㎡ 全屋软装参考值（图上识别家具 {m['furn']} 件）")
    add("开荒保洁 + 通风检测", "其他", "done",
        area * P["done_clean_per_m2"],
        f"自动草案：{area}㎡ × {P['done_clean_per_m2']}元/㎡")
    return items, m, area


TODOS = [
    # (事项, 阶段, 分类, 优先级, 开工后第几天截止, 备注)
    ("确认设计方案与报价单", "design", "其他", "高", -10, "自动草案：开工前完成"),
    ("拆改交底 + 保护地垫/门窗", "demo", "人工", "高", 1, "自动草案"),
    ("水电定位交底（逐点位确认）", "mep", "人工", "高", 3, "自动草案：和设计师/工长现场定开关插座位"),
    ("中央空调/新风/地暖进场确认", "mep", "家电", "高", 5, "自动草案：如有，需在水电前定位"),
    ("水电验收 + 拍照存档管线图", "mep", "人工", "高", 12, "自动草案"),
    ("瓷砖/防水材料下单并确认送货", "mason", "主材", "高", 12, "自动草案：瓦工进场前到货"),
    ("闭水试验验收（48h）", "mason", "人工", "高", 20, "自动草案"),
    ("油漆色卡确认", "paint", "辅材", "中", 30, "自动草案"),
    ("木门/橱柜/衣柜复尺下单", "install", "主材", "高", 30, "自动草案：瓦工完成后量准"),
    ("灯具/洁具/开关面板购买", "install", "家电", "中", 45, "自动草案"),
    ("家具/窗帘/软装下单", "soft", "家具", "中", 55, "自动草案"),
    ("开荒保洁预约", "done", "其他", "低", 65, "自动草案"),
]


def todo_items(start_date):
    out = []
    base = date.fromisoformat(start_date) if start_date else None
    for title, stage, cat, pri, offset, note in TODOS:
        due = ""
        if base:
            due = (base + timedelta(days=offset)).isoformat()
        out.append(dict(title=title, stage=stage, category=cat, pri=pri,
                        due=due, start="", note=note))
    return out


def write_csv(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("spec")
    ap.add_argument("outdir")
    ap.add_argument("--start-date", default="")
    ap.add_argument("--name", default="户型")
    a = ap.parse_args()

    with open(a.spec, encoding="utf-8") as f:
        spec = json.load(f)
    P = load_prices()
    os.makedirs(a.outdir, exist_ok=True)

    items, m, area = budget_items(spec, P, a.name)
    total_b = sum(x["budget"] for x in items)

    bpath = os.path.join(a.outdir, "budget_draft.json")
    with open(bpath, "w", encoding="utf-8") as f:
        json.dump(items, f, ensure_ascii=False, indent=2)
    write_csv(os.path.join(a.outdir, "budget_draft.csv"),
              ["项目", "分类", "施工阶段", "预算金额", "实际花销", "备注"],
              [[x["name"], x["category"], x["stage"], x["budget"], x["actual"], x["note"]] for x in items])

    todos = todo_items(a.start_date)
    tpath = os.path.join(a.outdir, "todos_draft.json")
    with open(tpath, "w", encoding="utf-8") as f:
        json.dump(todos, f, ensure_ascii=False, indent=2)
    write_csv(os.path.join(a.outdir, "todos_draft.csv"),
              ["事项", "阶段", "分类", "优先级", "截止日", "备注"],
              [[x["title"], x["stage"], x["category"], x["pri"], x["due"], x["note"]] for x in todos])

    print(f"户型: {a.name}  面积约 {area}㎡")
    print(f"识别: 非承重墙 {m['interior']:.0f}m · 门 {m['doors']} · 窗 {m['windows']} · 家具 {m['furn']} 件")
    print(f"预算草案 {len(items)} 条，合计约 ¥{total_b:,}（参考单价，可在工作台逐条修改）")
    for x in items:
        print(f"  [{x['stage']}] {x['name']}: ¥{x['budget']:,}")
    print(f"待办初始清单 {len(todos)} 条" + (f"（按开工日 {a.start_date} 推算）" if a.start_date else "（未给开工日，截止日为空）"))
    print(f"输出: {bpath}\n      {tpath}\n      同目录 CSV 各一份")


if __name__ == "__main__":
    main()
