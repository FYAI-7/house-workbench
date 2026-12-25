#!/usr/bin/env python3
"""merge_drafts.py — 把技能产出的草案合并进装修工作台数据（模拟技能"写入工作台数据表"步骤）
作者：腾哥（house-workbench 技能）
用法: python merge_drafts.py <现有DB备份.json|空> <budget_draft.json> <todos_draft.json> <设计器文件名> <输出.json>
合并规则: 预算/待办条目直接追加（备注已带"自动草案"）；登记一条设计版本。
"""
import json
import sys
from datetime import date

def main():
    db_path, budget_path, todos_path, designer_file, out_path = sys.argv[1:6]
    try:
        db = json.load(open(db_path, encoding="utf-8"))
    except Exception:
        db = None
    if not db or not isinstance(db, dict) or "tasks" not in db:
        raise SystemExit("需要一个工作台数据 JSON（可先在工作台点'导出备份'）")
    budget = json.load(open(budget_path, encoding="utf-8"))
    todos = json.load(open(todos_path, encoding="utf-8"))
    uid = lambda: str(int(date.today().strftime("%Y%m%d%H%M%S"))) + "d"
    for b in budget:
        b["id"] = uid(); b["demo"] = False
    for t in todos:
        t["id"] = uid(); t["demo"] = False; t["done"] = False; t["doneDate"] = None
    db["budget"] = db.get("budget", []) + budget
    db["tasks"] = db.get("tasks", []) + todos
    db.setdefault("designs", []).append(dict(
        id=uid(), name=sys.argv[6] if len(sys.argv) > 6 else "户型设计 · 技能生成",
        date=date.today().isoformat(), area=db.get("profile", {}).get("area", 0),
        rooms=0, file=designer_file, note="技能生成（含预算/待办草案落表）", demo=False))
    json.dump(db, open(out_path, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print(f"合并完成: 预算 +{len(budget)} 条, 待办 +{len(todos)} 条, 设计版本 +1 → {out_path}")

if __name__ == "__main__":
    main()
