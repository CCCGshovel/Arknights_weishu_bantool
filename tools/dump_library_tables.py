# -*- coding: utf-8 -*-
"""把本地库快照解析成可核对的表格（xlsx）

  py -3 tools/dump_library_tables.py                     # 解析默认版本
  py -3 tools/dump_library_tables.py --key CN-act3autochess-V3_1_1
产物：data/library/解析_<版本键>.xlsx
"""
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
LIB = ROOT / "data" / "library"
VER = LIB / "versions"
INDEX = LIB / "index.json"

HEAD_FONT = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="33556B")
CHG_FILL = PatternFill("solid", fgColor="FFF3D6")
NEW_FILL = PatternFill("solid", fgColor="E4F3E6")
DEL_FILL = PatternFill("solid", fgColor="FBE3E3")
WARN_FONT = Font(color="A63D2E")


def read(p: Path):
    return json.loads(p.read_text(encoding="utf-8"))


def clean(s):
    if not s:
        return ""
    s = s.replace("<@ba.vup>", "").replace("</>", "")
    s = re.sub(r"<([^<>]{1,20})>", r"\1", s)
    return re.sub(r"\s{2,}", " ", s.replace("\n", "")).strip()


def norm(s):
    """把「只差标点/全半角/空白/书名括号」的文本归成同一串，用于判断是否真改动"""
    s = clean(s)
    table = str.maketrans({"（": "(", "）": ")", "【": "[", "】": "]",
                           "＋": "+", "－": "-", "％": "%", "，": ",",
                           "。": ".", "；": ";", "：": ":", "　": " "})
    s = s.translate(table)
    s = re.sub(r"[\s,.;:!?…·\-]", "", s)
    s = re.sub(r"[()\[\]{}「」『』《》〈〉\"'“”‘’]", "", s)
    return s


TRIGGERS = ("战斗中", "获得时", "休整期结束时", "进入休整期时", "售出时",
            "部署时", "撤退时", "技能开启时", "在场时")


def strip_trig(x):
    changed = True
    while changed:
        changed = False
        for t in TRIGGERS:
            if x.startswith(t):
                x = x[len(t):]
                changed = True
    return x


def sig(s):
    """按分句去重后的签名：吃掉「重复片段」「触发时机加不加「」」「前置触发词有无」这类等价改写"""
    parts = re.split(r"[；;。]", s or "")
    out = {strip_trig(norm(p)) for p in parts if norm(p)}
    return tuple(sorted(x for x in out if x))


def nums(s):
    return sorted({float(x) for x in re.findall(r"\d+(?:\.\d+)?", s or "")})


def bonds_in(s, names):
    return sorted({n for n in names if n and n in (s or "")})


def sheet(wb, title, cols, rows, widths=None, freeze="A2", autofilter=True):
    ws = wb.create_sheet(title)
    ws.append(cols)
    for c in ws[1]:
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")
    for r in rows:
        ws.append(list(r))
    for i, w in enumerate(widths or [], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    if freeze:
        ws.freeze_panes = freeze
    if autofilter and ws.max_row > 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ws.max_row}"
    return ws


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--key", default="")
    a = ap.parse_args()
    idx = read(INDEX)
    keys = [v["key"] for v in idx["versions"]]
    key = a.key or idx["default"]
    if key not in keys:
        raise SystemExit(f"库里没有这个版本：{key}（可选：{', '.join(keys)}）")
    snap = read(VER / f"{key}.json")
    base_key = next((k for k in keys if k != key), "")
    base = read(VER / f"{base_key}.json") if base_key else None

    wb = Workbook()
    wb.remove(wb.active)

    # 1 说明
    meta = snap.get("meta") or {}
    info = [
        ("版本键", snap["key"]),
        ("版本标签", snap.get("label", "")),
        ("赛季", meta.get("seasonId", "")),
        ("版本号", meta.get("versionId", "")),
        ("阶段", meta.get("phaseName", "")),
        ("抓取时间", snap.get("fetchedAt", "")),
        ("数据来源", snap.get("source", "")),
        ("原始文件大小", f"{meta.get('rawBytes', 0):,} 字节"),
        ("干员数（不含自定义单位）", meta.get("operators", len(snap["operators"]))),
        ("盟约数 / 装备 / 队长策略", f"{meta.get('bonds', '?')} / {meta.get('items', '?')} / {meta.get('strategies', '?')}"),
        ("特质类型分布", "  ".join(f"{k} {v}" for k, v in (meta.get("typeCounts") or {}).items())),
        ("各阶人数", "  ".join(f"{k}阶 {v}" for k, v in sorted((meta.get("tierCounts") or {}).items()))),
        ("加层表来源", snap.get("stacksFrom") or "（无）"),
        ("本表生成", "tools/dump_library_tables.py"),
        ("更新方式", "py -3 tools/update_library.py  ← 抓森空岛最新版本入库"),
        ("对照基准", base_key or "（库中只有这一个版本）"),
    ]
    ws = wb.create_sheet("说明")
    ws.append(["项目", "内容"])
    for c in ws[1]:
        c.font, c.fill = HEAD_FONT, HEAD_FILL
    for k, v in info:
        ws.append([k, v])
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 96
    for row in ws.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    warn = ws.max_row + 2
    ws.cell(row=warn, column=1, value="注意").font = WARN_FONT
    ws.cell(row=warn, column=2,
            value="加层表（stacks）目前继承自上一版，本版有 45 张干员的特质文本被改动，"
                  "其中部分涉及加层数值（慕斯 +1→+3、地灵 +1→+2 且上限 1→4、老鲤 改给资金、艾丽妮 改加攻 等），"
                  "这些条目在旧表里是过期数值，需人工核对或等新版 xlsx。").alignment = Alignment(wrap_text=True)

    # 2 干员
    ops = sorted(snap["operators"], key=lambda o: (o["tier"] or 9, o["name"]))
    sheet(wb, "干员",
          ["干员", "阶", "主盟约", "副盟约", "特质类型", "商店价", "原型干员", "charId", "特质（基础）", "特质（精锐）"],
          [(o["name"], o["tier"], "、".join(o["core"]), "、".join(o["add"]), o["type"],
            o.get("price"), o.get("proto", ""), o.get("cid", ""), o["base"], o["elite"]) for o in ops],
          widths=[12, 5, 18, 18, 11, 7, 12, 20, 62, 62])

    # 3 盟约
    stacks = snap.get("stacks") or {}

    def stack_items(cov):
        """stacks 形态：{盟约: [{n,t,g,c,p,tr,r}, ...]}（旧库）"""
        v = stacks.get(cov) or []
        return v if isinstance(v, list) else []

    bond_rows = []
    for b in snap["bonds"]:
        bond_rows.append((b["id"], b["name"], "核心" if b["type"] == "core" else "副",
                          b.get("activeCount"), len(stack_items(b["name"])),
                          "是" if b["name"] != "绝技" else "否（绝技不进表）"))
    sheet(wb, "盟约", ["盟约ID", "名称", "类型", "激活所需人数", "加层卡条数", "是否参与禁用/展示"],
          bond_rows, widths=[18, 12, 7, 13, 12, 18])

    # 4 加层表（展开）
    stack_rows = []
    for cov, items in (stacks or {}).items():
        for it in items or []:
            if not isinstance(it, dict):
                continue
            stack_rows.append((cov, it.get("t", ""), it.get("n", ""), it.get("g", ""),
                               it.get("c", "") or "不限", it.get("tr", ""), it.get("p", ""), it.get("r", "")))
    stack_rows.sort(key=lambda r: (r[0], r[1] if isinstance(r[1], int) else 9, -int(r[3] or 0)))
    sheet(wb, "加层表", ["盟约", "阶", "干员", "加层数", "每回合上限", "触发时机", "每回合/每场", "原文"],
          stack_rows, widths=[10, 6, 12, 8, 12, 20, 12, 54])

    # 5 变更对照
    if base:
        old = {o["name"]: o for o in base["operators"]}
        new = {o["name"]: o for o in snap["operators"]}
        rows, fills = [], []
        for name in sorted(set(old) | set(new)):
            o, n = old.get(name), new.get(name)
            if not o:
                rows.append((name, "新增", "实质", n["tier"], n["type"], "、".join(n["core"]),
                             "、".join(n["add"]), "", n["base"], n["elite"]))
                fills.append("new")
                continue
            if not n:
                rows.append((name, "移除", "实质", o["tier"], o["type"], "、".join(o["core"]),
                             "、".join(o["add"]), "", o["base"], o["elite"]))
                fills.append("del")
                continue
            diffs = []
            if o["tier"] != n["tier"]:
                diffs.append(f"阶 {o['tier']}→{n['tier']}")
            if sorted(o["core"]) != sorted(n["core"]):
                diffs.append(f"主 {'、'.join(o['core']) or '无'}→{'、'.join(n['core']) or '无'}")
            if sorted(o["add"]) != sorted(n["add"]):
                diffs.append(f"副 {'、'.join(o['add']) or '无'}→{'、'.join(n['add']) or '无'}")
            if o["type"] != n["type"]:
                diffs.append(f"类型 {o['type']}→{n['type']}")
            real = []
            bond_names = [b["name"] for b in snap["bonds"]]
            for label, a, b in (("特质基础", o["base"], n["base"]), ("特质精锐", o["elite"], n["elite"])):
                if sig(a) == sig(b):
                    continue
                if nums(a) != nums(b) or bonds_in(a, bond_names) != bonds_in(b, bond_names):
                    real.append(label + "(数值/盟约变)")
                elif norm(a) != norm(b):
                    real.append(label + "(措辞变)")
                else:
                    real.append(label + "(格式)")
            hard = [x for x in real if "数值" in x]
            soft = [x for x in real if "数值" not in x]
            if hard:
                diffs.append("实质改写：" + "、".join(hard))
            elif soft:
                diffs.append("措辞/格式：" + "、".join(soft))
            if not diffs:
                continue
            kind = "数值变" if hard else ("措辞变" if soft else "仅格式")
            rows.append((name, "、".join(diffs), kind, n["tier"], n["type"], "、".join(n["core"]),
                         "、".join(n["add"]), "旧：" + (o["base"] or ""), n["base"], n["elite"]))
            fills.append("chg" if kind == "数值变" else ("soft" if kind == "措辞变" else "fmt"))
        ws = sheet(wb, "变更对照",
                   ["干员", "变更", "类别", "阶", "本版类型", "本版主盟约", "本版副盟约",
                    "旧特质（基础）", "本版特质（基础）", "本版特质（精锐）"],
                   rows, widths=[12, 30, 8, 5, 11, 16, 16, 60, 60, 60])
        SOFT_FILL = PatternFill("solid", fgColor="F2F6FA")
        for i, kind in enumerate(fills, start=2):
            if kind == "chg":
                for c in ws[i]:
                    c.fill = CHG_FILL
        cnt = {"数值变": 0, "措辞变": 0, "仅格式": 0}
        for r in rows:
            cnt[r[2]] = cnt.get(r[2], 0) + 1
        print(f"  变更对照：数值变 {cnt['数值变']} / 措辞变 {cnt['措辞变']} / 仅格式 {cnt['仅格式']}")

    # 6 策略
    sheet(wb, "队长策略", ["策略ID", "名称", "所属干员"], 
          [(s["id"], s["name"], s.get("who", "")) for s in snap.get("strategies") or []],
          widths=[26, 20, 20])

    # 7 装备
    if snap.get("items"):
        sheet(wb, "装备", ["装备ID", "名称", "阶", "价格", "效果"],
              [(i["id"], i["name"], i.get("tier"), i.get("price"), i.get("desc", "")) for i in snap["items"]],
              widths=[26, 18, 5, 7, 70])

    out = LIB / f"解析_{key}.xlsx"
    wb.save(out)
    print(f"saved: {out}  {out.stat().st_size:,} bytes  sheets={wb.sheetnames}")
    print(f"  干员 {len(ops)} | 盟约 {len(snap['bonds'])} | 加层条目 {len(stack_rows)} | "
          f"策略 {len(snap.get('strategies') or [])} | 装备 {len(snap.get('items') or [])}")


if __name__ == "__main__":
    main()
