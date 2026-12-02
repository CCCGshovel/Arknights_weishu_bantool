#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从源数据生成工具内嵌数据集。

输入：
  卫戍协议_干员数据库.csv        —— 特质正文（基础 / 精锐）、原型干员、阶数、特质类型
  卫戍协议_盟约交叉表.xlsx「按阶明细」—— 核心盟约 / 附加盟约 拆分
输出：
  干员卡池.html 中 <!--WS-DATA-START--> ... <!--WS-DATA-END--> 之间的 JSON

用法： python tools/build_dataset.py
"""
from __future__ import annotations

import argparse
import csv
import datetime
import json
import re
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
CSV_PATH = ROOT / "卫戍协议_干员数据库.csv"
XLSX_PATH = ROOT / "卫戍协议_盟约交叉表.xlsx"
LAYERS_XLSX = ROOT / "卫戍协议_盟约层数表.xlsx"
SKLAND_DIR = ROOT / "lineup" / "data" / "skland"
HTML_PATH = ROOT / "干员卡池.html"
INDEX_PATH = ROOT / "index.html"
AVATAR_CACHE = ROOT / "_tmp" / "avatars_webp44.json"   # 由 tools/fetch_avatars.py 生成，不入库

# 十大核心盟约（有序）
CORE = ["炎", "萨尔贡", "维多利亚", "谢拉格", "阿戈尔",
        "叙拉古", "卡西米尔", "乌萨斯", "伊比利亚", "莱塔尼亚"]

# 副盟约全序（与「按阶明细」表一致，去掉 0 干员的「绝技」）
SUB_ALL = ["精准", "迅捷", "灵巧", "坚守", "助力", "远见", "奇迹",
           "投资人", "突袭", "不屈", "调和", "协防干员", "独行", "聚合", "奥术"]
# 副盟约全部 15 个都允许被选作禁用（不做「隐性不可禁」的限制）
SUB_BANNABLE = list(SUB_ALL)
# 不再有恒可出的副盟约
SUB_FREE = []

TIER_ROMAN = {1: "Ⅰ", 2: "Ⅱ", 3: "Ⅲ", 4: "Ⅳ", 5: "Ⅴ", 6: "Ⅵ"}

# 盟约激活所需人数（官方「S.W.E.E.P.盟约报告」口径）：
# 核心盟约一律 3 人；副盟约多为 2 人，投资人为 3 人，调和 / 独行为 1 人。
# 终端输出卡：默认取「特质类型 = 作战能力」，再用下面两份名单手工补 / 删。
# 背景：作战能力类基本都是技能爆发型终端（玛恩纳 / 艾雅法拉 / 贝洛内 / 锏 …），
# 但少数持续叠加型才是真正的输出核心（塔露拉、逻各斯），靠标签抓不到，只能点名补。
TERMINAL_TYPE = "作战能力"
TERMINAL_EXTRA = ["塔露拉", "逻各斯"]
# 用户 2026-11-12 定版：作战能力里这 13 张不算终端输出卡（偏功能/整备），删掉。
# 2026-12-02 追加「极光」：新库里极光类型由「单次叠加」变为「作战能力」，会误进终端名单。
TERMINAL_DROP = [
    "杰克", "角峰", "哈洛德", "星极", "瑰盐", "莎草", "历阵锐枪芬",
    "盟约·辅助干员", "W", "山", "归溟幽灵鲨", "水月", "远牙", "极光",
]

BOND_ACT_FALLBACK = {
    "炎": 3, "萨尔贡": 3, "维多利亚": 3, "谢拉格": 3, "阿戈尔": 3,
    "叙拉古": 3, "卡西米尔": 3, "乌萨斯": 3, "伊比利亚": 3, "莱塔尼亚": 3,
    "精准": 2, "迅捷": 2, "灵巧": 2, "坚守": 2, "助力": 2, "远见": 2, "奇迹": 2,
    "投资人": 3, "突袭": 2, "不屈": 2, "调和": 1, "协防干员": 2, "独行": 1,
    "绝技": 2, "聚合": 2, "奥术": 2,
}

DATA_START = "<!--WS-DATA-START-->"
DATA_END = "<!--WS-DATA-END-->"
SCRIPT_OPEN = '<script id="dataset" type="application/json">'
SCRIPT_CLOSE = "</script>"


def load_csv() -> dict[str, dict]:
    with CSV_PATH.open("r", encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh))
    out = {}
    for r in rows:
        name = (r["干员"] or "").strip()
        if not name:
            continue
        out[name] = {
            "tier": (r["阶数"] or "").strip(),
            "covenant_raw": (r["盟约"] or "").strip(),
            "type": (r["特质类型"] or "").strip(),
            "base": (r["特质（基础）"] or "").strip(),
            "elite": (r["特质（精锐）"] or "").strip(),
            "proto": (r["原型干员"] or "").strip(),
        }
    return out


def load_cross() -> dict[str, dict]:
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws = wb["按阶明细"]
    out = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = (row[0] or "").strip() if isinstance(row[0], str) else ""
        if not name:
            continue
        core_raw = (row[2] or "").strip()
        add_raw = (row[3] or "").strip()
        out[name] = {
            "tier": (row[1] or "").strip(),
            "core": [x.strip() for x in core_raw.split("、") if x.strip()],
            "add": [x.strip() for x in add_raw.split("、") if x.strip()],
            "type": (row[4] or "").strip(),
        }
    return out


def load_skland_meta() -> tuple[dict[str, str], dict[str, str], dict[str, int]]:
    """从 lineup/data/skland/ 快照读 charId、盟约 ID→中文名、盟约激活所需人数（可选输入）。"""
    cids: dict[str, str] = {}
    bond_names: dict[str, str] = {}
    bond_act: dict[str, int] = {}
    ops_csv = SKLAND_DIR / "干员.csv"
    if ops_csv.exists():
        with ops_csv.open("r", encoding="utf-8-sig", newline="") as fh:
            for r in csv.DictReader(fh):
                name = (r.get("干员") or "").strip()
                cid = (r.get("charId") or "").strip()
                if name and cid:
                    cids[name] = cid
    bonds_csv = SKLAND_DIR / "盟约.csv"
    if bonds_csv.exists():
        with bonds_csv.open("r", encoding="utf-8-sig", newline="") as fh:
            rd = csv.DictReader(fh)
            keys = rd.fieldnames or []
            id_key = keys[0] if keys else ""
            name_key = "名称" if "名称" in keys else (keys[1] if len(keys) > 1 else "")
            for r in rd:
                bid = (r.get(id_key) or "").strip()
                nm = (r.get(name_key) or "").strip()
                if bid and nm:
                    bond_names[bid] = nm
    for nm, n in load_bond_act().items():
        bond_act[nm] = n
    return cids, bond_names, bond_act


def load_bond_act() -> dict[str, int]:
    """盟约 → 激活所需人数（核心一律 3；副盟约 2，投资人 3，调和/独行 1）。

    优先取 skland 快照里的 activeCount，读不到就用内置常量。
    """
    act: dict[str, int] = dict(BOND_ACT_FALLBACK)
    path = SKLAND_DIR / "garrison_resource.json"
    if path.exists():
        try:
            raw = json.loads(path.read_text(encoding="utf-8"))
            data = raw.get("data") or raw
            for b in data.get("bonds") or []:
                nm = (b.get("name") or "").strip()
                n = b.get("activeCount")
                if nm and isinstance(n, int) and n > 0:
                    act[nm] = n
        except Exception as exc:  # pragma: no cover - 快照异常时不应中断构建
            print(f"  [warn] 读盟约激活人数失败，用内置常量：{exc}")
    return act


def load_strategies() -> list[dict]:
    """读 skland 快照里的「队长策略」（61 条）：id / 名称 / 发起干员。

    攻略列表接口单次上限 10 篇，前端靠 strategyId 当筛选桶把池子切开来多抓，
    所以这里把 id 一并内嵌。
    """
    out: list[dict] = []
    cache = ROOT / "tools" / "strategies_cache.json"
    if cache.exists():
        try:
            for st in json.loads(cache.read_text(encoding="utf-8")):
                if st.get("id") and st.get("name"):
                    out.append({"id": st["id"], "name": st["name"], "who": st.get("who", "")})
        except Exception:
            pass
    path = SKLAND_DIR / "garrison_resource.json"
    if not path.exists():
        return out
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
        data = raw.get("data") or raw
        for st in data.get("strategies") or []:
            sid = (st.get("strategyId") or "").strip()
            nm = (st.get("name") or "").strip()
            if sid and nm:
                out.append({"id": sid, "name": nm, "who": (st.get("initiatorName") or "").strip()})
    except Exception as exc:  # pragma: no cover
        print(f"  [warn] 读队长策略失败：{exc}")
    return out


def parse_stack_cell(cell: str, tier: int) -> list[dict]:
    """解析「干员<触发时机>+N/条件（每回合至多M）」形式的一格（可含多行多卡）。"""
    out = []
    for raw_line in cell.replace("\r", "").split("\n"):
        line = raw_line.strip()
        if not line:
            continue
        if "<" in line and ">" in line:
            name, _, tail = line.partition("<")
            trigger, _, rest = tail.partition(">")
            name, trigger, rest = name.strip(), trigger.strip(), rest.strip()
        else:
            m = re.match(r"^([^+＋（(]+?)\s*(.*)$", line)
            if not m:
                continue
            name, trigger, rest = m.group(1).strip(), "", m.group(2).strip()
        if not name:
            continue
        gain = re.search(r"\+\s*(\d+)", rest)
        cap = re.search(r"(每回合|每场)至多\s*(\d+)", rest)
        out.append({
            "n": name,
            "t": tier,
            "g": int(gain.group(1)) if gain else 0,
            "c": int(cap.group(2)) if cap else 0,
            "p": cap.group(1) if cap else "",
            "tr": trigger,
            "r": line,
        })
    return out


def load_stacks() -> dict[str, list[dict]]:
    """读「主盟约层数增加」「附加盟约层数增加」两张表，得到 盟约 → 加层卡清单。"""
    if not LAYERS_XLSX.exists():
        return {}
    wb = openpyxl.load_workbook(LAYERS_XLSX, data_only=True)
    stacks: dict[str, list[dict]] = {}
    for sheet_name in ("主盟约层数增加", "附加盟约层数增加"):
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        header_row = None
        for r in range(1, min(ws.max_row, 15) + 1):
            v = ws.cell(r, 1).value
            if isinstance(v, str) and v.strip().startswith("阶数") and "配色" not in v:
                header_row = r
                break
        if header_row is None:
            continue
        cols: dict[int, str] = {}
        for c in range(2, ws.max_column + 1):
            v = ws.cell(header_row, c).value
            if isinstance(v, str) and v.strip() and "条目数" not in v:
                cols[c] = v.strip()
        for r in range(header_row + 1, ws.max_row + 1):
            tv = ws.cell(r, 1).value
            if not isinstance(tv, str):
                continue
            tv = tv.strip()
            if not tv.endswith("阶"):
                continue
            roman = tv[:-1].strip()
            if roman not in TIER_ROMAN.values():
                continue
            tier = next(k for k, v in TIER_ROMAN.items() if v == roman)
            for c, cov in cols.items():
                cell = ws.cell(r, c).value
                if not isinstance(cell, str) or not cell.strip():
                    continue
                stacks.setdefault(cov, []).extend(parse_stack_cell(cell, tier))
    return stacks


def load_prev_payload(html_text: str) -> dict:
    """取回当前 HTML 里已内嵌的数据，用于 csv 快照缺失时兜底（cid / bondNames / stacks / avatars）。"""
    try:
        s = html_text.index(DATA_START) + len(DATA_START)
        e = html_text.index(DATA_END)
        seg = html_text[s:e]
        seg = re.sub(r"^\s*<script[^>]*>", "", seg)
        seg = re.sub(r"</script>\s*$", "", seg)
        prev = json.loads(seg)
    except (ValueError, json.JSONDecodeError):
        return {}
    return prev if isinstance(prev, dict) else {}


def load_avatars() -> dict[str, str]:
    """读 tools/fetch_avatars.py 产出的 base64 缓存；缺失时返回空 dict（由上一版数据兜底）。"""
    if not AVATAR_CACHE.exists():
        return {}
    try:
        data = json.loads(AVATAR_CACHE.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    return data if isinstance(data, dict) else {}


# ============ 本地库（data/library/）驱动 ============
LIB_DIR = ROOT / "data" / "library"
LIB_INDEX = LIB_DIR / "index.json"


def load_library() -> dict | None:
    """读 data/library/index.json + 各版本快照；没有库就返回 None（回退到 csv/xlsx 老流程）。"""
    if not LIB_INDEX.exists():
        return None
    try:
        idx = json.loads(LIB_INDEX.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None
    snaps = []
    for v in idx.get("versions") or []:
        p = LIB_DIR / "versions" / ("%s.json" % v.get("key"))
        if not p.exists():
            print(f"  [warn] 库清单里有 {v.get('key')}，但快照文件缺失，跳过")
            continue
        try:
            snaps.append(json.loads(p.read_text(encoding="utf-8")))
        except (OSError, json.JSONDecodeError) as exc:
            print(f"  [warn] 读取 {p.name} 失败：{exc}")
    if not snaps:
        return None
    snaps.sort(key=lambda s: (s.get("fetchedAt") or "", s.get("key") or ""))
    default = idx.get("default") or snaps[-1]["key"]
    if default not in {s["key"] for s in snaps}:
        default = snaps[-1]["key"]
    return {"default": default, "versions": snaps}


def terminal_of(ops: list[dict]) -> list[str]:
    """终端输出卡：特质类型 + 手工补 + 手工删（逐版本按各自的特质类型重算）"""
    names = [o["name"] for o in ops if o.get("type") == TERMINAL_TYPE]
    have = {o["name"] for o in ops}
    for nm in TERMINAL_EXTRA:
        if nm in have and nm not in names:
            names.append(nm)
    return [n for n in names if n not in TERMINAL_DROP]


def load_stacks_lib(key: str) -> dict | None:
    """读 data/library/stacks/<键>.json（由 tools/build_stacks.py 从 xlsx 解析而来）"""
    if not key:
        return None
    p = LIB_DIR / "stacks" / ("%s.json" % key)
    if not p.exists():
        return None
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        print(f"  [warn] 读取加层表 {p.name} 失败：{exc}")
        return None


def stacks_meta_of(obj: dict) -> dict:
    """加层表的溯源信息（页面据此写明来自哪个文件、何时生成）"""
    src = obj.get("source") or {}
    return {
        "key": obj.get("key") or "",
        "label": obj.get("label") or "盟约加层表",
        "file": src.get("file") or "",
        "mtime": src.get("mtime") or "",
        "sha256": (src.get("sha256") or "")[:12],
        "generatedAt": obj.get("generatedAt") or "",
        "covenants": obj.get("covenants") or 0,
        "entries": obj.get("entries") or 0,
    }


def load_latest_stacks_lib() -> dict | None:
    """库内最新的加层表文件（快照里指向旧版本键/embedded 时兜底用）"""
    d = LIB_DIR / "stacks"
    if not d.exists():
        return None
    best = None
    for p in d.glob("*.json"):
        try:
            obj = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        if not obj.get("stacks"):
            continue
        if best is None or (obj.get("generatedAt") or "") > (best.get("generatedAt") or ""):
            best = obj
    return best


def version_payload(snap: dict) -> dict:
    """把库里的一份快照整理成页面用的版本对象（副盟约剔除绝技，终端名单按本版重算）"""
    ops = snap.get("operators") or []
    subs = [x for x in (snap.get("subAll") or SUB_ALL) if x != "绝技"]
    for x in subs:
        if x not in SUB_ALL:
            print(f"  [warn] 版本 {snap.get('key')} 出现未知副盟约 {x!r}（页面列表未收录，仍会展示）")

    stack_obj = load_stacks_lib(snap.get("stacksFrom") or "")
    if stack_obj is None:
        stack_obj = load_latest_stacks_lib()
    if stack_obj:
        stacks = stack_obj.get("stacks") or {}
        smeta = stacks_meta_of(stack_obj)
    else:
        stacks = snap.get("stacks") or {}
        smeta = {}

    return {
        "key": snap["key"],
        "label": snap.get("label") or snap["key"],
        "fetchedAt": snap.get("fetchedAt") or "",
        "meta": snap.get("meta") or {},
        "core": list(snap.get("core") or CORE),
        "subAll": subs,
        "subBannable": list(subs),
        "subFree": [],
        "bondNames": snap.get("bondNames") or {},
        "bondAct": snap.get("bondAct") or {},
        "stacks": stacks,
        "stacksFrom": smeta.get("key") or snap.get("stacksFrom") or "",
        "stacksMeta": smeta,
        "terminal": terminal_of(ops),
        "strategies": snap.get("strategies") or [],
        "operators": ops,
    }


def build_from_library(lib: dict, avatars: dict) -> dict:
    versions = [version_payload(s) for s in lib["versions"]]
    base = next(v for v in versions if v["key"] == lib["default"])
    payload = {
        "built": datetime.date.today().isoformat(),
        "count": len(base["operators"]),
        "tiers": [TIER_ROMAN[i] for i in range(1, 7)],
        "core": base["core"],
        "subAll": base["subAll"],
        "subBannable": base["subBannable"],
        "subFree": base["subFree"],
        "bondNames": base["bondNames"],
        "bondAct": base["bondAct"],
        "strategies": base["strategies"],
        "stacks": base["stacks"],
        "stacksMeta": base.get("stacksMeta") or {},
        "terminal": base["terminal"],
        "operators": base["operators"],
        "avatars": {k: v for k, v in avatars.items()},
        "versions": versions,
        "default": base["key"],
    }
    return payload


def write_payload(payload: dict) -> None:
    """把 payload 注入 HTML 的数据段，并同步 index.html"""
    blob = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    blob = blob.replace("<", "\\u003c")  # 防止意外闭合 script 标签

    if not HTML_PATH.exists():
        print(f"未找到 {HTML_PATH}，跳过注入；仅写出 _tmp/ops.json", file=sys.stderr)
        (ROOT / "_tmp").mkdir(exist_ok=True)
        (ROOT / "_tmp" / "ops.json").write_text(blob, encoding="utf-8")
        return

    html = HTML_PATH.read_text(encoding="utf-8")
    i = html.find(DATA_START)
    j = html.find(DATA_END)
    if i < 0 or j < 0 or j < i:
        raise SystemExit(f"{HTML_PATH.name} 缺少 {DATA_START} / {DATA_END} 标记")
    new_html = (html[:i]
                + DATA_START + SCRIPT_OPEN + blob + SCRIPT_CLOSE + DATA_END
                + html[j + len(DATA_END):])
    HTML_PATH.write_text(new_html, encoding="utf-8")
    # 注入后同步 Pages 入口，避免 index.html 落后于本体
    INDEX_PATH.write_bytes(HTML_PATH.read_bytes())


def report_library(payload: dict) -> None:
    versions = payload.get("versions") or []
    print(f"注入完成（本地库驱动）：{len(versions)} 个版本，默认 {payload.get('default')}")
    for v in versions:
        ops = v["operators"]
        by_tier: dict[int, int] = {}
        for r in ops:
            by_tier[r["tier"]] = by_tier.get(r["tier"], 0) + 1
        stacked = sum(1 for r in ops if r.get("type") == "持续叠加")
        miss = [r["name"] for r in ops if not payload.get("avatars", {}).get(r["name"])]
        sm = v.get("stacksMeta") or {}
        if sm:
            stk = (f"加层表 {sm.get('covenants')} 盟约/{sm.get('entries')} 条"
                   f"（{sm.get('file')} {sm.get('sha256')}，{sm.get('generatedAt')}）")
        elif v.get("stacksFrom"):
            stk = f"加层表沿用 {v['stacksFrom']}"
        else:
            stk = f"加层表 {len(v['stacks'])} 盟约"
        print(f"  {v['key']:<28} {len(ops):>3} 人 | 持续叠加 {stacked} | 终端 {len(v['terminal'])} | "
              f"副盟约 {len(v['subAll'])} | {stk}"
              f" | 分阶 " + " ".join(f"{TIER_ROMAN[t]}:{n}" for t, n in sorted(by_tier.items())))
        if miss:
            print(f"      缺头像 {len(miss)}：{'、'.join(miss[:8])}")
    total = sum(len(v) for v in (payload.get("avatars") or {}).values())
    print(f"  头像：{len(payload.get('avatars') or {})} 张 | base64 合计 {total / 1024:.0f} KB")


def main_legacy() -> int:
    """老流程：直接读 CSV + 交叉表 + 层数表（本地库 data/library/ 不存在时使用）"""
    csv_map = load_csv()
    cross_map = load_cross()
    cids, bond_names, bond_act = load_skland_meta()
    stacks = load_stacks()
    avatars = load_avatars()
    strategies = load_strategies()

    # 兜底：lineup/ 快照在分支上、主分支重建时读不到，就沿用上一版内嵌数据
    if not (cids and bond_names and stacks and avatars):
        prev = load_prev_payload((ROOT / "干员卡池.html").read_text(encoding="utf-8"))
        if not cids:
            for rec in prev.get("operators") or []:
                if rec.get("cid"):
                    cids[rec["name"]] = rec["cid"]
        if not bond_names:
            bond_names = dict(prev.get("bondNames") or {})
        if not stacks:
            stacks = dict(prev.get("stacks") or {})
        if not avatars:
            avatars = dict(prev.get("avatars") or {})
        if not bond_act:
            bond_act = dict(prev.get("bondAct") or {})
        if not strategies:
            strategies = list(prev.get("strategies") or [])
    if not bond_act:
        bond_act = dict(BOND_ACT_FALLBACK)

    problems: list[str] = []
    only_csv = sorted(set(csv_map) - set(cross_map))
    only_xlsx = sorted(set(cross_map) - set(csv_map))
    if only_csv:
        problems.append(f"仅在 csv 中存在的干员：{only_csv}")
    if only_xlsx:
        problems.append(f"仅在交叉表中存在的干员：{only_xlsx}")

    records = []
    for name, cross in cross_map.items():
        src = csv_map.get(name)
        if not src:
            continue
        if src["tier"] != cross["tier"]:
            problems.append(f"{name}: 阶数不一致 csv={src['tier']} xlsx={cross['tier']}")
        if src["type"] != cross["type"]:
            problems.append(f"{name}: 特质类型不一致 csv={src['type']} xlsx={cross['type']}")
        for c in cross["core"]:
            if c not in CORE:
                problems.append(f"{name}: 未知核心盟约 {c!r}")
        for a in cross["add"]:
            if a not in SUB_ALL:
                problems.append(f"{name}: 未知副盟约 {a!r}")
        # 交叉一致性：联盟约文本里出现的盟约必须被拆分覆盖
        covered = set(cross["core"]) | set(cross["add"])
        for part in (x.strip() for x in src["covenant_raw"].split("/")):
            if part and part in SUB_ALL + CORE and part not in covered:
                problems.append(f"{name}: 盟约 {part!r} 未出现在拆分结果中")

        roman = src["tier"]
        if roman not in TIER_ROMAN.values():
            problems.append(f"{name}: 非法阶数 {roman!r}")
            continue
        tier = next(k for k, v in TIER_ROMAN.items() if v == roman)

        records.append({
            "name": name,
            "tier": tier,
            "core": cross["core"],
            "add": cross["add"],
            "type": src["type"],
            "base": src["base"],
            "elite": src["elite"],
            "proto": src["proto"],
            "cid": cids.get(name, ""),
        })

    if problems:
        print("数据校验失败：", file=sys.stderr)
        for p in problems:
            print("  -", p, file=sys.stderr)
        return 1

    terminal = [r["name"] for r in records if r["type"] == TERMINAL_TYPE]
    for nm in TERMINAL_EXTRA:
        if nm in {r["name"] for r in records} and nm not in terminal:
            terminal.append(nm)
    terminal = [n for n in terminal if n not in TERMINAL_DROP]

    payload = {
        "built": datetime.date.today().isoformat(),
        "count": len(records),
        "tiers": [TIER_ROMAN[i] for i in range(1, 7)],
        "core": CORE,
        "subAll": SUB_ALL,
        "subBannable": SUB_BANNABLE,
        "subFree": SUB_FREE,
        "bondNames": bond_names,
        "bondAct": bond_act,
        "strategies": strategies,
        "stacks": stacks,
        "avatars": avatars,
        "terminal": terminal,
        "operators": records,
    }
    write_payload(payload)

    # 统计自检
    by_tier = {}
    for r in records:
        by_tier[r["tier"]] = by_tier.get(r["tier"], 0) + 1
    stacked = sum(1 for r in records if r["type"] == "持续叠加")
    no_cid = [r["name"] for r in records if not r["cid"]]
    stack_total = sum(len(v) for v in stacks.values())
    print(f"注入完成：{len(records)} 名干员 | 持续叠加 {stacked} | 分阶 "
          + " ".join(f"{TIER_ROMAN[t]}:{n}" for t, n in sorted(by_tier.items())))
    print(f"  加层表：{len(stacks)} 个盟约 / {stack_total} 条 | charId 缺失 {len(no_cid)}"
          + (f"（{no_cid[:6]}）" if no_cid else "")
          + f" | 盟约 ID 映射 {len(bond_names)} 条 | 激活人数 {len(bond_act)} 条")
    print(f"  队长策略（攻略筛选桶）：{len(strategies)} 条")
    no_av = [r["name"] for r in records if not avatars.get(r["name"])]
    print(f"  头像：{len(records) - len(no_av)}/{len(records)} 张 | base64 合计 "
          f"{sum(len(v) for v in avatars.values()) / 1024:.0f} KB"
          + (f" | 缺头像 {len(no_av)}（{no_av[:6]}）" if no_av else ""))
    print(f"  终端输出卡（{TERMINAL_TYPE} + 补 {len(TERMINAL_EXTRA)} - 删 {len(TERMINAL_DROP)}）："
          f"{len(terminal)} 张 | 补入 {TERMINAL_EXTRA}")
    return 0


def main() -> int:
    """有本地库（data/library/）就走库，否则回退老流程。"""
    ap = argparse.ArgumentParser(description="生成内嵌数据集")
    ap.add_argument("--legacy", action="store_true", help="强制使用 CSV/xlsx 老流程")
    args = ap.parse_args()

    avatars = load_avatars()
    if not avatars:
        avatars = dict(load_prev_payload((ROOT / "干员卡池.html").read_text(encoding="utf-8")).get("avatars") or {})

    lib = None if args.legacy else load_library()
    if not lib:
        print("（未发现 data/library/，回退 CSV + xlsx 老流程）")
        return main_legacy()

    payload = build_from_library(lib, avatars)
    write_payload(payload)
    report_library(payload)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
