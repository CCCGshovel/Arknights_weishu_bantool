# -*- coding: utf-8 -*-
"""干员库更新接口

用法：
  py -3 tools/update_library.py                 # 从森空岛抓最新版本，存入本地库
  py -3 tools/update_library.py --force         # 已存在同一 versionId 时也重写
  py -3 tools/update_library.py --file <path>   # 用本地 resource JSON（离线更新）
  py -3 tools/update_library.py --bootstrap     # 把当前 index.html 内嵌的旧库快照入库
  py -3 tools/update_library.py --list          # 只看清单

库结构：
  data/library/index.json                       版本清单
  data/library/raw/<版本键>.json                森空岛原始 resource（原样保存）
  data/library/versions/<版本键>.json            派生快照（页面直接用这个）
  版本键 = <地区>-<赛季>-<versionId>，例如 CN-act3autochess-V3_1_1
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import urllib.request
from datetime import datetime, timezone, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
LIB = ROOT / "data" / "library"
RAW = LIB / "raw"
VER = LIB / "versions"
INDEX = LIB / "index.json"

RESOURCE_URL = "https://zonai.skland.com/web/v1/game/garrison/guide/resource"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36 dsh-scraper/0.2")
CST = timezone(timedelta(hours=8))

TERMINAL_TYPE = "作战能力"
TERMINAL_EXTRA = ["塔露拉", "逻各斯"]
TERMINAL_DROP = ["杰克", "角峰", "哈洛德", "星极", "瑰盐", "莎草", "历阵锐枪芬",
                 "盟约·辅助干员", "W", "山", "归溟幽灵鲨", "水月", "远牙", "极光"]


def now():
    return datetime.now(CST).strftime("%Y-%m-%d %H:%M")


def read_json(p: Path):
    return json.loads(p.read_text(encoding="utf-8"))


def write_json(p: Path, obj, *, indent=None):
    p.parent.mkdir(parents=True, exist_ok=True)
    text = json.dumps(obj, ensure_ascii=False, indent=indent, separators=None if indent else (",", ":"))
    p.write_text(text + "\n", encoding="utf-8", newline="\n")


def fetch_resource():
    """抓森空岛 resource（免登录、公开接口）"""
    req = urllib.request.Request(RESOURCE_URL, headers={
        "User-Agent": UA,
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "zh-CN,zh;q=0.9",
        "Origin": "https://game.skland.com",
        "Referer": "https://game.skland.com/",
    })
    with urllib.request.urlopen(req, timeout=60) as r:
        body = r.read()
    data = json.loads(body.decode("utf-8"))
    if data.get("code") != 0:
        raise SystemExit(f"接口返回异常：code={data.get('code')} msg={data.get('message')}")
    return data, len(body)


def trait_of(char, level):
    for t in char.get("traits") or []:
        if t.get("mergeLevel") == level:
            return t
    return None


def clean(s):
    if not s:
        return ""
    s = s.replace("<@ba.vup>", "").replace("</>", "")
    s = re.sub(r"<([^<>]{1,20})>", r"\1", s)
    s = s.replace("<br>", "").replace("\n", "").replace("\r", "")
    return re.sub(r"\s{2,}", " ", s).strip()


def load_proto_map():
    """原型干员只有 CSV 里有（森空岛无此字段），按名字取"""
    csv = ROOT / "卫戍协议_干员数据库.csv"
    out = {}
    if not csv.exists():
        return out
    lines = csv.read_text(encoding="utf-8-sig").splitlines()
    for ln in lines[1:]:
        cells = ln.split(",")
        if len(cells) >= 7:
            out[cells[0].strip()] = cells[6].strip()
    return out


def build_operators(res):
    bond_name = {b["bondId"]: b["name"] for b in res["bonds"]}
    proto = load_proto_map()
    ops = []
    for c in res["chars"]:
        if c.get("isDiyChar"):
            continue
        core, add = [], []
        for b in c.get("bonds") or []:
            nm = bond_name.get(b.get("bondId"))
            if not nm:
                continue
            (core if b.get("bondType") == 1 else add).append(nm)
        t0, t1 = trait_of(c, 0), trait_of(c, 1)
        ops.append({
            "name": c["name"],
            "tier": c.get("shopLevel"),
            "core": core,
            "add": add,
            "type": (t0 or {}).get("traitType") or "",
            "base": clean((t0 or {}).get("traitDesc")),
            "elite": clean((t1 or {}).get("traitDesc")),
            "proto": proto.get(c["name"], ""),
            "cid": c.get("charId", ""),
            "price": c.get("purchasePrice"),
        })
    ops.sort(key=lambda o: (o["tier"] or 9, o["name"]))
    return ops


def build_terminal(ops):
    names = [o["name"] for o in ops
             if o["type"] == TERMINAL_TYPE and o["name"] not in TERMINAL_DROP]
    for n in TERMINAL_EXTRA:
        if n not in names and any(o["name"] == n for o in ops):
            names.append(n)
    return names


def build_meta(res, ops, raw_bytes):
    vi = res.get("versionInfo") or {}
    types = {}
    for o in ops:
        types[o["type"]] = types.get(o["type"], 0) + 1
    tiers = {}
    for o in ops:
        tiers[str(o["tier"])] = tiers.get(str(o["tier"]), 0) + 1
    return {
        "seasonId": vi.get("seasonId") or "",
        "versionId": vi.get("versionId") or "",
        "phase": vi.get("phase"),
        "phaseName": vi.get("phaseName") or "",
        "operators": len(ops),
        "bonds": len(res.get("bonds") or []),
        "items": len(res.get("items") or []),
        "strategies": len(res.get("strategies") or []),
        "richText": len(res.get("richText") or []),
        "rawBytes": raw_bytes,
        "typeCounts": types,
        "tierCounts": tiers,
    }


def version_key(region, season, version_id):
    return f"{region}-{season}-{version_id}"


def upsert_index(entry):
    idx = read_json(INDEX) if INDEX.exists() else {"region": "CN", "versions": []}
    versions = [v for v in idx.get("versions", []) if v["key"] != entry["key"]]
    versions.append(entry)
    versions.sort(key=lambda v: (v.get("fetchedAt") or "", v["key"]))
    idx["versions"] = versions
    idx["updatedAt"] = now()
    idx["default"] = versions[-1]["key"] if versions else ""
    write_json(INDEX, idx, indent=2)
    return idx


def snapshot_from_resource(res, raw_bytes, region="CN"):
    ops = build_operators(res)
    vi = res.get("versionInfo") or {}
    season = vi.get("seasonId") or "unknown"
    vid = vi.get("versionId") or "unknown"
    key = version_key(region, season, vid)

    bond_name = {b["bondId"]: b["name"] for b in res["bonds"]}
    bonds = [{
        "id": b["bondId"],
        "name": b["name"],
        "type": "core" if b.get("bondType") == 1 else "sub",
        "activeCount": b.get("activeCount"),
    } for b in res.get("bonds") or []]

    strategies = [{"id": s["strategyId"], "name": s.get("name", ""), "who": s.get("charId", "")}
                  for s in res.get("strategies") or [] if s.get("strategyId")]

    snap = {
        "key": key,
        "label": f"{vid}（{vi.get('phaseName') or season}）",
        "region": region,
        "fetchedAt": now(),
        "source": RESOURCE_URL,
        "meta": build_meta(res, ops, raw_bytes),
        "bonds": bonds,
        "bondNames": {b["id"]: b["name"] for b in bonds},
        "bondAct": {b["name"]: b["activeCount"] for b in bonds},
        "core": [b["name"] for b in bonds if b["type"] == "core"],
        "subAll": [b["name"] for b in bonds if b["type"] == "sub"],
        "operators": ops,
        "terminal": build_terminal(ops),
        "strategies": strategies,
        "stacks": {},          # 由 --stacks-from 或旧快照继承，见 resolve_stacks
        "items": [{"id": i["itemId"], "name": i.get("name", ""),
                   "tier": i.get("shopLevel"), "price": i.get("purchasePrice"),
                   "desc": clean(i.get("effectDesc"))}
                  for i in res.get("items") or []],
    }
    return snap


def resolve_stacks(snap):
    """加层表来源优先级：data/library/stacks/（tools/build_stacks.py 从 xlsx 生成）
    → 同赛季上一个快照的 stacks。都没有就留空，页面只显示「无加层数据」。"""
    stacks_dir = LIB / "stacks"
    pool = []
    if stacks_dir.exists():
        for p in stacks_dir.glob("*.json"):
            try:
                obj = read_json(p)
            except (OSError, ValueError):
                continue
            if obj.get("stacks"):
                pool.append(obj)
    if pool:
        pool.sort(key=lambda o: o.get("generatedAt") or "", reverse=True)
        obj = pool[0]
        snap["stacks"] = obj["stacks"]
        snap["stacksFrom"] = obj.get("key") or ""
        return snap

    idx = read_json(INDEX) if INDEX.exists() else {"versions": []}
    others = [v for v in idx.get("versions", []) if v["key"] != snap["key"]]
    others.sort(key=lambda v: v.get("fetchedAt") or "", reverse=True)
    for v in others:
        p = VER / f"{v['key']}.json"
        if not p.exists():
            continue
        s = read_json(p).get("stacks") or {}
        if s:
            snap["stacks"] = s
            snap["stacksFrom"] = v["key"]
            return snap
    snap["stacksFrom"] = ""
    return snap


def bootstrap_current(force=False):
    """把当前 index.html / 干员卡池.html 内嵌的旧库导出为快照"""
    src = None
    for name in ("index.html", "干员卡池.html"):
        p = ROOT / name
        if p.exists():
            src = p
            break
    if not src:
        raise SystemExit("找不到 index.html / 干员卡池.html")
    html = src.read_text(encoding="utf-8")
    m = re.search(r'<script id="dataset" type="application/json">(.*?)</script>', html, re.S)
    if not m:
        raise SystemExit("页面里没有 dataset 数据段")
    D = json.loads(m.group(1))
    key = version_key("CN", "act3autochess", "V3_1")
    out = VER / f"{key}.json"
    if out.exists() and not force:
        print(f"已存在，跳过（--force 可重写）：{out.name}")
        upsert_index(read_json(INDEX)["versions"]) if INDEX.exists() else None
        return key
    snap = {
        "key": key,
        "label": "V3_1（旧库快照 · 由内嵌数据导出）",
        "region": "CN",
        "fetchedAt": f"{D.get('built', '2026-12-01')} 00:00",
        "source": f"从 {src.name} 内嵌 dataset 导出",
        "meta": {"seasonId": "act3autochess", "versionId": "V3_1", "operators": len(D["operators"])},
        "bonds": [{"id": k, "name": v, "type": "core" if v in D["core"] else "sub",
                   "activeCount": D["bondAct"].get(v)} for k, v in D["bondNames"].items()],
        "bondNames": D["bondNames"],
        "bondAct": D["bondAct"],
        "core": D["core"],
        "subAll": D["subAll"],
        "operators": D["operators"],
        "terminal": D["terminal"],
        "strategies": D.get("strategies") or [],
        "stacks": D["stacks"],
        "stacksFrom": "embedded",
        "items": [],
    }
    write_json(out, snap, indent=None)
    entry = {"key": key, "label": snap["label"], "region": "CN",
             "seasonId": "act3autochess", "versionId": "V3_1",
             "fetchedAt": snap["fetchedAt"], "operators": len(D["operators"]),
             "bytes": out.stat().st_size, "origin": "bootstrap"}
    upsert_index(entry)
    print(f"已导出旧库快照：{out}（{len(D['operators'])} 名干员，{out.stat().st_size:,} 字节）")
    return key


def update_from(res, raw_bytes, force=False, region="CN"):
    snap = resolve_stacks(snapshot_from_resource(res, raw_bytes, region))
    key = snap["key"]
    raw_path = RAW / f"{key}.json"
    ver_path = VER / f"{key}.json"
    if ver_path.exists() and not force:
        print(f"该版本已在库中，跳过（--force 可重写）：{key}")
        return key
    write_json(raw_path, res, indent=None)
    write_json(ver_path, snap, indent=None)
    m = snap["meta"]
    entry = {"key": key, "label": snap["label"], "region": region,
             "seasonId": m.get("seasonId"), "versionId": m.get("versionId"),
             "phaseName": m.get("phaseName"), "fetchedAt": snap["fetchedAt"],
             "operators": m["operators"], "bytes": ver_path.stat().st_size, "origin": "remote"}
    idx = upsert_index(entry)
    print(f"已入库：{key}")
    print(f"  快照 {ver_path.relative_to(ROOT)}  {ver_path.stat().st_size:,} 字节")
    print(f"  原始 {raw_path.relative_to(ROOT)}  {raw_path.stat().st_size:,} 字节")
    print(f"  干员 {m['operators']} 名 | 盟约 {m['bonds']} | 装备 {m['items']} | 策略 {m['strategies']} | 加层表继承自 {snap.get('stacksFrom') or '（无）'}")
    print(f"  终端名单 {len(snap['terminal'])} 张：{'、'.join(snap['terminal'])}")
    print(f"  清单现有 {len(idx['versions'])} 个版本，默认 = {idx['default']}")
    return key


def show_list():
    if not INDEX.exists():
        print("库还没有建立（先跑 --bootstrap 或直接更新）")
        return
    idx = read_json(INDEX)
    print(f"库清单：{len(idx.get('versions', []))} 个版本（默认 {idx.get('default')}）")
    for v in idx.get("versions", []):
        print(f"  {'*' if v['key'] == idx.get('default') else ' '} {v['key']:<32} "
              f"{v.get('fetchedAt', ''):<17} 干员 {v.get('operators', '?'):>3}  {v.get('bytes', 0):>7,} B  {v.get('origin', '')}")


def main():
    ap = argparse.ArgumentParser(description="干员库更新接口")
    ap.add_argument("--file", help="从本地 resource JSON 更新（离线）")
    ap.add_argument("--force", action="store_true", help="同一版本也重写")
    ap.add_argument("--bootstrap", action="store_true", help="把当前页面内嵌旧库导出为快照")
    ap.add_argument("--list", action="store_true", help="列出库中版本")
    ap.add_argument("--region", default="CN")
    a = ap.parse_args()

    if a.list:
        show_list()
        return
    if a.bootstrap:
        bootstrap_current(a.force)
        show_list()
        return
    if a.file:
        p = Path(a.file)
        text = p.read_bytes()
        res = json.loads(text.decode("utf-8"))
        if "data" in res and "chars" not in res:
            res = res["data"]
        update_from(res, len(text), a.force, a.region)
    else:
        res, n = fetch_resource()
        update_from(res["data"], n, a.force, a.region)
    show_list()


if __name__ == "__main__":
    main()
