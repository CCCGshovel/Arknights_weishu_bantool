# -*- coding: utf-8 -*-
"""本地数据版本库一致性校验

检查 data/library/ 里的清单、版本快照、加层表文件是否自洽，以及页面会用到的
字段有没有明显问题（干员重名、阶数越界、盟约名对不上、终端名单里混进不存在的人…）。

用法：
  py -3 tools/check_library.py           # 全量校验，有问题返回 1
  py -3 tools/check_library.py --stacks  # 额外校验加层表与源 xlsx 的指纹是否一致
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
LIB = ROOT / "data" / "library"
INDEX = LIB / "index.json"
VERS = LIB / "versions"
STACKS = LIB / "stacks"
LAYERS_XLSX = ROOT / "卫戍协议_盟约层数表.xlsx"

ERRORS: list[str] = []
WARNS: list[str] = []


def err(msg: str) -> None:
    ERRORS.append(msg)


def warn(msg: str) -> None:
    WARNS.append(msg)


def read_json(p: Path) -> dict:
    return json.loads(p.read_text(encoding="utf-8"))


def sha256_of(p: Path) -> str:
    h = hashlib.sha256()
    with p.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def check_index() -> dict:
    if not INDEX.exists():
        err(f"缺 {INDEX.relative_to(ROOT)}，先跑 tools/update_library.py")
        return {}
    idx = read_json(INDEX)
    keys = [v.get("key") for v in idx.get("versions") or []]
    if not keys:
        err("index.json 里没有任何版本")
    if len(keys) != len(set(keys)):
        err("index.json 版本键有重复")
    default = idx.get("default") or ""
    if default and default not in keys:
        err(f"index.json 的 default={default!r} 不在版本清单里")
    for v in idx.get("versions") or []:
        p = VERS / f"{v.get('key')}.json"
        if not p.exists():
            err(f"清单里有 {v.get('key')}，但 {p.name} 不存在")
            continue
        if v.get("bytes") and p.stat().st_size != v["bytes"]:
            warn(f"{p.name} 实际 {p.stat().st_size:,} 字节，清单记的是 {v['bytes']:,}（改了快照就该跑 update_library）")
    return idx


def check_snapshot(p: Path, bond_names: dict[str, str]) -> dict:
    bond_set = set(bond_names.values()) if bond_names else set()
    snap = read_json(p)
    key = snap.get("key") or p.stem
    if key != p.stem:
        err(f"{p.name}: 内部 key={key!r} 与文件名不一致")
    ops = snap.get("operators") or []
    if not ops:
        err(f"{key}: operators 为空")
        return snap
    names = [o.get("name") for o in ops]
    dup = {n for n in names if names.count(n) > 1}
    if dup:
        err(f"{key}: 干员重名 {sorted(dup)}")
    for o in ops:
        nm = o.get("name") or "(无名)"
        if not isinstance(o.get("tier"), int) or not 1 <= o["tier"] <= 6:
            err(f"{key}/{nm}: 阶数非法 {o.get('tier')!r}")
        if not o.get("type"):
            warn(f"{key}/{nm}: 缺特质类型")
        for dim in ("core", "add"):
            for cov in o.get(dim) or []:
                if bond_set and cov not in bond_set and cov != "绝技":
                    err(f"{key}/{nm}: {dim} 里的盟约 {cov!r} 不在盟约表里")
    have = set(names)
    for nm in snap.get("terminal") or []:
        if nm not in have:
            err(f"{key}: 终端名单里的 {nm!r} 不在这版干员里")
    for cov in snap.get("core") or []:
        if bond_set and cov not in bond_set:
            err(f"{key}: core 盟约 {cov!r} 不在盟约表里")
    for cov in snap.get("subAll") or []:
        if bond_set and cov not in bond_set and cov != "绝技":
            err(f"{key}: subAll 盟约 {cov!r} 不在盟约表里")
    for cov, act in (snap.get("bondAct") or {}).items():
        if not isinstance(act, int) or not 1 <= act <= 6:
            err(f"{key}: 盟约 {cov!r} 的激活人数异常 {act!r}")
    return snap


def check_stack_file(p: Path, snap_ops: dict[str, set[str]]) -> dict:
    obj = read_json(p)
    if obj.get("key") != p.stem:
        err(f"{p.name}: 内部 key={obj.get('key')!r} 与文件名不一致")
    stacks = obj.get("stacks") or {}
    if not stacks:
        err(f"{p.name}: stacks 为空")
    entries = 0
    for cov, rows in stacks.items():
        if cov in ("绝技",):
            warn(f"{p.name}: 出现了不参与本表的盟约 {cov}")
        for r in rows:
            entries += 1
            nm = r.get("n") or "(无名)"
            if not isinstance(r.get("t"), int) or not 1 <= r["t"] <= 6:
                err(f"{p.name}/{cov}/{nm}: 阶数非法 {r.get('t')!r}")
            dyn = "价格" in (r.get("r") or "") or "售价" in (r.get("r") or "")
            if not isinstance(r.get("g"), int) or r.get("g", 0) < 0:
                err(f"{p.name}/{cov}/{nm}: 加层数非法 {r.get('g')!r}")
            elif r.get("g", 0) == 0 and not dyn:
                err(f"{p.name}/{cov}/{nm}: 加层数为 0 且不是按价格计算：{(r.get('r') or '')[:30]}")
            if not isinstance(r.get("c"), int) or r.get("c", 0) < 0:
                err(f"{p.name}/{cov}/{nm}: 上限非法 {r.get('c')!r}")
            if r.get("p") not in ("", "每回合", "每场"):
                warn(f"{p.name}/{cov}/{nm}: 上限周期 {r.get('p')!r} 不是 每回合/每场")
            if snap_ops and not any(nm in ops for ops in snap_ops.values()):
                warn(f"{p.name}/{cov}: 加层卡 {nm!r} 不在任何版本的干员表里（可能是改名或自定义单位）")
    if obj.get("entries") and obj["entries"] != entries:
        err(f"{p.name}: 记录 {obj['entries']} 条，实际 {entries} 条")
    if obj.get("covenants") and obj["covenants"] != len(stacks):
        err(f"{p.name}: 记录 {obj['covenants']} 个盟约，实际 {len(stacks)} 个")
    src = obj.get("source") or {}
    if not src.get("sha256"):
        warn(f"{p.name}: 没有记录源文件指纹")
    return obj


def check_stacks_freshness() -> None:
    if not STACKS.exists():
        warn("还没有加层表文件（可选）")
        return
    if not LAYERS_XLSX.exists():
        warn(f"找不到 {LAYERS_XLSX.name}，跳过指纹比对")
        return
    cur = sha256_of(LAYERS_XLSX)
    for p in STACKS.glob("*.json"):
        obj = read_json(p)
        src = obj.get("source") or {}
        if src.get("sha256") and src["sha256"] != cur:
            err(f"{p.name}: 源 xlsx 已变更（库内 {str(src['sha256'])[:12]}… / 现在 {cur[:12]}…），"
                f"请重跑 py -3 tools/build_stacks.py")


def check_stacks_pointer(idx: dict) -> None:
    keys = {p.stem for p in STACKS.glob("*.json")} if STACKS.exists() else set()
    for v in idx.get("versions") or []:
        p = VERS / f"{v.get('key')}.json"
        if not p.exists():
            continue
        snap = read_json(p)
        ptr = snap.get("stacksFrom") or ""
        if ptr and ptr not in keys:
            err(f"{p.name}: stacksFrom={ptr!r} 指向的加层表文件不存在（库里有 {sorted(keys)}）")


def main() -> int:
    ap = argparse.ArgumentParser(description="本地数据版本库一致性校验")
    ap.add_argument("--stacks", action="store_true", help="额外校验加层表与源 xlsx 指纹")
    a = ap.parse_args()

    idx = check_index()
    bond_names: dict[str, str] = {}
    snaps: dict[str, dict] = {}
    ops_by_key: dict[str, set[str]] = {}
    for p in sorted(VERS.glob("*.json")) if VERS.exists() else []:
        snap = check_snapshot(p, bond_names)
        snaps[p.stem] = snap
        ops_by_key[p.stem] = {o.get("name") for o in snap.get("operators") or []}
        if not bond_names and snap.get("bondNames"):
            bond_names = snap["bondNames"]

    if STACKS.exists():
        for p in sorted(STACKS.glob("*.json")):
            check_stack_file(p, ops_by_key)
    check_stacks_pointer(idx)
    if a.stacks:
        check_stacks_freshness()

    print("=" * 56)
    print(f"版本快照：{len(snaps)} 个 | 盟约表：{len(bond_names)} 条 | "
          f"加层表文件：{len(list(STACKS.glob('*.json'))) if STACKS.exists() else 0} 个 | "
          f"default：{idx.get('default') or '(无)'}")
    for key in sorted(snaps):
        snap = snaps[key]
        print(f"  {key:<28} {len(snap.get('operators') or []):>3} 人 | "
              f"终端 {len(snap.get('terminal') or []):>2} | 加层指针 {snap.get('stacksFrom') or '(无)'}")
    if WARNS:
        print(f"\n提醒 {len(WARNS)} 条：")
        for w in WARNS[:15]:
            print("  - " + w)
    if ERRORS:
        print(f"\n错误 {len(ERRORS)} 条：")
        for e in ERRORS[:30]:
            print("  - " + e)
        print("\nLIBRARY CHECKS FAILED")
        return 1
    print("\nLIBRARY CHECKS PASSED")
    return 0


if __name__ == "__main__":
    sys.exit(main())
