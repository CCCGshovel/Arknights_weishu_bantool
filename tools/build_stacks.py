# -*- coding: utf-8 -*-
"""盟约加层表 → 可追溯数据文件

森空岛 resource 里没有「谁给盟约加层」这张表，唯一来源是
`卫戍协议_盟约层数表.xlsx`。本脚本把它解析成 JSON 并记下文件指纹，
这样页面能明确写出「本版加层数据来自哪个文件、什么时候生成」，
文件被改过也能立刻发现。

用法：
  py -3 tools/build_stacks.py            # 解析 xlsx → data/library/stacks/<键>.json
  py -3 tools/build_stacks.py --check    # 只校验现有库文件与 xlsx 是否一致（不一致返回 1）
  py -3 tools/build_stacks.py --list     # 列出库里的加层表文件

输出结构：
  {
    "key": "CN-act3autochess-加层表",
    "label": "盟约加层表",
    "generatedAt": "2026-12-02 16:40",
    "source": {"file": "卫戍协议_盟约层数表.xlsx", "bytes": 12345,
               "sha256": "...", "mtime": "2026-11-08 12:00"},
    "covenants": 22, "entries": 104,
    "stacks": {"炎": [{"n": "夕", "t": 6, "g": 2, "c": 24, "p": "每回合", "tr": "战斗中", "r": "原文"}, ...]}
  }
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
LIB = ROOT / "data" / "library"
STACKS_DIR = LIB / "stacks"
LAYERS_XLSX = ROOT / "卫戍协议_盟约层数表.xlsx"

STACKS_KEY = "CN-act3autochess-加层表"
SHEETS = ("主盟约层数增加", "附加盟约层数增加")
TIER_ROMAN = {1: "Ⅰ", 2: "Ⅱ", 3: "Ⅲ", 4: "Ⅳ", 5: "Ⅴ", 6: "Ⅵ"}
CST = timezone(timedelta(hours=8))


def now() -> str:
    return datetime.now(CST).strftime("%Y-%m-%d %H:%M")


def sha256_of(p: Path) -> str:
    h = hashlib.sha256()
    with p.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def write_json(p: Path, obj) -> None:
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(obj, ensure_ascii=False, separators=(",", ":")) + "\n",
                 encoding="utf-8", newline="\n")


def parse_stack_cell(cell: str, tier: int) -> list[dict]:
    """解析「干员<触发时机>+N/条件（每回合至多M）」形式的一格（一格可含多行多卡）。"""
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


def read_xlsx_stacks(path: Path = LAYERS_XLSX) -> dict[str, list[dict]]:
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    stacks: dict[str, list[dict]] = {}
    for sheet_name in SHEETS:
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


def build(key: str = STACKS_KEY, path: Path = LAYERS_XLSX, out_dir: Path = STACKS_DIR) -> dict:
    if not path.exists():
        raise SystemExit(f"找不到加层表：{path}")
    stacks = read_xlsx_stacks(path)
    if not stacks:
        raise SystemExit(f"{path.name} 解析出 0 条，检查表头是否仍以「阶数」开头")
    entries = sum(len(v) for v in stacks.values())
    obj = {
        "key": key,
        "label": "盟约加层表",
        "generatedAt": now(),
        "source": {
            "file": path.name,
            "bytes": path.stat().st_size,
            "sha256": sha256_of(path),
            "mtime": datetime.fromtimestamp(path.stat().st_mtime, CST).strftime("%Y-%m-%d %H:%M"),
        },
        "covenants": len(stacks),
        "entries": entries,
        "stacks": stacks,
    }
    write_json(out_dir / f"{key}.json", obj)
    print(f"加层表已生成：stacks/{key}.json")
    print(f"  来源：{path.name}（{obj['source']['bytes']:,} 字节，sha256 {obj['source']['sha256'][:12]}…）")
    print(f"  内容：{obj['covenants']} 个盟约 / {entries} 条")
    return obj


def load(key: str = STACKS_KEY, out_dir: Path = STACKS_DIR) -> dict | None:
    p = out_dir / f"{key}.json"
    if not p.exists():
        return None
    return json.loads(p.read_text(encoding="utf-8"))


def check(out_dir: Path = STACKS_DIR) -> int:
    files = sorted(out_dir.glob("*.json")) if out_dir.exists() else []
    if not files:
        print("库里还没有加层表文件，先跑 py -3 tools/build_stacks.py")
        return 1
    if not LAYERS_XLSX.exists():
        print(f"找不到源文件 {LAYERS_XLSX.name}，无法校验")
        return 1
    cur = sha256_of(LAYERS_XLSX)
    bad = 0
    for p in files:
        obj = json.loads(p.read_text(encoding="utf-8"))
        src = obj.get("source") or {}
        same = src.get("sha256") == cur
        print(f"{p.name}: {obj.get('covenants')} 个盟约 / {obj.get('entries')} 条 | "
              f"库内 sha {str(src.get('sha256'))[:12]}… | {'一致' if same else '已过期'}")
        if not same:
            bad += 1
            print("  → xlsx 已变更，请重跑 py -3 tools/build_stacks.py")
    return 1 if bad else 0


def main() -> int:
    ap = argparse.ArgumentParser(description="盟约加层表 → 可追溯数据文件")
    ap.add_argument("--key", default=STACKS_KEY)
    ap.add_argument("--file", default=str(LAYERS_XLSX))
    ap.add_argument("--check", action="store_true", help="校验库文件与源 xlsx 是否一致")
    ap.add_argument("--list", action="store_true", help="列出库里的加层表文件")
    a = ap.parse_args()
    if a.check:
        return check()
    if a.list:
        for p in sorted(STACKS_DIR.glob("*.json")) if STACKS_DIR.exists() else []:
            obj = json.loads(p.read_text(encoding="utf-8"))
            print(f"{p.name}\t{obj.get('generatedAt')}\t{obj.get('covenants')} 盟约 / {obj.get('entries')} 条")
        return 0
    build(a.key, Path(a.file))
    return 0


if __name__ == "__main__":
    sys.exit(main())
