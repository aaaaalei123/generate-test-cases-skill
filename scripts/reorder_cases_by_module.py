#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按模块路径对用例 JSON 做连续归位排序。

规则：
1. 同一模块路径（模块数组）的用例必须连续，禁止插队到文件末尾
2. 后补特别约束用例插入到所属功能块内，紧跟相关展示/筛选/操作用例之后
3. 模块顺序默认跟随 PRD 章节顺序

用法:
  python3 scripts/reorder_cases_by_module.py -f tmp/cases_xxx.json -o tmp/cases_out.json
  # 若不传 -o，则打印排序预览
"""
from __future__ import annotations

import argparse
import json
from collections import defaultdict
from pathlib import Path


def module_key(c: dict) -> tuple:
    mods = c.get("模块") or ["未分组"]
    return tuple(mods)


def sort_cases(cases: list[dict], module_order: list[tuple] | None = None) -> list[dict]:
    """Stable group-by module path, optionally respecting explicit module_order."""
    groups: dict[tuple, list] = defaultdict(list)
    for c in cases:
        groups[module_key(c)].append(c)

    if module_order:
        ordered_keys = []
        seen = set()
        for key in module_order:
            k = tuple(key)
            if k in groups and k not in seen:
                ordered_keys.append(k)
                seen.add(k)
        for k in groups:
            if k not in seen:
                ordered_keys.append(k)
    else:
        # first-seen order of module paths
        ordered_keys = []
        seen = set()
        for c in cases:
            k = module_key(c)
            if k not in seen:
                ordered_keys.append(k)
                seen.add(k)

    out = []
    for k in ordered_keys:
        out.extend(groups[k])
    return out


def assert_contiguous(cases: list[dict]) -> list[str]:
    """Return issues if any module path is non-contiguous."""
    positions = defaultdict(list)
    for i, c in enumerate(cases):
        positions[module_key(c)].append(i)
    issues = []
    for k, idxs in positions.items():
        expected = list(range(idxs[0], idxs[-1] + 1))
        if idxs != expected:
            issues.append(f"模块 { '/'.join(k) } 不连续: indices={idxs}")
    return issues


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("-f", "--file", required=True, help="input cases json")
    ap.add_argument("-o", "--output", help="output cases json")
    ap.add_argument("--order-file", help="optional JSON list of module path arrays")
    args = ap.parse_args()

    path = Path(args.file)
    cases = json.loads(path.read_text(encoding="utf-8"))
    module_order = None
    if args.order_file:
        module_order = json.loads(Path(args.order_file).read_text(encoding="utf-8"))

    ordered = sort_cases(cases, module_order)
    issues = assert_contiguous(ordered)
    for i, c in enumerate(ordered, 1):
        print(f"{i:02d}. {'/'.join(c.get('模块') or [])} | {c['用例标题']}")
    if issues:
        print("ISSUES:")
        for x in issues:
            print(" -", x)
        raise SystemExit(1)
    print(f"OK contiguous n={len(ordered)}")
    if args.output:
        Path(args.output).write_text(
            json.dumps(ordered, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        print("wrote", args.output)


if __name__ == "__main__":
    main()
