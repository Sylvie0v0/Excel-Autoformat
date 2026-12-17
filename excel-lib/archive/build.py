#!/usr/bin/env python3
"""build.py — 把 excel-lib/sort-rules.ts 的排序區塊注進兩個 Office Script

Office Scripts 不支援 import，所以「共用」只能靠產生：規則只寫在
`work/tools/excel-lib/sort-rules.ts` 一份，這支腳本負責複製到

    work/tools/excel-sort.ts         標記：SORT-DOC / SORT:CODE
    work/tools/excel-autoformat.ts   標記：SORT-DOC / SORT:CODE

用法：
    python3 work/tools/excel-lib/build.py            # 產生
    python3 work/tools/excel-lib/build.py --check    # 只檢查，過期就 exit 1

注意：標記以外的內容（排版參數、console 文案）仍然是在各自的檔案裡手改，
       build 不會碰。
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

LIB_DIR = Path(__file__).resolve().parent
ROOT = LIB_DIR.parents[1]
RULES = LIB_DIR / "sort-rules.ts"

TARGETS = [
    ROOT / "tools" / "excel-sort.ts",
    ROOT / "tools" / "excel-autoformat.ts",
]

DOC_BEGIN, DOC_END = "[SORT-DOC:BEGIN]", "[SORT-DOC:END]"
CODE_BEGIN, CODE_END = "[SORT:CODE:BEGIN]", "[SORT:CODE:END]"


def extract(lines: list[str], begin: str, end: str, where: str) -> list[str]:
    """取出 begin/end 標記行之間的內容（不含標記行本身）"""
    starts = [i for i, ln in enumerate(lines) if begin in ln]
    ends = [i for i, ln in enumerate(lines) if end in ln]
    if len(starts) != 1 or len(ends) != 1:
        raise SystemExit(f"✗ {where}：{begin} 出現 {len(starts)} 次、{end} 出現 {len(ends)} 次，各應為 1 次")
    if starts[0] >= ends[0]:
        raise SystemExit(f"✗ {where}：{begin} 在 {end} 之後")
    return lines[starts[0] + 1 : ends[0]]


def splice(lines: list[str], begin: str, end: str, body: list[str], where: str) -> list[str]:
    """把 begin/end 之間的內容換成 body"""
    starts = [i for i, ln in enumerate(lines) if begin in ln]
    ends = [i for i, ln in enumerate(lines) if end in ln]
    if len(starts) != 1 or len(ends) != 1:
        raise SystemExit(f"✗ {where}：標記 {begin} / {end} 各應出現 1 次")
    if starts[0] >= ends[0]:
        raise SystemExit(f"✗ {where}：{begin} 在 {end} 之後")
    return lines[: starts[0] + 1] + body + lines[ends[0] :]


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true", help="只檢查是否過期，不改檔")
    args = ap.parse_args()

    if not RULES.exists():
        sys.exit(f"找不到規則檔：{RULES}")

    rule_lines = RULES.read_text(encoding="utf-8").splitlines(keepends=True)
    doc_body = extract(rule_lines, DOC_BEGIN, DOC_END, str(RULES))
    code_body = extract(rule_lines, CODE_BEGIN, CODE_END, str(RULES))
    if not code_body:
        sys.exit("✗ 規則檔的程式碼區塊是空的")

    stale: list[str] = []
    for target in TARGETS:
        if not target.exists():
            sys.exit(f"找不到目標檔：{target}")
        original = target.read_text(encoding="utf-8")
        lines = original.splitlines(keepends=True)
        lines = splice(lines, DOC_BEGIN, DOC_END, doc_body, str(target))
        lines = splice(lines, CODE_BEGIN, CODE_END, code_body, str(target))
        updated = "".join(lines)

        if updated == original:
            print(f"✓ {target.relative_to(ROOT.parent)}：已是最新")
            continue

        stale.append(target.name)
        if args.check:
            print(f"✗ {target.relative_to(ROOT.parent)}：與 sort-rules.ts 不一致（跑 build.py 重產生）")
        else:
            target.write_text(updated, encoding="utf-8")
            print(f"↻ {target.relative_to(ROOT.parent)}：已更新")

    if args.check and stale:
        sys.exit(1)


if __name__ == "__main__":
    main()
