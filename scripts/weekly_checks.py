#!/usr/bin/env python3
"""Calculate weekly periods and audit a progress candidate against its baseline.

Use only the Python standard library. This helper never edits project files,
publishes to GitHub, or determines whether a technical claim is true.
"""

from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from datetime import date, timedelta
import hashlib
import json
from pathlib import Path
import re
import sys


CHAPTERS = (
    "一 项目范围与维护口径", "二 最新进度总览", "三 下一周进度安排",
    "四 各主线进度与技术演进", "五 关键实验与阶段成果", "六 技术决策与结论变化",
    "七 任务台账与当前问题", "八 周会进度记录", "九 资料索引与信息缺口",
    "十 每周更新规则与版本记录",
)
ANCHOR = re.compile(r"<a\b[^>]*\bid\s*=\s*['\"]([^'\"]+)['\"][^>]*>", re.I)
ID = re.compile(r"\b(?:S\d{3,}|[TEODR]-\d{3,})\b")
LOCAL_LINK = re.compile(r"\]\(#([^\s)]+)\)")
VERSION = re.compile(r"^>\s*文档版本[：:]\s*v(\d+(?:\.\d+)+)", re.M)


def normalized_text(path: Path) -> str:
    return path.read_text(encoding="utf-8-sig").replace("\r\n", "\n")


def periods(meeting_day: date) -> dict:
    plan_start = meeting_day - timedelta(days=meeting_day.weekday())
    return {
        "meeting_date": meeting_day.isoformat(),
        "timezone": "Asia/Shanghai",
        "report_start": (plan_start - timedelta(days=7)).isoformat(),
        "report_end": (plan_start - timedelta(days=1)).isoformat(),
        "plan_start": plan_start.isoformat(),
        "plan_end": (plan_start + timedelta(days=6)).isoformat(),
        "note": "默认回顾会议所在周的前一完整自然周；用户明确区间优先。",
    }


def definitions(text: str) -> dict[str, list[int]]:
    """Read record IDs in the first column, not citations elsewhere in a row."""
    found = defaultdict(list)
    for line_number, line in enumerate(text.splitlines(), 1):
        if line.lstrip().startswith("|"):
            first_column = line.lstrip()[1:].split("|", 1)[0]
            label = re.sub(r"<[^>]+>", "", first_column)
            label = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", label)
            label = label.strip().strip("*`_").strip()
            if ID.fullmatch(label):
                found[label].append(line_number)
    return dict(found)


def family(record_id: str) -> tuple[str, int]:
    match = re.fullmatch(r"(S|[TEODR]-)(\d+)", record_id)
    return match[1], int(match[2])


def version(text: str) -> tuple[int, ...] | None:
    match = VERSION.search(text)
    return tuple(map(int, match[1].split("."))) if match else None


def chapter_order(text: str) -> list[str]:
    return [re.sub(r"\s+", " ", match[1]).strip()
            for match in re.finditer(r"^##\s+(.+?)\s*$", text, re.M)]


def audit(baseline: str, candidate: str) -> dict:
    errors = []
    warnings = []
    base_defs, new_defs = definitions(baseline), definitions(candidate)
    base_anchors = Counter(ANCHOR.findall(baseline))
    new_anchors = Counter(ANCHOR.findall(candidate))
    headings = chapter_order(candidate)

    missing_chapters = [chapter for chapter in CHAPTERS if chapter not in headings]
    if missing_chapters:
        errors.append({"kind": "missing_chapters", "items": missing_chapters})
    present_order = [chapter for chapter in headings if chapter in CHAPTERS]
    if present_order != list(CHAPTERS):
        errors.append({"kind": "chapter_order_or_duplicates", "actual": present_order})

    removed_ids = sorted(set(base_defs) - set(new_defs))
    if removed_ids:
        errors.append({"kind": "removed_record_definitions", "items": removed_ids})
    for record_id, locations in new_defs.items():
        if len(locations) > max(1, len(base_defs.get(record_id, []))):
            errors.append({"kind": "new_duplicate_definition", "id": record_id,
                           "lines": locations})

    maximum = defaultdict(int)
    for record_id in ID.findall(baseline):
        prefix, number = family(record_id)
        maximum[prefix] = max(maximum[prefix], number)
    for record_id in sorted(set(new_defs) - set(base_defs)):
        prefix, number = family(record_id)
        if number <= maximum[prefix]:
            errors.append({"kind": "reused_historical_number", "id": record_id,
                           "baseline_maximum": maximum[prefix]})

    for anchor in sorted(set(base_anchors) - set(new_anchors)):
        errors.append({"kind": "removed_anchor", "id": anchor})
    for anchor, count in new_anchors.items():
        if count > max(1, base_anchors[anchor]):
            errors.append({"kind": "new_duplicate_anchor", "id": anchor})

    # Only explicit HTML anchors are checked. Baseline heading-generated links
    # are treated as legacy/unresolved, avoiding a guess at renderer slug rules.
    base_broken = set(LOCAL_LINK.findall(baseline)) - set(base_anchors)
    new_broken = set(LOCAL_LINK.findall(candidate)) - set(new_anchors)
    introduced_broken = sorted(new_broken - base_broken)
    if introduced_broken:
        errors.append({"kind": "new_unresolved_fragment_links", "items": introduced_broken})
    if new_broken & base_broken:
        warnings.append({"kind": "inherited_unresolved_fragment_links",
                         "items": sorted(new_broken & base_broken)})

    changed = baseline != candidate
    base_version, new_version = version(baseline), version(candidate)
    if base_version is None or new_version is None:
        errors.append({"kind": "missing_document_version"})
    elif changed:
        if new_version <= base_version:
            errors.append({"kind": "version_not_increased",
                           "baseline": base_version, "candidate": new_version})
        version_string = ".".join(map(str, new_version))
        if not re.search(r"^\|\s*v" + re.escape(version_string) + r"\s*\|", candidate, re.M):
            errors.append({"kind": "missing_version_log", "version": version_string})

    if len(re.findall(r"\bLVAM\b", candidate)) > len(re.findall(r"\bLVAM\b", baseline)):
        errors.append({"kind": "new_motor_abbreviation_typo", "expected": "LAVM"})
    if base_version is not None and not changed:
        warnings.append({"kind": "no_content_change", "action": "不提交，不推送空更新。"})

    return {
        "ok": not errors,
        "changed": changed,
        "errors": errors,
        "warnings": warnings,
        "baseline_sha256": hashlib.sha256(baseline.encode("utf-8")).hexdigest(),
        "candidate_sha256": hashlib.sha256(candidate.encode("utf-8")).hexdigest(),
        "new_record_ids": sorted(set(new_defs) - set(base_defs)),
        "baseline_maximum_ids": dict(sorted(maximum.items())),
        "requires_fact_review": [
            "逐项核对新完成状态的来源与对象/阶段",
            "保留未报项目的状态及最后确认日",
            "核对延期、负责人、结项及两份成品内容一致性",
            "重复运行不得重复增加成果、周记录、来源及版本",
        ],
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    period_command = commands.add_parser("periods", help="Calculate report and plan periods")
    period_command.add_argument("--meeting-date", required=True, type=date.fromisoformat)
    audit_command = commands.add_parser("audit", help="Audit a candidate; do not modify files")
    audit_command.add_argument("--baseline", required=True, type=Path)
    audit_command.add_argument("--candidate", required=True, type=Path)
    args = parser.parse_args()

    try:
        if args.command == "periods":
            result = periods(args.meeting_date)
        else:
            result = audit(normalized_text(args.baseline), normalized_text(args.candidate))
    except (OSError, UnicodeError) as exc:
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False, indent=2))
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result.get("ok", True) else 1


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
