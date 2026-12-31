#!/usr/bin/env python3
"""sync_plan.py — 投递进度表同步的「计划 / 执行」脚本。

输入：
  - 云端两张子表（最新 / 长时间无回复），由 sheet_io.py 读取
  - 用户截图识别出的结构化 JSON（详见下方"输入 JSON 格式"）
  输出：
  - plan：精简的变更计划（新增/更新/回迁/迁移/提醒/待确认 + 整理项），不写表
  - apply：同一套计算后写入云端（只写有变化的单元格），并记录提醒去重
  - tick：无截图时的每日检查（超期迁移 + 第 7 天提醒 + 两表排序/时间格式/居中整理），
    可配合 --apply 全自动跑；即使没有新信息，也按规则把两张子表整理一遍

输入 JSON 格式（--items 文件路径，"-" 表示 stdin）：
  {
    "today": "2026-12-30",            # 可选；截图当天，缺省用 --today 或系统日期
    "items": [
      {
        "company": "哈哈零兽", "position": "产品经理管培生",
        "salary": "11-20K·14薪", "base": "武汉",
        "greet": "已回", "resume": "已投",
        "interview": "一面", "offer": "", "time": "2026-12-25"
      }
    ]
  }
  # 也接受中文键：公司/岗位/薪资/Base/打招呼/投简历/面试/Offer/时间；
  # 列表也可直接是 [...] 而不是 {"items":[...]}。
  # 只传截图里能看到的新信息；空字符串 = 该字段没变化/未知，不会覆盖云端已有值。
  # Offer 只有用户明确说明才可传值。

时间统一规范为 YYYY-MM-DD（读取时兼容 2026/12/31 与 Excel 日期序列值）。
time 的语义：最新一次进展的日期，取「最新一条消息的日期」与「当前面试约定日期」
中较晚的那个（没面试则只看消息日期）；消息日期可能被面试约定日覆盖，
面试日之后的新消息（反馈/结果等）又会覆盖回来。

CLI:
  python3 sync_plan.py plan  [--items FILE] [--today YYYY-MM-DD] [--json]
  python3 sync_plan.py apply [--items FILE] [--today YYYY-MM-DD] [--json]
  python3 sync_plan.py tick  [--apply] [--today YYYY-MM-DD] [--json]
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parent))
import sheet_io  # noqa: E402

# 列索引
C_COMPANY, C_POSITION, C_SALARY, C_BASE, C_GREET, C_RESUME, C_INTERVIEW, C_OFFER, C_TIME = range(9)
COL_LABEL = sheet_io.HEADER

GREET_RANK = {"已回": 0, "已读": 1, "未读": 2}
RESUME_RANK = {"已投": 0, "未投": 1}


class SyncError(RuntimeError):
    pass


# --------------------------------------------------------------------------- #
# 基础工具：日期 / 输入标准化
# --------------------------------------------------------------------------- #
def parse_date(s: str) -> date | None:
    """解析 YYYY-MM-DD / YYYY/M/D / Excel 序列值；失败返回 None。"""
    if s is None:
        return None
    s = str(s).strip()
    if not s:
        return None
    m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T].*)?$", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    if re.fullmatch(r"\d{4,6}(?:\.\d+)?", s):
        serial = int(float(s))
        if 20000 <= serial <= 80000:
            return date(1899, 12, 30) + timedelta(days=serial)
    return None


def normalize_time(s: str) -> tuple[str, bool]:
    """返回 (YYYY-MM-DD 或 '', 是否合法)。空字符串合法；无法解析返回 ok=False。"""
    s = (s or "").strip()
    if not s:
        return "", True
    d = parse_date(s)
    if d is None:
        return s, False
    return d.isoformat(), True


def _pick(d: dict, keys: tuple[str, ...]) -> str:
    for k in keys:
        if k in d and d[k] is not None:
            return str(d[k]).strip()
    # 忽略大小写再找一遍（如 Base/base）
    low = {str(k).lower(): v for k, v in d.items()}
    for k in keys:
        if k.lower() in low and low[k.lower()] is not None:
            return str(low[k.lower()]).strip()
    return ""


def load_payload(path: str | None) -> dict:
    if not path:
        return {"items": []}
    if path == "-":
        raw = sys.stdin.read()
    else:
        raw = Path(path).read_text(encoding="utf-8")
    data = json.loads(raw)
    if isinstance(data, list):
        return {"items": data}
    if not isinstance(data, dict):
        raise SyncError("items JSON 必须是对象或数组")
    data.setdefault("items", [])
    return data


def prepare_items(raw_items: list[dict]) -> tuple[list[dict], list[str]]:
    """把原始输入标准化为内部字段；返回 (items, blockers)。带 _bad 的 item 不参与计算。"""
    out: list[dict] = []
    blockers: list[str] = []
    for i, raw in enumerate(raw_items, 1):
        if not isinstance(raw, dict):
            blockers.append(f"第 {i} 条不是对象，已忽略")
            continue
        it = {
            "company": _pick(raw, ("company", "公司", "公司名", "公司名称")),
            "position": _pick(raw, ("position", "岗位", "职位", "岗位名称")),
            "salary": _pick(raw, ("salary", "薪资", "工资")),
            "base": _pick(raw, ("base", "Base", "城市", "工作地点")),
            "greet": _pick(raw, ("greet", "打招呼")),
            "resume": _pick(raw, ("resume", "投简历")),
            "interview": _pick(raw, ("interview", "面试")),
            "offer": _pick(raw, ("offer", "Offer")),
            "time_raw": _pick(raw, ("time", "时间", "日期")),
            "_bad": False,
            "_defaults": [],
        }
        if not it["company"]:
            blockers.append(f"第 {i} 条缺少公司名，已跳过")
            it["_bad"] = True
        for field, col_label in (("greet", "打招呼"), ("resume", "投简历"),
                                 ("interview", "面试"), ("offer", "Offer")):
            v = it[field]
            if v and v not in sheet_io.VALID_VALUES[col_label]:
                allowed = " / ".join(sorted(sheet_io.VALID_VALUES[col_label]))
                blockers.append(f"{it['company'] or f'第{i}条'} 的{col_label}「{v}」不在选项内（{allowed}）")
                it["_bad"] = True
        iso, ok = normalize_time(it["time_raw"])
        if not ok:
            blockers.append(f"{it['company'] or f'第{i}条'} 的时间「{it['time_raw']}」无法解析")
            it["_bad"] = True
        it["time"] = iso
        out.append(it)

    # 同一批里同公司+同岗位重复（无法判断该合并成哪条）
    from collections import Counter
    keys = Counter((it["company"], it["position"]) for it in out if not it["_bad"])
    for (c, p), n in keys.items():
        if n > 1:
            blockers.append(f"同一批输入里出现重复的「{c}｜{p or '岗位空'}」共 {n} 次，请合并后再试")
            for it in out:
                if it["company"] == c and it["position"] == p:
                    it["_bad"] = True
    return out, blockers


def fmt_cells(values: list[str]) -> str:
    return "｜".join(values)


# --------------------------------------------------------------------------- #
# 行/匹配/排序
# --------------------------------------------------------------------------- #
def to_row(values: list[str] | None) -> list[str]:
    row = [(v or "").strip() if isinstance(v, str) else str(v or "") for v in (values or [])]
    row += [""] * (9 - len(row))
    return row[:9]


def _normalize_row_time(row: list[str]) -> list[str]:
    """时间列统一为 YYYY-MM-DD（兼容斜杠写法与 Excel 序列值）；解析不了的保持原样。"""
    if row[C_TIME]:
        d = parse_date(row[C_TIME])
        if d is not None:
            row[C_TIME] = d.isoformat()
    return row


def match_indices(rows: list[list[str]], company: str, position: str) -> list[int]:
    """按 公司+岗位 匹配；岗位缺失时退化为按公司唯一匹配。"""
    if position:
        exact = [i for i, r in enumerate(rows) if r[C_COMPANY] == company and r[C_POSITION] == position]
        if exact:
            return exact
        return [i for i, r in enumerate(rows) if r[C_COMPANY] == company and not r[C_POSITION]]
    return [i for i, r in enumerate(rows) if r[C_COMPANY] == company]


def _canonical_status(v: str) -> str:
    return (v or "").strip()


def sort_key_latest(row: list[str]) -> tuple:
    greet = _canonical_status(row[C_GREET])
    resume = _canonical_status(row[C_RESUME])
    offer = _canonical_status(row[C_OFFER])
    interview = _canonical_status(row[C_INTERVIEW])
    if offer in ("终止", "未接"):
        group = 2
    elif offer == "考虑中" or interview:
        group = 0
    else:
        group = 1
    d = parse_date(row[C_TIME])
    return (group, GREET_RANK.get(greet, 3), RESUME_RANK.get(resume, 2),
            -(d.toordinal() if d else 0))


def sort_key_archive(row: list[str]) -> tuple:
    greet = _canonical_status(row[C_GREET])
    resume = _canonical_status(row[C_RESUME])
    top = 0 if (row[C_INTERVIEW].strip() or row[C_OFFER].strip()) else 1
    d = parse_date(row[C_TIME])
    return (top, GREET_RANK.get(greet, 3), RESUME_RANK.get(resume, 2),
            -(d.toordinal() if d else 0))


def sort_latest(rows: list[list[str]]) -> list[list[str]]:
    return sorted([r[:] for r in rows], key=sort_key_latest)


def sort_archive(rows: list[list[str]]) -> list[list[str]]:
    return sorted([r[:] for r in rows], key=sort_key_archive)


# --------------------------------------------------------------------------- #
# 字段更新 / 默认推断
# --------------------------------------------------------------------------- #
ITEM_FIELD_MAP = [
    ("position", C_POSITION, "岗位"),
    ("salary", C_SALARY, "薪资"),
    ("base", C_BASE, "Base"),
    ("greet", C_GREET, "打招呼"),
    ("resume", C_RESUME, "投简历"),
    ("interview", C_INTERVIEW, "面试"),
    ("offer", C_OFFER, "Offer"),
    ("time", C_TIME, "时间"),
]


def _apply_item(row: list[str], it: dict) -> list[dict]:
    """用 item 的非空值覆盖 row；返回 diff 列表 [{field, old, new}]。"""
    diffs: list[dict] = []
    for key, col, label in ITEM_FIELD_MAP:
        v = it.get(key) or ""
        if not v:
            continue
        if row[col] != v:
            diffs.append({"field": label, "old": row[col], "new": v})
            row[col] = v
    return diffs


def _apply_interview_defaults(row: list[str], it: dict) -> list[str]:
    """面试有值时的默认：打招呼=已回、投简历=已投。

    只在本次输入明确带面试时生效；若本次输入已显式给出该字段的不同取值，尊重显式值。
    旧值（如之前记的 未读/未投）会被默认改写，因为约到面试必然已回且已投过简历。
    """
    applied: list[str] = []
    if not it.get("interview"):
        return applied
    if not it.get("greet") and row[C_GREET] != "已回":
        row[C_GREET] = "已回"
        applied.append("打招呼=已回")
    if not it.get("resume") and row[C_RESUME] != "已投":
        row[C_RESUME] = "已投"
        applied.append("投简历=已投")
    return applied


def _missing_fields(row: list[str]) -> list[str]:
    out = []
    if not row[C_POSITION]:
        out.append("岗位")
    if not row[C_SALARY]:
        out.append("薪资")
    if not row[C_BASE]:
        out.append("Base")
    return out


def reminder_key(row: list[str]) -> str:
    return f"{row[C_COMPANY]}|{row[C_POSITION]}|{row[C_TIME]}"


# --------------------------------------------------------------------------- #
# 核心：纯计算（可单测）
# --------------------------------------------------------------------------- #
def compute(latest_in: list[list[str]], archive_in: list[list[str]],
            raw_items: list[dict], today: date, reminded: dict[str, str]) -> dict:
    """根据云端现状 + 截图识别结果，算出最终两张表与变更计划。

    返回 {"plan": {...}, "latest": [...], "archive": [...], "current": ...}
    """
    items, blockers = prepare_items(raw_items)
    latest = [_normalize_row_time(to_row(r)) for r in latest_in]
    archive = [_normalize_row_time(to_row(r)) for r in archive_in]
    changes: dict[str, list] = {
        "new": [], "updated": [], "back": [], "migrated": [], "reminders": [],
    }

    for it in items:
        if it.get("_bad"):
            continue
        c, p = it["company"], it["position"]

        # 1) 在「最新」里找
        hits = match_indices(latest, c, p)
        if len(hits) > 1:
            blockers.append(f"「{c}｜{p or '岗位空'}」在「最新」里有多条同名记录，无法判断更新哪条，请先人工去重")
            continue
        if len(hits) == 1:
            idx = hits[0]
            old = latest[idx][:]
            row = latest[idx][:]
            diffs = _apply_item(row, it)
            defaults = _apply_interview_defaults(row, it)
            latest[idx] = row
            if diffs or defaults:
                changes["updated"].append({
                    "company": c, "position": row[C_POSITION], "diff": diffs, "defaults": defaults,
                })
            continue

        # 2) 在「长时间无回复」里找 → 回迁
        ahits = match_indices(archive, c, p)
        if len(ahits) > 1:
            blockers.append(f"「{c}｜{p or '岗位空'}」在「长时间无回复」里有多条，无法判断回迁哪条，请先人工去重")
            continue
        if len(ahits) == 1:
            row = archive.pop(ahits[0])
            _apply_item(row, it)
            defaults = _apply_interview_defaults(row, it)
            latest.append(row)
            changes["back"].append({
                "company": c, "position": row[C_POSITION],
                "time": row[C_TIME], "defaults": defaults,
                "missing": _missing_fields(row),
            })
            continue

        # 3) 新增
        row = ["", "", "", "", "", "", "", "", ""]
        row[C_COMPANY] = c
        _apply_item(row, it)
        defaults = _apply_interview_defaults(row, it)
        latest.append(row)
        changes["new"].append({
            "company": c, "position": row[C_POSITION],
            "salary": row[C_SALARY], "base": row[C_BASE],
            "greet": row[C_GREET], "resume": row[C_RESUME],
            "interview": row[C_INTERVIEW], "offer": row[C_OFFER], "time": row[C_TIME],
            "defaults": defaults, "missing": _missing_fields(row),
        })

    # 4) 超期检查 / 迁移 / 第 7 天提醒
    keep: list[list[str]] = []
    for row in latest:
        d = parse_date(row[C_TIME])
        if d is None:
            if row[C_OFFER].strip() in ("终止", "未接"):
                archive.append(row)
                changes["migrated"].append({
                    "company": row[C_COMPANY], "position": row[C_POSITION],
                    "time": row[C_TIME], "age": None,
                    "reason": f"Offer={row[C_OFFER].strip()}，已了结直接归档",
                })
            else:
                keep.append(row)
            continue
        age = (today - d).days
        offer = row[C_OFFER].strip()
        # Offer 已了结（终止/未接）：不等超期直接迁到「长时间无回复」，不提醒
        if offer in ("终止", "未接"):
            archive.append(row)
            changes["migrated"].append({
                "company": row[C_COMPANY], "position": row[C_POSITION],
                "time": row[C_TIME], "age": age,
                "reason": f"Offer={offer}，已了结直接归档",
            })
            continue
        has_io = bool(row[C_INTERVIEW].strip() or offer)
        if (not has_io and age > 7) or (has_io and age > 14):
            archive.append(row)
            changes["migrated"].append({
                "company": row[C_COMPANY], "position": row[C_POSITION],
                "time": row[C_TIME], "age": age,
                "reason": ("有面试/Offer，超过 14 天" if has_io else "无面试/Offer，超过 7 天"),
            })
            continue
        keep.append(row)
        if has_io and age >= 7:
            key = reminder_key(row)
            if key not in reminded:
                has = []
                if row[C_INTERVIEW].strip():
                    has.append(f"面试={row[C_INTERVIEW].strip()}")
                if row[C_OFFER].strip():
                    has.append(f"Offer={row[C_OFFER].strip()}")
                changes["reminders"].append({
                    "company": row[C_COMPANY], "position": row[C_POSITION],
                    "time": row[C_TIME], "age": age, "has": has,
                    "key": key,
                })
    latest = keep

    latest_sorted = sort_latest(latest)
    archive_sorted = sort_archive(archive)

    # 5) 整理统计：即使没有新信息，也检查两表的排序 / 时间格式 / 居中
    def _time_fix_count(rows: list[list[str]]) -> int:
        n = 0
        for r in rows:
            raw = (r[C_TIME] if len(r) > C_TIME else "").strip()
            if raw:
                d = parse_date(raw)
                if d is not None and d.isoformat() != raw:
                    n += 1
        return n

    tidy = {
        "latest_resorted": latest_sorted != [r[:] for r in latest],
        "archive_resorted": archive_sorted != archive,
        "time_fixed": _time_fix_count(latest_in) + _time_fix_count(archive_in),
    }

    plan = {
        "today": today.isoformat(),
        "counts_before": {"latest": len(latest_in), "archive": len(archive_in)},
        "counts_after": {"latest": len(latest_sorted), "archive": len(archive_sorted)},
        "changes": changes,
        "tidy": tidy,
        "blockers": blockers,
        "changed": bool(changes["new"] or changes["updated"] or changes["back"]
                        or changes["migrated"] or changes["reminders"]
                        or tidy["latest_resorted"] or tidy["archive_resorted"]
                        or tidy["time_fixed"]),
    }
    return {
        "plan": plan,
        "latest": latest_sorted,
        "archive": archive_sorted,
        "current": {"latest": [to_row(r) for r in latest_in], "archive": [to_row(r) for r in archive_in]},
    }


# --------------------------------------------------------------------------- #
# 文本输出（精简、给人和模型看）
# --------------------------------------------------------------------------- #
def _short(c: str, p: str) -> str:
    return f"{c}｜{p}" if p else c


def format_plan(plan: dict, applied: bool = False, doc: dict | None = None) -> str:
    lines: list[str] = []
    cb, ca = plan["counts_before"], plan["counts_after"]
    head = f"日期 {plan['today']}｜最新 {cb['latest']}→{ca['latest']} 条｜长时间无回复 {cb['archive']}→{ca['archive']} 条"
    lines.append(head)
    ch = plan["changes"]

    if ch["new"]:
        parts = []
        for x in ch["new"]:
            extra = []
            if x.get("defaults"):
                extra.append("默认 " + "/".join(x["defaults"]))
            if x.get("missing"):
                extra.append("待补 " + "/".join(x["missing"]))
            tag = f"（{'；'.join(extra)}）" if extra else ""
            parts.append(_short(x["company"], x["position"]) + tag)
        lines.append(f"新增 {len(ch['new'])}：" + "、".join(parts))

    if ch["back"]:
        parts = []
        for x in ch["back"]:
            extra = []
            if x.get("defaults"):
                extra.append("默认 " + "/".join(x["defaults"]))
            if x.get("missing"):
                extra.append("待补 " + "/".join(x["missing"]))
            tag = f"（{'；'.join(extra)}）" if extra else ""
            parts.append(_short(x["company"], x["position"]) + tag)
        lines.append(f"回迁 {len(ch['back'])}：" + "、".join(parts))

    if ch["updated"]:
        parts = []
        for x in ch["updated"]:
            ds = [f"{d['field']} {d['old'] or '空'}→{d['new']}" for d in x["diff"]]
            if x.get("defaults"):
                ds.append("默认 " + "/".join(x["defaults"]))
            parts.append(_short(x["company"], x["position"]) + "（" + "；".join(ds) + "）")
        lines.append(f"更新 {len(ch['updated'])}：" + "、".join(parts))

    if ch["migrated"]:
        parts = []
        for x in ch["migrated"]:
            age_s = f"，{x['age']} 天" if x.get("age") is not None else ""
            parts.append(f"{_short(x['company'], x['position'])}（{x['reason']}{age_s}）")
        lines.append(f"迁移到「长时间无回复」{len(ch['migrated'])}：" + "、".join(parts))

    if ch["reminders"]:
        parts = [f"{_short(x['company'], x['position'])}（已 {x['age']} 天，{'/'.join(x['has'])}，请跟进结果）"
                 for x in ch["reminders"]]
        lines.append(f"第 7 天提醒 {len(ch['reminders'])}：" + "、".join(parts))

    if plan["blockers"]:
        lines.append(f"需确认 {len(plan['blockers'])}：" + "；".join(plan["blockers"]))

    td = plan.get("tidy") or {}
    tidy_bits: list[str] = []
    if td.get("latest_resorted"):
        tidy_bits.append("「最新」重排")
    if td.get("archive_resorted"):
        tidy_bits.append("「长时间无回复」重排")
    if td.get("time_fixed"):
        tidy_bits.append(f"时间格式规范 {td['time_fixed']} 格")

    if tidy_bits and not applied:
        lines.append("整理：" + "、".join(tidy_bits) + "（另会统一 A:I 居中）")

    if not plan["changed"] and not plan["blockers"]:
        lines.append("本次无内容变更" + ("。" if applied else "（执行时会统一整理：排序、时间格式、A:I 居中）。"))

    if applied:
        if plan["changed"]:
            lines.append("已写入云端并重排；两表 A:I 已统一居中。")
        else:
            lines.append("已整理：两表按规则重排、时间统一 YYYY-MM-DD、A:I 居中。")
    elif plan["changed"]:
        lines.append("（预览，尚未写入；确认后运行 apply）")
    if doc:
        lines.append("链接：" + doc.get("url", ""))
    return "\n".join(lines)


# --------------------------------------------------------------------------- #
# 运行：读云表 → 计算 → 打印 / 写入
# --------------------------------------------------------------------------- #
def build_result(items: list[dict], today_arg: str | None, payload_today: str | None) -> tuple[dict, dict, dict]:
    """返回 (doc, computed, state)。只读云表，不写。"""
    state = sheet_io.load_state()
    doc = sheet_io.ensure_doc()
    latest_rows = sheet_io.read_table(doc["file_id"], doc["sheets"][sheet_io.SHEET_LATEST])
    archive_rows = sheet_io.read_table(doc["file_id"], doc["sheets"][sheet_io.SHEET_ARCHIVE])
    today_s = today_arg or payload_today or date.today().isoformat()
    today = parse_date(today_s)
    if today is None:
        raise SyncError(f"today 无法解析：{today_s}")
    computed = compute(latest_rows, archive_rows, items, today, state.get("reminded") or {})
    computed["plan"]["doc"] = {"file_id": doc["file_id"], "url": doc["url"]}
    return doc, computed, state


def apply_result(doc: dict, computed: dict, state: dict) -> dict:
    plan = computed["plan"]
    if plan["blockers"]:
        raise SyncError("存在需确认项，未写入任何内容：" + "；".join(plan["blockers"]))
    n_latest = sheet_io.write_table_diff(
        doc["file_id"], doc["sheets"][sheet_io.SHEET_LATEST],
        computed["latest"], computed["current"]["latest"],
    )
    n_archive = sheet_io.write_table_diff(
        doc["file_id"], doc["sheets"][sheet_io.SHEET_ARCHIVE],
        computed["archive"], computed["current"]["archive"],
    )
    # 每次执行都整体整理一遍格式：两张子表 A1:I（含表头、含用户手改过的行）重设居中；
    # 只传对齐字段，保留原有底色/字体/加粗；A:I 之外不动。
    for key, rows in ((sheet_io.SHEET_LATEST, computed["latest"]),
                      (sheet_io.SHEET_ARCHIVE, computed["archive"])):
        sheet_io.set_center(doc["file_id"], doc["sheets"][key],
                            start_row=0, end_row=max(1, len(rows)))
    reminded = state.setdefault("reminded", {})
    for r in plan["changes"]["reminders"]:
        reminded[r["key"]] = plan["today"]
    sheet_io.save_state(state)
    return {"cells_written": n_latest + n_archive}


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="投递进度表同步：计划 / 执行 / 每日超期检查")
    sub = ap.add_subparsers(dest="cmd", required=True)
    for name in ("plan", "apply"):
        p = sub.add_parser(name)
        p.add_argument("--items", default=None, help="截图识别 JSON 文件；'-' 表示 stdin")
        p.add_argument("--today", default=None, help="基准日期 YYYY-MM-DD，默认系统当天或 JSON 里的 today")
        p.add_argument("--json", action="store_true", help="输出 JSON 而非文本")
    p_tick = sub.add_parser("tick")
    p_tick.add_argument("--apply", action="store_true", help="直接执行迁移/记录提醒，不预览")
    p_tick.add_argument("--today", default=None)
    p_tick.add_argument("--json", action="store_true")
    args = ap.parse_args(argv)

    try:
        items: list[dict] = []
        payload_today = None
        if args.cmd in ("plan", "apply"):
            payload = load_payload(args.items)
            items = payload.get("items") or []
            payload_today = payload.get("today")

        do_apply = args.cmd == "apply" or (args.cmd == "tick" and args.apply)
        doc, computed, state = build_result(items, getattr(args, "today", None), payload_today)

        if do_apply:
            try:
                extra = apply_result(doc, computed, state)
            except SyncError as e:
                if args.json:
                    print(json.dumps({"ok": False, "error": str(e), "plan": computed["plan"]}, ensure_ascii=False))
                else:
                    print(format_plan(computed["plan"], applied=False, doc=doc))
                    print(f"未写入：{e}")
                return 2
            if args.json:
                out = {"ok": True, **computed["plan"], "written": extra}
                print(json.dumps(out, ensure_ascii=False))
            else:
                print(format_plan(computed["plan"], applied=True, doc=doc))
        else:
            if args.json:
                print(json.dumps({"ok": True, **computed["plan"]}, ensure_ascii=False))
            else:
                print(format_plan(computed["plan"], applied=False, doc=doc))
    except (SyncError, sheet_io.SheetIOError) as e:
        if getattr(args, "json", False):
            print(json.dumps({"ok": False, "error": str(e)}, ensure_ascii=False))
        else:
            print(f"错误：{e}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
