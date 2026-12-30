#!/usr/bin/env python3
"""sheet_io.py — 腾讯文档「投递进度-自动同步」读写封装。

职责：定位/新建标准表格、读取两张子表（只取 A:I 九列）、按差异写回、
维护表头/下拉/列宽/居中、备份、本地 state（绑定的 file_id + 提醒去重）。

依赖：腾讯文档连接器（tencent-docs skill 的 tencentdocs.py CLI）。
所有表格数据都在本脚本内处理，不打印整表给模型（除非显式 `read`）。

CLI:
  python3 sheet_io.py init              # 确保有可用的标准表（state 绑定或按标题新建；歧义时报错）
  python3 sheet_io.py new [--suffix X]  # 强制新建标准表并绑定（用于旧表重名场景）
  python3 sheet_io.py adopt <file_id>   # 绑定一张已存在的标准表（老用户 state 丢失时）
  python3 sheet_io.py status            # 查看当前绑定与子表概况
  python3 sheet_io.py read [--sheet 最新]  # 调试用：打印 A:I 的 TSV
  python3 sheet_io.py backup            # 为当前表格创建一份副本
"""
from __future__ import annotations

import argparse
import base64
import csv
import glob
import io
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

TITLE = "投递进度-自动同步"
SHEET_LATEST = "最新"
SHEET_ARCHIVE = "长时间无回复"
SHEETS = (SHEET_LATEST, SHEET_ARCHIVE)

HEADER = ["公司", "岗位", "薪资", "Base", "打招呼", "投简历", "面试", "Offer", "时间"]
NCOL = len(HEADER)

COL_WIDTHS = [210, 270, 170, 100, 100, 100, 100, 100, 110]
HEADER_BG = "FFC7DCFF"

GREET_OPTIONS = [("已回", "#D3F3E2"), ("已读", "#FFECDB"), ("未读", "#FFDCDB")]
RESUME_OPTIONS = [("已投", "#D3F3E2"), ("未投", "#FFDCDB")]
INTERVIEW_OPTIONS = [("笔试", "#D6F1FF"), ("一面", "#D6F1FF"), ("二面", "#D6F1FF"), ("三面", "#D6F1FF")]
OFFER_OPTIONS = [("考虑中", "#D3F3E2"), ("未接", "#D6F1FF"), ("终止", "#FFDCDB")]

DROPDOWNS: dict[int, list[tuple[str, str]]] = {
    4: GREET_OPTIONS,
    5: RESUME_OPTIONS,
    6: INTERVIEW_OPTIONS,
    7: OFFER_OPTIONS,
}

VALID_VALUES = {
    "打招呼": {"已回", "已读", "未读"},
    "投简历": {"已投", "未投"},
    "面试": {"笔试", "一面", "二面", "三面"},
    "Offer": {"考虑中", "未接", "终止"},
}

DEFAULT_ROW_COUNT = 1000
CELL_BATCH = 300
ROW_CHUNK = 1000  # 每次 get_cell_data 最多读 1000 行 × 9 列


class SheetIOError(RuntimeError):
    pass


class AmbiguousDocError(SheetIOError):
    def __init__(self, candidates: list[dict]):
        self.candidates = candidates
        lines = [f"- {c.get('title')} file_id={c.get('file_id')}" for c in candidates]
        super().__init__(
            "按标题找到多份/已存在同名的标准表格，未自动接管也未新建。\n"
            + "\n".join(lines)
            + "\n如果它是你之前用本 skill 建的表：python3 sheet_io.py adopt <file_id>\n"
            "如果它是你手工建的同名旧表：python3 sheet_io.py new --suffix 导入（旧表不会被改动）"
        )


# --------------------------------------------------------------------------- #
# 本地 state
# --------------------------------------------------------------------------- #
def state_path() -> Path:
    env = os.environ.get("JOB_SYNC_STATE")
    if env:
        return Path(env).expanduser()
    return Path(__file__).resolve().parent / "state.json"


def load_state() -> dict[str, Any]:
    p = state_path()
    if not p.exists():
        return {"file_id": None, "reminded": {}}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except Exception as e:  # noqa: BLE001
        raise SheetIOError(f"state 文件损坏：{p} ({e})") from e
    data.setdefault("file_id", None)
    data.setdefault("reminded", {})
    return data


def save_state(state: dict[str, Any]) -> None:
    p = state_path()
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(p.suffix + ".tmp")
    tmp.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(p)


# --------------------------------------------------------------------------- #
# 腾讯文档 CLI 封装
# --------------------------------------------------------------------------- #
def _find_cli() -> str | None:
    env = os.environ.get("TENCENT_DOCS_CLI")
    if env and Path(env).expanduser().exists():
        return str(Path(env).expanduser())
    handled = shutil.which("tencentdocs.py")
    if handled:
        return handled
    patterns = [
        "~/.workbuddy/plugins/cache/*/tencent-docs-plugin/*/skills/tencent-docs/tencentdocs.py",
        "~/.workbuddy/plugins/cache/*/tencent-docs-plugin/*/skills/tencent-docs/**/tencentdocs.py",
        "~/.workbuddy/skills/**/tencent-docs/**/tencentdocs.py",
    ]
    for pat in patterns:
        hits = sorted(glob.glob(os.path.expanduser(pat)))
        if hits:
            return hits[-1]
    return None


_CLI_PATH: str | None = None


def _cli() -> list[str]:
    global _CLI_PATH
    if _CLI_PATH is None:
        p = _find_cli()
        if not p:
            raise SheetIOError(
                "找不到 tencentdocs.py。请先安装/启用腾讯文档连接器（tencent-docs skill），"
                "或用环境变量 TENCENT_DOCS_CLI 指定 tencentdocs.py 的路径。"
            )
        _CLI_PATH = p
    return [sys.executable, _CLI_PATH]


def _extract_json(stdout: str) -> dict:
    s = stdout.strip()
    try:
        return json.loads(s)
    except json.JSONDecodeError:
        # 有些环境会在前后混入日志，取最后一个 JSON 块
        start = s.find("{")
        if start >= 0:
            try:
                return json.loads(s[start:])
            except json.JSONDecodeError:
                pass
        raise SheetIOError(f"腾讯文档 CLI 返回非 JSON：{s[:300]}")


def tdoc_call(tool: str, args: dict, endpoint: str = "sheet-mcp", timeout: int = 180) -> dict:
    """调用腾讯文档 MCP 工具，返回 structuredContent。"""
    cmd = _cli() + ["tdoc_call", endpoint, tool, json.dumps(args, ensure_ascii=False)]
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    except subprocess.TimeoutExpired as e:
        raise SheetIOError(f"腾讯文档调用超时：{tool}") from e
    except FileNotFoundError as e:
        raise SheetIOError(f"无法执行 tencentdocs.py：{e}") from e
    if p.returncode != 0 and not p.stdout.strip():
        raise SheetIOError(f"{tool} 失败：{p.stderr.strip()[:400] or p.stdout.strip()[:400]}")
    try:
        data = _extract_json(p.stdout)
    except SheetIOError:
        raise SheetIOError(f"{tool} 失败：{(p.stderr or p.stdout)[:400]}")
    if data.get("error") or data.get("isError"):
        raise SheetIOError(f"{tool} 失败：{str(data)[:500]}")
    result = data.get("result") or {}
    if result.get("isError"):
        raise SheetIOError(f"{tool} 失败：{json.dumps(result, ensure_ascii=False)[:500]}")
    sc = result.get("structuredContent")
    if sc is None:
        # 某些工具可能把结果放在 content[0].text
        content = result.get("content") or []
        if content and isinstance(content, list) and content[0].get("text"):
            txt = content[0]["text"]
            try:
                sc = json.loads(txt)
            except Exception:  # noqa: BLE001
                sc = {"text": txt}
        else:
            sc = data
    return sc if isinstance(sc, dict) else {"data": sc}


def _is_501(err: Exception) -> bool:
    s = str(err)
    return "501" in s or "WAF" in s or "waf" in s


def doc_url(file_id: str) -> str:
    return f"https://docs.qq.com/sheet/{file_id}"


# --------------------------------------------------------------------------- #
# 文档结构 / 读取
# --------------------------------------------------------------------------- #
def get_sheets(file_id: str) -> list[dict]:
    sc = tdoc_call("get_sheet_info", {"file_id": file_id})
    return sc.get("sheets") or []


def sheet_ids(file_id: str) -> dict[str, dict]:
    """返回 {子表名: sheet_info}。"""
    return {s["sheet_name"]: s for s in get_sheets(file_id)}


def _read_range_csv(file_id: str, sheet_id: str, start_row: int, end_row: int,
                    start_col: int = 0, end_col: int = NCOL - 1) -> list[list[str]]:
    sc = tdoc_call("get_cell_data", {
        "file_id": file_id, "sheet_id": sheet_id,
        "start_row": start_row, "end_row": end_row,
        "start_col": start_col, "end_col": end_col,
        "return_csv": True,
    })
    csv_data = sc.get("csv_data") or ""
    rows = list(csv.reader(io.StringIO(csv_data)))
    out = []
    for r in rows:
        r = [(c if c is not None else "").strip() for c in r[:NCOL]]
        r += [""] * (NCOL - len(r))
        out.append(r)
    return out


def read_raw(file_id: str, sheet_id: str, include_header: bool = True) -> list[list[str]]:
    """读出 A:I 区域（含表头）。行数按 used_range 估计，分块读取。"""
    infos = {s["sheet_id"]: s for s in get_sheets(file_id)}
    info = infos.get(sheet_id) or {}
    ur = info.get("used_range") or {}
    used_rows = int(ur.get("row_count") or 0)
    if used_rows <= 0:
        used_rows = min(int(info.get("row_count") or 50), 50)
    used_rows = min(used_rows, 5000)
    rows: list[list[str]] = []
    start = 0
    while start < used_rows:
        end = min(used_rows, start + ROW_CHUNK) - 1
        rows.extend(_read_range_csv(file_id, sheet_id, start, end))
        start = end + 1
    # 去掉末尾全空行
    while rows and not any(c.strip() for c in rows[-1]):
        rows.pop()
    if not include_header and rows:
        rows = rows[1:]
    return rows


def read_table(file_id: str, sheet_id: str) -> list[list[str]]:
    """读数据行（不含表头），每行固定 9 列字符串，已 trim。"""
    rows = read_raw(file_id, sheet_id, include_header=True)
    rows = rows[1:] if rows else []
    return [r for r in rows if any(c.strip() for c in r)]


def read_header(file_id: str, sheet_id: str) -> list[str]:
    rows = _read_range_csv(file_id, sheet_id, 0, 0)
    return rows[0] if rows else [""] * NCOL


# --------------------------------------------------------------------------- #
# 写入 / 样式
# --------------------------------------------------------------------------- #
def _b64(s: str) -> str:
    return base64.b64encode(s.encode("utf-8")).decode("ascii")


def write_cells(file_id: str, sheet_id: str, cells: list[tuple[int, int, str]]) -> None:
    """写单元格 (row, col, value)，只支持字符串；自动分批、501 时 base64 重试。"""
    if not cells:
        return
    for i in range(0, len(cells), CELL_BATCH):
        chunk = cells[i:i + CELL_BATCH]
        values = [{"row": r, "col": c, "value_type": "STRING", "string_value": v} for r, c, v in chunk]
        args = {"file_id": file_id, "sheet_id": sheet_id, "values": values}
        try:
            tdoc_call("set_range_value", args)
        except SheetIOError as e:
            if not _is_501(e):
                raise
            b64_values = [{"row": r, "col": c, "value_type": "STRING", "value_base64": _b64(v)}
                          for r, c, v in chunk]
            tdoc_call("set_range_value", {"file_id": file_id, "sheet_id": sheet_id, "values": b64_values})


def set_center(file_id: str, sheet_id: str, start_row: int = 1, end_row: int | None = None) -> None:
    args: dict[str, Any] = {
        "file_id": file_id, "sheet_id": sheet_id,
        "start_col": 0, "end_col": NCOL - 1,
        "start_row": start_row,
        "horizontal_align": "center", "vertical_align": "center",
    }
    if end_row is not None:
        args["end_row"] = end_row
    tdoc_call("set_cell_style", args)


def ensure_row_capacity(file_id: str, sheet_id: str, need_rows: int) -> None:
    """确保子表网格总行数 >= need_rows（表头 1 行 + 数据行）。"""
    for s in get_sheets(file_id):
        if s["sheet_id"] == sheet_id:
            have = int(s.get("row_count") or 0)
            if need_rows > have:
                tdoc_call("insert_dimension", {
                    "file_id": file_id, "sheet_id": sheet_id,
                    "dimension_type": "row", "index": max(0, have - 1),
                    "direction": "after", "count": need_rows - have + 50,
                })
            return


def write_table_diff(file_id: str, sheet_id: str, desired: list[list[str]],
                     current: list[list[str]] | None = None) -> int:
    """把数据区（第 2 行起）向 desired 收敛，只写有变化的单元格。

    返回实际写入/清空的单元格数。current 由调用方传入（云端刚读出的数据行）；
    若为 None 会现读一次。绝不整表覆写，同值不写。
    """
    if current is None:
        current = read_table(file_id, sheet_id)
    cells: list[tuple[int, int, str]] = []
    n_rows = max(len(desired), len(current))
    for r in range(n_rows):
        want = desired[r] if r < len(desired) else [""] * NCOL
        have = current[r] if r < len(current) else [""] * NCOL
        for c in range(NCOL):
            w = (want[c] if c < len(want) else "") or ""
            h = (have[c] if c < len(have) else "") or ""
            if w.strip() != h.strip():
                cells.append((r + 1, c, w))
    if not cells:
        return 0
    ensure_row_capacity(file_id, sheet_id, len(desired) + 1)
    write_cells(file_id, sheet_id, cells)
    # 写入/清空会让样式掉回默认（左对齐），重设本区域水平+垂直居中（只动对齐）
    if n_rows >= 1:
        set_center(file_id, sheet_id, start_row=1, end_row=max(1, n_rows))
    return len(cells)


def setup_sheet(file_id: str, sheet_id: str) -> None:
    """按标准给一张子表设置：表头、表头样式、四列下拉、列宽、冻结首行。"""
    header_cells = [(0, c, HEADER[c]) for c in range(NCOL)]
    write_cells(file_id, sheet_id, header_cells)
    tdoc_call("set_cell_style", {
        "file_id": file_id, "sheet_id": sheet_id,
        "start_row": 0, "end_row": 0, "start_col": 0, "end_col": NCOL - 1,
        "bg_color": HEADER_BG, "bold": True,
        "horizontal_align": "center", "vertical_align": "center",
    })
    for col, opts in DROPDOWNS.items():
        tdoc_call("set_data_validation", {
            "file_id": file_id, "sheet_id": sheet_id,
            "type": "LIST",
            "col_indexes": [{"start": col, "end": col}],
            "ignore_rows": 1,
            "select_options": [
                {"id": f"c{col}_{i}", "text": text, "bg_color": bg, "text_color": "#000000"}
                for i, (text, bg) in enumerate(opts)
            ],
        })
    dims = [{"dimension_type": "col", "index": i, "size": COL_WIDTHS[i]} for i in range(NCOL)]
    tdoc_call("set_dimension_size", {"file_id": file_id, "sheet_id": sheet_id, "dimensions": dims})
    tdoc_call("set_freeze", {"file_id": file_id, "sheet_id": sheet_id, "row_count": 1, "col_count": 0})


# --------------------------------------------------------------------------- #
# 文档发现 / 新建 / 绑定
# --------------------------------------------------------------------------- #
def inspect_doc(file_id: str) -> dict:
    """检查文档是否为标准结构：两张子表齐全、表头 A1:I1 逐字一致。"""
    sheets = get_sheets(file_id)
    by_name = {s["sheet_name"]: s for s in sheets}
    missing = [n for n in SHEETS if n not in by_name]
    headers: dict[str, list[str]] = {}
    for n in SHEETS:
        if n in by_name:
            headers[n] = read_header(file_id, by_name[n]["sheet_id"])
    headers_ok = (not missing) and all(headers.get(n) == HEADER for n in SHEETS)
    return {
        "file_id": file_id,
        "sheets": by_name,
        "missing_sheets": missing,
        "headers": headers,
        "standard": headers_ok,
    }


def _search_exact_title(title: str) -> list[dict]:
    sc = tdoc_call("manage.search_file", {
        "search_key": title, "search_type": "title",
        "file_types": ["sheet"], "disable_ai_search": True, "size": 20,
    }, endpoint="tencent-docs")
    items = sc.get("list") or []
    return [it for it in items if (it.get("title") or "").strip() == title]


def _extract_file_id(sc: dict) -> str:
    def walk(o: Any) -> str | None:
        if isinstance(o, dict):
            for k in ("file_id", "fileId", "id"):
                v = o.get(k)
                if isinstance(v, str) and len(v) >= 6:
                    return v
            for v in o.values():
                r = walk(v)
                if r:
                    return r
        elif isinstance(o, list):
            for v in o:
                r = walk(v)
                if r:
                    return r
        return None

    fid = walk(sc)
    if fid:
        return fid
    url = sc.get("url") or ""
    if "/sheet/" in url:
        return url.rsplit("/sheet/", 1)[1].split("?")[0]
    raise SheetIOError(f"create_file 返回中找不到 file_id：{str(sc)[:300]}")


def create_standard_doc(title: str | None = None) -> dict:
    """新建一张标准表（两张子表 + 表头 + 下拉 + 列宽 + 冻结），返回 {file_id, url}。"""
    title = title or TITLE
    sc = tdoc_call("manage.create_file", {"title": title, "file_type": "sheet"}, endpoint="tencent-docs")
    file_id = _extract_file_id(sc)
    # 新文档通常自带一张空子表；把它改成「最新」，没有就新建
    sheets = get_sheets(file_id)
    if not sheets:
        tdoc_call("add_sheet", {"file_id": file_id, "name": SHEET_LATEST,
                                "index": 0, "row_count": DEFAULT_ROW_COUNT, "col_count": 26})
    else:
        first = sheets[0]
        if first["sheet_name"] != SHEET_LATEST:
            tdoc_call("rename_sheet", {"file_id": file_id, "sheet_id": first["sheet_id"], "name": SHEET_LATEST})
    by_name = sheet_ids(file_id)
    if SHEET_ARCHIVE not in by_name:
        tdoc_call("add_sheet", {"file_id": file_id, "name": SHEET_ARCHIVE, "append_index": True,
                               "row_count": DEFAULT_ROW_COUNT, "col_count": 26})
    by_name = sheet_ids(file_id)
    # 先扩到默认行数再设下拉，确保列模式下拉覆盖足够多行
    for name in SHEETS:
        s = by_name[name]
        have = int(s.get("row_count") or 0)
        if have < DEFAULT_ROW_COUNT:
            tdoc_call("insert_dimension", {
                "file_id": file_id, "sheet_id": s["sheet_id"],
                "dimension_type": "row", "index": max(0, have - 1),
                "direction": "after", "count": DEFAULT_ROW_COUNT - have,
            })
    for name in SHEETS:
        setup_sheet(file_id, by_name[name]["sheet_id"])
    state = load_state()
    state["file_id"] = file_id
    save_state(state)
    return {"file_id": file_id, "url": doc_url(file_id)}


def adopt_doc(file_id: str) -> dict:
    """绑定一张已存在的标准表（须通过结构校验），不改其内容/样式。"""
    info = inspect_doc(file_id)
    if not info["standard"]:
        detail = []
        if info["missing_sheets"]:
            detail.append("缺子表：" + "、".join(info["missing_sheets"]))
        for n in SHEETS:
            if n in info["headers"] and info["headers"][n] != HEADER:
                detail.append(f"「{n}」表头不是标准 9 列：{info['headers'][n]}")
        raise SheetIOError("这张表不是标准结构，不能接管（旧表请走迁移预案，不要改名改格式）：" + "；".join(detail))
    state = load_state()
    state["file_id"] = file_id
    save_state(state)
    return {"file_id": file_id, "url": doc_url(file_id)}


def ensure_doc(allow_create: bool = True) -> dict:
    """拿到当前可用的标准表。

    1) state 里已有 file_id → 校验结构后使用；
    2) state 没有 → 按标题精确搜索：
       - 搜到 → 抛 AmbiguousDocError（让用户决定 adopt 还是 new，避免误接管旧表/重复建表）；
       - 搜不到 → 新建标准表并绑定。
    返回 {"file_id", "url", "sheets": {name: sheet_id}, "created": bool}
    """
    state = load_state()
    fid = state.get("file_id")
    if fid:
        try:
            info = inspect_doc(fid)
        except SheetIOError as e:
            raise SheetIOError(
                f"state 里绑定的表格 {fid} 无法读取（可能被删除/无权限/网络异常）：{e}\n"
                "如确认要换表：先删除 state.json 再重新运行；它不会自动新建另一张。"
            ) from e
        if not info["standard"]:
            raise SheetIOError(f"state 绑定的表格 {fid} 结构不符合标准（可能被改过表头/子表名），已停止以免写坏。")
        return {"file_id": fid, "url": doc_url(fid),
                "sheets": {n: info["sheets"][n]["sheet_id"] for n in SHEETS}, "created": False}

    hits = _search_exact_title(TITLE)
    if hits:
        raise AmbiguousDocError(hits)
    if not allow_create:
        raise SheetIOError(f"未找到「{TITLE}」，且当前不允许新建。")
    res = create_standard_doc(TITLE)
    info = inspect_doc(res["file_id"])
    return {"file_id": res["file_id"], "url": res["url"],
            "sheets": {n: info["sheets"][n]["sheet_id"] for n in SHEETS}, "created": True}


def backup_doc(file_id: str, title: str | None = None) -> dict:
    from datetime import datetime
    title = title or f"{TITLE}-备份-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
    title = title[:36]
    sc = tdoc_call("manage.copy_file", {"file_id": file_id, "title": title}, endpoint="tencent-docs")
    nfid = _extract_file_id(sc)
    return {"file_id": nfid, "url": doc_url(nfid), "title": title}


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _print_tsv(rows: list[list[str]]) -> None:
    for i, r in enumerate(rows):
        print(f"{i + 1}\t" + "\t".join(r[:NCOL]))


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="投递进度-自动同步 · 表格读写")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("init")
    p_new = sub.add_parser("new")
    p_new.add_argument("--suffix", default="", help="标题后缀，例如：导入")
    p_adopt = sub.add_parser("adopt")
    p_adopt.add_argument("file_id")
    sub.add_parser("status")
    p_read = sub.add_parser("read")
    p_read.add_argument("--sheet", default=SHEET_LATEST, choices=list(SHEETS))
    sub.add_parser("backup")
    args = ap.parse_args(argv)

    try:
        if args.cmd == "init":
            doc = ensure_doc()
            print(json.dumps({"ok": True, **doc}, ensure_ascii=False))
        elif args.cmd == "new":
            title = TITLE + (f"-{args.suffix}" if args.suffix else "")
            if len(title) > 36:
                title = title[:36]
            res = create_standard_doc(title)
            print(json.dumps({"ok": True, **res}, ensure_ascii=False))
        elif args.cmd == "adopt":
            res = adopt_doc(args.file_id)
            print(json.dumps({"ok": True, **res}, ensure_ascii=False))
        elif args.cmd == "status":
            state = load_state()
            fid = state.get("file_id")
            if not fid:
                print(json.dumps({"bound": False, "hint": "未绑定表格，运行 init 或 adopt"}, ensure_ascii=False))
                return 0
            info = inspect_doc(fid)
            print(json.dumps({
                "bound": True, "file_id": fid, "url": doc_url(fid),
                "standard": info["standard"],
                "sheets": {n: {"sheet_id": info["sheets"][n]["sheet_id"],
                               "row_count": info["sheets"][n].get("row_count")} for n in info["sheets"]},
            }, ensure_ascii=False))
        elif args.cmd == "read":
            doc = ensure_doc()
            rows = read_raw(doc["file_id"], doc["sheets"][args.sheet], include_header=True)
            _print_tsv(rows)
        elif args.cmd == "backup":
            doc = ensure_doc()
            print(json.dumps({"ok": True, **backup_doc(doc["file_id"])}, ensure_ascii=False))
    except SheetIOError as e:
        print(json.dumps({"ok": False, "error": str(e)}, ensure_ascii=False), file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
