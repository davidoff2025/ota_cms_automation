"""Rule ID 灰度阶段记录（每个 Rule ID 一条时间线）。

存储：<OTADATA>/rule_stages.jsonl（只追加的事件日志）+ rule_stages.csv（每个 Rule ID 一行，供 Excel 查看）。

两类信息分开记：
  · 灰度阶段：场测 → 50 → 200 → 1K → 5K → 20K → 完全开放，每个阶段一个执行时间。
      - `dass init` 填写完成 → 场测；
      - `update otaXX`：CMS 灰度放开成功（回读累计检测数 = 目标值）时记；--no-cms / `dass otaXX` 时按 DASS 更新成功记。
      - 只前进不回退：已在更后阶段的不写；同一阶段只保留第一次的时间（重跑不会改日期）；跳档照写并标注。
  · CMS 在线状态：在线 / 已下线（+时间）。`online` / `publish` 上线成功记『在线』，`offline` 下线成功记『已下线』。
      下线只改在线状态，不动阶段时间线（offline 不改 DASS，也不该改阶段日期）。
  · 规则冲突（online / publish 上线时出现『规则替换』）：在新、旧两个 Rule ID 上各记一条——
      新规则：被冲突的 Rule ID、结果（已替换 / 冲突中止）、旧规则 mac 组；
      旧规则：被哪个 Rule ID 替换；替换成功且回读确认旧规则已不在线时，CMS 状态记为『已下线（被替换）』。
    另导出 rule_conflicts.csv（每次冲突一行）。

用法（查看）：
    ./deployota query 65370            # Rule ID 查询结果里带当前阶段与时间线
    ./.venv/bin/python -m automation.stage_db --export    # 重新导出 CSV
"""
from __future__ import annotations

import csv
import json
import os
import sys
from datetime import datetime

from . import depdb

STAGES = ["场测", "50", "200", "1K", "5K", "20K", "完全开放"]
OPTION_STAGE = {"init": "场测", "ota50": "50", "ota200": "200", "ota1k": "1K",
                "ota5k": "5K", "ota20k": "20K", "ota-all": "完全开放",
                "ota5k-all": "完全开放", "ota20k-again": "20K"}
JSONL_NAME = "rule_stages.jsonl"
CSV_NAME = "rule_stages.csv"
CSV_FIELDS = ["Rule ID", "设备类型代码", "当前阶段"] + STAGES + ["CMS状态", "CMS状态时间", "CMS备注"]
CONFLICT_CSV = "rule_conflicts.csv"
CONFLICT_FIELDS = ["时间", "设备类型代码", "新Rule ID", "被冲突Rule ID", "结果", "旧规则mac组", "旧规则状态", "来源"]
RESULT_REPLACED = "已替换"
RESULT_ABORTED = "冲突中止"


def _path(name: str) -> str:
    return os.path.join(depdb.db_dir(), name)


def load_events() -> list[dict]:
    p = _path(JSONL_NAME)
    if not os.path.isfile(p):
        return []
    out = []
    with open(p, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line:
                try:
                    out.append(json.loads(line))
                except ValueError:
                    continue
    return out


def build_state(events: list[dict]) -> dict:
    """事件 → {rid: {"设备类型代码", "阶段": {阶段: 时间}, "当前阶段", "CMS状态", "CMS状态时间"}}（纯逻辑）。"""
    st: dict[str, dict] = {}
    for e in events:
        rid = str(e.get("Rule ID", "")).strip()
        if not rid:
            continue
        s = st.setdefault(rid, {"设备类型代码": "", "阶段": {}, "当前阶段": "", "CMS状态": "", "CMS状态时间": "",
                                "CMS备注": "", "冲突": []})
        if e.get("设备类型代码"):
            s["设备类型代码"] = e["设备类型代码"]
        if e.get("类型") == "阶段":
            stage = e.get("阶段", "")
            if stage in STAGES and stage not in s["阶段"]:
                s["阶段"][stage] = e.get("时间", "")
        elif e.get("类型") == "CMS":
            s["CMS状态"], s["CMS状态时间"] = e.get("状态", ""), e.get("时间", "")
            s["CMS备注"] = e.get("备注", "")
            if str(e.get("备注", "")).startswith("20K 再放一轮"):
                s["_再一轮"] = True
        elif e.get("类型") == "冲突":
            s["冲突"].append(e)
    for s in st.values():
        reached = [x for x in STAGES if x in s["阶段"]]
        s["当前阶段"] = reached[-1] if reached else ""
        # 老批次（没有进入 20K 的阶段记录）但有『20K 再放一轮』备注：当前阶段就是 20K（不写进『阶段』，不补记录）
        if s.pop("_再一轮", False) and STAGES.index(s["当前阶段"] or "场测") < STAGES.index("20K") \
                and not s["当前阶段"]:
            s["当前阶段"] = "20K"
    return st


def plan_stage(state: dict, ids: list[str], stage: str) -> tuple[list[str], list[tuple[str, str]], list[str]]:
    """决定哪些要写（纯逻辑）。返回 (要写, [(跳过的rid, 原因)], 跳档的rid)。"""
    idx = STAGES.index(stage)
    write, skip, jump = [], [], []
    for rid in ids:
        s = state.get(rid)
        if s and stage in s["阶段"]:
            skip.append((rid, f"已有{stage}记录（{s['阶段'][stage]}）"))
            continue
        cur = s["当前阶段"] if s else ""
        if cur and STAGES.index(cur) > idx:
            skip.append((rid, f"已在{cur}阶段，不回退"))
            continue
        if cur and idx > STAGES.index(cur) + 1:
            jump.append(rid)
        write.append(rid)
    return write, skip, jump


def _append(events: list[dict]) -> None:
    if not events:
        return
    os.makedirs(depdb.db_dir(), exist_ok=True)
    with open(_path(JSONL_NAME), "a", encoding="utf-8") as f:
        for e in events:
            f.write(json.dumps(e, ensure_ascii=False) + "\n")
    export_csv()


def _device_of(ids: list[str], code_of: dict | None, state: dict) -> dict:
    out = dict(code_of or {})
    missing = [r for r in ids if not out.get(r)]
    for r in list(missing):
        if state.get(r, {}).get("设备类型代码"):
            out[r] = state[r]["设备类型代码"]
    missing = [r for r in ids if not out.get(r)]
    if missing:
        from .active_offline import device_codes_for
        found, _ = device_codes_for(missing, depdb.load_all())
        out.update(found)
    return out


def record_stage(ids: list[str], option: str, source: str, code_of: dict | None = None,
                 when: str | None = None, quiet: bool = False) -> list[str]:
    """记录 ids 到达 option 对应的阶段。返回实际写入的 rid。写入失败只提示，不影响主流程。"""
    try:
        stage = OPTION_STAGE[option]
        ids = list(dict.fromkeys(str(x).strip() for x in ids if str(x).strip()))
        state = build_state(load_events())
        write, skip, jump = plan_stage(state, ids, stage)
        t = when or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        dev = _device_of(write, code_of, state)
        _append([{"Rule ID": r, "设备类型代码": dev.get(r, ""), "类型": "阶段", "阶段": stage,
                  "时间": t, "来源": source, "跳档": r in jump} for r in write])
        from . import action_summary as A
        if write:
            A.step("灰度阶段记录", A.OK, f"{len(write)} 个 → {stage}" + (f"（跳档 {len(jump)} 个）" if jump else ""))
        elif ids:
            A.step("灰度阶段记录", A.SKIP, f"已有 {stage} 或更后的记录，未重复写")
        if not quiet:
            from ._log import color
            if write:
                print(color(f"✓ 阶段记录：{len(write)} 个 Rule ID → {stage}（{t}）", "green"))
            if jump:
                print(color(f"  ⚠ 跳档记录：{', '.join(jump)}（前一阶段没有记录）", "yellow"))
            if skip:
                print(color("  · 阶段记录未写：" + "；".join(f"{r} {why}" for r, why in skip), "dim"))
        return write
    except Exception as e:
        print(f"（阶段记录写入跳过：{e}）")
        return []


def record_cms(ids: list[str], status: str, source: str, code_of: dict | None = None,
               when: str | None = None, note: str = "") -> list[str]:
    """记录 CMS 在线状态（『在线』/『已下线』）。状态没变的不重复写。不影响阶段时间线。"""
    try:
        ids = list(dict.fromkeys(str(x).strip() for x in ids if str(x).strip()))
        state = build_state(load_events())
        write = [r for r in ids if state.get(r, {}).get("CMS状态") != status]
        t = when or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        dev = _device_of(write, code_of, state)
        _append([{"Rule ID": r, "设备类型代码": dev.get(r, ""), "类型": "CMS", "状态": status,
                  "时间": t, "来源": source, **({"备注": note} if note else {})} for r in write])
        return write
    except Exception as e:
        print(f"（CMS 状态记录写入跳过：{e}）")
        return []


def record_cms_note(ids: list[str], note: str, source: str, code_of: dict | None = None,
                    when: str | None = None) -> list[str]:
    """CMS 状态不变（仍『在线』），只追加一条带备注的 CMS 事件（例如『20K 再放一轮』）。"""
    try:
        ids = list(dict.fromkeys(str(x).strip() for x in ids if str(x).strip()))
        state = build_state(load_events())
        dev = _device_of(ids, code_of, state)
        t = when or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        _append([{"Rule ID": r, "设备类型代码": dev.get(r, ""), "类型": "CMS", "状态": "在线",
                  "时间": t, "来源": source, "备注": note} for r in ids])
        return ids
    except Exception as e:
        print(f"（CMS 备注写入跳过：{e}）")
        return []


def record_conflicts(items: list[dict], source: str, code_of: dict | None = None,
                     when: str | None = None) -> int:
    """记录上线时的规则冲突。返回写入的冲突条数。写入失败只提示，不影响主流程。

    items 每项：{"new": 新Rule ID, "old": 被冲突Rule ID, "result": RESULT_REPLACED | RESULT_ABORTED,
                "mac": 旧规则 mac组 文本（可空）, "old_offline": True/False/None（替换后回读旧规则已不在线?）}
    在新、旧两个 Rule ID 上各写一条『冲突』事件；替换成功且确认旧规则不在线时，旧规则 CMS 状态记『已下线（被替换）』。
    """
    try:
        items = [i for i in items if str(i.get("new", "")).strip()]
        if not items:
            return 0
        t = when or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        state = build_state(load_events())
        ids = [i["new"] for i in items] + [i["old"] for i in items if i.get("old")]
        dev = _device_of(ids, code_of, state)
        events = []
        for i in items:
            new, old, res = str(i["new"]).strip(), str(i.get("old", "") or "").strip(), i["result"]
            if res == RESULT_REPLACED:
                old_state = {True: "已下线（被替换）", False: "仍在线（替换后回读仍能搜到）"}.get(i.get("old_offline"), "未核实")
            else:
                old_state = "未变（已取消替换）"
            events.append({"Rule ID": new, "设备类型代码": dev.get(new, ""), "类型": "冲突", "角色": "新规则",
                           "被冲突Rule ID": old, "结果": res, "旧规则mac组": i.get("mac") or "",
                           "旧规则状态": old_state, "时间": t, "来源": source})
            if old:
                events.append({"Rule ID": old, "设备类型代码": dev.get(old, "") or dev.get(new, ""), "类型": "冲突",
                               "角色": "被冲突规则", "冲突Rule ID": new,
                               "结果": "被替换" if res == RESULT_REPLACED else "冲突中止（未替换）",
                               "旧规则mac组": i.get("mac") or "", "时间": t, "来源": source})
                if res == RESULT_REPLACED and i.get("old_offline") is True:
                    events.append({"Rule ID": old, "设备类型代码": dev.get(old, "") or dev.get(new, ""), "类型": "CMS",
                                   "状态": "已下线（被替换）", "时间": t, "来源": source, "备注": f"被 {new} 替换"})
        _append(events)
        export_conflicts_csv()
        return len(items)
    except Exception as e:
        print(f"（冲突记录写入跳过：{e}）")
        return 0


def export_conflicts_csv() -> str:
    """每次冲突一行（取『新规则』那一侧的事件）。"""
    p = _path(CONFLICT_CSV)
    rows = [e for e in load_events() if e.get("类型") == "冲突" and e.get("角色") == "新规则"]
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=CONFLICT_FIELDS)
        w.writeheader()
        for e in rows:
            w.writerow({"时间": e.get("时间", ""), "设备类型代码": e.get("设备类型代码", ""),
                        "新Rule ID": e.get("Rule ID", ""), "被冲突Rule ID": e.get("被冲突Rule ID", ""),
                        "结果": e.get("结果", ""), "旧规则mac组": e.get("旧规则mac组", ""),
                        "旧规则状态": e.get("旧规则状态", ""), "来源": e.get("来源", "")})
    return p


def conflict_lines(s: dict | None) -> list[str]:
    """一个 Rule ID 的冲突记录，每条一行（供 query 显示）。"""
    out = []
    for e in (s or {}).get("冲突", []):
        if e.get("角色") == "新规则":
            mac = f"，旧规则 mac组={e['旧规则mac组']}" if e.get("旧规则mac组") else ""
            out.append(f"{e.get('时间', '')[:16]} 上线时与 {e.get('被冲突Rule ID') or '?'} 冲突 → {e.get('结果', '')}"
                       f"{mac}（旧规则：{e.get('旧规则状态', '')}）")
        else:
            out.append(f"{e.get('时间', '')[:16]} 被 {e.get('冲突Rule ID', '?')} 上线时冲突 → {e.get('结果', '')}")
    return out


def export_csv() -> str:
    state = build_state(load_events())
    p = _path(CSV_NAME)
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        w.writeheader()
        for rid in sorted(state, key=lambda x: int(x) if x.isdigit() else 0):
            s = state[rid]
            row = {"Rule ID": rid, "设备类型代码": s["设备类型代码"], "当前阶段": s["当前阶段"],
                   "CMS状态": s["CMS状态"], "CMS状态时间": s["CMS状态时间"], "CMS备注": s.get("CMS备注", "")}
            row.update({k: s["阶段"].get(k, "") for k in STAGES})
            w.writerow(row)
    return p


# ----------------------------------------------------------------------
# 灰度进度（进度条）与每次 update 的记录
# ----------------------------------------------------------------------
STAGE_DISPLAY = {"场测": "场测", "50": "OTA50", "200": "OTA200", "1K": "OTA1000", "5K": "OTA5000",
                 "20K": "OTA20000", "完全开放": "完全开放"}
RUNS_NAME = "update_runs.jsonl"
AGAIN_NOTE = "20K 再放一轮"


def times_20k(rid: str, s: dict | None, events: list[dict] | None = None) -> list[str]:
    """20K 每一轮的时间（'YYYY-MM-DD HH:MM:SS'，按轮次排）：第 1 轮 = 进入 20K 的阶段记录，之后每条
    『20K 再放一轮』CMS 备注一轮。本地没有第 1 轮记录（老批次 / CMS 回补）但有再一轮备注 → 第 1 轮记为 ''。
    没到过 20K 返回 []。"""
    events = load_events() if events is None else events
    again = sorted(str(e.get("时间", "")) for e in events
                   if str(e.get("Rule ID", "")) == rid and e.get("类型") == "CMS"
                   and str(e.get("备注", "")).startswith(AGAIN_NOTE))
    first = str(((s or {}).get("阶段") or {}).get("20K", "") or "")
    if not first and not again:
        return []
    return [first] + again


def rounds_20k(rid: str, s: dict | None, events: list[dict] | None = None) -> int:
    """20K 一共放了几轮：第一次到 20K 算 1，之后每条『20K 再放一轮』CMS 备注 +1；没到 20K 返回 0。"""
    return len(times_20k(rid, s, events))


def latest_20k(times: list[str]) -> str:
    """最近一轮 20K 的时间（没有返回 ''）。"""
    return max((t for t in times if t), default="")


def round_lines(times: list[str]) -> str:
    """'第1轮 无记录、第2轮 11-22 23:48、第3轮 11-24 14:31、第4轮 12-03 11:40'"""
    return "、".join(f"第{i}轮 {t[5:16] if t else '无记录'}" for i, t in enumerate(times, 1))


def cells_for(rid: str, s: dict | None, events: list[dict] | None = None) -> list[dict]:
    """某条规则的进度格（20K 那一格用最近一轮的日期，并带上每一轮的时间）。"""
    return progress_cells(s, times_20k=times_20k(rid, s, events))


def progress_cells(s: dict | None, rounds: int = 0, times_20k: list[str] | None = None) -> list[dict]:
    """进度条每一格：[{stage, label, state: done/current/todo, date('11/17' 或 ''), rounds, round_times}]。

    times_20k 给了：20K 一格的 date 用最近一轮的日期（几轮放开时以最新一次为准），rounds = 轮数，
    round_times = 每一轮的时间（第 1 轮没记录时为 ''）。"""
    if times_20k:
        rounds = len(times_20k)
    stages = (s or {}).get("阶段", {})
    cur = (s or {}).get("当前阶段", "")
    ci = STAGES.index(cur) if cur in STAGES else -1
    first = min((STAGES.index(k) for k in stages if k in STAGES), default=ci)
    out = []
    for i, k in enumerate(STAGES):
        t = str(stages.get(k, "") or "")
        if k == "20K" and times_20k and latest_20k(times_20k):
            t = latest_20k(times_20k)          # 放了几轮 20K：以最新一次为准
        date = f"{t[5:7]}/{t[8:10]}" if len(t) >= 10 else ""
        # 比最早一条记录还早的：走过了（早期批次没有记录，只是没日期；不往库里补记录）；
        # 夹在两条记录中间却没有记录的：跳过了（如 5K 直接完全开放，20K 没放过）。
        if k == cur:
            state = "current"
        elif k in stages or i < first:
            state = "done"
        elif i < ci:
            state = "skipped"
        else:
            state = "todo"
        if k == "20K" and times_20k and state == "todo":
            state = "done" if ci > i else "current"   # 只有再一轮备注、没有进入 20K 记录的老批次
        out.append({"stage": k, "label": STAGE_DISPLAY[k], "state": state, "date": date,
                    "rounds": rounds if k == "20K" else 0,
                    "round_times": list(times_20k or []) if k == "20K" else []})
    return out


def progress_line(s: dict | None, rounds: int = 0, times_20k: list[str] | None = None) -> str:
    """'场测 ✓11/05 → OTA50 ✓11/06 → … → OTA5000 ●11/17 → OTA20000 ○ → 完全开放 ○'；没有记录返回空串。"""
    if (not s or not s.get("阶段")) and not times_20k:
        return ""
    mark = {"done": "✓", "current": "●", "todo": "○", "skipped": "–"}
    parts = []
    for c in progress_cells(s, rounds, times_20k):
        x = f"{c['label']} {mark[c['state']]}{c['date']}"
        if c["rounds"] > 1:
            x += f"×{c['rounds']}"
        parts.append(x)
    return " → ".join(parts)


def progress_bar(s: dict | None) -> str:
    """'[■■■■■□□] 5K'；没有记录返回 '[□□□□□□□] -'。"""
    cur = (s or {}).get("当前阶段", "")
    n = STAGES.index(cur) + 1 if cur in STAGES else 0
    return f"[{'■' * n}{'□' * (len(STAGES) - n)}] {cur or '-'}"


def append_run(rec: dict) -> None:
    """记一次 update（时间、Rule ID、阶段变化、结果、邮件）。写失败只提示。"""
    try:
        with open(_path(RUNS_NAME), "a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    except OSError as e:
        print(f"（update 记录写入跳过：{e}）")


def load_runs() -> list[dict]:
    p = _path(RUNS_NAME)
    if not os.path.isfile(p):
        return []
    out = []
    for ln in open(p, encoding="utf-8"):
        ln = ln.strip()
        if ln:
            try:
                out.append(json.loads(ln))
            except ValueError:
                pass
    return out


def last_run_for(rid: str, runs: list[dict] | None = None) -> dict | None:
    runs = load_runs() if runs is None else runs
    hit = [r for r in runs if rid in r.get("ids", [])]
    return hit[-1] if hit else None


def timeline(s: dict | None) -> str:
    """'场测 2026-11-10 → 50 2026-11-12'；没有记录返回空串。"""
    if not s:
        return ""
    return " → ".join(f"{k} {s['阶段'][k][:10]}" for k in STAGES if k in s["阶段"])


def _selftest() -> int:
    import tempfile
    good = True

    def check(name, cond):
        nonlocal good
        print(f"  [{'PASS' if cond else 'FAIL'}] {name}")
        good = good and bool(cond)

    old = os.environ.get("OTA_DEPLOY_DB_DIR")
    os.environ["OTA_DEPLOY_DB_DIR"] = tempfile.mkdtemp(prefix="stage_selftest_")
    try:
        code = {"1": "DEV", "2": "DEV", "3": "DEV"}
        check("init → 场测", record_stage(["1", "2"], "init", "dass init", code, "2026-11-10 10:00:00", True) == ["1", "2"])
        check("重跑 init 不重复", record_stage(["1"], "init", "dass init", code, "2026-11-11 10:00:00", True) == [])
        check("ota50 前进", record_stage(["1"], "ota50", "update", code, "2026-11-12 10:00:00", True) == ["1"])
        check("不回退：已到 50 不再写场测", record_stage(["1"], "init", "x", code, quiet=True) == [])
        w = record_stage(["2", "3"], "ota1k", "update", code, "2026-11-13 10:00:00", True)
        check("跳档照写（含无记录的）", w == ["2", "3"])
        check("ota200 不回退（2 已在 1K）", record_stage(["2"], "ota200", "update", code, quiet=True) == [])
        st = build_state(load_events())
        check("当前阶段", st["1"]["当前阶段"] == "50" and st["2"]["当前阶段"] == "1K")
        check("同一阶段保留第一次时间", st["1"]["阶段"]["场测"] == "2026-11-10 10:00:00")
        record_cms(["1"], "已下线", "offline", code, "2026-11-14 10:00:00")
        st = build_state(load_events())
        check("下线只改 CMS 状态、不动阶段", st["1"]["CMS状态"] == "已下线" and st["1"]["当前阶段"] == "50")
        check("CMS 状态不变不重复写", record_cms(["1"], "已下线", "offline", code) == [])
        check("时间线", timeline(st["1"]) == "场测 2026-11-10 → 50 2026-11-12")
        rows = list(csv.DictReader(open(_path(CSV_NAME), encoding="utf-8-sig")))
        check("CSV 每个 Rule ID 一行带各阶段日期", len(rows) == 3 and rows[0]["50"].startswith("2026-11-12"))
        n = record_conflicts([
            {"new": "10", "old": "1", "result": RESULT_REPLACED, "mac": "测试DEV", "old_offline": True},
            {"new": "11", "old": "2", "result": RESULT_ABORTED, "mac": ""},
        ], "online", {"10": "DEV", "11": "DEV"}, "2026-11-15 10:00:00")
        st = build_state(load_events())
        check("冲突：两条都记录", n == 2)
        check("冲突：新规则记被冲突号和结果",
              st["10"]["冲突"][0]["被冲突Rule ID"] == "1" and st["10"]["冲突"][0]["结果"] == RESULT_REPLACED)
        check("冲突：被替换的旧规则记『被替换』并改 CMS 状态",
              st["1"]["冲突"][-1]["冲突Rule ID"] == "10" and st["1"]["CMS状态"] == "已下线（被替换）"
              and st["1"]["CMS备注"] == "被 10 替换" and st["1"]["当前阶段"] == "50")
        check("冲突：中止时旧规则 CMS 状态不变", st["2"]["CMS状态"] == "" and "未替换" in st["2"]["冲突"][-1]["结果"])
        crow = list(csv.DictReader(open(_path(CONFLICT_CSV), encoding="utf-8-sig")))
        check("冲突 CSV 每次冲突一行", len(crow) == 2 and crow[0]["被冲突Rule ID"] == "1"
              and crow[0]["旧规则状态"] == "已下线（被替换）")
        check("冲突：query 显示行", "与 1 冲突 → 已替换" in conflict_lines(st["10"])[0]
              and "被 10 上线时冲突" in conflict_lines(st["1"])[0])
    finally:
        if old is None:
            os.environ.pop("OTA_DEPLOY_DB_DIR", None)
        else:
            os.environ["OTA_DEPLOY_DB_DIR"] = old
    _s = {"阶段": {"20K": "2026-11-13 10:00:00", "完全开放": "2026-11-18 09:00:00"}, "当前阶段": "完全开放"}
    _c = progress_cells(_s)
    check("进度：当前之前的都算走过（没记录的不写日期）",
          [c["state"] for c in _c] == ["done"] * 6 + ["current"] and _c[5]["date"] == "11/13" and _c[0]["date"] == "")
    _k = progress_cells({"阶段": {"5K": "2026-11-16 10:00:00", "完全开放": "2026-11-18 10:30:00"}, "当前阶段": "完全开放"})
    check("进度：5K 直接完全开放 → 20K 显示跳过，更早的算走过",
          [c["state"] for c in _k] == ["done"] * 5 + ["skipped", "current"])
    check("进度条文字", progress_bar({"当前阶段": "5K"}) == "[■■■■■□□] 5K" and progress_bar(None) == "[□□□□□□□] -")
    _ev = [{"Rule ID": "9", "类型": "CMS", "备注": "20K 再放一轮（第2轮）：9 26255→46255", "时间": "2026-11-22 23:48:53"},
           {"Rule ID": "9", "类型": "CMS", "备注": "20K 再放一轮（第3轮）：9 46255→66255", "时间": "2026-11-24 14:31:19"},
           {"Rule ID": "8", "类型": "CMS", "备注": "20K 再放一轮：8 26255→46255", "时间": "2026-12-03 11:40:49"}]
    _s9 = {"阶段": {"5K": "2026-11-10 10:00:00", "20K": "2026-11-13 10:00:00"}, "当前阶段": "20K"}
    _t9 = times_20k("9", _s9, _ev)
    _c9 = next(c for c in cells_for("9", _s9, _ev) if c["stage"] == "20K")
    check("20K 多轮：每轮时间都在、进度格用最近一轮的日期",
          _t9 == ["2026-11-13 10:00:00", "2026-11-22 23:48:53", "2026-11-24 14:31:19"]
          and _c9["date"] == "11/24" and _c9["rounds"] == 3 and _c9["state"] == "current"
          and "OTA20000 ●11/24×3" in progress_line(_s9, times_20k=_t9))
    check("老批次只有再一轮备注 → 当前阶段 20K", build_state(_ev)["8"]["当前阶段"] == "20K")
    _t8 = times_20k("8", None, _ev)
    check("老批次没有进入 20K 记录：第 1 轮记『无记录』，进度格仍是 20K（最近一轮日期）",
          _t8 == ["", "2026-12-03 11:40:49"] and round_lines(_t8) == "第1轮 无记录、第2轮 12-03 11:40"
          and next(c for c in progress_cells(None, times_20k=_t8) if c["stage"] == "20K")["date"] == "12/03")
    check("没到 20K：没有轮次", times_20k("7", {"阶段": {"5K": "2026-11-10 10:00:00"}}, _ev) == [])
    check("进度行：20K 两轮", "OTA20000 ●11/13×2" in progress_line(
        {"阶段": {"5K": "2026-11-10 00:00:00", "20K": "2026-11-13 00:00:00"}, "当前阶段": "20K"}, 2))
    print("\n自测结果：", "全部通过 ✅" if good else "存在失败 ❌")
    return 0 if good else 1


if __name__ == "__main__":
    if "--selftest" in sys.argv[1:]:
        sys.exit(_selftest())
    if "--export" in sys.argv[1:]:
        print(export_csv())
        sys.exit(0)
    print(__doc__)
