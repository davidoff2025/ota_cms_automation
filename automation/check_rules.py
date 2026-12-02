"""deployota check：只读核对一批 Rule ID 的阶段 —— CMS『在线规则』 / DASS『安卓升级状态填报』 / 本地阶段记录。

  ./deployota check 65092-65105
  ./deployota check 65080~65091,65120

什么都不改。三处阶段对不上、DASS 有重复行、查不到时标 ✗，退出码 1；全部一致退出码 0。
CMS 是权威：DASS 和 CMS 不一致时，按 CMS 修 DASS（例如 deployota update <阶段> <ID> --no-cms）。
"""
from __future__ import annotations

import sys

from ._log import color, err

# 本地阶段键 → DASS 写法
from .stage_db import STAGE_DISPLAY


def cms_label(stage: str) -> str:
    """CMS 标准阶段名（stage_of_row 的结果）→ DASS 写法；认不出返回空串。"""
    from .cms_grey import CMS_NEXT
    key = (CMS_NEXT.get(stage) or ("", None))[0]
    return STAGE_DISPLAY.get(key, "")


def build_rows(ids: list[str], cms: dict, dass: dict, state: dict) -> list[dict]:
    """纯逻辑：合并三处结果。cms：read_stages；dass：read_fillin_stages；state：stage_db.build_state。"""
    out = []
    for rid in ids:
        c = cms.get(rid)
        c_lab = cms_label(c["stage"]) if c else ""
        c_txt = f"{c['阶段名称'] or '?'}/{c['累计检测数'] or '?'}" if c else "不在线 / 查不到"
        d_rows = dass.get(rid) or []
        d_txt = "、".join(f"{x['stage'] or '空'} {x['time'] or ''}".strip() for x in d_rows) or "查不到"
        loc = STAGE_DISPLAY.get((state.get(rid) or {}).get("当前阶段", ""), "")
        problems = []
        if not c:
            problems.append("CMS 不在线 / 查不到")
        if not d_rows:
            problems.append("DASS 查不到")
        elif len(d_rows) > 1:
            problems.append(f"DASS 有 {len(d_rows)} 行")
        elif c_lab and d_rows[0]["stage"] != c_lab and not (c_lab == "场测" and not d_rows[0]["stage"]):
            problems.append(f"DASS（{d_rows[0]['stage'] or '空'}）≠ CMS（{c_lab}）")
        if c_lab and loc and loc != c_lab:
            problems.append(f"本地记录（{loc}）≠ CMS（{c_lab}）")
        out.append({"rid": rid, "cms": c_txt, "dass": d_txt, "local": loc or "-", "problems": problems})
    return out


def format_rows(rows: list[dict]) -> list[str]:
    from .summary import _pad, _wcwidth
    head = ["Rule ID", "CMS 阶段/累计检测数", "DASS 当前阶段 时间", "本地记录", "结果"]
    cells = [[r["rid"], r["cms"], r["dass"], r["local"], "✅" if not r["problems"] else "❌ " + "；".join(r["problems"])]
             for r in rows]
    w = [max(_wcwidth(x[i]) for x in [head] + cells) for i in range(len(head))]
    fmt = lambda cs: "  " + "  ".join(_pad(c, w[i]) for i, c in enumerate(cs)).rstrip()
    lines = [fmt(head), "  " + "  ".join("─" * x for x in w)] + [fmt(c) for c in cells]
    bad = [r["rid"] for r in rows if r["problems"]]
    lines.append(f"  结论：{'全部一致 ✅' if not bad else f'{len(bad)} 条不一致 ❌：' + '、'.join(bad)}")
    if bad:
        lines.append("  CMS 是权威：DASS 不一致的，按 CMS 改 DASS（如 deployota update <阶段> <Rule ID> --no-cms，或在填报页手工改）。")
    return lines


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if not argv or argv[0] in ("-h", "--help"):
        print(__doc__)
        return 0 if argv else 2
    if "--selftest" in argv:
        return _selftest()
    from . import depdb
    from .dass_perf_query import parse_ruleid_args
    try:
        ids = list(dict.fromkeys(parse_ruleid_args(argv)))
    except ValueError as e:
        print(err(f"Rule ID 参数有误：{e}"), file=sys.stderr)
        return 2
    from .dass_update import resolve_rules
    from .active_offline import device_codes_for
    batches = depdb.load_all()
    resolved, problems = resolve_rules(ids, batches)
    records = [r for r, _ in resolved]
    code_of, _ = device_codes_for(ids, batches)
    for r in records:
        code_of.setdefault(r["ruleid"], r.get("方案号", ""))
    for rid, why in problems:
        print(color(f"  ⚠ {rid}：{why}（DASS 查不了）", "yellow"))
    print(color(f"check：{len(ids)} 个 Rule ID —— 只读核对 CMS / DASS / 本地记录", "bold"))
    from playwright.sync_api import sync_playwright
    try:
        with sync_playwright() as p:
            rows = read_and_compare(p, ids, records, code_of)
    except Exception as e:
        print(err(f"核对失败：{e}"), file=sys.stderr)
        return 1
    print(color("\n======== 阶段核对（CMS / DASS / 本地）========", "bold"))
    for ln in format_rows(rows):
        print(ln)
    return 1 if any(r["problems"] for r in rows) else 0


def read_and_compare(p, ids: list[str], records: list[dict], code_of: dict) -> list[dict]:
    """只读：读 CMS 在线规则 + DASS 填报页，和本地记录合并比对。出错抛异常。"""
    from . import config
    from .cms_grey import read_stages
    from .dass_fill import _report_frame, read_fillin_stages
    from .dass_login import login, navigate_to_fillin
    from .stage_db import build_state, load_events
    cms = read_stages(p, {r: c for r, c in code_of.items() if c})
    dass: dict = {}
    if records:
        b = p.chromium.launch(headless=not config.HEADED)
        page = b.new_context().new_page()
        try:
            login(page)
            navigate_to_fillin(page)
            page.wait_for_timeout(2500)
            fr = _report_frame(page, "fillin")
            if fr is None:
                raise RuntimeError("没打开 DASS 填报页")
            dass = read_fillin_stages(fr, page, records)
        finally:
            b.close()
    return build_rows(ids, cms, dass, build_state(load_events()))


# 最近一次 update 收尾核对的结果：{rid: [问题, ...]}（只含不一致的）；update_report 写进报告。
LAST_MISMATCH: dict = {}


def post_update_check(p, ids: list[str], records: list[dict], code_of: dict) -> bool:
    """update 收尾：CMS 和 DASS 的阶段必须一致（CMS 为准）。打印核对表、写操作总结；返回是否全部一致。"""
    from . import action_summary as A
    STEP = "CMS / DASS 阶段一致性"
    LAST_MISMATCH.clear()
    print(color("\n======== 收尾核对：CMS 和 DASS 阶段必须一致（重新读取，只读）========", "bold"))
    try:
        rows = read_and_compare(p, ids, records, code_of)
    except Exception as e:
        print(color(f"✗ 收尾核对没做成：{e}。请稍后运行 ./deployota check {' '.join(ids)}", "red"))
        A.step(STEP, A.FAIL, f"核对没做成：{e}；请运行 deployota check 确认")
        LAST_MISMATCH.update({rid: ["收尾核对没做成"] for rid in ids})
        return False
    for ln in format_rows(rows):
        print(ln)
    # 只看 CMS / DASS 两边（本地记录不一致只提醒，不算失败）
    bad = {r["rid"]: [x for x in r["problems"] if not x.startswith("本地记录")] for r in rows}
    bad = {k: v for k, v in bad.items() if v}
    LAST_MISMATCH.update(bad)
    if not bad:
        print(color(f"✅ {len(rows)} 个 Rule ID 在 CMS 和 DASS 的阶段一致。", "green"))
        A.step(STEP, A.OK, f"{len(rows)} 个都一致")
        return True
    print(color(f"✗ {len(bad)} 个 Rule ID 的 CMS 和 DASS 不一致，需要处理（以 CMS 为准改 DASS）：", "red"))
    A.step(STEP, A.FAIL, f"{len(bad)} 个不一致：" + "；".join(f"{k} {v[0]}" for k, v in list(bad.items())[:5]))
    return False


def _selftest() -> int:
    good = True

    def check(name, cond):
        nonlocal good
        print(f"  [{'PASS' if cond else 'FAIL'}] {name}")
        good = good and bool(cond)

    from .dass_fill import compare_saved
    cms = {"1": {"阶段名称": "200阶段", "累计检测数": "255", "stage": "200阶段"},
           "2": {"阶段名称": "全量", "累计检测数": "-1", "stage": "全量"},
           "3": {"阶段名称": "200阶段", "累计检测数": "255", "stage": "200阶段"}}
    dass = {"1": [{"stage": "OTA50", "time": "20261125"}], "2": [{"stage": "完全开放", "time": "20261130"}],
            "3": [{"stage": "OTA200", "time": "1"}, {"stage": "OTA50", "time": "2"}]}
    state = {"1": {"当前阶段": "200"}, "2": {"当前阶段": "完全开放"}, "3": {"当前阶段": "200"}}
    r = {x["rid"]: x for x in build_rows(["1", "2", "3", "4"], cms, dass, state)}
    check("DASS 被改回 OTA50、CMS 是 200 → 不一致", any("DASS（OTA50）≠ CMS（OTA200）" in p for p in r["1"]["problems"]))
    check("完全开放三处一致 → 通过", r["2"]["problems"] == [])
    check("DASS 重复行 → 标出", any("2 行" in p for p in r["3"]["problems"]))
    check("CMS 和 DASS 都查不到 → 标出", len(r["4"]["problems"]) == 2)
    check("表格结论", "3 条不一致" in format_rows(list(r.values()))[-2])
    bad = compare_saved({"1": ("OTA200", "20261130"), "2": ("完全开放", ""), "5": ("OTA200", "20261130")},
                        {"1": [{"stage": "OTA50", "time": "20261125"}], "2": [{"stage": "完全开放", "time": "20261126"}]})
    check("提交后回读：写入行比阶段 + 日期；本来就在的只比阶段；查不到也报",
          len(bad) == 2 and "实际 OTA50/20261125" in bad[0] and "查不到" in bad[1])
    # —— update 收尾核对：CMS 放到 5000、DASS 没跟上 → ✗，报告里标出 ——
    import contextlib
    import io
    from . import action_summary as A
    from . import cms_grey
    from . import update_report as U
    from . import check_rules as M   # 用 -m 运行时本文件是 __main__，报告引用的是 automation.check_rules
    g = vars(M)
    real = g["read_and_compare"]
    g["read_and_compare"] = lambda p, ids, recs, codes: build_rows(
        ids, {"7": {"阶段名称": "5000阶段", "累计检测数": "6255", "stage": "5000阶段"},
              "8": {"阶段名称": "5000阶段", "累计检测数": "6255", "stage": "5000阶段"}},
        {"7": [{"stage": "OTA5000", "time": "20261202"}], "8": [{"stage": "OTA1000", "time": "20261125"}]},
        {"7": {"当前阶段": "5K"}, "8": {"当前阶段": "5K"}})
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            A.start("update ota5k", ["7", "8"])
            ok = M.post_update_check(None, ["7", "8"], [], {})
            cms_grey.LAST_RUN.clear()
            cms_grey.LAST_RUN.update({"option": "ota5k", "done": ["7", "8"]})
            rep = U.collect("ota5k", ["7", "8"])
            A.finish()
        rows = {r["ruleid"]: r for r in rep["rows"]}
        check("收尾核对：一条 DASS 没跟上 → 不通过、只记那一条", ok is False and list(M.LAST_MISMATCH) == ["8"])
        check("报告：该条写『CMS/DASS 不一致』、状态部分失败；一致的那条正常",
              "CMS/DASS 不一致" in rows["8"]["result"] and not rows["8"]["ok"] and rows["7"]["ok"]
              and rep["status"] == "partial" and U.subject_for([rep]).startswith("【部分失败】"))
    finally:
        g["read_and_compare"] = real
        cms_grey.LAST_RUN.clear()
        M.LAST_MISMATCH.clear()
    print("\n自测结果：", "全部通过 ✅" if good else "存在失败 ❌")
    return 0 if good else 1


if __name__ == "__main__":
    sys.exit(main())
