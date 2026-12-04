"""DASS 自动填报：支持 init（插入并填报）与 update（匹配已存在行并更新字段）两种模式。

用法：
    cd ota_cms_automation
    ./.venv/bin/python -m automation.dass_fill [OPTION] "/路径/更新后的文件.xlsx"
    # OPTION 与 Excel 路径都是位置参数，顺序不限、均可省略。
    # 不传 Excel 则取 ota_v4 输出目录里最新的 .xlsx（见 OTA_V4_OUTPUTS）。

OPTION 取值（直接写关键字，不加 --update 前缀）：
    init    插入 N 行并逐格填入（默认，等同于不传 OPTION）。
    ota50 / ota200 / ota1k / ota5k / ota20k / ota-all
            数据行已存在，不插入行：用【查询驱动】的『粗筛批量匹配 + 精选回退』两阶段定位。
            报表默认只显示有限的一页（显示行数 limit 10），所以不扫描默认显示的行，而是把
            条件填进顶部红色过滤框（方案号/目标版本/设备扩展信息/当前阶段）、点绿色『查询』，
            以查询返回的行作为匹配来源。显示行数默认设 'limit 100'。
            Stage1（粗筛查询）按 方案号 + 目标版本 +（递进选项再加）当前阶段==上一阶段
            (PREV_STAGE) 查询，再用 ruleid 确认是否属于本批 Excel（在集合内才更新，不在则
            不动）；Stage1 不填设备扩展信息。Stage2（精选回退）对 Stage1 未命中的 ruleid，
            用 方案号+目标版本+设备扩展信息 三字段查询并按 ruleid 定位（恰好一行才更新；
            零行报警跳过；多行歧义跳过不猜）。ota50 无上一阶段，Stage1 不过滤『当前阶段』。
            命中行更新『当前阶段』『当前阶段时间』（以及 ota50 另写『是否展示』=1；ota-all
            等其它选项不触碰『是否展示』）。每次查询后会话锚会变，实现会在查询后重读表头布局。

确认过的机制（见探测过程）：
- 填报表在 URL 含 'entry_report' 的 iframe 内。
- 『插入行』是 <button class="x-emb-add">，点后弹 JS prompt『请输入插入行数』，
  自动应答 N —— 仅 init 路径注册此对话框处理，update 路径不插入行、不应答 prompt。
- 表头/数据是两张 table.x-table（均 32 列，按列对齐）。
- 单元格 id = '{列字母}{行号}-0-{会话锚}'：列字母标识列（方案号=D、国家=C…），
  行号从 1(表头) 递增（首条数据=2，插入的空行从 3 起），会话锚全表一致、每次会话会变。
  列字母与会话锚都在运行时从表头实时读出。
- 单元格需【双击】进入编辑态，再 fill + 回车。
- 提交按钮为 FineReport 控件：校验 button.fr-btn-text.x-emb-verify（Data validation）、
  提交 button.fr-btn-text.x-emb-submit（Submit）。
- 填完后先截图并暂停，等你在终端输入 approve 才会执行『验证 -> 提交』；
  输入其它内容则不提交。绝不在未经确认时自动提交。
"""
from __future__ import annotations

import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path

from playwright.sync_api import sync_playwright

from . import config
from ._log import ok, warn, err, color
from .dass_login import login, navigate_to_fillin, _shot
from .dass_data import read_updated_excel
# 注意：dass_perf 复用本模块的常量/查询件，于 main() 内延迟导入以避免模块级循环导入。

# --update 合法取值；init 为默认（插入并填报），其余为更新已存在行。
VALID_OPTIONS = ["init", "ota50", "ota200", "ota1k", "ota5k", "ota20k", "ota-all"]

# update 路径下，各选项写入『当前阶段』的阶段标签。
STAGE_LABELS = {
    "ota50": "OTA50",
    "ota200": "OTA200",
    "ota1k": "OTA1000",
    "ota5k": "OTA5000",
    "ota20k": "OTA20000",
    "ota-all": "完全开放",
    "ota5k-all": "完全开放",        # 内部键：5000 直接完全开放
    "ota20k-again": "OTA20000",     # 内部键：再放一轮 20K（DASS 阶段仍是 OTA20000，当前阶段时间改成这一轮的日期）
}

# 各递进选项在 DASS『当前阶段』里要找的上一阶段；ota50 无上一阶段，不参与此过滤。
PREV_STAGE = {
    "ota200": "OTA50",
    "ota1k": "OTA200",
    "ota5k": "OTA1000",
    "ota20k": "OTA5000",
    "ota-all": "OTA20000",
    "ota5k-all": "OTA5000",
    "ota20k-again": "OTA20000",
}

# 要填写的 DASS 列（其余列：OTA类型/所有人/是否展示/状态/各时间/灰度档位 一律留空）。
# 『升级类型』填 Excel 的『升级方式』文本（正常升级/强制升级）。
FILL_COLUMNS = [
    "大区域", "国家", "方案号", "升级类型", "featurecode", "机型",
    "设备扩展信息", "品牌", "ruleid", "源版本", "目标版本", "当前阶段时间",
]

# 若实际表头不叫某个标准名，用这里的候选名去表头里匹配（取第一个存在的）。
HEADER_ALIASES = {
    "升级类型": ["升级类型", "OTA类型", "升级方式"],
}

OTA_V4_OUTPUTS = str(Path.home() / "my_python_project" / "ota_v4" / "data" / "outputs")


def _strip_group_separators(s) -> str:
    """去掉千分位分组逗号（半角 ',' 与全角 '，'）。

    FineReport 的数字格式单元格会在【显示】文本里注入千分位逗号（如 '20,261,026'、
    'OTA,200'），而底层存储/我们键入的原值是无逗号的（见 probe-findings.md 的
    DISPLAY-ONLY 判定）。本函数只剥离分组逗号，不做其它改写（不转 int、不动空白），
    供回读校验与 ruleid 归一化共用。
    """
    return str(s or "").replace(",", "").replace("，", "")


def norm_ruleid(value) -> str:
    """归一化 ruleid 以便两边精确比较。

    DASS 页面把 ruleid 当数字展示，带千分位逗号（如 '65,197'），而 Excel 里是纯数字
    '65197'。直接字符串比较永远不相等，导致匹配全部落空。

    此外在【模糊查找】返回的结果里，ruleid 可能以逗号作为分隔符呈现（半角 '65,196'
    或全角 '65，196'），甚至夹带空白 / 全角空格 / 千分位点等。为了让两侧稳定对齐，
    这里把所有可能的分隔符（以及其它一切非数字字符）统统去掉，只保留数字后再比较，
    使 '65,197' / '65，197' / '65 197' 等都归一化为同一个键 '65197'。
    不转 int，避免前导零等语义丢失。
    """
    return re.sub(r"\D", "", str(value or ""))

# —— 查询(筛选) UI 选择器（来自只读探测 .agents/tasks/probe-findings.md）——
# 顶部红色标注的过滤框：把方案号/目标版本/设备扩展信息/当前阶段填进去，点绿色『查询』，
# 查询返回的行即为后续匹配/更新的数据来源（不再扫描默认显示的那十来行）。
FILTER_INPUTS = {
    "方案号": "input[name='PLANCODE']",
    "目标版本": "input[name='NEXTVERSION']",   # UI 标签显示为『标版本』
    "设备扩展信息": "input[name='DEVICEMSG']",
    "当前阶段": "input[name='CURRENTSTAGE']",
}
# 其余过滤框（清空用，避免上一次查询的残留条件干扰本次）。
FILTER_INPUTS_OTHERS = {
    "大区域": "input[name='REGION']",
    "国家": "input[name='COUNTRYCODE']",
    "机型": "input[name='DEVICECODE']",
    "源版本": "input[name='CURRENTVERSION']",
}
# 显示行数输入框：其内容被原样拼进数据集 SQL 的 LIMIT 子句，必须写完整片段
# 'limit N'（只写数字会报 SQL 语法错误）。见探测结论。
LIMIT_INPUT = "input[name='LIMIT']"
# 绿色『查询』按钮（FineReport 自由按钮 div id）。
QUERY_BUTTON = "#fr-btn-BTNSUBMIT"
# 默认显示行数（粗筛起始）设为 100；查询结果数 >= 此值视为可能被截断，升到 LIMIT_MAX 重查。
LIMIT_START = 100
LIMIT_MAX = 100


def set_display_limit(fr, page, n: int) -> bool:
    """设置『显示行数』过滤框为完整 SQL 片段 'limit N'（探测确认只写数字会报错）。"""
    loc = fr.locator(LIMIT_INPUT).first
    try:
        loc.scroll_into_view_if_needed(timeout=2000)
        loc.click()
        loc.fill("")
        loc.fill(f"limit {int(n)}")
        page.wait_for_timeout(150)
        print(f"  显示行数 已设为 'limit {int(n)}'")
        return True
    except Exception as e:
        print(color(f"  ✗ 设置显示行数失败（{LIMIT_INPUT}）：{e}", "red"))
        return False


def set_filter(fr, page, values: dict) -> None:
    """按 字段->值 填充顶部过滤框，并清空其它过滤框（避免残留条件干扰）。

    values 只含本次需要的字段（方案号/目标版本/设备扩展信息/当前阶段）；其余 FILTER_INPUTS
    与 FILTER_INPUTS_OTHERS 一律清空。值为空串的字段也会被清空。
    """
    def _set_one(sel: str, val: str) -> None:
        loc = fr.locator(sel).first
        try:
            loc.scroll_into_view_if_needed(timeout=2000)
            loc.click()
            loc.fill("")
            if val:
                loc.fill(str(val))
        except Exception as e:
            print(f"  ⚠ 过滤框 {sel} 设置失败：{e}")

    for field, sel in FILTER_INPUTS.items():
        _set_one(sel, values.get(field, ""))
    # 清空非本次使用的过滤框。
    for sel in FILTER_INPUTS_OTHERS.values():
        _set_one(sel, "")
    shown = {k: v for k, v in values.items() if v}
    print(f"  过滤条件：{shown}")


def click_query(fr, page) -> bool:
    """点击绿色『查询』按钮并等待网格重绘（显式等待表头重现，超时兜底 sleep）。

    探测确认：查询后网格 detach 重绘、会话锚会变；用 read_column_layout 轮询表头恢复。
    """
    loc = fr.locator(QUERY_BUTTON).first
    try:
        loc.scroll_into_view_if_needed(timeout=2000)
        loc.click()
    except Exception as e:
        print(f"  ✗ 点击『查询』失败（{QUERY_BUTTON}）：{e}")
        return False
    print("  ✓ 已点击『查询』，等待结果网格重绘 ...")
    waited, step, timeout_ms = 0, 800, 20000
    while waited < timeout_ms:
        page.wait_for_timeout(step)
        waited += step
        try:
            lay = read_column_layout(fr, debug=False)
            if lay.get("session") is not None and "方案号" in lay.get("letters", {}):
                page.wait_for_timeout(600)  # 略等数据行绘制完成
                return True
        except Exception:
            continue
    print(f"  ⚠ 等待 {timeout_ms}ms 后网格表头仍未就绪；已兜底继续。")
    return False


def read_query_results(fr) -> tuple[list[dict], dict, str]:
    """查询后重读表头布局并读取结果行。

    返回 (rows, letters, session)：rows 为 existing_row_info 读到的结果数据行；
    letters/session 来自查询后重读的 read_column_layout（探测确认查询后会话锚会变，
    必须重读，再用新的 letters/session 拼单元格 id）。
    """
    layout = read_column_layout(fr, debug=False)
    letters, session = layout["letters"], layout["session"]
    rows = existing_row_info(fr, letters) if letters.get("方案号") else []
    return rows, letters, session


def _run_query(fr, page, filters: dict) -> tuple[list[dict], dict, str]:
    """设 limit=LIMIT_START（默认 100）-> 填过滤框 -> 查询 -> 读结果；若未到上限且疑似被截断再升档重查。

    返回 (rows, letters, session)。截断警告在调用方按业务语义处理，这里只负责升档重查。
    """
    set_display_limit(fr, page, LIMIT_START)
    set_filter(fr, page, filters)
    click_query(fr, page)
    rows, letters, session = read_query_results(fr)
    print(f"  查询结果行数（limit {LIMIT_START}）：{len(rows)}")
    # 仅在起始 limit 小于上限时才升档重查；两者相等（默认 100）时已是上限，直接返回。
    if LIMIT_START < LIMIT_MAX and len(rows) >= LIMIT_START:
        print(f"  结果数 >= {LIMIT_START}，疑似被截断，升到 'limit {LIMIT_MAX}' 重查 ...")
        set_display_limit(fr, page, LIMIT_MAX)
        set_filter(fr, page, filters)
        click_query(fr, page)
        rows, letters, session = read_query_results(fr)
        print(f"  查询结果行数（limit {LIMIT_MAX}）：{len(rows)}")
    return rows, letters, session


def _report_frame(page, kind: str = ""):
    """取报表所在的 iframe。

    kind=""      ：旧行为——第一个 URL 含 entry_report 的 iframe（兜底 <td> 最多的 frame）。
    kind="fillin"：『安卓升级状态填报』页——有『显示行数』框 input[name='LIMIT'] 的 entry_report iframe。
    kind="perf"  ：『安卓升级展示报表』页——没有 LIMIT 框的 entry_report iframe。

    ★ 两张报表各开一个标签页、各占一个 entry_report iframe。先后打开过两张报表（例如闸门先看展示报表、
      再去填报页更新）时，旧行为会选中先打开的那个，导致在错误的报表上查询、填写。按页面特征区分可避免。
      找不到符合特征的 frame 时返回 None，由调用方报错，不猜。
    """
    entry = [fr for fr in page.frames if "entry_report" in (fr.url or "")]
    if kind in ("fillin", "perf"):
        def has_limit(fr):
            try:
                return fr.locator(LIMIT_INPUT).count() > 0
            except Exception:
                return False
        want = [fr for fr in entry if has_limit(fr) == (kind == "fillin")]
        # 同类多个时取最后打开的（标签页顺序 = frame 顺序）。
        return want[-1] if want else None
    if entry:
        return entry[0]
    best, best_n = None, -1
    for fr in page.frames:
        try:
            n = fr.locator("td").count()
            if n > best_n:
                best, best_n = fr, n
        except Exception:
            continue
    return best


def read_column_layout(fr, debug: bool = False) -> dict:
    """解析表头，返回 {col_letters: {列名: 列字母}, session: 会话锚}。

    FineReport 单元格 id 形如 '{列字母}{行号}-0-{会话锚}'，例如：
      记录id=A1-0-1431  国家=C1-0-1431  方案号=D1-0-1431  OTA类型=E1-0-1431
      机型=G1-0-1431   ruleid=L1-0-1431  目标版本=N1-0-1431 ...
    列字母标识列，行号从 1(表头) 递增，会话锚全表一致、每次会话会变。
    """
    known = ["记录id", "大区域", "国家", "方案号", "OTA类型", "升级类型", "升级方式",
             "featurecode", "机型", "设备扩展信息", "品牌", "所有人", "ruleid",
             "源版本", "目标版本", "当前阶段", "当前阶段时间", "是否展示"]
    result = fr.evaluate(
        """(known) => {
            const header_key = (s) => (s || '').replace(/\\s+/g, '').replace(/[（(][^（()）]*[）)]$/, '');
            const out = {letters: {}, session: null, dump: []};
            const xts = Array.from(document.querySelectorAll('table.x-table'));
            for (const t of xts) {
                for (let r = 0; r < Math.min(t.rows.length, 2); r++) {
                    for (const c of t.rows[r].cells) {
                        // 表头可能带换行和括号说明（如 是否展示(取值0、1)）：去掉空白和末尾括号说明再匹配。
                        const txt = header_key(c.innerText);
                        if (!txt || !known.includes(txt)) continue;
                        // id = <letters><rownum>-0-<session>
                        const m = (c.id||'').match(/^([A-Z]+)\\d+-\\d+-(.+)$/);
                        out.dump.push({txt, id: c.id||''});
                        if (m) {
                            if (!(txt in out.letters)) out.letters[txt] = m[1];
                            if (out.session === null) out.session = m[2];
                        }
                    }
                }
            }
            return out;
        }""",
        known,
    )
    if debug:
        print("  表头单元格转储（文字 / id）：")
        for d in result["dump"]:
            print(f"    {d['txt']!r:20} id={d['id']!r}")
    return {"letters": result["letters"], "session": result["session"]}


def header_key(text) -> str:
    """表头文字 → 用于匹配的列名（与 read_column_layout 里的 JS 同一规则）：去空白、去末尾括号说明。"""
    return re.sub(r"[（(][^（()）]*[）)]$", "", re.sub(r"\s+", "", str(text or "")))


def blank_row_numbers(fr, count: int) -> list[int]:
    """返回前 count 个空白插入行的行号 N（取『方案号』列为空的行，自顶向下）。"""
    rows = fr.evaluate(
        """() => {
            const xts = Array.from(document.querySelectorAll('table.x-table'));
            let headerTbl=null, colIndex=-1;
            for (const t of xts) {
                if (!t.rows.length) continue;
                const cells = Array.from(t.rows[0].cells);
                const ci = cells.findIndex(c => (c.innerText||'').trim()==='方案号');
                if (ci>=0){ headerTbl=t; colIndex=ci; break; }
            }
            let dataTbl=null, maxRows=-1;
            for (const t of xts){ if(t===headerTbl) continue;
                if(t.rows.length>maxRows){maxRows=t.rows.length; dataTbl=t;} }
            const res=[];
            if(dataTbl){ for(let r=0;r<dataTbl.rows.length;r++){
                const c=dataTbl.rows[r].cells[colIndex];
                const m=c? (c.id||'').match(/^D(\\d+)-/):null;
                res.push({n: m? parseInt(m[1]):null, text: c?(c.innerText||'').trim():'(x)'});
            }}
            return res;
        }"""
    )
    return [r["n"] for r in rows if r["text"] == "" and r["n"] is not None][:count]


# existing_row_info 读取每个数据行的这几列文本；Stage2 精准回退键是其中的子集
# （方案号+目标版本+设备扩展信息）。『当前阶段』另行附带（见 existing_row_info），不并入此表。
MATCH_COLUMNS = ["方案号", "设备扩展信息", "机型", "目标版本", "ruleid"]


def existing_row_info(fr, letters: dict) -> list[dict]:
    """返回每个已存在数据行的 {n, 方案号/设备扩展信息/机型/目标版本/ruleid/当前阶段: 文本}。

    类比 blank_row_numbers：从『方案号』列 id 解析行号 N，按各匹配列的列字母读取
    该行对应单元格 .trim() 后的 innerText。仅返回『方案号』列非空的真实数据行
    （排除空白插入行与表头行）。letters 由 read_column_layout 提供列字母映射。

    除 MATCH_COLUMNS 外，额外附带『当前阶段』文本（Stage1 递进选项需要用它过滤）；
    若表头没有『当前阶段』列字母，则该字段置空串（不丢弃行，是否终止由 run_update 决定）。
    """
    plan_letter = letters.get("方案号")
    if not plan_letter:
        return []
    # MATCH_COLUMNS 之外再读『当前阶段』；该列不并入 MATCH_COLUMNS（后者是 Stage2 精准键）。
    col_letters = {col: letters.get(col) for col in MATCH_COLUMNS}
    col_letters["当前阶段"] = letters.get("当前阶段")
    rows = fr.evaluate(
        """({planLetter, colLetters}) => {
            const xts = Array.from(document.querySelectorAll('table.x-table'));
            let headerTbl=null, colIndex=-1;
            for (const t of xts) {
                if (!t.rows.length) continue;
                const cells = Array.from(t.rows[0].cells);
                const ci = cells.findIndex(c => (c.innerText||'').trim()==='方案号');
                if (ci>=0){ headerTbl=t; colIndex=ci; break; }
            }
            let dataTbl=null, maxRows=-1;
            for (const t of xts){ if(t===headerTbl) continue;
                if(t.rows.length>maxRows){maxRows=t.rows.length; dataTbl=t;} }
            const res=[];
            if(dataTbl){ for(let r=0;r<dataTbl.rows.length;r++){
                const pc=dataTbl.rows[r].cells[colIndex];
                const m=pc? (pc.id||'').match(new RegExp('^'+planLetter+'(\\\\d+)-')):null;
                if(!m) continue;
                const n=parseInt(m[1]);
                const rec={n:n};
                for (const col in colLetters){
                    const letter=colLetters[col];
                    if(!letter){ rec[col]=''; continue; }  // 列字母缺失 -> 该字段置空，不丢弃行
                    let cell=null;
                    for(const c of dataTbl.rows[r].cells){
                        if((c.id||'').indexOf(letter+n+'-')===0){ cell=c; break; }
                    }
                    rec[col]=cell? (cell.innerText||'').trim() : '';
                }
                res.push(rec);
            }}
            return res;
        }""",
        {"planLetter": plan_letter, "colLetters": col_letters},
    )
    # 仅保留『方案号』非空的真实数据行。
    return [r for r in rows if r.get("方案号", "") != ""]


def _click_button_by_text(fr, page, keywords: list[str], label: str) -> bool:
    """点击文字包含 keywords 之一的可见按钮。成功返回 True。"""
    for kw in keywords:
        loc = fr.locator(
            "button, input[type=button], input[type=submit], .x-button, "
            "[class*='fr-btn'], [class*='x-emb']",
            has_text=kw,
        )
        for i in range(loc.count()):
            el = loc.nth(i)
            try:
                if el.is_visible():
                    el.scroll_into_view_if_needed(timeout=2000)
                    el.click()
                    print(f"  ✓ 已点击『{label}』按钮（匹配 {kw!r}）")
                    page.wait_for_timeout(1500)
                    return True
            except Exception:
                continue
    # input[type=submit] 的文字在 value 上，has_text 匹配不到，补一轮 value 匹配
    for kw in keywords:
        loc = fr.locator(f"input[type=submit][value*='{kw}'], input[type=button][value*='{kw}']")
        for i in range(loc.count()):
            el = loc.nth(i)
            try:
                if el.is_visible():
                    el.click()
                    print(f"  ✓ 已点击『{label}』按钮（value 匹配 {kw!r}）")
                    page.wait_for_timeout(1500)
                    return True
            except Exception:
                continue
    return False


def _click_exact_button(fr, page, selector: str, label: str) -> bool:
    """点击指定 class 的可见按钮（FineReport 控件）。成功返回 True。

    绝不回退到其它按钮；找不到/不可见时打印清晰信息并返回 False。
    """
    loc = fr.locator(selector)
    for i in range(loc.count()):
        el = loc.nth(i)
        try:
            if el.is_visible():
                el.scroll_into_view_if_needed(timeout=2000)
                el.click()
                print(f"  ✓ 已点击『{label}』")
                page.wait_for_timeout(1500)
                return True
        except Exception:
            continue
    print(color(f"  ✗ 未找到可见的『{label}』按钮（{selector}）。", "red"))
    return False


def approve_and_submit(fr, page) -> bool:
    """校验 -> 提交（精确 class 定位）。找不到提交按钮时安全返回 False，绝不盲目点击其它按钮。"""

    # 1) 数据校验（Data validation）—— 若按钮不存在/不可见，打印信息后继续尝试提交。
    _click_exact_button(fr, page, "button.fr-btn-text.x-emb-verify", "数据校验")

    # 2) 提交（Submit）—— 找不到则返回 False，绝不点击 Save/删除行等其它按钮。
    submitted = _click_exact_button(fr, page, "button.fr-btn-text.x-emb-submit", "提交")
    if not submitted:
        print(color("  ✗ 未找到『提交/Submit』按钮，未提交。请手动在页面提交。", "red"))
        return False
    _shot(page, "submitted")
    print(color("  ✅ 已提交。", "green"))
    return True


def fill_cell(fr, page, row_n: int, letter: str, session: str, value: str) -> bool:
    """双击 #{letter}{row_n}-0-{session} 进入编辑，填 value，回读校验。"""
    if value is None or str(value) == "":
        return True
    cell_id = f"{letter}{row_n}-0-{session}"
    cell = fr.locator(f"#{cell_id}")
    try:
        cell.scroll_into_view_if_needed(timeout=3000)
    except Exception:
        pass
    cb = cell.bounding_box()
    cell.dblclick()
    page.wait_for_timeout(250)
    ed = fr.locator("input.fr-texteditor, textarea.fr-texteditor")
    target = None
    for i in range(ed.count()):
        try:
            e = ed.nth(i)
            if not e.is_visible():
                continue
            eb = e.bounding_box()
            if cb and eb and abs(eb["y"] - cb["y"]) < 30 and abs(eb["x"] - cb["x"]) < 260:
                target = e
                break
        except Exception:
            continue
    if target is None:
        print(f"    ✗ {cell_id} 未出现对位编辑框")
        return False
    target.fill(str(value))
    page.keyboard.press("Enter")
    page.wait_for_timeout(120)
    try:
        got = fr.locator(f"#{cell_id}").inner_text().strip()
    except Exception:
        got = "?"
    # 数字格式单元格显示时会加千分位逗号（'20261110' 显示为 '20,261,110'），底层存的仍是无逗号的值
    # （见 probe-findings 的 DISPLAY-ONLY 结论），所以比较前两边都去掉分组逗号。
    ok = _strip_group_separators(got) == _strip_group_separators(str(value).strip())
    shown = "" if ok else f" -> 实际 {got!r}"
    if ok and got != str(value).strip():
        shown = f"（显示为 {got!r}，仅千分位格式）"
    print(f"    {'✓' if ok else '✗'} {cell_id} {value!r}" + shown)
    return ok


def format_init_detail(row_n: int, rec: dict, written: dict) -> str:
    """把一条 init 记录格式化成可检索的写入明细行（纯逻辑，供 run_init 打印与 selftest 断言）。

    含：行号、Rule ID、方案号、以及本行实际填入的各字段 `列名=值`（written 为实际被填的
    非空字段映射，含『当前阶段时间』等 init 写入字段）。
    """
    pairs = "  ".join(f"{col}={val!r}" for col, val in written.items())
    return (f"  [填报明细] 行号={row_n}  Rule ID={rec.get('ruleid', '')!r}  "
            f"方案号={rec.get('方案号', '')!r}  写入字段：{pairs}")


def format_update_detail(row_n: int, ruleid: str, scheme: str, tag: str, updates: dict) -> str:
    """把一行 update 写入格式化成可检索明细行（纯逻辑，供 _write_row 打印与 selftest 断言）。

    含：行号、Rule ID、方案号、来源阶段(Stage1/Stage2)、以及本次写入的 updates 各字段
    `列名=值`（『当前阶段』『当前阶段时间』，ota50 另含『是否展示=1』）。
    """
    pairs = "  ".join(f"{col}={val!r}" for col, val in updates.items())
    return (f"  [更新明细] 行号={row_n}  Rule ID={ruleid!r}  方案号={scheme!r}  "
            f"来源阶段={tag}  写入字段：{pairs}")


def run_init(fr, page, records) -> bool:
    """init 路径：点『插入行』-> 定位 N 个空行 -> 逐格填入。返回是否全部成功。

    行为与原脚本一致。插入行的点击与 prompt 应答在 main() 中完成（仅 init 注册对话框）。
    """
    n = len(records)
    print(f"点击『插入行』，自动应答行数 {n} ...")
    fr.locator("button.x-emb-add", has_text="插入行").first.click()
    page.wait_for_timeout(2500)

    layout = read_column_layout(fr, debug=True)
    letters, session = layout["letters"], layout["session"]
    print(f"会话锚：{session}")

    def resolve_letter(col):
        """把目标列解析到它的列字母；必要时用表头别名回退。"""
        for name in HEADER_ALIASES.get(col, [col]):
            if name in letters:
                return letters[name], name
        return None, None

    print("列字母映射：", {c: resolve_letter(c)[0] for c in FILL_COLUMNS})
    missing0 = [c for c in FILL_COLUMNS if resolve_letter(c)[0] is None]
    if session is None or "方案号" not in letters:
        print(color("✗ 未读到表头列布局，终止。", "red"))
        _shot(page, "fill_no_anchor")
        return False
    if missing0:
        print(color(f"⚠ 以下列在表头未找到，将跳过：{missing0}", "yellow"))

    rows_n = blank_row_numbers(fr, n)
    print(f"空白插入行（行号）：{rows_n}")
    if len(rows_n) < n:
        print(color(f"⚠ 只找到 {len(rows_n)} 个空行，少于 {n}；按可用的填。", "yellow"))

    ok_all = True
    for rec, row_n in zip(records, rows_n):
        print(f"\n填写行 {row_n}：")
        written: dict = {}  # 本行实际填入的非空字段（列名->值），供逐条明细打印
        for col in FILL_COLUMNS:
            letter, header_name = resolve_letter(col)
            if not letter:
                continue
            val = rec.get(col, "")
            if val == "":
                continue
            written[col] = val
            if not fill_cell(fr, page, row_n, letter, session, val):
                ok_all = False
        # C：逐条打印可检索的写入明细（行号 + Rule ID + 方案号 + 实际写入各字段值）。
        print(format_init_detail(row_n, rec, written))
    return ok_all


def _header_guard(letters: dict, option: str, phase: str) -> list[str]:
    """校验某阶段所需的列字母是否齐备；返回缺失列名列表（空列表=齐备）。

    phase='stage1' 需要 方案号/目标版本/ruleid（+递进选项的 当前阶段）与待写列；
    phase='stage2' 需要 方案号/目标版本/设备扩展信息/ruleid 与待写列。
    待写列：当前阶段/当前阶段时间（+ota50 的 是否展示）。两阶段都要能读 ruleid 做确认键。
    """
    if phase == "stage1":
        needed = ["方案号", "目标版本", "ruleid"]
        if option != "ota50":
            needed.append("当前阶段")
    else:  # stage2
        needed = ["方案号", "目标版本", "设备扩展信息", "ruleid"]
    write_cols = ["当前阶段", "当前阶段时间"]
    if option == "ota50":
        write_cols.append("是否展示")
    for c in write_cols:
        if c not in needed:
            needed.append(c)
    return [c for c in needed if c not in letters]


# update --date：写进『当前阶段时间』的日期（YYYYMMDD）；空 = 今天。只在修正 DASS（--no-cms）时用。
_STAGE_DATE = ""


def set_stage_date(day: str) -> None:
    global _STAGE_DATE
    _STAGE_DATE = day or ""


def stage_date() -> str:
    return _STAGE_DATE or datetime.now().strftime("%Y%m%d")


def stage_skip_reason(cur_stage, option: str) -> str:
    """DASS 这一行要不要跳过：已是目标阶段 → 'already'；已在目标之后 → 'later'（不降级）；要写 → ''。
    再放一轮 20K：已经是 OTA20000 也要写（当前阶段时间改成这一轮的日期，以最新一轮为准），只跳过已在之后的。"""
    stage_label = STAGE_LABELS[option]
    order = list(dict.fromkeys(STAGE_LABELS.values()))
    cur = str(cur_stage or "").replace(",", "").strip()
    if cur == stage_label and option != "ota20k-again":
        return "already"
    if cur in order and order.index(cur) > order.index(stage_label):
        return "later"
    return ""


def run_update(fr, page, records, option: str, on_blocked=None) -> dict:
    """update 路径：查询驱动的两阶段『粗筛批量匹配 + 精准回退』更新已存在行。返回统计字典。

    不插入行、不应答任何 prompt。本批次的权威标识是 Excel 所有记录的 ruleid 集合。
    报表默认只显示有限的一页（显示行数 limit 10），所以不再扫描默认显示的行，而是把条件
    填进顶部红色过滤框、点绿色『查询』，以查询返回的行作为匹配/更新来源。

    前置（约定：一个 Excel = 同一个方案号、同一个目标版本）：
      · 方案号集合（正常应为 1 个；若 >1 则分组逐个处理，并告警）；
      · 目标版本集合（正常 1 个），作为 Stage1 的目标版本过滤值；
      · Excel ruleid 集合，以及按 ruleid 的记录索引（Stage2 取其 设备扩展信息）。

    Stage1（粗筛查询 + ruleid 确认）：
      查询条件 = 方案号 + 目标版本 +（递进选项再加 当前阶段=PREV_STAGE[option]；ota50 留空）。
      不填设备扩展信息（它只用于 Stage2 精选）。查询返回行中，ruleid ∈ Excel 集合且未更新过
      -> 更新（Stage1 命中）；ruleid ∉ Excel 集合 -> 不动。

    Stage2（精选查询，仅针对 Stage1 未满足的 ruleid）：
      对每个未满足 ruleid，用其 Excel 记录的 方案号 + 目标版本 + 设备扩展信息 三字段查询
      （当前阶段留空，避免手工改过的阶段把行藏起来）。在结果中按 ruleid 定位：
      恰好一行 -> 更新（Stage2 命中）；零行 -> WARNING 跳过；多行 -> WARNING 歧义跳过不猜。

    命中行写入：当前阶段=STAGE_LABELS[option]，当前阶段时间=今日 YYYYMMDD；
    ota50 额外写 是否展示=1（ota-all 及其它选项不触碰 是否展示）。
    每个 Excel ruleid 至多更新一次（Stage1 已满足者不进入 Stage2）。
    列字母/会话锚在【每次查询后】重读（探测确认查询会改变会话锚），用对应查询的
    letters/session 去拼单元格 id 并 fill_cell（双击进入编辑态 + 回读校验，保持不变）。
    所有比较均为对单元格显示文本的精确相等（仅沿用 existing_row_info 的 .trim()）。
    """
    stats = {
        "stage1_updated": 0,
        "stage2_updated": 0,
        "skipped_no_match": 0,
        "skipped_ambiguous": 0,
        "candidates_skipped_not_in_excel": 0,
        "truncation_warnings": 0,
    }

    stage_label = STAGE_LABELS[option]
    stage_time = stage_date()
    if _STAGE_DATE:
        print(color(f"（--date：当前阶段时间写 {stage_time}，不是今天）", "yellow"))

    # —— 构建 Excel 侧集合与按 ruleid 的记录索引（整批构建一次，不逐行重算）——
    excel_targets = {rec.get("目标版本", "") for rec in records if rec.get("目标版本", "")}
    excel_scheme_nos = {rec.get("方案号", "") for rec in records if rec.get("方案号", "")}
    # ruleid 统一用 norm_ruleid 归一化（去千分位逗号）后作为键，
    # 以便与 DASS 页面展示的『65,197』正确对上。
    excel_by_ruleid: dict[str, dict] = {}
    for rec in records:
        rid = norm_ruleid(rec.get("ruleid", ""))
        if not rid:
            print(f"⚠ 跳过 ruleid 为空的 Excel 记录（无法作为可靠匹配键）：方案号={rec.get('方案号', '')!r}")
            continue
        if rid not in excel_by_ruleid:  # 去重：同一 ruleid 取首条记录
            excel_by_ruleid[rid] = rec
    excel_ruleids = set(excel_by_ruleid)

    if not excel_ruleids:
        print(color("✗ Excel 中没有可用的 ruleid（全为空或无数据），没有可靠匹配键，终止更新。", "red"))
        return stats
    if not excel_scheme_nos:
        print(color("✗ Excel 中没有可用的方案号，无法作为查询条件，终止更新。", "red"))
        return stats
    if not excel_targets:
        print(color("⚠ Excel 的『目标版本』集合为空，Stage1 粗筛将不带目标版本条件，"
                    "所有 ruleid 可能直接走 Stage2 精选。", "yellow"))

    # 约定一个 Excel 对应一个方案号；若不止一个，告警并对每个方案号分组各跑一轮 Stage1。
    if len(excel_scheme_nos) > 1:
        print(color(f"⚠ 本 Excel 出现多个方案号 {sorted(excel_scheme_nos)!r}（约定应只有一个），"
                    "将对每个方案号分别执行 Stage1 粗筛。", "yellow"))
    # 目标版本正常只有一个；若多个则把它们都作为 Stage1 过滤值（逐个方案号×目标版本查询）。
    if len(excel_targets) > 1:
        print(color(f"⚠ 本 Excel 出现多个目标版本 {sorted(excel_targets)!r}（约定应只有一个），"
                    "将对每个目标版本分别查询。", "yellow"))

    satisfied_ruleids: set[str] = set()
    stats.update({"not_processed": 0, "already_at_stage": 0, "skipped_later_stage": 0})
    # ★ DASS 填报页有未提交的编辑时，再点『查询』会弹 confirm『There are uncommitted data! Continue?』；
    #   不应答就被取消，网格不刷新，后面读到的还是上一次的结果（以前就是这样把剩下的规则全误判成
    #   『未找到』）。所以：一旦写过单元格，就不再发起新查询，剩下的规则记为『未处理』，提交后再跑一次。
    state = {"dirty": False, "blocked": False}
    stage_order = list(STAGE_LABELS.values())

    later_stage: set[str] = set()  # 已在目标阶段之后（跳过、不降级）的 ruleid —— 不算『到达本阶段』

    def _resolve_dirty() -> bool:
        """有未提交编辑时：若有 on_blocked 回调（交互模式），让你核对并提交本组，提交成功就能继续查询；
        否则停下（剩下的记为未处理）。没有未提交编辑直接 True。"""
        if not state["dirty"]:
            return True
        if not state["blocked"] and on_blocked is not None and on_blocked():
            state["dirty"] = False
            return True
        state["blocked"] = True
        return False

    def _guarded_query(filters: dict):
        """有未提交编辑且没能提交时拒绝查询（返回 None）；否则正常查询。"""
        if not _resolve_dirty():
            return None
        return _run_query(fr, page, filters)

    def _stage_skip_reason(row: dict) -> str:
        return stage_skip_reason(row.get("当前阶段", ""), option)

    def _write_row(row_n: int, letters: dict, session: str, tag: str, ruleid: str) -> bool:
        """对一行写入本次更新字段；全部 fill_cell 成功才算更新成功。

        letters/session 必须来自【定位到该行的那次查询】重读的表头布局。
        """
        updates = {"当前阶段": stage_label, "当前阶段时间": stage_time}
        if option == "ota50":
            updates["是否展示"] = "1"
        state["dirty"] = True  # 一旦动过单元格，网格就有未提交数据
        print(f"\n更新行 {row_n}（{tag}，ruleid={ruleid!r}）：")
        ok_row = True
        for col, val in updates.items():
            if not fill_cell(fr, page, row_n, letters[col], session, val):
                ok_row = False
        # C：逐条打印可检索的更新明细（行号 + Rule ID + 方案号 + 来源阶段 + 写入字段值）。
        scheme = excel_by_ruleid.get(ruleid, {}).get("方案号", "")
        print(format_update_detail(row_n, ruleid, scheme, tag, updates))
        if ok_row:
            stats.setdefault("written", []).append(ruleid)
        return ok_row

    # ———— Stage1：按 方案号×目标版本（+上一阶段）粗筛查询 ————
    # 目标版本为空时用单元素空串，表示 Stage1 不带目标版本条件（见上文告警）。
    target_values = sorted(excel_targets) if excel_targets else [""]
    for scheme in sorted(excel_scheme_nos):
        for target in target_values:
            print(f"\n====== Stage1 粗筛查询：方案号={scheme!r} 目标版本={target!r} ======")
            filters = {"方案号": scheme, "目标版本": target}
            if option != "ota50":
                filters["当前阶段"] = PREV_STAGE[option]  # 递进选项按上一阶段过滤
            got = _guarded_query(filters)
            if got is None:
                print(color("  ⚠ 已有未提交的编辑，不能再查询（会丢编辑），本组留到提交后再处理。", "yellow"))
                continue
            rows, letters, session = got

            if session is None or "方案号" not in letters:
                print(color("✗ 查询后未读到表头列布局，跳过此次 Stage1 查询。", "red"))
                _shot(page, "update_no_anchor")
                continue
            missing = _header_guard(letters, option, "stage1")
            if missing:
                print(color(f"✗ 表头缺少 Stage1 所需列 {missing}，无法安全匹配，终止更新。", "red"))
                return stats
            if len(rows) >= LIMIT_MAX:
                print(color(f"⚠ 查询结果达到上限 {LIMIT_MAX}，结果可能被截断；按当前显示的行继续处理。", "yellow"))
                stats["truncation_warnings"] += 1

            for row in rows:
                rid = norm_ruleid(row.get("ruleid", ""))  # 归一化 DASS 侧『65,197』
                if rid in satisfied_ruleids:
                    print(f"  · 结果行 {row['n']} 的 ruleid={rid!r} 已更新过，跳过。")
                    continue
                if rid in excel_ruleids:
                    why = _stage_skip_reason(row)
                    if why:  # ota50 的 Stage1 不带阶段条件，可能查出已到/已过目标阶段的行
                        satisfied_ruleids.add(rid)
                        if why == "already":
                            stats["already_at_stage"] += 1
                        else:
                            stats["skipped_later_stage"] += 1
                            later_stage.add(rid)
                        print(f"  · ruleid={rid!r} 当前阶段={row.get('当前阶段', '')!r}，"
                              + ("已是目标阶段，跳过。" if why == "already" else "已在目标阶段之后，跳过（不降级）。"))
                    elif _write_row(row["n"], letters, session, "Stage1", rid):
                        stats["stage1_updated"] += 1
                        satisfied_ruleids.add(rid)
                else:
                    stats["candidates_skipped_not_in_excel"] += 1
                    print(f"  · 结果行 {row['n']} 的 ruleid={rid!r} 不在 Excel 集合，跳过不动。")

    # ———— Stage2：对 Stage1 未命中的 ruleid 逐个精选查询 ————
    for rid in sorted(excel_ruleids - satisfied_ruleids):
        if rid in satisfied_ruleids:  # 已在前面某次精选查询里作为同组规则处理过
            continue
        if state["blocked"] or not _resolve_dirty():
            stats["not_processed"] += 1
            continue
        rec = excel_by_ruleid[rid]
        k_scheme = rec.get("方案号", "")
        k_target = rec.get("目标版本", "")
        k_ext = rec.get("设备扩展信息", "")
        print(f"\n====== Stage2 精选查询：ruleid={rid!r} 方案号={k_scheme!r} "
              f"目标版本={k_target!r} 设备扩展信息={k_ext!r} ======")
        # 精选三字段查询；当前阶段留空（手工改过的阶段不应把行藏起来）。
        rows, letters, session = _guarded_query(
            {"方案号": k_scheme, "目标版本": k_target, "设备扩展信息": k_ext},
        )
        if session is None or "方案号" not in letters:
            print(color(f"✗ 查询后未读到表头列布局，Rule ID={rid!r} 跳过。", "red"))
            stats["skipped_no_match"] += 1
            continue
        missing = _header_guard(letters, option, "stage2")
        if missing:
            print(color(f"✗ 表头缺少 Stage2 所需列 {missing}，无法安全匹配，终止更新。", "red"))
            return stats
        if len(rows) >= LIMIT_MAX:
            print(color(f"⚠ 查询结果达到上限 {LIMIT_MAX}，结果可能被截断；按当前显示的行继续处理。", "yellow"))
            stats["truncation_warnings"] += 1

        matches = [r for r in rows if norm_ruleid(r.get("ruleid", "")) == rid]
        # 同一次精选查询常常把同设备扩展信息的其它目标规则也查出来：一起处理，省掉后面的查询。
        siblings = [r for r in rows
                    if norm_ruleid(r.get("ruleid", "")) in excel_ruleids
                    and norm_ruleid(r.get("ruleid", "")) not in satisfied_ruleids
                    and norm_ruleid(r.get("ruleid", "")) != rid]
        for sib in siblings:
            srid = norm_ruleid(sib.get("ruleid", ""))
            why = _stage_skip_reason(sib)
            if why:
                satisfied_ruleids.add(srid)
                key = "already_at_stage" if why == "already" else "skipped_later_stage"
                stats[key] += 1
                if why != "already":
                    later_stage.add(srid)
                print(f"  · ruleid={srid!r} 当前阶段={sib.get('当前阶段', '')!r}，"
                      + ("已是目标阶段，跳过。" if why == "already" else "已在目标阶段之后，跳过（不降级）。"))
            elif _write_row(sib["n"], letters, session, "Stage2", srid):
                stats["stage2_updated"] += 1
                satisfied_ruleids.add(srid)
        if len(matches) == 1 and _stage_skip_reason(matches[0]):
            why = _stage_skip_reason(matches[0])
            satisfied_ruleids.add(rid)
            stats["already_at_stage" if why == "already" else "skipped_later_stage"] += 1
            if why != "already":
                later_stage.add(rid)
            print(f"  · ruleid={rid!r} 当前阶段={matches[0].get('当前阶段', '')!r}，"
                  + ("已是目标阶段，跳过。" if why == "already" else "已在目标阶段之后，跳过（不降级）。"))
        elif len(matches) == 1:
            if _write_row(matches[0]["n"], letters, session, "Stage2", rid):
                stats["stage2_updated"] += 1
                satisfied_ruleids.add(rid)
        elif len(matches) == 0:
            print(color(f"⚠ Rule ID={rid!r} 精选查询结果中未找到该 ruleid，跳过。"
                        f"方案号={k_scheme!r} 目标版本={k_target!r} 设备扩展信息={k_ext!r}", "yellow"))
            stats["skipped_no_match"] += 1
        else:
            print(color(f"⚠ Rule ID={rid!r} 精选查询命中多行（歧义 {len(matches)} 行），跳过不猜。"
                        f"方案号={k_scheme!r} 目标版本={k_target!r} 设备扩展信息={k_ext!r}", "yellow"))
            stats["skipped_ambiguous"] += 1

    # 到达本阶段的 ruleid（写入成功 + 本来就是目标阶段），供阶段记录用；不含『已在之后』的。
    stats["reached"] = sorted(satisfied_ruleids - later_stage, key=lambda x: int(x) if x.isdigit() else 0)
    if state["blocked"]:
        print(color(f"\n⚠ 还有 {stats['not_processed']} 个 Rule ID 未处理：DASS 有未提交的编辑时不能再查询"
                    "（否则会丢掉已写入的内容）。请先核对并提交本批，再运行同一条命令处理剩下的"
                    "（已是目标阶段的会自动跳过）。", "yellow"))
    print("\n======== 更新汇总 ========")
    print(f"  Stage-1 批量更新：{stats['stage1_updated']}")
    print(f"  Stage-2 精选回退更新：{stats['stage2_updated']}")
    print(f"  未匹配跳过：{stats['skipped_no_match']}")
    print(f"  歧义跳过：{stats['skipped_ambiguous']}")
    print(f"  候选但不在 Excel（未动）：{stats['candidates_skipped_not_in_excel']}")
    if stats.get("already_at_stage"):
        print(f"  已是目标阶段（跳过）：{stats['already_at_stage']}")
    if stats.get("skipped_later_stage"):
        print(color(f"  已在目标阶段之后（跳过，不降级）：{stats['skipped_later_stage']}", "yellow"))
    if stats.get("not_processed"):
        print(color(f"  未处理（需先提交本批）：{stats['not_processed']}", "yellow"))
    if stats["truncation_warnings"]:
        print(color(f"  ⚠ 结果可能被截断的查询次数：{stats['truncation_warnings']}（已按显示行处理）", "yellow"))
    return stats


def read_fillin_stages(fr, page, records) -> dict:
    """只读：按 方案号 + 目标版本（不带阶段）查填报页，返回 {norm_ruleid: [{"stage","time"}, ...]}。
    同一 ruleid 出现多行时列表里有多条（重复行本身就是问题）。没查到的 ruleid 不在结果里。"""
    out = _read_fillin_once(fr, page, records)
    # 网格偶尔没刷新完就被读走 → 漏行。查不到的逐条按设备扩展信息再查，最多两次，避免误报『查不到』。
    for _ in range(2):
        miss = [r for r in records if norm_ruleid(r.get("ruleid", "")) and norm_ruleid(r.get("ruleid", "")) not in out]
        if not miss:
            break
        page.wait_for_timeout(1500)
        for rec in miss:
            rid = norm_ruleid(rec.get("ruleid", ""))
            rows, letters, session = _run_query(fr, page, {"方案号": rec.get("方案号", ""), "目标版本": rec.get("目标版本", ""),
                                                           "设备扩展信息": rec.get("设备扩展信息", "")})
            page.wait_for_timeout(500)
            for x in rows:
                if norm_ruleid(x.get("ruleid", "")) == rid:
                    out.setdefault(rid, []).append({"stage": str(x.get("当前阶段", "") or "").replace(",", "").strip(),
                                                    "time": _cell_text(fr, letters, session, x["n"], "当前阶段时间")})
    return out


def _read_fillin_once(fr, page, records) -> dict:
    want: dict[tuple, set] = {}
    for rec in records:
        rid = norm_ruleid(rec.get("ruleid", ""))
        if rid:
            want.setdefault((rec.get("方案号", ""), rec.get("目标版本", "")), set()).add(rid)
    out: dict[str, list] = {}
    for (scheme, target), rids in sorted(want.items()):
        rows, letters, session = _run_query(fr, page, {"方案号": scheme, "目标版本": target})
        if len(rows) >= LIMIT_MAX and len(rids) > 1:
            # 结果被截断时，逐条按设备扩展信息再查，避免漏行
            rows = []
            for rec in records:
                rid = norm_ruleid(rec.get("ruleid", ""))
                if rid in rids:
                    r2, letters, session = _run_query(fr, page, {"方案号": scheme, "目标版本": target,
                                                                 "设备扩展信息": rec.get("设备扩展信息", "")})
                    for x in r2:
                        if norm_ruleid(x.get("ruleid", "")) == rid:
                            x["_time"] = _cell_text(fr, letters, session, x["n"], "当前阶段时间")
                            out.setdefault(rid, []).append({"stage": str(x.get("当前阶段", "")).replace(",", ""),
                                                            "time": x["_time"]})
            continue
        for x in rows:
            rid = norm_ruleid(x.get("ruleid", ""))
            if rid in rids:
                out.setdefault(rid, []).append({
                    "stage": str(x.get("当前阶段", "") or "").replace(",", "").strip(),
                    "time": _cell_text(fr, letters, session, x["n"], "当前阶段时间")})
    return out


def _cell_text(fr, letters: dict, session, n, col: str) -> str:
    if not letters.get(col) or session is None:
        return ""
    try:
        return _strip_group_separators(fr.locator(f"#{letters[col]}{n}-0-{session}").inner_text().strip())
    except Exception:
        return ""


def compare_saved(expect: dict, got: dict) -> list[str]:
    """expect：{rid: (阶段, 时间)}；got：read_fillin_stages 的结果。返回不一致说明（空 = 全部对）。"""
    bad = []
    for rid, (stage, day) in sorted(expect.items(), key=lambda x: int(x[0]) if x[0].isdigit() else 0):
        rows = got.get(rid) or []
        if not rows:
            bad.append(f"{rid}：填报页查不到")
        elif len(rows) > 1:
            bad.append(f"{rid}：填报页有 {len(rows)} 行（" + "、".join(f"{r['stage']}/{r['time']}" for r in rows) + "）")
        elif rows[0]["stage"] != stage or (day and rows[0]["time"] != day):
            bad.append(f"{rid}：应为 {stage}/{day}，实际 {rows[0]['stage'] or '空'}/{rows[0]['time'] or '空'}")
    return bad


def _verify_saved(page, records, stats: dict, option: str) -> None:
    """提交后回读：写入的行要是新阶段 + 今天；本来就在目标阶段的只核对阶段。结果写进操作总结。"""
    from . import action_summary as A
    print(color("\n—— 提交后回读核对（重新打开填报页，只读）——", "bold"))
    page.wait_for_timeout(2000)
    day = stage_date()
    label = STAGE_LABELS[option]
    written = set(stats.get("written", []))
    bad = verify_after_submit(page, records, [r for r in stats["reached"] if r in written], label, day)
    rest = [r for r in stats["reached"] if r not in written]
    if rest:
        bad += verify_after_submit(page, records, rest, label, "")
    if not bad:
        print(color(f"✓ 回读确认：{len(stats['reached'])} 个 Rule ID 在 DASS 填报页都是 {label}。", "green"))
        A.step("DASS 回读核对", A.OK, f"{len(stats['reached'])} 个都是 {label}")
        return
    print(color(f"✗ 回读发现 {len(bad)} 处和刚提交的不一致（DASS 没保存住，或被别人改了）：", "red"))
    for b in bad:
        print(color(f"    · {b}", "red"))
    print(color("  请到 DASS『安卓升级状态填报』核对；可用 deployota check <Rule ID> 再查。", "red"))
    A.step("DASS 回读核对", A.FAIL, f"{len(bad)} 处不一致：" + "；".join(bad[:5]))


def verify_after_submit(page, records, reached: list[str], stage_label: str, day: str) -> list[str]:
    """提交后重新打开填报页，回读 reached 这些规则的阶段和时间。返回不一致说明；读不了返回 ['回读失败：…']。"""
    try:
        navigate_to_fillin(page)
        page.wait_for_timeout(2500)
        fr = _report_frame(page, "fillin")
        if fr is None:
            return ["回读失败：没打开填报页"]
        recs = [r for r in records if norm_ruleid(r.get("ruleid", "")) in set(reached)]
        return compare_saved({rid: (stage_label, day) for rid in reached}, read_fillin_stages(fr, page, recs))
    except Exception as e:
        return [f"回读失败：{e}"]


def _parse_cli(argv: list[str]) -> tuple[str, str | None]:
    """解析位置参数：可给『选项关键字』和/或『Excel 路径』，顺序不限。

    用法：
        python -m automation.dass_fill [OPTION] [EXCEL]
    OPTION 取值见 VALID_OPTIONS（init/ota50/ota200/ota1k/ota5k/ota20k/ota-all），
    不给则默认 init。EXCEL 不给则取 OTA_V4_OUTPUTS 下最新的 .xlsx。
    不再使用 --update 前缀，直接写关键字即可，例如：
        ./run_dass.sh ota50 "/路径/文件.xlsx"
    返回 (option, excel_path_or_None)。非法/多余参数直接报错退出。
    """
    option = "init"
    excel: str | None = None
    for arg in argv:
        if arg in ("-h", "--help"):
            print(
                "deployota dass init [EXCEL] —— DASS『安卓升级状态填报』插入新行（场测）\n\n"
                "  ./deployota dass init              用 prep 最近生成的 Excel（需已有 Rule ID 列）\n"
                "  ./deployota dass init 路径.xlsx    指定 Excel\n\n"
                "  插入 N 行并逐格填写 → 你在浏览器核对 → 终端输入 approve 才提交。\n"
                "  --auto-approve：全部填写成功时自动提交，不再等 approve（有行没成功仍要你确认）。\n"
                "  --only 65394-65399,65401：只填这些 Rule ID（如 publish 有冲突未上线时补做 DASS）；\n"
                "                其余行不填，汇总邮件里标『冲突未上线』。\n"
                "  --mail-to \"王敏 <wangmin3@hisense.com>; …\"：最后汇总邮件的收件人（不给就弹出输入框）；\n"
                "                固定抄送 数据统计报告 <sys.datareports@hisense.com>，密送 devinw@hisense.com。\n"
                "  填写完成后记录阶段『场测』，并把本批写入部署库。publish 第 4 步就是它。\n\n"
                "放量（ota50 起）请用 ./deployota update <ota50|ota200|ota1k|ota5k|ota20k|ota-all> <Rule ID>。\n"
                "（旧用法 dass <otaXX> <Excel> 仍可用，但不经过 CMS 灰度，不推荐。）\n"
                "退出码：0 成功；1 出错；2 成功率闸门未通过；3 有行没填成功。"
            )
            raise SystemExit(0)
        if arg in ("--strict", "--auto-approve"):
            continue  # 在 main 里读：--strict 关闭『闸门未通过时人工批复』；--auto-approve 跳过提交前确认
        if arg in VALID_OPTIONS:
            option = arg
        elif arg.startswith("-"):
            print(f"✗ 未知参数：{arg!r}。用法：[OPTION] [EXCEL]，OPTION 取值 {VALID_OPTIONS}。")
            raise SystemExit(2)
        elif excel is None:
            excel = arg
        else:
            print(f"✗ 多余参数：{arg!r}。只接受一个 Excel 路径。")
            raise SystemExit(2)
    return option, excel


FIRST_DEPLOY_STAGE = "场测 · OTA 部署已在 CMS 上线"
MAIL_DEFER_ENV = "OTA_MAIL_DEFER"   # publish 设为 1：dass init 子进程不发邮件，由 publish 最后统一发
ONLY_RULEIDS_ENV = "OTA_DASS_ONLY_RULEIDS"   # publish 有冲突未上线时：只填这些 Rule ID（逗号分隔）


def filter_records(records: list[dict], only: str) -> tuple[list[dict], list[str]]:
    """只保留 Rule ID 在 only（逗号分隔）里的行。返回 (保留的行, 被去掉的 Rule ID)。only 为空 = 不过滤。"""
    want = {norm_ruleid(x) for x in str(only or "").split(",") if norm_ruleid(x)}
    if not want:
        return records, []
    keep = [r for r in records if norm_ruleid(r.get("ruleid", "")) in want]
    dropped = [norm_ruleid(r.get("ruleid", "")) for r in records if norm_ruleid(r.get("ruleid", "")) not in want]
    return keep, dropped


_NOT_FILLED: dict[str, str] = {}   # {没填的 Rule ID: 冲突的旧 Rule ID}，给最后的汇总邮件标『冲突未上线』


def _old_conflict_ids(ids: list[str]) -> dict[str, str]:
    """从冲突记录（rule_conflicts.csv）查每个新 Rule ID 冲突的旧 Rule ID；查不到留空。"""
    out = {i: "" for i in ids}
    try:
        import csv
        from .stage_db import CONFLICT_CSV, _path
        for row in csv.DictReader(open(_path(CONFLICT_CSV), encoding="utf-8-sig")):
            n = norm_ruleid(row.get("新Rule ID", ""))
            if n in out:
                out[n] = norm_ruleid(row.get("被冲突Rule ID", ""))
    except Exception:
        pass
    return out


def pop_only(argv: list[str]) -> list[str]:
    """--only 65394-65399,65401（单个 / 区间 / 逗号）→ 放进 ONLY_RULEIDS_ENV；返回去掉它之后的 argv。"""
    out, i = [], 0
    while i < len(argv):
        a = argv[i]
        val = None
        if a == "--only" and i + 1 < len(argv):
            val, i = argv[i + 1], i + 2
        elif a.startswith("--only="):
            val, i = a.split("=", 1)[1], i + 1
        else:
            out.append(a)
            i += 1
            continue
        from .dass_perf_query import parse_ruleid_args
        os.environ[ONLY_RULEIDS_ENV] = ",".join(parse_ruleid_args([val]))
    return out


def _mail_summary(excel: str, originator: str, submitted: bool = False, fill_ok: bool = True,
                  conflicts: list[dict] | None = None) -> None:
    """部署最后一步（dass init 提交之后）：生成 HTML 部署汇总，存到 Excel 旁边（<Excel 名>.summary.html），
    问收件人（--mail-to 或终端粘贴 Outlook 收件人串），发给这些人，并固定抄送发件人 + devinw@hisense.com。
    任何一步失败只提示，不影响部署结果。"""
    from . import action_summary as A
    # 第一次场测部署：邮件只说 OTA 已在 CMS 上线，不写 DASS 状态（DASS 结果看终端的操作总结）。
    stage = FIRST_DEPLOY_STAGE
    try:
        from .summary import build_summary_html
        cf = {r["ruleid"]: r.get("conflict_ruleid", "") for r in (conflicts or [])}
        if cf:
            stage = "场测 · OTA 部署已在 CMS 上线（部分冲突未上线）"
        subject, html, text = build_summary_html(excel, originator=originator, stage=stage, conflicts=cf)
        path = os.path.splitext(os.path.abspath(excel))[0] + ".summary.html"
        Path(path).write_text(html, encoding="utf-8")
        print(color(f"✓ HTML 部署汇总已保存：{path}", "green"))
    except Exception as e:
        print(color(f"⚠ HTML 部署汇总生成失败：{e}", "yellow"))
        A.step("汇总邮件", A.WARN, f"HTML 生成失败：{e}")
        return
    from .mailer import SkipMail, ask_recipients, plan_recipients, send_html
    try:
        to, cc, bcc = plan_recipients(ask_recipients())
    except SkipMail:
        print(color(f"· 汇总邮件：你选择不发送（HTML 已存：{path}）", "dim"))
        A.step("汇总邮件", A.SKIP, f"你选择不发送（HTML 已存：{path}）")
        return
    sent, why = send_html(subject, html, text, to=to, cc=cc, bcc=bcc)
    print(color(("✓ 汇总邮件" if sent else "⚠ 汇总邮件") + f"：{why}", "green" if sent else "yellow"))
    A.step("汇总邮件", A.OK if sent else A.WARN, why + ("" if sent else f"（HTML 已存：{path}）"))


def _decide_big_stage(option: str, allow_override: bool, assume_yes: bool, table_shown: bool = False) -> str | None:
    """成功率闸门之后：按本批『源版本用户数』决定实际动作。返回内部阶段键；None = 中止（CMS、DASS 都没动）。"""
    from . import action_summary as A
    from .big_stage import ACTION_TEXT, THRESHOLD, decide, format_table
    from .dass_perf import LAST_USERS, LAST_USERS_NOTE
    STEP = f"源版本用户数判断（> {THRESHOLD:,} 才放 20K）"
    users = dict(LAST_USERS)
    rates = dict(getattr(A.CURRENT, "rates", {}) or {})
    if not table_shown:   # 闸门合并表里已经列过每条的用户数，这里不再重复
        print(color(f"\n======== 源版本用户数判断（> {THRESHOLD:,} 才放 20K，整批一起）========", "bold"))
        for ln in format_table(users, rates, dict(LAST_USERS_NOTE)):
            print(ln)
    d = decide(option, users)
    if d["action"] is None:
        print(color(f"⛔ {d['reason']}。", "red"))
        if allow_override and d["missing"] and sys.stdin.isatty():
            try:
                ans = input("  输入 override = 只按读到的用户数判断；其它输入 = 中止：").strip()
            except EOFError:
                ans = ""
            if ans == "override":
                d = decide(option, users, allow_missing=True)
        if d["action"] is None:
            A.step(STEP, A.FAIL, d["reason"] + "，已中止（CMS、DASS 都没动）")
            return None
    act = d["action"]
    print(color(f"判断：{d['reason']} → {ACTION_TEXT[act]}", "bold"))
    if not assume_yes:
        if not sys.stdin.isatty():
            print(err("非交互终端无法确认，已中止（需要无人值守请加 --yes）。"))
            A.step(STEP, A.FAIL, "非交互终端无法确认，已中止（CMS、DASS 都没动）")
            return None
        try:
            go = input(f"  将执行：{ACTION_TEXT[act]}。输入 yes 继续，其它任意输入取消：").strip().lower() == "yes"
        except EOFError:
            go = False
        if not go:
            print("已取消，CMS、DASS 都没动。")
            A.step(STEP, A.FAIL, "你取消了（CMS、DASS 都没动）")
            return None
    A.step(STEP, A.WARN if d["missing"] else A.OK,
           f"{d['reason']} → {ACTION_TEXT[act]}" + (f"（读不到用户数：{'、'.join(d['missing'])}，你已 override）"
                                                   if d["missing"] else ""))
    return act


AUTO_APPROVE_ENV = "OTA_DASS_AUTO_APPROVE"


def enable_auto_approve() -> None:
    """--auto-approve：本进程及子进程（publish 第 4 步）的 DASS 提交都不再等你输入 approve。"""
    os.environ[AUTO_APPROVE_ENV] = "1"


def auto_approve() -> bool:
    return os.environ.get(AUTO_APPROVE_ENV, "").strip() == "1"


def _ask_submit(prompt: str, all_ok: bool) -> tuple[bool, str]:
    """提交前确认。返回 (是否提交, 方式说明)。

    --auto-approve 且这一步全部成功 → 自动提交；有没成功的行 → 不自动提交，退回到人工确认。
    人工确认：终端可交互即可（可见浏览器在页面上核对；后台模式看上面的日志和 artifacts/ 截图）。
    """
    if auto_approve():
        if all_ok:
            print(color("（--auto-approve：全部成功，自动提交，不再等待 approve）", "yellow"))
            return True, "auto"
        print(color("⚠ --auto-approve：有行没成功，不自动提交，改为人工确认。", "yellow"))
    if not sys.stdin.isatty():
        return False, "no_tty"
    if not config.HEADED:
        print(color(f"（后台模式看不到页面：请核对上面的日志和截图 {config.ARTIFACTS_DIR}）", "dim"))
    try:
        ans = input(prompt).strip().lower()
    except EOFError:
        ans = ""
    return ans in ("approve", "提交", "submit", "yes", "y"), "manual"


def main() -> int:
    from .mailer import pop_mail_to
    option, excel = _parse_cli(pop_only(pop_mail_to(sys.argv[1:])))   # --mail-to / --only 放进环境变量
    if "--auto-approve" in sys.argv[1:]:
        enable_auto_approve()

    # ——— 浏览器启动之前：先完成选项校验与 Excel 读取，保证静态快速失败 ———
    if not excel:
        from .dass_data import latest_updated_excel
        excel = latest_updated_excel(OTA_V4_OUTPUTS)
    print(f"操作模式：{option}")
    print(f"数据源 Excel：{excel}")
    records = read_updated_excel(excel)  # 文件不存在时抛 FileNotFoundError，快速失败
    if option == "init":
        records, dropped = filter_records(records, os.environ.get(ONLY_RULEIDS_ENV, ""))
        if dropped:
            print(color(f"只填已上线的 {len(records)} 条；没上线的 {len(dropped)} 条不填：{', '.join(dropped)}", "yellow"))
            _NOT_FILLED.update(_old_conflict_ids(dropped))
        if not records:
            print(color("✗ --only 里的 Rule ID 在 Excel 里一个都没找到，未做任何填写。", "red"))
            return 2
    return execute(option, records, excel, allow_gate_override="--strict" not in sys.argv[1:])


def _gate_override(allow: bool, reasons: list[str] | None = None) -> bool:
    """闸门（成功率 / 间隔）未通过时，询问是否『人工批复』继续。只有终端里原样输入 override 才算批复。
    一次 override 放行整组。

    allow=False（--strict）或非交互终端 → 不询问，直接 False（中止，保持原行为）。
    这是人工兜底：脚本绝不会自动绕过闸门；默认回答（直接回车）就是中止。
    """
    if not allow:
        return False
    if not sys.stdin.isatty():
        print(color("（非交互终端，无法人工批复，按闸门结果中止。）", "dim"))
        return False
    print(color("\n⚠ 闸门未通过，需要你人工决定：", "yellow"))
    for r in (reasons or ["成功率闸门未通过（见上面的逐条明细）"]):
        print(color(f"  · {r}", "yellow"))
    print(color("  如果你已评估风险并决定继续，可以人工批复（override）：整组继续执行 CMS 灰度和 DASS 更新。", "yellow"))
    try:
        ans = input("  输入 override 并回车 = 人工批复继续；其它任意输入（或直接回车）= 中止：").strip()
    except EOFError:
        ans = ""
    if ans == "override":
        print(color("⚠ 已人工批复（override）：闸门未通过，整组继续执行。", "yellow"))
        return True
    return False


def execute(option: str, records: list[dict], excel: str | None = None,
            allow_gate_override: bool = True, before_update=None, assume_yes: bool = False) -> int:
    """用已经准备好的记录列表执行 DASS 填报/更新（浏览器会话 + 闸门 + 人工批复）。

    记录来源不限：Excel（main）或按 Rule ID 从部署库解析（deployota update，见 dass_update）。
    excel 仅用于更新后的『部署汇总表』和『写部署库』；为 None 时（按 Rule ID 更新）两者跳过，
    因为部署记录早在首次部署时就已入库。
    """
    n = len(records)
    if n == 0:
        print(color("✗ Excel 中没有数据行。", "red"))
        return 1
    if option == "init":
        print(f"读取到 {n} 条记录，将插入 {n} 行并填写。")
    else:
        print(f"读取到 {n} 条记录，将按『粗筛批量匹配 + 精准回退』更新已存在行（阶段：{STAGE_LABELS[option]}）。")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not config.HEADED)
        context = browser.new_context()
        page = context.new_page()

        # update 路径：遇到『有未提交数据，是否继续』的 confirm 一律取消（保住已写入的编辑），并告警。
        if option != "init":
            def _on_dialog_update(dialog):
                print(color(f"  ⚠ [对话框] {dialog.type}: {dialog.message!r} → 取消（保留未提交的编辑）", "yellow"))
                dialog.dismiss()
            page.on("dialog", _on_dialog_update)

        # 仅 init 路径注册插入行 prompt 的应答；update 路径不插入行、不应答任何 prompt。
        if option == "init":
            def _on_dialog(dialog):
                print(f"  [对话框] {dialog.type}: {dialog.message!r}")
                if dialog.type == "prompt":
                    dialog.accept(str(n))
                else:
                    dialog.accept()
            page.on("dialog", _on_dialog)

        # 延迟导入：dass_perf 在模块级依赖本模块的常量/查询件，放这里避免循环导入。
        from .dass_perf import GATE_OPTIONS, navigate_to_perf, check_success_rate

        try:
            login(page)

            # ———— 升级成功率闸门（仅 ota200 起的递进档位）————
            # 在『升级 DASS』(run_update) 之前，先去绩效页校验本批每个 Rule ID 的成功率：
            # 全部 >= 50% 才放行；任一 < 50% 或两阶段都查不到 -> abort（不 run_update、
            # 不进入人工提交环节）。ota50 / init 不校验。
            from . import action_summary as A
            GATE = "成功率闸门（每个 Rule ID > 50%）"
            GATE_T = "间隔闸门（距上一阶段 > 48 小时）"
            if option not in GATE_OPTIONS:
                A.step(GATE, A.SKIP, f"{option} 不检查成功率")
                if option != "init":
                    # 不过闸门的档位（ota50）也查一下成功率写进总结（只读，失败不影响后续）。
                    try:
                        from .dass_perf import lookup_rates_info
                        navigate_to_perf(page)
                        page.wait_for_timeout(2500)
                        _fr = _report_frame(page, "perf")
                        if _fr is not None:
                            print("\n（只读查询升级成功率，写进操作总结；不影响是否升级）")
                            A.set_rates(lookup_rates_info(_fr, page, records))
                    except Exception as e:
                        print(color(f"（成功率查询跳过：{e}）", "dim"))
            if option in GATE_OPTIONS:
                print("\n======== 升级成功率闸门（run_update 之前）========")
                navigate_to_perf(page)
                page.wait_for_timeout(2500)
                fr_perf = _report_frame(page, "perf")
                if fr_perf is None:
                    print(color("✗ 未找到绩效页 frame，无法校验成功率；安全失败，abort 升级。", "red"))
                    _shot(page, "perf_no_frame")
                    A.step(GATE, A.FAIL, "打不开安卓升级展示报表，无法校验，已中止")
                    return 2
                rate_ok = check_success_rate(fr_perf, page, records, option, print_report=False)
                # ———— 间隔闸门：距进入上一阶段 > 48 小时（DASS 当前阶段开放时间为准；本地记录同日或更晚用本地）————
                from .dass_perf import LAST_OPEN, LAST_RATES, LAST_USERS, LAST_USERS_NOTE
                from .gates import check_interval, format_combined
                from .stage_db import build_state, load_events
                _ev = load_events()
                _ids = sorted(dict.fromkeys(norm_ruleid(r.get("ruleid", "")) for r in records if norm_ruleid(r.get("ruleid", ""))),
                              key=lambda x: int(x) if x.isdigit() else 0)
                _iv = check_interval(_ids, option, build_state(_ev), _ev, dict(LAST_OPEN))
                # 一张表：进入时间（> 48h）· 升级成功率（> 50%）· 源版本用户数
                _lines, _st = format_combined(_iv, dict(LAST_RATES), dict(LAST_USERS), dict(LAST_USERS_NOTE),
                                              PREV_STAGE.get(option, "上一阶段"), option)
                for _ln in _lines:
                    print(color(_ln, "bold") if _ln.startswith("\n========") else _ln)
                # DASS 阶段与 CMS 不一致：单独告警提醒（不影响闸门，成功率仍只看 > 50%）
                from .dass_perf import format_stage_mismatch
                for _ln in format_stage_mismatch(dict(LAST_RATES), PREV_STAGE.get(option, "")):
                    print(_ln)
                if _st.get("stage_mismatch"):
                    A.step("DASS 阶段核对", A.WARN,
                           f"{len(_st['stage_mismatch'])} 条 DASS 阶段与 CMS（{PREV_STAGE.get(option, '')}）不符："
                           + "、".join(_st["stage_mismatch"]) + "，请到 DASS 核对")
                # 放 20K：通过闸门后会怎么走（20K / 再一轮 20K / 完全开放）也先列出来，再决定要不要 override。
                _next = ""
                if option in ("ota20k", "ota20k-again"):
                    from .big_stage import ACTION_TEXT, decide
                    _d = decide(option, dict(LAST_USERS), allow_missing=True)
                    if _d["action"]:
                        _next = ACTION_TEXT[_d["action"]]
                        print(color(f"  源版本用户数判断：{_d['reason']} → 通过闸门后将执行：{_next}", "bold"))
                        if _d["missing"]:
                            print(color(f"  （读不到用户数：{'、'.join(_d['missing'])}）", "yellow"))
                    else:
                        print(color(f"  源版本用户数判断：{_d['reason']}", "yellow"))
                int_bad = [x for x in _iv if not x["ok"]]
                reasons = []
                if not rate_ok:
                    reasons.append("成功率不满足（≤ 50% 或查不到）：" + "、".join(_st["rate_bad"]))
                if int_bad:
                    def _why(x):
                        return "不知道开放了多久" if x["need"] is None else f"还差 {x['need']:.1f} 小时"
                    reasons.append("间隔：" + "、".join(f"{x['rid']}（{_why(x)}）" for x in int_bad))
                A.step(GATE, A.OK if rate_ok else A.FAIL, "全部 > 50%，放行" if rate_ok else "有 Rule ID ≤ 50% 或查不到")
                A.step(GATE_T, A.OK if not int_bad else A.FAIL,
                       "全部 > 48 小时" if not int_bad else f"{len(int_bad)} 条不满足：" + "、".join(x["rid"] for x in int_bad))
                if reasons:
                    if _next:
                        reasons.append(f"override 后将执行：{_next}")
                    if not _gate_override(allow_gate_override, reasons):
                        print(color("\n⛔ 闸门未通过：放弃本次灰度放开，CMS、DASS 都没动。", "red"))
                        A.step(A.ABANDON_STEP, A.SKIP, "闸门未达标、没有 override，放弃本次灰度放开（CMS、DASS 都没动）")
                        return 2
                    if not rate_ok:
                        A.step(GATE, A.WARN, "未达标，你已人工批复（override）继续")
                    if int_bad:
                        A.step(GATE_T, A.WARN, f"{len(int_bad)} 条不满足，你已人工批复（override）继续")
                else:
                    print(color("\n✅ 成功率、间隔两道闸门都通过，继续执行。", "green"))

            # ———— 放 20K：按『源版本用户数』决定 20K / 再一轮 20K / 完全开放（整批一起）————
            if option in ("ota20k", "ota20k-again"):
                option = _decide_big_stage(option, allow_gate_override, assume_yes, table_shown=True)
                if option is None:
                    return 2

            # ———— 闸门之后、更新 DASS 之前的外部步骤（deployota update 用它在 CMS 做灰度放开）————
            # 回调收到 playwright 实例 p 和（判断后的）阶段键，返回可以继续更新 DASS 的 Rule ID 集合；None = 中止。
            if before_update is not None:
                ok_ids = before_update(p, option)
                if ok_ids is None:
                    print(color("\n⛔ CMS 灰度放开未完成：DASS 不更新。", "red"))
                    A.step(f"DASS 更新到 {STAGE_LABELS.get(option, option)}", A.SKIP, "CMS 没有放开，DASS 未更新")
                    return 4
                kept = [r for r in records if norm_ruleid(r.get("ruleid", "")) in ok_ids]
                dropped = sorted({norm_ruleid(r.get("ruleid", "")) for r in records} - set(ok_ids))
                if dropped:
                    print(color(f"\n⚠ 这些 Rule ID 在 CMS 没有放开，DASS 也不更新：{', '.join(dropped)}", "yellow"))
                if not kept:
                    print(color("\n⛔ 没有在 CMS 放开成功的 Rule ID，DASS 不更新。", "red"))
                    A.step(f"DASS 更新到 {STAGE_LABELS.get(option, option)}", A.SKIP, "CMS 没有放开成功的 Rule ID，DASS 未更新")
                    return 4
                records = kept
                if option == "ota20k-again":
                    # 再放一轮 20K：DASS 当前阶段仍写 OTA20000，当前阶段时间改成这一轮的日期（以最新一轮为准）。
                    print(color("\n再放一轮 20K（CMS 已完成）：更新 DASS 当前阶段时间为这一轮的日期，阶段仍是 OTA20000。", "bold"))
            navigate_to_fillin(page)
            page.wait_for_timeout(2500)
            # 必须选中『安卓升级状态填报』那个 iframe（有『显示行数』框）。闸门刚打开过展示报表时，
            # 页面上会同时有两张报表的 iframe；选错了就会在展示报表上乱查，最后还打印『更新完成』。
            fr = _report_frame(page, "fillin")
            if fr is None:
                print(color("✗ 没有进入『安卓升级状态填报』页（页面上没有『显示行数』框），终止，未做任何更新。", "red"))
                _shot(page, "fillin_not_opened")
                return 1

            fill_ok = True  # init 有行没填成功时置 False，最终以退出码 3 告知上层（publish 检查点4 据此判断）
            if option == "init":
                ok_all = run_init(fr, page, records)
                fill_ok = bool(ok_all)
                init_ids = [norm_ruleid(r.get("ruleid", "")) for r in records if norm_ruleid(r.get("ruleid", ""))]
                if ok_all and init_ids:
                    from .stage_db import record_stage
                    record_stage(init_ids, "init", "dass init",
                                 {norm_ruleid(r.get("ruleid", "")): r.get("方案号", "") for r in records})
                elif init_ids:
                    print(color("（有行没填成功，本次不写『场测』阶段记录）", "dim"))
                _shot(page, "fill_done")
                if ok_all:
                    print(color("\n✅ 填写完成（尚未验证、尚未提交）。", "green"))
                else:
                    print(color("\n⚠ 填写完成（尚未验证、尚未提交）。", "yellow"))
            else:
                # 交互模式下，一组写完、需要再查询下一组时，先让你核对并提交本组，提交后自动继续。
                group_submits: list[int] = []

                def _approve_group() -> bool:
                    go, _how = _ask_submit("\n本组已写入。核对后输入 approve 提交并继续下一组（其它输入 = 停止）：",
                                           all_ok=True)
                    if not go:
                        return False
                    if approve_and_submit(fr, page):
                        group_submits.append(1)
                        print(color("✓ 本组已提交，继续下一组。", "green"))
                        page.wait_for_timeout(1500)
                        return True
                    print(color("⚠ 本组没能自动提交，停止后续分组。", "yellow"))
                    return False

                A.set_option(option)
                stats = run_update(fr, page, records, option, on_blocked=_approve_group) or {}
                A.set_approved(stats.get("reached", []))
                DASS_STEP = (f"DASS 更新到 {STAGE_LABELS[option]}" if option != "ota20k-again"
                             else "DASS 更新当前阶段时间（20K 再一轮）")
                _w = stats.get("stage1_updated", 0) + stats.get("stage2_updated", 0)
                _parts = [f"写入 {_w} 个"]
                for _k, _lab in (("already_at_stage", "本来已是目标阶段"), ("skipped_later_stage", "已在目标之后未动"),
                                 ("skipped_no_match", "没匹配到"), ("skipped_ambiguous", "匹配歧义"),
                                 ("not_processed", "未处理")):
                    if stats.get(_k):
                        _parts.append(f"{_lab} {stats[_k]} 个")
                _n_total = len({norm_ruleid(r.get("ruleid", "")) for r in records if norm_ruleid(r.get("ruleid", ""))})
                _n_ok = _w + stats.get("already_at_stage", 0)
                A.step(DASS_STEP, A.OK if _n_ok == _n_total else (A.WARN if _n_ok else A.FAIL),
                       f"{'，'.join(_parts)}（共 {_n_total} 个）")
                if group_submits:
                    A.step("DASS 分组提交", A.OK, f"中途已提交 {len(group_submits)} 组")
                if before_update is None and stats.get("reached"):
                    # 不经 CMS（--no-cms / dass otaXX）：以 DASS 更新成功为准记录阶段。
                    from .stage_db import record_stage
                    record_stage(stats["reached"], option, f"dass {option}",
                                 {norm_ruleid(r.get("ruleid", "")): r.get("方案号", "") for r in records})
                _shot(page, "update_done")
                updated = (stats.get("stage1_updated", 0) + stats.get("stage2_updated", 0)
                           + stats.get("already_at_stage", 0))
                total = len({norm_ruleid(r.get("ruleid", "")) for r in records if norm_ruleid(r.get("ruleid", ""))})
                if updated == 0:
                    print(color(f"\n✗ 没有更新任何一行（共 {total} 个 Rule ID）。上面的日志里有原因；"
                                "未进入人工提交环节。", "red"))
                    return 1
                if updated < total:
                    fill_ok = False
                    print(color(f"\n⚠ 只更新了 {updated}/{total} 个 Rule ID，其余未匹配或有歧义，见上面的日志"
                                "（尚未验证、尚未提交）。", "yellow"))
                else:
                    print(color(f"\n✅ 更新完成：{updated}/{total} 个 Rule ID（尚未验证、尚未提交）。", "green"))

            # 更新 DASS 数据后自动显示 OTA 部署汇总（数据取自本次更新用的 Excel）。
            # 仅当该 Excel 含 Rule ID 列时显示；没有则静默跳过（如 init 未回写 Rule ID）。
            # 按 Rule ID 更新（excel=None）时没有 Excel：汇总与写库都跳过（部署记录已在库里）。
            originator = ""
            if excel:
                from .last_prep import originator_for
                originator = originator_for(excel)   # prep 时输入的发起人
                try:
                    from .summary import print_summary
                    print("")
                    print_summary(excel, originator=originator)
                except Exception as e:
                    print(color(f"（部署汇总显示跳过：{e}）", "dim"))

                # 并把本次部署写入永久存储（JSONL + CSV，幂等：同键已存在则不重复写）。
                try:
                    from .depdb import record_deployment_from_excel
                    wrote, msg = record_deployment_from_excel(excel, originator=originator)
                    print(color(("✓ " if wrote else "· ") + msg, "green" if wrote else "dim"))
                except Exception as e:
                    print(color(f"（部署记录写入跳过：{e}）", "dim"))
            else:
                print(color("（按 Rule ID 更新：不重复写部署库，部署记录已在库里）", "dim"))

            where = "在浏览器核对后" if config.HEADED else "核对上面的日志 / 截图后"
            go, how = _ask_submit(f"\n请{where}输入 approve 提交（其它输入 = 不提交）：", all_ok=fill_ok)
            submitted = False
            # 可见浏览器 + 人工确认时，提交后留着页面让你看；自动提交 / 后台模式直接关闭。
            linger = config.HEADED and how == "manual" and sys.stdin.isatty()
            if go:
                ok_submit = approve_and_submit(fr, page)
                note = "（--auto-approve 自动提交）" if how == "auto" else ""
                A.step("DASS 提交", A.OK if ok_submit else A.FAIL,
                       ("已提交" + note) if ok_submit else "没找到提交按钮，未提交，请在浏览器手动提交")
                A.set_submitted(bool(ok_submit))
                submitted = bool(ok_submit)
                if ok_submit:
                    print(color(f"\n✅ 记录已提交{note}。", "green"))
                    _shot(page, "submitted")
                    if option != "init" and stats.get("reached"):
                        _verify_saved(page, records, stats, option)
                else:
                    print(color("\n⚠ 未能自动提交，请在浏览器手动完成。", "yellow"))
            elif how == "no_tty":
                print("非交互终端，无法确认，不提交（可加 --auto-approve）。")
                A.step("DASS 提交", A.WARN, "非交互终端无法确认，DASS 未提交（可加 --auto-approve）")
            else:
                print("已取消提交（未做任何批复/提交操作）。")
                A.step("DASS 提交", A.WARN, "你没有输入 approve，DASS 未提交（页面关闭后填写的内容会丢失）")
            # 部署的最后一步：汇总邮件（问收件人；固定抄送发件人 + devinw）。只在 init（新部署）时发。
            # publish 调用时（OTA_MAIL_DEFER=1）不在这里发：publish 打完检查点报告后统一问收件人、发一次。
            if option == "init" and excel and os.environ.get(MAIL_DEFER_ENV) != "1":
                _mail_summary(excel, originator, submitted=submitted, fill_ok=fill_ok,
                              conflicts=[{"ruleid": n, "conflict_ruleid": o} for n, o in _NOT_FILLED.items()])
            if linger:
                try:
                    input("\n按回车关闭浏览器 ... ")
                except EOFError:
                    pass
            return 0 if fill_ok else 3
        except Exception as e:
            print(color(f"✗ 出错：{e}", "red"))
            _shot(page, "fill_error")
            from . import action_summary as A
            A.step("运行", A.FAIL, f"出错：{e}")
            return 1
        finally:
            context.close()
            browser.close()


# —— 不依赖浏览器的纯函数自测（python -m automation.dass_fill --selftest）——
def _selftest() -> int:
    ok = True

    def check(name, cond):
        nonlocal ok
        print(f"  [{'PASS' if cond else 'FAIL'}] {name}")
        if not cond:
            ok = False

    check("再放一轮 20K：DASS 已是 OTA20000 也要写（更新当前阶段时间）；已完全开放不降级",
          stage_skip_reason("OTA20000", "ota20k-again") == "" and stage_skip_reason("完全开放", "ota20k-again") == "later"
          and stage_skip_reason("OTA5000", "ota20k-again") == "")
    check("其它档位不变：已是目标 → already，已在之后 → later，之前 → 写",
          stage_skip_reason("OTA20000", "ota20k") == "already" and stage_skip_reason("OTA20,000", "ota5k") == "later"
          and stage_skip_reason("OTA1000", "ota5k") == "" and stage_skip_reason("完全开放", "ota-all") == "already")

    # —— --auto-approve：全部成功才自动提交；有失败退回人工（非交互终端 → 不提交）——
    import contextlib
    import io
    _saved = os.environ.pop(AUTO_APPROVE_ENV, None)
    _tty = sys.stdin.isatty
    try:
        sys.stdin.isatty = lambda: False
        with contextlib.redirect_stdout(io.StringIO()):
            r_off = _ask_submit("?", all_ok=True)
            enable_auto_approve()
            r_ok = _ask_submit("?", all_ok=True)
            r_bad = _ask_submit("?", all_ok=False)
        check("没加 --auto-approve + 非交互 → 不提交", r_off == (False, "no_tty"))
        check("--auto-approve + 全部成功 → 自动提交", r_ok == (True, "auto"))
        check("--auto-approve + 有行没成功 → 不自动提交", r_bad == (False, "no_tty"))
    finally:
        sys.stdin.isatty = _tty
        os.environ.pop(AUTO_APPROVE_ENV, None)
        if _saved is not None:
            os.environ[AUTO_APPROVE_ENV] = _saved
    recs = [{"ruleid": "65393"}, {"ruleid": "65394"}, {"ruleid": "65395"}]
    k, d = filter_records(recs, "65394, 65395")
    check("只填已上线：过滤掉冲突未上线的行", [r["ruleid"] for r in k] == ["65394", "65395"] and d == ["65393"])
    check("没有过滤名单 = 全部填", filter_records(recs, "") == (recs, []))
    # —— 表头匹配：去空白、去末尾括号说明 ——
    check("表头『是否展示\\n(取值0、1)』→ 是否展示", header_key("是否展示\n(取值0、1)") == "是否展示")
    check("表头全角括号也能去掉", header_key("是否展示（取值0、1）") == "是否展示")
    check("普通表头不变", header_key(" 当前阶段时间 ") == "当前阶段时间" and header_key("ruleid") == "ruleid")
    # —— C：init 明细行格式 ——
    rec = {"ruleid": "65204", "方案号": "MT9655AndrGTVLas", "目标版本": "0100UQ1015"}
    written = {"方案号": "MT9655AndrGTVLas", "ruleid": "65204", "目标版本": "0100UQ1015",
               "当前阶段时间": "20260101"}
    init_line = format_init_detail(3, rec, written)
    check("init 明细含行号", "行号=3" in init_line)
    check("init 明细含 Rule ID", "Rule ID='65204'" in init_line)
    check("init 明细含方案号", "方案号='MT9655AndrGTVLas'" in init_line)
    check("init 明细含写入字段『当前阶段时间』", "当前阶段时间='20260101'" in init_line)

    # —— C：update 明细行格式（ota200，Stage1）——
    upd = {"当前阶段": "OTA200", "当前阶段时间": "20260101"}
    up_line = format_update_detail(5, "65204", "MT9655AndrGTVLas", "Stage1", upd)
    check("update 明细含行号", "行号=5" in up_line)
    check("update 明细含 Rule ID", "Rule ID='65204'" in up_line)
    check("update 明细含方案号", "方案号='MT9655AndrGTVLas'" in up_line)
    check("update 明细含来源阶段 Stage1", "来源阶段=Stage1" in up_line)
    check("update 明细含『当前阶段=OTA200』", "当前阶段='OTA200'" in up_line)
    check("update 明细含『当前阶段时间』", "当前阶段时间='20260101'" in up_line)

    # —— C：update 明细（ota50 变体，含是否展示=1；来源阶段 Stage2）——
    upd50 = {"当前阶段": "OTA50", "当前阶段时间": "20260101", "是否展示": "1"}
    up50_line = format_update_detail(7, "65210", "MT9655AndrGTVLas", "Stage2", upd50)
    check("ota50 update 明细含『是否展示=1』", "是否展示='1'" in up50_line)
    check("ota50 update 明细含来源阶段 Stage2", "来源阶段=Stage2" in up50_line)

    print("\n自测结果：", "全部通过 ✅" if ok else "存在失败 ❌")
    return 0 if ok else 1


if __name__ == "__main__":
    if "--selftest" in sys.argv[1:]:
        sys.exit(_selftest())
    sys.exit(main())
