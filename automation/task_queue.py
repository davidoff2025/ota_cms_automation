"""deployota queue：OTA 任务队列 —— 任务来源（邮件 / HiChat / 手工）写进队列，这里批准、执行、记录结果。

队列目录：OTADATA/queue/（可用环境变量 OTA_QUEUE_DIR 改）。一个任务一个 JSON 文件，所在子目录就是状态：
  new/        来源写入，等你批准
  approved/   已批准，queue run 只执行这里的
  running/    正在执行（同一时间只跑一个）
  done/       完成（exit_code = 0）
  failed/     失败 / 被闸门拦下 / 放弃（附退出码和原因；修好后可再 approve）
  rejected/   你拒绝的
  files/<id>/ 任务的原始输入（邮件正文、附件）
  logs/<id>.log 执行日志

用法：
  ./deployota queue list [--all]                       列出任务（默认只列 new / approved / running / failed）
  ./deployota queue show <id>                          看任务详情
  ./deployota queue add release --platform MT9603AndrGTV4K 65092-65105 [--stage ota1k] [--note "…"]
                                                       灰度放开任务：平台 + Rule ID 必填（不写阶段 = 按 CMS 自动下一阶段）
  ./deployota queue add deploy --file 申请.txt --originator 姓名 --mail-to "王敏 <wangmin3@hisense.com>; …"
                               [--device-code X] [--mac-group …] [--note "…"]
                                                       场测部署任务：txt 文件 + 发起人 + 完成后通知的人 必填
  ./deployota queue approve <id> [--by 姓名]           批准（new / failed → approved）
  ./deployota queue reject <id> [--reason "…"]         拒绝（new / approved / failed → rejected）
  ./deployota queue run [--id <id>] [--auto-release]   按批准顺序逐个执行 approved/ 里的任务

两种任务：
  · deploy（场测部署）：txt 文件、originator（发起人）、mail_to（部署完成后汇总邮件发给谁）必填。
  · release（灰度放开）：platform（平台 = 设备类型代码，如 MT9603AndrGTV4K）、rule_ids 必填；
    加入、批准、执行前都核对：每个 Rule ID 在部署库里的设备类型代码必须是这个平台，对不上就不执行。
执行规则：
  · release → ./deployota update <Rule ID> [阶段]：闸门、20K 判断、CMS / DASS 收尾一致性核对照常；
    闸门不过时非交互运行会直接放弃，不会自动 override。
  · deploy  → ./deployota publish --file <输入> …：只能在终端里交互运行（MAC 组、提交等仍要你确认）；
    非交互（launchd 定时）时跳过、留在 approved/ 等你在终端里跑。
  · --auto-release：new/ 里的 release 任务不用批准，直接执行（闸门把关）；deploy 任务始终要批准。
  · 任务里的字段逐项校验、只拼白名单参数（不经过 shell），来源写错了也只会被拒，不会执行别的命令。
退出码：0 全部成功（或没有要执行的）；1 有任务失败；2 参数问题；3 已有 queue run 在执行。
"""
from __future__ import annotations

import json
import os
import re
import shutil
import sys
import time
from datetime import datetime

from ._log import color, err, ok, warn

SCHEMA = 1
STATES = ("new", "approved", "running", "done", "failed", "rejected")
TYPES = ("deploy", "release")
RELEASE_STAGES = ("", "ota50", "ota200", "ota1k", "ota5k", "ota20k", "ota-all")
INPUT_EXTS = (".txt",)
_ID_RE = re.compile(r"^[0-9A-Za-z][0-9A-Za-z._-]{0,79}$")
_CODE_RE = re.compile(r"^[0-9A-Za-z_-]{1,40}$")
REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


# ----------------------------------------------------------------------
# 目录 / 读写
# ----------------------------------------------------------------------

def queue_dir() -> str:
    d = os.environ.get("OTA_QUEUE_DIR")
    if not d:
        from . import depdb
        d = os.path.join(depdb.db_dir(), "queue")
    return d


def _ensure_dirs() -> str:
    q = queue_dir()
    for s in STATES + ("files", "logs"):
        os.makedirs(os.path.join(q, s), exist_ok=True)
    return q


def _path(state: str, tid: str) -> str:
    return os.path.join(queue_dir(), state, f"{tid}.json")


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _write(state: str, task: dict) -> str:
    """先写临时文件再改名，读到的永远是完整的 JSON。"""
    p = _path(state, task["id"])
    tmp = p + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(json.dumps(task, ensure_ascii=False, indent=2) + "\n")
    os.replace(tmp, p)
    return p


def _read(path: str) -> dict:
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def find(tid: str) -> tuple[str, dict] | tuple[None, None]:
    """按 id 找任务，返回 (状态, 任务)。"""
    for s in STATES:
        p = _path(s, tid)
        if os.path.isfile(p):
            return s, _read(p)
    return None, None


def list_tasks(states=STATES) -> list[tuple[str, dict]]:
    out = []
    for s in states:
        d = os.path.join(queue_dir(), s)
        if not os.path.isdir(d):
            continue
        for fn in os.listdir(d):
            if fn.endswith(".json"):
                try:
                    out.append((s, _read(os.path.join(d, fn))))
                except (OSError, ValueError):
                    out.append((s, {"id": fn[:-5], "_bad": "JSON 读不了"}))
    return sorted(out, key=lambda x: (x[1].get("approved_at") or x[1].get("created") or "", x[1].get("id", "")))


def move(tid: str, frm: str, to: str, **updates) -> dict:
    """frm → to（同盘 os.replace，一步完成）；同时写入 updates 和一条 history。"""
    src = _path(frm, tid)
    task = _read(src)
    task.update(updates)
    task.setdefault("history", []).append({"time": _now(), "from": frm, "to": to,
                                           **({"note": updates.get("_note")} if updates.get("_note") else {})})
    task.pop("_note", None)
    _write(frm, task)
    os.replace(src, _path(to, tid))
    return task


# ----------------------------------------------------------------------
# 校验 / 拼命令（纯逻辑）
# ----------------------------------------------------------------------

def validate(task: dict) -> list[str]:
    """返回问题列表（空 = 可以执行）。只允许白名单字段的取值，避免来源写进奇怪的东西。"""
    p = []
    if task.get("schema") != SCHEMA:
        p.append(f"schema 应为 {SCHEMA}")
    if not _ID_RE.match(str(task.get("id", ""))):
        p.append("id 只能是字母数字和 . _ -（不超过 80 个字符）")
    t = task.get("type")
    if t not in TYPES:
        p.append(f"type 应为 {' / '.join(TYPES)}，收到 {t!r}")
        return p
    if t == "release":
        r = task.get("release") or {}
        from .dass_perf_query import parse_ruleid_args
        raw = str(r.get("rule_ids", ""))
        ids: list[str] = []
        if not re.fullmatch(r"[0-9\s,，~～\-]*", raw):
            p.append(f"release.rule_ids 只能有数字、逗号、- 和 ~：{raw!r}")
        else:
            try:
                ids = parse_ruleid_args([raw])
            except ValueError as e:
                p.append(f"release.rule_ids 写法不对：{e}")
            if not ids and not p:
                p.append("release.rule_ids 为空")
        if len(ids) > 200:
            p.append(f"一次最多 200 个 Rule ID，收到 {len(ids)} 个")
        plat = str(r.get("platform", "") or "")
        if not plat:
            p.append("release.platform（平台 / 设备类型代码）必须填写")
        elif not _CODE_RE.match(plat):
            p.append(f"release.platform 写法不对：{plat!r}")
        if str(r.get("stage", "")) not in RELEASE_STAGES:
            p.append(f"release.stage 应为 {' / '.join(x or '空' for x in RELEASE_STAGES)}，收到 {r.get('stage')!r}")
    else:
        i = task.get("input") or {}
        f = str(i.get("file", ""))
        if not f:
            p.append("deploy.input.file 为空")
        else:
            fp = resolve_input(task)
            if os.path.splitext(f)[1].lower() not in INPUT_EXTS:
                p.append(f"输入文件只能是 {' / '.join(INPUT_EXTS)}：{f}")
            elif not os.path.isfile(fp):
                p.append(f"输入文件不存在：{fp}")
        if not str(i.get("originator", "") or "").strip():
            p.append("deploy.input.originator（发起人）必须填写")
        mt = str(i.get("mail_to", "") or "").strip()
        if not mt:
            p.append("deploy.input.mail_to（完成后通知的人）必须填写")
        else:
            from .mailer import parse_recipients
            good, badr = parse_recipients(mt)
            if badr:
                p.append(f"deploy.input.mail_to 有看不懂的收件人：{'; '.join(badr)}")
            elif not good:
                p.append("deploy.input.mail_to 里没有有效的邮箱")
        dc = str(i.get("device_code", "") or "")
        if dc and not _CODE_RE.match(dc):
            p.append(f"device_code 写法不对：{dc!r}")
        for k in ("originator", "mail_to", "mac_group"):
            v = str(i.get(k, "") or "")
            if "\n" in v or len(v) > 500:
                p.append(f"{k} 不能有换行、不超过 500 字")
    return p


def resolve_input(task: dict) -> str:
    """input.file：相对路径按 queue/files/<id>/ 解析。"""
    f = str((task.get("input") or {}).get("file", ""))
    if not f or os.path.isabs(f):
        return f
    return os.path.join(queue_dir(), "files", task.get("id", ""), f)


def build_argv(task: dict) -> list[str]:
    """任务 → deployota 参数列表（不经过 shell）。调用前必须 validate 通过。"""
    if task["type"] == "release":
        r = task["release"]
        argv = ["update"] + ([r["stage"]] if r.get("stage") else []) + [str(r["rule_ids"])]
        return argv
    i = task["input"]
    argv = ["publish", "--file", resolve_input(task)]
    if i.get("device_code"):
        argv += ["--device-code", i["device_code"]]
    if i.get("mac_group"):
        argv += ["--mac-group", i["mac_group"]]
    argv += ["--originator", str(i["originator"]).strip(), "--mail-to", str(i["mail_to"]).strip()]
    return argv


def platform_problems(task: dict, batches: list[dict] | None = None) -> list[str]:
    """release：每个 Rule ID 在部署库里的设备类型代码必须 = 任务写的平台（大小写不敏感）。查不到也算问题。"""
    if task.get("type") != "release":
        return []
    from . import depdb
    from .active_offline import device_codes_for
    from .dass_perf_query import parse_ruleid_args
    r = task["release"]
    ids = parse_ruleid_args([str(r["rule_ids"])])
    codes, missing = device_codes_for(ids, depdb.load_all() if batches is None else batches)
    plat = str(r["platform"]).strip().lower()
    out = []
    if missing:
        out.append(f"部署库里查不到：{', '.join(missing)}")
    wrong = sorted({f"{rid}={c}" for rid, c in codes.items() if str(c).strip().lower() != plat})
    if wrong:
        out.append(f"不是平台 {r['platform']} 的：{', '.join(wrong)}")
    return out


EXIT_MEANING = {
    "release": {0: "完成", 1: "运行出错", 2: "闸门未通过 / 放弃 / 参数或解析问题", 4: "CMS 一个都没放开",
                5: "CMS 和 DASS 阶段不一致"},
    "deploy": {0: "完成", 1: "运行出错", 2: "参数问题 / 有未上线或冲突中止", 10: "prep 检查点失败",
               11: "检查点 ① 导入失败", 12: "检查点 ② Rule ID 失败", 13: "检查点 ③ 上线失败",
               14: "检查点 ④ DASS 失败"},
}


def new_task(ttype: str, *, rule_ids: str = "", platform: str = "", stage: str = "", file: str = "", device_code: str = "",
             originator: str = "", mail_to: str = "", mac_group: str = "", note: str = "",
             source: dict | None = None) -> dict:
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    tag = re.sub(r"[^0-9A-Za-z]+", "-", (rule_ids or platform or device_code
                                         or os.path.splitext(os.path.basename(file))[0]))[:30].strip("-")
    t = {"schema": SCHEMA, "id": _unique_id("-".join(x for x in (stamp, ttype, tag) if x)), "type": ttype,
         "created": _now(), "source": source or {"channel": "manual", "sender": _user()}, "note": note,
         "approved_by": "", "approved_at": "", "result": {}, "history": []}
    if ttype == "release":
        t["release"] = {"platform": platform, "rule_ids": rule_ids, "stage": stage}
    else:
        t["input"] = {"file": file, "device_code": device_code, "originator": originator,
                      "mail_to": mail_to, "mac_group": mac_group}
    return t


def _unique_id(base: str) -> str:
    """任务 id 不能和队列里任何任务（任何状态）或 files/ 下的目录重名：重名就加 -2、-3 …"""
    q = queue_dir()

    def taken(x: str) -> bool:
        return any(os.path.exists(_path(s, x)) for s in STATES) or os.path.exists(os.path.join(q, "files", x))
    if not taken(base):
        return base
    n = 2
    while taken(f"{base}-{n}"):
        n += 1
    return f"{base}-{n}"


def _user() -> str:
    try:
        import getpass
        return getpass.getuser()
    except Exception:
        return ""


# ----------------------------------------------------------------------
# 执行
# ----------------------------------------------------------------------

def _run_logged(argv: list[str], log_path: str) -> int:
    """运行 ./deployota <argv>，输出同时显示在终端和写进日志；stdin 继承（终端里仍能回答确认）。"""
    import subprocess
    cmd = [os.path.join(REPO, "deployota")] + argv
    with open(log_path, "ab") as log:
        log.write(f"\n===== {_now()} $ deployota {' '.join(argv)}\n".encode())
        proc = subprocess.Popen(cmd, cwd=REPO, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        while True:
            chunk = proc.stdout.read1(4096) if hasattr(proc.stdout, "read1") else proc.stdout.read(1)
            if not chunk:
                break
            sys.stdout.buffer.write(chunk)
            sys.stdout.buffer.flush()
            log.write(chunk)
        return proc.wait()


def _release_report(task: dict, since: str) -> dict:
    """执行之后在 update_runs.jsonl 里找这次的放量记录（报告路径 / 状态 / 放开了几个）。"""
    try:
        from .stage_db import load_runs
        from .dass_perf_query import parse_ruleid_args
        ids = set(parse_ruleid_args([task["release"]["rule_ids"]]))
        runs = [r for r in load_runs() if r.get("time", "") >= since and ids & set(r.get("ids", []))]
        return {"runs": [{"time": r["time"], "action": r.get("action"), "status": r.get("status"),
                          "done": len(r.get("done", [])), "report": r.get("report", "")} for r in runs]}
    except Exception:
        return {}


def run_one(task: dict, runner=None, interactive: bool | None = None, platform_check: bool = True) -> tuple[str, dict]:
    """执行一个 approved 任务，返回 (最终状态, 任务)。runner 可注入（自测用）。"""
    tid = task["id"]
    interactive = sys.stdin.isatty() if interactive is None else interactive
    problems = validate(task)
    if problems:
        t = move(tid, "approved", "failed", result={"exit_code": None, "error": "校验没通过：" + "；".join(problems),
                                                     "finished": _now()})
        return "failed", t
    plat = platform_problems(task) if task["type"] == "release" and platform_check else []
    if plat:
        t = move(tid, "approved", "failed", result={"exit_code": None, "error": "平台核对没通过：" + "；".join(plat),
                                                     "finished": _now()})
        print(err(f"任务 {tid}：平台核对没通过（{'；'.join(plat)}），没有执行 → failed/"))
        return "failed", t
    if task["type"] == "deploy" and not interactive:
        print(warn(f"  · {tid}：场测部署只能在终端里交互运行（要你确认 MAC 组、提交等），这次跳过，留在 approved/。"))
        return "approved", task
    log_path = os.path.join(queue_dir(), "logs", f"{tid}.log")
    t = move(tid, "approved", "running", result={"started": _now(), "log": log_path})
    argv = build_argv(t)
    print(color(f"\n======== 执行任务 {tid}：deployota {' '.join(argv)} ========", "bold"))
    started = t["result"]["started"]
    try:
        code = (runner or _run_logged)(argv, log_path)
    except Exception as e:
        code, extra = 1, {"error": f"执行出错：{e}"}
    else:
        extra = {}
    meaning = EXIT_MEANING.get(t["type"], {}).get(code, "未知退出码")
    res = dict(t["result"], exit_code=code, meaning=meaning, finished=_now(), **extra)
    if t["type"] == "release":
        res.update(_release_report(t, started))
    to = "done" if code == 0 else "failed"
    t = move(tid, "running", to, result=res)
    print((ok if code == 0 else err)(f"任务 {tid}：{meaning}（退出码 {code}）→ {to}/"))
    return to, t


def run(only: str = "", auto_release: bool = False, runner=None, interactive: bool | None = None,
        platform_check: bool = True) -> int:
    _ensure_dirs()
    lock_path = os.path.join(queue_dir(), ".run.lock")
    import fcntl
    lock = open(lock_path, "w")
    try:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        print(err("已有一个 queue run 在执行，这次不运行。"), file=sys.stderr)
        return 3
    try:
        # 上次中途被打断、留在 running/ 的：不自动重跑（可能已经改过 CMS / DASS），移到 failed/ 让你核对。
        for s, t in list_tasks(("running",)):
            move(t["id"], "running", "failed", result=dict(t.get("result", {}), exit_code=None,
                 error="上次执行中途被打断，可能已部分执行；请用 deployota check / query 核对后再决定是否重新批准",
                 finished=_now()))
            print(warn(f"  ⚠ {t['id']}：上次执行被打断，已移到 failed/，请核对后再处理。"))
        if auto_release:
            for s, t in list_tasks(("new",)):
                if t.get("type") == "release" and not validate(t) and not (platform_check and platform_problems(t)):
                    move(t["id"], "new", "approved", approved_by="auto（闸门把关）", approved_at=_now(),
                         _note="--auto-release")
        todo = [t for s, t in list_tasks(("approved",)) if not only or t.get("id") == only]
        if only and not todo:
            print(err(f"approved/ 里没有任务 {only}。"), file=sys.stderr)
            return 2
        if not todo:
            print(color("（approved/ 里没有要执行的任务）", "dim"))
            return 0
        bad = 0
        for t in todo:
            st, _ = run_one(t, runner=runner, interactive=interactive, platform_check=platform_check)
            bad += st == "failed"
        return 1 if bad else 0
    finally:
        fcntl.flock(lock, fcntl.LOCK_UN)
        lock.close()


# ----------------------------------------------------------------------
# 命令行
# ----------------------------------------------------------------------

def _opt(args: list[str], name: str, default: str = "") -> str:
    if name in args:
        i = args.index(name)
        if i + 1 >= len(args):
            raise ValueError(f"{name} 后面要跟一个值")
        v = args[i + 1]
        del args[i:i + 2]
        return v
    return default


def _summary(t: dict) -> str:
    if t.get("type") == "release":
        r = t.get("release") or {}
        what = f"灰度放开 {r.get('platform', '')} {r.get('rule_ids', '')} → {r.get('stage') or '自动下一阶段'}"
    else:
        i = t.get("input") or {}
        what = (f"场测部署 {os.path.basename(str(i.get('file', '')))}  发起人 {i.get('originator', '')}  "
                f"通知 {i.get('mail_to', '')}")
    src = (t.get("source") or {}).get("channel", "")
    res = t.get("result") or {}
    tail = f"  退出码 {res.get('exit_code')}（{res.get('meaning') or res.get('error', '')}）" if res.get("finished") else ""
    return f"{what}  [{src}]{tail}"


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if not args or args[0] in ("-h", "--help"):
        print(__doc__)
        return 0 if args else 2
    if args[0] == "--selftest":
        return _selftest()
    cmd, args = args[0], args[1:]
    _ensure_dirs()
    try:
        if cmd == "list":
            states = STATES if "--all" in args else ("new", "approved", "running", "failed")
            rows = list_tasks(states)
            if not rows:
                print(color(f"（队列里没有任务：{queue_dir()}）", "dim"))
            for s, t in rows:
                print(f"  {s:9} {t.get('id', '?'):45} {_summary(t)}")
            return 0
        if cmd == "show":
            s, t = find(args[0] if args else "")
            if not t:
                print(err("找不到这个任务。"), file=sys.stderr)
                return 2
            print(f"状态：{s}")
            print(json.dumps(t, ensure_ascii=False, indent=2))
            probs = validate(t)
            print((warn("校验问题：" + "；".join(probs))) if probs else ok("校验通过"))
            return 0
        if cmd == "add":
            ttype = args.pop(0) if args else ""
            note = _opt(args, "--note")
            if ttype == "release":
                stage = _opt(args, "--stage")
                plat = _opt(args, "--platform")
                t = new_task("release", platform=plat, rule_ids=" ".join(args), stage=stage, note=note)
            elif ttype == "deploy":
                src = _opt(args, "--file")
                t = new_task("deploy", device_code=_opt(args, "--device-code"), originator=_opt(args, "--originator"),
                             mail_to=_opt(args, "--mail-to"), mac_group=_opt(args, "--mac-group"), note=note)
                if args:
                    raise ValueError(f"看不懂的参数：{' '.join(args)}")
                if not src:
                    raise ValueError("deploy 必须给 --file 申请.txt")
                src = os.path.abspath(os.path.join(os.environ.get("OTA_CALLER_CWD", os.getcwd()), src))
                if not os.path.isfile(src) or os.path.splitext(src)[1].lower() not in INPUT_EXTS:
                    raise ValueError(f"--file 必须是存在的 .txt 文件：{src}")
                t["input"]["file"] = src          # 先按原路径校验，通过后再复制进 files/<id>/
            else:
                raise ValueError("add 后面要写 release 或 deploy")
            probs = validate(t) or platform_problems(t)
            if probs:
                print(err("任务没加进去：" + "；".join(probs)), file=sys.stderr)
                return 2
            if t["type"] == "deploy":
                src = t["input"]["file"]
                d = os.path.join(queue_dir(), "files", t["id"])
                os.makedirs(d, exist_ok=False)     # id 已保证唯一；目录已存在就说明有问题，宁可报错
                shutil.copy2(src, os.path.join(d, os.path.basename(src)))
                t["input"]["file"] = os.path.basename(src)
                t["input"]["original_file"] = src
            _write("new", t)
            print(ok(f"已加入 new/：{t['id']}  {_summary(t)}"))
            print(color(f"  批准：./deployota queue approve {t['id']}", "dim"))
            return 0
        if cmd in ("approve", "reject"):
            by = _opt(args, "--by", _user())
            reason = _opt(args, "--reason")
            tid = args[0] if args else ""
            s, t = find(tid)
            allowed = ("new", "failed") if cmd == "approve" else ("new", "approved", "failed")
            if not t or s not in allowed:
                print(err(f"任务 {tid or '?'} 不在 {' / '.join(allowed)} 里（现在：{s or '找不到'}）。"), file=sys.stderr)
                return 2
            if cmd == "approve":
                probs = validate(t) or platform_problems(t)
                if probs:
                    print(err("校验没通过，不能批准：" + "；".join(probs)), file=sys.stderr)
                    return 2
                move(tid, s, "approved", approved_by=by, approved_at=_now(), _note=f"approve by {by}")
                print(ok(f"已批准：{tid}  {_summary(t)}"))
            else:
                move(tid, s, "rejected", rejected_by=by, reject_reason=reason, _note=f"reject by {by}")
                print(ok(f"已拒绝：{tid}"))
            return 0
        if cmd == "run":
            only = _opt(args, "--id")
            return run(only=only, auto_release="--auto-release" in args)
        raise ValueError(f"未知的 queue 命令：{cmd}")
    except ValueError as e:
        print(err(str(e)), file=sys.stderr)
        return 2


def _selftest() -> int:
    import contextlib
    import io
    import tempfile
    good = True

    def check(name, cond):
        nonlocal good
        print(f"  [{'PASS' if cond else 'FAIL'}] {name}")
        good = good and bool(cond)

    old = os.environ.get("OTA_QUEUE_DIR")
    tmp = tempfile.mkdtemp()
    os.environ["OTA_QUEUE_DIR"] = tmp
    quiet = contextlib.redirect_stdout(io.StringIO())
    try:
        _ensure_dirs()
        P = "MT9603AndrGTV4K"
        r = new_task("release", platform=P, rule_ids="65092-65105", stage="ota1k")
        check("release：校验通过、参数 = update ota1k 65092-65105",
              validate(r) == [] and build_argv(r) == ["update", "ota1k", "65092-65105"])
        check("release：不写阶段 = 自动下一阶段",
              build_argv(new_task("release", platform=P, rule_ids="65080"))[:2] == ["update", "65080"])
        check("release：平台必填", any("platform" in x for x in validate(new_task("release", rule_ids="65080"))))
        bad = new_task("release", platform=P, rule_ids="65080", stage="ota1k --no-cms")
        check("release：注入的阶段被拒", any("stage" in x for x in validate(bad)))
        check("release：Rule ID 里夹带别的字符 → 拒（只认数字、逗号、- ~）",
              any("rule_ids" in x for x in validate(new_task("release", platform=P, rule_ids="65080; rm -rf /")))
              and validate(new_task("release", platform=P, rule_ids="65080~65091, 65120")) == [])
        check("release：空 Rule ID 被拒", any("rule_ids" in x for x in validate(new_task("release", platform=P))))
        batches = [{"Rule ID列表": "1,2", "设备类型代码": P, "状态": "有效"},
                   {"Rule ID列表": "3", "设备类型代码": "A311D2AndrT4K", "状态": "有效"}]
        check("平台核对：都是这个平台 → 通过；混进别的平台 / 库里没有 → 拦下",
              platform_problems(new_task("release", platform=P.lower(), rule_ids="1-2"), batches) == []
              and any("A311D2AndrT4K" in x for x in platform_problems(new_task("release", platform=P, rule_ids="1-3"), batches))
              and any("查不到" in x for x in platform_problems(new_task("release", platform=P, rule_ids="1,9"), batches)))
        src = os.path.join(tmp, "in.txt")
        open(src, "w").write("x")
        MT = "王敏 <wangmin3@hisense.com>; kangkai3@hisense.com"
        d = new_task("deploy", file=src, originator="Vivi Gu", mail_to=MT)
        check("deploy：参数 = publish --file … --originator … --mail-to …",
              validate(d) == [] and build_argv(d) == ["publish", "--file", src, "--originator", "Vivi Gu", "--mail-to", MT])
        check("deploy：发起人、通知的人必填；收件人写错被拒",
              any("originator" in x for x in validate(new_task("deploy", file=src, mail_to=MT)))
              and any("mail_to" in x for x in validate(new_task("deploy", file=src, originator="A")))
              and any("mail_to" in x for x in validate(new_task("deploy", file=src, originator="A", mail_to="王敏"))))
        xl = src.replace(".txt", ".xlsx")
        open(xl, "w").write("x")
        check("deploy：只收 txt；文件不存在 / 设备码带空格 → 拒",
              validate(new_task("deploy", file=xl, originator="A", mail_to=MT)) != []
              and validate(new_task("deploy", file="/nope/a.txt", originator="A", mail_to=MT)) != []
              and validate(new_task("deploy", file=src, originator="A", mail_to=MT, device_code="A B")) != [])

        # —— 状态流转 + 执行（假 runner，不查部署库）——
        R = dict(platform_check=False)
        _write("new", r)
        with quiet:
            rc_none = run(runner=lambda a, l: 0, interactive=False, **R)
        check("没批准的不执行", rc_none == 0 and find(r["id"])[0] == "new")
        move(r["id"], "new", "approved", approved_by="tester", approved_at=_now())
        s_, t = find(r["id"])
        check("批准后在 approved、记下批准人", s_ == "approved" and t["approved_by"] == "tester")
        calls = []
        with quiet:
            rc = run(runner=lambda a, l: (calls.append(a), 0)[1], interactive=False, **R)
        s_, t = find(r["id"])
        check("run：执行 approved、→ done、记退出码", rc == 0 and s_ == "done" and t["result"]["exit_code"] == 0
              and calls == [["update", "ota1k", "65092-65105"]])
        r2 = new_task("release", platform=P, rule_ids="65080")
        r2["id"] += "-b"
        _write("approved", r2)
        with quiet:
            rc2 = run(runner=lambda a, l: 2, interactive=False, **R)
        s_, t = find(r2["id"])
        check("闸门没过（退出码 2）→ failed、写明原因", rc2 == 1 and s_ == "failed" and "闸门" in t["result"]["meaning"])
        r5 = new_task("release", platform="A311D2AndrT4K", rule_ids="65092")
        r5["id"] += "-e"
        _write("approved", r5)
        ran = []
        import automation.task_queue as _me
        real_pp = _me.platform_problems
        _me.platform_problems = lambda t, b=None: ["不是平台 A311D2AndrT4K 的：65092=MT9603AndrGTV4K"]
        g = globals()
        g_pp = g["platform_problems"]
        g["platform_problems"] = _me.platform_problems
        try:
            with quiet:
                run(runner=lambda a, l: (ran.append(a), 0)[1], interactive=False)
        finally:
            _me.platform_problems, g["platform_problems"] = real_pp, g_pp
        s_, t = find(r5["id"])
        check("执行前平台对不上 → 不执行、failed", ran == [] and s_ == "failed" and "平台" in t["result"]["error"])
        _write("approved", d)
        with quiet:
            run(runner=lambda a, l: 0, interactive=False, **R)
        check("deploy 非交互不执行、留在 approved", find(d["id"])[0] == "approved")
        with quiet:
            run(runner=lambda a, l: 0, interactive=True, **R)
        check("deploy 交互时执行 → done", find(d["id"])[0] == "done")
        r3 = new_task("release", platform=P, rule_ids="65116")
        r3["id"] += "-c"
        _write("new", r3)
        with quiet:
            run(runner=lambda a, l: 0, interactive=False, auto_release=True, **R)
        s_, t = find(r3["id"])
        check("--auto-release：new 里的 release 直接执行", s_ == "done" and t["approved_by"].startswith("auto"))
        r4 = new_task("release", platform=P, rule_ids="65117")
        r4["id"] += "-d"
        _write("running", r4)
        with quiet:
            run(runner=lambda a, l: 0, interactive=False, **R)
        s_, t = find(r4["id"])
        check("上次被打断留在 running → 移到 failed、不自动重跑", s_ == "failed" and "打断" in t["result"]["error"])
        with quiet:
            rc_rej = main(["reject", r4["id"], "--reason", "已人工处理"])
        check("reject：failed → rejected", rc_rej == 0 and find(r4["id"])[0] == "rejected")
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            rc_nope = main(["approve", "nope"])
        check("approve 不存在的任务 → 2", rc_nope == 2)
        u1 = new_task("deploy", file=src, originator="A", mail_to=MT)
        _write("new", u1)
        os.makedirs(os.path.join(tmp, "files", u1["id"] + "-2"))
        check("id 已被任务或 files/ 目录占用 → 自动加 -2、-3",
              _unique_id(u1["id"]) == u1["id"] + "-3" and _unique_id(u1["id"] + "-x") == u1["id"] + "-x")
        check("history 记下每一步", len(find(r["id"])[1]["history"]) == 3)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        if old is None:
            os.environ.pop("OTA_QUEUE_DIR", None)
        else:
            os.environ["OTA_QUEUE_DIR"] = old
    print("\n自测结果：", "全部通过 ✅" if good else "存在失败 ❌")
    return 0 if good else 1


if __name__ == "__main__":
    sys.exit(main())
