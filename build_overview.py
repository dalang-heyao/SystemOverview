#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
本机资源总览（网络流量 + 磁盘写入）
------------------------------------------------------------
数据来源：Windows SRU 资源库 (SRUDB.dat)，本项目自带工具自行导出：
    tools/NetworkUsageView.exe        -> 网络表 Network Data Usage
    tools/AppResourcesUsageView.exe   -> 磁盘表 Application Resource Usage
非管理员时弹一次 UAC，在同一个提权子进程里连续导出两份 CSV，再合成页面。

输出两份同数据不同版式的页面：
    .cache/总览-Tab版.html     网络 / 磁盘 分页签切换
    .cache/总览-融合版.html    同屏上下分区 + 合并表

口径：
  · 磁盘只统计「写入」，不含读取；SRUM 的 Foreground/Background 拆分对 Win32
    程序恒为 0，已弃用，只取两者之和。
  · 网络表的 App ID=1 是整机合计行，剔除，否则总量翻倍。
  · UWP 应用名带版本号，同一应用不同版本会被拆成多条，已按包名归一化。
  · 两份 CSV 导出时间不同（网络更旧），为使两个数据源可比，统一按较早的那个
    截止时间作为统计锚点，并在页面顶部标注各自的实际截止时间。

用法：
    python build_overview.py              重新读库、导出两份 CSV 并生成（默认）
    python build_overview.py --no-refresh 复用现有 CSV，不重新读库（调试用）
    python build_overview.py --no-open    生成后不打开浏览器
    python build_overview.py --no-banner  不打印标题与权限状态行
    python build_overview.py --export-all-only   内部使用：提权进程里执行导出
"""

import csv
import datetime as dt
import json
import os
import re
import subprocess
import sys
import tempfile
import time

BASE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.path.join(BASE, "tools")
NET_EXE = os.path.join(TOOLS, "NetworkUsageView.exe")
DISK_EXE = os.path.join(TOOLS, "AppResourcesUsageView.exe")
CACHE = os.path.join(BASE, ".cache")
NET_CSV = os.path.join(CACHE, "net_usage.csv")
DISK_CSV = os.path.join(CACHE, "disk_usage.csv")

# 磁盘表原有 22 列、近 10 万行，全量导出要 40 秒以上；
# 只保留实际用到的 5 列可显著减少解析与写盘量。
DISK_COLS = ("Timestamp,App Name,App Description,"
             "Foreground Bytes Written,Background Bytes Written")
# 网络表同理，只留 load_net / norm_name 实际用到的 6 列。
NET_COLS = ("Timestamp,App Name,App Description,App ID,"
            "Bytes Sent,Bytes Received")
OUT_TAB = os.path.join(CACHE, "总览-Tab版.html")
OUT_MERGE = os.path.join(CACHE, "总览-融合版.html")

RANGES = [
    ("1d", "近 1 天", 24),
    ("3d", "近 3 天", 72),
    ("7d", "近 7 天", 24 * 7),
    ("30d", "近 30 天", 24 * 30),
    ("all", "全部", None),
]

# UWP 包名：Name_1.2.3.4_x64__hash  ->  Name
UWP_RE = re.compile(r"^(.+?)_\d+(?:\.\d+)+_(?:neutral|x64|x86|arm64)__[a-z0-9]+$", re.I)


# 提权子进程是隐藏窗口，stdout 不可见；把日志同步写到临时文件，主进程轮询转发
PROGRESS_FILE = None


def log(msg):
    print(msg, flush=True)
    if PROGRESS_FILE:
        try:
            with open(PROGRESS_FILE, "a", encoding="utf-8") as f:
                f.write(msg + "\n")
        except OSError:
            pass


def banner(quiet=False):
    """唯一的标题/权限状态输出处；提权子进程是隐藏窗口，不重复打印。"""
    if quiet:
        return
    log("== System Overview (Network + Disk Write) ==")
    if is_admin():
        log("[权限] 已提权，直接读取 SRUDB")
    else:
        log("[权限] 普通权限，SRUDB 只允许管理员读取 → 需要一次 UAC 确认")


def human(n):
    if n < 1024:
        return f"{n:.0f} B"
    for unit in ("KB", "MB", "GB", "TB"):
        n /= 1024
        if n < 1024:
            return f"{n:.0f} {unit}" if unit == "KB" else f"{n:.1f} {unit}"
    return f"{n:.1f} PB"


def num(v):
    try:
        return int((v or "0").replace(",", "").strip() or 0)
    except ValueError:
        return 0


# ----------------------------------------------------------------- 数据导出
def is_admin():
    try:
        import ctypes
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def csv_ok(path):
    """有表头且至少一条数据才算导出成功（无权限时只有表头）。"""
    if not os.path.exists(path) or os.path.getsize(path) < 500:
        return False
    try:
        with open(path, encoding="utf-8-sig", errors="ignore") as f:
            return sum(1 for _ in f) > 1
    except OSError:
        return False


def run_exe(exe, csv_path, columns=None):
    """先导出到临时文件，成功才替换，避免导出失败把旧数据也清掉。"""
    if not os.path.exists(exe):
        log(f"  缺少工具：{exe}")
        return False
    tmp = csv_path.replace(".csv", ".new.csv")
    if os.path.exists(tmp):
        try:
            os.remove(tmp)
        except OSError:
            pass

    cmd = [exe, "/scomma", tmp]
    if columns:
        cmd += ["/Columns", columns]

    t0 = time.time()
    subprocess.run(cmd, check=False,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    cost = time.time() - t0
    name = os.path.basename(exe)

    if not csv_ok(tmp):
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        log(f"  {name:<28} 失败（可能没权限或库被占用），保留旧数据")
        return False

    # 刚退出的进程和 OneDrive 同步都可能短暂占着句柄，重试几次
    for _ in range(24):
        try:
            os.replace(tmp, csv_path)
            log(f"  {name:<28} OK  ({cost:.1f}s)")
            return True
        except PermissionError:
            time.sleep(0.25)
    log(f"  {name:<28} 已导出但替换失败（文件被占用），保留旧数据")
    return False


def do_export_all():
    """并行导出两张表，返回 (net_ok, disk_ok)。"""
    from concurrent.futures import ThreadPoolExecutor
    log("正在读取 SRUM 数据库 ...")
    log("  磁盘表约 10 万行，通常 15-40 秒，期间请勿关闭窗口")
    with ThreadPoolExecutor(max_workers=2) as pool:
        fn = pool.submit(run_exe, NET_EXE, NET_CSV, NET_COLS)
        fd = pool.submit(run_exe, DISK_EXE, DISK_CSV, DISK_COLS)
        return fn.result(), fd.result()


def run_elevated(exe, params, wait=True, progress_file=None):
    """ShellExecuteEx + runas，无窗口起一个提权进程。用户取消 UAC 时抛异常。

    有 progress_file 时轮询它的新增完整行并转发，避免隐藏子进程期间无输出。
    """
    import ctypes
    from ctypes import wintypes

    SEE_MASK_NOCLOSEPROCESS = 0x00000040
    SW_HIDE = 0
    WAIT_TIMEOUT = 0x00000102

    class SHELLEXECUTEINFOW(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("fMask", ctypes.c_ulong),
            ("hwnd", wintypes.HWND),
            ("lpVerb", wintypes.LPCWSTR),
            ("lpFile", wintypes.LPCWSTR),
            ("lpParameters", wintypes.LPCWSTR),
            ("lpDirectory", wintypes.LPCWSTR),
            ("nShow", ctypes.c_int),
            ("hInstApp", ctypes.c_void_p),
            ("lpIDList", ctypes.c_void_p),
            ("lpClass", wintypes.LPCWSTR),
            ("hkeyClass", ctypes.c_void_p),
            ("dwHotKey", wintypes.DWORD),
            ("hIcon", ctypes.c_void_p),
            ("hProcess", ctypes.c_void_p),
        ]

    if progress_file:
        try:
            os.remove(progress_file)
        except OSError:
            pass

    sei = SHELLEXECUTEINFOW()
    sei.cbSize = ctypes.sizeof(sei)
    sei.fMask = SEE_MASK_NOCLOSEPROCESS
    sei.lpVerb = "runas"
    sei.lpFile = exe
    sei.lpParameters = params
    sei.lpDirectory = os.path.dirname(exe)
    sei.nShow = SW_HIDE

    shell32 = ctypes.WinDLL("shell32", use_last_error=True)
    if not shell32.ShellExecuteExW(ctypes.byref(sei)):
        raise ctypes.WinError(ctypes.get_last_error())

    if not wait or not sei.hProcess:
        return 0
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    try:
        pos = 0

        def drain():
            """只消费到最后一个换行，半行留到下次，避免并发写导致重复行。"""
            nonlocal pos
            if not progress_file:
                return
            try:
                with open(progress_file, "rb") as f:
                    f.seek(pos)
                    data = f.read()
                cut = data.rfind(b"\n")
                if cut < 0:
                    return
                pos += cut + 1
                for line in data[:cut].decode("utf-8", "replace").splitlines():
                    log("  " + line)
            except OSError:
                pass

        while True:
            drain()
            if k32.WaitForSingleObject(sei.hProcess, 200) != WAIT_TIMEOUT:
                break
        drain()
        code = wintypes.DWORD()
        k32.GetExitCodeProcess(sei.hProcess, ctypes.byref(code))
        return code.value
    finally:
        k32.CloseHandle(sei.hProcess)


def export_data(allow_stale=False):
    """返回 True 表示本次用的是新导出的数据。"""
    os.makedirs(CACHE, exist_ok=True)
    if allow_stale and csv_ok(NET_CSV) and csv_ok(DISK_CSV):
        log("按 --no-refresh 要求复用现有 CSV")
        return True

    t0 = time.time()

    def freshly_written():
        """CSV 的 mtime 晚于本次开始时间，才算真的重新导出过。"""
        try:
            return (os.path.getmtime(NET_CSV) >= t0 and
                    os.path.getmtime(DISK_CSV) >= t0)
        except OSError:
            return False

    if is_admin():
        a, b = do_export_all()
        return a and b

    log("正在请求提权（UAC 只弹一次，由一个提权进程连续导出两张表）...")
    progress = os.path.join(tempfile.gettempdir(),
                            f"systemoverview_progress_{os.getpid()}.log")
    params = (f'"{os.path.abspath(__file__)}" --export-all-only '
              f'--progress "{progress}"')
    try:
        try:
            rc = run_elevated(sys.executable, params, progress_file=progress)
            if rc:
                log(f"  提权子进程退出码 {rc}")
        except OSError as e:
            if getattr(e, "winerror", None) == 1223:      # ERROR_CANCELLED
                log("  已取消 UAC 授权")
            else:
                log(f"  提权失败：{e}")
    finally:
        try:
            os.remove(progress)
        except OSError:
            pass
    if freshly_written():
        log("  提权导出完成")
        return True
    log("未取得完整数据，若已有旧缓存将继续使用（可能不是最新）")
    return False


def norm_name(row):
    """App Description 优先，其次取 App Name 的文件名；UWP 去掉版本号。"""
    desc = (row.get("App Description") or "").strip()
    if desc:
        m = UWP_RE.match(desc)
        return m.group(1) if m else desc
    name = (row.get("App Name") or "").strip()
    if not name:
        return "(未归属)"
    base = os.path.basename(name.rstrip("\\/")) or name
    m = UWP_RE.match(base)
    return m.group(1) if m else base


def parse_ts(s):
    try:
        return dt.datetime.strptime((s or "").strip(), "%Y/%m/%d %H:%M:%S")
    except ValueError:
        return None


def load_net(path):
    """[(时间, 应用, 上行, 下行)]"""
    out = []
    with open(path, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            if row.get("App ID") == "1":
                continue
            t = parse_ts(row.get("Timestamp"))
            if not t:
                continue
            out.append((t, norm_name(row),
                        num(row.get("Bytes Sent")), num(row.get("Bytes Received"))))
    return out


def load_disk(path):
    """[(时间, 应用, 写入)]"""
    out = []
    with open(path, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            t = parse_ts(row.get("Timestamp"))
            if not t:
                continue
            w = (num(row.get("Foreground Bytes Written"))
                 + num(row.get("Background Bytes Written")))
            out.append((t, norm_name(row), w))
    return out


def build(net, disk, anchor, hours):
    cut = anchor - dt.timedelta(hours=hours) if hours else None
    unit = "hour" if (hours and hours <= 72) else "day"

    sel_n = [r for r in net if cut is None or r[0] >= cut]
    sel_d = [r for r in disk if cut is None or r[0] >= cut]

    napps, dapps = {}, {}
    nser, dser = {}, {}

    def bucket(t):
        if unit == "hour":
            k = t.replace(minute=0, second=0)
            return k, k.strftime("%H:00"), k.strftime("%Y-%m-%d %H")
        k = t.replace(hour=0, minute=0, second=0)
        return k, k.strftime("%m-%d"), k.strftime("%Y-%m-%d")

    for t, name, up, dn in sel_n:
        a = napps.setdefault(name, [0, 0])
        a[0] += up
        a[1] += dn
        _, label, key = bucket(t)
        s = nser.setdefault(key, [0, 0])
        s[0] += up
        s[1] += dn

    for t, name, w in sel_d:
        a = dapps.setdefault(name, [0])
        a[0] += w
        _, label, key = bucket(t)
        s = dser.setdefault(key, [0])
        s[0] += w

    def fill(series, ncol):
        keys = sorted(series)
        if not keys:
            return []
        fmt = "%Y-%m-%d %H" if unit == "hour" else "%Y-%m-%d"
        step = dt.timedelta(hours=1) if unit == "hour" else dt.timedelta(days=1)
        cur, last = dt.datetime.strptime(keys[0], fmt), dt.datetime.strptime(keys[-1], fmt)
        out = []
        while cur <= last:
            k = cur.strftime(fmt)
            v = series.get(k, [0] * ncol)
            label = cur.strftime("%H:00") if unit == "hour" else cur.strftime("%m-%d")
            row = {"t": label}
            if ncol == 2:
                row["up"], row["dn"] = v[0], v[1]
            else:
                row["w"] = v[0]
            out.append(row)
            cur += step
        return out

    n_series = fill(nser, 2)
    d_series = fill(dser, 1)

    n_total = sum(v[0] + v[1] for v in napps.values())
    d_total = sum(v[0] for v in dapps.values())

    n_rank = sorted(napps.items(), key=lambda x: -(x[1][0] + x[1][1]))
    d_rank = sorted(dapps.items(), key=lambda x: -x[1][0])

    # 合并表：按应用名对齐两张表
    merged = {}
    for k, v in napps.items():
        merged.setdefault(k, [0, 0, 0])[0] = v[0]
        merged[k][1] = v[1]
    for k, v in dapps.items():
        merged.setdefault(k, [0, 0, 0])[2] = v[0]
    m_rank = sorted(merged.items(), key=lambda x: -(x[1][0] + x[1][1] + x[1][2]))

    return {
        "hours": round((anchor - min([r[0] for r in sel_n] + [r[0] for r in sel_d])).total_seconds() / 3600, 1)
        if (sel_n or sel_d) else 0,
        "unit": unit,
        "net": {
            "total": n_total,
            "up": sum(v[0] for v in napps.values()),
            "dn": sum(v[1] for v in napps.values()),
            "napps": len(napps),
            "peak": max([s["up"] + s["dn"] for s in n_series], default=0),
            "apps": [{"n": k, "up": v[0], "dn": v[1]} for k, v in n_rank[:40]],
            "series": n_series,
        },
        "disk": {
            "total": d_total,
            "napps": len(dapps),
            "peak": max([s["w"] for s in d_series], default=0),
            "apps": [{"n": k, "w": v[0]} for k, v in d_rank[:40]],
            "series": d_series,
        },
        "merged": [{"n": k, "up": v[0], "dn": v[1], "w": v[2]} for k, v in m_rank[:40]],
    }


CSS = """
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:"Microsoft YaHei","PingFang SC",system-ui,sans-serif;background:#f7f8fa;color:#1f2430;
padding:28px 20px 56px;line-height:1.5;-webkit-font-smoothing:antialiased}
.wrap{max-width:1000px;margin:0 auto}
h1{font-size:22px;font-weight:600;letter-spacing:.3px}
.sub{color:#6b7280;font-size:13px;margin-top:6px;line-height:1.7}
.tabs{display:flex;gap:8px;margin-top:12px;flex-wrap:wrap}
.tab{border:1px solid #e0e3e9;background:#fff;color:#4b5563;font-size:13px;padding:7px 16px;
border-radius:20px;cursor:pointer;font-family:inherit;transition:.15s}
.tab:hover{border-color:#c3cbdb;color:#1f2430}
.tab.on{background:#1f2937;border-color:#1f2937;color:#fff}
.seg{display:inline-flex;gap:0;margin-top:18px;border:1px solid #e0e3e9;border-radius:10px;overflow:hidden;background:#fff}
.seg button{border:0;background:transparent;font-family:inherit;font-size:13.5px;color:#4b5563;
padding:9px 22px;cursor:pointer;transition:.15s}
.seg button:hover{background:#f3f4f7}
.seg button.on{background:#eef1ff;color:#4338ca;font-weight:600}
.card{background:#fff;border:1px solid #e8eaee;border-radius:12px;padding:20px 22px;margin-top:18px;
box-shadow:0 1px 3px rgba(16,24,40,.06)}
.card h2{font-size:14px;font-weight:600;color:#374151;margin-bottom:16px;letter-spacing:.2px}
.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-top:18px}
.kpi{background:#fff;border:1px solid #e8eaee;border-radius:12px;padding:16px 18px}
.kpi .t{font-size:12px;color:#6b7280}
.kpi .v{font-size:23px;font-weight:600;margin-top:6px;font-variant-numeric:tabular-nums}
.kpi .n{font-size:11px;color:#9ca3af;margin-top:2px}
.lbl{font-size:12.5px;fill:#374151}
.val{font-size:11.5px;fill:#6b7280;font-variant-numeric:tabular-nums}
.ax{font-size:10px;fill:#9ca3af}
.legend{display:flex;gap:18px;font-size:12px;color:#6b7280;margin-bottom:12px}
.dot{display:inline-block;width:9px;height:9px;border-radius:2px;margin-right:6px;vertical-align:1px}
table{width:100%;border-collapse:collapse;font-size:13px}
th{text-align:left;font-weight:500;color:#6b7280;font-size:12px;padding:0 8px 8px;border-bottom:1px solid #eef0f3}
td{padding:9px 8px;border-bottom:1px solid #f4f5f7;font-variant-numeric:tabular-nums}
td.rk{color:#9ca3af;width:28px}
td.num{text-align:right;width:92px}
td.mut{color:#9ca3af;width:66px}
.up{color:#b45309}.dn{color:#1d4ed8}.wr{color:#4338ca}
td.share{width:96px}td.share span{display:block;height:6px;border-radius:3px;background:#e2e8f5}
.note{font-size:12px;color:#8b929e;line-height:1.9;margin-top:14px}
.note b{color:#6b7280;font-weight:600}
.warn{background:#fff8ec;border:1px solid #f6e0bb;border-radius:10px;padding:13px 16px;margin-top:16px;
font-size:12.5px;color:#8a6a2b;line-height:1.8}
.empty{padding:36px 0;text-align:center;color:#9ca3af;font-size:13px}
.cols{display:grid;grid-template-columns:1fr 1fr;gap:18px;margin-top:18px}
.bars{font-size:12.5px}
.bar-row{display:flex;align-items:center;gap:10px;padding:5px 0}
.bar-row .nm{width:130px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#374151;flex:none}
.bar-row .tr{flex:1;height:14px;background:#f3f4f7;border-radius:3px;overflow:hidden}
.bar-row .tr i{display:block;height:100%;border-radius:3px}
.bar-row .vv{width:74px;text-align:right;color:#6b7280;font-variant-numeric:tabular-nums;flex:none}
@media(max-width:760px){.kpis{grid-template-columns:1fr 1fr}.cols{grid-template-columns:1fr}}
"""

JS_COMMON = """
const fmt = n => { if(!n) return '0 B'; if(n<1024) return Math.round(n)+' B';
  const u=['KB','MB','GB','TB']; let i=-1; do{n/=1024;i++}while(n>=1024&&i<u.length-1);
  return (u[i]==='KB'? n.toFixed(0) : n.toFixed(1))+' '+u[i]; };
const esc = s => String(s).replace(/[&<>"]/g, c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const short = (s,n) => s.length<=n ? s : s.slice(0,n-1)+'…';
"""


def head(title, meta):
    return f"""<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{title}</title><style>{CSS}</style></head><body><div class="wrap">
<h1>{title}</h1>
<div class="sub">数据来源：Windows SRU 资源库　·　{meta['coverage']}</div>
"""


def render_tab(payload, meta):
    html = head("本机资源总览 · Tab 版", meta) + """
<div class="seg" id="kind">
<button data-k="net" class="on">网络流量</button>
<button data-k="disk">磁盘写入</button>
</div>
<div class="tabs" id="tabs"></div>

<div class="kpis">
<div class="kpi"><div class="t" id="k1t">–</div><div class="v" id="k1">–</div><div class="n" id="k1n"></div></div>
<div class="kpi"><div class="t" id="k2t">–</div><div class="v" id="k2">–</div><div class="n" id="k2n"></div></div>
<div class="kpi"><div class="t" id="k3t">–</div><div class="v" id="k3">–</div><div class="n" id="k3n"></div></div>
<div class="kpi"><div class="t" id="k4t">–</div><div class="v" id="k4">–</div><div class="n" id="k4n"></div></div>
</div>

<div class="card"><h2 id="h-apps">Top 15 应用</h2>
<div class="legend" id="lg-apps"></div>
<div id="chart-apps"></div></div>

<div class="card"><h2 id="h-series">趋势</h2>
<div class="legend" id="lg-series"></div>
<div id="chart-series"></div></div>

<div class="card"><h2 id="h-tbl">完整排行 Top 30</h2><div id="tbl"></div></div>

<div class="note">
<b>口径说明</b><br>
· 系统按「应用 × 小时」记录，本页按应用名汇总；UWP 应用已去掉版本号合并（否则每次更新都会变成一个新应用）。<br>
· 网络表的「App ID = 1」整机合计行已剔除，否则总量翻倍。<br>
· 磁盘的 Bytes Written 是<b>逻辑写请求量</b>，含被缓存吸收、最终未落盘的部分，不等于 SSD 物理写入；
mmap 写入不计入，内核以 System 身份完成的回写也大多无法归属到具体程序。<br>
· <b>本页没有「后台写入」这一项</b>：SRUM 虽然分前后台两个桶，但实测只对 UWP 应用和系统身份进程生效，
普通桌面程序（浏览器、Steam、下载工具、游戏）的后台写入恒为 0，所以只统计写入总量。<br>
%%TIME_NOTE%%
</div>
</div>
<script>
const DATA = %%DATA%%;
const ORDER = %%ORDER%%;
""" + JS_COMMON + """
let curKey = null, curKind = 'net';

function renderApps(r, kind){
  const apps = (kind==='net' ? r.net.apps : r.disk.apps).slice(0,15);
  if(!apps.length) return '<div class="empty">该区间没有记录</div>';
  const val = a => kind==='net' ? a.up+a.dn : a.w;
  const max = val(apps[0]) || 1;
  const W=940, ROWH=30, PADL=215, BARW=520, TOPM=8;
  const h = apps.length*ROWH+TOPM*2;
  let s = `<svg viewBox="0 0 ${W} ${h}" width="100%" height="${h}" xmlns="http://www.w3.org/2000/svg">`;
  apps.forEach((a,i)=>{
    const y=TOPM+i*ROWH, w=val(a)/max*BARW;
    s+=`<text x="${PADL-12}" y="${y+15}" text-anchor="end" class="lbl">${esc(short(a.n,18))}</text>`;
    if(kind==='net'){
      const wd=a.dn/(a.up+a.dn||1)*w, ws=w-wd;
      s+=`<rect x="${PADL}" y="${y+4}" width="${Math.max(w,0.8).toFixed(1)}" height="16" rx="3" fill="#93c5fd"/>`;
      if(ws>0.8) s+=`<rect x="${(PADL+wd).toFixed(1)}" y="${y+4}" width="${ws.toFixed(1)}" height="16" rx="3" fill="#e08300"/>`;
      s+=`<text x="${(PADL+w+8).toFixed(1)}" y="${y+15}" class="val">${fmt(val(a))}</text>`;
    } else {
      s+=`<rect x="${PADL}" y="${y+4}" width="${Math.max(w,0.8).toFixed(1)}" height="16" rx="3" fill="#4f46e5"/>`;
      s+=`<text x="${(PADL+w+8).toFixed(1)}" y="${y+15}" class="val">${fmt(val(a))}</text>`;
    }
  });
  return s+'</svg>';
}

function renderSeries(r, kind){
  const d = kind==='net' ? r.net.series : r.disk.series;
  if(!d.length) return '<div class="empty">该区间没有记录</div>';
  const val = x => kind==='net' ? x.up+x.dn : x.w;
  const W=940,CH=250,L=66,R=12,T=14,B=36, iw=W-L-R, ih=CH-T-B;
  const n=d.length, bw=iw/n, max=Math.max(...d.map(val)) || 1;
  let s=`<svg viewBox="0 0 ${W} ${CH}" width="100%" height="${CH}" xmlns="http://www.w3.org/2000/svg">`;
  for(let g=0;g<=4;g++){
    const yy=T+ih-ih*g/4;
    s+=`<line x1="${L}" y1="${yy.toFixed(1)}" x2="${W-R}" y2="${yy.toFixed(1)}" stroke="${g?'#eef0f3':'#e5e7eb'}"/>`;
    s+=`<text x="${L-8}" y="${(yy+4).toFixed(1)}" text-anchor="end" class="ax">${fmt(max*g/4).replace(/ /g,'')}</text>`;
  }
  const step = n<=24 ? 2 : (n<=72 ? 6 : Math.ceil(n/20));
  d.forEach((x,i)=>{
    const bx=L+i*bw+bw*0.14, w=Math.max(bw*0.72,0.8);
    if(kind==='net'){
      const hd=x.dn/max*ih, hs=x.up/max*ih;
      s+=`<rect x="${bx.toFixed(1)}" y="${(T+ih-hd).toFixed(1)}" width="${w.toFixed(1)}" height="${Math.max(hd,0.4).toFixed(1)}" fill="#60a5fa"/>`;
      if(hs>0.6) s+=`<rect x="${bx.toFixed(1)}" y="${(T+ih-hd-hs).toFixed(1)}" width="${w.toFixed(1)}" height="${hs.toFixed(1)}" fill="#e08300"/>`;
    } else {
      const hw=x.w/max*ih;
      s+=`<rect x="${bx.toFixed(1)}" y="${(T+ih-hw).toFixed(1)}" width="${w.toFixed(1)}" height="${Math.max(hw,0.4).toFixed(1)}" fill="#6366f1"/>`;
    }
    if(i%step===0) s+=`<text x="${(bx+w/2).toFixed(1)}" y="${T+ih+16}" text-anchor="middle" class="ax">${esc(x.t)}</text>`;
  });
  return s+'</svg>';
}

function renderTable(r, kind){
  const apps = (kind==='net' ? r.net.apps : r.disk.apps).slice(0,30);
  if(!apps.length) return '<div class="empty">该区间没有记录</div>';
  const total = kind==='net' ? r.net.total : r.disk.total;
  let h;
  if(kind==='net'){
    h='<table><thead><tr><th></th><th>应用</th><th style="text-align:right">下行</th>'+
      '<th style="text-align:right">上行</th><th style="text-align:right">合计</th>'+
      '<th style="text-align:right">占比</th><th></th></tr></thead><tbody>';
  } else {
    h='<table><thead><tr><th></th><th>应用</th><th style="text-align:right">写入</th>'+
      '<th style="text-align:right">占比</th><th></th></tr></thead><tbody>';
  }
  apps.forEach((a,i)=>{
    const tot = kind==='net' ? a.up+a.dn : a.w;
    const pct = total ? tot/total*100 : 0;
    if(kind==='net'){
      h+=`<tr><td class="rk">${i+1}</td><td>${esc(a.n)}</td>
        <td class="num dn">${fmt(a.dn)}</td><td class="num up">${fmt(a.up)}</td>
        <td class="num">${fmt(tot)}</td><td class="num mut">${pct.toFixed(1)}%</td>
        <td class="share"><span style="width:${Math.min(pct*1.6,100).toFixed(1)}%"></span></td></tr>`;
    } else {
      h+=`<tr><td class="rk">${i+1}</td><td>${esc(a.n)}</td>
        <td class="num wr">${fmt(a.w)}</td><td class="num mut">${pct.toFixed(1)}%</td>
        <td class="share"><span style="width:${Math.min(pct*1.6,100).toFixed(1)}%"></span></td></tr>`;
    }
  });
  return h+'</tbody></table>';
}

function show(key, kind){
  curKey=key; curKind=kind;
  const r = DATA.ranges[key];
  document.querySelectorAll('#tabs .tab').forEach(b=>b.classList.toggle('on', b.dataset.k===key));
  document.querySelectorAll('#kind button').forEach(b=>b.classList.toggle('on', b.dataset.k===kind));
  if(!r) return;
  const hours = r.hours || 24;
  const kt = document.querySelectorAll('.kpi .t'), kv = document.querySelectorAll('.kpi .v'), kn = document.querySelectorAll('.kpi .n');
  if(kind==='net'){
    const n=r.net;
    document.getElementById('k1').style.color='#1d4ed8';
    kt[0].textContent='总流量'; kv[0].textContent=fmt(n.total); kn[0].textContent=n.napps+' 个应用';
    kt[1].textContent='下行'; kv[1].textContent=fmt(n.dn); kn[1].textContent='占 '+(n.total?(100*n.dn/n.total).toFixed(1):0)+'%';
    kt[2].textContent='上行'; kv[2].textContent=fmt(n.up); kn[2].textContent='占 '+(n.total?(100*n.up/n.total).toFixed(1):0)+'%';
    kt[3].textContent='日均'; kv[3].textContent=fmt(n.total/Math.max(hours/24,1)); kn[3].textContent='共 '+(hours>=48?(hours/24).toFixed(0)+' 天':hours.toFixed(0)+' 小时');
    document.getElementById('h-apps').textContent='Top 15 应用（按流量）';
    document.getElementById('lg-apps').innerHTML='<span><i class="dot" style="background:#93c5fd"></i>下行</span><span><i class="dot" style="background:#e08300"></i>上行</span>';
    document.getElementById('lg-series').innerHTML='<span><i class="dot" style="background:#60a5fa"></i>下行</span><span><i class="dot" style="background:#e08300"></i>上行</span>';
  } else {
    const d=r.disk;
    document.getElementById('k1').style.color='#6d28d9';
    kt[0].textContent='写入合计'; kv[0].textContent=fmt(d.total); kn[0].textContent=d.napps+' 个应用';
    kt[1].textContent='日均写入'; kv[1].textContent=fmt(d.total/Math.max(hours/24,1)); kn[1].textContent='共 '+(hours>=48?(hours/24).toFixed(0)+' 天':hours.toFixed(0)+' 小时');
    kt[2].textContent='峰值'; kv[2].textContent=fmt(d.peak); kn[2].textContent=r.unit==='hour'?'单小时最高':'单日最高';
    kt[3].textContent='应用数'; kv[3].textContent=d.napps; kn[3].textContent='有写入记录';
    document.getElementById('h-apps').textContent='Top 15 应用（按写入量）';
    document.getElementById('lg-apps').innerHTML='<span><i class="dot" style="background:#4f46e5"></i>写入</span>';
    document.getElementById('lg-series').innerHTML='<span><i class="dot" style="background:#6366f1"></i>写入</span>';
  }
  document.getElementById('h-series').textContent='趋势'+(r.unit==='hour'?'（按小时）':'（按天）');
  document.getElementById('chart-apps').innerHTML=renderApps(r,kind);
  document.getElementById('chart-series').innerHTML=renderSeries(r,kind);
  document.getElementById('tbl').innerHTML=renderTable(r,kind);
}

const tabs=document.getElementById('tabs');
ORDER.forEach(([k,label])=>{
  if(!DATA.ranges[k]) return;
  const b=document.createElement('button');
  b.className='tab'; b.dataset.k=k; b.textContent=label;
  b.onclick=()=>show(k, curKind);
  tabs.appendChild(b);
});
document.querySelectorAll('#kind button').forEach(b=>{
  b.onclick=()=>show(curKey, b.dataset.k);
});
curKey = ORDER.find(([k])=>DATA.ranges[k])[0];
show(curKey, 'net');
</script></body></html>"""
    return (html.replace("%%DATA%%", json.dumps(payload, ensure_ascii=False))
                .replace("%%TIME_NOTE%%", meta["time_note"])
                .replace("%%ORDER%%", json.dumps([[k, lb] for k, lb in meta["order"]], ensure_ascii=False)))


def render_merge(payload, meta):
    html = head("本机资源总览 · 融合版", meta) + """
<div class="tabs" id="tabs"></div>

<div class="kpis">
<div class="kpi"><div class="t">总流量</div><div class="v" id="k1">–</div><div class="n" id="k1n"></div></div>
<div class="kpi"><div class="t">总写入</div><div class="v" style="color:#4338ca" id="k2">–</div><div class="n" id="k2n"></div></div>
<div class="kpi"><div class="t">日均流量</div><div class="v" id="k3">–</div><div class="n" id="k3n"></div></div>
<div class="kpi"><div class="t">日均写入</div><div class="v" style="color:#4338ca" id="k4">–</div><div class="n" id="k4n"></div></div>
</div>

<div class="card"><h2>流量与写入趋势 <span id="unit-tip" style="font-weight:400;color:#9ca3af;font-size:12px"></span></h2>
<div class="legend"><span><i class="dot" style="background:#60a5fa"></i>网络流量</span>
<span><i class="dot" style="background:#6366f1"></i>磁盘写入</span></div>
<div id="chart"></div></div>

<div class="cols">
<div class="card" style="margin-top:0"><h2>网络 Top 10</h2><div class="bars" id="list-net"></div></div>
<div class="card" style="margin-top:0"><h2>磁盘写入 Top 10</h2><div class="bars" id="list-disk"></div></div>
</div>

<div class="card"><h2>合并明细 Top 30（同一程序，两种消耗并列）</h2><div id="tbl"></div></div>

<div class="note">
<b>口径说明</b><br>
· 两个数据源共用同一张 AppId 映射表，因此应用名可以直接对齐；UWP 应用已去掉版本号合并。<br>
· 写入占比 = 该应用写入量 ÷ 全部写入量；合并表按「流量 + 写入」降序排列。<br>
· 磁盘只统计写入，不含读取；SRUM 的前后台拆分对 Win32 程序无效，已弃用。<br>
%%TIME_NOTE%%
</div>
</div>
<script>
const DATA = %%DATA%%;
const ORDER = %%ORDER%%;
""" + JS_COMMON + """
function renderChart(r){
  const n = r.net.series.length ? r.net.series : [];
  const d = r.disk.series;
  const len = Math.max(n.length, d.length);
  if(!len) return '<div class="empty">该区间没有记录</div>';
  const nd = {}, dd = {};
  n.forEach(x=>nd[x.t]=x.up+x.dn);
  d.forEach(x=>dd[x.t]=x.w);
  const labels = (n.length>=d.length?n:d).map(x=>x.t);
  const W=940,CH=250,L=66,R=12,T=14,B=36, iw=W-L-R, ih=CH-T-B;
  const bw=iw/labels.length;
  const max=Math.max(...labels.map(t=>Math.max(nd[t]||0, dd[t]||0)))||1;
  let s=`<svg viewBox="0 0 ${W} ${CH}" width="100%" height="${CH}" xmlns="http://www.w3.org/2000/svg">`;
  for(let g=0;g<=4;g++){
    const yy=T+ih-ih*g/4;
    s+=`<line x1="${L}" y1="${yy.toFixed(1)}" x2="${W-R}" y2="${yy.toFixed(1)}" stroke="${g?'#eef0f3':'#e5e7eb'}"/>`;
    s+=`<text x="${L-8}" y="${(yy+4).toFixed(1)}" text-anchor="end" class="ax">${fmt(max*g/4).replace(/ /g,'')}</text>`;
  }
  const step = labels.length<=24 ? 2 : (labels.length<=72 ? 6 : Math.ceil(labels.length/20));
  labels.forEach((t,i)=>{
    const bx=L+i*bw+bw*0.12, w=Math.max(bw*0.36,0.8);
    const hn=(nd[t]||0)/max*ih, hd=(dd[t]||0)/max*ih;
    s+=`<rect x="${bx.toFixed(1)}" y="${(T+ih-hn).toFixed(1)}" width="${w.toFixed(1)}" height="${Math.max(hn,0.4).toFixed(1)}" fill="#60a5fa"/>`;
    s+=`<rect x="${(bx+w+bw*0.04).toFixed(1)}" y="${(T+ih-hd).toFixed(1)}" width="${w.toFixed(1)}" height="${Math.max(hd,0.4).toFixed(1)}" fill="#6366f1"/>`;
    if(i%step===0) s+=`<text x="${(bx+w).toFixed(1)}" y="${T+ih+16}" text-anchor="middle" class="ax">${esc(t)}</text>`;
  });
  return s+'</svg>';
}

function renderList(el, items, pick, color){
  if(!items.length){ el.innerHTML='<div class="empty">无记录</div>'; return; }
  const max = pick(items[0]) || 1;
  el.innerHTML = items.map(a=>{
    const v=pick(a), pct=Math.max(v/max*100,0.6);
    return `<div class="bar-row"><span class="nm" title="${esc(a.n)}">${esc(a.n)}</span>
      <span class="tr"><i style="width:${pct.toFixed(1)}%;background:${color}"></i></span>
      <span class="vv">${fmt(v)}</span></div>`;
  }).join('');
}

function renderTable(r){
  const rows = r.merged.slice(0,30);
  if(!rows.length) return '<div class="empty">该区间没有记录</div>';
  let h='<table><thead><tr><th></th><th>应用</th><th style="text-align:right">下行</th>'+
    '<th style="text-align:right">上行</th><th style="text-align:right">流量合计</th>'+
    '<th style="text-align:right">磁盘写入</th><th style="text-align:right">写入占比</th>'+
    '<th style="text-align:right">合计</th></tr></thead><tbody>';
  rows.forEach((a,i)=>{
    const t=a.up+a.dn, wpct = r.disk.total ? a.w/r.disk.total*100 : 0;
    h+=`<tr><td class="rk">${i+1}</td><td>${esc(a.n)}</td>
      <td class="num dn">${fmt(a.dn)}</td><td class="num up">${fmt(a.up)}</td>
      <td class="num">${fmt(t)}</td><td class="num wr">${fmt(a.w)}</td>
      <td class="num mut">${wpct.toFixed(1)}%</td>
      <td class="num">${fmt(t+a.w)}</td></tr>`;
  });
  return h+'</tbody></table>';
}

function show(key){
  const r = DATA.ranges[key];
  document.querySelectorAll('#tabs .tab').forEach(b=>b.classList.toggle('on', b.dataset.k===key));
  if(!r) return;
  const hours = r.hours || 24;
  document.getElementById('k1').textContent=fmt(r.net.total);
  document.getElementById('k1n').textContent=r.net.napps+' 个应用';
  document.getElementById('k2').textContent=fmt(r.disk.total);
  document.getElementById('k2n').textContent=r.disk.napps+' 个应用';
  document.getElementById('k3').textContent=fmt(r.net.total/Math.max(hours/24,1));
  document.getElementById('k3n').textContent='共 '+(hours>=48?(hours/24).toFixed(0)+' 天':hours.toFixed(0)+' 小时');
  document.getElementById('k4').textContent=fmt(r.disk.total/Math.max(hours/24,1));
  document.getElementById('k4n').textContent=r.unit==='hour'?'按小时聚合':'按天聚合';
  document.getElementById('unit-tip').textContent = r.unit==='hour'?'（按小时）':'（按天）';
  document.getElementById('chart').innerHTML=renderChart(r);
  renderList(document.getElementById('list-net'), r.net.apps.slice(0,10), a=>a.up+a.dn, '#60a5fa');
  renderList(document.getElementById('list-disk'), r.disk.apps.slice(0,10), a=>a.w, '#6366f1');
  document.getElementById('tbl').innerHTML=renderTable(r);
}

const tabs=document.getElementById('tabs');
ORDER.forEach(([k,label])=>{
  if(!DATA.ranges[k]) return;
  const b=document.createElement('button');
  b.className='tab'; b.dataset.k=k; b.textContent=label;
  b.onclick=()=>show(k);
  tabs.appendChild(b);
});
show(ORDER.find(([k])=>DATA.ranges[k])[0]);
</script></body></html>"""
    return (html.replace("%%DATA%%", json.dumps(payload, ensure_ascii=False))
                .replace("%%TIME_NOTE%%", meta["time_note"])
                .replace("%%ORDER%%", json.dumps([[k, lb] for k, lb in meta["order"]], ensure_ascii=False)))


def main():
    global PROGRESS_FILE
    args = sys.argv[1:]
    if "--export-all-only" in args:
        if "--progress" in args:
            i = args.index("--progress")
            if i + 1 < len(args):
                PROGRESS_FILE = args[i + 1]
        ok_n, ok_d = do_export_all()
        sys.exit(0 if (ok_n and ok_d) else 1)

    banner(quiet="--no-banner" in args)
    fresh = export_data(allow_stale="--no-refresh" in args)
    if not (os.path.exists(NET_CSV) and os.path.exists(DISK_CSV)):
        raise SystemExit("没有可用的数据文件，请确认已授权管理员权限。")
    if not fresh:
        log("注意：本次未取得新数据，使用现有缓存。")

    log("读取两份 CSV ...")
    net = load_net(NET_CSV)
    disk = load_disk(DISK_CSV)
    log(f"  网络 {len(net):,} 条 / {len({r[1] for r in net}):,} 个应用")
    log(f"  磁盘 {len(disk):,} 条 / {len({r[1] for r in disk}):,} 个应用")

    net_max = max(r[0] for r in net)
    disk_max = max(r[0] for r in disk)
    anchor = min(net_max, disk_max)
    same = abs((net_max - disk_max).total_seconds()) <= 3600
    if same:
        coverage = f"数据截至 <b>{anchor:%Y-%m-%d %H:%M}</b>"
        time_note = ""
    else:
        coverage = (f"网络数据截至 <b>{net_max:%Y-%m-%d %H:%M}</b>"
                    f"　·　磁盘数据截至 <b>{disk_max:%Y-%m-%d %H:%M}</b>"
                    f"　（统一按较早的 {anchor:%Y-%m-%d %H:%M} 统计）")
        time_note = "· 两个数据源导出时间不同，为便于横向对比统一按较早的截止时间统计。<br>"

    log("聚合区间 ...")
    ranges, order = {}, []
    for key, label, hours in RANGES:
        r = build(net, disk, anchor, hours)
        if not (r["net"]["total"] or r["disk"]["total"]):
            continue
        ranges[key] = r
        order.append([key, label])
        log(f"  {label:<8} 流量 {human(r['net']['total']):>9}  写入 {human(r['disk']['total']):>9}")

    meta = {
        "generated": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "coverage": coverage,
        "time_note": time_note,
        "order": order,
    }
    payload = {"ranges": ranges}

    os.makedirs(CACHE, exist_ok=True)
    with open(OUT_TAB, "w", encoding="utf-8") as f:
        f.write(render_tab(payload, meta))
    with open(OUT_MERGE, "w", encoding="utf-8") as f:
        f.write(render_merge(payload, meta))

    log("")
    log(f"完成 → {OUT_TAB}")
    log(f"完成 → {OUT_MERGE}")
    if "--no-open" not in args:
        try:
            os.startfile(OUT_TAB)
        except Exception as e:
            log(f"打开浏览器失败：{e}")


if __name__ == "__main__":
    main()
