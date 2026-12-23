# -*- coding: utf-8 -*-
"""
Windows 硬件检测 + 驱动/BIOS 辅助 + 配件价格库 + 装机模拟器 + 预算配置生成器
单文件版（仅使用 Python 标准库）

v2.2 修复内容：
1. 配件价格不再只查“本机检测到的那几个型号”：新增“配件价格库”，可浏览/搜索
   内置的全部 CPU、主板、内存、显卡、硬盘、电源、散热、机箱参考价，并给出比价入口。
2. 价格改为同目录 prices.json 可编辑价格表（2026-12 参考价，非实时成交价），
   程序启动时自动读取；联网校准成功也会写回该文件。改价不用动 Python 代码。
3. 装机模拟器改为级联联动：CPU 插槽 → 主板 → 内存代数(DDR4/DDR5) → 机箱板型
   → 显卡限长 → 风冷限高/冷排上限 → 电源瓦数；可一键关闭联动自由搭配看报错。
4. 预算生成器与价格库共用同一份价格，报告里标明价格基准与来源。

价格均为本地参考值，不代表实时成交价；成交价以电商/官方渠道为准。
"""

import base64
import ctypes
import json
import os
import re
import subprocess
import sys
import threading
import time
import urllib.parse
import urllib.request
import webbrowser
from datetime import datetime

import tkinter as tk
from tkinter import messagebox, scrolledtext, ttk


# ------------------------------ 常量配置 ------------------------------

APP_TITLE = "Windows 硬件检测 / 驱动 BIOS / 配件价格库 / 装机模拟器 / 预算配置"
APP_VERSION = "2.2"
PRICE_DATE = "2026-12"
PRICE_FILE = "prices.json"
PRICE_NOTE = "价格来自同目录 prices.json（%s 参考价，非实时成交价）；可直接编辑该文件改价，下单前请以电商/官方渠道为准。" % PRICE_DATE

PS_TIMEOUT = 30
CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def app_dir():
    """返回程序（或打包后 exe）所在目录；价格表与缓存都放这里，避免受工作目录影响。"""
    try:
        if getattr(sys, "frozen", False):
            return os.path.dirname(os.path.abspath(sys.executable))
        return os.path.dirname(os.path.abspath(__file__))
    except Exception:
        return os.getcwd()


# ------------------------------ 界面主题（蓝灰现代风，仅用标准库 ttk） ------------------------------

THEME = {
    "bg": "#EEF3FA",           # 窗口底色
    "card": "#FFFFFF",         # 文本/表格白底
    "primary": "#2563EB",      # 主色
    "primary_dark": "#1D4ED8",
    "head": "#1E3A8A",         # 标题带 / 表头
    "soft": "#DBEAFE",         # 选中 / 悬停浅蓝
    "text": "#1F2937",
    "muted": "#64748B",
    "border": "#CBD5E1",
}


def setup_theme(root):
    """全局 ttk 样式。clam 主题可自定义配色，Windows 自带、无需第三方库。"""
    c = THEME
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    root.configure(bg=c["bg"])
    style.configure(".", background=c["bg"], foreground=c["text"], font=("Microsoft YaHei UI", 10))
    style.configure("TFrame", background=c["bg"])
    style.configure("Banner.TFrame", background=c["head"])
    style.configure("Status.TFrame", background=c["soft"])
    style.configure("TLabel", background=c["bg"], foreground=c["text"])
    style.configure("Title.TLabel", background=c["head"], foreground="#FFFFFF", font=("Microsoft YaHei UI", 15, "bold"))
    style.configure("Sub.TLabel", background=c["head"], foreground="#BFDBFE")
    style.configure("Muted.TLabel", background=c["bg"], foreground=c["muted"])
    style.configure("Status.TLabel", background=c["soft"], foreground=c["head"])

    style.configure("TButton", background="#FFFFFF", foreground=c["text"],
                    bordercolor=c["border"], lightcolor="#FFFFFF", darkcolor="#E2E8F0",
                    padding=(10, 6), relief="flat")
    style.map("TButton",
              background=[("active", c["soft"]), ("disabled", "#F1F5F9")],
              foreground=[("disabled", "#94A3B8")],
              bordercolor=[("active", c["primary"])])
    style.configure("Accent.TButton", background=c["primary"], foreground="#FFFFFF",
                    bordercolor=c["primary"], lightcolor=c["primary"], darkcolor=c["primary_dark"],
                    padding=(10, 6), relief="flat")
    style.map("Accent.TButton",
              background=[("active", c["primary_dark"]), ("disabled", "#93C5FD")],
              foreground=[("disabled", "#EFF6FF")])

    style.configure("TEntry", fieldbackground="#FFFFFF", foreground=c["text"],
                    bordercolor=c["border"], padding=4)
    style.map("TEntry", bordercolor=[("focus", c["primary"])])
    style.configure("TCombobox", fieldbackground="#FFFFFF", background="#FFFFFF",
                    foreground=c["text"], arrowcolor=c["primary"],
                    bordercolor=c["border"], padding=4)
    style.map("TCombobox", bordercolor=[("focus", c["primary"])],
              fieldbackground=[("readonly", "#FFFFFF")])

    style.configure("Treeview", background=c["card"], fieldbackground=c["card"],
                    foreground=c["text"], rowheight=26, bordercolor=c["border"])
    style.configure("Treeview.Heading", background=c["head"], foreground="#FFFFFF",
                    font=("Microsoft YaHei UI", 10, "bold"), relief="flat")
    style.map("Treeview.Heading", background=[("active", c["primary"])])
    style.map("Treeview", background=[("selected", c["soft"])],
              foreground=[("selected", c["head"])])

    style.configure("TScrollbar", background=c["soft"], troughcolor=c["bg"],
                    bordercolor=c["bg"], arrowcolor=c["primary"])
    style.configure("TCheckbutton", background=c["bg"], foreground=c["text"])
    style.map("TCheckbutton", background=[("active", c["bg"])],
              indicatorcolor=[("selected", c["primary"])])
    style.configure("TLabelframe", background=c["bg"], bordercolor=c["border"])
    style.configure("TLabelframe.Label", background=c["bg"], foreground=c["head"],
                    font=("Microsoft YaHei UI", 10, "bold"))


def style_text(widget):
    """tk.ScrolledText 不吃 ttk 样式，单独配色。"""
    c = THEME
    widget.configure(bg=c["card"], fg=c["text"], insertbackground=c["primary"],
                     selectbackground=c["soft"], selectforeground=c["head"],
                     relief="flat", borderwidth=0, highlightthickness=1,
                     highlightbackground=c["border"], highlightcolor=c["primary"],
                     font=("Microsoft YaHei UI", 10), padx=10, pady=8)


def style_window(win):
    """让 Toplevel 底色与主题一致。"""
    win.configure(bg=THEME["bg"])


def banner(win, title, subtitle, version=""):
    """统一蓝色标题带。"""
    bar = ttk.Frame(win, style="Banner.TFrame", padding=(14, 10))
    bar.pack(fill="x")
    ttk.Label(bar, text=title, style="Title.TLabel").pack(side="left")
    ttk.Label(bar, text="   " + subtitle, style="Sub.TLabel").pack(side="left")
    if version:
        ttk.Label(bar, text=version, style="Sub.TLabel").pack(side="right")
    return bar


# 更多品牌的主板/整机官方支持入口；只跳官网，不会自动下载或刷写 BIOS。
BIOS_SUPPORT = {
    "ASUS": {"label": "华硕 ASUS", "url": "https://www.asus.com.cn/support/"},
    "MSI": {"label": "微星 MSI", "url": "https://cn.msi.com/support"},
    "GIGABYTE": {"label": "技嘉 GIGABYTE", "url": "https://www.gigabyte.cn/Support"},
    "ASROCK": {"label": "华擎 ASRock", "url": "https://www.asrock.com/support/index.cn.asp"},
    "COLORFUL": {"label": "七彩虹 Colorful", "url": "https://www.colorful.cn/"},
    "MAXSUN": {"label": "铭瑄 MAXSUN", "url": "https://www.maxsun.com.cn/"},
    "ONDA": {"label": "昂达 ONDA", "url": "https://www.onda.cn/"},
    "BIOSTAR": {"label": "映泰 BIOSTAR", "url": "https://www.biostar.com.tw/app/en/support/index.php"},
    "LENOVO": {"label": "联想 Lenovo", "url": "https://support.lenovo.com.cn/"},
    "DELL": {"label": "戴尔 Dell / Alienware", "url": "https://www.dell.com/support/home/zh-cn"},
    "HP": {"label": "惠普 HP", "url": "https://support.hp.com/cn-zh/drivers"},
    "ACER": {"label": "宏碁 Acer / 掠夺者", "url": "https://www.acer.com.cn/support"},
    "HUAWEI": {"label": "华为 HUAWEI", "url": "https://consumer.huawei.com/cn/support/"},
}

BRAND_KEYWORDS = [
    ("ASUS", ("ASUS", "ASUSTEK")),
    ("MSI", ("MICRO-STAR", "MICRO STAR", "MSI")),
    ("GIGABYTE", ("GIGABYTE", "GIGA-BYTE")),
    ("ASROCK", ("ASROCK", "ASROCK RACK")),
    ("COLORFUL", ("COLORFUL", "SEVEN RAINBOW", "七彩虹")),
    ("MAXSUN", ("MAXSUN", "铭瑄")),
    ("ONDA", ("ONDA", "昂达")),
    ("BIOSTAR", ("BIOSTAR", "映泰")),
    ("LENOVO", ("LENOVO", "联想")),
    ("DELL", ("DELL", "ALIENWARE", "戴尔")),
    ("HP", ("HEWLETT-PACKARD", "HEWLETT PACKARD", "HP INC", "HP", "惠普")),
    ("ACER", ("ACER", "PREDATOR", "宏碁")),
    ("HUAWEI", ("HUAWEI", "华为")),
]

DRIVER_URLS = {
    "NVIDIA": "https://www.nvidia.cn/Download/index.aspx?lang=cn",
    "Intel": "https://www.intel.cn/content/www/cn/zh/download-center/home.html",
    "AMD": "https://www.amd.com/zh-hans/support",
    "Microsoft Update Catalog": "https://www.catalog.update.microsoft.com/",
}

CACHE_FILE = os.path.join(app_dir(), "price_cache.json")
CACHE_TTL = 6 * 3600
REQUEST_INTERVAL = 1.2


# ------------------------------ PowerShell 脚本 ------------------------------

HW_SCRIPT = r'''
$cpu   = @(Get-CimInstance Win32_Processor    | Select-Object Name, NumberOfCores, NumberOfLogicalProcessors, MaxClockSpeed)
$board = @(Get-CimInstance Win32_BaseBoard    | Select-Object Manufacturer, Product, Version)
$bios  = @(Get-CimInstance Win32_BIOS         | Select-Object Manufacturer, SMBIOSBIOSVersion, ReleaseDate)
$mem   = @(Get-CimInstance Win32_PhysicalMemory | Select-Object Capacity, Manufacturer, Speed, PartNumber, DeviceLocator)
$cs    = @(Get-CimInstance Win32_ComputerSystem | Select-Object TotalPhysicalMemory, Manufacturer, Model)
$disk  = @(Get-CimInstance Win32_DiskDrive    | Select-Object Model, Size, InterfaceType, MediaType)
$gpu   = @(Get-CimInstance Win32_VideoController | Select-Object Name, DriverVersion, AdapterRAM)
$os    = @(Get-CimInstance Win32_OperatingSystem | Select-Object Caption, Version, BuildNumber, OSArchitecture)
[PSCustomObject]@{
  cpu = $cpu; board = $board; bios = $bios; mem = $mem;
  cs = $cs; disk = $disk; gpu = $gpu; os = $os
}
'''

DRIVER_SCRIPT = r'''
$bad = @()
try {
  $bad = @(Get-PnpDevice | Where-Object { $_.Status -ne 'OK' -and $_.Status -ne 'Unknown' } | Select-Object Status, Class, FriendlyName, Problem)
} catch {
  $bad = @(Get-CimInstance Win32_PnPEntity | Where-Object { $_.ConfigManagerErrorCode -ne 0 } |
    Select-Object @{Name='Status';Expression={'Error'}}, Class,
                  @{Name='FriendlyName';Expression={$_.Name}},
                  @{Name='Problem';Expression={$_.ConfigManagerErrorCode}})
}
$drivers = @()
try {
  $drivers = @(Get-CimInstance Win32_PnPSignedDriver |
    Where-Object { $_.DeviceName -and $_.DeviceClass -in @('DISPLAY','NET','SYSTEM','HDC','DISKDRIVE','USB','AUDIO') } |
    Select-Object DeviceName, DriverProviderName, DriverVersion, DriverDate, DeviceClass |
    Sort-Object DeviceName -Unique | Select-Object -First 60)
} catch { $drivers = @() }
[PSCustomObject]@{ bad = $bad; drivers = $drivers }
'''


# ------------------------------ 通用工具函数 ------------------------------


def is_admin():
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def run_powershell(command, timeout=PS_TIMEOUT):
    prefix = "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8;"
    try:
        completed = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", prefix + command],
            capture_output=True,
            timeout=timeout,
            creationflags=CREATE_NO_WINDOW,
        )
        out = completed.stdout or b""
        return out.decode("utf-8", errors="replace").lstrip("\ufeff").strip()
    except Exception:
        return ""


def run_ps_json(script, timeout=PS_TIMEOUT):
    wrapped = (
        "$ErrorActionPreference='SilentlyContinue';"
        "$__json = & { " + script + " } | ConvertTo-Json -Depth 5 -Compress;"
        "if ($null -eq $__json) { '' } else { "
        "[Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($__json)) }"
    )
    text = run_powershell(wrapped, timeout=timeout)
    if not text:
        return None
    text = "".join(text.split())
    try:
        return json.loads(base64.b64decode(text).decode("utf-8", errors="replace"))
    except Exception:
        return None


def as_list(value):
    if isinstance(value, dict):
        return [value]
    if isinstance(value, list):
        return [x for x in value if isinstance(x, dict)]
    return []


def first_value(items, key, default="未知"):
    for item in items:
        value = item.get(key)
        if value not in (None, ""):
            return str(value).strip()
    return default


def to_gb(num_bytes):
    try:
        n = float(num_bytes)
        return "%.1f GB" % (n / (1024.0 ** 3)) if n > 0 else "未知"
    except (TypeError, ValueError):
        return "未知"


def fmt_date(value):
    if not value:
        return "未知"
    s = str(value).strip()
    m = re.search(r"Date\((-?\d+)", s)
    if m:
        try:
            return datetime.fromtimestamp(int(m.group(1)) / 1000.0).strftime("%Y-%m-%d")
        except Exception:
            pass
    if re.match(r"^\d{14}", s):
        return "%s-%s-%s" % (s[0:4], s[4:6], s[6:8])
    if re.match(r"^\d{4}-\d{2}-\d{2}", s):
        return s[:10]
    return s


def identify_brand(manufacturer):
    text = (manufacturer or "").upper()
    for key, keywords in BRAND_KEYWORDS:
        if any(k in text for k in keywords):
            return key
    return None


# ------------------------------ 数据采集 ------------------------------


def collect_hardware():
    raw = run_ps_json(HW_SCRIPT, timeout=35)
    if not isinstance(raw, dict):
        return None
    board = as_list(raw.get("board"))
    mem = as_list(raw.get("mem"))
    cs = as_list(raw.get("cs"))
    board_mfg = first_value(board, "Manufacturer", "")
    board_product = first_value(board, "Product", "未知")
    mem_total = 0
    for item in mem:
        try:
            mem_total += int(item.get("Capacity") or 0)
        except (TypeError, ValueError):
            pass
    if mem_total == 0:
        for item in cs:
            try:
                mem_total = int(item.get("TotalPhysicalMemory") or 0)
                break
            except (TypeError, ValueError):
                pass
    return {
        "cpu": as_list(raw.get("cpu")),
        "board": board,
        "bios": as_list(raw.get("bios")),
        "mem": mem,
        "cs": cs,
        "disk": as_list(raw.get("disk")),
        "gpu": as_list(raw.get("gpu")),
        "os": as_list(raw.get("os")),
        "board_manufacturer": board_mfg,
        "board_product": board_product,
        "brand_key": identify_brand(board_mfg),
        "mem_total": mem_total,
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def collect_drivers():
    raw = run_ps_json(DRIVER_SCRIPT, timeout=45)
    if not isinstance(raw, dict):
        return None
    return {
        "bad": as_list(raw.get("bad")),
        "drivers": as_list(raw.get("drivers")),
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


# ------------------------------ 硬件/驱动文本 ------------------------------


def format_hardware_text(data):
    if not data:
        return "硬件信息采集失败：未能从 PowerShell 获取到数据。\n请确认系统为 Windows 且 PowerShell 可用，或尝试右键“以管理员身份运行”。"
    lines = ["================ 硬件信息 ================", "采集时间：" + data["time"], "管理员权限：" + ("已提升" if is_admin() else "未提升")]
    lines += ["", "[CPU]"]
    if data["cpu"]:
        c = data["cpu"][0]
        lines.append("  型号：" + str(c.get("Name") or "未知").strip())
        lines.append("  物理核心：%s    逻辑线程：%s" % (c.get("NumberOfCores", "未知"), c.get("NumberOfLogicalProcessors", "未知")))
        try:
            mhz = float(c.get("MaxClockSpeed") or 0)
            if mhz:
                lines.append("  最大频率：%.2f GHz" % (mhz / 1000.0))
        except (TypeError, ValueError):
            pass
    else:
        lines.append("  未获取到 CPU 信息")
    lines += ["", "[主板]", "  厂商：" + (data["board_manufacturer"] or "未知"), "  型号：" + (data["board_product"] or "未知")]
    if data["brand_key"] in BIOS_SUPPORT:
        lines.append("  BIOS 辅助：支持（%s）" % BIOS_SUPPORT[data["brand_key"]]["label"])
    else:
        lines.append("  BIOS 辅助：暂未收录该主板品牌的官网支持入口")
    lines += ["", "[BIOS]"]
    if data["bios"]:
        b = data["bios"][0]
        lines.append("  版本：" + str(b.get("SMBIOSBIOSVersion") or "未知").strip())
        lines.append("  发布日期：" + fmt_date(b.get("ReleaseDate")))
    else:
        lines.append("  未获取到 BIOS 信息")
    lines += ["", "[内存]", "  总容量：" + (to_gb(data["mem_total"]) if data["mem_total"] else "未知"), "  内存条数：%d" % len(data["mem"])]
    for m in data["mem"]:
        parts = [to_gb(m.get("Capacity")), str(m.get("Speed") or "?").strip() + " MHz", str(m.get("Manufacturer") or "未知厂商").strip(), str(m.get("DeviceLocator") or "").strip()]
        lines.append("    - " + " | ".join([p for p in parts if p]))
    lines += ["", "[硬盘]"]
    if data["disk"]:
        for d in data["disk"]:
            lines.append("  - %s | %s | %s" % (str(d.get("Model") or "未知型号").strip(), to_gb(d.get("Size")), str(d.get("InterfaceType") or "接口未知").strip()))
    else:
        lines.append("  未获取到硬盘信息")
    lines += ["", "[显卡]"]
    if data["gpu"]:
        for g in data["gpu"]:
            lines.append("  - %s | 驱动版本 %s" % (str(g.get("Name") or "未知显卡").strip(), str(g.get("DriverVersion") or "未知").strip()))
    else:
        lines.append("  未获取到显卡信息")
    lines += ["", "[操作系统]"]
    if data["os"]:
        o = data["os"][0]
        lines.append("  %s | 版本 %s | Build %s | %s" % (str(o.get("Caption") or "未知").strip(), o.get("Version") or "未知", o.get("BuildNumber") or "未知", o.get("OSArchitecture") or "未知"))
    else:
        lines.append("  未获取到系统信息")
    lines += ["", "提示：BIOS 更新需使用官方工具手动操作，本工具不会自动刷写 BIOS；", "      驱动更新请通过 NVIDIA / Intel / AMD 等官网手动下载安装。"]
    return "\n".join(lines)


def format_driver_text(data):
    if not data:
        return "驱动检测失败：未能从 PowerShell 获取到数据。\n请确认系统为 Windows 且 PowerShell 可用。"
    lines = ["================ 驱动状态 ================", "采集时间：" + data["time"], ""]
    bad = data["bad"]
    if bad:
        lines.append("[异常设备] 共 %d 个（已忽略未连接的 Unknown 设备）" % len(bad))
        for d in bad[:30]:
            problem = d.get("Problem")
            extra = "" if problem in (None, "", 0, "0") else "（Problem %s）" % problem
            lines.append("  - [%s] %s / %s%s" % (str(d.get("Status") or "Unknown").strip(), str(d.get("Class") or "-").strip(), str(d.get("FriendlyName") or "未知设备").strip(), extra))
        if len(bad) > 30:
            lines.append("  ... 其余 %d 个略" % (len(bad) - 30))
    else:
        lines.append("[异常设备] 未发现状态异常的设备（全部 OK）")
    lines.append("")
    drivers = data["drivers"]
    if drivers:
        lines.append("[关键设备驱动版本]（共 %d 条）" % len(drivers))
        for d in drivers:
            lines.append("  [%s] %s | %s | 版本 %s | %s" % (str(d.get("DeviceClass") or "-").strip(), str(d.get("DeviceName") or "未知设备").strip(), str(d.get("DriverProviderName") or "-").strip(), str(d.get("DriverVersion") or "未知").strip(), fmt_date(d.get("DriverDate"))))
    else:
        lines.append("[关键设备驱动版本] 未获取到")
    lines += ["", "提示：驱动更新请通过 NVIDIA / Intel / AMD 等官方页面手动下载安装；", "      本工具不会自动下载、自动安装任何第三方驱动。"]
    return "\n".join(lines)


# ------------------------------ 价格插件 ------------------------------


def clean_keyword(text):
    """把硬件检测里的长名称清洗成适合搜索的型号。

    例：
    - Intel(R) Core(TM) i5-12400F CPU @ 2.50GHz → i5-12400F
    - AMD Ryzen 7 9800X3D 8-Core Processor → AMD Ryzen 7 9800X3D
    - NVIDIA GeForce RTX 5070 Ti → RTX 5070 Ti
    - Intel(R) Arc(TM) B580 Graphics → Intel Arc B580
    """
    if not text:
        return ""
    s = str(text).strip()
    s = re.sub(r"\(R\)|\(TM\)|®|™", "", s, flags=re.I)
    s = re.sub(r"\bCPU\b|\bProcessor\b", "", s, flags=re.I)
    s = re.sub(r"@\s*[\d.]+\s*GHz", "", s, flags=re.I)
    s = re.sub(r"\s+", " ", s).strip(" -_/")

    # Intel Core Ultra（200 系/后续）
    m = re.search(r"\b(?:Intel\s+)?(?:Core\s+)?Ultra\s+([3579])\s+(\d{3}[A-Z]*)\b", s, re.I)
    if m:
        return "Intel Core Ultra %s %s" % (m.group(1), m.group(2).upper())
    # Intel Core i3/i5/i7/i9
    m = re.search(r"\bi([3579])[-\s]?(\d{4,5}[A-Z]{0,3})\b", s, re.I)
    if m:
        return "i%s-%s" % (m.group(1), m.group(2).upper())
    # AMD Ryzen（含 X3D / G / X / HX 等后缀）
    m = re.search(r"\bRyzen\s+(?:AI\s+)?(?:Max\s+)?(?:PRO\s+)?([3579])\s+(\d{3,4}[A-Z0-9]*)\b", s, re.I)
    if m:
        return "AMD Ryzen %s %s" % (m.group(1), m.group(2).upper())
    # 显卡
    m = re.search(r"\b(RTX|GTX|RX|ARC)\s*([A-Z]?\d{3,4})(?:\s*(Ti|SUPER|XTX|XT|GRE))?\b", s, re.I)
    if m:
        prefix = m.group(1).upper()
        model = m.group(2).upper()
        suffix = (m.group(3) or "").upper()
        if suffix == "TI":
            suffix = "Ti"
        if prefix == "ARC":
            return "Intel Arc %s" % model
        return " ".join(x for x in (prefix, model, suffix) if x)

    m = re.search(r"\b(Ryzen\s+\d+\s+\d+[A-Z0-9]*)\b", s, re.I)
    if m:
        return m.group(1)
    return s[:50]


def is_integrated_gpu(name):
    """识别核显/虚拟显卡，避免拿它们去搜独立显卡价格。"""
    u = (name or "").upper()
    if not u:
        return True
    markers = (
        "MICROSOFT BASIC", "VMWARE", "VBOX", "VIRTUALBOX", "PARALLELS",
        "CITRIX", "REMOTE DISPLAY", "MIRAGE DRIVER", "LLVMPIPE", "DUMMY",
        "UHD GRAPHICS", "IRIS", "HD GRAPHICS", "RAPHAEL",
    )
    if any(x in u for x in markers):
        return True
    if "RADEON" in u and " RX " not in (" " + u + " "):
        return True
    if "INTEL" in u and "GRAPHICS" in u and not re.search(r"\bARC\s+[AB]\d{3}\b", u):
        return True
    return False


def extract_price_items(hardware_data):
    items, seen = [], set()

    def add(category, raw):
        if raw is None:
            return
        text = str(raw).strip()
        if not text or text.lower() in ("unknown", "未知", "to be filled by o.e.m."):
            return
        kw = clean_keyword(text)
        if kw and kw.lower() not in seen:
            seen.add(kw.lower())
            items.append((category, kw))

    if hardware_data.get("cpu"):
        add("CPU", hardware_data["cpu"][0].get("Name"))
    for g in (hardware_data.get("gpu") or [])[:4]:
        name = g.get("Name")
        if not is_integrated_gpu(name):
            add("显卡", name)
    if hardware_data.get("board_product"):
        add("主板", hardware_data.get("board_product"))
    for d in (hardware_data.get("disk") or [])[:4]:
        add("硬盘", d.get("Model"))
    mems = hardware_data.get("mem") or []
    if mems and mems[0].get("PartNumber"):
        part = re.sub(r"\s+", " ", str(mems[0].get("PartNumber")).replace("\x00", "").strip())
        if part and not re.match(r"^(0000|unknown|empty)", part, re.I):
            add("内存", part)
    return items


def build_price_links(keyword):
    kw = urllib.parse.quote(keyword)
    return [
        ("京东", f"https://search.jd.com/Search?keyword={kw}&enc=utf-8"),
        ("淘宝", f"https://s.taobao.com/search?q={kw}"),
        ("拼多多", f"https://mobile.yangkeduo.com/search_result.html?search_key={kw}"),
        ("中关村在线", f"https://search.zol.com.cn/s/all.php?kword={kw}"),
    ]


def _load_price_cache():
    try:
        if os.path.exists(CACHE_FILE):
            with open(CACHE_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return {}


def _save_price_cache(cache):
    try:
        with open(CACHE_FILE, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def fetch_zol_reference(keyword, timeout=6):
    url = "https://search.zol.com.cn/s/all.php?kword=" + urllib.parse.quote(keyword)
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0 Safari/537.36",
            "Accept-Language": "zh-CN,zh;q=0.9",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read()
        text = raw.decode("utf-8", errors="ignore")
        if "�" in text[:2000]:
            text = raw.decode("gbk", errors="ignore")
        prices = re.findall(r"[￥¥]\s*(\d{2,6}(?:\.\d{1,2})?)", text) or re.findall(r"price[^>]*>\s*[￥¥]?\s*(\d{2,6}(?:\.\d{1,2})?)", text, re.I)
        if not prices:
            return None
        title_m = re.search(r"<title>(.*?)</title>", text, re.S | re.I)
        title = re.sub(r"\s+", " ", title_m.group(1)).strip() if title_m else keyword
        return {
            "platform": "中关村在线",
            "title": title[:80],
            "price": prices[0],
            "url": url,
            "source": "spider",
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
    except Exception:
        return None


def get_price_report(hardware_data, allow_spider=True):
    items = extract_price_items(hardware_data)
    lines = [
        "================ 配件价格与比价入口 ================",
        "说明：参考价来自公开硬件报价页，抓取失败时自动降级为比价入口。",
        "      不绕过验证码/登录，不自动下单。价格以页面为准。",
        "",
    ]
    if not items:
        lines.append("未从硬件信息中提取到可查询的型号（核显/虚拟显卡会被跳过）。")
        return "\n".join(lines)
    cache = _load_price_cache()
    now = time.time()
    updated = False
    for category, kw in items:
        lines.append(f"[{category}] {kw}")
        ref = None
        entry = cache.get(kw)
        if entry and isinstance(entry, dict):
            if now - float(entry.get("ts", 0)) < CACHE_TTL and entry.get("data"):
                ref = entry["data"]
                lines.append(f"  - 中关村在线参考价：￥{ref.get('price', '未知')}（缓存，采集于 {ref.get('time', '未知')}）")
        if ref is None and allow_spider:
            time.sleep(REQUEST_INTERVAL)
            ref = fetch_zol_reference(kw)
            if ref:
                cache[kw] = {"ts": now, "data": ref}
                updated = True
                lines.append(f"  - 中关村在线参考价：￥{ref.get('price', '未知')}（采集于 {ref.get('time', '未知')}）")
            else:
                lines.append("  - 中关村在线参考价：未抓取到（可能被反爬/改版/超时），请用下方入口")
        elif ref is None:
            lines.append("  - 中关村在线参考价：已关闭抓取")
        for platform, url in build_price_links(kw):
            lines.append(f"  - {platform}比价入口：{url}")
        lines.append("")
    if updated:
        _save_price_cache(cache)
    lines.append("提示：本插件只做价格参考与入口跳转，不会自动购买或下载安装。")
    return "\n".join(lines)


# ------------------------------ 装机数据库（可自行改价/增删） ------------------------------

# CPU 字段：name / socket / tdp(参考功耗 W) / price(参考价) / igpu(是否有核显)
# 保留原版前 6 个型号和原顺序，新增型号追加在后。
SIM_CPUS = [
    {"name": "Intel i3-12100F", "socket": "LGA1700", "tdp": 60, "price": 550, "igpu": False},
    {"name": "Intel i5-12400F", "socket": "LGA1700", "tdp": 65, "price": 750, "igpu": False},
    {"name": "Intel i5-13600KF", "socket": "LGA1700", "tdp": 125, "price": 1500, "igpu": False},
    {"name": "AMD R5 5600", "socket": "AM4", "tdp": 65, "price": 650, "igpu": False},
    {"name": "AMD R5 7500F", "socket": "AM5", "tdp": 65, "price": 1050, "igpu": False},
    {"name": "AMD R7 7800X3D", "socket": "AM5", "tdp": 120, "price": 2500, "igpu": True},
    # Intel LGA1700（12/13/14 代）
    {"name": "Intel i3-12100", "socket": "LGA1700", "tdp": 60, "price": 620, "igpu": True},
    {"name": "Intel i3-13100F", "socket": "LGA1700", "tdp": 60, "price": 650, "igpu": False},
    {"name": "Intel i5-12490F", "socket": "LGA1700", "tdp": 65, "price": 850, "igpu": False},
    {"name": "Intel i5-12600KF", "socket": "LGA1700", "tdp": 125, "price": 1050, "igpu": False},
    {"name": "Intel i5-13400F", "socket": "LGA1700", "tdp": 65, "price": 1000, "igpu": False},
    {"name": "Intel i5-13490F", "socket": "LGA1700", "tdp": 65, "price": 1150, "igpu": False},
    {"name": "Intel i5-14400F", "socket": "LGA1700", "tdp": 65, "price": 1100, "igpu": False},
    {"name": "Intel i5-14600KF", "socket": "LGA1700", "tdp": 125, "price": 1700, "igpu": False},
    {"name": "Intel i7-12700KF", "socket": "LGA1700", "tdp": 125, "price": 1800, "igpu": False},
    {"name": "Intel i7-13700KF", "socket": "LGA1700", "tdp": 125, "price": 2200, "igpu": False},
    {"name": "Intel i7-14700KF", "socket": "LGA1700", "tdp": 253, "price": 3100, "igpu": False},
    {"name": "Intel i9-12900KF", "socket": "LGA1700", "tdp": 241, "price": 1800, "igpu": False},
    {"name": "Intel i9-13900KF", "socket": "LGA1700", "tdp": 253, "price": 3200, "igpu": False},
    {"name": "Intel i9-14900KF", "socket": "LGA1700", "tdp": 253, "price": 3700, "igpu": False},
    # Intel LGA1851（Core Ultra 200S）
    {"name": "Intel Core Ultra 5 225F", "socket": "LGA1851", "tdp": 65, "price": 1100, "igpu": False},
    {"name": "Intel Core Ultra 5 245KF", "socket": "LGA1851", "tdp": 125, "price": 1800, "igpu": False},
    {"name": "Intel Core Ultra 5 245K", "socket": "LGA1851", "tdp": 125, "price": 1900, "igpu": True},
    {"name": "Intel Core Ultra 7 265KF", "socket": "LGA1851", "tdp": 125, "price": 2300, "igpu": False},
    {"name": "Intel Core Ultra 7 265K", "socket": "LGA1851", "tdp": 125, "price": 2400, "igpu": True},
    {"name": "Intel Core Ultra 9 285K", "socket": "LGA1851", "tdp": 125, "price": 3400, "igpu": True},
    # AMD AM4
    {"name": "AMD R3 3200G", "socket": "AM4", "tdp": 65, "price": 350, "igpu": True},
    {"name": "AMD R3 4100", "socket": "AM4", "tdp": 65, "price": 300, "igpu": False},
    {"name": "AMD R5 3600", "socket": "AM4", "tdp": 65, "price": 400, "igpu": False},
    {"name": "AMD R5 4500", "socket": "AM4", "tdp": 65, "price": 350, "igpu": False},
    {"name": "AMD R5 5500", "socket": "AM4", "tdp": 65, "price": 430, "igpu": False},
    {"name": "AMD R5 5600G", "socket": "AM4", "tdp": 65, "price": 650, "igpu": True},
    {"name": "AMD R5 5600X", "socket": "AM4", "tdp": 65, "price": 700, "igpu": False},
    {"name": "AMD R5 5700X", "socket": "AM4", "tdp": 65, "price": 850, "igpu": False},
    {"name": "AMD R7 5700X3D", "socket": "AM4", "tdp": 105, "price": 1000, "igpu": False},
    {"name": "AMD R7 5700G", "socket": "AM4", "tdp": 65, "price": 800, "igpu": True},
    {"name": "AMD R7 5800X3D", "socket": "AM4", "tdp": 105, "price": 1500, "igpu": False},
    # AMD AM5
    {"name": "AMD R5 8400F", "socket": "AM5", "tdp": 65, "price": 800, "igpu": False},
    {"name": "AMD R5 7600", "socket": "AM5", "tdp": 65, "price": 1150, "igpu": True},
    {"name": "AMD R5 9600X", "socket": "AM5", "tdp": 65, "price": 1500, "igpu": True},
    {"name": "AMD R7 7700", "socket": "AM5", "tdp": 65, "price": 1500, "igpu": True},
    {"name": "AMD R7 8700G", "socket": "AM5", "tdp": 65, "price": 1650, "igpu": True},
    {"name": "AMD R7 9700X", "socket": "AM5", "tdp": 65, "price": 2000, "igpu": True},
    {"name": "AMD R7 9800X3D", "socket": "AM5", "tdp": 120, "price": 3300, "igpu": True},
    {"name": "AMD R9 7900X", "socket": "AM5", "tdp": 170, "price": 2300, "igpu": True},
    {"name": "AMD R9 7950X", "socket": "AM5", "tdp": 170, "price": 2900, "igpu": True},
    {"name": "AMD R9 9900X", "socket": "AM5", "tdp": 120, "price": 2600, "igpu": True},
    {"name": "AMD R9 9950X", "socket": "AM5", "tdp": 170, "price": 3800, "igpu": True},
    {"name": "AMD R9 9950X3D", "socket": "AM5", "tdp": 170, "price": 5000, "igpu": True},
]

# 主板字段：name / socket / ram(支持的内存代数列表) / form(MATX、ATX、ITX) / price
# 保留原版前 6 个型号和原顺序，新增型号追加在后。
SIM_BOARDS = [
    {"name": "华硕 H610M-K D4", "socket": "LGA1700", "ram": ["DDR4"], "form": "MATX", "price": 550},
    {"name": "微星 B760M BOMBER D4", "socket": "LGA1700", "ram": ["DDR4"], "form": "MATX", "price": 650},
    {"name": "华硕 B760M-PLUS D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "MATX", "price": 1050},
    {"name": "微星 B550M PRO-VDH", "socket": "AM4", "ram": ["DDR4"], "form": "MATX", "price": 500},
    {"name": "微星 B650M GAMING PLUS", "socket": "AM5", "ram": ["DDR5"], "form": "MATX", "price": 950},
    {"name": "技嘉 B650M AORUS ELITE AX", "socket": "AM5", "ram": ["DDR5"], "form": "MATX", "price": 1350},
    # Intel LGA1700：华硕 / 微星 / 技嘉 / 华擎 / 七彩虹 / 铭瑄
    {"name": "华硕 PRIME B760M-K D4", "socket": "LGA1700", "ram": ["DDR4"], "form": "MATX", "price": 720},
    {"name": "华硕 TUF GAMING B760M-PLUS WIFI D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "MATX", "price": 1250},
    {"name": "华硕 ROG STRIX Z790-A GAMING WIFI II D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "ATX", "price": 2400},
    {"name": "华硕 PRIME Z790-P WIFI D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "ATX", "price": 1500},
    {"name": "微星 MAG B760M MORTAR WIFI II D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "MATX", "price": 1250},
    {"name": "微星 PRO Z790-P II D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "ATX", "price": 1400},
    {"name": "微星 MPG Z790 CARBON WIFI D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "ATX", "price": 2800},
    {"name": "微星 MPG B760I EDGE WIFI D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "ITX", "price": 1600},
    {"name": "技嘉 B760M GAMING AC DDR4", "socket": "LGA1700", "ram": ["DDR4"], "form": "MATX", "price": 780},
    {"name": "技嘉 Z790 AORUS ELITE AX D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "ATX", "price": 1900},
    {"name": "华擎 B760M-HDV/M.2 D4", "socket": "LGA1700", "ram": ["DDR4"], "form": "MATX", "price": 650},
    {"name": "华擎 B760M-ITX/D4 WiFi", "socket": "LGA1700", "ram": ["DDR4"], "form": "ITX", "price": 1000},
    {"name": "华擎 Z790 PG Lightning D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "ATX", "price": 1500},
    {"name": "七彩虹 BATTLE-AX B760M-T WIFI D5", "socket": "LGA1700", "ram": ["DDR5"], "form": "MATX", "price": 850},
    {"name": "铭瑄 MS-终结者 B760M D4 WIFI", "socket": "LGA1700", "ram": ["DDR4"], "form": "MATX", "price": 700},
    # Intel LGA1851：Core Ultra 平台
    {"name": "华硕 PRIME B860M-K D5", "socket": "LGA1851", "ram": ["DDR5"], "form": "MATX", "price": 850},
    {"name": "华硕 TUF GAMING Z890-PLUS WIFI D5", "socket": "LGA1851", "ram": ["DDR5"], "form": "ATX", "price": 2100},
    {"name": "华硕 ROG STRIX Z890-A GAMING WIFI D5", "socket": "LGA1851", "ram": ["DDR5"], "form": "ATX", "price": 2500},
    {"name": "微星 PRO B860M-A WIFI D5", "socket": "LGA1851", "ram": ["DDR5"], "form": "MATX", "price": 1100},
    {"name": "微星 PRO Z890-P WIFI D5", "socket": "LGA1851", "ram": ["DDR5"], "form": "ATX", "price": 1700},
    {"name": "微星 MPG Z890I EDGE TI WIFI D5", "socket": "LGA1851", "ram": ["DDR5"], "form": "ITX", "price": 2300},
    {"name": "技嘉 B860M AORUS ELITE WIFI6E D5", "socket": "LGA1851", "ram": ["DDR5"], "form": "MATX", "price": 1300},
    {"name": "技嘉 Z890 AORUS ELITE WIFI D5", "socket": "LGA1851", "ram": ["DDR5"], "form": "ATX", "price": 2100},
    {"name": "华擎 Z890 Pro-A WiFi D5", "socket": "LGA1851", "ram": ["DDR5"], "form": "ATX", "price": 1700},
    {"name": "七彩虹 BATTLE-AX B860M-PLUS WIFI D5", "socket": "LGA1851", "ram": ["DDR5"], "form": "MATX", "price": 800},
    {"name": "铭瑄 终结者 B860M D5 WIFI", "socket": "LGA1851", "ram": ["DDR5"], "form": "MATX", "price": 750},
    # AMD AM4
    {"name": "华硕 PRIME A520M-K", "socket": "AM4", "ram": ["DDR4"], "form": "MATX", "price": 380},
    {"name": "华硕 TUF GAMING B550M-PLUS WIFI II", "socket": "AM4", "ram": ["DDR4"], "form": "MATX", "price": 800},
    {"name": "华硕 TUF GAMING B550-PLUS WIFI II", "socket": "AM4", "ram": ["DDR4"], "form": "ATX", "price": 850},
    {"name": "华硕 ROG STRIX B550-A GAMING", "socket": "AM4", "ram": ["DDR4"], "form": "ATX", "price": 1000},
    {"name": "华硕 ROG STRIX B550-I GAMING", "socket": "AM4", "ram": ["DDR4"], "form": "ITX", "price": 1500},
    {"name": "微星 A520M-A PRO", "socket": "AM4", "ram": ["DDR4"], "form": "MATX", "price": 350},
    {"name": "微星 MAG B550M MORTAR WIFI", "socket": "AM4", "ram": ["DDR4"], "form": "MATX", "price": 800},
    {"name": "微星 MAG B550 TOMAHAWK MAX WIFI", "socket": "AM4", "ram": ["DDR4"], "form": "ATX", "price": 950},
    {"name": "技嘉 B550M AORUS ELITE", "socket": "AM4", "ram": ["DDR4"], "form": "MATX", "price": 650},
    {"name": "七彩虹 CVN B550M GAMING FROZEN V14", "socket": "AM4", "ram": ["DDR4"], "form": "MATX", "price": 600},
    {"name": "铭瑄 终结者 B550M", "socket": "AM4", "ram": ["DDR4"], "form": "MATX", "price": 450},
    # AMD AM5
    {"name": "华硕 PRIME A620M-K", "socket": "AM5", "ram": ["DDR5"], "form": "MATX", "price": 600},
    {"name": "华硕 TUF GAMING B650M-PLUS WIFI", "socket": "AM5", "ram": ["DDR5"], "form": "MATX", "price": 1400},
    {"name": "华硕 ROG STRIX B650E-F GAMING WIFI", "socket": "AM5", "ram": ["DDR5"], "form": "ATX", "price": 1900},
    {"name": "华硕 ROG STRIX B650E-I GAMING WIFI", "socket": "AM5", "ram": ["DDR5"], "form": "ITX", "price": 2200},
    {"name": "华硕 ROG STRIX X670E-A GAMING WIFI", "socket": "AM5", "ram": ["DDR5"], "form": "ATX", "price": 2800},
    {"name": "华硕 TUF GAMING X870-PLUS WIFI", "socket": "AM5", "ram": ["DDR5"], "form": "ATX", "price": 2100},
    {"name": "微星 PRO A620M-E", "socket": "AM5", "ram": ["DDR5"], "form": "MATX", "price": 550},
    {"name": "微星 MAG B650 TOMAHAWK WIFI", "socket": "AM5", "ram": ["DDR5"], "form": "ATX", "price": 1400},
    {"name": "微星 MPG X670E CARBON WIFI", "socket": "AM5", "ram": ["DDR5"], "form": "ATX", "price": 3200},
    {"name": "微星 MPG B650I EDGE WIFI", "socket": "AM5", "ram": ["DDR5"], "form": "ITX", "price": 1800},
    {"name": "微星 MPG X870E CARBON WIFI", "socket": "AM5", "ram": ["DDR5"], "form": "ATX", "price": 3600},
    {"name": "技嘉 B650E AORUS ELITE X AX ICE", "socket": "AM5", "ram": ["DDR5"], "form": "ATX", "price": 1800},
    {"name": "技嘉 X870 AORUS ELITE WIFI7", "socket": "AM5", "ram": ["DDR5"], "form": "ATX", "price": 2200},
    {"name": "华擎 B650M-HDV/M.2", "socket": "AM5", "ram": ["DDR5"], "form": "MATX", "price": 750},
    {"name": "七彩虹 BATTLE-AX B650M-PLUS WIFI V15", "socket": "AM5", "ram": ["DDR5"], "form": "MATX", "price": 800},
]

# 内存字段：name / type / capacity(GB) / sticks(条数) / price
# 保留原版前 4 个型号和原顺序，新增品牌/规格追加在后。
SIM_RAMS = [
    # 规格参考价 4 条在下，其余为 2026-12 电商在售的具体品牌/系列型号；带 brand/series 供价格库展示。
    {"name": "DDR4 16G (8Gx2) 3200", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 580, "series": "规格参考价"},
    {"name": "DDR4 32G (16Gx2) 3200", "type": "DDR4", "capacity": 32, "sticks": 2, "price": 1200, "series": "规格参考价"},
    {"name": "DDR5 16G (8Gx2) 6000", "type": "DDR5", "capacity": 16, "sticks": 2, "price": 1130, "series": "规格参考价"},
    {"name": "DDR5 32G (16Gx2) 6000", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 2950, "series": "规格参考价"},
    {"name": "七彩虹 战斧 DDR4 3200 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 560, "brand": "七彩虹", "series": "战斧"},
    {"name": "光威 天策 DDR4 3200 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 699, "brand": "光威", "series": "天策"},
    {"name": "佰维 锐影战神 HW100 DDR4 3200 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 599, "brand": "佰维", "series": "锐影战神 HW100"},
    {"name": "金百达 银爵 DDR4 3200 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 669, "brand": "金百达", "series": "银爵 C16"},
    {"name": "金士顿 FURY Beast DDR4 3200 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 1599, "brand": "金士顿", "series": "FURY Beast"},
    {"name": "威刚 XPG 龙耀 D35G DDR4 3200 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 690, "brand": "威刚", "series": "XPG 龙耀 D35G"},
    {"name": "美商海盗船 复仇者 LPX DDR4 3200 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 700, "brand": "海盗船", "series": "复仇者 LPX"},
    {"name": "十铨 火神Z DDR4 3200 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 699, "brand": "十铨", "series": "火神Z"},
    {"name": "芝奇 Ripjaws V DDR4 3600 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 740, "brand": "芝奇", "series": "Ripjaws V"},
    {"name": "铭瑄 白猎鹰 DDR4 3200 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 439, "brand": "铭瑄", "series": "白猎鹰"},
    {"name": "金百达 黑爵 DDR4 3600 16G×2 (32G)", "type": "DDR4", "capacity": 32, "sticks": 2, "price": 1090, "brand": "金百达", "series": "黑爵"},
    {"name": "金百达 银爵 DDR4 3600 16G×2 (32G)", "type": "DDR4", "capacity": 32, "sticks": 2, "price": 1250, "brand": "金百达", "series": "银爵 C18"},
    {"name": "金士顿 FURY Beast DDR4 3600 16G×2 (32G)", "type": "DDR4", "capacity": 32, "sticks": 2, "price": 2499, "brand": "金士顿", "series": "FURY Beast"},
    {"name": "芝奇 Ripjaws V DDR4 3600 16G×2 (32G)", "type": "DDR4", "capacity": 32, "sticks": 2, "price": 1320, "brand": "芝奇", "series": "Ripjaws V"},
    {"name": "美商海盗船 复仇者 LPX DDR4 3600 16G×2 (32G)", "type": "DDR4", "capacity": 32, "sticks": 2, "price": 1340, "brand": "海盗船", "series": "复仇者 LPX"},
    {"name": "光威 天策 DDR4 3200 32G×2 (64G)", "type": "DDR4", "capacity": 64, "sticks": 2, "price": 2400, "brand": "光威", "series": "天策"},
    {"name": "金士顿 FURY Beast DDR4 3200 32G×2 (64G)", "type": "DDR4", "capacity": 64, "sticks": 2, "price": 2520, "brand": "金士顿", "series": "FURY Beast"},
    {"name": "宏碁掠夺者 Pallas II 凌霜 DDR5 6000 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 1599, "brand": "宏碁", "series": "掠夺者 Pallas II 凌霜"},
    {"name": "英睿达 Pro DDR5 5600 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 2800, "brand": "英睿达", "series": "Pro"},
    {"name": "光威 神武 DDR5 6000 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 2860, "brand": "光威", "series": "神武"},
    {"name": "金士顿 FURY Beast DDR5 5600 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 2900, "brand": "金士顿", "series": "FURY Beast"},
    {"name": "金士顿 FURY Beast DDR5 6000 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 2980, "brand": "金士顿", "series": "FURY Beast"},
    {"name": "科赋 炎龙V DDR5 6000 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 2999, "brand": "科赋", "series": "炎龙V"},
    {"name": "威刚 XPG 龙耀 LANCER BLADE DDR5 6000 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 3010, "brand": "威刚", "series": "XPG 龙耀 LANCER BLADE"},
    {"name": "宏碁掠夺者 Hermes DDR5 6000 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 3060, "brand": "宏碁", "series": "掠夺者 Hermes 冰刃"},
    {"name": "美商海盗船 复仇者 DDR5 6000 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 3070, "brand": "海盗船", "series": "复仇者"},
    {"name": "金百达 银爵 DDR5 6000 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 3200, "brand": "金百达", "series": "银爵 C36"},
    {"name": "芝奇 幻锋戟 DDR5 6400 16G×2 (32G)", "type": "DDR5", "capacity": 32, "sticks": 2, "price": 3280, "brand": "芝奇", "series": "幻锋戟"},
    {"name": "威刚 XPG 龙耀 D300 DDR5 6000 8G×2 (16G)", "type": "DDR5", "capacity": 16, "sticks": 2, "price": 1100, "brand": "威刚", "series": "XPG 龙耀 D300"},
    {"name": "金士顿 FURY Beast DDR5 6000 8G×2 (16G)", "type": "DDR5", "capacity": 16, "sticks": 2, "price": 1140, "brand": "金士顿", "series": "FURY Beast"},
    {"name": "光威 神武 DDR5 6000 24G×2 (48G)", "type": "DDR5", "capacity": 48, "sticks": 2, "price": 4000, "brand": "光威", "series": "神武"},
    {"name": "金士顿 FURY Beast DDR5 6000 24G×2 (48G)", "type": "DDR5", "capacity": 48, "sticks": 2, "price": 4150, "brand": "金士顿", "series": "FURY Beast"},
    {"name": "美商海盗船 复仇者 DDR5 6000 32G×2 (64G)", "type": "DDR5", "capacity": 64, "sticks": 2, "price": 5600, "brand": "海盗船", "series": "复仇者"},
    {"name": "芝奇 幻锋戟 DDR5 6400 32G×2 (64G)", "type": "DDR5", "capacity": 64, "sticks": 2, "price": 5980, "brand": "芝奇", "series": "幻锋戟"},
]

# 显卡字段：name / tdp(参考功耗 W) / length(参考长度 mm) / price / tags(预算生成器用途标签)
# 保留原版前 10 项及顺序，新增型号追加在后；价格为模拟参考值。
SIM_GPUS = [
    {"name": "核显（无独显）", "tdp": 0, "length": 0, "price": 0, "tags": ["办公/家用"]},
    {"name": "RX 6500XT", "tdp": 75, "length": 200, "price": 950, "tags": ["办公/家用", "网游/竞技"]},
    {"name": "RX 6600", "tdp": 132, "length": 220, "price": 1400, "tags": ["网游/竞技", "主流3A游戏"]},
    {"name": "RTX 4060", "tdp": 115, "length": 240, "price": 2100, "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "RX 6750GRE 10G", "tdp": 170, "length": 280, "price": 2200, "tags": ["主流3A游戏", "2K高刷游戏"]},
    {"name": "RTX 4060 Ti 8G", "tdp": 160, "length": 250, "price": 2900, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RX 7700XT", "tdp": 245, "length": 300, "price": 3200, "tags": ["主流3A游戏", "2K高刷游戏"]},
    {"name": "RTX 4070 Super", "tdp": 220, "length": 310, "price": 4500, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RX 7800XT", "tdp": 263, "length": 320, "price": 3700, "tags": ["主流3A游戏", "2K高刷游戏"]},
    {"name": "RTX 4080 Super", "tdp": 320, "length": 340, "price": 8000, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    # NVIDIA 新增
    {"name": "RTX 3050 6G", "tdp": 70, "length": 200, "price": 1250, "tags": ["办公/家用", "网游/竞技"]},
    {"name": "RTX 3060 12G", "tdp": 170, "length": 242, "price": 1850, "tags": ["网游/竞技", "主流3A游戏", "视频剪辑/生产力"]},
    {"name": "RTX 4060 Ti 16G", "tdp": 165, "length": 250, "price": 3400, "tags": ["主流3A游戏", "2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RTX 4070 12G", "tdp": 200, "length": 244, "price": 4000, "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "RTX 4070 Ti Super 16G", "tdp": 285, "length": 305, "price": 6200, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RTX 4090 24G", "tdp": 450, "length": 336, "price": 13500, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RTX 5060 8G", "tdp": 145, "length": 230, "price": 2400, "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "RTX 5060 Ti 8G", "tdp": 180, "length": 240, "price": 3100, "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "RTX 5060 Ti 16G", "tdp": 180, "length": 240, "price": 3700, "tags": ["主流3A游戏", "2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RTX 5070 12G", "tdp": 250, "length": 242, "price": 4800, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RTX 5070 Ti 16G", "tdp": 300, "length": 304, "price": 7000, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RTX 5080 16G", "tdp": 360, "length": 304, "price": 9500, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RTX 5090 32G", "tdp": 575, "length": 304, "price": 22000, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    # AMD 新增
    {"name": "RX 6650XT", "tdp": 180, "length": 235, "price": 1700, "tags": ["网游/竞技", "主流3A游戏"]},
    {"name": "RX 6750GRE 12G", "tdp": 230, "length": 300, "price": 2500, "tags": ["主流3A游戏", "2K高刷游戏"]},
    {"name": "RX 7600 8G", "tdp": 165, "length": 240, "price": 1900, "tags": ["网游/竞技", "主流3A游戏"]},
    {"name": "RX 7900GRE", "tdp": 260, "length": 280, "price": 4200, "tags": ["2K高刷游戏"]},
    {"name": "RX 7900XT", "tdp": 315, "length": 300, "price": 5200, "tags": ["2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "RX 7900XTX", "tdp": 355, "length": 320, "price": 6800, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RX 9060XT 8G", "tdp": 150, "length": 240, "price": 2400, "tags": ["主流3A游戏", "2K高刷游戏"]},
    {"name": "RX 9060XT 16G", "tdp": 160, "length": 240, "price": 3000, "tags": ["主流3A游戏", "2K高刷游戏", "AI入门/本地模型"]},
    {"name": "RX 9070 GRE 12G", "tdp": 220, "length": 300, "price": 3800, "tags": ["主流3A游戏", "2K高刷游戏"]},
    {"name": "RX 9070 16G", "tdp": 220, "length": 300, "price": 4400, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "RX 9070XT 16G", "tdp": 304, "length": 320, "price": 5200, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    # Intel Arc
    {"name": "Intel Arc A580 8G", "tdp": 185, "length": 267, "price": 1300, "tags": ["网游/竞技", "主流3A游戏"]},
    {"name": "Intel Arc A750 8G", "tdp": 225, "length": 280, "price": 1600, "tags": ["网游/竞技", "主流3A游戏", "视频剪辑/生产力"]},
    {"name": "Intel Arc A770 16G", "tdp": 225, "length": 280, "price": 2100, "tags": ["主流3A游戏", "视频剪辑/生产力"]},
    {"name": "Intel Arc B570 10G", "tdp": 150, "length": 250, "price": 1600, "tags": ["网游/竞技", "主流3A游戏"]},
    {"name": "Intel Arc B580 12G", "tdp": 190, "length": 270, "price": 2000, "tags": ["主流3A游戏", "视频剪辑/生产力", "AI入门/本地模型"]},
]



# ------------------------------ 具体在售非公版型号（每个名字单独一条、单独参考价） ------------------------------
# 上面是芯片型号，下面是电商实际在售的品牌 + 芯片 + 系列具体型号。
# brand / series / chip 用于价格库的品牌、系列列和比价搜索词；价格可在 prices.json 里逐款改。
SIM_GPU_SKUS = [
    {"name": '蓝宝石 RX 6500XT 白金', "chip": 'RX 6500XT', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 75, "length": 195, "price": 1300, "tags": ['办公/家用', '网游/竞技']},
    {"name": '讯景 RX 6500XT 雪狼', "chip": 'RX 6500XT', "brand": '讯景', "series": '雪狼', "tdp": 75, "length": 200, "price": 1300, "tags": ['办公/家用', '网游/竞技']},
    {"name": '华硕 RX 6500XT 雪豹', "chip": 'RX 6500XT', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 75, "length": 195, "price": 1380, "tags": ['办公/家用', '网游/竞技']},
    {"name": '华擎 RX 6500XT 钢铁传奇', "chip": 'RX 6500XT', "brand": '华擎', "series": '钢铁传奇 Steel Legend', "tdp": 80, "length": 210, "price": 1380, "tags": ['办公/家用', '网游/竞技']},
    {"name": '技嘉 RX 6500XT 魔鹰', "chip": 'RX 6500XT', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 85, "length": 220, "price": 1450, "tags": ['办公/家用', '网游/竞技']},
    {"name": '撼讯 RX 6600 红魔', "chip": 'RX 6600', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 147, "length": 245, "price": 2500, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '华硕 RX 6600 雪豹', "chip": 'RX 6600', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 132, "length": 215, "price": 2150, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '华擎 RX 6600 钢铁传奇', "chip": 'RX 6600', "brand": '华擎', "series": '钢铁传奇 Steel Legend', "tdp": 137, "length": 230, "price": 2150, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '技嘉 RX 6600 魔鹰', "chip": 'RX 6600', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 142, "length": 240, "price": 2300, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '讯景 RX 6600 黑狼', "chip": 'RX 6600', "brand": '讯景', "series": '黑狼', "tdp": 132, "length": 220, "price": 2000, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '华硕 RTX 4060 雪豹', "chip": 'RTX 4060', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 115, "length": 230, "price": 3350, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '影驰 RTX 4060 金属大师', "chip": 'RTX 4060', "brand": '影驰', "series": '金属大师 METAL TOP', "tdp": 115, "length": 235, "price": 3350, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '微星 RTX 4060 万图师', "chip": 'RTX 4060', "brand": '微星', "series": '万图师 VENTUS', "tdp": 115, "length": 240, "price": 3200, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '微星 RTX 4060 魔龙', "chip": 'RTX 4060', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 130, "length": 265, "price": 3700, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '华硕 RTX 4060 ROG 猛禽', "chip": 'RTX 4060', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 135, "length": 270, "price": 4000, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 4060 iGame Ultra', "chip": 'RTX 4060', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 125, "length": 255, "price": 3500, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 4060 魔鹰', "chip": 'RTX 4060', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 125, "length": 260, "price": 3500, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '索泰 RTX 4060 X-GAMING', "chip": 'RTX 4060', "brand": '索泰', "series": 'X-GAMING', "tdp": 115, "length": 240, "price": 3350, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '盈通 RX 6750GRE 樱瞳花嫁 10G', "chip": 'RX 6750GRE 10G', "brand": '盈通', "series": '樱瞳花嫁', "tdp": 175, "length": 290, "price": 3500, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '蓝宝石 RX 6750GRE 极地 10G', "chip": 'RX 6750GRE 10G', "brand": '蓝宝石', "series": '极地 PURE', "tdp": 175, "length": 290, "price": 3500, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '华硕 RX 6750GRE TUF GAMING 10G', "chip": 'RX 6750GRE 10G', "brand": '华硕', "series": 'TUF GAMING 电竞特工', "tdp": 180, "length": 300, "price": 3500, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '华擎 RX 6750GRE 挑战者 10G', "chip": 'RX 6750GRE 10G', "brand": '华擎', "series": '挑战者 Challenger', "tdp": 170, "length": 275, "price": 3200, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '华擎 RX 6750GRE 幻影电竞 10G', "chip": 'RX 6750GRE 10G', "brand": '华擎', "series": '幻影电竞 Phantom Gaming', "tdp": 180, "length": 295, "price": 3500, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '华硕 RTX 4060 Ti 雪豹 8G', "chip": 'RTX 4060 Ti 8G', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 160, "length": 240, "price": 4450, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '影驰 RTX 4060 Ti 金属大师 8G', "chip": 'RTX 4060 Ti 8G', "brand": '影驰', "series": '金属大师 METAL TOP', "tdp": 160, "length": 245, "price": 4450, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 4060 Ti 万图师 8G', "chip": 'RTX 4060 Ti 8G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 160, "length": 250, "price": 4200, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 4060 Ti 魔龙 8G', "chip": 'RTX 4060 Ti 8G', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 175, "length": 275, "price": 5100, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 4060 Ti ROG 猛禽 8G', "chip": 'RTX 4060 Ti 8G', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 180, "length": 280, "price": 5700, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 4060 Ti iGame Ultra 8G', "chip": 'RTX 4060 Ti 8G', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 170, "length": 265, "price": 4700, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 4060 Ti 魔鹰 8G', "chip": 'RTX 4060 Ti 8G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 170, "length": 270, "price": 4700, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '索泰 RTX 4060 Ti X-GAMING 8G', "chip": 'RTX 4060 Ti 8G', "brand": '索泰', "series": 'X-GAMING', "tdp": 160, "length": 250, "price": 4450, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '讯景 RX 7700XT 凤凰', "chip": 'RX 7700XT', "brand": '讯景', "series": '凤凰 MERC', "tdp": 260, "length": 325, "price": 5300, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '技嘉 RX 7700XT 雪鹰', "chip": 'RX 7700XT', "brand": '技嘉', "series": '雪鹰 AERO OC', "tdp": 255, "length": 315, "price": 4900, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '盈通 RX 7700XT 大地之神', "chip": 'RX 7700XT', "brand": '盈通', "series": '大地之神', "tdp": 245, "length": 300, "price": 4650, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '蓝宝石 RX 7700XT 超白金', "chip": 'RX 7700XT', "brand": '蓝宝石', "series": '超白金 NITRO+', "tdp": 260, "length": 325, "price": 5300, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '蓝宝石 RX 7700XT 白金', "chip": 'RX 7700XT', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 245, "length": 295, "price": 4400, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '影驰 RTX 4070 Super 金属大师', "chip": 'RTX 4070 Super', "brand": '影驰', "series": '金属大师 METAL TOP', "tdp": 220, "length": 305, "price": 6750, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 4070 Super 万图师', "chip": 'RTX 4070 Super', "brand": '微星', "series": '万图师 VENTUS', "tdp": 220, "length": 310, "price": 6500, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 4070 Super 魔龙', "chip": 'RTX 4070 Super', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 235, "length": 335, "price": 7400, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 4070 Super ROG 猛禽', "chip": 'RTX 4070 Super', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 240, "length": 340, "price": 8000, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 4070 Super iGame Ultra', "chip": 'RTX 4070 Super', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 230, "length": 325, "price": 7000, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 4070 Super 魔鹰', "chip": 'RTX 4070 Super', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 230, "length": 330, "price": 7000, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '索泰 RTX 4070 Super X-GAMING', "chip": 'RTX 4070 Super', "brand": '索泰', "series": 'X-GAMING', "tdp": 220, "length": 310, "price": 6750, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '铭瑄 RTX 4070 Super 终结者', "chip": 'RTX 4070 Super', "brand": '铭瑄', "series": '终结者', "tdp": 220, "length": 300, "price": 6500, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '撼讯 RX 7800XT 红魔', "chip": 'RX 7800XT', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 278, "length": 345, "price": 6100, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '华硕 RX 7800XT 雪豹', "chip": 'RX 7800XT', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 263, "length": 315, "price": 5450, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '华擎 RX 7800XT 钢铁传奇', "chip": 'RX 7800XT', "brand": '华擎', "series": '钢铁传奇 Steel Legend', "tdp": 268, "length": 330, "price": 5450, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '技嘉 RX 7800XT 魔鹰', "chip": 'RX 7800XT', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 273, "length": 340, "price": 5700, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '讯景 RX 7800XT 黑狼', "chip": 'RX 7800XT', "brand": '讯景', "series": '黑狼', "tdp": 263, "length": 320, "price": 5200, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '微星 RTX 4080 Super 万图师', "chip": 'RTX 4080 Super', "brand": '微星', "series": '万图师 VENTUS', "tdp": 320, "length": 340, "price": 11000, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 4080 Super 魔龙', "chip": 'RTX 4080 Super', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 335, "length": 360, "price": 12600, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 4080 Super ROG 猛禽', "chip": 'RTX 4080 Super', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 340, "length": 360, "price": 13800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 4080 Super iGame Ultra', "chip": 'RTX 4080 Super', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 330, "length": 355, "price": 11800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 4080 Super 魔鹰', "chip": 'RTX 4080 Super', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 330, "length": 360, "price": 11800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 3050 iGame Ultra 6G', "chip": 'RTX 3050 6G', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 80, "length": 215, "price": 1850, "tags": ['办公/家用', '网游/竞技']},
    {"name": '技嘉 RTX 3050 魔鹰 6G', "chip": 'RTX 3050 6G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 80, "length": 220, "price": 1850, "tags": ['办公/家用', '网游/竞技']},
    {"name": '索泰 RTX 3050 X-GAMING 6G', "chip": 'RTX 3050 6G', "brand": '索泰', "series": 'X-GAMING', "tdp": 70, "length": 200, "price": 1780, "tags": ['办公/家用', '网游/竞技']},
    {"name": '耕升 RTX 3050 追风 6G', "chip": 'RTX 3050 6G', "brand": '耕升', "series": '追风', "tdp": 70, "length": 195, "price": 1700, "tags": ['办公/家用', '网游/竞技']},
    {"name": '铭瑄 RTX 3050 终结者 6G', "chip": 'RTX 3050 6G', "brand": '铭瑄', "series": '终结者', "tdp": 70, "length": 190, "price": 1700, "tags": ['办公/家用', '网游/竞技']},
    {"name": '技嘉 RTX 3060 魔鹰 12G', "chip": 'RTX 3060 12G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 180, "length": 262, "price": 2900, "tags": ['网游/竞技', '主流3A游戏', '视频剪辑/生产力']},
    {"name": '索泰 RTX 3060 X-GAMING 12G', "chip": 'RTX 3060 12G', "brand": '索泰', "series": 'X-GAMING', "tdp": 170, "length": 242, "price": 2750, "tags": ['网游/竞技', '主流3A游戏', '视频剪辑/生产力']},
    {"name": '耕升 RTX 3060 追风 12G', "chip": 'RTX 3060 12G', "brand": '耕升', "series": '追风', "tdp": 170, "length": 237, "price": 2600, "tags": ['网游/竞技', '主流3A游戏', '视频剪辑/生产力']},
    {"name": '铭瑄 RTX 3060 终结者 12G', "chip": 'RTX 3060 12G', "brand": '铭瑄', "series": '终结者', "tdp": 170, "length": 232, "price": 2600, "tags": ['网游/竞技', '主流3A游戏', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 3060 战斧 12G', "chip": 'RTX 3060 12G', "brand": '七彩虹', "series": '战斧 Battle-Ax', "tdp": 170, "length": 242, "price": 2600, "tags": ['网游/竞技', '主流3A游戏', '视频剪辑/生产力']},
    {"name": '华硕 RTX 4060 Ti 雪豹 16G', "chip": 'RTX 4060 Ti 16G', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 165, "length": 240, "price": 5450, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '影驰 RTX 4060 Ti 金属大师 16G', "chip": 'RTX 4060 Ti 16G', "brand": '影驰', "series": '金属大师 METAL TOP', "tdp": 165, "length": 245, "price": 5450, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 4060 Ti 万图师 16G', "chip": 'RTX 4060 Ti 16G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 165, "length": 250, "price": 5200, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 4060 Ti 魔龙 16G', "chip": 'RTX 4060 Ti 16G', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 180, "length": 275, "price": 6100, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 4060 Ti ROG 猛禽 16G', "chip": 'RTX 4060 Ti 16G', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 185, "length": 280, "price": 6700, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 4060 Ti iGame Ultra 16G', "chip": 'RTX 4060 Ti 16G', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 175, "length": 265, "price": 5700, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 4060 Ti 魔鹰 16G', "chip": 'RTX 4060 Ti 16G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 175, "length": 270, "price": 5700, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '索泰 RTX 4060 Ti X-GAMING 16G', "chip": 'RTX 4060 Ti 16G', "brand": '索泰', "series": 'X-GAMING', "tdp": 165, "length": 250, "price": 5450, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 4070 超龙 12G', "chip": 'RTX 4070 12G', "brand": '微星', "series": '超龙 SUPRIM X', "tdp": 225, "length": 279, "price": 7100, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '华硕 RTX 4070 TUF GAMING 12G', "chip": 'RTX 4070 12G', "brand": '华硕', "series": 'TUF GAMING 电竞特工', "tdp": 210, "length": 264, "price": 6100, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 4070 雪鹰 12G', "chip": 'RTX 4070 12G', "brand": '技嘉', "series": '雪鹰 AERO OC', "tdp": 210, "length": 259, "price": 6100, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 4070 火神 12G', "chip": 'RTX 4070 12G', "brand": '七彩虹', "series": 'iGame 火神 Vulcan', "tdp": 225, "length": 279, "price": 7100, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '影驰 RTX 4070 名人堂 12G', "chip": 'RTX 4070 12G', "brand": '影驰', "series": '名人堂 HOF', "tdp": 220, "length": 274, "price": 7100, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 4070 Ti Super 火神 16G', "chip": 'RTX 4070 Ti Super 16G', "brand": '七彩虹', "series": 'iGame 火神 Vulcan', "tdp": 310, "length": 340, "price": 11300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '影驰 RTX 4070 Ti Super 名人堂 16G', "chip": 'RTX 4070 Ti Super 16G', "brand": '影驰', "series": '名人堂 HOF', "tdp": 305, "length": 335, "price": 11300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '索泰 RTX 4070 Ti Super 天启 16G', "chip": 'RTX 4070 Ti Super 16G', "brand": '索泰', "series": '天启 AMP', "tdp": 295, "length": 325, "price": 10100, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 4070 Ti Super 水神 16G', "chip": 'RTX 4070 Ti Super 16G', "brand": '七彩虹', "series": 'iGame 水神 Neptune', "tdp": 305, "length": 335, "price": 11300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 4070 Ti Super 小雕 16G', "chip": 'RTX 4070 Ti Super 16G', "brand": '技嘉', "series": 'AORUS ELITE 小雕', "tdp": 300, "length": 330, "price": 10100, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 4090 水神 24G', "chip": 'RTX 4090 24G', "brand": '七彩虹', "series": 'iGame 水神 Neptune', "tdp": 470, "length": 360, "price": 21800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 4090 小雕 24G', "chip": 'RTX 4090 24G', "brand": '技嘉', "series": 'AORUS ELITE 小雕', "tdp": 465, "length": 360, "price": 20600, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 4090 万图师 24G', "chip": 'RTX 4090 24G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 450, "length": 336, "price": 19000, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 4090 魔龙 24G', "chip": 'RTX 4090 24G', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 465, "length": 360, "price": 20600, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 4090 ROG 猛禽 24G', "chip": 'RTX 4090 24G', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 470, "length": 360, "price": 21800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5060 雪豹 8G', "chip": 'RTX 5060 8G', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 145, "length": 220, "price": 4699, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '影驰 RTX 5060 金属大师 8G', "chip": 'RTX 5060 8G', "brand": '影驰', "series": '金属大师 METAL TOP', "tdp": 145, "length": 225, "price": 3550, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '微星 RTX 5060 万图师 8G', "chip": 'RTX 5060 8G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 145, "length": 230, "price": 3400, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '微星 RTX 5060 魔龙 8G', "chip": 'RTX 5060 8G', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 160, "length": 255, "price": 3900, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5060 ROG 猛禽 8G', "chip": 'RTX 5060 8G', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 165, "length": 260, "price": 4200, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 5060 iGame Ultra 8G', "chip": 'RTX 5060 8G', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 155, "length": 245, "price": 3700, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 5060 魔鹰 8G', "chip": 'RTX 5060 8G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 155, "length": 250, "price": 3700, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '索泰 RTX 5060 X-GAMING 8G', "chip": 'RTX 5060 8G', "brand": '索泰', "series": 'X-GAMING', "tdp": 145, "length": 230, "price": 3550, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5060 Ti 雪豹 8G', "chip": 'RTX 5060 Ti 8G', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 180, "length": 230, "price": 4650, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '影驰 RTX 5060 Ti 金属大师 8G', "chip": 'RTX 5060 Ti 8G', "brand": '影驰', "series": '金属大师 METAL TOP', "tdp": 180, "length": 235, "price": 4650, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '微星 RTX 5060 Ti 万图师 8G', "chip": 'RTX 5060 Ti 8G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 180, "length": 240, "price": 4699, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '微星 RTX 5060 Ti 魔龙 8G', "chip": 'RTX 5060 Ti 8G', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 195, "length": 265, "price": 5300, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5060 Ti ROG 猛禽 8G', "chip": 'RTX 5060 Ti 8G', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 200, "length": 270, "price": 5900, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 5060 Ti iGame Ultra 8G', "chip": 'RTX 5060 Ti 8G', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 190, "length": 255, "price": 4900, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 5060 Ti 魔鹰 8G', "chip": 'RTX 5060 Ti 8G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 190, "length": 260, "price": 4900, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '索泰 RTX 5060 Ti X-GAMING 8G', "chip": 'RTX 5060 Ti 8G', "brand": '索泰', "series": 'X-GAMING', "tdp": 180, "length": 240, "price": 4650, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5060 Ti 雪豹 16G', "chip": 'RTX 5060 Ti 16G', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 180, "length": 230, "price": 6150, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '影驰 RTX 5060 Ti 金属大师 16G', "chip": 'RTX 5060 Ti 16G', "brand": '影驰', "series": '金属大师 METAL TOP', "tdp": 180, "length": 235, "price": 6150, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5060 Ti 万图师 16G', "chip": 'RTX 5060 Ti 16G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 180, "length": 240, "price": 5900, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5060 Ti 魔龙 16G', "chip": 'RTX 5060 Ti 16G', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 195, "length": 265, "price": 6800, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5060 Ti ROG 猛禽 16G', "chip": 'RTX 5060 Ti 16G', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 200, "length": 270, "price": 7400, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 5060 Ti iGame Ultra 16G', "chip": 'RTX 5060 Ti 16G', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 190, "length": 255, "price": 6400, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 5060 Ti 魔鹰 16G', "chip": 'RTX 5060 Ti 16G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 190, "length": 260, "price": 6400, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '索泰 RTX 5060 Ti X-GAMING 16G', "chip": 'RTX 5060 Ti 16G', "brand": '索泰', "series": 'X-GAMING', "tdp": 180, "length": 240, "price": 6150, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '影驰 RTX 5070 金属大师 12G', "chip": 'RTX 5070 12G', "brand": '影驰', "series": '金属大师 METAL TOP', "tdp": 250, "length": 237, "price": 7250, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5070 万图师 12G', "chip": 'RTX 5070 12G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 250, "length": 242, "price": 7000, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5070 魔龙 12G', "chip": 'RTX 5070 12G', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 265, "length": 267, "price": 7900, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5070 ROG 猛禽 12G', "chip": 'RTX 5070 12G', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 270, "length": 272, "price": 8500, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 5070 iGame Ultra 12G', "chip": 'RTX 5070 12G', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 260, "length": 257, "price": 7500, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 5070 魔鹰 12G', "chip": 'RTX 5070 12G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 260, "length": 262, "price": 7500, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '索泰 RTX 5070 X-GAMING 12G', "chip": 'RTX 5070 12G', "brand": '索泰', "series": 'X-GAMING', "tdp": 250, "length": 242, "price": 7250, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '铭瑄 RTX 5070 终结者 12G', "chip": 'RTX 5070 12G', "brand": '铭瑄', "series": '终结者', "tdp": 250, "length": 232, "price": 7000, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5070 Ti 万图师 16G', "chip": 'RTX 5070 Ti 16G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 300, "length": 304, "price": 10500, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5070 Ti 魔龙 16G', "chip": 'RTX 5070 Ti 16G', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 315, "length": 329, "price": 12100, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5070 Ti ROG 猛禽 16G', "chip": 'RTX 5070 Ti 16G', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 320, "length": 334, "price": 13300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 5070 Ti iGame Ultra 16G', "chip": 'RTX 5070 Ti 16G', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 310, "length": 319, "price": 11300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 5070 Ti 魔鹰 16G', "chip": 'RTX 5070 Ti 16G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 310, "length": 324, "price": 11300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '影驰 RTX 5070 Ti 星曜 16G', "chip": 'RTX 5070 Ti 16G', "brand": '影驰', "series": '星曜 BOOMSTAR', "tdp": 310, "length": 319, "price": 11300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5070 Ti 超龙 16G', "chip": 'RTX 5070 Ti 16G', "brand": '微星', "series": '超龙 SUPRIM X', "tdp": 325, "length": 339, "price": 13300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5070 Ti TUF GAMING 16G', "chip": 'RTX 5070 Ti 16G', "brand": '华硕', "series": 'TUF GAMING 电竞特工', "tdp": 310, "length": 324, "price": 11300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5080 万图师 16G', "chip": 'RTX 5080 16G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 360, "length": 304, "price": 12500, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5080 魔龙 16G', "chip": 'RTX 5080 16G', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 375, "length": 329, "price": 14100, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5080 ROG 猛禽 16G', "chip": 'RTX 5080 16G', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 380, "length": 334, "price": 15300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 5080 iGame Ultra 16G', "chip": 'RTX 5080 16G', "brand": '七彩虹', "series": 'iGame Ultra', "tdp": 370, "length": 319, "price": 13300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 5080 魔鹰 16G', "chip": 'RTX 5080 16G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 370, "length": 324, "price": 13300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5080 超龙 16G', "chip": 'RTX 5080 16G', "brand": '微星', "series": '超龙 SUPRIM X', "tdp": 385, "length": 339, "price": 15300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5080 TUF GAMING 16G', "chip": 'RTX 5080 16G', "brand": '华硕', "series": 'TUF GAMING 电竞特工', "tdp": 370, "length": 324, "price": 13300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 5080 雪鹰 16G', "chip": 'RTX 5080 16G', "brand": '技嘉', "series": '雪鹰 AERO OC', "tdp": 370, "length": 319, "price": 13300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5090 万图师 32G', "chip": 'RTX 5090 32G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 575, "length": 304, "price": 29000, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5090 魔龙 32G', "chip": 'RTX 5090 32G', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 590, "length": 329, "price": 30600, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5090 ROG 猛禽 32G', "chip": 'RTX 5090 32G', "brand": '华硕', "series": 'ROG STRIX 猛禽', "tdp": 595, "length": 334, "price": 31800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 5090 魔鹰 32G', "chip": 'RTX 5090 32G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 585, "length": 324, "price": 29800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '微星 RTX 5090 超龙 32G', "chip": 'RTX 5090 32G', "brand": '微星', "series": '超龙 SUPRIM X', "tdp": 600, "length": 339, "price": 31800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RTX 5090 TUF GAMING 32G', "chip": 'RTX 5090 32G', "brand": '华硕', "series": 'TUF GAMING 电竞特工', "tdp": 585, "length": 324, "price": 29800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RTX 5090 雪鹰 32G', "chip": 'RTX 5090 32G', "brand": '技嘉', "series": '雪鹰 AERO OC', "tdp": 585, "length": 319, "price": 29800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '七彩虹 RTX 5090 火神 32G', "chip": 'RTX 5090 32G', "brand": '七彩虹', "series": 'iGame 火神 Vulcan', "tdp": 600, "length": 339, "price": 31800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华擎 RX 6650XT 挑战者', "chip": 'RX 6650XT', "brand": '华擎', "series": '挑战者 Challenger', "tdp": 180, "length": 230, "price": 2400, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '华擎 RX 6650XT 幻影电竞', "chip": 'RX 6650XT', "brand": '华擎', "series": '幻影电竞 Phantom Gaming', "tdp": 190, "length": 250, "price": 2700, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '盈通 RX 6650XT 大地之神', "chip": 'RX 6650XT', "brand": '盈通', "series": '大地之神', "tdp": 180, "length": 235, "price": 2550, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝宝石 RX 6650XT 超白金', "chip": 'RX 6650XT', "brand": '蓝宝石', "series": '超白金 NITRO+', "tdp": 195, "length": 260, "price": 2900, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝宝石 RX 6650XT 白金', "chip": 'RX 6650XT', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 180, "length": 230, "price": 2400, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '讯景 RX 6750GRE 凤凰 12G', "chip": 'RX 6750GRE 12G', "brand": '讯景', "series": '凤凰 MERC', "tdp": 245, "length": 325, "price": 4100, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '技嘉 RX 6750GRE 雪鹰 12G', "chip": 'RX 6750GRE 12G', "brand": '技嘉', "series": '雪鹰 AERO OC', "tdp": 240, "length": 315, "price": 3900, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '盈通 RX 6750GRE 大地之神 12G', "chip": 'RX 6750GRE 12G', "brand": '盈通', "series": '大地之神', "tdp": 230, "length": 300, "price": 3750, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '蓝宝石 RX 6750GRE 超白金 12G', "chip": 'RX 6750GRE 12G', "brand": '蓝宝石', "series": '超白金 NITRO+', "tdp": 245, "length": 325, "price": 4100, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '蓝宝石 RX 6750GRE 白金 12G', "chip": 'RX 6750GRE 12G', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 230, "length": 295, "price": 3600, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '蓝宝石 RX 7600 超白金 8G', "chip": 'RX 7600 8G', "brand": '蓝宝石', "series": '超白金 NITRO+', "tdp": 180, "length": 265, "price": 3200, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝宝石 RX 7600 白金 8G', "chip": 'RX 7600 8G', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 165, "length": 235, "price": 2700, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '讯景 RX 7600 雪狼 8G', "chip": 'RX 7600 8G', "brand": '讯景', "series": '雪狼', "tdp": 165, "length": 240, "price": 2700, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '撼讯 RX 7600 红魔 8G', "chip": 'RX 7600 8G', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 180, "length": 265, "price": 3200, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '华硕 RX 7600 雪豹 8G', "chip": 'RX 7600 8G', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 165, "length": 235, "price": 2850, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '撼讯 RX 7900GRE 红魔', "chip": 'RX 7900GRE', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 275, "length": 305, "price": 6900, "tags": ['2K高刷游戏']},
    {"name": '华硕 RX 7900GRE 雪豹', "chip": 'RX 7900GRE', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 260, "length": 275, "price": 6250, "tags": ['2K高刷游戏']},
    {"name": '华擎 RX 7900GRE 钢铁传奇', "chip": 'RX 7900GRE', "brand": '华擎', "series": '钢铁传奇 Steel Legend', "tdp": 265, "length": 290, "price": 6250, "tags": ['2K高刷游戏']},
    {"name": '技嘉 RX 7900GRE 魔鹰', "chip": 'RX 7900GRE', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 270, "length": 300, "price": 6500, "tags": ['2K高刷游戏']},
    {"name": '讯景 RX 7900GRE 黑狼', "chip": 'RX 7900GRE', "brand": '讯景', "series": '黑狼', "tdp": 260, "length": 280, "price": 6000, "tags": ['2K高刷游戏']},
    {"name": '技嘉 RX 7900XT 魔鹰', "chip": 'RX 7900XT', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 325, "length": 320, "price": 7700, "tags": ['2K高刷游戏', '视频剪辑/生产力']},
    {"name": '讯景 RX 7900XT 黑狼', "chip": 'RX 7900XT', "brand": '讯景', "series": '黑狼', "tdp": 315, "length": 300, "price": 7200, "tags": ['2K高刷游戏', '视频剪辑/生产力']},
    {"name": '撼讯 RX 7900XT 暗黑犬', "chip": 'RX 7900XT', "brand": '撼讯', "series": '暗黑犬 Hellhound', "tdp": 325, "length": 315, "price": 7700, "tags": ['2K高刷游戏', '视频剪辑/生产力']},
    {"name": '盈通 RX 7900XT 樱瞳花嫁', "chip": 'RX 7900XT', "brand": '盈通', "series": '樱瞳花嫁', "tdp": 320, "length": 310, "price": 7700, "tags": ['2K高刷游戏', '视频剪辑/生产力']},
    {"name": '蓝宝石 RX 7900XT 极地', "chip": 'RX 7900XT', "brand": '蓝宝石', "series": '极地 PURE', "tdp": 320, "length": 310, "price": 7700, "tags": ['2K高刷游戏', '视频剪辑/生产力']},
    {"name": '盈通 RX 7900XTX 樱瞳花嫁', "chip": 'RX 7900XTX', "brand": '盈通', "series": '樱瞳花嫁', "tdp": 360, "length": 330, "price": 10300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '蓝宝石 RX 7900XTX 极地', "chip": 'RX 7900XTX', "brand": '蓝宝石', "series": '极地 PURE', "tdp": 360, "length": 330, "price": 10300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华硕 RX 7900XTX TUF GAMING', "chip": 'RX 7900XTX', "brand": '华硕', "series": 'TUF GAMING 电竞特工', "tdp": 365, "length": 340, "price": 10300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '蓝宝石 RX 7900XTX 氮动', "chip": 'RX 7900XTX', "brand": '蓝宝石', "series": '氮动 TOXIC', "tdp": 375, "length": 350, "price": 12300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华擎 RX 7900XTX 幻影电竞', "chip": 'RX 7900XTX', "brand": '华擎', "series": '幻影电竞 Phantom Gaming', "tdp": 365, "length": 335, "price": 10300, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华擎 RX 9060XT 挑战者 8G', "chip": 'RX 9060XT 8G', "brand": '华擎', "series": '挑战者 Challenger', "tdp": 150, "length": 235, "price": 3600, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '华擎 RX 9060XT 幻影电竞 8G', "chip": 'RX 9060XT 8G', "brand": '华擎', "series": '幻影电竞 Phantom Gaming', "tdp": 160, "length": 255, "price": 3900, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '讯景 RX 9060XT 凤凰 8G', "chip": 'RX 9060XT 8G', "brand": '讯景', "series": '凤凰 MERC', "tdp": 165, "length": 265, "price": 4100, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '技嘉 RX 9060XT 雪鹰 8G', "chip": 'RX 9060XT 8G', "brand": '技嘉', "series": '雪鹰 AERO OC', "tdp": 160, "length": 255, "price": 3900, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '盈通 RX 9060XT 大地之神 8G', "chip": 'RX 9060XT 8G', "brand": '盈通', "series": '大地之神', "tdp": 150, "length": 240, "price": 3750, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '蓝宝石 RX 9060XT 超白金 16G', "chip": 'RX 9060XT 16G', "brand": '蓝宝石', "series": '超白金 NITRO+', "tdp": 175, "length": 265, "price": 6100, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型']},
    {"name": '蓝宝石 RX 9060XT 白金 16G', "chip": 'RX 9060XT 16G', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 160, "length": 235, "price": 5200, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型']},
    {"name": '讯景 RX 9060XT 雪狼 16G', "chip": 'RX 9060XT 16G', "brand": '讯景', "series": '雪狼', "tdp": 160, "length": 240, "price": 5200, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型']},
    {"name": '撼讯 RX 9060XT 红魔 16G', "chip": 'RX 9060XT 16G', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 175, "length": 265, "price": 6100, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型']},
    {"name": '华硕 RX 9060XT 雪豹 16G', "chip": 'RX 9060XT 16G', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 160, "length": 235, "price": 5450, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型']},
    {"name": '华擎 RX 9060XT 钢铁传奇 16G', "chip": 'RX 9060XT 16G', "brand": '华擎', "series": '钢铁传奇 Steel Legend', "tdp": 165, "length": 250, "price": 5450, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型']},
    {"name": '技嘉 RX 9060XT 魔鹰 16G', "chip": 'RX 9060XT 16G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 170, "length": 260, "price": 5700, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型']},
    {"name": '讯景 RX 9060XT 黑狼 16G', "chip": 'RX 9060XT 16G', "brand": '讯景', "series": '黑狼', "tdp": 160, "length": 240, "price": 5200, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型']},
    {"name": '蓝宝石 RX 9070 GRE 超白金 12G', "chip": 'RX 9070 GRE 12G', "brand": '蓝宝石', "series": '超白金 NITRO+', "tdp": 235, "length": 325, "price": 6000, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '蓝宝石 RX 9070 GRE 白金 12G', "chip": 'RX 9070 GRE 12G', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 220, "length": 295, "price": 5100, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '讯景 RX 9070 GRE 雪狼 12G', "chip": 'RX 9070 GRE 12G', "brand": '讯景', "series": '雪狼', "tdp": 220, "length": 300, "price": 5100, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '撼讯 RX 9070 GRE 红魔 12G', "chip": 'RX 9070 GRE 12G', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 235, "length": 325, "price": 6000, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '华硕 RX 9070 GRE 雪豹 12G', "chip": 'RX 9070 GRE 12G', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 220, "length": 295, "price": 5350, "tags": ['主流3A游戏', '2K高刷游戏']},
    {"name": '蓝宝石 RX 9070 超白金 16G', "chip": 'RX 9070 16G', "brand": '蓝宝石', "series": '超白金 NITRO+', "tdp": 235, "length": 325, "price": 7100, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '蓝宝石 RX 9070 白金 16G', "chip": 'RX 9070 16G', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 220, "length": 295, "price": 6200, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '讯景 RX 9070 雪狼 16G', "chip": 'RX 9070 16G', "brand": '讯景', "series": '雪狼', "tdp": 220, "length": 300, "price": 6200, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '撼讯 RX 9070 红魔 16G', "chip": 'RX 9070 16G', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 235, "length": 325, "price": 7100, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华擎 RX 9070 钢铁传奇 16G', "chip": 'RX 9070 16G', "brand": '华擎', "series": '钢铁传奇 Steel Legend', "tdp": 225, "length": 310, "price": 6450, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RX 9070 魔鹰 16G', "chip": 'RX 9070 16G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 230, "length": 320, "price": 6700, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '讯景 RX 9070 黑狼 16G', "chip": 'RX 9070 16G', "brand": '讯景', "series": '黑狼', "tdp": 220, "length": 300, "price": 6200, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '撼讯 RX 9070 暗黑犬 16G', "chip": 'RX 9070 16G', "brand": '撼讯', "series": '暗黑犬 Hellhound', "tdp": 230, "length": 315, "price": 6700, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '蓝宝石 RX 9070XT 超白金 16G', "chip": 'RX 9070XT 16G', "brand": '蓝宝石', "series": '超白金 NITRO+', "tdp": 319, "length": 345, "price": 8400, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '蓝宝石 RX 9070XT 白金 16G', "chip": 'RX 9070XT 16G', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 304, "length": 315, "price": 7500, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '讯景 RX 9070XT 雪狼 16G', "chip": 'RX 9070XT 16G', "brand": '讯景', "series": '雪狼', "tdp": 304, "length": 320, "price": 7500, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '撼讯 RX 9070XT 红魔 16G', "chip": 'RX 9070XT 16G', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 319, "length": 345, "price": 8400, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '华擎 RX 9070XT 钢铁传奇 16G', "chip": 'RX 9070XT 16G', "brand": '华擎', "series": '钢铁传奇 Steel Legend', "tdp": 309, "length": 330, "price": 7750, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '技嘉 RX 9070XT 魔鹰 16G', "chip": 'RX 9070XT 16G', "brand": '技嘉', "series": '魔鹰 GAMING OC', "tdp": 314, "length": 340, "price": 8000, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '讯景 RX 9070XT 黑狼 16G', "chip": 'RX 9070XT 16G', "brand": '讯景', "series": '黑狼', "tdp": 304, "length": 320, "price": 7500, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '撼讯 RX 9070XT 暗黑犬 16G', "chip": 'RX 9070XT 16G', "brand": '撼讯', "series": '暗黑犬 Hellhound', "tdp": 314, "length": 335, "price": 8000, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力']},
    {"name": '蓝戟 Intel Arc A580 Flux 白 8G', "chip": 'Intel Arc A580 8G', "brand": '蓝戟', "series": 'Flux 白色版', "tdp": 195, "length": 282, "price": 1950, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝戟 Intel Arc A580 Photon 8G', "chip": 'Intel Arc A580 8G', "brand": '蓝戟', "series": 'Photon', "tdp": 185, "length": 267, "price": 1800, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝戟 Intel Arc A580 Index 8G', "chip": 'Intel Arc A580 8G', "brand": '蓝戟', "series": 'Index', "tdp": 185, "length": 272, "price": 1880, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝戟 Intel Arc A580 Flux 8G', "chip": 'Intel Arc A580 8G', "brand": '蓝戟', "series": 'Flux', "tdp": 195, "length": 282, "price": 1950, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '华擎 Intel Arc A580 挑战者 8G', "chip": 'Intel Arc A580 8G', "brand": '华擎', "series": '挑战者 Challenger', "tdp": 185, "length": 262, "price": 1800, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝戟 Intel Arc A750 Flux 8G', "chip": 'Intel Arc A750 8G', "brand": '蓝戟', "series": 'Flux', "tdp": 235, "length": 295, "price": 2500, "tags": ['网游/竞技', '主流3A游戏', '视频剪辑/生产力']},
    {"name": '华擎 Intel Arc A750 挑战者 8G', "chip": 'Intel Arc A750 8G', "brand": '华擎', "series": '挑战者 Challenger', "tdp": 225, "length": 275, "price": 2200, "tags": ['网游/竞技', '主流3A游戏', '视频剪辑/生产力']},
    {"name": '华擎 Intel Arc A750 钢铁传奇 8G', "chip": 'Intel Arc A750 8G', "brand": '华擎', "series": '钢铁传奇 Steel Legend', "tdp": 230, "length": 290, "price": 2350, "tags": ['网游/竞技', '主流3A游戏', '视频剪辑/生产力']},
    {"name": '铭瑄 Intel Arc A750 终结者 8G', "chip": 'Intel Arc A750 8G', "brand": '铭瑄', "series": '终结者', "tdp": 225, "length": 275, "price": 2200, "tags": ['网游/竞技', '主流3A游戏', '视频剪辑/生产力']},
    {"name": '盈通 Intel Arc A750 大地之神 8G', "chip": 'Intel Arc A750 8G', "brand": '盈通', "series": '大地之神', "tdp": 225, "length": 280, "price": 2350, "tags": ['网游/竞技', '主流3A游戏', '视频剪辑/生产力']},
    {"name": '铭瑄 Intel Arc A770 终结者 16G', "chip": 'Intel Arc A770 16G', "brand": '铭瑄', "series": '终结者', "tdp": 225, "length": 275, "price": 2800, "tags": ['主流3A游戏', '视频剪辑/生产力']},
    {"name": '盈通 Intel Arc A770 大地之神 16G', "chip": 'Intel Arc A770 16G', "brand": '盈通', "series": '大地之神', "tdp": 225, "length": 280, "price": 2950, "tags": ['主流3A游戏', '视频剪辑/生产力']},
    {"name": '宏碁 Intel Arc A770 Predator 16G', "chip": 'Intel Arc A770 16G', "brand": '宏碁', "series": 'Predator BiFrost', "tdp": 235, "length": 295, "price": 3100, "tags": ['主流3A游戏', '视频剪辑/生产力']},
    {"name": '华擎 Intel Arc A770 幻影电竞 16G', "chip": 'Intel Arc A770 16G', "brand": '华擎', "series": '幻影电竞 Phantom Gaming', "tdp": 235, "length": 295, "price": 3100, "tags": ['主流3A游戏', '视频剪辑/生产力']},
    {"name": '蓝戟 Intel Arc A770 Flux 白 16G', "chip": 'Intel Arc A770 16G', "brand": '蓝戟', "series": 'Flux 白色版', "tdp": 235, "length": 295, "price": 3100, "tags": ['主流3A游戏', '视频剪辑/生产力']},
    {"name": '华擎 Intel Arc B570 幻影电竞 10G', "chip": 'Intel Arc B570 10G', "brand": '华擎', "series": '幻影电竞 Phantom Gaming', "tdp": 160, "length": 265, "price": 2500, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝戟 Intel Arc B570 Flux 白 10G', "chip": 'Intel Arc B570 10G', "brand": '蓝戟', "series": 'Flux 白色版', "tdp": 160, "length": 265, "price": 2500, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝戟 Intel Arc B570 Photon 10G', "chip": 'Intel Arc B570 10G', "brand": '蓝戟', "series": 'Photon', "tdp": 150, "length": 250, "price": 2200, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝戟 Intel Arc B570 Index 10G', "chip": 'Intel Arc B570 10G', "brand": '蓝戟', "series": 'Index', "tdp": 150, "length": 255, "price": 2350, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝戟 Intel Arc B570 Flux 10G', "chip": 'Intel Arc B570 10G', "brand": '蓝戟', "series": 'Flux', "tdp": 160, "length": 265, "price": 2500, "tags": ['网游/竞技', '主流3A游戏']},
    {"name": '蓝戟 Intel Arc B580 Photon 12G', "chip": 'Intel Arc B580 12G', "brand": '蓝戟', "series": 'Photon', "tdp": 190, "length": 270, "price": 2800, "tags": ['主流3A游戏', '视频剪辑/生产力', 'AI入门/本地模型']},
    {"name": '蓝戟 Intel Arc B580 Index 12G', "chip": 'Intel Arc B580 12G', "brand": '蓝戟', "series": 'Index', "tdp": 190, "length": 275, "price": 2950, "tags": ['主流3A游戏', '视频剪辑/生产力', 'AI入门/本地模型']},
    {"name": '蓝戟 Intel Arc B580 Flux 12G', "chip": 'Intel Arc B580 12G', "brand": '蓝戟', "series": 'Flux', "tdp": 200, "length": 285, "price": 3100, "tags": ['主流3A游戏', '视频剪辑/生产力', 'AI入门/本地模型']},
    {"name": '华擎 Intel Arc B580 挑战者 12G', "chip": 'Intel Arc B580 12G', "brand": '华擎', "series": '挑战者 Challenger', "tdp": 190, "length": 265, "price": 2800, "tags": ['主流3A游戏', '视频剪辑/生产力', 'AI入门/本地模型']},
    {"name": '华擎 Intel Arc B580 钢铁传奇 12G', "chip": 'Intel Arc B580 12G', "brand": '华擎', "series": '钢铁传奇 Steel Legend', "tdp": 195, "length": 280, "price": 2950, "tags": ['主流3A游戏', '视频剪辑/生产力', 'AI入门/本地模型']},
    {"name": '铭瑄 Intel Arc B580 终结者 12G', "chip": 'Intel Arc B580 12G', "brand": '铭瑄', "series": '终结者', "tdp": 190, "length": 265, "price": 2800, "tags": ['主流3A游戏', '视频剪辑/生产力', 'AI入门/本地模型']},
    {"name": '盈通 Intel Arc B580 大地之神 12G', "chip": 'Intel Arc B580 12G', "brand": '盈通', "series": '大地之神', "tdp": 190, "length": 270, "price": 2950, "tags": ['主流3A游戏', '视频剪辑/生产力', 'AI入门/本地模型']},
    {"name": '宏碁 Intel Arc B580 Predator 12G', "chip": 'Intel Arc B580 12G', "brand": '宏碁', "series": 'Predator BiFrost', "tdp": 200, "length": 285, "price": 3100, "tags": ['主流3A游戏', '视频剪辑/生产力', 'AI入门/本地模型']},
]

SIM_GPUS += SIM_GPU_SKUS

# ------------------------------ prices.json 里用户手动补过的型号 ------------------------------
# 这些是之前自己加进价格表的具体型号，名字与上面自动生成的 SKU 各自独立。
# 价格沿用 prices.json 里填的值（可能偏旧），可在价格库里用“联网校准参考价”或直接改 json 更新。
SIM_USER_GPUS = [
    {"name": '蓝宝石 RX 6500 XT 白金版', "chip": 'RX 6500XT', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 75, "length": 200, "price": 950, "tags": ['办公/家用', '网游/竞技'], "custom": True},
    {"name": '华硕 DUAL RX 6500 XT', "chip": 'RX 6500XT', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 75, "length": 200, "price": 999, "tags": ['办公/家用', '网游/竞技'], "custom": True},
    {"name": '蓝宝石 RX 6600 白金版', "chip": 'RX 6600', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 132, "length": 220, "price": 1400, "tags": ['网游/竞技', '主流3A游戏'], "custom": True},
    {"name": '撼讯 RX 6600 战将', "chip": 'RX 6600', "brand": '撼讯', "series": '战将', "tdp": 132, "length": 220, "price": 1399, "tags": ['网游/竞技', '主流3A游戏'], "custom": True},
    {"name": '华硕 DUAL RTX 4060 O8G', "chip": 'RTX 4060', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 115, "length": 240, "price": 2150, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力'], "custom": True},
    {"name": '微星 万图师 RTX 4060', "chip": 'RTX 4060', "brand": '微星', "series": '万图师 VENTUS', "tdp": 115, "length": 240, "price": 2099, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力'], "custom": True},
    {"name": '七彩虹 战斧 RTX 4060', "chip": 'RTX 4060', "brand": '七彩虹', "series": '战斧 Battle-Ax', "tdp": 115, "length": 240, "price": 2050, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力'], "custom": True},
    {"name": '影驰 金属大师 RTX 4060', "chip": 'RTX 4060', "brand": '影驰', "series": '金属大师 METAL TOP', "tdp": 115, "length": 240, "price": 2199, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力'], "custom": True},
    {"name": '技嘉 风魔 RTX 4060', "chip": 'RTX 4060', "brand": '技嘉', "series": '风魔 WINDFORCE', "tdp": 115, "length": 240, "price": 2099, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力'], "custom": True},
    {"name": '蓝宝石 RX 6750 GRE 10G 白金', "chip": 'RX 6750GRE 12G', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 230, "length": 300, "price": 2200, "tags": ['主流3A游戏', '2K高刷游戏'], "custom": True},
    {"name": '撼讯 RX 6750 GRE 10G 红魔', "chip": 'RX 6750GRE 12G', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 230, "length": 300, "price": 2299, "tags": ['主流3A游戏', '2K高刷游戏'], "custom": True},
    {"name": '华硕 DUAL RTX 4060 Ti 8G', "chip": 'RTX 4060 Ti 16G', "brand": '华硕', "series": 'DUAL 雪豹', "tdp": 165, "length": 250, "price": 2950, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '微星 万图师 RTX 4060 Ti 8G', "chip": 'RTX 4060 Ti 16G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 165, "length": 250, "price": 2899, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '七彩虹 战斧 RTX 4060 Ti 8G', "chip": 'RTX 4060 Ti 16G', "brand": '七彩虹', "series": '战斧 Battle-Ax', "tdp": 165, "length": 250, "price": 2850, "tags": ['主流3A游戏', '2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '蓝宝石 RX 7700 XT 白金版', "chip": 'RX 7700XT', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 245, "length": 300, "price": 3200, "tags": ['主流3A游戏', '2K高刷游戏'], "custom": True},
    {"name": '撼讯 RX 7700 XT 暗黑犬', "chip": 'RX 7700XT', "brand": '撼讯', "series": '暗黑犬 Hellhound', "tdp": 245, "length": 300, "price": 3299, "tags": ['主流3A游戏', '2K高刷游戏'], "custom": True},
    {"name": '华硕 TUF RTX 4070 SUPER', "chip": 'RTX 4070 Super', "brand": '华硕', "series": 'TUF GAMING 电竞特工', "tdp": 220, "length": 310, "price": 4600, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '微星 魔龙 RTX 4070 SUPER', "chip": 'RTX 4070 Super', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 220, "length": 310, "price": 4550, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '七彩虹 战斧 RTX 4070 SUPER', "chip": 'RTX 4070 Super', "brand": '七彩虹', "series": '战斧 Battle-Ax', "tdp": 220, "length": 310, "price": 4450, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '蓝宝石 RX 7800 XT 白金版', "chip": 'RX 7800XT', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 263, "length": 320, "price": 3700, "tags": ['主流3A游戏', '2K高刷游戏'], "custom": True},
    {"name": '撼讯 RX 7800 XT 红魔', "chip": 'RX 7800XT', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 263, "length": 320, "price": 3799, "tags": ['主流3A游戏', '2K高刷游戏'], "custom": True},
    {"name": '华硕 TUF RTX 4080 SUPER', "chip": 'RTX 4080 Super', "brand": '华硕', "series": 'TUF GAMING 电竞特工', "tdp": 320, "length": 340, "price": 8100, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '微星 魔龙 RTX 4080 SUPER', "chip": 'RTX 4080 Super', "brand": '微星', "series": '魔龙 GAMING X TRIO', "tdp": 320, "length": 340, "price": 8050, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '七彩虹 战斧 RTX 4080 SUPER', "chip": 'RTX 4080 Super', "brand": '七彩虹', "series": '战斧 Battle-Ax', "tdp": 320, "length": 340, "price": 7900, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '影驰 金属大师 RTX 5060 8G', "chip": 'RTX 5060 8G', "brand": '影驰', "series": '金属大师 METAL TOP', "tdp": 145, "length": 230, "price": 2400, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力'], "custom": True},
    {"name": '七彩虹 战斧 RTX 5060 8G', "chip": 'RTX 5060 8G', "brand": '七彩虹', "series": '战斧 Battle-Ax', "tdp": 145, "length": 230, "price": 2350, "tags": ['主流3A游戏', '2K高刷游戏', '视频剪辑/生产力'], "custom": True},
    {"name": '华硕 PRIME RTX 5070 12G', "chip": 'RTX 5070 12G', "brand": '华硕', "series": 'PRIME 大师', "tdp": 250, "length": 242, "price": 4800, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '微星 万图师 RTX 5070 12G', "chip": 'RTX 5070 12G', "brand": '微星', "series": '万图师 VENTUS', "tdp": 250, "length": 242, "price": 4750, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '蓝宝石 RX 9070 XT 白金版', "chip": 'RX 9070XT 16G', "brand": '蓝宝石', "series": '白金 PULSE', "tdp": 304, "length": 320, "price": 5200, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '撼讯 RX 9070 XT 红魔', "chip": 'RX 9070XT 16G', "brand": '撼讯', "series": '红魔 Red Devil', "tdp": 304, "length": 320, "price": 5299, "tags": ['2K高刷游戏', 'AI入门/本地模型', '视频剪辑/生产力'], "custom": True},
    {"name": '蓝戟 Intel Arc B580 12G', "chip": 'Intel Arc B580 12G', "brand": '蓝戟', "series": '自定义型号', "tdp": 190, "length": 270, "price": 2000, "tags": ['主流3A游戏', '视频剪辑/生产力', 'AI入门/本地模型'], "custom": True},
]

SIM_GPUS += SIM_USER_GPUS



# 硬盘字段：name / capacity(GB) / kind(NVMe/SATA) / price
SIM_SSDS = [
    # 1TB 参考价按 2026-12 电商 12 款热门型号梯度（799–1499，均价 1115）；带 brand/series。
    {"name": "NVMe 500G", "capacity": 500, "kind": "NVMe", "price": 470, "series": "规格参考价"},
    {"name": "NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 1115, "series": "规格参考价"},
    {"name": "NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 1800, "series": "规格参考价"},
    {"name": "雷克沙 THOR PRO NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 799, "brand": "雷克沙", "series": "THOR PRO"},
    {"name": "金士顿 NV2 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 790, "brand": "金士顿", "series": "NV2"},
    {"name": "金士顿 NV3 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 809, "brand": "金士顿", "series": "NV3"},
    {"name": "佰维 NV7200 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 899, "brand": "佰维", "series": "NV7200"},
    {"name": "铠侠 RC20 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 899, "brand": "铠侠", "series": "EXCERIA RC20"},
    {"name": "英睿达 P3 Plus NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 899, "brand": "英睿达", "series": "P3 Plus"},
    {"name": "致态 TiPlus5000 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 899, "brand": "致态", "series": "TiPlus5000"},
    {"name": "光威 弈Pro NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 899, "brand": "光威", "series": "弈Pro"},
    {"name": "三星 980 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 999, "brand": "三星", "series": "980"},
    {"name": "西部数据 SN580 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 999, "brand": "西数", "series": "SN580 蓝盘"},
    {"name": "西部数据 SN5100 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 999, "brand": "西数", "series": "SN5100 蓝盘"},
    {"name": "雷克沙 ARES 战神 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 999, "brand": "雷克沙", "series": "ARES 战神"},
    {"name": "宏碁掠夺者 GM7 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 999, "brand": "宏碁", "series": "掠夺者 GM7"},
    {"name": "西部数据 SN770 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 1099, "brand": "西数", "series": "SN770 黑盘"},
    {"name": "致态 TiPlus7100 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 1099, "brand": "致态", "series": "TiPlus7100"},
    {"name": "致态 TiPlus7100s NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 1099, "brand": "致态", "series": "TiPlus7100s"},
    {"name": "金士顿 KC3000 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 1099, "brand": "金士顿", "series": "KC3000"},
    {"name": "铠侠 EXCERIA PLUS G3 SD10 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 1198, "brand": "铠侠", "series": "EXCERIA PLUS G3 SD10"},
    {"name": "铠侠 SF10 NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 1199, "brand": "铠侠", "series": "EXCERIA PLUS G3 SF10"},
    {"name": "三星 990 EVO Plus NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 1389, "brand": "三星", "series": "990 EVO Plus"},
    {"name": "三星 990 PRO NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 1497, "brand": "三星", "series": "990 PRO"},
    {"name": "西部数据 SN850X NVMe 1TB", "capacity": 1000, "kind": "NVMe", "price": 1499, "brand": "西数", "series": "SN850X 黑盘"},
    {"name": "金士顿 NV2 NVMe 500G", "capacity": 500, "kind": "NVMe", "price": 450, "brand": "金士顿", "series": "NV2"},
    {"name": "致态 Ti600 NVMe 500G", "capacity": 500, "kind": "NVMe", "price": 539, "brand": "致态", "series": "Ti600"},
    {"name": "雷克沙 NM790 NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 1650, "brand": "雷克沙", "series": "NM790"},
    {"name": "致态 TiPlus7100 NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 1750, "brand": "致态", "series": "TiPlus7100"},
    {"name": "铠侠 EXCERIA PRO SE10 NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 1800, "brand": "铠侠", "series": "EXCERIA PRO SE10"},
    {"name": "金士顿 KC3000 NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 1830, "brand": "金士顿", "series": "KC3000"},
    {"name": "英睿达 T500 NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 1850, "brand": "英睿达", "series": "T500"},
    {"name": "致态 TiPro7000 NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 1950, "brand": "致态", "series": "TiPro7000"},
    {"name": "西部数据 SN850X NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 1950, "brand": "西数", "series": "SN850X 黑盘"},
    {"name": "铠侠 PCIe 5.0 NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 2099, "brand": "铠侠", "series": "EXCERIA PRO G4"},
    {"name": "三星 990 PRO NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 2250, "brand": "三星", "series": "990 PRO"},
    {"name": "西部数据 SN850X NVMe 4TB", "capacity": 4000, "kind": "NVMe", "price": 3400, "brand": "西数", "series": "SN850X 黑盘"},
    {"name": "三星 990 PRO NVMe 4TB", "capacity": 4000, "kind": "NVMe", "price": 3600, "brand": "三星", "series": "990 PRO"},
    {"name": "金士顿 A400 SATA 480G", "capacity": 480, "kind": "SATA", "price": 450, "brand": "金士顿", "series": "A400"},
    {"name": "致态 SC001 SATA 1TB", "capacity": 1000, "kind": "SATA", "price": 840, "brand": "致态", "series": "SC001"},
    {"name": "三星 870 EVO SATA 1TB", "capacity": 1000, "kind": "SATA", "price": 880, "brand": "三星", "series": "870 EVO"},
    {"name": "宏碁掠夺者 N3500 NVMe 2TB", "capacity": 2000, "kind": "NVMe", "price": 1399, "brand": "宏碁", "series": "掠夺者 N3500"},
]

# 电源字段：name / watt / price。原版这里缺 name，导致打开装机模拟器时会 KeyError。
SIM_PSUS = [
    {"name": "航嘉 JUMPER 450S 450W", "watt": 450, "price": 200},
    {"name": "微星 MAG A550BN 550W", "watt": 550, "price": 280},
    {"name": "微星 MAG A650BN 650W", "watt": 650, "price": 380},
    {"name": "微星 MAG A750GL PCIE5 750W", "watt": 750, "price": 500},
    {"name": "微星 MPG A850G PCIE5 850W", "watt": 850, "price": 650},
    {"name": "微星 MPG A1000G PCIE5 1000W", "watt": 1000, "price": 850},
    # 更多品牌/瓦数
    {"name": "长城 巨龙 1250W 金牌全模", "watt": 1250, "price": 1200},
    {"name": "航嘉 WD600K 600W 金牌", "watt": 600, "price": 320},
    {"name": "安钛克 NE650 Gold 650W", "watt": 650, "price": 430},
    {"name": "振华 冰山金蝶 650W", "watt": 650, "price": 520},
    {"name": "海韵 FOCUS GX-650 650W", "watt": 650, "price": 650},
    {"name": "美商海盗船 RM650e 650W", "watt": 650, "price": 699},
    {"name": "安钛克 NE750 Gold 750W", "watt": 750, "price": 560},
    {"name": "美商海盗船 RM750e 750W", "watt": 750, "price": 749},
    {"name": "海韵 FOCUS GX-750 750W", "watt": 750, "price": 799},
    {"name": "振华 LEADEX III 750W", "watt": 750, "price": 650},
    {"name": "安钛克 NE850 Gold 850W", "watt": 850, "price": 720},
    {"name": "美商海盗船 RM850e 850W", "watt": 850, "price": 899},
    {"name": "海韵 FOCUS GX-850 850W", "watt": 850, "price": 899},
    {"name": "振华 LEADEX VII 850W", "watt": 850, "price": 950},
    {"name": "振华 LEADEX VII 1000W", "watt": 1000, "price": 1199},
    {"name": "美商海盗船 RM1000e 1000W", "watt": 1000, "price": 1299},
    {"name": "海韵 VERTEX PX-1000 1000W", "watt": 1000, "price": 1499},
    {"name": "美商海盗船 RM1200x SHIFT 1200W", "watt": 1200, "price": 1499},
    {"name": "微星 MEG Ai1300P PCIE5 1300W", "watt": 1300, "price": 2099},
    {"name": "海韵 PRIME PX-1300 1300W", "watt": 1300, "price": 2199},
    {"name": "美商海盗船 HX1500i 1500W", "watt": 1500, "price": 2799},
    {"name": "海韵 PRIME TX-1600 1600W", "watt": 1600, "price": 3999},
]

# 散热器字段：name / type(air/liquid) / max_tdp / height(风冷高度 mm，水冷为 0) / radiator(水冷冷排 mm，风冷为 0) / price
SIM_COOLERS = [
    {"name": "百元风冷", "type": "air", "max_tdp": 120, "height": 155, "radiator": 0, "price": 80},
    {"name": "中端风冷", "type": "air", "max_tdp": 180, "height": 160, "radiator": 0, "price": 150},
    {"name": "240 水冷", "type": "liquid", "max_tdp": 220, "height": 0, "radiator": 240, "price": 300},
    {"name": "360 水冷", "type": "liquid", "max_tdp": 300, "height": 0, "radiator": 360, "price": 500},
    # 品牌风冷
    {"name": "乔思伯 CR-1400 EVO 风冷", "type": "air", "max_tdp": 150, "height": 130, "radiator": 0, "price": 70},
    {"name": "九州风神 玄冰400 V5 风冷", "type": "air", "max_tdp": 180, "height": 153, "radiator": 0, "price": 90},
    {"name": "ID-COOLING SE-214-XT 风冷", "type": "air", "max_tdp": 180, "height": 150, "radiator": 0, "price": 90},
    {"name": "利民 AX120 R SE 风冷", "type": "air", "max_tdp": 180, "height": 154, "radiator": 0, "price": 100},
    {"name": "利民 PA120 SE 双塔风冷", "type": "air", "max_tdp": 245, "height": 155, "radiator": 0, "price": 160},
    {"name": "利民 FC140 双塔风冷", "type": "air", "max_tdp": 280, "height": 158, "radiator": 0, "price": 300},
    {"name": "九州风神 阿萨辛4 风冷", "type": "air", "max_tdp": 300, "height": 164, "radiator": 0, "price": 500},
    {"name": "猫头鹰 NH-D15 双塔风冷", "type": "air", "max_tdp": 280, "height": 165, "radiator": 0, "price": 650},
    # 品牌水冷
    {"name": "利民 Frozen Magic 240 ARGB 水冷", "type": "liquid", "max_tdp": 220, "height": 0, "radiator": 240, "price": 300},
    {"name": "九州风神 冰魔方 LT520 水冷", "type": "liquid", "max_tdp": 250, "height": 0, "radiator": 240, "price": 450},
    {"name": "利民 Frozen Notte 360 ARGB 水冷", "type": "liquid", "max_tdp": 300, "height": 0, "radiator": 360, "price": 450},
    {"name": "瓦尔基里 A360 水冷", "type": "liquid", "max_tdp": 320, "height": 0, "radiator": 360, "price": 500},
    {"name": "微星 MAG CORELIQUID E360 水冷", "type": "liquid", "max_tdp": 300, "height": 0, "radiator": 360, "price": 550},
    {"name": "美商海盗船 iCUE LINK TITAN 360 RX 水冷", "type": "liquid", "max_tdp": 350, "height": 0, "radiator": 360, "price": 1099},
]

# 机箱字段：name / forms / max_gpu / max_cooler / max_radiator / price
SIM_CASES = [
    {"name": "MATX 小机箱", "forms": ["MATX", "ITX"], "max_gpu": 300, "max_cooler": 160, "max_radiator": 240, "price": 150},
    {"name": "ATX 中塔", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 350, "max_cooler": 170, "max_radiator": 360, "price": 250},
    # MATX
    {"name": "先马 平头哥 M2 机箱", "forms": ["MATX", "ITX"], "max_gpu": 340, "max_cooler": 160, "max_radiator": 240, "price": 160},
    {"name": "爱国者 YOGO M2 机箱", "forms": ["MATX", "ITX"], "max_gpu": 300, "max_cooler": 160, "max_radiator": 240, "price": 180},
    {"name": "航嘉 S920 暴风眼 机箱", "forms": ["MATX", "ITX"], "max_gpu": 330, "max_cooler": 165, "max_radiator": 240, "price": 220},
    {"name": "乔思伯 D31 机箱", "forms": ["MATX", "ITX"], "max_gpu": 340, "max_cooler": 165, "max_radiator": 360, "price": 350},
    {"name": "酷冷至尊 Q300L V2 机箱", "forms": ["MATX", "ITX"], "max_gpu": 360, "max_cooler": 159, "max_radiator": 240, "price": 350},
    {"name": "微星 MAG PANO M100L PZ 机箱", "forms": ["MATX", "ITX"], "max_gpu": 380, "max_cooler": 175, "max_radiator": 360, "price": 450},
    {"name": "华硕 AP201 冰立方 机箱", "forms": ["MATX", "ITX"], "max_gpu": 338, "max_cooler": 170, "max_radiator": 360, "price": 499},
    # ATX
    {"name": "先马 朱雀 Air 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 350, "max_cooler": 170, "max_radiator": 360, "price": 200},
    {"name": "航嘉 S980 龙卷风 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 400, "max_cooler": 170, "max_radiator": 360, "price": 350},
    {"name": "安钛克 DP503 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 400, "max_cooler": 165, "max_radiator": 360, "price": 400},
    {"name": "追风者 XT Pro Ultra 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 400, "max_cooler": 175, "max_radiator": 360, "price": 500},
    {"name": "酷冷至尊 TD500 Mesh V2 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 410, "max_cooler": 165, "max_radiator": 360, "price": 500},
    {"name": "美商海盗船 4000D AF 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 360, "max_cooler": 170, "max_radiator": 360, "price": 550},
    {"name": "联力 216 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 392, "max_cooler": 180, "max_radiator": 360, "price": 650},
    {"name": "NZXT H5 Flow 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 365, "max_cooler": 165, "max_radiator": 240, "price": 650},
    {"name": "华硕 TUF GAMING GT302 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 380, "max_cooler": 165, "max_radiator": 360, "price": 700},
    {"name": "美商海盗船 5000D AIRFLOW 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 400, "max_cooler": 170, "max_radiator": 360, "price": 850},
    {"name": "联力 O11D EVO 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 426, "max_cooler": 167, "max_radiator": 360, "price": 900},
    {"name": "分形工艺 North 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 355, "max_cooler": 170, "max_radiator": 360, "price": 999},
    # ITX
    {"name": "乔思伯 A4 V2 ITX 机箱", "forms": ["ITX"], "max_gpu": 330, "max_cooler": 55, "max_radiator": 240, "price": 400},
    {"name": "酷冷至尊 NR200P ITX 机箱", "forms": ["ITX"], "max_gpu": 330, "max_cooler": 155, "max_radiator": 240, "price": 600},
    {"name": "联力 A4-H2O ITX 机箱", "forms": ["ITX"], "max_gpu": 322, "max_cooler": 70, "max_radiator": 240, "price": 799},
    {"name": "分形工艺 Terra ITX 机箱", "forms": ["ITX"], "max_gpu": 322, "max_cooler": 77, "max_radiator": 240, "price": 1099},
]



# ------------------------------ 本轮核价新增的真实在售型号（证据见 PRICE_AUDIT.md） ------------------------------
SIM_EXTRA_RAMS = [
    {"name": "宏碁掠夺者 HT100 DDR4 3200 8G×2 (16G)", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 759, "brand": "宏碁", "series": "掠夺者 HT100"},
    {"name": "阿斯加特 海姆达尔 DDR5 6000 8G×2 (16G)", "type": "DDR5", "capacity": 16, "sticks": 2, "price": 1739, "brand": "阿斯加特", "series": "海姆达尔"},
    {"name": "七彩虹 战斧 DDR4 3200 16G×2 (32G)", "type": "DDR4", "capacity": 32, "sticks": 2, "price": 1199, "brand": "七彩虹", "series": "战斧"},
    {"name": "金百达 银爵 DDR5 6000 8G×2 (16G)", "type": "DDR5", "capacity": 16, "sticks": 2, "price": 1959, "brand": "金百达", "series": "银爵 C36"},
    {"name": "光威 天策 DDR4 3200 16G×2 (32G)", "type": "DDR4", "capacity": 32, "sticks": 2, "price": 1279, "brand": "光威", "series": "天策"},
    {"name": "金百达 黑爵 DDR4 3200 8G×2 (16G) Intel专用", "type": "DDR4", "capacity": 16, "sticks": 2, "price": 877, "brand": "金百达", "series": "黑爵"},
    {"name": "金百达 银爵 DDR4 3200 16G×2 (32G) 三星颗粒", "type": "DDR4", "capacity": 32, "sticks": 2, "price": 1379, "brand": "金百达", "series": "银爵 C16"},
]

SIM_EXTRA_GPUS = [
    {"name": "影驰 RTX 5070 名人堂 HOF OC LAB Deluxe-X 12G", "chip": "RTX 5070 12G", "brand": "影驰", "series": "名人堂 HOF", "tdp": 250, "length": 349, "price": 9499, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "万丽 RTX 5070 12G", "chip": "RTX 5070 12G", "brand": "万丽", "series": "标准版", "tdp": 250, "length": 300, "price": 5199, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "微星 RTX 5070 SHADOW 3X OC 12G", "chip": "RTX 5070 12G", "brand": "微星", "series": "SHADOW 3X OC", "tdp": 250, "length": 305, "price": 5499, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "万丽 RTX 5080 雪狐 OC 16G", "chip": "RTX 5080 16G", "brand": "万丽", "series": "雪狐 OC", "tdp": 360, "length": 330, "price": 9399, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "盈通 RX 9070XT 樱瞳花嫁 OC 16G", "chip": "RX 9070XT 16G", "brand": "盈通", "series": "樱瞳花嫁 OC", "tdp": 304, "length": 330, "price": 7399, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "华硕 PRIME RX 9070XT O16G", "chip": "RX 9070XT 16G", "brand": "华硕", "series": "PRIME", "tdp": 304, "length": 320, "price": 8199, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "技嘉 AORUS RTX 5070 INFINITY 12G 40周年限定", "chip": "RTX 5070 12G", "brand": "技嘉", "series": "AORUS INFINITY 40周年", "tdp": 250, "length": 309, "price": 10299, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "电竞叛客 RTX 5070 秋序限定版 12G", "chip": "RTX 5070 12G", "brand": "电竞叛客", "series": "秋序限定版", "tdp": 250, "length": 352, "price": 8699, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "华硕 RTX 5070 O12G T1联名版", "chip": "RTX 5070 12G", "brand": "华硕", "series": "T1联名版", "tdp": 250, "length": 320, "price": 8619, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "索泰 RTX 3050-6G 毁灭者 OC HC", "chip": "RTX 3050 6G", "brand": "索泰", "series": "毁灭者 OC", "tdp": 70, "length": 220, "price": 2099, "tags": ["办公/家用", "网游/竞技"]},
    {"name": "索泰 RTX 5080 16GB 天启", "chip": "RTX 5080 16G", "brand": "索泰", "series": "天启", "tdp": 360, "length": 361, "price": 22699, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "耕升 RTX 5060 追风X3 OC 8G", "chip": "RTX 5060 8G", "brand": "耕升", "series": "追风X3 OC", "tdp": 145, "length": 314, "price": 3599, "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "技嘉 RTX 5060 猎鹰MAX OC 8G", "chip": "RTX 5060 8G", "brand": "技嘉", "series": "猎鹰MAX OC", "tdp": 145, "length": 281, "price": 3849, "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "影驰 RTX 5060 Ti 金属大师 黑金版 OC 8G", "chip": "RTX 5060 Ti 8G", "brand": "影驰", "series": "金属大师 黑金版 OC", "tdp": 180, "length": 317, "price": 4399, "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "七彩虹 iGame RTX 5060 Ti Ultra OC 8GB", "chip": "RTX 5060 Ti 8G", "brand": "七彩虹", "series": "iGame Ultra OC", "tdp": 180, "length": 305, "price": 4799, "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "华硕 PRIME RTX 5060 Ti O8G 大师", "chip": "RTX 5060 Ti 8G", "brand": "华硕", "series": "PRIME 大师", "tdp": 180, "length": 227, "price": 6449, "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "影驰 RTX 5060 Ti 圣刃 16G", "chip": "RTX 5060 Ti 16G", "brand": "影驰", "series": "圣刃", "tdp": 180, "length": 316, "price": 7499, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
    {"name": "影驰 RTX 5060 8G", "chip": "RTX 5060 8G", "brand": "影驰", "series": "标准版", "tdp": 145, "length": 316, "price": 5199, "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"]},
    {"name": "梅捷 RX 7600 焱龙 8G", "chip": "RX 7600 8G", "brand": "梅捷", "series": "焱龙", "tdp": 165, "length": 225, "price": 2199, "tags": ["办公/家用", "网游/竞技"]},
    {"name": "索泰 RTX 5060 Ti 16G", "chip": "RTX 5060 Ti 16G", "brand": "索泰", "series": "标准版", "tdp": 180, "length": 300, "price": 6499, "tags": ["2K高刷游戏", "AI入门/本地模型", "视频剪辑/生产力"]},
]

SIM_EXTRA_COOLERS = [
    {"name": "利民 AE240 240 水冷", "type": "liquid", "max_tdp": 220, "height": 0, "radiator": 240, "price": 229},
    {"name": "利民 AE360 WHITE 360 水冷", "type": "liquid", "max_tdp": 290, "height": 0, "radiator": 360, "price": 289},
    {"name": "利民 FI360 360 水冷", "type": "liquid", "max_tdp": 300, "height": 0, "radiator": 360, "price": 319},
    {"name": "利民 FE240 240 水冷", "type": "liquid", "max_tdp": 240, "height": 0, "radiator": 240, "price": 349},
    {"name": "利民 FE360 360 水冷", "type": "liquid", "max_tdp": 320, "height": 0, "radiator": 360, "price": 389},
    {"name": "利民 FM EX 360 水冷", "type": "liquid", "max_tdp": 320, "height": 0, "radiator": 360, "price": 407},
    {"name": "利民 FE240 WHITE 240 水冷", "type": "liquid", "max_tdp": 240, "height": 0, "radiator": 240, "price": 359},
    {"name": "利民 DV360 ARGB BLACK 360 水冷", "type": "liquid", "max_tdp": 340, "height": 0, "radiator": 360, "price": 529},
    {"name": "瓦尔基里 A360 360 水冷", "type": "liquid", "max_tdp": 300, "height": 0, "radiator": 360, "price": 339},
    {"name": "瓦尔基里 A360W 360 水冷", "type": "liquid", "max_tdp": 300, "height": 0, "radiator": 360, "price": 359},
    {"name": "瓦尔基里 B360 360 水冷", "type": "liquid", "max_tdp": 310, "height": 0, "radiator": 360, "price": 459},
    {"name": "TCOMAS SJ-A080 360 水冷", "type": "liquid", "max_tdp": 320, "height": 0, "radiator": 360, "price": 398},
    {"name": "TCOMAS LG600 360 水冷", "type": "liquid", "max_tdp": 330, "height": 0, "radiator": 360, "price": 688},
    {"name": "酷冷至尊 G360 360 水冷", "type": "liquid", "max_tdp": 330, "height": 0, "radiator": 360, "price": 489},
    {"name": "雷利酷 DP-01 360 水冷", "type": "liquid", "max_tdp": 300, "height": 0, "radiator": 360, "price": 339},
    {"name": "乔思伯 TF3-360SC 360 水冷", "type": "liquid", "max_tdp": 350, "height": 0, "radiator": 360, "price": 1159},
    {"name": "abee A360 360 水冷", "type": "liquid", "max_tdp": 330, "height": 0, "radiator": 360, "price": 1049},
    {"name": "利民 PA120 SE 155mm 风冷", "type": "air", "max_tdp": 245, "height": 155, "radiator": 0, "price": 169},
    {"name": "微星 MPG COREFROZR AP15 风冷", "type": "air", "max_tdp": 230, "height": 130, "radiator": 0, "price": 549},
    {"name": "利民 幻灵 PS120 VISION EVO 风冷", "type": "air", "max_tdp": 280, "height": 160, "radiator": 0, "price": 459},
    {"name": "超频3 RZ820 5寸屏 风冷", "type": "air", "max_tdp": 320, "height": 169, "radiator": 0, "price": 999},
    {"name": "超频3 RZ820 无光版 风冷", "type": "air", "max_tdp": 320, "height": 165, "radiator": 0, "price": 749},
    {"name": "猫头鹰 NH-D15 G2 HBC 风冷", "type": "air", "max_tdp": 300, "height": 168, "radiator": 0, "price": 1199},
    {"name": "子意 大双塔8铜管 风冷", "type": "air", "max_tdp": 220, "height": 153, "radiator": 0, "price": 189},
    {"name": "冰曼 SNOWMAN MT880-V4D 风冷", "type": "air", "max_tdp": 220, "height": 154, "radiator": 0, "price": 199},
    {"name": "乔思伯 CR-3000E 风冷", "type": "air", "max_tdp": 210, "height": 155, "radiator": 0, "price": 129},
    {"name": "利民 PA120 SE WHITE ARGB 风冷", "type": "air", "max_tdp": 245, "height": 155, "radiator": 0, "price": 170},
    {"name": "利民 PA120 数显版 风冷", "type": "air", "max_tdp": 250, "height": 162, "radiator": 0, "price": 229},
    {"name": "COOLLEO P60T V3 Ultra WH 风冷", "type": "air", "max_tdp": 260, "height": 157, "radiator": 0, "price": 299},
    {"name": "超频3 臻 RZ620 WH 风冷", "type": "air", "max_tdp": 260, "height": 158, "radiator": 0, "price": 319},
    {"name": "乔思伯 CR1000 EVO 风冷", "type": "air", "max_tdp": 180, "height": 154, "radiator": 0, "price": 125},
    {"name": "利民 AXP90-X47 下压风冷", "type": "air", "max_tdp": 130, "height": 47, "radiator": 0, "price": 159},
]

SIM_EXTRA_CASES = [
    {"name": "联力 包豪斯 O11D EVO 黑色 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 440, "max_cooler": 167, "max_radiator": 420, "price": 949},
    {"name": "联力 包豪斯 O11D EVO 白色 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 440, "max_cooler": 167, "max_radiator": 420, "price": 1049},
    {"name": "联力 包豪斯 O11D EVO RGB 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 440, "max_cooler": 167, "max_radiator": 420, "price": 999},
    {"name": "联力 包豪斯 O11 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 420, "max_cooler": 167, "max_radiator": 360, "price": 799},
    {"name": "联力 包豪斯 EVO 全视版 机箱", "forms": ["ATX", "MATX", "ITX"], "max_gpu": 440, "max_cooler": 167, "max_radiator": 420, "price": 1249},
]

SIM_RAMS += SIM_EXTRA_RAMS
SIM_GPUS += SIM_EXTRA_GPUS
SIM_COOLERS += SIM_EXTRA_COOLERS
SIM_CASES += SIM_EXTRA_CASES

# ------------------------------ 本地价格表（prices.json，可自行改价） ------------------------------

# 8 张表统一登记，价格库 / 装机模拟器 / 预算生成器共用，保证三处价格一致。
PRICE_TABLES = [
    ("CPU", SIM_CPUS),
    ("主板", SIM_BOARDS),
    ("内存", SIM_RAMS),
    ("显卡", SIM_GPUS),
    ("硬盘", SIM_SSDS),
    ("电源", SIM_PSUS),
    ("散热器", SIM_COOLERS),
    ("机箱", SIM_CASES),
]


def price_file_path():
    return os.path.join(app_dir(), PRICE_FILE)


def _read_price_table_raw():
    try:
        with open(price_file_path(), "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _price_meta():
    return {
        "说明": "本地参考价表，单位：元。直接改数字，重启程序生效。",
        "基准": PRICE_DATE,
        "来源": "2026-12 电商/行情参考价，非实时成交价；下单前请以电商页面为准",
    }


def save_price_table(table=None):
    path = price_file_path()
    if table is None:
        table = {"_info": _price_meta()}
        for label, items in PRICE_TABLES:
            table[label] = {item["name"]: item["price"] for item in items}
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(table, f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False


def load_price_table():
    """读取 prices.json 覆盖内置参考价；文件不存在时按内置价自动生成一份。"""
    path = price_file_path()
    exists = os.path.exists(path)
    table = _read_price_table_raw() if exists else {}
    if not isinstance(table.get("_info"), dict):
        table["_info"] = _price_meta()
    changed = not exists
    for label, items in PRICE_TABLES:
        section = table.get(label)
        if not isinstance(section, dict):
            section = {}
            table[label] = section
            changed = True
        for item in items:
            name = item["name"]
            if name not in section:
                section[name] = item["price"]
                changed = True
                continue
            try:
                value = float(section[name])
                if value >= 0:
                    item["price"] = int(value) if value.is_integer() else value
            except (TypeError, ValueError):
                pass
    if changed:
        save_price_table(table)
    return path


def update_price(label, name, value):
    """把某个型号的新参考价写回 prices.json，并同步到内存中的表。"""
    try:
        value = int(float(value))
    except (TypeError, ValueError):
        return False
    if value < 0:
        return False
    for cat, items in PRICE_TABLES:
        if cat == label:
            for item in items:
                if item["name"] == name:
                    item["price"] = value
    table = _read_price_table_raw()
    table.setdefault("_info", _price_meta())
    table.setdefault(label, {})[name] = value
    return save_price_table(table)


# ------------------------------ 品牌 / 系列信息 ------------------------------
# SIM_GPUS 前半段是“芯片型号”（如 RTX 4060），后半段 SIM_GPU_SKUS 是具体在售非公版，
# 每个型号自带 brand / series / chip；GPU_BRANDS 只给前半段的芯片型号兜底一个代表品牌。
GPU_BRANDS = {
    "核显（无独显）": "CPU 内置",
    "RTX 3050 6G": "影驰", "RTX 3060 12G": "七彩虹",
    "RTX 4060": "七彩虹", "RTX 4060 Ti 8G": "影驰", "RTX 4060 Ti 16G": "索泰",
    "RTX 4070 12G": "华硕", "RTX 4070 Super": "微星", "RTX 4070 Ti Super 16G": "技嘉",
    "RTX 4080 Super": "华硕", "RTX 4090 24G": "微星",
    "RTX 5060 8G": "耕升", "RTX 5060 Ti 8G": "七彩虹", "RTX 5060 Ti 16G": "索泰",
    "RTX 5070 12G": "微星", "RTX 5070 Ti 16G": "影驰",
    "RTX 5080 16G": "华硕", "RTX 5090 32G": "七彩虹",
    "RX 6500XT": "蓝宝石", "RX 6600": "讯景", "RX 6650XT": "华擎",
    "RX 6750GRE 10G": "蓝宝石", "RX 6750GRE 12G": "讯景", "RX 7600 8G": "撼讯",
    "RX 7700XT": "蓝宝石", "RX 7800XT": "华擎",
    "RX 7900GRE": "盈通", "RX 7900XT": "蓝宝石", "RX 7900XTX": "华硕",
    "RX 9060XT 8G": "蓝宝石", "RX 9060XT 16G": "华擎",
    "RX 9070 GRE 12G": "盈通", "RX 9070 16G": "蓝宝石", "RX 9070XT 16G": "华硕",
    "Intel Arc A580 8G": "蓝戟", "Intel Arc A750 8G": "蓝戟", "Intel Arc A770 16G": "华擎",
    "Intel Arc B570 10G": "蓝戟", "Intel Arc B580 12G": "蓝戟",
}

KNOWN_BRANDS = (
    "Intel", "AMD", "华硕", "微星", "技嘉", "华擎", "七彩虹", "铭瑄", "昂达", "映泰",
    "影驰", "耕升", "索泰", "蓝宝石", "讯景", "撼讯", "盈通", "蓝戟",
    "金百达", "光威", "金士顿", "威刚", "宏碁", "海盗船", "芝奇", "英睿达", "宇瞻",
    "阿斯加特", "酷兽", "十铨", "雷克沙", "致态", "三星", "西数", "铠侠", "佰维",
    "航嘉", "长城", "振华", "海韵", "酷冷至尊", "安钛克", "鑫谷", "金河田",
    "利民", "猫头鹰", "乔思伯", "九州风神", "先马", "爱国者", "联力", "分形工艺", "追风者", "银欣",
)
GENERIC_BRAND = "通用/多品牌"


def brand_of(label, item):
    # 具体在售 SKU 直接带 brand 字段，最准确。
    if item.get("brand"):
        return item["brand"]
    if label == "显卡":
        return GPU_BRANDS.get(item["name"], GENERIC_BRAND)
    for brand in KNOWN_BRANDS:
        if item["name"].startswith(brand):
            return brand
    return GENERIC_BRAND


# 主板等老表里没有单独的系列字段，用名字里的系列关键词反推并标出来。
SERIES_RULES = [
    ("ROG STRIX", "ROG STRIX 猛禽/吹雪"),
    ("AORUS ELITE X AX ICE", "AORUS 冰雕 ICE"),
    ("AORUS XTREME", "AORUS XTREME 大雕"),
    ("AORUS MASTER", "AORUS MASTER 超级雕"),
    ("AORUS ELITE", "AORUS ELITE 小雕"),
    ("TUF GAMING", "TUF GAMING 电竞特工/重炮手"),
    ("B760M BOMBER", "爆破弹 BOMBER"),
    ("MS-终结者", "终结者"),
    ("BATTLE-AX", "战斧 BATTLE-AX"),
    ("PG Lightning", "PG Lightning"),
    ("GAMING PLUS", "GAMING PLUS"),
    ("GAMING AC", "GAMING AC"),
    ("MORTAR", "MAG 迫击炮"),
    ("TOMAHAWK", "MAG 战斧导弹"),
    ("CARBON", "MPG CARBON 暗黑"),
    ("EDGE", "MPG EDGE 刀锋"),
    ("PRIME", "PRIME 大师"),
    ("H610M-K", "PRIME 大师"), ("B760M-K", "PRIME 大师"), ("B860M-K", "PRIME 大师"),
    ("A620M-K", "PRIME 大师"), ("A520M-K", "PRIME 大师"),
    ("B760M-PLUS D5", "TUF/PRIME 重炮手"), ("B760M-ITX", "ITX 小板"),
    ("ProArt", "ProArt 创艺国度"),
    ("CVN", "CVN 电竞"),
    ("终结者", "终结者"),
    ("PRO-VDH", "PRO-VDH"),
    ("Pro-A", "Pro-A"),
    ("HDV", "HDV"),
    ("MPG", "MPG"),
    ("MAG", "MAG"),
    ("PRO", "PRO"),
    ("AORUS", "AORUS 雕系列"),
    ("ROG", "ROG 玩家国度"),
]
GENERIC_SERIES = "—"


def series_of(label, item):
    """返回该配件的系列名（魔龙 / ROG 猛禽 / 雪豹 / 金属大师 / 迫击炮 …）。"""
    if item.get("series"):
        return item["series"]
    name = item["name"].lower()
    for key, text in SERIES_RULES:
        if key.lower() in name:
            return text
    if "核显" in item["name"]:
        return "无需独立显卡"
    if label == "显卡":
        return "芯片公版参考价（非具体型号）"
    return GENERIC_SERIES


def item_of(label, name):
    for cat, items in PRICE_TABLES:
        if cat == label:
            return find_by_name(items, name)
    return None


def brand_keyword(label, name):
    """比价搜索词带上品牌，避免只搜到一堆同芯片不同牌子的卡。"""
    item = item_of(label, name)
    if not item:
        return name
    brand = brand_of(label, item)
    if brand in (GENERIC_BRAND, "CPU 内置") or name.startswith(brand):
        return name
    return brand + " " + name


def catalog_spec(label, item):
    """价格库列表里的规格摘要。"""
    if label == "CPU":
        return "%s / %sW / %s" % (item["socket"], item["tdp"], "带核显" if item.get("igpu") else "无核显")
    if label == "主板":
        return "%s / %s / %s" % (item["socket"], item["form"], "/".join(item["ram"]))
    if label == "内存":
        return "%s / %sG / %s条" % (item["type"], item["capacity"], item.get("sticks", 1))
    if label == "显卡":
        chip = ("%s / " % item["chip"]) if item.get("chip") else ""
        return "%s%sW / %smm / %s" % (chip, item["tdp"], item["length"], "、".join(item.get("tags", [])))
    if label == "硬盘":
        return "%s / %sG" % (item.get("kind", "SSD"), item["capacity"])
    if label == "电源":
        return "%sW" % item["watt"]
    if label == "散热器":
        return "压制%sW / %s" % (item["max_tdp"], ("水冷 %smm" % item["radiator"]) if item.get("radiator") else ("风冷高 %smm" % item["height"]))
    if label == "机箱":
        return "%s / 限长%smm / 限高%smm / 冷排%smm" % ("/".join(item["forms"]), item["max_gpu"], item["max_cooler"], item.get("max_radiator", 0))
    return ""


def get_catalog_items(category="全部", keyword="", sort_by="价格从低到高"):
    """返回全部（或筛选后）配件的参考价；这就是“市面上所有配件价格”的本地库。"""
    kw = (keyword or "").strip().lower()
    kw_flat = kw.replace(" ", "")
    rows = []
    for label, items in PRICE_TABLES:
        if category not in ("全部", label):
            continue
        for item in items:
            name = item["name"]
            # 支持“5060雪豹”这种连写关键词（去空格后再比一次）。
            haystack = name.lower()
            if kw and kw not in haystack and kw_flat not in haystack.replace(" ", ""):
                if kw not in series_of(label, item).lower() and kw not in brand_of(label, item).lower():
                    continue
            brand = brand_of(label, item)
            series = series_of(label, item)
            # 非具体在售型号（芯片公版 / 规格参考价）不显示"代表品牌"，避免误导。
            if label == "显卡" and item.get("price", 0) > 0 and not item.get("chip"):
                brand = "—（芯片公版）"
            elif series == "规格参考价":
                brand = "—（规格参考价）"
            rows.append({"category": label, "name": name, "brand": brand,
                         "series": series,
                         "price": item["price"], "spec": catalog_spec(label, item)})
    if sort_by == "价格从高到低":
        rows.sort(key=lambda r: -r["price"])
    elif sort_by == "名称":
        rows.sort(key=lambda r: r["name"])
    else:
        rows.sort(key=lambda r: r["price"])
    return rows


# 启动时载入价格表（prices.json 不存在会自动生成）
load_price_table()


# 预算配置器的“CPU + 主板套装”。价格取上面两张表中对应型号之和，避免两处数据不一致。
# tags 与 GUI 的“用途”选项一致；只有带核显的 CPU 才会出现在办公/家用无独显方案里。
BUDGET_BUNDLES = [
    {"cpu": "Intel i3-12100", "board": "华硕 H610M-K D4", "tags": ["办公/家用", "网游/竞技"], "tier": 1},
    {"cpu": "AMD R5 5600G", "board": "微星 B550M PRO-VDH", "tags": ["办公/家用", "网游/竞技", "主流3A游戏"], "tier": 1},
    {"cpu": "AMD R7 8700G", "board": "华硕 TUF GAMING B650M-PLUS WIFI", "tags": ["办公/家用", "网游/竞技", "主流3A游戏"], "tier": 2},
    {"cpu": "Intel Core Ultra 5 245K", "board": "华硕 PRIME B860M-K D5", "tags": ["办公/家用", "网游/竞技", "视频剪辑/生产力"], "tier": 3},
    {"cpu": "Intel i3-12100F", "board": "华硕 H610M-K D4", "tags": ["网游/竞技"], "tier": 1},
    {"cpu": "Intel i5-12400F", "board": "微星 B760M BOMBER D4", "tags": ["网游/竞技", "主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"], "tier": 2},
    {"cpu": "AMD R5 5600", "board": "微星 B550M PRO-VDH", "tags": ["网游/竞技", "主流3A游戏"], "tier": 1},
    {"cpu": "AMD R5 5600X", "board": "华硕 TUF GAMING B550M-PLUS WIFI II", "tags": ["网游/竞技", "主流3A游戏"], "tier": 2},
    {"cpu": "Intel i5-13400F", "board": "华硕 TUF GAMING B760M-PLUS WIFI D5", "tags": ["网游/竞技", "主流3A游戏", "2K高刷游戏", "视频剪辑/生产力"], "tier": 2},
    {"cpu": "AMD R5 7500F", "board": "微星 B650M GAMING PLUS", "tags": ["主流3A游戏", "2K高刷游戏", "AI入门/本地模型"], "tier": 2},
    {"cpu": "Intel i5-13600KF", "board": "华硕 B760M-PLUS D5", "tags": ["2K高刷游戏", "视频剪辑/生产力", "AI入门/本地模型"], "tier": 3},
    {"cpu": "Intel i5-14600KF", "board": "微星 PRO Z790-P II D5", "tags": ["2K高刷游戏", "视频剪辑/生产力", "AI入门/本地模型"], "tier": 3},
    {"cpu": "AMD R7 7800X3D", "board": "技嘉 B650M AORUS ELITE AX", "tags": ["2K高刷游戏", "主流3A游戏"], "tier": 3},
    {"cpu": "Intel Core Ultra 5 245KF", "board": "华硕 PRIME B860M-K D5", "tags": ["网游/竞技", "主流3A游戏", "2K高刷游戏"], "tier": 3},
    {"cpu": "AMD R7 9700X", "board": "华硕 TUF GAMING B650M-PLUS WIFI", "tags": ["主流3A游戏", "2K高刷游戏", "视频剪辑/生产力", "AI入门/本地模型"], "tier": 3},
    {"cpu": "Intel Core Ultra 7 265KF", "board": "技嘉 Z890 AORUS ELITE WIFI D5", "tags": ["2K高刷游戏", "视频剪辑/生产力", "AI入门/本地模型"], "tier": 4},
    {"cpu": "Intel i7-14700KF", "board": "微星 PRO Z790-P II D5", "tags": ["2K高刷游戏", "视频剪辑/生产力", "AI入门/本地模型"], "tier": 4},
    {"cpu": "AMD R7 9800X3D", "board": "技嘉 X870 AORUS ELITE WIFI7", "tags": ["2K高刷游戏", "主流3A游戏"], "tier": 4},
    {"cpu": "Intel Core Ultra 9 285K", "board": "华硕 ROG STRIX Z890-A GAMING WIFI D5", "tags": ["2K高刷游戏", "视频剪辑/生产力", "AI入门/本地模型"], "tier": 4},
    {"cpu": "AMD R9 9950X", "board": "微星 MPG X870E CARBON WIFI", "tags": ["视频剪辑/生产力", "AI入门/本地模型"], "tier": 4},
    {"cpu": "AMD R9 9950X3D", "board": "华硕 ROG STRIX X670E-A GAMING WIFI", "tags": ["2K高刷游戏", "视频剪辑/生产力", "AI入门/本地模型"], "tier": 4},
]


def get_name(item):
    """返回下拉框显示名称；兼容只有 watt 没有 name 的旧式电源数据。"""
    return item.get("name") or ("%sW 电源" % item.get("watt", "?"))


def find_by_name(items, name):
    for item in items:
        if item.get("name") == name:
            return item
    return None


def recommend_power(cpu_tdp, gpu_tdp):
    """返回（预估整机功耗，建议电源瓦数）。沿用原版预留一定功率余量的口径。"""
    total_tdp = int(cpu_tdp) + int(gpu_tdp) + 80
    recommended_psu = int((total_tdp * 1.4) // 50 * 50)
    recommended_psu = max(300, recommended_psu)
    return total_tdp, recommended_psu


def check_sim_build(cpu, board, ram, gpu, ssd, psu, cooler, case):
    """检查插槽、内存、机箱/散热器空间与电源余量；返回错误列表、功耗、建议电源、总价。"""
    errors = []
    if cpu["socket"] != board["socket"]:
        errors.append("CPU 插槽(%s) 与主板插槽(%s) 不匹配" % (cpu["socket"], board["socket"]))
    if ram["type"] not in board["ram"]:
        errors.append("内存类型(%s) 不被主板支持(%s)" % (ram["type"], "/".join(board["ram"])))
    if board["form"] not in case["forms"]:
        errors.append("主板板型(%s) 放不进机箱(%s)" % (board["form"], case["name"]))
    if gpu["length"] > case["max_gpu"]:
        errors.append("显卡长度(%smm) 超过机箱限制(%smm)" % (gpu["length"], case["max_gpu"]))

    radiator = int(cooler.get("radiator") or 0)
    if radiator > 0:
        if radiator > int(case.get("max_radiator") or 0):
            errors.append("水冷冷排(%smm) 超过机箱支持上限(%smm)" % (radiator, case.get("max_radiator", 0)))
    elif cooler["height"] > case["max_cooler"]:
        errors.append("风冷高度(%smm) 超过机箱限制(%smm)" % (cooler["height"], case["max_cooler"]))
    if cooler["max_tdp"] < cpu["tdp"]:
        errors.append("散热器压制能力(%sW) 低于 CPU 功耗(%sW)" % (cooler["max_tdp"], cpu["tdp"]))

    total_tdp, recommended_psu = recommend_power(cpu["tdp"], gpu["tdp"])
    if psu["watt"] < recommended_psu:
        errors.append("电源 %sW 偏小，建议至少 %sW" % (psu["watt"], recommended_psu))

    total_price = sum(x["price"] for x in (cpu, board, ram, gpu, ssd, psu, cooler, case))
    return errors, total_tdp, recommended_psu, total_price


def _pick_ram(ram_type, capacity, prefer_dual=True):
    candidates = [r for r in SIM_RAMS if r["type"] == ram_type and r["capacity"] == capacity and (not prefer_dual or r.get("sticks", 1) >= 2)]
    if not candidates:
        candidates = [r for r in SIM_RAMS if r["type"] == ram_type and r["capacity"] == capacity]
    if not candidates:
        candidates = [r for r in SIM_RAMS if r["type"] == ram_type]
    return min(candidates, key=lambda r: r["price"]) if candidates else None


def _pick_ssd(budget):
    if budget >= 9000:
        want = 2000
    elif budget >= 4500:
        want = 1000
    else:
        want = 500
    candidates = [s for s in SIM_SSDS if s.get("kind") == "NVMe" and s["capacity"] >= want]
    if not candidates:
        candidates = [s for s in SIM_SSDS if s.get("kind") == "NVMe"]
    if want == 500:
        # 500/512G 入门 NVMe 里挑最便宜的；不拿 1TB 顶替来虚增预算
        near = [s for s in candidates if s["capacity"] <= 600]
        if near:
            candidates = near
    return min(candidates, key=lambda s: s["price"]) if candidates else None


# ------------------------------ 显卡偏好（按芯片阵营，不按板卡品牌） ------------------------------

GPU_PREFERENCE_CHOICES = ["不限（均衡）", "优先N卡", "优先A卡", "优先I卡", "优先核显"]


def gpu_vendor(gpu):
    """按显卡芯片判定阵营：RTX/GTX -> NVIDIA，RX -> AMD，Arc -> Intel。
    依据 chip 字段（具体在售 SKU）或 name 字段（芯片公版参考行），与 brand 无关。
    """
    name = gpu.get("chip") or gpu.get("name") or ""
    n = name.upper()
    if gpu.get("price", 0) == 0 or "核显" in name:
        return "核显"
    if "RTX" in n or "GTX" in n:
        return "NVIDIA"
    if "RX " in n or n.startswith("RX") or "RADEON" in n:
        return "AMD"
    if "ARC" in n:
        return "Intel"
    return "未知"


def preference_vendor(pref):
    return {"优先N卡": "NVIDIA", "优先A卡": "AMD", "优先I卡": "Intel"}.get(pref)


def generate_budget_build(budget, usage, gpu_pref="不限（均衡）"):
    budget = max(1500, float(budget))
    valid_usages = ["办公/家用", "网游/竞技", "主流3A游戏", "2K高刷游戏", "视频剪辑/生产力", "AI入门/本地模型"]
    if usage not in valid_usages:
        return "未知用途：%s\n可选用途：%s" % (usage, "、".join(valid_usages))
    if gpu_pref not in GPU_PREFERENCE_CHOICES:
        return "未知显卡偏好：%s\n可选偏好：%s" % (gpu_pref, "、".join(GPU_PREFERENCE_CHOICES))

    # 分级兼容：能胜任更高用途的配件，也可以用于要求更低的用途。
    if usage == "网游/竞技":
        matching_usage = {"网游/竞技", "主流3A游戏", "2K高刷游戏"}
    elif usage == "主流3A游戏":
        matching_usage = {"主流3A游戏", "2K高刷游戏"}
    else:
        matching_usage = {usage}

    target_vendor = preference_vendor(gpu_pref)

    def _solve(pref, try_budget=None):
        """给定偏好求解。默认「不限（均衡）」走原本完全相同的逻辑。"""
        target = preference_vendor(pref)
        cur_budget = budget if try_budget is None else try_budget
        best = None
        nearest = None  # 超预算但最接近的可行方案
        for bundle in BUDGET_BUNDLES:
            cpu = find_by_name(SIM_CPUS, bundle["cpu"])
            board = find_by_name(SIM_BOARDS, bundle["board"])
            if not cpu or not board:
                continue
            if cpu["socket"] != board["socket"]:
                continue
            if usage != "办公/家用" and pref != "优先核显" and not (set(bundle["tags"]) & matching_usage):
                continue
            # 优先核显：只选带核显的 CPU，绝不配独显。
            if pref == "优先核显" and not cpu.get("igpu"):
                continue
            bundle_price = cpu["price"] + board["price"]
            if bundle_price > cur_budget * 0.72:
                continue

            ram_type = board["ram"][0]
            if usage == "办公/家用":
                desired_ram = 16
            elif usage == "AI入门/本地模型" and cur_budget >= 15000:
                desired_ram = 64
            elif usage in ("视频剪辑/生产力", "AI入门/本地模型") or cur_budget >= 8000:
                desired_ram = 32
            else:
                desired_ram = 16
            ram = _pick_ram(ram_type, desired_ram)
            if not ram:
                continue
            ssd = _pick_ssd(cur_budget)
            if not ssd:
                continue

            for gpu in SIM_GPUS:
                # 配置单只出"具体在售非公版型号"；芯片公版参考价、以及 prices.json 里手动补的旧价型号不参与出单。
                if gpu.get("custom") or (gpu.get("price", 0) > 0 and not gpu.get("chip")):
                    continue
                if pref == "优先核显":
                    # 强制核显，不受用途对独显的要求影响，显卡价按 0 计。
                    if gpu["price"] != 0:
                        continue
                elif target:
                    # N/A/I 指独立显卡阵营，必须按芯片归类。
                    if gpu["price"] == 0 or gpu_vendor(gpu) != target:
                        continue
                    if usage == "办公/家用":
                        if not cpu.get("igpu"):
                            continue
                    elif not (set(gpu.get("tags", [])) & matching_usage):
                        continue
                elif usage == "办公/家用":
                    if gpu["price"] != 0 or not cpu.get("igpu"):
                        continue
                else:
                    if gpu["price"] == 0 or not (set(gpu.get("tags", [])) & matching_usage):
                        continue

                total_tdp, need_psu = recommend_power(cpu["tdp"], gpu["tdp"])
                psu_choices = [p for p in SIM_PSUS if p["watt"] >= need_psu]
                if not psu_choices:
                    continue
                psu = min(psu_choices, key=lambda p: p["price"])

                for case in SIM_CASES:
                    if board["form"] not in case["forms"]:
                        continue
                    if gpu["length"] > case["max_gpu"]:
                        continue
                    cooler_choices = []
                    for cooler in SIM_COOLERS:
                        # 预算方案给散热器留约 15% 余量，避免高端 CPU 刚好卡在低端风冷上限。
                        if cooler["max_tdp"] < cpu["tdp"] * 1.15:
                            continue
                        radiator = int(cooler.get("radiator") or 0)
                        if radiator > 0:
                            if radiator > int(case.get("max_radiator") or 0):
                                continue
                        elif cooler["height"] > case["max_cooler"]:
                            continue
                        cooler_choices.append(cooler)
                    if not cooler_choices:
                        continue
                    cooler = min(cooler_choices, key=lambda c: c["price"])
                    total = bundle_price + ram["price"] + ssd["price"] + gpu["price"] + psu["price"] + cooler["price"] + case["price"]
                    parts = {
                        "score": 0, "budget": cur_budget, "usage": usage,
                        "cpu": cpu, "board": board, "ram": ram, "ssd": ssd, "gpu": gpu,
                        "psu": psu, "psu_watt": psu["watt"], "psu_price": psu["price"],
                        "cooler": cooler, "case": case,
                        "case_price": case["price"], "cooler_price": cooler["price"],
                        "total": total, "total_tdp": total_tdp, "recommended_psu": need_psu,
                    }
                    if total > cur_budget:
                        if nearest is None or total < nearest["total"]:
                            nearest = parts
                        continue

                    if usage == "办公/家用":
                        score = -total  # 办公优先省钱
                    else:
                        gaming = usage in ("网游/竞技", "主流3A游戏", "2K高刷游戏")
                        score = gpu["price"] * (1.5 if gaming else 1.0)
                        score += bundle_price * 0.8 + ram["price"] * 0.1 + (ssd["price"] + psu["price"] + cooler["price"] + case["price"]) * 0.05
                    if best is None or score > best["score"]:
                        best = dict(parts, score=score)
        return best, nearest

    best, nearest = _solve(gpu_pref)
    fallback_note = None
    if gpu_pref != "不限（均衡）" and best is None:
        if gpu_pref == "优先核显":
            # 不能偷偷配独显：保留 nearest（仍是核显方案），由报告说明原因与最低预算。
            pass
        else:
            alt_best, alt_nearest = _solve("不限（均衡）")
            if alt_best is not None:
                best, nearest = alt_best, alt_nearest
                fallback_note = "未找到符合偏好的方案，已回退到：不限（均衡）"

    if best is None and nearest is None:
        if gpu_pref == "优先核显":
            hint = None
            probe = max(1500, int(budget))
            while probe <= 60000:
                if _solve("优先核显", probe)[0] is not None:
                    hint = probe
                    break
                probe += 1000
            msg = ("没有生成出符合「优先核显」的方案。\n"
                   "原因：该用途/预算下没有「带核显 CPU + 核显（无独显）」的可行组合；按语义不能回退到独立显卡。\n")
            if hint is not None:
                msg += "最低预算建议：按当前价格表，该用途核显方案约需 ￥%d（当前预算 ￥%.0f）。\n" % (hint, budget)
            else:
                msg += "最低预算建议：在 ￥60000 以内仍未找到可行核显方案，请换用「办公/家用」用途或核对价格表。\n"
            msg += "\n提示：" + PRICE_NOTE
            return msg
        return "当前价格表下没有满足该用途的配件组合，请提高预算或换一个用途。\n\n提示：" + PRICE_NOTE

    over_budget = best is None
    if best is None:
        best = nearest

    cpu, board, ram, ssd, gpu = best["cpu"], best["board"], best["ram"], best["ssd"], best["gpu"]
    psu, cooler, case = best["psu"], best["cooler"], best["case"]
    diff = best["budget"] - best["total"]
    gpu_brand = brand_of("显卡", gpu)
    gpu_show = gpu["name"] if gpu_brand in (GENERIC_BRAND, "CPU 内置") or gpu["name"].startswith(gpu_brand) else gpu_brand + " " + gpu["name"]
    total_line = "整机参考总价：￥%s" % best["total"]
    if over_budget:
        total_line += "（该预算下最低可行方案）"
    total_line += " / 预算 ￥%.0f（%s ￥%.0f）" % (best["budget"], "剩余" if diff >= 0 else "超支", abs(diff))
    lines = [
        "================ 预算装机配置单（参考） ================",
        "预算：￥%.0f    用途：%s" % (best["budget"], best["usage"]),
        "显卡偏好：%s    实际采用显卡芯片阵营：%s" % (gpu_pref, gpu_vendor(gpu)),
        "生成时间：" + datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "价格基准：%s（%s 参考价，可在 prices.json 自行改价）" % (PRICE_FILE, PRICE_DATE),
    ]
    if fallback_note:
        lines += ["", "【注意】" + fallback_note]
    if gpu_pref == "优先核显" and over_budget:
        lines += ["", "【注意】该预算下没有可行的核显方案，按语义不回退到独立显卡；建议把预算提高到 ￥%d 左右或换用「办公/家用」用途。" % best["total"]]
    if over_budget:
        lines += ["", "注意：按当前行情该预算不足，下面是该用途最低的可行方案，建议把预算提高到 ￥%d 左右，或换一个用途。" % best["total"]]
    lines += [
        "",
        f"CPU：{cpu['name']}（{cpu['socket']}，{cpu['tdp']}W，{'带核显' if cpu.get('igpu') else '无核显'}）    参考价：￥{cpu['price']}",
        f"主板：{board['name']}（品牌：{brand_of('主板', board)}，系列：{series_of('主板', board)}，{board['form']}，{'/'.join(board['ram'])}）    参考价：￥{board['price']}",
        f"内存：{ram['name']}    参考价：￥{ram['price']}",
        f"显卡：{gpu_show}（品牌：{gpu_brand}，系列：{series_of('显卡', gpu)}，{gpu['length']}mm，{gpu['tdp']}W）    参考价：￥{gpu['price']}",
        f"硬盘：{ssd['name']}（{ssd.get('kind', 'SSD')}）    参考价：￥{ssd['price']}",
        f"电源：{psu['name']}    参考价：￥{psu['price']}",
        f"散热：{cooler['name']}（{'水冷 ' + str(cooler.get('radiator', 0)) + 'mm' if cooler.get('radiator') else '风冷 高' + str(cooler['height']) + 'mm'}）    参考价：￥{cooler['price']}",
        f"机箱：{case['name']}（限长 {case['max_gpu']}mm / 限高 {case['max_cooler']}mm / 冷排上限 {case.get('max_radiator', 0)}mm）    参考价：￥{case['price']}",
        "",
        total_line,
        f"总价核对：CPU {cpu['price']} + 主板 {board['price']} + 内存 {ram['price']} + 硬盘 {ssd['price']} + 显卡 {gpu['price']} + 电源 {psu['price']} + 散热 {cooler['price']} + 机箱 {case['price']} = {best['total']}",
        f"预估整机功耗：约 {best['total_tdp']}W，建议电源 ≥ {best['recommended_psu']}W；本单采用 {best['psu_watt']}W",
        "",
        "兼容性说明：",
        f"  - CPU {cpu['socket']} 插槽与主板 {board['socket']} 插槽一致",
        f"  - 内存 {ram['type']} 与主板支持类型 {'/'.join(board['ram'])} 匹配",
        f"  - 主板板型 {board['form']} 可安装到 {case['name']}",
        f"  - 显卡参考长度 {gpu['length']}mm，不超过机箱限长 {case['max_gpu']}mm",
        ("  - 散热器为水冷，冷排 %smm 不超过机箱上限 %smm" % (cooler.get("radiator", 0), case.get("max_radiator", 0))) if cooler.get("radiator") else ("  - 风冷高度 %smm，不超过机箱限高 %smm" % (cooler["height"], case["max_cooler"])),
        f"  - 散热器压制能力 {cooler['max_tdp']}W ≥ CPU 参考功耗 {cpu['tdp']}W",
        f"  - 电源 {psu['watt']}W ≥ 建议 {best['recommended_psu']}W",
        "",
        "提示：" + PRICE_NOTE,
        "",
        "================ 各配件比价入口 ================",
    ]
    part_keywords = [
        ("CPU", clean_keyword(cpu["name"])),
        ("主板", board["name"]),
        ("内存", ram["name"]),
        ("硬盘", ssd["name"]),
        ("显卡", brand_keyword("显卡", gpu["name"])),
        ("电源", psu["name"]),
        ("散热器", cooler["name"]),
        ("机箱", case["name"]),
    ]
    for cat, kw in part_keywords:
        if kw and "核显" not in kw:
            lines.append(f"[{cat}] {kw}")
            for platform, url in build_price_links(kw):
                lines.append(f"  - {platform}：{url}")
            lines.append("")
    return "\n".join(lines)


# ------------------------------ 主界面 ------------------------------


class HardwareApp:
    def __init__(self, root):
        self.root = root
        self.data = None
        self.brand_key = None
        self.latest_report = ""
        self.busy = False
        self.root.title(APP_TITLE + " v" + APP_VERSION)
        self.root.geometry("1000x740")
        self.root.minsize(860, 600)
        self._build_ui()
        self._update_admin_label()
        self.refresh_hardware()

    def _build_ui(self):
        banner(self.root, "硬件工具箱", "检测 / 比价 / 装机模拟 / 预算配置", "v" + APP_VERSION)

        statusbar = ttk.Frame(self.root, style="Status.TFrame", padding=(12, 6))
        statusbar.pack(fill="x", side="bottom")
        self.admin_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(statusbar, textvariable=self.admin_var, style="Status.TLabel").pack(side="left")
        ttk.Label(statusbar, textvariable=self.status_var, style="Status.TLabel").pack(side="right")

        bottom = ttk.Frame(self.root, padding=(12, 4, 12, 8))
        bottom.pack(fill="x", side="bottom")

        body = ttk.Frame(self.root, padding=(12, 10, 12, 0))
        body.pack(fill="both", expand=True)
        self.text = scrolledtext.ScrolledText(body, wrap="word", state="disabled")
        style_text(self.text)
        self.text.pack(fill="both", expand=True)

        def group(title):
            ttk.Label(bottom, text=title, style="Muted.TLabel").pack(anchor="w", pady=(6, 3))

        group("检测与维护")
        row1 = ttk.Frame(bottom)
        row1.pack(fill="x")
        self.btn_refresh = ttk.Button(row1, text="刷新硬件信息", style="Accent.TButton", command=self.refresh_hardware)
        self.btn_refresh.pack(side="left", padx=(0, 8))
        self.btn_driver = ttk.Button(row1, text="检测驱动状态", command=self.check_drivers)
        self.btn_driver.pack(side="left", padx=(0, 8))
        self.btn_bios = ttk.Button(row1, text="检查主板 BIOS", command=self.check_bios, state="disabled")
        self.btn_bios.pack(side="left", padx=(0, 8))
        self.btn_price = ttk.Button(row1, text="本机配件比价", command=self.query_prices, state="disabled")
        self.btn_price.pack(side="left", padx=(0, 8))
        self.btn_catalog = ttk.Button(row1, text="配件价格库", style="Accent.TButton", command=self.open_catalog_window)
        self.btn_catalog.pack(side="left", padx=(0, 8))

        group("官方入口")
        row2 = ttk.Frame(bottom)
        row2.pack(fill="x")
        self.btn_brand = ttk.Button(row2, text="打开主板官网支持页", command=self.open_brand_page, state="disabled")
        self.btn_brand.pack(side="left", padx=(0, 8))
        self.btn_nvidia = ttk.Button(row2, text="NVIDIA 驱动页", command=lambda: self.open_url(DRIVER_URLS["NVIDIA"]))
        self.btn_nvidia.pack(side="left", padx=(0, 8))
        self.btn_intel = ttk.Button(row2, text="Intel 驱动页", command=lambda: self.open_url(DRIVER_URLS["Intel"]))
        self.btn_intel.pack(side="left", padx=(0, 8))
        self.btn_amd = ttk.Button(row2, text="AMD 驱动页", command=lambda: self.open_url(DRIVER_URLS["AMD"]))
        self.btn_amd.pack(side="left", padx=(0, 8))

        group("模拟与配置")
        row3 = ttk.Frame(bottom)
        row3.pack(fill="x")
        self.btn_sim = ttk.Button(row3, text="装机模拟器", style="Accent.TButton", command=self.open_simulator)
        self.btn_sim.pack(side="left", padx=(0, 8))
        self.btn_budget = ttk.Button(row3, text="预算生成配置", style="Accent.TButton", command=self.open_budget_window)
        self.btn_budget.pack(side="left", padx=(0, 8))

    def _update_admin_label(self):
        self.admin_var.set("管理员权限：已提升" if is_admin() else "管理员权限：未提升（建议右键以管理员身份运行）")

    def _set_text(self, content):
        self.latest_report = content
        self.text.configure(state="normal")
        self.text.delete("1.0", "end")
        self.text.insert("1.0", content)
        self.text.configure(state="disabled")

    def _run_task(self, name, task, on_done):
        if self.busy:
            return
        self.busy = True
        self.btn_refresh.configure(state="disabled")
        self.btn_driver.configure(state="disabled")
        self.status_var.set("正在%s..." % name)

        def worker():
            try:
                result, err = task(), None
            except Exception as exc:
                result, err = None, str(exc)
            self.root.after(0, lambda: self._finish(name, result, err, on_done))

        threading.Thread(target=worker, daemon=True).start()

    def _finish(self, name, result, err, on_done):
        self.busy = False
        self.btn_refresh.configure(state="normal")
        self.btn_driver.configure(state="normal")
        if err:
            self.status_var.set("%s失败" % name)
            self._set_text("%s失败：%s" % (name, err))
            return
        on_done(result)

    def refresh_hardware(self):
        self._run_task("采集硬件信息", collect_hardware, self._on_hardware)

    def _on_hardware(self, data):
        self.data = data
        if not data:
            self.brand_key = None
            self._set_text(format_hardware_text(None))
            self.btn_bios.configure(state="disabled")
            self.btn_brand.configure(state="disabled")
            self.btn_price.configure(state="disabled")
            self.status_var.set("硬件信息采集失败")
            return
        self.brand_key = data["brand_key"]
        self._set_text(format_hardware_text(data))
        self.btn_price.configure(state="normal")
        if self.brand_key in BIOS_SUPPORT:
            self.btn_bios.configure(state="normal")
            self.btn_brand.configure(state="normal")
            self.status_var.set("硬件信息已更新（主板：%s）" % BIOS_SUPPORT[self.brand_key]["label"])
        else:
            self.btn_bios.configure(state="disabled")
            self.btn_brand.configure(state="disabled")
            self.status_var.set("硬件信息已更新（暂未收录该主板品牌的官网入口）")

    def check_drivers(self):
        self._run_task("检测驱动状态", collect_drivers, self._on_drivers)

    def _on_drivers(self, data):
        self._set_text(format_driver_text(data))
        self.status_var.set("驱动检测失败" if data is None else "驱动状态检测完成")

    def query_prices(self):
        if not self.data:
            messagebox.showinfo("配件价格", "请先点击“刷新硬件信息”。")
            return
        self._run_task("查询配件价格", lambda: get_price_report(self.data), self._on_prices)

    def _on_prices(self, report_text):
        self._set_text(report_text)
        self.status_var.set("本机配件比价完成（参考价 + 比价入口）")

    # ---------- 配件价格库（查市面上全部配件，不限本机） ----------

    def open_catalog_window(self):
        win = tk.Toplevel(self.root)
        win.title("配件价格库 / 全部配件参考价与比价")
        win.geometry("1040x740")
        win.minsize(880, 580)
        banner(win, "配件价格库", "全部配件参考价 / 比价 / 联网校准", "v" + APP_VERSION)
        style_window(win)

        frame = ttk.Frame(win, padding=12)
        frame.pack(fill="both", expand=True)

        top = ttk.Frame(frame)
        top.pack(fill="x")
        ttk.Label(top, text="类别：").pack(side="left")
        cat_var = tk.StringVar(value="全部")
        cat_cb = ttk.Combobox(top, textvariable=cat_var, values=["全部"] + [label for label, _ in PRICE_TABLES], state="readonly", width=10)
        cat_cb.pack(side="left", padx=(4, 12))
        ttk.Label(top, text="关键词：").pack(side="left")
        kw_var = tk.StringVar()
        kw_entry = ttk.Entry(top, textvariable=kw_var, width=22)
        kw_entry.pack(side="left", padx=(4, 12))
        ttk.Label(top, text="排序：").pack(side="left")
        sort_var = tk.StringVar(value="价格从低到高")
        sort_cb = ttk.Combobox(top, textvariable=sort_var, values=["价格从低到高", "价格从高到低", "名称"], state="readonly", width=14)
        sort_cb.pack(side="left", padx=(4, 12))

        mid = ttk.Frame(frame)
        mid.pack(fill="both", expand=True, pady=(10, 0))
        tree = ttk.Treeview(mid, columns=("cat", "brand", "series", "name", "spec", "price"), show="headings")
        for col, title, width in (("cat", "类别", 55), ("brand", "品牌", 80), ("series", "系列", 165),
                                  ("name", "具体型号", 270), ("spec", "规格", 250), ("price", "参考价(元)", 90)):
            tree.heading(col, text=title)
            tree.column(col, width=width, anchor="w" if col != "price" else "e")
        vsb = ttk.Scrollbar(mid, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        hsb.pack(fill="x")

        count_var = tk.StringVar(value="")
        ttk.Label(frame, textvariable=count_var, style="Muted.TLabel").pack(fill="x", pady=(6, 0))
        detail = scrolledtext.ScrolledText(frame, height=8, state="disabled")
        style_text(detail)
        detail.pack(fill="x", pady=(4, 0))

        btnrow = ttk.Frame(frame)
        btnrow.pack(fill="x", pady=(8, 0))

        current = {"category": "", "name": ""}

        def set_detail(text):
            detail.configure(state="normal")
            detail.delete("1.0", "end")
            detail.insert("1.0", text)
            detail.configure(state="disabled")

        def refresh(*_args):
            rows = get_catalog_items(cat_var.get(), kw_var.get(), sort_var.get())
            tree.delete(*tree.get_children())
            for row in rows:
                tree.insert("", "end", values=(row["category"], row["brand"], row["series"], row["name"], row["spec"], "￥%s" % row["price"]))
            count_var.set("共 %d 款配件（显卡 %d 款，含具体非公版型号）/ 价格表：%s（%s 参考价，可编辑）"
                          % (len(rows), len(SIM_GPUS), price_file_path(), PRICE_DATE))
            if rows:
                tree.selection_set(tree.get_children()[0])
                show_selected()
            else:
                current.update({"category": "", "name": ""})
                set_detail("没有匹配的配件，换个关键词或类别试试。")

        def show_selected(*_args):
            sel = tree.selection()
            if not sel:
                return
            values = tree.item(sel[0], "values")
            if len(values) < 6:
                return
            cat, brand, series, name, spec, price = values
            current.update({"category": cat, "name": name})
            keyword = brand_keyword(cat, name)
            item = item_of(cat, name)
            lines = [
                "选中：[%s] %s" % (cat, name),
                "品牌：%s    系列：%s" % (brand, series),
                "规格：%s" % spec,
                "参考价：%s    价格基准：%s（prices.json，可编辑，非实时成交价）" % (price, PRICE_DATE),
                "",
            ]
            if "核显" in name:
                lines.append("核显是 CPU 自带的，没有独立配件可比价；要独显请在类别里选「显卡」再挑型号。")
            else:
                lines.append("比价入口（搜索词：%s）：" % keyword)
                for platform, url in build_price_links(keyword):
                    lines.append("  %s：%s" % (platform, url))
            if cat == "显卡" and item:
                chip_key = item.get("chip") or item["name"]
                sib = [s for s in SIM_GPUS if (s.get("chip") or "") == chip_key and s["name"] != name]
                lines += ["", "芯片型号：%s" % chip_key]
                if sib:
                    lines.append("同芯片其他在售非公版（%d 款，每个名字单独定价）：" % len(sib))
                    for s in sib[:12]:
                        lines.append("  %s  ￥%s  [%s]" % (s["name"], s["price"], s.get("series", "")))
                    if len(sib) > 12:
                        lines.append("  … 其余可在上方关键词框输入芯片名筛选")
                else:
                    lines.append("该芯片暂未收录具体非公版型号，可在 prices.json 里自行补。")
            lines += ["", "提示：点下方“联网校准参考价”可尝试抓取公开报价页并写回 prices.json；抓取失败时请用比价入口人工核对。"]
            set_detail("\n".join(lines))

        def open_link(platform):
            if not current["name"] or "核显" in current["name"]:
                return
            keyword = brand_keyword(current["category"], current["name"])
            for p, url in build_price_links(keyword):
                if p == platform:
                    self.open_url(url)
                    return

        def reload_table():
            load_price_table()
            refresh()
            self.status_var.set("已重新读取价格表：" + price_file_path())

        def open_price_file():
            try:
                os.startfile(price_file_path())
                self.status_var.set("已打开价格表：" + price_file_path())
            except Exception as exc:
                messagebox.showerror("打开失败", "无法打开价格表：\n%s" % exc)

        def calibrate():
            cat, name = current["category"], current["name"]
            if not name or "核显" in name:
                return
            self.status_var.set("正在联网校准：%s" % name)

            def worker():
                ref = fetch_zol_reference(brand_keyword(cat, name), timeout=6)
                def done():
                    if ref and ref.get("price"):
                        try:
                            value = int(float(ref["price"]))
                        except (TypeError, ValueError):
                            value = None
                        if value and 10 <= value <= 200000:
                            update_price(cat, name, value)
                            refresh()
                            self.status_var.set("已校准 %s → ￥%s（写入 prices.json）" % (name, value))
                            return
                    self.status_var.set("未抓到 %s 的参考价（可能被反爬/改版/超时），请用比价入口" % name)
                try:
                    win.after(0, done)
                except Exception:
                    pass
            threading.Thread(target=worker, daemon=True).start()

        ttk.Button(top, text="刷新列表", style="Accent.TButton", command=refresh).pack(side="left")
        for platform in ("京东", "淘宝", "拼多多", "中关村在线"):
            ttk.Button(btnrow, text=platform + "比价", command=lambda p=platform: open_link(p)).pack(side="left", padx=(0, 8))
        ttk.Button(btnrow, text="联网校准参考价", command=calibrate).pack(side="left", padx=(0, 8))
        ttk.Button(btnrow, text="重读价格表", command=reload_table).pack(side="left", padx=(0, 8))
        ttk.Button(btnrow, text="打开 prices.json", command=open_price_file).pack(side="left")

        cat_cb.bind("<<ComboboxSelected>>", refresh)
        sort_cb.bind("<<ComboboxSelected>>", refresh)
        kw_entry.bind("<Return>", refresh)
        tree.bind("<<TreeviewSelect>>", show_selected)
        win.after(100, refresh)

    def check_bios(self):
        if not self.data:
            messagebox.showinfo("主板 BIOS 检查", "请先点击“刷新硬件信息”。")
            return
        if self.brand_key not in BIOS_SUPPORT:
            messagebox.showinfo("主板 BIOS 检查", "暂未收录该主板品牌的官网支持入口。\n已收录：" + "、".join(x["label"] for x in BIOS_SUPPORT.values()))
            return
        info = BIOS_SUPPORT[self.brand_key]
        bios = self.data["bios"][0] if self.data["bios"] else {}
        version = str(bios.get("SMBIOSBIOSVersion") or "未知").strip()
        text = "主板品牌：%s\n主板型号：%s\n当前 BIOS 版本：%s\nBIOS 发布日期：%s\n\nBIOS 更新需使用官方工具手动操作，本工具只做检测和官网入口，不会自动刷写 BIOS。\n\n是否打开官方支持页面？" % (info["label"], self.data["board_product"], version, fmt_date(bios.get("ReleaseDate")))
        if messagebox.askyesno("主板 BIOS 检查", text):
            self.open_url(info["url"])

    def open_brand_page(self):
        if self.brand_key in BIOS_SUPPORT:
            self.open_url(BIOS_SUPPORT[self.brand_key]["url"])
        else:
            messagebox.showinfo("提示", "暂未收录该主板品牌的官网支持入口。")

    def open_url(self, url):
        try:
            webbrowser.open(url)
            self.status_var.set("已打开页面：" + url)
        except Exception as exc:
            messagebox.showerror("打开网页失败", "无法打开链接：\n%s\n\n%s" % (url, exc))

    # ---------- 装机模拟器 ----------

    def open_simulator(self):
        win = tk.Toplevel(self.root)
        win.title("装机模拟器 / 兼容性检测")
        win.geometry("960x760")
        win.minsize(820, 620)
        banner(win, "装机模拟器", "按兼容性逐级联动 / 模拟开机", "v" + APP_VERSION)
        style_window(win)

        frame = ttk.Frame(win, padding=12)
        frame.pack(fill="both", expand=True)

        choices = [
            ("CPU", SIM_CPUS, 1),
            ("主板", SIM_BOARDS, 1),
            ("内存", SIM_RAMS, 0),
            ("显卡", SIM_GPUS, next((i for i, g in enumerate(SIM_GPUS) if g.get("chip") == "RTX 4060" and "雪豹" in g["name"]), 3)),
            ("硬盘", SIM_SSDS, 1),
            ("电源", SIM_PSUS, 2),
            ("散热器", SIM_COOLERS, 1),
            ("机箱", SIM_CASES, 1),
        ]
        combos = {}
        for idx, (label, data_list, default_idx) in enumerate(choices):
            ttk.Label(frame, text=label).grid(row=idx, column=0, sticky="w", pady=4)
            cb = ttk.Combobox(frame, values=[get_name(x) for x in data_list], state="readonly", width=56)
            if data_list:
                cb.current(min(default_idx, len(data_list) - 1))
            cb.grid(row=idx, column=1, sticky="ew", pady=4, padx=(8, 8))
            combos[label] = (cb, data_list)

        count_var = tk.StringVar(value="已收录 %d 款配件（8 类），电源/散热/机箱限制均参与联动" % (
            len(SIM_CPUS) + len(SIM_BOARDS) + len(SIM_RAMS) + len(SIM_GPUS) + len(SIM_SSDS) + len(SIM_PSUS) + len(SIM_COOLERS) + len(SIM_CASES)))
        ttk.Label(frame, textvariable=count_var, style="Muted.TLabel").grid(row=8, column=0, sticky="w", pady=(4, 0))
        ttk.Label(frame, text="兼容性 / 功耗 / 价格模拟结果").grid(row=9, column=0, sticky="nw", pady=(8, 4))
        result_box = scrolledtext.ScrolledText(frame, height=19, state="disabled")
        style_text(result_box)
        result_box.grid(row=9, column=1, sticky="nsew", pady=(8, 4), padx=(8, 0))
        frame.columnconfigure(1, weight=1)
        frame.rowconfigure(9, weight=1)

        # 显卡有几百款具体型号，给个关键词框快速定位（品牌 / 系列 / 芯片都能搜）。
        gpu_kw_var = tk.StringVar(value="")
        search_row = ttk.Frame(frame)
        search_row.grid(row=12, column=0, columnspan=2, sticky="w", pady=(6, 0))
        ttk.Label(search_row, text="显卡筛选（品牌/系列/芯片，回车生效）：").pack(side="left")
        gpu_kw_entry = ttk.Entry(search_row, textvariable=gpu_kw_var, width=22)
        gpu_kw_entry.pack(side="left", padx=(4, 8))
        ttk.Button(search_row, text="筛选", command=lambda: apply_cascade()).pack(side="left")
        ttk.Button(search_row, text="清空", command=lambda: (gpu_kw_var.set(""), apply_cascade())).pack(side="left", padx=(4, 0))

        strict_var = tk.BooleanVar(value=True)
        filter_var = tk.StringVar(value="")

        def get_item(label):
            """按名称取选中项。级联会改变 values，索引会失效，不能再依赖 current()。"""
            cb, data_list = combos[label]
            item = find_by_name(data_list, cb.get())
            return item or (data_list[0] if data_list else None)

        def gpu_kw():
            return gpu_kw_var.get().strip().lower().replace(" ", "")

        def gpu_match(g):
            k = gpu_kw()
            if not k:
                return True
            return (k in g["name"].lower().replace(" ", "")
                    or k in series_of("显卡", g).lower().replace(" ", "")
                    or k in brand_of("显卡", g).lower())

        def set_options(label, items):
            cb, _ = combos[label]
            names = [x["name"] for x in items] or [""]
            old = cb.get()
            cb.configure(values=names)
            cb.set(old if old in names else names[0])

        def apply_cascade(*_args):
            """CPU 插槽 → 主板 → 内存代数/机箱板型 → 显卡限长 → 风冷限高/冷排 → 电源瓦数。"""
            if not strict_var.get():
                for label, data_list, _ in choices:
                    cb, _ = combos[label]
                    items = [x for x in data_list if gpu_match(x)] if label == "显卡" else data_list
                    cb.configure(values=[x["name"] for x in items])
                filter_var.set("联动已关闭：显示全部配件，不兼容的地方会在结果里逐条报错。")
                run_check()
                return
            cpu = get_item("CPU")
            # 双向联动：机箱也会反过来限制主板板型（先选 ITX 机箱 → 主板只剩 ITX 板）
            case_now = get_item("机箱")
            boards = [b for b in SIM_BOARDS
                      if b["socket"] == cpu["socket"] and (case_now is None or b["form"] in case_now["forms"])]
            if not boards:
                boards = [b for b in SIM_BOARDS if b["socket"] == cpu["socket"]]
            set_options("主板", boards)
            board = get_item("主板")
            if not board:
                return
            set_options("内存", [r for r in SIM_RAMS if r["type"] in board["ram"]])
            set_options("机箱", [c for c in SIM_CASES if board["form"] in c["forms"]])
            case = get_item("机箱")

            def cooler_fits(cooler):
                radiator = int(cooler.get("radiator") or 0)
                if radiator > 0:
                    return radiator <= int(case.get("max_radiator") or 0)
                return cooler["height"] <= case["max_cooler"]

            gpus = [g for g in SIM_GPUS if g["length"] <= case["max_gpu"] and gpu_match(g)]
            if not gpus:  # 筛选无结果时退回按限长筛选，避免下拉框空掉
                gpus = [g for g in SIM_GPUS if g["length"] <= case["max_gpu"]]
            set_options("显卡", gpus)
            gpu = get_item("显卡")
            set_options("散热器", [c for c in SIM_COOLERS if cooler_fits(c)])
            _, need_psu = recommend_power(cpu["tdp"], gpu["tdp"])
            psus = [p for p in SIM_PSUS if p["watt"] >= need_psu]
            set_options("电源", psus or [max(SIM_PSUS, key=lambda p: p["watt"])])
            filter_var.set(
                "联动：CPU %s → 主板 %s/%s → 内存 %s → 机箱 %s（显卡≤%smm / 风冷≤%smm / 冷排≤%smm）→ 电源≥%sW"
                % (cpu["socket"], cpu["socket"], board["form"], "/".join(board["ram"]), case["name"],
                   case["max_gpu"], case["max_cooler"], case.get("max_radiator", 0), need_psu)
            )
            if gpu_kw():
                filter_var.set("显卡筛选：%s（%d 款可选） | %s" % (gpu_kw_var.get().strip(), len(gpus), filter_var.get()))
            run_check()

        def run_check(*_args):
            cpu = get_item("CPU")
            board = get_item("主板")
            ram = get_item("内存")
            gpu = get_item("显卡")
            ssd = get_item("硬盘")
            psu = get_item("电源")
            cooler = get_item("散热器")
            case = get_item("机箱")

            errors, total_tdp, rec_psu, total_price = check_sim_build(cpu, board, ram, gpu, ssd, psu, cooler, case)
            lines = [
                "================ 装机模拟器结果 ================",
                f"CPU：{cpu['name']} | 插槽 {cpu['socket']} | 功耗 {cpu['tdp']}W | {'带核显' if cpu.get('igpu') else '无核显'} | 参考价 ￥{cpu['price']}",
                f"主板：{board['name']} | 品牌 {brand_of('主板', board)} | 系列 {series_of('主板', board)} | 插槽 {board['socket']} | 支持内存 {'/'.join(board['ram'])} | 板型 {board['form']} | 参考价 ￥{board['price']}",
                f"内存：{ram['name']} | 类型 {ram['type']} | 参考价 ￥{ram['price']}",
                f"显卡：{gpu['name']} | 品牌 {brand_of('显卡', gpu)} | 系列 {series_of('显卡', gpu)} | 功耗 {gpu['tdp']}W | 长度 {gpu['length']}mm | 参考价 ￥{gpu['price']}",
                f"硬盘：{ssd['name']} | {ssd.get('kind', 'SSD')} | 参考价 ￥{ssd['price']}",
                f"电源：{psu['name']} | {psu['watt']}W | 参考价 ￥{psu['price']}",
                f"散热：{cooler['name']} | 最大压制 {cooler['max_tdp']}W | " + (f"水冷 {cooler.get('radiator', 0)}mm" if cooler.get("radiator") else f"高 {cooler['height']}mm") + f" | 参考价 ￥{cooler['price']}",
                f"机箱：{case['name']} | 支持板型 {'/'.join(case['forms'])} | 显卡限长 {case['max_gpu']}mm | 风冷限高 {case['max_cooler']}mm | 冷排上限 {case.get('max_radiator', 0)}mm | 参考价 ￥{case['price']}",
                "",
                f"预估整机功耗：约 {total_tdp}W",
                f"建议电源：至少 {rec_psu}W",
                f"配件参考总价：￥{total_price}",
                "",
            ]
            if not cpu.get("igpu") and gpu.get("price", 0) == 0:
                lines.append("⚠️ 该 CPU 无核显且选择了“核显（无独显）”，整机无法输出画面，请改选独立显卡或带核显的 CPU。")
            if errors:
                lines.append("❌ 兼容性检测未通过：")
                for e in errors:
                    lines.append("  - " + e)
            elif cpu.get("igpu") or gpu.get("price", 0) > 0:
                lines.append("✅ 兼容性检测通过，模拟开机点亮成功！")
            else:
                lines.append("❌ 兼容性检测未通过：没有可输出画面的显卡。")
            lines += ["", "提示：" + PRICE_NOTE, "本模拟器不自动购买配件；机箱/散热数据为常见装机参考值，冷门型号请以厂商规格为准。"]

            result_box.configure(state="normal")
            result_box.delete("1.0", "end")
            result_box.insert("1.0", "\n".join(lines))
            result_box.configure(state="disabled")

        ttk.Checkbutton(frame, text="按兼容性联动筛选（关掉可自由搭配看报错）", variable=strict_var, command=apply_cascade).grid(row=8, column=1, sticky="e")
        btn = ttk.Button(frame, text="检测兼容性 / 模拟开机", style="Accent.TButton", command=run_check)
        btn.grid(row=10, column=1, sticky="e", pady=(4, 0), padx=(8, 0))
        ttk.Label(frame, textvariable=filter_var, style="Muted.TLabel", wraplength=760).grid(row=11, column=0, columnspan=2, sticky="w", pady=(6, 0))

        for label, (cb, _data_list) in combos.items():
            cb.bind("<<ComboboxSelected>>", apply_cascade)
        gpu_kw_entry.bind("<Return>", lambda _e: apply_cascade())

        # 默认先跑一次联动 + 兼容性检测
        win.after(100, apply_cascade)

    # ---------- 预算配置生成器 ----------

    def open_budget_window(self):
        win = tk.Toplevel(self.root)
        win.title("预算装机配置生成器")
        win.geometry("980x740")
        win.minsize(840, 580)
        banner(win, "预算装机配置生成器", "按 2026-12 本地参考价出单 / 可改价", "v" + APP_VERSION)
        style_window(win)

        frame = ttk.Frame(win, padding=12)
        frame.pack(fill="both", expand=True)

        top = ttk.Frame(frame)
        top.pack(fill="x")

        ttk.Label(top, text="预算（元）：").pack(side="left")
        budget_var = tk.StringVar(value="5000")
        budget_entry = ttk.Entry(top, textvariable=budget_var, width=10)
        budget_entry.pack(side="left", padx=(4, 12))

        ttk.Label(top, text="用途：").pack(side="left")
        usage_var = tk.StringVar(value="主流3A游戏")
        usage_cb = ttk.Combobox(
            top,
            textvariable=usage_var,
            values=["办公/家用", "网游/竞技", "主流3A游戏", "2K高刷游戏", "视频剪辑/生产力", "AI入门/本地模型"],
            state="readonly",
            width=20,
        )
        usage_cb.pack(side="left", padx=(4, 12))

        ttk.Label(top, text="显卡偏好：").pack(side="left")
        pref_var = tk.StringVar(value=GPU_PREFERENCE_CHOICES[0])
        pref_cb = ttk.Combobox(
            top,
            textvariable=pref_var,
            values=GPU_PREFERENCE_CHOICES,
            state="readonly",
            width=14,
        )
        pref_cb.pack(side="left", padx=(4, 12))
        pref_cb.bind("<<ComboboxSelected>>", lambda _e: do_generate())

        result_box = scrolledtext.ScrolledText(frame, state="disabled", height=30)
        style_text(result_box)
        result_box.pack(fill="both", expand=True, pady=(10, 0))

        def do_generate(*_args):
            try:
                b = float(budget_var.get().strip())
            except ValueError:
                messagebox.showwarning("预算错误", "请输入有效数字预算，例如 5000")
                return
            if b <= 0:
                messagebox.showwarning("预算错误", "预算必须大于 0。")
                return
            # 每次生成都重读 prices.json，保证在价格库/文件里改过的价立即生效
            load_price_table()
            report = generate_budget_build(b, usage_var.get(), pref_var.get())
            result_box.configure(state="normal")
            result_box.delete("1.0", "end")
            result_box.insert("1.0", report)
            result_box.configure(state="disabled")

        ttk.Button(top, text="生成配置单", style="Accent.TButton", command=do_generate).pack(side="left")

        def open_price_file():
            try:
                os.startfile(price_file_path())
                self.status_var.set("已打开价格表：" + price_file_path())
            except Exception as exc:
                messagebox.showerror("打开失败", "无法打开价格表：\n%s" % exc)

        ttk.Button(top, text="打开价格表改价", command=open_price_file).pack(side="left", padx=(8, 0))
        ttk.Button(top, text="重读价格表并生成", command=do_generate).pack(side="left", padx=(8, 0))
        win.after(100, do_generate)


def main():
    if sys.platform != "win32":
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showwarning(APP_TITLE, "本工具仅支持 Windows 系统。")
        except Exception:
            pass
        return
    root = tk.Tk()
    setup_theme(root)
    HardwareApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
