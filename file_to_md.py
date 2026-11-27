#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""file_to_md.py — 批量把本地文档转换为 Markdown（转换引擎：MinerU）。

支持格式
    PDF                 直接交给 MinerU 解析（含扫描件 OCR）
    图片 png/jpg/jpeg/bmp/tif/tiff/webp   直接交给 MinerU
    Excel xlsx/xls      LibreOffice 转 PDF 后交给 MinerU
    Word  doc/docx      同上
    PPT   ppt/pptx      同上

产物统一写入 <工作区>/output/markdown/，所有临时文件亦限定在工作区内。

用法示例
    python file_to_md.py 报告.pdf
    python file_to_md.py 合同.pdf 票据.jpg 台账.xlsx
    python file_to_md.py D:/案件/材料 -r --lang ch
    python file_to_md.py 台账.xlsx --if-exists rename --json
    python file_to_md.py --list-supported
"""

from __future__ import annotations

import argparse
import base64
import datetime as _dt
import json
import os
import re
import shlex
import shutil
import subprocess
import sys
import time
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Sequence

__version__ = "1.1.0"

# ---------------------------------------------------------------- 常量

#: 可直接交给 MinerU 的扩展名
DIRECT_EXTS = {".pdf"} | {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}
#: 需要先转成 PDF 的 Office 扩展名
OFFICE_EXTS = {".docx", ".doc", ".pptx", ".ppt", ".xlsx", ".xls"}
ALL_EXTS = DIRECT_EXTS | OFFICE_EXTS

EXIT_OK = 0
EXIT_PARTIAL = 1
EXIT_FATAL = 2

FLAVOR_LABEL = {
    "kit": "MinerU 4.x 本地解析（mineru-kit parse）",
    "classic": "MinerU 1.x/2.x/3.x 流水线（mineru -p -o）",
    "server": "MinerU 4.x 服务模式（mineru parse + 本地 server）",
}


class ConvertError(RuntimeError):
    """转换流程中可预期的错误。"""


class MemoryGuardAbort(ConvertError):
    """内存保护触发：应立即终止整批任务。"""


# ---------------------------------------------------------------- 工具函数


def log(msg: str, *, quiet: bool = False, stream=sys.stderr) -> None:
    if quiet:
        return
    stamp = _dt.datetime.now().strftime("%H:%M:%S")
    print(f"[{stamp}] {msg}", file=stream, flush=True)


def human_size(num: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if num < 1024 or unit == "GB":
            return f"{num:.0f}{unit}" if unit == "B" else f"{num:.1f}{unit}"
        num /= 1024.0
    return f"{num:.1f}GB"


def ensure_inside(path: Path, root: Path, label: str) -> Path:
    """把 path 解析为绝对路径并确认位于 root 之内，否则抛错。"""
    resolved = path.resolve()
    root_resolved = root.resolve()
    try:
        resolved.relative_to(root_resolved)
    except ValueError:
        raise ConvertError(
            f"{label}指向工作区之外：{resolved}\n  允许的根目录：{root_resolved}"
        ) from None
    return resolved


def safe_stem(stem: str) -> str:
    """清洗文件名主干，去掉 Windows 非法字符。"""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", stem).strip()
    cleaned = cleaned.rstrip(". ")
    return cleaned or "untitled"


# ---------------------------------------------------------------- 内存监测与保护

GB = 1024 ** 3


@dataclass
class MemoryStatus:
    total_gb: float
    available_gb: float
    load_percent: int
    commit_available_gb: float | None = None

    def describe(self) -> str:
        text = f"可用 {self.available_gb:.1f}/{self.total_gb:.1f} GB，负载 {self.load_percent}%"
        if self.commit_available_gb is not None:
            text += f"，提交可用 {self.commit_available_gb:.1f} GB"
        return text


def read_memory() -> MemoryStatus | None:
    """读取当前物理内存状况；平台不支持时返回 None。"""
    if sys.platform == "win32":
        try:
            import ctypes

            class MEMORYSTATUSEX(ctypes.Structure):
                _fields_ = [
                    ("dwLength", ctypes.c_ulong),
                    ("dwMemoryLoad", ctypes.c_ulong),
                    ("ullTotalPhys", ctypes.c_ulonglong),
                    ("ullAvailPhys", ctypes.c_ulonglong),
                    ("ullTotalPageFile", ctypes.c_ulonglong),
                    ("ullAvailPageFile", ctypes.c_ulonglong),
                    ("ullTotalVirtual", ctypes.c_ulonglong),
                    ("ullAvailVirtual", ctypes.c_ulonglong),
                    ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
                ]

            status = MEMORYSTATUSEX()
            status.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
            if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):
                return None
            return MemoryStatus(
                total_gb=status.ullTotalPhys / GB,
                available_gb=status.ullAvailPhys / GB,
                load_percent=int(status.dwMemoryLoad),
                commit_available_gb=status.ullAvailPageFile / GB,
            )
        except Exception:
            return None

    if sys.platform.startswith("linux"):
        try:
            info: dict[str, int] = {}
            for line in Path("/proc/meminfo").read_text().splitlines():
                key, _, rest = line.partition(":")
                if rest.strip():
                    info[key.strip()] = int(rest.split()[0]) * 1024
            total = info.get("MemTotal", 0)
            avail = info.get("MemAvailable") or info.get("MemFree", 0)
            if not total:
                return None
            return MemoryStatus(total / GB, avail / GB, int((1 - avail / total) * 100))
        except Exception:
            return None
    return None


def wait_for_memory(need_gb: float, wait_s: int, quiet: bool) -> MemoryStatus | None:
    """等待可用内存达到安全线；超时后返回最后一次读数（可能仍不足）。"""
    status = read_memory()
    if status is None or need_gb <= 0:
        return status
    if status.available_gb >= need_gb:
        return status

    log(
        f"可用内存 {status.available_gb:.1f} GB，低于安全线 {need_gb:.1f} GB，最多等待 {wait_s}s ……",
        quiet=quiet,
    )
    deadline = time.time() + max(wait_s, 0)
    while time.time() < deadline:
        time.sleep(3)
        status = read_memory()
        if status and status.available_gb >= need_gb:
            log(f"内存已回升至 {status.available_gb:.1f} GB，继续转换", quiet=quiet)
            return status
    return status


def cap_process_memory(proc: subprocess.Popen, cap_gb: float) -> str | None:
    """把子进程放进作业对象并设硬性内存上限，超限由系统直接终止。

    返回错误说明字符串；成功返回 None。仅 Windows 有效。
    """
    if sys.platform != "win32" or cap_gb <= 0:
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class IO_COUNTERS(ctypes.Structure):
            _fields_ = [
                ("ReadOperationCount", ctypes.c_ulonglong),
                ("WriteOperationCount", ctypes.c_ulonglong),
                ("OtherOperationCount", ctypes.c_ulonglong),
                ("ReadTransferCount", ctypes.c_ulonglong),
                ("WriteTransferCount", ctypes.c_ulonglong),
                ("OtherTransferCount", ctypes.c_ulonglong),
            ]

        class JOBOBJECT_BASIC_LIMIT_INFORMATION(ctypes.Structure):
            _fields_ = [
                ("PerProcessUserTimeLimit", ctypes.c_longlong),
                ("PerJobUserTimeLimit", ctypes.c_longlong),
                ("LimitFlags", wintypes.DWORD),
                ("MinimumWorkingSetSize", ctypes.c_size_t),
                ("MaximumWorkingSetSize", ctypes.c_size_t),
                ("ActiveProcessLimit", wintypes.DWORD),
                ("Affinity", ctypes.c_size_t),
                ("PriorityClass", wintypes.DWORD),
                ("SchedulingClass", wintypes.DWORD),
            ]

        class JOBOBJECT_EXTENDED_LIMIT_INFORMATION(ctypes.Structure):
            _fields_ = [
                ("BasicLimitInformation", JOBOBJECT_BASIC_LIMIT_INFORMATION),
                ("IoInfo", IO_COUNTERS),
                ("ProcessMemoryLimit", ctypes.c_size_t),
                ("JobMemoryLimit", ctypes.c_size_t),
                ("PeakProcessMemoryUsed", ctypes.c_size_t),
                ("PeakJobMemoryUsed", ctypes.c_size_t),
            ]

        JOB_OBJECT_LIMIT_PROCESS_MEMORY = 0x00000100
        JobObjectExtendedLimitInformation = 9

        kernel32 = ctypes.windll.kernel32
        job = kernel32.CreateJobObjectW(None, None)
        if not job:
            return "无法创建作业对象"

        info = JOBOBJECT_EXTENDED_LIMIT_INFORMATION()
        info.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_PROCESS_MEMORY
        info.ProcessMemoryLimit = int(cap_gb * GB)
        if not kernel32.SetInformationJobObject(
            job, JobObjectExtendedLimitInformation, ctypes.byref(info), ctypes.sizeof(info)
        ):
            kernel32.CloseHandle(job)
            return "无法设置作业内存上限"

        handle = getattr(proc, "_handle", None)
        if handle is None:
            kernel32.CloseHandle(job)
            return "无法取得子进程句柄"
        if not kernel32.AssignProcessToJobObject(job, int(handle)):
            kernel32.CloseHandle(job)
            return "无法将子进程加入作业对象"
        return None
    except Exception as exc:  # 兜底：限流失败不影响主流程
        return f"{type(exc).__name__}: {exc}"



@dataclass
class InputItem:
    """一个待转换文件，及其在输出目录中的相对位置。"""

    path: Path
    rel_dir: Path  # 相对输出根的子目录；Path(".") 表示直接放在根下


def iter_inputs(
    raw_inputs: Sequence[str],
    recursive: bool,
    keep_structure: bool = True,
    exclude: Sequence[Path] = (),
    exclude_names: Sequence[str] = (),
) -> tuple[list[InputItem], list[str]]:
    """展开输入：文件照收，目录按需递归。

    目录输入且 keep_structure 为真时，返回的 rel_dir 为「根目录名 + 目录内子路径」，
    以便输出目录还原原有层级；否则 rel_dir 为 "."（全部平铺到输出根）。
    """
    items: list[InputItem] = []
    problems: list[str] = []
    seen: set[Path] = set()
    excluded = [e.resolve() for e in exclude]
    names = {n.lower() for n in exclude_names if n}

    def is_excluded(candidate: Path) -> bool:
        for root in excluded:
            try:
                candidate.relative_to(root)
                return True
            except ValueError:
                continue
        if names:
            for parent in candidate.parents:
                if parent.name.lower() in names:
                    return True
        return False

    def add(candidate: Path, rel_dir: Path) -> None:
        resolved = candidate.resolve()
        if resolved in seen or is_excluded(resolved):
            return
        seen.add(resolved)
        items.append(InputItem(resolved, rel_dir))

    for raw in raw_inputs:
        p = Path(raw).expanduser()
        if not p.exists():
            problems.append(f"路径不存在：{raw}")
            continue

        if p.is_dir():
            base = p.resolve()
            prefix = Path(base.name) if keep_structure else Path(".")
            if recursive:
                children = sorted(c for c in base.rglob("*") if c.is_file())
            else:
                children = sorted(c for c in base.glob("*") if c.is_file())
            for child in children:
                sub = child.parent.relative_to(base)
                add(child, prefix / sub if keep_structure else Path("."))
        else:
            add(p, Path("."))

    return items, problems


# ---------------------------------------------------------------- MinerU 适配层

@dataclass
class ParseOptions:
    """一次解析请求的可选参数。"""

    backend: str | None = None
    lang: str | None = None
    device: str | None = None
    formula: bool | None = None
    table: bool | None = None
    source: str | None = None
    tier: str | None = None
    ocr_mode: str | None = None
    pages: str | None = None


@dataclass
class MinerU:
    """封装 MinerU 命令行：发现入口、识别版本形态、组装参数、执行。

    MinerU 存在三种互不兼容的命令行形态，本类按可用性自动选择：
      kit     : mineru-kit parse <file> -o <dir> -f markdown     （4.x，本地批量解析，首选）
      classic : mineru -p <file> -o <dir> -b pipeline            （1.x/2.x/3.x）
      server  : mineru parse <file> -o <file.md>                 （4.x 服务模式，需本地 server）
    """

    explicit: str | None = None
    extra_args: list[str] = field(default_factory=list)
    quiet: bool = False
    allow_telemetry: bool = False
    mineru_home: str | None = None
    device: str | None = None
    _root: list[str] | None = None
    _prefix: list[str] | None = None
    _flavor: str = ""
    _help: str = ""

    # -- 内部：候选入口
    def _candidates(self, exe_names: Sequence[str]) -> list[list[str]]:
        found: list[list[str]] = []

        def add(argv: list[str] | None) -> None:
            if argv and argv not in found:
                found.append(argv)

        if self.explicit:
            parts = shlex.split(self.explicit, posix=False)
            if Path(parts[0]).name.lower() in {name.lower() for name in exe_names} or len(parts) > 1:
                add(parts)

        env_cmd = os.environ.get("MINERU_CMD")
        if env_cmd:
            parts = shlex.split(env_cmd, posix=False)
            if Path(parts[0]).name.lower() in {name.lower() for name in exe_names}:
                add(parts)

        for name in exe_names:
            hit = shutil.which(name)
            if hit:
                add([hit])
            scripts = Path(sys.executable).parent
            for suffix in (".exe", ""):
                candidate = scripts / f"{name}{suffix}"
                if candidate.exists():
                    add([str(candidate)])
        return found

    @staticmethod
    def _help_of(argv: list[str]) -> str:
        try:
            probe = subprocess.run(
                argv + ["--help"],
                capture_output=True,
                text=True,
                timeout=180,
                encoding="utf-8",
                errors="replace",
            )
        except (OSError, subprocess.SubprocessError):
            return ""
        text = f"{probe.stdout or ''}\n{probe.stderr or ''}"
        return text if probe.returncode == 0 else ""

    # -- 入口与形态识别
    def detect(self) -> None:
        if self._prefix is not None:
            return

        attempts: list[str] = []

        # 1) MinerU 4.x 的本地批量解析器（首选：单进程、无需常驻服务）
        for cand in self._candidates(["mineru-kit"]):
            text = self._help_of(cand + ["parse"])
            if text and "--output" in text:
                self._root, self._prefix, self._flavor, self._help = cand, cand + ["parse"], "kit", text
                log(f"识别到 MinerU 形态：{FLAVOR_LABEL['kit']}", quiet=self.quiet)
                return
            attempts.append(f"{' '.join(cand)} parse -> 不可用")

        # 2) mineru 主命令：区分流水线模式与服务模式
        for cand in self._candidates(["mineru"]):
            text = self._help_of(cand)
            if not text:
                attempts.append(f"{' '.join(cand)} -> 无法执行")
                continue
            if re.search(r"(?<![\w-])-p(?![\w-])", text) and re.search(r"(?<![\w-])-o(?![\w-])", text):
                self._root, self._prefix, self._flavor, self._help = cand, cand, "classic", text
                log(f"识别到 MinerU 形态：{FLAVOR_LABEL['classic']}", quiet=self.quiet)
                return
            parse_text = self._help_of(cand + ["parse"])
            if parse_text and "--output" in parse_text:
                self._root = cand
                self._prefix = cand + ["parse"]
                self._flavor = "server"
                self._help = parse_text
                log(f"识别到 MinerU 形态：{FLAVOR_LABEL['server']}", quiet=self.quiet)
                return
            attempts.append(f"{' '.join(cand)} -> 形态未知")

        detail = "\n  ".join(attempts) if attempts else "未找到任何候选命令"
        raise ConvertError(
            "未检测到可用的 MinerU 命令行。\n"
            "  安装方式：pip install -U \"mineru[core]\"\n"
            "  已安装但仍报错时，用 --mineru-cmd 指定可执行文件完整路径。\n"
            f"  已尝试：\n  {detail}"
        )

    @property
    def flavor(self) -> str:
        self.detect()
        return self._flavor

    def describe(self) -> str:
        return FLAVOR_LABEL.get(self.flavor, self.flavor)

    def version(self) -> str:
        try:
            self.detect()
        except ConvertError:
            return "未知"
        for flag in ("--version", "version"):
            try:
                out = subprocess.run(
                    self._root + [flag],
                    capture_output=True,
                    text=True,
                    timeout=120,
                    encoding="utf-8",
                    errors="replace",
                )
            except (OSError, subprocess.SubprocessError):
                continue
            lines = [ln.strip() for ln in (out.stdout or out.stderr or "").splitlines() if ln.strip()]
            if out.returncode == 0 and lines:
                return lines[0]
        return "未知"

    def _supports(self, *flags: str) -> bool:
        return any(re.search(rf"(?<![\w-]){re.escape(flag)}(?![\w-])", self._help) for flag in flags)

    # -- 执行
    def _env(self) -> dict[str, str]:
        env = os.environ.copy()
        # 默认关闭 MinerU 遥测，避免任何使用数据外发；确需上报可加 --allow-telemetry
        env.setdefault("MINERU_TELEMETRY_DISABLED", "0" if self.allow_telemetry else "1")
        if self.mineru_home:
            env["MINERU_HOME"] = str(Path(self.mineru_home).expanduser())
        # MinerU 4.x 本地解析通过该变量选择设备；核显 GPU 会额外占用系统内存
        if self.device:
            choice = self.device.lower()
            if choice in {"auto", "cpu", "gpu"}:
                env["MINERU_MODEL_ONNX_DEVICE"] = choice
        return env

    def _ensure_server(self, timeout: int) -> None:
        """服务模式下确保本地 server 已启动。"""
        status = subprocess.run(
            self._root + ["server", "status"],
            capture_output=True, text=True, timeout=120,
            encoding="utf-8", errors="replace", env=self._env(),
        )
        text = f"{status.stdout or ''}{status.stderr or ''}".lower()
        if "not running" not in text:
            return
        log("启动 MinerU 本地服务 ……", quiet=self.quiet)
        start = subprocess.run(
            self._root + ["server", "start"],
            capture_output=True, text=True, timeout=max(timeout, 300),
            encoding="utf-8", errors="replace", env=self._env(),
        )
        if start.returncode != 0:
            raise ConvertError(
                "MinerU 本地服务启动失败："
                f"{(start.stderr or start.stdout or '').strip()[:400]}"
            )

    def build_command(self, src: Path, out_dir: Path, opts: ParseOptions) -> tuple[list[str], str]:
        """返回 (完整命令, 输出形态 'dir' 或 'file')。"""
        self.detect()
        extra = list(self.extra_args)

        if self._flavor == "kit":
            cmd = self._prefix + [str(src), "-o", str(out_dir), "-f", "markdown"]
            if opts.tier and self._supports("--tier"):
                cmd += ["--tier", opts.tier]
            if opts.ocr_mode and self._supports("--ocr-mode"):
                cmd += ["--ocr-mode", opts.ocr_mode]
            if opts.pages and self._supports("--pages", "-p"):
                cmd += ["--pages", opts.pages]
            return cmd + extra, "dir"

        if self._flavor == "classic":
            cmd = self._prefix + ["-p", str(src), "-o", str(out_dir)]
            if opts.backend:
                flag = "-b" if self._supports("-b", "--backend") else "-m"
                cmd += [flag, opts.backend]
            if opts.lang and self._supports("-l", "--lang"):
                cmd += ["-l", opts.lang]
            if opts.device and self._supports("-d", "--device"):
                cmd += ["-d", opts.device]
            if opts.formula is not None and self._supports("-f", "--formula"):
                cmd += ["-f", "true" if opts.formula else "false"]
            if opts.table is not None and self._supports("-t", "--table"):
                cmd += ["-t", "true" if opts.table else "false"]
            if opts.source and self._supports("-e", "--source"):
                cmd += ["-e", opts.source]
            if opts.pages and self._supports("-s", "--start"):
                cmd += ["-s", opts.pages]
            return cmd + extra, "dir"

        # server 模式：输出到具体文件
        out_file = out_dir / f"{src.stem}.md"
        cmd = self._prefix + [str(src), "-o", str(out_file), "--wait", "900", "--force"]
        if opts.pages and self._supports("--pages", "-p"):
            cmd += ["--pages", opts.pages]
        return cmd + extra, "file"

    def run(
        self,
        src: Path,
        job_dir: Path,
        opts: ParseOptions,
        *,
        timeout: int,
        log_path: Path,
        mem_floor_gb: float = 0.0,
        mem_interval: float = 2.0,
        mem_cap_gb: float = 0.0,
    ) -> float | None:
        """执行 MinerU，并在运行期间持续采样可用内存；返回最低可用内存（GB）。"""
        self.detect()
        if self._flavor == "server":
            self._ensure_server(timeout)

        job_dir.mkdir(parents=True, exist_ok=True)
        cmd, _kind = self.build_command(src, job_dir, opts)
        log_path.parent.mkdir(parents=True, exist_ok=True)
        started = time.time()
        lowest: float | None = None
        killed = False
        timed_out = False

        with open(log_path, "a", encoding="utf-8") as logf:
            logf.write(f"\n=== {_dt.datetime.now().isoformat(timespec='seconds')} ===\n")
            logf.write("命令：" + " ".join(cmd) + "\n")
            logf.flush()
            try:
                proc = subprocess.Popen(
                    cmd,
                    stdout=logf,
                    stderr=subprocess.STDOUT,
                    cwd=str(log_path.parent),
                    env=self._env(),
                )
            except OSError as exc:
                raise ConvertError(f"无法启动 MinerU：{exc}") from None

            cap_error = cap_process_memory(proc, mem_cap_gb)
            if cap_error:
                logf.write(f"[warn] 内存硬上限未生效：{cap_error}\n")

            deadline = started + timeout
            interval = max(mem_interval, 0.5) if mem_floor_gb > 0 else 5.0

            while True:
                try:
                    proc.wait(timeout=interval)
                    break
                except subprocess.TimeoutExpired:
                    pass

                status = read_memory()
                if status:
                    lowest = status.available_gb if lowest is None else min(lowest, status.available_gb)
                    if mem_floor_gb > 0 and status.available_gb < mem_floor_gb:
                        killed = True
                        proc.kill()
                        proc.wait()
                        logf.write(f"[abort] 可用内存降至 {status.available_gb:.1f} GB，已终止 MinerU\n")
                        break
                if time.time() > deadline:
                    timed_out = True
                    proc.kill()
                    proc.wait()
                    break

        elapsed = time.time() - started
        if killed:
            raise MemoryGuardAbort(
                f"可用内存跌破安全底线（{mem_floor_gb:.1f} GB），已主动终止本次解析以避免系统卡死。\n"
                "  建议：关闭其他占内存的程序后重试，或用 --mem-floor 调低底线、--pages 限制页数。\n"
                f"  日志：{log_path}"
            )
        if timed_out:
            raise ConvertError(
                f"MinerU 执行超时（{timeout}s）。可用 --timeout 放宽，日志：{log_path}"
            )
        if proc.returncode != 0:
            hint = f"\n  可能触及 --max-mem-gb={mem_cap_gb:.1f} 的内存硬上限。" if mem_cap_gb > 0 else ""
            raise ConvertError(
                f"MinerU 退出码 {proc.returncode}（耗时 {elapsed:.0f}s）。{hint}\n"
                f"  日志尾部：\n{_tail(log_path, 25)}\n  完整日志：{log_path}"
            )

        log(f"MinerU 解析完成，耗时 {elapsed:.1f}s", quiet=self.quiet)
        if lowest is not None:
            log(f"解析期间最低可用内存：{lowest:.1f} GB", quiet=self.quiet)
        return lowest


def _tail(path: Path, lines: int) -> str:
    try:
        content = path.read_text(encoding="utf-8", errors="replace").splitlines()
    except OSError:
        return "  （无法读取日志）"
    return "\n".join("  " + line for line in content[-lines:])


# ---------------------------------------------------------------- 预处理：Office → PDF


def find_soffice(explicit: str | None = None) -> str | None:
    if explicit:
        return explicit if Path(explicit).exists() or shutil.which(explicit) else None
    for name in ("soffice", "soffice.exe", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    for base in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        r"C:\Program Files\LibreOffice 7\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
    ):
        if Path(base).exists():
            return base
    return None


def office_to_pdf(src: Path, work_dir: Path, soffice: str, timeout: int) -> Path:
    """用 LibreOffice 无头模式把 Office 文档转成 PDF，返回 PDF 路径。"""
    work_dir.mkdir(parents=True, exist_ok=True)
    profile = work_dir / "lo-profile"
    cmd = [
        soffice,
        f"-env:UserInstallation=file://{profile.as_posix()}",
        "--headless",
        "--norestore",
        "--convert-to",
        "pdf",
        "--outdir",
        str(work_dir),
        str(src),
    ]
    try:
        proc = subprocess.run(
            cmd, capture_output=True, text=True, timeout=timeout,
            encoding="utf-8", errors="replace",
        )
    except subprocess.TimeoutExpired:
        raise ConvertError(f"LibreOffice 转换超时（{timeout}s）") from None
    except OSError as exc:
        raise ConvertError(f"无法启动 LibreOffice：{exc}") from None

    produced = work_dir / (src.stem + ".pdf")
    if not produced.exists():
        candidates = sorted(work_dir.glob("*.pdf"), key=lambda p: p.stat().st_mtime, reverse=True)
        if candidates:
            produced = candidates[0]
        else:
            raise ConvertError(
                "LibreOffice 未能生成 PDF。\n"
                f"  stdout：{(proc.stdout or '').strip()[:400]}\n"
                f"  stderr：{(proc.stderr or '').strip()[:400]}"
            )
    return produced


# ---------------------------------------------------------------- 原生兜底（不依赖 MinerU）


def native_extract(src: Path, target: Path) -> str:
    """无 LibreOffice 时的纯 Python 兜底提取，返回一句说明。"""
    ext = src.suffix.lower()

    if ext in {".xlsx", ".xlsm"}:
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise ConvertError("原生兜底需要 openpyxl：pip install openpyxl") from None
        wb = load_workbook(src, data_only=True, read_only=True)
        chunks: list[str] = [f"# {src.stem}", ""]
        for ws in wb.worksheets:
            chunks += [f"## 工作表：{ws.title}", ""]
            rows: list[list[str]] = []
            for row in ws.iter_rows(values_only=True):
                if row is None or all(c is None or str(c).strip() == "" for c in row):
                    continue
                rows.append(["" if c is None else str(c).replace("|", "\\|").replace("\n", " ") for c in row])
            if not rows:
                chunks += ["（空工作表）", ""]
                continue
            width = max(len(r) for r in rows)
            rows = [r + [""] * (width - len(r)) for r in rows]
            chunks.append("| " + " | ".join(rows[0]) + " |")
            chunks.append("| " + " | ".join(["---"] * width) + " |")
            for r in rows[1:]:
                chunks.append("| " + " | ".join(r) + " |")
            chunks.append("")
        wb.close()
        target.write_text("\n".join(chunks), encoding="utf-8")
        return "原生提取（Excel 表格，未经过 MinerU）"

    if ext == ".docx":
        try:
            import docx  # python-docx
        except ImportError:
            raise ConvertError("原生兜底需要 python-docx：pip install python-docx") from None
        document = docx.Document(str(src))
        chunks = [f"# {src.stem}", ""]
        for para in document.paragraphs:
            text = para.text.strip()
            if not text:
                continue
            style = (para.style.name or "").lower()
            if style.startswith("heading"):
                level = "".join(ch for ch in style if ch.isdigit()) or "2"
                chunks += ["#" * min(int(level) + 1, 6) + " " + text, ""]
            else:
                chunks += [text, ""]
        for idx, tbl in enumerate(document.tables, 1):
            chunks += [f"## 表格 {idx}", ""]
            for row in tbl.rows:
                cells = [c.text.strip().replace("|", "\\|").replace("\n", " ") for c in row.cells]
                chunks.append("| " + " | ".join(cells) + " |")
            chunks.append("")
        target.write_text("\n".join(chunks), encoding="utf-8")
        return "原生提取（Word 段落与表格，未经过 MinerU）"

    raise ConvertError(
        f"原生兜底暂不支持 {ext}。请安装 LibreOffice 后重试。"
    )


# ---------------------------------------------------------------- 结果收集


def find_produced_markdown(job_dir: Path, stem: str) -> Path:
    mds = [p for p in job_dir.rglob("*.md") if p.is_file()]
    if not mds:
        raise ConvertError(
            "MinerU 执行成功但未找到 Markdown 产物（可能解析失败或为空白页）。\n"
            f"  工作目录：{job_dir}"
        )
    exact = [p for p in mds if p.stem == stem]
    pool = exact or mds
    pool.sort(key=lambda p: (len(p.relative_to(job_dir).parts), -p.stat().st_size))
    return pool[0]


def relocate_assets(md_path: Path, target_md: Path, stem: str, quiet: bool) -> int:
    """把 MinerU 抽出的 images/ 复制到目标 Markdown 同级 assets 目录并改写链接。"""
    images_dir = md_path.parent / "images"
    if not images_dir.is_dir():
        return 0
    dest_dir = target_md.parent / "assets" / stem
    if dest_dir.exists():
        shutil.rmtree(dest_dir)
    dest_dir.parent.mkdir(parents=True, exist_ok=True)
    shutil.copytree(images_dir, dest_dir)
    count = sum(1 for p in dest_dir.rglob("*") if p.is_file())

    text = md_path.read_text(encoding="utf-8", errors="replace")
    text = text.replace("](images/", f"](assets/{stem}/")
    text = text.replace('src="images/', f'src="assets/{stem}/')
    text = text.replace("src='images/", f"src='assets/{stem}/")
    target_md.write_text(text, encoding="utf-8")
    log(f"已搬迁 {count} 个图片资源至 assets/{stem}/", quiet=quiet)
    return count


INLINE_IMAGE_RE = re.compile(
    r"!\[([^\]]*)\]\(data:image/([a-zA-Z0-9.+-]+);base64,([A-Za-z0-9+/=]+)\)"
)


def extract_inline_images(md_path: Path, stem: str, quiet: bool) -> int:
    """把 Markdown 里的 base64 内嵌图片抽成 assets/<stem>/ 下的独立文件。

    MinerU 对带图片的 PDF 有时会把图片内嵌为 data URI，单个文件可达数 MB，
    抽取后 Markdown 体积回到正常量级，也便于单独查看图片。
    """
    text = md_path.read_text(encoding="utf-8", errors="replace")
    if "base64," not in text:
        return 0

    dest = md_path.parent / "assets" / stem
    counter = 0

    def replace(match: re.Match) -> str:
        nonlocal counter
        alt, ext, payload = match.group(1), match.group(2).lower(), match.group(3)
        ext = {"jpeg": "jpg", "svg+xml": "svg"}.get(ext, ext)
        counter += 1
        name = f"img_{counter:03d}.{ext}"
        dest.mkdir(parents=True, exist_ok=True)
        try:
            (dest / name).write_bytes(base64.b64decode(payload))
        except Exception:
            counter -= 1
            return match.group(0)
        return f"![{alt}](assets/{stem}/{name})"

    new_text = INLINE_IMAGE_RE.sub(replace, text)
    if counter:
        md_path.write_text(new_text, encoding="utf-8")
        log(f"已抽取 {counter} 张内嵌图片至 assets/{stem}/", quiet=quiet)
    return counter


def choose_target(target_dir: Path, stem: str, used: set[str], if_exists: str) -> tuple[Path | None, bool]:
    """在指定子目录内决定输出文件路径；返回 (路径或 None, 因已存在而跳过)。"""
    idx = 1
    while True:
        name = stem if idx == 1 else f"{stem}_{idx}"
        target = target_dir / f"{name}.md"
        key = f"{target_dir.as_posix().lower()}::{name.lower()}"
        if key in used:
            idx += 1
            continue
        if target.exists():
            if if_exists == "overwrite":
                used.add(key)
                return target, False
            if if_exists == "skip":
                return None, True
            idx += 1
            continue
        used.add(key)
        return target, False


# ---------------------------------------------------------------- 单文件流程


@dataclass
class JobResult:
    source: Path
    status: str
    markdown: Path | None = None
    message: str = ""
    seconds: float = 0.0
    route: str = ""
    fatal: bool = False


def pdf_page_count(path: Path) -> int | None:
    """读取 PDF 页数；无可用库时返回 None。"""
    try:
        import pymupdf  # type: ignore

        doc = pymupdf.open(str(path))
        try:
            return int(doc.page_count)
        finally:
            doc.close()
    except Exception:
        pass
    try:
        from pypdf import PdfReader  # type: ignore

        return len(PdfReader(str(path)).pages)
    except Exception:
        return None


def run_chunked(
    staged: Path,
    job_dir: Path,
    target: Path,
    mineru: MinerU,
    opts: ParseOptions,
    chunk: int,
    total_pages: int,
    args: argparse.Namespace,
) -> float | None:
    """把 PDF 按 chunk 页一段逐段转换，再按顺序合并为一个 Markdown。"""
    ranges = [(s, min(s + chunk - 1, total_pages)) for s in range(1, total_pages + 1, chunk)]
    pieces: list[str] = []
    lowest: float | None = None

    for index, (start, end) in enumerate(ranges, 1):
        log(f"  分段 {index}/{len(ranges)}：第 {start}-{end} 页", quiet=args.quiet)
        if not args.no_mem_guard:
            status = wait_for_memory(args.mem_min_free, args.mem_wait, args.quiet)
            if status is not None and status.available_gb < args.mem_min_free:
                raise MemoryGuardAbort(
                    f"可用内存不足：当前 {status.available_gb:.1f} GB，低于安全线 "
                    f"{args.mem_min_free:.1f} GB（已等待 {args.mem_wait}s）。\n"
                    "  建议：关闭其他占用内存的程序后重试。"
                )

        sub_dir = job_dir / f"chunk-{index:02d}"
        sub_opts = ParseOptions(
            backend=opts.backend, lang=opts.lang, device=opts.device,
            formula=opts.formula, table=opts.table, source=opts.source,
            tier=opts.tier, ocr_mode=opts.ocr_mode, pages=f"{start}-{end}",
        )
        try:
            low = mineru.run(
                staged,
                sub_dir,
                sub_opts,
                timeout=args.timeout,
                log_path=sub_dir / "mineru.log",
                mem_floor_gb=0.0 if args.no_mem_guard else args.mem_floor,
                mem_interval=args.mem_interval,
                mem_cap_gb=args.max_mem_gb,
            )
        except MemoryGuardAbort as exc:
            # 单段内存不足，只判该文件失败，不影响同批其他文件
            raise ConvertError(f"第 {index}/{len(ranges)} 段（第 {start}-{end} 页）内存不足：{exc}") from None
        if low is not None:
            lowest = low if lowest is None else min(lowest, low)

        produced = find_produced_markdown(sub_dir, staged.stem)
        pieces.append(produced.read_text(encoding="utf-8", errors="replace").strip())

    target.write_text("\n\n".join(p for p in pieces if p) + "\n", encoding="utf-8")
    return lowest


def convert_one(
    src: Path,
    out_dir: Path,
    rel_dir: Path,
    used: set[str],
    args: argparse.Namespace,
    mineru: MinerU,
    workspace: Path,
    tmp_root: Path,
    soffice: str | None,
) -> JobResult:
    started = time.time()
    ext = src.suffix.lower()
    route = ""
    display = src.name if rel_dir in (Path("."), Path("")) else f"{rel_dir / src.name}"
    log(f"处理 {display}（{human_size(src.stat().st_size)}）", quiet=args.quiet)

    if ext not in ALL_EXTS:
        return JobResult(src, "跳过", message=f"不支持的类型 {ext or '（无扩展名）'}", seconds=0.0)

    target_dir = ensure_inside(out_dir / rel_dir, out_dir, "输出子目录")
    target_dir.mkdir(parents=True, exist_ok=True)
    target, _existed = choose_target(target_dir, safe_stem(src.stem), used, args.if_exists)
    if target is None:
        return JobResult(src, "跳过", message="输出已存在（--if-exists skip）", seconds=time.time() - started)

    job_dir = ensure_inside(tmp_root / f"job-{uuid.uuid4().hex[:8]}", workspace, "临时目录")
    job_dir.mkdir(parents=True, exist_ok=True)

    try:
        # 1) 归一化输入
        if ext in OFFICE_EXTS:
            if soffice:
                log("Office 文档 → PDF（LibreOffice）", quiet=args.quiet)
                staged = office_to_pdf(src, job_dir / "stage", soffice, args.timeout)
                route = f"LibreOffice({ext}→pdf) + MinerU"
            elif args.native_fallback:
                log("未找到 LibreOffice，改用原生提取", quiet=args.quiet)
                note = native_extract(src, target)
                return JobResult(src, "成功", target, note, time.time() - started, "原生提取")
            else:
                raise ConvertError(
                    "该格式需要 LibreOffice 先转 PDF。\n"
                    "  安装 LibreOffice 后重试，或加 --native-fallback 使用纯 Python 兜底。\n"
                    f"  文件：{src}"
                )
        else:
            staged = src
            route = "MinerU"

        # 2) 内存闸门：内存不足时先等待，避免把系统推到换页卡死
        if not args.no_mem_guard:
            status = wait_for_memory(args.mem_min_free, args.mem_wait, args.quiet)
            if status is None:
                log("无法读取内存状态，跳过内存检查", quiet=args.quiet)
            else:
                if status.available_gb < args.mem_min_free:
                    raise MemoryGuardAbort(
                        f"可用内存不足：当前 {status.available_gb:.1f} GB，低于安全线 "
                        f"{args.mem_min_free:.1f} GB（已等待 {args.mem_wait}s）。\n"
                        "  为避免再次出现系统卡死，已放弃本次转换。\n"
                        "  建议：关闭其他占用内存的程序；或用 --mem-min-free 调低安全线、"
                        "--mem-wait 延长等待。"
                    )
                log(f"启动前内存：{status.describe()}", quiet=args.quiet)

        # 3) 调用 MinerU
        opts = ParseOptions(
            backend=args.backend, lang=args.lang, device=args.device,
            formula=args.formula, table=args.table, source=args.source,
            tier=args.tier, ocr_mode=args.ocr_mode, pages=args.pages,
        )
        mineru_out = job_dir / "mineru"
        total_pages = pdf_page_count(staged) if staged.suffix.lower() == ".pdf" else None
        chunk = max(int(getattr(args, "chunk_pages", 0) or 0), 0)
        counted = 0

        if chunk and total_pages and total_pages > chunk:
            log(f"按每 {chunk} 页分段转换（共 {total_pages} 页）", quiet=args.quiet)
            lowest = run_chunked(staged, job_dir, target, mineru, opts, chunk, total_pages, args)
            route = f"{route}（{mineru.flavor}，分段 {chunk} 页）"
        else:
            log("调用 MinerU 解析中 ……", quiet=args.quiet)
            try:
                lowest = mineru.run(
                    staged,
                    mineru_out,
                    opts,
                    timeout=args.timeout,
                    log_path=job_dir / "mineru.log",
                    mem_floor_gb=0.0 if args.no_mem_guard else args.mem_floor,
                    mem_interval=args.mem_interval,
                    mem_cap_gb=args.max_mem_gb,
                )
            except MemoryGuardAbort:
                # 大文件一次性解析会撑爆内存，退回分页模式再试一次
                if staged.suffix.lower() == ".pdf" and total_pages and total_pages > 1:
                    log("内存不足，自动改为分页转换（每段 5 页）", quiet=args.quiet)
                    shutil.rmtree(mineru_out, ignore_errors=True)
                    lowest = run_chunked(staged, job_dir, target, mineru, opts, 5, total_pages, args)
                    route = f"{route}（{mineru.flavor}，自动分段）"
                else:
                    raise
            else:
                route = f"{route}（{mineru.flavor}）"
                produced = find_produced_markdown(mineru_out, staged.stem)
                counted = relocate_assets(produced, target, target.stem, args.quiet)
                if counted == 0:
                    shutil.copyfile(produced, target)

        if not target.exists():
            raise ConvertError("产物复制失败，未生成目标 Markdown")

        if not args.keep_inline_images:
            extract_inline_images(target, target.stem, args.quiet)

        if args.front_matter:
            _prepend_front_matter(target, src, route)

        msg = human_size(target.stat().st_size)
        if counted:
            msg += f"，{counted} 张图片"
        if lowest is not None:
            msg += f"，最低可用内存 {lowest:.1f} GB"
        return JobResult(src, "成功", target, msg, time.time() - started, route)

    except MemoryGuardAbort as exc:
        return JobResult(src, "失败", None, str(exc), time.time() - started, route, fatal=True)
    except ConvertError as exc:
        return JobResult(src, "失败", None, str(exc), time.time() - started, route)
    except Exception as exc:  # 未预期异常不中断批次
        return JobResult(src, "失败", None, f"{type(exc).__name__}: {exc}", time.time() - started, route)
    finally:
        if not args.keep_temp:
            shutil.rmtree(job_dir, ignore_errors=True)


def _prepend_front_matter(target: Path, src: Path, route: str) -> None:
    body = target.read_text(encoding="utf-8", errors="replace")
    header = (
        "---\n"
        f'source: "{src.name}"\n'
        f'source_path: "{src.as_posix()}"\n'
        f"converted_at: \"{_dt.datetime.now().isoformat(timespec='seconds')}\"\n"
        f'converter: "{route}"\n'
        "---\n\n"
    )
    target.write_text(header + body, encoding="utf-8")


def print_summary(results: Sequence[JobResult], out_dir: Path, workspace: Path, as_json: bool) -> None:
    if as_json:
        payload = {
            "workspace": str(workspace),
            "output_dir": str(out_dir),
            "results": [
                {
                    "source": str(r.source),
                    "status": r.status,
                    "markdown": str(r.markdown) if r.markdown else None,
                    "route": r.route,
                    "message": r.message,
                    "seconds": round(r.seconds, 2),
                }
                for r in results
            ],
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return

    ok = [r for r in results if r.status == "成功"]
    fail = [r for r in results if r.status == "失败"]
    skip = [r for r in results if r.status == "跳过"]

    print()
    print("=" * 78)
    print(f"转换结果：成功 {len(ok)} / 失败 {len(fail)} / 跳过 {len(skip)}")
    print("=" * 78)
    for i, r in enumerate(results, 1):
        print(f"{i}. [{r.status}] {r.source.name}")
        if r.route:
            print(f"     路径：{r.route}")
        if r.message:
            print(f"     说明：{r.message}")
        if r.markdown:
            try:
                shown = r.markdown.relative_to(workspace)
            except ValueError:
                shown = r.markdown
            print(f"     产出：{shown}")
        print(f"     耗时：{r.seconds:.1f}s")

    print("-" * 78)
    try:
        shown_dir = out_dir.relative_to(workspace)
    except ValueError:
        shown_dir = out_dir
    print(f"输出目录：{shown_dir}  （绝对路径：{out_dir}）")
    if fail:
        print("提示：失败项请看上面的说明；加 --keep-temp 可保留 MinerU 完整日志。")
    print()


# ---------------------------------------------------------------- CLI


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="file_to_md.py",
        description="用 MinerU 把 PDF / 图片 / Excel / Word / PPT 批量转换为 Markdown，产物写入工作区 output 目录。",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例：\n"
            "  python file_to_md.py 材料.pdf\n"
            "  python file_to_md.py 合同.pdf 票据.jpg 台账.xlsx\n"
            "  python file_to_md.py D:/案件/材料 -r --if-exists rename\n"
            "  python file_to_md.py 台账.xlsx --native-fallback --json\n"
        ),
    )
    parser.add_argument("inputs", nargs="*", help="一个或多个本地文件/目录")

    out = parser.add_argument_group("输出")
    out.add_argument("-o", "--out-dir", default=None,
                     help="输出目录（必须位于工作区内，默认 <工作区>/output/markdown）")
    out.add_argument("--if-exists", choices=("skip", "overwrite", "rename"), default="skip",
                     help="目标文件已存在时的处理方式，默认 skip")
    out.add_argument("--front-matter", action="store_true", help="在 Markdown 头部写入来源等元信息")
    out.add_argument("--flat", action="store_true",
                     help="不还原目录结构，所有 Markdown 平铺到输出根目录（默认为保留层级）")
    out.add_argument("--keep-inline-images", action="store_true",
                     help="保留 Markdown 内的 base64 内嵌图片（默认抽成 assets/ 下的独立文件）")
    out.add_argument("--keep-temp", action="store_true", help="保留临时工作目录与 MinerU 日志")

    m = parser.add_argument_group("MinerU 参数")
    m.add_argument("--mineru-cmd", default=None, help="MinerU 可执行文件路径/命令（默认自动查找）")
    m.add_argument("--mineru-arg", action="append", default=[], metavar="ARG",
                   help="透传给 MinerU 的额外参数，可重复，如 --mineru-arg=--force")
    m.add_argument("--tier", default=None, choices=("flash", "basic", "standard", "advanced"),
                   help="MinerU 4.x 解析档位，默认由 MinerU 决定")
    m.add_argument("--ocr-mode", default=None, choices=("auto", "txt", "ocr"),
                   help="MinerU 4.x 文本获取方式：auto/txt/ocr，扫描件建议 ocr")
    m.add_argument("--pages", default=None, help="页范围，如 1-5,8（4.x）；classic 形态下作为起始页")
    m.add_argument("--chunk-pages", type=int, default=0, metavar="N",
                   help="PDF 按每 N 页分段转换后合并，降低单次内存峰值；0 为不分段"
                        "（内存不足时会自动按 5 页分段重试）")
    m.add_argument("-b", "--backend", default=None, help="解析后端（仅 classic 形态，如 pipeline）")
    m.add_argument("-l", "--lang", default=None, help="OCR 语言（仅 classic 形态，如 ch/en）")
    m.add_argument("-d", "--device", default="cpu", choices=("cpu", "auto", "gpu"),
                   help="推理设备，默认 cpu（最省内存）；auto/gpu 交给 MinerU 自行选择，"
                        "核显机器上 GPU 会额外占用系统内存")
    m.add_argument("--formula", dest="formula", action="store_true", default=None, help="启用公式解析（classic）")
    m.add_argument("--no-formula", dest="formula", action="store_false", help="关闭公式解析（classic）")
    m.add_argument("--table", dest="table", action="store_true", default=None, help="启用表格解析（classic）")
    m.add_argument("--no-table", dest="table", action="store_false", help="关闭表格解析（classic）")
    m.add_argument("-e", "--source", default=None, help="模型来源（仅 classic 形态）")
    m.add_argument("--mineru-home", default=None,
                   help="MinerU 工作目录（模型、缓存），对应环境变量 MINERU_HOME")
    m.add_argument("--allow-telemetry", action="store_true",
                   help="允许 MinerU 上报遥测；默认关闭，避免资料相关信息外发")

    mem = parser.add_argument_group("内存保护（默认开启）")
    mem.add_argument("--mem-min-free", type=float, default=3.0, metavar="GB",
                     help="开始每个文件前要求的最小可用物理内存，默认 3.0")
    mem.add_argument("--mem-floor", type=float, default=1.2, metavar="GB",
                     help="转换过程中可用内存跌破此值即终止 MinerU，默认 1.2")
    mem.add_argument("--mem-wait", type=int, default=60, metavar="SEC",
                     help="内存不足时最多等待秒数，默认 60")
    mem.add_argument("--mem-interval", type=float, default=2.0, metavar="SEC",
                     help="内存采样间隔秒数，默认 2.0")
    mem.add_argument("--max-mem-gb", type=float, default=0.0, metavar="GB",
                     help="给 MinerU 进程设硬性内存上限（作业对象），0 表示不限制")
    mem.add_argument("--no-mem-guard", action="store_true", help="关闭内存保护（不建议）")
    mem.add_argument("--mem-report", action="store_true", help="只打印当前内存状况后退出")

    r = parser.add_argument_group("运行控制")
    r.add_argument("-r", "--recursive", dest="recursive", action="store_true", default=True,
                   help="输入为目录时递归处理子文件夹（默认开启）")
    r.add_argument("--no-recursive", dest="recursive", action="store_false",
                   help="只处理目录第一层的文件")
    r.add_argument("--exclude", action="append", default=[], metavar="名称",
                   help="跳过指定名称的子文件夹，可重复，如 --exclude _test")
    r.add_argument("--timeout", type=int, default=1800, help="单个文件转换超时秒数，默认 1800")
    r.add_argument("--soffice", default=None, help="LibreOffice soffice 路径（默认自动查找）")
    r.add_argument("--native-fallback", action="store_true",
                   help="缺少 LibreOffice 时用纯 Python 提取 Office 文本作为兜底")
    r.add_argument("--dry-run", action="store_true", help="只打印计划，不实际转换")
    r.add_argument("--json", action="store_true", help="以 JSON 输出结果")
    r.add_argument("--list-supported", action="store_true", help="列出支持的扩展名后退出")
    r.add_argument("-q", "--quiet", action="store_true", help="减少过程日志")
    r.add_argument("--version", action="version", version=f"file_to_md.py {__version__}")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.list_supported:
        print("可直接转换：", " ".join(sorted(DIRECT_EXTS)))
        print("需 LibreOffice：", " ".join(sorted(OFFICE_EXTS)))
        return EXIT_OK

    if args.mem_report:
        status = read_memory()
        if status is None:
            print("当前平台不支持读取内存状态。")
            return EXIT_FATAL
        print(f"物理内存：{status.total_gb:.1f} GB")
        print(f"可用内存：{status.available_gb:.1f} GB")
        print(f"内存负载：{status.load_percent}%")
        if status.commit_available_gb is not None:
            print(f"提交可用：{status.commit_available_gb:.1f} GB")
        print(f"当前安全线（--mem-min-free）：{args.mem_min_free:.1f} GB")
        verdict = "充足" if status.available_gb >= args.mem_min_free else "不足，暂不建议转换"
        print(f"结论：{verdict}")
        return EXIT_OK

    if not args.inputs:
        parser.print_help()
        print("\n错误：至少需要一个输入文件。", file=sys.stderr)
        return EXIT_FATAL

    # -- 工作区与输出目录 --
    workspace = Path(__file__).resolve().parent.parent
    if args.out_dir:
        out_dir = Path(args.out_dir).expanduser()
        if not out_dir.is_absolute():
            out_dir = workspace / out_dir
        try:
            out_dir = ensure_inside(out_dir, workspace, "输出目录")
        except ConvertError as exc:
            print(f"错误：{exc}", file=sys.stderr)
            return EXIT_FATAL
    else:
        out_dir = workspace / "output" / "markdown"

    tmp_root = workspace / ".tmp" / "file-to-md"

    # -- 输入解析 --
    files, problems = iter_inputs(
        args.inputs,
        args.recursive,
        keep_structure=not args.flat,
        exclude=[out_dir, workspace / ".tmp"],
        exclude_names=args.exclude or [],
    )
    for problem in problems:
        print(f"警告：{problem}", file=sys.stderr)

    supported = [it for it in files if it.path.suffix.lower() in ALL_EXTS]
    for it in files:
        if it.path.suffix.lower() not in ALL_EXTS:
            print(f"警告：跳过不支持的文件 {it.path.name}", file=sys.stderr)

    if not supported:
        print("错误：没有可转换的文件。用 --list-supported 查看支持的格式。", file=sys.stderr)
        return EXIT_FATAL

    # -- 预检：MinerU --
    mineru = MinerU(
        explicit=args.mineru_cmd,
        extra_args=args.mineru_arg or [],
        quiet=args.quiet,
        allow_telemetry=args.allow_telemetry,
        mineru_home=args.mineru_home,
        device=args.device,
    )
    mineru_ready = True
    try:
        mineru.detect()
    except ConvertError as exc:
        mineru_ready = False
        if args.native_fallback:
            print(f"警告：{exc}\n  仅 Office 文件可继续走原生兜底。", file=sys.stderr)
        elif args.dry_run:
            print(f"警告：{exc}", file=sys.stderr)
        else:
            print(f"错误：{exc}", file=sys.stderr)
            return EXIT_FATAL

    needs_office = any(it.path.suffix.lower() in OFFICE_EXTS for it in supported)
    soffice = find_soffice(args.soffice) if needs_office else None
    if needs_office and not soffice and not args.native_fallback:
        print(
            "警告：未找到 LibreOffice，Excel/Word/PPT 将无法转换；"
            "可安装 LibreOffice 或加 --native-fallback。",
            file=sys.stderr,
        )

    if args.dry_run:
        print(f"工作区：{workspace}")
        print(f"输出目录：{out_dir}")
        if mineru_ready:
            print(f"MinerU：{mineru.describe()}  版本 {mineru.version()}")
        else:
            print("MinerU：（未就绪）")
        print(f"LibreOffice：{soffice or '（未安装）'}")
        status = read_memory()
        if status:
            print(f"内存：{status.describe()}")
            print(f"内存保护：安全线 {args.mem_min_free:.1f} GB / 底线 {args.mem_floor:.1f} GB（串行执行）")
        print(f"推理设备：{args.device}")
        print(f"输出结构：{'保留原目录层级' if not args.flat else '全部平铺到输出根'}")
        print(f"待处理 {len(supported)} 个文件：")
        for it in supported:
            ext = it.path.suffix.lower()
            if ext in OFFICE_EXTS:
                if soffice:
                    route = "Office→PDF→MinerU"
                elif args.native_fallback:
                    route = "原生提取（无 LibreOffice）"
                else:
                    route = "需要 LibreOffice"
            else:
                route = "MinerU 直读"
            mapping = f"{it.rel_dir / (it.path.stem + '.md')}" if it.rel_dir != Path(".") else f"{it.path.stem}.md"
            print(f"  - {it.path}")
            print(f"      → {mapping}  [{route}]")
        return EXIT_OK

    out_dir.mkdir(parents=True, exist_ok=True)
    tmp_root.mkdir(parents=True, exist_ok=True)
    if mineru_ready:
        log(f"MinerU：{mineru.describe()}，版本 {mineru.version()}", quiet=args.quiet)

    if not args.no_mem_guard:
        status = read_memory()
        if status:
            log(
                f"内存：{status.describe()}；安全线 {args.mem_min_free:.1f} GB / 底线 {args.mem_floor:.1f} GB",
                quiet=args.quiet,
            )
        log(f"推理设备：{args.device}（cpu 最省内存）", quiet=args.quiet)
        log(f"执行方式：串行，共 {len(supported)} 个文件，逐个处理，不会并行", quiet=args.quiet)

    used: set[str] = set()
    results: list[JobResult] = []
    total = len(supported)
    halted = False
    for index, item in enumerate(supported, 1):
        if halted:
            results.append(JobResult(item.path, "跳过", message="内存不足，本批次已提前终止"))
            continue
        if total > 1:
            log(f"—— 第 {index}/{total} 个 ——", quiet=args.quiet)
        result = convert_one(
            item.path, out_dir, item.rel_dir, used, args, mineru, workspace, tmp_root, soffice
        )
        results.append(result)
        if result.fatal:
            halted = True
            log("内存保护已触发，本批次剩余文件不再处理", quiet=args.quiet)

    print_summary(results, out_dir, workspace, args.json)

    failed = [r for r in results if r.status == "失败"]
    if failed and len(failed) == len(results):
        return EXIT_FATAL
    if failed:
        return EXIT_PARTIAL
    return EXIT_OK


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\n已中断。", file=sys.stderr)
        sys.exit(130)
