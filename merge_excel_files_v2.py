# -*- coding: utf-8 -*-
"""
Excel Folder Merger — 批量解压与表格文件归集（Python 3.10+）

直接运行后输入源目录、目标目录，或修改下方 CONFIG。
命令行：
    python merge_excel_files_v2.py --source "D:\\Input" --output "D:\\Output"
    python merge_excel_files_v2.py --source "D:\\Input" --output "D:\\Output" --dry-run
    python merge_excel_files_v2.py --source "D:\\Input" --output "D:\\Output" --copy

ZIP / TAR / TAR.GZ / TGZ / TAR.BZ2 / TAR.XZ 等无需第三方依赖。
可选：python -m pip install -U py7zr rarfile
7Z 需要 py7zr >= 1.0；RAR 通常还需要 UnRAR、7-Zip 等受 rarfile
支持的解压程序（加入 PATH）。缺少依赖时仅跳过对应压缩包并记录错误。
默认移动普通表格，原始压缩包始终保留。不会合并工作簿内容。
Dry Run 不修改源/目标目录（嵌套压缩包仍需使用系统临时目录）。
请先预演；正式处理前备份重要文件。不要同时运行多个归集进程。
"""
from __future__ import annotations

import argparse
import logging
import os
import re
import shutil
import stat
import sys
import tarfile
import tempfile
import threading
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

# ========================= CONFIG =========================
SOURCE_DIR = r""
OUTPUT_DIR = r""
DRY_RUN = False
COPY_MODE = False             # True: 普通 Excel 也保留原文件
EXTRACT_ARCHIVES = True
DELETE_EMPTY_DIRS = True
SKIP_EXCEL_LOCK_FILES = True
MAX_ARCHIVE_DEPTH = 5         # 外层压缩包算第 1 层
MAX_ARCHIVE_MEMBERS = 100_000 # 单次运行所有压缩包累计成员数
MAX_ARCHIVE_BYTES = 20 * 1024**3  # 累计声明的解压大小上限（20 GiB）
MAX_MEMBER_BYTES = 4 * 1024**3    # 单个成员解压大小上限
ZIP_ENCODING = ""             # 旧版中文 ZIP 可设为 "gbk"（Python 3.11+）
EXCEL_EXTENSIONS = {
    ".xls", ".xlsx", ".xlsm", ".xlsb", ".xlt", ".xltx", ".xltm", ".csv"
}
ARCHIVE_EXTENSIONS = (
    ".tar.gz", ".tar.bz2", ".tar.xz", ".tgz", ".tbz2", ".txz",
    ".tar", ".zip", ".7z", ".rar"
)
CHUNK = 1024 * 1024
LOG = logging.getLogger("excel_merger")


def setup_utf8_console():
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, OSError):
            pass


def setup_logger(output_dir: Path, dry_run: bool):
    LOG.setLevel(logging.INFO)
    LOG.propagate = False
    for handler in list(LOG.handlers):
        handler.close()
        LOG.removeHandler(handler)
    formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    stream = logging.StreamHandler(sys.stdout)
    stream.setFormatter(formatter)
    LOG.addHandler(stream)
    if dry_run:
        return None
    output_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    log_file = output_dir / f"merge_excel_log_{stamp}.txt"
    handler = logging.FileHandler(log_file, mode="x", encoding="utf-8")
    handler.setFormatter(formatter)
    LOG.addHandler(handler)
    return log_file


def archive_type(name):
    name = str(name).lower()
    return next((ext for ext in ARCHIVE_EXTENSIONS if name.endswith(ext)), None)


def excel_name(name):
    return (Path(name).suffix.lower() in EXCEL_EXTENSIONS
            and not (SKIP_EXCEL_LOCK_FILES and Path(name).name.startswith("~$")))


def is_link(path: Path):
    """不跟随符号链接、Windows junction/reparse point。"""
    info = path.lstat()
    return stat.S_ISLNK(info.st_mode) or bool(
        getattr(info, "st_file_attributes", 0) & 0x400)


def within(path: Path, root: Path):
    return path == root or root in path.parents


def sort_key(value):
    value = str(value)
    return value.casefold(), value


def safe_member_name(raw: str):
    """验证压缩包成员路径；返回 basename，不使用成员原路径写磁盘。"""
    raw = str(raw).replace("\\", "/")
    if raw.startswith("/") or ":" in raw or "\x00" in raw:
        raise ValueError(f"Unsafe archive path: {raw!r}")
    parts = [part for part in raw.split("/") if part not in ("", ".")]
    if not parts or any(part == ".." for part in parts):
        raise ValueError(f"Unsafe archive path: {raw!r}")
    name = parts[-1]
    if (any(ord(c) < 32 or c in '<>:"|?*' for c in name)
            or name.endswith((" ", "."))
            or re.match(r"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)", name, re.I)):
        raise ValueError(f"Invalid Windows filename: {name!r}")
    return name


@dataclass
class Stats:
    ordinary_found: int = 0
    archived_found: int = 0
    archives_found: int = 0
    archives_ok: int = 0
    archives_failed: int = 0
    archives_skipped: int = 0
    member_errors: int = 0
    scan_errors: int = 0
    moved: int = 0
    copied: int = 0
    extracted: int = 0
    renamed: int = 0
    file_failed: int = 0
    empty_deleted: int = 0
    cleanup_failed: int = 0


class ArchiveBudget:
    def __init__(self, members, total_bytes):
        self.max_members = members
        self.max_bytes = total_bytes
        self.members = 0
        self.bytes = 0

    def charge(self, size: int):
        self.members += 1
        if size < 0:
            raise ValueError("Invalid member size")
        self.bytes += size
        if self.members > self.max_members:
            raise ValueError("Archive member count limit exceeded")
        if self.bytes > self.max_bytes:
            raise ValueError("Archive expanded size limit exceeded")


class UniqueNames:
    """目录已有名称 + 当前运行已分配名称，均按 casefold 比较。"""
    def __init__(self, output):
        self.output = output
        self.used = {p.name.casefold() for p in output.iterdir()} if output.exists() else set()
        self.next_index = {}

    def allocate(self, name):
        stem, ext = Path(name).stem, Path(name).suffix
        # 给编号预留空间，兼顾 Windows 常见单文件名长度限制
        key = name.casefold()
        number = self.next_index.get(key, 0)
        while True:
            if number == 0:
                candidate = name
            else:
                suffix = f"_{number}{ext}"
                short = stem
                while len((short + suffix).encode("utf-8")) > 240 and short:
                    short = short[:-1]
                candidate = short + suffix
            p = self.output / candidate
            number += 1
            if candidate.casefold() not in self.used and not os.path.lexists(p):
                self.used.add(candidate.casefold())
                self.next_index[key] = number
                return p


def scan_source(source, output, stats):
    files, archives, dirs = [], [], []
    def onerror(exc):
        stats.scan_errors += 1
        LOG.error("[SCAN FAILED] %s", exc)
    for root, subdirs, names in os.walk(source, topdown=True, followlinks=False, onerror=onerror):
        folder = Path(root)
        keep = []
        for name in sorted(subdirs, key=sort_key):
            p = folder / name
            try:
                if within(p, output) or is_link(p):
                    continue
                keep.append(name)
                dirs.append(p)
            except OSError as exc:
                onerror(exc)
        subdirs[:] = keep
        for name in sorted(names, key=sort_key):
            p = folder / name
            try:
                if is_link(p) or not p.is_file():
                    continue
                if excel_name(name):
                    files.append(p)
                elif archive_type(name):
                    archives.append(p)
            except OSError as exc:
                onerror(exc)
    return sorted(files, key=sort_key), sorted(archives, key=sort_key), dirs


def write_member(reader, target, expected):
    """限量流式读取；解压失败不留下不完整的临时文件。"""
    if expected > MAX_MEMBER_BYTES:
        raise ValueError("Single member size limit exceeded")
    count = 0
    try:
        with target.open("xb") as f:
            while True:
                block = reader.read(CHUNK)
                if not block:
                    break
                count += len(block)
                if count > expected or count > MAX_MEMBER_BYTES:
                    raise ValueError("Actual member size exceeds declared size or limit")
                f.write(block)
        if count != expected:
            raise ValueError(f"Member length mismatch: expected {expected}, got {count}")
    except BaseException:
        target.unlink(missing_ok=True)
        raise


class Merger:
    def __init__(self, source, output, options):
        self.source, self.output, self.options = source, output, options
        self.stats = Stats()
        self.names = UniqueNames(output)
        self.budget = ArchiveBudget(options.max_members, int(options.max_gb * 1024**3))
        self.planned_removals = set()

    def collect_file(self, src, name, origin, archived=False):
        dst = None
        try:
            dst = self.names.allocate(name)
            move = not archived and not self.options.copy
            action = "EXTRACTED" if archived else ("MOVED" if move else "COPIED")
            if self.options.dry_run:
                LOG.info("[DRY-RUN %s] %s -> %s", action, origin, dst)
            else:
                # 独占创建，杜绝直接覆盖已存在的目标文件。
                # 如果并发新增同名文件，则重新分配名称。
                while True:
                    try:
                        f = dst.open("xb")
                        break
                    except FileExistsError:
                        dst = self.names.allocate(name)
                try:
                    with f, src.open("rb") as inp:
                        shutil.copyfileobj(inp, f, CHUNK)
                    if dst.stat().st_size != src.stat().st_size:
                        raise OSError("Destination size mismatch")
                except BaseException:
                    dst.unlink(missing_ok=True)
                    raise
                try:
                    shutil.copystat(src, dst)
                except OSError as exc:
                    LOG.warning("[METADATA] %s: %s", dst, exc)
                if move:
                    try:
                        src.unlink()
                    except OSError as exc:
                        # 已成功复制，保留源及目标；不要为了回滚而删除完整数据。
                        raise OSError(f"Copied successfully but source could not be deleted: {exc}") from exc
                LOG.info("[%s] %s -> %s", action, origin, dst)
            if move:
                self.planned_removals.add(src)
            field = {"MOVED": "moved", "COPIED": "copied", "EXTRACTED": "extracted"}[action]
            setattr(self.stats, field, getattr(self.stats, field) + 1)
            if dst.name != name:
                self.stats.renamed += 1
                LOG.info("[RENAMED] %s -> %s", name, dst.name)
        except Exception as exc:
            self.stats.file_failed += 1
            LOG.error("[FILE FAILED] %s -> %s | %s", origin, dst, exc)

    def member_error(self, origin, exc):
        self.stats.member_errors += 1
        LOG.error("[MEMBER FAILED] %s | %s", origin, exc)

    def handle_staged(self, path, name, origin, depth):
        if excel_name(name):
            self.collect_file(path, name, origin, archived=True)
        elif archive_type(name):
            self.process_archive(path, origin, depth + 1)

    def stream_members(self, members, opener, tmp, origin, depth):
        """members: (原始名称, 大小, 是否普通文件, 打开所需对象)。"""
        for index, (raw, size, regular, info) in enumerate(members):
            self.budget.charge(size)
            if not regular:
                continue
            if not (excel_name(raw.replace("\\", "/")) or archive_type(raw)):
                continue
            member_origin = f"{origin}!/{raw}"
            if excel_name(raw.replace("\\", "/")):
                self.stats.archived_found += 1
            target = None
            try:
                name = safe_member_name(raw)
                # 不依赖成员的目录名，连 ZIP 内同一完整路径重复也能独立保留。
                staging = tmp / str(index)
                staging.mkdir()
                target = staging / name
                if size > MAX_MEMBER_BYTES:
                    raise ValueError("Single member size limit exceeded")
                with opener(info) as reader:
                    write_member(reader, target, size)
                self.handle_staged(target, name, member_origin, depth)
            except Exception as exc:
                self.member_error(member_origin, exc)
            finally:
                if target is not None:
                    target.unlink(missing_ok=True)

    def process_zip(self, path, tmp, origin, depth):
        kwargs = {}
        if self.options.zip_encoding:
            if sys.version_info < (3, 11):
                raise RuntimeError("--zip-encoding requires Python 3.11+")
            kwargs["metadata_encoding"] = self.options.zip_encoding
        with zipfile.ZipFile(path, **kwargs) as archive:
            def members():
                for info in archive.infolist():
                    mode = stat.S_IFMT(info.external_attr >> 16)
                    regular = not info.is_dir() and mode in (0, stat.S_IFREG)
                    yield info.filename, info.file_size, regular, info
            self.stream_members(members(), archive.open, tmp, origin, depth)

    def process_tar(self, path, tmp, origin, depth):
        with tarfile.open(path, "r:*") as archive:
            members = ((i.name, i.size, i.isfile(), i) for i in archive)
            self.stream_members(members, archive.extractfile, tmp, origin, depth)

    def process_rar(self, path, tmp, origin, depth):
        try:
            import rarfile
        except ImportError as exc:
            raise RuntimeError("RAR requires: python -m pip install -U rarfile; "
                               "compressed RAR may also require an external extractor on PATH") from exc
        with rarfile.RarFile(path) as archive:
            members = ((i.filename, i.file_size,
                        i.is_file() and not i.is_symlink() and not getattr(i, "file_redir", None), i)
                       for i in archive.infolist())
            self.stream_members(members, archive.open, tmp, origin, depth)

    def process_7z(self, path, tmp, origin, depth):
        try:
            import py7zr
            from py7zr.io import Py7zIO, WriterFactory
        except ImportError as exc:
            raise RuntimeError("7Z requires: python -m pip install -U py7zr (>=1.0)") from exc

        # 只向自己生成的临时文件写入；不使用 extractall 的真实路径解压。
        # Factory 回调可能来自多个解压线程。
        class DiskIO(Py7zIO):
            def __init__(self, path, expected):
                self.path, self.expected = path, expected
                path.touch(exist_ok=False)
            def write(self, data):
                with self.path.open("r+b") as f:
                    f.seek(self.pos)
                    if self.pos + len(data) > self.expected:
                        raise ValueError("7Z member size limit exceeded")
                    count = f.write(data)
                    self.pos += count
                    return count
            pos = 0
            def read(self, size=None):
                with self.path.open("rb") as f:
                    f.seek(self.pos)
                    data = f.read(-1 if size is None else size)
                    self.pos += len(data)
                    return data
            def seek(self, offset, whence=0):
                if whence == 0:
                    pos = offset
                elif whence == 1:
                    pos = self.pos + offset
                elif whence == 2:
                    pos = self.size() + offset
                else:
                    raise ValueError("Invalid seek mode")
                if pos < 0 or pos > self.expected:
                    raise ValueError("Invalid 7Z member offset")
                self.pos = pos
                return pos
            def flush(self):
                pass
            def size(self):
                return self.path.stat().st_size
            def close(self):
                pass

        class Factory(WriterFactory):
            def __init__(self, plan):
                self.plan = plan
                self.products = {}
                self.lock = threading.Lock()
            def create(self, filename):
                key = Path(str(filename).replace("\\", "/")).as_posix()
                if Path(key).is_absolute():
                    key = Path(key).relative_to(tmp).as_posix()
                with self.lock:
                    if key not in self.plan or key in self.products:
                        raise ValueError(f"Unexpected or duplicate 7Z member: {filename!r}")
                    target, size, _name, _raw = self.plan[key]
                    result = DiskIO(target, size)
                    self.products[key] = result
                    return result

        with py7zr.SevenZipFile(path, mode="r") as archive:
            if archive.needs_password():
                raise ValueError("Encrypted 7Z archive; password input is not supported")
            plan, targets, occurrences = {}, [], {}
            for index, info in enumerate(archive.list()):
                raw = info.filename
                size = int(info.uncompressed or 0)
                self.budget.charge(size)
                if info.is_directory or getattr(info, "is_symlink", False) or getattr(info, "is_junction", False):
                    continue
                if getattr(info, "is_file", True) is False:
                    continue
                if not (excel_name(raw.replace("\\", "/")) or archive_type(raw)):
                    continue
                if excel_name(raw.replace("\\", "/")):
                    self.stats.archived_found += 1
                try:
                    name = safe_member_name(raw)
                    if size > MAX_MEMBER_BYTES:
                        raise ValueError("Single member size limit exceeded")
                except ValueError as exc:
                    self.member_error(f"{origin}!/{raw}", exc)
                    continue
                # py7zr 对完全同路径的重复成员使用 filename_0、filename_1...
                count = occurrences.get(raw, 0)
                occurrences[raw] = count + 1
                callback_name = raw if count == 0 else f"{raw}_{count - 1}"
                normalized = Path(callback_name.replace("\\", "/")).as_posix()
                if normalized in plan:
                    raise ValueError(f"Ambiguous 7Z callback path: {raw!r}")
                folder = tmp / str(index)
                folder.mkdir()
                plan[normalized] = (folder / name, size, name, raw)
                targets.append(raw)
            if not targets:
                return
            factory = Factory(plan)
            archive.extract(path=tmp, targets=targets, factory=factory)
            for key, (target, size, name, raw) in plan.items():
                member_origin = f"{origin}!/{raw}"
                try:
                    if key not in factory.products or target.stat().st_size != size:
                        raise ValueError("7Z member missing or size mismatch")
                    self.handle_staged(target, name, member_origin, depth)
                except Exception as exc:
                    self.member_error(member_origin, exc)
                finally:
                    target.unlink(missing_ok=True)

    def process_archive(self, path, origin, depth=1):
        self.stats.archives_found += 1
        if depth > self.options.max_depth:
            self.stats.archives_skipped += 1
            LOG.warning("[ARCHIVE SKIP] Maximum nesting depth: %s", origin)
            return
        ext = archive_type(path.name)
        before = self.stats.member_errors
        LOG.info("[ARCHIVE depth=%s] %s", depth, origin)
        try:
            with tempfile.TemporaryDirectory(prefix="excel_merge_") as directory:
                tmp = Path(directory)
                if ext == ".zip":
                    self.process_zip(path, tmp, origin, depth)
                elif ext == ".rar":
                    self.process_rar(path, tmp, origin, depth)
                elif ext == ".7z":
                    self.process_7z(path, tmp, origin, depth)
                else:
                    self.process_tar(path, tmp, origin, depth)
            if self.stats.member_errors > before:
                self.stats.archives_failed += 1
                LOG.warning("[ARCHIVE PARTIAL] %s", origin)
            else:
                self.stats.archives_ok += 1
                LOG.info("[ARCHIVE OK] %s", origin)
        except Exception as exc:
            self.stats.archives_failed += 1
            LOG.error("[ARCHIVE FAILED] %s | %s", origin, exc)

    def clean_empty_dirs(self, dirs):
        if self.options.keep_empty or self.options.copy:
            return
        simulated_removed = set(self.planned_removals)
        for folder in sorted(dirs, key=lambda p: (-len(p.parts), sort_key(p))):
            try:
                if within(self.output, folder) or within(folder, self.output) or is_link(folder):
                    continue
                if self.options.dry_run:
                    if any(p not in simulated_removed for p in folder.iterdir()):
                        continue
                    simulated_removed.add(folder)
                    LOG.info("[DRY-RUN DELETE EMPTY DIR] %s", folder)
                else:
                    if any(folder.iterdir()):
                        continue
                    folder.rmdir()
                    LOG.info("[DELETED EMPTY DIR] %s", folder)
                self.stats.empty_deleted += 1
            except OSError as exc:
                self.stats.cleanup_failed += 1
                LOG.warning("[CLEANUP FAILED] %s | %s", folder, exc)

    def run(self):
        files, archives, dirs = scan_source(self.source, self.output, self.stats)
        self.stats.ordinary_found = len(files)
        LOG.info("Ordinary Excel: %s | Top-level archives: %s", len(files), len(archives))
        for path in files:
            self.collect_file(path, path.name, str(path))
        if not self.options.no_archives:
            for path in archives:
                self.process_archive(path, str(path))
        else:
            self.stats.archives_found = self.stats.archives_skipped = len(archives)
        self.clean_empty_dirs(dirs)


def prompt_path(message):
    while True:
        result = input(message).strip().strip('"').strip("'")
        if result:
            return result
        print("Path cannot be empty.")


def parse_args():
    parser = argparse.ArgumentParser(description="Collect Excel/CSV files from folders and archives.")
    parser.add_argument("--source", default=SOURCE_DIR, help="Source root folder")
    parser.add_argument("--output", default=OUTPUT_DIR, help="Output folder")
    parser.add_argument("--dry-run", action="store_true", default=DRY_RUN, help="Preview only, console log")
    parser.add_argument("--copy", action="store_true", default=COPY_MODE, help="Preserve ordinary source files")
    parser.add_argument("--no-archives", action="store_true", default=not EXTRACT_ARCHIVES,
                        help="Original mode: skip all archives")
    parser.add_argument("--keep-empty", action="store_true", default=not DELETE_EMPTY_DIRS,
                        help="Do not delete empty source folders")
    parser.add_argument("--max-depth", type=int, default=MAX_ARCHIVE_DEPTH)
    parser.add_argument("--max-members", type=int, default=MAX_ARCHIVE_MEMBERS)
    parser.add_argument("--max-gb", type=float, default=MAX_ARCHIVE_BYTES / 1024**3,
                        help="Cumulative declared uncompressed size limit, GiB")
    parser.add_argument("--zip-encoding", default=ZIP_ENCODING, help="Legacy ZIP encoding, e.g. gbk")
    return parser.parse_args()


def main():
    setup_utf8_console()
    options = parse_args()
    try:
        source = Path((options.source or prompt_path("Please input source folder path: ")).strip().strip('"').strip("'")).expanduser().resolve()
        output = Path((options.output or prompt_path("Please input output folder path: ")).strip().strip('"').strip("'")).expanduser().resolve()
        if not source.is_dir():
            raise ValueError(f"Source directory does not exist: {source}")
        if output.exists() and not output.is_dir():
            raise ValueError(f"Output path is not a directory: {output}")
        if within(source, output):
            raise ValueError("Output must not equal or contain source; choose a sibling or child folder")
        if options.max_depth < 1 or options.max_members < 1 or not (0 < options.max_gb < float("inf")):
            raise ValueError("Archive limits must be positive and finite")
        log_file = setup_logger(output, options.dry_run)
        LOG.info("Excel Folder Merger | Source: %s | Output: %s", source, output)
        LOG.info("Dry run: %s | Copy: %s | Archives: %s", options.dry_run, options.copy, not options.no_archives)
        merger = Merger(source, output, options)
        merger.run()
        s = merger.stats
        LOG.info("=" * 72)
        LOG.info("Summary%s", " (preview)" if options.dry_run else "")
        for key, value in vars(s).items():
            LOG.info("%-25s %s", key, value)
        LOG.info("Excel files found (total): %s", s.ordinary_found + s.archived_found)
        LOG.info("Files collected: %s", s.moved + s.copied + s.extracted)
        LOG.info("Output folder: %s", output)
        if log_file:
            LOG.info("Log file: %s", log_file)
        else:
            LOG.info("Dry run: no output folder or persistent log created.")
        if s.archives_failed or s.member_errors or s.file_failed or s.cleanup_failed or s.scan_errors or (
                s.archives_skipped and not options.no_archives):
            LOG.warning("Finished with errors or skipped archives. Review the log.")
            return 1
        LOG.info("Done.")
        return 0
    except (KeyboardInterrupt, EOFError):
        print("\nInterrupted.")
        return 130
    except Exception as exc:
        print(f"\n[ERROR] {exc}", file=sys.stderr)
        return 1
    finally:
        for handler in list(LOG.handlers):
            handler.close()
            LOG.removeHandler(handler)


if __name__ == "__main__":
    sys.exit(main())
