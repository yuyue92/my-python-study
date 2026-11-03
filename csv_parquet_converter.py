#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CSV ⇄ Parquet Studio (PyQt6 + PyArrow), 单文件桌面工具。

安装: pip install PyQt6 pyarrow
运行: python csv_parquet_converter.py
可选测试: python csv_parquet_converter.py --self-test

功能: 拖拽/多文件批量转换、100 行预览、CSV 自动推断类型、Parquet 元数据、
       CSV 预扫描精确行数进度、分块读写、避免覆盖同名文件。
说明: CSV 类型推断基于前 10,000 条记录；若后续数据不符合推断类型，转换报错
      并保留源数据不变。编号等含前导零的字段会作为字符串保留。
"""

import csv
import datetime as dt
import os
import re
import sys
import tempfile
import time
from pathlib import Path

try:
    import pyarrow as pa
    import pyarrow.parquet as pq
    from PyQt6.QtCore import QObject, Qt, QThread, pyqtSignal
    from PyQt6.QtWidgets import (
        QApplication, QCheckBox, QComboBox, QFileDialog, QFormLayout,
        QGroupBox, QHBoxLayout, QLabel, QListWidget, QMainWindow,
        QMessageBox, QProgressBar, QPushButton, QSpinBox, QTabWidget,
        QTableWidget, QTableWidgetItem, QTextEdit, QVBoxLayout, QWidget,
        QAbstractItemView, QHeaderView, QSplitter,
    )
except ImportError as exc:
    print(f"缺少依赖: {exc}\n请运行: pip install PyQt6 pyarrow", file=sys.stderr)
    raise SystemExit(1)

SUPPORTED = {".csv", ".parquet"}
ENCODINGS = ["自动识别", "utf-8-sig", "utf-8", "gb18030", "gbk", "big5", "cp1252"]
DELIMITERS = {"自动识别": None, "逗号 ,": ",", "制表符 Tab": "\t", "分号 ;": ";", "竖线 |": "|"}
DATE_RX = re.compile(r"^\d{4}-\d{2}-\d{2}$")
INT_RX = re.compile(r"^[+-]?\d+$")
FLOAT_RX = re.compile(r"^[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$")
BOOL_TRUE = {"true", "yes"}
BOOL_FALSE = {"false", "no"}


def detect_encoding(path):
    with open(path, "rb") as handle:
        sample = handle.read(256 * 1024)
    if sample.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    if sample.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16"
    for encoding in ("utf-8", "gb18030", "big5", "cp1252"):
        try:
            sample.decode(encoding)
            return encoding
        except UnicodeDecodeError:
            pass
    return "utf-8"


def read_options(path, encoding_choice, delimiter_choice):
    encoding = detect_encoding(path) if encoding_choice == "自动识别" else encoding_choice
    if delimiter_choice is not None:
        return encoding, delimiter_choice
    with open(path, "r", encoding=encoding, newline="") as handle:
        sample = handle.read(16384)
    try:
        delimiter = csv.Sniffer().sniff(sample, delimiters=",\t;|").delimiter
    except csv.Error:
        delimiter = ","
    return encoding, delimiter


def open_csv(path, encoding, delimiter):
    handle = open(path, "r", encoding=encoding, newline="")
    try:
        reader = csv.reader(handle, delimiter=delimiter, strict=True)
        try:
            headers = next(reader)
        except StopIteration:
            raise ValueError("CSV 为空：缺少表头")
        if not headers or any(not h.strip() for h in headers):
            raise ValueError("CSV 表头包含空列名")
        if len(headers) != len(set(headers)):
            raise ValueError("CSV 有重复列名，请先修正表头")
        yield handle, reader, headers
    finally:
        handle.close()


def validate_row(row, columns, record_number):
    if len(row) != columns:
        raise ValueError(f"CSV 第 {record_number:,} 条记录有 {len(row)} 列，表头有 {columns} 列")


def infer_one_type(values):
    values = [str(v).strip() for v in values if str(v).strip() != ""]
    if not values:
        return pa.string()
    lower = [v.lower() for v in values]
    if all(v in BOOL_TRUE | BOOL_FALSE for v in lower):
        return pa.bool_()
    if all(INT_RX.fullmatch(v) for v in values):
        # ID / 电话号码的前导零不应丢失；超过 int64 范围的值不强制转数字。
        if any(re.match(r"^[+-]?0\d+", v) for v in values):
            return pa.string()
        try:
            if all(-(2**63) <= int(v) <= 2**63 - 1 for v in values):
                return pa.int64()
        except ValueError:
            pass
        return pa.string()
    if all(FLOAT_RX.fullmatch(v) for v in values):
        # 小数可能损失精度；这是显式启用自动推断后的 float64 行为。
        return pa.float64()
    if all(DATE_RX.fullmatch(v) for v in values):
        try:
            for v in values:
                dt.date.fromisoformat(v)
            return pa.date32()
        except ValueError:
            pass
    if all("T" in v or " " in v for v in values):
        try:
            parsed = [dt.datetime.fromisoformat(v.replace("Z", "+00:00")) for v in values]
            if all(p.tzinfo is None for p in parsed):
                return pa.timestamp("us")
            if all(p.tzinfo is not None for p in parsed):
                return pa.timestamp("us", tz="UTC")
        except ValueError:
            pass
    return pa.string()


def infer_schema(headers, rows):
    columns = list(zip(*rows)) if rows else [[] for _ in headers]
    return pa.schema([pa.field(name, infer_one_type(values)) for name, values in zip(headers, columns)])


def convert_value(text, typ):
    if pa.types.is_string(typ):
        return text
    text = text.strip()
    if not text:
        return None
    if pa.types.is_boolean(typ):
        value = text.lower()
        if value in BOOL_TRUE:
            return True
        if value in BOOL_FALSE:
            return False
        raise ValueError("不是有效布尔值")
    if pa.types.is_integer(typ):
        if not INT_RX.fullmatch(text):
            raise ValueError("不是有效整数")
        return int(text)
    if pa.types.is_floating(typ):
        if not FLOAT_RX.fullmatch(text):
            raise ValueError("不是有效浮点数")
        return float(text)
    if pa.types.is_date(typ):
        return dt.date.fromisoformat(text)
    if pa.types.is_timestamp(typ):
        value = dt.datetime.fromisoformat(text.replace("Z", "+00:00"))
        if typ.tz is None and value.tzinfo is not None:
            raise ValueError("推断为无时区日期，但数据含时区")
        if typ.tz is not None and value.tzinfo is None:
            raise ValueError("推断为含时区日期，但数据无时区")
        return value
    return text


def rows_to_table(rows, schema, first_row_number):
    arrays = []
    for column_index, field in enumerate(schema):
        values = []
        for row_offset, row in enumerate(rows):
            try:
                values.append(convert_value(row[column_index], field.type))
            except (ValueError, OverflowError, TypeError) as exc:
                raise ValueError(
                    f"第 {first_row_number + row_offset:,} 行，列「{field.name}」值 "
                    f"{row[column_index][:80]!r} 与推断类型 {field.type} 不符：{exc}。"
                    "可关闭「自动推断数据类型」保留文本。"
                ) from exc
        arrays.append(pa.array(values, type=field.type))
    return pa.Table.from_arrays(arrays, schema=schema)


def prepare_csv(path, encoding_choice, delimiter_choice, infer, progress):
    """完整预扫描，返回精确数据行数 + 推断列类型；0~10% 属于扫描阶段。"""
    encoding, delimiter = read_options(path, encoding_choice, delimiter_choice)
    sample = []
    count = 0
    size = max(1, os.path.getsize(path))
    with open(path, "r", encoding=encoding, newline="") as handle:
        reader = csv.reader(handle, delimiter=delimiter, strict=True)
        try:
            headers = next(reader)
        except StopIteration:
            raise ValueError("CSV 文件为空，缺少表头")
        if not headers or any(not h.strip() for h in headers) or len(set(headers)) != len(headers):
            raise ValueError("CSV 表头含有空列名或重复列名")
        for row in reader:
            count += 1
            validate_row(row, len(headers), count)
            if infer and len(sample) < 10000:
                sample.append(row)
            if count % 20000 == 0:
                # tell() 在 csv.reader 迭代器上不可用；底层 buffer 的位置用于扫描阶段的近似反馈。
                progress(min(9, int(handle.buffer.tell() / size * 10)), "扫描并统计 CSV 数据行")
    progress(10, f"扫描完成，精确统计 {count:,} 行")
    schema = infer_schema(headers, sample) if infer else pa.schema([pa.field(h, pa.string()) for h in headers])
    return encoding, delimiter, schema, count


def csv_to_parquet(src, dest, opts, progress):
    encoding, delimiter, schema, total = prepare_csv(
        src, opts["encoding"], opts["delimiter"], opts["infer"], progress
    )
    count = 0
    with pq.ParquetWriter(dest, schema, compression=None if opts["compression"] == "none" else opts["compression"]) as writer:
        with open(src, "r", encoding=encoding, newline="") as handle:
            reader = csv.reader(handle, delimiter=delimiter, strict=True)
            next(reader)
            batch = []
            for row in reader:
                validate_row(row, len(schema), count + len(batch) + 1)
                batch.append(row)
                if len(batch) >= opts["batch_size"]:
                    writer.write_table(rows_to_table(batch, schema, count + 1))
                    count += len(batch)
                    batch.clear()
                    progress(10 + round(90 * count / max(1, total)), f"已写入 {count:,} / {total:,} 行")
            if batch:
                writer.write_table(rows_to_table(batch, schema, count + 1))
                count += len(batch)
    progress(100, f"已写入 {count:,} / {total:,} 行")
    return count, schema


def stringify(value):
    if value is None:
        return ""
    if isinstance(value, bytes):
        return value.hex()
    if isinstance(value, (list, dict)):
        return str(value)
    return str(value)


def parquet_to_csv(src, dest, opts, progress):
    parquet = pq.ParquetFile(src)
    total = parquet.metadata.num_rows
    count = 0
    with open(dest, "w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(parquet.schema_arrow.names)
        for batch in parquet.iter_batches(batch_size=opts["batch_size"]):
            for row in batch.to_pylist():
                writer.writerow([stringify(row[name]) for name in batch.schema.names])
            count += batch.num_rows
            progress(round(100 * count / max(total, 1)), f"已写出 {count:,} / {total:,} 行")
    progress(100, f"已写出 {count:,} / {total:,} 行")
    return count, parquet.schema_arrow


def unique_target(source, destination_dir, extension):
    source = Path(source).resolve()
    output = Path(destination_dir)
    candidate = output / (source.stem + extension)
    index = 1
    while candidate.exists() or candidate.resolve() == source:
        candidate = output / f"{source.stem}_{index}{extension}"
        index += 1
    return candidate


def describe_parquet(path):
    pf = pq.ParquetFile(path)
    md = pf.metadata
    info = [
        ("文件", Path(path).name), ("文件大小", f"{Path(path).stat().st_size:,} 字节"),
        ("行数", f"{md.num_rows:,}"), ("列数", str(md.num_columns)),
        ("Row Groups", str(md.num_row_groups)),
        ("创建工具", str(md.created_by or "未知")),
        ("格式版本", str(md.format_version)),
        ("序列化 Schema", str(pf.schema_arrow)),
    ]
    compression = sorted({str(md.row_group(g).column(c).compression)
                          for g in range(md.num_row_groups)
                          for c in range(md.num_columns)})
    info.append(("压缩编码", ", ".join(compression) if compression else "无数据块"))
    if md.metadata:
        for key, value in md.metadata.items():
            key_s = key.decode("utf-8", errors="replace")
            if key_s == "ARROW:schema":
                info.append(("键值元数据：ARROW:schema", "存在（Arrow 二进制 Schema）"))
            else:
                info.append((f"键值元数据：{key_s}", value.decode("utf-8", errors="replace")[:1000]))
    return info


def preview_file(path, opts, limit=100):
    if Path(path).suffix.lower() == ".csv":
        encoding, delimiter = read_options(path, opts["encoding"], opts["delimiter"])
        with open(path, "r", encoding=encoding, newline="") as handle:
            reader = csv.reader(handle, delimiter=delimiter, strict=True)
            headers = next(reader, [])
            if not headers:
                return [], [], f"CSV 无表头 | {encoding}"
            rows = []
            for index, row in enumerate(reader):
                if index == limit:
                    break
                validate_row(row, len(headers), index + 1)
                rows.append(row)
        return headers, rows, f"CSV | 编码：{encoding} | 分隔符：{delimiter!r} | 预览 {len(rows)} 行"
    parquet = pq.ParquetFile(path)
    rows = []
    for batch in parquet.iter_batches(batch_size=min(limit, 100)):
        for record in batch.to_pylist():
            rows.append([stringify(record.get(col)) for col in parquet.schema_arrow.names])
            if len(rows) >= limit:
                break
        if len(rows) >= limit:
            break
    return parquet.schema_arrow.names, rows, f"Parquet | 总 {parquet.metadata.num_rows:,} 行 | 预览 {len(rows)} 行"


class FileDropList(QListWidget):
    dropped = pyqtSignal(list)

    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setDragDropMode(QAbstractItemView.DragDropMode.DropOnly)
        self.setToolTip("拖入 .csv 或 .parquet 文件，可一次拖入多个")

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls() and any(
            url.isLocalFile() and Path(url.toLocalFile()).suffix.lower() in SUPPORTED
            for url in event.mimeData().urls()
        ):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        files = [url.toLocalFile() for url in event.mimeData().urls() if url.isLocalFile()]
        self.dropped.emit(files)
        event.acceptProposedAction()


class Worker(QObject):
    log = pyqtSignal(str)
    progress = pyqtSignal(int)
    detail = pyqtSignal(str)
    done = pyqtSignal(int, int, float)

    def __init__(self, files, output_dir, opts):
        super().__init__()
        self.files = list(files)
        self.output_dir = output_dir
        self.opts = dict(opts)

    def run(self):
        successful = failed = 0
        started = time.monotonic()
        # 大文件使用文件体积加权总体进度，不再按文件个数平均。
        weights = [max(1, os.path.getsize(path)) for path in self.files]
        grand_total = sum(weights)
        accumulated = 0
        for index, (path, weight) in enumerate(zip(self.files, weights), start=1):
            ext = ".parquet" if Path(path).suffix.lower() == ".csv" else ".csv"
            output = unique_target(path, self.output_dir, ext)
            self.log.emit(f"[{index}/{len(self.files)}] {Path(path).name} → {output.name}")
            file_started = time.monotonic()

            def report(percent, message):
                overall = (accumulated + weight * max(0, min(100, percent)) / 100) / grand_total * 100
                self.progress.emit(min(100, round(overall)))
                self.detail.emit(f"文件 {index}/{len(self.files)} | {percent}% | {message}")

            try:
                if ext == ".parquet":
                    rows, schema = csv_to_parquet(path, output, self.opts, report)
                else:
                    rows, schema = parquet_to_csv(path, output, self.opts, report)
                successful += 1
                self.log.emit(f"  ✓ {rows:,} 行 · {len(schema)} 列 · {time.monotonic()-file_started:.1f}s · {output}")
            except Exception as exc:
                failed += 1
                try:
                    output.unlink(missing_ok=True)
                except OSError:
                    pass
                self.log.emit(f"  ✗ 失败：{type(exc).__name__}: {exc}")
            accumulated += weight
            self.progress.emit(round(accumulated / grand_total * 100))
        elapsed = time.monotonic() - started
        self.done.emit(successful, failed, elapsed)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("CSV ⇄ Parquet Studio · PyQt6")
        self.resize(1060, 780)
        self.files = []
        self.thread = None
        self.worker = None
        self.busy = False

        root = QWidget()
        self.setCentralWidget(root)
        outer = QVBoxLayout(root)
        outer.setSpacing(10)
        heading = QLabel("CSV ⇄ Parquet  数据转换工作台")
        heading.setStyleSheet("font-size:22px;font-weight:700;padding:4px 0;")
        outer.addWidget(heading)
        outer.addWidget(QLabel("拖拽导入 · 双向批量转换 · 前 100 行预览 · 类型推断 · Parquet 元数据 · 百万行精确进度"))

        actions = QHBoxLayout()
        self.add_button = QPushButton("+ 添加文件")
        self.remove_button = QPushButton("移除选中")
        self.clear_button = QPushButton("清空列表")
        for button in (self.add_button, self.remove_button, self.clear_button):
            actions.addWidget(button)
        actions.addStretch()
        outer.addLayout(actions)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        left = QWidget()
        left_layout = QVBoxLayout(left)
        left_layout.setContentsMargins(0, 0, 6, 0)
        left_layout.addWidget(QLabel("文件列表（可直接拖拽文件到此处）"))
        self.file_list = FileDropList()
        left_layout.addWidget(self.file_list)
        self.count_label = QLabel("0 个文件")
        left_layout.addWidget(self.count_label)
        splitter.addWidget(left)

        self.tabs = QTabWidget()
        preview_tab = QWidget()
        preview_layout = QVBoxLayout(preview_tab)
        self.preview_label = QLabel("选择左侧文件后显示前 100 行")
        preview_layout.addWidget(self.preview_label)
        self.preview_table = QTableWidget()
        self.preview_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.preview_table.setAlternatingRowColors(True)
        preview_layout.addWidget(self.preview_table)
        self.tabs.addTab(preview_tab, "数据预览")

        metadata_tab = QWidget()
        metadata_layout = QVBoxLayout(metadata_tab)
        self.metadata_text = QTextEdit()
        self.metadata_text.setReadOnly(True)
        self.metadata_text.setPlaceholderText("选择 Parquet 文件可查看 Schema、行数、Row Groups、压缩编码等元数据。")
        metadata_layout.addWidget(self.metadata_text)
        self.tabs.addTab(metadata_tab, "Parquet 元数据")
        splitter.addWidget(self.tabs)
        splitter.setSizes([360, 680])
        outer.addWidget(splitter, 5)

        output_row = QHBoxLayout()
        output_row.addWidget(QLabel("输出目录："))
        self.output_label = QLabel(str(Path.home() / "Documents"))
        self.output_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        output_row.addWidget(self.output_label, 1)
        self.output_button = QPushButton("选择目录…")
        output_row.addWidget(self.output_button)
        outer.addLayout(output_row)

        settings = QGroupBox("转换选项")
        settings_layout = QHBoxLayout(settings)
        form_left = QFormLayout()
        self.encoding_box = QComboBox()
        self.encoding_box.addItems(ENCODINGS)
        self.delimiter_box = QComboBox()
        self.delimiter_box.addItems(DELIMITERS)
        self.infer_box = QCheckBox("自动推断数据类型（首 10,000 行）")
        self.infer_box.setToolTip("默认关闭以保护学号、ID、电话与高精度数字；推断不一致时明确报错，不悄悄丢数据")
        form_left.addRow("CSV 输入编码：", self.encoding_box)
        form_left.addRow("CSV 分隔符：", self.delimiter_box)
        form_left.addRow("类型推断：", self.infer_box)
        form_right = QFormLayout()
        self.compression_box = QComboBox()
        self.compression_box.addItems(["snappy", "zstd", "gzip", "none"])
        self.batch_box = QSpinBox()
        self.batch_box.setRange(1000, 500000)
        self.batch_box.setSingleStep(10000)
        self.batch_box.setValue(50000)
        self.batch_box.setSuffix(" 行/批")
        form_right.addRow("Parquet 压缩：", self.compression_box)
        form_right.addRow("读取/写入批次：", self.batch_box)
        settings_layout.addLayout(form_left, 1)
        settings_layout.addLayout(form_right, 1)
        outer.addWidget(settings)
        note = QLabel("说明：CSV 预扫描得到精确总行数（含换行字段正确计数），转换进度按真实处理行数计算；多文件总体进度按文件字节数加权。输出 CSV 使用 UTF-8 BOM；目标重名自动编号。")
        note.setWordWrap(True)
        note.setStyleSheet("color:#64748b;")
        outer.addWidget(note)

        self.detail_label = QLabel("准备就绪")
        outer.addWidget(self.detail_label)
        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        outer.addWidget(self.progress_bar)
        self.convert_button = QPushButton("开始转换")
        self.convert_button.setMinimumHeight(40)
        self.convert_button.setStyleSheet("QPushButton{background:#2563eb;color:white;border:0;border-radius:6px;font-weight:700;}QPushButton:disabled{background:#94a3b8;}")
        outer.addWidget(self.convert_button)
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setPlaceholderText("转换日志…")
        outer.addWidget(self.log, 2)

        self.add_button.clicked.connect(self.select_files)
        self.remove_button.clicked.connect(self.remove_selected)
        self.clear_button.clicked.connect(self.clear_files)
        self.file_list.dropped.connect(self.add_files)
        self.file_list.currentItemChanged.connect(lambda *_: self.refresh_preview())
        self.output_button.clicked.connect(self.choose_output)
        self.convert_button.clicked.connect(self.start_conversion)
        self.encoding_box.currentIndexChanged.connect(lambda *_: self.refresh_preview())
        self.delimiter_box.currentIndexChanged.connect(lambda *_: self.refresh_preview())

    def options(self):
        return {"encoding": self.encoding_box.currentText(),
                "delimiter": DELIMITERS[self.delimiter_box.currentText()],
                "infer": self.infer_box.isChecked(),
                "compression": self.compression_box.currentText(),
                "batch_size": self.batch_box.value()}

    def add_files(self, filenames):
        for name in filenames:
            path = Path(name)
            if path.is_file() and path.suffix.lower() in SUPPORTED:
                actual = str(path.resolve())
                if actual not in self.files:
                    self.files.append(actual)
                    self.file_list.addItem(actual)
        self.count_label.setText(f"{len(self.files)} 个文件")
        if self.files and self.file_list.currentRow() < 0:
            self.file_list.setCurrentRow(0)

    def select_files(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "选择数据文件", "", "CSV/Parquet (*.csv *.parquet);;全部文件 (*)")
        self.add_files(paths)

    def remove_selected(self):
        for item in self.file_list.selectedItems():
            value = item.text()
            if value in self.files:
                self.files.remove(value)
            self.file_list.takeItem(self.file_list.row(item))
        self.count_label.setText(f"{len(self.files)} 个文件")
        self.refresh_preview()

    def clear_files(self):
        self.files.clear()
        self.file_list.clear()
        self.count_label.setText("0 个文件")
        self.refresh_preview()

    def choose_output(self):
        path = QFileDialog.getExistingDirectory(self, "选择输出目录", self.output_label.text())
        if path:
            self.output_label.setText(path)

    def refresh_preview(self):
        item = self.file_list.currentItem()
        self.preview_table.clear()
        self.preview_table.setRowCount(0)
        self.preview_table.setColumnCount(0)
        self.metadata_text.clear()
        if not item:
            self.preview_label.setText("选择左侧文件后显示前 100 行")
            return
        path = item.text()
        try:
            headers, rows, label = preview_file(path, self.options())
            self.preview_label.setText(label)
            self.preview_table.setColumnCount(len(headers))
            self.preview_table.setHorizontalHeaderLabels(headers)
            self.preview_table.setRowCount(len(rows))
            for i, row in enumerate(rows):
                for j, value in enumerate(row):
                    self.preview_table.setItem(i, j, QTableWidgetItem(str(value)))
            self.preview_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
            if Path(path).suffix.lower() == ".parquet":
                metadata = describe_parquet(path)
                self.metadata_text.setPlainText("\n\n".join(f"{key}\n{value}" for key, value in metadata))
            else:
                self.metadata_text.setPlainText("当前是 CSV 文件。请选择 Parquet 文件查看元数据。")
        except Exception as exc:
            self.preview_label.setText(f"预览失败：{exc}")
            self.metadata_text.setPlainText(str(exc))

    def set_busy(self, busy):
        self.busy = busy
        for widget in (self.add_button, self.remove_button, self.clear_button, self.file_list,
                       self.output_button, self.convert_button, self.encoding_box,
                       self.delimiter_box, self.infer_box, self.compression_box, self.batch_box):
            widget.setEnabled(not busy)

    def start_conversion(self):
        if not self.files:
            QMessageBox.warning(self, "提示", "请添加 CSV 或 Parquet 文件。")
            return
        try:
            output = Path(self.output_label.text())
            output.mkdir(parents=True, exist_ok=True)
            if not output.is_dir():
                raise ValueError("输出路径不是目录")
            for path in self.files:
                if not Path(path).is_file():
                    raise FileNotFoundError(f"源文件不存在：{path}")
        except (OSError, ValueError) as exc:
            QMessageBox.critical(self, "路径无效", str(exc))
            return
        self.set_busy(True)
        self.progress_bar.setValue(0)
        self.log.clear()
        self.detail_label.setText("开始…")
        self.thread = QThread(self)
        self.worker = Worker(self.files, str(output), self.options())
        self.worker.moveToThread(self.thread)
        self.thread.started.connect(self.worker.run)
        self.worker.log.connect(self.log.append)
        self.worker.progress.connect(self.progress_bar.setValue)
        self.worker.detail.connect(self.detail_label.setText)
        self.worker.done.connect(self.on_done)
        self.worker.done.connect(self.thread.quit)
        self.thread.finished.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)
        self.thread.finished.connect(self.thread_stopped)
        self.thread.start()

    def on_done(self, successes, failures, elapsed):
        self.detail_label.setText(f"完成：成功 {successes}，失败 {failures}，耗时 {elapsed:.1f} 秒")
        self.log.append(f"\n转换结束：成功 {successes} 个，失败 {failures} 个；耗时 {elapsed:.1f} 秒")
        QMessageBox.information(self, "转换完成", f"成功 {successes} 个，失败 {failures} 个。")

    def thread_stopped(self):
        self.thread = None
        self.worker = None
        self.set_busy(False)

    def closeEvent(self, event):
        if self.busy:
            QMessageBox.information(self, "正在转换", "正在执行批量转换，请完成后再关闭。")
            event.ignore()
        else:
            event.accept()


def self_test():
    """以临时 CSV/Parquet 做可运行的端到端测试（需要安装 PyQt6/pyarrow）。"""
    with tempfile.TemporaryDirectory() as directory:
        src = Path(directory) / "sample.csv"
        src.write_text('id,amount,date,note\n001,12.5,2026-01-01,"hello\nworld"\n002,7.2,2026-01-02,ok\n', encoding="utf-8")
        opts = {"encoding": "自动识别", "delimiter": None, "infer": False,
                "compression": "snappy", "batch_size": 1000}
        updates = []
        out = Path(directory) / "sample.parquet"
        count, schema = csv_to_parquet(src, out, opts, lambda p, d: updates.append(p))
        assert count == 2 and schema.field("id").type == pa.string()
        assert pq.read_table(out).column("id").to_pylist() == ["001", "002"]
        assert pq.read_table(out).column("note").to_pylist()[0] == "hello\nworld"
        assert updates[-1] == 100
        assert len(preview_file(out, opts)[1]) == 2
        assert describe_parquet(out)
        back = Path(directory) / "back.csv"
        back_count, _ = parquet_to_csv(out, back, opts, lambda p, d: None)
        assert back_count == 2
        with open(back, encoding="utf-8-sig", newline="") as handle:
            assert list(csv.DictReader(handle))[0]["id"] == "001"
        inferred_src = Path(directory) / "typed.csv"
        inferred_src.write_text("quantity,price,day,flag\n12,1.25,2026-11-01,true\n15,2.50,2026-11-02,false\n", encoding="utf-8")
        inferred_opts = dict(opts, infer=True)
        typed_out = Path(directory) / "typed.parquet"
        typed_count, typed_schema = csv_to_parquet(inferred_src, typed_out, inferred_opts, lambda p, d: None)
        assert typed_count == 2
        assert pa.types.is_int64(typed_schema.field("quantity").type)
        assert pa.types.is_floating(typed_schema.field("price").type)
        assert pa.types.is_date(typed_schema.field("day").type)
        assert pa.types.is_boolean(typed_schema.field("flag").type)
        empty = Path(directory) / "empty.csv"
        empty.write_text("a,b\n", encoding="utf-8")
        zero, _ = csv_to_parquet(empty, Path(directory) / "empty.parquet", opts, lambda p, d: None)
        assert zero == 0
    print("PASS: CSV→Parquet、Parquet→CSV、前导零、多行 CSV、预览、元数据、类型推断、空表、进度")


def main():
    if "--self-test" in sys.argv:
        self_test()
        return 0
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
