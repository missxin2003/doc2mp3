# -*- coding: utf-8 -*-
"""doc2mp3 桌面界面（PySide6 / Qt）：选择文档、设置语音、批量转换为 MP3。"""

from __future__ import annotations

import os
import threading
import traceback

from PySide6.QtCore import Qt, QObject, Signal
from PySide6.QtGui import QFont, QTextCursor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSlider,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

import core


class AppSignals(QObject):
    """工作线程 -> 主线程的跨线程信号。"""

    log = Signal(str)
    status = Signal(str)
    progress = Signal(int, int, int, int)  # 文件序号, 文件总数, 当前段, 总段数
    done = Signal(int, int, bool)          # 成功数, 失败数, 是否取消
    crash = Signal(str)


class Doc2Mp3App(QWidget):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("文档转 MP3 · 在线云健男声 / 离线语音")
        self.resize(900, 680)
        self.setMinimumSize(760, 560)

        self.files: list[str] = []
        self.voices: list[dict] = []
        self.cancel_flag = False
        self.running = False

        self.signals = AppSignals()
        self._build_ui()

        self.signals.log.connect(self._append_log)
        self.signals.status.connect(self.status_label.setText)
        self.signals.progress.connect(self._on_progress)
        self.signals.done.connect(self._on_done)
        self.signals.crash.connect(self._on_crash)

        self._load_voices()

    # ------------------------------------------------------------ 界面构建

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(16, 14, 16, 14)
        root.setSpacing(12)

        title = QLabel("文档转 MP3  ·  在线神经网络语音（云健男声）/ 离线 SAPI 双引擎")
        title.setObjectName("title")
        root.addWidget(title)

        # ① 文件选择
        file_box = QGroupBox("① 选择文档（可多选，支持 TXT / DOCX / DOC）")
        file_layout = QVBoxLayout(file_box)
        self.list_widget = QListWidget()
        self.list_widget.setSelectionMode(QAbstractItemView.ExtendedSelection)
        file_layout.addWidget(self.list_widget)

        file_buttons = QHBoxLayout()
        self.add_btn = QPushButton("添加文件")
        self.add_btn.clicked.connect(self.add_files)
        self.remove_btn = QPushButton("移除选中")
        self.remove_btn.clicked.connect(self.remove_selected)
        self.clear_btn = QPushButton("清空列表")
        self.clear_btn.clicked.connect(self.clear_files)
        file_buttons.addWidget(self.add_btn)
        file_buttons.addWidget(self.remove_btn)
        file_buttons.addWidget(self.clear_btn)
        file_buttons.addStretch(1)
        file_layout.addLayout(file_buttons)
        root.addWidget(file_box, 1)

        # ② 语音与输出设置
        set_box = QGroupBox("② 语音与输出设置")
        form = QFormLayout(set_box)
        form.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)

        self.voice_combo = QComboBox()
        form.addRow("朗读语音：", self.voice_combo)

        rate_row = QHBoxLayout()
        self.rate_slider = QSlider(Qt.Horizontal)
        self.rate_slider.setRange(-10, 10)
        self.rate_slider.setValue(0)
        self.rate_label = QLabel("0")
        self.rate_slider.valueChanged.connect(lambda v: self.rate_label.setText(str(v)))
        rate_row.addWidget(self.rate_slider, 1)
        rate_row.addWidget(self.rate_label)
        form.addRow("语速：", rate_row)

        volume_row = QHBoxLayout()
        self.volume_slider = QSlider(Qt.Horizontal)
        self.volume_slider.setRange(0, 100)
        self.volume_slider.setValue(100)
        self.volume_label = QLabel("100")
        self.volume_slider.valueChanged.connect(lambda v: self.volume_label.setText(str(v)))
        volume_row.addWidget(self.volume_slider, 1)
        volume_row.addWidget(self.volume_label)
        form.addRow("音量：", volume_row)

        out_row = QHBoxLayout()
        self.outdir_edit = QLineEdit()
        self.outdir_edit.setPlaceholderText("留空则输出到各源文件所在目录")
        self.browse_btn = QPushButton("浏览")
        self.browse_btn.clicked.connect(self.choose_outdir)
        out_row.addWidget(self.outdir_edit, 1)
        out_row.addWidget(self.browse_btn)
        form.addRow("输出目录：", out_row)
        root.addWidget(set_box)

        # ③ 操作区
        op_row = QHBoxLayout()
        self.start_btn = QPushButton("开始转换")
        self.start_btn.setObjectName("primary")
        self.start_btn.clicked.connect(self.start)
        self.stop_btn = QPushButton("停止")
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self.stop)
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.status_label = QLabel("就绪")
        op_row.addWidget(self.start_btn)
        op_row.addWidget(self.stop_btn)
        op_row.addWidget(self.progress, 1)
        op_row.addWidget(self.status_label)
        root.addLayout(op_row)

        # ④ 日志
        log_box = QGroupBox("③ 转换日志")
        log_layout = QVBoxLayout(log_box)
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        log_layout.addWidget(self.log)
        root.addWidget(log_box, 1)

        self.setStyleSheet(
            """
            QWidget { background: #f5f7fa; color: #1f2937; font-size: 13px; }
            QLabel#title { font-size: 17px; font-weight: bold; color: #1a4d7a; padding: 2px 0; }
            QGroupBox { background: #ffffff; border: 1px solid #d8dee8; border-radius: 6px;
                        margin-top: 10px; padding: 10px 10px 8px 10px; font-weight: bold; }
            QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 4px; color: #1a4d7a; }
            QPushButton { background: #eef3fb; border: 1px solid #bccbe0; border-radius: 4px;
                          padding: 6px 14px; min-width: 72px; }
            QPushButton:hover { background: #dce8fa; }
            QPushButton:disabled { color: #9ca3af; background: #f0f1f3; border-color: #dcdfe4; }
            QPushButton#primary { background: #2f6fdb; color: white; border-color: #2f6fdb; }
            QPushButton#primary:hover { background: #245bb8; }
            QListWidget, QTextEdit, QLineEdit, QComboBox { background: #ffffff;
                          border: 1px solid #d3dae4; border-radius: 4px; padding: 4px; }
            QProgressBar { border: 1px solid #d3dae4; border-radius: 4px; text-align: center;
                           background: #ffffff; min-height: 18px; }
            QProgressBar::chunk { background: #3b82f6; border-radius: 3px; }
            """
        )

    # ------------------------------------------------------------ 界面动作

    def _load_voices(self) -> None:
        try:
            self.voices = core.list_voices()
        except Exception as exc:  # 极少数系统 SAPI 不可用
            self.voices = []
            self._append_log(f"警告：无法枚举语音（{exc}）\n")
        labels = [v.get("display", v["name"]) for v in self.voices]
        self.voice_combo.addItems(labels)
        if labels:
            # 默认选中云健男声（视频同款），其次第一个在线男声
            default = next((i for i, v in enumerate(self.voices)
                            if v.get("raw_id") == "zh-CN-YunjianNeural"), 0)
            self.voice_combo.setCurrentIndex(default)
        else:
            self.voice_combo.addItem("（未检测到可用语音）")

    def add_files(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(
            self,
            "选择要转换的文档",
            "",
            "所有支持的文档 (*.txt *.docx *.doc);;纯文本 TXT (*.txt);;"
            "Word DOCX (*.docx);;旧版 Word DOC (*.doc);;所有文件 (*.*)",
        )
        added = 0
        for path in paths:
            if path not in self.files:
                self.files.append(path)
                self.list_widget.addItem(os.path.basename(path))
                added += 1
        if added:
            self._append_log(f"已添加 {added} 个文档，共 {len(self.files)} 个。\n")

    def remove_selected(self) -> None:
        for item in reversed(self.list_widget.selectedItems()):
            row = self.list_widget.row(item)
            self.list_widget.takeItem(row)
            del self.files[row]

    def clear_files(self) -> None:
        self.list_widget.clear()
        self.files.clear()

    def choose_outdir(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "选择 MP3 输出目录")
        if folder:
            self.outdir_edit.setText(folder)

    def start(self) -> None:
        if self.running:
            return
        if not self.files:
            QMessageBox.warning(self, "提示", "请先添加至少一个文档。")
            return

        outdir = self.outdir_edit.text().strip()
        if outdir:
            try:
                os.makedirs(outdir, exist_ok=True)
            except Exception as exc:
                QMessageBox.critical(self, "输出目录不可用", str(exc))
                return

        index = self.voice_combo.currentIndex()
        voice = self.voices[index] if 0 <= index < len(self.voices) else None
        if not voice:
            QMessageBox.critical(self, "无法转换", "未检测到可用的语音。")
            return

        self.cancel_flag = False
        self.running = True
        self.start_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.progress.setValue(0)
        engine = "在线 Edge TTS（需联网）" if voice.get("source") == "edge" else "离线 SAPI"
        self._append_log("=" * 56 + f"\n开始转换（{engine}）…\n")

        thread = threading.Thread(
            target=self._worker,
            args=(voice, outdir, self.rate_slider.value(), self.volume_slider.value()),
            daemon=True,
        )
        thread.start()

    def stop(self) -> None:
        if not self.running:
            return
        self.cancel_flag = True
        self.status_label.setText("正在停止（当前句子读完后停止）…")
        self.stop_btn.setEnabled(False)
        self._append_log("收到停止请求，将在当前句子结束后停止。\n")

    def closeEvent(self, event) -> None:  # noqa: N802 - Qt 约定
        if self.running:
            answer = QMessageBox.question(
                self, "确认退出", "转换正在进行中，确定要退出吗？",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
            )
            if answer != QMessageBox.Yes:
                event.ignore()
                return
            self.cancel_flag = True
        event.accept()

    # ------------------------------------------------------------ 后台线程

    def _worker(self, voice: dict, outdir: str, rate: int, volume: int) -> None:
        files = list(self.files)
        total = len(files)
        ok = fail = 0
        try:
            for i, src in enumerate(files, 1):
                if self.cancel_flag:
                    break
                name = os.path.basename(src)
                self.signals.status.emit(f"[{i}/{total}] {name}")
                self.signals.log.emit(f"[{i}/{total}] 处理：{name}")

                def on_progress(cur: int, count: int, preview: str, i=i) -> None:
                    self.signals.progress.emit(i, total, cur, count)
                    if cur == 1 or cur == count or cur % 5 == 0:
                        self.signals.log.emit(f"    合成 {cur}/{count}：{preview}…")

                try:
                    target_dir = outdir or os.path.dirname(os.path.abspath(src))
                    result = core.convert_document(
                        src, target_dir, voice, rate, volume,
                        on_progress, lambda: self.cancel_flag,
                    )
                    ok += 1
                    self.signals.log.emit(f"    完成 → {result}\n")
                except Exception as exc:
                    fail += 1
                    self.signals.log.emit(f"    失败：{exc}\n")
            self.signals.done.emit(ok, fail, self.cancel_flag)
        except Exception:
            self.signals.crash.emit(traceback.format_exc())

    # ------------------------------------------------------------ 信号处理

    def _append_log(self, text: str) -> None:
        self.log.insertPlainText(text)
        self.log.moveCursor(QTextCursor.End)

    def _on_progress(self, index: int, total: int, cur: int, count: int) -> None:
        if count:
            self.progress.setValue(int(((index - 1) + cur / count) / total * 100))

    def _on_done(self, ok: int, fail: int, cancelled: bool) -> None:
        self.running = False
        self.start_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        if not cancelled:
            self.progress.setValue(100)
        tail = "（已取消）" if cancelled else ""
        self.status_label.setText(f"完成：成功 {ok}，失败 {fail} {tail}")
        self._append_log(f"转换结束：成功 {ok}，失败 {fail} {tail}\n")
        QMessageBox.information(self, "转换完成", f"成功 {ok} 个，失败 {fail} 个。{tail}")

    def _on_crash(self, detail: str) -> None:
        self.running = False
        self.start_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.status_label.setText("发生异常")
        self._append_log("发生异常：\n" + detail)
        QMessageBox.critical(self, "发生异常", detail[:500])


def main() -> None:
    app = QApplication([])
    app.setFont(QFont("Microsoft YaHei UI", 10))
    window = Doc2Mp3App()
    window.show()
    app.exec()


if __name__ == "__main__":
    main()
