# -*- coding: utf-8 -*-
"""GUI 层（customtkinter 深色版）：界面、事件、队列轮询。"""

import logging
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from processor import DEFAULT_OUTPUT_SUFFIX, LOG_SEPARATOR, BatchProcessor

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------

WINDOW_TITLE = "Excel 批量处理小工具 V3.0"
WINDOW_GEOMETRY = "780x700"
POLL_INTERVAL_MS = 100
QUEUE_DONE_TAG = "__DONE__"
QUEUE_PROGRESS_TAG = "__PROGRESS__"
START_TEXT = "🚀 开始一键处理"
RUNNING_TEXT = "⏳ 处理中，请稍候……"
START_COLOR = "#2e7d32"
START_HOVER_COLOR = "#1b5e20"
FONT_FAMILY = "微软雅黑"
MONO_FONT = "Consolas"
LOG_FONT_SIZE = 11
TITLE_FONT_SIZE = 13
LABEL_WIDTH = 90
ENTRY_WIDTH = 380
PROGRESS_LABEL_WIDTH = 190
PROGRESS_BAR_HEIGHT = 14
BUTTON_HEIGHT = 44
BUTTON_CORNER_RADIUS = 10


class ExcelBatchApp:
    """Excel 批量处理图形界面。"""

    def __init__(self, root: ctk.CTk) -> None:
        self.root = root
        self.root.title(WINDOW_TITLE)
        self.root.geometry(WINDOW_GEOMETRY)

        self.input_path_var = tk.StringVar()
        self.output_path_var = tk.StringVar()
        self.merge_var = tk.BooleanVar(value=False)

        self.worker_thread: threading.Thread | None = None
        self.running = False
        self.log_queue: queue.Queue = queue.Queue()

        self._build_ui()
        self.root.after(POLL_INTERVAL_MS, self._poll_queue)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    # -----------------------------------------------------------------------
    # 界面搭建
    # -----------------------------------------------------------------------

    def _build_ui(self) -> None:
        """按区块创建界面。"""
        self._build_folder_section()
        self._build_action_section()
        self._build_log_section()
        self._build_progress_section()

    def _build_folder_section(self) -> None:
        """第 1 步：输入/输出文件夹选择。"""
        frame = ctk.CTkFrame(self.root)
        frame.pack(fill="x", padx=15, pady=(15, 5))
        ctk.CTkLabel(
            frame, text="第 1 步：选择文件夹", font=(FONT_FAMILY, TITLE_FONT_SIZE, "bold")
        ).grid(row=0, column=0, columnspan=3, sticky="w", padx=10, pady=(10, 5))

        ctk.CTkLabel(frame, text="输入文件夹：", width=LABEL_WIDTH, anchor="e").grid(
            row=1, column=0, sticky="e", padx=(10, 5), pady=6
        )
        ctk.CTkEntry(frame, textvariable=self.input_path_var, width=ENTRY_WIDTH).grid(
            row=1, column=1, padx=5, pady=6, sticky="we"
        )
        self.choose_input_btn = ctk.CTkButton(
            frame, text="📂 选择输入文件夹", command=self.choose_input_folder
        )
        self.choose_input_btn.grid(row=1, column=2, padx=(5, 10), pady=6)

        ctk.CTkLabel(frame, text="输出文件夹：", width=LABEL_WIDTH, anchor="e").grid(
            row=2, column=0, sticky="e", padx=(10, 5), pady=6
        )
        ctk.CTkEntry(frame, textvariable=self.output_path_var, width=ENTRY_WIDTH).grid(
            row=2, column=1, padx=5, pady=6, sticky="we"
        )
        self.choose_output_btn = ctk.CTkButton(
            frame, text="📁 选择输出文件夹", command=self.choose_output_folder
        )
        self.choose_output_btn.grid(row=2, column=2, padx=(5, 10), pady=(6, 10))
        frame.grid_columnconfigure(1, weight=1)

    def _build_action_section(self) -> None:
        """处理选项复选框 + 开始按钮。"""
        frame = ctk.CTkFrame(self.root)
        frame.pack(fill="x", padx=15, pady=5)

        self.merge_checkbox = ctk.CTkCheckBox(
            frame,
            text="合并为总表（把所有处理后的表拼成一张大表）",
            variable=self.merge_var,
            onvalue=True,
            offvalue=False,
        )
        self.merge_checkbox.pack(anchor="w", padx=15, pady=(10, 5))

        self.start_btn = ctk.CTkButton(
            frame,
            text=START_TEXT,
            font=(FONT_FAMILY, TITLE_FONT_SIZE + 1, "bold"),
            fg_color=START_COLOR,
            hover_color=START_HOVER_COLOR,
            height=BUTTON_HEIGHT,
            corner_radius=BUTTON_CORNER_RADIUS,
            command=self.start_processing,
        )
        self.start_btn.pack(fill="x", padx=60, pady=(5, 12))

    def _build_log_section(self) -> None:
        """日志显示区域。"""
        frame = ctk.CTkFrame(self.root)
        frame.pack(fill="both", expand=True, padx=15, pady=5)
        ctk.CTkLabel(
            frame, text="处理日志", font=(FONT_FAMILY, TITLE_FONT_SIZE, "bold")
        ).pack(anchor="w", padx=10, pady=(10, 5))
        self.log_text = ctk.CTkTextbox(
            frame, font=(MONO_FONT, LOG_FONT_SIZE), state="disabled"
        )
        self.log_text.pack(fill="both", expand=True, padx=10, pady=(0, 10))

    def _build_progress_section(self) -> None:
        """底部进度条。"""
        frame = ctk.CTkFrame(self.root)
        frame.pack(fill="x", padx=15, pady=(0, 15))
        self.progress_label = ctk.CTkLabel(
            frame, text="就绪：0 / 0 个文件", width=PROGRESS_LABEL_WIDTH, anchor="w"
        )
        self.progress_label.pack(side="left", padx=(15, 10), pady=10)
        self.progress_bar = ctk.CTkProgressBar(frame, height=PROGRESS_BAR_HEIGHT)
        self.progress_bar.pack(side="left", fill="x", expand=True, padx=(0, 15), pady=10)
        self.progress_bar.set(0.0)

    # -----------------------------------------------------------------------
    # 按钮事件
    # -----------------------------------------------------------------------

    def choose_input_folder(self) -> None:
        """选择输入文件夹，并在必要时自动生成输出路径。"""
        selected = filedialog.askdirectory(title="请选择输入文件夹（Excel 所在位置）")
        if not selected:
            return
        self.input_path_var.set(selected)
        self._append_log(f"✅ 输入文件夹已选择：{selected}")
        input_path = Path(selected)
        if not self.output_path_var.get().strip():
            auto_output = input_path.parent / (input_path.name + DEFAULT_OUTPUT_SUFFIX)
            self.output_path_var.set(str(auto_output))
            self._append_log(f"💡 已自动生成输出文件夹：{auto_output}")
            self._append_log("   如果不想用这个输出位置，请点击【选择输出文件夹】修改。")

    def choose_output_folder(self) -> None:
        """选择输出文件夹。"""
        selected = filedialog.askdirectory(title="请选择输出文件夹（处理后文件保存位置）")
        if selected:
            self.output_path_var.set(selected)
            self._append_log(f"✅ 输出文件夹已选择：{selected}")

    def start_processing(self) -> None:
        """校验路径后启动后台线程。"""
        if self.running:
            return
        paths = self._validate_paths()
        if paths is None:
            return
        input_dir, output_dir = paths
        merge_enabled = bool(self.merge_var.get())

        self._clear_log()
        self._reset_progress()
        self._set_running(True)
        self._append_log("🔄 正在扫描输入文件夹，请稍候……")
        if merge_enabled:
            self._append_log("🧩 已勾选【合并为总表】，处理完成后将自动合并。")
        self._start_worker(input_dir, output_dir, merge_enabled)

    def _validate_paths(self) -> tuple[Path, Path] | None:
        """校验输入/输出路径；不合法时弹窗并返回 None。"""
        input_text = self.input_path_var.get().strip()
        if not input_text:
            messagebox.showwarning("提示", "请先选择输入文件夹！")
            return None
        input_dir = Path(input_text)
        if not input_dir.exists() or not input_dir.is_dir():
            messagebox.showerror("错误", f"输入文件夹不存在：\n{input_dir}")
            return None

        output_text = self.output_path_var.get().strip()
        if not output_text:
            messagebox.showwarning("提示", "请先选择输出文件夹！")
            return None
        output_dir = Path(output_text)

        try:
            if input_dir.resolve() == output_dir.resolve():
                messagebox.showerror("错误", "输出文件夹不能和输入文件夹相同！")
                return None
        except OSError as exc:
            logger.warning("路径比较失败，跳过同目录检查: %s", exc)

        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            messagebox.showerror("错误", f"无法创建输出文件夹：\n{exc}")
            return None
        return input_dir, output_dir

    def _start_worker(self, input_dir: Path, output_dir: Path, merge_enabled: bool) -> None:
        """启动后台线程执行批处理。"""
        self.worker_thread = threading.Thread(
            target=self._run_batch,
            args=(input_dir, output_dir, merge_enabled),
            daemon=True,
        )
        self.worker_thread.start()

    def _run_batch(self, input_dir: Path, output_dir: Path, merge_enabled: bool) -> None:
        """后台线程入口：调用处理器，结束时投递完成消息。"""
        processor = BatchProcessor(
            input_dir=input_dir,
            output_dir=output_dir,
            merge_enabled=merge_enabled,
            on_log=self._enqueue_log,
            on_progress=self._enqueue_progress,
        )
        result = processor.run()
        self.log_queue.put((QUEUE_DONE_TAG, result.success_count, result.fail_count))

    # -----------------------------------------------------------------------
    # 线程通信（后台线程只碰队列，不碰控件）
    # -----------------------------------------------------------------------

    def _enqueue_log(self, message: str) -> None:
        """后台线程向队列投递日志。"""
        self.log_queue.put(message)

    def _enqueue_progress(self, current: int, total: int) -> None:
        """后台线程向队列投递进度。"""
        self.log_queue.put((QUEUE_PROGRESS_TAG, current, total))

    def _poll_queue(self) -> None:
        """主线程定时消费队列并刷新界面。"""
        try:
            while True:
                self._handle_message(self.log_queue.get_nowait())
        except queue.Empty:
            pass
        self.root.after(POLL_INTERVAL_MS, self._poll_queue)

    def _handle_message(self, item: object) -> None:
        """分发队列消息。"""
        if isinstance(item, tuple) and item:
            if item[0] == QUEUE_DONE_TAG:
                self._on_finished(int(item[1]), int(item[2]))
            elif item[0] == QUEUE_PROGRESS_TAG:
                self._update_progress(int(item[1]), int(item[2]))
        else:
            self._append_log(str(item))

    # -----------------------------------------------------------------------
    # 界面状态
    # -----------------------------------------------------------------------

    def _on_finished(self, success_count: int, fail_count: int) -> None:
        """处理结束的收尾。"""
        self._append_log(LOG_SEPARATOR)
        self._append_log(f"🎯 处理结束：成功 {success_count} 个，失败 {fail_count} 个。")
        if fail_count == 0:
            self._append_log("🎉 恭喜，所有 Excel 文件都已成功处理！")
        else:
            self._append_log("⚠️ 有部分文件处理失败，请向上翻看失败原因。")
        self._set_running(False)

    def _update_progress(self, current: int, total: int) -> None:
        """刷新进度条与文字。"""
        if total <= 0:
            self.progress_bar.set(0.0)
            self.progress_label.configure(text="就绪：0 / 0 个文件")
            return
        fraction = current / total
        self.progress_bar.set(fraction)
        self.progress_label.configure(text=f"{int(fraction * 100)}%（{current} / {total} 个文件）")

    def _reset_progress(self) -> None:
        """进度条复位。"""
        self.progress_bar.set(0.0)
        self.progress_label.configure(text="就绪：0 / 0 个文件")

    def _set_running(self, running: bool) -> None:
        """切换运行/空闲状态。"""
        self.running = running
        if running:
            self.start_btn.configure(state="disabled", text=RUNNING_TEXT)
            self.choose_input_btn.configure(state="disabled")
            self.choose_output_btn.configure(state="disabled")
            self.merge_checkbox.configure(state="disabled")
        else:
            self.start_btn.configure(state="normal", text=START_TEXT)
            self.choose_input_btn.configure(state="normal")
            self.choose_output_btn.configure(state="normal")
            self.merge_checkbox.configure(state="normal")

    # -----------------------------------------------------------------------
    # 日志工具
    # -----------------------------------------------------------------------

    def _append_log(self, message: str) -> None:
        """追加一行日志并滚动到底部。"""
        self.log_text.configure(state="normal")
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _clear_log(self) -> None:
        """清空日志。"""
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    # -----------------------------------------------------------------------
    # 关闭
    # -----------------------------------------------------------------------

    def on_close(self) -> None:
        """关闭窗口；处理中先确认。"""
        if self.running:
            result = messagebox.askokcancel(
                "确认退出",
                "处理仍在进行中，现在关闭窗口会中断任务。\n确定要退出吗？",
            )
            if not result:
                return
        self.root.destroy()
