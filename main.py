# -*- coding: utf-8 -*-
"""
Excel 批量处理小工具 V2.0（图形界面版）
===========================================

【安装依赖】
请在终端 / PowerShell 中执行：
    pip install pandas openpyxl xlrd

【运行方式】
    python excel_batch_tool_v2.py

【功能说明】
1. 界面极简：选择输入文件夹、选择输出文件夹、一键开始处理。
2. 支持 .xlsx / .xls 格式（也可以额外处理 .xlsm）。
3. 使用 pandas 读取 Excel，自动删除每个工作表中的完全空行并重置索引。
4. 处理结果保存到输出文件夹，绝不覆盖原文件。
5. 使用 threading 开启后台线程处理，主界面不会卡死。
6. 使用 try...except 保护每个文件，单个文件损坏不会导致整个程序崩溃。
"""

import queue
import threading
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from pathlib import Path

import pandas as pd
import openpyxl          # 处理 .xlsx 文件需要的引擎
import xlrd              # 处理 .xls 文件需要的引擎


# =========================================================
# 【可修改区域 1】支持处理的 Excel 扩展名
# 默认支持 .xlsx、.xlsm、.xls
# =========================================================
SUPPORTED_EXTS = {".xlsx", ".xlsm", ".xls"}


# =========================================================
# 【可修改区域 2】默认输出文件夹名称后缀
# 当用户选择了输入文件夹，但没有手动选择输出文件夹时，
# 程序会自动生成一个输出文件夹。
# 例子：输入文件夹为 "E:\工资表"，自动输出文件夹为 "E:\工资表_处理结果"
# =========================================================
DEFAULT_OUTPUT_SUFFIX = "_处理结果"


def is_inside_folder(file_path: Path, folder: Path) -> bool:
    """
    判断某个文件是否位于指定文件夹内部。

    这个函数的作用是：
    当用户把输出文件夹设置在输入文件夹内部时，
    程序遍历输入文件夹时应该跳过已经处理过的输出文件，
    否则会陷入“处理结果又被再次处理”的尴尬局面。

    参数:
        file_path: 待判断的文件路径
        folder:    文件夹路径

    返回:
        True  -> file_path 位于 folder 内部
        False -> file_path 不在 folder 内部
    """
    try:
        # relative_to 会在 file_path 不属于 folder 时抛出 ValueError
        file_path.resolve().relative_to(folder.resolve())
        return True
    except ValueError:
        return False


class ExcelBatchApp:
    """
    Excel 批量处理图形界面主类。

    本类负责：
    1. 创建 tkinter 窗口和控件；
    2. 响应用户的按钮点击事件；
    3. 启动后台线程执行耗时操作；
    4. 使用队列接收后台线程日志并刷新到界面。
    """

    def __init__(self, root: tk.Tk):
        """
        初始化主窗口。

        参数:
            root: tkinter 的根窗口对象
        """
        self.root = root
        self.root.title("Excel 批量处理小工具 V2.0")
        self.root.geometry("720x560")

        # -------------------------------------------------
        # 用于保存用户选择的路径，tk.StringVar 可以和文本框绑定，
        # 文本框内容变化时，这个变量也会同步变化。
        # -------------------------------------------------
        self.input_path_var = tk.StringVar()
        self.output_path_var = tk.StringVar()

        # -------------------------------------------------
        # threading 相关变量
        # self.worker_thread: 后台工作线程对象
        # self.running:       当前是否正在处理中
        # self.log_queue:     线程安全队列，用于后台线程向界面传递日志
        # -------------------------------------------------
        self.worker_thread = None
        self.running = False
        self.log_queue = queue.Queue()

        # 创建界面上的所有控件
        self._create_widgets()

        # 启动定时器，每隔 100 毫秒检查一次队列中是否有新日志
        self.root.after(100, self._poll_log_queue)

        # 用户点击窗口右上角关闭按钮时，调用 on_close 方法
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    # =================================================================
    # 一、界面搭建部分
    # =================================================================

    def _create_widgets(self) -> None:
        """
        创建界面上的所有控件。

        界面结构：
        ┌────────────────────────────────────────────┐
        │ 第 1 步：选择文件夹                         │
        │  [输入文件夹文本框] [选择输入文件夹按钮]      │
        │  [输出文件夹文本框] [选择输出文件夹按钮]      │
        ├────────────────────────────────────────────┤
        │ 第 2 步：开始处理                           │
        │          [ 开始一键处理（大按钮）]          │
        ├────────────────────────────────────────────┤
        │ 处理日志                                    │
        │  ┌──────────────────────────────────────┐  │
        │  │ 滚动日志区域                         │  │
        │  └──────────────────────────────────────┘  │
        └────────────────────────────────────────────┘
        """

        # -------------------------------------------------------------
        # 第 1 步：选择文件夹区域
        # LabelFrame 是一个带标题的容器框
        # -------------------------------------------------------------
        folder_frame = tk.LabelFrame(self.root, text="第 1 步：选择文件夹", padx=10, pady=10)
        folder_frame.pack(fill="x", padx=15, pady=(15, 5))

        # ---------- 输入文件夹行 ----------
        tk.Label(folder_frame, text="输入文件夹：", width=14, anchor="e").grid(
            row=0, column=0, sticky="e", pady=5
        )

        # 显示输入文件夹路径的文本框
        input_entry = tk.Entry(folder_frame, textvariable=self.input_path_var, width=55)
        input_entry.grid(row=0, column=1, padx=5, pady=5, sticky="we")

        # 【选择输入文件夹】按钮，点击后弹出系统自带的文件夹选择框
        self.choose_input_btn = tk.Button(
            folder_frame, text="📂 选择输入文件夹", command=self.choose_input_folder
        )
        self.choose_input_btn.grid(row=0, column=2, padx=5, pady=5)

        # ---------- 输出文件夹行 ----------
        tk.Label(folder_frame, text="输出文件夹：", width=14, anchor="e").grid(
            row=1, column=0, sticky="e", pady=5
        )

        # 显示输出文件夹路径的文本框
        output_entry = tk.Entry(folder_frame, textvariable=self.output_path_var, width=55)
        output_entry.grid(row=1, column=1, padx=5, pady=5, sticky="we")

        # 【选择输出文件夹】按钮
        self.choose_output_btn = tk.Button(
            folder_frame, text="📁 选择输出文件夹", command=self.choose_output_folder
        )
        self.choose_output_btn.grid(row=1, column=2, padx=5, pady=5)

        # 让输入/输出文本框所在列可以随窗口缩放
        folder_frame.columnconfigure(1, weight=1)

        # -------------------------------------------------------------
        # 第 2 步：开始处理区域
        # -------------------------------------------------------------
        action_frame = tk.LabelFrame(self.root, text="第 2 步：开始处理", padx=10, pady=10)
        action_frame.pack(fill="x", padx=15, pady=5)

        # 大按钮：开始一键处理
        self.start_btn = tk.Button(
            action_frame,
            text="🚀 开始一键处理",
            font=("微软雅黑", 14, "bold"),
            bg="#4CAF50",
            fg="white",
            height=2,
            command=self.start_processing,
        )
        self.start_btn.pack(fill="x", padx=60, pady=5)

        # -------------------------------------------------------------
        # 日志显示区域
        # -------------------------------------------------------------
        log_frame = tk.LabelFrame(self.root, text="处理日志", padx=10, pady=10)
        log_frame.pack(fill="both", expand=True, padx=15, pady=(5, 15))

        # scrolledtext.ScrolledText 是自带滚动条的文本控件
        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=14,
            font=("Consolas", 9),
            state="disabled",  # 设置为只读，防止用户误改日志
        )
        self.log_text.pack(fill="both", expand=True)

    # =================================================================
    # 二、按钮功能部分
    # =================================================================

    def choose_input_folder(self) -> None:
        """
        【选择输入文件夹】按钮的回调函数。

        功能：
        1. 弹出系统自带的文件夹选择对话框；
        2. 如果用户选择了文件夹，就把路径写入文本框；
        3. 如果输出文件夹还没填，就自动生成一个默认输出路径。
        """
        selected = filedialog.askdirectory(title="请选择输入文件夹（Excel 所在位置）")

        if selected:  # 用户可能点了取消，selected 会是空字符串
            self.input_path_var.set(selected)
            self._append_log(f"✅ 输入文件夹已选择：{selected}")

            # 傻瓜式自动填充：如果输出文件夹还没填，就自动生成默认输出路径
            input_path = Path(selected)
            if not self.output_path_var.get().strip():
                auto_output = input_path.parent / (input_path.name + DEFAULT_OUTPUT_SUFFIX)
                self.output_path_var.set(str(auto_output))
                self._append_log(f"💡 已自动生成输出文件夹：{auto_output}")
                self._append_log("   如果你不想用这个输出位置，请点击【选择输出文件夹】修改。")

    def choose_output_folder(self) -> None:
        """
        【选择输出文件夹】按钮的回调函数。
        """
        selected = filedialog.askdirectory(title="请选择输出文件夹（处理后文件保存位置）")

        if selected:
            self.output_path_var.set(selected)
            self._append_log(f"✅ 输出文件夹已选择：{selected}")

    def start_processing(self) -> None:
        """
        【开始一键处理】按钮的回调函数。

        重要：本函数只做两件事：
        1. 校验用户选择的路径是否合法；
        2. 启动后台线程去执行真正的处理任务。

        绝对不能在主线程里执行耗时的 pandas 操作，
        否则界面会卡死，用户会以为程序崩了。
        """
        # 如果已经在处理中，不能再启动第二个线程
        if self.running:
            return

        # 校验输入文件夹
        input_text = self.input_path_var.get().strip()
        if not input_text:
            messagebox.showwarning("提示", "请先选择输入文件夹！")
            return

        input_dir = Path(input_text)
        if not input_dir.exists() or not input_dir.is_dir():
            messagebox.showerror("错误", f"输入文件夹不存在：\n{input_dir}")
            return

        # 校验输出文件夹
        output_text = self.output_path_var.get().strip()
        if not output_text:
            messagebox.showwarning("提示", "请先选择输出文件夹！")
            return

        output_dir = Path(output_text)

        # 输出文件夹不能和输入文件夹相同，否则会把原文件覆盖或全部跳过
        try:
            if input_dir.resolve() == output_dir.resolve():
                messagebox.showerror("错误", "输出文件夹不能和输入文件夹相同！")
                return
        except OSError:
            pass

        # 创建输出文件夹（如果不存在）
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except Exception as exc:
            messagebox.showerror("错误", f"无法创建输出文件夹：\n{exc}")
            return

        # 清空日志区域，准备记录本次处理的日志
        self._clear_log()

        # 进入“运行中”状态：开始按钮变灰，禁止重复点击
        self._set_running(True)
        self._append_log("🔄 正在扫描输入文件夹，请稍候……")

        # ---------------------------------------------------------
        # threading 核心部分：
        # 创建后台线程，target 指向真正干活的函数 _worker。
        # daemon=True 表示主程序退出时，这个后台线程也会自动结束。
        # 注意：传参要用 args=(入参1, 入参2)，即使只有一个参数也要加逗号。
        # ---------------------------------------------------------
        self.worker_thread = threading.Thread(
            target=self._worker,
            args=(input_dir, output_dir),
            daemon=True,
        )
        self.worker_thread.start()

    # =================================================================
    # 三、后台处理部分（运行在子线程中）
    # =================================================================

    def _worker(self, input_dir: Path, output_dir: Path) -> None:
        """
        真正的 Excel 批量处理函数。

        ⚠️ 这个函数运行在后台线程中，绝对不能直接操作 tkinter 控件！
        所有需要显示到界面的内容，都通过队列 self.log_queue 传递。

        参数:
            input_dir:  输入文件夹路径
            output_dir: 输出文件夹路径
        """
        success_count = 0
        fail_count = 0

        try:
            # 递归查找输入文件夹下所有支持格式的 Excel 文件
            all_files = []
            for path in input_dir.rglob("*"):
                # 只处理文件，忽略文件夹
                if not path.is_file():
                    continue

                # 跳过 Office 临时锁定文件（文件名以 ~$ 开头）
                if path.name.startswith("~$"):
                    continue

                # 检查扩展名是否在支持列表中
                if path.suffix.lower() not in SUPPORTED_EXTS:
                    continue

                # 跳过位于输出文件夹内部的文件，防止重复处理
                if is_inside_folder(path, output_dir):
                    continue

                all_files.append(path)

            # 通过队列把消息传回界面
            self.log_queue.put(f"📚 共找到 {len(all_files)} 个符合条件的 Excel 文件。")
            self.log_queue.put("=" * 60)

            if not all_files:
                self.log_queue.put("⚠️ 没有找到任何 .xlsx / .xls 文件，请检查输入文件夹。")
                return

            # 逐个处理每个 Excel 文件
            for src_path in all_files:
                # 构造输出文件路径，保持和输入文件夹相同的相对目录结构
                relative_path = src_path.relative_to(input_dir)
                # 统一输出为 .xlsx 格式，这样 .xls 文件也能被安全地转换成 .xlsx
                dst_path = output_dir / relative_path.with_suffix(".xlsx")

                self.log_queue.put(f"⏳ 正在处理：{relative_path}")

                try:
                    self._process_single_excel(src_path, dst_path)
                    success_count += 1
                    self.log_queue.put(f"✅ 处理成功：{relative_path}")
                except Exception as exc:
                    fail_count += 1
                    # traceback.format_exc() 会返回完整的错误堆栈信息，方便排查问题
                    error_detail = traceback.format_exc()
                    self.log_queue.put(f"❌ 处理失败：{relative_path}")
                    self.log_queue.put(f"   错误原因：{exc}")
                    self.log_queue.put(f"   详细信息：\n{error_detail}")
                finally:
                    self.log_queue.put("-" * 60)

        except Exception as exc:
            # 整体出错的兜底保护
            self.log_queue.put(f"❌ 程序运行过程中出现意外错误：{exc}")
            self.log_queue.put(traceback.format_exc())

        finally:
            # 处理结束后，把最终结果放进队列，通知界面恢复按钮状态
            self.log_queue.put(("__DONE__", success_count, fail_count))

    def _process_single_excel(self, src_path: Path, dst_path: Path) -> None:
        """
        处理单个 Excel 文件。

        参数:
            src_path: 原始 Excel 文件路径
            dst_path: 处理后的输出文件路径
        """
        ext = src_path.suffix.lower()

        # 根据扩展名选择合适的 pandas 读取引擎
        if ext == ".xls":
            # 旧版 .xls 格式使用 xlrd 引擎
            engine = "xlrd"
        else:
            # .xlsx 和 .xlsm 使用 openpyxl 引擎
            engine = "openpyxl"

        # 使用 pandas.ExcelFile 打开工作簿
        xls = pd.ExcelFile(src_path, engine=engine)

        try:
            sheet_names = xls.sheet_names
            processed_sheets = {}

            for sheet_name in sheet_names:
                # 读取当前工作表
                df = xls.parse(sheet_name=sheet_name)

                # -------------------------------------------------
                # 【可修改区域 3】Excel 核心处理逻辑
                # 这里默认只做基础清洗，你可以按自己的需求修改。
                # -------------------------------------------------

                # 基础处理 1：删除完全空白的行
                # dropna(how="all") 表示只有当一行所有单元格都为空时才删除
                df = df.dropna(how="all")

                # 基础处理 2：重置索引，让行号重新变成 0,1,2,3...
                df = df.reset_index(drop=True)

                # -------------------------------------------------
                # 以下是一些常用处理示例，需要时取消注释即可：
                # -------------------------------------------------
                # 示例 1：只保留指定列
                # keep_columns = ["姓名", "部门", "工资"]
                # df = df[[c for c in keep_columns if c in df.columns]]

                # 示例 2：删除“姓名”列为空的行
                # if "姓名" in df.columns:
                #     df = df.dropna(subset=["姓名"])

                # 示例 3：新增计算列（总价 = 单价 * 数量）
                # if "单价" in df.columns and "数量" in df.columns:
                #     df["总价"] = df["单价"] * df["数量"]

                # 示例 4：按某列排序
                # if "日期" in df.columns:
                #     df = df.sort_values(by="日期")

                # 示例 5：删除重复行
                # df = df.drop_duplicates()

                # -------------------------------------------------
                # 【可修改区域 3】结束
                # -------------------------------------------------

                processed_sheets[sheet_name] = df
        finally:
            # 无论是否发生异常，都要关闭 ExcelFile 释放资源
            xls.close()

        # 确保输出文件所在目录存在
        dst_path.parent.mkdir(parents=True, exist_ok=True)

        # 将所有处理后的工作表写入新的 Excel 文件
        # 统一使用 openpyxl 引擎写出 .xlsx 文件
        with pd.ExcelWriter(dst_path, engine="openpyxl") as writer:
            for sheet_name, df in processed_sheets.items():
                # index=False 表示不把 pandas 的行索引写入 Excel
                df.to_excel(writer, sheet_name=sheet_name, index=False)

    # =================================================================
    # 四、线程通信与界面更新部分（核心中的核心）
    # =================================================================

    def _poll_log_queue(self) -> None:
        """
        定时从队列中取出后台线程传来的日志信息，并显示到界面上。

        这是 tkinter + threading 配合的关键：
        - 后台线程只负责往队列里塞消息；
        - 主线程通过 after() 定时器定期把消息取出来显示。

        这样既能让界面实时刷新日志，又不会出现“跨线程操作 tkinter 控件”
        导致的崩溃问题。
        """
        try:
            # 循环取出当前队列里所有消息，直到队列为空
            while True:
                item = self.log_queue.get_nowait()

                # 判断是否为结束标记：("__DONE__", 成功数, 失败数)
                if isinstance(item, tuple) and item[0] == "__DONE__":
                    success_count = item[1]
                    fail_count = item[2]
                    self._on_finished(success_count, fail_count)
                else:
                    # 普通日志，直接追加到日志区域
                    self._append_log(item)

        except queue.Empty:
            # 队列为空是正常情况，不用处理
            pass

        # 重启定时器：100 毫秒后再检查一次队列
        self.root.after(100, self._poll_log_queue)

    def _on_finished(self, success_count: int, fail_count: int) -> None:
        """
        后台线程处理完成后的收尾工作。

        参数:
            success_count: 成功处理的文件数量
            fail_count:    处理失败的文件数量
        """
        self._append_log("=" * 60)
        self._append_log(f"🎯 处理结束：成功 {success_count} 个，失败 {fail_count} 个。")

        if fail_count == 0:
            self._append_log("🎉 恭喜，所有 Excel 文件都已成功处理！")
        else:
            self._append_log("⚠️ 有部分文件处理失败，请向上翻看失败原因。")

        # 恢复“开始”按钮为可点击状态
        self._set_running(False)

    def _set_running(self, running: bool) -> None:
        """
        切换界面的“运行中 / 空闲”状态。

        运行中：
          - 开始按钮变灰，文字变成“处理中，请稍候...”
          - 两个文件夹选择按钮也暂时禁用，防止处理中修改路径。

        空闲时：
          - 所有按钮恢复可点击。

        参数:
            running: True 表示进入运行状态，False 表示恢复空闲
        """
        self.running = running

        if running:
            # state="disabled" 让按钮变灰且无法点击
            self.start_btn.config(state="disabled", text="⏳ 处理中，请稍候……")
            self.choose_input_btn.config(state="disabled")
            self.choose_output_btn.config(state="disabled")
        else:
            # state="normal" 恢复按钮可点击
            self.start_btn.config(state="normal", text="🚀 开始一键处理")
            self.choose_input_btn.config(state="normal")
            self.choose_output_btn.config(state="normal")

    # =================================================================
    # 五、日志工具函数
    # =================================================================

    def _append_log(self, message: str) -> None:
        """
        向日志区域追加一行文字。

        参数:
            message: 要显示的日志内容
        """
        # 先把 Text 控件设为可编辑状态
        self.log_text.config(state="normal")
        # 在末尾插入日志，并自动换行
        self.log_text.insert(tk.END, message + "\n")
        # 自动滚动到日志底部，让用户始终看到最新内容
        self.log_text.see(tk.END)
        # 重新设为只读状态，防止用户不小心修改日志
        self.log_text.config(state="disabled")

    def _clear_log(self) -> None:
        """清空日志区域。"""
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", tk.END)
        self.log_text.config(state="disabled")

    # =================================================================
    # 六、窗口关闭处理
    # =================================================================

    def on_close(self) -> None:
        """
        当用户点击窗口右上角关闭按钮时调用。

        如果正在处理中，弹窗提醒用户，防止误关导致处理中断。
        """
        if self.running:
            result = messagebox.askokcancel(
                "确认退出",
                "处理仍在进行中，现在关闭窗口会中断任务。\n确定要退出吗？",
            )
            if not result:
                # 用户点了“取消”，不关闭窗口
                return

        # 用户确认退出，销毁窗口
        self.root.destroy()


# =================================================================
# 程序入口
# =================================================================

def main() -> None:
    """
    程序主入口：创建 tkinter 根窗口并启动界面。
    """
    root = tk.Tk()
    app = ExcelBatchApp(root)
    # mainloop() 是 tkinter 的事件循环，让窗口一直显示并响应用户操作
    root.mainloop()


if __name__ == "__main__":
    main()