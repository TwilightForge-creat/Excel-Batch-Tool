# -*- coding: utf-8 -*-
"""Excel 批量处理的纯逻辑层（不依赖 tkinter，便于单元测试）。"""

import logging
import traceback
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable

import pandas as pd

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# 常量（避免魔法值散落）
# ---------------------------------------------------------------------------

SUPPORTED_EXTS: set[str] = {".xlsx", ".xlsm", ".xls"}
DEFAULT_OUTPUT_SUFFIX = "_处理结果"
MERGED_FILE_NAME = "合并总表.xlsx"
RUN_LOG_NAME = "run_log.txt"
LOG_SEPARATOR = "=" * 60
DASH_SEPARATOR = "-" * 60


# ---------------------------------------------------------------------------
# 自定义异常
# ---------------------------------------------------------------------------

class ExcelBatchError(Exception):
    """Excel 批量处理相关的自定义异常基类。"""


class SheetProcessingError(ExcelBatchError):
    """单个文件/工作表处理失败。"""


# ---------------------------------------------------------------------------
# 数据结构
# ---------------------------------------------------------------------------

@dataclass
class MergeFrame:
    """待合并的一张表：来源文件 + 工作表名 + 数据。"""

    source_file: str
    sheet_name: str
    data: pd.DataFrame


@dataclass
class RunResult:
    """一次批量运行的汇总结果。"""

    total_files: int
    success_count: int
    fail_count: int
    failed_files: list[str] = field(default_factory=list)
    merge_message: str = ""


# ---------------------------------------------------------------------------
# 纯函数
# ---------------------------------------------------------------------------

def is_inside_folder(file_path: Path, folder: Path) -> bool:
    """判断 file_path 是否位于 folder 内部。"""
    try:
        file_path.resolve().relative_to(folder.resolve())
        return True
    except ValueError:
        return False


def collect_excel_files(input_dir: Path, output_dir: Path) -> list[Path]:
    """递归收集输入目录下需要处理的 Excel 文件。"""
    files: list[Path] = []
    for path in input_dir.rglob("*"):
        if not path.is_file():
            continue
        if path.name.startswith("~$"):
            continue
        if path.suffix.lower() not in SUPPORTED_EXTS:
            continue
        if is_inside_folder(path, output_dir):
            continue
        files.append(path)
    return files


def process_single_excel(src_path: Path, dst_path: Path) -> dict[str, pd.DataFrame]:
    """清洗单个 Excel：删除完全空行并重置索引，然后写出 .xlsx。"""
    engine = "xlrd" if src_path.suffix.lower() == ".xls" else "openpyxl"

    processed: dict[str, pd.DataFrame] = {}
    xls = pd.ExcelFile(src_path, engine=engine)
    try:
        for sheet_name in xls.sheet_names:
            df = xls.parse(sheet_name=sheet_name)
            processed[sheet_name] = df.dropna(how="all").reset_index(drop=True)
    finally:
        xls.close()

    dst_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(dst_path, engine="openpyxl") as writer:
        for sheet_name, df in processed.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)
    return processed


def merge_to_master(frames: list[MergeFrame], output_dir: Path) -> Path:
    """把多张表合并成一张总表，并返回总表路径。"""
    parts: list[pd.DataFrame] = []
    for frame in frames:
        tmp = frame.data.copy()
        tmp.insert(0, "来源文件", frame.source_file)
        tmp.insert(1, "工作表", frame.sheet_name)
        parts.append(tmp)

    merged = pd.concat(parts, ignore_index=True, sort=False)
    output_dir.mkdir(parents=True, exist_ok=True)
    dst_path = output_dir / MERGED_FILE_NAME
    merged.to_excel(dst_path, index=False, engine="openpyxl")
    return dst_path


def write_run_log(output_dir: Path, result: RunResult) -> Path:
    """把运行结果写入 run_log.txt（UTF-8），并返回日志路径。"""
    lines: list[str] = [
        LOG_SEPARATOR,
        "Excel 批量处理小工具 V3.0 运行日志",
        f"运行时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"输出文件夹：{output_dir}",
        f"扫描到文件数：{result.total_files}",
        f"处理成功：{result.success_count}",
        f"处理失败：{result.fail_count}",
    ]
    if result.merge_message:
        lines.append(f"合并总表：{result.merge_message}")
    lines.append("")
    lines.append("失败文件列表：")
    if result.failed_files:
        lines.extend(f"  - {name}" for name in result.failed_files)
    else:
        lines.append("  （无）")
    lines.append(LOG_SEPARATOR)

    output_dir.mkdir(parents=True, exist_ok=True)
    log_path = output_dir / RUN_LOG_NAME
    log_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return log_path


# ---------------------------------------------------------------------------
# 批处理编排
# ---------------------------------------------------------------------------

class BatchProcessor:
    """扫描 → 逐文件处理 → 可选合并 → 写日志，通过回调与界面解耦。"""

    def __init__(
        self,
        input_dir: Path,
        output_dir: Path,
        merge_enabled: bool,
        on_log: Callable[[str], None],
        on_progress: Callable[[int, int], None],
    ) -> None:
        self._input_dir = input_dir
        self._output_dir = output_dir
        self._merge_enabled = merge_enabled
        self._on_log = on_log
        self._on_progress = on_progress

    def run(self) -> RunResult:
        """执行一次完整批处理，返回汇总结果。"""
        self._output_dir.mkdir(parents=True, exist_ok=True)
        result = RunResult(total_files=0, success_count=0, fail_count=0)
        merged_frames: list[MergeFrame] = []

        try:
            files = collect_excel_files(self._input_dir, self._output_dir)
            result.total_files = len(files)
            self._on_log(f"📚 共找到 {result.total_files} 个符合条件的 Excel 文件。")
            self._on_log(LOG_SEPARATOR)

            if not files:
                self._on_log("⚠️ 没有找到任何 .xlsx / .xls 文件，请检查输入文件夹。")
                return result

            self._on_progress(0, result.total_files)
            for index, src_path in enumerate(files, start=1):
                relative = src_path.relative_to(self._input_dir)
                self._on_log(f"⏳ 正在处理：{relative}")
                if self._process_one(src_path, relative, merged_frames):
                    result.success_count += 1
                    self._on_log(f"✅ 处理成功：{relative}")
                else:
                    result.fail_count += 1
                    result.failed_files.append(str(relative))
                self._on_log(DASH_SEPARATOR)
                self._on_progress(index, result.total_files)

            if self._merge_enabled:
                result.merge_message = self._merge_phase(merged_frames)
        except Exception as exc:  # 全局兜底：必须记录日志
            logger.exception("批处理过程中出现未预期错误")
            self._on_log(f"❌ 程序运行过程中出现意外错误：{exc}")
        finally:
            self._write_log_to_disk(result)

        return result

    def _process_one(
        self,
        src_path: Path,
        relative: Path,
        merged_frames: list[MergeFrame],
    ) -> bool:
        """处理单个文件；失败时隔离并记录，返回是否成功。"""
        dst_path = self._output_dir / relative.with_suffix(".xlsx")
        try:
            processed = process_single_excel(src_path, dst_path)
            if self._merge_enabled:
                for sheet_name, df in processed.items():
                    if df.empty:
                        continue
                    merged_frames.append(MergeFrame(str(relative), sheet_name, df))
            return True
        except Exception as exc:  # 单文件隔离：宽捕获但必须记录日志
            logger.exception("处理文件失败: %s", relative)
            self._on_log(f"❌ 处理失败：{relative}")
            self._on_log(f"   错误原因：{exc}")
            self._on_log(f"   详细信息：\n{traceback.format_exc()}")
            return False

    def _merge_phase(self, merged_frames: list[MergeFrame]) -> str:
        """合并阶段；失败时隔离并返回结论文本。"""
        if not merged_frames:
            message = "无可合并数据（所有工作表均为空或全部处理失败）"
            self._on_log(f"⚠️ {message}")
            return message

        self._on_log("🧩 正在合并为总表，请稍候……")
        try:
            path = merge_to_master(merged_frames, self._output_dir)
            message = f"已生成 {path.name}，共合并 {len(merged_frames)} 个工作表"
            self._on_log(f"✅ 合并成功：{message}")
            return message
        except Exception as exc:  # 合并隔离：宽捕获但必须记录日志
            logger.exception("合并总表失败")
            message = f"生成失败：{exc}"
            self._on_log(f"❌ 合并总表生成失败：{exc}")
            return message

    def _write_log_to_disk(self, result: RunResult) -> None:
        """把 run_log.txt 写入输出目录（失败也不影响主流程）。"""
        try:
            log_path = write_run_log(self._output_dir, result)
            self._on_log(f"📝 运行日志已保存：{log_path}")
        except OSError as exc:
            logger.exception("写入运行日志失败")
            self._on_log(f"⚠️ 写入运行日志失败：{exc}")
