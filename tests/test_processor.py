# -*- coding: utf-8 -*-
"""
processor.py 的 pytest 测试用例（TDD 红阶段：先写测试，确认后再实现）。

覆盖范围（按确认范围：只测纯处理器，不含 GUI）：
- is_inside_folder
- collect_excel_files
- process_single_excel
- merge_to_master
- write_run_log
- BatchProcessor.run（进度回调、失败隔离、合并开关、run_log 落盘）

说明：
- 当前 processor.py 尚未实现，运行 pytest 预期为 ImportError/收集失败（红）。
- .xls 用例依赖 xlrd/xlwt 造数据，成本高，此处不覆盖；实现后由 .xlsx 用例保证主逻辑。
"""

from pathlib import Path

import pandas as pd

from processor import (
    BatchProcessor,
    MergeFrame,
    RunResult,
    collect_excel_files,
    is_inside_folder,
    merge_to_master,
    process_single_excel,
    write_run_log,
)


# ---------------------------------------------------------------------------
# 测试辅助
# ---------------------------------------------------------------------------

def write_xlsx(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    """把多个 DataFrame 写成 .xlsx，方便构造测试数据。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)


def make_processor(
    input_dir: Path,
    output_dir: Path,
    merge_enabled: bool = False,
    logs: list[str] | None = None,
    progress: list[tuple[int, int]] | None = None,
) -> BatchProcessor:
    """构造 BatchProcessor，并把日志/进度回调收集到列表。"""
    logs = logs if logs is not None else []
    progress = progress if progress is not None else []
    return BatchProcessor(
        input_dir=input_dir,
        output_dir=output_dir,
        merge_enabled=merge_enabled,
        on_log=logs.append,
        on_progress=lambda current, total: progress.append((current, total)),
    )


# ---------------------------------------------------------------------------
# is_inside_folder
# ---------------------------------------------------------------------------

def test_is_inside_folder_inside(tmp_path: Path) -> None:
    folder = tmp_path / "out"
    folder.mkdir()
    file = folder / "a.xlsx"
    file.write_text("x", encoding="utf-8")
    assert is_inside_folder(file, folder) is True


def test_is_inside_folder_outside(tmp_path: Path) -> None:
    folder = tmp_path / "out"
    folder.mkdir()
    other = tmp_path / "other.xlsx"
    other.write_text("x", encoding="utf-8")
    assert is_inside_folder(other, folder) is False


def test_is_inside_folder_equal_path(tmp_path: Path) -> None:
    folder = tmp_path / "same"
    folder.mkdir()
    assert is_inside_folder(folder, folder) is True


# ---------------------------------------------------------------------------
# collect_excel_files
# ---------------------------------------------------------------------------

def test_collect_excel_files_skips_temp_and_unsupported(tmp_path: Path) -> None:
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    output_dir = tmp_path / "out"
    output_dir.mkdir()
    (input_dir / "ok.xlsx").write_text("x", encoding="utf-8")
    (input_dir / "note.txt").write_text("x", encoding="utf-8")
    (input_dir / "~$lock.xlsx").write_text("x", encoding="utf-8")

    names = {path.name for path in collect_excel_files(input_dir, output_dir)}
    assert names == {"ok.xlsx"}


def test_collect_excel_files_skips_output_inside_input(tmp_path: Path) -> None:
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    output_dir = input_dir / "out"
    output_dir.mkdir()
    (input_dir / "a.xlsx").write_text("x", encoding="utf-8")
    (output_dir / "b.xlsx").write_text("x", encoding="utf-8")

    names = {path.name for path in collect_excel_files(input_dir, output_dir)}
    assert names == {"a.xlsx"}


def test_collect_excel_files_empty_dir(tmp_path: Path) -> None:
    input_dir = tmp_path / "empty"
    input_dir.mkdir()
    output_dir = tmp_path / "out"
    output_dir.mkdir()
    assert collect_excel_files(input_dir, output_dir) == []


# ---------------------------------------------------------------------------
# process_single_excel
# ---------------------------------------------------------------------------

def test_process_single_excel_drops_blank_rows(tmp_path: Path) -> None:
    src = tmp_path / "a.xlsx"
    dst = tmp_path / "out" / "a.xlsx"
    df = pd.DataFrame({"姓名": ["张三", None, "李四"], "工资": [100, None, 200]})
    write_xlsx(src, {"Sheet1": df})

    result = process_single_excel(src, dst)
    out_df = result["Sheet1"]

    assert len(out_df) == 2
    assert list(out_df.index) == [0, 1]
    assert dst.exists()


def test_process_single_excel_keeps_multiple_sheets(tmp_path: Path) -> None:
    src = tmp_path / "multi.xlsx"
    dst = tmp_path / "out" / "multi.xlsx"
    write_xlsx(src, {"S1": pd.DataFrame({"a": [1, 2]}), "S2": pd.DataFrame({"b": [3]})})

    result = process_single_excel(src, dst)
    assert set(result.keys()) == {"S1", "S2"}


def test_process_single_excel_resets_index(tmp_path: Path) -> None:
    src = tmp_path / "idx.xlsx"
    dst = tmp_path / "out" / "idx.xlsx"
    write_xlsx(src, {"Sheet1": pd.DataFrame({"v": [10, None, 30]})})

    result = process_single_excel(src, dst)
    assert list(result["Sheet1"].index) == [0, 1]


# ---------------------------------------------------------------------------
# merge_to_master
# ---------------------------------------------------------------------------

def test_merge_to_master_adds_source_columns(tmp_path: Path) -> None:
    frames = [MergeFrame("a.xlsx", "S1", pd.DataFrame({"v": [1, 2]}))]
    out = merge_to_master(frames, tmp_path)

    assert out.exists()
    merged = pd.read_excel(out, engine="openpyxl")
    assert list(merged.columns)[:2] == ["来源文件", "工作表"]
    assert merged["来源文件"].tolist() == ["a.xlsx", "a.xlsx"]
    assert merged["工作表"].tolist() == ["S1", "S1"]


def test_merge_to_master_union_columns_fills_nan(tmp_path: Path) -> None:
    frames = [
        MergeFrame("a.xlsx", "S1", pd.DataFrame({"v": [1]})),
        MergeFrame("b.xlsx", "S2", pd.DataFrame({"w": [2]})),
    ]
    out = merge_to_master(frames, tmp_path)
    merged = pd.read_excel(out, engine="openpyxl")

    assert set(merged.columns) == {"来源文件", "工作表", "v", "w"}
    assert len(merged) == 2
    assert pd.isna(merged.loc[1, "v"])
    assert pd.isna(merged.loc[0, "w"])


# ---------------------------------------------------------------------------
# write_run_log
# ---------------------------------------------------------------------------

def test_write_run_log_records_counts_and_failures(tmp_path: Path) -> None:
    result = RunResult(
        total_files=3,
        success_count=2,
        fail_count=1,
        failed_files=["bad.xlsx"],
        merge_message="",
    )
    path = write_run_log(tmp_path, result)
    text = path.read_text(encoding="utf-8")

    assert path.name == "run_log.txt"
    assert "3" in text
    assert "2" in text
    assert "bad.xlsx" in text


def test_write_run_log_no_failures(tmp_path: Path) -> None:
    result = RunResult(total_files=1, success_count=1, fail_count=0, failed_files=[])
    text = write_run_log(tmp_path, result).read_text(encoding="utf-8")
    assert "（无）" in text


# ---------------------------------------------------------------------------
# BatchProcessor
# ---------------------------------------------------------------------------

def test_batch_processor_no_files(tmp_path: Path) -> None:
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    output_dir = tmp_path / "out"

    result = make_processor(input_dir, output_dir).run()

    assert result.total_files == 0
    assert result.success_count == 0
    assert result.fail_count == 0


def test_batch_processor_processes_and_isolates_failure(tmp_path: Path) -> None:
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    output_dir = tmp_path / "out"
    output_dir.mkdir()
    write_xlsx(input_dir / "good.xlsx", {"S1": pd.DataFrame({"v": [1, None, 3]})})
    (input_dir / "bad.xlsx").write_text("not an excel", encoding="utf-8")

    result = make_processor(input_dir, output_dir).run()

    assert result.total_files == 2
    assert result.success_count == 1
    assert result.fail_count == 1
    assert result.failed_files
    assert "bad.xlsx" in result.failed_files[0]
    assert (output_dir / "good.xlsx").exists()


def test_batch_processor_reports_progress(tmp_path: Path) -> None:
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    output_dir = tmp_path / "out"
    output_dir.mkdir()
    write_xlsx(input_dir / "a.xlsx", {"S1": pd.DataFrame({"v": [1]})})

    progress: list[tuple[int, int]] = []
    make_processor(input_dir, output_dir, progress=progress).run()

    assert progress[0] == (0, 1)
    assert progress[-1] == (1, 1)


def test_batch_processor_writes_run_log(tmp_path: Path) -> None:
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    output_dir = tmp_path / "out"
    output_dir.mkdir()
    write_xlsx(input_dir / "a.xlsx", {"S1": pd.DataFrame({"v": [1]})})

    make_processor(input_dir, output_dir).run()
    assert (output_dir / "run_log.txt").exists()


def test_batch_processor_merge_enabled(tmp_path: Path) -> None:
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    output_dir = tmp_path / "out"
    output_dir.mkdir()
    write_xlsx(input_dir / "a.xlsx", {"S1": pd.DataFrame({"v": [1]})})
    write_xlsx(input_dir / "b.xlsx", {"S2": pd.DataFrame({"v": [2]})})

    result = make_processor(input_dir, output_dir, merge_enabled=True).run()

    assert result.success_count == 2
    merged_path = output_dir / "合并总表.xlsx"
    assert merged_path.exists()
    merged = pd.read_excel(merged_path, engine="openpyxl")
    assert len(merged) == 2
