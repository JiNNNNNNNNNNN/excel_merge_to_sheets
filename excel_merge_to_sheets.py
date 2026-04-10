import re
import sys
import traceback
from copy import copy
from datetime import datetime
from pathlib import Path
from typing import Callable, List, Optional

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from openpyxl import Workbook, load_workbook
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "缺少依赖 openpyxl。\n"
        "请先执行: pip install openpyxl\n"
        "如果要打包 exe，再执行: pip install pyinstaller"
    ) from exc


EXCEL_SUFFIXES = {".xlsx", ".xlsm", ".xltx", ".xltm"}
INVALID_SHEET_CHARS = r'[\\/*?:\[\]]'


class ProgressDialog:
    def __init__(self, total: int) -> None:
        self.total = max(total, 1)
        self.root = tk.Tk()
        self.root.title("Excel 合并中")
        self.root.attributes("-topmost", True)
        self.root.resizable(False, False)

        self.status_var = tk.StringVar(value="准备中...")
        self.detail_var = tk.StringVar(value="")

        container = ttk.Frame(self.root, padding=14)
        container.grid(row=0, column=0, sticky="nsew")

        ttk.Label(container, textvariable=self.status_var, width=48).grid(
            row=0, column=0, sticky="w"
        )
        self.progress = ttk.Progressbar(
            container, orient="horizontal", mode="determinate", length=360, maximum=self.total
        )
        self.progress.grid(row=1, column=0, pady=(10, 8), sticky="ew")
        ttk.Label(container, textvariable=self.detail_var, width=48).grid(
            row=2, column=0, sticky="w"
        )

        self.root.update_idletasks()

    def update(self, index: int, total: int, filename: str, status: str) -> None:
        self.progress["maximum"] = max(total, 1)
        self.progress["value"] = index
        self.status_var.set(f"进度：{index}/{total}")
        self.detail_var.set(f"{status}：{filename}")
        self.root.update_idletasks()
        self.root.update()

    def close(self) -> None:
        try:
            self.root.destroy()
        except tk.TclError:
            pass


def clean_sheet_name(name: str, used_names: set) -> str:
    cleaned = re.sub(INVALID_SHEET_CHARS, "_", name).strip().strip("'")
    cleaned = cleaned or "Sheet"
    cleaned = cleaned[:31]

    if cleaned not in used_names:
        used_names.add(cleaned)
        return cleaned

    index = 2
    while True:
        suffix = f"_{index}"
        candidate = f"{cleaned[:31 - len(suffix)]}{suffix}"
        if candidate not in used_names:
            used_names.add(candidate)
            return candidate
        index += 1


def list_excel_files(folder: Path, output_path: Path) -> List[Path]:
    return [
        path
        for path in sorted(folder.iterdir())
        if path.is_file()
        and path.suffix.lower() in EXCEL_SUFFIXES
        and path.resolve() != output_path.resolve()
    ]


def copy_cell(source_cell, target_cell) -> None:
    target_cell.value = source_cell.value

    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.fill = copy(source_cell.fill)
        target_cell.border = copy(source_cell.border)
        target_cell.alignment = copy(source_cell.alignment)
        target_cell.number_format = source_cell.number_format
        target_cell.protection = copy(source_cell.protection)

    if source_cell.hyperlink:
        target_cell._hyperlink = copy(source_cell.hyperlink)

    if source_cell.comment:
        target_cell.comment = copy(source_cell.comment)


def copy_sheet_content(source_ws, target_ws) -> None:
    for row in source_ws.iter_rows():
        for cell in row:
            copy_cell(cell, target_ws[cell.coordinate])

    for merged_range in source_ws.merged_cells.ranges:
        target_ws.merge_cells(str(merged_range))

    for column_letter, dim in source_ws.column_dimensions.items():
        target_dim = target_ws.column_dimensions[column_letter]
        target_dim.width = dim.width
        target_dim.hidden = dim.hidden
        target_dim.bestFit = dim.bestFit
        target_dim.outlineLevel = dim.outlineLevel
        if getattr(dim, "collapsed", None) is not None:
            target_dim.collapsed = dim.collapsed

    for row_idx, dim in source_ws.row_dimensions.items():
        target_dim = target_ws.row_dimensions[row_idx]
        target_dim.height = dim.height
        target_dim.hidden = dim.hidden
        target_dim.outlineLevel = dim.outlineLevel
        if getattr(dim, "collapsed", None) is not None:
            target_dim.collapsed = dim.collapsed

    if source_ws.sheet_format:
        target_ws.sheet_format.defaultColWidth = source_ws.sheet_format.defaultColWidth
        target_ws.sheet_format.defaultRowHeight = source_ws.sheet_format.defaultRowHeight

    target_ws.freeze_panes = source_ws.freeze_panes
    if source_ws.auto_filter and source_ws.auto_filter.ref:
        target_ws.auto_filter.ref = source_ws.auto_filter.ref

    try:
        source_sheet_view = source_ws.views.sheetView[0]
        target_sheet_view = target_ws.views.sheetView[0]
        target_sheet_view.zoomScale = source_sheet_view.zoomScale
        target_sheet_view.zoomScaleNormal = source_sheet_view.zoomScaleNormal
        target_sheet_view.showGridLines = source_sheet_view.showGridLines
        target_sheet_view.showRowColHeaders = source_sheet_view.showRowColHeaders
    except (AttributeError, IndexError, TypeError):
        pass


def write_log(
    log_path: Path,
    source_folder: Path,
    output_path: Path,
    total_files: int,
    success_files: List[dict],
    failed_files: List[dict],
) -> None:
    lines = [
        "Excel 合并日志",
        f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"源文件夹: {source_folder}",
        f"输出文件: {output_path}",
        f"总文件数: {total_files}",
        f"成功数量: {len(success_files)}",
        f"失败数量: {len(failed_files)}",
        "",
        "成功文件清单:",
    ]

    if success_files:
        for item in success_files:
            lines.append(f"- {item['file_name']} -> {item['sheet_name']}")
    else:
        lines.append("- 无")

    lines.extend(["", "失败文件清单:"])
    if failed_files:
        for item in failed_files:
            lines.append(f"- {item['file_name']}")
            lines.append(f"  错误: {item['error']}")
            if item.get("traceback"):
                lines.append("  详细堆栈:")
                for stack_line in item["traceback"].rstrip().splitlines():
                    lines.append(f"    {stack_line}")
    else:
        lines.append("- 无")

    log_path.write_text("\n".join(lines), encoding="utf-8")


def merge_excels(
    folder: Path,
    output_path: Path,
    progress_callback: Optional[Callable[[int, int, str, str], None]] = None,
) -> dict:
    excel_files = list_excel_files(folder, output_path)
    if not excel_files:
        raise FileNotFoundError("所选文件夹里没有可处理的 .xlsx/.xlsm/.xltx/.xltm 文件。")

    result_wb = Workbook()
    default_sheet = result_wb.active
    result_wb.remove(default_sheet)

    used_names = set()
    success_files = []
    failed_files = []
    total = len(excel_files)
    log_path = output_path.with_name(f"{output_path.stem}_log.txt")

    for index, excel_file in enumerate(excel_files, start=1):
        if progress_callback:
            progress_callback(index - 1, total, excel_file.name, "正在处理")

        try:
            workbook = load_workbook(excel_file, data_only=False)
            try:
                if not workbook.worksheets:
                    raise ValueError("文件中没有可用工作表")

                source_ws = workbook.worksheets[0]
                target_name = clean_sheet_name(excel_file.stem, used_names)
                target_ws = result_wb.create_sheet(title=target_name)
                copy_sheet_content(source_ws, target_ws)
                success_files.append(
                    {"file_name": excel_file.name, "sheet_name": target_name}
                )
                if progress_callback:
                    progress_callback(index, total, excel_file.name, "已完成")
            finally:
                workbook.close()
        except Exception as exc:
            failed_files.append(
                {
                    "file_name": excel_file.name,
                    "error": f"{type(exc).__name__}: {exc}",
                    "traceback": traceback.format_exc(),
                }
            )
            if progress_callback:
                progress_callback(index, total, excel_file.name, "已跳过")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    write_log(log_path, folder, output_path, total, success_files, failed_files)

    if not success_files:
        result_wb.close()
        return {
            "total": total,
            "success_files": success_files,
            "failed_files": failed_files,
            "log_path": log_path,
            "output_created": False,
        }

    result_wb.save(output_path)
    result_wb.close()

    return {
        "total": total,
        "success_files": success_files,
        "failed_files": failed_files,
        "log_path": log_path,
        "output_created": True,
    }


def choose_folder() -> Path:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    selected = filedialog.askdirectory(title="选择存放 Excel 文件的文件夹")
    root.destroy()
    if not selected:
        raise SystemExit(0)
    return Path(selected)


def choose_output(default_output: Path) -> Path:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    selected = filedialog.asksaveasfilename(
        title="保存合并后的 Excel",
        defaultextension=".xlsx",
        initialfile=default_output.name,
        filetypes=[("Excel 文件", "*.xlsx")],
    )
    root.destroy()
    if not selected:
        raise SystemExit(0)
    return Path(selected)


def show_info(title: str, message: str) -> None:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    messagebox.showinfo(title, message)
    root.destroy()


def show_error(title: str, message: str) -> None:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    messagebox.showerror(title, message)
    root.destroy()


def main() -> int:
    progress = None
    try:
        source_folder = choose_folder()
        default_output = source_folder / "合并结果.xlsx"
        output_path = choose_output(default_output)

        excel_files = list_excel_files(source_folder, output_path)
        progress = ProgressDialog(len(excel_files))
        result = merge_excels(source_folder, output_path, progress.update)

        failed_count = len(result["failed_files"])
        success_count = len(result["success_files"])
        if result["output_created"]:
            message = (
                f"总文件数：{result['total']}\n"
                f"成功数量：{success_count}\n"
                f"失败数量：{failed_count}\n"
                f"输出文件：{output_path}\n"
                f"日志文件：{result['log_path']}"
            )
        else:
            message = (
                f"总文件数：{result['total']}\n"
                f"成功数量：{success_count}\n"
                f"失败数量：{failed_count}\n"
                f"没有生成合并结果文件，请先查看日志定位失败原因。\n"
                f"日志文件：{result['log_path']}"
            )
        if failed_count:
            failed_names = "\n".join(item["file_name"] for item in result["failed_files"][:10])
            message += f"\n\n失败文件示例：\n{failed_names}"
            if failed_count > 10:
                message += "\n..."

        show_info("合并完成", message)
        return 0
    except SystemExit as exc:
        return int(exc.code or 0)
    except Exception as exc:  # pragma: no cover
        error_text = "".join(traceback.format_exception_only(type(exc), exc)).strip()
        show_error("合并失败", error_text)
        return 1
    finally:
        if progress is not None:
            progress.close()


if __name__ == "__main__":
    sys.exit(main())
