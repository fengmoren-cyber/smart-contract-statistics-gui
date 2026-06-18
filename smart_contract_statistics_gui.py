from __future__ import annotations

import queue
import threading
from datetime import datetime
from pathlib import Path
from tkinter import DISABLED, NORMAL, END, filedialog, messagebox, ttk
import tkinter as tk

import pandas as pd
from dateutil.relativedelta import relativedelta
from openpyxl.styles import Alignment


APP_TITLE = "智能合同周统计"
REQUIRED_COLUMNS = ["名称", "申请时间", "归属人", "签署状态"]
STATUSES_TO_CHECK = ["审批中", "签署中", "待归档"]


def load_data(file_path: Path) -> pd.DataFrame:
    suffix = file_path.suffix.lower()

    if suffix == ".csv":
        return pd.read_csv(file_path)
    if suffix == ".xlsx":
        return pd.read_excel(file_path, engine="openpyxl")
    if suffix == ".xls":
        return pd.read_excel(file_path)

    raise ValueError(f"不支持的文件格式: {file_path.name}")


def get_summary_df(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    total_count = len(df)

    if total_count > 0:
        person_counts = df["归属人"].value_counts()
        summary_df = person_counts.reset_index()
        summary_df.columns = ["归属人", "数量"]
        total_row = pd.DataFrame([{"归属人": "--- 总计 ---", "数量": total_count}])
        summary_df = pd.concat([summary_df, total_row], ignore_index=True)
    else:
        summary_df = pd.DataFrame([{"归属人": "--- 总计 ---", "数量": 0}])

    return summary_df, total_count


def set_formatting(worksheet) -> None:
    center_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")

    worksheet.column_dimensions["A"].width = 4.8
    worksheet.column_dimensions["B"].width = 10.5
    worksheet.column_dimensions["C"].width = 10
    worksheet.column_dimensions["D"].width = 10
    worksheet.column_dimensions["E"].width = 10
    worksheet.column_dimensions["F"].width = 6

    for row in worksheet.iter_rows(min_row=1):
        if len(row) > 0:
            row[0].alignment = left_align

        for index in range(1, 6):
            if len(row) > index:
                row[index].alignment = center_align


def append_summary_log(lines: list[str], summary_df: pd.DataFrame, total_count: int, title: str) -> None:
    lines.append("")
    lines.append(f"{title} (摘要)")
    lines.append("--------------------")
    lines.append(f">> 总计数量: {total_count}")

    if total_count > 0:
        lines.append(">> 按归属人统计:")
        for _, row in summary_df.iloc[:-1].iterrows():
            lines.append(f"  - {row['归属人']}: {row['数量']} 条")
    else:
        lines.append(">> (无明细数据)")


def process_data(input_file: Path, output_dir: Path) -> tuple[Path, str]:
    df = load_data(input_file)

    missing_cols = [column for column in REQUIRED_COLUMNS if column not in df.columns]
    if missing_cols:
        raise ValueError(f"文件中缺少以下必需列: {', '.join(missing_cols)}")

    df_filtered = df[REQUIRED_COLUMNS].copy()
    df_filtered["申请时间"] = pd.to_datetime(df_filtered["申请时间"], errors="coerce")

    today = datetime.now()
    three_months_ago = today - relativedelta(months=3)
    output_file = output_dir / f"智能合同周统计-{today.strftime('%Y-%m-%d')}.xlsx"

    log_lines = [
        "=" * 50,
        f"报告生成时间: {today.strftime('%Y-%m-%d %H:%M:%S')}",
        f"统计三个月前的基准日期: {three_months_ago.strftime('%Y-%m-%d')}",
        "=" * 50,
        f"输入文件: {input_file}",
        f"输出文件: {output_file}",
    ]

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        for status in STATUSES_TO_CHECK:
            log_lines.append("")
            log_lines.append(f"#################### 状态: 【{status}】 ####################")

            status_df = df_filtered[df_filtered["签署状态"] == status].copy()
            valid_date_status_df = status_df.dropna(subset=["申请时间"])
            overdue_df = valid_date_status_df[valid_date_status_df["申请时间"] < three_months_ago].copy()

            summary_all_df, total_all_count = get_summary_df(status_df)
            append_summary_log(log_lines, summary_all_df, total_all_count, f"1. 【{status}】的全部明细")

            sheet_name_all = f"{status}-全部"[:31]
            if not status_df.empty:
                status_df["申请时间"] = status_df["申请时间"].dt.date
            status_df.to_excel(writer, sheet_name=sheet_name_all, index=False)
            summary_all_df.to_excel(writer, sheet_name=sheet_name_all, index=False, startcol=len(status_df.columns))
            set_formatting(writer.sheets[sheet_name_all])

            summary_overdue_df, total_overdue_count = get_summary_df(overdue_df)
            append_summary_log(log_lines, summary_overdue_df, total_overdue_count, f"2. 【{status}】中申请时间超过3个月的明细")

            sheet_name_overdue = f"{status}-超3个月"[:31]
            if not overdue_df.empty:
                overdue_df["申请时间"] = overdue_df["申请时间"].dt.date
            overdue_df.to_excel(writer, sheet_name=sheet_name_overdue, index=False)
            summary_overdue_df.to_excel(
                writer,
                sheet_name=sheet_name_overdue,
                index=False,
                startcol=len(overdue_df.columns),
            )
            set_formatting(writer.sheets[sheet_name_overdue])

    log_lines.append("")
    log_lines.append("=" * 50)
    log_lines.append("报告处理完成。")
    log_lines.append(f"详细表格和摘要均已保存到: {output_file}")
    log_lines.append("=" * 50)

    return output_file, "\n".join(log_lines)


class SmartContractStatisticsApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("760x560")
        self.minsize(680, 500)

        self.input_path = tk.StringVar()
        self.output_dir = tk.StringVar(value=str(Path.home() / "Desktop"))
        self.status_text = tk.StringVar(value="请选择合同台账文件")
        self.event_queue: queue.Queue[tuple[str, object]] = queue.Queue()

        self._build_ui()
        self.after(100, self._poll_queue)

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        header = ttk.Frame(self, padding=(18, 16, 18, 8))
        header.grid(row=0, column=0, sticky="ew")
        header.columnconfigure(1, weight=1)

        ttk.Label(header, text=APP_TITLE, font=("", 20, "bold")).grid(row=0, column=0, columnspan=3, sticky="w")

        ttk.Label(header, text="合同台账").grid(row=1, column=0, sticky="w", pady=(16, 4))
        ttk.Entry(header, textvariable=self.input_path).grid(row=1, column=1, sticky="ew", padx=(10, 8), pady=(16, 4))
        ttk.Button(header, text="选择文件", command=self._choose_input).grid(row=1, column=2, pady=(16, 4))

        ttk.Label(header, text="输出目录").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(header, textvariable=self.output_dir).grid(row=2, column=1, sticky="ew", padx=(10, 8), pady=4)
        ttk.Button(header, text="选择目录", command=self._choose_output_dir).grid(row=2, column=2, pady=4)

        action_bar = ttk.Frame(header)
        action_bar.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(12, 0))
        action_bar.columnconfigure(1, weight=1)

        self.run_button = ttk.Button(action_bar, text="生成统计报表", command=self._start_processing)
        self.run_button.grid(row=0, column=0, sticky="w")
        ttk.Label(action_bar, textvariable=self.status_text).grid(row=0, column=1, sticky="w", padx=(12, 0))

        body = ttk.Frame(self, padding=(18, 8, 18, 18))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.log_box = tk.Text(body, wrap="word", height=18)
        self.log_box.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(body, orient="vertical", command=self.log_box.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.log_box.configure(yscrollcommand=scrollbar.set)

    def _choose_input(self) -> None:
        file_name = filedialog.askopenfilename(
            title="选择合同台账文件",
            filetypes=[
                ("Excel 或 CSV", "*.xlsx *.xls *.csv"),
                ("Excel", "*.xlsx *.xls"),
                ("CSV", "*.csv"),
                ("所有文件", "*.*"),
            ],
        )
        if file_name:
            self.input_path.set(file_name)
            self.status_text.set("已选择合同台账文件")

    def _choose_output_dir(self) -> None:
        directory = filedialog.askdirectory(title="选择输出目录")
        if directory:
            self.output_dir.set(directory)

    def _start_processing(self) -> None:
        input_file = Path(self.input_path.get()).expanduser()
        output_dir = Path(self.output_dir.get()).expanduser()

        if not input_file.exists():
            messagebox.showerror(APP_TITLE, "请选择存在的合同台账文件。")
            return

        if not output_dir.exists() or not output_dir.is_dir():
            messagebox.showerror(APP_TITLE, "请选择存在的输出目录。")
            return

        self.run_button.configure(state=DISABLED)
        self.status_text.set("正在生成报表...")
        self._set_log("")

        worker = threading.Thread(target=self._run_worker, args=(input_file, output_dir), daemon=True)
        worker.start()

    def _run_worker(self, input_file: Path, output_dir: Path) -> None:
        try:
            output_file, log_text = process_data(input_file, output_dir)
            self.event_queue.put(("success", (output_file, log_text)))
        except Exception as exc:
            self.event_queue.put(("error", str(exc)))

    def _poll_queue(self) -> None:
        try:
            event, payload = self.event_queue.get_nowait()
        except queue.Empty:
            self.after(100, self._poll_queue)
            return

        self.run_button.configure(state=NORMAL)

        if event == "success":
            output_file, log_text = payload
            self._set_log(log_text)
            self.status_text.set("报表生成完成")
            messagebox.showinfo(APP_TITLE, f"报表已生成:\n{output_file}")
        else:
            self.status_text.set("处理失败")
            self._set_log(str(payload))
            messagebox.showerror(APP_TITLE, str(payload))

        self.after(100, self._poll_queue)

    def _set_log(self, text: str) -> None:
        self.log_box.configure(state=NORMAL)
        self.log_box.delete("1.0", END)
        self.log_box.insert("1.0", text)
        self.log_box.configure(state=NORMAL)


if __name__ == "__main__":
    app = SmartContractStatisticsApp()
    app.mainloop()
