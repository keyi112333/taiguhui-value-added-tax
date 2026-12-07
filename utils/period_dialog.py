"""运行前参数弹窗：输入会计期间并选择运行模式；留空或超时按当月、完整运行。"""
import re
from datetime import date

from log.loggingConfig import logger


DEFAULT_TIMEOUT_SECONDS = 60
RUN_MODE_FULL = "完整运行"
RUN_MODE_GENERATE_ONLY = "只生成运行表"
RUN_MODE_JOURNAL_ONLY = "只分录录入"
RUN_MODES = (RUN_MODE_FULL, RUN_MODE_GENERATE_ONLY, RUN_MODE_JOURNAL_ONLY)


def default_period():
    """默认会计期间：当月，格式 YYYY-MM。"""
    return date.today().strftime("%Y-%m")


def _valid_period(text):
    match = re.fullmatch(r"(\d{4})[-/年]?(\d{1,2})月?", text)
    if not match:
        return False
    return 1 <= int(match.group(2)) <= 12


def ask_run_params(timeout=DEFAULT_TIMEOUT_SECONDS):
    """弹出运行参数窗口，返回 {"period": "YYYY-MM", "mode": 运行模式}。"""
    try:
        return _show_dialog(timeout)
    except Exception as exc:
        logger.warning(f"无法显示运行参数弹窗，按当月、完整运行继续：{exc}")
        return {"period": default_period(), "mode": RUN_MODE_FULL}


def _show_dialog(timeout):
    import tkinter as tk

    root = tk.Tk()
    root.title("运行参数")
    root.resizable(False, False)
    root.attributes("-topmost", True)
    result = {"period": default_period(), "mode": RUN_MODE_FULL, "closed": False}
    remaining = {"value": max(1, int(timeout))}
    timer = {"id": None}

    frame = tk.Frame(root, padx=20, pady=16)
    frame.pack(fill="both", expand=True)
    tk.Label(frame, text="会计期间（默认当月，如 2026-10 或 202610）：").pack(anchor="w")
    entry = tk.Entry(frame, width=30)
    entry.insert(0, default_period())
    entry.pack(fill="x", pady=(8, 4))

    mode = tk.StringVar(value=RUN_MODE_FULL)
    mode_frame = tk.LabelFrame(frame, text="运行模式", padx=10, pady=6)
    mode_frame.pack(fill="x", pady=(10, 4))
    for value in RUN_MODES:
        tk.Radiobutton(mode_frame, text=value, value=value, variable=mode).pack(anchor="w")

    tk.Label(
        frame,
        text=(
            "只生成运行表：仅生成计税表，不录入分录；\n"
            "只分录录入：读取共享盘对应期间的历史运行表，仅录入分录。"
        ),
        fg="#666666",
        justify="left",
    ).pack(anchor="w")
    countdown = tk.Label(frame, text="", fg="#cc0000")
    countdown.pack(anchor="e", pady=(6, 0))
    error_label = tk.Label(frame, text="", fg="#cc0000")
    error_label.pack(anchor="w")

    def close(period, mode_value):
        if result["closed"]:
            return
        result["closed"] = True
        result["period"] = period
        result["mode"] = mode_value
        if timer["id"] is not None:
            root.after_cancel(timer["id"])
            timer["id"] = None
        root.destroy()

    def tick():
        if result["closed"]:
            return
        remaining["value"] -= 1
        if remaining["value"] <= 0:
            close(default_period(), RUN_MODE_FULL)
            return
        countdown.config(text=f"{remaining['value']} 秒无操作将按当月、完整运行自动关闭")
        timer["id"] = root.after(1000, tick)

    def reset(event=None):
        if result["closed"]:
            return
        remaining["value"] = max(1, int(timeout))
        countdown.config(text=f"{remaining['value']} 秒无操作将按当月、完整运行自动关闭")
        if timer["id"] is not None:
            root.after_cancel(timer["id"])
        timer["id"] = root.after(1000, tick)

    def confirm(event=None):
        text = entry.get().strip()
        if text and not _valid_period(text):
            error_label.config(text="格式不正确，请输入 YYYY-MM 或 YYYYMM，例如 2026-10")
            reset()
            return
        close(text or default_period(), mode.get())

    buttons = tk.Frame(frame)
    buttons.pack(pady=(10, 0))
    tk.Button(buttons, text="确定", width=10, command=confirm).pack()

    root.bind("<KeyPress>", reset)
    root.bind("<ButtonPress>", reset)
    root.bind("<Return>", confirm)
    root.bind("<Escape>", lambda event: close(default_period(), RUN_MODE_FULL))
    root.protocol("WM_DELETE_WINDOW", lambda: close(default_period(), RUN_MODE_FULL))

    root.update_idletasks()
    width, height = root.winfo_width(), root.winfo_height()
    x = (root.winfo_screenwidth() - width) // 2
    y = (root.winfo_screenheight() - height) // 2
    root.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    reset()
    entry.focus_set()
    root.mainloop()
    return {"period": result["period"], "mode": result["mode"]}
