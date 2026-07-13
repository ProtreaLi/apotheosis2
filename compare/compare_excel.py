"""
Excel 列比较工具 - 图形化版
比较 Sheet 中 A 列和 B 列内容，直接修改原文件并填充背景色：
- 两列共有 → 浅绿色
- A 列独有 → 浅红色
- B 列独有 → 浅黄色
"""

import gc
import os
import sys
import tkinter as tk
from datetime import datetime
from tkinter import ttk, filedialog, messagebox

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ── 调试日志 ────────────────────────────────────────────
LOG_FILE = "/tmp/excel_compare.log"
def _log(msg):
    try:
        with open(LOG_FILE, "a") as f:
            f.write(f"{datetime.now().strftime('%H:%M:%S.%f')[:-3]}  {msg}\n")
    except Exception:
        pass

# ── 颜色定义 ────────────────────────────────────────────
FILL_BOTH   = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
FILL_A_ONLY = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
FILL_B_ONLY = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")

# ── UI 色彩体系 ──────────────────────────────────────────
BG        = "#EEF2F7"    # 全局背景
CARD_BG   = "#FFFFFF"    # 卡片背景
ACCENT    = "#4F6EF7"    # 主色调
ACCENT_HV = "#3D56D4"    # 主色调悬停
SUCCESS   = "#22C55E"    # 成功绿
SUCCESS_HV = "#16A34A"
TEXT_1    = "#1E293B"    # 主文字
TEXT_2    = "#64748B"    # 次要文字
TEXT_3    = "#94A3B8"    # 辅助文字
BORDER    = "#E2E8F0"    # 边框
HINT_BG   = "#F8FAFC"    # 输入框背景
DISABLED  = "#CBD5E1"
OVERLAY   = "#F1F5F9"    # 选中行背景
SWATCH_BOTH   = "#A7F3D0"  # 色块-共有
SWATCH_A_ONLY = "#FECACA"  # 色块-A独有
SWATCH_B_ONLY = "#FDE68A"  # 色块-B独有


# ── 辅助组件 ────────────────────────────────────────────
class Card(tk.Frame):
    """白色卡片容器，可容纳 inner 子控件"""
    def __init__(self, parent, pad_x=24, pad_y=18, **kwargs):
        self.outer_frame = tk.Frame(parent, bg=BG)
        super().__init__(self.outer_frame, bg=CARD_BG,
                         highlightbackground=BORDER,
                         highlightthickness=1,
                         bd=0, relief="flat")
        # 关键：把内部 frame 显示在外层 frame 中
        tk.Frame.pack(self, fill="both", expand=True, padx=1, pady=1)
        self.outer_frame.pack(padx=pad_x, pady=pad_y, fill="x")

    def pack(self, **kw):
        self.outer_frame.pack(**kw)

    def pack_forget(self):
        self.outer_frame.pack_forget()


class HoverButton(tk.Button):
    """带悬停效果的按钮"""
    def __init__(self, parent, bg_color, hover_color, fg_color="white", **kwargs):
        self._orig_bg = bg_color      # 原始背景色（永不改变）
        self._bg = bg_color            # 当前背景色
        self._hover = hover_color
        self._fg = fg_color
        super().__init__(parent,
                         bg=bg_color, fg=fg_color, bd=0,
                         activebackground=hover_color, activeforeground=fg_color,
                         relief="flat", highlightthickness=0,
                         cursor="hand2", **kwargs)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)

    def _on_enter(self, e):
        if self.cget("state") != "disabled":
            self.config(bg=self._hover)

    def _on_leave(self, e):
        if self.cget("state") != "disabled":
            self.config(bg=self._bg)

    def set_disabled(self):
        self._bg = DISABLED  # 只改 current，不动 orig
        self.config(bg=DISABLED, fg="#94A3B8", state="disabled")

    def set_active(self):
        self._bg = self._orig_bg  # 恢复原始颜色
        self.config(bg=self._orig_bg, fg=self._fg, state="normal")


class ColorBadge(tk.Frame):
    """颜色说明小块"""
    def __init__(self, parent, color_hex, label, **kwargs):
        super().__init__(parent, bg=CARD_BG, **kwargs)
        self.swatch = tk.Label(self, text="", bg=color_hex, width=3, height=1,
                               relief="flat", bd=0)
        self.swatch.pack(side="left")
        self.text = tk.Label(self, text=label,
                             font=("SF Pro Text", 10), fg=TEXT_2, bg=CARD_BG)
        self.text.pack(side="left", padx=(6, 0))


# ── 应用主类 ────────────────────────────────────────────
class CompareApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel 列比较工具")
        self.root.geometry("600x520")
        self.root.resizable(False, False)
        self.root.configure(bg=BG)

        _log("=== App 启动 ===")

        self.file_path = tk.StringVar()
        self.sheet_name = tk.StringVar(value="Sheet1")
        self.sheet_names = []

        self._build_ui()
        self._center_window()

    def _build_ui(self):
        # ──── 顶部标题栏 ────
        header = tk.Frame(self.root, bg=BG)
        header.pack(fill="x", padx=30, pady=(30, 0))

        tk.Label(header, text="Excel 列比较工具",
                 font=("SF Pro Display", 22, "bold"), fg=TEXT_1, bg=BG
                 ).pack(anchor="w")

        tk.Label(header, text="比较 A 列与 B 列，自动着色标记差异",
                 font=("SF Pro Text", 11), fg=TEXT_2, bg=BG
                 ).pack(anchor="w", pady=(2, 0))

        # ──── 卡片 1：文件选择 ────
        card1 = Card(self.root, pad_x=24, pad_y=18)
        card1.pack(fill="x", padx=24, pady=(16, 0))

        tk.Label(card1, text="选择文件",
                 font=("SF Pro Text", 12, "bold"), fg=TEXT_1, bg=CARD_BG
                 ).pack(anchor="w")

        # 文件路径 + 按钮行
        file_row = tk.Frame(card1, bg=CARD_BG)
        file_row.pack(fill="x", pady=(10, 0))

        self.file_label = tk.Label(
            file_row, text="未选择文件", anchor="w",
            font=("SF Pro Text", 10), fg=TEXT_3, bg=HINT_BG,
            relief="solid", bd=1, padx=8, pady=4
        )
        self.file_label.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.browse_btn = HoverButton(
            file_row, bg_color="#F1F5F9", hover_color="#E2E8F0",
            fg_color=TEXT_1,
            text="  📂 浏览...  ",
            font=("SF Pro Text", 11, "bold"),
            command=self._pick_file
        )
        self.browse_btn.pack(side="right")

        tk.Label(card1, text="💡 也可以将 Excel 文件拖拽到本窗口",
                 font=("SF Pro Text", 9), fg=TEXT_3, bg=CARD_BG
                 ).pack(anchor="w", pady=(6, 0))

        # ──── 卡片 2：工作表 + 颜色说明 ────
        card2 = Card(self.root, pad_x=24, pad_y=18)
        card2.pack(fill="x", padx=24, pady=(10, 0))

        # 工作表选择
        sheet_row = tk.Frame(card2, bg=CARD_BG)
        sheet_row.pack(fill="x")

        tk.Label(sheet_row, text="工作表",
                 font=("SF Pro Text", 12, "bold"), fg=TEXT_1, bg=CARD_BG
                 ).pack(side="left")

        self.sheet_combo = ttk.Combobox(
            sheet_row, textvariable=self.sheet_name,
            values=[], font=("SF Pro Text", 11), state="readonly", width=16
        )
        self.sheet_combo.pack(side="left", padx=(12, 0))

        # 分隔线
        tk.Frame(card2, height=1, bg=BORDER).pack(fill="x", pady=(14, 12))

        # 颜色图例
        tk.Label(card2, text="颜色说明",
                 font=("SF Pro Text", 11, "bold"), fg=TEXT_1, bg=CARD_BG
                 ).pack(anchor="w")

        legend_row = tk.Frame(card2, bg=CARD_BG)
        legend_row.pack(fill="x", pady=(8, 0))

        for swatch, label in [
            (SWATCH_BOTH,   "两列共有"),
            (SWATCH_A_ONLY, "A 列独有"),
            (SWATCH_B_ONLY, "B 列独有"),
        ]:
            badge = ColorBadge(legend_row, swatch, label)
            badge.pack(side="left", padx=(0, 24))

        # ──── 操作按钮 + 状态 ────
        action_area = tk.Frame(self.root, bg=BG)
        action_area.pack(fill="x", padx=24, pady=(16, 20))

        self.run_btn = HoverButton(
            action_area, bg_color=SUCCESS, hover_color=SUCCESS_HV,
            text="开始比较并着色",
            font=("SF Pro Text", 13, "bold"),
            padx=40, pady=10,
            command=self._run_compare
        )
        self.run_btn.pack()
        self._update_run_button()

        # 状态文字
        self.status_var = tk.StringVar(value="请选择 Excel 文件开始")
        tk.Label(
            action_area, textvariable=self.status_var,
            font=("SF Pro Text", 10), fg=TEXT_2, bg=BG,
            wraplength=540, justify="center"
        ).pack(pady=(10, 0))

        # ──── 事件绑定 ────
        self._setup_dnd()

    def _setup_dnd(self):
        try:
            self.root.drop_target_register("NSFilenamesPboardType")
        except Exception:
            try:
                self.root.drop_target_register("public.file-url")
            except Exception:
                pass
        self.root.dnd_accept = True

    def dnd_accept(self, event):
        return True

    def dnd_enter(self, event): pass
    def dnd_leave(self, event): pass
    def dnd_motion(self, event): pass

    def dnd_drop(self, event):
        try:
            data = event.data
            path = data.strip().replace("{", "").replace("}", "") if isinstance(data, str) else str(data).strip().replace("{", "").replace("}", "")
        except Exception:
            return
        if os.path.isfile(path):
            self.file_path.set(path)
            self.file_label.config(text=os.path.basename(path), fg=TEXT_1)
            self.status_var.set("⏳ 正在识别工作表...")
            self.root.update()
            try:
                wb = load_workbook(path, read_only=True)
                self.sheet_names = wb.sheetnames
                wb.close()
                self.sheet_combo["values"] = self.sheet_names
                if "Sheet1" in self.sheet_names:
                    self.sheet_name.set("Sheet1")
                elif self.sheet_names:
                    self.sheet_name.set(self.sheet_names[0])
                self.status_var.set(f"✅ 文件就绪: {os.path.basename(path)}  ({len(self.sheet_names)} 个工作表)")
                self.run_btn.set_active()
                self.root.update()
            except Exception as e:
                self.status_var.set(f"⚠ 无法读取文件: {e}")
                self.file_label.config(text="读取失败", fg="#DC2626")
                messagebox.showerror("文件错误", f"无法读取 Excel 文件:\n{e}")

    def _center_window(self):
        self.root.update_idletasks()
        w, h = self.root.winfo_width(), self.root.winfo_height()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        self.root.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

    def _pick_file(self):
        _log("_pick_file 开始")
        path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xlsm *.xls"), ("所有文件", "*.*")]
        )
        _log(f"filedialog 返回: {path!r}")
        if not path:
            _log("用户取消选择")
            return

        # macOS PyInstaller 打包版：filedialog 关闭后直接 update() 可能卡死
        # 用 after() 延迟处理，让事件循环先恢复
        self.root.after(50, lambda p=path: self._load_selected_file(p))

    def _load_selected_file(self, path):
        _log(f"_load_selected_file 开始: {path}")
        self.file_path.set(path)
        try:
            self.file_label.config(text=os.path.basename(path), fg=TEXT_1)
        except Exception as e:
            _log(f"label config 异常: {e}")
        self.status_var.set("⏳ 正在识别工作表...")
        self.root.update_idletasks()
        _log(f"开始加载: {path}")

        try:
            wb = load_workbook(path, read_only=True)
            self.sheet_names = wb.sheetnames
            wb.close()
            _log(f"工作表: {self.sheet_names}")
            self.sheet_combo["values"] = self.sheet_names
            if "Sheet1" in self.sheet_names:
                self.sheet_name.set("Sheet1")
            elif self.sheet_names:
                self.sheet_name.set(self.sheet_names[0])
            self.status_var.set(f"✅ 文件就绪: {os.path.basename(path)}  ({len(self.sheet_names)} 个工作表)")
            self.run_btn.set_active()
            self.root.update_idletasks()
            _log("文件就绪 - 按钮已激活")
        except Exception as e:
            _log(f"加载异常: {e}")
            self.status_var.set(f"⚠ 无法读取文件: {e}")
            try:
                self.file_label.config(text="读取失败", fg="#DC2626")
            except Exception as e2:
                _log(f"label config 异常2: {e2}")
            try:
                messagebox.showerror("文件错误", f"无法读取 Excel 文件:\n{e}")
            except Exception as e3:
                _log(f"messagebox 异常: {e3}")

    def _update_run_button(self):
        if self.file_path.get():
            self.run_btn.set_active()
        else:
            self.run_btn.set_disabled()

    def _safe_refresh(self):
        """安全的 UI 刷新，避免 macOS PyInstaller 打包版 update() 崩溃"""
        try:
            if self.root.winfo_exists():
                self.root.update_idletasks()
        except Exception:
            pass

    # ── 核心逻辑 ─────────────────────────────────────────
    def _run_compare(self):
        path = self.file_path.get()
        sheet = self.sheet_name.get()
        _log(f"_run_compare START path={path!r} sheet={sheet!r}")

        if not os.path.exists(path):
            _log(f"文件不存在: {path}")
            messagebox.showerror("错误", "文件不存在")
            return

        self.status_var.set("⏳ 正在读取数据...")
        self.run_btn.set_disabled()
        self.run_btn.config(text="处理中...")
        self._safe_refresh()

        try:
            _log("步骤1: 打开只读工作簿...")
            wb_ro = load_workbook(path, read_only=True)
            if sheet not in wb_ro.sheetnames:
                wb_ro.close()
                messagebox.showerror("错误", f"Sheet '{sheet}' 不存在\n可用: {', '.join(wb_ro.sheetnames)}")
                self.status_var.set("请重新选择 Sheet")
                self.run_btn.set_active()
                self.run_btn.config(text="开始比较并着色")
                return

            ws_ro = wb_ro[sheet]
            a_values, b_values = set(), set()
            a_end, b_end = 0, 0
            a_stop, b_stop = False, False

            for idx, row in enumerate(
                ws_ro.iter_rows(min_col=1, max_col=2, values_only=True), start=1
            ):
                av, bv = row[0], row[1] if len(row) >= 2 else (row[0], None)

                if not a_stop:
                    if av is None:
                        a_stop = True
                    else:
                        a_end = idx
                        a_values.add(str(av).strip())

                if not b_stop:
                    if bv is None:
                        b_stop = True
                    else:
                        b_end = idx
                        b_values.add(str(bv).strip())

                if a_stop and b_stop:
                    break

            wb_ro.close()
            gc.collect()
            _log(f"步骤2: 数据读取完成 A={a_end}行({len(a_values)}条) B={b_end}行({len(b_values)}条)")

            both   = a_values & b_values
            a_only = a_values - b_values
            b_only = b_values - a_values
            _log(f"步骤3: 集合计算 both={len(both)} a_only={len(a_only)} b_only={len(b_only)}")

            self.status_var.set("⏳ 正在着色...")
            self._safe_refresh()

            _log("步骤4: 打开可写工作簿...")
            wb = load_workbook(path)
            ws = wb[sheet]
            max_end = max(a_end, b_end)
            colored = 0
            _log(f"步骤5: 开始着色 max_end={max_end}")

            for row in range(1, max_end + 1):
                if row % 200 == 0:
                    self.status_var.set(f"⏳ 正在着色... {row}/{max_end}")
                    self._safe_refresh()

                if row <= a_end:
                    a_cell = ws.cell(row=row, column=1)
                    a_str = str(a_cell.value).strip() if a_cell.value is not None else None
                    if a_str in both:
                        a_cell.fill = FILL_BOTH
                        colored += 1
                    elif a_str in a_only:
                        a_cell.fill = FILL_A_ONLY
                        colored += 1

                if row <= b_end:
                    b_cell = ws.cell(row=row, column=2)
                    b_str = str(b_cell.value).strip() if b_cell.value is not None else None
                    if b_str in both:
                        b_cell.fill = FILL_BOTH
                        colored += 1
                    elif b_str in b_only:
                        b_cell.fill = FILL_B_ONLY
                        colored += 1

            _log(f"步骤6: 着色完成 colored={colored}, 开始保存...")
            wb.save(path)
            wb.close()
            gc.collect()
            _log("步骤7: 保存成功!")

            msg = (
                f"A 列: {len(a_values)} 条    B 列: {len(b_values)} 条\n\n"
                f"两列共有  {len(both)} 条\n"
                f"A 列独有  {len(a_only)} 条\n"
                f"B 列独有  {len(b_only)} 条\n\n"
                f"共着色 {colored} 个单元格"
            )
            self.status_var.set("✅ 处理完成")
            _log("步骤8: 弹窗结果")
            messagebox.showinfo("处理完成", msg)
            _log("_run_compare 完成")

        except Exception as e:
            import traceback
            _log(f"_run_compare 异常: {e}\n{traceback.format_exc()}")
            messagebox.showerror("错误", str(e))
            self.status_var.set("❌ 处理失败")
        finally:
            self.run_btn.set_active()
            self.run_btn.config(text="开始比较并着色")


def main():
    root = tk.Tk()
    CompareApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
