
"""
Excel 文件合并工具 - V2.4.2 (修复版)
修复内容：
- 修复跳过表头行数无效的问题（变量获取错误）
- 保留空行默认取消勾选
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
import pandas as pd
from datetime import datetime
import threading


# 应用程序配置
APP_TITLE = "☀️ Excel 文件合并工具"
DEFAULT_ICON_PATH = "OIP-C.webp"
VERSION = "2.4.2"


def _write_dataframe_to_excel_fast(df: pd.DataFrame, output_path: str) -> tuple[str, str]:
    """
    将 DataFrame 写入 Excel。优先 xlsxwriter（大表写入通常明显快于 openpyxl）。
    返回 (实际使用的引擎标签, 人类可读说明) 供日志展示。
    """
    ext = os.path.splitext(output_path)[1].lower()
    if ext != ".xlsx":
        df.to_excel(output_path, index=False)
        return "default", "默认引擎（非 .xlsx 输出）"

    try:
        import xlsxwriter  # noqa: F401
    except ImportError:
        df.to_excel(output_path, index=False, engine="openpyxl")
        return "openpyxl", "openpyxl（未安装 xlsxwriter，可 pip install xlsxwriter 提速）"

    # 纯速度优先：不用 constant_memory（该模式偏省内存，可能略慢）
    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")
    return "xlsxwriter", "xlsxwriter（快速写入）"


class ExcelMergeApp:
    """Excel 文件合并应用程序主类"""

    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)

        # 配置网格权重
        self.root.grid_columnconfigure(0, weight=1)

        # 应用图标设置
        self.icon_path = DEFAULT_ICON_PATH
        if os.path.exists(self.icon_path):
            try:
                self.root.iconbitmap(self.icon_path)
            except Exception:
                pass

        # 文件路径存储
        self.initial_file_path = tk.StringVar()
        self.merge_files_list = []  # 待合并的文件列表
        self.target_dir = tk.StringVar()
        self.output_filename = tk.StringVar()

        # ===== 合并设置变量 =====
        # 修复：保留空行默认取消勾选（False）
        self.keep_empty_rows = tk.BooleanVar(value=False)
        # 修复：保留表头行数默认1行
        self.skip_header_rows = tk.IntVar(value=1)

        # 设置初始文件名
        self.output_filename.set("合并结果.xlsx")
        self.merge_in_progress = False
        self._log_buffer = []
        self._log_flush_scheduled = False

        # 构建界面（先构建所有UI元素）
        self.build_ui()
        self._start_log_pump()

        # 配置窗口几何尺寸
        self.root.geometry("720x850")
        self.root.resizable(True, True)

        # 网格权重配置
        for i in range(0, 14):
            self.root.grid_rowconfigure(i, weight=0)
        self.root.grid_rowconfigure(13, weight=1)

        # 初始化日志
        self.log("📋 欢迎使用 Excel 合并工具 V2.4.2\n")
        self.log("="*50)
        self.log("📌 操作步骤:")
        self.log("   1️⃣ 点击【浏览...】选择初始文件（基准表）")
        self.log("   2️⃣ 点击【➕添加待合并文件】选择要合并的文件")
        self.log("   3️⃣ 在【⚙️ 合并设置】中配置保留空行和表头行数")
        self.log("   4️⃣ 设置保存位置和文件名")
        self.log("   5️⃣ 点击【⚡开始合并】执行合并")
        self.log("="*50 + "\n")

    def build_ui(self):
        """构建图形用户界面"""

        # ========== 标题栏区域 ==========
        row = 0
        title_frame = tk.Frame(self.root, bg="#4a90d9")
        title_frame.grid(row=row, column=0, sticky="ew", padx=10, pady=(5, 10))
        title_frame.grid_columnconfigure(0, weight=1)

        tk.Label(title_frame, text=f"📊 Excel 文件合并工具 v{VERSION}", 
                 font=("微软雅黑", 16, "bold"), bg="#4a90d9", fg="white", 
                 padx=20, pady=5).grid(row=0, column=0)
        row += 1

        # ========== 步骤 1: 初始文件选择 ==========
        step1_frame = tk.LabelFrame(self.root, text="🎯 步骤 1: 选择初始文件（基准表）", 
                                    font=("微软雅黑", 11, "bold"), padx=10, pady=5)
        step1_frame.grid(row=row, column=0, sticky="ew", padx=10, pady=5)
        step1_frame.grid_columnconfigure(0, weight=1)

        tk.Label(step1_frame, text="初始 Excel 文件:", font=("微软雅黑", 10)).grid(row=0, column=0, sticky="w")

        entry_frame = tk.Frame(step1_frame)
        entry_frame.grid(row=1, column=0, sticky="ew", pady=5)
        entry_frame.grid_columnconfigure(0, weight=1)

        self.initial_path_entry = tk.Entry(entry_frame, state="readonly", 
                                           font=("微软雅黑", 9))
        self.initial_path_entry.grid(row=0, column=0, sticky="ew", padx=(0, 5))

        tk.Button(entry_frame, text="浏览...", command=self.browse_initial_file, 
                  bg="#007bff", fg="white", relief=tk.FLAT, width=10,
                  font=("微软雅黑", 9)).grid(row=0, column=1)
        row += 1

        # ========== 步骤 2: 待合并文件选择 ==========
        step2_frame = tk.LabelFrame(self.root, text="📂 步骤 2: 选择待合并文件", 
                                    font=("微软雅黑", 11, "bold"), padx=10, pady=5)
        step2_frame.grid(row=row, column=0, sticky="ew", padx=10, pady=5)
        step2_frame.grid_columnconfigure(0, weight=1)

        # 文件列表区域
        list_frame = tk.Frame(step2_frame)
        list_frame.grid(row=0, column=0, sticky="ew", pady=5)
        list_frame.grid_columnconfigure(0, weight=1)
        list_frame.grid_columnconfigure(1, weight=0)

        # 左侧：文件列表
        list_left = tk.Frame(list_frame)
        list_left.grid(row=0, column=0, sticky="nsew")
        list_left.grid_columnconfigure(0, weight=1)

        tk.Label(list_left, text="已选待合并文件列表:", font=("微软雅黑", 9, "bold")).grid(row=0, column=0, sticky="w", pady=(0, 5))

        list_container = tk.Frame(list_left)
        list_container.grid(row=1, column=0, sticky="nsew")
        list_container.grid_columnconfigure(0, weight=1)

        v_scrollbar = ttk.Scrollbar(list_container)
        v_scrollbar.grid(row=0, column=1, sticky="ns")

        self.file_listbox = tk.Listbox(list_container, height=4, selectmode=tk.EXTENDED,
                                        font=("微软雅黑", 9), yscrollcommand=v_scrollbar.set)
        self.file_listbox.grid(row=0, column=0, sticky="nsew")
        v_scrollbar.config(command=self.file_listbox.yview)

        # 右侧：操作按钮
        btn_frame = tk.Frame(list_frame)
        btn_frame.grid(row=0, column=1, padx=(10, 0), sticky="ns")

        tk.Button(btn_frame, text="➕ 添加文件", command=self.add_files, 
                  bg="#17a2b8", fg="white", font=("微软雅黑", 9), 
                  relief=tk.FLAT, width=12).grid(row=0, column=0, pady=5)

        tk.Button(btn_frame, text="🗑️ 移除选中", command=self.remove_selected_files, 
                  bg="#dc3545", fg="white", font=("微软雅黑", 9), 
                  relief=tk.FLAT, width=12).grid(row=1, column=0, pady=5)
        row += 1

        # ========== 步骤 3: 合并设置 ==========
        settings_frame = tk.LabelFrame(self.root, text="⚙️ 步骤 3: 合并设置", 
                                       font=("微软雅黑", 11, "bold"), padx=10, pady=8,
                                       fg="#d9534f")
        settings_frame.grid(row=row, column=0, sticky="ew", padx=10, pady=5)
        settings_frame.grid_columnconfigure(0, weight=1)
        settings_frame.grid_columnconfigure(1, weight=1)

        # 设置项1：保留空行（复选框）- 默认未勾选
        settings_left = tk.Frame(settings_frame)
        settings_left.grid(row=0, column=0, sticky="w", pady=5)

        self.keep_empty_checkbox = tk.Checkbutton(
            settings_left, 
            text="保留空行（全空行也合并）", 
            variable=self.keep_empty_rows,
            font=("微软雅黑", 10),
            command=self.on_setting_changed
        )
        self.keep_empty_checkbox.pack(anchor="w")

        tk.Label(settings_left, text="   取消勾选会跳过完全为空的行", 
                font=("微软雅黑", 8), fg="gray").pack(anchor="w")

        # 设置项2：保留前几行（数字输入框）- 修复版
        settings_right = tk.Frame(settings_frame)
        settings_right.grid(row=0, column=1, sticky="w", pady=5)

        tk.Label(settings_right, text="每个文件跳过前几行不合并：", 
                font=("微软雅黑", 10)).pack(anchor="w")

        header_frame = tk.Frame(settings_right)
        header_frame.pack(anchor="w", pady=(2, 0))

        # 修复：使用Spinbox并确保正确绑定
        self.header_spinbox = tk.Spinbox(
            header_frame,
            from_=0, to=20,
            textvariable=self.skip_header_rows,
            width=5,
            font=("微软雅黑", 10),
            command=self.on_setting_changed
        )
        self.header_spinbox.pack(side=tk.LEFT)

        # 额外绑定，确保值变化时被捕获
        self.header_spinbox.bind('<KeyRelease>', lambda e: self.on_setting_changed())
        self.header_spinbox.bind('<ButtonRelease-1>', lambda e: self.on_setting_changed())

        tk.Label(header_frame, text=" 行（0=全部合并，1=跳过表头，以此类推）", 
                font=("微软雅黑", 9), fg="gray").pack(side=tk.LEFT, padx=(5, 0))

        # 设置说明标签
        self.settings_info_label = tk.Label(settings_frame, 
                                           text="📌 当前设置: 保留空行 ✗ | 跳过表头: 1行", 
                                           font=("微软雅黑", 9, "italic"),
                                           fg="#5bc0de", bg="#f5f5f5")
        self.settings_info_label.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(8, 0))

        row += 1

        # ========== 步骤 4: 设置输出 ==========
        step3_frame = tk.LabelFrame(self.root, text="💾 步骤 4: 设置保存选项", 
                                    font=("微软雅黑", 11, "bold"), padx=10, pady=5)
        step3_frame.grid(row=row, column=0, sticky="ew", padx=10, pady=5)
        step3_frame.grid_columnconfigure(0, weight=1)

        # 保存位置
        tk.Label(step3_frame, text="保存位置:", font=("微软雅黑", 10)).grid(row=0, column=0, sticky="w", pady=(5, 0))

        dir_frame = tk.Frame(step3_frame)
        dir_frame.grid(row=1, column=0, sticky="ew", pady=5)
        dir_frame.grid_columnconfigure(0, weight=1)

        self.target_path_entry = tk.Entry(dir_frame, state="readonly", font=("微软雅黑", 9))
        self.target_path_entry.grid(row=0, column=0, sticky="ew", padx=(0, 5))

        tk.Button(dir_frame, text="浏览...", command=self.browse_target_dir, 
                  bg="#6c757d", fg="white", relief=tk.FLAT, width=10,
                  font=("微软雅黑", 9)).grid(row=0, column=1)

        # 输出文件名
        tk.Label(step3_frame, text="输出文件名:", font=("微软雅黑", 10)).grid(row=2, column=0, sticky="w", pady=(5, 0))

        self.filename_entry = tk.Entry(step3_frame, font=("微软雅黑", 9))
        self.filename_entry.grid(row=3, column=0, sticky="ew", pady=5)
        self.filename_entry.insert(0, "合并结果.xlsx")
        row += 1

        # ========== 操作按钮 ==========
        btn_main_frame = tk.Frame(self.root)
        btn_main_frame.grid(row=row, column=0, padx=10, pady=15, sticky="ew")

        self.start_button = tk.Button(
            btn_main_frame, text="⚡ 开始合并", font=("微软雅黑", 12, "bold"),
            command=self.start_merge, bg="#28a745", fg="white",
            width=15, relief=tk.RAISED, bd=2
        )
        self.start_button.grid(row=0, column=0, padx=(0, 10))
        tk.Button(btn_main_frame, text="📋 查看设置", font=("微软雅黑", 10), 
                  command=self.show_current_settings, bg="#6c757d", fg="white", 
                  width=12, relief=tk.RAISED).grid(row=0, column=1)
        row += 1

        # ========== 日志窗口 ==========
        log_frame = tk.LabelFrame(self.root, text="📋 操作日志", 
                                  font=("微软雅黑", 10, "bold"), padx=5, pady=5)
        log_frame.grid(row=row, column=0, sticky="nsew", padx=10, pady=5)
        log_frame.grid_columnconfigure(0, weight=1)
        log_frame.grid_rowconfigure(0, weight=1)

        self.log_window = scrolledtext.ScrolledText(log_frame, height=10, 
                                                     font=("Consolas", 9), bg="#ffffff",
                                                     wrap=tk.WORD)
        self.log_window.grid(row=0, column=0, sticky="nsew")

    def on_setting_changed(self):
        """设置变更时的回调，更新显示"""
        # 修复：强制从控件获取最新值
        try:
            current_value = int(self.header_spinbox.get())
            self.skip_header_rows.set(current_value)
        except:
            pass

        keep_empty = "✓" if self.keep_empty_rows.get() else "✗"
        skip_rows = self.skip_header_rows.get()
        self.settings_info_label.config(
            text=f"📌 当前设置: 保留空行 {keep_empty} | 跳过表头: {skip_rows}行"
        )

    def browse_initial_file(self):
        """浏览并选择初始 Excel 文件"""
        file_path = filedialog.askopenfilename(
            title="📁 请选择作为基准的 Excel 文件",
            filetypes=[("Excel xlsx 文件", "*.xlsx"), ("Excel xls 文件", "*.xls"), 
                       ("所有文件", "*.*")]
        )

        if file_path:
            self.initial_file_path.set(file_path)

            self.initial_path_entry.config(state="normal")
            self.initial_path_entry.delete(0, tk.END)
            self.initial_path_entry.insert(0, file_path)
            self.initial_path_entry.config(state="readonly")

            target_dir = os.path.dirname(os.path.abspath(file_path))
            self.target_dir.set(target_dir)

            self.target_path_entry.config(state="normal")
            self.target_path_entry.delete(0, tk.END)
            self.target_path_entry.insert(0, target_dir)
            self.target_path_entry.config(state="readonly")

            base_name = os.path.splitext(os.path.basename(file_path))[0]
            self.filename_entry.delete(0, tk.END)
            self.filename_entry.insert(0, f"{base_name}_合并结果.xlsx")

            self.log(f"✅ 已选择初始文件：{os.path.basename(file_path)}")

    def browse_target_dir(self):
        """浏览并选择目标保存目录"""
        directory = filedialog.askdirectory(title="选择目标保存目录")
        if directory:
            self.target_dir.set(directory)
            self.target_path_entry.config(state="normal")
            self.target_path_entry.delete(0, tk.END)
            self.target_path_entry.insert(0, directory)
            self.target_path_entry.config(state="readonly")
            self.log(f"📂 已设置保存位置：{directory}")

    def add_files(self):
        """添加待合并的 Excel 文件（多选）"""
        files = filedialog.askopenfilenames(
            title="➕ 请选择要合并的 Excel 文件 (支持多选)",
            filetypes=[("Excel xlsx 文件", "*.xlsx"), ("Excel xls 文件", "*.xls"), 
                       ("所有文件", "*.*")]
        )

        if not files:
            return

        count = 0
        for file_path in files:
            if file_path not in self.merge_files_list and self.is_excel_file(file_path):
                self.merge_files_list.append(file_path)
                self.file_listbox.insert(tk.END, os.path.basename(file_path))
                self.log(f"✅ 已添加：{os.path.basename(file_path)}")
                count += 1
            elif file_path in self.merge_files_list:
                self.log(f"⚠️ 文件已存在：{os.path.basename(file_path)}")
            else:
                self.log(f"❌ 跳过无效文件：{os.path.basename(file_path)}")

        if count > 0:
            self.log(f"✔️ 本次成功添加 {count} 个文件，当前共 {len(self.merge_files_list)} 个")

    def remove_selected_files(self):
        """移除选中的文件"""
        selection = self.file_listbox.curselection()
        if selection:
            for index in sorted(selection, reverse=True):
                removed_file = self.merge_files_list.pop(index)
                self.file_listbox.delete(index)
                self.log(f"🗑️ 已移除：{os.path.basename(removed_file)}")
            self.log(f"📊 剩余待合并文件：{len(self.merge_files_list)} 个")
        else:
            messagebox.showinfo("提示", "请先选择要移除的文件")

    def show_current_settings(self):
        """显示当前设置"""
        info = []
        info.append("📋 当前设置概览")
        info.append("="*40)

        if not self.initial_file_path.get():
            info.append("❌ 未选择初始文件")
        else:
            info.append(f"✅ 初始文件：{os.path.basename(self.initial_file_path.get())}")

        file_names = [os.path.basename(p) for p in self.merge_files_list]
        if not file_names:
            info.append("❌ 未选择待合并文件")
        else:
            info.append(f"✅ 待合并文件 ({len(file_names)} 个):")
            for i, name in enumerate(file_names, 1):
                info.append(f"   {i}. {name}")

        info.append("")
        info.append("⚙️ 合并设置:")
        keep_empty = "是" if self.keep_empty_rows.get() else "否"
        info.append(f"   保留空行：{keep_empty}")
        info.append(f"   跳过表头行数：{self.skip_header_rows.get()}行")

        info.append("")
        info.append(f"📂 保存位置：{self.target_dir.get() or '未设置'}")
        info.append(f"📄 输出文件名：{self.filename_entry.get()}")

        messagebox.showinfo("当前设置", "\n".join(info))

    def is_excel_file(self, file_path):
        """检查文件是否为有效的 Excel 文件"""
        try:
            ext = os.path.splitext(file_path)[1].lower()
            if ext not in ['.xlsx', '.xls']:
                return False
            pd.read_excel(file_path, nrows=0)
            return True
        except Exception as e:
            self.log(f"❌ {os.path.basename(file_path)} 验证失败：{str(e)}")
            return False

    def log(self, message):
        """添加日志信息"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        formatted = f"[{timestamp}] {message}"
        self._log_buffer.append(formatted)

    def _start_log_pump(self):
        """周期性刷新日志，保证只在主线程触发 Tk 调用"""
        if self._log_flush_scheduled:
            return
        self._log_flush_scheduled = True
        self.root.after(80, self._flush_log_buffer)

    def _flush_log_buffer(self):
        """批量刷新日志，避免频繁 UI 重绘造成卡顿"""
        if not self._log_buffer:
            self.root.after(80, self._flush_log_buffer)
            return

        self.log_window.insert(tk.END, "\n".join(self._log_buffer) + "\n")
        self.log_window.see(tk.END)
        self._log_buffer.clear()
        self.root.after(80, self._flush_log_buffer)

    def start_merge(self):
        """开始合并文件"""
        if self.merge_in_progress:
            messagebox.showinfo("提示", "⚠️ 当前已有合并任务正在执行，请稍候。")
            return

        if not self.initial_file_path.get():
            messagebox.showwarning("缺少信息", "❌ 请先选择初始 Excel 文件！\n\n点击【浏览...】选择基准表格。")
            return

        if not self.merge_files_list:
            messagebox.showwarning("缺少信息", "❌ 请至少选择一个待合并的 Excel 文件！\n\n点击【➕添加待合并文件】选择要合并的文件。")
            return

        target_dir = self.target_dir.get()
        if not target_dir:
            target_dir = os.path.dirname(os.path.abspath(self.initial_file_path.get()))

        output_filename = self.filename_entry.get()
        if not output_filename:
            messagebox.showwarning("缺少信息", "❌ 请输入输出文件名！")
            return

        if not output_filename.endswith(('.xlsx', '.xls')):
            output_filename += '.xlsx'

        output_path = os.path.join(target_dir, output_filename)

        # 修复：强制从控件获取最新值，确保不是默认值
        try:
            # 直接从Spinbox获取值
            skip_rows = int(self.header_spinbox.get())
            self.skip_header_rows.set(skip_rows)
        except:
            skip_rows = self.skip_header_rows.get()

        keep_empty = self.keep_empty_rows.get()

        self.log("")
        self.log("="*50)
        self.log("🚀 开始合并任务")
        self.log(f"📄 初始文件：{os.path.basename(self.initial_file_path.get())}")
        self.log(f"📦 待合并文件数量：{len(self.merge_files_list)}")
        self.log(f"⚙️ 合并设置：保留空行={'是' if keep_empty else '否'}，跳过表头={skip_rows}行")
        self.log(f"💾 保存位置：{output_path}")
        self.log("="*50)

        if os.path.exists(output_path):
            response = messagebox.askyesno("文件已存在", 
                f"⚠️ 目标文件已存在：\n\n{os.path.basename(output_path)}\n\n确定要覆盖吗？")
            if not response:
                self.log("❌ 用户取消操作")
                return

        self.merge_in_progress = True
        self.start_button.config(state=tk.DISABLED, text="⏳ 合并中...")
        files_snapshot = list(self.merge_files_list)
        initial_snapshot = self.initial_file_path.get()

        def worker():
            try:
                success, message = self.perform_merge(
                    initial_snapshot,
                    files_snapshot,
                    output_path,
                    keep_empty,
                    skip_rows
                )
                self.root.after(0, lambda: self._on_merge_finished(success, message, output_path))
            except Exception as e:
                err = str(e)
                self.root.after(0, lambda: self._on_merge_finished(False, f"合并过程中发生错误：{err}", output_path))

        threading.Thread(target=worker, daemon=True).start()

    def _on_merge_finished(self, success, message, output_path):
        """合并线程结束后的 UI 收尾"""
        self.merge_in_progress = False
        self.start_button.config(state=tk.NORMAL, text="⚡ 开始合并")
        if success:
            messagebox.showinfo("✅ 合并成功", f"文件已保存至：\n\n{output_path}")
        else:
            self.log(f"\n⚠️ {message}")
            messagebox.showerror("❌ 合并失败", message)

    def perform_merge(self, initial_file_path, files_to_merge, output_path, keep_empty=True, skip_header_rows=1):
        """执行实际的合并操作"""
        self.log("\n📖 正在读取初始文件...")

        try:
            initial_df = pd.read_excel(initial_file_path)
            rows, cols = len(initial_df), len(initial_df.columns)
            self.log(f"✅ 初始文件读取成功：{rows} 行，{cols} 列")

        except Exception as e:
            self.log(f"❌ 读取初始文件失败：{str(e)}")
            return False, f"无法读取初始文件：{str(e)}"

        total_rows = rows
        all_dfs = [initial_df]
        success_count = 0
        skip_count = 0

        for idx, file_path in enumerate(files_to_merge, 1):
            self.log(f"\n[{idx}/{len(files_to_merge)}] 处理：{os.path.basename(file_path)}")

            try:
                file_size_mb = os.path.getsize(file_path) / (1024 * 1024)

                if file_size_mb > 50:
                    self.log(f"   ⚠️ 文件较大 ({file_size_mb:.1f} MB)，请稍候...")

                df = pd.read_excel(file_path)
                original_rows = len(df)

                if original_rows == 0:
                    self.log(f"   ⏭️ 文件无数据，跳过")
                    skip_count += 1
                    continue

                # 修复：确保 skip_header_rows 是整数
                skip_header_rows = int(skip_header_rows)

                if skip_header_rows > 0:
                    if len(df) > skip_header_rows:
                        df = df.iloc[skip_header_rows:]
                        self.log(f"   📝 跳过前 {skip_header_rows} 行，剩余 {len(df)} 行")
                    else:
                        self.log(f"   ⚠️ 文件行数不足 {skip_header_rows} 行，全部保留")

                if not keep_empty:
                    df_before = len(df)
                    df = df.dropna(how='all')
                    dropped_rows = df_before - len(df)
                    if dropped_rows > 0:
                        self.log(f"   🗑️ 删除 {dropped_rows} 个空行")

                if len(df) == 0:
                    self.log(f"   ⏭️ 处理后无数据，跳过")
                    skip_count += 1
                    continue

                all_dfs.append(df)
                total_rows += len(df)
                success_count += 1
                self.log(f"   ✅ 成功添加 {len(df)} 行")

            except Exception as e:
                self.log(f"   ❌ 处理失败：{str(e)}")
                skip_count += 1
                continue

        if len(all_dfs) == 1:
            self.log("\n⚠️ 没有有效的数据被合并！")
            return False, "没有成功合并任何数据文件"

        try:
            os.makedirs(os.path.dirname(output_path), exist_ok=True)

            self.log(f"\n🔄 正在合并 {len(all_dfs)} 个数据表...")
            df_final = pd.concat(all_dfs, ignore_index=True, copy=False)

            self.log(f"💾 正在保存到：{os.path.basename(output_path)}")
            engine_tag, engine_desc = _write_dataframe_to_excel_fast(df_final, output_path)
            self.log(f"   ⚡ 写入引擎：{engine_tag}（{engine_desc}）")

            self.log("")
            self.log("="*50)
            self.log("✅ 合并完成！")
            self.log(f"📊 总计：{len(df_final)} 行，{len(df_final.columns)} 列")
            self.log(f"📁 成功处理：{success_count} 个文件")
            if skip_count > 0:
                self.log(f"⏭️ 跳过/失败：{skip_count} 个文件")
            self.log(f"💾 保存位置：{output_path}")
            self.log("="*50)

            return True, f"成功合并 {success_count} 个文件，总计 {len(df_final)} 行"

        except Exception as e:
            self.log(f"\n❌ 保存失败：{str(e)}")
            return False, f"保存结果时出错：{str(e)}"


def main():
    """主函数"""
    root = tk.Tk()

    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    app = ExcelMergeApp(root)

    app.log(f"🎉 Excel 合并工具 v{VERSION} 已启动")
    app.log(f"🐍 Python {sys.version.split()[0]}")
    app.log(f"📚 Pandas {pd.__version__}")
    app.log(f"📂 工作目录：{os.getcwd()}")

    root.mainloop()


if __name__ == "__main__":
    main()
