import os
import re
import json
import sys
import xlwings as xw
import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox
from tkinter import ttk
import threading
import pythoncom
import tkinterdnd2

import medisplit_core as medi  # 医保拆分纯逻辑(新增)
from tkinterdnd2 import DND_FILES

# ---------- 打包后的路径处理 ----------
if getattr(sys, 'frozen', False):
    APPLICATION_PATH = os.path.dirname(sys.executable)
else:
    APPLICATION_PATH = os.path.dirname(os.path.abspath(__file__))

# 如果不是控制台模式，重定向输出到文件（调试用）
if getattr(sys, 'frozen', False) and sys.stderr is None:
    sys.stderr = open(os.path.join(APPLICATION_PATH, 'error.log'), 'w', encoding='utf-8')
    sys.stdout = open(os.path.join(APPLICATION_PATH, 'output.log'), 'w', encoding='utf-8')

CM_TO_POINTS = 28.35
YEAR_MONTH_PATTERN = re.compile(r'(\d{4})年(\d{2})月')
SCRIPT_DIR = APPLICATION_PATH
CONFIG_FILE = os.path.join(SCRIPT_DIR, "xform_config.json")

# ---------- 配置持久化 ----------
HIDE_COLUMNS_CONFIG = {
    "header_row": 3,
    "enabled_modes": ["mode1", "mode2"],
    "mode1_columns": [],
    "mode1_headers": [],
    "mode2_columns": [],
    "mode2_headers": ["部门", "职工号", "交通补贴"],
    "clear_sign_rows": False,
    "left_margin_cm": 1.5,
    "right_margin_cm": 1.5,
    "text_replacements": [
        {"find": "部长、分管副总签字：", "replace": "分管领导审核："}
    ],
    "beautify_table": False,
    # 医保拆分选项(新增)
    "medi_split": True,
    "medi_rate_pct": 0.1
}

def load_config():
    config = HIDE_COLUMNS_CONFIG.copy()
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                saved = json.load(f)
                config.update(saved)
        except:
            pass
    return config

def save_config(config):
    try:
        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(config, f, ensure_ascii=False, indent=4)
    except:
        pass

# ---------- 工具函数 ----------
def sanitize_filename(name):
    """移除文件名中的非法字符"""
    illegal_chars = r'[\\/:\*\?"<>\|]'
    return re.sub(illegal_chars, '_', name)

def ensure_2d_list(value):
    """确保 xlwings range.value 为二维列表"""
    if value is None:
        return []
    if not isinstance(value, list):
        return [[value]]
    if value and not isinstance(value[0], list):
        return [value]
    return value

# ---------- 应用主类 ----------
class App:
    def __init__(self, root):
        self.root = root
        self.root.title("工资表打印格式批量调整工具")
        self.root.geometry("910x980")
        self.file_list = []

        tk.Label(root, text="待处理文件列表：(支持拖拽文件至此)", font=("微软雅黑", 10)).pack(anchor='w', padx=10, pady=5)
        self.listbox = tk.Listbox(root, selectmode=tk.EXTENDED, height=8)
        self.listbox.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # 拖拽支持
        self.listbox.drop_target_register(DND_FILES)
        self.listbox.dnd_bind('<<Drop>>', self.on_drop)

        btn_frame = tk.Frame(root)
        btn_frame.pack(fill=tk.X, padx=10, pady=5)
        tk.Button(btn_frame, text="添加文件", command=self.add_files).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="清空列表", command=self.clear_list).pack(side=tk.LEFT, padx=5)
        self.process_btn = tk.Button(btn_frame, text="开始处理", command=self.start_process)
        self.process_btn.pack(side=tk.RIGHT, padx=5)

        self.progress = ttk.Progressbar(root, orient='horizontal', length=400, mode='determinate')
        self.progress.pack(fill=tk.X, padx=10, pady=5)

        tk.Label(root, text="处理日志：", font=("微软雅黑", 10)).pack(anchor='w', padx=10)
        self.log = scrolledtext.ScrolledText(root, height=12, state='normal')
        self.log.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        self.log_insert("拖拽功能已启用")

        # 加载配置
        self.config = load_config()

        # ---------- 删除列配置 UI ----------
        hide_frame = tk.LabelFrame(root, text="删除列配置", padx=10, pady=5)
        hide_frame.pack(fill=tk.X, padx=10, pady=5)

        row1_frame = tk.Frame(hide_frame)
        row1_frame.pack(fill=tk.X)
        tk.Label(row1_frame, text="列头行号：").pack(side=tk.LEFT)
        self.header_row_var = tk.StringVar(value=str(self.config["header_row"]))
        tk.Entry(row1_frame, textvariable=self.header_row_var, width=5).pack(side=tk.LEFT, padx=(0, 20))

        self.mode1_enabled = tk.BooleanVar(value="mode1" in self.config.get("enabled_modes", []))
        self.mode2_enabled = tk.BooleanVar(value="mode2" in self.config.get("enabled_modes", []))
        tk.Checkbutton(row1_frame, text="模式1：直接删除", variable=self.mode1_enabled,
                       onvalue=True, offvalue=False).pack(side=tk.LEFT, padx=5)
        tk.Checkbutton(row1_frame, text="模式2：无值则删除", variable=self.mode2_enabled,
                       onvalue=True, offvalue=False).pack(side=tk.LEFT, padx=5)

        mode1_frame = tk.LabelFrame(hide_frame, text="模式1配置", padx=5, pady=5)
        mode1_frame.pack(fill=tk.X, pady=5)
        tk.Label(mode1_frame, text="列地址(逗号分隔)：").pack(side=tk.LEFT)
        self.mode1_columns_var = tk.StringVar(value=",".join(self.config["mode1_columns"]))
        tk.Entry(mode1_frame, textvariable=self.mode1_columns_var, width=20).pack(side=tk.LEFT, padx=5)
        tk.Label(mode1_frame, text="列头名称(逗号分隔)：").pack(side=tk.LEFT)
        self.mode1_headers_var = tk.StringVar(value=",".join(self.config["mode1_headers"]))
        tk.Entry(mode1_frame, textvariable=self.mode1_headers_var, width=25).pack(side=tk.LEFT, padx=5)

        mode2_frame = tk.LabelFrame(hide_frame, text="模式2配置", padx=5, pady=5)
        mode2_frame.pack(fill=tk.X, pady=5)
        tk.Label(mode2_frame, text="列地址(逗号分隔)：").pack(side=tk.LEFT)
        self.mode2_columns_var = tk.StringVar(value=",".join(self.config["mode2_columns"]))
        tk.Entry(mode2_frame, textvariable=self.mode2_columns_var, width=20).pack(side=tk.LEFT, padx=5)
        tk.Label(mode2_frame, text="列头名称(逗号分隔)：").pack(side=tk.LEFT)
        self.mode2_headers_var = tk.StringVar(value=",".join(self.config["mode2_headers"]))
        tk.Entry(mode2_frame, textvariable=self.mode2_headers_var, width=25).pack(side=tk.LEFT, padx=5)

        # ---------- 医保拆分选项(新增,默认选中) ----------
        medi_frame = tk.Frame(hide_frame)
        medi_frame.pack(fill=tk.X, pady=2)
        self.medi_split_var = tk.BooleanVar(value=bool(self.config.get("medi_split", True)))
        tk.Checkbutton(medi_frame, text="医保拆分：医疗-单位 → 单位基本 + 单位长护（合计行同步重算）",
                       variable=self.medi_split_var, onvalue=True, offvalue=False).pack(side=tk.LEFT)
        tk.Label(medi_frame, text="长护比例(%)：").pack(side=tk.LEFT, padx=(20, 0))
        self.medi_rate_var = tk.StringVar(value=str(self.config.get("medi_rate_pct", 0.1)))
        tk.Entry(medi_frame, textvariable=self.medi_rate_var, width=7).pack(side=tk.LEFT, padx=5)

        # ---------- 签名行选项（与表格美化合并） ----------
        self.clear_sign_rows_var = tk.BooleanVar(value=self.config.get("clear_sign_rows", False))

        # ---------- 签名行与表格美化选项（并排） ----------
        option_frame = tk.LabelFrame(root, text="签名行与表格美化", padx=10, pady=5)
        option_frame.pack(fill=tk.X, padx=10, pady=5)
        tk.Checkbutton(option_frame, text="清空签名行（合计行与制表人之间的总经理签字等提示词）",
                       variable=self.clear_sign_rows_var, onvalue=True, offvalue=False).pack(side=tk.LEFT, padx=(0, 20))
        self.beautify_table_var = tk.BooleanVar(value=self.config.get("beautify_table", False))
        tk.Checkbutton(option_frame, text="美化表格（边框加粗、列头加粗、数据区域字号与行高设置）",
                       variable=self.beautify_table_var, onvalue=True, offvalue=False).pack(side=tk.LEFT)

        # ---------- 页边距配置 ----------
        margin_frame = tk.LabelFrame(root, text="页边距设置", padx=10, pady=5)
        margin_frame.pack(fill=tk.X, padx=10, pady=5)
        tk.Label(margin_frame, text="左边距(cm)：").pack(side=tk.LEFT)
        self.left_margin_var = tk.StringVar(value=str(self.config.get("left_margin_cm", 1.5)))
        tk.Entry(margin_frame, textvariable=self.left_margin_var, width=5).pack(side=tk.LEFT, padx=5)
        tk.Label(margin_frame, text="右边距(cm)：").pack(side=tk.LEFT, padx=(15, 0))
        self.right_margin_var = tk.StringVar(value=str(self.config.get("right_margin_cm", 1.5)))
        tk.Entry(margin_frame, textvariable=self.right_margin_var, width=5).pack(side=tk.LEFT, padx=5)

        # ---------- 文本替换配置 ----------
        replace_frame = tk.LabelFrame(root, text="文本替换配置", padx=10, pady=5)
        replace_frame.pack(fill=tk.X, padx=10, pady=5)

        self.replacements = list(self.config.get("text_replacements", []))

        self.replace_listbox = tk.Listbox(replace_frame, height=4)
        self.replace_listbox.pack(fill=tk.X, pady=5)

        replace_btn_frame = tk.Frame(replace_frame)
        replace_btn_frame.pack(fill=tk.X)
        tk.Button(replace_btn_frame, text="添加", command=self.add_replacement).pack(side=tk.LEFT, padx=2)
        tk.Button(replace_btn_frame, text="编辑", command=self.edit_replacement).pack(side=tk.LEFT, padx=2)
        tk.Button(replace_btn_frame, text="删除", command=self.delete_replacement).pack(side=tk.LEFT, padx=2)

        self.refresh_replace_list()

    # ---------- 文件列表操作 ----------
    def on_drop(self, event):
        files = self.root.tk.splitlist(event.data)
        for file_path in files:
            file_path = file_path.strip()
            if file_path.startswith('{') and file_path.endswith('}'):
                file_path = file_path[1:-1]
            if file_path and (file_path.endswith('.xls') or file_path.endswith('.xlsx')):
                if os.path.exists(file_path) and file_path not in self.file_list:
                    self.file_list.append(file_path)
                    self.listbox.insert(tk.END, os.path.basename(file_path))
                    self.log_insert(f"已添加：{os.path.basename(file_path)}")
        return 'action'

    def add_files(self):
        files = filedialog.askopenfilenames(
            title="选择 Excel 文件",
            filetypes=[("Excel 文件", "*.xls *.xlsx")]
        )
        for f in files:
            if f not in self.file_list:
                self.file_list.append(f)
                self.listbox.insert(tk.END, os.path.basename(f))

    def clear_list(self):
        self.file_list.clear()
        self.listbox.delete(0, tk.END)

    # ---------- 配置读取（主线程） ----------
    def get_hide_config(self):
        config = {
            "header_row": int(self.header_row_var.get()),
            "enabled_modes": [],
            "mode1_columns": [c.strip() for c in self.mode1_columns_var.get().split(",") if c.strip()],
            "mode1_headers": [h.strip() for h in self.mode1_headers_var.get().split(",") if h.strip()],
            "mode2_columns": [c.strip() for c in self.mode2_columns_var.get().split(",") if c.strip()],
            "mode2_headers": [h.strip() for h in self.mode2_headers_var.get().split(",") if h.strip()],
            "clear_sign_rows": self.clear_sign_rows_var.get(),
            "left_margin_cm": float(self.left_margin_var.get()),
            "right_margin_cm": float(self.right_margin_var.get()),
            "text_replacements": self.replacements,
            "beautify_table": self.beautify_table_var.get(),
            "medi_split": self.medi_split_var.get(),
            "medi_rate_pct": self._parse_medi_rate(),
        }
        if self.mode1_enabled.get():
            config["enabled_modes"].append("mode1")
        if self.mode2_enabled.get():
            config["enabled_modes"].append("mode2")
        return config

    def _parse_medi_rate(self):
        """解析长护比例(%),非法输入回退默认 0.1(新增)"""
        try:
            val = float(str(self.medi_rate_var.get()).strip().rstrip('%'))
            if not (0 < val < 100):
                raise ValueError
            return val
        except (ValueError, AttributeError):
            self.root.after(0, lambda: self.log_insert("[医保拆分] 长护比例输入无效，已回退默认 0.1%"))
            return 0.1

    # ---------- 文本替换规则编辑 ----------
    def refresh_replace_list(self):
        self.replace_listbox.delete(0, tk.END)
        for rule in self.replacements:
            self.replace_listbox.insert(tk.END, f"{rule['find']} → {rule['replace']}")

    def add_replacement(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("添加替换规则")
        dialog.geometry("450x150")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="查找文字：").grid(row=0, column=0, sticky=tk.W, padx=10, pady=10)
        find_entry = tk.Entry(dialog, width=35)
        find_entry.grid(row=0, column=1, sticky=tk.W, padx=10)

        tk.Label(dialog, text="替换为：").grid(row=1, column=0, sticky=tk.W, padx=10, pady=10)
        replace_entry = tk.Entry(dialog, width=35)
        replace_entry.grid(row=1, column=1, sticky=tk.W, padx=10)

        def save():
            find_text = find_entry.get().strip()
            replace_text = replace_entry.get().strip()
            if find_text:
                self.replacements.append({"find": find_text, "replace": replace_text})
                self.refresh_replace_list()
            dialog.destroy()

        btn_frame = tk.Frame(dialog)
        btn_frame.grid(row=2, column=0, columnspan=2, pady=10)
        tk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="确定", command=save).pack(side=tk.LEFT, padx=5)

    def edit_replacement(self):
        selection = self.replace_listbox.curselection()
        if not selection:
            return
        idx = selection[0]
        rule = self.replacements[idx]

        dialog = tk.Toplevel(self.root)
        dialog.title("编辑替换规则")
        dialog.geometry("450x150")
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="查找文字：").grid(row=0, column=0, sticky=tk.W, padx=10, pady=10)
        find_entry = tk.Entry(dialog, width=35)
        find_entry.insert(0, rule["find"])
        find_entry.grid(row=0, column=1, sticky=tk.W, padx=10)

        tk.Label(dialog, text="替换为：").grid(row=1, column=0, sticky=tk.W, padx=10, pady=10)
        replace_entry = tk.Entry(dialog, width=35)
        replace_entry.insert(0, rule["replace"])
        replace_entry.grid(row=1, column=1, sticky=tk.W, padx=10)

        def save():
            find_text = find_entry.get().strip()
            replace_text = replace_entry.get().strip()
            if find_text:
                self.replacements[idx] = {"find": find_text, "replace": replace_text}
                self.refresh_replace_list()
            dialog.destroy()

        btn_frame = tk.Frame(dialog)
        btn_frame.grid(row=2, column=0, columnspan=2, pady=10)
        tk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="确定", command=save).pack(side=tk.LEFT, padx=5)

    def delete_replacement(self):
        selection = self.replace_listbox.curselection()
        if not selection:
            return
        idx = selection[0]
        del self.replacements[idx]
        self.refresh_replace_list()

    # ---------- 列操作工具 ----------
    @staticmethod
    def column_letter_to_index(letter):
        result = 0
        for char in letter.upper():
            result = result * 26 + (ord(char) - ord('A') + 1)
        return result

    @staticmethod
    def index_to_column_letter(idx):
        letters = ''
        while idx > 0:
            idx, remainder = divmod(idx - 1, 26)
            letters = chr(65 + remainder) + letters
        return letters

    def find_column_by_header(self, ws, header_name, header_row, last_col):
        for col in range(1, last_col + 1):
            cell_value = ws.range((header_row, col)).value
            if cell_value is not None and str(cell_value).strip() == header_name:
                return col
        return None

    def set_merged_cell_value(self, ws, row, col_idx, val):
        """向指定行/列写入值；若该单元格位于合并区内，写入合并区左上角单元格"""
        rng_api = ws.range((row, col_idx)).api
        if rng_api.MergeCells:
            rng_api.MergeArea.Cells(1, 1).Value = val
        else:
            rng_api.Value = val

    def get_columns_to_delete(self, ws, config, last_col):
        """根据处理配置返回需要真实删除的列号列表（不再按空值过滤）"""
        delete_list = []
        enabled_modes = config.get("enabled_modes", [])
        header_row = config["header_row"]

        if "mode1" in enabled_modes:
            for col_letter in config["mode1_columns"]:
                col_idx = self.column_letter_to_index(col_letter)
                if 1 <= col_idx <= last_col:
                    delete_list.append(col_idx)
            for header in config["mode1_headers"]:
                col_idx = self.find_column_by_header(ws, header, header_row, last_col)
                if col_idx and col_idx not in delete_list:
                    delete_list.append(col_idx)

        if "mode2" in enabled_modes:
            for col_letter in config["mode2_columns"]:
                col_idx = self.column_letter_to_index(col_letter)
                if 1 <= col_idx <= last_col:
                    delete_list.append(col_idx)
            for header in config["mode2_headers"]:
                col_idx = self.find_column_by_header(ws, header, header_row, last_col)
                if col_idx and col_idx not in delete_list:
                    delete_list.append(col_idx)

        return list(set(delete_list))

    def _rng_merge_bounds(self, rng):
        """读取 rng 及其所在合并区的边界 (首行,首列,末行,末列);异常返回 (None, None)"""
        try:
            rng_bounds = (rng.row, rng.column, rng.last_row, rng.last_col)
        except Exception:
            return None, None
        try:
            if not rng.merge_cells:
                return rng_bounds, None
            area = rng.merge_area
            area_bounds = (area.row, area.column, area.last_row, area.last_col)
        except Exception:
            return rng_bounds, None
        return rng_bounds, area_bounds

    def safe_merge_value(self, rng, text):
        """合并 rng 并写值;若 rng 已完整落在既有合并区内则跳过 merge。

        部分 WPS 版本对「子集再合并」会隐式 UnMerge 大区再重建,合并区净结果
        不变,但会啃掉区域上下边缘的边框(实测:表头上沿线随 A2:N2 合并区
        整段消失);Excel 对子集合并本就是空操作,跳过与 Excel 行为一致。
        """
        rng_bounds, area_bounds = self._rng_merge_bounds(rng)
        if medi.rng_within_merge(rng_bounds, area_bounds):
            rng.merge_area[0, 0].value = text
        else:
            rng.merge()
            rng.value = text

    def merge_with_content(self, rng, sep=' '):
        """合并单元格并保留所有非空内容（用 sep 连接）"""
        values = []
        data = rng.value
        if data is None:
            data = []
        elif not isinstance(data, list):
            data = [[data]]
        elif data and not isinstance(data[0], list):
            data = [data]

        for row in data:
            for v in row:
                if v is not None and str(v).strip() != '':
                    values.append(str(v).strip())
        merged_text = sep.join(values)
        self.safe_merge_value(rng, merged_text)
        return merged_text

    # ---------- 批量处理 ----------
    def start_process(self):
        save_config(self.get_hide_config())
        if not self.file_list:
            messagebox.showwarning("提示", "请先添加文件！")
            return

        self.process_btn.config(state='disabled')
        self.progress['value'] = 0
        self.log.delete(1.0, tk.END)

        # 在主线程读取配置，传入工作线程
        config = self.get_hide_config()
        file_list = self.file_list.copy()

        # 使用 daemon=False 确保线程不会被强制终止
        thread = threading.Thread(target=self.process_files, args=(file_list, config))
        thread.daemon = False
        thread.start()

    def _ask_rounding_choice(self, file_path, round_cells):
        """弹窗让用户选择金额精度处理方式，返回 'all_round'/'all_keep'/'each'/'cancel'"""
        result = {"choice": None}
        event = threading.Event()

        def show_dialog():
            msg = (
                f"文件：{os.path.basename(file_path)}\n"
                f"发现 {len(round_cells)} 处公式计算金额超过两位小数：\n\n"
            )
            for r, c, formula, val in round_cells[:10]:
                msg += f"  第{r}行第{c}列：{val}\n"
            if len(round_cells) > 10:
                msg += f"\n... 共 {len(round_cells)} 处\n"
            msg += "\n如何处理？"

            choice = messagebox.askquestion(
                "金额精度确认",
                msg + "\n\n是 = 全部四舍五入保留两位小数\n否 = 全部保留原值\n取消 = 停止处理该文件",
                icon="question",
                type=messagebox.YESNOCANCEL,
            )
            if choice == "yes":
                result["choice"] = "all_round"
            elif choice == "no":
                result["choice"] = "all_keep"
            else:
                result["choice"] = "cancel"
            event.set()

        # messagebox 必须在主线程调用，通过 after 调度；后台线程通过 Event 等待结果
        self.root.after(0, show_dialog)
        event.wait()
        return result["choice"]

    def process_files(self, file_list, config):
        """后台处理线程，初始化 COM 接口"""
        # 在线程中初始化 COM（打包后必须）
        pythoncom.CoInitialize()

        total = len(file_list)
        app = xw.App(visible=False, add_book=False)
        try:
            for idx, file_path in enumerate(file_list):
                self.log_insert(f"正在处理：{os.path.basename(file_path)}")
                try:
                    self.process_one_file(app, file_path, config)
                    self.log_insert(f"处理成功：{os.path.basename(file_path)}")
                except Exception as e:
                    self.log_insert(f"处理失败：{os.path.basename(file_path)} - {str(e)}")
                progress = int((idx + 1) / total * 100)
                self.root.after(0, lambda p=progress: self.progress.configure(value=p))
        finally:
            if app:
                try:
                    app.quit()
                except:
                    pass
            # 反初始化 COM
            pythoncom.CoUninitialize()
            self.root.after(0, lambda: self.process_btn.config(state='normal'))
            self.root.after(0, lambda: messagebox.showinfo("完成", "全部处理完成！"))

    def log_insert(self, msg):
        self.root.after(0, lambda: self.log.insert(tk.END, msg + "\n"))
        self.root.after(0, lambda: self.log.see(tk.END))

    # ---------- 单文件处理核心 ----------
    def process_one_file(self, app, file_path, config):
        wb = app.books.open(file_path)
        try:
            ws = wb.sheets[0]

            # 0.前置 公式转数值（新增，医保拆分启用时）：
            #    先把全表公式单元格换成实际计算值并四舍五入到两位小数，
            #    消除公式影响，后续删列/插列不再涉及公式引用平移
            if config.get("medi_split", True):
                self.flatten_formula_cells(ws)

            # 0. 读表格范围 → 记录隐藏列快照 → 统一设置列宽
            #    （快照必须在设列宽之前：个别引擎对隐藏列设置列宽会连带取消隐藏；
            #      用户决策：原来隐藏的列生成后依然隐藏，保存前还会按快照强制恢复）
            ws.used_range
            used = ws.used_range
            last_row = used.last_cell.row
            last_col = used.last_cell.column
            self.log_insert("保留原隐藏列状态，刷新表格范围")

            # 隐藏列快照（按位置，用户决策）：处理结束后按位移映射恢复隐藏。
            # 不按列名恢复——隐藏列在表头里可能根本没有文字（如部门/职工号槽位）
            hidden_snapshot = []
            for c in range(1, last_col + 1):
                try:
                    if ws.api.Columns(c).Hidden:
                        hidden_snapshot.append(c)
                except Exception:
                    pass
            if hidden_snapshot:
                self.log_insert(
                    "记录隐藏列："
                    + "、".join(self.index_to_column_letter(c) for c in hidden_snapshot)
                    + "（处理完成后恢复隐藏）"
                )

            # 统一设置列宽（在快照之后执行，见上）
            ws.api.Cells.EntireColumn.ColumnWidth = 9

            # 1. 基础信息（新文件名）：
            #    单位名从第2行扫描「名称」格（兼容名称与值分格，seqprint 同款）；
            #    年月先从第1、2行任意格找，找不到再从输入文件名找；
            #    单位名也提取失败时，回退为用户原始文件名——绝不定名“未知名称”
            banner_vals = ensure_2d_list(ws.range((1, 1), (2, last_col)).value)
            name_part = medi.extract_unit_name(banner_vals[1] if len(banner_vals) > 1 else [])
            year_month = medi.extract_year_month(banner_vals[0] if banner_vals else [], os.path.basename(file_path))
            if name_part:
                new_filename = f"{sanitize_filename(name_part)}{year_month}工资表.xlsx"
            else:
                original_stem = os.path.splitext(os.path.basename(file_path))[0]
                new_filename = f"{sanitize_filename(original_stem)}.xlsx"
                self.log_insert("提示：未能从表内提取单位名，输出文件沿用原文件名")
            original_dir = os.path.dirname(file_path)
            new_file_path = os.path.join(original_dir, new_filename)
            self.log_insert(f"输出目录：{original_dir}")

            header_row = config["header_row"]

            # 2. 确定数据区域结束行（合计行）：
            # 第一列序号为数字（含字符串数字）则属于数据区；一旦第一列不是数字（如“合计”、文本或空），
            # 该行即为合计行，即数据区结束。
            def is_number(val):
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    return True
                if isinstance(val, str):
                    try:
                        float(val.strip())
                        return True
                    except ValueError:
                        return False
                return False

            # 表头可能跨多行（合并单元格），第3列头以下的前几行第一列为空，
            # 需要先跳过这些空行，找到第一行真正的数据行，再向后查找合计行。
            data_start_row = None
            for r in range(header_row + 1, last_row + 1):
                if is_number(ws.range((r, 1)).value):
                    data_start_row = r
                    break

            table_end_row = last_row
            if data_start_row is not None:
                for r in range(data_start_row, last_row + 1):
                    if not is_number(ws.range((r, 1)).value):
                        table_end_row = r
                        break
            self.log_insert(f"数据起始行：{data_start_row}，合计行：{table_end_row}")

            # 查找制表人行（用于签名行清空与制表人行处理）：
            # 从底部批量读最多 30 行查找（旧版只查 5 行，used_range 虚大或说明行
            # 较多时会漏找）；找不到不再中断，改为跳过签名行相关处理
            maker_row = self._find_maker_row(ws, last_row, last_col)
            if maker_row:
                self.log_insert(f"制表人行：{maker_row}")
            else:
                self.log_insert("提示：未找到“制表人：”行，将跳过签名行相关处理")

            # 3. 清空倒数第2、3行
            clear_enabled = config.get("clear_sign_rows", False)
            self.log_insert(f"[配置] clear_sign_rows={clear_enabled}")
            # 记录有效配置,便于跨机器比对(配置文件 xform_config.json 每台机器独立)
            self.log_insert(
                f"[配置] beautify_table={config.get('beautify_table', False)}，"
                f"medi_split={config.get('medi_split', True)}，"
                f"长护比例={config.get('medi_rate_pct', 0.1)}%，"
                f"边距={config.get('left_margin_cm', 1.5)}/{config.get('right_margin_cm', 1.5)}cm"
            )
            if clear_enabled and maker_row:
                for clear_row in (maker_row - 1, maker_row - 2):
                    if clear_row >= 1:
                        ws.range((clear_row, 1), (clear_row, last_col)).value = None
                        self.log_insert(f"已清空第{clear_row}行")
            elif clear_enabled:
                self.log_insert("提示：无制表人行，跳过签名行清空")

            # 4. 真实删除整列（公式引用随删除自动调整，不会引用错列）
            # 删除整列时：
            # - 被删列的普通单列单元格（含数据行、合计行等）随列一起彻底消失，
            #   绝不写回相邻列，避免被删列的合计值（如“应纳税所得额”）覆盖右侧列（如“个人所得税”）。
            # - 仅当被删列恰好是“横跨多列的合并单元格”的左上角锚点，且删除后该合并区仍有剩余列存活时
            #   （如签名行“部长、分管副总签字：”、标题行、合计标签、分组表头等），
            #   WPS/Excel 删除最左列会清空合并区文字，因此需先快照并在删列后恢复到剩余合并区的新左上角。
            deleted_cols_final = []  # 实际删除的列（原坐标），供隐藏列恢复映射用
            delete_cols = self.get_columns_to_delete(ws, config, last_col)
            if delete_cols:
                col_to_delete = set(delete_cols)
                sorted_deleted = sorted(col_to_delete)
                deleted_cols_final = sorted_deleted

                # 按区域分段，便于跳过不含合并单元格的数据区，减少 COM 调用
                row_segments = []
                if data_start_row is not None and data_start_row < table_end_row:
                    if data_start_row > 1:
                        row_segments.append((1, data_start_row - 1))
                    row_segments.append((data_start_row, table_end_row - 1))
                    row_segments.append((table_end_row, last_row))
                else:
                    row_segments.append((1, last_row))

                # 1) 快照受影响的跨列合并区左上角锚点值（以及制表人行上未合并的签字文字）
                merged_snapshots = []  # (row, target_col, val)
                sign_snapshots = []    # (row, orig_col, val)
                for c in sorted_deleted:
                    col_vals = self._read_column_values(ws, 1, last_row, c)

                    for seg_start, seg_end in row_segments:
                        if seg_start > seg_end:
                            continue
                        if ws.range((seg_start, c), (seg_end, c)).api.MergeCells is False:
                            continue
                        for r in range(seg_start, seg_end + 1):
                            val = col_vals[r - 1] if r - 1 < len(col_vals) else None
                            if val is None or val == "":
                                continue
                            rng_api = ws.range((r, c)).api
                            if rng_api.MergeCells:
                                area = rng_api.MergeArea
                                merge_bounds = (
                                    area.Row,
                                    area.Column,
                                    area.Row + area.Rows.Count - 1,
                                    area.Column + area.Columns.Count - 1,
                                )
                                target_col = medi.compute_merged_anchor_restore(
                                    r, c, merge_bounds, col_to_delete
                                )
                                if target_col is not None:
                                    merged_snapshots.append((merge_bounds[0], target_col, val))

                    if maker_row and 1 <= maker_row <= last_row:
                        maker_cell_val = col_vals[maker_row - 1] if maker_row - 1 < len(col_vals) else None
                        if isinstance(maker_cell_val, str) and maker_cell_val.strip():
                            if not ws.range((maker_row, c)).api.MergeCells:
                                sign_snapshots.append((maker_row, c, maker_cell_val))

                # 2) 逆序删除整列
                for col_idx in sorted(col_to_delete, reverse=True):
                    header_val = ws.range((header_row, col_idx)).value
                    col_name = str(header_val).strip() if header_val else self.index_to_column_letter(col_idx)
                    ws.api.Columns(col_idx).Delete()
                    self.log_insert(f"已删除列：{col_name}")

                # 3) 删除后刷新边界
                ws.used_range
                last_row = ws.used_range.last_cell.row
                last_col = ws.used_range.last_cell.column

                # 4) 仅恢复跨列合并区剩余部分的新左上角锚点值，不覆盖任何其他列的数据/合计值
                restored = 0
                for r, target_col, val in merged_snapshots:
                    if 1 <= target_col <= last_col:
                        self.set_merged_cell_value(ws, r, target_col, val)
                        restored += 1
                for r, orig_c, val in sign_snapshots:
                    target_col = min(max(1, orig_c - sum(1 for d in sorted_deleted if d < orig_c)), last_col)
                    existing = ws.range((r, target_col)).value
                    if existing is None or str(existing).strip() == "":
                        self.set_merged_cell_value(ws, r, target_col, val)
                        restored += 1
                if restored:
                    self.log_insert(f"已恢复受删列影响的合并区/签字栏内容 {restored} 处")

            # 重新确定 maker_row
            maker_row_updated = self._find_maker_row(ws, last_row, last_col)
            if maker_row_updated:
                maker_row = maker_row_updated

            if maker_row:
                table_end_row = maker_row - 3
                if table_end_row < header_row:
                    table_end_row = header_row

            # 数据右边界
            data_end_col = 1
            for c in range(1, last_col + 1):
                if ws.range((header_row, c)).value is not None:
                    data_end_col = c

            # 二次清空（仅在配置允许且存在制表人行时，删除列后行号可能变化）
            if config.get("clear_sign_rows", False) and maker_row:
                for clear_row in (maker_row - 1, maker_row - 2):
                    if clear_row >= 1:
                        ws.range((clear_row, 1), (clear_row, last_col)).value = None

            # 5. 页面设置
            ws.api.PageSetup.LeftMargin = config.get("left_margin_cm", 1.5) * CM_TO_POINTS
            ws.api.PageSetup.RightMargin = config.get("right_margin_cm", 1.5) * CM_TO_POINTS
            ws.api.PageSetup.PrintTitleRows = "$1:$5"
            ws.api.PageSetup.Zoom = False
            ws.api.PageSetup.FitToPagesWide = 1
            ws.api.PageSetup.FitToPagesTall = False

            # 6. 第一行合并 A1 到数据列最后一列（空格分隔）
            if data_end_col >= 1:
                merge_rng = ws.range((1, 1), (1, data_end_col))
                self.merge_with_content(merge_rng, sep=' ')
                self.log_insert(f"第一行合并 A1 到 {self.index_to_column_letter(data_end_col)}，保留所有内容")

            # 7. 第二行合并 A~G（无分隔符）
            if last_col >= 7:
                merge_rng = ws.range('A2:G2')
                self.merge_with_content(merge_rng, sep='')
                merge_rng.api.HorizontalAlignment = -4131  # 左对齐
                self.log_insert("第二行合并 A~G，左对齐，内容直接拼接")
            else:
                self.log_insert("提示：列数不足7，无法合并A2:G2")

            # 8. 行高
            ws.api.Rows(1).RowHeight = 60
            ws.api.Rows(2).RowHeight = 20

            beautify = config.get("beautify_table", False)

            # 9. 表格外框（美化选项）
            if beautify:
                table_range = ws.range((header_row, 1), (table_end_row, data_end_col))
                table_range.api.BorderAround(Weight=4)
                self.log_insert(f"表格粗外框：行{header_row}~{table_end_row}，列1~{data_end_col}")
            else:
                self.log_insert("未启用表格美化，跳过外框加粗")

            # 10. 列头加粗（美化选项）
            if beautify:
                if header_row == 3:
                    ws.range((3, 1), (5, data_end_col)).api.Font.Bold = True
                    self.log_insert("第3~5行列头已加粗")
                else:
                    ws.range((header_row, 1), (header_row, data_end_col)).api.Font.Bold = True
            else:
                self.log_insert("未启用表格美化，跳过列头加粗")

            # 11. 列宽设置（跳过已隐藏的列，避免自动解除隐藏）
            id_col = self.find_column_by_header(ws, "身份证", header_row, last_col)
            if id_col is None:
                for c in range(1, last_col + 1):
                    val = ws.range((header_row, c)).value
                    if val and "身份证" in str(val):
                        id_col = c
                        break
            for c in range(1, last_col + 1):
                if id_col and c == id_col:
                    ws.range((1, c), (last_row, c)).column_width = 20
                else:
                    ws.range((1, c), (last_row, c)).column_width = 9

            # 12. 数据区域字号10，行高20（美化选项）
            if beautify:
                data_rng = ws.range((header_row + 1, 1), (table_end_row, data_end_col))
                data_rng.api.Font.Size = 10
                for r in range(header_row + 1, table_end_row + 1):
                    ws.api.Rows(r).RowHeight = 20
            else:
                self.log_insert("未启用表格美化，跳过数据区域字号与行高设置")

            # 13. 处理"制表人："行（仅当 clear_sign_rows 为 True 时合并清空，否则保留同行的其他签名文字）
            maker_col = None
            maker_val = None
            if maker_row:
                for c in range(1, last_col + 1):
                    val = ws.range((maker_row, c)).value
                    if val and isinstance(val, str) and "制表人：" in val:
                        maker_col = c
                        maker_val = val
                        break
            if maker_col:
                if config.get("clear_sign_rows", False):
                    for c in range(1, last_col + 1):
                        if c != maker_col:
                            ws.range((maker_row, c)).value = None
                    if maker_col > 1:
                        content = str(maker_val).strip()
                        merge_range = ws.range((maker_row, 1), (maker_row, maker_col))
                        self.safe_merge_value(merge_range, content)
                        merge_range.api.HorizontalAlignment = -4152  # 右对齐
                        self.log_insert("制表人内容已向左合并至A列，右对齐")
                    else:
                        ws.range((maker_row, maker_col)).api.HorizontalAlignment = -4152
                        self.log_insert("制表人列在最左，无需合并")
                else:
                    ws.range((maker_row, maker_col)).api.HorizontalAlignment = -4152
                    self.log_insert("clear_sign_rows=False，保持制表人行原样，制表人单元格右对齐")
            else:
                self.log_insert("提示：未找到制表人行，跳过制表人行对齐处理")

            # 14. 文本替换（从配置读取替换规则）
            replacements = config.get("text_replacements", [])
            footer_data = ensure_2d_list(ws.range((max(1, last_row - 2), 1), (last_row, last_col)).value)
            for rule in replacements:
                find_text = rule.get("find", "")
                replace_text = rule.get("replace", "")
                if not find_text:
                    continue
                found = False
                for r_offset, row_data in enumerate(footer_data):
                    for c_offset, cell_val in enumerate(row_data):
                        if cell_val and isinstance(cell_val, str) and find_text in cell_val:
                            new_val = cell_val.replace(find_text, replace_text)
                            cell = ws.range((max(1, last_row - 2) + r_offset, 1 + c_offset))
                            cell.value = new_val
                            cell.api.HorizontalAlignment = -4108
                            self.log_insert(f"文本替换：'{find_text}' → '{replace_text}'")
                            found = True
                            break
                    if found:
                        break
                if not found:
                    self.log_insert(f"提示：未找到'{find_text}'文本（可能已被清空）")

            # 新增：检查公式计算结果的金额精度，超过两位小数时提醒用户
            round_cells = []
            numeric_count = 0
            self.log_insert(f"[金额精度检查] 范围：行{header_row + 1}~{table_end_row}，列1~{data_end_col}")
            # 批量一次性读取整个数据区域值，避免逐单元格 COM 调用导致缓慢
            try:
                raw_values = ws.range((header_row + 1, 1), (table_end_row, data_end_col)).value
            except Exception:
                raw_values = []
            rows = list(raw_values) if raw_values else []
            if rows and not isinstance(rows[0], list):
                rows = [rows]
            for r_idx, row_data in enumerate(rows):
                r = header_row + 1 + r_idx
                for c_idx, val in enumerate(row_data):
                    c = 1 + c_idx
                    if not (isinstance(val, (int, float)) and not isinstance(val, bool)):
                        continue
                    numeric_count += 1
                    if round(val, 2) != val:
                        try:
                            formula_str = str(ws.range((r, c)).api.Formula or '')
                        except Exception:
                            formula_str = ''
                        round_cells.append((r, c, formula_str, val))
                        self.log_insert(f"[金额精度检查] 超两位小数：第{r}行第{c}列 原值{val}")

            self.log_insert(f"[金额精度检查] 共发现数值单元格 {numeric_count} 个，其中超两位小数 {len(round_cells)} 个")

            if round_cells:
                choice = self._ask_rounding_choice(file_path, round_cells)
                if choice == "cancel":
                    self.log_insert("用户取消金额精度处理，保留原值")
                elif choice == "all_round":
                    for r, c, formula, val in round_cells:
                        ws.range((r, c)).value = round(val, 2)
                        self.log_insert(f"金额四舍五入：第{r}行第{c}列 {val} → {round(val, 2)}")
                elif choice == "all_keep":
                    self.log_insert("用户选择保留所有原始金额值")
                elif choice == "each":
                    for r, c, formula, val in round_cells:
                        cell = ws.range((r, c))
                        ans = messagebox.askyesnocancel(
                            "金额精度确认",
                            f"文件：{os.path.basename(file_path)}\n"
                            f"位置：第{r}行 第{c}列\n"
                            f"公式：{formula}\n"
                            f"当前值：{val}\n\n"
                            f"是否四舍五入保留两位小数？\n"
                            f"（是=四舍五入，否=保留原值，取消=停止检查）"
                        )
                        if ans is True:
                            cell.value = round(val, 2)
                            self.log_insert(f"金额四舍五入：第{r}行第{c}列 {val} → {round(val, 2)}")
                        elif ans is None:
                            self.log_insert("用户停止金额精度检查")
                            break

            # 14.5 医保拆分（新增选项，默认启用）：医疗-单位 → 单位基本 + 单位长护
            medi_insert_at = None
            if config.get("medi_split", True):
                medi_insert_at = self.split_medi_columns(ws, header_row, last_row, last_col, config)

            # 14.6 恢复隐藏列（用户决策：输出保持原隐藏状态）
            # 位置映射：先按删列位移左移，再按插列位移（>= 插入点则右移一格）
            if hidden_snapshot:
                mapping = medi.remap_hidden_columns(hidden_snapshot, deleted_cols_final, medi_insert_at)
                max_col_now = last_col + (1 if medi_insert_at else 0)
                restored_letters = []
                for _orig_c, new_c in mapping.items():
                    if 1 <= new_c <= max_col_now:
                        ws.api.Columns(new_c).Hidden = True
                        restored_letters.append(self.index_to_column_letter(new_c))
                if restored_letters:
                    self.log_insert("已恢复隐藏列：" + "、".join(restored_letters))

            # 15. 保存文件
            if os.path.exists(new_file_path):
                base, ext = os.path.splitext(new_file_path)
                counter = 1
                while os.path.exists(f"{base}_{counter}{ext}"):
                    counter += 1
                new_file_path = f"{base}_{counter}{ext}"
                self.log_insert(f"文件已存在，另存为：{new_file_path}")
            wb.save(new_file_path)
            self.log_insert(f"处理完成，已保存为：{new_file_path}")

        except Exception as e:
            self.log_insert(f"处理失败：{str(e)}")
            raise
        finally:
            if wb:
                try:
                    wb.close()
                except:
                    pass


    # ---------- 通用工具（新增，借鉴 approval_feishu 批量读+内存判断模式） ----------
    @staticmethod
    def _find_maker_row(ws, last_row, last_col):
        """查找「制表人：」所在行号；找不到返回 None。

        一次批量读全表值后在内存里自底向上扫描（取最后一次出现），替代旧版
        「只查底部 5 行」——旧版在 used_range 虚大（尾部有残留格式的空行）或
        说明行较多时会漏找，导致整表处理中断。找不到返回 None，由调用方决定
        跳过签名行相关处理而非报错。
        """
        if last_row < 1 or last_col < 1:
            return None
        vals = ensure_2d_list(ws.range((1, 1), (last_row, last_col)).value)
        for offset in range(len(vals) - 1, -1, -1):
            row_vals = vals[offset]
            if not isinstance(row_vals, list):
                row_vals = [row_vals]
            for v in row_vals:
                if v and isinstance(v, str) and "制表人：" in v:
                    return offset + 1
        return None

    # ---------- 医保拆分（新增） ----------
    def flatten_formula_cells(self, ws):
        """把全表公式单元格替换为其计算值，四舍五入保留两位小数（ROUND_HALF_UP）。

        公式单元格取 SpecialCells(xlCellTypeFormulas=-4123)，值用 COM 缓存的
        计算结果；先算出实际值再写回，彻底去掉公式影响。返回替换数量。
        """
        xlCellTypeFormulas = -4123
        try:
            ws.api.Calculate()  # 确保公式缓存值为最新
            formula_cells = ws.api.Cells.SpecialCells(xlCellTypeFormulas)
        except Exception:
            self.log_insert("[公式转数值] 未发现公式单元格，跳过")
            return 0

        # 先收集再写回，避免边枚举边改导致枚举失效
        cells_to_fix = []
        for area in formula_cells.Areas:
            for cell in area:
                cells_to_fix.append(cell)

        count = 0
        for cell in cells_to_fix:
            try:
                old_val = cell.Value
                formula_text = str(cell.Formula or "")
                new_val = medi.round_cent(old_val)
                if new_val is None:
                    self.log_insert(f"[公式转数值] {cell.Address} 公式结果非数值，保留原公式")
                    continue
                cell.Value = float(new_val)
                count += 1
                self.log_insert(f"[公式转数值] {cell.Address} {formula_text} → {new_val}")
            except Exception as e:
                self.log_insert(f"[公式转数值] {cell.Address} 处理失败：{e}")
        self.log_insert(f"[公式转数值] 共替换 {count} 个公式单元格（两位小数四舍五入）")
        return count

    @staticmethod
    def _read_column_values(ws, row_start, row_end, col):
        """批量读取单列一段区域，返回一维值列表（逐单元格 COM 调用过慢）"""
        if row_end < row_start:
            return []
        data = ws.range((row_start, col), (row_end, col)).value
        if not isinstance(data, list):
            return [data]
        return [row[0] if isinstance(row, list) else row for row in data]

    def split_medi_columns(self, ws, header_row, last_row, last_col, config):
        """把「医疗-单位」拆成「单位基本 + 单位长护」。

        做法：在「个人」列前插入 1 列，原「单位」列改写为基本值、新列写长护值，
        组合表头「医疗」统一为跨 3 列（单位基本|单位长护|个人）。右侧内容、
        合并单元格、公式引用由 WPS/Excel 引擎随插列自动平移；合计行同步重算。
        表头定位失败仅记录日志并跳过，不影响其他打印排版步骤。
        """
        rate_pct = float(config.get("medi_rate_pct", 0.1) or 0.1)
        rate = rate_pct / 100.0

        # 定位表头列（批量读 3 行表头，精确匹配 + 结构校验，可排除“公务员医疗补助”）
        header_vals = ws.range((header_row, 1), (header_row + 2, last_col)).value
        rows2d = ensure_2d_list(header_vals)
        try:
            base_col, unit_col, person_col = medi.find_medi_columns(rows2d, main_row_idx=0)
        except ValueError as e:
            self.log_insert(f"[医保拆分] 未定位到医保表头（{e}），本文件跳过拆分")
            return

        # 数据区：序号列（A）首个数字行为数据起始，其后首个非数字行为合计行
        col_a = self._read_column_values(ws, header_row + 1, last_row, 1)
        data_start = None
        total_row = None
        for offset, v in enumerate(col_a):
            if medi.is_number(v):
                data_start = header_row + 1 + offset
                break
        if data_start is None:
            self.log_insert("[医保拆分] 未找到数据行，本文件跳过拆分")
            return
        for offset, v in enumerate(col_a):
            r = header_row + 1 + offset
            if r > data_start and not medi.is_number(v):
                total_row = r
                break
        data_end = (total_row - 1) if total_row else last_row

        # 批量读取原「医疗-单位」与「医保基数」列并计算拆分计划
        orig_values = self._read_column_values(ws, data_start, data_end, unit_col)
        base_values = self._read_column_values(ws, data_start, data_end, base_col)
        plan = medi.build_split_plan(orig_values, base_values, rate)
        if not plan:
            self.log_insert("[医保拆分] 数据区无有效数值行，本文件跳过拆分")
            return
        for i, _basic, _care in plan:
            b = base_values[i] if i < len(base_values) else None
            if not medi.is_number(b):
                self.log_insert(f"[医保拆分] 第{data_start + i}行医保基数缺失/非数值，长护按 0.00 处理")
        zero_filled = sum(1 for i, _b, _c in plan if float(orig_values[i]) == 0)
        if zero_filled:
            self.log_insert(f"[医保拆分] {zero_filled} 行医疗-单位为0，两列按 0.00 记（不单独计长护）")

        # 在「个人」列前插入 1 列：xlToRight=-4161，格式取自右侧（个人列，与原单位列格式一致）
        ws.api.Columns(person_col).Insert(-4161, 1)
        ws.api.Columns(person_col).ColumnWidth = ws.api.Columns(unit_col).ColumnWidth
        ws.api.Columns(person_col).Hidden = False

        # 显式复制「单位」列格式到新列（用户实测：不同 WPS 版本对 Insert 的
        # CopyOrigin 支持不一致，个别版本新列会缺边框等格式）。
        # 注意：必须逐行复制且跳过合并区——整列复制会把横幅/表头大栏/说明行
        # 的合并区碎片一起带入剪贴板，整列粘贴格式会破坏全表合并结构
        # （曾导致输出文件表头错乱）。
        fmt_start = header_row + 2   # 行5：单位/个人 标签行
        fmt_end = total_row if total_row else last_row
        copied = 0
        for r in range(fmt_start, fmt_end + 1):
            try:
                if ws.api.Cells(r, unit_col).MergeCells:
                    continue  # 源格在合并区内（如说明行整行合并），跳过防破坏
                ws.api.Cells(r, unit_col).Copy()
                ws.api.Cells(r, person_col).PasteSpecial(-4122)  # xlPasteFormats
                copied += 1
            except Exception:
                pass
        ws.book.app.api.CutCopyMode = False

        # 组合表头「医疗」统一为跨 3 列合并（防不同引擎对合并区内插列行为差异）
        band = ws.range((header_row + 1, unit_col), (header_row + 1, unit_col + 2))
        band.api.UnMerge()
        band.api.Merge()

        ws.range((header_row + 2, unit_col)).value = "单位基本"
        ws.range((header_row + 2, unit_col + 1)).value = "单位长护"

        for i, basic, care in plan:
            ws.range((data_start + i, unit_col)).value = float(basic)
            ws.range((data_start + i, unit_col + 1)).value = float(care)

        # 合计行（原合计值为数值时）同步重算：长护合计 = Σ长护，基本合计 = 原合计 − 长护合计
        if total_row:
            orig_total = ws.range((total_row, unit_col)).value
            if medi.is_number(orig_total):
                basic_total, care_total = medi.split_totals(orig_total, plan)
                ws.range((total_row, unit_col)).value = float(basic_total)
                ws.range((total_row, unit_col + 1)).value = float(care_total)
                self.log_insert(f"[医保拆分] 合计行已重算：基本 {basic_total} + 长护 {care_total}")

        care_sum = sum((float(c) for _, _, c in plan), 0.0)
        self.log_insert(
            f"[医保拆分] 完成：拆分 {len(plan)} 行，长护比例 {rate_pct:g}%，长护合计 {care_sum:.2f}；"
            f"单位基本={self.index_to_column_letter(unit_col)} 列、"
            f"单位长护={self.index_to_column_letter(person_col)} 列"
        )
        return person_col


# ---------- 主入口 ----------
if __name__ == "__main__":
    root = tkinterdnd2.Tk()
    app = App(root)
    root.mainloop()