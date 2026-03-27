import os
import sys
import threading
import re
import time
import queue
import gc
import concurrent.futures
import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox
from tkinter import ttk  # 引入ttk以使用进度条
from tkinterdnd2 import DND_FILES, TkinterDnD

from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from opencc import OpenCC


class UniversalWordConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("Word 简繁互转全能工具")
        self.root.geometry("720x780")

        # --- 核心变量 ---
        self.files_to_process = []
        self.last_input_dir = os.getcwd()
        self.last_output_dir = os.getcwd()

        # 线程与队列系统
        self.log_queue = queue.Queue()
        self.processing_active = False

        # OpenCC 实例
        self.cc_t2s = OpenCC('t2s')
        self.cc_s2t = OpenCC('s2t')

        # 加载异体字配置
        self.variant_map = {}
        self.load_variant_map()

        self.create_widgets()

        # 启动日志队列监听
        self.root.after(100, self.process_log_queue)

    def get_config_path(self):
        if getattr(sys, 'frozen', False):
            application_path = os.path.dirname(sys.executable)
        else:
            application_path = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(application_path, 'variants.txt')

    def load_variant_map(self):
        """
        加载外部异体字配置文件。
        修改说明：已移除所有内置硬编码映射，仅依赖 variants.txt。
        """
        config_path = self.get_config_path()

        # 如果配置文件不存在，创建一个仅包含说明注释的空文件
        if not os.path.exists(config_path):
            try:
                with open(config_path, 'w', encoding='utf-8') as f:
                    f.write("# 自定义异体字映射表 (仅在繁转简模式下生效)\n")
                    f.write("# 格式：繁体=简体 (一行一个)\n")
                    f.write("# 如果您需要修正特定字，请参照下方示例填写，否则请留空：\n")
                    f.write("# 尒=尔\n")
                    f.write("# 麤=粗\n\n")
                self.variant_map = {}
            except:
                self.variant_map = {}
        else:
            # 如果存在，尝试读取
            try:
                temp_map = {}
                with open(config_path, 'r', encoding='utf-8') as f:
                    for line in f:
                        line = line.strip()
                        # 跳过空行、注释行、格式错误的行
                        if not line or line.startswith("#") or "=" not in line:
                            continue
                        parts = line.split("=")
                        if len(parts) >= 2:
                            temp_map[parts[0].strip()] = parts[1].strip()
                self.variant_map = temp_map
            except Exception:
                # 读取失败则使用空字典，不再回退到内置默认值
                self.variant_map = {}

    def create_widgets(self):
        # 0. 模式选择
        frame_mode = tk.LabelFrame(self.root, text="第一步：选择转换模式", padx=10, pady=5)
        frame_mode.pack(fill=tk.X, padx=10, pady=5)

        self.mode_var = tk.StringVar(value="t2s")
        tk.Radiobutton(frame_mode, text="繁体 转 简体 ", variable=self.mode_var,
                       value="t2s", font=("Arial", 10, "bold"), fg="#D32F2F").pack(side=tk.LEFT, padx=20)
        tk.Radiobutton(frame_mode, text="简体 转 繁体", variable=self.mode_var,
                       value="s2t", font=("Arial", 10, "bold"), fg="#1976D2").pack(side=tk.LEFT, padx=20)

        # 1. 文件输入
        frame_input = tk.LabelFrame(self.root, text="第二步：添加文件 (支持拖拽)", padx=10, pady=10)
        frame_input.pack(fill=tk.X, padx=10, pady=5)

        tk.Button(frame_input, text="📂 添加文件夹", command=self.add_folder, width=12).pack(side=tk.LEFT, padx=5)
        tk.Button(frame_input, text="📄 添加文件", command=self.add_files, width=12).pack(side=tk.LEFT, padx=5)
        tk.Button(frame_input, text="🗑️ 清空列表", command=self.clear_list, width=10, fg="red").pack(side=tk.RIGHT,
                                                                                                     padx=5)

        # 2. 列表区
        tk.Label(self.root, text="⬇️ 拖拽区域：支持多文件或文件夹混合拖拽 ⬇️", anchor="w", fg="#555").pack(fill=tk.X,
                                                                                                          padx=15)
        self.listbox_files = tk.Listbox(self.root, height=8, selectmode=tk.EXTENDED, bg="#fafafa")
        self.listbox_files.pack(fill=tk.X, padx=10, pady=2)

        self.listbox_files.drop_target_register(DND_FILES)
        self.listbox_files.dnd_bind('<<Drop>>', self.drop_files)
        self.listbox_files.bind('<Double-Button-1>', self.delete_selected_item)

        # 3. 输出区
        frame_output = tk.LabelFrame(self.root, text="第三步：输出设置", padx=10, pady=10)
        frame_output.pack(fill=tk.X, padx=10, pady=5)
        self.output_path_var = tk.StringVar()
        tk.Label(frame_output, text="输出目录 (留空则默认在原文件旁创建 output 文件夹):", fg="gray").pack(anchor="w")
        entry_output = tk.Entry(frame_output, textvariable=self.output_path_var)
        entry_output.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        tk.Button(frame_output, text="📂 指定位置...", command=self.select_output_folder).pack(side=tk.LEFT, padx=5)

        # 4. 执行区
        frame_action = tk.Frame(self.root, pady=10)
        frame_action.pack(fill=tk.X)

        # 进度条
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(frame_action, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(fill=tk.X, padx=20, pady=(0, 10))

        self.btn_start = tk.Button(frame_action, text="🚀 开始转换", command=self.start_processing,
                                   bg="#0078D7", fg="white", font=("Arial", 11, "bold"), height=2)
        self.btn_start.pack(fill=tk.X, padx=20)

        # 5. 日志区
        tk.Label(self.root, text="运行日志 (实时):", anchor="w").pack(fill=tk.X, padx=15, pady=(5, 0))
        self.log_area = scrolledtext.ScrolledText(self.root, height=12, state='disabled', bg="#f0f0f0")
        self.log_area.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    # --- 线程安全的日志系统 ---
    def log(self, msg, tag=None):
        """将日志放入队列，而不是直接操作UI"""
        self.log_queue.put((msg, tag))

    def process_log_queue(self):
        """主线程定时读取队列并更新UI，防止卡死"""
        try:
            while True:
                msg, tag = self.log_queue.get_nowait()
                self.log_area.config(state='normal')
                self.log_area.insert(tk.END, msg + "\n")
                if tag == "error":
                    pass
                self.log_area.see(tk.END)
                self.log_area.config(state='disabled')
        except queue.Empty:
            pass
        finally:
            self.root.after(100, self.process_log_queue)

    # --- 文件列表管理 ---
    def parse_dropped_files(self, data):
        pattern = r'\{.*?\}|\S+'
        files = re.findall(pattern, data)
        return [f.strip('{}') for f in files if os.path.exists(f.strip('{}'))]

    def drop_files(self, event):
        self.process_added_paths(self.parse_dropped_files(event.data))

    def add_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Word 文档", "*.docx")], initialdir=self.last_input_dir)
        if files:
            self.last_input_dir = os.path.dirname(files[0])
            self.process_added_paths(files)

    def add_folder(self):
        folder = filedialog.askdirectory(initialdir=self.last_input_dir)
        if folder:
            self.last_input_dir = folder
            self.process_added_paths([folder])

    def process_added_paths(self, paths):
        count = 0
        for p in paths:
            p = os.path.normpath(p)
            if os.path.isdir(p):
                for root, _, files in os.walk(p):
                    for file in files:
                        if file.endswith(".docx") and not file.startswith("~$"):
                            full_path = os.path.join(root, file)
                            if full_path not in self.files_to_process:
                                self.files_to_process.append(full_path)
                                self.listbox_files.insert(tk.END, file)
                                count += 1
            elif os.path.isfile(p) and p.endswith(".docx") and not os.path.basename(p).startswith("~$"):
                if p not in self.files_to_process:
                    self.files_to_process.append(p)
                    self.listbox_files.insert(tk.END, os.path.basename(p))
                    count += 1
        if count > 0:
            self.log(f"已添加 {count} 个文件。当前共 {len(self.files_to_process)} 个。")

    def delete_selected_item(self, event):
        selection = self.listbox_files.curselection()
        if selection:
            index = selection[0]
            del self.files_to_process[index]
            self.listbox_files.delete(index)

    def clear_list(self):
        self.files_to_process = []
        self.listbox_files.delete(0, tk.END)
        self.log("列表已清空。")

    def select_output_folder(self):
        folder = filedialog.askdirectory(initialdir=self.last_output_dir)
        if folder:
            self.output_path_var.set(folder)
            self.last_output_dir = folder
            self.log(f"输出路径已更改为: {folder}")

    # --- 核心逻辑 (多线程版) ---
    def start_processing(self):
        if not self.files_to_process:
            messagebox.showwarning("提示", "请先添加文件！")
            return

        self.processing_active = True
        self.btn_start.config(state='disabled', text="正在并行处理中...", bg="#999999")
        self.log_area.config(state='normal')
        self.log_area.delete(1.0, tk.END)
        self.log_area.config(state='disabled')

        mode = self.mode_var.get()
        user_output_dir = self.output_path_var.get().strip()

        # 启动管理线程
        threading.Thread(target=self.run_batch_conversion, args=(user_output_dir, mode)).start()

    def run_batch_conversion(self, user_output_dir, mode):
        if user_output_dir and not os.path.exists(user_output_dir):
            try:
                os.makedirs(user_output_dir)
            except Exception as e:
                self.log(f"错误: 无法创建目录 - {e}", "error")
                self.finish_task(0, 0)
                return

        total_files = len(self.files_to_process)
        self.progress_var.set(0)
        self.log(f"开始任务: 共 {total_files} 个文件，模式: {mode}")

        # 并行处理设置
        max_workers = min(32, (os.cpu_count() or 1) + 4)

        success_count = 0
        completed_count = 0

        futures = []
        with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
            for source_path in self.files_to_process:
                filename = os.path.basename(source_path)
                if user_output_dir:
                    current_output_dir = user_output_dir
                else:
                    current_output_dir = os.path.join(os.path.dirname(source_path), "output")
                    if not os.path.exists(current_output_dir):
                        os.makedirs(current_output_dir, exist_ok=True)

                unique_filename = self.get_unique_filename(current_output_dir, filename)
                target_path = os.path.join(current_output_dir, unique_filename)

                future = executor.submit(self.convert_file_worker, source_path, target_path, mode)
                futures.append(future)

            for future in concurrent.futures.as_completed(futures):
                result = future.result()
                is_success, msg = result
                if is_success:
                    success_count += 1
                self.log(msg)

                completed_count += 1
                progress = (completed_count / total_files) * 100
                self.progress_var.set(progress)

        self.log("-" * 30)
        self.root.after(0, lambda: self.finish_task(success_count, total_files))

    def convert_file_worker(self, source_path, target_path, mode):
        """单个文件转换逻辑 (运行在子线程中)"""
        filename = os.path.basename(source_path)
        try:
            doc = Document(source_path)

            converter = self.cc_t2s if mode == 't2s' else self.cc_s2t

            # 1. 段落
            for p in doc.paragraphs:
                self.process_paragraph_fast(p, converter, mode)

            # 2. 表格
            for table in doc.tables:
                self.process_table_fast(table, converter, mode)

            # 3. 页眉页脚
            for section in doc.sections:
                for h in [section.header, section.first_page_header, section.even_page_header]:
                    if h:
                        for p in h.paragraphs: self.process_paragraph_fast(p, converter, mode)
                        for t in h.tables: self.process_table_fast(t, converter, mode)
                for f in [section.footer, section.first_page_footer, section.even_page_footer]:
                    if f:
                        for p in f.paragraphs: self.process_paragraph_fast(p, converter, mode)
                        for t in f.tables: self.process_table_fast(t, converter, mode)

            doc.save(target_path)
            del doc

            base_msg = f"[成功] {filename}"
            if os.path.basename(target_path) != filename:
                base_msg += f" (重命名)"
            return True, base_msg

        except Exception as e:
            return False, f"[失败] {filename}: {str(e)}"

    def process_paragraph_fast(self, paragraph, converter, mode):
        if not paragraph.text.strip():
            return

        for run in paragraph.runs:
            text = run.text
            if not text or not text.strip():
                continue

            new_text = converter.convert(text)

            # 仅在繁转简模式下，且 variant_map 不为空时进行修正
            if mode == 't2s' and self.variant_map:
                for old, new in self.variant_map.items():
                    if old in new_text:
                        new_text = new_text.replace(old, new)

            if new_text != text:
                run.text = new_text

            rPr = run._element.get_or_add_rPr()
            rFonts = rPr.get_or_add_rFonts()

            if mode == 't2s':
                run.font.name = 'SimSun'
                rFonts.set(qn('w:eastAsia'), '宋体')
            else:
                run.font.name = 'PMingLiU'
                rFonts.set(qn('w:eastAsia'), '新細明體')

    def process_table_fast(self, table, converter, mode):
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    self.process_paragraph_fast(p, converter, mode)
                for nested_table in cell.tables:
                    self.process_table_fast(nested_table, converter, mode)

    def get_unique_filename(self, directory, filename):
        base, ext = os.path.splitext(filename)
        counter = 1
        new_filename = filename
        while os.path.exists(os.path.join(directory, new_filename)):
            new_filename = f"{base}({counter}){ext}"
            counter += 1
        return new_filename

    def finish_task(self, success, total):
        self.processing_active = False
        self.btn_start.config(state='normal', text="🚀 开始高速并行转换", bg="#0078D7")
        self.progress_var.set(100)

        msg = f"处理完毕！\n成功: {success}\n总数: {total}"
        if success < total:
            msg += "\n\n请查看日志了解失败详情。"
            messagebox.showwarning("部分完成", msg)
        else:
            messagebox.showinfo("完成", msg)

        self.files_to_process = []
        self.listbox_files.delete(0, tk.END)
        gc.collect()


if __name__ == "__main__":
    root = TkinterDnD.Tk()
    app = UniversalWordConverter(root)
    root.mainloop()