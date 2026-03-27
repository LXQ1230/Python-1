import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import threading
import sys
import os
import re
from pathlib import Path
import time
import queue
import concurrent.futures
import platform
import subprocess

# --- 核心依赖检查：python-docx ---
try:
    from docx import Document
    from docx.shared import Pt, Cm
    from docx.oxml.ns import qn
    from docx.enum.text import WD_LINE_SPACING
except ImportError:
    import tkinter.messagebox

    root = tk.Tk()
    root.withdraw()
    tkinter.messagebox.showerror("依赖缺失", "缺少 python-docx 库！\n请运行命令: pip install python-docx")
    sys.exit(1)

# --- 拖拽依赖检查 (实现优雅降级) ---
DND_SUPPORT = False
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    DND_SUPPORT = True
    BaseRoot = TkinterDnD.Tk
except ImportError:
    BaseRoot = tk.Tk
    print("提示: 未检测到 tkinterdnd2，拖拽功能已禁用。")


class Config:
    """全局配置类"""

    def __init__(self):
        self.font_name_en = 'Times New Roman'
        self.font_name_cn = '宋体'
        self.font_size = 12
        self.line_spacing = 1.5
        self.margin_cm = 2.54


class DocxConverter:
    """转换核心逻辑"""

    def __init__(self, msg_queue, config):
        self.queue = msg_queue
        self.config = config
        self.stop_flag = False
        self.encodings = ['utf-8', 'utf-8-sig', 'gb18030', 'gbk', 'utf-16', 'big5']

    def sanitize_text(self, text):
        return re.sub(r'[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]', '', text)

    def get_content(self, file_path):
        for enc in self.encodings:
            try:
                with open(file_path, 'r', encoding=enc) as f:
                    return f.read(), enc
            except UnicodeDecodeError:
                continue
            except Exception:
                break
        try:
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                return f.read(), "utf-8(forced)"
        except:
            raise ValueError("无法识别文件编码")

    def apply_doc_style(self, doc):
        section = doc.sections[0]
        m = self.config.margin_cm
        section.top_margin = Cm(m)
        section.bottom_margin = Cm(m)
        section.left_margin = Cm(m)
        section.right_margin = Cm(m)

        style = doc.styles['Normal']
        font = style.font
        font.name = self.config.font_name_en
        font.size = Pt(self.config.font_size)
        style.element.rPr.rFonts.set(qn('w:eastAsia'), self.config.font_name_cn)

        p_format = style.paragraph_format
        p_format.first_line_indent = Pt(self.config.font_size * 2)

        if self.config.line_spacing == 1.0:
            p_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        elif self.config.line_spacing == 1.5:
            p_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        elif self.config.line_spacing == 2.0:
            p_format.line_spacing_rule = WD_LINE_SPACING.DOUBLE
        else:
            p_format.line_spacing = self.config.line_spacing

        p_format.space_after = Pt(0)
        p_format.space_before = Pt(0)

    def process_files(self, file_list, output_dir):
        output_path = Path(output_dir)
        total_files = len(file_list)

        self.queue.put(("log", f"🚀 开始处理，共 {total_files} 个文件..."))
        self.queue.put(
            ("log", f"⚙️ 样式: {self.config.font_name_cn}/{self.config.font_size}pt, 行距 {self.config.line_spacing}"))

        success_count = 0
        processed_count = 0
        max_workers = min(32, (os.cpu_count() or 4) + 2)

        with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = []
            for txt_file in file_list:
                if self.stop_flag: break
                futures.append(executor.submit(self._convert_single, txt_file, output_path))

            for future in concurrent.futures.as_completed(futures):
                if self.stop_flag:
                    self.queue.put(("log", "🛑 任务已停止"))
                    break

                processed_count += 1
                res = future.result()
                if res: success_count += 1

                progress = (processed_count / total_files) * 100
                self.queue.put(("progress", progress))

        if not self.stop_flag:
            self.queue.put(("done", (success_count, total_files)))

    def _convert_single(self, txt_file, output_path):
        try:
            content, enc = self.get_content(txt_file)
            clean_content = self.sanitize_text(content)

            if not clean_content.strip():
                self.queue.put(("log", f"⚠️ 跳过空内容: {txt_file.name}"))
                return False

            doc = Document()
            self.apply_doc_style(doc)

            for line in clean_content.splitlines():
                line = line.strip()
                if line:
                    doc.add_paragraph(line)

            out_file = output_path / (txt_file.stem + ".docx")
            temp_file = output_path / (txt_file.stem + "_temp.docx")
            
            # 先保存为临时文件
            doc.save(temp_file)
            
            # 然后重命名为最终文件名，触发Windows重新识别文件类型
            if out_file.exists():
                out_file.unlink()
            temp_file.rename(out_file)
            
            return True
        except Exception as e:
            self.queue.put(("log", f"❌ 出错: {txt_file.name} -> {str(e)}"))
            return False


class SettingsDialog(tk.Toplevel):
    """排版设置弹窗"""

    def __init__(self, parent, config):
        super().__init__(parent)
        self.title("⚙️ 排版设置")
        self.geometry("400x350")
        self.config = config
        self.create_widgets()

        # 居中显示
        self.update_idletasks()
        width = self.winfo_width()
        height = self.winfo_height()
        x = parent.winfo_x() + (parent.winfo_width() // 2) - (width // 2)
        y = parent.winfo_y() + (parent.winfo_height() // 2) - (height // 2)
        self.geometry(f"+{x}+{y}")
        
        # 设置窗口样式
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

    def create_widgets(self):
        # 添加标题栏
        header = ttk.Frame(self, padding=15)
        header.pack(fill="x", pady=(0, 10))
        ttk.Label(header, text="📝 文档排版设置", font=("微软雅黑", 14, "bold"), foreground="#2C3E50").pack(side="left")
        
        # 添加分隔线
        separator = ttk.Separator(self, orient="horizontal")
        separator.pack(fill="x", pady=(0, 15))
        
        # 主要内容
        frm = ttk.Frame(self, padding=20)
        frm.pack(fill="both", expand=True)

        # 中文字体设置
        font_frame = ttk.Frame(frm)
        font_frame.pack(fill="x", pady=10)
        ttk.Label(font_frame, text="中文字体:", width=10, font=("微软雅黑", 10, "bold")).pack(side="left", padx=(0, 10))
        self.cb_font = ttk.Combobox(font_frame, values=["宋体", "黑体", "楷体", "仿宋", "微软雅黑"], 
                                   state="readonly", font=("微软雅黑", 10), width=20)
        self.cb_font.set(self.config.font_name_cn)
        self.cb_font.pack(side="left", fill="x", expand=True)

        # 字号设置
        size_frame = ttk.Frame(frm)
        size_frame.pack(fill="x", pady=10)
        ttk.Label(size_frame, text="字号 (pt):", width=10, font=("微软雅黑", 10, "bold")).pack(side="left", padx=(0, 10))
        self.sp_size = ttk.Spinbox(size_frame, from_=8, to=72, width=20, font=("微软雅黑", 10))
        self.sp_size.set(self.config.font_size)
        self.sp_size.pack(side="left", fill="x", expand=True)

        # 行距设置
        line_frame = ttk.Frame(frm)
        line_frame.pack(fill="x", pady=10)
        ttk.Label(line_frame, text="行距:", width=10, font=("微软雅黑", 10, "bold")).pack(side="left", padx=(0, 10))
        self.cb_line = ttk.Combobox(line_frame, values=["1.0", "1.5", "2.0"], 
                                   state="readonly", font=("微软雅黑", 10), width=20)
        self.cb_line.set(str(self.config.line_spacing))
        self.cb_line.pack(side="left", fill="x", expand=True)

        # 页边距设置
        margin_frame = ttk.Frame(frm)
        margin_frame.pack(fill="x", pady=10)
        ttk.Label(margin_frame, text="页边距 (cm):", width=10, font=("微软雅黑", 10, "bold")).pack(side="left", padx=(0, 10))
        self.sp_margin = ttk.Spinbox(margin_frame, from_=0.5, to=5.0, increment=0.1, 
                                   width=20, font=("微软雅黑", 10))
        self.sp_margin.set(self.config.margin_cm)
        self.sp_margin.pack(side="left", fill="x", expand=True)

        # 按钮区域
        btn_frame = ttk.Frame(self, padding=20)
        btn_frame.pack(fill="x")
        ttk.Button(btn_frame, text="✅ 确定保存", command=self.on_save, 
                  style="Accent.TButton", padding=(15, 8)).pack(fill="x")

    def on_save(self):
        try:
            self.config.font_name_cn = self.cb_font.get()
            self.config.font_size = int(self.sp_size.get())
            self.config.line_spacing = float(self.cb_line.get())
            self.config.margin_cm = float(self.sp_margin.get())
            self.destroy()
        except ValueError:
            messagebox.showerror("错误", "请输入有效的数字")


class AppGUI(BaseRoot):
    def __init__(self):
        super().__init__()
        # 移除了标题中的“支持拖拽”文字，保持清爽
        self.title("TXT 转 Word 专业版")
        self.geometry("750x620")  # 稍微调小一点高度，因为去掉了提示框
        self.center_window()

        self.config = Config()
        self.msg_queue = queue.Queue()
        self.selected_files = []
        self.converter = None

        self.setup_styles()
        self.create_widgets()

        if DND_SUPPORT:
            self.register_dnd()

        self.after(100, self.process_queue)

    def center_window(self):
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = (screen_width - 750) // 2
        y = (screen_height - 620) // 2
        self.geometry(f"+{x}+{y}")

    def setup_styles(self):
        style = ttk.Style()
        try:
            style.theme_use('clam')
        except:
            pass
        
        # 基础样式
        style.configure(".", font=("微软雅黑", 10))
        
        # 按钮样式
        style.configure("Accent.TButton", foreground="white", background="#0078D7", 
                        font=("微软雅黑", 10, "bold"), borderwidth=0, padding=(10, 5))
        style.map("Accent.TButton", 
                  background=[('active', '#005A9E'), ('disabled', '#cccccc')],
                  relief=[('pressed', 'sunken'), ('!pressed', 'raised')])
        
        style.configure("Success.TButton", foreground="white", background="#107C10", 
                        font=("微软雅黑", 10, "bold"), borderwidth=0, padding=(10, 5))
        style.map("Success.TButton", 
                  background=[('active', '#0B5A0B'), ('disabled', '#cccccc')],
                  relief=[('pressed', 'sunken'), ('!pressed', 'raised')])
        
        style.configure("Danger.TButton", foreground="white", background="#D13438", 
                        font=("微软雅黑", 10, "bold"), borderwidth=0, padding=(10, 5))
        style.map("Danger.TButton", 
                  background=[('active', '#B32428'), ('disabled', '#cccccc')],
                  relief=[('pressed', 'sunken'), ('!pressed', 'raised')])
        
        # 进度条样式
        style.configure("TProgressbar", thickness=15, background="#0078D7")
        style.configure("TProgressbar.trough", background="#E6E6E6")
        
        # 输入框样式
        style.configure("TEntry", padding=(8, 5), borderwidth=1, relief="solid")
        style.map("TEntry", 
                  bordercolor=[('focus', '#0078D7'), ('!focus', '#CCCCCC')],
                  relief=[('focus', 'solid'), ('!focus', 'solid')])
        
        # 标签框架样式
        style.configure("TLabelframe", padding=15, borderwidth=1, relief="solid")
        style.configure("TLabelframe.Label", font=("微软雅黑", 10, "bold"), foreground="#333333")

    def create_widgets(self):
        main = ttk.Frame(self, padding="20")
        main.pack(fill="both", expand=True)

        # 头部
        head = ttk.Frame(main)
        head.pack(fill="x", pady=(0, 15))
        # 添加标题和图标
        title_frame = ttk.Frame(head)
        title_frame.pack(side="left", fill="both", expand=True)
        ttk.Label(title_frame, text="📄 文本批量转 Word", font=("微软雅黑", 18, "bold"), foreground="#2C3E50").pack(side="left")
        ttk.Label(title_frame, text="专业版", font=("微软雅黑", 10, "normal"), foreground="#7F8C8D").pack(side="left", padx=(10, 0))
        # 设置按钮美化
        ttk.Button(head, text="⚙️ 排版设置", style="TButton", command=self.open_settings, padding=(8, 4)).pack(side="right")

        # 添加分隔线
        separator = ttk.Separator(main, orient="horizontal")
        separator.pack(fill="x", pady=(0, 15))

        # 模式与文件
        # 为了支持拖拽到整个区域，我们给这个LabelFrame保存一个引用
        self.file_frame = ttk.LabelFrame(main, text=" 📁 文件来源 ", padding="15")
        self.file_frame.pack(fill="x", pady=(0, 15))

        self.mode_var = tk.StringVar(value="folder")

        f_top = ttk.Frame(self.file_frame)
        f_top.pack(fill="x", pady=(0, 10))
        # 美化单选按钮
        mode_frame = ttk.Frame(f_top)
        mode_frame.pack(side="left")
        ttk.Radiobutton(mode_frame, text="文件夹模式", variable=self.mode_var, value="folder",
                        command=self.on_mode_change, padding=(10, 5)).pack(side="left", padx=15)
        ttk.Radiobutton(mode_frame, text="单文件模式", variable=self.mode_var, value="files",
                        command=self.on_mode_change, padding=(10, 5)).pack(side="left", padx=15)

        f_mid = ttk.Frame(self.file_frame)
        f_mid.pack(fill="x")
        self.lbl_input = ttk.Label(f_mid, text="源路径:", width=8, font=("微软雅黑", 10, "bold"))
        self.lbl_input.pack(side="left", padx=(0, 5))

        self.entry_input = ttk.Entry(f_mid, font=("微软雅黑", 10))
        self.entry_input.pack(side="left", fill="x", expand=True, padx=5)

        self.btn_browse = ttk.Button(f_mid, text="浏览...", command=self.select_source, padding=(10, 2))
        self.btn_browse.pack(side="left", padx=(5, 0))

        # 输出设置
        out_frame = ttk.LabelFrame(main, text=" 💾 输出设置 ", padding="15")
        out_frame.pack(fill="x", pady=(0, 15))
        
        f_out = ttk.Frame(out_frame)
        f_out.pack(fill="x")
        ttk.Label(f_out, text="保存位置:", width=8, font=("微软雅黑", 10, "bold")).pack(side="left", padx=(0, 5))
        self.entry_output = ttk.Entry(f_out, font=("微软雅黑", 10))
        self.entry_output.pack(side="left", fill="x", expand=True, padx=5)
        ttk.Button(f_out, text="浏览...", command=self.select_output, padding=(10, 2)).pack(side="left", padx=(5, 0))

        # 操作区
        action_frame = ttk.Frame(main)
        action_frame.pack(fill="x", pady=(0, 15))

        self.btn_start = ttk.Button(action_frame, text="🚀 开始转换", style="Accent.TButton", command=self.start_task)
        self.btn_start.pack(side="left", fill="x", expand=True, padx=(0, 10))

        self.btn_stop = ttk.Button(action_frame, text="🛑 停止", style="Danger.TButton", state="disabled",
                                   command=self.stop_task, padding=(10, 0))
        self.btn_stop.pack(side="left", padx=5)

        self.btn_open = ttk.Button(action_frame, text="📁 打开输出目录", style="Success.TButton", state="disabled",
                                   command=self.open_output_dir, padding=(10, 0))
        self.btn_open.pack(side="left", padx=(5, 0))

        # 进度条
        progress_frame = ttk.LabelFrame(main, text=" ⏳ 转换进度 ", padding="15")
        progress_frame.pack(fill="x", pady=(0, 15))
        self.progress = ttk.Progressbar(progress_frame, orient="horizontal", mode="determinate")
        self.progress.pack(fill="x")

        # 日志
        log_frame = ttk.LabelFrame(main, text=" 📋 运行日志 ", padding="15")
        log_frame.pack(fill="both", expand=True)
        # 美化日志区域
        log_inner = ttk.Frame(log_frame)
        log_inner.pack(fill="both", expand=True)
        self.log_area = scrolledtext.ScrolledText(log_inner, state='disabled', 
                                                font=("Consolas", 10), 
                                                bg="#F8F9FA", 
                                                fg="#2C3E50",
                                                insertbackground="#3498DB",
                                                borderwidth=1, 
                                                relief="solid")
        self.log_area.pack(fill="both", expand=True, padx=2, pady=2)

    def register_dnd(self):
        """注册拖拽 - 绑定到输入框和文件区域"""
        # 绑定到输入框
        self.entry_input.drop_target_register(DND_FILES)
        self.entry_input.dnd_bind('<<Drop>>', self.drop_handler)
        # 绑定到整个文件选择区域，方便用户盲拖
        self.file_frame.drop_target_register(DND_FILES)
        self.file_frame.dnd_bind('<<Drop>>', self.drop_handler)

    def drop_handler(self, event):
        if not event.data: return
        files_str = self.tk.splitlist(event.data)
        if not files_str: return

        paths = [Path(f) for f in files_str]
        txt_files = []
        is_folder_mode = False

        for p in paths:
            if p.is_dir():
                is_folder_mode = True
                txt_files.extend(list(p.glob('*.txt')))
            elif p.is_file() and p.suffix.lower() == '.txt':
                txt_files.append(p)

        if is_folder_mode:
            self.mode_var.set("folder")
            self.entry_input.delete(0, tk.END)
            self.entry_input.insert(0, str(paths[0]))
            self.log_msg(f"📂 识别为文件夹模式: {paths[0]}")
            self.log_msg(f"  扫描到 {len(txt_files)} 个 TXT 文件")
            if txt_files:
                self.log_msg("  文件列表:")
                for i, file in enumerate(txt_files[:10], 1):  # 最多显示10个文件
                    self.log_msg(f"    {i}. {file.name}")
                if len(txt_files) > 10:
                    self.log_msg(f"    ... 等 {len(txt_files) - 10} 个文件")
        else:
            self.mode_var.set("files")
            self.entry_input.delete(0, tk.END)
            self.entry_input.insert(0, f"已拖入 {len(txt_files)} 个文件")
            self.log_msg(f"📄 识别为文件模式，已添加 {len(txt_files)} 个文件")
            self.log_msg("  文件列表:")
            for i, file in enumerate(txt_files[:10], 1):  # 最多显示10个文件
                self.log_msg(f"    {i}. {file.name}")
            if len(txt_files) > 10:
                self.log_msg(f"    ... 等 {len(txt_files) - 10} 个文件")

        self.selected_files = sorted(list(set(txt_files)))
        self.on_mode_change()

    def open_settings(self):
        SettingsDialog(self, self.config)

    def on_mode_change(self):
        mode = self.mode_var.get()
        if mode == "folder":
            self.lbl_input.config(text="文件夹:")
        else:
            self.lbl_input.config(text="文件:")

    def select_source(self):
        if self.mode_var.get() == "folder":
            path = filedialog.askdirectory()
            if path:
                self.entry_input.delete(0, tk.END)
                self.entry_input.insert(0, path)
                self.selected_files = list(Path(path).glob('*.txt'))
                self.log_msg(f"📂 选中文件夹: {path}")
                self.log_msg(f"  包含 {len(self.selected_files)} 个 TXT 文件")
                if self.selected_files:
                    self.log_msg("  文件列表:")
                    for i, file in enumerate(self.selected_files[:10], 1):  # 最多显示10个文件
                        self.log_msg(f"    {i}. {file.name}")
                    if len(self.selected_files) > 10:
                        self.log_msg(f"    ... 等 {len(self.selected_files) - 10} 个文件")
        else:
            files = filedialog.askopenfilenames(filetypes=[("Text", "*.txt")])
            if files:
                self.selected_files = [Path(f) for f in files]
                self.entry_input.delete(0, tk.END)
                self.entry_input.insert(0, f"已选中 {len(files)} 个文件")
                self.log_msg(f"📄 已手动选择 {len(files)} 个文件")
                self.log_msg("  文件列表:")
                for i, file in enumerate(self.selected_files[:10], 1):  # 最多显示10个文件
                    self.log_msg(f"    {i}. {file.name}")
                if len(self.selected_files) > 10:
                    self.log_msg(f"    ... 等 {len(self.selected_files) - 10} 个文件")

    def select_output(self):
        path = filedialog.askdirectory()
        if path:
            self.entry_output.delete(0, tk.END)
            self.entry_output.insert(0, path)

    def log_msg(self, msg):
        self.log_area.config(state='normal')
        self.log_area.insert(tk.END, str(msg) + "\n")
        self.log_area.see(tk.END)
        self.log_area.config(state='disabled')

    def start_task(self):
        input_val = self.entry_input.get()
        if not self.selected_files and input_val:
            p = Path(input_val)
            if self.mode_var.get() == "folder" and p.is_dir():
                self.selected_files = list(p.glob('*.txt'))

        if not self.selected_files:
            messagebox.showwarning("提示", "请先选择文件！")
            return

        out_dir = self.entry_output.get().strip()
        if not out_dir:
            out_dir = str(self.selected_files[0].parent / "Word转换结果")
            self.entry_output.delete(0, tk.END)
            self.entry_output.insert(0, out_dir)

        if not os.path.exists(out_dir):
            try:
                os.makedirs(out_dir)
            except Exception as e:
                messagebox.showerror("错误", f"无法创建文件夹: {e}")
                return

        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        self.btn_open.config(state="disabled")
        self.progress['value'] = 0
        self.log_area.config(state='normal')
        self.log_area.delete(1.0, tk.END)
        self.log_area.config(state='disabled')

        self.converter = DocxConverter(self.msg_queue, self.config)

        t = threading.Thread(target=self.converter.process_files, args=(self.selected_files, out_dir))
        t.daemon = True
        t.start()

    def stop_task(self):
        if self.converter:
            self.converter.stop_flag = True
            self.btn_stop.config(state="disabled")
            self.log_msg("⏳ 正在停止...")

    def process_queue(self):
        try:
            while True:
                type_, content = self.msg_queue.get_nowait()
                if type_ == "log":
                    self.log_msg(content)
                elif type_ == "progress":
                    self.progress['value'] = float(content)
                elif type_ == "done":
                    success, total = content
                    messagebox.showinfo("完成", f"处理完毕！\n成功: {success} / 总计: {total}")
                    self.reset_ui_state()
                    self.btn_open.config(state="normal")
                self.msg_queue.task_done()
        except queue.Empty:
            pass
        finally:
            self.after(100, self.process_queue)

    def reset_ui_state(self):
        self.btn_start.config(state="normal")
        self.btn_stop.config(state="disabled")

    def open_output_dir(self):
        path = self.entry_output.get()
        if os.path.isdir(path):
            if platform.system() == "Windows":
                os.startfile(path)
            elif platform.system() == "Darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])


if __name__ == "__main__":
    app = AppGUI()
    app.mainloop()