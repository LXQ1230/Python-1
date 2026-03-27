import os
import math
import re
import multiprocessing
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
import win32com.client as win32
import pythoncom
from tkinterdnd2 import TkinterDnD, DND_FILES

# =======================================================
# 全局设置
# =======================================================
ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

# 常量 (WPS 和 Office 通用)
wdReplaceAll = 2
wdFormatXMLDocument = 12
wdFormatDocument = 0
wdColorAutomatic = -16777216
wdNoHighlight = 0
wdLineSpaceSingle = 0
wdAlignParagraphJustify = 3


# =======================================================
# 核心工作进程 (修复：兼容 WPS 和 Office)
# =======================================================
def worker_process(file_data, output_root, queue, worker_id):
    pythoncom.CoInitialize()
    word_app = None

    # --- 关键修复：尝试启动不同的应用程序 ---
    app_names = [
        'Word.Application',  # Microsoft Office
        'Kwps.Application',  # WPS Office (新版)
        'Wps.Application'  # WPS Office (旧版)
    ]

    for app_name in app_names:
        try:
            # 尝试启动
            word_app = win32.Dispatch(app_name)
            break  # 如果成功启动，就跳出循环
        except Exception:
            continue  # 如果失败，尝试下一个

    if word_app is None:
        queue.put({"type": "fatal_error", "msg": "未找到 Word 或 WPS 程序！请确认已安装办公软件。"})
        pythoncom.CoUninitialize()
        return
    # -------------------------------------------

    try:
        word_app.Visible = False
        word_app.DisplayAlerts = False
        try:
            word_app.ScreenUpdating = False  # WPS可能不支持此属性，加try保护
        except:
            pass

        for source_path, input_root_dir in file_data:
            filename = os.path.basename(source_path)
            error_msg = None
            try:
                # 路径计算
                if input_root_dir:
                    rel_path = os.path.relpath(os.path.dirname(source_path), input_root_dir)
                    target_dir = os.path.join(output_root, rel_path)
                else:
                    target_dir = output_root

                if not os.path.exists(target_dir):
                    os.makedirs(target_dir)
                target_path = os.path.join(target_dir, filename)

                # 打开文档
                doc = word_app.Documents.Open(FileName=os.path.abspath(source_path),
                                              ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False)

                # --- 宏操作 ---
                find_obj = doc.Content.Find
                replacements = [("[ 　]{1,}", "", True), (".", "。", False), ("^p", "9", False), ("9{2,}", "9", True),
                                ("0{1,}", "", True)]

                for txt, repl, wild in replacements:
                    find_obj.ClearFormatting();
                    find_obj.Replacement.ClearFormatting()
                    find_obj.Text = txt;
                    find_obj.Replacement.Text = repl;
                    find_obj.MatchWildcards = wild
                    find_obj.Execute(Replace=wdReplaceAll)

                # 格式化 (加 try 防止 WPS 对某些属性支持不全报错)
                try:
                    rng = doc.Content
                    rng.Font.NameFarEast = "宋体";
                    rng.Font.NameAscii = "Times New Roman";
                    rng.Font.NameOther = "Times New Roman"
                    rng.Font.Size = 10.5;
                    rng.Font.Color = wdColorAutomatic
                    rng.HighlightColorIndex = wdNoHighlight;
                    rng.Shading.BackgroundPatternColor = wdColorAutomatic
                except:
                    pass

                try:
                    for para in doc.Paragraphs:
                        pf = para.Format
                        pf.FirstLineIndent = 0;
                        pf.SpaceBefore = 0;
                        pf.SpaceAfter = 0
                        pf.LineSpacingRule = wdLineSpaceSingle;
                        pf.Alignment = wdAlignParagraphJustify
                except:
                    pass
                # --- 结束 ---

                save_fmt = wdFormatXMLDocument if filename.lower().endswith('.docx') else wdFormatDocument
                doc.SaveAs2(FileName=os.path.abspath(target_path), FileFormat=save_fmt)
                doc.Close()
            except Exception as e:
                error_msg = str(e)
                try:
                    doc.Close(SaveChanges=False)
                except:
                    pass

            queue.put({"type": "progress", "file": filename, "worker": worker_id, "error": error_msg})

    except Exception as e:
        queue.put({"type": "fatal_error", "msg": str(e)})
    finally:
        if word_app:
            try:
                word_app.Quit()
            except:
                pass
        pythoncom.CoUninitialize()


# =======================================================
# GUI 主程序 (保持不变)
# =======================================================
class HybridWordApp(ctk.CTk, TkinterDnD.DnDWrapper):
    def __init__(self):
        super().__init__()
        self.TkdndVersion = TkinterDnD._require(self)
        self.title("Word 全能批量处理器 (WPS/Office兼容版)")
        self.geometry("750x600")
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(5, weight=1)

        self.input_display_var = tk.StringVar()
        self.output_path_var = tk.StringVar()
        self.source_files_list = []
        self.source_root_dir = None
        self.manager = multiprocessing.Manager()
        self.msg_queue = None
        self.worker_pool = []
        self.is_running = False
        self.cpu_total = os.cpu_count() or 4
        self.worker_count = max(1, self.cpu_total // 2)

        self._init_ui()

    def _init_ui(self):
        ctk.CTkLabel(self, text="Word 智能批量处理", font=("Microsoft YaHei UI", 22, "bold")).grid(row=0, column=0,
                                                                                                   padx=20,
                                                                                                   pady=(25, 10),
                                                                                                   sticky="w")
        ctk.CTkLabel(self, text="支持 WPS 和 Office | 支持拖拽", text_color="gray").grid(row=1, column=0, padx=20,
                                                                                         pady=(0, 10), sticky="w")

        in_frame = ctk.CTkFrame(self)
        in_frame.grid(row=2, column=0, padx=20, pady=5, sticky="ew")
        in_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(in_frame, text="输入源:").grid(row=0, column=0, padx=15, pady=15)
        self.entry_in = ctk.CTkEntry(in_frame, textvariable=self.input_display_var,
                                     placeholder_text="拖拽文件/文件夹到这里...")
        self.entry_in.grid(row=0, column=1, padx=5, sticky="ew")
        btn_box = ctk.CTkFrame(in_frame, fg_color="transparent")
        btn_box.grid(row=0, column=2, padx=5)
        ctk.CTkButton(btn_box, text="📁 文件夹", width=80, command=self.sel_folder).pack(side="left", padx=2)
        ctk.CTkButton(btn_box, text="📄 文件", width=80, command=self.sel_files).pack(side="left", padx=2)

        self.entry_in.drop_target_register(DND_FILES)
        self.entry_in.dnd_bind('<<Drop>>', self.drop_input)

        out_frame = ctk.CTkFrame(self)
        out_frame.grid(row=3, column=0, padx=20, pady=5, sticky="ew")
        out_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(out_frame, text="保存至:").grid(row=0, column=0, padx=15, pady=15)
        self.entry_out = ctk.CTkEntry(out_frame, textvariable=self.output_path_var,
                                      placeholder_text="处理结果存放位置...")
        self.entry_out.grid(row=0, column=1, padx=5, sticky="ew")
        ctk.CTkButton(out_frame, text="📂 选择", width=80, command=self.sel_out).grid(row=0, column=2, padx=15)

        self.entry_out.drop_target_register(DND_FILES)
        self.entry_out.dnd_bind('<<Drop>>', self.drop_output)

        self.btn_run = ctk.CTkButton(self, text="开始处理", height=50, font=("Microsoft YaHei UI", 15, "bold"),
                                     command=self.start_processing)
        self.btn_run.grid(row=4, column=0, padx=20, pady=20, sticky="ew")

        self.progress_bar = ctk.CTkProgressBar(self)
        self.progress_bar.grid(row=5, column=0, padx=20, pady=(0, 10), sticky="new")
        self.progress_bar.set(0)

        self.log_box = ctk.CTkTextbox(self, font=("Consolas", 11))
        self.log_box.grid(row=5, column=0, padx=20, pady=(20, 20), sticky="nsew")
        self.log_box.insert("0.0", ">>> 系统自检：如果安装的是 WPS，本程序已自动切换兼容模式。\n")
        self.log_box.configure(state="disabled")

    def sel_folder(self):
        p = filedialog.askdirectory()
        if p:
            self.source_root_dir = p
            self.source_files_list = []
            self.input_display_var.set(f"[文件夹] {p}")

    def sel_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Word Documents", "*.doc;*.docx")])
        if files:
            self.source_root_dir = None
            self.source_files_list = list(files)
            self.input_display_var.set(f"[文件模式] 已选中 {len(files)} 个文件")

    def sel_out(self):
        p = filedialog.askdirectory()
        if p: self.output_path_var.set(p)

    def drop_input(self, event):
        paths = self.parse_dnd_paths(event.data)
        if not paths: return
        if len(paths) == 1 and os.path.isdir(paths[0]):
            self.source_root_dir = paths[0];
            self.source_files_list = []
            self.input_display_var.set(f"[文件夹] {paths[0]}")
        else:
            valid = [p for p in paths if p.lower().endswith(('.doc', '.docx'))]
            if valid:
                self.source_root_dir = None;
                self.source_files_list = valid
                self.input_display_var.set(f"[文件模式] 已选中 {len(valid)} 个文件")

    def drop_output(self, event):
        paths = self.parse_dnd_paths(event.data)
        if paths and os.path.isdir(paths[0]): self.output_path_var.set(paths[0])

    def parse_dnd_paths(self, data):
        pattern = re.compile(r'\{(?P<quoted>.*?)\}|(?P<plain>\S+)')
        paths = []
        for match in pattern.finditer(data):
            if match.group('quoted'):
                paths.append(match.group('quoted'))
            else:
                paths.append(match.group('plain'))
        return paths

    def log(self, msg):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", msg + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def start_processing(self):
        out_dir = self.output_path_var.get()
        if not out_dir: return messagebox.showwarning("提示", "请选择保存位置")
        tasks = []
        if self.source_root_dir:
            for r, d, f in os.walk(self.source_root_dir):
                for file in f:
                    if file.lower().endswith(('.doc', '.docx')) and not file.startswith('~$'):
                        tasks.append((os.path.join(r, file), self.source_root_dir))
        elif self.source_files_list:
            for f in self.source_files_list: tasks.append((f, None))
        else:
            return messagebox.showwarning("提示", "请选择输入源")

        if not tasks: return messagebox.showinfo("提示", "未找到文档")

        self.btn_run.configure(state="disabled", text="处理中...")
        self.log_box.configure(state="normal");
        self.log_box.delete("0.0", "end");
        self.log_box.configure(state="disabled")
        self.progress_bar.set(0)

        chunk_size = math.ceil(len(tasks) / self.worker_count)
        chunks = [tasks[i:i + chunk_size] for i in range(0, len(tasks), chunk_size)]
        self.log(f">>> 启动处理 {len(tasks)} 个任务...")

        self.msg_queue = self.manager.Queue()
        self.worker_pool = []
        for i, chunk in enumerate(chunks):
            p = multiprocessing.Process(target=worker_process, args=(chunk, out_dir, self.msg_queue, i + 1))
            p.daemon = True
            p.start()
            self.worker_pool.append(p)

        self.is_running = True
        self.processed_count = 0
        self.total_files = len(tasks)
        self.after(100, self.check_queue)

    def check_queue(self):
        if not self.is_running: return
        try:
            while not self.msg_queue.empty():
                msg = self.msg_queue.get_nowait()
                if msg['type'] == 'progress':
                    self.processed_count += 1
                    self.progress_bar.set(self.processed_count / self.total_files)
                    status = "✅" if not msg['error'] else "❌"
                    log_msg = f"{status} {msg['file']}"
                    if msg['error']: log_msg += f" ({msg['error']})"
                    self.log(log_msg)
                elif msg['type'] == 'fatal_error':
                    self.log(f"!!! 致命错误: {msg['msg']}")
        except:
            pass

        if not any(p.is_alive() for p in self.worker_pool) and self.msg_queue.empty():
            self.is_running = False
            self.btn_run.configure(state="normal", text="开始处理")
            self.progress_bar.set(1)
            self.log("-" * 30);
            self.log(f"完成！已保存至: {self.output_path_var.get()}")
            messagebox.showinfo("完成", "任务结束")
        else:
            self.after(200, self.check_queue)


if __name__ == "__main__":
    multiprocessing.freeze_support()
    app = HybridWordApp()
    app.mainloop()