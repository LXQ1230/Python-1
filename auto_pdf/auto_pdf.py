import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk
import img2pdf
import re
from PIL import Image
import io
from pathlib import Path
import concurrent.futures
import queue
import threading


class PDFConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("全能图片转PDF工具")
        self.root.geometry("750x600")

        # 变量存储
        self.source_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.is_running = False
        self.msg_queue = queue.Queue()

        # 并发控制：CPU核心数 + 2
        self.max_workers = os.cpu_count() + 2 if os.cpu_count() else 4

        self._init_ui()

    def _init_ui(self):
        style = ttk.Style()
        style.configure("TButton", font=("Microsoft YaHei", 9))
        style.configure("TLabel", font=("Microsoft YaHei", 10))

        padding_opts = {'padx': 10, 'pady': 5}

        # --- 1. 顶部设置 ---
        top_frame = ttk.LabelFrame(self.root, text="任务设置", padding=10)
        top_frame.pack(fill="x", **padding_opts)

        # 源目录
        ttk.Label(top_frame, text="目标文件夹:").grid(row=0, column=0, sticky="w")
        entry_src = ttk.Entry(top_frame, textvariable=self.source_path, width=65)
        entry_src.grid(row=0, column=1, padx=5)
        ttk.Button(top_frame, text="📂 选择文件夹", command=self.select_source).grid(row=0, column=2)

        # 提示标签
        tip_label = ttk.Label(top_frame,foreground="gray", font=("Microsoft YaHei", 8))
        tip_label.grid(row=1, column=1, sticky="w", pady=(0, 5))

        # 输出目录
        ttk.Label(top_frame, text="PDF保存位置:").grid(row=2, column=0, sticky="w")
        ttk.Entry(top_frame, textvariable=self.output_path, width=65).grid(row=2, column=1, padx=5)
        ttk.Button(top_frame, text="📂 选择位置", command=self.select_output).grid(row=2, column=2)

        # --- 2. 状态信息 ---
        info_frame = ttk.Frame(self.root)
        info_frame.pack(fill="x", padx=15, pady=5)
        self.status_label = ttk.Label(info_frame, text=f"就绪 | 线程池容量: {self.max_workers}", foreground="#555")
        self.status_label.pack(side="left")

        # --- 3. 核心操作 ---
        btn_frame = ttk.Frame(self.root)
        btn_frame.pack(fill="x", pady=5, padx=10)

        self.start_btn = ttk.Button(btn_frame, text="🚀 开始智能转换", command=self.start_processing)
        self.start_btn.pack(side="left", fill="x", expand=True, padx=5)

        ttk.Button(btn_frame, text="退出", command=self.root.quit).pack(side="right", padx=5)

        # --- 4. 进度条 ---
        self.progress = ttk.Progressbar(self.root, orient="horizontal", mode="determinate")
        self.progress.pack(fill="x", padx=15, pady=5)

        # --- 5. 日志区 ---
        log_frame = ttk.LabelFrame(self.root, text="执行日志", padding=5)
        log_frame.pack(fill="both", expand=True, **padding_opts)

        self.log_text = scrolledtext.ScrolledText(log_frame, state='disabled', height=12, font=("Consolas", 9))
        self.log_text.pack(fill="both", expand=True)

    def log_to_ui(self, message):
        self.msg_queue.put(("log", message))

    def update_progress(self, current, total):
        self.msg_queue.put(("progress", current, total))

    def process_queue(self):
        try:
            while True:
                msg_type, *data = self.msg_queue.get_nowait()

                if msg_type == "log":
                    text = data[0]
                    self.log_text.config(state='normal')
                    self.log_text.insert(tk.END, text + "\n")
                    self.log_text.see(tk.END)
                    self.log_text.config(state='disabled')

                elif msg_type == "progress":
                    curr, total = data
                    val = (curr / total) * 100
                    self.progress['value'] = val
                    self.status_label.config(text=f"正在处理: {curr}/{total} ...")

                elif msg_type == "done":
                    success, total = data
                    self.end_process(success, total)
                    return

        except queue.Empty:
            pass

        if self.is_running:
            self.root.after(100, self.process_queue)

    def select_source(self):
        path = filedialog.askdirectory()
        if path:
            self.source_path.set(path)
            # 如果输出路径未设置，默认设为源路径
            if not self.output_path.get():
                self.output_path.set(path)

    def select_output(self):
        path = filedialog.askdirectory()
        if path:
            self.output_path.set(path)

    # --- 核心逻辑 ---
    @staticmethod
    def natural_sort_key(s):
        return [int(text) if text.isdigit() else text.lower()
                for text in re.split(r'(\d+)', str(s))]

    @staticmethod
    def has_images(folder_path):
        """快速检查文件夹内是否有支持的图片"""
        valid_exts = {'.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp', '.webp'}
        for f in folder_path.iterdir():
            if f.is_file() and f.suffix.lower() in valid_exts:
                return True
        return False

    @staticmethod
    def convert_task(folder_path, pdf_name_stem, output_dir):
        """
        单个转换任务
        :param folder_path: 图片所在的文件夹路径
        :param pdf_name_stem: 生成PDF的文件名(不含后缀)
        :param output_dir: 保存路径
        """
        try:
            pdf_name = f"{pdf_name_stem}.pdf"
            save_path = output_dir / pdf_name

            valid_exts = {'.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp', '.webp'}

            # 扫描并排序
            images = [f for f in folder_path.iterdir() if f.is_file() and f.suffix.lower() in valid_exts]
            images.sort(key=lambda x: PDFConverterApp.natural_sort_key(x.name))

            if not images:
                return False, pdf_name, "无图片"

            pdf_inputs = []
            for img_path in images:
                # 性能优化：JPG直接传路径，其他格式转码
                if img_path.suffix.lower() in ['.jpg', '.jpeg']:
                    pdf_inputs.append(str(img_path))
                else:
                    try:
                        with Image.open(img_path) as img:
                            if img.mode in ('RGBA', 'LA') or (img.mode == 'P' and 'transparency' in img.info):
                                bg = Image.new('RGB', img.size, (255, 255, 255))
                                if img.mode == 'P': img = img.convert('RGBA')
                                bg.paste(img, mask=img.split()[3])
                                img_bytes = io.BytesIO()
                                bg.save(img_bytes, format='JPEG', quality=95)
                                img_bytes.seek(0)
                                pdf_inputs.append(img_bytes)
                            else:
                                pdf_inputs.append(str(img_path))
                    except:
                        continue  # 跳过损坏图片

            if not pdf_inputs:
                return False, pdf_name, "无有效数据"

            # 生成 PDF
            pdf_bytes = img2pdf.convert(pdf_inputs)
            with open(save_path, "wb") as f:
                f.write(pdf_bytes)

            return True, pdf_name, f"包含 {len(images)} 页"

        except Exception as e:
            return False, folder_path.name, str(e)

    def start_processing(self):
        if self.is_running: return

        s_path_str = self.source_path.get()
        o_path_str = self.output_path.get()

        if not s_path_str or not os.path.exists(s_path_str):
            messagebox.showerror("错误", "请选择有效的文件夹")
            return

        s_path = Path(s_path_str)
        o_path = Path(o_path_str) if o_path_str else s_path
        o_path.mkdir(parents=True, exist_ok=True)

        self.log_text.config(state='normal')
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state='disabled')

        # --- 智能扫描任务列表 ---
        self.log_to_ui("🔍 正在扫描任务...")
        tasks = []  # 格式: (path, pdf_name_stem)

        # 1. 检查根目录是否有图片 (单文件夹模式)
        if self.has_images(s_path):
            tasks.append((s_path, s_path.name))
            self.log_to_ui(f"   -> 发现根目录图片，添加任务: {s_path.name}.pdf")

        # 2. 检查子目录 (批量模式)
        sub_folders = [f for f in s_path.iterdir() if f.is_dir()]
        sub_folders.sort(key=lambda x: self.natural_sort_key(x.name))

        for sub in sub_folders:
            if self.has_images(sub):
                tasks.append((sub, sub.name))

        if len(sub_folders) > 0:
            self.log_to_ui(f"   -> 扫描子文件夹，添加 {len(tasks) - (1 if self.has_images(s_path) else 0)} 个子任务")

        total_tasks = len(tasks)
        if total_tasks == 0:
            messagebox.showinfo("提示", "所选目录下没有找到图片文件！")
            return

        # 启动
        self.is_running = True
        self.start_btn.config(state="disabled")
        self.log_to_ui(f"🚀 准备处理 {total_tasks} 个任务，并发线程: {self.max_workers}")

        threading.Thread(target=self.run_thread_pool, args=(tasks, o_path)).start()
        self.process_queue()

    def run_thread_pool(self, tasks, output_dir):
        total = len(tasks)
        finished_count = 0
        success_count = 0

        with concurrent.futures.ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            # 提交任务：注意这里传参的变化
            future_to_task = {
                executor.submit(self.convert_task, path, stem, output_dir): stem
                for path, stem in tasks
            }

            for future in concurrent.futures.as_completed(future_to_task):
                finished_count += 1
                success, name, msg = future.result()

                if success:
                    success_count += 1
                    self.log_to_ui(f"✅ [{finished_count}/{total}] {name} - {msg}")
                else:
                    self.log_to_ui(f"❌ [{finished_count}/{total}] {name} - 失败: {msg}")

                self.update_progress(finished_count, total)

        self.msg_queue.put(("done", success_count, total))

    def end_process(self, success_count, total):
        self.is_running = False
        self.start_btn.config(state="normal")
        self.log_to_ui("=" * 40)
        self.log_to_ui(f"🎉 任务结束！成功: {success_count}/{total}")

        if success_count == total:
            messagebox.showinfo("完美", "所有任务已成功完成！")
        else:
            messagebox.showwarning("完成", f"任务结束。\n成功: {success_count}\n失败: {total - success_count}")


if __name__ == "__main__":
    root = tk.Tk()
    try:
        from ctypes import windll

        windll.shcore.SetProcessDpiAwareness(1)
    except:
        pass
    app = PDFConverterApp(root)
    root.mainloop()