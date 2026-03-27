import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import requests
import os
import json
import urllib3
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from requests.adapters import HTTPAdapter

# ==================== 基础逻辑与配置 ====================
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# 配置文件保存在用户主目录
CONFIG_FILE = os.path.join(os.path.expanduser("~"), ".kabc_downloader_config.json")

# [核心优化参数]
SUFFIXES = ['a', 'b', 'c', 'd', 'e']
PROBE_LIMIT = 15
GAP_LIMIT = 10
MAX_EMPTY_VOLS = 2
MAX_WORKERS = 30


def get_smart_desktop_path():
    """智能获取桌面路径"""
    home = os.path.expanduser("~")
    desktop = os.path.join(home, 'Desktop')
    if os.path.exists(desktop): return desktop
    onedrive_desktop = os.path.join(home, 'OneDrive', 'Desktop')
    if os.path.exists(onedrive_desktop): return onedrive_desktop
    return home


class KABCDownloaderGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("KABC 韩国佛教档案馆下载器")
        self.root.geometry("800x620")  # 稍微调小一点高度

        self.is_running = False
        self.stop_event = threading.Event()
        self.session = None

        self.create_widgets()
        self.load_config()

    def create_widgets(self):
        style = ttk.Style()
        style.configure("TButton", font=("Microsoft YaHei", 9))
        style.configure("TLabel", font=("Microsoft YaHei", 9))

        # --- 1. 路径选择 ---
        frame_path = ttk.LabelFrame(self.root, text="保存设置", padding=10)
        frame_path.pack(fill="x", padx=10, pady=5)

        ttk.Label(frame_path, text="保存路径:").grid(row=0, column=0, sticky="w")
        self.path_var = tk.StringVar()
        ttk.Entry(frame_path, textvariable=self.path_var, width=60).grid(row=0, column=1, padx=5)
        ttk.Button(frame_path, text="浏览...", command=self.select_path).grid(row=0, column=2)

        # --- 2. 任务参数 ---
        frame_args = ttk.LabelFrame(self.root, text="任务参数", padding=10)
        frame_args.pack(fill="x", padx=10, pady=5)

        # 书籍编号
        ttk.Label(frame_args, text="书籍编号:").grid(row=0, column=0, sticky="w")
        self.books_var = tk.StringVar()
        ttk.Entry(frame_args, textvariable=self.books_var, width=50).grid(row=0, column=1, columnspan=3, sticky="w",
                                                                          padx=5)
        ttk.Label(frame_args).grid(row=0, column=4, sticky="w")

        # 命名设置 (已移除前缀输入框，加宽了文件夹名输入框)
        ttk.Label(frame_args, text="文件夹名:").grid(row=1, column=0, sticky="w", pady=5)
        self.folder_var = tk.StringVar()
        # width调大，columnspan调大，填补被删除控件的位置
        ttk.Entry(frame_args, textvariable=self.folder_var, width=50).grid(row=1, column=1, columnspan=3, sticky="w",
                                                                           padx=5)


        # 卷页设置
        ttk.Label(frame_args, text="起始卷号:").grid(row=2, column=0, sticky="w", pady=5)
        self.start_vol_var = tk.IntVar(value=1)
        ttk.Spinbox(frame_args, from_=1, to=999, textvariable=self.start_vol_var, width=18).grid(row=2, column=1,
                                                                                                 sticky="w", padx=5)

        ttk.Label(frame_args, text="起始页号:").grid(row=2, column=2, sticky="e", pady=5)
        self.start_page_var = tk.IntVar(value=1)
        ttk.Spinbox(frame_args, from_=1, to=9999, textvariable=self.start_page_var, width=18).grid(row=2, column=3,
                                                                                                   sticky="w", padx=5)

        # --- 3. 控制按钮 ---
        frame_ctrl = ttk.Frame(self.root, padding=5)
        frame_ctrl.pack(fill="x", padx=10)

        self.btn_start = ttk.Button(frame_ctrl, text="开始下载", command=self.start_thread)
        self.btn_start.pack(side="left", padx=5, expand=True, fill="x")

        self.btn_stop = ttk.Button(frame_ctrl, text="停止任务", command=self.stop_task, state="disabled")
        self.btn_stop.pack(side="left", padx=5, expand=True, fill="x")

        # --- 4. 日志 ---
        frame_log = ttk.LabelFrame(self.root, text="运行日志", padding=10)
        frame_log.pack(fill="both", expand=True, padx=10, pady=5)

        self.log_text = scrolledtext.ScrolledText(frame_log, state='disabled', font=("Consolas", 9))
        self.log_text.pack(fill="both", expand=True)

        self.log_text.tag_config("SUCCESS", foreground="green")
        self.log_text.tag_config("WARNING", foreground="orange")
        self.log_text.tag_config("ERROR", foreground="red")
        self.log_text.tag_config("INFO", foreground="black")

    # ==================== 辅助功能 ====================

    def log(self, message, level="INFO", end="\n"):
        def _update():
            self.log_text.configure(state='normal')
            self.log_text.insert(tk.END, message + end, level)
            self.log_text.see(tk.END)
            self.log_text.configure(state='disabled')

        self.root.after(0, _update)

    def select_path(self):
        path = filedialog.askdirectory()
        if path:
            self.path_var.set(path)
            self.save_config(path)

    def load_config(self):
        default_desktop = get_smart_desktop_path()
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    saved_path = data.get('last_save_path', '')
                    if saved_path and os.path.exists(saved_path):
                        self.path_var.set(saved_path)
                    else:
                        self.path_var.set(default_desktop)
            except:
                self.path_var.set(default_desktop)
        else:
            self.path_var.set(default_desktop)

    def save_config(self, path):
        try:
            with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
                json.dump({'last_save_path': path}, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def toggle_inputs(self, enable):
        state = "normal" if enable else "disabled"
        self.btn_start.config(state=state)
        self.btn_stop.config(state="normal" if not enable else "disabled")

    # ==================== 核心逻辑 ====================

    def init_session(self):
        self.session = requests.Session()
        adapter = HTTPAdapter(pool_connections=20, pool_maxsize=20, max_retries=3)
        self.session.mount('https://', adapter)
        self.session.mount('http://', adapter)
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Referer': 'https://kabc.dongguk.edu/'
        })

    def download_task(self, url, save_path, filename):
        if self.stop_event.is_set(): return filename, False
        if os.path.exists(save_path): return filename, True
        try:
            with self.session.get(url, stream=True, timeout=10, verify=False) as r:
                if r.status_code == 200:
                    with open(save_path, 'wb') as f:
                        for chunk in r.iter_content(chunk_size=8192): f.write(chunk)
                    return filename, True
                else:
                    return filename, False
        except:
            return filename, False

    def process_book_logic(self, book_id, start_vol, start_page_num, base_dir, custom_folder):
        # [逻辑修改]
        # 文件夹名 = 自定义 或 BookID
        folder_name = custom_folder if custom_folder else book_id

        # [核心] 文件前缀 = 文件夹名
        file_prefix = folder_name

        book_dir = os.path.join(base_dir, folder_name)
        if not os.path.exists(book_dir): os.makedirs(book_dir)

        self.log(f"\n{'=' * 40}")
        self.log(f"任务启动: {book_id}")
        self.log(f"目录: {folder_name} | 前缀: {file_prefix}")
        self.log(f"{'=' * 40}")

        current_vol = start_vol
        consecutive_empty_vols = 0

        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            while not self.stop_event.is_set():
                current_page = start_page_num if current_vol == start_vol else 1
                consecutive_empty_pages = 0
                images_found_in_this_vol = 0
                self.log(f"正在扫描第 {current_vol:03d} 卷...")

                while not self.stop_event.is_set():
                    tasks = []
                    for suffix in SUFFIXES:
                        # URL 使用真实 book_id
                        url = f"https://kabc.dongguk.edu/data/image/ABC_IT/ABC_IT_{book_id}/ABC_IT_{book_id}_{current_vol:03d}_{current_page:04d}_{suffix}.jpg"
                        # 文件名 使用 file_prefix (即 folder_name)
                        filename = f"{file_prefix}_Vol{current_vol:03d}_Pg{current_page:04d}_{suffix}.jpg"
                        save_path = os.path.join(book_dir, filename)
                        tasks.append((url, save_path, filename))

                    futures = {executor.submit(self.download_task, *args): args for args in tasks}
                    found_any_suffix = False

                    for future in as_completed(futures):
                        if self.stop_event.is_set(): break
                        fname, success = future.result()
                        if success:
                            self.log(f"  [成功] {fname}", "SUCCESS")
                            found_any_suffix = True
                            images_found_in_this_vol += 1

                    if found_any_suffix:
                        consecutive_empty_pages = 0
                    else:
                        consecutive_empty_pages += 1
                        if consecutive_empty_pages % 5 == 0:
                            self.log(
                                f"  [扫描] Vol {current_vol} Pg {current_page} 连续空页: {consecutive_empty_pages}",
                                "INFO")

                    current_limit = GAP_LIMIT if images_found_in_this_vol > 0 else PROBE_LIMIT
                    if consecutive_empty_pages >= current_limit:
                        if images_found_in_this_vol == 0:
                            self.log(f"  [跳过] 卷 {current_vol:03d} 无数据。", "WARNING")
                        else:
                            self.log(f"  [完成] 卷 {current_vol:03d} 结束。", "SUCCESS")
                        break

                    current_page += 1
                    if current_page > 3000: break

                if images_found_in_this_vol > 0:
                    consecutive_empty_vols = 0
                else:
                    consecutive_empty_vols += 1

                if consecutive_empty_vols >= MAX_EMPTY_VOLS:
                    self.log(f"[书籍完成] 连续 {MAX_EMPTY_VOLS} 卷为空，{book_id} 结束。", "SUCCESS")
                    break
                current_vol += 1
        if self.stop_event.is_set(): self.log("\n[警告] 任务停止。", "ERROR")

    # ==================== 线程控制 ====================

    def start_thread(self):
        books_str = self.books_var.get().strip()
        if not books_str:
            messagebox.showwarning("提示", "请输入书籍编号！")
            return
        save_path = self.path_var.get()
        if not os.path.exists(save_path):
            try:
                os.makedirs(save_path)
            except:
                messagebox.showerror("错误", "路径无效！")
                return

        book_ids = [b.strip().upper() for b in books_str.replace('，', ',').split(',') if b.strip()]
        custom_folder = self.folder_var.get().strip()
        # [修改] 移除了 custom_prefix 获取

        start_v = self.start_vol_var.get()
        start_p = self.start_page_var.get()

        if len(book_ids) > 1 and custom_folder:
            self.log("注意：批量模式下忽略自定义文件夹名。", "WARNING")
            custom_folder = ""

        self.save_config(save_path)
        self.stop_event.clear()
        self.toggle_inputs(False)
        self.log_text.configure(state='normal')
        self.log_text.delete(1.0, tk.END)
        self.log_text.configure(state='disabled')

        # [修改] 调用时不传 custom_prefix
        t = threading.Thread(target=self.run_process, args=(book_ids, save_path, custom_folder, start_v, start_p))
        t.daemon = True
        t.start()

    def stop_task(self):
        if messagebox.askyesno("确认", "确定要停止吗？"):
            self.stop_event.set()
            self.log("正在停止...", "ERROR")

    # [修改] 参数列表移除了 custom_prefix
    def run_process(self, book_ids, save_path, custom_folder, start_v, start_p):
        self.init_session()
        try:
            for i, bid in enumerate(book_ids):
                if self.stop_event.is_set(): break
                cur_v = start_v if i == 0 else 1
                cur_p = start_p if i == 0 else 1
                # [修改] 调用逻辑函数
                self.process_book_logic(bid, cur_v, cur_p, save_path, custom_folder)
            if not self.stop_event.is_set():
                self.log("\n所有任务已完成！", "SUCCESS")
                messagebox.showinfo("完成", "下载完成。")
        except Exception as e:
            self.log(f"错误: {e}", "ERROR")
        finally:
            self.session.close()
            self.root.after(0, lambda: self.toggle_inputs(True))


if __name__ == "__main__":
    root = tk.Tk()
    app = KABCDownloaderGUI(root)
    root.mainloop()