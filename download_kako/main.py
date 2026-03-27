import customtkinter as ctk
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import os
import threading
import sys
import subprocess
import platform
import time
from tkinter import filedialog, messagebox

# --- 全局外观设置 ---
ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


class DownloaderApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        # --- 窗口基础设置 ---
        # 1. 修改标题，移除后缀
        self.title("东京大学古籍 PDF 下载助手")
        self.geometry("680x580")  # 稍微调小一点高度，因为去掉了副标题
        self.center_window(680, 580)
        self.resizable(False, False)

        # --- 核心变量 ---
        self.save_path = os.getcwd()
        self.stop_event = threading.Event()
        self.is_downloading = False

        # UI 初始化
        self.create_widgets()
        self.protocol("WM_DELETE_WINDOW", self.quit_app)

    def center_window(self, width, height):
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.geometry(f'{width}x{height}+{x}+{y}')

    def create_widgets(self):
        # === 1. 顶部标题 ===
        self.lbl_title = ctk.CTkLabel(self, text="古籍 PDF 智能下载器", font=("Microsoft YaHei", 26, "bold"))
        # 增加底部间距，因为移除了副标题
        self.lbl_title.pack(pady=(30, 20))

        # [已移除] 副标题 (断点续传...)

        # === 2. 输入区域 ===
        self.frame_input = ctk.CTkFrame(self, fg_color=("gray90", "gray20"))
        self.frame_input.pack(pady=10, padx=20, fill="x")

        self.lbl_input_tip = ctk.CTkLabel(self.frame_input, text="编号：", font=("Microsoft YaHei", 14, "bold"))
        self.lbl_input_tip.grid(row=0, column=0, padx=(20, 10), pady=20)

        self.entry_book = ctk.CTkEntry(self.frame_input, width=160, height=35,
                                       font=("Arial", 14))
        self.entry_book.grid(row=0, column=1, padx=5)
        self.entry_book.bind("<KeyRelease>", self.auto_uppercase_book_id)

        self.entry_vol = ctk.CTkEntry(self.frame_input,  width=60, height=35, font=("Arial", 14))
        self.entry_vol.grid(row=0, column=2, padx=5)

        # [已移除] 右侧提示文字 (支持断点续传)

        # === 3. 路径选择 ===
        self.frame_path = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_path.pack(pady=5, padx=25, fill="x")

        self.btn_change_path = ctk.CTkButton(
            self.frame_path, text="📂 更改目录", width=100, height=30,
            fg_color=("#3B8ED0", "#1F6AA5"), command=self.select_directory
        )
        self.btn_change_path.pack(side="right")

        self.lbl_path_val = ctk.CTkLabel(self.frame_path, text=self.get_short_path(self.save_path),
                                         font=("Microsoft YaHei", 12), text_color="gray")
        self.lbl_path_val.pack(side="left")

        # === 4. 数据显示 (核心显示区) ===
        self.frame_info = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_info.pack(pady=(25, 10))

        self.lbl_size_info = ctk.CTkLabel(self.frame_info, text="0 B",
                                          font=("Arial", 32, "bold"), text_color=("gray20", "gray90"))
        self.lbl_size_info.pack()

        self.lbl_speed_info = ctk.CTkLabel(self.frame_info, text="",
                                           font=("Arial", 14), text_color="#1F6AA5")
        self.lbl_speed_info.pack(pady=(5, 0))

        # === 5. 按钮操作区 ===
        self.frame_actions = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_actions.pack(pady=20)

        self.btn_download = ctk.CTkButton(
            self.frame_actions, text="▶ 开始 / 继续", command=self.start_download_thread,
            width=140, height=45, font=("Microsoft YaHei", 15, "bold")
        )
        self.btn_download.grid(row=0, column=0, padx=10)

        self.btn_stop = ctk.CTkButton(
            self.frame_actions, text="⏹ 暂停", command=self.stop_download,
            width=120, height=45, fg_color="#D32F2F", hover_color="#B71C1C",
            state="disabled", font=("Microsoft YaHei", 15, "bold")
        )
        self.btn_stop.grid(row=0, column=1, padx=10)

        self.btn_exit = ctk.CTkButton(
            self.frame_actions, text="✖ 退出", command=self.quit_app,
            width=100, height=45, fg_color="#555555", hover_color="#333333",
            font=("Microsoft YaHei", 15, "bold")
        )
        self.btn_exit.grid(row=0, column=2, padx=10)

        self.btn_open_folder = ctk.CTkButton(self, text="📂 打开下载文件夹", command=self.open_save_folder,
                                             fg_color="green", hover_color="darkgreen", height=35)

        # === 6. 底部状态栏 ===
        self.lbl_status = ctk.CTkLabel(self, text="", font=("Microsoft YaHei", 12), text_color="gray")
        self.lbl_status.pack(side="bottom", pady=10)

    # --- 交互与逻辑部分 ---

    def auto_uppercase_book_id(self, event):
        try:
            curr = self.entry_book.index("insert")
            text = self.entry_book.get()
            if text != text.upper():
                self.entry_book.delete(0, "end")
                self.entry_book.insert(0, text.upper())
                self.entry_book.icursor(curr)
        except:
            pass

    def format_size(self, size_bytes):
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 ** 2:
            return f"{size_bytes / 1024:.2f} KB"
        else:
            return f"{size_bytes / (1024 ** 2):.2f} MB"

    def get_short_path(self, path):
        return "..." + path[-45:] if len(path) > 45 else path

    def select_directory(self):
        path = filedialog.askdirectory()
        if path:
            self.save_path = path
            self.lbl_path_val.configure(text=self.get_short_path(path))

    def set_status(self, text, color=None):
        self.after(0, lambda: self._set_status_impl(text, color))

    def _set_status_impl(self, text, color):
        self.lbl_status.configure(text=text)
        if color: self.lbl_status.configure(text_color=color)

    def open_save_folder(self):
        path = self.save_path
        if platform.system() == "Windows":
            os.startfile(path)
        elif platform.system() == "Darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])

    def quit_app(self):
        if self.is_downloading:
            self.stop_event.set()
        self.destroy()
        sys.exit()

    def stop_download(self):
        if self.is_downloading:
            self.stop_event.set()
            self.set_status("正在暂停...", "orange")
            self.btn_stop.configure(state="disabled")

    def start_download_thread(self):
        self.auto_uppercase_book_id(None)
        book_id = self.entry_book.get().strip()
        vol = self.entry_vol.get().strip()

        if not book_id:
            messagebox.showwarning("提示", "请输入书号")
            return

        has_letters = any(c.isalpha() for c in book_id)
        if not vol:
            vol = "01" if has_letters else "1"
        else:
            if has_letters and len(vol) == 1 and vol.isdigit():
                vol = "0" + vol
            elif not has_letters and vol.isdigit():
                vol = str(int(vol))

        full_id = f"{book_id}_{vol}"
        self.stop_event.clear()
        self.is_downloading = True

        self.btn_download.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        self.btn_open_folder.pack_forget()
        self.lbl_size_info.configure(text="0 B")
        self.lbl_speed_info.configure(text="")

        self.set_status(f"正在连接: {full_id} ...", "orange")

        thread = threading.Thread(target=self.download_logic, args=(full_id,))
        thread.daemon = True
        thread.start()

    def update_ui_values(self, downloaded, total, speed):
        down_str = self.format_size(downloaded)

        # 纯净显示逻辑
        if total > 0:
            total_str = self.format_size(total)
            display_text = f"{down_str} / {total_str}"
        else:
            display_text = f"{down_str}"

        if speed > 1024 ** 2:
            speed_str = f"{speed / 1024 / 1024:.1f} MB/s"
        else:
            speed_str = f"{speed / 1024:.1f} KB/s"

        self.lbl_size_info.configure(text=display_text)
        self.lbl_speed_info.configure(text=speed_str)

    def download_logic(self, full_book_id):
        session = requests.Session()
        retries = Retry(total=3, backoff_factor=1, status_forcelist=[500, 502, 503, 504])
        session.mount('https://', HTTPAdapter(max_retries=retries))
        session.mount('http://', HTTPAdapter(max_retries=retries))

        try:
            url = f"https://dzkimgs.l.u-tokyo.ac.jp/kakouzou/{full_book_id}/{full_book_id}.pdf"
            filename = f"{full_book_id}.pdf"
            file_path = os.path.join(self.save_path, filename)

            existing_size = 0
            if os.path.exists(file_path):
                existing_size = os.path.getsize(file_path)
                self.set_status(f"发现历史文件 ({self.format_size(existing_size)})，尝试续传...", "blue")

            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
                'Range': f'bytes={existing_size}-'
            }

            response = session.get(url, headers=headers, stream=True, timeout=(10, 30))

            if response.status_code in [200, 206]:
                remote_size = int(response.headers.get('content-length', 0))

                if response.status_code == 206:
                    total_size = existing_size + remote_size
                    mode = 'ab'
                    self.set_status(f"✅ 续传连接成功，正在下载...", "#1F6AA5")
                else:
                    total_size = remote_size
                    existing_size = 0
                    mode = 'wb'
                    self.set_status(f"正在下载: {filename}", "#1F6AA5")

                if total_size > 0 and existing_size >= total_size:
                    self.set_status("✅ 文件已存在且完整", "green")
                    self.update_ui_values(total_size, total_size, 0)
                    self.after(0, lambda: self.btn_open_folder.pack(pady=(10, 0)))
                    return

                chunk_size = 128 * 1024
                downloaded = existing_size

                start_time = time.time()
                last_update_time = start_time
                last_downloaded_temp = downloaded

                with open(file_path, mode) as f:
                    for chunk in response.iter_content(chunk_size=chunk_size):
                        if self.stop_event.is_set():
                            self.set_status("⏸ 已暂停 (保留进度)", "orange")
                            self.after(0, lambda: self.lbl_speed_info.configure(text="已暂停"))
                            return

                        if chunk:
                            f.write(chunk)
                            downloaded += len(chunk)

                            curr_time = time.time()
                            if curr_time - last_update_time > 0.2:
                                speed = (downloaded - last_downloaded_temp) / (curr_time - last_update_time)
                                self.after(0, self.update_ui_values, downloaded, total_size, speed)
                                last_update_time = curr_time
                                last_downloaded_temp = downloaded

                self.set_status("✅ 下载完成", "green")
                self.update_ui_values(downloaded, downloaded, 0)
                self.after(0, lambda: self.btn_open_folder.pack(pady=(10, 0)))

            elif response.status_code == 416:
                self.set_status("✅ 文件似乎已完整 (416)", "green")
                self.after(0, lambda: self.btn_open_folder.pack(pady=(10, 0)))

            elif response.status_code == 404:
                self.set_status("❌ 404 文件不存在", "red")
                if existing_size == 0 and os.path.exists(file_path):
                    os.remove(file_path)
            else:
                self.set_status(f"❌ 服务器错误: {response.status_code}", "red")

        except Exception as e:
            self.set_status(f"❌ 错误: {str(e)}", "red")
            print(e)
        finally:
            session.close()
            self.is_downloading = False
            self.after(0, lambda: self.btn_download.configure(state="normal"))
            self.after(0, lambda: self.btn_stop.configure(state="disabled"))


if __name__ == "__main__":
    app = DownloaderApp()
    app.mainloop()