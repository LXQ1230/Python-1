import sys
import os
import requests
import re
from bs4 import BeautifulSoup
from docx import Document
from concurrent.futures import ThreadPoolExecutor, as_completed
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

from PyQt5.QtGui import QIcon
from PyQt5.QtWidgets import (QApplication, QWidget, QVBoxLayout, QHBoxLayout,
                             QPushButton, QLineEdit, QListWidget, QListWidgetItem,
                             QFileDialog, QTextEdit, QProgressBar, QLabel, QMessageBox)
from PyQt5.QtCore import QThread, pyqtSignal, Qt

BASE_URL = "https://buddhist.laogongshuo.com/"


def resource_path(relative_path):
    """
    获取资源的绝对路径。
    适配 PyInstaller 打包后的临时目录机制。
    """
    try:
        # PyInstaller 打包后，会将资源解压到 sys._MEIPASS 临时目录
        base_path = sys._MEIPASS
    except Exception:
        # 如果是直接运行 py 脚本，就用脚本所在目录
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)


def create_robust_session():
    session = requests.Session()
    retries = Retry(total=3, backoff_factor=0.5, status_forcelist=[500, 502, 503, 504])
    adapter = HTTPAdapter(pool_connections=10, pool_maxsize=10, max_retries=retries)
    session.mount('http://', adapter)
    session.mount('https://', adapter)
    return session


def sanitize_filename(filename):
    safe_name = re.sub(r'[\\/:*?"<>|]', '', filename)
    return safe_name.strip()


# ================= 后台线程：获取经文目录 =================
class FetchMenuThread(QThread):
    finished_signal = pyqtSignal(list)
    error_signal = pyqtSignal(str)

    def run(self):
        session = create_robust_session()
        try:
            response = session.get(BASE_URL, timeout=10)
            response.raise_for_status()
            response.encoding = 'utf-8'
            soup = BeautifulSoup(response.text, 'html.parser')

            scriptures = []
            for a_tag in soup.find_all('a', href=True):
                href = a_tag['href']
                if not href.endswith('.htm'):
                    continue

                tr = a_tag.find_parent('tr')
                if tr:
                    tds = tr.find_all(['td', 'th'])
                    if len(tds) >= 4:
                        jinghao = tds[0].get_text(strip=True)
                        juanhao = tds[1].get_text(strip=True)
                        jingming = tds[2].get_text(strip=True)
                        yizhe = tds[3].get_text(strip=True)

                        yizhe_clean = yizhe.replace('【', '').replace('】', '')
                        display_title = f"[{jinghao}] {juanhao} | {jingming} | {yizhe_clean}"
                        filename_title = f"[{jinghao}]_{juanhao}_{jingming}_{yizhe_clean}"
                    else:
                        display_title = a_tag.get_text(strip=True)
                        filename_title = display_title
                else:
                    display_title = a_tag.get_text(strip=True)
                    filename_title = display_title

                if display_title:
                    scriptures.append({
                        "display": display_title,
                        "filename": sanitize_filename(filename_title),
                        "link": BASE_URL + href
                    })

            self.finished_signal.emit(scriptures)
        except Exception as e:
            self.error_signal.emit(str(e))
        finally:
            session.close()


# ================= 后台线程：高并发下载经文 =================
class DownloadThread(QThread):
    progress_signal = pyqtSignal(int)
    log_signal = pyqtSignal(str)
    finished_signal = pyqtSignal()

    def __init__(self, selected_items, save_dir, max_workers=5):
        super().__init__()
        self.selected_items = selected_items
        self.save_dir = save_dir
        self.max_workers = max_workers

    def download_single_task(self, session, item):
        url = item['link']
        filename = item['filename']
        display_text = item['display']

        try:
            response = session.get(url, timeout=10)
            response.raise_for_status()
            response.encoding = 'utf-8'
            soup = BeautifulSoup(response.text, 'html.parser')
            text_content = soup.get_text(separator='\n', strip=True)

            filepath = os.path.join(self.save_dir, f"{filename}.docx")
            doc = Document()
            doc.add_heading(display_text, level=0)
            doc.add_paragraph(text_content)
            doc.save(filepath)

            return True, f"✅ 成功: {filename}.docx"
        except Exception as e:
            return False, f"❌ 失败 {filename}: {str(e)}"

    def run(self):
        total = len(self.selected_items)
        completed = 0
        session = create_robust_session()

        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            future_to_item = {executor.submit(self.download_single_task, session, item): item for item in
                              self.selected_items}
            for future in as_completed(future_to_item):
                success, msg = future.result()
                self.log_signal.emit(msg)

                completed += 1
                progress = int((completed / total) * 100)
                self.progress_signal.emit(progress)

        session.close()
        self.finished_signal.emit()


# ================= 主界面 =================
class BuddhistDownloaderApp(QWidget):
    def __init__(self):
        super().__init__()
        self.scriptures = []
        self.initUI()

    def initUI(self):
        self.setWindowTitle('汉译南传大藏经 - 极速下载器')

        # --- 核心更新：使用打包自适应路径加载图标 ---
        icon_path = resource_path('icon.ico')
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))
        # ----------------------------------------

        self.resize(750, 700)
        main_layout = QVBoxLayout()

        path_layout = QHBoxLayout()
        self.dir_input = QLineEdit()
        self.dir_input.setText(os.path.join(os.getcwd(), "buddhist_texts_docx"))
        self.btn_browse = QPushButton('选择文件夹')
        self.btn_browse.clicked.connect(self.choose_directory)
        path_layout.addWidget(QLabel("保存至:"))
        path_layout.addWidget(self.dir_input)
        path_layout.addWidget(self.btn_browse)
        main_layout.addLayout(path_layout)

        self.list_widget = QListWidget()
        main_layout.addWidget(QLabel("请勾选需要下载的经文 (获取目录后显示):"))
        main_layout.addWidget(self.list_widget)

        btn_layout = QHBoxLayout()
        self.btn_fetch = QPushButton('1. 获取全站目录')
        self.btn_fetch.clicked.connect(self.fetch_menu)

        self.btn_select_all = QPushButton('全选 / 取消全选')
        self.btn_select_all.clicked.connect(self.toggle_select_all)
        self.btn_select_all.setEnabled(False)

        self.btn_download = QPushButton('2. 开始极速下载')
        self.btn_download.clicked.connect(self.start_download)
        self.btn_download.setEnabled(False)

        btn_layout.addWidget(self.btn_fetch)
        btn_layout.addWidget(self.btn_select_all)
        btn_layout.addWidget(self.btn_download)
        main_layout.addLayout(btn_layout)

        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        main_layout.addWidget(self.progress_bar)

        self.log_console = QTextEdit()
        self.log_console.setReadOnly(True)
        main_layout.addWidget(QLabel("运行日志:"))
        main_layout.addWidget(self.log_console)

        self.setLayout(main_layout)

    def log(self, text):
        self.log_console.append(text)
        self.log_console.ensureCursorVisible()

    def choose_directory(self):
        folder = QFileDialog.getExistingDirectory(self, "选择保存目录")
        if folder:
            self.dir_input.setText(folder)

    def fetch_menu(self):
        self.btn_fetch.setEnabled(False)
        self.log("正在解析表格结构获取详细目录，请稍候...")
        self.list_widget.clear()

        self.fetch_thread = FetchMenuThread()
        self.fetch_thread.finished_signal.connect(self.on_fetch_finished)
        self.fetch_thread.error_signal.connect(self.on_fetch_error)
        self.fetch_thread.start()

    def on_fetch_finished(self, scriptures):
        self.scriptures = scriptures
        for item in self.scriptures:
            list_item = QListWidgetItem(item['display'])
            list_item.setFlags(list_item.flags() | Qt.ItemIsUserCheckable)
            list_item.setCheckState(Qt.Unchecked)
            self.list_widget.addItem(list_item)

        self.log(f"成功获取 {len(self.scriptures)} 部经文信息。")
        self.btn_fetch.setEnabled(True)
        self.btn_select_all.setEnabled(True)
        self.btn_download.setEnabled(True)

    def on_fetch_error(self, error_msg):
        self.log(f"❌ 获取失败: {error_msg}")
        self.btn_fetch.setEnabled(True)

    def toggle_select_all(self):
        if self.list_widget.count() == 0:
            return
        first_item_state = self.list_widget.item(0).checkState()
        new_state = Qt.Checked if first_item_state == Qt.Unchecked else Qt.Unchecked
        for i in range(self.list_widget.count()):
            self.list_widget.item(i).setCheckState(new_state)

    def start_download(self):
        selected_items = []
        for i in range(self.list_widget.count()):
            if self.list_widget.item(i).checkState() == Qt.Checked:
                selected_items.append(self.scriptures[i])

        if not selected_items:
            QMessageBox.warning(self, "提示", "请先在列表中勾选要下载的经文！")
            return

        save_dir = self.dir_input.text().strip()
        if not os.path.exists(save_dir):
            try:
                os.makedirs(save_dir)
            except Exception as e:
                QMessageBox.critical(self, "错误", f"无法创建保存目录: {e}")
                return

        self.btn_fetch.setEnabled(False)
        self.btn_select_all.setEnabled(False)
        self.btn_download.setEnabled(False)
        self.progress_bar.setValue(0)
        self.log(f"\n--- 开启多线程下载，共计 {len(selected_items)} 部 ---")

        self.download_thread = DownloadThread(selected_items, save_dir, max_workers=5)
        self.download_thread.progress_signal.connect(self.progress_bar.setValue)
        self.download_thread.log_signal.connect(self.log)
        self.download_thread.finished_signal.connect(self.on_download_finished)
        self.download_thread.start()

    def on_download_finished(self):
        self.log("🎉 所有选中的经文已下载完毕！")
        self.btn_fetch.setEnabled(True)
        self.btn_select_all.setEnabled(True)
        self.btn_download.setEnabled(True)
        QMessageBox.information(self, "完成", "下载任务已全部完成！")


if __name__ == '__main__':
    import ctypes

    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("buddhist.downloader.app.v1")
    except Exception:
        pass

    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    ex = BuddhistDownloaderApp()
    ex.show()
    sys.exit(app.exec_())