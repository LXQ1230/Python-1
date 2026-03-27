import sys
import os
import urllib.request
from urllib.error import URLError, HTTPError

# 🛑 【核心补丁】防止无控制台模式下，底层库（如 subprocess/requests）因找不到标准输入输出流而直接崩溃 (WinError 6)
if sys.stdout is None: sys.stdout = open(os.devnull, 'w')
if sys.stderr is None: sys.stderr = open(os.devnull, 'w')
if sys.stdin is None: sys.stdin = open(os.devnull, 'r')

import time
import re
import subprocess
import ctypes
import psutil
import logging
from datetime import datetime
from docx import Document

from selenium import webdriver
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.edge.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# 引入自动驱动管理库
from webdriver_manager.microsoft import EdgeChromiumDriverManager

from PySide6.QtWidgets import (QApplication, QWidget, QVBoxLayout, QHBoxLayout,
                               QPushButton, QLineEdit, QTextEdit, QLabel,
                               QTableWidget, QTableWidgetItem, QHeaderView,
                               QFileDialog, QSizePolicy, QMessageBox, QAbstractItemView)
from PySide6.QtCore import QThread, Signal, Qt, QTimer
from PySide6.QtGui import QIcon, QTextCursor

# ==========================================
# 🛑 关闭 webdriver_manager 的控制台日志输出
# ==========================================
logging.getLogger('WDM').setLevel(logging.ERROR)
os.environ['WDM_LOG'] = '0'


# ==========================================
# 🛑 核心机制：智能资源路径获取 (已优化兼容 Nuitka)
# ==========================================
def get_resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    if '__compiled__' in globals():  # Nuitka 的特征变量
        return os.path.join(os.path.dirname(__file__), relative_path)
    return os.path.join(os.path.abspath("."), relative_path)


# ==========================================
# 🛑 性能优化：预编译正则表达式
# ==========================================
RE_COORD_BRACKET = re.compile(r'\[[a-zA-Z0-9\.]+\]')
RE_COORD_RAW = re.compile(r'[a-zA-Z0-9]+_?p\d+[a-zA-Z0-9]*[：:]?')
RE_SPECIAL_SYMBOLS = re.compile(r'\[＊\]|[◎*+\-]')
RE_WHITESPACE = re.compile(r'\s+')
RE_INDENT = re.compile(r'^[\s　]+')
RE_JUAN_MARK = re.compile(r'^第[0-9一二三四五六七八九十]+卷$')
RE_TITLE_SENSITIVE = re.compile(r'(卷第|品第|毘奈耶藥事)')

EXCLUDE_KEYWORDS = [
    "【經文資訊】", "【版本記錄】", "【編輯說明】", "【原始資料】", "【其他事項】",
    "發行日期", "最後更新", "本資料庫由", "財團法人", "版權宣告",
    "执行单位", "专案主持人", "开发者", "接口设计", "数据源", "问题回报", "e-mail",
    "语义搜索", "正式版登场", "AI深度协作", "cbdata.dila.edu.tw",
    "心得、建议", "留言分享", "与大家一起交流", "讨论区",
    "心得、建議", "與大家一起交流", "討論區"
]


def semantic_merge_logic(raw_lines):
    refined_paragraphs = []
    buffer = ""
    for raw_line in raw_lines:
        indent_match = RE_INDENT.match(raw_line)
        indent_str = indent_match.group(0).replace(' ', '　') if indent_match else ""

        line = RE_COORD_BRACKET.sub('', raw_line)
        line = RE_COORD_RAW.sub('', line)
        line = RE_SPECIAL_SYMBOLS.sub('', line)

        line_pure = RE_WHITESPACE.sub('', line)

        if not line_pure or any(k in line_pure for k in EXCLUDE_KEYWORDS): continue
        if RE_JUAN_MARK.fullmatch(line_pure): continue
        is_new_para = False
        if indent_str:
            is_new_para = True
        elif RE_TITLE_SENSITIVE.search(line_pure) and len(line_pure) < 30:
            is_new_para = True
        if is_new_para:
            if buffer: refined_paragraphs.append(buffer)
            buffer = indent_str + line_pure
        else:
            buffer = (buffer + line_pure) if buffer else line_pure
    if buffer: refined_paragraphs.append(buffer)
    return refined_paragraphs


# ==========================================
# ⚡ 核心组件：常驻浏览器池线程
# ==========================================
class PooledScraperWorker(QThread):
    log_signal = Signal(int, str)
    progress_signal = Signal(int, int)
    finished_signal = Signal(int, int, float)
    error_signal = Signal(int, int, str)

    def __init__(self, worker_id):
        super().__init__()
        self.worker_id = worker_id
        self.driver = None
        self.is_running = True
        self.is_force_stopped = False
        self.current_task_id = None
        self.current_code = None
        self.current_path = None

    def get_driver(self):
        options = EdgeOptions()
        options.add_argument("--headless=new")
        options.add_argument("--disable-gpu")
        options.add_argument("--disable-dev-shm-usage")
        options.add_argument("--no-sandbox")
        options.add_argument("--blink-settings=imagesEnabled=false")
        options.page_load_strategy = 'eager'
        options.add_experimental_option('excludeSwitches', ['enable-logging'])

        driver_path = None
        try:
            driver_path = EdgeChromiumDriverManager().install()
        except Exception as e:
            fallback_path = get_resource_path("msedgedriver.exe")
            if os.path.exists(fallback_path):
                driver_path = fallback_path
            else:
                raise Exception(f"网络异常({str(e)})，且未找到本地备用驱动 msedgedriver.exe")

        service = Service(executable_path=driver_path)
        service.creation_flags = subprocess.CREATE_NO_WINDOW

        driver = webdriver.Edge(options=options, service=service)
        driver.execute_cdp_cmd("Network.setBlockedURLs",
                               {"urls": ["*.png", "*.jpg", "*.gif", "*.svg", "*.woff*", "*.css", "*.mp4"]})
        driver.execute_cdp_cmd("Network.enable", {})
        return driver

    def assign_task(self, task_id, code, path):
        self.current_task_id = task_id
        self.current_code = code.strip()
        self.current_path = path
        self.is_force_stopped = False

    def run(self):
        try:
            time.sleep(self.worker_id * 0.5)
            self.driver = self.get_driver()
            wait = WebDriverWait(self.driver, 15)
        except Exception as e:
            self.is_running = False
            self.error_signal.emit(self.worker_id, self.current_task_id if self.current_task_id else 0,
                                   f"引擎初始化失败: {str(e)}")
            return

        while self.is_running:
            if self.current_task_id is not None:
                task_id = self.current_task_id
                code = self.current_code
                path = self.current_path
                progress_file = f"{path}.tmp"
                start_time = time.time()

                self.log_signal.emit(task_id, f"🚀 引擎 [{self.worker_id}] 接手任务: {code}")

                try:
                    last_juan = 0
                    if os.path.exists(progress_file):
                        with open(progress_file, 'r') as f:
                            content = f.read().strip()
                            last_juan = int(content) if content else 0

                    doc = Document(path) if (os.path.exists(path) and last_juan > 0) else Document()
                    unsaved = False

                    # ==================================
                    # 🚀 全新极速探测：纯 HTTP 协议毫秒级试错
                    # ==================================
                    code_variations = [code]
                    if code[-1].isalpha():
                        alt_char = code[-1].lower() if code[-1].isupper() else code[-1].upper()
                        code_variations.append(code[:-1] + alt_char)

                    resolved_code = None
                    self.log_signal.emit(task_id, "⚡ 正在进行底层 HTTP 极速探测...")

                    # 伪装成普通浏览器，防止被服务器直接拉黑
                    headers = {
                        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
                    }

                    for test_code in code_variations:
                        try:
                            probe_url = f"https://cbetaonline.cn/zh/{test_code}_001"
                            req = urllib.request.Request(probe_url, headers=headers)
                            # 仅需等待 3 秒超时，如果网址存在，通常 0.2 秒就会返回 200 OK
                            with urllib.request.urlopen(req, timeout=3.0) as response:
                                if response.status == 200:
                                    resolved_code = test_code
                                    break
                        except HTTPError as e:
                            # 404 Not Found 代表当前变体错误，瞬间切换下一个
                            pass
                        except URLError as e:
                            # 网络超时等错误，瞬间切换下一个
                            pass
                        except Exception:
                            pass

                    if not resolved_code:
                        raise Exception(
                            f"极速探测失败: 未找到有效的网页或网络超时。已探测变体: {', '.join(code_variations)}")

                    self.log_signal.emit(task_id, f"🎯 探测成功，锁定最终有效抓取编号: {resolved_code}")

                    # ==================================
                    # 探测成功后，正式交给浏览器进入卷数遍历下载
                    # ==================================
                    i = last_juan + 1
                    task_running = True

                    while task_running and self.is_running and not self.is_force_stopped:
                        url = f"https://cbetaonline.cn/zh/{resolved_code}_{i:03d}"
                        juan_start = time.time()

                        try:
                            self.driver.get(url)
                            wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "#body p")))
                            self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                            time.sleep(0.5)

                            paragraphs = self.driver.find_elements(By.CSS_SELECTOR, "#body p")
                            raw_lines = [p.get_attribute("textContent") for p in paragraphs]
                            final_content = semantic_merge_logic(raw_lines)

                            for para in final_content: doc.add_paragraph(para)
                            unsaved = True

                            if i % 5 == 0:
                                doc.save(path)
                                unsaved = False

                            with open(progress_file, 'w') as f:
                                f.write(str(i))

                            self.progress_signal.emit(task_id, i)
                            self.log_signal.emit(task_id,
                                                 f"📦 [第 {i} 卷] 已下载 | 耗时: {time.time() - juan_start:.1f}s")
                            i += 1
                        except Exception as e:
                            if not self.is_force_stopped:
                                if i == last_juan + 1:
                                    raise Exception(f"网页加载失败或访问超时 (准备抓取卷数: {i:03d})，可能遭服务器限流。")
                                else:
                                    self.log_signal.emit(task_id, f"🏁 探测结束：已到达经文末尾(共 {i - 1} 卷)。")
                            task_running = False

                    if unsaved: doc.save(path)

                    if not self.is_force_stopped and os.path.exists(progress_file):
                        try:
                            os.remove(progress_file)
                        except:
                            pass

                    elapsed = time.time() - start_time
                    if self.is_force_stopped:
                        self.error_signal.emit(self.worker_id, task_id, "被用户手动停止 🛑")
                    else:
                        self.finished_signal.emit(self.worker_id, task_id, elapsed)

                except Exception as e:
                    self.error_signal.emit(self.worker_id, task_id, str(e))

                finally:
                    self.current_task_id = None
                    try:
                        self.driver.delete_all_cookies()
                        self.driver.get("about:blank")
                    except:
                        pass
            else:
                time.sleep(0.5)

        if self.driver:
            self.driver.quit()

    def force_stop_current_task(self):
        self.is_force_stopped = True

    def stop(self):
        self.is_running = False
        self.is_force_stopped = True


# ==========================================
# 🎨 UI 界面与调度器
# ==========================================
class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.last_dir = os.getcwd()
        self.worker_pool = {}
        self.idle_workers = []
        self.task_queue = []
        self.global_task_counter = 0
        self.global_log_content = ""
        self.task_logs_content = {}
        self.worker_counter = 0

        # 🚀 后台强制固定并发最大值为 2
        self.MAX_THREADS = 2

        self.is_system_overloaded = False
        self.is_queue_running = False
        self.task_retries = {}

        self.init_ui()

    def init_ui(self):
        self.setWindowTitle("CBETA下载器")
        icon_path = get_resource_path("icon.ico")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))
        self.resize(920, 720)

        self.setStyleSheet("""
            QWidget { background-color: #f5f6fa; color: #2f3640; font-size: 13px; }
            QLineEdit { padding: 6px; border: 1px solid #dcdde1; border-radius: 4px; background: white; }
            QTextEdit { background-color: #ffffff; color: #2f3640; border: 1px solid #dcdde1; border-radius: 4px; font-family: 'Consolas'; }
            QTableWidget { background-color: white; alternate-background-color: #f1f2f6; border: 1px solid #dcdde1; selection-background-color: #3498db; }
            QHeaderView::section { background-color: #dcdde1; padding: 4px; border: 1px solid #bdc3c7; font-weight: bold; }
            QPushButton { background-color: #3498db; color: white; font-weight: bold; border-radius: 4px; padding: 6px 12px; }
            QPushButton:hover { background-color: #2980b9; }
            QPushButton#btn_run { background-color: #27ae60; font-size: 14px; padding: 8px; }
            QPushButton#btn_run:hover { background-color: #2ecc71; }
            QPushButton#btn_run:disabled { background-color: #95a5a6; }
            QPushButton#btn_stop { background-color: #e74c3c; font-size: 14px; padding: 8px; }
            QPushButton#btn_stop:hover { background-color: #c0392b; }
            QPushButton#btn_stop:disabled { background-color: #95a5a6; }
            QPushButton#btn_del { background-color: #f39c12; font-size: 14px; padding: 8px; }
            QPushButton#btn_del:hover { background-color: #d68910; }
            QPushButton#btn_clear { background-color: #7f8c8d; font-size: 14px; padding: 8px; }
            QPushButton#btn_clear:hover { background-color: #95a5a6; }
            QPushButton#btn_browse { background-color: #7f8c8d; }
            QPushButton#btn_browse:hover { background-color: #95a5a6; }
            QPushButton#btn_batch { background-color: #8e44ad; }
            QPushButton#btn_batch:hover { background-color: #9b59b6; }
        """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(15, 15, 15, 15)
        layout.setSpacing(12)

        h_dir = QHBoxLayout()
        h_dir.addWidget(QLabel("<b>📂 保存目录:</b>"))
        self.dir_edit = QLineEdit(self.last_dir)
        self.dir_edit.setReadOnly(True)
        self.dir_edit.setStyleSheet("background-color: #ecf0f1; color: #7f8c8d;")
        btn_browse = QPushButton("浏览...")
        btn_browse.setObjectName("btn_browse")
        btn_browse.setCursor(Qt.PointingHandCursor)
        btn_browse.clicked.connect(self.choose_directory)
        h_dir.addWidget(self.dir_edit)
        h_dir.addWidget(btn_browse)
        layout.addLayout(h_dir)

        h_input = QHBoxLayout()
        self.code_edit = QLineEdit()
        self.code_edit.setPlaceholderText("经文编号 (如: T1448 或 T2047a)")
        self.code_edit.textChanged.connect(self.auto_uppercase_code)
        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText("自定义名称 (选填)")
        btn_add = QPushButton("➕ 添加")
        btn_add.setCursor(Qt.PointingHandCursor)
        btn_add.clicked.connect(self.manual_add_task)
        btn_batch = QPushButton("📄 批量导入")
        btn_batch.setObjectName("btn_batch")
        btn_batch.setCursor(Qt.PointingHandCursor)
        btn_batch.clicked.connect(self.batch_import_tasks)
        h_input.addWidget(QLabel("<b>编号:</b>"))
        h_input.addWidget(self.code_edit)
        h_input.addWidget(QLabel("<b>重命名:</b>"))
        h_input.addWidget(self.name_edit)
        h_input.addWidget(btn_add)
        h_input.addWidget(btn_batch)
        layout.addLayout(h_input)

        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["经文编号", "保存路径", "进度", "状态"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.itemSelectionChanged.connect(self.switch_log_view)
        layout.addWidget(self.table)

        self.log_title = QLabel("<b>📜 全局系统日志</b> (点击上方表格行，可查看单独经文的下载进度)")
        self.log_title.setStyleSheet("color: #2980b9;")
        layout.addWidget(self.log_title)
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setFixedHeight(140)
        layout.addWidget(self.log)

        h_bottom = QHBoxLayout()
        self.btn_run = QPushButton("▶ 开始运行队列")
        self.btn_run.setObjectName("btn_run")
        self.btn_run.setCursor(Qt.PointingHandCursor)
        self.btn_run.clicked.connect(self.start_queue)
        self.btn_stop = QPushButton("⏹ 停止所有任务")
        self.btn_stop.setObjectName("btn_stop")
        self.btn_stop.setCursor(Qt.PointingHandCursor)
        self.btn_stop.setEnabled(False)
        self.btn_stop.clicked.connect(self.stop_all_tasks)
        self.btn_del = QPushButton("❌ 删除选中")
        self.btn_del.setObjectName("btn_del")
        self.btn_del.setCursor(Qt.PointingHandCursor)
        self.btn_del.clicked.connect(self.delete_selected_tasks)
        self.btn_clear = QPushButton("🧹 清空队列")
        self.btn_clear.setObjectName("btn_clear")
        self.btn_clear.setCursor(Qt.PointingHandCursor)
        self.btn_clear.clicked.connect(self.clear_all_tasks)
        self.sys_status_label = QLabel("🖥️ 硬件监控: 初始化...")
        self.sys_status_label.setStyleSheet("color: #7f8c8d; font-size: 13px; font-weight: bold;")
        self.sys_status_label.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        self.sys_status_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        h_bottom.addWidget(self.btn_run)
        h_bottom.addWidget(self.btn_stop)
        h_bottom.addWidget(self.btn_del)
        h_bottom.addWidget(self.btn_clear)
        h_bottom.addSpacing(10)
        h_bottom.addWidget(self.sys_status_label)
        layout.addLayout(h_bottom)

        self.monitor_timer = QTimer(self)
        self.monitor_timer.timeout.connect(self.check_hardware_status)
        self.monitor_timer.start(2000)

        self.write_global_log("✅ 系统初始化完成，随时可以添加任务。")

    def manual_add_task(self):
        code = self.code_edit.text().strip()
        name = self.name_edit.text().strip()
        if not code: return
        self._insert_task_to_system(code, name)
        self.code_edit.clear()
        self.name_edit.clear()

    def batch_import_tasks(self):
        file_path, _ = QFileDialog.getOpenFileName(self, "选择包含经文编号的文本文档", "",
                                                   "Text Files (*.txt);;All Files (*)")
        if not file_path: return
        try:
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    lines = f.readlines()
            except UnicodeDecodeError:
                with open(file_path, 'r', encoding='gbk') as f:
                    lines = f.readlines()
            count = 0
            for line in lines:
                line = line.strip()
                if not line: continue
                line_clean = re.sub(r'^[\s\[【\(]+', '', line)
                match = re.fullmatch(r'([a-zA-Z0-9]+)(?:[\s,，_\-：:\]】\)\.。]+(.*))?', line_clean)
                if match:
                    raw_code = match.group(1)
                    code = raw_code[0].upper() + raw_code[1:] if raw_code else ""

                    raw_name = match.group(2)
                    name = raw_name.strip() if raw_name else ""
                    self._insert_task_to_system(code, name)
                    count += 1
                else:
                    self.write_global_log(f"<font color='orange'>⚠️ 格式不合规(缺少分隔符或粘连)，已跳过: {line}</font>")
            self.write_global_log(f"<b>🎉 批量导入成功！共瞬间添加了 {count} 个排队任务。</b>")
        except Exception as e:
            QMessageBox.critical(self, "导入失败", f"读取文件时发生错误：\n{str(e)}")

    def _insert_task_to_system(self, code, custom_name=""):
        if code:
            code = code[0].upper() + code[1:]

        if custom_name and not custom_name.endswith('.docx'):
            custom_name += '.docx'
        filename = custom_name if custom_name else f"{code}.docx"
        output_path = os.path.join(self.last_dir, filename)
        self.global_task_counter += 1
        t_id = self.global_task_counter
        row_idx = self.table.rowCount()
        self.table.insertRow(row_idx)
        code_item = QTableWidgetItem(code)
        code_item.setData(Qt.UserRole, t_id)
        self.table.setItem(row_idx, 0, code_item)
        self.table.setItem(row_idx, 1, QTableWidgetItem(output_path))
        self.table.setItem(row_idx, 2, QTableWidgetItem("等待中..."))
        self.table.setItem(row_idx, 3, QTableWidgetItem("待启动"))
        self.task_queue.append({'task_id': t_id, 'code': code, 'path': output_path})
        self.task_logs_content[t_id] = ""
        self.task_retries[t_id] = 0
        self.write_global_log(f"📝 任务入队: {code} (ID: {t_id}) -> {filename}")
        if self.is_queue_running:
            self.process_queue()

    def write_global_log(self, msg):
        time_str = datetime.now().strftime('%H:%M:%S')
        line = f"[{time_str}] {msg}<br>"
        self.global_log_content += line
        if not self.table.selectedItems():
            self.log.setHtml(self.global_log_content)
            self.log.moveCursor(QTextCursor.End)

    def write_task_log(self, task_id, msg):
        if task_id not in self.task_logs_content:
            self.task_logs_content[task_id] = ""
        time_str = datetime.now().strftime('%H:%M:%S')
        line = f"[{time_str}] {msg}<br>"
        self.task_logs_content[task_id] += line
        if self.get_selected_task_id() == task_id:
            self.log.setHtml(self.task_logs_content[task_id])
            self.log.moveCursor(QTextCursor.End)

    def switch_log_view(self):
        task_id = self.get_selected_task_id()
        if task_id is None:
            self.log_title.setText("<b>📜 全局系统日志</b> (点击上方表格行，可查看单独经文进度)")
            self.log.setHtml(self.global_log_content)
        else:
            row = self.get_row_by_task_id(task_id)
            code = self.table.item(row, 0).text()
            self.log_title.setText(f"<b>📜 任务日志 -> [{code}]</b> (点击空白处返回全局日志)")
            self.log.setHtml(self.task_logs_content.get(task_id, "<i>暂无日志产生...</i>"))
        self.log.moveCursor(QTextCursor.End)

    def get_selected_task_id(self):
        items = self.table.selectedItems()
        if not items: return None
        return items[0].tableWidget().item(items[0].row(), 0).data(Qt.UserRole)

    def get_row_by_task_id(self, task_id):
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 0)
            if item and item.data(Qt.UserRole) == task_id: return row
        return -1

    def choose_directory(self):
        d = QFileDialog.getExistingDirectory(self, "选择默认保存目录", self.last_dir)
        if d:
            self.last_dir = os.path.normpath(d)
            self.dir_edit.setText(self.last_dir)

    def auto_uppercase_code(self, text):
        if not text: return
        formatted_text = text[0].upper() + text[1:]
        if text != formatted_text:
            pos = self.code_edit.cursorPosition()
            self.code_edit.setText(formatted_text)
            self.code_edit.setCursorPosition(pos)

    def check_hardware_status(self):
        try:
            cpu_usage = psutil.cpu_percent(interval=None)
            ram_usage = psutil.virtual_memory().percent
            status_text = f"🖥️ 资源 -> CPU: {cpu_usage}% | 内存: {ram_usage}%"
            if ram_usage > 85.0 or cpu_usage > 95.0:
                self.sys_status_label.setText(f"<font color='#c0392b'>{status_text} (⚠️ 紧张)</font>")
                if not self.is_system_overloaded:
                    self.is_system_overloaded = True
                    self.write_global_log(
                        f"<font color='red'>⚠️ 警告: 系统内存占用达到 {ram_usage}%，暂停分配新任务！</font>")
            else:
                self.sys_status_label.setText(f"<font color='#27ae60'>{status_text} (✅ 良好)</font>")
                if self.is_system_overloaded:
                    self.is_system_overloaded = False
                    self.write_global_log("✅ 系统资源回落安全线，恢复调度。")
                    if self.is_queue_running: self.process_queue()
        except Exception:
            self.sys_status_label.setText("🖥️ 硬件监控: 获取失败")

    def delete_selected_tasks(self):
        selected_rows = self.table.selectionModel().selectedRows()
        if not selected_rows: return
        for index in sorted(selected_rows, reverse=True):
            row = index.row()
            task_id = self.table.item(row, 0).data(Qt.UserRole)
            code = self.table.item(row, 0).text()
            is_running = False
            for worker in self.worker_pool.values():
                if worker.current_task_id == task_id:
                    is_running = True
                    break
            if is_running:
                QMessageBox.warning(self, "警告", f"任务 [{code}] 正在下载中！\n请先点击右下角的停止按钮。")
                continue
            self.task_queue = [t for t in self.task_queue if t['task_id'] != task_id]
            self.table.removeRow(row)
            if task_id in self.task_logs_content: del self.task_logs_content[task_id]
            self.write_global_log(f"🗑️ 已删除任务: {code}")

    def clear_all_tasks(self):
        if self.table.rowCount() == 0: return
        reply = QMessageBox.question(self, '确认清空',
                                     '确定要清空队列吗？\n(这将会清除所有【等待中】和【已完成】的任务，\n正在下载的任务将被保留。)',
                                     QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if reply == QMessageBox.No: return
        rows_to_delete = []
        for row in range(self.table.rowCount() - 1, -1, -1):
            task_id = self.table.item(row, 0).data(Qt.UserRole)
            is_running = False
            for worker in self.worker_pool.values():
                if worker.current_task_id == task_id:
                    is_running = True
                    break
            if not is_running: rows_to_delete.append((row, task_id))
        if not rows_to_delete:
            self.write_global_log("⚠️ 没有可以清理的任务（运行中的任务受到保护）。")
            return
        for row, task_id in rows_to_delete:
            self.task_queue = [t for t in self.task_queue if t['task_id'] != task_id]
            self.table.removeRow(row)
            if task_id in self.task_logs_content: del self.task_logs_content[task_id]
        self.write_global_log(f"🧹 已成功清理 {len(rows_to_delete)} 个任务记录。")

    def stop_all_tasks(self):
        self.is_queue_running = False
        self.btn_run.setEnabled(True)
        self.btn_stop.setEnabled(False)
        self.btn_run.setText("▶ 继续运行队列")
        self.write_global_log("<font color='red'>🛑 用户下达停止指令，正在中断各引擎...</font>")
        for worker in self.worker_pool.values():
            if worker.current_task_id is not None:
                worker.force_stop_current_task()
                row = self.get_row_by_task_id(worker.current_task_id)
                if row != -1: self.table.setItem(row, 3, QTableWidgetItem("🛑 手动终止"))

    def start_queue(self):
        if not self.task_queue and not self.idle_workers:
            self.write_global_log("⚠️ 队列为空，请先添加任务！")
            return
        self.is_queue_running = True
        self.btn_run.setEnabled(False)
        self.btn_stop.setEnabled(True)
        self.btn_run.setText("队列运行中...")
        self.write_global_log("🚀 大盘启动，开始派发任务...")
        self.process_queue()

    def process_queue(self):
        if not self.is_queue_running or self.is_system_overloaded or not self.task_queue: return
        while len(self.idle_workers) < len(self.task_queue) and len(self.worker_pool) < self.MAX_THREADS:
            self.worker_counter += 1
            new_worker = PooledScraperWorker(self.worker_counter)
            new_worker.log_signal.connect(self.update_log)
            new_worker.progress_signal.connect(self.update_progress)
            new_worker.finished_signal.connect(self.on_worker_finished)
            new_worker.error_signal.connect(self.on_worker_error)
            self.worker_pool[self.worker_counter] = new_worker
            self.idle_workers.append(self.worker_counter)
            new_worker.start()

        while self.task_queue and self.idle_workers:
            wid = self.idle_workers.pop(0)
            task = self.task_queue.pop(0)
            row = self.get_row_by_task_id(task['task_id'])
            if row != -1: self.table.setItem(row, 3, QTableWidgetItem(f"正在下载 (引擎 {wid})"))
            worker = self.worker_pool[wid]
            worker.assign_task(task['task_id'], task['code'], task['path'])

    def update_log(self, task_id, msg):
        if task_id == 0:
            self.write_global_log(f"<font color='red'>{msg}</font>")
        else:
            self.write_task_log(task_id, msg)

    def update_progress(self, task_id, juan_count):
        row = self.get_row_by_task_id(task_id)
        if row != -1: self.table.setItem(row, 2, QTableWidgetItem(f"已下载 {juan_count} 卷"))

    def on_worker_finished(self, worker_id, task_id, elapsed):
        row = self.get_row_by_task_id(task_id)
        if row != -1:
            self.table.setItem(row, 2, QTableWidgetItem("完成 ✅"))
            self.table.setItem(row, 3, QTableWidgetItem(f"耗时 {elapsed:.1f}s"))
            self.table.item(row, 2).setForeground(Qt.darkGreen)
        self.write_task_log(task_id, f"<b>✨ 经文下载圆满完成！总耗时 {elapsed:.1f} 秒</b>")
        self.idle_workers.append(worker_id)
        self.check_if_all_done()
        self.process_queue()

    def on_worker_error(self, worker_id, task_id, err_msg):
        row = self.get_row_by_task_id(task_id)
        if row != -1:
            if "手动停止" in err_msg:
                self.table.setItem(row, 3, QTableWidgetItem("🛑 已停止"))
                self.write_task_log(task_id, "<font color='orange'>🛑 用户手动终止了该任务。</font>")
            else:
                max_retries = 3
                current_retries = self.task_retries.get(task_id, 0)

                if current_retries < max_retries:
                    self.task_retries[task_id] = current_retries + 1
                    code = self.table.item(row, 0).text()
                    path = self.table.item(row, 1).text()

                    self.table.setItem(row, 3, QTableWidgetItem(f"♻️ 等待重试 ({current_retries + 1}/{max_retries})"))
                    self.table.item(row, 3).setForeground(Qt.darkYellow)
                    self.write_task_log(task_id,
                                        f"<font color='orange'>⚠️ 任务中断: {err_msg}。已退回队列，准备进行第 {current_retries + 1} 次重试...</font>")

                    self.task_queue.append({'task_id': task_id, 'code': code, 'path': path})
                else:
                    self.table.setItem(row, 3, QTableWidgetItem("❌ 彻底失败"))
                    self.table.item(row, 3).setForeground(Qt.red)
                    self.write_task_log(task_id,
                                        f"<font color='red'>❌ 任务在重试 {max_retries} 次后依然失败: {err_msg}</font>")

        worker = self.worker_pool.get(worker_id)
        if worker and not worker.is_running:
            del self.worker_pool[worker_id]
            self.write_global_log(f"<font color='red'>⚠️ 引擎 {worker_id} 发生致命故障已销毁，其名额已释放。</font>")
        else:
            self.idle_workers.append(worker_id)

        self.check_if_all_done()
        self.process_queue()

    def check_if_all_done(self):
        if not self.task_queue and len(self.idle_workers) == len(self.worker_pool):
            self.is_queue_running = False
            self.btn_run.setEnabled(True)
            self.btn_stop.setEnabled(False)
            self.btn_run.setText("▶ 开始运行队列")
            self.write_global_log("<b>🎉 队列中所有指派的任务已全部执行完毕！</b>")

    def closeEvent(self, event):
        has_running_workers = any(worker.isRunning() for worker in self.worker_pool.values())
        if has_running_workers:
            event.ignore()
            self.hide()
            if getattr(self, '_is_shutting_down', False): return
            self._is_shutting_down = True
            self.monitor_timer.stop()
            for worker in self.worker_pool.values(): worker.stop()
            self.check_close_timer = QTimer(self)
            self.check_close_timer.timeout.connect(self.check_and_quit)
            self.check_close_timer.start(500)
        else:
            event.accept()

    def check_and_quit(self):
        has_running_workers = any(worker.isRunning() for worker in self.worker_pool.values())
        if not has_running_workers:
            self.check_close_timer.stop()
            QApplication.quit()


if __name__ == "__main__":
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("my_cbeta_downloader_promax_v6")
    except Exception:
        pass

    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    win = MainWindow()
    win.show()
    sys.exit(app.exec())