import os
import sys
import re
import gc
import shutil
import winreg
import ctypes
import traceback  # 用于全局异常捕获
import pythoncom
import win32com.client as win32
from PyQt5.QtWidgets import (QApplication, QWidget, QVBoxLayout, QHBoxLayout,
                             QPushButton, QFileDialog, QListWidget, QLabel,
                             QComboBox, QPlainTextEdit, QMessageBox, QProgressBar,
                             QLineEdit, QDialog, QTreeView, QFileSystemModel, QSplitter,
                             QListWidgetItem)
from PyQt5.QtCore import QThread, pyqtSignal, Qt, QDir
from PyQt5.QtGui import QIcon


# ==========================================
# 终极防闪退：全局异常拦截器
# ==========================================
def global_exception_handler(exc_type, exc_value, exc_traceback):
    """全局异常捕获，防止 PyQt5 遇到未捕获异常时直接静默闪退"""
    error_msg = "".join(traceback.format_exception(exc_type, exc_value, exc_traceback))
    print(f"致命错误:\n{error_msg}")

    if QApplication.instance():
        msg_box = QMessageBox()
        msg_box.setIcon(QMessageBox.Critical)
        msg_box.setWindowTitle("程序发生异常")
        msg_box.setText("糟糕，程序遇到了未捕获的严重错误！")
        msg_box.setDetailedText(error_msg)
        msg_box.exec_()


# 接管系统级异常处理
sys.excepthook = global_exception_handler

# ==========================================
# 底层核心：三引擎全平台 COM 启动器
# ==========================================
CACHED_ENGINE_NAME = None


def create_word_engine():
    global CACHED_ENGINE_NAME
    engine_names = [CACHED_ENGINE_NAME] if CACHED_ENGINE_NAME else ["Word.Application", "kwps.Application",
                                                                    "wps.Application"]

    word = None
    last_error = ""
    for engine in engine_names:
        if not engine: continue
        try:
            word = win32.DispatchEx(engine)
            CACHED_ENGINE_NAME = engine
            break
        except Exception as e:
            last_error = str(e)
            try:
                word = win32.Dispatch(engine)
                CACHED_ENGINE_NAME = engine
                break
            except Exception as e2:
                last_error = str(e2)
                continue

    if word is None:
        raise Exception(f"未找到可用的 Office 引擎。\n请确认电脑是否安装了桌面完整版的 Office。\n底层信息: {last_error}")

    word.Visible = False
    word.DisplayAlerts = 0
    return word


# ==========================================
# 线程 1：后台静默扫描宏列表
# ==========================================
class MacroScanner(QThread):
    macros_found_signal = pyqtSignal(list)
    error_signal = pyqtSignal(str)

    def run(self):
        pythoncom.CoInitialize()
        macros = []
        word = None
        temp_doc = None
        try:
            word = create_word_engine()
            temp_doc = word.Documents.Add()

            # 扫描宏代码
            for proj in word.VBE.VBProjects:
                for comp in proj.VBComponents:
                    if comp.Type == 1 or comp.Type == 100:
                        code = comp.CodeModule
                        for line_num in range(1, code.CountOfLines + 1):
                            line = code.Lines(line_num, 1)
                            match = re.match(r'^\s*(?:Public\s+)?Sub\s+([^\(\s]+)\s*\(\s*\)', line, re.IGNORECASE)
                            if match:
                                macros.append(match.group(1))
            self.macros_found_signal.emit(sorted(list(set(macros))))

        except Exception as e:
            error_msg = str(e)
            if "Programmatic access" in error_msg or "不信任到" in error_msg or "信任中心" in error_msg or "1004" in error_msg:
                self.error_signal.emit("权限受限：请在 Office 信任中心勾选【信任对 VBA 工程对象模型的访问】！")
            else:
                self.error_signal.emit(error_msg)
        finally:
            if temp_doc:
                try:
                    temp_doc.Close(0)
                except:
                    pass
            if word:
                try:
                    word.Quit(0)
                except:
                    pass
            pythoncom.CoFreeUnusedLibraries()
            pythoncom.CoUninitialize()


# ==========================================
# 线程 2：后台批量执行宏
# ==========================================
class MacroWorker(QThread):
    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int)
    finished_signal = pyqtSignal(int, int, bool)

    def __init__(self, file_list, macro_name, output_dir=""):
        super().__init__()
        self.file_list = file_list
        self.macro_name = macro_name
        self.output_dir = output_dir
        self.RESTART_INTERVAL = 10
        self.failed_files_summary = []
        self.is_stopped = False

    def stop(self):
        self.is_stopped = True

    def init_word_engine(self):
        word = create_word_engine()
        try:
            word.ScreenUpdating = False
            word.DisplayStatusBar = False
            word.Options.Pagination = False
            word.Options.CheckSpellingAsYouType = False
            word.Options.CheckGrammarAsYouType = False
            word.Options.BackgroundSave = False
            word.Options.SaveInterval = 0
            word.Options.UpdateLinksAtOpen = False
            try:
                word.WordBasic.DisableAutoMacros(1)
            except:
                pass
            try:
                word.AutomationSecurity = 3
            except:
                pass
        except:
            pass
        return word

    def run(self):
        pythoncom.CoInitialize()
        self.log_signal.emit(f"🚀 启动长文档极速引擎 (已开启防假死与内存自动熔断)...")

        success_count = 0
        error_count = 0
        processed_count = 0
        was_interrupted = False
        word = None
        docs_processed_in_current_instance = 0

        for file_path in self.file_list:
            if self.is_stopped:
                self.log_signal.emit("\n🛑 收到停止指令！正在安全中断任务...")
                was_interrupted = True
                break

            try:
                file_name = os.path.basename(file_path)
                file_size_mb = os.path.getsize(file_path) / (1024 * 1024)
                is_massive_file = file_size_mb > 2.0

                if word is None or docs_processed_in_current_instance >= self.RESTART_INTERVAL:
                    if word is not None:
                        try:
                            word.Quit(0)
                        except:
                            pass
                        del word
                        gc.collect()
                        pythoncom.CoFreeUnusedLibraries()

                    try:
                        word = self.init_word_engine()
                        docs_processed_in_current_instance = 0
                    except Exception as e:
                        self.log_signal.emit(f"🚨 引擎启动失败: {e}")
                        error_count += 1
                        continue

                if is_massive_file:
                    self.log_signal.emit(f"正在处理: {file_name} [⚠️ 长文档/大文件极限模式] ...")
                else:
                    self.log_signal.emit(f"正在处理: {file_name} ...")

                target_path = file_path
                if self.output_dir:
                    target_path = os.path.join(self.output_dir, file_name)
                    shutil.copy2(file_path, target_path)

                doc = None
                try:
                    doc = word.Documents.Open(
                        FileName=target_path, ConfirmConversions=False, ReadOnly=False,
                        AddToRecentFiles=False, NoEncodingDialog=True, Visible=False
                    )

                    try:
                        doc.ShowSpellingErrors = False
                        doc.ShowGrammaticalErrors = False
                        doc.ActiveWindow.View.Type = 1  # 草稿视图
                    except:
                        pass

                    word.Application.Run(self.macro_name)
                    doc.Close(SaveChanges=-1)

                    success_count += 1
                    docs_processed_in_current_instance += 1
                    self.log_signal.emit(f"  -> ✅ 成功")

                    if is_massive_file:
                        docs_processed_in_current_instance = self.RESTART_INTERVAL
                        self.log_signal.emit("  -> 🧹 长文档处理完毕，触发内存熔断，立刻清空缓存...")

                except Exception as e:
                    error_count += 1
                    self.log_signal.emit(f"  -> ❌ COM执行失败: {str(e).strip()}")
                    self.failed_files_summary.append((file_name, str(e).strip()))
                    if doc is not None:
                        try:
                            doc.Close(SaveChanges=0)
                        except:
                            pass
                    if "RPC" in str(e) or "0x80010105" in str(e):
                        try:
                            word.Quit(0)
                        except:
                            pass
                        del word
                        gc.collect()
                        pythoncom.CoFreeUnusedLibraries()
                        word = None

            except Exception as outer_e:
                error_count += 1
                self.log_signal.emit(f"  -> ❌ 文件读取/系统错误: {str(outer_e).strip()}")
                self.failed_files_summary.append((file_path, str(outer_e).strip()))

            finally:
                processed_count += 1
                self.progress_signal.emit(processed_count)

        self.log_signal.emit("正在进行最终的系统资源清理...")
        if word:
            try:
                word.Quit(0)
            except:
                pass
        pythoncom.CoFreeUnusedLibraries()
        pythoncom.CoUninitialize()

        self.log_signal.emit("=" * 45)
        if was_interrupted:
            self.log_signal.emit(f"🛑 任务已终止。完成: {success_count}，失败: {error_count}。")
        else:
            self.log_signal.emit(f"🎉 全部处理完成！成功: {success_count}，失败: {error_count}。")

        self.finished_signal.emit(success_count, error_count, was_interrupted)


# ==========================================
# 强制简体中文的文件系统模型
# ==========================================
class ChineseFileSystemModel(QFileSystemModel):
    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if orientation == Qt.Horizontal and role == Qt.DisplayRole:
            if section == 0:
                return "名称"
            elif section == 1:
                return "大小"
            elif section == 2:
                return "类型"
            elif section == 3:
                return "修改日期"
        return super().headerData(section, orientation, role)


# ==========================================
# 【精装版】仿 Win11 智能文件资源管理器
# ==========================================
class UniversalPickerDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("智能资源管理器 (支持多选文件与文件夹)")
        self.resize(900, 600)
        self.setStyleSheet("""
            QDialog { background-color: #F3F3F3; font-family: "Segoe UI", "Microsoft YaHei"; }
            QSplitter::handle { background-color: transparent; }
            QTreeView { border: 1px solid #E5E5E5; border-radius: 8px; background-color: #FFFFFF; font-size: 13px; outline: 0; padding: 5px; }
            QTreeView::item { height: 30px; border-radius: 4px; }
            QTreeView::item:selected { background-color: #CCE8FF; color: black; }
            QTreeView::item:hover:!selected { background-color: #F5F5F5; }
            QListWidget { border: none; background-color: transparent; font-size: 13px; outline: 0; }
            QListWidget::item { height: 38px; padding-left: 10px; border-radius: 6px; margin: 2px 8px; }
            QListWidget::item:selected { background-color: #E0E0E0; color: black; font-weight: bold; }
            QListWidget::item:hover:!selected { background-color: #EAEAEA; }
            QLineEdit { border: 1px solid #E5E5E5; border-radius: 6px; padding: 8px; background-color: #FFFFFF; font-size: 13px; }
            QPushButton { background-color: #FFFFFF; border: 1px solid #DFDFDF; padding: 6px 15px; border-radius: 6px; font-size: 13px; }
            QPushButton:hover { background-color: #F0F0F0; }
        """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(15, 15, 15, 15)

        nav_layout = QHBoxLayout()
        self.btn_up = QPushButton("⬆️ 返回上一级")
        self.btn_up.setFixedWidth(100)
        self.btn_up.clicked.connect(self.go_up_directory)

        self.path_bar = QLineEdit()
        self.path_bar.setReadOnly(True)
        self.path_bar.setText("此电脑")

        nav_layout.addWidget(self.btn_up)
        nav_layout.addWidget(self.path_bar)
        layout.addLayout(nav_layout)

        splitter = QSplitter(Qt.Horizontal)

        self.sidebar = QListWidget()
        self.sidebar.setFixedWidth(200)
        self.add_sidebar_item("💻 此电脑", "")
        self.add_sidebar_item("🖥️ 桌面", self.get_registry_path("Desktop"))
        self.add_sidebar_item("📄 文档", self.get_registry_path("Personal"))
        self.add_sidebar_item("⬇️ 下载", self.get_registry_path("Downloads"))
        self.add_sidebar_item("🕒 最近访问", os.path.expandvars(r"%APPDATA%\Microsoft\Windows\Recent"))

        self.sidebar.itemClicked.connect(self.on_sidebar_clicked)
        splitter.addWidget(self.sidebar)

        self.model = ChineseFileSystemModel()
        self.model.setRootPath("")
        self.model.setNameFilters(["*.doc", "*.docx", "*.docm", "*.lnk"])
        self.model.setNameFilterDisables(False)
        self.model.setFilter(QDir.AllDirs | QDir.Files | QDir.NoDotAndDotDot)

        self.tree = QTreeView()
        self.tree.setModel(self.model)
        self.tree.setRootIndex(self.model.index(""))
        self.tree.setSelectionMode(QTreeView.ExtendedSelection)
        self.tree.setSortingEnabled(True)
        self.tree.setColumnWidth(0, 350)
        self.tree.hideColumn(2)
        self.tree.doubleClicked.connect(self.on_tree_double_clicked)

        splitter.addWidget(self.tree)
        splitter.setSizes([200, 700])
        layout.addWidget(splitter)

        bottom_layout = QHBoxLayout()
        tip_label = QLabel("提示: 可使用 <b>Ctrl / Shift</b> 键同时多选文件和文件夹")
        tip_label.setStyleSheet("color: #666;")

        self.btn_cancel = QPushButton("取消")
        self.btn_cancel.clicked.connect(self.reject)

        self.btn_ok = QPushButton("✅ 确认添加")
        self.btn_ok.setStyleSheet("background-color: #0067C0; color: white; font-weight: bold; border: none;")
        self.btn_ok.clicked.connect(self.accept)

        bottom_layout.addWidget(tip_label)
        bottom_layout.addStretch()
        bottom_layout.addWidget(self.btn_cancel)
        bottom_layout.addWidget(self.btn_ok)
        layout.addLayout(bottom_layout)

        self.sidebar.setCurrentRow(0)

    def get_registry_path(self, folder_name):
        try:
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                 r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders")
            if folder_name == "Downloads":
                val, _ = winreg.QueryValueEx(key, "{374DE290-123F-4565-9164-39C4925E467B}")
            else:
                val, _ = winreg.QueryValueEx(key, folder_name)
            return os.path.expandvars(val)
        except:
            return os.path.join(os.path.expanduser("~"), folder_name if folder_name != "Personal" else "Documents")

    def add_sidebar_item(self, name, path):
        item = QListWidgetItem(name)
        item.setData(Qt.UserRole, path)
        self.sidebar.addItem(item)

    def on_sidebar_clicked(self, item):
        path = item.data(Qt.UserRole)
        self.path_bar.setText(path if path else "此电脑")
        idx = self.model.setRootPath(path)
        self.tree.setRootIndex(idx)

    def on_tree_double_clicked(self, index):
        if self.model.isDir(index):
            path = self.model.filePath(index)
            self.path_bar.setText(path)
            self.tree.setRootIndex(index)

    def go_up_directory(self):
        current_path = self.path_bar.text()
        if current_path == "此电脑" or not current_path: return
        parent_path = os.path.dirname(current_path)
        if parent_path == current_path or parent_path == current_path.rstrip('\\/'):
            parent_path = ""
        self.path_bar.setText(parent_path if parent_path else "此电脑")
        idx = self.model.setRootPath(parent_path)
        self.tree.setRootIndex(idx)

    def get_selected_paths(self):
        paths = []
        shell = None
        need_uninit = False
        for index in self.tree.selectionModel().selectedRows(0):
            path = self.model.filePath(index)
            if path.lower().endswith('.lnk'):
                if not shell:
                    pythoncom.CoInitialize()
                    need_uninit = True
                    shell = win32.Dispatch("WScript.Shell")
                try:
                    target = shell.CreateShortCut(path).Targetpath
                    if os.path.exists(target):
                        path = target
                except:
                    pass
            paths.append(path)

        if need_uninit:
            shell = None
            pythoncom.CoUninitialize()

        return paths


# ==========================================
# 智能拖拽列表组件 (仅保留 UI 外观)
# ==========================================
class SmartListWidget(QListWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setStyleSheet(
            "QListWidget { border: 2px dashed #BDBDBD; border-radius: 8px; background-color: #FAFAFA; padding: 5px; font-size: 13px;}")


# ==========================================
# 主界面 (开启全局拖拽 + 记忆输出路径 + 取消结束弹窗)
# ==========================================
class WordMacroTool(QWidget):
    def __init__(self):
        super().__init__()
        self.file_list = []
        self.last_output_dir = ""  # 用于在单次运行期间记忆上一次选择的路径

        self.setAcceptDrops(True)  # 【全局拖拽】允许主窗口接收拖拽
        self.initUI()
        self.start_silent_macro_scan()

    # ================= 拖拽事件重写 (全局生效) =================
    def dragEnterEvent(self, event):
        """当拖拽对象进入主窗口时触发"""
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()

    def dropEvent(self, event):
        """当在主窗口松开鼠标放下文件时触发"""
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if os.path.isdir(path):
                # 遍历文件夹
                for root, _, files in os.walk(path):
                    for file in files:
                        if file.endswith(('.doc', '.docx', '.docm')) and not file.startswith('~$'):
                            self.add_single_file_to_list(os.path.normpath(os.path.join(root, file)))
            elif os.path.isfile(path) and path.endswith(('.doc', '.docx', '.docm')) and not os.path.basename(
                    path).startswith('~$'):
                # 单个文件
                self.add_single_file_to_list(os.path.normpath(path))

    # ========================================================

    def initUI(self):
        self.setWindowTitle('Word/WPS 宏批量处理工具')
        self.resize(780, 680)
        self.setStyleSheet("QWidget { font-family: 'Segoe UI', 'Microsoft YaHei'; }")
        layout = QVBoxLayout()

        layout.addWidget(QLabel('<b>📁 步骤 1: 添加文件 </b> '))
        btn_layout = QHBoxLayout()

        self.btn_add_smart = QPushButton('➕ 浏览并添加')
        self.btn_add_smart.setStyleSheet("padding: 6px; font-weight: bold;")
        self.btn_add_smart.clicked.connect(self.smart_add_dialog)

        self.btn_clear = QPushButton('🗑️ 清空列表')
        self.btn_clear.clicked.connect(self.clear_list)

        btn_layout.addWidget(self.btn_add_smart)
        btn_layout.addWidget(self.btn_clear)
        btn_layout.addStretch()
        layout.addLayout(btn_layout)

        self.list_widget = SmartListWidget()
        layout.addWidget(self.list_widget)

        macro_layout = QHBoxLayout()
        macro_layout.addWidget(QLabel('<b>⚙️ 步骤 2: 选择目标宏</b>'))
        self.combo_macros = QComboBox()
        self.combo_macros.setMinimumWidth(300)
        self.combo_macros.addItem("正在扫描宏...")
        self.combo_macros.setEnabled(False)
        self.combo_macros.setStyleSheet("padding: 5px; border-radius: 4px; border: 1px solid #ccc;")
        macro_layout.addWidget(self.combo_macros)

        self.btn_refresh_macros = QPushButton('🔄 刷新')
        self.btn_refresh_macros.clicked.connect(self.start_silent_macro_scan)
        macro_layout.addWidget(self.btn_refresh_macros)
        layout.addLayout(macro_layout)

        out_layout = QHBoxLayout()
        out_layout.addWidget(QLabel('<b>💾 步骤 3: 保存路径</b>'))
        self.txt_output_dir = QLineEdit()
        self.txt_output_dir.setPlaceholderText("如果不填，将直接覆盖原文件。")
        self.txt_output_dir.setReadOnly(True)
        self.txt_output_dir.setStyleSheet("padding: 5px; border-radius: 4px; border: 1px solid #ccc;")

        self.btn_set_output = QPushButton('选择路径')
        self.btn_clear_output = QPushButton('重置覆盖')
        self.btn_set_output.clicked.connect(self.set_output_dialog)

        # 当点击重置覆盖时，清空文本框，但依然保留弹窗界面的记忆（方便下次打开还是那个目录）
        self.btn_clear_output.clicked.connect(lambda: self.txt_output_dir.clear())

        out_layout.addWidget(self.txt_output_dir)
        out_layout.addWidget(self.btn_set_output)
        out_layout.addWidget(self.btn_clear_output)
        layout.addLayout(out_layout)

        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        self.progress_bar.setAlignment(Qt.AlignCenter)
        self.progress_bar.setStyleSheet("""
            QProgressBar { border: 1px solid #C0C0C0; border-radius: 6px; background-color: #EBEBEB; text-align: center; height: 22px; font-weight: bold; }
            QProgressBar::chunk { background-color: #107C41; border-radius: 5px; } 
        """)
        layout.addWidget(self.progress_bar)

        run_layout = QHBoxLayout()
        self.btn_run = QPushButton('🚀 开始批量执行')
        self.btn_run.setMinimumHeight(45)
        self.btn_run.setStyleSheet(
            "background-color: #0067C0; color: white; font-weight: bold; font-size: 15px; border-radius: 6px;")
        self.btn_run.clicked.connect(self.start_processing)

        self.btn_stop = QPushButton('🛑 停止执行')
        self.btn_stop.setMinimumHeight(45)
        self.btn_stop.setEnabled(False)
        self.btn_stop.setStyleSheet(
            "background-color: #A6A6A6; color: white; font-weight: bold; font-size: 15px; border-radius: 6px;")
        self.btn_stop.clicked.connect(self.stop_processing)

        run_layout.addWidget(self.btn_run, 3)
        run_layout.addWidget(self.btn_stop, 1)
        layout.addLayout(run_layout)

        layout.addWidget(QLabel('<b>📜 实时处理日志:</b>'))
        self.log_area = QPlainTextEdit()
        self.log_area.setReadOnly(True)
        self.log_area.setStyleSheet(
            "border: 1px solid #ccc; border-radius: 6px; background-color: #FDFDFD; font-size: 13px;")
        layout.addWidget(self.log_area)

        self.setLayout(layout)

    def smart_add_dialog(self):
        dialog = UniversalPickerDialog(self)
        if dialog.exec_() == QDialog.Accepted:
            paths = dialog.get_selected_paths()
            for path in paths:
                if os.path.isdir(path):
                    for root, _, files in os.walk(path):
                        for file in files:
                            if file.endswith(('.doc', '.docx', '.docm')) and not file.startswith('~$'):
                                self.add_single_file_to_list(os.path.normpath(os.path.join(root, file)))
                elif os.path.isfile(path) and path.endswith(('.doc', '.docx', '.docm')) and not os.path.basename(
                        path).startswith('~$'):
                    self.add_single_file_to_list(os.path.normpath(path))

        dialog.deleteLater()

    def set_output_dialog(self):
        # 使用 self.last_output_dir 作为初始路径。只要脚本没重启，就会记忆上一次的选择
        folder = QFileDialog.getExistingDirectory(self, "选择处理后文件的存放路径", self.last_output_dir)
        if folder:
            self.last_output_dir = os.path.normpath(folder)  # 保存最新选择的路径到内存
            self.txt_output_dir.setText(self.last_output_dir)

    def add_single_file_to_list(self, file_path):
        if file_path not in self.file_list:
            self.file_list.append(file_path)
            self.list_widget.addItem(file_path)

    def clear_list(self):
        self.file_list.clear()
        self.list_widget.clear()
        self.progress_bar.setValue(0)

    def append_log(self, text):
        self.log_area.appendPlainText(text)
        scrollbar = self.log_area.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())

    def start_silent_macro_scan(self):
        self.combo_macros.clear()
        self.combo_macros.addItem("正在后台静默扫描宏...")
        self.combo_macros.setEnabled(False)
        self.btn_refresh_macros.setEnabled(False)

        self.scanner_thread = MacroScanner()
        self.scanner_thread.macros_found_signal.connect(self.on_macros_found)
        self.scanner_thread.error_signal.connect(self.on_macro_scan_error)
        self.scanner_thread.start()

    def on_macros_found(self, macros):
        self.combo_macros.clear()
        if macros:
            self.combo_macros.addItems(macros)
            self.append_log(f"✅ 成功扫描到 {len(macros)} 个无参数宏。")
        else:
            self.combo_macros.addItem("未找到宏 (支持手动输入)")
            self.combo_macros.setEditable(True)
        self.combo_macros.setEnabled(True)
        self.btn_refresh_macros.setEnabled(True)

    def on_macro_scan_error(self, error_msg):
        self.combo_macros.clear()
        self.combo_macros.addItem("扫描受阻 (支持手动输入)")
        self.combo_macros.setEditable(True)
        self.combo_macros.setEnabled(True)
        self.btn_refresh_macros.setEnabled(True)
        self.append_log(f"⚠️ 扫描提醒: {error_msg}")

    def start_processing(self):
        if not self.file_list:
            QMessageBox.warning(self, "提示", "请先添加需要处理的文件！")
            return

        macro_name = self.combo_macros.currentText()
        if not macro_name or "扫描" in macro_name or "未找到" in macro_name:
            QMessageBox.warning(self, "提示", "请选择或手动输入有效的宏名称！")
            return

        self.btn_run.setEnabled(False)
        self.btn_run.setText("⏳ 正在处理中...")
        self.btn_stop.setEnabled(True)
        self.btn_stop.setStyleSheet(
            "background-color: #D83B01; color: white; font-weight: bold; font-size: 15px; border-radius: 6px;")
        self.btn_add_smart.setEnabled(False)
        self.btn_clear.setEnabled(False)
        self.combo_macros.setEnabled(False)
        self.btn_set_output.setEnabled(False)
        self.btn_clear_output.setEnabled(False)
        self.btn_refresh_macros.setEnabled(False)

        self.progress_bar.setMaximum(len(self.file_list))
        self.progress_bar.setValue(0)
        self.log_area.clear()

        output_dir = self.txt_output_dir.text().strip()
        self.append_log(f"🚀 开始执行！共需处理 {len(self.file_list)} 个文件。")

        self.worker = MacroWorker(self.file_list, macro_name, output_dir)
        self.worker.log_signal.connect(self.append_log)
        self.worker.progress_signal.connect(self.progress_bar.setValue)
        self.worker.finished_signal.connect(self.on_processing_finished)
        self.worker.start()

    def stop_processing(self):
        if hasattr(self, 'worker') and self.worker.isRunning():
            self.btn_stop.setEnabled(False)
            self.btn_stop.setText("正在停止...")
            self.append_log("⚠️ 正在等待当前文档处理完毕后完全退出...")
            self.worker.stop()

    def on_processing_finished(self, success, error, was_interrupted):
        self.btn_run.setEnabled(True)
        self.btn_run.setText("🚀 开始批量执行")
        self.btn_stop.setEnabled(False)
        self.btn_stop.setText("🛑 停止执行")
        self.btn_stop.setStyleSheet(
            "background-color: #A6A6A6; color: white; font-weight: bold; font-size: 15px; border-radius: 6px;")
        self.btn_add_smart.setEnabled(True)
        self.btn_clear.setEnabled(True)
        self.combo_macros.setEnabled(True)
        self.btn_set_output.setEnabled(True)
        self.btn_clear_output.setEnabled(True)
        self.btn_refresh_macros.setEnabled(True)

        # 【修改】取消所有弹窗，只在日志区追加提示
        self.append_log("✨ 状态已重置，等待下一次任务...\n")


# ==========================================
# 资源寻址器
# ==========================================
def resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath(os.path.dirname(__file__)), relative_path)


# ==========================================
# 应用程序主入口
# ==========================================
if __name__ == '__main__':
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("my_word_macro_tool_ultimate_v1")
    except:
        pass

    app = QApplication(sys.argv)
    app.setStyle('Fusion')

    icon_path = resource_path('icon.ico')
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))
    else:
        print(f"⚠️ 未找到图标文件: {icon_path}")

    ex = WordMacroTool()
    ex.show()
    sys.exit(app.exec_())