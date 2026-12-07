# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

import os
import time
import random
from dataclasses import dataclass
from enum import Enum
from typing import Optional
from PySide6.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QPushButton,
    QLabel, QTableWidget, QTableWidgetItem, QFileDialog, QMessageBox,
    QAbstractItemView, QHeaderView,QLineEdit,QSpinBox,QProgressBar,QCheckBox,QComboBox,QListView
)
from PySide6.QtCore import Qt,QThread, QMutex, QTimer,QSize,QRegularExpression
from PySide6.QtGui import QColor,QFont,QIcon,QRegularExpressionValidator

from models.file_model import FileItem, PrintParams,PresentationPrintOptions,ExcelPrintOptions,ExcelPrintMode
from services.file_service import FileService
from services.stats_service import StatsService
from services.task_manager import task_manager,TaskStatus
from services.uno_connect_service import lo_service
from ui.components import CustomHeaderView, CustomDelegateCell, CenteredCheckBoxDelegate
from ui.settings_dialog import SettingsDialog
from ui.about_dialog import AboutDialog
from config.settings import STYLESHEET, FLAT_FILE_TYPES
from utils.paper_utils import DocumentHelper
from utils.status_type import StatusType
from utils.custom_message_box import CustomMessageBox
from utils.i18n import _
from functools import partial

from log.logger import get_logger
logger = get_logger("MainWindow")


class ProgressStage(Enum):
    PENDING  = "pending"    # 已入队，等待被调度
    RUNNING  = "running"    # 正在仿真 + 请求中（持有调度锁）
    FINISHED = "finished"   # 结果已到，等待替换文本
    ERROR    = "error"      # 超时或失败


@dataclass
class ProgressState:
    file_path: str
    stage: ProgressStage = ProgressStage.PENDING
    value: int = 0
    timer: Optional[QTimer] = None
    guard_timer: Optional[QTimer] = None
    start_time:float = 0.0


class MainWindow(QMainWindow):
    PAGE_COUNT_TIMEOUT_MS = 300000   # 单文件页码请求超时

    def __init__(self, initial_files=None):
        super().__init__()
        logger.info("MainWindow initialization")
        self.setWindowTitle(_("MainWindow", "window_title"))
        self.setGeometry(100, 100, 900, 600)
        self.center()
        self.setStyleSheet(STYLESHEET)

        # 用于暂存启动时的错误信息
        self._pending_invalid_files_message = None

        # 进度状态集中管理
        self.progress_states: dict[str, ProgressState] = {}
        # 待处理队列，元素为 file_path
        self.pending_queue: list[str] = []

        # 数据模型
        self.file_items: list[FileItem] = []
        self.current_file_list = []
        self.header_checkbox_state = Qt.CheckState.Checked

        # 状态栏 (显示 LO 连接状态)
        self.status_bar_label = QLabel(_("MainWindow", "status_initializing"))
        self.status_bar_label.setObjectName("statusLabel")
        self.status_bar_label.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)

        self.init_ui()

        # 连接任务管理器信号
        task_manager.status_message.connect(self.update_status_bar)
        task_manager.page_count_ready.connect(self.on_page_count_ready)
        task_manager.task_status_changed.connect(self.on_task_status_update)

        # 如果有初始文件，延迟加载以等待 UI 显示
        if initial_files:
            logger.info(f"Received  {len(initial_files)} initial files at startup")
            QTimer.singleShot(500, lambda: self.add_files_list(initial_files))

    # ------------------------------------------------------------------
    # UI 初始化
    # ------------------------------------------------------------------

    def init_ui(self):
        central_widget = QWidget()
        central_widget.setObjectName("mainWindow")
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(10, 10, 10, 10) # 底部留给状态栏

        # 列表容器
        list_container = QWidget()
        list_container.setObjectName("listContainer")
        list_layout = QVBoxLayout(list_container)
        list_layout.setContentsMargins(10, 10, 10, 10)
        list_layout.setSpacing(10)

        # 工具栏
        toolbar_layout = QHBoxLayout()
        self.btn_add = QPushButton(_("MainWindow", "btn_add_file"))
        self.btn_add.setObjectName("btnAddFile")
        self.btn_add.setIcon(QIcon(":/images/resources/add.png"))
        self.btn_add.setIconSize(QSize(18,18))

        self.btn_folder = QPushButton(_("MainWindow", "btn_add_folder"))
        self.btn_folder.setObjectName("btnAddFolder")
        self.btn_folder.setIcon(QIcon(":/images/resources/folder.png"))
        self.btn_folder.setIconSize(QSize(19,20))

        self.btn_del = QPushButton(_("MainWindow", "btn_delete_selected"))
        self.btn_del.setObjectName("btnDelFile")
        self.btn_del.setIcon(QIcon(":/images/resources/dustbin.png"))
        self.btn_del.setIconSize(QSize(20, 19))

        self.btn_about = QPushButton(_("MainWindow", "btn_about"))
        self.btn_about.setObjectName("btnAbout")
        self.btn_about.setIcon(QIcon(":/images/resources/info.png"))

        for btn in [self.btn_add, self.btn_folder, self.btn_del,self.btn_about]:
            btn.setCursor(Qt.PointingHandCursor)

        self.btn_add.clicked.connect(lambda: self.add_files('file'))
        self.btn_folder.clicked.connect(lambda: self.add_files('folder'))
        self.btn_del.clicked.connect(self.delete_selected)
        self.btn_about.clicked.connect(self.show_about_dialog)

        toolbar_layout.addWidget(self.btn_add)
        toolbar_layout.addWidget(self.btn_folder)
        toolbar_layout.addWidget(self.btn_del)
        toolbar_layout.addStretch()
        toolbar_layout.addWidget(self.btn_about)

        self.list_status_label = QLabel(_("MainWindow", "list_status_ready").format(count=0))
        self.list_status_label.setObjectName("listStatusLabel")
        # toolbar_layout.addWidget(self.list_status_label)

        list_layout.addLayout(toolbar_layout)

        self.file_table = self.create_file_table()
        list_layout.addWidget(self.file_table)

        status_container = QWidget()
        status_container.setObjectName("statusContainer")
        status_layout = QHBoxLayout(status_container)
        status_layout.setContentsMargins(0, 0, 0, 0)
        status_layout.addWidget(self.list_status_label)
        status_layout.addStretch()
        status_layout.addWidget(self.status_bar_label)

        list_layout.addWidget(status_container)
        main_layout.addWidget(list_container, 1)

        # 底部按钮
        bottom_container = QWidget()
        bottom_container.setObjectName("bottomContainer")
        bottom_layout = QHBoxLayout(bottom_container)
        bottom_layout.setContentsMargins(5, 3, 0, 8)
        # bottom_layout.addWidget(self.status_bar_label)
        bottom_layout.addStretch()

        self.btn_print = QPushButton(_("MainWindow", "btn_print"))
        self.btn_print.setObjectName("btnPrint")
        # self.btn_print.setMinimumSize(90, 32)
        self.btn_print.setCursor(Qt.PointingHandCursor)
        self.btn_print.clicked.connect(self.start_batch_print)
        self.btn_print.setEnabled(False)

        self.btn_close = QPushButton(_("MainWindow", "btn_cancel"))
        self.btn_close.setObjectName("btnClose")
        # self.btn_close.setMinimumSize(90, 32)
        self.btn_close.setCursor(Qt.PointingHandCursor)
        self.btn_close.clicked.connect(self.close)

        bottom_layout.addWidget(self.btn_print)
        bottom_layout.addWidget(self.btn_close)
        main_layout.addWidget(bottom_container)

    def create_file_table(self):
        table = QTableWidget()
        headers = [ 
            _("MainWindow", "header_checkbox"),
            _("MainWindow", "header_filename"),
            _("MainWindow", "header_total_pages"),
            _("MainWindow", "header_print_range"),
            _("MainWindow", "header_copies"),
            _("MainWindow", "header_status"),
            _("MainWindow", "header_actions")
        ]
        table.setColumnCount(len(headers))
        table.setHorizontalHeaderLabels(headers)

        header = CustomHeaderView(Qt.Orientation.Horizontal, table)
        table.setHorizontalHeader(header)

        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.Interactive)
        header.setSectionResizeMode(4, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(5, QHeaderView.Fixed)
        header.setSectionResizeMode(6, QHeaderView.Fixed)

        table.setColumnWidth(0, 50)
        table.setColumnWidth(2, 70)
        table.setColumnWidth(3, 120)
        table.setColumnWidth(4, 90)
        table.setColumnWidth(5, 160)
        table.setColumnWidth(6, 80)

        table.setSelectionBehavior(QAbstractItemView.SelectRows)
        table.setSelectionMode(QAbstractItemView.NoSelection)
        table.setFocusPolicy(Qt.NoFocus) 
        table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        table.verticalHeader().setVisible(False)
        table.setMouseTracking(True)
        # table.setAlternatingRowColors(True)
        table.setShowGrid(False)
        table.verticalHeader().setDefaultSectionSize(50)

        self.header_checkbox = QCheckBox(table)
        self.header_checkbox.resize(40, 50)
        table.setCellWidget(0,0,self.header_checkbox)
        self.header_checkbox.setStyleSheet("margin-left:13px;margin-top:12px;")
        self.header_checkbox.setChecked(False)
        self.header_checkbox.stateChanged.connect(self.on_header_checkbox_changed)

        QTimer.singleShot(100, lambda: header.viewport().update())

        table.setItemDelegateForColumn(0, CenteredCheckBoxDelegate(table))

        table.itemChanged.connect(self.on_item_changed)

        return table

    def center(self):
        """将窗口移动到屏幕中央"""
        frame_geometry = self.frameGeometry()
        # 获取包含当前窗口的屏幕的中心点
        screen_center = self.screen().availableGeometry().center()
        frame_geometry.moveCenter(screen_center)
        self.move(frame_geometry.topLeft())

    # ------------------------------------------------------------------
    # 关于对话框
    # ------------------------------------------------------------------

    def show_about_dialog(self):
        """打开独立封装的『关于』页面。"""
        logger.debug("Open About dialog")
        dialog = AboutDialog(self)
        dialog.exec()

    # ------------------------------------------------------------------
    # 行号反查 / 当前 RUNNING 查询
    # ------------------------------------------------------------------

    def _find_row_by_path(self, file_path: str) -> Optional[int]:
        """每次操作 UI 前实时反查行号，避免缓存行号造成的错位"""
        for r in range(self.file_table.rowCount()):
            name_item = self.file_table.item(r, 1)
            if name_item and name_item.data(Qt.UserRole).file_path == file_path:
                return r
        return None

    def _current_running_state(self) -> Optional[ProgressState]:
        """是否存在 RUNNING 状态 —— 等价于原先的 is_processing 锁"""
        for state in self.progress_states.values():
            if state.stage == ProgressStage.RUNNING:
                return state
        return None

    # ------------------------------------------------------------------
    # 事件处理
    # ------------------------------------------------------------------

    def eventFilter(self, source, event):
        if (source is self.file_table.viewport() 
            and event.type() == event.MouseMove):
            pos = event.pos()
            row = self.file_table.rowAt(pos.y())
            if row != self.hover_row:
                old_row = self.hover_row
                self.hover_row = row
                # 刷新旧行和新行
                if old_row >= 0:
                    self.file_table.viewport().update(
                        self.file_table.visualRect(self.file_table.model().index(old_row, 0))
                    )
                if row >= 0:
                    self.file_table.viewport().update(
                        self.file_table.visualRect(self.file_table.model().index(row, 0))
                    )
        return super().eventFilter(source, event)

    def on_item_changed(self, item: QTableWidgetItem):
        # 更新 header checkbox status
        if item.column() == 0:
            QTimer.singleShot(100, self.refresh_ui_status) 

    def update_status_bar(self, res):
        self.status_bar_label.setText(_("LoStatus",f"{res.message}"))
        self.status_bar_label.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.status_bar_label.show()
        if res.type == StatusType.ERROR:
            self.status_bar_label.setStyleSheet("color: #d9534f;")
        elif res.type == StatusType.SUCCESS:
            # self.status_bar_label.setStyleSheet("color: #28a745;")
            self.status_bar_label.hide()
        else:
            self.status_bar_label.setStyleSheet("color: #0078D4;")

    def add_files(self, mode):
        logger.debug(f"User triggered add file operation: mode={mode}")
        files = []
        if mode == 'file':
            file_filter = DocumentHelper.getFileFilter()
            files, _filter = QFileDialog.getOpenFileNames(self, _("MainWindow", "dialog_select_document"), "", file_filter)
        elif mode == 'folder':
            folder = QFileDialog.getExistingDirectory(self, _("MainWindow", "dialog_select_folder"))
            if folder:
                files = FileService.scan_folder(folder)
        
        if files:
            logger.info(f"User added {len(files)} files")
            self.add_files_list(files)

    def add_files_list(self, files):
        if not files:
            return

        start_row = self.file_table.rowCount()
        
        # 用于存储校验通过的有效文件
        valid_files = []
        # 用于存储校验失败的文件及其原因
        invalid_files = {}

        for path in files:
            if any(item.file_path == path for item in self.file_items):
                continue
            is_valid, message = DocumentHelper.check_file_type(path)
            if is_valid:
                valid_files.append(path)
            else:
                invalid_files[path] = message

        for i, path in enumerate(valid_files):
            f_type = FileService.get_file_type(path)
            new_item = FileItem(file_path=path, file_name=os.path.basename(path), file_type=f_type, total_pages=0)
            if f_type == FLAT_FILE_TYPES[2]:
                new_item.params.document_options = PresentationPrintOptions()
            elif f_type == FLAT_FILE_TYPES[3]:
                new_item.params.document_options = ExcelPrintOptions()
            self.current_file_list.append(path)
            self.file_items.append(new_item)
            self.insert_row_to_table(new_item, is_loading=True)

        # 循环结束后一次性启动调度
        self._pump()
        self.refresh_ui_status()

        # 如果有非法文件，弹窗提示用户
        if invalid_files:
            msg_lines = [_("MainWindow","file_validation_summary",count=len(invalid_files))]
            for path, reason in list(invalid_files.items())[:5]:
                msg_lines.append(_("MainWindow","file_validation_item",name=os.path.basename(path),reason= reason))

            if len(invalid_files) > 5:
                msg_lines.append(_("MainWindow","file_validation_more",count=len(invalid_files) - 5))

            if self.isVisible():
                title = _("MainWindow", "message_title_warning")
                CustomMessageBox(QMessageBox.Icon.Warning,title,"\n".join(msg_lines),QMessageBox.StandardButton.Ok,self).exec()
            else:
                self._pending_invalid_files_message = "\n".join(msg_lines)

            # 同时记录日志
            logger.warning(f"指纹校验拦截了 {len(invalid_files)} 个文件: {invalid_files}")

    def showEvent(self, event):
        super().showEvent(event)
        if self._pending_invalid_files_message is not None:
            QTimer.singleShot(100, self._show_pending_error_dialog)

    def _show_pending_error_dialog(self):
        if self._pending_invalid_files_message:
            CustomMessageBox(
                QMessageBox.Icon.Warning,
                _("MainWindow", "message_title_warning"),
                self._pending_invalid_files_message,
                QMessageBox.StandardButton.Ok,
                self
            ).exec()
            self._pending_invalid_files_message = None

    # ------------------------------------------------------------------
    # 行插入（构建各列 UI）
    # ------------------------------------------------------------------

    def insert_row_to_table(self, item: FileItem, is_loading=False):
        row = self.file_table.rowCount()
        self.file_table.insertRow(row)

        # Checkbox
        check_item = QTableWidgetItem()
        check_item.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
        check_item.setCheckState(Qt.CheckState.Checked)
        check_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        self.file_table.setItem(row, 0, check_item)

        # Filename
        name_item = QTableWidgetItem(item.file_name)
        name_item.setFlags(Qt.ItemIsEnabled)
        name_item.setToolTip(item.file_path)
        name_item.setData(Qt.UserRole,item)
        self.file_table.setItem(row, 1, name_item)

        # Pages（进度条容器）
        container = QWidget()
        container_layout = QHBoxLayout(container)
        container_layout.setContentsMargins(10, 5, 10, 5) # 设置边距，让进度条不要太贴边
        container_layout.setSpacing(0)
        container_layout.setAlignment(Qt.AlignmentFlag.AlignCenter) # 关键：布局内控件居中
        
        # 创建进度条
        progress_bar = QProgressBar()
        progress_bar.setRange(0, 100) # 设置范围 0-100
        progress_bar.setValue(0) # 初始值为 0
        progress_bar.setTextVisible(False)
        progress_bar.setFixedWidth(60) # 固定宽度，防止表格列宽被撑开
        progress_bar.setMaximumHeight(10)
        progress_bar.setObjectName(f"progress_{row}")
        container_layout.addWidget(progress_bar)

        # 存储进度条
        self.file_table.setCellWidget(row, 2, container)
        if is_loading:
            # 登记状态 + 入队
            self.progress_states[item.file_path] = ProgressState(file_path=item.file_path)
            self.pending_queue.append(item.file_path)

        # Range
        if item.file_type != FLAT_FILE_TYPES[3]:
            range_edit = QLineEdit("1-?")
            range_edit.setAlignment(Qt.AlignmentFlag.AlignCenter)
            range_edit.setStyleSheet("border: 1px solid #eee; background: #fafafa;")
            validator = QRegularExpressionValidator(QRegularExpression(r"[0-9,\-\?]*"))
            range_edit.setValidator(validator)
            range_edit.setMaximumWidth(90)
            range_edit.setEnabled(False)
            # 闭包捕获 FileItem，不捕获行号
            range_edit.textChanged.connect(partial(self.update_range_edit, item))
            self.file_table.setCellWidget(row, 3, CustomDelegateCell(range_edit))
        else:
            combo_box = QComboBox()
            combo_box.setView(QListView())
            combo_box.addItem(_("MainWindow","all_worksheets"))
            combo_box.setCurrentIndex(0) 
            
            # 动态读取并添加 Excel 中的真实 Sheet 名称
            if hasattr(item, 'sheet_names') and isinstance(item.sheet_names, list):
                for sheet_name in item.sheet_names:
                    combo_box.addItem(sheet_name)
            # 样式与布局调整
            combo_box.setStyleSheet("border: 1px solid #eee; background: #fafafa;")
            combo_box.setMinimumWidth(90)
            combo_box.setMaximumWidth(150)
            combo_box.currentIndexChanged.connect(partial(self.update_sheet_combo, item))
            self.file_table.setCellWidget(row, 3, CustomDelegateCell(combo_box))


        # Copies
        spin_box = QSpinBox()
        spin_box.setRange(1, 999)
        spin_box.setValue(item.params.copies)
        spin_box.valueChanged.connect(partial(self.update_spin_box, item))
        spin_box.setAlignment(Qt.AlignmentFlag.AlignCenter)
        spin_box.setStyleSheet("border: 1px solid #eee; background: #fafafa;")
        self.file_table.setCellWidget(row, 4, CustomDelegateCell(spin_box))

        # Status
        status_item = QTableWidgetItem(item.status)
        status_item.setForeground(QColor("#999"))
        status_item.setFont(QFont("", 9)) 
        status_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        status_item.setFlags(Qt.ItemIsEnabled)
        self.file_table.setItem(row, 5, status_item)

        # Actions
        op_widget = QWidget()
        op_layout = QHBoxLayout(op_widget)
        op_layout.setContentsMargins(4, 4, 4, 4)

        btn_set = QPushButton("")
        btn_set.setIcon(QIcon(":/images/resources/setting.png"))
        btn_set.setObjectName("btnSet")
        btn_set.setIconSize(QSize(16, 16))
        btn_set.clicked.connect(lambda checked, p=item.file_path: self.open_settings_dialog(p))

        btn_del = QPushButton("")
        btn_del.setIcon(QIcon(":/images/resources/dustbin.png"))
        btn_del.setObjectName("btnDel")
        btn_del.setIconSize(QSize(19, 19))
        btn_del.clicked.connect(lambda checked, fi=item: self.remove_row(fi))

        op_layout.addWidget(btn_set)
        op_layout.addWidget(btn_del)
        op_layout.addStretch()
        self.file_table.setCellWidget(row, 6, op_widget)

    # ------------------------------------------------------------------
    # 调度器（唯一入口 _pump）
    # ------------------------------------------------------------------

    def _pump(self):
        """状态机调度：有 RUNNING 就返回，否则从队列头部启动一个 PENDING"""
        if self._current_running_state() is not None:
            return

        while self.pending_queue:
            file_path = self.pending_queue.pop(0)
            state = self.progress_states.get(file_path)

            # 已被删除 / 已提前完成
            if state is None or state.stage != ProgressStage.PENDING:
                continue

            row = self._find_row_by_path(file_path)
            if row is None:
                self.progress_states.pop(file_path, None)
                continue

            widget = self.file_table.cellWidget(row, 2)
            if not (widget and widget.layout()):
                self.progress_states.pop(file_path, None)
                continue

            state.stage = ProgressStage.RUNNING
            state.value = 0
            state.start_time = time.perf_counter()
            progress_bar = widget.layout().itemAt(0).widget()
            self._start_simulation(state, progress_bar)
            return

    def _start_simulation(self, state: ProgressState, progress_bar: QProgressBar):
        """启动仿真 + 请求页码（两者严格同步开始）"""
        timer = QTimer(self)
        state.timer = timer

        def update_frame():
            if state.stage != ProgressStage.RUNNING:
                timer.stop()
                return
            state.value = min(state.value + random.randint(5, 10), 90)
            progress_bar.setValue(state.value)

        timer.timeout.connect(update_frame)
        timer.start(50)

        # 超时兜底
        guard = QTimer(self)
        guard.setSingleShot(True)
        state.guard_timer = guard

        def on_timeout():
            if state.stage == ProgressStage.RUNNING:
                logger.warning(f"页码请求超时: {state.file_path}")
                self._finish_state(state, "Err")

        guard.timeout.connect(on_timeout)
        guard.start(self.PAGE_COUNT_TIMEOUT_MS)

        # 发出真实请求（此时 is_finished / stage 一定已挂好）
        task_manager.get_page_count_async(state.file_path)

    def _finish_state(self, state: ProgressState, text):
        if state.start_time > 0:
            logger.info(f"[文件加载耗时] {os.path.basename(state.file_path)}: {time.perf_counter() - state.start_time}s")
        """无论从哪个分支进入，都只会执行一次"""
        if state.stage in (ProgressStage.FINISHED, ProgressStage.ERROR):
            return

        was_running = (state.stage == ProgressStage.RUNNING)
        state.stage = ProgressStage.ERROR if text == "Err" else ProgressStage.FINISHED

        if state.timer and state.timer.isActive():
            state.timer.stop()
        if state.guard_timer and state.guard_timer.isActive():
            state.guard_timer.stop()

        row = self._find_row_by_path(state.file_path)
        if row is None:
            # 行已被删除：清状态，如果原先 RUNNING 就得继续推队列
            self.progress_states.pop(state.file_path, None)
            if was_running:
                self._pump()
            return

        # 闪一下 100%
        widget = self.file_table.cellWidget(row, 2)
        if widget and widget.layout():
            pb = widget.layout().itemAt(0).widget()
            pb.setValue(100)

        # 延迟替换为文本（闭包只捕获 file_path，不捕获行号）
        QTimer.singleShot(
            200,
            lambda: self._replace_with_text(state.file_path, text, was_running)
        )

    def _replace_with_text(self, file_path: str, text, was_running: bool):
        row = self._find_row_by_path(file_path)
        self.progress_states.pop(file_path, None)

        if row is not None:
            self.file_table.removeCellWidget(row, 2)
            text_item = QTableWidgetItem(str(text))
            text_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            text_item.setFlags(Qt.ItemIsEnabled)
            color = QColor("#d9534f") if text == 0 or str(text).lower() == "err" \
                else QColor("#000000")
            text_item.setForeground(color)
            self.file_table.setItem(row, 2, text_item)

        # 只有原先 RUNNING 的才释放锁
        if was_running:
            self._pump()


    def update_spin_box(self, file_item: FileItem, text: int):
        file_item.params.copies = text
        self.refresh_ui_status()

    def update_range_edit(self, file_item: FileItem, text: str):
        if not text or text == "1-?":
            return
        file_item.page_range = file_item.params.page_range = text
        self.refresh_ui_status()

    def update_sheet_combo(self, file_item: FileItem, text: int):
        file_item.params.document_options.sheet_index = text - 1
        file_item.params.document_options.print_mode = (
            ExcelPrintMode.ENTIRE_WORKBOOK if text == 0
            else ExcelPrintMode.ACTIVE_SHEET
        )
        task_manager.get_page_count_async(file_item.file_path, text - 1)

    def on_page_count_ready(self, file_path, result):
        page_count, sheet_names = result

        # 更新 Model
        file_item = next((i for i in self.file_items if i.file_path == file_path), None)
        if file_item is not None:
            file_item.total_pages = page_count
            # 回填工作表名列表：工作表下拉框依赖它来列出各 Sheet。
            if sheet_names:
                file_item.sheet_names = list(sheet_names)

        # 进度状态推进（可能为 None —— 已删 / 已 FINISHED 的二次请求）
        state = self.progress_states.get(file_path)
        if state is not None:
            if state.stage == ProgressStage.PENDING:
                # 结果先到：直接从队列剔除再完成
                if file_path in self.pending_queue:
                    self.pending_queue.remove(file_path)
                self._finish_state(state, page_count if page_count > 0 else "Err")
            elif state.stage == ProgressStage.RUNNING:
                self._finish_state(state, page_count if page_count > 0 else "Err")
            # FINISHED / ERROR 情形直接忽略

        # 无论进度状态如何，Range / Combo 都要同步（sheet 切换触发的二次请求也会走这里）
        self._update_range_or_combo(file_path, page_count, sheet_names)
        self.refresh_ui_status()

    def _update_range_or_combo(self, file_path, page_count, sheet_names):
        row = self._find_row_by_path(file_path)
        if row is None:
            return

        widget = self.file_table.cellWidget(row, 3)
        if not (widget and widget.layout()):
            return
        inner = widget.layout().itemAt(0).widget()

        file_item = next((i for i in self.file_items if i.file_path == file_path), None)
        if file_item is None:
            return

        if file_item.file_type == FLAT_FILE_TYPES[3] and isinstance(inner, QComboBox):
            previous_selected_text = inner.currentText()
            inner.blockSignals(True)
            inner.clear()
            inner.addItem(_("MainWindow", "all_worksheets"))
            for name in sheet_names:
                inner.addItem(name)
            index_to_restore = inner.findText(previous_selected_text)
            if index_to_restore != -1:
                inner.setCurrentIndex(index_to_restore)
            inner.blockSignals(False)
        else:
            if page_count > 0:
                inner.setText(f"1-{page_count}")
                inner.setEnabled(True)
            else:
                inner.setText("Err")
                inner.setEnabled(False)

    # ------------------------------------------------------------------
    # 删行 / 全选 / 状态刷新
    # ------------------------------------------------------------------

    def remove_row(self, file_item: FileItem):
        row_to_remove = self._find_row_by_path(file_item.file_path)
        if row_to_remove is None:
            return

        # 清理进度状态
        was_running = False
        state = self.progress_states.pop(file_item.file_path, None)
        if state is not None:
            was_running = (state.stage == ProgressStage.RUNNING)
            if state.timer and state.timer.isActive():
                state.timer.stop()
            if state.guard_timer and state.guard_timer.isActive():
                state.guard_timer.stop()

        if file_item.file_path in self.pending_queue:
            self.pending_queue.remove(file_item.file_path)

        # 通知缓存释放这个文件占用的 doc / PDF。
        try:
            lo_service.forget(file_item.file_path)
        except Exception as e:
            logger.warning(f"删除文件时释放缓存失败: {e}")

        self.file_items = [i for i in self.file_items if i != file_item]
        self.current_file_list = [p for p in self.current_file_list if p != file_item.file_path]
        self.file_table.removeRow(row_to_remove)
        self.refresh_ui_status()

        # 删掉的是 RUNNING 行 —— 队列需要推进
        if was_running:
            self._pump()

    def getCheckedCount(self):
        total_rows = self.file_table.rowCount()
        checked_count = 0
        for r in range(total_rows):
            item = self.file_table.item(r, 0)
            if item and item.checkState() == Qt.CheckState.Checked:
                checked_count += 1
        return checked_count

    def updateHeaderCheckState(self):
        total_rows = self.file_table.rowCount()
        checked_count = self.getCheckedCount()
        if checked_count == 0:
            new_state = Qt.CheckState.Unchecked
        elif checked_count == total_rows:
            new_state = Qt.CheckState.Checked
        else:
            new_state = Qt.CheckState.PartiallyChecked
        self.header_checkbox.blockSignals(True)
        self.header_checkbox.setCheckState(new_state)
        self.header_checkbox.blockSignals(False)

    def on_header_checkbox_changed(self, state):
        check_state = Qt.CheckState(state)
        if check_state == Qt.CheckState.PartiallyChecked:
            target_state = Qt.CheckState.Checked
            self.header_checkbox.setCheckState(Qt.CheckState.Checked)
        else:
            target_state = check_state

        self.header_checkbox_state = target_state
        for row in range(self.file_table.rowCount()):
            item = self.file_table.item(row, 0)
            if item:
                item.setCheckState(target_state)   
        self.refresh_ui_status()

    def open_settings_dialog(self, path):
        logger.debug(f"Open the settings dialog: {os.path.basename(path)}")
        target_item = next((item for item in self.file_items if item.file_path == path), None)
        if target_item:
            dialog = SettingsDialog(target_item, self.file_items, self)
            dialog.exec()

    def delete_selected(self):
        rows_to_delete = []
        for r in range(self.file_table.rowCount()):
            item = self.file_table.item(r, 0)
            if item and item.checkState() == Qt.CheckState.Checked:
                file_item = self.file_table.item(r, 1).data(Qt.UserRole)
                rows_to_delete.append((r, file_item))

        rows_to_delete.sort(key=lambda x: x[0], reverse=True)
        for row, file_item in rows_to_delete:
            self.remove_row(file_item)
        logger.info(f"User deleted {len(rows_to_delete)} selected files")

    def update_file_params(self, file_path: str, params: PrintParams):
        for item in self.file_items:
            if item.file_path == file_path:
                item.params = params
                break
        self.refresh_ui_status()

    def refresh_ui_status(self):
        self.updateHeaderCheckState()

        selected_items = []
        for r in range(self.file_table.rowCount()):
            check_item = self.file_table.item(r, 0)
            if check_item and check_item.checkState() == Qt.CheckState.Checked:
                name_item = self.file_table.item(r, 1)
                if name_item:
                    file_item = name_item.data(Qt.UserRole)
                    selected_items.append(file_item)
        stats = StatsService.calculate_for_selection(selected_items)

        total = len(self.file_items)
        if stats['count'] > 0:
            status_text = _("MainWindow", "stats_summary", total=total, selected=stats['count'], 
                          pages=stats['pages'], sheets=stats['sheets'])
        else:
            status_text = _("MainWindow", "message_no_files_selected")

        self.list_status_label.setText(status_text)
        self.btn_print.setEnabled(stats['count'] > 0)

        # 更新表头状态
        if total == 0: new_state = Qt.CheckState.Unchecked
        elif stats['count'] == 0: new_state = Qt.CheckState.Unchecked
        elif stats['count'] == total: new_state = Qt.CheckState.Checked
        else: new_state = Qt.CheckState.PartiallyChecked

        if new_state != self.header_checkbox_state:
            self.header_checkbox_state = new_state
            self.file_table.horizontalHeader().viewport().update()

    def start_batch_print(self):
        # 收集选中项
        selected_items = []
        for r in range(self.file_table.rowCount()):
            check_item = self.file_table.item(r, 0)
            if check_item and check_item.checkState() == Qt.CheckState.Checked:
                path = self.file_table.item(r, 1).toolTip()
                item = next((i for i in self.file_items if i.file_path == path), None)

                if item: selected_items.append(item)

        if not selected_items: 
            logger.warning("User tried to print without selecting any files")
            return

        # 检查是否有页码未知的文件
        unknown_pages = [i.file_name for i in selected_items if i.total_pages <= 0]
        if unknown_pages:
            reply = CustomMessageBox(QMessageBox.Icon.Question,_("MainWindow", "message_title_warning"),
                _("MainWindow", "message_unknown_pages_warning", count=len(unknown_pages)),QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,self).exec()
            if reply != QMessageBox.StandardButton.Yes:
                return

        msg = _("MainWindow", "message_confirm_print", count=len(selected_items)) + "\n\n"
        logger.info(f"User started batch printing, total {len(selected_items)} files")
        for item in selected_items:
            msg += f"• {item.file_name} ({item.total_pages}页)\n"
        
        if CustomMessageBox(QMessageBox.Icon.Question,_("MainWindow", "message_title_confirm"),msg
            ,QMessageBox.StandardButton.Yes|QMessageBox.StandardButton.No,self).exec() == QMessageBox.StandardButton.Yes:
            self.btn_print.setEnabled(False)
            self.btn_print.setText(_("MainWindow", "message_printing"))
            # 执行打印逻辑
            for item in selected_items:
                task_manager.print_file_async(item.file_path,item.params)

    def on_task_status_update(self,result):
        for r in range(self.file_table.rowCount()):
            check_item = self.file_table.item(r, 0)
            file_path = self.file_table.item(r,1).toolTip()
            if check_item and check_item.checkState() == Qt.CheckState.Checked and file_path == result.file_path:
                status_item = self.file_table.item(r, 5)
                if(result.status == TaskStatus.SUCCESS):
                    status_item.setText(_("MainWindow", "message_print_submitted"))
                    status_item.setForeground(QColor("#28a745"))
                    logger.debug(f"Task successful: {os.path.basename(result.file_path)}")
                elif(result.status == TaskStatus.FAILED):
                    status_item.setText(_("MainWindow", "message_print_failed"))
                    status_item.setForeground(QColor("#FF6600"))
                    logger.error(f"Task failed: {os.path.basename(result.file_path)}")
                else:
                    status_item.setText(result.message)
                    logger.info(f"Task: {os.path.basename(result.file_path)} - {result.message}")
                
                status_item.setFont(self.font())

        self.btn_print.setEnabled(True)
        self.btn_print.setText(_("MainWindow", "btn_print"))

    def add_files_from_external(self, file_paths):
        logger.info(f"Received {len(file_paths)} external files via IPC")
        self.add_files_list(file_paths)
        if self.isMinimized():
            self.showNormal()
        self.activateWindow()
        self.raise_()

    def closeEvent(self, event):
        logger.info("Main window closed, cleaning up resources...")

        for state in list(self.progress_states.values()):
            if state.timer and state.timer.isActive():
                state.timer.stop()
            if state.guard_timer and state.guard_timer.isActive():
                state.guard_timer.stop()

        self.progress_states.clear()
        self.pending_queue.clear()

        task_manager.shutdown()
        
        # 接受关闭事件
        event.accept()

        logger.info("Application Exit!")
