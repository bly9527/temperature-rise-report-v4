# -*- coding: utf-8 -*-
import os
import argparse
import sys
import json
import math
import subprocess
import shutil
import tempfile
import uuid
from datetime import date, timedelta
from contextlib import suppress
import PyQt5
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QComboBox, QFileDialog,
    QTableWidget, QTableWidgetItem, QHeaderView, QCheckBox,
    QProgressBar, QTextEdit, QGroupBox, QMessageBox, QSplitter,
    QInputDialog, QListWidget, QListWidgetItem, QDialog
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal, QLibraryInfo, QTimer, QLockFile
from PyQt5.QtGui import QFont

from thermal_processor import process_bulk_thermal_data, delete_condition_results
from thermal_license import Activation

APP_VERSION = '4.1.1'

def configure_qt_plugins():
    # Some Qt5 Windows wheels lose non-ASCII characters in their built-in path.
    # Use Python's Unicode package path when that default directory is invalid.
    if not os.path.isdir(QLibraryInfo.location(QLibraryInfo.PluginsPath)):
        plugin_dir = os.path.join(os.path.dirname(PyQt5.__file__), 'Qt5', 'plugins')
        if os.path.isdir(plugin_dir):
            QApplication.addLibraryPath(plugin_dir)

def get_base_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    else:
        return os.path.abspath(os.path.dirname(__file__))


def write_json_atomic(path, value):
    directory = os.path.dirname(path)
    os.makedirs(directory, exist_ok=True)
    staged_path = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=directory,
                                         suffix='.tmp', delete=False) as stream:
            staged_path = stream.name
            json.dump(value, stream, ensure_ascii=False, indent=2)
        os.replace(staged_path, path)
        staged_path = None
    finally:
        if staged_path is not None:
            with suppress(OSError):
                os.remove(staged_path)

QSS_STYLE = """
QWidget {
    font-family: "Segoe UI", "Microsoft YaHei", "PingFang SC", sans-serif;
    font-size: 13px;
    color: #2c3e50;
    background-color: #f8f9fa;
}
QGroupBox {
    font-weight: bold;
    font-size: 14px;
    border: 1px solid #dcdfe6;
    border-radius: 8px;
    margin-top: 10px;
    padding-top: 15px;
    background-color: #ffffff;
}
QGroupBox::title { color: #409eff; }
QPushButton {
    background-color: #409eff;
    color: white;
    border: none;
    border-radius: 4px;
    padding: 6px 15px;
    font-weight: bold;
}
QPushButton:hover { background-color: #66b1ff; }
QPushButton#btn_danger { background-color: #f56c6c; }
QPushButton#btn_success { background-color: #67c23a; }
QLineEdit { border: 1px solid #dcdfe6; border-radius: 4px; padding: 5px; }
QTableWidget, QListWidget { border: 1px solid #e4e7ed; background-color: white; }
QHeaderView::section { background-color: #f5f7fa; font-weight: bold; padding: 5px; }
"""

class WorkerThread(QThread):
    progress_updated = pyqtSignal(int)
    log_updated = pyqtSignal(str)
    finished_signal = pyqtSignal()
    error_signal = pyqtSignal(str)

    def __init__(self, project_excel, condition_configs, fixed_images, channels_config,
                 project_config=None):
        super().__init__()
        self.project_excel = project_excel
        self.condition_configs = condition_configs
        self.fixed_images = fixed_images
        self.channels_config = channels_config
        self.project_config = project_config

    def run(self):
        try:
            process_bulk_thermal_data(
                self.project_excel,
                self.condition_configs,
                self.fixed_images,
                self.channels_config,
                self.progress_callback,
                self.log_callback,
                self.project_config
            )
            self.finished_signal.emit()
        except Exception as e:
            self.error_signal.emit(str(e).strip() or '报告生成失败，请检查输入数据后重试。')

    def progress_callback(self, val):
        self.progress_updated.emit(val)
    def log_callback(self, msg):
        self.log_updated.emit(msg)


class DeleteConditionThread(QThread):
    log_updated = pyqtSignal(str)
    succeeded = pyqtSignal()
    failed = pyqtSignal(str)

    def __init__(self, report, conditions, config, config_path):
        super().__init__()
        self.report = report
        self.conditions = conditions
        self.config = config
        self.config_path = config_path

    def run(self):
        try:
            delete_condition_results(self.report, self.conditions, self.config,
                                     self.config_path, self.log_updated.emit)
            self.succeeded.emit()
        except Exception as error:
            self.failed.emit(str(error).strip() or '删除失败，请检查报告文件后重试。')


class ImportPowerZThread(QThread):
    succeeded = pyqtSignal(dict, int, int)
    failed = pyqtSignal(str)

    def __init__(self, path, settings):
        super().__init__()
        self.path = path
        self.settings = settings

    def run(self):
        try:
            from powerz_db import bind_meter
            settings, analysis = bind_meter(self.path, self.settings)
        except Exception as error:
            self.failed.emit(str(error).strip() or '无法读取 Power-Z DB。')
        else:
            self.succeeded.emit(settings, analysis['samples'], len(analysis['events']))


class ThermalApp(QMainWindow):
    def __init__(self, development=False, data_dir=None):
        super().__init__()
        self.setWindowTitle(f"温升报告自动生成系统 v{APP_VERSION} - Excel原生折线图")
        self.resize(1300, 900)
        self.setStyleSheet(QSS_STYLE)

        self.development = development
        self.base_dir = get_base_dir()
        resource_dir = getattr(sys, '_MEIPASS', self.base_dir)
        if data_dir:
            self.base_dir = os.path.abspath(data_dir)
        if development:
            self.setWindowTitle('【开发版】' + self.windowTitle())
            self.base_dir = os.path.join(self.base_dir, 'dev_data')
        self.cfg_dir = os.path.join(self.base_dir, "configs")
        os.makedirs(self.cfg_dir, exist_ok=True)
        self.assets_dir = os.path.join(self.base_dir, "assets")
        os.makedirs(self.assets_dir, exist_ok=True)
        self.base_template = os.path.join(resource_dir, "assets", "底层模板.xlsx")

        self.current_project_excel = ""
        self.pending_image_deletions = []
        self.deleted_image_records = []
        self.type_library_path = os.path.join(self.base_dir, 'component_limits.json')
        self.component_limits = {}
        try:
            self.component_limits = self.read_component_limits()
        except (OSError, ValueError) as error:
            QMessageBox.warning(self, '元器件类型库读取失败', str(error))
        self.init_ui()
        self.load_project_list()

    def init_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)

        # 1. 工程管理
        group_proj = QGroupBox("📌 工程管理")
        lyt_proj = QHBoxLayout(group_proj)
        self.cbo_projects = QComboBox()
        self.cbo_projects.setMinimumWidth(250)
        self.cbo_projects.currentIndexChanged.connect(self.on_project_changed)
        lyt_proj.addWidget(QLabel("当前工程存档:"))
        lyt_proj.addWidget(self.cbo_projects)

        btn_new_proj = QPushButton("➕ 新建工程")
        btn_new_proj.clicked.connect(self.create_new_project)
        lyt_proj.addWidget(btn_new_proj)

        btn_del_proj = QPushButton("✖ 删除工程")
        btn_del_proj.setStyleSheet("background-color: #ff4d4f; color: white;")
        btn_del_proj.clicked.connect(self.delete_project)
        lyt_proj.addWidget(btn_del_proj)

        btn_save_proj = QPushButton("💾 保存当前配置")
        btn_save_proj.clicked.connect(self.save_project_config)
        lyt_proj.addWidget(btn_save_proj)

        btn_open_excel = QPushButton("📂 打开结果Excel")
        btn_open_excel.clicked.connect(self.open_current_excel)
        lyt_proj.addWidget(btn_open_excel)
        lyt_proj.addStretch()
        main_layout.addWidget(group_proj)

        splitter = QSplitter(Qt.Horizontal)
        main_layout.addWidget(splitter)

        # 左侧：固定 60 通道
        left_widget = QWidget()
        lyt_left = QVBoxLayout(left_widget)
        lyt_left.setContentsMargins(0, 0, 0, 0)
        group_channels = QGroupBox("⚙️ 固定硬件通道 (打勾并命名)")
        lyt_ch = QVBoxLayout(group_channels)

        # 通道工具栏（新增一键清空）
        lyt_ch_tools = QHBoxLayout()
        btn_save_channels = QPushButton("保存通道配置")
        btn_save_channels.clicked.connect(self.save_channel_preset)
        lyt_ch_tools.addWidget(btn_save_channels)
        btn_apply_channels = QPushButton("套用通道配置")
        btn_apply_channels.clicked.connect(self.apply_channel_preset)
        lyt_ch_tools.addWidget(btn_apply_channels)
        btn_clear_channels = QPushButton("🗑️ 一键清空通道")
        btn_clear_channels.setObjectName("btn_danger")
        btn_clear_channels.clicked.connect(self.clear_channels)
        lyt_ch_tools.addWidget(btn_clear_channels)
        lyt_ch_tools.addStretch()
        lyt_ch.addLayout(lyt_ch_tools)

        btn_types = QPushButton("管理元器件类型")
        btn_types.clicked.connect(self.manage_component_types)
        lyt_ch_tools.insertWidget(0, btn_types)
        self.table_channels = QTableWidget(60, 4)
        # Qt 5 on Windows can recurse in IME handling when typing directly
        # into a selected cell in a table containing setCellWidget widgets.
        # Create the real editor on selection, before the first IME keystroke.
        self.table_channels.setEditTriggers(QTableWidget.AllEditTriggers)
        self.table_channels.setHorizontalHeaderLabels(["启用/硬件名", "测点名称", "上限 (℃)", "元器件类型"])
        self.table_channels.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table_channels.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table_channels.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table_channels.horizontalHeader().setSectionResizeMode(3, QHeaderView.Interactive)
        self.table_channels.horizontalHeader().moveSection(3, 2)
        self.table_channels.setColumnWidth(3, 145)
        lyt_ch.addWidget(self.table_channels)

        # 初始化固定的 60 个通道
        hardware_channels = []
        for i in range(101, 121): hardware_channels.append(f"{i} (℃)")
        for i in range(201, 221): hardware_channels.append(f"{i} (℃)")
        for i in range(301, 321): hardware_channels.append(f"{i} (℃)")

        for idx, ch_name in enumerate(hardware_channels):
            w_chk = QWidget()
            l_chk = QHBoxLayout(w_chk)
            l_chk.setContentsMargins(5,0,0,0)
            chk = QCheckBox(ch_name)
            l_chk.addWidget(chk)
            self.table_channels.setCellWidget(idx, 0, w_chk)
            self.table_channels.setItem(idx, 1, QTableWidgetItem(""))
            self.table_channels.setItem(idx, 2, QTableWidgetItem(""))
            combo = QComboBox()
            self.table_channels.setCellWidget(idx, 3, combo)
            self.populate_type_choices(idx, '')
            combo.activated[int].connect(lambda _, row=idx: self.select_component_type(row))

        lyt_left.addWidget(group_channels)
        splitter.addWidget(left_widget)

        # 右侧：公共图片与工况
        right_widget = QWidget()
        lyt_right = QVBoxLayout(right_widget)
        lyt_right.setContentsMargins(0, 0, 0, 0)

        # 固定图片区 —— 带勾选框与插入状态
        group_fixed_imgs = QGroupBox("🖼️ 公共固定图片 (点温线实物图)")
        lyt_fimg = QVBoxLayout(group_fixed_imgs)
        lyt_fimg_tools = QHBoxLayout()
        btn_add_fimg = QPushButton("➕ 添加固定图片")
        btn_add_fimg.clicked.connect(self.add_fixed_image)
        btn_del_fimg = QPushButton("删除选中行")
        btn_del_fimg.setObjectName("btn_danger")
        btn_del_fimg.clicked.connect(self.del_fixed_image)
        btn_clear_fimg = QPushButton("🗑️ 一键清空图片")
        btn_clear_fimg.setObjectName("btn_danger")
        btn_clear_fimg.clicked.connect(self.clear_fixed_images)
        lyt_fimg_tools.addWidget(btn_add_fimg)
        lyt_fimg_tools.addWidget(btn_del_fimg)
        lyt_fimg_tools.addWidget(btn_clear_fimg)
        lyt_fimg_tools.addStretch()
        lyt_fimg.addLayout(lyt_fimg_tools)

        # 图片列表：[✔ 本次插入] [状态] [图片路径]
        self.table_fixed_imgs = QTableWidget(0, 3)
        self.table_fixed_imgs.setHorizontalHeaderLabels(["本次插入", "状态", "图片路径"])
        self.table_fixed_imgs.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table_fixed_imgs.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table_fixed_imgs.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table_fixed_imgs.setMaximumHeight(130)
        lyt_fimg.addWidget(self.table_fixed_imgs)
        lyt_right.addWidget(group_fixed_imgs)

        # 工况管理 —— 带启用勾选与插入状态
        group_conditions = QGroupBox("📊 独立工况管理 (一键建表用)")
        lyt_cond = QVBoxLayout(group_conditions)
        lyt_cond_tools = QHBoxLayout()
        btn_add_cond = QPushButton("➕ 添加工况")
        btn_add_cond.clicked.connect(self.add_condition)
        lyt_cond_tools.addWidget(btn_add_cond)
        btn_delete_selected = QPushButton("删除选中工况")
        btn_delete_selected.setObjectName("btn_danger")
        btn_delete_selected.setToolTip("按 Ctrl 或 Shift 选择多行，再点击删除")
        btn_delete_selected.clicked.connect(self.delete_selected_conditions)
        lyt_cond_tools.addWidget(btn_delete_selected)
        button = QPushButton('功率阶段 / 降档标记')
        button.clicked.connect(self.edit_phases)
        lyt_cond_tools.addWidget(button)
        lyt_cond_tools.addStretch()
        lyt_cond.addLayout(lyt_cond_tools)

        condition_headers = ["启用", "状态", "工况名(表头)", "CSV 路径", "Power-Z 截图", "Power-Z DB", "操作"]
        self.table_conds = QTableWidget(0, len(condition_headers))
        self.table_conds.setEditTriggers(QTableWidget.AllEditTriggers)
        self.table_conds.setSelectionBehavior(QTableWidget.SelectRows)
        self.table_conds.setSelectionMode(QTableWidget.ExtendedSelection)
        self.table_conds.setHorizontalHeaderLabels(condition_headers)
        self.table_conds.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table_conds.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table_conds.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table_conds.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.table_conds.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        self.table_conds.horizontalHeader().setSectionResizeMode(5, QHeaderView.Interactive)
        self.table_conds.setColumnWidth(5, 145)
        self.table_conds.horizontalHeader().setSectionResizeMode(len(condition_headers) - 1, QHeaderView.ResizeToContents)
        lyt_cond.addWidget(self.table_conds)
        lyt_right.addWidget(group_conditions)

        splitter.addWidget(right_widget)

        # 底部
        group_run = QGroupBox("🚀 一键全自动生成")
        lyt_run = QVBoxLayout(group_run)
        self.txt_log = QTextEdit()
        self.txt_log.setReadOnly(True)
        self.txt_log.setMaximumHeight(80)
        lyt_run.addWidget(self.txt_log)

        lyt_run_tools = QHBoxLayout()
        self.progress_bar = QProgressBar()
        lyt_run_tools.addWidget(self.progress_bar)

        self.btn_run = QPushButton("⚡ 开始一键画表并填充数据")
        self.btn_run.setObjectName("btn_success")
        self.btn_run.setMinimumHeight(40)
        self.btn_run.clicked.connect(self.run_generation)
        lyt_run_tools.addWidget(self.btn_run)
        lyt_run.addLayout(lyt_run_tools)

        main_layout.addWidget(group_run)
        splitter.setSizes([545, 705])

    def log(self, msg):
        self.txt_log.append(msg)
        self.txt_log.moveCursor(self.txt_log.textCursor().End)

    def load_project_list(self):
        self.cbo_projects.blockSignals(True)
        self.cbo_projects.clear()
        import glob
        for f in glob.glob(os.path.join(self.cfg_dir, "*.json")):
            self.cbo_projects.addItem(os.path.basename(f).replace(".json", ""))
        self.cbo_projects.blockSignals(False)
        if self.cbo_projects.count() > 0:
            self.on_project_changed()

    def create_new_project(self):
        if not os.path.exists(self.base_template):
            QMessageBox.warning(self, "错误", f"找不到底层纯净模板：{self.base_template}")
            return

        proj_name, ok = QInputDialog.getText(self, "新建工程", "请输入工程名称（如 PB519）：")
        if not ok or not proj_name.strip(): return
        proj_name = proj_name.strip()

        if self.development:
            reports_dir = os.path.join(self.base_dir, 'reports')
            os.makedirs(reports_dir, exist_ok=True)
            target_dir = QFileDialog.getExistingDirectory(self, "选择开发工程存放的文件夹", reports_dir)
        else:
            target_dir = QFileDialog.getExistingDirectory(self, "选择工程存放的文件夹")
        if not target_dir: return

        excel_path = os.path.join(target_dir, f"{proj_name}_报告.xlsx")
        try:
            shutil.copy2(self.base_template, excel_path)
            self.current_project_excel = excel_path

            cfg_path = os.path.join(self.cfg_dir, f"{proj_name}.json")
            with open(cfg_path, "w", encoding="utf-8") as f:
                json.dump({"project_excel": excel_path}, f, ensure_ascii=False, indent=2)

            self.log(f"成功创建工程：{proj_name}")
            self.load_project_list()
            self.cbo_projects.setCurrentText(proj_name)
        except Exception as e:
            QMessageBox.critical(self, "错误", f"创建失败：{str(e)}")

    def delete_project(self):
        proj_name = self.cbo_projects.currentText()
        if not proj_name: return

        reply = QMessageBox.question(
            self,
            '确认删除',
            f"确定要彻底删除工程【{proj_name}】的存档配置吗？\n(这只会删除本软件中的配置，不会删除你导出的 Excel 报告文件)",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )

        if reply == QMessageBox.Yes:
            cfg_path = os.path.join(self.cfg_dir, f"{proj_name}.json")
            if os.path.exists(cfg_path):
                try:
                    os.remove(cfg_path)
                    self.log(f"已删除工程配置：{proj_name}")
                    self.load_project_list()
                    if self.cbo_projects.count() == 0:
                        self.current_project_excel = ""
                        self.table_conds.setRowCount(0)
                        self.table_fixed_imgs.setRowCount(0)
                        self.apply_channel_config([])
                except Exception as e:
                    QMessageBox.critical(self, "错误", f"删除失败：{str(e)}")

    def on_project_changed(self):
        proj_name = self.cbo_projects.currentText()
        if not proj_name: return
        cfg_path = os.path.join(self.cfg_dir, f"{proj_name}.json")
        if not os.path.exists(cfg_path): return

        with open(cfg_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)

        self.current_project_excel = cfg.get("project_excel", "")
        self.pending_image_deletions = cfg.get('deleted_image_ids', [])
        self.deleted_image_records = cfg.get('deleted_image_records', [])
        self.log(f"已切换到工程：{proj_name}")

        self.apply_channel_config(cfg.get('channels', []))

        # 恢复固定图片（兼容旧版与新版，带状态）
        fimgs = cfg.get("fixed_images", [])
        self.table_fixed_imgs.setRowCount(0)
        for entry in fimgs:
            if isinstance(entry, str):
                path, enabled, status = entry, True, "待插入"
            else:
                path = entry.get("path", "")
                enabled = entry.get("enabled", True)
                status = entry.get("status", "待插入")
            if not path: continue
            self.insert_fixed_img_row(path, enabled, status,
                                      entry.get('id') if isinstance(entry, dict) else None)

        # 恢复工况（兼容旧版与新版，带启用与状态）
        conds = cfg.get("conditions", [])
        if isinstance(conds, dict):
            conds_list = []
            for k, v in conds.items():
                conds_list.append({"name": k, "csv": v.get("csv", ""), "powerz": v.get("powerz", ""), "enabled": True, "status": "待生成"})
            conds = conds_list

        self.table_conds.setRowCount(0)
        for c in conds:
            self.add_cond_row(
                c.get("name", ""),
                c.get("csv", ""),
                c.get("powerz", ""),
                c.get("enabled", True),
                c.get("status", "待生成"),
                c.get('id'), c.get('phases')
            )

    def read_component_limits(self):
        try:
            with open(self.type_library_path, encoding='utf-8') as stream:
                limits = json.load(stream)
        except FileNotFoundError:
            return {}
        if not isinstance(limits, dict):
            raise ValueError('元器件类型库格式错误。')
        for name, limit in limits.items():
            self.validate_component_limit(name, limit)
        return limits

    @staticmethod
    def validate_component_limit(name, limit):
        if not isinstance(name, str) or not name.strip():
            raise ValueError('请填写元器件类型名称。')
        try:
            valid = isinstance(limit, str) and math.isfinite(float(limit))
        except ValueError:
            valid = False
        if not valid:
            raise ValueError(f'请为“{name}”填写有效的温度上限。')

    def manage_component_types(self):
        try:
            original = self.read_component_limits()
        except (OSError, ValueError) as error:
            QMessageBox.warning(self, '元器件类型库读取失败', str(error))
            return
        dialog = QDialog(self)
        dialog.setWindowTitle('管理元器件类型')
        dialog.resize(430, 340)
        layout = QVBoxLayout(dialog)
        table = QTableWidget(0, 2)
        table.setHorizontalHeaderLabels(['元器件类型', '温度上限 (℃)'])
        table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        layout.addWidget(table)

        def add_row(name='', limit=''):
            row = table.rowCount()
            table.insertRow(row)
            table.setItem(row, 0, QTableWidgetItem(name))
            table.setItem(row, 1, QTableWidgetItem(limit))
            table.setCurrentCell(row, 0)

        for name, limit in original.items():
            add_row(name, limit)
        if not original:
            add_row()

        def save():
            limits = {}
            try:
                for row in range(table.rowCount()):
                    name = table.item(row, 0).text().strip()
                    limit = table.item(row, 1).text().strip()
                    self.validate_component_limit(name, limit)
                    if name in limits:
                        raise ValueError(f'元器件类型“{name}”重复。')
                    limits[name] = limit
                lock = QLockFile(self.type_library_path + '.lock')
                if not lock.tryLock(0):
                    raise ValueError('类型库正在保存，请稍后重试。')
                try:
                    if self.read_component_limits() != original:
                        raise ValueError('类型库已被其他窗口更新，请重新打开后编辑。')
                    write_json_atomic(self.type_library_path, limits)
                finally:
                    lock.unlock()
            except (OSError, ValueError) as error:
                QMessageBox.warning(dialog, '类型库保存失败', str(error))
                return
            self.component_limits = limits
            for row in range(self.table_channels.rowCount()):
                selected = self.table_channels.cellWidget(row, 3).currentData()
                self.populate_type_choices(row, selected)
            dialog.accept()

        actions = QHBoxLayout()
        layout.addLayout(actions)
        add = QPushButton('新增类型')
        add.clicked.connect(lambda: add_row())
        remove = QPushButton('删除选中行')
        remove.clicked.connect(lambda: table.removeRow(table.currentRow()))
        actions.addWidget(add)
        actions.addWidget(remove)
        actions.addStretch()
        cancel = QPushButton('取消')
        cancel.clicked.connect(dialog.reject)
        actions.addWidget(cancel)
        confirm = QPushButton('保存')
        confirm.setStyleSheet('background-color: #0057d2; border-radius: 8px;')
        confirm.clicked.connect(save)
        actions.addWidget(confirm)
        dialog.exec_()

    def populate_type_choices(self, row, selected):
        combo = self.table_channels.cellWidget(row, 3)
        combo.clear()
        combo.addItem('手动 / 无上限', '')
        for name, limit in self.component_limits.items():
            combo.addItem(name, name)
            combo.setItemData(combo.count() - 1, f'类型库上限 {limit} ℃', Qt.ToolTipRole)
        if selected and selected not in self.component_limits:
            combo.addItem(f'{selected}（已存）', selected)
        combo.setCurrentIndex(combo.findData(selected))
        item = self.table_channels.item(row, 2)
        flags = item.flags()
        item.setFlags(flags & ~Qt.ItemIsEditable if selected else flags | Qt.ItemIsEditable)

    def select_component_type(self, row):
        combo = self.table_channels.cellWidget(row, 3)
        name = combo.currentData()
        item = self.table_channels.item(row, 2)
        if name in self.component_limits:
            item.setText(self.component_limits[name])
        elif not name:
            item.setText('')
        self.populate_type_choices(row, name)

    def apply_channel_config(self, channels):
        for r in range(self.table_channels.rowCount()):
            w = self.table_channels.cellWidget(r, 0)
            chk = w.findChild(QCheckBox)
            h_name = chk.text()

            matched = next((c for c in channels if c.get("hardware_name") == h_name), None)
            channel = matched or {}
            chk.setChecked(channel.get('enabled', False))
            self.table_channels.item(r, 1).setText(channel.get('custom_name', ''))
            self.table_channels.item(r, 2).setText(str(channel.get('limit', '')))
            self.populate_type_choices(r, channel.get('component_type', ''))

    def read_channel_presets(self):
        directory = os.path.join(self.base_dir, 'channel_presets')
        if not os.path.isdir(directory):
            return []
        hardware = {self.table_channels.cellWidget(r, 0).findChild(QCheckBox).text()
                    for r in range(self.table_channels.rowCount())}
        presets = []
        names = set()
        for filename in sorted(os.listdir(directory)):
            if not filename.endswith('.json'):
                continue
            path = os.path.join(directory, filename)
            with open(path, encoding='utf-8') as stream:
                value = json.load(stream)
            if not isinstance(value, dict) or value.get('format') != 'thermal-channels-v1':
                raise ValueError(f'无法读取通道存档 {filename}，请检查文件格式。')
            name, channels = value.get('name'), value.get('channels')
            if (not isinstance(name, str) or not name.strip() or name.casefold() in names
                    or not isinstance(channels, list) or len(channels) > 60):
                raise ValueError(f'通道存档 {filename} 的名称或通道列表无效。')
            used = set()
            for channel in channels:
                if (not isinstance(channel, dict)
                        or not isinstance(channel.get('hardware_name'), str)
                        or channel['hardware_name'] not in hardware
                        or channel['hardware_name'] in used
                        or not isinstance(channel.get('enabled'), bool)
                        or not isinstance(channel.get('custom_name'), str)
                        or not isinstance(channel.get('component_type', ''), str)
                        or not isinstance(channel.get('limit'), str)):
                    raise ValueError(f'通道存档 {filename} 的通道内容无效。')
                used.add(channel['hardware_name'])
            names.add(name.casefold())
            presets.append((path, value))
        return sorted(presets, key=lambda item: item[1]['name'].casefold())

    def save_channel_preset(self):
        name, ok = QInputDialog.getText(self, '保存通道配置', '请输入存档名称：',
                                       text=self.cbo_projects.currentText())
        if not ok or not name.strip():
            return
        name = name.strip()
        try:
            presets = self.read_channel_presets()
            path = next((path for path, value in presets
                         if value['name'].casefold() == name.casefold()), None)
            if path is not None:
                if QMessageBox.question(self, '覆盖通道配置', f'已存在【{name}】，确定覆盖吗？',
                                        QMessageBox.Yes | QMessageBox.No,
                                        QMessageBox.No) != QMessageBox.Yes:
                    return
            else:
                path = os.path.join(self.base_dir, 'channel_presets', uuid.uuid4().hex + '.json')
            write_json_atomic(path, {'format': 'thermal-channels-v1', 'name': name,
                                     'channels': self.collect_channel_config()})
        except (OSError, ValueError) as error:
            QMessageBox.warning(self, '保存失败', f'通道配置保存失败：{error}')
            return
        self.log(f'已保存通道配置【{name}】，新建工程后可点击“套用通道配置”。')

    def apply_channel_preset(self):
        if not self.cbo_projects.currentText():
            QMessageBox.information(self, '请选择工程', '请先新建或选择工程，再套用通道配置。')
            return
        try:
            presets = self.read_channel_presets()
        except (OSError, ValueError) as error:
            QMessageBox.warning(self, '读取失败', f'通道配置读取失败：{error}')
            return
        if not presets:
            QMessageBox.information(self, '暂无通道配置', '请先在配置好的工程中点击“保存通道配置”。')
            return
        names = [value['name'] for _, value in presets]
        name, ok = QInputDialog.getItem(self, '套用通道配置', '选择已保存的通道配置：',
                                       names, 0, False)
        if not ok:
            return
        if QMessageBox.question(self, '确认套用',
                                f'套用【{name}】将替换当前工程的通道勾选、名称和限值，并保存工程配置。确定继续吗？',
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        preset = next(value for _, value in presets if value['name'] == name)
        self.apply_channel_config(preset['channels'])
        if self.save_project_config() is not None:
            self.log(f'已套用通道配置【{name}】并保存到当前工程。')

    def clear_channels(self):
        reply = QMessageBox.question(
            self,
            "确认清空通道",
            "确定要清空所有已勾选的硬件通道、自定义命名和限值吗？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )
        if reply == QMessageBox.Yes:
            self.apply_channel_config([])
            self.log("已清空所有硬件通道配置。")

    def clear_fixed_images(self):
        if self.table_fixed_imgs.rowCount() == 0:
            return
        reply = QMessageBox.question(
            self,
            "确认清空图片",
            "确定要清空所有公共固定图片吗？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )
        if reply == QMessageBox.Yes:
            for r in range(self.table_fixed_imgs.rowCount()):
                self._queue_image_deletion(r)
            self.table_fixed_imgs.setRowCount(0)
            self.log("已清空图片列表；下次生成时会删除报告中对应的图片。")

    def insert_fixed_img_row(self, fpath, enabled=True, status="待插入", record_id=None):
        r = self.table_fixed_imgs.rowCount()
        self.table_fixed_imgs.insertRow(r)

        # 列0：勾选框
        chk_widget = QWidget()
        chk_layout = QHBoxLayout(chk_widget)
        chk_layout.setContentsMargins(0, 0, 0, 0)
        chk_layout.setAlignment(Qt.AlignCenter)
        chk = QCheckBox()
        chk.setChecked(enabled)
        chk_layout.addWidget(chk)
        self.table_fixed_imgs.setCellWidget(r, 0, chk_widget)

        # 列1：状态
        status_item = QTableWidgetItem(status)
        status_item.setTextAlignment(Qt.AlignCenter)
        status_item.setFlags(status_item.flags() & ~Qt.ItemIsEditable)
        if status == "已插入":
            status_item.setForeground(Qt.darkGreen)
            font = status_item.font()
            font.setBold(True)
            status_item.setFont(font)
        else:
            status_item.setForeground(Qt.gray)
        self.table_fixed_imgs.setItem(r, 1, status_item)

        # 列2：路径
        path_item = QTableWidgetItem(fpath)
        path_item.setData(Qt.UserRole, record_id or uuid.uuid4().hex)
        path_item.setFlags(path_item.flags() & ~Qt.ItemIsEditable)
        self.table_fixed_imgs.setItem(r, 2, path_item)

    def add_fixed_image(self):
        fpaths, _ = QFileDialog.getOpenFileNames(self, "选择固定图片 (可多选)", "", "Images (*.png *.jpg *.bmp *.jpeg)")
        for fpath in fpaths:
            if fpath:
                self.insert_fixed_img_row(fpath, enabled=True, status="待插入")

    def del_fixed_image(self):
        rows = sorted(set(idx.row() for idx in self.table_fixed_imgs.selectedIndexes()), reverse=True)
        for r in rows:
            self._queue_image_deletion(r)
            self.table_fixed_imgs.removeRow(r)
        if rows:
            self.log("下次生成时会删除报告中对应的图片，其他图片保留。")

    def _queue_image_deletion(self, row):
        item = self.table_fixed_imgs.item(row, 2)
        if item and item.data(Qt.UserRole):
            key = item.data(Qt.UserRole)
            if key not in self.pending_image_deletions:
                self.pending_image_deletions.append(key)
                status = self.table_fixed_imgs.item(row, 1)
                self.deleted_image_records.append({'id': key, 'path': item.text(),
                                                   'status': status.text() if status else ''})

    def add_condition(self):
        cname, ok = QInputDialog.getText(self, "添加工况", "请输入输出到表头的工况名\n(如: C口 15V/3A 充电):")
        if ok and cname.strip():
            self.add_cond_row(cname.strip())

    def add_cond_row(self, cname, csv_path="", pz_path="", enabled=True, status="待生成",
                     record_id=None, phases=None):
        r = self.table_conds.rowCount()
        self.table_conds.insertRow(r)

        # 列0：启用复选框
        chk_widget = QWidget()
        chk_layout = QHBoxLayout(chk_widget)
        chk_layout.setContentsMargins(0, 0, 0, 0)
        chk_layout.setAlignment(Qt.AlignCenter)
        chk = QCheckBox()
        chk.setChecked(enabled)
        chk_layout.addWidget(chk)
        self.table_conds.setCellWidget(r, 0, chk_widget)

        # 列1：状态标签
        status_item = QTableWidgetItem(status)
        status_item.setTextAlignment(Qt.AlignCenter)
        status_item.setFlags(status_item.flags() & ~Qt.ItemIsEditable)
        if status == "已插入":
            status_item.setForeground(Qt.darkGreen)
            font = status_item.font()
            font.setBold(True)
            status_item.setFont(font)
        else:
            status_item.setForeground(Qt.gray)
        self.table_conds.setItem(r, 1, status_item)

        # 列2：工况名
        item = QTableWidgetItem(cname)
        item.setData(Qt.UserRole, record_id or uuid.uuid4().hex)
        item.setData(Qt.UserRole + 1, phases or {})
        self.table_conds.setItem(r, 2, item)

        # 文件选择器封装
        def make_path_picker(path, filter_str):
            w = QWidget()
            l = QHBoxLayout(w)
            l.setContentsMargins(0,0,0,0)
            txt = QLineEdit(path)
            btn = QPushButton("...")
            btn.clicked.connect(lambda _, t=txt: self.pick_file(t, filter_str))
            l.addWidget(txt)
            l.addWidget(btn)
            return w

        # 列3：CSV 路径
        self.table_conds.setCellWidget(r, 3, make_path_picker(csv_path, "CSV (*.csv)"))
        # 列4：Power-Z 截图
        self.table_conds.setCellWidget(r, 4, make_path_picker(pz_path, "Image (*.png *.jpg *.bmp)"))

        db_widget = QWidget()
        db_layout = QHBoxLayout(db_widget)
        db_layout.setContentsMargins(0, 0, 0, 0)
        db_layout.setSpacing(2)
        filename = QLineEdit()
        filename.setReadOnly(True)
        filename.setPlaceholderText('选择 DB')
        filename.setMinimumWidth(0)
        db_layout.addWidget(filename, 1)
        for label, hint, action in [('…', '选择 Power-Z DB', self.pick_condition_db),
                                    ('×', '清除 Power-Z DB', self.clear_condition_db)]:
            button = QPushButton(label)
            button.setToolTip(hint)
            button.setAccessibleName(hint)
            button.setFixedWidth(24)
            button.setStyleSheet('padding: 3px')
            button.clicked.connect(lambda _, entry=item, callback=action: callback(entry))
            db_layout.addWidget(button)
        self.table_conds.setCellWidget(r, 5, db_widget)
        self.update_condition_db_cell(item)

        btn_del = QPushButton("删除")
        btn_del.setObjectName("btn_danger")
        condition_id = item.data(Qt.UserRole)
        btn_del.clicked.connect(lambda _, key=condition_id: self.delete_condition(key))
        self.table_conds.setCellWidget(r, self.table_conds.columnCount() - 1, btn_del)

    def update_condition_db_cell(self, item):
        widget = self.table_conds.cellWidget(item.row(), 5)
        path = (item.data(Qt.UserRole + 1) or {}).get('db_path', '')
        filename = widget.findChild(QLineEdit)
        filename.setText(os.path.basename(path))
        filename.setCursorPosition(0)
        filename.setToolTip(path)

    def save_condition_phases(self, item, settings):
        previous = item.data(Qt.UserRole + 1)
        item.setData(Qt.UserRole + 1, settings)
        if self.save_project_config() is None:
            item.setData(Qt.UserRole + 1, previous)
            return False
        self.update_condition_db_cell(item)
        return True

    def pick_condition_db(self, item):
        from powerz_db import POWERZ_DB_FILTER
        if self._operation_running():
            return
        settings = item.data(Qt.UserRole + 1) or {}
        picture = self.table_conds.cellWidget(item.row(), 4).findChild(QLineEdit).text()
        start = settings.get('db_path') or picture or self.current_project_excel
        path, _ = QFileDialog.getOpenFileName(
            self, '选择本工况的曲线数据库', os.path.dirname(start), POWERZ_DB_FILTER)
        if not path:
            return
        self.centralWidget().setEnabled(False)
        self.log(f'[{item.text()}] 正在识别 {os.path.basename(path)} 的功率变化。')
        self.db_import_item = item
        self.db_import_worker = ImportPowerZThread(path, settings)
        self.db_import_worker.succeeded.connect(self.on_db_imported)
        self.db_import_worker.failed.connect(self.on_db_import_failed)
        self.db_import_worker.finished.connect(self.on_db_import_finished)
        self.db_import_worker.start()

    def on_db_imported(self, settings, samples, event_count):
        item = self.db_import_item
        if self.save_condition_phases(item, settings):
            self.log(f'[{item.text()}] 读取 {samples:,} 个采样，识别 {event_count} 个功率变化点。'
                     '生成此工况时自动匹配测温行并标黄。')

    def on_db_import_failed(self, message):
        self.log(f'读取 Power-Z DB 失败：{message}')
        QMessageBox.warning(self, '读取 Power-Z DB 失败', message)

    def on_db_import_finished(self):
        self.db_import_item = None
        self.centralWidget().setEnabled(True)

    def clear_condition_db(self, item):
        from powerz_db import switch_to_picture
        settings = item.data(Qt.UserRole + 1) or {}
        if settings.get('db_path') and self.save_condition_phases(item, switch_to_picture(settings)):
            self.log(f'[{item.text()}] 已清除曲线 DB。仅有截图时可手动设置降档点。')

    def edit_phases(self):
        from phase_editor import PhaseEditor
        row = self.table_conds.currentRow()
        if row < 0:
            QMessageBox.information(self, '选择工况', '请先点击要配置的工况。')
            return
        item = self.table_conds.item(row, 2)
        picture = self.table_conds.cellWidget(row, 4).findChild(QLineEdit).text()
        if picture and not os.path.isfile(picture):
            QMessageBox.warning(self, '截图路径', '请重新选择可读取的 Power-Z 截图。')
            return
        dialog = PhaseEditor(picture, item.data(Qt.UserRole + 1) or {}, self)
        if dialog.exec_() == QDialog.Accepted:
            self.save_condition_phases(item, dialog.settings)

    def _operation_running(self):
        return any(worker is not None and worker.isRunning()
                   for worker in (getattr(self, 'worker', None),
                                  getattr(self, 'delete_worker', None),
                                  getattr(self, 'db_import_worker', None)))

    def closeEvent(self, event):
        if self._operation_running():
            QMessageBox.warning(self, '正在处理', '报告正在处理中，请完成后再关闭软件。')
            event.ignore()
        else:
            event.accept()

    def delete_condition(self, condition_id):
        self.delete_conditions([condition_id])

    def delete_selected_conditions(self):
        rows = sorted({index.row() for index in self.table_conds.selectedIndexes()})
        ids = [self.table_conds.item(row, 2).data(Qt.UserRole) for row in rows]
        if not ids:
            QMessageBox.information(self, '未选择工况', '请先按 Ctrl 或 Shift 选择要删除的工况行。')
            return
        self.delete_conditions(ids)

    def delete_conditions(self, condition_ids):
        if self._operation_running():
            QMessageBox.warning(self, '正在处理', '请等待当前报告操作完成后再删除工况。')
            return
        config = self.collect_project_config()
        if not config:
            QMessageBox.warning(self, '无法删除', '请先新建或选择工程。')
            return
        conditions = [c for c in config['conditions'] if c['id'] in condition_ids]
        if len(conditions) != len(set(condition_ids)):
            return
        names = '、'.join(c['name'] for c in conditions)
        reply = QMessageBox.question(
            self, '确认删除工况',
            f"确定删除选中的 {len(conditions)} 个工况【{names}】吗？\n\n"
            '将同时删除对应附表和总表数据，剩余工况向左排列。\n'
            '工程报告、其他工况及原始 CSV/图片文件会保留。',
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if reply != QMessageBox.Yes:
            return
        config_path = os.path.join(self.cfg_dir, f'{self.cbo_projects.currentText()}.json')
        self.centralWidget().setEnabled(False)
        self.log(f"正在删除工况：{names}")
        self.delete_worker = DeleteConditionThread(
            self.current_project_excel, conditions, config, config_path)
        self.delete_worker.log_updated.connect(self.log)
        self.delete_worker.succeeded.connect(self.on_condition_deleted)
        self.delete_worker.failed.connect(self.on_condition_delete_error)
        self.delete_worker.start()

    def on_condition_deleted(self):
        self.centralWidget().setEnabled(True)
        self.on_project_changed()
        self.log('工况已删除，报告已保存；新增工况生成时会接在剩余工况之后。')

    def on_condition_delete_error(self, message):
        self.centralWidget().setEnabled(True)
        self.log(f'删除失败：{message}')
        QMessageBox.critical(self, '删除失败', message)

    def pick_file(self, line_edit, filter_str):
        fpath, _ = QFileDialog.getOpenFileName(self, "选择文件", "", filter_str)
        if fpath: line_edit.setText(fpath)

    def collect_channel_config(self):
        channels = []
        for row in range(self.table_channels.rowCount()):
            checkbox = self.table_channels.cellWidget(row, 0).findChild(QCheckBox)
            name = self.table_channels.item(row, 1).text()
            limit = self.table_channels.item(row, 2).text()
            component = self.table_channels.cellWidget(row, 3).currentData()
            if checkbox.isChecked() or name or limit or component:
                channel = {'hardware_name': checkbox.text(), 'enabled': checkbox.isChecked(),
                           'custom_name': name, 'limit': limit}
                if component:
                    channel['component_type'] = component
                channels.append(channel)
        return channels

    def collect_project_config(self):
        proj_name = self.cbo_projects.currentText()
        if not proj_name: return

        cfg = {"project_excel": self.current_project_excel, "channels": [], "fixed_images": [], "conditions": [],
               'deleted_image_ids': self.pending_image_deletions,
               'deleted_image_records': self.deleted_image_records}

        cfg['channels'] = self.collect_channel_config()

        # 保存固定图片列表（路径 + 勾选状态 + 插入状态）
        for r in range(self.table_fixed_imgs.rowCount()):
            item = self.table_fixed_imgs.item(r, 2)
            path = item.text() if item else ""
            chk_w = self.table_fixed_imgs.cellWidget(r, 0)
            checked = chk_w.findChild(QCheckBox).isChecked() if chk_w else True
            st_item = self.table_fixed_imgs.item(r, 1)
            status = st_item.text() if st_item else "待插入"
            if path:
                cfg["fixed_images"].append({"id": item.data(Qt.UserRole), "path": path,
                                            "enabled": checked, "status": status})

        # 保存工况列表（启用 + 状态 + 名称 + CSV + PowerZ）
        for r in range(self.table_conds.rowCount()):
            chk_w = self.table_conds.cellWidget(r, 0)
            enabled = chk_w.findChild(QCheckBox).isChecked() if chk_w else True
            st_item = self.table_conds.item(r, 1)
            status = st_item.text() if st_item else "待生成"
            cname = self.table_conds.item(r, 2).text() if self.table_conds.item(r, 2) else ""
            w_csv = self.table_conds.cellWidget(r, 3)
            csv_path = w_csv.findChild(QLineEdit).text() if w_csv else ""
            w_pz = self.table_conds.cellWidget(r, 4)
            pz_path = w_pz.findChild(QLineEdit).text() if w_pz else ""
            cfg["conditions"].append({
                "id": self.table_conds.item(r, 2).data(Qt.UserRole),
                "name": cname,
                "csv": csv_path,
                "powerz": pz_path,
                "enabled": enabled,
                "status": status,
                "phases": self.table_conds.item(r, 2).data(Qt.UserRole + 1) or {}
            })

        return cfg

    def save_project_config(self):
        cfg = self.collect_project_config()
        if cfg is None:
            return
        cfg_path = os.path.join(self.cfg_dir, f"{self.cbo_projects.currentText()}.json")
        try:
            write_json_atomic(cfg_path, cfg)
        except OSError:
            message = f'无法保存到 {cfg_path}。请检查目录写入权限，或关闭占用存档的程序后重试。'
            self.log(f'保存失败：{message}')
            QMessageBox.warning(self, '保存失败', message)
            return
        self.log('已保存当前配置。')
        return cfg

    def open_current_excel(self):
        if os.path.exists(self.current_project_excel):
            os.startfile(self.current_project_excel)
        else:
            QMessageBox.warning(self, "错误", "工程Excel不存在！")

    def run_generation(self):
        if self._operation_running():
            return
        if not os.path.exists(self.current_project_excel):
            QMessageBox.warning(self, "错误", "工程Excel不存在，请先新建！")
            return

        # 1. 检查已插入工况并弹出二次确认防覆盖
        already_inserted_names = []
        for r in range(self.table_conds.rowCount()):
            chk_w = self.table_conds.cellWidget(r, 0)
            enabled = chk_w.findChild(QCheckBox).isChecked() if chk_w else False
            if enabled:
                st_item = self.table_conds.item(r, 1)
                st_text = st_item.text() if st_item else ""
                if st_text == "已插入":
                    cname = self.table_conds.item(r, 2).text() if self.table_conds.item(r, 2) else f"第{r+1}行"
                    already_inserted_names.append(cname)

        if already_inserted_names:
            reply = QMessageBox.question(
                self,
                "⚠️ 覆盖提示",
                f"检测到以下工况此前已生成过数据：\n\n【{'、'.join(already_inserted_names)}】\n\n重新生成将会覆盖原有的工作表与数据，确定要继续吗？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No
            )
            if reply != QMessageBox.Yes:
                return

        project_config = self.save_project_config()
        if project_config is None:
            return

        # 2. 收集通道配置
        channels_config = []
        for channel in project_config['channels']:
            if channel['enabled']:
                name = channel['custom_name'].strip()
                if not name:
                    QMessageBox.warning(self, "警告", f"勾选的通道 '{channel['hardware_name']}' 没有填写自定义命名！")
                    return
                channels_config.append(dict(channel, custom_name=name))

        if not channels_config:
            QMessageBox.warning(self, "错误", "至少需要勾选并配置一个硬件通道！")
            return

        # 3. 收集本次勾选的工况
        cond_configs = []
        self.active_generating_cond_rows = []
        for r in range(self.table_conds.rowCount()):
            chk_w = self.table_conds.cellWidget(r, 0)
            enabled = chk_w.findChild(QCheckBox).isChecked() if chk_w else False
            if not enabled:
                continue
            cname = self.table_conds.item(r, 2).text() if self.table_conds.item(r, 2) else ""
            w_csv = self.table_conds.cellWidget(r, 3)
            csv_path = w_csv.findChild(QLineEdit).text() if w_csv else ""
            w_pz = self.table_conds.cellWidget(r, 4)
            pz_path = w_pz.findChild(QLineEdit).text() if w_pz else ""
            if not csv_path:
                continue
            cond_configs.append({"id": self.table_conds.item(r, 2).data(Qt.UserRole),
                                 "name": cname, "csv": csv_path, "powerz": pz_path})
            self.active_generating_cond_rows.append(r)

        if not cond_configs:
            QMessageBox.warning(self, "错误", "至少需要勾选一个配有 CSV 的工况！")
            return

        # 4. 收集本次勾选要插入的固定图片
        fixed_images = []
        self.active_generating_img_rows = []
        for r in range(self.table_fixed_imgs.rowCount()):
            chk_w = self.table_fixed_imgs.cellWidget(r, 0)
            enabled = chk_w.findChild(QCheckBox).isChecked() if chk_w else False
            if enabled:
                item = self.table_fixed_imgs.item(r, 2)
                if item and item.text():
                    fixed_images.append({'id': item.data(Qt.UserRole), 'path': item.text()})
                    self.active_generating_img_rows.append(r)

        self.centralWidget().setEnabled(False)
        self.btn_run.setEnabled(False)
        self.progress_bar.setValue(0)

        self.worker = WorkerThread(self.current_project_excel, cond_configs, fixed_images,
                                   channels_config, dict(project_config, simplified_report=True,
                                                         source_config_dir=self.cfg_dir))
        self.worker.progress_updated.connect(self.progress_bar.setValue)
        self.worker.log_updated.connect(self.log)
        self.worker.finished_signal.connect(self.on_process_finished)
        self.worker.error_signal.connect(self.on_process_error)
        self.worker.start()

    def on_process_finished(self):
        self.centralWidget().setEnabled(True)
        self.pending_image_deletions = []
        self.deleted_image_records = []
        self.btn_run.setEnabled(True)
        self.progress_bar.setValue(100)

        # 成功后：将本次生成的工况标记为绿色已插入，并自动取消勾选
        for r in getattr(self, "active_generating_cond_rows", []):
            if r < self.table_conds.rowCount():
                chk_w = self.table_conds.cellWidget(r, 0)
                if chk_w:
                    chk = chk_w.findChild(QCheckBox)
                    if chk: chk.setChecked(False)  # 自动取消勾选
                st_item = self.table_conds.item(r, 1)
                if st_item:
                    st_item.setText("已插入")
                    st_item.setForeground(Qt.darkGreen)
                    font = st_item.font()
                    font.setBold(True)
                    st_item.setFont(font)

        # 成功后：将本次插入的固定图片标记为绿色已插入，并自动取消勾选
        for r in getattr(self, "active_generating_img_rows", []):
            if r < self.table_fixed_imgs.rowCount():
                chk_w = self.table_fixed_imgs.cellWidget(r, 0)
                if chk_w:
                    chk = chk_w.findChild(QCheckBox)
                    if chk: chk.setChecked(False)  # 自动取消勾选
                st_item = self.table_fixed_imgs.item(r, 1)
                if st_item:
                    st_item.setText("已插入")
                    st_item.setForeground(Qt.darkGreen)
                    font = st_item.font()
                    font.setBold(True)
                    st_item.setFont(font)

        if self.save_project_config() is not None:
            QMessageBox.information(self, "完成", "批量制作成功！已为您自动标记已插入项目并更新界面。即将打开报告。")
        self.open_current_excel()

    def on_process_error(self, err_msg):
        self.centralWidget().setEnabled(True)
        self.btn_run.setEnabled(True)
        self.log(f"执行失败: {err_msg}")
        QMessageBox.critical(self, "生成失败", err_msg)

def authorize(activation):
    message = ''
    try:
        activation.load()
        if activation.card:
            return activation.accept(activation.card, date.today())
    except ValueError as error:
        message = str(error)
    except OSError:
        message = '无法读写本机授权记录，请检查当前用户目录的权限。'

    dialog = QDialog()
    dialog.setWindowTitle('温升报告生成器 · 卡密激活')
    dialog.setMinimumWidth(430)
    layout = QVBoxLayout(dialog)
    layout.setContentsMargins(20, 20, 20, 20)
    layout.addWidget(QLabel('将本机机器码发给签发人，获取两个月卡密。'))
    row = QHBoxLayout()
    machine = QLineEdit(activation.machine)
    machine.setReadOnly(True)
    machine.setAccessibleName('本机机器码')
    copy = QPushButton('复制机器码')
    copy.clicked.connect(lambda: QApplication.clipboard().setText(activation.machine))
    row.addWidget(machine)
    row.addWidget(copy)
    layout.addLayout(row)
    entry = QLineEdit()
    entry.setPlaceholderText('粘贴本机卡密')
    entry.setAccessibleName('卡密')
    layout.addWidget(entry)
    status = QLabel(message)
    status.setStyleSheet('color: #a12b20')
    layout.addWidget(status)
    buttons = QHBoxLayout()
    buttons.addStretch()
    cancel = QPushButton('退出')
    cancel.clicked.connect(dialog.reject)
    enter = QPushButton('激活并进入')
    enter.setStyleSheet('background: #0057d2; color: white; padding: 6px 14px')
    enter.setDefault(True)
    buttons.addWidget(cancel)
    buttons.addWidget(enter)
    layout.addLayout(buttons)
    expiry = None

    def submit():
        nonlocal expiry
        try:
            expiry = activation.accept(entry.text(), date.today())
        except ValueError as error:
            status.setText(str(error))
        except OSError:
            status.setText('无法保存卡密，请检查当前用户目录的权限后重试。')
        else:
            dialog.accept()

    enter.clicked.connect(submit)
    entry.setFocus()
    return expiry if dialog.exec_() == QDialog.Accepted else None


def main():
    configure_qt_plugins()
    app = QApplication(sys.argv)
    try:
        activation = Activation.current_user()
    except (OSError, ValueError, KeyError):
        QMessageBox.critical(None, '授权失败', '无法读取本机授权信息，请检查 Windows 用户环境。')
        return 1
    expiry = authorize(activation)
    if expiry is None:
        return 0
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument('--dev', action='store_true')
    parser.add_argument('--data-dir')
    options, _ = parser.parse_known_args()
    window = ThermalApp(development=options.dev, data_dir=options.data_dir)
    title = window.windowTitle()

    def show_expiry(end):
        window.setWindowTitle(f'{title}  ·  可用至 {end - timedelta(days=1)}')

    show_expiry(expiry)
    timer = QTimer(window)

    def check_date():
        if date.today() == activation.last_seen or window._operation_running():
            return
        timer.stop()
        end = authorize(activation)
        if end is None:
            window.close()
        else:
            show_expiry(end)
            timer.start()

    timer.setInterval(1000)
    timer.timeout.connect(check_date)
    timer.start()
    window.show()
    return app.exec_()


if __name__ == "__main__":
    sys.exit(main())
