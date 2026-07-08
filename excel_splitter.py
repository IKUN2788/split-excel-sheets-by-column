import sys
import os
import pandas as pd
from PyQt5.QtWidgets import (QApplication, QMainWindow, QVBoxLayout, QHBoxLayout, 
                             QWidget, QPushButton, QLabel, QLineEdit, QComboBox, 
                             QListWidget, QTextEdit, QFileDialog, QSpinBox, 
                             QGroupBox, QProgressBar, QMessageBox, QCheckBox,
                             QTableWidget, QTableWidgetItem, QHeaderView)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont, QIcon, QColor
import traceback


class ExcelSplitterThread(QThread):
    """Excel拆分处理线程"""
    progress_updated = pyqtSignal(int)
    log_updated = pyqtSignal(str)
    finished_signal = pyqtSignal(bool, str)
    
    def __init__(self, file_path, sheet_configs, output_dir):
        super().__init__()
        self.file_path = file_path
        self.sheet_configs = sheet_configs
        self.output_dir = output_dir
    
    def run(self):
        try:
            total_sheets = len(self.sheet_configs)
            processed = 0
            
            for sheet_name, config in self.sheet_configs.items():
                if not config['enabled']:
                    continue
                    
                self.log_updated.emit(f"正在处理sheet: {sheet_name}")
                
                # 读取Excel sheet
                header_row = config['header_row'] - 1  # 转换为0索引
                split_column = config['split_column']
                
                if not split_column:
                    self.log_updated.emit(f"跳过sheet '{sheet_name}': 未选择拆分列")
                    processed += 1
                    self.progress_updated.emit(int(processed / total_sheets * 100))
                    continue
                
                try:
                    df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=header_row)
                    
                    if split_column not in df.columns:
                        self.log_updated.emit(f"警告: sheet '{sheet_name}' 中未找到列 '{split_column}'")
                        processed += 1
                        self.progress_updated.emit(int(processed / total_sheets * 100))
                        continue
                    
                    # 按指定列的值进行分组
                    unique_values = df[split_column].dropna().unique()
                    self.log_updated.emit(f"在列 '{split_column}' 中找到 {len(unique_values)} 个唯一值")
                    
                    # 为每个唯一值创建一个新的Excel文件
                    for value in unique_values:
                        filtered_df = df[df[split_column] == value]
                        
                        # 创建输出文件名
                        safe_value = str(value).replace('/', '_').replace('\\', '_').replace(':', '_')
                        output_filename = f"{sheet_name}_{split_column}_{safe_value}.xlsx"
                        output_path = os.path.join(self.output_dir, output_filename)
                        
                        # 保存到新文件
                        filtered_df.to_excel(output_path, index=False, sheet_name=sheet_name)
                        self.log_updated.emit(f"已创建文件: {output_filename} (包含 {len(filtered_df)} 行数据)")
                    
                except Exception as e:
                    self.log_updated.emit(f"处理sheet '{sheet_name}' 时出错: {str(e)}")
                
                processed += 1
                self.progress_updated.emit(int(processed / total_sheets * 100))
            
            self.finished_signal.emit(True, "拆分完成！")
            
        except Exception as e:
            self.finished_signal.emit(False, f"拆分过程中出现错误: {str(e)}")


class ExcelSplitterGUI(QMainWindow):
    def __init__(self):
        super().__init__()
        self.file_path = ""
        self.sheet_data = {}
        self.init_ui()
        
    def init_ui(self):
        self.setWindowTitle("Excel多Sheet按列拆分工具 - 专业版")
        self.setGeometry(100, 100, 900, 700)
        
        # 设置窗口图标和样式
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f5f5f5;
                font-size: 13px;
            }
            QGroupBox {
                font-weight: bold;
                font-size: 14px;
                border: 2px solid #cccccc;
                border-radius: 8px;
                margin-top: 10px;
                padding-top: 10px;
                background-color: white;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 8px 0 8px;
                color: #2c3e50;
                background-color: white;
                font-size: 14px;
                font-weight: bold;
            }
            QPushButton {
                background-color: #3498db;
                color: white;
                border: none;
                padding: 10px 18px;
                font-size: 13px;
                font-weight: bold;
                border-radius: 6px;
                min-height: 25px;
            }
            QPushButton:hover {
                background-color: #2980b9;
            }
            QPushButton:pressed {
                background-color: #21618c;
            }
            QPushButton:disabled {
                background-color: #bdc3c7;
                color: #7f8c8d;
            }
            QLabel {
                color: #2c3e50;
                font-size: 13px;
            }
            QSpinBox {
                border: 1px solid #bdc3c7;
                border-radius: 4px;
                padding: 6px;
                background-color: white;
                font-size: 13px;
            }
            QTableWidget {
                border: 1px solid #bdc3c7;
                border-radius: 6px;
                background-color: white;
                gridline-color: #ecf0f1;
                selection-background-color: #3498db;
                font-size: 13px;
            }
            QTableWidget::item {
                padding: 10px;
                border-bottom: 1px solid #ecf0f1;
            }
            QTableWidget::item:selected {
                background-color: #3498db;
                color: white;
            }
            QListWidget {
                border: 1px solid #bdc3c7;
                border-radius: 6px;
                background-color: white;
                selection-background-color: #3498db;
                font-size: 13px;
            }
            QListWidget::item {
                padding: 8px;
                border-bottom: 1px solid #ecf0f1;
            }
            QListWidget::item:selected {
                background-color: #3498db;
                color: white;
            }
            QTextEdit {
                border: 1px solid #bdc3c7;
                border-radius: 6px;
                background-color: white;
                font-family: 'Consolas', 'Monaco', monospace;
                font-size: 14px;
            }
            QProgressBar {
                border: 1px solid #bdc3c7;
                border-radius: 6px;
                text-align: center;
                background-color: #ecf0f1;
                font-size: 12px;
                font-weight: bold;
            }
            QProgressBar::chunk {
                background-color: #27ae60;
                border-radius: 5px;
            }
        """)
        
        # 创建中央widget
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        # 主布局 - 增加边距和间距
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(20, 20, 20, 20)
        main_layout.setSpacing(15)
        
        # 文件选择区域
        file_group = QGroupBox("📁 文件选择")
        file_layout = QHBoxLayout(file_group)
        file_layout.setContentsMargins(15, 20, 15, 15)
        file_layout.setSpacing(10)
        
        self.file_label = QLabel("请选择Excel文件...(或拖拽文件到此处)")
        self.file_label.setStyleSheet("""
            QLabel { 
                border: 2px dashed #3498db; 
                padding: 15px; 
                border-radius: 8px;
                background-color: #ecf0f1;
                color: #7f8c8d;
                font-style: italic;
            }
        """)
        self.file_label.setAcceptDrops(True)
        self.file_label.dragEnterEvent = self.drag_enter_event
        self.file_label.dropEvent = self.drop_event
        
        self.browse_btn = QPushButton("🔍 浏览文件")
        self.browse_btn.setStyleSheet("""
            QPushButton {
                background-color: #e74c3c;
                min-width: 100px;
            }
            QPushButton:hover {
                background-color: #c0392b;
            }
        """)
        self.browse_btn.clicked.connect(self.browse_file)
        
        file_layout.addWidget(self.file_label, 3)
        file_layout.addWidget(self.browse_btn, 1)
        
        # Sheet配置区域
        sheet_group = QGroupBox("📊 Sheet配置")
        sheet_layout = QVBoxLayout(sheet_group)
        sheet_layout.setContentsMargins(15, 20, 15, 15)
        sheet_layout.setSpacing(12)
        
        # 全局表头行设置
        header_layout = QHBoxLayout()
        header_layout.setSpacing(8)
        header_label = QLabel("默认表头行数:")
        header_label.setStyleSheet("font-weight: bold; color: #34495e;")
        header_layout.addWidget(header_label)
        
        self.default_header_spin = QSpinBox()
        self.default_header_spin.setMinimum(1)
        self.default_header_spin.setMaximum(100)
        self.default_header_spin.setValue(1)
        self.default_header_spin.valueChanged.connect(self.update_all_headers)
        self.default_header_spin.setStyleSheet("min-width: 60px;")
        header_layout.addWidget(self.default_header_spin)
        header_layout.addStretch()
        
        sheet_layout.addLayout(header_layout)
        
        # Sheet表格 - 显示sheet名和表头行数
        self.sheet_table = QTableWidget()
        self.sheet_table.setColumnCount(3)
        self.sheet_table.setHorizontalHeaderLabels(["✓ 参与拆分", "📄 Sheet名", "📋 表头所在行"])
        
        # 设置表格样式
        self.sheet_table.setStyleSheet("""
            QTableWidget {
                border: 2px solid #bdc3c7;
                border-radius: 8px;
            }
            QHeaderView::section {
                background-color: #34495e;
                color: white;
                padding: 8px;
                border: none;
                font-weight: bold;
            }
        """)
        
        # 设置表格列宽
        header = self.sheet_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.Fixed)     # 参与拆分列固定宽度
        header.setSectionResizeMode(1, QHeaderView.Stretch)   # Sheet名列自适应
        header.setSectionResizeMode(2, QHeaderView.Fixed)     # 表头行列固定宽度
        self.sheet_table.setColumnWidth(0, 100)
        self.sheet_table.setColumnWidth(2, 120)
        
        # 设置表格选择模式和高度
        self.sheet_table.setSelectionBehavior(QTableWidget.SelectRows)
        self.sheet_table.setSelectionMode(QTableWidget.SingleSelection)
        self.sheet_table.setMinimumHeight(220)  # 增加最小高度
        self.sheet_table.itemSelectionChanged.connect(self.on_sheet_table_selection_changed)
        
        sheet_layout.addWidget(self.sheet_table)
        
        # 创建共有列显示区域
        common_columns_group = QGroupBox("🎯 共有列配置")
        common_columns_layout = QVBoxLayout()
        common_columns_layout.setContentsMargins(15, 20, 15, 15)
        common_columns_layout.setSpacing(10)
        
        # 共有列说明
        self.common_columns_label = QLabel("💡 选择要拆分的列，将合并所有选中Sheet的数据后按该列的值进行拆分")
        self.common_columns_label.setStyleSheet("""
            color: #7f8c8d; 
            font-style: italic;
            background-color: #ecf0f1;
            padding: 8px;
            border-radius: 4px;
            border-left: 4px solid #3498db;
        """)
        common_columns_layout.addWidget(self.common_columns_label)
        
        # 共有列列表
        self.common_columns_list = QListWidget()
        self.common_columns_list.setMaximumHeight(130)
        self.common_columns_list.itemClicked.connect(self.on_common_column_selected)
        common_columns_layout.addWidget(self.common_columns_list)
        
        common_columns_group.setLayout(common_columns_layout)
        
        # 输出目录选择
        output_layout = QHBoxLayout()
        output_layout.setSpacing(10)
        self.output_dir_label = QLabel("📂 输出目录: 未选择")
        self.output_dir_label.setStyleSheet("""
            background-color: white;
            padding: 8px;
            border: 1px solid #bdc3c7;
            border-radius: 4px;
            font-weight: bold;
        """)
        
        self.output_dir_btn = QPushButton("📁 选择输出目录")
        self.output_dir_btn.setStyleSheet("""
            QPushButton {
                background-color: #f39c12;
                min-width: 120px;
            }
            QPushButton:hover {
                background-color: #e67e22;
            }
        """)
        self.output_dir_btn.clicked.connect(self.select_output_dir)
        output_layout.addWidget(self.output_dir_label, 3)
        output_layout.addWidget(self.output_dir_btn, 1)
        
        # 批量拆分按钮
        self.batch_split_btn = QPushButton("🚀 开始合并拆分")
        self.batch_split_btn.setEnabled(False)
        self.batch_split_btn.clicked.connect(self.batch_split_by_column)
        self.batch_split_btn.setStyleSheet("""
            QPushButton {
                background-color: #27ae60;
                color: white;
                border: none;
                padding: 12px;
                font-size: 14px;
                font-weight: bold;
                border-radius: 8px;
                min-height: 25px;
            }
            QPushButton:hover {
                background-color: #229954;
            }
            QPushButton:disabled {
                background-color: #bdc3c7;
                color: #7f8c8d;
            }
        """)
        
        # 进度条
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                border: 2px solid #bdc3c7;
                border-radius: 8px;
                text-align: center;
                background-color: #ecf0f1;
                font-weight: bold;
                color: #2c3e50;
            }
            QProgressBar::chunk {
                background-color: #27ae60;
                border-radius: 6px;
            }
        """)
        
        # 日志区域
        log_group = QGroupBox("📝 运行日志")
        log_layout = QVBoxLayout(log_group)
        log_layout.setContentsMargins(15, 20, 15, 15)
        
        self.log_text = QTextEdit()
        self.log_text.setMaximumHeight(150)
        self.log_text.setStyleSheet("""
            QTextEdit {
                background-color: #2c3e50;
                color: #ecf0f1;
                border: 2px solid #34495e;
                border-radius: 6px;
                font-family: 'Consolas', 'Monaco', monospace;
                font-size: 10px;
            }
        """)
        log_layout.addWidget(self.log_text)
        
        # 添加到主布局
        main_layout.addWidget(file_group)
        main_layout.addWidget(sheet_group)
        main_layout.addWidget(common_columns_group)
        main_layout.addLayout(output_layout)
        main_layout.addWidget(self.batch_split_btn)
        main_layout.addWidget(self.progress_bar)
        main_layout.addWidget(log_group)
        
        # 输出目录
        self.output_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")
        self.output_dir_label.setText(f"📂 输出目录: {self.output_dir}")
        
        self.log("🎉 程序启动完成，请选择Excel文件开始使用！")
        
    def drag_enter_event(self, event):
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()
            
    def drop_event(self, event):
        files = [u.toLocalFile() for u in event.mimeData().urls()]
        if files and files[0].endswith(('.xlsx', '.xls')):
            self.load_excel_file(files[0])
        
    def browse_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "选择Excel文件", "", "Excel文件 (*.xlsx *.xls)")
        if file_path:
            self.load_excel_file(file_path)
            
    def load_excel_file(self, file_path):
        self.file_path = file_path
        try:
            self.file_label.setText(f"已选择: {os.path.basename(self.file_path)}")
            
            # 读取所有sheet名称
            excel_file = pd.ExcelFile(self.file_path)
            sheet_names = excel_file.sheet_names
            
            self.sheet_data = {}
            self.sheet_table.setRowCount(0)
            
            for i, sheet_name in enumerate(sheet_names):
                self.sheet_data[sheet_name] = {
                    'enabled': True,
                    'header_row': 1,
                    'split_column': '',
                    'columns': []
                }
                
                # 添加表格行
                self.sheet_table.insertRow(i)
                
                # 参与拆分复选框
                checkbox = QCheckBox()
                checkbox.setChecked(True)
                checkbox.stateChanged.connect(lambda state, name=sheet_name: self.on_sheet_enabled_changed(name, state))
                checkbox_widget = QWidget()
                checkbox_layout = QHBoxLayout(checkbox_widget)
                checkbox_layout.addWidget(checkbox)
                checkbox_layout.setAlignment(Qt.AlignCenter)
                checkbox_layout.setContentsMargins(0, 0, 0, 0)
                self.sheet_table.setCellWidget(i, 0, checkbox_widget)
                
                # Sheet名列
                sheet_item = QTableWidgetItem(sheet_name)
                sheet_item.setFlags(sheet_item.flags() & ~Qt.ItemIsEditable)  # 不可编辑
                self.sheet_table.setItem(i, 1, sheet_item)
                
                # 表头行数列 - 使用SpinBox
                header_spin = QSpinBox()
                header_spin.setMinimum(1)
                header_spin.setMaximum(100)
                header_spin.setValue(1)
                header_spin.valueChanged.connect(lambda value, name=sheet_name: self.on_table_header_changed(name, value))
                self.sheet_table.setCellWidget(i, 2, header_spin)
            
            self.log(f"成功加载Excel文件，包含 {len(sheet_names)} 个sheet")
            
            # 选择第一个sheet
            if self.sheet_table.rowCount() > 0:
                self.sheet_table.selectRow(0)
            
            # 初始化共有列名显示
            self.update_common_columns()
                
        except Exception as e:
            self.log(f"加载Excel文件失败: {str(e)}")
            QMessageBox.critical(self, "错误", f"加载Excel文件失败:\n{str(e)}")
    
    def on_sheet_table_selection_changed(self):
        """表格选择变化时的处理（已简化，不再需要更新单个sheet配置）"""
        pass
    
    def on_table_header_changed(self, sheet_name, value):
        """表格中表头行数变化时的处理"""
        if sheet_name in self.sheet_data:
            self.sheet_data[sheet_name]['header_row'] = value
            # 重新加载列信息以更新共有列显示
            self.load_sheet_columns(sheet_name)
    
    def on_sheet_enabled_changed(self, sheet_name, state):
        """处理sheet启用状态变化"""
        if sheet_name in self.sheet_data:
            self.sheet_data[sheet_name]['enabled'] = state == Qt.Checked
            # 更新共有列显示
            self.update_common_columns()
    
    def on_sheet_selected(self, current, previous):
        # 这个方法现在不再使用，保留以防兼容性问题
        pass
        
    def load_sheet_columns(self, sheet_name):
        """加载sheet的列信息（已简化，不再需要更新单个sheet的列选择）"""
        try:
            config = self.sheet_data[sheet_name]
            header_row = config['header_row'] - 1
            
            # 读取sheet的列名
            df = pd.read_excel(self.file_path, sheet_name=sheet_name, 
                             header=header_row, nrows=0)
            columns = list(df.columns)
            
            config['columns'] = columns
            self.log(f"Sheet '{sheet_name}' 包含 {len(columns)} 列")
            
        except Exception as e:
            self.log(f"读取sheet '{sheet_name}' 的列信息失败: {str(e)}")
    
    def on_enable_changed(self, state):
        """复选框状态变化处理（已简化）"""
        pass
    
    def on_header_changed(self, value):
        """表头行数变化处理（已简化）"""
        pass
    
    def on_column_changed(self, column_name):
        """列选择变化处理（已简化）"""
        pass
    
    def update_all_headers(self, value):
        """更新所有sheet的默认表头行"""
        # 更新所有sheet的默认表头行
        for sheet_name in self.sheet_data:
            self.sheet_data[sheet_name]['header_row'] = value
        
        # 更新表格中所有的SpinBox
        for row in range(self.sheet_table.rowCount()):
            header_spin = self.sheet_table.cellWidget(row, 2)  # 表头行在第2列
            if header_spin:
                header_spin.blockSignals(True)
                header_spin.setValue(value)
                header_spin.blockSignals(False)
        
        # 更新共有列显示
        self.update_common_columns()
    
    def select_output_dir(self):
        dir_path = QFileDialog.getExistingDirectory(self, "选择输出目录", self.output_dir)
        if dir_path:
            self.output_dir = dir_path
            self.output_dir_label.setText(f"输出目录: {self.output_dir}")
            self.log(f"输出目录设置为: {dir_path}")
    
    def start_split(self):
        if not self.file_path:
            QMessageBox.warning(self, "警告", "请先选择Excel文件")
            return
        
        # 检查是否有启用的sheet
        enabled_sheets = {name: config for name, config in self.sheet_data.items() 
                         if config['enabled']}
        
        if not enabled_sheets:
            QMessageBox.warning(self, "警告", "请至少启用一个sheet进行拆分")
            return
        
        # 检查输出目录
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)
        
        # 开始拆分
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.start_btn.setEnabled(False)
        
        self.split_thread = ExcelSplitterThread(self.file_path, enabled_sheets, self.output_dir)
        self.split_thread.progress_updated.connect(self.progress_bar.setValue)
        self.split_thread.log_updated.connect(self.log)
        self.split_thread.finished_signal.connect(self.on_split_finished)
        self.split_thread.start()
    
    def on_split_finished(self, success, message):
        self.progress_bar.setVisible(False)
        self.start_btn.setEnabled(True)
        
        if success:
            self.log(message)
            QMessageBox.information(self, "完成", f"{message}\n输出目录: {self.output_dir}")
        else:
            self.log(f"错误: {message}")
            QMessageBox.critical(self, "错误", message)
    
    def update_common_columns(self):
        """更新共有列显示"""
        self.common_columns_list.clear()
        
        # 获取所有启用的sheet
        enabled_sheets = []
        for sheet_name, data in self.sheet_data.items():
            if data.get('enabled', True):  # 默认为True，因为复选框默认选中
                enabled_sheets.append(sheet_name)
        
        self.log(f"调试信息: 找到 {len(enabled_sheets)} 个启用的sheet: {enabled_sheets}")
        
        if not enabled_sheets:
            self.common_columns_label.setText("请先选择要参与拆分的Sheet")
            self.batch_split_btn.setEnabled(False)
            return
        
        if len(enabled_sheets) == 1:
            self.common_columns_label.setText(f"只选择了1个Sheet: {enabled_sheets[0]}")
            # 显示该sheet的所有列
            sheet_name = enabled_sheets[0]
            try:
                header_row = self.sheet_data[sheet_name]['header_row']
                df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=header_row-1, nrows=0)
                columns = df.columns.tolist()
                for col in columns:
                    self.common_columns_list.addItem(str(col))
                self.batch_split_btn.setEnabled(True)
            except Exception as e:
                self.common_columns_label.setText(f"读取列名失败: {str(e)}")
                self.batch_split_btn.setEnabled(False)
            return
        
        # 找出共有列
        try:
            common_columns = None
            for sheet_name in enabled_sheets:
                header_row = self.sheet_data[sheet_name]['header_row']
                df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=header_row-1, nrows=0)
                columns = set(df.columns.tolist())
                
                if common_columns is None:
                    common_columns = columns
                else:
                    common_columns = common_columns.intersection(columns)
            
            if common_columns:
                self.common_columns_label.setText(f"找到 {len(common_columns)} 个共有列 (来自 {len(enabled_sheets)} 个Sheet)")
                for col in sorted(common_columns):
                    self.common_columns_list.addItem(str(col))
                self.batch_split_btn.setEnabled(True)
            else:
                self.common_columns_label.setText(f"选中的 {len(enabled_sheets)} 个Sheet没有共有列")
                self.batch_split_btn.setEnabled(False)
                
        except Exception as e:
            self.common_columns_label.setText(f"分析共有列失败: {str(e)}")
            self.batch_split_btn.setEnabled(False)
    
    def on_common_column_selected(self, item):
         """处理共有列选择"""
         # 高亮选中的列
         for i in range(self.common_columns_list.count()):
             list_item = self.common_columns_list.item(i)
             if list_item == item:
                 list_item.setBackground(QColor(173, 216, 230))  # 浅蓝色
             else:
                 list_item.setBackground(QColor(255, 255, 255))  # 白色
    
    def batch_split_by_column(self):
        """按选中的共有列批量拆分"""
        selected_items = self.common_columns_list.selectedItems()
        if not selected_items:
            QMessageBox.warning(self, "警告", "请先选择要拆分的列！")
            return
        
        column_name = selected_items[0].text()
        
        # 获取所有启用的sheet
        enabled_sheets = []
        for sheet_name, data in self.sheet_data.items():
            if data.get('enabled', False):
                enabled_sheets.append(sheet_name)
        
        if not enabled_sheets:
            QMessageBox.warning(self, "警告", "请先选择要参与拆分的Sheet！")
            return
        
        # 确认对话框
        reply = QMessageBox.question(
            self, "确认批量拆分", 
            f"将对 {len(enabled_sheets)} 个Sheet按列 '{column_name}' 进行拆分，是否继续？\n\n"
            f"涉及的Sheet: {', '.join(enabled_sheets)}",
            QMessageBox.Yes | QMessageBox.No
        )
        
        if reply == QMessageBox.Yes:
            self.batch_split_sheets(enabled_sheets, column_name)
    
    def batch_split_sheets(self, enabled_sheets, column_name):
         """合并所有选中sheet的数据，然后按指定列拆分"""
         try:
             # 检查输出目录
             if not os.path.exists(self.output_dir):
                 os.makedirs(self.output_dir)
             
             # 开始拆分
             self.batch_split_btn.setEnabled(False)
             self.log(f"开始合并 {len(enabled_sheets)} 个Sheet的数据...")
             
             # 合并所有选中sheet的数据
             all_data = []
             for i, sheet_name in enumerate(enabled_sheets):
                 try:
                     header_row = self.sheet_data[sheet_name]['header_row']
                     df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=header_row-1)
                     
                     # 添加来源sheet列
                     df['来源Sheet'] = sheet_name
                     all_data.append(df)
                     
                     self.log(f"已读取Sheet '{sheet_name}': {len(df)} 行数据")
                     
                 except Exception as e:
                     self.log(f"读取Sheet '{sheet_name}' 失败: {str(e)}")
                     continue
             
             if not all_data:
                 raise Exception("没有成功读取到任何数据")
             
             # 合并所有数据
             merged_df = pd.concat(all_data, ignore_index=True, sort=False)
             self.log(f"合并完成，总共 {len(merged_df)} 行数据")
             
             # 检查拆分列是否存在
             if column_name not in merged_df.columns:
                 raise Exception(f"拆分列 '{column_name}' 在合并数据中不存在")
             
             # 按指定列的值进行分组拆分
             unique_values = merged_df[column_name].dropna().unique()
             self.log(f"按列 '{column_name}' 拆分，找到 {len(unique_values)} 个不同的值")
             
             success_count = 0
             for value in unique_values:
                 try:
                     # 过滤出当前值的数据
                     filtered_df = merged_df[merged_df[column_name] == value].copy()
                     
                     if len(filtered_df) == 0:
                         continue
                     
                     # 生成输出文件名
                     safe_value = str(value).replace('/', '_').replace('\\', '_').replace(':', '_')
                     output_filename = f"合并数据_{column_name}_{safe_value}.xlsx"
                     output_path = os.path.join(self.output_dir, output_filename)
                     
                     # 保存到Excel文件
                     filtered_df.to_excel(output_path, index=False)
                     success_count += 1
                     
                     self.log(f"已生成: {output_filename} ({len(filtered_df)} 行)")
                     
                 except Exception as e:
                     self.log(f"处理值 '{value}' 时出错: {str(e)}")
                     continue
             
             # 完成
             message = f"拆分完成！成功生成 {success_count} 个文件"
             self.log(message)
             self.batch_split_btn.setEnabled(True)
             QMessageBox.information(self, "完成", f"{message}\n输出目录: {self.output_dir}")
             
         except Exception as e:
             error_msg = f"合并拆分失败: {str(e)}"
             self.log(error_msg)
             self.batch_split_btn.setEnabled(True)
             QMessageBox.critical(self, "错误", error_msg)
    
    def on_batch_split_finished(self, success, message):
        """批量拆分完成回调（已不再使用）"""
        pass
    
    def log(self, message):
        self.log_text.append(f"[{pd.Timestamp.now().strftime('%H:%M:%S')}] {message}")
        self.log_text.verticalScrollBar().setValue(
            self.log_text.verticalScrollBar().maximum())


def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')  # 使用现代化样式
    
    window = ExcelSplitterGUI()
    window.show()
    
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()