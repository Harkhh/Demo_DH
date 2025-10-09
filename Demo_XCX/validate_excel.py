"""
简易脚本：读取指定文件夹的 Excel 文件，根据自定义判断条件验证固定字段。
固定字段：景区名称、小程序/服务号/公众号名称、类别、服务类目、是否服务商开发、服务商名、企业简称、营业执照公司名称
支持规则类型：
1. 列级规则：对单个字段的所有行进行验证
2. 行級條件規則：當某字段滿足條件時，另一字段必須滿足指定條件
預期結果：通過/失敗
依賴：openpyxl PyQt5
"""
import os
import sys
import glob
import json
from openpyxl import load_workbook

# 固定的表头字段
FIXED_FIELDS = [
    "景区名称", "小程序/服务号/公众号名称", "类别", "服务类目",
    "是否服务商开发", "服务商名", "企业简称", "营业执照公司名称"
]

# 判断条件类型
CONDITION_TYPES = {
    "is_empty": "为空",
    "not_empty": "不为空",
    "equals": "等于",
    "not_equals": "不等于",
    "contains": "包含",
    "not_contains": "不包含",
    "in_list": "在范围内",
    "not_in_list": "不在范围内"
}

# 默认验证规则
DEFAULT_RULES = [
    {"type": "column", "field": "景区名称", "condition": "not_empty", "value": "", "expect": "pass", "description": "景区名称不能为空"},
    {"type": "column", "field": "类别", "condition": "in_list", "value": "小程序,服务号,公众号", "expect": "pass", "description": "类别必须为小程序/服务号/公众号之一"},
    {"type": "row_conditional", "if_field": "类别", "if_condition": "equals", "if_value": "小程序", "then_field": "服务类目", "then_condition": "not_empty", "then_value": "", "description": "类别为小程序时，服务类目不能为空"},
    {"type": "row_conditional", "if_field": "是否服务商开发", "if_condition": "equals", "if_value": "是", "then_field": "服务商名", "then_condition": "not_empty", "then_value": "", "description": "是否服务商开发为是时，服务商名不能为空"}
]

def check_condition(cell_value, condition, compare_value):
    """检查单个条件是否满足"""
    cell_str = str(cell_value).strip() if cell_value is not None else ""
    
    if condition == "is_empty":
        return cell_str == ""
    elif condition == "not_empty":
        return cell_str != ""
    elif condition == "equals":
        return cell_str == str(compare_value).strip()
    elif condition == "not_equals":
        return cell_str != str(compare_value).strip()
    elif condition == "contains":
        return str(compare_value).strip() in cell_str
    elif condition == "not_contains":
        return str(compare_value).strip() not in cell_str
    elif condition == "in_list":
        values = [v.strip() for v in str(compare_value).split(",")]
        return cell_str in values
    elif condition == "not_in_list":
        values = [v.strip() for v in str(compare_value).split(",")]
        return cell_str not in values
    return False

def validate_directory(dir_path, rules=None):
    """验证目录下所有 Excel 文件"""
    if rules is None:
        rules = DEFAULT_RULES
    
    if not os.path.isdir(dir_path):
        print(f"文件夹不存在：{dir_path}", file=sys.stderr)
        return
    
    pattern = os.path.join(dir_path, "*.xlsx")
    files = sorted(glob.glob(pattern))
    targets = [f for f in files if not os.path.basename(f).startswith("~$")]
    
    all_errors = []
    
    for path in targets:
        try:
            wb = load_workbook(path, data_only=True)
        except Exception as e:
            print(f"打开文件失败: {path} 错误: {e}", file=sys.stderr)
            continue
        
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            
            # 构建表头映射
            headers = {}
            for col_idx in range(1, ws.max_column + 1):
                val = ws.cell(row=1, column=col_idx).value
                if val is not None:
                    headers[str(val).strip()] = col_idx
            
            # 分离列级规则和行级条件规则
            column_rules = [r for r in rules if r.get("type") == "column"]
            row_conditional_rules = [r for r in rules if r.get("type") == "row_conditional"]
            
            # 验证列级规则
            for rule in column_rules:
                field = rule.get("field")
                condition = rule.get("condition")
                compare_value = rule.get("value", "")
                expect = rule.get("expect", "pass")
                description = rule.get("description", "")
                
                if field not in headers:
                    continue
                
                col_idx = headers[field]
                
                for r in range(2, ws.max_row + 1):
                    first_cell = ws.cell(row=r, column=1).value
                    if first_cell is None or (isinstance(first_cell, str) and first_cell.strip() == ""):
                        continue
                    
                    cell_value = ws.cell(row=r, column=col_idx).value
                    result = check_condition(cell_value, condition, compare_value)
                    
                    if expect == "pass" and not result:
                        error = f"[{path}] Sheet:[{sheet_name}] 行:{r} 字段:[{field}] 当前值:[{cell_value}] 错误:{description or '不符合条件'}"
                        print(error)
                        all_errors.append(error)
                    elif expect == "fail" and result:
                        error = f"[{path}] Sheet:[{sheet_name}] 行:{r} 字段:[{field}] 当前值:[{cell_value}] 错误:不应满足条件但满足了"
                        print(error)
                        all_errors.append(error)
            
            # 验证行级条件规则
            for rule in row_conditional_rules:
                if_field = rule.get("if_field")
                if_condition = rule.get("if_condition")
                if_value = rule.get("if_value", "")
                then_field = rule.get("then_field")
                then_condition = rule.get("then_condition")
                then_value = rule.get("then_value", "")
                description = rule.get("description", "")
                
                if if_field not in headers or then_field not in headers:
                    continue
                
                if_col = headers[if_field]
                then_col = headers[then_field]
                
                for r in range(2, ws.max_row + 1):
                    first_cell = ws.cell(row=r, column=1).value
                    if first_cell is None or (isinstance(first_cell, str) and first_cell.strip() == ""):
                        continue
                    
                    # 检查条件字段
                    if_cell_value = ws.cell(row=r, column=if_col).value
                    if_result = check_condition(if_cell_value, if_condition, if_value)
                    
                    # 如果条件满足，检查目标字段
                    if if_result:
                        then_cell_value = ws.cell(row=r, column=then_col).value
                        then_result = check_condition(then_cell_value, then_condition, then_value)
                        
                        if not then_result:
                            error = f"[{path}] Sheet:[{sheet_name}] 行:{r} 条件:[{if_field}={if_cell_value}] 目标字段:[{then_field}] 当前值:[{then_cell_value}] 错误:{description}"
                            print(error)
                            all_errors.append(error)
        
        wb.close()
    
    if all_errors:
        print(f"\n共发现 {len(all_errors)} 个错误")
    else:
        print("验证通过，未发现错误")

def launch_gui():
    try:
        from PyQt5 import QtWidgets, QtCore, QtGui
    except Exception as e:
        print("无法启动 GUI：缺少 PyQt5。", file=sys.stderr)
        return
    
    class RuleDialog(QtWidgets.QDialog):
        """规则编辑对话框"""
        def __init__(self, rule=None, parent=None):
            super().__init__(parent)
            self.setWindowTitle("编辑验证规则")
            self.resize(550, 500)
            layout = QtWidgets.QVBoxLayout(self)
            layout.setSpacing(10)
            layout.setContentsMargins(15, 15, 15, 15)
            
            # 规则类型选择
            type_group = QtWidgets.QGroupBox("规则类型")
            type_layout = QtWidgets.QVBoxLayout(type_group)
            self.type_combo = QtWidgets.QComboBox()
            self.type_combo.addItem("📋 列级规则 (单字段验证)", "column")
            self.type_combo.addItem("🔗 行级条件规则 (跨字段验证)", "row_conditional")
            self.type_combo.currentIndexChanged.connect(self.on_type_changed)
            type_layout.addWidget(self.type_combo)
            layout.addWidget(type_group)
            
            # 动态区域
            self.dynamic_widget = QtWidgets.QWidget()
            self.dynamic_layout = QtWidgets.QVBoxLayout(self.dynamic_widget)
            self.dynamic_layout.setSpacing(8)
            layout.addWidget(self.dynamic_widget)
            
            # 按钮
            btn_layout = QtWidgets.QHBoxLayout()
            btn_layout.addStretch()
            btn_ok = QtWidgets.QPushButton("✓ 确定")
            btn_ok.setDefault(True)
            btn_ok.setMinimumWidth(100)
            btn_ok.clicked.connect(self.accept)
            btn_cancel = QtWidgets.QPushButton("✗ 取消")
            btn_cancel.setMinimumWidth(100)
            btn_cancel.clicked.connect(self.reject)
            btn_layout.addWidget(btn_ok)
            btn_layout.addWidget(btn_cancel)
            layout.addLayout(btn_layout)
            
            if rule:
                rule_type = rule.get("type", "column")
                idx = 0 if rule_type == "column" else 1
                self.type_combo.setCurrentIndex(idx)
                self.load_rule(rule)
            else:
                self.on_type_changed(0)
        
        def clear_dynamic_layout(self):
            while self.dynamic_layout.count():
                item = self.dynamic_layout.takeAt(0)
                if item.widget():
                    item.widget().deleteLater()
        
        def on_type_changed(self, index):
            self.clear_dynamic_layout()
            rule_type = self.type_combo.currentData()
            
            if rule_type == "column":
                group = QtWidgets.QGroupBox("列级规则配置")
                group_layout = QtWidgets.QFormLayout(group)
                group_layout.setSpacing(10)
                
                self.field_combo = QtWidgets.QComboBox()
                self.field_combo.addItems(FIXED_FIELDS)
                group_layout.addRow("字段:", self.field_combo)
                
                self.cond_combo = QtWidgets.QComboBox()
                for key, label in CONDITION_TYPES.items():
                    self.cond_combo.addItem(label, key)
                group_layout.addRow("判断条件:", self.cond_combo)
                
                self.value_edit = QtWidgets.QLineEdit()
                self.value_edit.setPlaceholderText("范围条件用逗号分隔，如: 值1,值2,值3")
                group_layout.addRow("比较值:", self.value_edit)
                
                self.expect_combo = QtWidgets.QComboBox()
                self.expect_combo.addItem("✓ 通过 (满足条件)", "pass")
                self.expect_combo.addItem("✗ 失败 (不满足条件)", "fail")
                group_layout.addRow("预期结果:", self.expect_combo)
                
                self.desc_edit = QtWidgets.QLineEdit()
                self.desc_edit.setPlaceholderText("错误时显示的描述信息")
                group_layout.addRow("错误描述:", self.desc_edit)
                
                self.dynamic_layout.addWidget(group)
            
            elif rule_type == "row_conditional":
                # IF 部分
                if_group = QtWidgets.QGroupBox("条件部分 (IF)")
                if_layout = QtWidgets.QFormLayout(if_group)
                if_layout.setSpacing(10)
                
                self.if_field_combo = QtWidgets.QComboBox()
                self.if_field_combo.addItems(FIXED_FIELDS)
                if_layout.addRow("条件字段:", self.if_field_combo)
                
                self.if_cond_combo = QtWidgets.QComboBox()
                for key, label in CONDITION_TYPES.items():
                    self.if_cond_combo.addItem(label, key)
                if_layout.addRow("条件判断:", self.if_cond_combo)
                
                self.if_value_edit = QtWidgets.QLineEdit()
                self.if_value_edit.setPlaceholderText("条件值")
                if_layout.addRow("条件值:", self.if_value_edit)
                
                self.dynamic_layout.addWidget(if_group)
                
                # THEN 部分
                then_group = QtWidgets.QGroupBox("目标部分 (THEN)")
                then_layout = QtWidgets.QFormLayout(then_group)
                then_layout.setSpacing(10)
                
                self.then_field_combo = QtWidgets.QComboBox()
                self.then_field_combo.addItems(FIXED_FIELDS)
                then_layout.addRow("目标字段:", self.then_field_combo)
                
                self.then_cond_combo = QtWidgets.QComboBox()
                for key, label in CONDITION_TYPES.items():
                    self.then_cond_combo.addItem(label, key)
                then_layout.addRow("目标条件:", self.then_cond_combo)
                
                self.then_value_edit = QtWidgets.QLineEdit()
                self.then_value_edit.setPlaceholderText("目标值")
                then_layout.addRow("目标值:", self.then_value_edit)
                
                self.dynamic_layout.addWidget(then_group)
                
                # 描述
                desc_group = QtWidgets.QGroupBox("其他")
                desc_layout = QtWidgets.QFormLayout(desc_group)
                self.desc_edit = QtWidgets.QLineEdit()
                self.desc_edit.setPlaceholderText("错误时显示的描述信息")
                desc_layout.addRow("错误描述:", self.desc_edit)
                self.dynamic_layout.addWidget(desc_group)
        
        def load_rule(self, rule):
            rule_type = rule.get("type", "column")
            
            if rule_type == "column":
                if hasattr(self, 'field_combo'):
                    idx = self.field_combo.findText(rule.get("field", ""))
                    if idx >= 0: self.field_combo.setCurrentIndex(idx)
                if hasattr(self, 'cond_combo'):
                    idx = self.cond_combo.findData(rule.get("condition", ""))
                    if idx >= 0: self.cond_combo.setCurrentIndex(idx)
                if hasattr(self, 'value_edit'):
                    self.value_edit.setText(rule.get("value", ""))
                if hasattr(self, 'expect_combo'):
                    idx = self.expect_combo.findData(rule.get("expect", "pass"))
                    if idx >= 0: self.expect_combo.setCurrentIndex(idx)
                if hasattr(self, 'desc_edit'):
                    self.desc_edit.setText(rule.get("description", ""))
            
            elif rule_type == "row_conditional":
                if hasattr(self, 'if_field_combo'):
                    idx = self.if_field_combo.findText(rule.get("if_field", ""))
                    if idx >= 0: self.if_field_combo.setCurrentIndex(idx)
                if hasattr(self, 'if_cond_combo'):
                    idx = self.if_cond_combo.findData(rule.get("if_condition", ""))
                    if idx >= 0: self.if_cond_combo.setCurrentIndex(idx)
                if hasattr(self, 'if_value_edit'):
                    self.if_value_edit.setText(rule.get("if_value", ""))
                if hasattr(self, 'then_field_combo'):
                    idx = self.then_field_combo.findText(rule.get("then_field", ""))
                    if idx >= 0: self.then_field_combo.setCurrentIndex(idx)
                if hasattr(self, 'then_cond_combo'):
                    idx = self.then_cond_combo.findData(rule.get("then_condition", ""))
                    if idx >= 0: self.then_cond_combo.setCurrentIndex(idx)
                if hasattr(self, 'then_value_edit'):
                    self.then_value_edit.setText(rule.get("then_value", ""))
                if hasattr(self, 'desc_edit'):
                    self.desc_edit.setText(rule.get("description", ""))
        
        def get_rule(self):
            rule_type = self.type_combo.currentData()
            
            if rule_type == "column":
                return {
                    "type": "column",
                    "field": self.field_combo.currentText(),
                    "condition": self.cond_combo.currentData(),
                    "value": self.value_edit.text().strip(),
                    "expect": self.expect_combo.currentData(),
                    "description": self.desc_edit.text().strip()
                }
            elif rule_type == "row_conditional":
                return {
                    "type": "row_conditional",
                    "if_field": self.if_field_combo.currentText(),
                    "if_condition": self.if_cond_combo.currentData(),
                    "if_value": self.if_value_edit.text().strip(),
                    "then_field": self.then_field_combo.currentText(),
                    "then_condition": self.then_cond_combo.currentData(),
                    "then_value": self.then_value_edit.text().strip(),
                    "description": self.desc_edit.text().strip()
                }
    
    class MainWindow(QtWidgets.QMainWindow):
        def __init__(self):
            super().__init__()
            self.setWindowTitle("Excel 验证器")
            self.resize(1200, 800)
            
            # 设置应用样式
            self.setStyleSheet("""
                QMainWindow {
                    background-color: #f5f5f5;
                }
                QGroupBox {
                    font-weight: bold;
                    border: 2px solid #ddd;
                    border-radius: 5px;
                    margin-top: 10px;
                    padding-top: 10px;
                    background-color: white;
                }
                QGroupBox::title {
                    subcontrol-origin: margin;
                    left: 15px;
                    padding: 0 8px;
                    color: #333;
                }
                QPushButton {
                    padding: 8px 16px;
                    border-radius: 4px;
                    background-color: #4CAF50;
                    color: white;
                    border: none;
                    min-height: 28px;
                    font-weight: 500;
                }
                QPushButton:hover {
                    background-color: #45a049;
                }
                QPushButton:pressed {
                    background-color: #3d8b40;
                }
                QPushButton:disabled {
                    background-color: #cccccc;
                    color: #666666;
                }
                QLineEdit, QTextEdit {
                    border: 1px solid #ddd;
                    border-radius: 4px;
                    padding: 6px;
                    background-color: white;
                }
                QLineEdit:focus, QTextEdit:focus {
                    border: 2px solid #4CAF50;
                }
                QListWidget {
                    border: 1px solid #ddd;
                    border-radius: 4px;
                    background-color: white;
                    alternate-background-color: #fafafa;
                }
                QListWidget::item {
                    padding: 8px;
                    border-bottom: 1px solid #f0f0f0;
                }
                QListWidget::item:selected {
                    background-color: #E8F5E9;
                    color: #333;
                }
                QToolBar {
                    background-color: white;
                    border: 1px solid #ddd;
                    spacing: 5px;
                    padding: 5px;
                }
                QToolButton {
                    padding: 5px;
                    border-radius: 3px;
                }
                QToolButton:hover {
                    background-color: #e0e0e0;
                }
                QTabWidget::pane {
                    border: 1px solid #ddd;
                    border-radius: 4px;
                    background-color: white;
                }
                QTabBar::tab {
                    padding: 8px 16px;
                    margin-right: 2px;
                    background-color: #f5f5f5;
                    border: 1px solid #ddd;
                    border-bottom: none;
                    border-top-left-radius: 4px;
                    border-top-right-radius: 4px;
                }
                QTabBar::tab:selected {
                    background-color: white;
                    font-weight: bold;
                }
            """)
            
            # 创建工具栏
            toolbar = self.addToolBar("主工具栏")
            toolbar.setMovable(False)
            toolbar.setIconSize(QtCore.QSize(24, 24))
            
            # 添加工具栏按钮
            action_add = toolbar.addAction("➕ 添加规则")
            action_add.triggered.connect(self.add_rule)
            
            action_edit = toolbar.addAction("✏️ 编辑规则")
            action_edit.triggered.connect(self.edit_rule)
            
            action_remove = toolbar.addAction("🗑️ 删除规则")
            action_remove.triggered.connect(self.remove_rule)
            
            toolbar.addSeparator()
            
            action_import = toolbar.addAction("📥 导入")
            action_import.triggered.connect(self.import_rules)
            
            action_export = toolbar.addAction("📤 导出")
            action_export.triggered.connect(self.export_rules)
            
            toolbar.addSeparator()
            
            action_default = toolbar.addAction("🔄 默认规则")
            action_default.triggered.connect(self.load_default_rules)
            
            action_clear = toolbar.addAction("🧹 清空")
            action_clear.triggered.connect(self.clear_rules)
            
            toolbar.addSeparator()
            
            # 添加弹簧使后续按钮靠右
            spacer = QtWidgets.QWidget()
            spacer.setSizePolicy(QtWidgets.QSizePolicy.Expanding, QtWidgets.QSizePolicy.Preferred)
            toolbar.addWidget(spacer)
            
            action_run = toolbar.addAction("▶️ 运行验证")
            action_run.triggered.connect(self.run)
            
            # 创建中心部件
            central_widget = QtWidgets.QWidget()
            self.setCentralWidget(central_widget)
            main_layout = QtWidgets.QVBoxLayout(central_widget)
            main_layout.setSpacing(10)
            main_layout.setContentsMargins(10, 10, 10, 10)
            
            # 目录选择区域 - 紧凑布局
            dir_widget = QtWidgets.QWidget()
            dir_widget.setStyleSheet("background-color: white; border-radius: 5px; padding: 8px;")
            dir_layout = QtWidgets.QHBoxLayout(dir_widget)
            dir_layout.setContentsMargins(8, 8, 8, 8)
            
            dir_label = QtWidgets.QLabel("📁 目录:")
            dir_label.setMinimumWidth(60)
            self.dir_edit = QtWidgets.QLineEdit()
            self.dir_edit.setPlaceholderText("请选择包含 Excel 文件的目录...")
            btn_dir = QtWidgets.QPushButton("🔍 浏览")
            btn_dir.setMaximumWidth(100)
            btn_dir.clicked.connect(self.select_dir)
            
            dir_layout.addWidget(dir_label)
            dir_layout.addWidget(self.dir_edit, 1)
            dir_layout.addWidget(btn_dir)
            
            main_layout.addWidget(dir_widget)
            
            # 固定字段说明
            fields_label = QtWidgets.QLabel(f"📌 验证字段: {', '.join(FIXED_FIELDS)}")
            fields_label.setWordWrap(True)
            fields_label.setStyleSheet("color: #555; padding: 6px 10px; background-color: #E3F2FD; border-radius: 4px; font-size: 10pt;")
            main_layout.addWidget(fields_label)
            
            # 创建分割器
            splitter = QtWidgets.QSplitter(QtCore.Qt.Vertical)
            
            # 上部：规则管理区域
            rules_widget = QtWidgets.QWidget()
            rules_layout = QtWidgets.QVBoxLayout(rules_widget)
            rules_layout.setContentsMargins(0, 0, 0, 0)
            
            rules_header = QtWidgets.QHBoxLayout()
            rules_title = QtWidgets.QLabel("📋 验证规则")
            rules_title.setStyleSheet("font-weight: bold; font-size: 12pt; color: #333;")
            self.stats_label = QtWidgets.QLabel("规则数量: 0")
            self.stats_label.setStyleSheet("color: #666; font-size: 10pt;")
            rules_header.addWidget(rules_title)
            rules_header.addStretch()
            rules_header.addWidget(self.stats_label)
            rules_layout.addLayout(rules_header)
            
            # 规则列表
            self.rules_list = QtWidgets.QListWidget()
            self.rules_list.setAlternatingRowColors(True)
            self.rules_list.itemDoubleClicked.connect(self.edit_rule)
            self.rules_list.setContextMenuPolicy(QtCore.Qt.CustomContextMenu)
            self.rules_list.customContextMenuRequested.connect(self.show_context_menu)
            rules_layout.addWidget(self.rules_list)
            
            splitter.addWidget(rules_widget)
            
            # 下部：结果展示区域（使用 Tab)
            self.tab_widget = QtWidgets.QTabWidget()
            
            # Tab 1: 验证结果
            result_widget = QtWidgets.QWidget()
            result_layout = QtWidgets.QVBoxLayout(result_widget)
            result_layout.setContentsMargins(10, 10, 10, 10)
            
            self.status = QtWidgets.QTextEdit()
            self.status.setReadOnly(True)
            self.status.setStyleSheet("font-family: Consolas, 'Courier New', monospace; font-size: 10pt;")
            result_layout.addWidget(self.status)
            
            # 结果操作按钮
            result_btns = QtWidgets.QHBoxLayout()
            btn_copy = QtWidgets.QPushButton("📋 复制")
            btn_copy.setStyleSheet("QPushButton { background-color: #607D8B; max-width: 100px; }")
            btn_copy.clicked.connect(self.copy_status)
            btn_clear_status = QtWidgets.QPushButton("🗑️ 清空")
            btn_clear_status.setStyleSheet("QPushButton { background-color: #607D8B; max-width: 100px; }")
            btn_clear_status.clicked.connect(self.status.clear)
            btn_save_log = QtWidgets.QPushButton("💾 保存日志")
            btn_save_log.setStyleSheet("QPushButton { background-color: #607D8B; max-width: 120px; }")
            btn_save_log.clicked.connect(self.save_log)
            result_btns.addWidget(btn_copy)
            result_btns.addWidget(btn_clear_status)
            result_btns.addWidget(btn_save_log)
            result_btns.addStretch()
            result_layout.addLayout(result_btns)
            
            self.tab_widget.addTab(result_widget, "📝 验证结果")
            
            # Tab 2: 统计信息
            stats_widget = QtWidgets.QWidget()
            stats_layout = QtWidgets.QVBoxLayout(stats_widget)
            stats_layout.setContentsMargins(10, 10, 10, 10)
            
            self.stats_text = QtWidgets.QTextEdit()
            self.stats_text.setReadOnly(True)
            self.stats_text.setStyleSheet("font-size: 10pt;")
            stats_layout.addWidget(self.stats_text)
            
            self.tab_widget.addTab(stats_widget, "📊 统计信息")
            
            splitter.addWidget(self.tab_widget)
            
            # 设置分割器比例
            splitter.setStretchFactor(0, 3)
            splitter.setStretchFactor(1, 2)
            
            main_layout.addWidget(splitter, 1)
            
            # 初始化
            self.rules = []
            self.load_default_rules()
            
            # 创建状态栏
            self.statusBar().showMessage("就绪")
        
        def show_context_menu(self, pos):
            """显示右键菜单"""
            menu = QtWidgets.QMenu(self)
            edit_action = menu.addAction("✏️ 编辑")
            delete_action = menu.addAction("🗑️ 删除")
            menu.addSeparator()
            copy_action = menu.addAction("📋 复制规则文本")
            
            action = menu.exec_(self.rules_list.mapToGlobal(pos))
            
            if action == edit_action:
                self.edit_rule()
            elif action == delete_action:
                self.remove_rule()
            elif action == copy_action:
                current_item = self.rules_list.currentItem()
                if current_item:
                    QtWidgets.QApplication.clipboard().setText(current_item.text())
                    self.statusBar().showMessage("已复制到剪贴板", 2000)
        
        def copy_status(self):
            """复制状态输出内容"""
            text = self.status.toPlainText()
            if text:
                QtWidgets.QApplication.clipboard().setText(text)
                self.statusBar().showMessage("已复制验证结果到剪贴板", 2000)
            else:
                self.statusBar().showMessage("没有内容可复制", 2000)
        
        def clear_rules(self):
            """清空所有规则"""
            if not self.rules:
                return
            
            reply = QtWidgets.QMessageBox.question(
                self, '确认清空', 
                '确定要清空所有规则吗？',
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No
            )
            
            if reply == QtWidgets.QMessageBox.Yes:
                self.rules = []
                self.refresh_rules_list()
                self.statusBar().showMessage("已清空所有规则", 2000)
        
        def save_log(self):
            """保存验证日志到文件"""
            text = self.status.toPlainText()
            if not text:
                QtWidgets.QMessageBox.information(self, "提示", "没有日志可以保存")
                return
            
            file_path, _ = QtWidgets.QFileDialog.getSaveFileName(
                self, "保存日志", "validation_log.txt", "文本文件 (*.txt);;所有文件 (*.*)"
            )
            
            if file_path:
                try:
                    with open(file_path, 'w', encoding='utf-8') as f:
                        f.write(text)
                    self.statusBar().showMessage(f"日志已保存到: {file_path}", 3000)
                except Exception as e:
                    QtWidgets.QMessageBox.critical(self, "错误", f"保存失败: {e}")
        
        def update_stats(self):
            """更新统计信息"""
            col_count = len([r for r in self.rules if r.get("type") == "column"])
            row_count = len([r for r in self.rules if r.get("type") == "row_conditional"])
            
            stats_html = f"""
            <h3>规则统计</h3>
            <table border="1" cellpadding="5" cellspacing="0" style="border-collapse: collapse;">
                <tr style="background-color: #4CAF50; color: white;">
                    <th>项目</th>
                    <th>数量</th>
                </tr>
                <tr>
                    <td>总规则数</td>
                    <td><b>{len(self.rules)}</b></td>
                </tr>
                <tr style="background-color: #f9f9f9;">
                    <td>列级规则</td>
                    <td>{col_count}</td>
                </tr>
                <tr>
                    <td>行级条件规则</td>
                    <td>{row_count}</td>
                </tr>
            </table>
            
            <h3 style="margin-top: 20px;">规则详情</h3>
            <ul>
            """
            
            for i, rule in enumerate(self.rules, 1):
                stats_html += f"<li><b>规则 {i}:</b> {self.rule_to_str(rule)}</li>"
            
            stats_html += "</ul>"
            
            self.stats_text.setHtml(stats_html)
        
        def select_dir(self):
            d = QtWidgets.QFileDialog.getExistingDirectory(self, "选择目录")
            if d:
                self.dir_edit.setText(d)
                self.statusBar().showMessage(f"已选择: {d}", 3000)
        
        def rule_to_str(self, rule):
            rule_type = rule.get("type", "column")
            if rule_type == "column":
                field = rule.get("field", "")
                condition = CONDITION_TYPES.get(rule.get("condition", ""), "")
                value = rule.get("value", "")
                expect = "✓" if rule.get("expect") == "pass" else "✗"
                desc = rule.get("description", "")
                return f"[列级{expect}] {field} {condition} {value} ({desc})"
            elif rule_type == "row_conditional":
                if_field = rule.get("if_field", "")
                if_cond = CONDITION_TYPES.get(rule.get("if_condition", ""), "")
                if_val = rule.get("if_value", "")
                then_field = rule.get("then_field", "")
                then_cond = CONDITION_TYPES.get(rule.get("then_condition", ""), "")
                desc = rule.get("description", "")
                return f"[行级] IF {if_field} {if_cond} {if_val} THEN {then_field} {then_cond} ({desc})"
            return str(rule)
        
        def refresh_rules_list(self):
            self.rules_list.clear()
            for rule in self.rules:
                self.rules_list.addItem(self.rule_to_str(rule))
            
            # 更新统计
            col_count = len([r for r in self.rules if r.get("type") == "column"])
            row_count = len([r for r in self.rules if r.get("type") == "row_conditional"])
            self.stats_label.setText(f"总计: {len(self.rules)} 条 (列级: {col_count}, 行级: {row_count})")
            
            # 更新统计信息标签页
            self.update_stats()
        
        def add_rule(self):
            dialog = RuleDialog(parent=self)
            if dialog.exec_() == QtWidgets.QDialog.Accepted:
                rule = dialog.get_rule()
                self.rules.append(rule)
                self.refresh_rules_list()
        
        def edit_rule(self):
            idx = self.rules_list.currentRow()
            if idx < 0:
                return
            dialog = RuleDialog(self.rules[idx], parent=self)
            if dialog.exec_() == QtWidgets.QDialog.Accepted:
                self.rules[idx] = dialog.get_rule()
                self.refresh_rules_list()
        
        def remove_rule(self):
            idx = self.rules_list.currentRow()
            if idx >= 0:
                reply = QtWidgets.QMessageBox.question(
                    self, '确认删除', 
                    '确定要删除选中的规则吗？',
                    QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No
                )
                if reply == QtWidgets.QMessageBox.Yes:
                    del self.rules[idx]
                    self.refresh_rules_list()
                    self.statusBar().showMessage("已删除规则", 2000)
        
        def load_default_rules(self):
            self.rules = DEFAULT_RULES.copy()
            self.refresh_rules_list()
            self.statusBar().showMessage("已加载默认规则", 2000)
        
        def export_rules(self):
            """导出规则到 JSON 文件"""
            if not self.rules:
                QtWidgets.QMessageBox.information(self, "提示", "没有规则可以导出")
                return
            
            file_path, _ = QtWidgets.QFileDialog.getSaveFileName(
                self, "导出规则", "validation_rules.json", "JSON 文件 (*.json)"
            )
            
            if file_path:
                try:
                    with open(file_path, 'w', encoding='utf-8') as f:
                        json.dump(self.rules, f, ensure_ascii=False, indent=2)
                    self.status.append(f"✓ 规则已导出到: {file_path}")
                    self.statusBar().showMessage("导出成功", 2000)
                except Exception as e:
                    QtWidgets.QMessageBox.critical(self, "错误", f"导出失败: {e}")
        
        def import_rules(self):
            """从 JSON 文件导入规则"""
            file_path, _ = QtWidgets.QFileDialog.getOpenFileName(
                self, "导入规则", "", "JSON 文件 (*.json)"
            )
            
            if file_path:
                try:
                    with open(file_path, 'r', encoding='utf-8') as f:
                        imported_rules = json.load(f)
                    
                    if not isinstance(imported_rules, list):
                        QtWidgets.QMessageBox.warning(self, "警告", "文件格式不正确，应为规则列表")
                        return
                    
                    valid_rules = [r for r in imported_rules if isinstance(r, dict) and "type" in r]
                    
                    if not valid_rules:
                        QtWidgets.QMessageBox.warning(self, "警告", "未找到有效的规则")
                        return
                    
                    reply = QtWidgets.QMessageBox.question(
                        self, '导入规则', 
                        f'找到 {len(valid_rules)} 条规则。\n\n是否替换当前规则？\n点击 No 将追加到现有规则。',
                        QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No | QtWidgets.QMessageBox.Cancel
                    )
                    
                    if reply == QtWidgets.QMessageBox.Yes:
                        self.rules = valid_rules
                        self.status.append(f"✓ 已替换为导入的 {len(valid_rules)} 条规则")
                    elif reply == QtWidgets.QMessageBox.No:
                        self.rules.extend(valid_rules)
                        self.status.append(f"✓ 已追加 {len(valid_rules)} 条规则，总共 {len(self.rules)} 条")
                    else:
                        return
                    
                    self.refresh_rules_list()
                    self.statusBar().showMessage("导入成功", 2000)
                    
                except json.JSONDecodeError as e:
                    QtWidgets.QMessageBox.critical(self, "错误", f"JSON 解析错误: {e}")
                except Exception as e:
                    QtWidgets.QMessageBox.critical(self, "错误", f"导入失败: {e}")
        
        def run(self):
            """运行验证"""
            dir_path = self.dir_edit.text().strip()
            if not dir_path:
                QtWidgets.QMessageBox.warning(self, "警告", "请先选择目录")
                return
            if not self.rules:
                QtWidgets.QMessageBox.warning(self, "警告", "请先添加验证规则")
                return
            
            # 切换到结果标签页
            self.tab_widget.setCurrentIndex(0)
            
            self.status.clear()
            self.status.append("=" * 70)
            self.status.append(f"🚀 开始验证")
            self.status.append(f"📁 目录: {dir_path}")
            self.status.append(f"📊 规则: {len(self.rules)} 条")
            self.status.append(f"⏰ 时间: {QtCore.QDateTime.currentDateTime().toString('yyyy-MM-dd hh:mm:ss')}")
            self.status.append("=" * 70 + "\n")
            
            self.statusBar().showMessage("验证中，请稍候...")
            QtWidgets.QApplication.processEvents()
            
            import io
            old_stdout = sys.stdout
            sys.stdout = buffer = io.StringIO()
            
            validate_directory(dir_path, self.rules)
            
            sys.stdout = old_stdout
            output = buffer.getvalue()
            
            if output:
                self.status.append(output)
            else:
                self.status.append("✅ 验证完成，未发现错误！")
            
            self.status.append("\n" + "=" * 70)
            self.status.append(f"✓ 验证任务完成于 {QtCore.QDateTime.currentDateTime().toString('yyyy-MM-dd hh:mm:ss')}")
            self.status.append("=" * 70)
            
            self.statusBar().showMessage("验证完成 | 查看结果标签页", 5000)
    
    app = QtWidgets.QApplication(sys.argv)
    app.setStyle('Fusion')
    
    win = MainWindow()
    win.show()
    sys.exit(app.exec_())

if __name__ == '__main__':
    launch_gui()
