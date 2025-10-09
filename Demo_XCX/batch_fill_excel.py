"""
简易脚本：读取文件夹下的 Excel 文件，在首列不为空的行下填写指定表头值（审核结果/审核人/审核日期），自动保存。
基于 PyQt5 的 GUI 前端。
依赖：openpyxl PyQt5（pip install openpyxl PyQt5）
GUI：无参数启动，交互选择目录并运行。
"""
import os
import sys
import glob
import getpass
from datetime import datetime
from openpyxl import load_workbook

def process_directory(dir_path, header_values):
    if not os.path.isdir(dir_path):
        print(f"文件夹不存在：{dir_path}", file=sys.stderr)
        return

    pattern = os.path.join(dir_path, "*.xlsx")
    files = sorted(glob.glob(pattern))
    # 过滤临时文件
    targets = [f for f in files if not os.path.basename(f).startswith("~$")]

    for path in targets:
        try:
            wb = load_workbook(path)
        except Exception as e:
            print(f"打开文件失败: {path} 错误: {e}", file=sys.stderr)
            continue

        # 只处理第一个 sheet
        if wb.sheetnames:
            ws = wb[wb.sheetnames[0]]
            sheet_name = wb.sheetnames[0]
            
            # 构建表头映射（假设表头在第1行）
            headers = {}
            for col_idx in range(1, ws.max_column + 1):
                val = ws.cell(row=1, column=col_idx).value
                if val is not None:
                    headers[str(val).strip()] = col_idx
            # 确保表头存在，否则追加
            for header in header_values.keys():
                if header not in headers:
                    new_col = ws.max_column + 1
                    ws.cell(row=1, column=new_col).value = header
                    headers[header] = new_col
            # 遍历数据行（从第2行开始），首列不为空则填写
            for r in range(2, ws.max_row + 1):
                first_cell = ws.cell(row=r, column=1).value
                if first_cell is None or (isinstance(first_cell, str) and first_cell.strip() == ""):
                    continue
                for header, val in header_values.items():
                    col = headers.get(header)
                    if col:
                        ws.cell(row=r, column=col).value = val

        try:
            wb.save(path)
            wb.close()
            print(f"已处理并保存：{path} (仅第一个sheet: {sheet_name if wb.sheetnames else 'N/A'})")
        except Exception as e:
            print(f"保存文件失败: {path} 错误: {e}", file=sys.stderr)

# GUI 部分（使用 PyQt5）
def launch_gui():
    try:
        from PyQt5 import QtWidgets
    except Exception as e:
        print("无法启动 GUI：缺少 PyQt5。", file=sys.stderr)
        return

    class MainWindow(QtWidgets.QMainWindow):
        def __init__(self):
            super().__init__()
            self.setWindowTitle("Excel 批量填写器 (Qt)")
            self.resize(500, 400)
            w = QtWidgets.QWidget()
            self.setCentralWidget(w)
            layout = QtWidgets.QVBoxLayout(w)

            # 目录选择
            dir_row = QtWidgets.QHBoxLayout()
            self.dir_edit = QtWidgets.QLineEdit()
            btn_dir = QtWidgets.QPushButton("选择目录")
            btn_dir.clicked.connect(self.select_dir)
            dir_row.addWidget(QtWidgets.QLabel("目录:"))
            dir_row.addWidget(self.dir_edit)
            dir_row.addWidget(btn_dir)
            layout.addLayout(dir_row)

            # 表头值编辑
            self.headers = {
                "审核结果": QtWidgets.QLineEdit("通过"),
                "审核人": QtWidgets.QLineEdit(getpass.getuser()),
                "审核日期": QtWidgets.QLineEdit(datetime.now().strftime("%Y/%m/%d"))
            }
            for label, edit in self.headers.items():
                row = QtWidgets.QHBoxLayout()
                row.addWidget(QtWidgets.QLabel(f"{label}:"))
                row.addWidget(edit)
                layout.addLayout(row)

            # 运行与状态
            btn_run = QtWidgets.QPushButton("运行")
            btn_run.clicked.connect(self.run)
            self.status = QtWidgets.QTextEdit()
            self.status.setReadOnly(True)
            self.status.setMaximumHeight(150)
            layout.addWidget(btn_run)
            layout.addWidget(self.status)

        def select_dir(self):
            d = QtWidgets.QFileDialog.getExistingDirectory(self, "选择目录")
            if d:
                self.dir_edit.setText(d)

        def run(self):
            dir_path = self.dir_edit.text().strip()
            if not dir_path:
                self.status.append("请先选择目录")
                return
            header_values = {k: v.text().strip() for k, v in self.headers.items()}
            self.status.append(f"开始处理目录: {dir_path}")
            process_directory(dir_path, header_values)
            self.status.append("处理完成")

    app = QtWidgets.QApplication(sys.argv)
    win = MainWindow()
    win.show()
    app.exec_()

if __name__ == '__main__':
    launch_gui()