# 在代码中添加版本信息（Nuitka会读取）
__version__ = "1.0.0"
__author__ = "Your Name"
__description__ = "Excel文件对比工具，用于比较两个Excel表格的差异"

# -*- coding: utf-8 -*-
from ast import Global
import ctypes
from sqlite3.dbapi2 import Time
import sys
import os
import traceback
import inspect
import copy
import json
import time
import shutil
import pythoncom
import win32com.client as win32
import Log_Manager

# 记录应用程序启动时间（用于性能分析或日志记录）
system_start_time = time.time()
import openpyxl, xlrd
import textwrap
from collections import Counter
import pandas as pd
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QTabWidget,
    QTableWidget, QTableWidgetItem, QComboBox, QLineEdit, QPushButton, QLabel,
    QFileDialog, QMessageBox, QProgressBar, QHeaderView, QSpinBox, QCompleter,
    QPlainTextEdit, QSplashScreen, QTableWidgetItem, QHeaderView, QAbstractItemView,
    QLayout, QAbstractScrollArea, QSizePolicy, QTextEdit
)
from PySide6.QtCore import Qt, QThread, Signal, QStringListModel, QSize, QObject

from PySide6.QtGui import QColor, QFont, QValidator, QPixmap, QPainter, QGuiApplication
from openpyxl.workbook import Workbook

from Person_ComparisonApp import Person_ComparisonApp
from Deviceid_license_verify import DeviceIDLicenseVerify
from FileHandler import FileHandler
from Excel_chart_manager import ExcelChartManager
from Log_Manager import BackgroundLogManager
from excel_sync_color import ExcelSyncColorMaker

FILE_ATTRIBUTE_HIDDEN = 0x02  # 隐藏属性（浅色显示关键）
FILE_ATTRIBUTE_SYSTEM = 0x04  # 系统属性（强化隐藏）

EnableSignatureVerify = True  # 是否启用签名验证（控制开关）

output_path = '.\\outputfile'
temp_path = FileHandler.get_system_temp_dir()
json_file_path = '.\\json\\config.json'
license_file_path = '.\\license\\license.key'
compare_info_file_path = '.\\result.log'
log_file_path = '.\\log\\processor.log'
error_info_path = '.\\error.log'
TEMP_DIR = '.\\inputfile\\temp\\'
Global_Logger = BackgroundLogManager(log_file_path=log_file_path)

class ExcelFileHandler:
    @staticmethod
    def open_file(file_path, read_only_flag = False):
        """打开Excel文件，支持.xls/.xlsx/.xlsm/.csv格式"""
        # 加载一个 Excel 文件
        try:
            ext = os.path.splitext(file_path)[1].lower()                # 获取文件扩展名
            file_name = os.path.basename(file_path).replace(ext, "")    # 获取文件名（不含路径和扩展名）
            # dirname = os.path.dirname(file_path)+"\\temp\\"
            temp_file_path = TEMP_DIR + file_name + "_temp" + ext
            print(f"正在打开文件: {file_path}，临时文件路径: {temp_file_path}")
            status, error = ExcelFileHandler.copy_temp_file(file_path, temp_file_path)
            if status == False:
                return None, error

            # 设置文件为「隐藏+系统属性」（浅色显示关键）使用ctypes调用Windows API修改文件属性
            # ctypes.windll.kernel32.SetFileAttributesW(
            #     temp_file_path,
            #     FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM
            # )
            if temp_file_path.lower().endswith('.xls'):
                # 处理 .xls 文件
                wb = openpyxl.Workbook()
                xls_wb = xlrd.open_workbook(temp_file_path, on_demand=read_only_flag)
                for sheet_name in xls_wb.sheet_names():
                    xls_sheet = xls_wb.sheet_by_name(sheet_name)
                    new_sheet = wb.create_sheet(sheet_name)
                    for row in range(xls_sheet.nrows):
                        for col in range(xls_sheet.ncols):
                            new_sheet.cell(row=row + 1, column=col + 1).value = xls_sheet.cell_value(row, col)
                del wb['Sheet']  # 删除默认创建的工作表
            elif temp_file_path.lower().endswith('.csv'):
                try:
                    # 尝试常见编码格式
                    encodings = ['utf-8', 'gbk', 'gb2312', 'utf-8-sig', 'gb18030']
                    for encoding in encodings:
                        try:
                            df = pd.read_csv(
                                temp_file_path,
                                encoding=encoding,
                                keep_default_na=False,  # 关键：不将空白格解析为NaN
                                na_values=[]  # 额外确保不将任何值识别为NaN（可选）
                            )
                            # 替换所有NaN值为空字符串
                            df = df.fillna("")
                            print(f"成功读取文件，使用编码: {encoding}")
                            break
                        except UnicodeDecodeError:
                            if encoding == encodings[-1]:
                                return None, "⚠️ 无法识别文件编码，请检查文件格式"
                            else:
                                continue
                
                except Exception as e:
                    return None, f"⚠️ 读取文件出错: {str(e)}"
                # 直接创建openpyxl工作簿并写入数据（无临时文件）
                wb = openpyxl.Workbook()
                ws = wb.active
                # 写入表头
                ws.append(df.columns.tolist())
                # 写入数据行
                for row in df.itertuples(index=False, name=None):
                    ws.append(row)
            elif temp_file_path.lower().endswith('.xlsx'):
                # 处理 .xlsx 文件
                wb = openpyxl.load_workbook(temp_file_path, read_only=read_only_flag, data_only=True)
            
            elif temp_file_path.lower().endswith('.xlsm'):
                # 处理 .xlsm 文件
                wb = openpyxl.load_workbook(temp_file_path, keep_vba=True, read_only=read_only_flag, data_only=True)
                
        except FileNotFoundError:
            error = f"⚠️ 文件 {temp_file_path} 不存在。"
            print(error)
            # ctypes.windll.user32.MessageBoxW(None, error, "错误信息", 0x00000010)
            return (None, error)
        except openpyxl.utils.exceptions.InvalidFileException:
            error = f"⚠️ 文件 {temp_file_path} 不是有效的 Excel 文件, 请重新输入"
            print(error)
            # ctypes.windll.user32.MessageBoxW(None, error, "错误信息", 0x00000010)
            return (None, error)
        except Exception as e:
            error = f"⚠️ 发生了未知错误：{e}"
            print(error)
            # ctypes.windll.user32.MessageBoxW(None, error, "错误信息", 0x00000010)
            return (None, error)
        # FileHandler.delete_file(temp_file_path)
        return (wb, None)

    @staticmethod
    def saving_file(wb, output_path):
        """保存Excel文件"""
        try:
            # 根据文件扩展名选择保存方式
            ext = os.path.splitext(output_path)[1].lower()
            if ext in ('.xlsx', '.xlsm', '.xls'):
                # 使用 openpyxl 保存
                wb.save(output_path)
            
            elif ext == '.csv':
                # 保存为 CSV（适合用 pandas 处理）
                import pandas as pd
                df = pd.DataFrame(wb.active.values)  # 从工作表提取数据
                df.to_csv(output_path, index=False, header=False)
            
            print(f"文件保存成功: {output_path}")
            return 1, None
        except Exception as e:
            print(e)
            if isinstance(e, PermissionError):
                error = f"没有权限保存文件到指定路径，请检查文件权限设置。"
            elif isinstance(e, OSError) and "磁盘空间不足" in str(e):
                error = f"磁盘空间不足，无法保存文件，请清理磁盘空间后再试。"
            elif isinstance(e, FileNotFoundError):
                error = f"保存文件时文件路径不存在：{str(e)}"
                try:
                    output_dir = os.path.dirname(output_path)
                    os.mkdir(output_dir)
                    error = f"文件夹 {output_dir} 创建成功。"
                    # 根据文件扩展名选择保存方式
                    ext = os.path.splitext(output_path)[1].lower()
                    
                    if ext in ('.xlsx', '.xlsm', '.xls'):
                        # 使用 openpyxl 保存
                        wb.save(output_path)
                    
                    elif ext == '.csv':
                        # 保存为 CSV（适合用 pandas 处理）
                        import pandas as pd
                        df = pd.DataFrame(wb.active.values)  # 从工作表提取数据
                        df.to_csv(output_path, index=False, header=False)
                    
                    print(f"文件保存成功: {output_path}")
                    return 1, None
                except FileExistsError:
                    error = f"文件夹 {output_path} 已经存在。"
                except PermissionError:
                    error = f"没有权限创建文件夹 {output_path}。"
            else:
                error = f"保存文件时出现未知错误：{str(e)}"

            print(error)
            return 0, error
        
    @staticmethod
    def copy_temp_file(source_path: str, target_path: str):
        """
        直接复制磁盘上的临时文件（兼容Excel/XLSM，避免文件占用）
        :param source_path: 源临时文件路径（如临时XLSM）
        :param target_path: 目标复制路径
        :return: True=成功，False=失败
        """
        try:
            # 1. 检查源文件是否存在
            if not os.path.exists(source_path):
                error = f"❌ 源临时文件不存在：{source_path}"
                print(error)
                return False, error
            
            # 2. 确保目标目录存在
            target_dir = os.path.dirname(target_path)
            if target_dir and not os.path.exists(target_dir):
                os.makedirs(target_dir)
            
            # 3. 关键：用copy2复制（保留文件元数据，比copy更安全）
            #    若文件被占用，先尝试关闭Excel相关句柄（可选）
            index = 0
            for index in range(0, 20):
                try:
                    shutil.copy2(source_path, target_path)
                    print(f"✅ 临时文件复制成功：\n  源：{source_path}\n  目标：{target_path}")
                    return True, None
                
                except PermissionError:
                    # 若文件被占用，等待1秒重试（针对Excel临时文件）
                    import time
                    time.sleep(0.1)
                    path_without_ext, ext = os.path.splitext(target_path)
                    ext = ext.lower()
                    target_path = f"{path_without_ext}_{index}{ext}"
                    print(f"❌ 复制临时文件失败(第{index+1}次尝试）")

            error = f"❌ 多次尝试后仍无法复制临时文件，可能文件被占用：{source_path}"
            print(error)
            return False, error
        
        except Exception as e:
            error = f"❌ 复制临时文件失败：{e}"
            print(error)
            return False, error
     
    @staticmethod
    def safe_close_wb(wb: Workbook, file_path: str = ""):
        """
        安全关闭单个Workbook实例（兼容只读/非只读模式）
        """
        try:
            # 1. 关闭Workbook（核心）
            if hasattr(wb, 'close'):
                wb.close()
                print(f"✅ 关闭Workbook：{file_path}（模式：{'只读' if wb.read_only else '非只读'}）")
            
            # 2. 只读模式额外处理：关闭底层文件流（openpyxl 3.x 只读模式特有）
            if getattr(wb, 'read_only', False):
                if hasattr(wb, '_archive') and not wb._archive.closed:
                    wb._archive.close()
                    print(f"🔒 关闭只读模式文件流：{file_path}")
            
            # 3. 解除变量引用（加速垃圾回收）
            del wb
        
        except Exception as e:
            print(f"⚠️ 关闭Workbook失败：{file_path}，错误：{e}")
            

class FileSelectorWidget(QWidget):
    """文件选择组件，包含标签、路径输入框和浏览按钮"""
    def __init__(self, label_text, path_edit_height, parent=None):
        super().__init__(parent)
        self.path_edit_height = path_edit_height
        self.name = label_text
        self.layout = QHBoxLayout(self)
        self.label = QLabel(label_text)
        # self.label.setMinimumHeight(30)
        self.path_edit = QLineEdit()
        self.path_edit.setReadOnly(True)
        self.path_edit.setMinimumWidth(180)
        self.path_edit.setMinimumHeight(self.path_edit_height+3)
        self.path_edit.setMaximumHeight(self.path_edit_height+3)
        self.browse_btn = QPushButton("浏览...")
        self.label.setStyleSheet("""
            QLabel {
                font-family: "SF Pro Display", "Helvetica Neue", Arial, sans-serif;
                font-size: 14px;
                font-weight: 800;
                color: #333333;
                border-color: #00E5EA;   
            }
        """)
        self.label.setAlignment(Qt.AlignCenter)
        self.path_edit.setStyleSheet("""
            QLineEdit {
                background-color: #F5F5F7;
                border: 1px solid #E5E5EA;
                border-radius: 10px;
                padding: 2px 4px;
                font-family: "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
                font-size: 10px;
                color: #333333;
                selection-background-color: #007AFF;
                selection-color: white;
            }
            QLineEdit:focus {
                border: 1px solid #007AFF;
                background-color: white;
                box-shadow: 0 0 0 3px rgba(0, 122, 255, 0.2);
            }
            QLineEdit:disabled {
                background-color: #F2F2F7;
                color: #A2A2A7;
                border-color: #E5E5EA;
            }
        """)
        self.browse_btn.setMinimumHeight(self.path_edit_height)
        self.browse_btn.setStyleSheet("""
            QPushButton {
                background-color: #4B5563; /* 深灰背景，沉稳突出 */
                color: #FFFFFF; /* 白色文字，对比强烈 */
                border: 1px solid #6B7280; /* 深灰边框，统一色调 */
                border-radius: 8px;
                font-family: "Inter", "SF Pro Text", sans-serif;
                font-size: 13px;
                font-weight: 600;
                padding: 1px 1px;
                min-width: 80px;
                transition: all 0.2s ease;
            }
            QPushButton:hover {
                background-color: #6B7280; /* hover时深灰变浅，有呼吸感 */
                border-color: #9CA3AF;
                color: #FFFFFF;
            }
            QPushButton:pressed {
                background-color: #374151; /* 按下时深灰更暗，确认交互 */
                border-color: #4B5563;
                transform: translateY(1px);
            }
            QPushButton:disabled {
                background-color: #F5F5F5; 
                color: #BDBDBD;
                border-color: #E0E0E0;
            }
        """)
        
        self.layout.addWidget(self.label)
        self.layout.addWidget(self.path_edit, 1)
        self.layout.addWidget(self.browse_btn)
        self.layout.setAlignment(Qt.AlignCenter)
        
    def get_file_path(self):
        return self.path_edit.text()
    
    def set_file_path(self, path):
        self.path_edit.setText(path)

    def getName(self):
        """返回文件选择器的名称"""
        return self.name

class UpperCaseValidator(QValidator):
    """大写字母验证器"""
    def validate(self, input_text, pos):
        if input_text == "":
            return (QValidator.State.Acceptable, input_text, pos)
        if all(c.isalpha() and c.isupper() for c in input_text):
            return (QValidator.State.Acceptable, input_text, pos)
        return (QValidator.State.Invalid, input_text, pos)

class config_data_Container():
    """配置数据容器，存储单个对比任务的配置信息"""
    def __init__(self, sheet1_name="", sheet2_name="", mapping="N", title_row=1, col=["", "", ""]):
        self.sheet1_name = sheet1_name
        self.sheet2_name = sheet2_name
        self.mapping = mapping
        self.col = col
        self.title_row = title_row
    def __repr__(self):
        return f"Container(s1={self.sheet1_name}, s2={self.sheet2_name}, mapping={self.mapping}, cols={self.col}, title_row={self.title_row})"

class restored_config_data_Container():
    """配置数据恢复容器，用于保存和加载配置数据到JSON文件"""
    def __init__(self, table_row_number):
        self.row_number = table_row_number  # 表格行数
        self.col_number = 7                 # 表格列数
        if isinstance(self.row_number, int) and self.row_number > 0:
            self.file1_path = ""
            self.file2_path = ""
            self.config_data = [config_data_Container() for _ in range(self.row_number)]

    def update_row_number(self, row_number):
        self.row_number = row_number
        self.config_data = None
        self.config_data = [config_data_Container() for _ in range(self.row_number)]

    def save_to_file(self, filename):
        """将配置数据保存到JSON文件"""
        if not os.path.exists(os.path.dirname(filename)):   #os.path.dirname(filename)获取文件的路径，并检查路径是否存在，
            os.makedirs(os.path.dirname(filename))  #路径不存在，创建路径
        with open(filename, 'w') as f:
            # 使用 json.dump 方法将字典数据写入文件
            json.dump(self.__dict__, f)

    def load_from_file(self, filename):
        """从JSON文件加载配置数据"""
        if os.path.exists(filename) and os.path.getsize(filename) > 0:
            try:
                # 以读取模式打开文件
                with open(filename, 'r') as f:
                    # 使用 json.load 方法从文件中读取数据并转换为字典
                    data = json.load(f)
                    # 检查data长度是否符合要求
                    if data['row_number']  > 15:
                        print(f"jason文件中row_number={data['row_number']}，大于{15}，跳过读取jason文件操作。")
                        return 0
                    
                    self.row_number = data['row_number']

                    if len(data['config_data'])  != self.row_number:
                        print(f"jason文件中sheet_name_edit长度不等于{self.row_number}，跳过读取jason文件操作。")
                        return 0
                    else:
                        print(f"data = {data}")
                        for index in range(0, self.row_number):
                            if len(data['config_data'][index]) != self.col_number:
                                print(f"jason文件中config_data的第{index+1}行中的col的长度不等于{self.col_number-4}，跳过读取jason文件操作。")
                                return 0
                    # 从字典中获取相应的数据并更新存储类的属性
                    self.update_row_number(self.row_number)
                    self.__dict__.update(data)
                    print(f"update(data) = {self.__dict__}")
                    return 1
            except (FileNotFoundError, json.JSONDecodeError) as e:
                # 如果文件不存在，忽略错误，保持默认值
                print("文件不存在或JSONDecode错误，跳过读取操作。")
                return 0
        print("文件为空或不存在，跳过读取操作。")
        return 0
    
    def __repr__(self):
        return f"Container(row_number={self.row_number}, col_number={self.col_number}, file1_path={self.file1_path}, file2_path={self.file2_path}, config_data={self.config_data})"

class chart_Container():
    def __init__(self, labels_min_col=0, data_min_col=0, min_row=0, max_row=0):
        self.labels_min_col = labels_min_col
        self.data_min_col = data_min_col
        self.min_row = min_row
        self.max_row = max_row
        
class Chart_Data_Container():
    """图表数据容器，存储单个对比任务的图表数据"""
    def __init__(self, sheet, chart_name="", chart_type="", colors=None):
        self.sheet = sheet
        self.chart_name = chart_name
        self.chart_type = chart_type
        self.data_range = None
        self.colors = colors
    
    def create_chart_data_range(self, labels_min_col, data_min_col, min_row, max_row):
        self.data_range = chart_Container(labels_min_col, data_min_col, min_row, max_row)
        
    def __repr__(self):
        return f"Container(sheet_name={self.sheet.title}, chart_name={self.chart_name}, chart_type={self.chart_type}, chart_data={self.data_range})"

# 正确的信号容器类（必须继承QObject，信号定义为类属性）
class Signal_Container(QObject):
    # 信号定义在类级别，不需要self
    progress_updated = Signal(int)                 # 进度更新信号（参数：进度值）
    result_text_edit = Signal(str)                 # 结果准备好信号（参数：结果文本）
    progress_current_task = Signal(str)            # 当前任务进度信号（参数：任务描述）
    comparison_finished = Signal(str)              # 对比完成信号（参数：完成信息）
    error_occurred = Signal(str, str, object)      # 错误发生信号（参数：错误类型、描述、附加对象）

    def __init__(self):
        super().__init__()  # 初始化父类QObject，确保信号机制生效
        
    def disconnect_signals(self):
        self.progress_updated.disconnect()
        self.result_text_edit.disconnect()
        self.progress_current_task.disconnect()
        self.comparison_finished.disconnect()
        self.error_occurred.disconnect()
        

class DataProcessor(QThread):
    global Global_Logger
    """数据处理线程，负责Excel文件对比和数据处理"""
    return_value = None      # 错误发生弹窗后的返回值
    is_running = True                           # 线程运行状态

    def __init__(self, file1_path, file2_path, config_data, signal_list, parent=None):
        super().__init__(parent)
        self.file1_path = file1_path            # 文件1路径
        self.file2_path = file2_path            # 文件2路径
        self.config_data = config_data          # 配置数据
        self.canceled = False                   # 取消标志
        self.index_col_position = [2, 4]         # 索引列位置范围
        self.logger = Global_Logger
        self.signal_list = signal_list
        self.CompareApp = Person_ComparisonApp(self.signal_list, self.logger)
        self.colors = [self.CompareApp.Agreed_color, self.CompareApp.Not_Agreed_color, self.CompareApp.No_match_color, self.CompareApp.Delete_color]

        self.Thread_start_time = time.time()
        

    def run(self):
        """线程主函数，执行Excel对比流程"""
        current_progress_percent = 0    #当前进度条数值
        wb1 = None
        wb2 = None
        
        # 实例化工具
        excel_synccolor_maker = ExcelSyncColorMaker()
        restored_config_data = restored_config_data_Container(len(self.config_data))
    
        restored_config_data.file1_path = self.file1_path
        restored_config_data.file2_path = self.file2_path
        restored_config_data.config_data = self.config_data
        self.signal_list.progress_current_task.emit("/*************************************************开始任务********************************************************/")
        self.logger.info("/*************************************************开始任务********************************************************/")
        timestamp = time.time()
        local_time = time.localtime(timestamp)
        formatted_time = time.strftime("%Y-%m-%d %H:%M:%S", local_time)
        self.signal_list.progress_current_task.emit(f"开始时间：{formatted_time}\nopenning File")
        self.logger.info(f"开始时间：{formatted_time}\nopenning File")

        try:
            FileHandler.clear_text_file(log_file_path)
            restored_config_data.save_to_file(json_file_path)
            self.signal_list.progress_updated.emit(0)
            self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno}，DataProcessor")

            wb1, error_msg = ExcelFileHandler.open_file(self.file1_path)   # 打开文件1
            if not wb1:
                raise ValueError(f"打开文件1失败: {error_msg}")
            if not self.is_running:
                raise ValueError("用户终止对比进程")
            wb2, error_msg = ExcelFileHandler.open_file(self.file2_path)   # 打开文件2
            if not wb2:
                raise ValueError(f"打开文件2失败: {error_msg}")
            if not self.is_running:
                raise ValueError("用户终止对比进程")
            
            self.wb1_chart_manager = ExcelChartManager(self.logger, wb1)
            self.wb2_chart_manager = ExcelChartManager(self.logger, wb2)
            self.wb1_chart_manager.set_sheet("Summary Report")
            self.wb2_chart_manager.set_sheet("Summary Report")
            
            # 处理文件路径和输出路径
            file1_name, file1_ext = os.path.splitext(os.path.basename(self.file1_path))
            file2_name, file2_ext = os.path.splitext(os.path.basename(self.file2_path))
            if file1_ext.lower() == '.csv':
                # CSV文件默认转为XLSX格式
                file1_ext = '.xlsx'
            if file2_ext.lower() == '.csv':
                # CSV文件默认转为XLSX格式
                file2_ext = '.xlsx'
            # output_path1 = os.path.join(output_path, f"{file1_name}-compare{file1_ext}")
            # output_path2 = os.path.join(output_path, f"{file2_name}-compare{file2_ext}")
            temp_output_path1 = os.path.join(temp_path, f"{file1_name}-compare{file1_ext}")
            temp_output_path2 = os.path.join(temp_path, f"{file2_name}-compare{file2_ext}")
            xlsm_output_path1 = os.path.join(output_path, f"{file1_name}-compare.xlsm")
            xlsm_output_path2 = os.path.join(output_path, f"{file2_name}-compare.xlsm")

            # 处理配置数据
            results = []
            results_data = []
            self.signal_list.progress_current_task.emit("开始获取配置表·····")
            self.logger.info("开始获取配置表·····")
            for row in self.config_data:
                if not self.is_running:
                    raise ValueError("用户终止对比进程")
                current_progress_percent += 2
                self.signal_list.progress_updated.emit(current_progress_percent)
                if not row[0] or not row[1]:  # 跳过空行
                    continue

                # 解析配置行
                sheet1_name = row[0]
                sheet2_name = row[1]
                mapping = row[5] == 'Y'
                
                # 获取指定sheet
                wb1_sheet = wb1[sheet1_name]
                wb2_sheet = wb2[sheet2_name]
                
                if wb1_sheet is None:
                    raise ValueError(f"文件1中找不到Sheet: {sheet1_name}")
                if wb2_sheet is None:
                    raise ValueError(f"文件2中找不到Sheet: {sheet2_name}")
                
                data = config_data_Container(sheet1_name, sheet2_name, mapping, row[6], [])
                
                # 处理数据
                if mapping:  # Mapping title模式
                    for index in range(self.index_col_position[0], self.index_col_position[1]+1):
                        if not row[index]:
                            continue
                        else: 
                            row_index = self.CompareApp.process_title_text(row[index])
                            data.col.append(row_index)
                    
                    # 这里添加实际的数据处理逻辑
                    result = f"处理映射: {sheet1_name} -> {sheet2_name}, 列: {data.col}"
                    results.append(result)
                else:  # No mapping模式
                    for index in range(self.index_col_position[0], self.index_col_position[1]+1):
                        if not row[index]:
                            continue
                        else:
                            # 根据索引列的列标号，转换为数字，例如：C转换后为3
                            index_value = self.get_index_by_ColHeader(row[index])
                            if index_value > wb1_sheet.max_column and index_value > wb2_sheet.max_column:
                                raise ValueError(f"第{row}行的第{index+1}列输入值超出最大值{min(wb1_sheet.max_column, wb2_sheet.max_column)}: {sheet1_name}")
                            else:
                                data.col.append(index_value)
                    
                    # 这里添加实际的数据处理逻辑
                    result = f"处理索引: {sheet1_name}  ->  {sheet2_name}, 索引: {data.col}"
                    results.append(result)
                results_data.append(data)
                
            self.signal_list.progress_current_task.emit("完成获取配置表，开始对比")
                
            self.logger.info("完成获取配置表，开始对比")
            

            # 计算每完成一列的进度步进
            self.signal_list.progress_current_task.emit(f"results_data数据整理完成：【 {results_data}】")
            self.logger.info(f"results_data数据整理完成：【 {results_data}】")
            delta_progress = float((90 - current_progress_percent)/len(results_data)/2)
            
            compare_result_info = ""
            self.chart_data_container_list = []
            # 定义图表数据范围的起始行号
            report_data_current_row = 4
            report_data_gap_row = 10
            # 定义图表左右数据范围的间隔列数
            report_data_gap_cols = 14
            
            #添加chart_sheet的主标题
            title_text1 = f"文件 (新)：{file1_name}\n对比\n文件 (旧)：{file2_name}"
            title_text2 = f"文件 (新)：{file2_name}\n对比\n文件 (旧)：{file1_name}"
            # wb1 主标题位置
            if not self.wb1_chart_manager.set_sheet_main_title(row=1, col=1, height=1, width=report_data_gap_cols-2, content=title_text1):
                raise ValueError("用户终止对比进程")
            # wb2 主标题位置调换
            if not self.wb2_chart_manager.set_sheet_main_title(row=1, col=1, height=1, width=report_data_gap_cols-2, content=title_text2):
                raise ValueError("用户终止对比进程")

            compare_type = 0
            for row_data in results_data:
                if not self.is_running:
                    raise ValueError("用户终止对比进程")
                wb1_sheet = wb1[row_data.sheet1_name]
                self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno} 开始删除wb1_sheet=【{row_data.sheet1_name}】的底部空白行")
                self.signal_list.progress_current_task.emit(f"开始删除wb1_sheet=【{row_data.sheet1_name}】的底部空白行")
                status, error_msg = self.CompareApp.delete_bottom_blank_rows(wb1_sheet)
                if not status:
                    raise ValueError("用户终止对比进程")
                wb2_sheet = wb2[row_data.sheet2_name]
                self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno} 开始删除wb2_sheet=【{row_data.sheet2_name}】的底部空白行")
                self.signal_list.progress_current_task.emit(f"开始删除wb2_sheet=【{row_data.sheet2_name}】的底部空白行")
                status, error_msg = self.CompareApp.delete_bottom_blank_rows(wb2_sheet)
                if not status:
                    raise ValueError("用户终止对比进程")
                # 更新当前进度
                wb1_sheet_copy = wb1.copy_worksheet(wb1_sheet)
                #添加chart数据列表
                self.chart_data_container_list.append(Chart_Data_Container(self.wb1_chart_manager.current_sheet, f"sheet 【{row_data.sheet1_name}】\n相比\nsheet 【{row_data.sheet2_name}】", "Pie", self.colors))
                self.chart_data_container_list.append(Chart_Data_Container(self.wb1_chart_manager.current_sheet, f"sheet 【{row_data.sheet2_name}】\n相比\nsheet 【{row_data.sheet1_name}】", "Pie", self.colors))
                if not row_data.mapping and len(row_data.col) == 0:
                    # 直接对比 mapping=0, 未填写index列数
                    
                    # 将对比结果数据的所在位置添加到数据源列表中，用于定位图表的数据源所在的区域
                    self.chart_data_container_list[-2].create_chart_data_range(1, 2, report_data_current_row, report_data_current_row+1)  # 对比结果数据的所在位置
                    self.chart_data_container_list[-1].create_chart_data_range(report_data_gap_cols+1, report_data_gap_cols+2, report_data_current_row, report_data_current_row+1)
                    report_data_current_row += report_data_gap_row
                    
                    self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno} compare_excel_sheet")

                    status1, _ = self.CompareApp.compare_excel_sheet(wb1_sheet, wb2_sheet, current_progress_percent, current_progress_percent+delta_progress)
                    if not status1:
                        raise ValueError(f"用户终止对比进程")
                    current_progress_percent += delta_progress
                    compare_result_info += f"Sheet Name: {row_data.sheet1_name} -> {row_data.sheet2_name}\n===============文件1相比文件2==============={self.CompareApp.result_info}"
                    
                    status2, _ = self.CompareApp.compare_excel_sheet(wb2_sheet, wb1_sheet_copy, current_progress_percent, current_progress_percent+delta_progress)
                    if not status2:
                        raise ValueError(f"用户终止对比进程")
                    current_progress_percent += delta_progress
                    compare_result_info += f"===============文件2相比文件1==============={self.CompareApp.result_info}\n\n"
                    compare_type = 0
                elif not row_data.mapping and len(row_data.col) != 0:
                    # 根据索引值对比， mapping=0, 填写index列数
                    
                    # 将对比结果数据的所在位置添加到数据源列表中，用于定位图表的数据源所在的区域
                    self.chart_data_container_list[-2].create_chart_data_range(1, 2, report_data_current_row, report_data_current_row+3)
                    self.chart_data_container_list[-1].create_chart_data_range(report_data_gap_cols+1, report_data_gap_cols+2, report_data_current_row, report_data_current_row+3)
                    report_data_current_row += report_data_gap_row+2
                    self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno} compare_excel_sheet_by_index, row_data.col = {row_data.col}")
                    status1, add_sheet1 = self.CompareApp.compare_excel_sheet_by_index(wb1_sheet, wb2_sheet, row_data.col, file1_name, current_progress_percent, current_progress_percent+delta_progress)
                    if not status1:
                        raise ValueError(f"用户终止对比进程")
                    result_info1 = self.CompareApp.result_info
                    current_progress_percent += delta_progress
                    status2, add_sheet2 = self.CompareApp.compare_excel_sheet_by_index(wb2_sheet, wb1_sheet_copy, row_data.col, file2_name, current_progress_percent, current_progress_percent+delta_progress)
                    
                    if not status2:
                        raise ValueError(f"用户终止对比进程")
                    result_info2 = self.CompareApp.result_info
                    delete_row_number1 = 0
                    delete_row_number2 = 0

                    if add_sheet2:
                        if not self.CompareApp.merge_sheet_to_another(add_sheet2, wb1_sheet):
                            raise ValueError(f"用户终止对比进程")
                        delete_row_number1 = add_sheet2.max_row

                    if add_sheet1:
                        if not self.CompareApp.merge_sheet_to_another(add_sheet1, wb2_sheet):
                            raise ValueError(f"用户终止对比进程")
                        delete_row_number2 = add_sheet1.max_row

                    current_progress_percent += delta_progress
                    compare_result_info += f"Sheet Name: {row_data.sheet1_name} -> {row_data.sheet2_name}\n===============文件1相比文件2==============={result_info1}删除行数:{delete_row_number1}\n"
                    compare_result_info += f"===============文件2相比文件1==============={result_info2}删除行数:{delete_row_number2}\n\n"
                    compare_type = 2
                    
                else:
                    # 按索引和表头映射对比, mapping=1, 填写index列数
                    
                    # 将对比结果数据的所在位置添加到数据源列表中，用于定位图表的数据源所在的区域
                    self.chart_data_container_list[-2].create_chart_data_range(1, 2, report_data_current_row, report_data_current_row+3)
                    self.chart_data_container_list[-1].create_chart_data_range(report_data_gap_cols+1, report_data_gap_cols+2, report_data_current_row, report_data_current_row+3)
                    report_data_current_row += report_data_gap_row+2
                    self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno} compare_excel_sheet_by_index_mapping_title, row_data.col = {row_data.col}, row_data.title_row = {row_data.title_row}")
                    status1, add_sheet1, sheet1_title_mapping = self.CompareApp.compare_excel_sheet_by_index_mapping_title(wb1_sheet, wb2_sheet, row_data.col, row_data.title_row, file1_name, current_progress_percent, current_progress_percent+delta_progress)
                    if not status1:
                        raise ValueError(f"用户终止对比进程")
                    

                    result_info1 = self.CompareApp.result_info

                    self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno} compare_excel_sheet")
                    
                    current_progress_percent += delta_progress
                    status2, add_sheet2, sheet2_title_mapping = self.CompareApp.compare_excel_sheet_by_index_mapping_title(wb2_sheet, wb1_sheet_copy, row_data.col, row_data.title_row, file2_name, current_progress_percent, current_progress_percent+delta_progress)
                    if not status2:
                        raise ValueError(f"用户终止对比进程")

                    
                    result_info2 = self.CompareApp.result_info
                    delete_row_number1 = 0
                    delete_row_number2 = 0

                    if add_sheet2:
                        if not self.CompareApp.merge_sheet_to_another(add_sheet2, wb1_sheet ,sheet1_title_mapping):
                            raise ValueError(f"用户终止对比进程")

                        delete_row_number1 = add_sheet2.max_row

                    if add_sheet1:
                        if not self.CompareApp.merge_sheet_to_another(add_sheet1, wb2_sheet, sheet2_title_mapping):
                            raise ValueError(f"用户终止对比进程")

                        delete_row_number2 = add_sheet1.max_row

                    #更新整体对比进度
                    current_progress_percent += delta_progress
                    compare_result_info += f"Sheet Name: {row_data.sheet1_name} -> {row_data.sheet2_name}\n===============文件1相比文件2==============={result_info1}删除行数:{delete_row_number1}\n"
                    compare_result_info += f"===============文件2相比文件1==============={result_info2}删除行数:{delete_row_number2}\n\n"
                    compare_type = 3
                self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno} compare_excel_sheet_by_index_mapping_title, status1 ,  status2 = {status2}, compare_type = {compare_type}")

                # 获取对比结果中的数据（差异行数，变更行数，新增行数，删除行数），用于生成图表
                date1 = ExcelChartManager.get_report_by_first_column(status1, compare_type)
                date2 = ExcelChartManager.get_report_by_first_column(status2, compare_type)
                # wb1
                self.wb1_chart_manager.set_sheet_main_title(self.chart_data_container_list[-2].data_range.min_row-1, self.chart_data_container_list[-2].data_range.labels_min_col, 1, report_data_gap_cols-2-3, self.chart_data_container_list[-2].chart_name, title_type="sub")
        
                # 将数据（差异行数，变更行数，新增行数，删除行数）添加到结果报告sheet中
                self.wb1_chart_manager.add_cell_value(self.chart_data_container_list[-2].data_range.min_row, self.chart_data_container_list[-2].data_range.labels_min_col, date1, "thin")
        
                # wb2 chart_name位置调换
                self.wb2_chart_manager.set_sheet_main_title(self.chart_data_container_list[-2].data_range.min_row-1, self.chart_data_container_list[-2].data_range.labels_min_col, 1, report_data_gap_cols-2, self.chart_data_container_list[-1].chart_name, title_type="sub")

                # 将数据（差异行数，变更行数，新增行数，删除行数）添加到结果报告sheet中，数据位置调换
                self.wb2_chart_manager.add_cell_value(self.chart_data_container_list[-2].data_range.min_row, self.chart_data_container_list[-2].data_range.labels_min_col, date2, "thin")
                
                # 删除工作表
                report_data_current_row += report_data_gap_cols
                wb1.remove(wb1_sheet_copy)
            
            #结束所有sheet的对比，开始创建图表
            self.signal_list.progress_current_task.emit("开始创建图表")
            self.logger.info("开始创建图表")
            # 创建所有图表
            for index, chart_data in enumerate(self.chart_data_container_list):
                if not self.is_running:
                    raise ValueError("用户终止对比进程")
                if index%2 == 0:
                    # 创建图表数据引用
                    wb1_labels_range, wb1_data_range = ExcelChartManager.create_reference_data(
                        self.wb1_chart_manager.current_sheet, 
                        chart_data.data_range.labels_min_col,
                        chart_data.data_range.data_min_col,
                        chart_data.data_range.min_row, 
                        chart_data.data_range.max_row
                    )
                    self.create_chart(self.wb1_chart_manager.current_sheet, chart_data.chart_name, wb1_labels_range, wb1_data_range, chart_data.data_range.max_row+2, chart_data.data_range.labels_min_col, chart_data.colors)
                    
                    wb2_labels_range, wb2_data_range = ExcelChartManager.create_reference_data(
                        self.wb2_chart_manager.current_sheet, 
                        chart_data.data_range.labels_min_col,
                        chart_data.data_range.data_min_col,
                        chart_data.data_range.min_row, 
                        chart_data.data_range.max_row
                    )
                    self.create_chart(self.wb2_chart_manager.current_sheet, chart_data.chart_name, wb2_labels_range, wb2_data_range, chart_data.data_range.max_row+2, chart_data.data_range.labels_min_col, chart_data.colors)

            
                    
            self.signal_list.progress_current_task.emit("完成创建图表")                    
            self.logger.info("完成创建图表")
            
            compare_compeleted_time = time.time()
            self.signal_list.progress_updated.emit(90)
            self.signal_list.progress_current_task.emit("完成所有sheet对比任务，开始保存File")
            self.logger.info("完成所有sheet对比任务，开始保存File")
            # 保存对比结果
            flag = True
            # 核心调用：仅传文件路径、工作表名、输出xlsm路径
            sheet1_name_list = []
            sheet2_name_list = []
            for row_data in results_data:
                sheet1_name_list.append(row_data.sheet1_name)
                sheet2_name_list.append(row_data.sheet2_name)
            
            
            pythoncom.CoInitialize()
            # 兼容模式：新建excel app实例，用于创建xlsm并注入VBA
            Public_excel = win32.DispatchEx("Excel.Application")
            Public_excel.DisplayAlerts = False
            Public_excel.Visible = False
            Public_excel.ScreenUpdating = False
            Public_excel.EnableEvents = False
            # Public_excel.Calculation = -4135
            Public_excel.AskToUpdateLinks = False
            print(f"开启excel实例耗时：{time.time() - compare_compeleted_time}s")
            time1 = time.time()
            while(flag):
                status, error = ExcelFileHandler.saving_file(wb1, temp_output_path1)
                
                if status:
                    self.signal_list.progress_current_task.emit("File1保存成功")
                    self.logger.info("File1保存成功")
                    self.signal_list.progress_current_task.emit(f"File1:temp_output_path1 = {temp_output_path1}")
                    self.logger.info(f"File1:temp_output_path1 = {temp_output_path1}")
                    # 插入VBA宏代码及同步按钮
                    while(flag):
                        self.signal_list.progress_current_task.emit("创建File1.xlsm文件，并添加宏代码...")
                        # 创建File1.xlsm文件，并添加宏代码
                        result, err = excel_synccolor_maker.add_macro_to_excel(
                            file_path = temp_output_path1,
                            sheet_name_list = sheet1_name_list,
                            save_xlsm_path = xlsm_output_path1,
                            excel_app = Public_excel
                        )
                        if result:
                            self.logger.info("创建File1.xlsm文件完成")
                            self.signal_list.progress_current_task.emit("创建File1.xlsm文件完成")
                            break
                        else:
                            # 保存失败，询问是否重试
                            self.signal_list.progress_current_task.emit(f"{err}")
                            self.signal_list.error_occurred.emit("QUESTION", err.split("\n堆栈：")[0], self)
                            self.exec()
                            if not self.return_value:
                                raise ValueError(f"创建File1.xlsm文件失败：{str(err.split("\n堆栈：")[0])}")
                    break
                else:
                    # 保存失败，询问是否重试
                    self.signal_list.progress_current_task.emit(f"{error}")
                    self.signal_list.error_occurred.emit("QUESTION", error, self)
                    self.exec()
                    if not self.return_value:
                        raise ValueError(f"文件保存失败：{str(error)}")
                    
            self.signal_list.progress_updated.emit(95)

            while(flag):
                status, error  = ExcelFileHandler.saving_file(wb2, temp_output_path2)
                if status:
                    self.signal_list.progress_current_task.emit("File2保存成功")
                    self.logger.info("File2保存成功")
                    self.signal_list.progress_current_task.emit(f"File2:temp_output_path2 = {temp_output_path2}")
                    self.logger.info(f"File2:temp_output_path2 = {temp_output_path2}")
                    # 插入VBA宏代码及同步按钮
                    while(flag):
                        self.signal_list.progress_current_task.emit("创建File2.xlsm文件，并添加宏代码...")
                        # 创建File2.xlsm文件，并添加宏代码
                        result, err = excel_synccolor_maker.add_macro_to_excel(
                            file_path = temp_output_path2,
                            sheet_name_list = sheet2_name_list,
                            save_xlsm_path = xlsm_output_path2,
                            excel_app = Public_excel
                        )
                        if result:
                            self.logger.info("创建File2.xlsm文件完成")
                            self.signal_list.progress_current_task.emit("创建File2.xlsm文件完成")
                            break
                        else:
                            # 保存失败，询问是否重试
                            self.signal_list.progress_current_task.emit(f"{err}")
                            self.signal_list.error_occurred.emit("QUESTION", err.split("\n堆栈：")[0], self)
                            self.exec()
                            if not self.return_value:
                                raise ValueError(f"创建File2.xlsm文件失败：{str(err.split("\n堆栈：")[0])}")
                    break
                else:
                    # 保存失败，询问是否重试
                    self.signal_list.error_occurred.emit("QUESTION", error, self)
                    self.exec()
                    if not self.return_value:
                        raise ValueError(f"文件保存失败：{str(error)}")
                    
            

            
            time2 = time.time()
            print(f"注入宏耗时：{time2 - time1}s")
                    
            saving_compeleted_time = time.time()
            self.signal_list.progress_current_task.emit(textwrap.dedent(f"""
            ======================================
            完成所有sheet对比任务耗时：{compare_compeleted_time - self.Thread_start_time}s
            保存所有文档耗时：{saving_compeleted_time - compare_compeleted_time}s
            本次任务总耗时：{time.time()-self.Thread_start_time}s
            ======================================
            """))
            self.logger.info(textwrap.dedent(f"""
            ======================================
            完成所有sheet对比任务耗时：{compare_compeleted_time - self.Thread_start_time}s
            保存所有文档耗时：{saving_compeleted_time - compare_compeleted_time}s
            本次任务总耗时：{time.time()-self.Thread_start_time}s
            ======================================
            """))

            # 生成结果报告
            report = "数据处理完成!\n"
            report += f"文件1: {os.path.basename(self.file1_path)}\n"
            report += f"文件2: {os.path.basename(self.file2_path)}\n"
            report += "处理结果:\n"
            report += "\n".join(results)
            report += "\n\n"+ compare_result_info
            
            self.signal_list.result_text_edit.emit(report)
            FileHandler.delete_file(compare_info_file_path)
            FileHandler.create_text_file(compare_info_file_path)
            if not FileHandler.append_text_content(compare_info_file_path, report):
                self.signal_list.progress_current_task.emit(f"{compare_info_file_path}文件追加错误")
                self.logger.info(f"{compare_info_file_path}文件追加错误")

            self.signal_list.progress_updated.emit(100)
            timestamp = time.time()
            local_time = time.localtime(timestamp)
            formatted_time = time.strftime("%Y-%m-%d %H:%M:%S", local_time)
            self.signal_list.progress_current_task.emit(f"结束时间：{formatted_time}")
            self.logger.info(f"结束时间：{formatted_time}")
            self.signal_list.progress_current_task.emit("/*************************************************结束任务*******************************************************/")
            self.logger.info("/*************************************************结束任务*******************************************************/")
            # ctypes.windll.user32.MessageBoxW(None, f"对比完成，输出文件在“{output_path}”文件夹中", "成功信息", 0x00000040)
            success = f"对比完成，输出文件在“{output_path}”文件夹中"
            self.signal_list.error_occurred.emit("SUCCESS", success, None)  # 弹出成功信息窗口
            self.logger.info(success)
            self.signal_list.comparison_finished.emit("success")    # 对比完成信号, on_comparison_finished槽函数完成按钮使能、断开所有信号等操作
            self.logger.task_finished() # 手动刷新缓存，保证记录任务完成日志
            time.sleep(1.5) # 等待，确保日志缓存刷新完成
            fileappend_content = FileHandler.read_text_file(log_file_path)

            if fileappend_content is None:
                fileappend_content = f"获取log文件失败，失败原因：{str(e)}"
            
            fileappend_content_append = textwrap.dedent(f"""\n\n
*********************************************************************************************
*********************************************************************************************
*******************                                                        ******************
*******************                    对比进程信息：                        ******************
*******************                                                        ******************
*********************************************************************************************
*********************************************************************************************
            \n\n{fileappend_content}
            """)
            FileHandler.append_text_content(compare_info_file_path, fileappend_content_append)

        except Exception as e:
            if str(e) == "用户终止对比进程":
                error_msg = f"处理失败: {str(e)}"
            else:
                error_msg = f"处理失败: {str(e)}\n详情见”error.log”文件"
            self.signal_list.error_occurred.emit("ERROR", error_msg, None)
            self.signal_list.comparison_finished.emit("failed")
            # 写入错误日志，包含位置信息
            with open('error.log', 'w', encoding='utf-8') as f:  # 建议用 'a' 追加模式，避免覆盖历史日志
                # traceback.format_exc() 已包含文件名、行号、函数名
                f.write(f'===== 错误发生时间：{time.strftime("%Y-%m-%d %H:%M:%S")} =====\n')
                f.write(f'错误描述：{str(e)}\n')
                f.write(f'错误位置及堆栈：\n{traceback.format_exc()}\n\n')
        finally:
            # 确保无论成功还是失败，文件都被关闭
            if wb1 is not None:
                ExcelFileHandler.safe_close_wb(wb1)
            if wb2 is not None:
                ExcelFileHandler.safe_close_wb(wb2)
                
            # 清理两份临时文件
            self.signal_list.progress_current_task.emit("清理临时文件")
            for f in [temp_output_path1, temp_output_path2]:
                try:
                    FileHandler.delete_file(f)
                except Exception:
                    pass
                
            # 释放COM线程环境，和CoInitialize成对
            pythoncom.CoUninitialize()
            
        return None

    def create_chart(self, sheet, chart_name, labels_range, data_range, position_row, position_col, colors_list):
        '''
        生成图表
        :param chart_manager: 图表管理器
        :param chart_data_container_list: 图表数据容器列表
        :return: None
        '''
        self.logger.info(f"sheet = {sheet.title} data_range = {data_range} labels_range = {labels_range}\n")
        # 计算图表位置
        chart_position_col_char = self.number_to_letter(position_col)

        #创建bar图
        ExcelChartManager.create_bar_chart(
            sheet               = sheet,
            title               = chart_name,
            data_range          = data_range,
            categories_range    = labels_range,
            pos                 = f"{chart_position_col_char}{position_row}",
            show_labels         = True,
            colors              = colors_list
        )
        
    def number_to_letter(self, n):
        """
        将数字转换为从A开始的字母序列（类似Excel列标）
        :param n: 正整数（从1开始）
        :return: 对应的字母字符串（如1→A，26→Z，27→AA）
        """
        if n < 1:
            raise ValueError(f"number_to_letter：数字转列字母时, 位置输入必须是大于0的正整数 n = {n}")
        
        result = []
        while n > 0:
            # 调整为0基索引（A对应0）
            n -= 1
            # 计算当前位字母（0→A, 1→B, ..., 25→Z）
            result.append(chr(n % 26 + ord('A')))
            # 处理下一位
            n = n // 26
        
        # 反转结果得到正确顺序
        return ''.join(reversed(result))
    
    def stop(self):
        """停止对比进程"""
        try:
            self.CompareApp.is_running = False
            self.is_running = False
            self.wb1_chart_manager.is_running = False
            self.wb2_chart_manager.is_running = False
        except Exception as e:
            self.signal_list.progress_current_task.emit(f"{str(e)}")
            self.logger.info(f"{str(e)}")


    def get_index_by_ColHeader(self, ColumnHeader):
        """将列字母转换为列号（如C->3）"""
        try:
            # 存放index的计算结果
            index_value = 0
            for s in range(0, len(ColumnHeader)):
                index_arrays = ord(ColumnHeader[s]) - ord('A') + 1 #计算每个字母的值
                index_value = index_value + index_arrays * (26 ** (len(ColumnHeader) - s - 1))
            self.logger.info(f"index_value = {index_value}")
            return index_value
        except ValueError:
            error = f"get_index_by_ColHeader 失败"
            self.logger.info(error)
            self.signal_list.error_occurred.emit("WARNING", error, None)
            return 0

            
    

class DataProcessingTool(QMainWindow):
    """主应用程序窗口"""
    global output_path
    global compare_info_file_path
    global log_file_path
    global Global_Logger
    
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel对比工具")
        self.table_row_number = 3               #输入table的总行数
        self.table_column_number = 7            #输入table的总列数
        self.index_col_position = [2, 4]        #放置index列位置，比如第2列到第4列，方便后续扩展（从0开始）
        self.table_row_number_range = [3, 16]    #放置index列位置，比如第2列到第4列，方便后续扩展（从0开始）
        self.mapping_option = 5                 #选择是否需要mapping title选项所在的界面表格列，（从0开始）
        self.title_rows = 6                     #title列所在的列数（从0开始）
        self.table_row_height = 32              # 表格行高
        self.table_heigh = self.table_row_number * self.table_row_height+50  # table的高度
        self.current_task_label_height = 130     #当前任务展示框的高度
        self.select_edit_heigh = 15             #index列选项框的高度
        self.progress_bar_heigh = 35            #进度条和开始按钮的高度
        self.path_edit_height = 23              #文件选项框的高度
        # self.setGeometry(400, 100, 1000, 600)
        setup_window_geometry(self, 1000, 700)
        self.output_file_path1 = ""
        self.output_file_path2 = ""
        
        # 当前配置数据
        self.config_data = [[] for _ in range(self.table_row_number)]
        self.signal_list = Signal_Container()
        self.wb1 = None
        self.wb2 = None
        self.title_list = []
        self.start_flag = True
        self.Button_Color = "#CECECE"      # 按钮默认颜色
        self.Button_click_Color = "#079E61" # 按钮点击颜色
        self.Border_color = "#4480b2"      # 边框颜色
        
        # 初始化UI
        # self.init_ui()
        # self.restore_data()

    def init_ui(self):
        global system_start_time
        
        """初始化后台日志管理器"""
        # self.logger = BackgroundLogManager(log_file_path=log_file_path)
        self.logger = Global_Logger
        
        """初始化用户界面"""
        main_widget = QWidget()
        main_layout = QVBoxLayout(main_widget)
        self.file_operator = FileHandler(log_file_path)
        
        # 一键清空配置按钮
        clear_button_layout = QHBoxLayout()
        self.clear_button = QPushButton("One-click clear")
        self.clear_button.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                        stop:0 #616161,
                                        stop:1 #424242);
                color: white;
                border-radius: 12px;
                font-family: "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
                font-size: 16px;
                font-weight: 800;
                padding: 5px 12px;
                border: none;
                box-shadow: 0 2px 6px rgba(0, 0, 0, 0.2),
                            0 1px 2px rgba(0, 0, 0, 0.1),
                            inset 0 1px 0 rgba(255, 255, 255, 0.1);
                transition: all 0.2s ease;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                        stop:0 #757575,
                                        stop:1 #545454);
                box-shadow: 0 4px 10px rgba(0, 0, 0, 0.25),
                            0 2px 4px rgba(0, 0, 0, 0.15),
                            inset 0 1px 0 rgba(255, 255, 255, 0.15);
                transform: translateY(-1px);
            }
            QPushButton:pressed {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                        stop:0 #424242,
                                        stop:1 #212121);
                box-shadow: 0 1px 3px rgba(0, 0, 0, 0.2),
                            0 0 2px rgba(0, 0, 0, 0.1),
                            inset 0 1px 2px rgba(0, 0, 0, 0.1);
                transform: translateY(1px);
            }
            QPushButton:disabled {
                background: #E0E0E0;
                color: #9E9E9E;
                box-shadow: none;
                border: 1px solid #BDBDBD;
            }
        """)

        self.clear_button.clicked.connect(self.One_click_clear)
        self.clear_button.setFixedHeight(30)
        self.clear_button.setMinimumWidth(800)
        clear_button_layout.addWidget(self.clear_button)

        # 文件选择区域
        file_layout = QVBoxLayout()
        self.file1_selector = FileSelectorWidget("文件1:", self.path_edit_height)
        self.file1_selector.browse_btn.clicked.connect(lambda: self.browse_file(self.file1_selector))
        self.file2_selector = FileSelectorWidget("文件2:", self.path_edit_height)
        self.file2_selector.browse_btn.clicked.connect(lambda: self.browse_file(self.file2_selector))
        file_layout.addWidget(self.file1_selector)
        file_layout.addWidget(self.file2_selector)
        file_layout.setAlignment(Qt.AlignTop)
        
        # 选择需要对比的sheet数量
        self.table_row_number_layout = QHBoxLayout()
        table_row_number_label = QLabel("选择需要对比的sheet数量")
        table_row_number_label.setFixedHeight(self.select_edit_heigh+15)
        table_row_number_label.setStyleSheet("""
            QLabel {
                font-family: "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
                font-size: 13px;
                font-weight: 700;
                color: #333333;
            }
        """)
        table_row_number_label.setAlignment(Qt.AlignCenter| Qt.AlignRight)
        table_row_number_label.setFixedWidth(300)  # 增加下拉框高度
        self.table_row_number_combo = QComboBox()
        self.table_row_number_combo.setMinimumHeight(self.select_edit_heigh+15)  # 增加下拉框高度
        self.table_row_number_combo.setFixedWidth(120)
        self.table_row_number_combo.addItems([str(i) for i in range(self.table_row_number_range[0], self.table_row_number_range[1])])
        index_list = self.get_combo_all_options(self.table_row_number_combo)
        index = index_list.index(str(self.table_row_number))
        self.table_row_number_combo.setCurrentIndex(index)
        self.table_row_number_combo.currentIndexChanged.connect(self.table_row_number_changed)
        self.table_row_number_layout.addWidget(table_row_number_label, alignment=Qt.AlignRight)
        self.table_row_number_layout.addWidget(self.table_row_number_combo, alignment=Qt.AlignRight)
        self.table_row_number_layout.setAlignment(Qt.AlignTop| Qt.AlignRight)
        # 设置 QComboBox 可编辑
        self.table_row_number_combo.setEditable(True)
        # 获取 QComboBox 内部的 QLineEdit 对象
        line_edit = self.table_row_number_combo.lineEdit()
        # 设置文字居中对齐
        line_edit.setAlignment(Qt.AlignCenter)

        # 选项卡区域
        self.tab_widget = QTabWidget()
        # 对比配置表输入框
        self.Compare_Config = QWidget()
        self.Compare_Config.setStyleSheet("""
            font-family: "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
            font-size: 10px;       /* 设置字体大小为14px */
            font-weight: 400;      /* 设置字体粗细为中等（500） */
        """)
        self.init_no_mapping_tab()
        self.tab_widget.addTab(self.Compare_Config, "Compare Config")
        # 创建一个水平布局来放置选项卡和下拉框
        tab_combo_layout = QHBoxLayout()
        tab_combo_layout.addWidget(self.table_row_number_combo)
        tab_combo_layout.setAlignment(Qt.AlignTop)
        
        # 进度和按钮区域
        progress_bar_layout = QHBoxLayout()
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)

        # 设置进度条样式
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                /* 进度条背景 */
                background-color: #F5F5F7;
                border-radius: 8px;
                height: 12px;
                text-align: center;
                font-family: "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
                font-size: 12px;
                color: #666666;
            }
            QProgressBar::chunk {
                /* 进度条填充部分 - 苹果蓝渐变 */
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                                           stop:0 #007AFF,
                                           stop:1 #34C759);  /* 从蓝到绿的渐变，符合苹果风格 */
                border-radius: 8px;
            }
        """)
        self.progress_bar.setMinimumHeight(self.progress_bar_heigh)
        self.progress_bar.setMaximumHeight(self.progress_bar_heigh)
        
        # 开始按钮
        self.start_btn = QPushButton("开始处理")
        self.start_btn.clicked.connect(self.start_comparison)
        self.start_btn.setEnabled(False)
        self.start_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                           stop:0 rgba(148, 217, 255, 0.95),
                                           stop:1 #007AFF);
                color: white;
                border-radius: 12px;
                font-family: "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
                font-size: 16px;
                font-weight: 800;
                padding: 3px 6px;
                border: none;
                box-shadow: 0 3px 8px rgba(0, 122, 255, 0.2);
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                           stop:0 rgba(180, 228, 255, 0.98),
                                           stop:1 #0066CC);
                box-shadow: 0 4px 10px rgba(0, 122, 255, 0.3);
                transform: translateY(-1px);
            }
            QPushButton:pressed {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                           stop:0 rgba(100, 180, 255, 0.9),
                                           stop:1 #005299);
                box-shadow: 0 1px 4px rgba(0, 122, 255, 0.1);
                transform: translateY(1px);
            }
            QPushButton:disabled {
                background: #E5E5EA;
                color: #A2A2A7;
                box-shadow: none;
            }
        """)
        self.start_btn.setMinimumHeight(self.progress_bar_heigh)
        self.start_btn.setMaximumHeight(self.progress_bar_heigh)
        progress_bar_layout.addWidget(self.progress_bar, 4)
        progress_bar_layout.addWidget(self.start_btn, 1)
        progress_bar_layout.setAlignment(Qt.AlignTop)

        # 当前Task框
        current_task_layout = QHBoxLayout()
        current_task_label_layout = QHBoxLayout()
        current_task_label = QLabel("Print Info")
        current_task_label.setFixedHeight(20)
        current_task_label.setStyleSheet("""
            QLabel {
                font-family: "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
                font-size: 12px;
                font-weight: 800;
                color: #333333;
            }
        """)
        self.current_task_edit = QPlainTextEdit ()
        self.current_task_edit.setMinimumHeight(self.current_task_label_height)
        self.current_task_edit.setStyleSheet("""
            QPlainTextEdit {
                background-color: #FFFFFF;
                border: 1px solid #E5E5EA;
                border-radius: 12px;
                padding: 12px;
                font-family: "SF Mono", "Menlo", "Consolas", "Monaco", monospace;
                font-size: 12px;
                color: #333333;
                selection-background-color: rgba(0, 122, 255, 0.15);
                selection-color: #007AFF;
                outline: none;
            }
            
            /* 滚动条样式 */
            QScrollBar:vertical {
                border: none;
                background: #F5F5F7;
                width: 10px;
                margin: 0;
                border-radius: 5px;
            }
            
            QScrollBar::handle:vertical {
                background: #C7C7CC;
                min-height: 30px;
                border-radius: 5px;
            }
            
            QScrollBar::handle:vertical:hover {
                background: #A2A2A7;
            }
            
            QScrollBar::add-line:vertical,
            QScrollBar::sub-line:vertical {
                height: 0;
                subcontrol-position: bottom;
                subcontrol-origin: margin;
            }
            
            QScrollBar::add-page:vertical,
            QScrollBar::sub-page:vertical {
                background: none;
            }
        """)
        self.current_task_edit.setReadOnly(True)
        current_task_label_layout.addWidget(current_task_label)
        current_task_label_layout.setAlignment(Qt.AlignTop)
        current_task_layout.addWidget(self.current_task_edit)
        current_task_layout.setAlignment(Qt.AlignTop)
        # 创建按钮的垂直布局
        button_layout = QVBoxLayout()
        # 创建上方按钮
        self.button_up = QPushButton("文件1")
        button_layout.addWidget(self.button_up)
        self.button_up.setStyleSheet("""
            QPushButton {
                background-color: #e1e3e1; /* 深灰背景，沉稳突出 */
                color: #000000; /* 黑色文字，对比强烈 */
                border: 1px solid #e1e3e1; /* 深灰边框，统一色调 */
                border-radius: 12px;
                font-family: "Inter", "SF Pro Text", sans-serif;
                font-size: 15px;
                font-weight: 600;
                padding: 1px 1px;
                min-width: 80px;
                transition: all 0.2s ease;
            }
            QPushButton:hover {
                background-color: #7a7a7c; /* hover时深灰变浅，有呼吸感 */
                border-color: #9CA3AF;
                color: #FFFFFF;
            }
            QPushButton:pressed {
                background-color: #374151; /* 按下时深灰更暗，确认交互 */
                border-color: #4B5563;
                transform: translateY(1px);
            }
            QPushButton:disabled {
                background-color: #F5F5F5; 
                color: #BDBDBD;
                border-color: #E0E0E0;
            }
        """)
        self.button_up.setMinimumHeight(self.current_task_label_height/2-4)
        self.button_up.clicked.connect(lambda: self.open_result_file(0))
        self.button_up.setEnabled(0)
        # 创建下方按钮
        self.button_down = QPushButton("文件2")
        button_layout.addWidget(self.button_down)
        self.button_down.setStyleSheet("""
            QPushButton {
                background-color: #e1e3e1; /* 深灰背景，沉稳突出 */
                color: #000000; /* 黑色文字，对比强烈 */
                border: 1px solid #e1e3e1; /* 深灰边框，统一色调 */
                border-radius: 12px;
                font-family: "Inter", "SF Pro Text", sans-serif;
                font-size: 15px;
                font-weight: 600;
                padding: 1px 1px;
                min-width: 80px;
                transition: all 0.2s ease;
            }
            QPushButton:hover {
                background-color: #7a7a7c; /* hover时深灰变浅，有呼吸感 */
                border-color: #9CA3AF;
                color: #FFFFFF;
            }
            QPushButton:pressed {
                background-color: #374151; /* 按下时深灰更暗，确认交互 */
                border-color: #4B5563;
                transform: translateY(1px);
            }
            QPushButton:disabled {
                background-color: #F5F5F5; 
                color: #BDBDBD;
                border-color: #E0E0E0;
            }
        """)
        self.button_down.setMinimumHeight(self.current_task_label_height/2-4)
        self.button_down.clicked.connect(lambda: self.open_result_file(1))
        self.button_down.setEnabled(0)
        # 设置按钮在水平和垂直方向都可拉伸
        self.button_up.setSizePolicy(
            QSizePolicy.Preferred,  # 水平方向：尽可能填充可用空间
            QSizePolicy.Expanding   # 垂直方向：尽可能填充可用空间
        )
        self.button_down.setSizePolicy(
            QSizePolicy.Preferred,  # 水平方向：尽可能填充可用空间
            QSizePolicy.Expanding   # 垂直方向：尽可能填充可用空间
        )
        button_layout.setAlignment(Qt.AlignTop)
        current_task_layout.addLayout(button_layout)

        # 结果区域框
        result_layout = QHBoxLayout()
        self.result_text_edit = QTextEdit()
        self.result_text_edit.setStyleSheet("""
            QPlainTextEdit {
                background-color: #FFFFFF;
                border: 1px solid #E5E5EA;
                border-radius: 12px;
                padding: 14px;
                font-family: "SF Mono", "Menlo", "Consolas", "Monaco", monospace;
                font-size: 12px;
                font-weight: 1200;
                color: #333333;
                selection-background-color: rgba(0, 122, 255, 0.15);
                selection-color: #007AFF;
                outline: none;
            }
            
            /* 滚动条样式 */
            QScrollBar:vertical {
                border: none;
                background: #F5F5F7;
                width: 10px;
                margin: 0;
                border-radius: 5px;
            }
            
            QScrollBar::handle:vertical {
                background: #C7C7CC;
                min-height: 30px;
                border-radius: 5px;
            }
            
            QScrollBar::handle:vertical:hover {
                background: #A2A2A7;
            }
            
            QScrollBar::add-line:vertical,
            QScrollBar::sub-line:vertical {
                height: 0;
                subcontrol-position: bottom;
                subcontrol-origin: margin;
            }
            
            QScrollBar::add-page:vertical,
            QScrollBar::sub-page:vertical {
                background: none;
            }
        """)
        self.result_text_edit.setMinimumHeight(self.current_task_label_height-40)
        self.result_text_edit.setReadOnly(True)
        self.button_log = QPushButton("result.log")
        self.button_log.setStyleSheet("""
            QPushButton {
                background-color: #e1e3e1; /* 深灰背景，沉稳突出 */
                color: #000000; /* 黑色文字，对比强烈 */
                border: 1px solid #e1e3e1; /* 深灰边框，统一色调 */
                border-radius: 12px;
                font-family: "Inter", "SF Pro Text", sans-serif;
                font-size: 15px;
                font-weight: 600;
                padding: 1px 1px;
                min-width: 80px;
                transition: all 0.2s ease;
            }
            QPushButton:hover {
                background-color: #7a7a7c; /* hover时深灰变浅，有呼吸感 */
                border-color: #9CA3AF;
                color: #FFFFFF;
            }
            QPushButton:pressed {
                background-color: #374151; /* 按下时深灰更暗，确认交互 */
                border-color: #4B5563;
                transform: translateY(1px);
            }
            QPushButton:disabled {
                background-color: #F5F5F5; 
                color: #BDBDBD;
                border-color: #E0E0E0;
            }
        """)
        self.button_log.setMinimumHeight(self.current_task_label_height-50)
        self.button_log.clicked.connect(self.open_log_file)
        self.button_log.setEnabled(0)
        # 设置按钮在水平和垂直方向都可拉伸
        self.button_log.setSizePolicy(
            QSizePolicy.Preferred,  # 水平方向：尽可能填充可用空间
            QSizePolicy.Expanding   # 垂直方向：尽可能填充可用空间
        )
        result_layout.addWidget(self.result_text_edit)
        result_layout.addWidget(self.button_log)
        
        # 添加到主布局
        main_layout.addLayout(clear_button_layout)
        main_layout.addLayout(file_layout)
        main_layout.addLayout(self.table_row_number_layout)
        main_layout.addWidget(self.tab_widget, alignment=Qt.AlignTop)
        main_layout.addLayout(progress_bar_layout)
        main_layout.addLayout(current_task_label_layout)
        main_layout.addLayout(current_task_layout)
        main_layout.addLayout(result_layout)
        main_layout.setAlignment(progress_bar_layout, Qt.AlignTop)
        main_layout.setAlignment(Qt.AlignTop)
        # 在底部添加弹簧，但权重较小，允许窗口缩小
        main_layout.addStretch(0.01)
        
        # 连接文件选择信号
        self.file1_selector.path_edit.textChanged.connect(self.check_files_selected)
        self.file2_selector.path_edit.textChanged.connect(self.check_files_selected)
        self.setCentralWidget(main_widget)
        
    def restore_data(self):
        """恢复历史配置数据"""
        delta_time = time.time() - system_start_time
        self.logger.info(f"启动时间 = {delta_time}s")
        self.current_task_edit.appendPlainText(f"启动时间 = {delta_time}s")
        self.restored_config_data = restored_config_data_Container(15)
        if not self.restored_config_data.load_from_file(json_file_path):
            self.restored_config_data.update_row_number(self.table_row_number)
            if os.path.exists(json_file_path):
                FileHandler.delete_file(json_file_path)  # 删除文件
                self.logger.info(f"文件 {json_file_path} 已成功删除")
        else:
            restored_result, error_msg = self.restore_current_data(self.restored_config_data) #加载历史数据
            if not restored_result:
                self.current_task_edit.appendPlainText(f"配置文件有误，已清空配置：\n原因:{error_msg}")
                if os.path.exists(json_file_path):
                    FileHandler.delete_file(json_file_path)
                    self.logger.info(f"文件 {json_file_path} 已成功删除")
            else:
                self.current_task_edit.appendPlainText(f"初始化完成，恢复历史配置")


    def restore_current_data(self, restored_data):
        """恢复历史配置数据"""
        try:
            self.logger.info(f"func: restore_current_data, restored_data = {restored_data}")
            file1_path = restored_data.file1_path
            file2_path = restored_data.file2_path
            self.table_row_number = restored_data.row_number
            
            # 获取下拉框选项并设置索引
            index_list = self.get_combo_all_options(self.table_row_number_combo)
            try:
                index = index_list.index(str(self.table_row_number))
            except ValueError:
                return (0, f"找不到与行数 {self.table_row_number} 匹配的下拉选项")
            self.table_row_number_combo.setCurrentIndex(index)
            
            # 检查文件路径是否存在
            if not (file1_path and file2_path):
                error_msg = f"文件路径不完整: file1={file1_path}, file2={file2_path}"
                self.logger.info(error_msg)
                return (0, error_msg)
            
            # 打开第一个文件
            print(f"打开文件1: {file1_path}")
            wb1, error_msg = ExcelFileHandler.open_file(file1_path, True)
            if not wb1:
                return (0, f"打开文件1失败: {error_msg}")
            
            # 打开第二个文件
            wb2, error_msg = ExcelFileHandler.open_file(file2_path, True)
            if not wb2:
                return (0, f"打开文件2失败: {error_msg}")
            
            # 设置文件路径和工作簿
            self.file1_selector.set_file_path(file1_path)
            self.file2_selector.set_file_path(file2_path)
            self.output_file_path1 = self.get_file_output_path_byFilepath(file1_path)
            self.output_file_path2 = self.get_file_output_path_byFilepath(file2_path)
            self.wb1 = wb1
            self.wb2 = wb2
            self.logger.info(f"wb1.sheetnames = {wb1.sheetnames}")
            self.logger.info(f"wb2.sheetnames = {wb2.sheetnames}")
            
            # 处理表格配置数据
            for row in range(0, self.table_row_number):
                try:
                    # 提取配置数据
                    sheet1_name = restored_data.config_data[row][0]
                    sheet2_name = restored_data.config_data[row][1]
                    mapping_status = restored_data.config_data[row][self.mapping_option]
                    index_column_list = restored_data.config_data[row][self.index_col_position[0]: self.index_col_position[1]+1]
                    title_row_number = restored_data.config_data[row][self.title_rows]
                    
                    self.logger.info(f"sheet1_name = {sheet1_name}, sheet2_name = {sheet2_name}")
                    
                    # 获取工作表索引
                    try:
                        index1 = list(self.wb1.sheetnames).index(sheet1_name) + 1 if sheet1_name else 0
                        index2 = list(self.wb2.sheetnames).index(sheet2_name) + 1 if sheet2_name else 0
                    except ValueError:
                        return (0, f"工作表不存在: sheet1={sheet1_name}, sheet2={sheet2_name}")
                    
                    # 设置第一个工作表下拉框
                    sheet_combo = self.Compare_Config_table.cellWidget(row, 0)
                    sheet_combo.clear()
                    sheet_combo.addItems([""] + self.wb1.sheetnames)
                    sheet_combo.setCurrentIndex(index1)
                    
                    # 设置第二个工作表下拉框
                    sheet_combo = self.Compare_Config_table.cellWidget(row, 1)
                    sheet_combo.clear()
                    sheet_combo.addItems([""] + self.wb2.sheetnames)
                    sheet_combo.setCurrentIndex(index2)
                            
                    # 设置映射状态
                    mapping_status_combo = self.Compare_Config_table.cellWidget(row, self.mapping_option)
                    if mapping_status not in ["Y", "N"]:
                        self.logger.info(f"未知映射状态mapping_status: {mapping_status}")
                        mapping_status_combo.setCurrentText("N")  # 默认设置为N
                        continue  # 跳过当前循环
                    mapping_status_combo.setCurrentText(mapping_status)
                    
                    # 处理映射配置
                    if sheet1_name and sheet2_name:
                        sheet1 = self.wb1[sheet1_name]
                        sheet2 = self.wb2[sheet2_name]
                        title_list = self.get_title_list(sheet1, sheet2, title_row_number)
                        
                        # 处理索引列配置
                        for col in range(self.index_col_position[0], self.index_col_position[1]+1):
                            try:
                                index = title_list.index(index_column_list[col-2]) + 1 if index_column_list[col-2] else 0
                            except ValueError:
                                index = 0  # 未找到匹配项时设置为0
                            
                            # 根据映射状态设置其他控件
                            if mapping_status_combo.currentText() == "Y":
                                mapping_row_combo = self.Compare_Config_table.cellWidget(row, self.title_rows)
                                mapping_row_combo.setValue(title_row_number)
                                index_combo = self.Compare_Config_table.cellWidget(row, col)
                                index_combo.setCurrentIndex(index)
                            elif mapping_status_combo.currentText() == "N":
                                index_combo = self.Compare_Config_table.cellWidget(row, col)
                                index_combo.clear()
                                index_combo.setText(index_column_list[col-2] or "")
                            else:
                                return (0, f"未知映射状态: {mapping_status}")
                except Exception as e:
                    return (0, f"处理第{row}行配置时出错: {str(e)}")
            
            self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno}，restore_current_data成功")
            return (1, "数据恢复成功")
    
        except Exception as e:
            error_msg = f"恢复数据失败: {str(e)}"
            self.logger.info(error_msg)
            return (0, error_msg)

    def One_click_clear(self):
        """一键清空配置"""
        # 关闭已打开的工作簿
        ExcelFileHandler.safe_close_wb(self.wb1)
        ExcelFileHandler.safe_close_wb(self.wb2)
        self.wb1 = None
        self.wb2 = None
        # 清空no_mapping_tab配置表
        for row in range(0, self.table_row_number):
            # title行数初始化为1
            mapping_row_combo = self.Compare_Config_table.cellWidget(row, self.title_rows)
            mapping_row_combo.setValue(1)

            # title mapping状态改为N
            mapping_status_combo = self.Compare_Config_table.cellWidget(row, self.mapping_option)
            mapping_status_combo.setCurrentText("N")

            # workboot2的sheet name list填充到table的第一列清空
            sheet_combo = self.Compare_Config_table.cellWidget(row, 0)
            sheet_combo.clear()
            sheet_combo.addItems([""])
            sheet_combo.setCurrentIndex(0)

            # workboot2的sheet name list填充到table的第二列清空
            sheet_combo = self.Compare_Config_table.cellWidget(row, 1)
            sheet_combo.clear()
            sheet_combo.addItems([""])
            sheet_combo.setCurrentIndex(0)

        # 清空文件选择器
        self.file1_selector.set_file_path(None)
        self.file2_selector.set_file_path(None)
        # 清空当前任务编辑框
        self.current_task_edit.clear()
        self.result_text_edit.clear()

        # 删除config文件
        FileHandler.delete_file(json_file_path)

    def open_result_file(self, up_or_down):
        if up_or_down == 0:
            status, error = self.file_operator.open_excel_file(self.output_file_path1)
            # 判断：打开失败时，尝试去加载同文件名的xlsm版本
            if status == 0:
                # 拆分文件名与后缀
                file_name, file_ext = os.path.splitext(os.path.basename(self.output_file_path1))
                # 拼接同路径下的xlsm文件完整路径
                output_file_path = os.path.join(output_path, f"{file_name}.xlsm")
                # 二次尝试打开xlsm文件
                print("再次次尝试打开同名.xlsm文件")
                status, error = self.file_operator.open_excel_file(output_file_path)
                # 如果xlsm依旧打开失败，抛出警告并返回失败
                if status == 0:
                    self.signal_list.error_occurred.emit("WARNING", error, None)
                    return False, error
            # 日志+UI打印：源文件1打开成功
            self.logger.info(f"成功打开Excel文件1: {self.output_file_path1}")
            self.current_task_edit.appendPlainText(f"成功打开Excel文件1: {self.output_file_path1}")
        
        elif up_or_down == 1:
            status, error = self.file_operator.open_excel_file(self.output_file_path2)
            if status == 0:
                file_name, file_ext = os.path.splitext(os.path.basename(self.output_file_path2))
                output_file_path = os.path.join(output_path, f"{file_name}.xlsm")
                status, error = self.file_operator.open_excel_file(output_file_path)
                if status == 0:
                    self.signal_list.error_occurred.emit("WARNING", error, None)
                    return False, error
            self.logger.info(f"成功打开Excel文件2: {self.output_file_path2}")
            self.current_task_edit.appendPlainText(f"成功打开Excel文件2: {self.output_file_path2}")
        
        else:
            self.logger.info("未知错误")
            return False
        return True
    
    def open_log_file(self):
        status, error = self.file_operator.open_text_file(compare_info_file_path)
        if not status:
            self.signal_list.error_occurred.emit("WARNING", error, None)
            return False
        self.current_task_edit.appendPlainText(f"成功打开log文件: {compare_info_file_path}")
        return True

    def init_no_mapping_tab(self):
        """初始化No Mapping选项卡"""
        layout = QVBoxLayout(self.Compare_Config)# 设置大小策略

        # 设置最大高度
        self.tab_widget.setMaximumHeight(1200)
        
        # 创建表格
        self.Compare_Config_table = QTableWidget(self.table_row_number, self.table_column_number)
        self.Compare_Config_table.setHorizontalHeaderLabels([
            "文件1-sheet", "文件2-sheet", "索引列1", "索引列2", "索引列3", "mapping title", "表头行数"
        ])
        
        
        # 初始化表格行
        for row in range(self.table_row_number):
            # 设置表格行高
            self.Compare_Config_table.setRowHeight(row, self.table_row_height)
            self.init_table_row(self.Compare_Config_table, row)
        
        # 设置表格样式
        self.setup_table_style(self.Compare_Config_table)
        
        # 设置列宽
        self.Compare_Config_table.setColumnWidth(0, 120)  # 文件1 Sheet
        self.Compare_Config_table.setColumnWidth(1, 120)  # 文件2 Sheet
        self.Compare_Config_table.setColumnWidth(2, 80)   # Index Col1
        self.Compare_Config_table.setColumnWidth(3, 80)   # Index Col2
        self.Compare_Config_table.setColumnWidth(4, 80)   # Index Col3
        self.Compare_Config_table.setColumnWidth(5, 100)  # Mapping Title
        self.Compare_Config_table.setColumnWidth(6, 80)   # Title Row
        layout.addWidget(self.Compare_Config_table)

    def setup_table_style(self, table):
        """设置表格样式"""
        table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        table.verticalHeader().setVisible(False)
        table.setAlternatingRowColors(True)
        table.setStyleSheet("""
            QTableWidget {
                background-color: #FFFFFF;
                alternate-background-color: #F5F5F7;
                border: 1px solid #E5E5EA;
                border-radius: 12px;
                gridline-color: #E5E5EA;
                selection-background-color: rgba(0, 122, 255, 0.15);
                selection-color: #007AFF;
                outline: none;  /* 移除选中时的虚线框 */
            }
            
            /* 表头样式 */
            QHeaderView::section {
                background-color: #F5F5F7;
                color: #333333;
                font-family: "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
                font-size: 12px;
                font-weight: 800;
                padding: 10px 15px;
                border: none;
                border-bottom: 1px solid #E5E5EA;
                border-right: 1px solid #E5E5EA;
            }
            
            QHeaderView::section:last {
                border-right: none;
            }
            
            /* 表格项样式 */
            QTableWidget::item {
                font-family: "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
                font-size: 11px;
                color: #333333;
                padding: 6px 12px;
            }
            
            /* 行高 */
            QTableWidget QTableCornerButton::section {
                background-color: #F5F5F7;
                border: none;
                border-bottom: 1px solid #E5E5EA;
                border-right: 1px solid #E5E5EA;
            }
            
            /* 滚动条样式 */
            QScrollBar:vertical {
                border: none;
                background: #F5F5F7;
                width: 12px;
                margin: 0;
                border-radius: 6px;
            }
            
            QScrollBar::handle:vertical {
                background: #C7C7CC;
                min-height: 30px;
                border-radius: 6px;
            }
            
            QScrollBar::handle:vertical:hover {
                background: #A2A2A7;
            }
            
            QScrollBar::add-line:vertical,
            QScrollBar::sub-line:vertical {
                height: 0;
                subcontrol-position: bottom;
                subcontrol-origin: margin;
            }
            
            QScrollBar::add-page:vertical,
            QScrollBar::sub-page:vertical {
                background: none;
            }
            
            QScrollBar:horizontal {
                border: none;
                background: #F5F5F7;
                height: 12px;
                margin: 0;
                border-radius: 6px;
            }
            
            QScrollBar::handle:horizontal {
                background: #C7C7CC;
                min-width: 30px;
                border-radius: 6px;
            }
            
            QScrollBar::handle:horizontal:hover {
                background: #A2A2A7;
            }
            
            QScrollBar::add-line:horizontal,
            QScrollBar::sub-line:horizontal {
                width: 0;
                subcontrol-position: right;
                subcontrol-origin: margin;
            }
            
            QScrollBar::add-page:horizontal,
            QScrollBar::sub-page:horizontal {
                background: none;
            }
        """)
        # 设置表格属性
        table.setAlternatingRowColors(True)  # 启用交替行颜色
        table.setSelectionBehavior(QAbstractItemView.SelectRows)  # 整行选择
        table.setSelectionMode(QAbstractItemView.SingleSelection)  # 单选
        table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)  # 自动拉伸列宽
        # table.horizontalHeader().setHighlightSections(False)  # 禁用表头高亮
        table.verticalHeader().setVisible(False)  # 隐藏垂直表头
        # 设置表格的最小和最大高度为相同值，实现固定高度
        table.setMinimumHeight(self.table_heigh)
        self.logger.info("table.setFixedHeight(self.table_heigh)")

    def init_table_row(self, table, row):
        """初始化表格行"""
        table.setRowHeight(row, self.table_row_height)
        # Sheet名称下拉框
        for col in range(0, 2):
            sheet_combo = QComboBox()
            sheet_combo.setMinimumHeight(self.select_edit_heigh)  # 增加下拉框高度
            sheet_combo.addItems([""])
            sheet_combo.currentIndexChanged.connect(lambda: self.sheet_selected(table, row))
            table.setCellWidget(row, col, sheet_combo)
        
        # 索引列/数据列初始为文本框
        for col in range(self.index_col_position[0], (self.index_col_position[1]+1)):
            col_input = QLineEdit()
            col_input.setMinimumHeight(self.select_edit_heigh)  # 增加输入框高度
            col_input.setValidator(UpperCaseValidator())
            col_input.setPlaceholderText("输入大写字母")
            table.setCellWidget(row, col, col_input)
        
        # Mapping title下拉框
        mapping_combo = QComboBox()
        mapping_combo.addItems(["N", "Y"])
        mapping_combo.currentIndexChanged.connect(lambda: self.mapping_status_changed(table, row))
        table.setCellWidget(row, self.mapping_option, mapping_combo)
        
        # 表头行数
        header_spin = QSpinBox()
        header_spin.setRange(1, 500)
        header_spin.setEnabled(False)  # 初始禁用
        header_spin.valueChanged.connect(lambda: self.title_row_changed(table, row))
        table.setCellWidget(row, 6, header_spin)
        
        # 初始禁用除sheet名称外的所有控件
        for col in range(2, self.table_column_number):
            widget = table.cellWidget(row, col)
            if widget:
                widget.setEnabled(False)
    
    def table_row_number_changed(self):
        """用户修改表格行数时执行"""
        try:
            self.table_row_number = int(self.table_row_number_combo.currentText())
            
            tab_index = self.tab_widget.indexOf(self.Compare_Config)
            if tab_index != -1:
                # 删除 "Compare Config" 选项卡
                self.tab_widget.removeTab(tab_index)
            # 重新创建 Compare_Config 页面
            self.Compare_Config = QWidget()
            self.Compare_Config.setStyleSheet("""
                font-family: "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
                font-size: 11px;       /* 设置字体大小为14px */
                font-weight: 400;      /* 设置字体粗细为中等（500） */
            """)
            self.init_no_mapping_tab()
            # 添加新的 "Compare Config" 选项卡
            self.table_heigh = self.table_row_number * self.table_row_height+100  # table的高度
            self.tab_widget.setMinimumHeight(self.table_heigh)
            self.tab_widget.setMaximumHeight(self.table_heigh)
            self.tab_widget.addTab(self.Compare_Config, "Compare Config")
            # sheet列重新添加选项
            if self.file1_selector.get_file_path():
                self.add_addItems_for_combo(self.table_row_number, self.Compare_Config_table, 0, self.wb1.sheetnames)
            if self.file2_selector.get_file_path():
                self.add_addItems_for_combo(self.table_row_number, self.Compare_Config_table, 1, self.wb2.sheetnames)
            # self.restored_config_data.update_row_number(self.table_row_number)
            whole_size = self.path_edit_height*2+self.table_heigh+self.select_edit_heigh+20+self.progress_bar_heigh+self.current_task_label_height
            self.on_tab_widget_resize(whole_size)
        except ValueError:
            self.logger.error("无效的行数输入，请输入一个有效的整数。")
            self.current_task_edit.appendPlainText("无效的行数输入，请输入一个有效的整数。")
            return
        except Exception as e:
            self.logger.error(f"修改表格行数时发生错误: {e}")
            self.current_task_edit.appendPlainText(f"修改表格行数时发生错误: {e}")
            return
        finally:
            # 健壮性改进 8: 确保按钮状态被正确重置
            self.button_up.setEnabled(False)
            self.button_down.setEnabled(False)
            self.button_log.setEnabled(False)
            self.logger.info(f"表格行数已更新为 {self.table_row_number} 行。")
            self.current_task_edit.appendPlainText(f"表格行数已更新为 {self.table_row_number} 行。")

    def on_tab_widget_resize(self, whole_size):
        # 获取当前窗口大小
        current_size = self.size()
        
        # 计算新的窗口大小（例如，根据表格的大小）
        new_height = max(current_size.height(), whole_size)
        
        # 调整窗口大小
        self.resize(QSize(current_size.width(), 10))

    def sheet_selected(self, table, row):
        """Sheet名称选择事件处理"""
        print("sheet_selected")
        sheet1 = table.cellWidget(row, 0).currentText()
        sheet2 = table.cellWidget(row, 1).currentText()
        # 当两个sheet都选择后启用其他控件
        if sheet1 and sheet2:
            for col in range(2, self.table_column_number):
                widget = table.cellWidget(row, col)
                if widget:
                    widget.setEnabled(True)
            
            # 触发mapping状态更新
            self.mapping_status_changed(table, row)
        else:
            for col in range(2, self.table_column_number):
                widget = table.cellWidget(row, col)
                if widget:
                    widget.setEnabled(False)
        self.button_up.setEnabled(0)
        self.button_down.setEnabled(0)
        self.button_log.setEnabled(0)
        
    def title_row_changed(self, table, row):
        """title列数变更-事件处理"""
        if self.wb1 is None or self.wb2 is None:
            self.logger.warning("工作簿未加载，无法处理标题行变更。")
            return
        
        try:
            sheet1_name = table.cellWidget(row, 0).currentText()
            sheet2_name = table.cellWidget(row, 1).currentText()
            title_rows_number = table.cellWidget(row, self.title_rows).value()
            self.title_list = self.get_title_list(self.wb1[sheet1_name], self.wb2[sheet2_name], title_rows_number)
            self.logger.info(f"self.title_list = {self.title_list}")
            # string_list_model = QStringListModel(self.title_list)
            for col in range(self.index_col_position[0], self.index_col_position[1]+1):
                combo = table.cellWidget(row, col)
                combo.clear()
                combo.addItems([""]+self.title_list)
                combo.completer().setModel(QStringListModel(self.title_list))
        except KeyError as e:
            # 捕获因工作表名称不存在而引发的 KeyError
            self.logger.error(f"无法找到指定的工作表: {e}，请检查工作表名称是否正确。")
            # 在 UI 上给出明确反馈，例如弹窗警告
            # QMessageBox.warning(self, "错误", f"无法找到工作表: {e}\n请检查配置。")
            self._clear_index_columns(table, row)

        except Exception as e:
            # 捕获其他所有未预料到的异常
            self.logger.critical(f"处理标题行变更时发生未知错误: {e}", exc_info=True)
            # 同样，在 UI 上通知用户发生了错误
            # QMessageBox.critical(self, "严重错误", f"处理失败: {e}\n请查看日志获取详情。")
            self._clear_index_columns(table, row)

        finally:
            # 健壮性改进 9: 状态重置的可靠性
            # 无论成功还是失败，都确保按钮状态被正确重置
            # 使用 finally 块可以保证这一点
            self.button_up.setEnabled(False)
            self.button_down.setEnabled(False)
            self.button_log.setEnabled(False)
            self.logger.info(f"第 {row} 行标题行变更事件处理完毕。")

        
    def get_title_list(self, sheet1, sheet2, title_row_number):
        try:
            title_row_values1 = list(next(sheet1.iter_rows(min_row=title_row_number, max_row=title_row_number, values_only=True)))
            title_row_values2 = list(next(sheet2.iter_rows(min_row=title_row_number, max_row=title_row_number, values_only=True)))
            title_list = []
            for value1 in title_row_values1:
                for value2 in title_row_values2:
                    # self.logger.info(f"value1 = {value1}, value2 = {value2}")
                    text1 = Person_ComparisonApp.process_title_text(str(value1))
                    text2 = Person_ComparisonApp.process_title_text(str(value2))
                    if text1 == text2 and text1 and value1 != None:
                        title_list.append(text1)
                        break

            self.logger.info(f"title_list = {title_list}")
            return title_list
        except Exception as e:
            self.logger.error(f"⚠️ 获取标题列表时发生错误: {e}", exc_info=True)
            return []  # 返回空列表以避免后续操作出错
    
    def mapping_status_changed(self, table, row):
        """Mapping title选择事件处理"""
        print("mapping_status_changed")
        try:
            mapping_combo = table.cellWidget(row, self.mapping_option)
            mapping_value = mapping_combo.currentText()
            header_spin = table.cellWidget(row, self.title_rows)
            if mapping_value == 'Y':
                # 启用表头行数输入
                print("启用表头行数输入")
                header_spin.setEnabled(True)
                # 获取index列的选项卡list
                sheet1_name = table.cellWidget(row, 0).currentText()
                sheet2_name = table.cellWidget(row, 1).currentText()
                self.logger.info(f"sheet1_name ={sheet1_name}")
                self.logger.info(f"sheet2_name ={sheet2_name}")
                if sheet1_name and sheet2_name:
                    #获取标题行数
                    title_rows_number = header_spin.value()
                    
                    # 基于第index个索引框内容，查找两个sheet中一致的title名称list
                    self.title_list = self.get_title_list(self.wb1[sheet1_name], self.wb2[sheet2_name], title_rows_number)
                    
                    # 将索引列/数据列转换为带搜索功能的下拉框
                    for col in range(self.index_col_position[0], (self.index_col_position[1]+1)):
                        # 移除现有控件
                        old_widget = table.cellWidget(row, col)
                        if old_widget:
                            table.removeCellWidget(row, col)
                        
                        # 创建下拉框 - 可编辑，带搜索功能
                        combo = QComboBox()
                        combo.setEditable(True)
                        combo.addItem("")  # 添加空选项

                        combo.addItems(self.title_list) #将所有title放入index的选项中
                        print(f"self.title_list ={self.title_list}")
                        combo.setCurrentIndex(0)  # 默认选择空项
                        
                        # 设置自动补全功能
                        completer = QCompleter(self.title_list)
                        completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)  # 不区分大小写
                        completer.setFilterMode(Qt.MatchFlag.MatchContains)  # 包含匹配
                        combo.setCompleter(completer)
                        
                        # 设置只能选择列表中的值
                        def validate_input(combo=combo):
                            text = combo.currentText()
                            if text not in self.title_list:
                                # 如果输入不在选项中，重置为之前的值
                                index = combo.findText(text, Qt.MatchFlag.MatchExactly)
                                if index == -1:
                                    combo.setCurrentIndex(0)  # 重置为空选项
                                else:
                                    combo.setCurrentIndex(index)
                        
                        # 连接编辑完成信号
                        combo.lineEdit().editingFinished.connect(validate_input)
                        table.setCellWidget(row, col, combo)
            else:
                # 禁用表头行数并重置
                header_spin.setEnabled(False)
                header_spin.setValue(1)
                
                # 将下拉框转换为文本框
                for col in range(self.index_col_position[0], (self.index_col_position[1]+1)):
                    # 移除现有控件
                    old_widget = table.cellWidget(row, col)
                    if old_widget:
                        table.removeCellWidget(row, col)
                    
                    # 创建文本框
                    line_edit = QLineEdit()
                    line_edit.setValidator(UpperCaseValidator())
                    line_edit.setPlaceholderText("输入大写字母")
                    table.setCellWidget(row, col, line_edit)
        except Exception as e:
            self.logger.error(f"⚠️ 处理映射状态变更时发生错误: {e}", exc_info=True)
            # 在 UI 上通知用户发生了错误
            # QMessageBox.critical(self, "严重错误", f"处理失败: {e}\n请查看日志获取详情。")
        finally:
            # 健壮性改进 9: 状态重置的可靠性
            # 无论成功还是失败，都确保按钮状态被正确重置
            self.logger.info(f"第 {row} 行映射状态变更事件处理完毕。")
            self.button_up.setEnabled(0)
            self.button_down.setEnabled(0)
            self.button_log.setEnabled(0)

    def on_comparison_finished(self, complete_flag):   #线程完成的槽函数，当进度达到100%时或用户强制终止时发射信号调用
        self.set_button_status("开始处理")
        self.button_up.setEnabled(complete_flag == "success")
        self.button_down.setEnabled(complete_flag == "success")
        self.button_log.setEnabled(complete_flag == "success")
        self.logger.info(f"bool(complete_flag) = {(complete_flag)}")
        self.signal_list.disconnect_signals()
        # ExcelFileHandler.safe_close_wb(self.wb1)
        # ExcelFileHandler.safe_close_wb(self.wb2)

    def add_addItems_for_combo(self, row_number, table, column, Option_value_list):
        """给table的列添加选项值"""
        for row in range(0, row_number):
            sheet_combo = table.cellWidget(row, column)
            sheet_combo.clear()
            sheet_combo.addItems([""] + Option_value_list)
    
    def get_file_output_path_byFilepath(self, file_path):
        # 处理文件路径和输出路径
        file_name, file_ext = os.path.splitext(os.path.basename(file_path))
        # 处理输出文件扩展名：CSV文件默认转为XLSX，其他格式保留原扩展名
        # if file_ext.lower() == '.csv':
        #     output_ext = '.xlsx'
        # else:
        #     output_ext = file_ext  # 保留原扩展名（如.xlsx、.xlsm等）
        output_ext = '.xlsm'

        # 构建完整输出路径
        outputfile_path = os.path.join(output_path, f"{file_name}-compare{output_ext}")
        return outputfile_path

    def browse_file(self, selector):
        """浏览文件对话框"""
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "选择文件",
            "",
            "Excel文件 (*.xlsx *.xls *.xlsm *.csv)"
        )
        
        if file_path:
            try:
                wb, error_msg = ExcelFileHandler.open_file(file_path, True)
                if wb is None:
                    self.logger.info(f"ValueError({error_msg})")
                    # selector.set_file_path("")
                    # if selector == self.file1_selector:
                    #     ExcelFileHandler.safe_close_wb(self.wb1)
                    # elif selector == self.file2_selector:
                    #     ExcelFileHandler.safe_close_wb(self.wb2)
                    # else:
                    #     pass
                    
                    ValueError(error_msg)
                    
                self.logger.info(f"wb.sheetnames = {wb.sheetnames}")
                selector.set_file_path(file_path)
                if selector == self.file1_selector:
                    self.wb1 = wb
                    self.add_addItems_for_combo(self.table_row_number, self.Compare_Config_table, 0, self.wb1.sheetnames)
                    # 处理文件路径和输出路径
                    self.output_file_path1 = self.get_file_output_path_byFilepath(file_path)
                elif selector == self.file2_selector:
                    self.wb2 = wb
                    self.add_addItems_for_combo(self.table_row_number, self.Compare_Config_table, 1, self.wb2.sheetnames)
                    self.output_file_path2 = self.get_file_output_path_byFilepath(file_path)
                else:
                    pass
            except Exception as e:
                self.current_task_edit.appendPlainText(f"无法打开文件: {file_path}\n{str(e)}")
                self.logger.info(f"无法打开文件: {file_path}\n{str(e)}")
                error = f"无法打开文件: {file_path}\n{str(e)}"
                QMessageBox.warning(self, "处理失败", error)
                return 0
        
        self.button_up.setEnabled(0)
        self.button_down.setEnabled(0)
        self.button_log.setEnabled(0)

    def check_files_selected(self):
        """检查文件是否都已选择"""
        file1_selected = bool(self.file1_selector.get_file_path())
        file2_selected = bool(self.file2_selector.get_file_path())
        self.start_btn.setEnabled(file1_selected and file2_selected)


    def start_comparison(self):
        """开始/停止对比处理"""
        # 创建线程来执行文件打开和对比操作
        if self.start_flag:
            if self.start_processing():
                self.set_button_status("停止处理")
                self.progress_bar.setValue(0)
                self.button_up.setEnabled(0)
                self.button_down.setEnabled(0)
                self.button_log.setEnabled(0)
                self.current_task_edit.clear()
            else:
                pass
        else:
            self.processor.stop()
            self.processor.wait()  # 等待线程结束（可选）
            self.set_button_status("开始处理")

    def set_button_status(self, status):
        """设置按钮状态"""
        if status == "停止处理":
            self.start_flag = False
            self.start_btn.setEnabled(False)
            self.start_btn.setText("停止处理")
            self.start_btn.setEnabled(True)
            self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno}, Button set to Stop Button.")
        elif status == "开始处理":
            self.start_flag = True
            self.start_btn.setEnabled(False)
            self.start_btn.setText("开始处理")
            self.start_btn.setEnabled(True)
            self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno}, set to Start Button.")
        else:
            self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno}, set_button_status status input error, Start or Stop?")
            return 0
        return 1

    def start_processing(self):
        """开始处理数据"""
        FileHandler.delete_file(error_info_path)
        current_tab = self.tab_widget.currentWidget()
        current_table = None
        if current_tab == self.Compare_Config:
            current_table = self.Compare_Config_table
        
        if not current_table:
            error = "无法确定当前配置表格"
            QMessageBox.critical(self, "处理失败", error)
            return 0
        self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno} start_processing")
        
        # 收集配置数据
        config_data = []
        for row in range(0, self.table_row_number):
            row_data = []
            for col in range(self.table_column_number):
                widget = current_table.cellWidget(row, col)
                if widget:
                    if isinstance(widget, QComboBox):
                        row_data.append(widget.currentText())
                    elif isinstance(widget, QLineEdit):
                        row_data.append(widget.text())
                    elif isinstance(widget, QSpinBox):
                        row_data.append(widget.value())
                else:
                    row_data.append("")
            config_data.append(row_data)
        self.logger.info(f"当前行数为：{inspect.currentframe().f_lineno} start_processing")
        
        # 验证必要字段
        valid = False
        unique_values1 = []
        unique_values2 = []
        for row in config_data:
            if row[0] and row[1]:  # 两个sheet名称都有值
                unique_values1.append(row[0])
                unique_values2.append(row[1])
                if row[self.mapping_option] == 'Y':  # mapping模式
                    # 检查是否选择了有效的选项（非空）
                    if any(row[self.index_col_position[0]:(self.index_col_position[1]+1)]) and row[self.title_rows] > 0:
                        valid = True
                    else:
                        valid = False
                        break
                else:  # no mapping模式
                    # if any(row[2:5]):
                    #     valid = True
                    valid = True
        counter1 = Counter(unique_values1)
        duplicates1 = {element: count for element, count in counter1.items() if count > 1}
        counter2 = Counter(unique_values2)
        duplicates2 = {element: count for element, count in counter2.items() if count > 1}
        if duplicates1:
            error = f"文件1-sheet列中存在重复元素 {duplicates1} "
            QMessageBox.critical(self, "处理失败", error)
            return 0
        if duplicates2:
            error = f"文件2-sheet列中存在重复元素 {duplicates2} "
            QMessageBox.critical(self, "处理失败", error)
            return 0
        self.logger.info(f"config_data = {config_data}")
        if not valid:
            error = textwrap.dedent('''
                请确保至少一行配置完整:
                - 选择两个sheet名称
                - 至少一个索引列/数据列
                - 如果是mapping模式，表头行数需大于0
                '''
            )
            QMessageBox.critical(self, "⚠️ 配置错误", error)
            return 0
        
        # 显示进度条
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.result_text_edit.setText("处理中...")
        self.start_btn.setEnabled(False)
        
        # 创建并启动处理线程
        self.processor = DataProcessor(
            self.file1_selector.get_file_path(),
            self.file2_selector.get_file_path(),
            config_data,
            self.signal_list
        )
        
        self.signal_list.progress_updated.connect(self.update_progress)
        self.signal_list.result_text_edit.connect(self.show_result)
        self.signal_list.error_occurred.connect(self.show_error)
        self.signal_list.comparison_finished.connect(self.on_comparison_finished)
        self.signal_list.progress_current_task.connect(self.current_task_edit.appendPlainText)
        # 将信号连接到日志记录方法
        # self.signal_list.progress_current_task.connect(self.logger.info)
        # self.signal_list.output_logger.connect(self.log)
        # 处理器完成信号连接到处理完成回调
        self.processor.finished.connect(self.processing_finished)
        self.processor.start()
        return 1

    # def log_info(self, message):
    #     """记录信息日志"""
    #     self.logger.info(message)

    def log(self, message):
        """记录日志"""
        # self.logger.info(message)
        print(message)
        
        
    def update_progress(self, value):
        """更新进度条"""
        self.progress_bar.setValue(value)

    def show_result(self, result):
        """显示处理结果"""
        self.result_text_edit.setText(result)

    def show_error(self, type, error, sub_thread):
        """显示错误信息"""
        type = type.lower()
        print(f"收到show_error type={type} 信号, error={error}")
        # time.sleep(1)  # 确保消息框在文本更新后显示
        if type == "warning":
            self.result_text_edit.setHtml(f"<font color='orange'>{error}</font>")
            QMessageBox.warning(self, "处理警告", error)
        elif type == "info":
            self.result_text_edit.setHtml(f"<font color='blue'>{error}</font>")
            QMessageBox.information(self, "处理信息", error)
        elif type == "success":
            # self.result_text_edit.setHtml(f"<font color='green'>{error}</font>")
            QMessageBox.information(self, "处理成功", error)
        elif type == "question":
            self.result_text_edit.setHtml(f"<font color='purple'>{error}</font>")
            # 保存失败，询问是否重试
            reply = QMessageBox.question(
                None, "保存失败", 
                f"保存失败！\n错误原因：{error}\n\n是否重试？",
                QMessageBox.Yes | QMessageBox.No,  # 提供Yes/No选项
                QMessageBox.Yes  # 默认焦点在Yes按钮
            )
            
            # 返回用户选择结果（True=重试，False=取消）
            if sub_thread:
                sub_thread.return_value = reply == QMessageBox.Yes
                sub_thread.quit()
        else:
            # 其他类型的错误，显示为红色
            self.result_text_edit.setHtml(f"<font color='red'>{error}</font>")
            QMessageBox.critical(self, "处理错误", error)
        self.logger.info(f"信息类型: {type} : {error}")
    def processing_finished(self):
        """处理完成后的清理工作"""
        self.start_btn.setEnabled(True)
    
    def get_combo_all_options(self, sheet_combo):
        # 获取所有选项
        all_items = []
        for i in range(sheet_combo.count()):
            item_text = sheet_combo.itemText(i)
            all_items.append(item_text)
        return all_items
    
    def closeEvent(self, event):
        """窗口关闭时，确保日志线程正常关闭"""
        print("窗口关闭时，主动关闭日志线程")
        if self.wb1:
            ExcelFileHandler.safe_close_wb(self.wb1)
        print("ExcelFileHandler.safe_close_wb(self.wb1)")
        if self.wb2:
            ExcelFileHandler.safe_close_wb(self.wb2)
        print("ExcelFileHandler.safe_close_wb(self.wb2)")
        # 关闭后台日志线程
        self.logger.shutdown()

def setup_window_geometry(window, window_width, window_height):
    """将窗口居中显示（PySide6 兼容版）"""
    # 获取主屏幕
    screen = QGuiApplication.primaryScreen()
    screen_geometry = screen.geometry()  # 屏幕尺寸
    
    # 计算居中坐标（水平方向距左400px，垂直方向居中）
    x = (screen_geometry.width() - window_width) // 2 # 水平方向固定偏移
    y = 100
    
    # 应用窗口位置和大小
    window.setGeometry(x, y, window_width, window_height)

def resource_path(relative_path):
    """获取资源的绝对路径（处理打包前后的路径差异）"""
    if getattr(sys, 'frozen', False):  # 判断程序是否被打包
        # Nuitka 打包后，sys.executable 指向 .exe 文件
        base_path = os.path.dirname(sys.executable)
    else:
        # 开发阶段，使用当前脚本所在目录
        base_path = os.path.dirname(os.path.abspath(__file__))
    
    # 拼接资源路径（注意使用 os.path.join 确保跨平台兼容）
    return os.path.join(base_path, relative_path)  

class InitialScreen(QWidget):
    global Global_Logger
    def __init__(self, main_window, parent=None):
        super().__init__(parent)
        self.setup_ui()
        self.main_window = main_window
        self.logger = Global_Logger
        
        # 加载背景图片（使用修复后的图片路径）
        self.background_pixmap = QPixmap(resource_path("ICO/GUI_ICO2.png"))
        if self.background_pixmap.isNull():
            # 尝试加载原始图片（如果修复后的图片不存在）
            self.background_pixmap = QPixmap(resource_path("ICO/GUI_ICO2.png"))
            if self.background_pixmap.isNull():
                self.logger.info("警告：背景图片加载失败")
    
    def setup_ui(self):
        # 设置窗口标题和大小
        self.setWindowTitle("欢迎使用")
        self.resize(800, 600)
        
        # 创建垂直布局
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)  # 去除边距
        layout.setSpacing(0)
        
        # 创建一个用于放置按钮的容器（透明）
        button_container = QWidget()
        button_container.setStyleSheet("background-color: transparent;")
        button_layout = QVBoxLayout(button_container)
        button_layout.setAlignment(Qt.AlignBottom | Qt.AlignHCenter)  # 底部中央
        button_layout.setContentsMargins(0, 0, 0, 100)  # 底部边距
        
        # 创建开始按钮
        start_button = QPushButton("开始探索")
        start_button.setMinimumSize(200, 60)  # 增大按钮尺寸，更符合苹果风格
        start_button.setStyleSheet("""
                    QPushButton {
                        background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                                stop:0 rgba(148, 217, 255, 0.95),
                                                stop:1 #007AFF);
                        color: white;
                        border-radius: 16px;
                        font-family: "SF Pro Text";
                        font-size: 25px;
                        font-weight: 800;
                        padding: 16px 32px;
                        border: none;
                        box-shadow: 0 4px 12px rgba(0, 122, 255, 0.2);
                    }
                    QPushButton:hover {
                        background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                                stop:0 rgba(180, 228, 255, 0.98),
                                                stop:1 #0066CC);
                        box-shadow: 0 8px 16px rgba(0, 122, 255, 0.3);
                    }
                    QPushButton:pressed {
                        background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                                stop:0 rgba(100, 180, 255, 0.9),
                                                stop:1 #005299);
                        box-shadow: 0 2px 6px rgba(0, 122, 255, 0.1);
                    }
        """)
        # 将按钮添加到容器布局
        button_layout.addWidget(start_button)
        
        # 将按钮容器添加到主布局
        layout.addWidget(button_container)
        
        # 设置按钮点击事件
        start_button.clicked.connect(self.on_start_clicked)
    
    def paintEvent(self, event):
        """重写绘制事件，绘制背景图片（避免样式表中的图片路径问题）"""
        if not self.background_pixmap.isNull():
            painter = QPainter(self)
            # 缩放图片以覆盖整个窗口（保持宽高比，可能裁剪）
            scaled_pixmap = self.background_pixmap.scaled(
                self.size(), Qt.KeepAspectRatioByExpanding, Qt.SmoothTransformation
            )
            # 居中绘制图片
            x = (self.width() - scaled_pixmap.width()) // 2
            y = (self.height() - scaled_pixmap.height()) // 2
            painter.drawPixmap(x, y, scaled_pixmap)
        else:
            # 图片加载失败时，绘制灰色背景
            painter = QPainter(self)
            painter.fillRect(self.rect(), Qt.gray)
            # 添加错误文本提示
            error_label = QLabel("背景图片加载失败", self)
            error_label.setAlignment(Qt.AlignCenter)
            error_label.setStyleSheet("color: white; font-size: 16px;")
            error_label.setGeometry(0, 0, self.width(), self.height())
    @staticmethod
    def license_verify(license_file_path):
        print("开始许可证验证")
        verify_app = DeviceIDLicenseVerify(license_file_path)
        if not verify_app.verify_license():
            print("=" * 40)
            print("授权验证失败，程序无法继续运行。")
            print("请联系开发者获取有效的授权文件。")
            sys.exit(1)
            return 0
        
        # 授权通过，运行主程序
        print("=" * 40)
        print("Hello World!")
        print("这是一个经过授权的程序。")
        print("=" * 40)
        return 1
    
    def on_start_clicked(self):
        global license_file_path
        # 点击按钮后，显示主界面并关闭当前界面
        # 验证签名
        if self.license_verify(license_file_path):
            # 打开主窗口
            self.main_window.show()
        
        # 关闭初始化窗口
        self.close()
        
    def closeEvent(self, event):
        """窗口关闭时，主动关闭日志线程"""
        # self.logger.shutdown()  # 关键：显式关闭日志线程
        event.accept()


"""程序入口点：初始化应用程序并启动事件循环"""
try:
    # 初始化 Qt 应用程序实例，处理命令行参数
    app = QApplication(sys.argv)
    app.aboutToQuit.connect(lambda: FileHandler.delete_all_files_in_dir(TEMP_DIR))  # 退出时删除临时文件夹内容
    # 设置应用程序样式为 Fusion（跨平台统一风格，更现代）
    app.setStyle("Fusion")

    # 设置全局字体为 Segoe UI（Windows 默认字体），大小为 10 磅
    # 确保界面文字在不同系统上显示一致
    font = QFont("Segoe UI", 10)
    app.setFont(font)

    # 创建主窗口实例（DataProcessingTool 类应继承自 QMainWindow 或 QWidget）
    print("创建主窗口实例")
    window = DataProcessingTool()
    if EnableSignatureVerify:
        # 显示初始界面并进行许可证验证
        initial_screen = InitialScreen(window)
        initial_screen.show()
        InitialScreen.license_verify(license_file_path)
    
    else:
        # 进入 Qt 应用程序的事件循环，等待用户交互或系统事件
        print("show")
        window.show()   
    
    # 初始化界面元素（如表格、下拉框等），准备好接受用户输入
    print("init_ui")
    window.init_ui()
    print("restore_data")
    window.restore_data()
    # 确保应用程序退出时返回正确的状态码
    sys.exit(app.exec())

except Exception as e:
    # 捕获应用程序启动过程中的任何异常（如导入错误、初始化失败）
    # 将异常信息写入错误日志文件（即使程序崩溃也能追踪问题）
    with open(error_info_path, 'w', encoding='utf-8') as f:
        f.write(f'错误：{str(e)}\n')
        f.write(traceback.format_exc())