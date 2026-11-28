import os
import sys
import shutil
import tempfile
import time
import logging
import subprocess
from typing import List, Optional, Union
from pathlib import Path
from logging.handlers import RotatingFileHandler


class FileHandler:
    """文件操作工具类，封装常见的文件读写、管理功能"""
    
    def __init__(self, logger, verbose=False):
        """初始化Excel文件打开器"""
        self.logger = logger
        self.verbose = verbose
        # self.logger = self._setup_logger()
        self.excel_valid_extensions = ['.xlsx', '.xls', '.xlsm', '.xlsb', '.csv']
        self.text_valid_extensions = (
            '.txt', '.md', '.csv', '.log', '.py', 
            '.html', '.css', '.js', '.json', '.xml'
        )
        
    # def _setup_logger(self):
    #     """配置日志器（包含文件输出）"""
    #     logger = logging.getLogger("DataProcessor")
    #     logger.setLevel(logging.DEBUG)
        
    #     if logger.handlers:  # 避免重复添加处理器
    #         return logger
        
    #     # 日志格式：时间 - 级别 - 模块:行号 - 消息
    #     formatter = logging.Formatter(
    #         "%(asctime)s - %(levelname)s - %(module)s:%(lineno)d - %(message)s",
    #         datefmt="%Y-%m-%d %H:%M:%S"
    #     )
        
    #     # 创建日志文件夹
    #     log_dir = os.path.dirname(self.log_file_path)
    #     log_file_name = os.path.basename(self.log_file_path)
    #     os.makedirs(log_dir, exist_ok=True)
    #     log_file = os.path.join(log_dir, log_file_name)
    #     print(f"log_file = {log_file}")

        
    #     # 文件处理器（日志写入文件，支持轮转）
    #     file_handler = RotatingFileHandler(
    #         log_file,
    #         maxBytes=3*1024*1024,  # 3MB 一个文件
    #         backupCount=3,         # 保留3个备份
    #         encoding="utf-8"
    #     )
    #     file_handler.setLevel(logging.DEBUG)
    #     file_handler.setFormatter(formatter)
        
    #     # 控制台处理器（同时在控制台输出）
    #     console_handler = logging.StreamHandler()
    #     console_handler.setLevel(logging.INFO)  # 控制台只显示INFO及以上
    #     console_handler.setFormatter(formatter)
        
    #     logger.addHandler(file_handler)
    #     logger.addHandler(console_handler)
    #     return logger

    def validate_file_path(self, file_path, format):
        """验证文件路径是否有效"""
        path = Path(file_path)
        
        # 检查路径是否存在
        if not path.exists():
            raise FileNotFoundError(f"文件不存在: {file_path}")
        
        # 检查是否为文件
        if not path.is_file():
            raise ValueError(f"路径不是文件: {file_path}")
        
        # 检查文件扩展名是否为Excel格式
        if format == "text":
            if path.suffix.lower() not in self.text_valid_extensions:
                raise ValueError(f"文件不是Text格式: {path.suffix}")
            
        elif format == "excel":
            if path.suffix.lower() not in self.excel_valid_extensions:
                raise ValueError(f"文件不是Excel格式: {path.suffix}")
        
        return path
    
    @staticmethod
    def create_text_file(file_path: str, content: str = "", encoding: str = "utf-8") -> bool:
        """
        创建新文件（若已存在则覆盖）
        :param file_path: 文件路径
        :param content: 初始内容（默认空）
        :param encoding: 编码格式
        :return: 操作是否成功
        """
        try:
            # 确保父目录存在
            dir_path = os.path.dirname(file_path)
            if dir_path and not os.path.exists(dir_path):
                os.makedirs(dir_path, exist_ok=True)
            
            with open(file_path, "w", encoding=encoding) as f:
                f.write(content)
            return True
        except Exception as e:
            print(f"创建文件失败: {e}")
            return False

    @staticmethod
    def read_text_file(file_path: str, encoding: str = "utf-8", is_binary: bool = False) -> Union[str, bytes, None]:
        """
        读取文件内容
        :param file_path: 文件路径
        :param encoding: 编码格式（文本文件用）
        :param is_binary: 是否为二进制文件
        :return: 文件内容（文本返回str，二进制返回bytes，失败返回None）
        """
        try:
            mode = "rb" if is_binary else "r"
            with open(file_path, mode, encoding=encoding if not is_binary else None) as f:
                return f.read()
        except Exception as e:
            print(f"读取文件失败: {e}")
            return None

    @staticmethod
    def append_text_content(file_path: str, content: str, encoding: str = "utf-8") -> bool:
        """
        向文件追加内容（文本文件）
        :param file_path: 文件路径
        :param content: 追加的内容
        :param encoding: 编码格式
        :return: 操作是否成功
        """
        try:
            with open(file_path, "a", encoding=encoding) as f:
                f.write(content)
            return True
        except Exception as e:
            print(f"追加内容失败: {e}")
            return False

    @staticmethod
    def modify_text_line(file_path: str, line_num: int, new_content: str, encoding: str = "utf-8") -> bool:
        """
        修改文件指定行（从1开始计数）
        :param file_path: 文件路径
        :param line_num: 行号（1-based）
        :param new_content: 新内容
        :param encoding: 编码格式
        :return: 操作是否成功
        """
        if line_num < 1:
            print("行号必须大于等于1")
            return False
        
        content = FileHandler.read_text_file(file_path, encoding)
        if content is None:
            return False
        
        lines = content.splitlines()
        if line_num > len(lines):
            print(f"行号超出范围（最大行号: {len(lines)}）")
            return False
        
        # 保持原换行符风格（默认添加\n）
        lines[line_num - 1] = new_content
        return FileHandler.create_text_file(file_path, "\n".join(lines), encoding)

    @staticmethod
    def delete_file(file_path: str) -> bool:
        """
        删除文件
        :param file_path: 文件路径
        :return: 操作是否成功
        """
        if not os.path.exists(file_path):
            print(f"文件不存在: {file_path}")
            return False
        
        try:
            os.remove(file_path)
            return True
        except Exception as e:
            print(f"删除文件失败: {e}")
            return False
    
    @staticmethod
    def delete_all_files_in_dir(target_dir: str, simulate: bool = False):
        """
        删除指定目录下的所有文件（保留子目录结构）
        :param target_dir: 目标目录路径
        :param simulate: 模拟删除（仅打印，不实际删除），默认False=实际删除
        :return: True=执行成功，False=目录不存在/执行失败
        """
        time.sleep(2)  # 确保所有文件操作完成，避免文件被占用导致删除失败
        # 1. 校验目录是否存在
        if not os.path.isdir(target_dir):
            error = f"❌ 目录不存在：{target_dir}"
            print(error)
            return False, error

        # 2. 遍历目录下所有内容
        deleted_count = 0
        for file_name in os.listdir(target_dir):
            file_path = os.path.join(target_dir, file_name)
            
            # 仅处理文件（跳过子目录）
            if os.path.isfile(file_path):
                try:
                    if simulate:
                        error = f"📝 模拟删除文件：{file_path}"
                        print(error)
                    else:
                        os.remove(file_path)  # 删除文件
                        print(f"✅ 已删除文件：{file_path}")
                    deleted_count += 1
                except Exception as e:
                    print(f"⚠️ 删除失败：{file_path}，错误：{e}")

        print(f"\n📊 执行完成：共扫描{len(os.listdir(target_dir))}个条目，尝试删除{deleted_count}个文件")
        return True, None
    @staticmethod
    def copy_file(src_path: str, dest_path: str, overwrite: bool = False) -> bool:
        """
        复制文件
        :param src_path: 源文件路径
        :param dest_path: 目标路径
        :param overwrite: 是否覆盖已存在文件
        :return: 操作是否成功
        """
        if not os.path.exists(src_path):
            print(f"源文件不存在: {src_path}")
            return False
        
        if os.path.exists(dest_path) and not overwrite:
            print(f"目标文件已存在: {dest_path}（未覆盖）")
            return False
        
        try:
            # 确保目标目录存在
            dest_dir = os.path.dirname(dest_path)
            if dest_dir and not os.path.exists(dest_dir):
                os.makedirs(dest_dir, exist_ok=True)
            
            shutil.copy2(src_path, dest_path)  # 保留元数据
            return True
        except Exception as e:
            print(f"复制文件失败: {e}")
            return False

    @staticmethod
    def move_file(src_path: str, dest_path: str, overwrite: bool = False) -> bool:
        """
        移动文件
        :param src_path: 源文件路径
        :param dest_path: 目标路径
        :param overwrite: 是否覆盖已存在文件
        :return: 操作是否成功
        """
        if not os.path.exists(src_path):
            print(f"源文件不存在: {src_path}")
            return False
        
        if os.path.exists(dest_path):
            if overwrite:
                os.remove(dest_path)
            else:
                print(f"目标文件已存在: {dest_path}（未移动）")
                return False
        
        try:
            # 确保目标目录存在
            dest_dir = os.path.dirname(dest_path)
            if dest_dir and not os.path.exists(dest_dir):
                os.makedirs(dest_dir, exist_ok=True)
            
            shutil.move(src_path, dest_path)
            return True
        except Exception as e:
            print(f"移动文件失败: {e}")
            return False

    @staticmethod
    def get_file_info(file_path: str) -> Optional[dict]:
        """
        获取文件基本信息
        :param file_path: 文件路径
        :return: 包含文件信息的字典（不存在返回None）
        """
        if not os.path.exists(file_path):
            return None
        
        try:
            stat = os.stat(file_path)
            return {
                "size": stat.st_size,  # 大小（字节）
                "create_time": stat.st_ctime,  # 创建时间（时间戳）
                "modify_time": stat.st_mtime,  # 修改时间（时间戳）
                "is_file": os.path.isfile(file_path)
            }
        except Exception as e:
            print(f"获取文件信息失败: {e}")
            return None

    def _detect_os(self) -> str:
        """检测        检测当前操作系统
        返回:
            str: 操作系统类型（'windows'、'macos' 或 'linux'）
        """
        if sys.platform.startswith('win32'):
            return 'windows'
        elif sys.platform.startswith('darwin'):
            return 'macos'
        elif sys.platform.startswith(('linux', 'freebsd', 'openbsd')):
            return 'linux'
        else:
            return 'unknown'
    
    def open_text_file(self, file_path: str) -> bool:
        """
        使用系统默认应用打开文件
        参数:
            file_path: 文件路径
            check_text: 是否仅允许打开文本文件
        返回:
            bool: 操作是否成功
        """
        # 初始化文件打开器，自动识别当前操作系统
        self.os_type = self._detect_os()
        

        try:
            self.validate_file_path(file_path, "text")
            # 根据不同操作系统执行打开命令
            if self.os_type == 'windows':
                os.startfile(file_path)  # Windows 特有方法
            elif self.os_type == 'macos':
                subprocess.run(['open', file_path], check=True)
            elif self.os_type == 'linux':
                subprocess.run(['xdg-open', file_path], check=True)
            else:
                print(f"错误：不支持的操作系统 - {sys.platform}")
                error = f"错误：不支持的操作系统 - {sys.platform}"
                return False, error


            print(f"成功打开Text文件: {file_path}")
            error = f"成功打开Text文件: {file_path}"
            return True, error


        except Exception as e:
            print(f"打开文件失败：{str(e)}")
            error = f"打开文件失败：{str(e)}"
            return False, error
        
    def open_excel_file(self, file_path):
        """使用默认Excel应用打开文件"""
        try:
            # 验证文件路径
            file_path = self.validate_file_path(file_path, "excel")
            
            # 检查操作系统
            if not sys.platform.startswith('win'):
                raise OSError("此功能仅适用于Windows系统")
                
            # 规范化文件路径
            normalized_path = os.path.normpath(file_path)
            
            # 尝试打开文件
            os.startfile(normalized_path)
            error = f"成功打开Excel文件: {file_path}"
            print(error)
            return True, error
            
        except (FileNotFoundError, ValueError, OSError) as e:
            print(f"文件打开发生错误: {e}")
            error = f"文件打开发生错误: {e}"
            return False, error
        except Exception as e:
            print(f"文件打开时发生未知错误: {e}")
            error = f"文件打开时发生未知错误: {e}"
            return False, error
        
    @staticmethod
    def clear_text_file(file_path: str, encoding: str = "utf-8") -> bool:
        """
        清空文本文件内容（保留文件本身）
        :param file_path: 目标文件路径
        :param encoding: 编码格式（默认utf-8）
        :return: 操作是否成功
        """
        try:
            # 检查文件是否存在（不存在则视为失败，避免误创建空文件）
            if not os.path.exists(file_path):
                print(f"清空失败：文件不存在 - {file_path}")
                return False
            
            # 以写入模式打开文件并写入空内容（覆盖原有内容）
            with open(file_path, "w", encoding=encoding) as f:
                f.write("")  # 写入空字符串
            
            print(f"已清空文件内容：{file_path}")
            return True
        except PermissionError:
            print(f"清空失败：没有权限写入文件 - {file_path}")
            return False
        except Exception as e:
            print(f"清空文件时发生错误：{str(e)}")
            return False
        
                
    def get_system_temp_xlsx() -> str:
        """在系统temp目录生成一个xlsx临时文件路径"""
        fd, path = tempfile.mkstemp(suffix=".xlsx")
        os.close(fd)
        return path

    def get_system_temp_xlsm() -> str:
        """在系统temp目录生成一个xlsm临时文件路径"""
        fd, path = tempfile.mkstemp(suffix=".xlsm")
        os.close(fd)
        return path
    
    def get_system_temp_dir() -> str:
        """
        临时目录：C:/Users/peter.li/AppData/Local/Temp
        """
        return tempfile.gettempdir()