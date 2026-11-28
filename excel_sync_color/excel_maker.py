# excel_maker.py
import os
import shutil
import time
import pythoncom
import pywintypes
import win32com.client as win32
from .vba_config import FULL_VBA_CODE, BTN_CONFIG
from FileHandler import FileHandler



class ExcelSyncColorMaker:
    def __init__(self):
        self.workbook = None
        
    def add_macro_to_excel(self, file_path: str, sheet_name_list, save_xlsm_path: str, excel_app=None):
        """
        对外统一入口：传入文件路径+工作表名，自动添加宏与按钮
        :param file_path: 原始xlsx文件完整路径
        :param sheet_name: 需要添加按钮的工作表名称
        :param save_xlsm_path: 输出带宏文件路径，后缀必须 .xlsm
        """
        
        if isinstance(sheet_name_list, str):
            sheet_name_list = [sheet_name_list]
        if not save_xlsm_path.lower().endswith(".xlsm"):
            raise ValueError("输出文件必须为 .xlsm 格式，xlsx无法存储VBA宏")
        
        local_excel = excel_app
        if local_excel is None:
            """
            :兼容模式：自己新建
            :CoInitialize` → 创建 `Excel.Application` → `Workbooks.Open()
            :也就是 load workbook /open）→ 读写、注入 VBA、保存、Close、Quit，。
            :整套流程都必须放在**同一个线程**里
            """
            pythoncom.CoInitialize()
            local_excel = win32.DispatchEx("Excel.Application")
            local_excel.DisplayAlerts = False
            local_excel.Visible = False
            local_excel.ScreenUpdating = False
            local_excel.EnableEvents = False
            # local_excel.Calculation = -4135
            local_excel.AskToUpdateLinks = False
        
        abs_file_path = os.path.abspath(file_path)
        abs_save_xlsm_path = os.path.abspath(save_xlsm_path)
        out_dir = os.path.dirname(abs_save_xlsm_path)
        if not os.path.isdir(out_dir):
            os.makedirs(out_dir, exist_ok=True)

        # 临时文件地址：输出xlsm
        tmp_xlsm_path = FileHandler.get_system_temp_xlsm()
        
        wb = None
        target_sheet = None
        try:

            print(f"原始源文件：{abs_file_path}")
            print(f"临时xlsm输出：{tmp_xlsm_path}")
            print(f"最终目标：{abs_save_xlsm_path}")

            # 【重点】打开本地临时副本，不再直接打开OneDrive路径
            wb = local_excel.Workbooks.Open(Filename=abs_file_path)
            self.workbook = wb

            vb_proj = wb.VBProject
            if vb_proj is None:
                raise RuntimeError(
                    "无法获取VBA工程！请打开Excel：文件→选项→信任中心→信任中心设置→宏设置，勾选【信任访问VBA工程对象模型】\n"
                    "同时确认Python(pywin32)和Excel同为32位/同为64位"
                )

            self._remove_old_vba()
            self._inject_vba()

            index = 0
            for sheet_name in sheet_name_list:
                try:
                    target_sheet = wb.Worksheets(sheet_name)
                except Exception:
                    err = f"工作表【{sheet_name}】不存在，请检查名称"
                    return False, err
                self._remove_old_button(target_sheet)
                self._add_button(target_sheet, index)
                index += 1

            wb.SaveAs(Filename=tmp_xlsm_path, FileFormat=52)
            print(f"✅ 临时xlsm写入完成")
            
            # time.sleep(0.6)
            # 复制到用户最终OneDrive路径
            shutil.copy2(tmp_xlsm_path, abs_save_xlsm_path)
            print(f"✅ 文件已复制到目标路径：{abs_save_xlsm_path}")
        except pywintypes.com_error as e:
            err = (
                f'===== COM完整异常 =====\n'
                f'hresult: {e.hresult}\n'
                f'strerror: {e.strerror}\n'
                f'excepinfo: {e.excepinfo}\n'
            )
            print(err)
            return False, err
        except Exception as err:
            # 重点：在这里判断，这个异常是不是com_error
            if isinstance(err, pywintypes.com_error):
                e = err
                raw_detail = ""
                if e.excepinfo is not None and len(e.excepinfo) >= 3:
                    raw_detail = e.excepinfo[2]
                err_msg = (
                    f'===== 包装后的COM异常 =====\n'
                    f'hresult: {e.hresult}\n'
                    f'strerror: {e.strerror}\n'
                    f'excepinfo: {e.excepinfo}\n'
                    f'【Excel原生提示】: {raw_detail}\n'
                    f'repr(e): {repr(e)}'
                )
            else:
                import traceback
                tb = traceback.format_exc()
                err_msg = f"添加宏失败：{str(err)}\n堆栈：\n{tb}"
            print(err_msg)
            return False, err_msg
        
        finally:
            if wb is not None:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
            if excel_app is None:
                try:
                    local_excel.Quit()
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
      
            # pythoncom.CoUninitialize()
            # 清理临时文件
            try:
                os.remove(tmp_xlsm_path)
            except Exception:
                pass
        return True, None
    
    # ---------------------- 内部私有方法 ----------------------
    def _inject_vba(self) -> None:
        """注入全套VBA同步宏代码"""
        vba_project = self.workbook.VBProject
        code_mod = vba_project.VBComponents.Add(1)
        code_mod.Name = "Module_SyncColor"
        code_mod.CodeModule.AddFromString(FULL_VBA_CODE)

    def _remove_old_vba(self) -> None:
        """删除旧同名VBA模块"""
        try:
            vba_project = self.workbook.VBProject
            for comp in vba_project.VBComponents:
                if comp.Name == "Module_SyncColor":
                    vba_project.VBComponents.Remove(comp)
                    break
        except Exception:
            pass

    def _add_button(self, ws, index):
        """在指定工作表创建表单按钮"""
        left_range = ws.Range(BTN_CONFIG["left_cell"])
        btn_shape = ws.Shapes.AddFormControl(
            Type=0,
            Left=left_range.Left,
            Top=left_range.Top,
            Width=BTN_CONFIG["width"],
            Height=BTN_CONFIG["height"]
        )
        btn_shape.Name = BTN_CONFIG["name"]+str(index)
        print(f"btn_shape.Name = {btn_shape.Name}")
        btn_shape.OnAction = BTN_CONFIG["bind_macro"]
        # 调用VBA修改按钮文字，规避win32com文本属性报错
        # self.workbook.Application.Run(BTN_CONFIG["text_macro"])
        txt = btn_shape.TextFrame.Characters()
        txt.Text = "同步本行颜色与文字"

    def _remove_old_button(self, ws):
        """删除工作表内旧的同步按钮"""
        try:
            for shp in ws.Shapes:
                if shp.Name == BTN_CONFIG["name"]:
                    shp.Delete()
                    break
        except Exception:
            pass
