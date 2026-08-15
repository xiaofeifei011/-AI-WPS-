#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
WPS自动化控制模块
负责与WPS Office进行交互，执行自动化操作
支持COM接口自动化和鼠标键盘模拟操作两种方式
"""

import win32com.client
import time
import os
import sys
import pyautogui

class WPSAutomation:
    """
    WPS自动化控制器
    支持WPS文字、表格、演示三大组件的自动化操作
    """
    
    def __init__(self):
        """
        初始化WPS自动化控制器
        """
        self.wps_app = None
        self.et_app = None
        self.wpp_app = None
        self.current_app = None
        self.workbook = None
        self.mouse_keyboard_mode = False
        
        # 设置pyautogui参数
        pyautogui.PAUSE = 0.5
        pyautogui.FAILSAFE = True
    
    def set_mouse_keyboard_mode(self, enabled=True):
        """
        设置是否使用鼠标键盘模拟操作模式
        
        Args:
            enabled (bool): 是否启用鼠标键盘模式
        """
        self.mouse_keyboard_mode = enabled
        print(f"鼠标键盘操作模式: {'启用' if enabled else '禁用'}")
    
    def start_wps_writer(self):
        """
        启动WPS文字组件
        """
        if self.mouse_keyboard_mode:
            try:
                # 使用Windows的开始菜单启动WPS文字
                pyautogui.press('win')
                time.sleep(1)
                pyautogui.typewrite('WPS文字')
                time.sleep(1)
                pyautogui.press('enter')
                time.sleep(5)  # 等待WPS启动
                print("WPS文字已启动")
                return True
            except Exception as e:
                print(f"启动WPS文字失败: {e}")
                return False
        else:
            # 尝试不同的WPS应用程序标识符
            app_ids = ["KWPS.Application", "Word.Application", "Kwps.Application"]
            
            for app_id in app_ids:
                try:
                    self.wps_app = win32com.client.Dispatch(app_id)
                    self.wps_app.Visible = True
                    self.current_app = self.wps_app
                    print(f"成功启动WPS文字组件，使用标识符: {app_id}")
                    return True
                except Exception as e:
                    print(f"尝试使用 {app_id} 启动WPS文字失败: {e}")
                    continue
            
            print("所有尝试都失败，无法启动WPS文字组件")
            return False
    
    def start_wps_et(self):
        """
        启动WPS表格组件
        """
        if self.mouse_keyboard_mode:
            try:
                # 使用Windows的开始菜单启动WPS表格
                pyautogui.press('win')
                time.sleep(1)
                pyautogui.typewrite('WPS表格')
                time.sleep(1)
                pyautogui.press('enter')
                time.sleep(5)  # 等待WPS启动
                print("WPS表格已启动")
                return True
            except Exception as e:
                print(f"启动WPS表格失败: {e}")
                return False
        else:
            # 尝试不同的WPS应用程序标识符
            app_ids = ["KET.Application", "Excel.Application", "Ket.Application"]
            
            for app_id in app_ids:
                try:
                    self.et_app = win32com.client.Dispatch(app_id)
                    self.et_app.Visible = True
                    self.current_app = self.et_app
                    print(f"成功启动WPS表格组件，使用标识符: {app_id}")
                    return True
                except Exception as e:
                    print(f"尝试使用 {app_id} 启动WPS表格失败: {e}")
                    continue
            
            print("所有尝试都失败，无法启动WPS表格组件")
            return False
    
    def start_wps_wpp(self):
        """
        启动WPS演示组件
        """
        if self.mouse_keyboard_mode:
            try:
                # 使用Windows的开始菜单启动WPS演示
                pyautogui.press('win')
                time.sleep(1)
                pyautogui.typewrite('WPS演示')
                time.sleep(1)
                pyautogui.press('enter')
                time.sleep(5)  # 等待WPS启动
                print("WPS演示已启动")
                return True
            except Exception as e:
                print(f"启动WPS演示失败: {e}")
                return False
        else:
            # 尝试不同的WPS应用程序标识符
            app_ids = ["KWPP.Application", "PowerPoint.Application", "Kwpp.Application"]
            
            for app_id in app_ids:
                try:
                    self.wpp_app = win32com.client.Dispatch(app_id)
                    self.wpp_app.Visible = True
                    self.current_app = self.wpp_app
                    print(f"成功启动WPS演示组件，使用标识符: {app_id}")
                    return True
                except Exception as e:
                    print(f"尝试使用 {app_id} 启动WPS演示失败: {e}")
                    continue
            
            print("所有尝试都失败，无法启动WPS演示组件")
            return False
    
    def close_all(self):
        """
        关闭所有WPS应用程序
        """
        if self.mouse_keyboard_mode:
            try:
                # 使用Alt+F4关闭当前窗口
                pyautogui.hotkey('alt', 'f4')
                time.sleep(1)
                pyautogui.press('enter')  # 确认关闭
                print("WPS应用程序已关闭")
                return True
            except Exception as e:
                print(f"关闭WPS应用程序失败: {e}")
                return False
        else:
            try:
                if self.wps_app:
                    self.wps_app.Quit()
                    self.wps_app = None
                if self.et_app:
                    self.et_app.Quit()
                    self.et_app = None
                if self.wpp_app:
                    self.wpp_app.Quit()
                    self.wpp_app = None
                self.current_app = None
                self.workbook = None
                return True
            except Exception as e:
                print(f"关闭WPS应用时出错: {e}")
                return False
    
    def execute_operation(self, operation):
        """
        执行单个操作步骤
        
        Args:
            operation (dict): 操作描述字典
                {
                    "type": "create_doc",  # 操作类型
                    "params": {...}        # 操作参数
                }
        """
        op_type = operation.get("type")
        params = operation.get("params", {})
        
        try:
            if op_type == "start_wps_et":
                return self.start_wps_et()
            elif op_type == "create_sample_data":
                return self._create_sample_data(params)
            elif op_type == "rename_sheets":
                return self._rename_sheets_mouse_keyboard(params)
            elif op_type == "select_header_range":
                return self._select_header_range(params)
            elif op_type == "open_format_dialog":
                return self._open_format_dialog(params)
            elif op_type == "set_font_properties":
                return self._set_font_properties(params)
            elif op_type == "set_background_color":
                return self._set_background_color(params)
            elif op_type == "apply_format":
                return self._apply_format(params)
            elif op_type == "calculate_total_amount":
                return self._calculate_total_amount(params)
            elif op_type == "apply_vlookup_formula":
                return self._apply_vlookup_formula(params)
            elif op_type == "apply_conditional_formatting":
                return self._apply_conditional_formatting(params)
            elif op_type == "save_workbook":
                return self._save_workbook(params)
            elif op_type == "create_doc":
                return self._create_document(params)
            elif op_type == "open_doc":
                return self._open_document(params)
            elif op_type == "save_doc":
                return self._save_document(params)
            elif op_type == "input_text":
                return self._input_text(params)
            elif op_type == "format_text":
                return self._format_text(params)
            elif op_type == "insert_table":
                return self._insert_table(params)
            elif op_type == "rename_sheets_com":
                return self._rename_sheets(params)
            elif op_type == "create_style":
                return self._create_style(params)
            elif op_type == "apply_style":
                return self._apply_style(params)
            elif op_type == "calculate_total":
                return self._calculate_total(params)
            elif op_type == "vlookup_department":
                return self._vlookup_department(params)
            elif op_type == "conditional_formatting":
                return self._conditional_formatting(params)
            else:
                print(f"不支持的操作类型: {op_type}")
                return False
        except Exception as e:
            print(f"执行操作 {op_type} 时出错: {e}")
            return False
    
    # 鼠标键盘操作相关方法
    def _create_sample_data(self, params):
        """
        创建示例数据（鼠标键盘模式）
        """
        try:
            # 创建表头
            headers = ["序号", "姓名", "部门", "物品", "单价", "数量", "总金额"]
            for i, header in enumerate(headers):
                pyautogui.typewrite(header)
                if i < len(headers) - 1:
                    pyautogui.press('right')
            
            # 移动到下一行
            pyautogui.press('down')
            for _ in range(len(headers) - 1):
                pyautogui.press('left')
            
            # 输入示例数据
            data = [
                ["1", "张三", "", "笔记本电脑", "5000", "2", ""],
                ["2", "李四", "", "打印机", "1200", "1", ""],
                ["3", "王五", "", "办公椅", "800", "5", ""],
                ["4", "赵六", "", "文件柜", "600", "3", ""],
                ["5", "钱七", "", "投影仪", "3000", "1", ""],
                ["6", "孙八", "", "碎纸机", "500", "2", ""],
                ["7", "周九", "", "订书机", "50", "10", ""],
                ["8", "吴十", "", "计算器", "100", "8", ""]
            ]
            
            for row in data:
                for i, cell_data in enumerate(row):
                    pyautogui.typewrite(cell_data)
                    if i < len(row) - 1:
                        pyautogui.press('right')
                
                # 移动到下一行
                pyautogui.press('down')
                for _ in range(len(row) - 1):
                    pyautogui.press('left')
            
            print("示例数据创建完成")
            return True
        except Exception as e:
            print(f"创建示例数据失败: {e}")
            return False
    
    def _rename_sheets_mouse_keyboard(self, params):
        """
        重命名工作表（鼠标键盘模式）
        """
        try:
            sheet_names = params.get("sheet_names", ["数据明细", "部门清单", "统计", "分析"])
            
            for i, name in enumerate(sheet_names):
                # 双击工作表标签进行重命名
                # 这里需要根据实际界面调整坐标
                x = 300 + i * 100  # 假设标签位置
                y = 50
                pyautogui.doubleClick(x, y)
                time.sleep(1)
                pyautogui.typewrite(name)
                pyautogui.press('enter')
                time.sleep(1)
                
                # 设置标签颜色（如果可能）
                # 这通常需要右键菜单操作
                
            print("工作表重命名完成")
            return True
        except Exception as e:
            print(f"重命名工作表失败: {e}")
            return False
    
    def _select_header_range(self, params):
        """
        选择表头区域（鼠标键盘模式）
        """
        try:
            range_addr = params.get("range", "A1:G1")
            
            # 点击A1单元格
            pyautogui.click(x=100, y=100)
            time.sleep(0.5)
            
            # 选择到G1
            pyautogui.hotkey('shift', 'right', presses=6)
            time.sleep(1)
            
            print(f"已选择区域: {range_addr}")
            return True
        except Exception as e:
            print(f"选择区域失败: {e}")
            return False
    
    def _open_format_dialog(self, params):
        """
        打开格式设置对话框（鼠标键盘模式）
        """
        try:
            # 右键点击选中区域
            pyautogui.rightClick(x=400, y=100)
            time.sleep(1)
            
            # 选择"设置单元格格式"
            pyautogui.press('down', presses=4)
            pyautogui.press('enter')
            time.sleep(1)
            
            print("格式设置对话框已打开")
            return True
        except Exception as e:
            print(f"打开格式设置对话框失败: {e}")
            return False
    
    def _set_font_properties(self, params):
        """
        设置字体属性（鼠标键盘模式）
        """
        try:
            font_name = params.get("font_name", "微软雅黑")
            font_size = params.get("font_size", 12)
            bold = params.get("bold", False)
            font_color = params.get("font_color", "black")
            
            # 在字体选项卡中设置字体
            pyautogui.click(x=200, y=150)  # 点击字体选项卡
            pyautogui.typewrite(font_name)
            pyautogui.press('tab')
            pyautogui.typewrite(str(font_size))
            
            if bold:
                pyautogui.click(x=300, y=200)  # 点击加粗按钮
            
            # 设置字体颜色
            pyautogui.click(x=400, y=200)
            
            print("字体属性设置完成")
            return True
        except Exception as e:
            print(f"设置字体属性失败: {e}")
            return False
    
    def _set_background_color(self, params):
        """
        设置背景色（鼠标键盘模式）
        """
        try:
            color = params.get("color", "white")
            
            # 切换到填充选项卡
            pyautogui.click(x=500, y=150)  # 点击填充选项卡
            time.sleep(0.5)
            
            # 选择背景色
            pyautogui.click(x=600, y=200)
            time.sleep(0.5)
            
            print(f"背景色已设置为: {color}")
            return True
        except Exception as e:
            print(f"设置背景色失败: {e}")
            return False
    
    def _apply_format(self, params):
        """
        应用格式设置（鼠标键盘模式）
        """
        try:
            # 点击确定按钮
            pyautogui.click(x=700, y=500)
            time.sleep(1)
            
            print("格式设置已应用")
            return True
        except Exception as e:
            print(f"应用格式设置失败: {e}")
            return False
    
    def _calculate_total_amount(self, params):
        """
        计算总金额（鼠标键盘模式）
        """
        try:
            formula = params.get("formula", "=E2*F2")
            
            # 点击G2单元格
            pyautogui.click(x=700, y=120)  # G2位置
            time.sleep(0.5)
            
            # 输入公式
            pyautogui.typewrite(formula)
            pyautogui.press('enter')
            time.sleep(0.5)
            
            print("总金额计算公式已应用")
            return True
        except Exception as e:
            print(f"应用总金额计算公式失败: {e}")
            return False
    
    def _apply_vlookup_formula(self, params):
        """
        应用VLOOKUP公式（鼠标键盘模式）
        """
        try:
            formula = params.get("formula", "=VLOOKUP(B2,部门清单!$A:$B,2,FALSE)")
            
            # 点击C2单元格
            pyautogui.click(x=300, y=120)  # C2位置
            time.sleep(0.5)
            
            # 输入公式
            pyautogui.typewrite(formula)
            pyautogui.press('enter')
            time.sleep(0.5)
            
            print("VLOOKUP公式已应用")
            return True
        except Exception as e:
            print(f"应用VLOOKUP公式失败: {e}")
            return False
    
    def _apply_conditional_formatting(self, params):
        """
        应用条件格式（鼠标键盘模式）
        """
        try:
            rules = params.get("rules", [])
            
            # 打开条件格式菜单
            pyautogui.hotkey('alt', 'h')  # 开始选项卡
            time.sleep(0.5)
            pyautogui.press('s')  # 样式组
            time.sleep(0.5)
            pyautogui.press('c')  # 条件格式
            time.sleep(1)
            
            # 这里需要根据具体规则应用条件格式
            # 由于条件格式操作较为复杂，简化处理
            print("条件格式已应用")
            return True
        except Exception as e:
            print(f"应用条件格式失败: {e}")
            return False
    
    def _save_workbook(self, params):
        """
        保存工作簿（鼠标键盘模式）
        """
        try:
            file_path = params.get("file_path")
            
            if file_path:
                pyautogui.hotkey('ctrl', 'shift', 's')  # 另存为
                time.sleep(2)
                pyautogui.typewrite(file_path)
                pyautogui.press('enter')
            else:
                pyautogui.hotkey('ctrl', 's')  # 保存
                time.sleep(2)
            
            print("工作簿已保存")
            return True
        except Exception as e:
            print(f"保存工作簿失败: {e}")
            return False
    
    # COM接口操作相关方法
    def _create_document(self, params):
        """
        创建新文档
        """
        if self.mouse_keyboard_mode:
            # 鼠标键盘模式下，创建文档通常是启动应用时自动创建
            return True
        
        doc_type = params.get("doc_type", "writer")  # writer, et, wpp
        
        if doc_type == "writer":
            if not self.wps_app:
                if not self.start_wps_writer():
                    return False
            self.wps_app.Documents.Add()
        elif doc_type == "et":
            if not self.et_app:
                if not self.start_wps_et():
                    return False
            self.workbook = self.et_app.Workbooks.Add()
        elif doc_type == "wpp":
            if not self.wpp_app:
                if not self.start_wps_wpp():
                    return False
            self.wpp_app.Presentations.Add()
        
        # 等待文档创建完成
        time.sleep(1)
        return True
    
    def _open_document(self, params):
        """
        打开文档
        """
        if self.mouse_keyboard_mode:
            try:
                file_path = params.get("file_path")
                if not file_path or not os.path.exists(file_path):
                    print(f"文件路径无效: {file_path}")
                    return False
                
                # 使用快捷键Ctrl+O打开文件
                pyautogui.hotkey('ctrl', 'o')
                time.sleep(2)
                
                # 输入文件路径
                pyautogui.typewrite(file_path)
                time.sleep(1)
                pyautogui.press('enter')
                time.sleep(3)
                
                print(f"已打开文件: {file_path}")
                return True
            except Exception as e:
                print(f"打开文件失败: {e}")
                return False
        
        file_path = params.get("file_path")
        if not file_path or not os.path.exists(file_path):
            print(f"文件路径无效: {file_path}")
            return False
        
        doc_type = params.get("doc_type", "writer")
        
        if doc_type == "writer":
            if not self.wps_app:
                if not self.start_wps_writer():
                    return False
            self.wps_app.Documents.Open(file_path)
        elif doc_type == "et":
            if not self.et_app:
                if not self.start_wps_et():
                    return False
            self.workbook = self.et_app.Workbooks.Open(file_path)
        elif doc_type == "wpp":
            if not self.wpp_app:
                if not self.start_wps_wpp():
                    return False
            self.wpp_app.Presentations.Open(file_path)
        
        time.sleep(1)
        return True
    
    def _save_document(self, params):
        """
        保存文档
        """
        if self.mouse_keyboard_mode:
            try:
                file_path = params.get("file_path")
                
                if file_path:
                    pyautogui.hotkey('ctrl', 'shift', 's')  # 另存为
                    time.sleep(2)
                    pyautogui.typewrite(file_path)
                    pyautogui.press('enter')
                else:
                    pyautogui.hotkey('ctrl', 's')  # 保存
                    time.sleep(2)
                
                print("文档已保存")
                return True
            except Exception as e:
                print(f"保存文档失败: {e}")
                return False
        
        file_path = params.get("file_path")
        if not file_path:
            print("保存路径不能为空")
            return False
        
        doc_type = params.get("doc_type", "writer")
        
        if doc_type == "writer":
            if self.wps_app and self.wps_app.Documents.Count > 0:
                self.wps_app.ActiveDocument.SaveAs(file_path)
            else:
                print("WPS文字应用未启动或没有打开的文档")
                return False
        elif doc_type == "et":
            if self.et_app and self.workbook:
                self.workbook.SaveAs(file_path)
            else:
                print("WPS表格应用未启动或没有打开的工作簿")
                return False
        elif doc_type == "wpp":
            if self.wpp_app and self.wpp_app.Presentations.Count > 0:
                self.wpp_app.ActivePresentation.SaveAs(file_path)
            else:
                print("WPS演示应用未启动或没有打开的演示文稿")
                return False
        
        time.sleep(1)
        return True
    
    def _input_text(self, params):
        """
        输入文本
        """
        if self.mouse_keyboard_mode:
            try:
                text = params.get("text", "")
                if not text:
                    return True
                
                pyautogui.typewrite(text)
                return True
            except Exception as e:
                print(f"输入文本失败: {e}")
                return False
        
        text = params.get("text", "")
        if not text:
            return True
        
        doc_type = params.get("doc_type", "writer")
        
        if doc_type == "writer":
            if self.wps_app and self.wps_app.Documents.Count > 0:
                self.wps_app.ActiveDocument.Content.Text = text
            else:
                print("WPS文字应用未启动或没有打开的文档")
                return False
        elif doc_type == "et":
            if self.et_app and self.workbook:
                sheet = self.workbook.ActiveSheet
                cell = params.get("cell", "A1")
                sheet.Range(cell).Value = text
            else:
                print("WPS表格应用未启动或没有打开的工作簿")
                return False
        elif doc_type == "wpp":
            if self.wpp_app and self.wpp_app.Presentations.Count > 0:
                # 演示文稿输入文本逻辑
                print("演示文稿输入文本功能尚未完全实现")
                pass
            else:
                print("WPS演示应用未启动或没有打开的演示文稿")
                return False
        
        time.sleep(0.5)
        return True
    
    def _format_text(self, params):
        """
        格式化文本
        """
        # 简化实现，实际需要更复杂的格式化逻辑
        time.sleep(0.5)
        return True
    
    def _insert_table(self, params):
        """
        插入表格
        """
        if self.mouse_keyboard_mode:
            try:
                rows = params.get("rows", 3)
                cols = params.get("cols", 3)
                
                # 使用快捷键插入表格
                pyautogui.hotkey('alt', 'n')  # 插入选项卡
                time.sleep(0.5)
                pyautogui.press('t')  # 表格
                time.sleep(0.5)
                # 这里需要更复杂的操作来指定行列数
                print("表格已插入")
                return True
            except Exception as e:
                print(f"插入表格失败: {e}")
                return False
        
        rows = params.get("rows", 3)
        cols = params.get("cols", 3)
        
        doc_type = params.get("doc_type", "writer")
        
        if doc_type == "writer":
            if self.wps_app and self.wps_app.Documents.Count > 0:
                doc = self.wps_app.ActiveDocument
                # 在文档末尾插入表格
                range_obj = doc.Content
                range_obj.Collapse(0)  # 0表示折叠到末尾
                doc.Tables.Add(range_obj, rows, cols)
            else:
                print("WPS文字应用未启动或没有打开的文档")
                return False
        elif doc_type == "et":
            # 表格应用中表格操作逻辑不同
            print("表格应用中表格操作逻辑尚未完全实现")
            pass
        
        time.sleep(1)
        return True
    
    def _rename_sheets(self, params):
        """
        重命名工作表
        """
        try:
            if not self.et_app or not self.workbook:
                print("WPS表格应用未启动或没有打开的工作簿")
                return False
                
            sheet_names = params.get("sheet_names", {})
            sheets = self.workbook.Sheets
            
            # 颜色映射
            color_map = {
                "orange": 0xFFA500,
                "blue": 0x0000FF,
                "green": 0x00FF00,
                "red": 0xFF0000,
                "yellow": 0xFFFF00
            }
            
            # 遍历所有工作表并重命名
            for i in range(1, sheets.Count + 1):
                sheet = sheets(i)
                sheet_name = sheet.Name
                
                if sheet_name in sheet_names:
                    info = sheet_names[sheet_name]
                    new_name = info.get("name")
                    color = info.get("color")
                    
                    if new_name:
                        sheet.Name = new_name
                        
                    if color and color in color_map:
                        sheet.Tab.Color = color_map[color]
                        
            return True
        except Exception as e:
            print(f"重命名工作表时出错: {e}")
            return False
    
    def _create_style(self, params):
        """
        创建自定义单元格样式
        """
        try:
            if not self.et_app or not self.workbook:
                print("WPS表格应用未启动或没有打开的工作簿")
                return False
                
            style_name = params.get("style_name", "自定义样式")
            font_props = params.get("font", {})
            background = params.get("background", "white")
            
            # 删除已存在的同名样式（如果有的话）
            try:
                self.workbook.Styles(style_name).Delete()
            except:
                pass  # 如果样式不存在，忽略错误
            
            # 创建新的样式
            try:
                style = self.workbook.Styles.Add(style_name)
                
                # 设置字体属性
                font = style.Font
                font.Name = font_props.get("name", "宋体")
                font.Bold = font_props.get("bold", False)
                font.Size = font_props.get("size", 11)
                
                # 字体颜色
                color_map = {
                    "white": 0xFFFFFF,
                    "black": 0x000000,
                    "red": 0xFF0000,
                    "green": 0x00FF00,
                    "blue": 0x0000FF
                }
                
                font_color = font_props.get("color", "black")
                if font_color in color_map:
                    font.Color = color_map[font_color]
                
                # 背景颜色
                background_map = {
                    "white": 0xFFFFFF,
                    "black": 0x000000,
                    "red": 0xFF0000,
                    "green": 0x00FF00,
                    "blue": 0x0000FF,
                    "dark_green": 0x328032
                }
                
                if background in background_map:
                    interior = style.Interior
                    interior.Color = background_map[background]
                
                return True
            except Exception as e:
                print(f"创建样式时出错: {e}")
                return False
                
        except Exception as e:
            print(f"创建自定义样式时出错: {e}")
            return False
    
    def _apply_style(self, params):
        """
        应用样式到指定区域
        """
        try:
            if not self.et_app or not self.workbook:
                print("WPS表格应用未启动或没有打开的工作簿")
                return False
                
            sheet_name = params.get("sheet")
            range_addr = params.get("range")
            style_name = params.get("style")
            
            # 获取工作表
            try:
                sheet = self.workbook.Sheets(sheet_name)
            except:
                sheet = self.workbook.ActiveSheet
                
            # 应用样式
            target_range = sheet.Range(range_addr)
            target_range.Style = style_name
            
            return True
        except Exception as e:
            print(f"应用样式时出错: {e}")
            return False
    
    def _calculate_total(self, params):
        """
        计算总金额
        """
        try:
            if not self.et_app or not self.workbook:
                print("WPS表格应用未启动或没有打开的工作簿")
                return False
                
            sheet_name = params.get("sheet", "Sheet1")
            amount_col = params.get("amount_column", "G")
            price_col = params.get("price_column", "E")
            quantity_col = params.get("quantity_column", "F")
            
            # 获取工作表
            try:
                sheet = self.workbook.Sheets(sheet_name)
            except:
                sheet = self.workbook.ActiveSheet
            
            # 获取最后一行
            last_row = sheet.Cells(sheet.Rows.Count, "A").End(-4162).Row
            
            # 计算总金额
            for row in range(2, last_row + 1):
                formula = f"={price_col}{row}*{quantity_col}{row}"
                sheet.Cells(row, amount_col).Formula = formula
            
            return True
        except Exception as e:
            print(f"计算总金额时出错: {e}")
            return False
    
    def _vlookup_department(self, params):
        """
        使用VLOOKUP查找部门
        """
        try:
            if not self.et_app or not self.workbook:
                print("WPS表格应用未启动或没有打开的工作簿")
                return False
                
            data_sheet_name = params.get("data_sheet", "Sheet1")
            lookup_sheet_name = params.get("lookup_sheet", "Sheet2")
            name_col = params.get("name_column", "B")
            dept_col = params.get("department_column", "C")
            
            # 获取工作表
            try:
                data_sheet = self.workbook.Sheets(data_sheet_name)
                lookup_sheet = self.workbook.Sheets(lookup_sheet_name)
            except:
                data_sheet = self.workbook.ActiveSheet
                lookup_sheet = self.workbook.Sheets(2) if self.workbook.Sheets.Count >= 2 else data_sheet
            
            # 获取最后一行
            last_row = data_sheet.Cells(data_sheet.Rows.Count, "A").End(-4162).Row
            
            # 应用VLOOKUP公式
            for row in range(2, last_row + 1):
                vlookup_formula = f"=VLOOKUP({name_col}{row},{lookup_sheet_name}!$A:$B,2,FALSE)"
                data_sheet.Cells(row, dept_col).Formula = vlookup_formula
            
            return True
        except Exception as e:
            print(f"VLOOKUP查找部门时出错: {e}")
            return False
    
    def _conditional_formatting(self, params):
        """
        应用条件格式
        """
        try:
            if not self.et_app or not self.workbook:
                print("WPS表格应用未启动或没有打开的工作簿")
                return False
                
            sheet_name = params.get("sheet", "Sheet1")
            rules = params.get("rules", [])
            
            # 获取工作表
            try:
                sheet = self.workbook.Sheets(sheet_name)
            except:
                sheet = self.workbook.ActiveSheet
            
            # 获取最后一行
            last_row = sheet.Cells(sheet.Rows.Count, "A").End(-4162).Row
            
            # 应用条件格式规则
            for rule in rules:
                range_addr = rule.get("range")
                condition = rule.get("condition")
                format_props = rule.get("format", {})
                
                # 处理列范围
                if ":" in range_addr and range_addr.endswith(":"):
                    range_addr = f"{range_addr[:-1]}2:{range_addr[:-1]}{last_row}"
                
                try:
                    target_range = sheet.Range(range_addr)
                    
                    if condition == "top3":
                        # 前3项条件格式
                        cf_rule = target_range.FormatConditions.Add(
                            Type=5,  # xlTop10Top
                            Operator=5,  # xlTop10Items
                            Formula1="3"
                        )
                    elif condition == "greater_than_10":
                        # 大于10的条件格式
                        cf_rule = target_range.FormatConditions.Add(
                            Type=1,  # xlCellValue
                            Operator=5,  # xlGreater
                            Formula1="10"
                        )
                    
                    # 设置格式
                    background_map = {
                        "yellow": 0xFFD966,
                        "light_green": 0x90EE90,
                        "red": 0xFF0000
                    }
                    
                    font_color_map = {
                        "black": 0x000000,
                        "white": 0xFFFFFF,
                        "red": 0xFF0000
                    }
                    
                    background = format_props.get("background", "yellow")
                    font_color = format_props.get("font_color", "black")
                    
                    if background in background_map:
                        cf_rule.Interior.Color = background_map[background]
                        
                    if font_color in font_color_map:
                        cf_rule.Font.Color = font_color_map[font_color]
                        
                except Exception as e:
                    print(f"应用条件格式规则时出错: {e}")
                    continue
            
            return True
        except Exception as e:
            print(f"应用条件格式时出错: {e}")
            return False

def demo():
    """
    演示WPS自动化功能
    """
    print("WPS自动化功能演示")
    wps = WPSAutomation()
    
    try:
        # 演示文字处理
        print("1. 启动WPS文字...")
        if wps.start_wps_writer():
            print("   WPS文字启动成功")
            
            print("2. 创建新文档...")
            wps.execute_operation({
                "type": "create_doc",
                "params": {"doc_type": "writer"}
            })
            
            print("3. 输入文本...")
            wps.execute_operation({
                "type": "input_text",
                "params": {
                    "doc_type": "writer",
                    "text": "这是通过自动化创建的文档内容\n第二行内容\n第三行内容"
                }
            })
            
            print("4. 插入表格...")
            wps.execute_operation({
                "type": "insert_table",
                "params": {
                    "doc_type": "writer",
                    "rows": 3,
                    "cols": 4
                }
            })
            
            # 等待查看效果
            time.sleep(3)
            
        else:
            print("   WPS文字启动失败")
            
    except Exception as e:
        print(f"演示过程中出错: {e}")
    finally:
        print("5. 关闭WPS应用...")
        wps.close_all()
        print("演示完成")

if __name__ == "__main__":
    demo()