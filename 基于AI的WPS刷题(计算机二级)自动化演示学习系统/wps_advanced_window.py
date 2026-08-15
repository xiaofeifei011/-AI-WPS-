import pyautogui
import win32gui
import win32con
import time
import json


class WPSWindowManager:
    """
    WPS窗口管理器类，用于获取和管理WPS窗口信息
    """
    
    def __init__(self):
        """
        初始化WPS窗口管理器
        """
        self.wps_window_names = [
            "WPS 文字",
            "WPS表格", 
            "WPS演示",
            "WPS Office",
            "WPS文字",
            "WPS Spreadsheets",
            "WPS Presentation",
            "金山文字",
            "金山表格", 
            "金山演示"
        ]
        self.found_window = None
        self.window_info = None
    
    def enumerate_windows(self):
        """
        枚举所有窗口，查找可能的WPS窗口
        """
        windows = []
        
        def callback(hwnd, windows):
            if win32gui.IsWindowVisible(hwnd):
                window_text = win32gui.GetWindowText(hwnd)
                if window_text:
                    # 查找包含WPS关键字的窗口
                    if 'wps' in window_text.lower() or '金山' in window_text.lower():
                        windows.append({
                            'hwnd': hwnd,
                            'title': window_text,
                            'rect': win32gui.GetWindowRect(hwnd)
                        })
            return True
        
        win32gui.EnumWindows(callback, windows)
        return windows
    
    def find_wps_window(self):
        """
        查找WPS窗口
        返回找到的窗口句柄
        """
        # 首先尝试精确匹配
        for window_name in self.wps_window_names:
            hwnd = win32gui.FindWindow(None, window_name)
            if hwnd != 0:
                self.found_window = hwnd
                return hwnd
        
        # 如果没有精确匹配，尝试模糊匹配
        windows = self.enumerate_windows()
        if windows:
            # 返回第一个找到的WPS相关窗口
            self.found_window = windows[0]['hwnd']
            return self.found_window
            
        return 0
    
    def get_window_info(self):
        """
        获取窗口详细信息
        """
        hwnd = self.find_wps_window()
        if hwnd != 0:
            # 获取窗口位置和大小
            rect = win32gui.GetWindowRect(hwnd)
            client_rect = win32gui.GetClientRect(hwnd)
            
            # 窗口位置和大小
            x, y = rect[0], rect[1]
            width = rect[2] - rect[0]
            height = rect[3] - rect[1]
            
            # 客户区大小
            client_width = client_rect[2] - client_rect[0]
            client_height = client_rect[3] - client_rect[1]
            
            # 窗口状态
            placement = win32gui.GetWindowPlacement(hwnd)
            is_maximized = placement[1] == win32con.SW_SHOWMAXIMIZED
            is_minimized = placement[1] == win32con.SW_SHOWMINIMIZED
            
            # 获取窗口标题
            window_title = win32gui.GetWindowText(hwnd)
            
            self.window_info = {
                "hwnd": hwnd,
                "title": window_title,
                "position": {
                    "x": x,
                    "y": y
                },
                "size": {
                    "width": width,
                    "height": height
                },
                "client_area": {
                    "width": client_width,
                    "height": client_height
                },
                "state": {
                    "is_maximized": is_maximized,
                    "is_minimized": is_minimized
                }
            }
            
            return self.window_info
        else:
            return None
    
    def activate_window(self):
        """
        激活WPS窗口
        """
        if self.found_window:
            win32gui.ShowWindow(self.found_window, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(self.found_window)
            return True
        return False
    
    def capture_window_screenshot(self, filename="wps_window_screenshot.png"):
        """
        截取WPS窗口屏幕截图
        """
        if not self.window_info:
            self.get_window_info()
        
        if self.window_info:
            # 使用pyautogui截取指定区域
            x = self.window_info["position"]["x"]
            y = self.window_info["position"]["y"]
            width = self.window_info["size"]["width"]
            height = self.window_info["size"]["height"]
            
            screenshot = pyautogui.screenshot(region=(x, y, width, height))
            screenshot.save(filename)
            return filename
        return None
    
    def print_window_info(self):
        """
        打印窗口信息
        """
        info = self.get_window_info()
        if info:
            print("=" * 50)
            print("WPS窗口信息")
            print("=" * 50)
            print(f"窗口标题: {info['title']}")
            print(f"窗口位置: ({info['position']['x']}, {info['position']['y']})")
            print(f"窗口大小: {info['size']['width']} x {info['size']['height']}")
            print(f"客户区大小: {info['client_area']['width']} x {info['client_area']['height']}")
            print(f"窗口状态: {'最大化' if info['state']['is_maximized'] else '最小化' if info['state']['is_minimized'] else '正常'}")
            print(f"窗口句柄: {info['hwnd']}")
            print("=" * 50)
        else:
            print("未找到WPS窗口，请确保WPS已启动")
            print("\n正在搜索所有可能的WPS相关窗口...")
            windows = self.enumerate_windows()
            if windows:
                print("找到以下可能的WPS相关窗口:")
                for i, window in enumerate(windows):
                    rect = window['rect']
                    width = rect[2] - rect[0]
                    height = rect[3] - rect[1]
                    print(f"  {i+1}. 标题: {window['title']}")
                    print(f"     位置: ({rect[0]}, {rect[1]})")
                    print(f"     大小: {width} x {height}")

def main():
    """
    主函数
    """
    print("正在初始化WPS窗口管理器...")
    manager = WPSWindowManager()
    
    print("正在查找WPS窗口...")
    window_info = manager.get_window_info()
    
    if window_info:
        manager.print_window_info()
        
        # 询问是否需要截屏
        choice = input("\n是否需要截取WPS窗口屏幕截图? (y/n): ")
        if choice.lower() in ['y', 'yes', '是']:
            print("正在截取屏幕...")
            filename = manager.capture_window_screenshot()
            if filename:
                print(f"截图已保存为: {filename}")
            else:
                print("截图失败")
    else:
        manager.print_window_info()


if __name__ == "__main__":
    main()