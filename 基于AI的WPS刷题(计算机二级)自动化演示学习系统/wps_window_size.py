import pyautogui
import win32gui
import win32con
import time


def enumerate_windows():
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


def get_wps_window_size():
    """
    获取WPS窗口的大小和位置信息
    返回窗口的坐标和尺寸信息
    """
    # 常见的WPS窗口标题
    wps_titles = [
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
    
    # 首先尝试精确匹配
    for title in wps_titles:
        hwnd = win32gui.FindWindow(None, title)
        if hwnd != 0:
            # 获取窗口位置和大小
            rect = win32gui.GetWindowRect(hwnd)
            x = rect[0]
            y = rect[1]
            width = rect[2] - rect[0]
            height = rect[3] - rect[1]
            
            # 激活窗口
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd)
            
            return {
                "title": title,
                "x": x,
                "y": y,
                "width": width,
                "height": height,
                "hwnd": hwnd
            }
    
    # 如果没有精确匹配，尝试模糊匹配
    windows = enumerate_windows()
    if windows:
        # 返回第一个找到的WPS相关窗口
        window = windows[0]
        rect = window['rect']
        return {
            "title": window['title'],
            "x": rect[0],
            "y": rect[1],
            "width": rect[2] - rect[0],
            "height": rect[3] - rect[1],
            "hwnd": window['hwnd']
        }
    
    return None


def main():
    """
    主函数，用于获取并显示WPS窗口信息
    """
    print("正在查找WPS窗口...")
    window_info = get_wps_window_size()
    
    if window_info:
        print(f"找到WPS窗口:")
        print(f"  窗口标题: {window_info['title']}")
        print(f"  位置: ({window_info['x']}, {window_info['y']})")
        print(f"  大小: {window_info['width']} x {window_info['height']}")
        print(f"  窗口句柄: {window_info['hwnd']}")
    else:
        print("未找到WPS窗口，请确保WPS已启动")
        print("\n正在搜索所有可能的WPS相关窗口...")
        windows = enumerate_windows()
        if windows:
            print("找到以下可能的WPS相关窗口:")
            for i, window in enumerate(windows):
                rect = window['rect']
                width = rect[2] - rect[0]
                height = rect[3] - rect[1]
                print(f"  {i+1}. 标题: {window['title']}")
                print(f"     位置: ({rect[0]}, {rect[1]})")
                print(f"     大小: {width} x {height}")
        else:
            print("未找到任何可能的WPS相关窗口")


if __name__ == "__main__":
    main()