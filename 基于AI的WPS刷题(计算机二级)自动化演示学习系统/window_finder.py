import win32gui


def find_all_windows():
    """
    查找所有打开的窗口并打印它们的标题
    """
    def callback(hwnd, windows):
        if win32gui.IsWindowVisible(hwnd):
            window_text = win32gui.GetWindowText(hwnd)
            if window_text:
                rect = win32gui.GetWindowRect(hwnd)
                windows.append({
                    'title': window_text,
                    'hwnd': hwnd,
                    'rect': rect
                })
        return True

    windows = []
    win32gui.EnumWindows(callback, windows)
    
    print("找到以下窗口:")
    for i, window in enumerate(windows):
        rect = window['rect']
        print(f"{i+1:2d}. 标题: '{window['title']}'")
        print(f"     位置: ({rect[0]}, {rect[1]}, {rect[2]}, {rect[3]})")
        print(f"     尺寸: {rect[2] - rect[0]} x {rect[3] - rect[1]}")
        print(f"     句柄: {window['hwnd']}")
        print()

    return windows


if __name__ == "__main__":
    find_all_windows()