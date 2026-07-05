"""
PowerPoint Desktop Automation - Core Module
通过桌面控制 + COM 自动化创建 PowerPoint 演示文稿
"""

import pyautogui
import pygetwindow as gw
import pyperclip
import win32com.client as win32
import time
import os


class PowerPointAutomation:
    """PowerPoint 自动化控制器"""

    # PowerPoint 布局常量
    LAYOUT_TITLE = 1   # 标题幻灯片（封面）
    LAYOUT_TEXT = 2    # 标题 + 正文内容

    def __init__(self, failsafe=False, pause=0.3):
        """
        初始化自动化控制器。

        Args:
            failsafe: 是否启用 pyautogui 安全保护（鼠标移到角落中止）
            pause: 每个操作之间的暂停时间（秒）
        """
        pyautogui.FAILSAFE = failsafe
        pyautogui.PAUSE = pause
        self.pp = None
        self.pres = None

    def launch(self, method="com"):
        """
        启动 PowerPoint。

        Args:
            method: 启动方式 - "com"（推荐）, "winr", "start_menu"
        """
        if method == "com":
            self.pp = win32.Dispatch("PowerPoint.Application")
            self.pp.Visible = True
        elif method == "winr":
            pyautogui.keyDown('win')
            pyautogui.keyDown('r')
            pyautogui.keyUp('r')
            pyautogui.keyUp('win')
            time.sleep(1)
            pyautogui.write('powerpnt', interval=0.05)
            pyautogui.press('enter')
            time.sleep(6)
            self.pp = win32.GetActiveObject("PowerPoint.Application")
        elif method == "start_menu":
            pyautogui.press('win')
            time.sleep(1.5)
            pyautogui.write('PowerPoint', interval=0.05)
            time.sleep(1.5)
            pyautogui.press('enter')
            time.sleep(6)
            self.pp = win32.GetActiveObject("PowerPoint.Application")
        else:
            raise ValueError(f"Unknown method: {method}")

        print(f"[OK] PowerPoint launched via {method}")
        return self

    def new_presentation(self):
        """创建新的演示文稿。"""
        self.pres = self.pp.Presentations.Add()
        print("[OK] New presentation created")
        return self

    def add_slide(self, index, layout, title, body=None):
        """
        添加一张幻灯片并填充内容。

        Args:
            index: 幻灯片位置（从 1 开始）
            layout: 布局类型（1=标题幻灯片, 2=标题+内容）
            title: 标题文字
            body: 正文内容。字符串（副标题）或列表（多条 bullet）
        """
        slide = self.pres.Slides.Add(index, layout)
        slide.Shapes(1).TextFrame.TextRange.Text = title

        if body is not None:
            if layout == self.LAYOUT_TITLE:
                # 封面：副标题在 Shapes(2)
                slide.Shapes(2).TextFrame.TextRange.Text = body
            elif layout == self.LAYOUT_TEXT and isinstance(body, list):
                # 内容页：多条 bullet
                tf = slide.Shapes(2).TextFrame.TextRange
                tf.Text = body[0]
                for line in body[1:]:
                    tf.InsertAfter("\r" + line)

        print(f"[Slide {index}] Title: {title}")
        return slide

    def save(self, path):
        """
        保存演示文稿到指定路径。

        Args:
            path: 保存路径（.pptx）
        """
        # 确保没有打开的对话框阻塞
        pyautogui.press('esc')
        time.sleep(0.5)

        self.pres.SaveAs(path)
        print(f"[OK] PPT saved: {path}")

    def verify(self):
        """验证所有幻灯片内容，打印每页文字和段落数。"""
        for i in range(1, self.pres.Slides.Count + 1):
            slide = self.pres.Slides(i)
            print(f"--- Slide {i} ---")
            for shape in slide.Shapes:
                if shape.HasTextFrame:
                    text = shape.TextFrame.TextRange.Text.strip()
                    if text:
                        para_count = shape.TextFrame.TextRange.Paragraphs().Count
                        print(f"  ({para_count} paragraphs)")
                        for p in range(1, para_count + 1):
                            ptext = shape.TextFrame.TextRange.Paragraphs(p).Text.strip()
                            if ptext:
                                print(f"    [{p}] {ptext}")

    def screenshot(self, name, output_dir="."):
        """
        截图当前屏幕。

        Args:
            name: 截图文件名（不含扩展名）
            output_dir: 输出目录
        """
        os.makedirs(output_dir, exist_ok=True)
        path = os.path.join(output_dir, f"{name}.png")
        pyautogui.screenshot().save(path)
        print(f"[Screenshot] {path}")
        return path

    def screenshot_all_slides(self, output_dir="."):
        """遍历所有幻灯片并截图。"""
        for i in range(1, self.pres.Slides.Count + 1):
            self.pp.ActiveWindow.View.GotoSlide(i)
            time.sleep(0.8)
            self.screenshot(f"slide_{i}", output_dir)

    def create(self, slides, save_path, screenshot_dir=None):
        """
        一键创建 PPT。

        Args:
            slides: 幻灯片列表，每项为 (layout, title, body)
            save_path: 保存路径
            screenshot_dir: 截图目录（可选）
        """
        self.launch()
        self.new_presentation()

        for idx, (layout, title, body) in enumerate(slides, start=1):
            self.add_slide(idx, layout, title, body)

        self.save(save_path)
        self.verify()

        if screenshot_dir:
            self.screenshot_all_slides(screenshot_dir)

        print(f"\n=== Done! PPT saved to: {save_path} ===")

    def quit(self):
        """关闭 PowerPoint。"""
        if self.pp:
            self.pp.Quit()
            print("[OK] PowerPoint closed")

    @staticmethod
    def paste_text(text, replace=True):
        """
        通过剪贴板粘贴文本（桌面控制方式，中文必须用此方法）。

        Args:
            text: 要粘贴的文本
            replace: 是否先清空已有内容
        """
        if replace:
            pyautogui.hotkey('ctrl', 'a')
            time.sleep(0.2)
            pyautogui.press('delete')
            time.sleep(0.2)
        pyperclip.copy(text)
        time.sleep(0.3)
        pyautogui.hotkey('ctrl', 'v')
        time.sleep(0.5)

    @staticmethod
    def ensure_window_active(title_substring):
        """
        将指定窗口置前。

        Args:
            title_substring: 窗口标题的子字符串
        """
        for w in gw.getAllWindows():
            if title_substring.lower() in w.title.lower() and w.visible:
                try:
                    w.activate()
                    if w.isMinimized:
                        w.restore()
                    time.sleep(0.5)
                    return True
                except:
                    pass
        return False
