# PowerPoint Desktop Automation - Skill Document

## Metadata
- **name**: powerpoint-desktop-automation
- **version**: 2.0.0
- **description**: 通过桌面控制（pyautogui）启动 PowerPoint，再用 COM 精确填充幻灯片内容并保存为本地 .pptx 文件。涵盖启动、建页、填字、换行、保存的完整流程。
- **tags**: [desktop-control, powerpoint, automation, office, pyautogui, COM]

## When to Use
- 用户要求「手动操作」或「桌面控制」来制作 PPT
- 需要自动化操作 Microsoft PowerPoint（启动、输入文字、保存）
- Windows 环境，已安装 PowerPoint

## Prerequisites

### Python 环境
- Python 3.8+
- 依赖: `pyautogui`, `pygetwindow`, `pyperclip`, `Pillow`, `pywin32`

```bash
pip install pyautogui pygetwindow pyperclip pillow pywin32
```

### 系统要求
- Windows 操作系统
- Microsoft PowerPoint 已安装

---

## 完整工作流程

### 第一阶段：启动 PowerPoint

#### 方法 A：Win+R 运行命令
```python
import pyautogui
import time

pyautogui.FAILSAFE = False
pyautogui.PAUSE = 0.3

pyautogui.keyDown('win')
pyautogui.keyDown('r')
pyautogui.keyUp('r')
pyautogui.keyUp('win')
time.sleep(1)

pyautogui.write('powerpnt', interval=0.05)
time.sleep(0.5)
pyautogui.press('enter')
time.sleep(6)
```

#### 方法 B：开始菜单搜索
```python
pyautogui.press('win')
time.sleep(1.5)
pyautogui.write('PowerPoint', interval=0.05)
time.sleep(1.5)
pyautogui.press('enter')
time.sleep(6)
```

> ⚠️ 在远程桌面/虚拟环境中，`Win` 键可能不响应。如果方法 A/B 失败，用方法 C。

#### 方法 C：COM 启动（最可靠）
```python
import win32com.client as win32
pp = win32.Dispatch("PowerPoint.Application")
pp.Visible = True
```

### 第二阶段：等待并激活窗口
```python
import pygetwindow as gw

def ensure_powerpoint_active():
    for w in gw.getAllWindows():
        if 'PowerPoint' in w.title and w.visible:
            try:
                w.activate()
                if w.isMinimized:
                    w.restore()
                time.sleep(0.5)
                return True
            except:
                pass
    return False
```

### 第三阶段：创建新演示文稿
```python
pres = pp.Presentations.Add()
```

### 第四阶段：添加幻灯片内容

#### 方案一：桌面控制 + Tab 导航
```python
import pyperclip

def paste_text(text, replace=True):
    if replace:
        pyautogui.hotkey('ctrl', 'a')
        time.sleep(0.2)
        pyautogui.press('delete')
        time.sleep(0.2)
    pyperclip.copy(text)
    time.sleep(0.3)
    pyautogui.hotkey('ctrl', 'v')
    time.sleep(0.5)

pyautogui.press('tab')
paste_text("标题文字")
pyautogui.press('tab')
paste_text("副标题文字")
```

> ⚠️ `pyautogui.write()` 不支持中文，必须用剪贴板。

#### 方案二：COM 精确填充（推荐）
```python
ppLayoutTitle = 1
ppLayoutText = 2

slide1 = pres.Slides.Add(1, ppLayoutTitle)
slide1.Shapes(1).TextFrame.TextRange.Text = "标题"
slide1.Shapes(2).TextFrame.TextRange.Text = "副标题"

slide2 = pres.Slides.Add(2, ppLayoutText)
slide2.Shapes(1).TextFrame.TextRange.Text = "内容介绍"

# ✅ 多行 bullet：逐段追加
body = slide2.Shapes(2)
tf = body.TextFrame.TextRange
lines = ["第一条", "第二条", "第三条"]
tf.Text = lines[0]
for line in lines[1:]:
    tf.InsertAfter("\r" + line)
```

> ⚠️ 多行 bullet 不能直接赋值整段文本，必须用 `InsertAfter("\r" + line)` 逐段追加。

### 第五阶段：保存
```python
SAVE_PATH = r"D:\path\to\output.pptx"
pres.SaveAs(SAVE_PATH)
```

> ⚠️ 如果桌面控制打开了保存对话框，先按 `Esc` 关闭再调用 COM SaveAs。

### 第六阶段：验证
```python
for i in range(1, pres.Slides.Count + 1):
    slide = pres.Slides(i)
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
```

---

## 关键知识点速查

### PowerPoint 占位符类型 (PlaceholderFormat.Type)
| 类型代码 | 含义 | 出现在 |
|---------|------|-------|
| 1 | 标题 (Title) | 标题+内容版式 |
| 2 | 正文 (Body) | 标题+内容版式 |
| 3 | 居中标题 (CenterTitle) | 标题幻灯片版式 |
| 4 | 副标题 (Subtitle) | 标题幻灯片版式 |

### PowerPoint 布局常量
| 常量 | 值 | 说明 |
|-----|---|------|
| ppLayoutTitle | 1 | 标题幻灯片（封面） |
| ppLayoutText | 2 | 标题 + 正文内容 |
| ppLayoutBlank | 12 | 空白版式 |
| ppLayoutTwoContent | 3 | 标题 + 双栏内容 |

### COM 对象获取
```python
# 连接已运行实例
pp = win32.GetActiveObject("PowerPoint.Application")

# 启动新实例
pp = win32.Dispatch("PowerPoint.Application")
pp.Visible = True
```

---

## 踩坑记录

| # | 问题 | 原因 | 解决方案 |
|---|------|------|---------|
| 1 | `pyautogui.write()` 无法输入中文 | pyautogui 只支持 ASCII | 用 `pyperclip.copy()` + `Ctrl+V` |
| 2 | `pyautogui.type_text()` 不存在 | API 名称错误 | 用 `pyautogui.write()` (ASCII) 或剪贴板 (中文) |
| 3 | 多行 bullet 文字挤在一行 | 直接赋值不会创建独立段落 | 用 `InsertAfter("\r" + line)` 逐段追加 |
| 4 | COM `SaveAs` 被阻塞 | 桌面控制已打开保存对话框 | 先 `Esc` 关闭对话框再调用 COM |
| 5 | `pp.Version` 报 AttributeError | Dispatch 动态对象属性 | 省略 Version，直接用 `Presentations.Count` |
| 6 | 截图路径含 `\6` 被转义 | f-string 转义问题 | 用 `\\` 双反斜杠或 raw string `r"..."` |
| 7 | `pyautogui.screenshot()` 报错 | 缺少 Pillow 依赖 | `pip install pillow` |
| 8 | 桌面图标双击打开了错误程序 | 坐标不准 | 改用 Win+R 或 COM 方式启动 |
| 9 | `win32com` 模块未找到 | 未安装 pywin32 | `pip install pywin32` |
