# PowerPoint Desktop Automation

> 通过 Python 桌面控制（pyautogui）+ PowerPoint COM 自动化，实现一键创建和填充 PPT。

## ✨ 特性

- 🖱️ **桌面控制启动** — 通过 Win+R / 开始菜单 / COM 三种方式启动 PowerPoint
- 📝 **精确内容填充** — 使用 COM 自动化精确设置标题、副标题、正文
- 📋 **中文输入支持** — 通过剪贴板（pyperclip + Ctrl+V）可靠输入中文
- 📄 **多行 Bullet** — 正确处理多段落文本，每条内容独立成行
- 💾 **可靠保存** — COM SaveAs 精确保存到指定路径
- ✅ **内容验证** — 保存后自动遍历检查每页文字和段落数
- 📸 **截图确认** — 自动截图每页幻灯片

## 📦 安装

### 依赖

```bash
pip install pyautogui pygetwindow pyperclip pillow pywin32
```

| 包 | 用途 |
|---|---|
| `pyautogui` | 鼠标/键盘模拟控制 |
| `pygetwindow` | 窗口管理（激活、查找） |
| `pyperclip` | 剪贴板操作（中文输入必须） |
| `Pillow` | 截图功能依赖 |
| `pywin32` | PowerPoint COM 自动化 |

### 系统要求

- Windows 操作系统
- Microsoft PowerPoint 已安装
- Python 3.8+

## 🚀 快速开始

```python
from ppt_automation import PowerPointAutomation

# 创建自动化实例
ppt = PowerPointAutomation()

# 定义内容
slides = [
    (1, "我的 PPT", "副标题"),                    # 封面
    (2, "内容介绍", ["第一点", "第二点", "第三点"]),  # 内容页
    (2, "总结", ["总结一", "总结二", "总结三"]),      # 总结页
]

# 一键生成
ppt.create(slides, save_path="output.pptx")
```

## 📖 文档

完整文档请见 [SKILL.md](./SKILL.md)，包含：

- 七阶段完整工作流程
- 桌面控制 vs COM 两种方案对比
- 9 个踩坑记录及解决方案
- 关键知识点速查表（占位符类型、布局常量、COM 对象获取）
- 完整一键脚本模板

## ⚠️ 踩坑记录

| # | 问题 | 解决方案 |
|---|------|---------|
| 1 | `pyautogui.write()` 无法输入中文 | 用 `pyperclip` + `Ctrl+V` |
| 2 | 多行 bullet 文字挤在一行 | 用 `InsertAfter("\r" + line)` 逐段追加 |
| 3 | COM `SaveAs` 被阻塞 | 先 `Esc` 关闭对话框再调用 |
| 4 | 截图路径含 `\6` 被转义 | 用 raw string `r"..."` |
| 5 | `pp.Version` 报 AttributeError | 省略 Version，直接用 `Presentations.Count` |

完整踩坑记录请见 [SKILL.md](./SKILL.md#踩坑记录)。

## 📁 项目结构

```
powerpoint-desktop-automation/
├── README.md           # 项目说明（本文件）
├── SKILL.md            # 完整技能文档
├── LICENSE             # MIT 许可证
├── examples/
│   ├── basic_ppt.py    # 基础示例：3 页 PPT
│   └── harmony_ppt.py  # 进阶示例：8 页鸿蒙系统介绍
└── ppt_automation.py   # 核心模块
```

## 🤝 贡献

欢迎提交 Issue 和 PR！

## 📄 License

[MIT](./LICENSE)
