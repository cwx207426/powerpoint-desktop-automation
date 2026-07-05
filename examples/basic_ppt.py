"""
基础示例：创建一个 3 页 PPT
"""
from ppt_automation import PowerPointAutomation

# 定义幻灯片内容
# (layout, title, body)
# layout: 1=封面, 2=内容页
# body: 字符串=副标题, 列表=多条 bullet
slides = [
    (1, "我的演示文稿", "由 PowerPoint Desktop Automation 生成"),
    (2, "内容介绍", [
        "第一点：这是自动添加的内容",
        "第二点：支持鼠标点击和键盘输入",
        "第三条：可以自动保存文件到指定目录",
    ]),
    (2, "总结", [
        "桌面控制自动化可以完成 PPT 制作",
        "操作步骤包括：启动、点击、输入、保存",
        "适合简单的重复性办公任务",
    ]),
]

# 一键生成
ppt = PowerPointAutomation()
ppt.create(
    slides=slides,
    save_path="output.pptx",
    screenshot_dir="screenshots",
)
