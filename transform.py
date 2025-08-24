import os
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import threading


def parse_css(css_content):
    """解析CSS内容，返回选择器和样式规则的字典"""
    # 移除注释
    css_content = re.sub(r'/\*.*?\*/', '', css_content, flags=re.DOTALL)

    # 解析规则
    css_rules = {}
    pattern = r'([^{]+)\{([^}]*)\}'

    for match in re.finditer(pattern, css_content):
        selector = match.group(1).strip()
        properties = match.group(2).strip()

        if selector and properties:
            css_rules[selector] = properties

    return css_rules


def create_css_ppt(css_file_path, output_folder):
    """创建CSS PPT文件"""
    try:
        # 读取CSS文件
        with open(css_file_path, 'r', encoding='utf-8') as file:
            css_content = file.read()

        # 解析CSS
        css_rules = parse_css(css_content)

        if not css_rules:
            return f"在 {os.path.basename(css_file_path)} 中未找到CSS规则"

        # 创建PPT演示文稿
        prs = Presentation()

        # 添加标题幻灯片
        slide_layout = prs.slide_layouts[0]  # 标题幻灯片布局
        slide = prs.slides.add_slide(slide_layout)
        title = slide.shapes.title
        subtitle = slide.placeholders[1]

        title.text = "CSS样式表展示"
        subtitle.text = f"源文件: {os.path.basename(css_file_path)}\n总规则数: {len(css_rules)}"

        # 为每个CSS规则创建一张幻灯片
        for selector, properties in css_rules.items():
            # 添加标题和内容布局
            slide_layout = prs.slide_layouts[1]
            slide = prs.slides.add_slide(slide_layout)

            # 设置标题
            title = slide.shapes.title
            title.text = f"选择器: {selector}"

            # 设置内容
            content = slide.placeholders[1]
            text_frame = content.text_frame
            text_frame.text = "样式属性:"

            # 添加属性列表
            for prop in properties.split(';'):
                prop = prop.strip()
                if prop:
                    p = text_frame.add_paragraph()
                    p.text = f"  • {prop}"
                    p.level = 0
                    p.font.size = Pt(16)

            # 添加样式预览区域
            left = Inches(0.5)
            top = Inches(4)
            width = Inches(9)
            height = Inches(2)
            textbox = slide.shapes.add_textbox(left, top, width, height)
            text_frame = textbox.text_frame
            text_frame.text = "样式预览:"

            # 添加示例文本
            p = text_frame.add_paragraph()
            p.text = "这是一个示例文本，展示样式效果"
            p.font.size = Pt(18)

            # 尝试应用一些基本样式
            try:
                if 'color:' in properties:
                    color_match = re.search(r'color:\s*(#[0-9a-fA-F]{3,6}|rgba?\([^)]+\)|[a-zA-Z]+)', properties)
                    if color_match:
                        color_value = color_match.group(1)
                        if color_value.startswith('#'):
                            p.font.color.rgb = RGBColor.from_string(color_value[1:])
                        elif color_value in CSS_COLORS:
                            p.font.color.rgb = CSS_COLORS[color_value]

                if 'font-size:' in properties:
                    size_match = re.search(r'font-size:\s*(\d+)(px|pt|em|%)', properties)
                    if size_match:
                        size_value = int(size_match.group(1))
                        p.font.size = Pt(size_value)

                if 'font-weight:' in properties:
                    if 'bold' in properties:
                        p.font.bold = True
            except:
                pass  # 忽略样式应用错误

        # 保存PPT
        base_name = os.path.splitext(os.path.basename(css_file_path))[0]
        output_path = os.path.join(output_folder, f"{base_name}_styles.pptx")
        prs.save(output_path)

        return f"成功创建: {output_path}"

    except Exception as e:
        return f"处理 {os.path.basename(css_file_path)} 时出错: {str(e)}"


# 常见CSS颜色映射
CSS_COLORS = {
    'black': RGBColor(0, 0, 0),
    'white': RGBColor(255, 255, 255),
    'red': RGBColor(255, 0, 0),
    'green': RGBColor(0, 128, 0),
    'blue': RGBColor(0, 0, 255),
    'yellow': RGBColor(255, 255, 0),
    'purple': RGBColor(128, 0, 128),
    'orange': RGBColor(255, 165, 0),
    'gray': RGBColor(128, 128, 128),
    'darkblue': RGBColor(0, 0, 139),
    'lightblue': RGBColor(173, 216, 230),
}


class CSSToPPTConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("CSS转PPT转换工具")
        self.root.geometry("800x600")

        # CSS文件夹路径
        self.css_folder = tk.StringVar()
        # 输出文件夹路径
        self.output_folder = tk.StringVar()

        self.create_widgets()

    def create_widgets(self):
        # 主框架
        main_frame = tk.Frame(self.root, padx=10, pady=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # CSS文件夹选择
        css_frame = tk.Frame(main_frame)
        css_frame.pack(fill=tk.X, pady=5)

        tk.Label(css_frame, text="CSS文件夹:").pack(side=tk.LEFT)
        tk.Entry(css_frame, textvariable=self.css_folder, width=50).pack(side=tk.LEFT, padx=5)
        tk.Button(css_frame, text="浏览", command=self.browse_css_folder).pack(side=tk.LEFT)

        # 输出文件夹选择
        output_frame = tk.Frame(main_frame)
        output_frame.pack(fill=tk.X, pady=5)

        tk.Label(output_frame, text="输出文件夹:").pack(side=tk.LEFT)
        tk.Entry(output_frame, textvariable=self.output_folder, width=50).pack(side=tk.LEFT, padx=5)
        tk.Button(output_frame, text="浏览", command=self.browse_output_folder).pack(side=tk.LEFT)

        # 转换按钮
        button_frame = tk.Frame(main_frame)
        button_frame.pack(pady=10)

        tk.Button(button_frame, text="开始转换", command=self.start_conversion, bg="lightblue",
                  font=("Arial", 12)).pack(side=tk.LEFT, padx=5)
        tk.Button(button_frame, text="清空日志", command=self.clear_log, bg="lightgreen", font=("Arial", 12)).pack(
            side=tk.LEFT, padx=5)

        # 日志区域
        log_frame = tk.Frame(main_frame)
        log_frame.pack(fill=tk.BOTH, expand=True, pady=10)

        tk.Label(log_frame, text="转换日志:").pack(anchor=tk.W)
        self.log_area = scrolledtext.ScrolledText(log_frame, height=20)
        self.log_area.pack(fill=tk.BOTH, expand=True)

        # 状态栏
        self.status = tk.StringVar()
        self.status.set("就绪")
        status_bar = tk.Label(self.root, textvariable=self.status, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def browse_css_folder(self):
        folder = filedialog.askdirectory(title="选择包含CSS文件的文件夹")
        if folder:
            self.css_folder.set(folder)
            # 自动设置输出文件夹
            if not self.output_folder.get():
                self.output_folder.set(os.path.join(folder, "PPT输出"))

    def browse_output_folder(self):
        folder = filedialog.askdirectory(title="选择输出PPT的文件夹")
        if folder:
            self.output_folder.set(folder)

    def start_conversion(self):
        css_folder = self.css_folder.get()
        output_folder = self.output_folder.get()

        if not css_folder or not output_folder:
            messagebox.showerror("错误", "请先选择CSS文件夹和输出文件夹")
            return

        if not os.path.exists(css_folder):
            messagebox.showerror("错误", "CSS文件夹不存在")
            return

        # 创建输出文件夹
        if not os.path.exists(output_folder):
            os.makedirs(output_folder)

        # 在后台线程中执行转换
        self.status.set("正在转换...")
        thread = threading.Thread(target=self.convert_files, args=(css_folder, output_folder))
        thread.daemon = True
        thread.start()

    def convert_files(self, css_folder, output_folder):
        self.log("开始转换CSS文件")

        # 查找所有CSS文件
        css_files = []
        for file in os.listdir(css_folder):
            if file.endswith('.css'):
                css_files.append(os.path.join(css_folder, file))

        if not css_files:
            self.log("在指定文件夹中未找到CSS文件")
            self.status.set("完成 - 未找到CSS文件")
            return

        self.log(f"找到 {len(css_files)} 个CSS文件")

        # 转换每个CSS文件
        success_count = 0
        for i, css_file in enumerate(css_files, 1):
            self.log(f"处理文件 {i}/{len(css_files)}: {os.path.basename(css_file)}")
            result = create_css_ppt(css_file, output_folder)
            self.log(result)

            if result.startswith("成功创建"):
                success_count += 1

        # 转换完成
        self.log(f"转换完成! 成功转换 {success_count}/{len(css_files)} 个文件")
        self.status.set(f"完成 - 成功转换 {success_count}/{len(css_files)} 个文件")
        messagebox.showinfo("完成", f"转换完成! 成功转换 {success_count}/{len(css_files)} 个文件")

    def log(self, message):
        """添加消息到日志区域"""
        self.log_area.insert(tk.END, message + "\n")
        self.log_area.see(tk.END)
        self.root.update_idletasks()

    def clear_log(self):
        """清空日志区域"""
        self.log_area.delete(1.0, tk.END)


if __name__ == "__main__":
    root = tk.Tk()
    app = CSSToPPTConverter(root)
    root.mainloop()