import os
import sys
import json
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from datetime import datetime
import tkinter as tk
from tkinter import messagebox, ttk, scrolledtext, filedialog, simpledialog, font
import uuid
import pickle
import re
import docx
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
import win32print
import win32api
import tempfile
import subprocess
import win32com.client
import threading
import math
import time
import pythoncom  # 添加pythoncom模块导入
import random
import platform
try:
    from PIL import Image, ImageDraw, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False


# ======================================================================
# V1.7 界面风格（默认 Claude 风格，可切换 苹果风格 / 经典原版）
# ======================================================================
THEMES = {
    "classic": {
        "label": "经典原版",
        "font": "黑体",
        "title_font": "黑体",
    },
    "apple": {
        "label": "苹果风格",
        "font": "微软雅黑",
        "title_font": "微软雅黑",
        "bg": "#F5F5F7",
        "card": "#FFFFFF",
        "field": "#FFFFFF",
        "text": "#1D1D1F",
        "sub": "#6E6E73",
        "border": "#D2D2D7",
        "border_hover": "#B5B5BD",
        "shadow": "#E2E2E7",
        "accent": "#0071E3",
        "accent_active": "#0062C4",
        "accent_pressed": "#0051A8",
        "btn": "#FFFFFF",
        "btn_active": "#EFEFF4",
        "btn_pressed": "#E5E5EA",
        "thead": "#E8E8ED",
        "select_bg": "#E5F0FF",
        "select_fg": "#0071E3",
        "scroll": "#C7C7CC",
        "radius": 8,
        "btn_radius": 8,
        "card_radius": 10,
    },
    "claude": {
        "label": "Claude 风格",
        "font": "微软雅黑",
        "title_font": "宋体",
        "bg": "#F4F1EA",           # Claude 暖宣纸画布
        "card": "#FAF8F3",         # Claude 暖白纸分组面
        "field": "#FFFFFF",        # 干净白底输入框（在暖纸上柔和凸显）
        "text": "#2B2823",         # 深暖墨文字
        "sub": "#6E6A60",          # 次级暖灰标签
        "border": "#DDD7C9",       # 柔和暖灰描边
        "border_hover": "#C2BAA8", # 悬停微深描边
        "shadow": "#E5DFD3",       # 底部极淡阴影线
        "accent": "#C96442",       # Claude 标志性陶土橙
        "accent_active": "#B85737",
        "accent_pressed": "#A34B2D",
        "btn": "#FCFBF8",          # 暖白次按钮
        "btn_active": "#EFECE3",   # 暖沙悬停
        "btn_pressed": "#E5E0D3",  # 暖沙按下
        "thead": "#ECE8DD",
        "select_bg": "#F5E6DE",
        "select_fg": "#B0563A",
        "scroll": "#CFC8B8",
        "radius": 8,
        "btn_radius": 8,
        "card_radius": 10,
    },
}


def _make_rounded_photo(w, h, radius, fill, outer_bg, outline=None, outline_w=1, shadow=None):
    """4× 超采样圆角 + 单次 Blit 大尺寸 RGB 贴图（避免 Tk 9-slice 平铺循环，启动 <10ms、重绘 <5ms）"""
    scale = 4
    c = radius + 3  # 单角区域尺寸
    mini = c * 2 + 4
    sw, sh = mini * scale, mini * scale
    sr = radius * scale
    so = max(1, int(round(outline_w * scale)))
    bottom_extra = scale if shadow else 0

    small = Image.new("RGB", (sw, sh), outer_bg)
    draw = ImageDraw.Draw(small)
    pad = scale // 2
    if shadow:
        draw.rounded_rectangle([pad, pad + scale, sw - pad - 1, sh - pad - 1], radius=sr, fill=shadow)
    draw.rounded_rectangle(
        [pad, pad, sw - pad - 1, sh - pad - 1 - bottom_extra],
        radius=sr,
        fill=fill,
        outline=outline,
        width=so if outline else 0,
    )
    resample = getattr(Image, "Resampling", Image).LANCZOS
    small = small.resize((mini, mini), resample)

    if w <= mini and h <= mini:
        return ImageTk.PhotoImage(small)

    # 将 4× 超采样后的圆角与边拼装到目标大尺寸画布，让 Tk 9-slice 只需 1 次 Blit 无需平铺
    out = Image.new("RGB", (w, h), fill)
    # 4 条直边（由小图中心 1px 拉伸）
    top_strip = small.crop((c, 0, c + 1, c)).resize((w - 2 * c, c))
    bot_strip = small.crop((c, mini - c, c + 1, mini)).resize((w - 2 * c, c))
    left_strip = small.crop((0, c, c, c + 1)).resize((c, h - 2 * c))
    right_strip = small.crop((mini - c, c, mini, c + 1)).resize((c, h - 2 * c))
    out.paste(top_strip, (c, 0))
    out.paste(bot_strip, (c, h - c))
    out.paste(left_strip, (0, c))
    out.paste(right_strip, (w - c, c))
    # 4 个抗锯齿圆角
    out.paste(small.crop((0, 0, c, c)), (0, 0))
    out.paste(small.crop((mini - c, 0, mini, c)), (w - c, 0))
    out.paste(small.crop((0, mini - c, c, mini)), (0, h - c))
    out.paste(small.crop((mini - c, mini - c, mini, mini)), (w - c, h - c))
    return ImageTk.PhotoImage(out)


def _make_chevron_photo(color, bg_color, w=22, h=20):
    """4× 超采样绘制纯 RGB 精致圆润下拉小箭头（零 Alpha 混合）"""
    scale = 4
    img = Image.new("RGB", (w * scale, h * scale), bg_color)
    draw = ImageDraw.Draw(img)
    cx, cy = (w * scale) // 2, (h * scale) // 2
    dx, dy = 4 * scale, 2 * scale
    lw = int(1.6 * scale)
    draw.line([(cx - dx, cy - dy), (cx, cy + dy), (cx + dx, cy - dy)], fill=color, width=lw, joint="curve")
    resample = getattr(Image, "Resampling", Image).LANCZOS
    return ImageTk.PhotoImage(img.resize((w, h), resample))


def get_app_dir():
    """程序所在目录：兼容 PyInstaller --onefile 打包（修复打包后 config 落入临时目录的问题）"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def read_theme_key():
    """读取风格：命令行 --theme=xxx 优先，其次 config/ui_settings.json，默认 Claude 风格"""
    for arg in sys.argv[1:]:
        if arg.startswith("--theme="):
            key = arg.split("=", 1)[1].strip()
            if key in THEMES:
                return key
    for name in ("config", "CONFIG"):
        path = os.path.join(get_app_dir(), name, "ui_settings.json")
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    key = json.load(f).get("theme", "claude")
                    if key in THEMES:
                        return key
            except Exception:
                pass
            break
    return "claude"


THEME_KEY = read_theme_key()
THEME = THEMES[THEME_KEY]
UI_FONT = THEME["font"]
TITLE_FONT = THEME["title_font"]


def theme_color(name, default):
    return THEME.get(name, default)

class LoadingDialog(tk.Toplevel):
    """创建一个带有加载动画的对话框"""
    def __init__(self, parent, title="处理中", message="正在处理，请稍候...", size=30):
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.configure(bg='white')
        self.transient(parent)  # 设置为父窗口的临时窗口
        self.grab_set()  # 模态窗口
        self.focus_set()  # 获取焦点
        
        # 居中显示
        window_width = 300
        window_height = 150
        position_x = parent.winfo_x() + (parent.winfo_width() - window_width) // 2
        position_y = parent.winfo_y() + (parent.winfo_height() - window_height) // 2
        self.geometry(f"{window_width}x{window_height}+{position_x}+{position_y}")
        
        # 创建加载动画容器
        canvas_frame = tk.Frame(self, bg='white')
        canvas_frame.pack(pady=10)
        
        # 创建画布用于绘制动画
        self.canvas = tk.Canvas(canvas_frame, width=size, height=size, bg='white', highlightthickness=0)
        self.canvas.pack()
        
        # 添加消息标签
        self.message_label = ttk.Label(self, text=message, font=(UI_FONT, 12), background='white')
        self.message_label.pack(pady=10)
        
        # 初始化动画参数
        self.size = size
        self.angle = 0
        self.running = True
        
        # 开始动画
        self.draw_spinner()
    
    def draw_spinner(self):
        """绘制旋转动画"""
        if not self.running:
            return
            
        # 清除画布
        self.canvas.delete("all")
        
        # 计算中心点
        center = self.size / 2
        
        # 计算外圆半径和内圆半径
        outer_radius = center - 5
        inner_radius = outer_radius * 0.6
        
        # 绘制12个点，角度不同透明度不同
        for i in range(12):
            # 计算点的角度（弧度）
            point_angle = math.radians(self.angle + i * 30)
            
            # 计算透明度（最前面的点最不透明）
            alpha = int(255 * (1 - i / 12))
            color = f"#{alpha:02x}{alpha:02x}{alpha:02x}"
            
            # 计算点的坐标
            x = center + outer_radius * math.cos(point_angle)
            y = center + outer_radius * math.sin(point_angle)
            
            # 绘制圆点
            self.canvas.create_oval(x-3, y-3, x+3, y+3, fill=color, outline="")
        
        # 更新角度
        self.angle = (self.angle + 10) % 360
        
        # 继续动画
        self.after(50, self.draw_spinner)
    
    def update_message(self, message):
        """更新提示消息"""
        self.message_label.config(text=message)
    
    def stop(self):
        """停止动画"""
        self.running = False
        self.destroy()

class SituationReportGenerator:
    def __init__(self, root):
        self.root = root
        self.root.title("情况说明生成器 V1.7")
        self.root.geometry("1054x1054")  # 设置窗口大小为1054*1054
        
        # 非经典风格切换到可着色的 clam 主题（必须在任何 style.configure 之前）
        self.theme_key = THEME_KEY
        if self.theme_key != "classic":
            try:
                ttk.Style().theme_use("clam")
            except tk.TclError:
                pass
            self.root.configure(bg=THEME["bg"])
        
        # 设置程序图标（使用程序真实目录，避免工作目录不同时找不到）
        try:
            self.root.iconbitmap(os.path.join(get_app_dir(), 'config', 'icon.ico'))
        except:
            pass
            
        # 初始化错误提示记录集合
        self.id_error_shown = set()
        
        # 配置应用程序字体样式
        self.root.option_add('*Font', '黑体 14')
        
        # 配置菜单字体较大的样式
        self.menu_font = font.Font(family=UI_FONT, size=16, weight="bold")
        self.combo_font = font.Font(family=UI_FONT, size=14)
        
        # 获取程序所在目录，用于保存配置和数据文件
        self.app_dir = get_app_dir()
        # 创建配置保存目录
        self.config_dir = os.path.join(self.app_dir, "CONFIG")
        if not os.path.exists(self.config_dir):
            os.makedirs(self.config_dir)
            
        # 创建文档保存目录（用户的Documents文件夹）
        self.doc_dir = os.path.join(os.path.expanduser("~"), "Documents", "安置房分配协议")
        if not os.path.exists(self.doc_dir):
            os.makedirs(self.doc_dir)
        
        # 存储控件原始尺寸的字典
        self.original_widget_sizes = {}
        
        # 配置菜单
        self.menu_bar = tk.Menu(root)
        root.config(menu=self.menu_bar)
        
        # 添加文件菜单
        self.file_menu = tk.Menu(self.menu_bar, tearoff=0, font=self.combo_font)
        self.menu_bar.add_cascade(label="文件", menu=self.file_menu, font=self.menu_font)
        
        # 添加使用说明菜单
        self.help_guide_menu = tk.Menu(self.menu_bar, tearoff=0, font=self.combo_font)
        self.menu_bar.add_cascade(label="使用说明", menu=self.help_guide_menu, font=self.menu_font)
        self.help_guide_menu.add_command(label="查看使用说明", command=self.show_readme)
        
        # 添加帮助菜单
        self.help_menu = tk.Menu(self.menu_bar, tearoff=0, font=self.combo_font)
        self.menu_bar.add_cascade(label="帮助", menu=self.help_menu, font=self.menu_font)
        self.help_menu.add_command(label="关于", command=self.show_about)
        
        # 添加界面风格菜单（切换后自动重启生效）
        self.theme_menu = tk.Menu(self.menu_bar, tearoff=0, font=self.combo_font)
        self.menu_bar.add_cascade(label="界面风格", menu=self.theme_menu, font=self.menu_font)
        self.theme_var = tk.StringVar(value=THEME_KEY)
        for key in ("classic", "apple", "claude"):
            self.theme_menu.add_radiobutton(
                label=THEMES[key]["label"],
                value=key,
                variable=self.theme_var,
                command=lambda k=key: self.switch_theme(k),
            )
        
        # 创建顶部按钮区域
        self.top_frame = ttk.Frame(root)
        self.top_frame.pack(fill=tk.X, padx=10, pady=5)
        
        # 创建左上角按钮容器
        left_button_frame = ttk.Frame(self.top_frame)
        left_button_frame.pack(side=tk.LEFT)
        
        # 添加"打开文档"按钮到左上角
        open_docs_btn = ttk.Button(
            left_button_frame, 
            text="打开文档", 
            command=self.open_documents_folder,
            style="Large.TButton",
            width=10
        )
        open_docs_btn.pack(side=tk.LEFT, padx=5)
        
        # 添加"清除当前信息"按钮
        clear_btn = ttk.Button(
            left_button_frame, 
            text="清除当前信息", 
            command=self.clear_form,
            style="Large.TButton",
            width=12
        )
        clear_btn.pack(side=tk.LEFT, padx=5)
        
        # 创建右上角按钮容器
        right_button_frame = ttk.Frame(self.top_frame)
        right_button_frame.pack(side=tk.RIGHT)
        
        # 绑定全局点击事件，用于隐藏自动完成列表框
        self.root.bind('<Button-1>', self.on_global_click)
        
        # 加载上次保存的界面比例
        self.scale_factor = self.load_ui_scale()  # 加载保存的比例，默认为1.0
        
        # 添加"调整界面"按钮到右上角
        self.scale_var = tk.StringVar()
        # 将加载的比例转换为显示格式
        scale_percent = f"{int(self.scale_factor * 100)}%"
        self.scale_var.set(scale_percent)
        self.scale_options = ["100%", "90%", "80%", "70%"]
        
        # 配置下拉菜单样式以使用较大字体
        style = ttk.Style()
        style.configure('TMenubutton', font=(UI_FONT, 14))
        
        scale_menu = ttk.OptionMenu(
            right_button_frame,
            self.scale_var,
            self.scale_var.get(),
            *self.scale_options,
            command=self.change_scale
        )
        scale_menu.configure(width=5)
        
        # 设置下拉菜单的字体
        root.option_add('*TCombobox*Listbox.font', self.combo_font)
        
        scale_menu.pack(side=tk.RIGHT, padx=5)
        
        # 创建标签显示"界面比例:"
        scale_label = ttk.Label(right_button_frame, text="界面比例:", font=(UI_FONT, 14))
        scale_label.pack(side=tk.RIGHT, padx=5)
        
        # 创建数据输入区域（占满整个窗口）
        self.data_frame = ttk.Frame(root)
        self.data_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(4, 2))
        
        # 设置数据输入区域
        self.setup_data_area()
        
        # 创建苹果风格按钮
        self.create_apple_style_button()
        
        # 创建按钮区域 - 移至底部中间
        button_frame = ttk.Frame(self.root)
        button_frame.pack(fill=tk.X, pady=(6, 8))  # V1.7：紧凑边距，保证一屏完整显示无滚动条
        self.button_frame = button_frame
        
        # 创建一个居中的容器
        center_frame = ttk.Frame(button_frame)
        center_frame.pack(expand=True)
        
        # 设置"生成情况说明"按钮 - 变大、圆角风格、居中放置
        generate_btn = ttk.Button(
            center_frame, 
            text="生成情况说明", 
            command=self.generate_report, 
            takefocus=0,
            style="Apple.TButton",
            width=30  # 增大按钮宽度
        )
        generate_btn.pack(side=tk.LEFT, padx=10, pady=4)
        
        # 设置"直接打印"按钮 - 与生成按钮样式一致
        print_btn = ttk.Button(
            center_frame, 
            text="直接打印", 
            command=self.print_report, 
            takefocus=0,
            style="Apple.TButton",
            width=30  # 与生成按钮宽度一致
        )
        print_btn.pack(side=tk.LEFT, padx=10, pady=4)
        
        # 创建状态栏
        self.status_var = tk.StringVar()
        self.status_var.set("就绪")
        self.status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        
        # 初始化变量
        self.apartment_frames = []
        
        # 数据列表，用于存储可选择的人员信息
        self.person_data = []
        
        # 添加第一个默认公寓表单
        self.add_apartment_frame()
        # 添加第二个默认公寓表单
        self.add_apartment_frame()
        
        # 加载最近文件列表
        self.recent_files = []
        self.load_recent_files()
        self.update_recent_files_menu()
        
        # 设置窗口大小为根据比例计算的值（1054x960，1080p 屏幕可完整一屏展示无滚动条）
        base_width = 1054
        base_height = 960
        new_width = int(base_width * self.scale_factor)
        new_height = int(base_height * self.scale_factor)
        
        # 计算窗口居中显示的位置
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        x_position = (screen_width - new_width) // 2
        y_position = (screen_height - new_height) // 2
        
        # 设置窗口大小和位置，格式为"宽x高+x+y"
        self.root.geometry(f"{new_width}x{new_height}+{x_position}+{y_position}")
        self.root.resizable(True, True)  # V1.7：允许拖动窗口四边/边角自由缩放
        self.root.minsize(760, 600)
        
        # 如果加载的比例不是100%，立即应用缩放效果
        if self.scale_factor != 1.0:
            self.apply_scale(self.scale_factor)
        
        # 恢复上次关闭时的窗口宽度与位置（高度随内容自动贴合扩展）
        self._last_content_req_h = 0
        self._fit_height_job = None
        saved_geometry = self._read_ui_settings().get("v17_geometry")
        if saved_geometry and re.match(r"^\d+x\d+\+-?\d+\+-?\d+$", saved_geometry):
            self.root.geometry(saved_geometry)
        
        # 应用界面风格配色（经典原版不做任何改动）
        self.apply_theme_colors()
        
        # 首次渲染完成后，让窗口高度精准贴合当前内容（无多余留白、无滚动条）
        self.root.after_idle(self._fit_window_height)
            
        # 注册窗口关闭事件，保存当前界面比例
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def _read_ui_settings(self):
        """读取 ui_settings.json 全部设置（字典）"""
        ui_config_path = os.path.join(self.config_dir, "ui_settings.json")
        if os.path.exists(ui_config_path):
            try:
                with open(ui_config_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    if isinstance(data, dict):
                        return data
            except Exception:
                pass
        return {}

    def _write_ui_settings(self, **updates):
        """合并写入 ui_settings.json（不覆盖其他已有设置）"""
        settings = self._read_ui_settings()
        settings.update(updates)
        ui_config_path = os.path.join(self.config_dir, "ui_settings.json")
        try:
            with open(ui_config_path, 'w', encoding='utf-8') as f:
                json.dump(settings, f, ensure_ascii=False)
        except Exception:
            print("保存界面设置失败")

    def _init_rounded_elements(self, style):
        """使用 Pillow 4×超采样构建纯 RGB 抗锯齿圆角九宫格 ttk 元素（零透明混合，毫秒级响应）"""
        if not HAS_PIL or getattr(self, "_rounded_elements_ready", False):
            return
        t = THEME
        r = t.get("radius", 8)
        br = t.get("btn_radius", 8)
        cr = t.get("card_radius", 10)
        bg = t["bg"]
        cbg = t["card"]

        imgs = {}

        # 1. 画布上的输入框（外角 = bg）与卡片内的输入框（外角 = card）— 足够宽以消除 Tk 平铺循环
        imgs["entry_normal"] = _make_rounded_photo(640, 48, r, fill=t["field"], outer_bg=bg, outline=t["border"], outline_w=1)
        imgs["entry_hover"] = _make_rounded_photo(640, 48, r, fill=t["field"], outer_bg=bg, outline=t["border_hover"], outline_w=1)
        imgs["entry_focus"] = _make_rounded_photo(640, 48, r, fill=t["field"], outer_bg=bg, outline=t["accent"], outline_w=2)

        imgs["card_entry_normal"] = _make_rounded_photo(640, 48, r, fill=t["field"], outer_bg=cbg, outline=t["border"], outline_w=1)
        imgs["card_entry_hover"] = _make_rounded_photo(640, 48, r, fill=t["field"], outer_bg=cbg, outline=t["border_hover"], outline_w=1)
        imgs["card_entry_focus"] = _make_rounded_photo(640, 48, r, fill=t["field"], outer_bg=cbg, outline=t["accent"], outline_w=2)

        # 2. 画布上的按钮 & 卡片内的按钮
        imgs["btn_normal"] = _make_rounded_photo(260, 48, br, fill=t["btn"], outer_bg=bg, outline=t["border"], outline_w=1, shadow=t["shadow"])
        imgs["btn_hover"] = _make_rounded_photo(260, 48, br, fill=t["btn_active"], outer_bg=bg, outline=t["border_hover"], outline_w=1, shadow=t["shadow"])
        imgs["btn_pressed"] = _make_rounded_photo(260, 48, br, fill=t["btn_pressed"], outer_bg=bg, outline=t["border_hover"], outline_w=1)

        imgs["card_btn_normal"] = _make_rounded_photo(260, 48, br, fill=t["btn"], outer_bg=cbg, outline=t["border"], outline_w=1, shadow=t["shadow"])
        imgs["card_btn_hover"] = _make_rounded_photo(260, 48, br, fill=t["btn_active"], outer_bg=cbg, outline=t["border_hover"], outline_w=1, shadow=t["shadow"])
        imgs["card_btn_pressed"] = _make_rounded_photo(260, 48, br, fill=t["btn_pressed"], outer_bg=cbg, outline=t["border_hover"], outline_w=1)

        # 3. 底部主操作按钮（Claude 陶土橙 10px 圆角实心，外角 = bg）
        imgs["pri_normal"] = _make_rounded_photo(420, 56, br + 2, fill=t["accent"], outer_bg=bg, shadow=t["shadow"])
        imgs["pri_hover"] = _make_rounded_photo(420, 56, br + 2, fill=t["accent_active"], outer_bg=bg, shadow=t["shadow"])
        imgs["pri_pressed"] = _make_rounded_photo(420, 56, br + 2, fill=t["accent_pressed"], outer_bg=bg)

        # 4. 分区卡片边框（Claude 暖白纸 10px 圆角容器，单次 Blit 无平铺）
        imgs["card"] = _make_rounded_photo(1400, 560, cr, fill=cbg, outer_bg=bg, outline=t["border"], outline_w=1)

        # 5. 下拉精致箭头（纯 RGB）
        imgs["arrow_field_normal"] = _make_chevron_photo(t["sub"], t["field"])
        imgs["arrow_field_hover"] = _make_chevron_photo(t["accent"], t["field"])
        imgs["arrow_btn_normal"] = _make_chevron_photo(t["sub"], t["btn"])
        imgs["arrow_btn_hover"] = _make_chevron_photo(t["accent"], t["btn_active"])

        self._theme_images = imgs

        style.element_create(
            "Claude.Entry.field", "image", imgs["entry_normal"],
            ("focus", imgs["entry_focus"]),
            ("hover", imgs["entry_hover"]),
            border=r + 1, width=20, height=24, sticky="nsew",
        )
        style.element_create(
            "Claude.CardEntry.field", "image", imgs["card_entry_normal"],
            ("focus", imgs["card_entry_focus"]),
            ("hover", imgs["card_entry_hover"]),
            border=r + 1, width=20, height=24, sticky="nsew",
        )
        style.element_create(
            "Claude.Btn.bg", "image", imgs["btn_normal"],
            ("pressed", imgs["btn_pressed"]),
            ("active", imgs["btn_hover"]),
            border=br + 1, width=20, height=24, sticky="nsew",
        )
        style.element_create(
            "Claude.CardBtn.bg", "image", imgs["card_btn_normal"],
            ("pressed", imgs["card_btn_pressed"]),
            ("active", imgs["card_btn_hover"]),
            border=br + 1, width=20, height=24, sticky="nsew",
        )
        style.element_create(
            "Claude.Primary.bg", "image", imgs["pri_normal"],
            ("pressed", imgs["pri_pressed"]),
            ("active", imgs["pri_hover"]),
            border=br + 3, width=24, height=28, sticky="nsew",
        )
        style.element_create(
            "Claude.Card.border", "image", imgs["card"],
            border=cr + 1, width=24, height=24, sticky="nsew",
        )
        style.element_create(
            "Claude.Combo.arrow", "image", imgs["arrow_field_normal"],
            ("active", imgs["arrow_field_hover"]),
            ("focus", imgs["arrow_field_hover"]),
            sticky="",
        )
        style.element_create(
            "Claude.Menu.arrow", "image", imgs["arrow_btn_normal"],
            ("active", imgs["arrow_btn_hover"]),
            sticky="",
        )
        self._rounded_elements_ready = True

    def apply_theme_colors(self):
        """按当前风格给 ttk 控件统一着色并应用 Claude/Apple 圆角部件"""
        if self.theme_key == "classic":
            return
        t = THEME
        style = ttk.Style()
        self._init_rounded_elements(style)
        use_rounded = getattr(self, "_rounded_elements_ready", False)
        card_bg = t["card"] if use_rounded else t["bg"]

        style.configure(".", background=t["bg"], foreground=t["text"], bordercolor=t["border"],
                        lightcolor=t["bg"], darkcolor=t["bg"], troughcolor=t["bg"],
                        focuscolor=t["accent"], selectbackground=t["select_bg"],
                        selectforeground=t["select_fg"], fieldbackground=t["field"])
        style.configure("TFrame", background=t["bg"])
        style.configure("Table.TFrame", background=card_bg)
        style.configure("CardInner.TFrame", background=card_bg)
        style.configure("TLabel", background=t["bg"], foreground=t["text"])
        style.configure("Card.TLabel", background=card_bg, foreground=t["text"])
        style.configure("Head.TLabel", background=t["bg"], foreground=t["accent"],
                        font=(UI_FONT, int(14 * self.scale_factor), "bold"))
        style.configure("TableHeader.TLabel", background=card_bg, foreground=t["sub"])

        # 分区框：Claude 10px 圆角暖白纸容器（background 保持画布色，消除标题背后白条）
        if use_rounded:
            style.layout("TLabelframe", [("Claude.Card.border", {"sticky": "nswe"})])
            style.configure("TLabelframe", background=t["bg"], padding=(10, 4))
            style.configure("TLabelframe.Label", background=t["bg"], foreground=t["sub"],
                            font=(UI_FONT, max(10, int(11 * self.scale_factor)), "bold"))
        else:
            style.configure("TLabelframe", background=t["bg"], bordercolor=t["border"],
                            lightcolor=t["border"], darkcolor=t["border"], relief="solid", borderwidth=1)
            style.configure("TLabelframe.Label", background=t["bg"], foreground=t["sub"],
                            font=(UI_FONT, max(10, int(11 * self.scale_factor)), "bold"))

        # 普通 / 大号 / 加减号按钮：画布与卡片各用对应外角 RGB 贴图（零透明混合）
        btn_layout = [
            ("Claude.Btn.bg", {"sticky": "nswe", "children": [
                ("Button.padding", {"sticky": "nswe", "children": [
                    ("Button.label", {"sticky": "nswe"})
                ]})
            ]})
        ]
        card_btn_layout = [
            ("Claude.CardBtn.bg", {"sticky": "nswe", "children": [
                ("Button.padding", {"sticky": "nswe", "children": [
                    ("Button.label", {"sticky": "nswe"})
                ]})
            ]})
        ]
        for name in ("TButton", "Large.TButton"):
            if use_rounded:
                style.layout(name, btn_layout)
                style.configure(name, background=t["bg"], foreground=t["text"], relief="flat", focusthickness=0)
            else:
                style.configure(name, background=t["btn"], foreground=t["text"], bordercolor=t["border"],
                                lightcolor=t["btn"], darkcolor=t["btn"], relief="solid", borderwidth=1, focusthickness=0)
            style.map(name, foreground=[("pressed", t["text"]), ("active", t["text"])])

        if use_rounded:
            style.layout("CardLarge.TButton", card_btn_layout)
            style.configure("CardLarge.TButton", background=card_bg, foreground=t["text"],
                            font=(UI_FONT, int(14 * self.scale_factor)),
                            padding=(max(5, int(8 * self.scale_factor)), max(2, int(2 * self.scale_factor))),
                            relief="flat", focusthickness=0)
            style.layout("AddOwner.TButton", card_btn_layout)
            style.configure("AddOwner.TButton", background=card_bg, foreground=t["accent"], relief="flat", focusthickness=0)
        else:
            style.configure("AddOwner.TButton", background=t["btn"], foreground=t["accent"], bordercolor=t["border"],
                            lightcolor=t["btn"], darkcolor=t["btn"], relief="solid", borderwidth=1, focusthickness=0)
        style.map("AddOwner.TButton", foreground=[("active", t["accent_active"])])

        # 删除按钮专用样式（画布版 + 卡片版）：悬停文字温柔变红，不刺眼
        if use_rounded:
            style.layout("Delete.TButton", btn_layout)
            style.configure("Delete.TButton", background=t["bg"], foreground=t["sub"],
                            font=(UI_FONT, int(13 * self.scale_factor)),
                            padding=(max(4, int(6 * self.scale_factor)), max(2, int(2 * self.scale_factor))),
                            relief="flat", focusthickness=0)
            style.map("Delete.TButton", foreground=[("active", "#B9382C"), ("pressed", "#991B1B")])
            style.layout("CardDelete.TButton", card_btn_layout)
            style.configure("CardDelete.TButton", background=card_bg, foreground=t["sub"],
                            font=(UI_FONT, int(13 * self.scale_factor)),
                            padding=(max(4, int(6 * self.scale_factor)), max(2, int(2 * self.scale_factor))),
                            relief="flat", focusthickness=0)
            style.map("CardDelete.TButton", foreground=[("active", "#B9382C"), ("pressed", "#991B1B")])

        # 底部主按钮：Claude 陶土橙 10px 圆角大按钮
        if use_rounded:
            style.layout("Apple.TButton", [
                ("Claude.Primary.bg", {"sticky": "nswe", "children": [
                    ("Button.padding", {"sticky": "nswe", "children": [
                        ("Button.label", {"sticky": "nswe"})
                    ]})
                ]})
            ])
        else:
            style.layout("Apple.TButton", [
                ("Button.border", {"sticky": "nswe", "border": "1", "children": [
                    ("Button.padding", {"sticky": "nswe", "children": [
                        ("Button.label", {"sticky": "nswe"})
                    ]})
                ]})
            ])
        style.configure("Apple.TButton", background=t["bg"], foreground="#FFFFFF",
                        relief="flat", font=(UI_FONT, int(14 * self.scale_factor), "bold"),
                        padding=(int(16 * self.scale_factor), max(3, int(4 * self.scale_factor))))
        style.map("Apple.TButton", foreground=[("active", "#FFFFFF"), ("pressed", "#FFFFFF")])

        # 输入框：画布版 & 卡片版各用纯 RGB 圆角贴图
        entry_layout = [
            ("Claude.Entry.field", {"sticky": "nswe", "children": [
                ("Entry.padding", {"sticky": "nswe", "children": [
                    ("Entry.textarea", {"sticky": "nswe"})
                ]})
            ]})
        ]
        card_entry_layout = [
            ("Claude.CardEntry.field", {"sticky": "nswe", "children": [
                ("Entry.padding", {"sticky": "nswe", "children": [
                    ("Entry.textarea", {"sticky": "nswe"})
                ]})
            ]})
        ]
        ep_x = max(5, int(6 * self.scale_factor))
        ep_y = max(1, int(2 * self.scale_factor))
        for name in ("TEntry", "Tall.TEntry", "Table.TEntry", "TableCell.TEntry"):
            if use_rounded:
                style.layout(name, entry_layout)
            style.configure(name, fieldbackground=t["field"], foreground=t["text"],
                            insertcolor=t["text"], padding=(ep_x, ep_y))
        if use_rounded:
            style.layout("Card.TEntry", card_entry_layout)
            style.configure("Card.TEntry", fieldbackground=t["field"], foreground=t["text"],
                            insertcolor=t["text"], padding=(ep_x, ep_y),
                            font=(UI_FONT, int(14 * self.scale_factor)))

        # 下拉框（均位于房源卡片内，使用卡片外角 RGB 贴图 + 纯 RGB 箭头）
        combo_layout = [
            ("Claude.CardEntry.field", {"sticky": "nswe", "children": [
                ("Claude.Combo.arrow", {"side": "right", "sticky": "ns"}),
                ("Combobox.padding", {"expand": "1", "sticky": "nswe", "children": [
                    ("Combobox.textarea", {"sticky": "nswe"})
                ]})
            ]})
        ]
        for name in ("TCombobox", "Tall.TCombobox", "Table.TCombobox"):
            if use_rounded:
                style.layout(name, combo_layout)
            style.configure(name, fieldbackground=t["field"], background=t["field"], foreground=t["text"],
                            insertcolor=t["text"], padding=(ep_x, ep_y))
            style.map(name, fieldbackground=[("readonly", t["field"])])
        self.root.option_add("*TCombobox*Listbox.background", t["field"])
        self.root.option_add("*TCombobox*Listbox.foreground", t["text"])
        self.root.option_add("*TCombobox*Listbox.selectBackground", t["select_bg"])
        self.root.option_add("*TCombobox*Listbox.selectForeground", t["select_fg"])

        # 界面比例下拉按钮：圆角暖白 + 纯 RGB 小箭头
        if use_rounded:
            style.layout("TMenubutton", [
                ("Claude.Btn.bg", {"sticky": "nswe", "children": [
                    ("Claude.Menu.arrow", {"side": "right", "sticky": "ns"}),
                    ("Menubutton.padding", {"expand": "1", "sticky": "we", "children": [
                        ("Menubutton.label", {"side": "left", "sticky": ""})
                    ]})
                ]})
            ])
            style.configure("TMenubutton", background=t["bg"], foreground=t["text"], padding=(8, 2), relief="flat")
        else:
            style.configure("TMenubutton", background=t["btn"], foreground=t["text"], bordercolor=t["border"],
                            lightcolor=t["btn"], darkcolor=t["btn"], arrowcolor=t["sub"], relief="solid", borderwidth=1)
            style.map("TMenubutton", background=[("active", t["btn_active"])])

        # 滚动条
        style.configure("Vertical.TScrollbar", background=t["scroll"], troughcolor=t["bg"],
                        bordercolor=t["bg"], lightcolor=t["scroll"], darkcolor=t["scroll"],
                        arrowcolor=t["sub"], relief="flat")
        style.map("Vertical.TScrollbar", background=[("active", t["sub"])])

        # 按钮内边距同步缩放
        style.configure("AddOwner.TButton", padding=(0, ep_y))
        style.configure("Large.TButton", padding=(max(5, int(8 * self.scale_factor)), max(2, int(2 * self.scale_factor))))

        # 同步卡片内部子控件背景为 card_bg，避免出现双色块拼缝
        self._apply_card_surfaces(use_rounded)

        # 状态栏、非 ttk 控件
        self.status_bar.configure(relief=tk.FLAT, foreground=t["sub"])
        self.root.configure(bg=t["bg"])
        self.canvas.configure(bg=t["bg"])

    def _apply_card_surfaces(self, use_rounded):
        """将项目信息与房源分配卡片内部的子容器统一设为暖白纸底色，消除拼缝"""
        if not use_rounded:
            return
        for lf_name in ("info_frame", "property_frame"):
            lf = getattr(self, lf_name, None)
            if lf is not None:
                self._set_card_bg_recursive(lf)
        # 家庭成员第1行"户主:"使用陶土橙加粗强调
        if getattr(self, "member_frames", None):
            first_children = self.member_frames[0].winfo_children()
            if first_children and isinstance(first_children[0], ttk.Label):
                first_children[0].configure(style="Head.TLabel")
        # 家庭成员与房源删除按钮应用 Delete.TButton 样式
        for mframe in getattr(self, "member_frames", []):
            for ch in mframe.winfo_children():
                if isinstance(ch, ttk.Button) and ch["text"] == "删除":
                    ch.configure(style="Delete.TButton")
        for apt in getattr(self, "apartment_frames", []):
            if "delete_btn" in apt:
                apt["delete_btn"].configure(style="CardDelete.TButton")

    def _set_card_bg_recursive(self, widget):
        for ch in widget.winfo_children():
            if isinstance(ch, ttk.Frame):
                ch.configure(style="CardInner.TFrame")
            elif isinstance(ch, ttk.Label):
                cur = ch.cget("style")
                if cur != "TableHeader.TLabel":
                    ch.configure(style="Card.TLabel")
            elif isinstance(ch, ttk.Entry) and not isinstance(ch, ttk.Combobox):
                ch.configure(style="Card.TEntry")
            elif isinstance(ch, ttk.Button):
                txt = ch["text"]
                if txt == "删除":
                    ch.configure(style="CardDelete.TButton")
                elif txt not in ("+", "-"):
                    ch.configure(style="CardLarge.TButton")
            if hasattr(ch, "winfo_children"):
                self._set_card_bg_recursive(ch)

    def switch_theme(self, key):
        """切换界面风格：保存设置后自动重启程序"""
        if key == self.theme_key:
            return
        if not messagebox.askyesno("切换界面风格",
                                   f"切换为「{THEMES[key]['label']}」需要重启程序，\n当前未生成的内容不会保留，确定切换吗？"):
            self.theme_var.set(self.theme_key)
            return
        self._write_ui_settings(theme=key, scale_factor=self.scale_factor,
                                v17_geometry=self.root.geometry())
        self.save_recent_files()
        try:
            if getattr(sys, "frozen", False):
                subprocess.Popen([sys.executable])
            else:
                subprocess.Popen([sys.executable, os.path.abspath(__file__)])
        except Exception as e:
            messagebox.showerror("重启失败", f"请手动重新打开程序：{e}")
        self.root.destroy()
        
    def load_ui_scale(self):
        """加载保存的界面比例设置"""
        ui_config_path = os.path.join(self.config_dir, "ui_settings.json")
        if os.path.exists(ui_config_path):
            try:
                with open(ui_config_path, 'r', encoding='utf-8') as f:
                    ui_settings = json.load(f)
                    return ui_settings.get("scale_factor", 1.0)
            except:
                return 1.0  # 默认100%比例
        return 1.0
        
    def save_ui_scale(self):
        """保存当前界面比例与窗口尺寸（合并写入，不覆盖风格等其他设置）"""
        self._write_ui_settings(scale_factor=self.scale_factor, v17_geometry=self.root.geometry())
            
    def on_close(self):
        """窗口关闭时的处理"""
        # 保存当前界面比例
        self.save_ui_scale()
        # 保存其他配置
        self.save_recent_files()
        # 关闭窗口
        self.root.destroy()
        
    def change_scale(self, value):
        """根据选择的比例调整界面大小和字体"""
        # 解析比例值（去掉百分号并转换为浮点数）
        scale = float(value.replace('%', '')) / 100.0
        
        # 保存当前比例
        old_scale = self.scale_factor
        self.scale_factor = scale
        
        # 应用缩放
        self.apply_scale(scale)
        
        # 更新状态栏提示
        self.status_var.set(f"界面比例已调整为 {value}")
        
    def apply_scale(self, scale):
        """应用缩放比例到所有UI元素"""
        # 计算新的窗口尺寸
        base_width = 1054
        base_height = 960
        new_width = int(base_width * scale)
        new_height = int(base_height * scale)
        
        # 获取当前窗口位置
        current_geometry = self.root.geometry()
        # 从geometry字符串中提取位置信息 "widthxheight+x+y"
        position_part = current_geometry.split('+', 1)
        if len(position_part) > 1:
            position = '+' + position_part[1]  # 保留 "+x+y" 部分
        else:
            # 如果没有位置信息，使用当前位置
            position = ''
        
        # 调整窗口大小但保持位置不变
        self.root.geometry(f"{new_width}x{new_height}{position}")
        
        # 先允许窗口调整大小，进行缩放后再禁止调整
        self.root.resizable(True, True)
        
        # 创建或重新配置样式
        style = ttk.Style()
        style.configure(
            "Large.TButton",
            font=(UI_FONT, int(14 * scale)),  # 调整字体
            padding=(int(15 * scale), int(8 * scale)),  # 调整内边距
            width=int(10 * scale)  # 调整宽度，确保文字完整显示
        )
        
        # 根据比例调整字体大小和控件样式
        self.update_font_sizes(scale)
        
        # 调整控件尺寸
        self.update_widget_sizes(scale)
        
        # V1.7：应用更改后保持窗口可自由缩放
        self.root.resizable(True, True)
        
        # 切换比例后重新套用风格配色并让窗口高度贴合新字号内容
        if hasattr(self, "theme_key") and hasattr(self, "status_bar"):
            self.apply_theme_colors()
            self._last_content_req_h = 0
            self._schedule_fit_height()
        
        # 触发一次动态控件的更新 - 确保动态添加的控件也得到正确缩放
        self.update_dynamic_elements(scale)
        
        # 确保"添加人员"按钮文字显示完整
        if hasattr(self, 'add_person_btn'):
            self.add_person_btn.configure(text="添加人员", width=int(10 * scale))
    
    def update_dynamic_elements(self, scale):
        """更新动态添加的控件的缩放比例"""
        # 确保"添加人员"按钮缩放正确
        if hasattr(self, 'add_person_btn'):
            self._update_widget_fonts_recursive(self.add_person_btn, scale)
            self._update_widget_sizes_recursive(self.add_person_btn, scale)
        
        # 更新所有家庭成员行的控件 
        for frame in self.member_frames:
            for child in frame.winfo_children():
                self._update_widget_fonts_recursive(child, scale)
                self._update_widget_sizes_recursive(child, scale)
                
                # 特别处理删除按钮，确保样式一致
                if isinstance(child, ttk.Button) and child['text'] == "删除":
                    child.configure(style='Large.TButton')
        
        # 更新所有公寓行的控件
        for apt in self.apartment_frames:
            # 更新主要控件
            for child in apt["frame"].winfo_children():
                self._update_widget_fonts_recursive(child, scale)
                self._update_widget_sizes_recursive(child, scale)
            
            # 更新所有者容器
            for child in apt["owners_container"].winfo_children():
                self._update_widget_fonts_recursive(child, scale)
                self._update_widget_sizes_recursive(child, scale)
                
                # 特别处理加号和减号按钮，确保样式一致
                if isinstance(child, ttk.Button) and (child['text'] == "+" or child['text'] == "-"):
                    child.configure(style='AddOwner.TButton')
                    
    def update_font_sizes(self, scale):
        """根据缩放比例更新所有控件的字体大小"""
        # 获取所有样式
        style = ttk.Style()
        
        # 定义基础字体大小
        base_font_sizes = {
            'TLabel': 14,
            'Tall.TEntry': 14,
            'Large.TButton': 14,
            'Apple.TButton': 14,
            'TableHeader.TLabel': 14,
            'Table.TEntry': 14,
            'Tall.TCombobox': 14,
            'AddOwner.TButton': 14,
            'TLabelframe.Label': 14,  # 添加LabelFrame标题
            'title': 24,  # 主标题
            'section': 16  # 章节标题
        }
        
        # 更新各样式字体大小
        for style_name, base_size in base_font_sizes.items():
            font_size = int(base_size * scale)
            try:
                style.configure(style_name, font=(UI_FONT, font_size))
            except tk.TclError:
                # 如果样式不存在，跳过
                continue
        
        # 更新下拉列表字体
        self.root.option_add('*TCombobox*Listbox.font', (UI_FONT, int(14 * scale)))
        
        # 处理特殊控件的字体
        for widget in self.root.winfo_children():
            self._update_widget_fonts_recursive(widget, scale)
        
        # 直接处理主标题
        self._find_and_update_title(self.root, scale)
    
    def _find_and_update_title(self, parent, scale):
        """查找并更新主标题和章节标题的字体"""
        style = ttk.Style()
        
        for widget in parent.winfo_children():
            try:
                # 检查是不是标题文本
                if isinstance(widget, (ttk.Label, tk.Label)):
                    text = widget.cget('text')
                    if text == "集体土地安置房分配协议":
                        # 这是主标题
                        widget.configure(font=(TITLE_FONT, int(24 * scale), "bold"))
                    elif text in ["家庭成员", "项目信息", "安置达成以下分配协议"]:
                        # 这些是章节标题
                        if "(" in text:  # 如果包含括号（例如"家庭成员(0人)"），保留该部分
                            widget.configure(font=(UI_FONT, int(16 * scale), "bold"))
                        else:
                            widget.configure(font=(UI_FONT, int(16 * scale), "bold"))
                    # 处理表单字段标签 - 更全面的匹配
                    elif ":" in text or text in ["姓名", "身份证号码", "拆迁项目名称", "安置小区名称",
                                               "楼号", "单元号", "房号", "户型面积", "归属人", "操作"]:
                        widget.configure(font=(UI_FONT, int(14 * scale)))
                
                # 处理LabelFrame的标题
                elif isinstance(widget, ttk.LabelFrame):
                    # 创建自定义样式
                    custom_style = f"Custom.TLabelframe.{int(scale*100)}"
                    style.configure(f"{custom_style}.Label", font=(UI_FONT, int(14 * scale)))
                    widget.configure(style=custom_style)
            except (tk.TclError, AttributeError) as e:
                # print(f"Error updating title: {e}")
                pass
            
            # 递归处理子控件
            if hasattr(widget, 'winfo_children'):
                self._find_and_update_title(widget, scale)
    
    def _update_widget_fonts_recursive(self, widget, scale):
        """递归更新所有控件的字体大小"""
        try:
            # 检查是否为标签类型控件并且有特殊字体
            if isinstance(widget, (ttk.Label, tk.Label)):
                font = widget.cget('font')
                if font:
                    if isinstance(font, tuple):
                        family, size = font[0], font[1]
                        new_size = int(size * scale)
                        # 检查是否有额外属性如bold
                        if len(font) > 2:
                            widget.configure(font=(family, new_size) + font[2:])
                        else:
                            widget.configure(font=(family, new_size))
                    elif isinstance(font, str):
                        # 处理字符串形式的字体
                        try:
                            if font.startswith('{'):
                                # 解析复杂字体格式，如 "{黑体} 24 bold"
                                parts = font.strip('{}').split()
                                if len(parts) >= 2:
                                    family = parts[0]
                                    size = float(parts[1])
                                    new_size = int(size * scale)
                                    
                                    # 重建字体字符串
                                    if len(parts) > 2:  # 包含样式，如bold
                                        new_font = f"{{{family}}} {new_size} {' '.join(parts[2:])}"
                                    else:
                                        new_font = f"{{{family}}} {new_size}"
                                    
                                    widget.configure(font=new_font)
                        except:
                            pass
                # 对于没有显式设置字体的标签，应用默认字体缩放
                else:
                    # 检查是否为表单字段标签
                    text = widget.cget('text')
                    if text in ["户主:", "姓名:", "身份证号码:", "拆迁项目名称:", "安置小区名称:", 
                               "楼号", "单元号", "房号", "户型面积", "归属人", "操作"]:
                        widget.configure(font=(UI_FONT, int(14 * scale)))
            
            # 处理Text控件
            elif isinstance(widget, tk.Text):
                font = widget.cget('font')
                if font:
                    if isinstance(font, tuple):
                        family, size = font[0], font[1]
                        new_size = int(size * scale)
                        widget.configure(font=(family, new_size))
            
            # 处理普通tk控件
            elif isinstance(widget, (tk.Button, tk.Entry)):
                font = widget.cget('font')
                if font:
                    if isinstance(font, tuple):
                        family, size = font[0], font[1]
                        new_size = int(size * scale)
                        widget.configure(font=(family, new_size))
        except (tk.TclError, AttributeError):
            # 忽略不支持font属性的控件
            pass
        
        # 递归处理所有子控件
        if hasattr(widget, 'winfo_children'):
            for child in widget.winfo_children():
                self._update_widget_fonts_recursive(child, scale)
    
    def update_widget_sizes(self, scale):
        """更新所有控件的尺寸"""
        # 更新所有ttk控件的尺寸
        style = ttk.Style()
        
        # 更新按钮和输入框的内边距
        padding_configs = {
            'Apple.TButton': (int(20 * scale), int(10 * scale)),
            'Large.TButton': (int(15 * scale), int(8 * scale)),
            'Tall.TEntry': (int(5 * scale), int(10 * scale)),
            'Tall.TCombobox': (int(5 * scale), int(10 * scale)),
            'AddOwner.TButton': (int(0), int(10 * scale))
        }
        
        for style_name, padding in padding_configs.items():
            try:
                style.configure(style_name, padding=padding)
            except tk.TclError:
                continue
        
        # 递归更新所有控件的尺寸
        self._update_widget_sizes_recursive(self.root, scale)
    
    def _update_widget_sizes_recursive(self, widget, scale):
        """递归更新所有控件尺寸"""
        # 跳过+/-号按钮的尺寸调整，保持固定大小
        if isinstance(widget, ttk.Button) and widget['text'] in ["+", "-"]:
            return
            
        widget_id = str(widget)
        
        # 根据控件类型调整尺寸
        if isinstance(widget, ttk.Entry) or isinstance(widget, ttk.Combobox):
            # 检查是否有原始尺寸信息
            if hasattr(self, 'original_widget_sizes') and widget_id in self.original_widget_sizes:
                original_width = self.original_widget_sizes[widget_id]
                widget.configure(width=int(original_width * scale))
                
        # 特殊类型的标签和按钮也需要调整尺寸
        elif isinstance(widget, ttk.Label) and hasattr(widget, 'configure') and 'width' in widget.configure():
            if hasattr(self, 'original_widget_sizes') and widget_id in self.original_widget_sizes:
                original_width = self.original_widget_sizes[widget_id]
                widget.configure(width=int(original_width * scale))
                
        elif isinstance(widget, ttk.Button) and widget['text'] == "删除":
            # 删除按钮使用固定尺寸
            if hasattr(self, 'original_widget_sizes') and widget_id in self.original_widget_sizes:
                original_width = self.original_widget_sizes[widget_id]
                widget.configure(width=int(original_width * scale))
        
        # 递归处理子控件
        for child in widget.winfo_children():
            self._update_widget_sizes_recursive(child, scale)
    
    def create_apple_style_button(self):
        """创建苹果风格的按钮样式"""
        style = ttk.Style()
        
        # 配置苹果风格按钮
        style.configure(
            'Apple.TButton',
            font=(UI_FONT, 14),  # 增大字体
            padding=(20, 10),  # 增大内边距
            relief='flat',
            background='#0078d7',
            foreground='white'
        )
        
        # 设置鼠标悬停效果
        style.map(
            'Apple.TButton',
            background=[('active', '#005bb5'), ('disabled', '#cccccc')],
            foreground=[('disabled', '#999999')]
        )
        
        # 配置大号按钮样式 - 增加固定宽度
        style.configure(
            "Large.TButton",
            font=(UI_FONT, 14),  # 修改字体
            padding=(15, 8),  # 增大内边距
            width=10  # 增加宽度，确保文字完整显示
        )
        
        # 配置输入框样式，保证所有输入框高度一致
        style.configure(
            "Tall.TEntry",
            padding=(5, 10),  # 增大内边距，确保与表格中的输入框一致
            font=(UI_FONT, 14)  # 统一字体
        )
        
        # 配置下拉框中的列表样式（设置字体大小）
        self.root.option_add('*TCombobox*Listbox.font', (UI_FONT, 14))  # 增大下拉列表字体
        
        # 为了确保按钮样式正确显示，我们需要覆盖一些默认的ttk样式
        style.layout("Apple.TButton", [
            ("Button.padding", {
                "children": [
                    ("Button.label", {"sticky": "nswe"})
                ],
                "sticky": "nswe"
            })
        ])
        
        # 设置按钮内部填充
        style.configure("Apple.TButton.padding", padding=8)
    
    def load_recent_files(self):
        """加载最近文件列表"""
        recent_files_path = os.path.join(self.config_dir, "recent_files.json")
        if os.path.exists(recent_files_path):
            try:
                with open(recent_files_path, 'r', encoding='utf-8') as f:
                    self.recent_files = json.load(f)
            except:
                self.recent_files = []
    
    def save_recent_files(self):
        """保存最近文件列表"""
        recent_files_path = os.path.join(self.config_dir, "recent_files.json")
        try:
            with open(recent_files_path, 'w', encoding='utf-8') as f:
                json.dump(self.recent_files, f, ensure_ascii=False)
        except:
            print("保存最近文件列表失败")
    
    def update_recent_files_menu(self):
        """更新最近文件菜单 - 直接显示在文件菜单中"""
        # 完全清空菜单
        self.file_menu.delete(0, 'end')
        
        # 先添加最近文件
        if not self.recent_files:
            self.file_menu.add_command(label="无最近文件", state=tk.DISABLED)
        else:
            # 添加最近文件列表
            for file_path in self.recent_files:
                # 提取文件名，不显示完整路径
                file_name = os.path.basename(file_path)
                self.file_menu.add_command(
                    label=file_name,
                    command=lambda path=file_path: self.load_data_from_file(path)
                )
        
        # 最后添加退出选项
        self.file_menu.add_separator()
        self.file_menu.add_command(label="退出", command=self.root.quit)
    
    def add_to_recent_files(self, file_path):
        """添加文件到最近文件列表"""
        # 如果文件已在列表中，先移除
        if file_path in self.recent_files:
            self.recent_files.remove(file_path)
        
        # 添加到列表最前面
        self.recent_files.insert(0, file_path)
        
        # 限制列表长度为10
        if len(self.recent_files) > 10:
            self.recent_files = self.recent_files[:10]
        
        # 保存列表并更新菜单
        self.save_recent_files()
        self.update_recent_files_menu()
    
    def load_data_from_file(self, file_path):
        """从文件加载数据"""
        try:
            if not os.path.exists(file_path):
                messagebox.showerror("错误", f"文件不存在: {file_path}")
                # 从最近文件列表中移除
                if file_path in self.recent_files:
                    self.recent_files.remove(file_path)
                    self.save_recent_files()
                    self.update_recent_files_menu()
                return
            
            with open(file_path, 'rb') as f:
                data = pickle.load(f)
            
            # 先清空当前表单
            self.clear_form(confirm=False)
            
            # 加载家庭成员（V1.7修复：行数不够时补足全部行；按序号赋值，避免重名成员错位）
            members = data.get("members", [])
            while len(self.member_name_vars) < len(members):
                self.add_family_member_row()
            for idx, member in enumerate(members):
                self.member_name_vars[idx].set(member.get("name", ""))
                self.member_id_vars[idx].set(member.get("id_card", ""))
            
            # 加载项目信息
            self.project_var.set(data.get("project", ""))
            self.community_var.set(data.get("community", ""))
            
            # 加载房产信息
            apartments = data.get("apartments", [])
            # 确保有足够的房产行
            while len(self.apartment_frames) < len(apartments):
                self.add_apartment_frame()
            
            # 填充房产信息
            for i, apt in enumerate(apartments):
                if i < len(self.apartment_frames):
                    apt_frame = self.apartment_frames[i]
                    apt_frame["building"].set(apt.get("building", ""))
                    apt_frame["unit"].set(apt.get("unit", ""))
                    apt_frame["room"].set(apt.get("room", ""))
                    apt_frame["area"].set(apt.get("area", ""))
                    
                    # 设置所有者
                    owners = apt.get("owners", [])
                    # 确保有足够的所有者行
                    while len(apt_frame["owner_vars"]) < len(owners):
                        self.add_owner_to_apartment(apt_frame)
                    
                    # 填充所有者信息
                    for j, owner in enumerate(owners):
                        if j < len(apt_frame["owner_vars"]):
                            apt_frame["owner_vars"][j].set(owner.get("name", ""))
                            apt_frame["id_card_vars"][j].set(owner.get("id_card", ""))
            
            # 更新统计数据
            self.update_person_data()
            
            # 不显示弹窗提示，只更新状态栏
            self.status_var.set(f"已加载数据: {os.path.basename(file_path)}")
            
            # 将此文件添加到最近文件列表的最前面
            self.add_to_recent_files(file_path)
            
        except Exception as e:
            messagebox.showerror("错误", f"加载数据失败: {str(e)}")
            self.status_var.set("加载数据失败")

    def save_data_to_file(self, file_path):
        """保存数据到文件"""
        try:
            # 确保目录存在
            dir_path = os.path.dirname(file_path)
            if not os.path.exists(dir_path):
                os.makedirs(dir_path)
            
            # 收集数据
            data = self.collect_data()
            
            # 序列化数据并保存
            with open(file_path, 'wb') as f:
                pickle.dump(data, f)
            
            # 添加到最近文件列表
            self.add_to_recent_files(file_path)
            
            return True
        except Exception as e:
            messagebox.showerror("错误", f"保存数据失败: {str(e)}")
            return False
    
    def setup_data_area(self):
        """设置数据输入区域，完全匹配Excel模板布局"""
        # 创建主容器框架，使用Canvas和滚动条
        main_container = ttk.Frame(self.data_frame)
        main_container.pack(fill=tk.BOTH, expand=True)
        
        # 创建Canvas和垂直滚动条
        self.canvas = tk.Canvas(main_container, bd=0, highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(main_container, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        
        # 布局Canvas（滚动条改用 place 浮在右侧留白处，显示/隐藏时不挤压 canvas 宽度，彻底消除二次全屏重排）
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        # 在Canvas上创建一个框架放置内容
        self.data_scroll_frame = ttk.Frame(self.canvas)
        self.canvas_frame = self.canvas.create_window((0, 0), window=self.data_scroll_frame, anchor="nw")
        
        # 绑定事件以调整滚动区域
        self.data_scroll_frame.bind("<Configure>", self._configure_scroll_region)
        self.canvas.bind("<Configure>", self._configure_canvas)
        
        # 绑定鼠标滚轮事件
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)
        
        # 主标题
        title_frame = ttk.Frame(self.data_scroll_frame)
        title_frame.pack(fill=tk.X, pady=(4, 6))
        
        title_label = ttk.Label(title_frame, text="集体土地安置房分配协议", font=(TITLE_FONT, 24, "bold"))
        title_label.pack()
        
        # 家庭成员区域 - 包含添加成员按钮
        family_header_frame = ttk.Frame(self.data_scroll_frame)
        family_header_frame.pack(fill=tk.X, padx=15, pady=(6, 6))
        
        family_title_label = ttk.Label(family_header_frame, text="家庭成员", font=(UI_FONT, 16, "bold"))
        family_title_label.pack(side=tk.LEFT, padx=5)  # 修改字体
        
        # 不再显示人数
        # self.members_count_label = ttk.Label(family_header_frame, text="(0人)", font=(UI_FONT, 16))
        # self.members_count_label.pack(side=tk.LEFT, padx=(0, 5))
        
        # 将"添加人员"按钮移动到家庭成员标签右侧，设置takefocus=0使Tab键跳过此按钮
        self.add_person_btn = ttk.Button(family_header_frame, text="添加人员", command=self.add_family_member, takefocus=0, style='Large.TButton', width=10)
        self.add_person_btn.pack(side=tk.LEFT, padx=5)
        
        # 创建家庭成员容器
        self.family_container = ttk.Frame(self.data_scroll_frame)
        self.family_container.pack(fill=tk.X, padx=15, pady=5)  # 增加内边距
        
        # 家庭成员列表和变量
        self.member_name_vars = []
        self.member_id_vars = []
        self.member_entries = []
        self.member_frames = []
        
        # 默认添加4个家庭成员输入框
        for _ in range(4):
            self.add_family_member_row()
        
        # 项目信息 - 减少内边距
        info_frame = ttk.LabelFrame(self.data_scroll_frame, text="项目信息", padding=8)
        info_frame.pack(fill=tk.X, padx=15, pady=6)
        self.info_frame = info_frame
        
        # 第一行
        ttk.Label(info_frame, text="拆迁项目名称:", font=(UI_FONT, 14)).grid(row=0, column=0, sticky=tk.W, padx=8, pady=5)  # 减少上下间距
        self.project_var = tk.StringVar()
        self.project_entry = ttk.Entry(info_frame, textvariable=self.project_var, width=int(50 * self.scale_factor), font=(UI_FONT, 14), style='Tall.TEntry')
        self.project_entry.grid(row=0, column=1, sticky=tk.W, padx=8, pady=5)  # 减少上下间距
        
        # 第二行 - 修改为"安置小区名称"
        ttk.Label(info_frame, text="安置小区名称:", font=(UI_FONT, 14)).grid(row=1, column=0, sticky=tk.W, padx=8, pady=5)  # 减少上下间距
        self.community_var = tk.StringVar()
        self.community_entry = ttk.Entry(info_frame, textvariable=self.community_var, width=int(50 * self.scale_factor), font=(UI_FONT, 14), style='Tall.TEntry')
        self.community_entry.grid(row=1, column=1, sticky=tk.W, padx=8, pady=5)  # 减少上下间距
        
        # 初始化历史记录
        self.community_history = []
        self.project_history = []
        self.load_community_history()
        self.load_project_history()
        
        # 预设的安置小区数据
        preset_communities = [
            "东方都市",
            "龙门悦府",
            "晨阳滟澜山",
            "山水宸院南院",
            "陈梁嘉苑",
            "燕阳嘉苑",
            "燕山公馆",
            "燕山新村",
            "大成天下",
            "陶店家园（南苑）",
            "徐桥嘉苑",
            "徐桥嘉苑南苑"
        ]
        
        # 为输入框添加自动完成功能（动态读取最新历史列表，新增项目/小区当场生效无需重启）
        self.setup_autocomplete(self.project_entry, lambda: self.project_history)
        self.setup_autocomplete(self.community_entry, lambda: self.community_history, preset_communities)
        
        # 保留标签但设为空
        self.apartments_count_label = ttk.Label(info_frame, text="", font=(UI_FONT, 14))
        self.apartments_count_label.grid(row=1, column=2, sticky=tk.W, padx=8, pady=5)
        
        # 房产信息区域
        self.property_frame = ttk.LabelFrame(self.data_scroll_frame, text="安置达成以下分配协议", padding=8)
        self.property_frame.pack(fill=tk.X, padx=15, pady=8)
        
        # 表格主容器
        self.table_container = ttk.Frame(self.property_frame)
        self.table_container.pack(fill=tk.BOTH, expand=True)
        
        # 创建表格风格的布局 - 更符合图片风格
        self.create_apartment_table_header()
        
        # 添加房产按钮 - 居中放置，设置takefocus=0使Tab键跳过此按钮
        btn_frame = ttk.Frame(self.property_frame)
        btn_frame.pack(fill=tk.X, pady=(6, 4))
        
        add_apt_btn = ttk.Button(btn_frame, text="添加房源", command=self.add_apartment_frame, width=20, takefocus=0, style='Large.TButton')
        add_apt_btn.pack(side=tk.TOP)
    
    def create_apartment_table_header(self):
        """创建房产表格的表头 - 更符合图片样式"""
        # 设置表格样式
        style = ttk.Style()
        # 使用与程序其他部分一致的字体设置
        style.configure("Table.TFrame", background="#ffffff")
        style.configure("TableHeader.TLabel", font=(UI_FONT, 14), anchor="center", background="#f0f0f0")  # 表头字体
        style.configure("TableCell.TEntry", padding=3, font=(UI_FONT, 14))  # 单元格字体
        
        # 设置+/-按钮的样式，不随缩放变化
        style.configure("AddOwner.TButton", font=(UI_FONT, 14, "bold"), padding=(0, 8))  # 按钮字体和内边距
        
        # 设置下拉框样式，增加高度
        style.configure('Tall.TCombobox', padding=(5, 10), font=(UI_FONT, 14))  # 增加下拉框高度与输入框一致
        
        # 表头列名和宽度
        headers = ["楼号", "单元号", "房号", "户型面积", "归属人", "", "身份证号码", "操作"]
        # V1.7：圆角部件微调列宽，确保 18 位身份证与删除按钮完整不截断
        widths = [7, 7, 7, 12, 13, 4, 28, 7] if self.theme_key != "classic" else [8, 8, 8, 14, 14, 4, 28, 8]
        
        # 创建表头行 - 使用实时对齐第一行真实输入框坐标的方式，保证任何窗口宽度/缩放下 0 像素误差居中对齐
        header_h = max(24, int(30 * self.scale_factor))
        self.header_frame = ttk.Frame(self.table_container, height=header_h)
        self.header_frame.pack(fill=tk.X, pady=(0, 2))
        self.header_frame.pack_propagate(False)
        
        self.table_header_labels = []
        for key, text in (
            ("building", "楼号"),
            ("unit", "单元号"),
            ("room", "房号"),
            ("area", "户型面积"),
            ("owner", "归属人"),
            ("id_card", "身份证号码"),
        ):
            lbl = ttk.Label(self.header_frame, text=text, style="TableHeader.TLabel", anchor="center")
            self.table_header_labels.append((key, lbl))
        
        self.header_frame.bind("<Configure>", lambda _e: self.root.after_idle(self._sync_table_header_alignment))
        
        # 表格容器框架 - 只包含数据行，不包含标题
        self.table_frame = ttk.Frame(self.table_container, style="Table.TFrame")
        self.table_frame.pack(fill=tk.X, pady=(0, 5))
        
        # 数据行容器
        self.apartments_container = ttk.Frame(self.table_frame, style="Table.TFrame")
        self.apartments_container.pack(fill=tk.X)
        
        # 存储列宽信息供添加行时使用
        self.column_widths = widths
    
    def _sync_table_header_alignment(self):
        """将表头各列标签精准居中对齐到第一套房源真实输入框的 X 坐标与宽度（0像素误差）"""
        if not getattr(self, "apartment_frames", None) or not getattr(self, "table_header_labels", None):
            return
        try:
            self.header_frame.configure(height=max(24, int(30 * self.scale_factor)))
            apt0 = self.apartment_frames[0]
            ref_widgets = {
                "building": apt0["building_entry"],
                "unit": apt0["unit_entry"],
                "room": apt0["room_entry"],
                "area": apt0["area_entry"],
                "owner": apt0["owner_combos"][0] if apt0["owner_combos"] else None,
                "id_card": apt0["id_entries"][0] if apt0["id_entries"] else None,
            }
            base_x = self.header_frame.winfo_rootx()
            for key, lbl in self.table_header_labels:
                w = ref_widgets.get(key)
                if w is None or not w.winfo_exists():
                    continue
                ww = w.winfo_width()
                if ww <= 1:
                    continue
                rx = w.winfo_rootx() - base_x
                lbl.place(x=rx, y=0, width=ww, relheight=1.0)
        except tk.TclError:
            pass
    
    def _on_mousewheel(self, event):
        """处理鼠标滚轮事件（内容放得下时不滚动，避免页面上下乱跳）"""
        if not self._content_overflows():
            return
        self.canvas.yview_scroll(int(-1*(event.delta/120)), "units")
    
    def add_family_member_row(self):
        """添加一行家庭成员输入"""
        row_idx = len(self.member_name_vars)
        
        # 创建一个frame来包含这行的输入
        member_frame = ttk.Frame(self.family_container)
        # 家庭成员卡片行间距适度紧凑
        member_frame.pack(fill=tk.X, pady=2)
        
        name_var = tk.StringVar()
        id_var = tk.StringVar()
        
        # 为不同缩放比例定义精确的控件尺寸
        sizes = {
            1.0: {  # 100%
                'name_label_width': 8,
                'name_entry_width': 18,
                'id_label_width': 14,
                'id_entry_width': 28,
                'delete_btn_width': 10,
                'font_size': 14
            },
            0.9: {  # 90%
                'name_label_width': 7,
                'name_entry_width': 16,
                'id_label_width': 13,
                'id_entry_width': 25,
                'delete_btn_width': 9,
                'font_size': 13
            },
            0.8: {  # 80%
                'name_label_width': 6,
                'name_entry_width': 14,
                'id_label_width': 11,
                'id_entry_width': 22,
                'delete_btn_width': 8,
                'font_size': 11
            },
            0.7: {  # 70%
                'name_label_width': 6,
                'name_entry_width': 13,
                'id_label_width': 10,
                'id_entry_width': 20,
                'delete_btn_width': 7,
                'font_size': 10
            }
        }
        
        # 获取当前缩放比例
        current_scale = getattr(self, 'scale_factor', 1.0)
        
        # 确定当前缩放比例的控件尺寸
        if abs(current_scale - 0.9) < 0.01:  # 90%
            size_key = 0.9
        elif abs(current_scale - 0.8) < 0.01:  # 80%
            size_key = 0.8
        elif abs(current_scale - 0.7) < 0.01:  # 70%
            size_key = 0.7
        else:  # 默认100%
            size_key = 1.0
        
        # 获取当前缩放比例下的尺寸
        dims = sizes[size_key]
        
        # 测量现有输入框的尺寸用于参考（如果有的话）
        if self.member_entries and len(self.member_entries) > 0:
            try:
                # 获取第一个输入框的实际尺寸
                existing_name_entry, existing_id_entry = self.member_entries[0]
                existing_name_width = existing_name_entry.cget('width')
                existing_id_width = existing_id_entry.cget('width')
                
                # 如果存在有效的尺寸，使用它们替代预设值
                if existing_name_width and existing_name_width > 0:
                    dims['name_entry_width'] = existing_name_width
                if existing_id_width and existing_id_width > 0:
                    dims['id_entry_width'] = existing_id_width
            except (tk.TclError, AttributeError, IndexError):
                # 忽略尺寸获取失败的情况
                pass
        
        # 创建控件并应用尺寸
        # 根据行索引决定显示"户主:"还是"姓名:"
        label_text = "户主:" if row_idx == 0 else "姓名:"
        name_label = ttk.Label(member_frame, text=label_text, width=dims['name_label_width'], 
                               font=(UI_FONT, dims['font_size']))
        name_label.pack(side=tk.LEFT, padx=8)
        
        # 仅经典模式保持原逻辑；圆角模式已统一配置样式，动态加行严禁重复 style.configure 避免全屏重绘卡顿
        if self.theme_key == "classic":
            style = ttk.Style()
            style.configure('Tall.TEntry', padding=(5, 10), font=(UI_FONT, dims['font_size']))
        
        name_entry = ttk.Entry(member_frame, textvariable=name_var, width=dims['name_entry_width'], 
                               font=(UI_FONT, dims['font_size']), style='Tall.TEntry')
        name_entry.pack(side=tk.LEFT, padx=8)
        
        id_label = ttk.Label(member_frame, text="身份证号码:", width=dims['id_label_width'], 
                             font=(UI_FONT, dims['font_size']), anchor="w")
        id_label.pack(side=tk.LEFT, padx=8)
        
        id_entry = ttk.Entry(member_frame, textvariable=id_var, width=dims['id_entry_width'], 
                             font=(UI_FONT, dims['font_size']), style='Tall.TEntry')
        id_entry.pack(side=tk.LEFT, padx=8)
        
        del_style = 'Delete.TButton' if getattr(self, '_rounded_elements_ready', False) else 'Large.TButton'
        delete_btn = ttk.Button(member_frame, text="删除", takefocus=0, style=del_style, 
                               width=dims['delete_btn_width'],
                               command=lambda frame=member_frame, idx=row_idx: 
                                        self.delete_family_member(frame, idx))
        delete_btn.pack(side=tk.LEFT, padx=8)
        
        # 存储基准尺寸(100%)用于可能的缩放
        base_dims = sizes[1.0]
        if hasattr(self, 'original_widget_sizes'):
            self.original_widget_sizes[str(name_label)] = base_dims['name_label_width']
            self.original_widget_sizes[str(name_entry)] = base_dims['name_entry_width']
            self.original_widget_sizes[str(id_label)] = base_dims['id_label_width']
            self.original_widget_sizes[str(id_entry)] = base_dims['id_entry_width']
            self.original_widget_sizes[str(delete_btn)] = base_dims['delete_btn_width']
        
        # 存储输入控件
        self.member_entries.append((name_entry, id_entry))
        
        # 当信息改变时，更新人员列表
        name_entry.bind("<KeyRelease>", self.update_person_data)
        id_entry.bind("<KeyRelease>", self.update_person_data)
        
        # 添加身份证号校验逻辑 - 使用FocusOut事件避免每次按键都校验
        id_entry.bind("<FocusOut>", lambda event, entry=id_entry, var=id_var: self.validate_id_card(var, entry))
        
        # 添加身份证号码变化时的重置验证状态
        id_var.trace_add("write", lambda *args, entry=id_entry: self.reset_id_validation(entry))
        
        name_var.trace_add("write", lambda *args: self.update_person_data())
        id_var.trace_add("write", lambda *args: self.update_person_data())
        
        # 绑定回车键，像Excel一样导航到下一行同列位置
        name_entry.bind("<Return>", lambda event: self._focus_next_row_name(row_idx))
        id_entry.bind("<Return>", lambda event: self._focus_next_row_id(row_idx))
        
        self.member_name_vars.append(name_var)
        self.member_id_vars.append(id_var)
        self.member_frames.append(member_frame)
        
        # 初始化标记，用于跟踪是否已经提示过错误
        if not hasattr(self, 'id_error_shown'):
            self.id_error_shown = set()
        
        return member_frame
    
    def add_family_member(self):
        """添加家庭成员"""
        self.add_family_member_row()
        self.update_person_data()
    
    def delete_family_member(self, frame, idx):
        """删除家庭成员"""
        # 至少保留一个家庭成员
        if len(self.member_frames) <= 1:
            messagebox.showinfo("提示", "至少需要保留一个家庭成员")
            return
        
        # V1.7修复：按实际 frame 定位索引，避免多次删除后索引错位
        if frame in self.member_frames:
            idx = self.member_frames.index(frame)
        else:
            return
        
        # 删除UI元素
        frame.destroy()
        
        # 从列表中移除对应的变量和控件
        del self.member_name_vars[idx]
        del self.member_id_vars[idx]
        del self.member_entries[idx]
        del self.member_frames[idx]
        
        # 更新人员数据
        self.update_person_data()
        
        # 重新排列剩余成员：第1行始终显示"户主:"，并刷新删除按钮与回车导航
        self._refresh_member_rows()
    
    def _refresh_member_rows(self):
        """刷新家庭成员行的标签、删除回调与回车导航（删除/加载后调用）"""
        for i, mframe in enumerate(self.member_frames):
            children = mframe.winfo_children()
            if children and isinstance(children[0], ttk.Label):
                children[0].configure(text="户主:" if i == 0 else "姓名:")
                if getattr(self, "_rounded_elements_ready", False):
                    children[0].configure(style="Head.TLabel" if i == 0 else "TLabel")
            for child in children:
                if isinstance(child, ttk.Button) and child['text'] == "删除":
                    child.configure(command=lambda frame=mframe, idx=i: self.delete_family_member(frame, idx))
            name_entry, id_entry = self.member_entries[i]
            name_entry.bind("<Return>", lambda event, r=i: self._focus_next_row_name(r))
            id_entry.bind("<Return>", lambda event, r=i: self._focus_next_row_id(r))
    
    def update_person_data(self, event=None):
        """更新人员数据列表，用于产权人选择"""
        self.person_data = []
        
        # 添加所有家庭成员信息
        for i in range(len(self.member_name_vars)):
            name = self.member_name_vars[i].get().strip()
            id_card = self.member_id_vars[i].get().strip()
            if name:
                self.person_data.append((name, id_card))
        
        # 更新家庭成员总人数 - 但不显示在UI上
        # self.members_count_label.config(text=f"({len(self.person_data)}人)")
        
        # 更新所有房产表单中的下拉菜单选项
        self.update_all_apartment_comboboxes()
        
        # 更新房产总套数 - 但不显示在UI上
        # self.update_apartment_count()
    
    def update_apartment_count(self):
        """更新房产总套数"""
        valid_apartments = 0
        for apt in self.apartment_frames:
            # 只要有一个所有者，就认为是有效房产
            if any(var.get().strip() for var in apt["owner_vars"]):
                valid_apartments += 1
        
        # 不显示总套数
        # self.apartments_count_label.config(text=f"(共{valid_apartments}套)")
    
    def update_all_apartment_comboboxes(self):
        """更新所有房产中的人员选择下拉菜单"""
        names = [""] + [person[0] for person in self.person_data]
        for apt in self.apartment_frames:
            # 更新所有所有者下拉菜单
            for i, combo in enumerate(apt["owner_combos"]):
                current_value = apt["owner_vars"][i].get()
                
                # 设置新的下拉菜单值
                combo["values"] = names
                
                # 如果当前值在新名单中，保持选择
                if current_value in names:
                    apt["owner_vars"][i].set(current_value)
                # 否则清除选择
                elif current_value and current_value not in names:
                    apt["owner_vars"][i].set("")
    
    def on_owner_selected(self, event, owner_var, id_card_var):
        """当产权人被选择时更新身份证号（V1.7：直接绑定变量，删除共有人后不再错位）"""
        selected_name = owner_var.get()
        
        # 根据选择的姓名找到对应的身份证号
        if selected_name:
            for name, id_card in self.person_data:
                if name == selected_name:
                    id_card_var.set(id_card)
                    break
        else:
            # 如果没有选择名字，清空身份证号
            id_card_var.set("")
    
    def add_apartment_frame(self):
        """添加一个新的公寓信息输入框架，使用表格形式 - 更符合图片样式"""
        # 创建行容器 - 经典原版保留 RIDGE 表格框，Claude/苹果风格用干净圆角单元格呼吸间距
        rounded = self.theme_key != "classic"
        if not self.apartment_frames:
            if rounded:
                table_border = ttk.Frame(self.apartments_container, style="CardInner.TFrame")
                table_border.pack(fill=tk.X, pady=(4, 0))
                row_container = ttk.Frame(table_border, style="CardInner.TFrame")
                row_container.pack(fill=tk.X)
            else:
                table_border = ttk.Frame(self.apartments_container, style="Table.TFrame", relief=tk.RIDGE, borderwidth=1)
                table_border.pack(fill=tk.X)
                row_container = ttk.Frame(table_border)
                row_container.pack(fill=tk.X)
        else:
            row_container = self.apartment_frames[0]["container"] if self.apartment_frames else self.apartments_container
        
        # 创建行容器
        row_style = "CardInner.TFrame" if rounded else "Table.TFrame"
        row_frame = ttk.Frame(row_container, style=row_style)
        row_frame.pack(fill=tk.X, pady=(0, 4) if rounded else 0)
        
        # 仅经典原版在首次创建时设置表格样式；圆角模式已由 apply_theme_colors 统一配置，严禁每次重复 style.configure
        if not rounded and not self.apartment_frames:
            style = ttk.Style()
            style.configure('Table.TEntry', font=(UI_FONT, 14))
            style.configure('Table.TCombobox', font=(UI_FONT, 14))
            style.configure('Table.TButton', font=(UI_FONT, 14))
            style.configure('Tall.TCombobox', padding=(5, 10), font=(UI_FONT, 14))
            style.configure('AddOwner.TButton', font=(UI_FONT, 14, 'bold'), padding=(0, 10))
        
        # 使用保存的列宽
        widths = self.column_widths
        cpx = 3 if rounded else 0
        cpy = 2 if rounded else 0
        apt_entry_style = 'Card.TEntry' if getattr(self, '_rounded_elements_ready', False) else 'Tall.TEntry'
        
        # 楼栋号
        building_var = tk.StringVar()
        building_entry = ttk.Entry(row_frame, textvariable=building_var, width=widths[0], 
                                  justify=tk.CENTER, font=(UI_FONT, 14), style=apt_entry_style)
        building_entry.grid(row=0, column=0, sticky="nsew", padx=cpx, pady=cpy)
        
        # 单元号
        unit_var = tk.StringVar()
        unit_entry = ttk.Entry(row_frame, textvariable=unit_var, width=widths[1], 
                              justify=tk.CENTER, font=(UI_FONT, 14), style=apt_entry_style)
        unit_entry.grid(row=0, column=1, sticky="nsew", padx=cpx, pady=cpy)
        
        # 房间号
        room_var = tk.StringVar()
        room_entry = ttk.Entry(row_frame, textvariable=room_var, width=widths[2], 
                              justify=tk.CENTER, font=(UI_FONT, 14), style=apt_entry_style)
        room_entry.grid(row=0, column=2, sticky="nsew", padx=cpx, pady=cpy)
        
        # 面积
        area_var = tk.StringVar()
        area_entry = ttk.Entry(row_frame, textvariable=area_var, width=widths[3], 
                              justify=tk.CENTER, font=(UI_FONT, 14), style=apt_entry_style)
        area_entry.grid(row=0, column=3, sticky="nsew", padx=cpx, pady=cpy)
        
        # 添加所有者容器 - 支持多个所有者
        owners_container = ttk.Frame(row_frame, style=row_style)
        owners_container.grid(row=0, column=4, columnspan=3, sticky="nsew", padx=0, pady=0)
        
        # 存储所有者变量列表
        owner_vars = []
        id_card_vars = []
        owner_combos = []
        
        # 添加第一个默认所有者
        owner_var = tk.StringVar()
        id_card_var = tk.StringVar()
        
        # 产权人
        names = [""] + [person[0] for person in self.person_data]
        owner_combo = ttk.Combobox(owners_container, textvariable=owner_var, values=names, 
                                   width=widths[4], font=(UI_FONT, 14), style='Tall.TCombobox')
        owner_combo.grid(row=0, column=0, sticky="nsew", padx=cpx, pady=cpy)
        
        # "+"按钮 - 只在第一行显示，设置takefocus=0使Tab键跳过此按钮
        add_btn = ttk.Button(owners_container, text="+", width=widths[5], style='AddOwner.TButton', takefocus=0)
        add_btn.grid(row=0, column=1, sticky="nsew", padx=cpx, pady=cpy)
        
        # 身份证号 - 留出右侧圆角呼吸间隙且 18 位完整显示
        id_card_width = widths[6] - 3 if rounded else (widths[6] - 2)
        id_entry = ttk.Entry(owners_container, textvariable=id_card_var, width=id_card_width, 
                            font=(UI_FONT, 14), style=apt_entry_style)
        id_entry.grid(row=0, column=3, sticky="nsew", padx=cpx, pady=cpy)
        
        # 存储第一个所有者
        owner_vars.append(owner_var)
        id_card_vars.append(id_card_var)
        owner_combos.append(owner_combo)
        
        # 删除按钮
        del_style = 'CardDelete.TButton' if getattr(self, '_rounded_elements_ready', False) else 'Large.TButton'
        delete_btn = ttk.Button(row_frame, text="删除", width=widths[7], style=del_style, takefocus=0)
        delete_btn.grid(row=0, column=7, sticky="nsew", padx=cpx, pady=cpy)
        
        # 确保列宽一致
        for i in range(8):
            row_frame.columnconfigure(i, weight=1)
        
        # 获取当前公寓索引，用于回车键导航
        apt_idx = len(self.apartment_frames)
        
        # 存储UI变量的字典 - 使用列表存储多个所有者
        apartment_data = {
            "frame": row_frame,
            "owners_container": owners_container,
            "container": row_container if not self.apartment_frames else self.apartment_frames[0]["container"],
            "building": building_var,
            "unit": unit_var,
            "room": room_var,
            "area": area_var,
            "owner_vars": owner_vars,
            "id_card_vars": id_card_vars,
            "owner_combos": owner_combos,
            "owner_rows": [0],  # 记录每个所有者在container中的行号
            "add_btn": add_btn,
            "delete_btn": delete_btn,
            "building_entry": building_entry,
            "unit_entry": unit_entry,
            "room_entry": room_entry,
            "area_entry": area_entry,
            "id_entries": [id_entry],
            "apt_idx": apt_idx  # 记录公寓索引，用于回车键导航
        }
        
        # 绑定回车键事件 - 像Excel一样垂直导航（V1.7：实时读取房源当前序号，删除房源后不错位）
        a = apartment_data
        building_entry.bind("<Return>", lambda event: self._focus_down_cell(a["apt_idx"], "building_entry"))
        unit_entry.bind("<Return>", lambda event: self._focus_down_cell(a["apt_idx"], "unit_entry"))
        room_entry.bind("<Return>", lambda event: self._focus_down_cell(a["apt_idx"], "room_entry"))
        area_entry.bind("<Return>", lambda event: self._focus_down_cell(a["apt_idx"], "area_entry"))
        owner_combo.bind("<Return>", lambda event, c=owner_combo: self._focus_down_cell(a["apt_idx"], a["owner_combos"].index(c)))
        id_entry.bind("<Return>", lambda event, e=id_entry: self._focus_down_cell(a["apt_idx"], a["id_entries"].index(e), is_id=True))
        
        # 绑定选择事件
        owner_combo.bind("<<ComboboxSelected>>", lambda event, ov=owner_var, iv=id_card_var: 
                         self.on_owner_selected(event, ov, iv))
        
        # 绑定添加所有者按钮事件
        add_btn.configure(command=lambda apt=apartment_data: self.add_owner_to_apartment(apt))
        
        # 配置删除按钮
        delete_btn.configure(command=lambda apt=apartment_data: self.delete_apartment(apt))
        
        # 应用当前缩放比例到新添加的控件
        if hasattr(self, 'scale_factor') and self.scale_factor != 1.0:
            for child in row_frame.winfo_children():
                self._update_widget_fonts_recursive(child, self.scale_factor)
                self._update_widget_sizes_recursive(child, self.scale_factor)
            
            for child in apartment_data["owners_container"].winfo_children():
                self._update_widget_fonts_recursive(child, self.scale_factor)
                self._update_widget_sizes_recursive(child, self.scale_factor)
        
        self.apartment_frames.append(apartment_data)
        
        # 更新房产总套数并刷新表头对齐
        self.update_apartment_count()
        self.root.after_idle(self._sync_table_header_alignment)
        
        return apartment_data
    
    def add_owner_to_apartment(self, apartment_data):
        """为指定的公寓添加额外的所有者"""
        # 获取当前所有者的行号并计算新所有者的行号（V1.7：取最大行号+1，避免删除中间行后重叠）
        next_row = max(apartment_data["owner_rows"]) + 1 if apartment_data["owner_rows"] else 0
        
        # 创建新变量
        owner_var = tk.StringVar()
        id_card_var = tk.StringVar()
        
        # 创建所有者UI
        owners_container = apartment_data["owners_container"]
        widths = self.column_widths
        
        # 基础控件尺寸
        owner_width = widths[4]
        id_card_width = widths[6] - 3 if self.theme_key != "classic" else (widths[6] - 2)
        
        # 如果有缩放因子，计算实际应用的尺寸和字体大小
        applied_owner_width = owner_width
        applied_id_card_width = id_card_width
        applied_font_size = 14
        
        if hasattr(self, 'scale_factor') and self.scale_factor != 1.0:
            applied_owner_width = int(owner_width * self.scale_factor)
            applied_id_card_width = int(id_card_width * self.scale_factor)
            applied_font_size = int(14 * self.scale_factor)
        
        # 产权人下拉框 - 直接应用正确尺寸
        cpx = 3 if self.theme_key != "classic" else 0
        cpy = 2 if self.theme_key != "classic" else 0
        names = [""] + [person[0] for person in self.person_data]
        owner_combo = ttk.Combobox(owners_container, textvariable=owner_var, values=names, 
                                  width=applied_owner_width, font=(UI_FONT, applied_font_size), 
                                  style='Tall.TCombobox')
        owner_combo.grid(row=next_row, column=0, sticky="nsew", padx=cpx, pady=cpy)
        
        # 新增行只有"-"按钮，没有"+"按钮，设置takefocus=0使Tab键跳过此按钮
        remove_btn = ttk.Button(owners_container, text="-", width=widths[5], style='AddOwner.TButton', takefocus=0)
        remove_btn.grid(row=next_row, column=1, sticky="nsew", padx=cpx, pady=cpy)
        
        # 身份证号 - 直接应用正确尺寸
        id_style = 'Card.TEntry' if getattr(self, '_rounded_elements_ready', False) else 'Tall.TEntry'
        id_entry = ttk.Entry(owners_container, textvariable=id_card_var, width=applied_id_card_width, 
                           font=(UI_FONT, applied_font_size), style=id_style)
        id_entry.grid(row=next_row, column=3, sticky="nsew", padx=cpx, pady=cpy)
        
        # 存储变量
        apartment_data["owner_vars"].append(owner_var)
        apartment_data["id_card_vars"].append(id_card_var)
        apartment_data["owner_combos"].append(owner_combo)
        apartment_data["owner_rows"].append(next_row)
        apartment_data["id_entries"].append(id_entry)
        
        # 为"-"按钮绑定删除事件
        remove_btn.configure(command=lambda apt=apartment_data, row=next_row: 
                              self.remove_owner_from_apartment(apt, row))
        
        # 绑定选择事件（直接绑定变量）
        owner_combo.bind("<<ComboboxSelected>>", lambda event, ov=owner_var, iv=id_card_var: 
                         self.on_owner_selected(event, ov, iv))
        
        # 绑定回车键事件，垂直导航（实时计算当前序号）
        a = apartment_data
        owner_combo.bind("<Return>", lambda event, c=owner_combo: self._focus_down_cell(a["apt_idx"], a["owner_combos"].index(c)))
        id_entry.bind("<Return>", lambda event, e=id_entry: self._focus_down_cell(a["apt_idx"], a["id_entries"].index(e), is_id=True))
        
        # 存储原始控件尺寸信息，用于缩放计算
        if hasattr(self, 'original_widget_sizes'):
            self.original_widget_sizes[str(owner_combo)] = owner_width
            self.original_widget_sizes[str(id_entry)] = id_card_width
        
        # 聚焦到新添加的行中的产权人下拉框（不阻塞调用 root.update()）
        owner_combo.focus_set()
    
    def remove_owner_from_apartment(self, apartment_data, row_idx):
        """从指定的公寓中删除所有者行"""
        # 阻止删除最后一个所有者
        if len(apartment_data["owner_vars"]) <= 1:
            messagebox.showinfo("提示", "每个房产至少需要一个所有者")
            return
        
        # 获取行索引
        idx = apartment_data["owner_rows"].index(row_idx)
        
        # 移除UI组件
        for widget in apartment_data["owners_container"].grid_slaves():
            if int(widget.grid_info()["row"]) == row_idx:
                widget.destroy()
        
        # 从数据中移除（V1.7：同步清理 id_entries，不阻塞调用 root.update）
        del apartment_data["owner_vars"][idx]
        del apartment_data["id_card_vars"][idx]
        del apartment_data["owner_combos"][idx]
        del apartment_data["owner_rows"][idx]
        if idx < len(apartment_data["id_entries"]):
            del apartment_data["id_entries"][idx]
    
    def delete_apartment(self, apartment_data):
        """删除一个公寓表单"""
        if len(self.apartment_frames) <= 1:
            messagebox.showinfo("提示", "至少需要保留一个房产信息")
            return
        
        self.apartment_frames.remove(apartment_data)
        apartment_data["frame"].destroy()
        
        # V1.7：刷新剩余房源序号，保证回车纵向导航正确
        for i, apt in enumerate(self.apartment_frames):
            apt["apt_idx"] = i
        
        # 更新房产总套数并刷新表头对齐
        self.update_apartment_count()
        self.root.after_idle(self._sync_table_header_alignment)
    
    def clear_form(self, confirm=False):
        """清空所有表单数据"""
        if confirm and not messagebox.askyesno("确认", "确定要清空所有数据吗？"):
            return
        
        # 清空家庭成员信息
        for var in self.member_name_vars + self.member_id_vars:
            var.set("")
        
        # 清空项目信息
        self.project_var.set("")
        self.community_var.set("")
        
        # 清空所有房产信息（除了第一个）
        while len(self.apartment_frames) > 1:
            apt = self.apartment_frames[-1]
            self.delete_apartment(apt)
        
        # 清空第一个房产信息
        if self.apartment_frames:
            first_apt = self.apartment_frames[0]
            # V1.7修复：移除第一套房多余的共有人行，只保留一个归属人
            while len(first_apt["owner_rows"]) > 1:
                self.remove_owner_from_apartment(first_apt, first_apt["owner_rows"][-1])
            first_apt["building"].set("")
            first_apt["unit"].set("")
            first_apt["room"].set("")
            first_apt["area"].set("")
            for i in range(len(first_apt["owner_vars"])):
                first_apt["owner_vars"][i].set("")
            # 清空所有身份证号码
            for i in range(len(first_apt["id_card_vars"])):
                first_apt["id_card_vars"][i].set("")
        
        # 更新人员数据和统计
        self.update_person_data()
        
        self.status_var.set("表单已清空")
    
    def collect_data(self):
        """收集表单中的所有数据"""
        # 收集家庭成员信息
        members = []
        for i in range(len(self.member_name_vars)):
            name = self.member_name_vars[i].get().strip()
            id_card = self.member_id_vars[i].get().strip()
            if name:
                members.append({"name": name, "id_card": id_card})
        
        # 收集基本信息
        data = {
            "members": members,
            "project": self.project_var.get().strip(),
            "community": self.community_var.get().strip(),
            "members_count": len(members),
            "apartments": []
        }
        
        # 收集房产信息
        for apt in self.apartment_frames:
            # 收集所有有效的所有者
            owners = []
            for i in range(len(apt["owner_vars"])):
                owner_name = apt["owner_vars"][i].get().strip()
                id_card = apt["id_card_vars"][i].get().strip()
                if owner_name:
                    owners.append({"name": owner_name, "id_card": id_card})
            
            apartment = {
                "building": apt["building"].get().strip(),
                "unit": apt["unit"].get().strip(),
                "room": apt["room"].get().strip(),
                "area": apt["area"].get().strip(),
                "owners": owners
            }
            
            # 只添加有所有者的公寓
            if apartment["owners"]:
                data["apartments"].append(apartment)
        
        data["apartments_count"] = len(data["apartments"])
        
        return data
    
    def validate_data(self, data):
        """验证数据的完整性"""
        if not data["members"]:
            return "请至少添加一位家庭成员"
        
        if not data["project"]:
            return "项目名称不能为空"
        
        if not data["community"]:
            return "小区名称不能为空"
        
        if not data["apartments"]:
            return "至少需要添加一个有效的房产信息"
        
        for apt in data["apartments"]:
            if not apt["building"]:
                return "楼栋号不能为空"
            if not apt["unit"]:
                return "单元号不能为空"
            if not apt["room"]:
                return "房间号不能为空"
            if not apt["area"]:
                return "建筑面积不能为空"
            if not apt["owners"]:
                return "产权人不能为空"
            
            for owner in apt["owners"]:
                if not owner["id_card"]:
                    return f"产权人 {owner['name']} 的身份证号不能为空"
        
        return None  # 验证通过
    
    def generate_document_text_vba_style(self, data):
        """生成文档的文本内容，与VBA代码格式一致"""
        text = "情况说明\n\n"
        text += "市不动产登记中心：\n"
        
        # 使用与VBA相同的格式
        main_person = data["members"][0] if data["members"] else {"name": "", "id_card": ""}
        main_apt = data["apartments"][0] if data["apartments"] else {"building": "", "unit": "", "room": "", "area": ""}
        main_owner = main_apt["owners"][0] if main_apt.get("owners") else {"name": "", "id_card": ""}
        
        text += f"兹有我辖区{data['project']}项目拆迁户{main_person['name']}（身份证号{main_person['id_card']}），"
        text += f"安置于{data['community']}小区：{main_apt['building']}栋{main_apt['unit']}单元{main_apt['room']}室，"
        text += f"建筑面积{main_apt['area']}㎡"
        
        # 添加额外的公寓信息
        if len(data["apartments"]) > 1:
            for i in range(1, len(data["apartments"])):
                apt = data["apartments"][i]
                text += f"、{apt['building']}栋{apt['unit']}单元{apt['room']}室，建筑面积{apt['area']}㎡"
        
        text += "。\n"
        
        # 添加产权信息
        text += f"因政策调整及根据分配协议，将《{data['community']}小区还原安置不动产登记明细表》中的产权人姓名、产权人身份证号更正如下：\n"
        
        # 输出每套房产的产权人信息，支持多个产权人
        for apt in data["apartments"]:
            text += f"{apt['building']}栋{apt['unit']}单元{apt['room']}室，建筑面积{apt['area']}㎡"
            
            # 添加所有产权人
            for i, owner in enumerate(apt["owners"]):
                if i == 0:
                    text += f"为{owner['name']}，身份证号为{owner['id_card']}"
                else:
                    text += f"；{owner['name']}，身份证号为{owner['id_card']}"
            
            text += "。\n"
        
        text += "特此说明。\n\n"
        text += f"{data['community']}安置办\n"
        
        # 添加当前日期，格式为YYYY年MM月DD日
        now = datetime.now()
        text += now.strftime("%Y年%m月%d日")
        
        return text
    
    def generate_word_document(self, data):
        """生成WPS兼容的Word文档，完全按照VBA代码的格式设置"""
        try:
            # 创建新的Word文档
            doc = Document()
            
            # 设置中文字体 - 整体文档使用宋体三号
            doc.styles['Normal'].font.name = '宋体'
            doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            doc.styles['Normal'].font.size = Pt(16)  # 宋体三号
            doc.styles['Normal'].font.bold = False  # 不加粗
            
            # 先添加一个空行 - 整体下移
            first_empty_para = doc.add_paragraph()
            first_empty_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            first_empty_para.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
            first_empty_para.paragraph_format.space_after = Pt(0)  # 段后间距为0
            first_empty_para.paragraph_format.space_before = Pt(0)  # 段前间距为0
            
            # 添加标题
            title_para = doc.add_paragraph("情况说明")
            title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER  # 居中对齐
            # WPS 具体的行距设置
            title_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            title_para.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
            title_para.paragraph_format.space_after = Pt(0)  # 段后间距为0
            title_para.paragraph_format.space_before = Pt(0)  # 段前间距为0
            for run in title_para.runs:
                run.font.size = Pt(22)  # 标题字号
                run.font.bold = True
            
            # 只添加一个空行 - 减少标题和正文之间的空间
            empty_para = doc.add_paragraph()
            empty_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            empty_para.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
            empty_para.paragraph_format.space_after = Pt(0)  # 段后间距为0
            empty_para.paragraph_format.space_before = Pt(0)  # 段前间距为0
            
            # 添加"市不动产登记中心："，并加粗
            reg_para = doc.add_paragraph()
            reg_para.alignment = WD_ALIGN_PARAGRAPH.LEFT  # 左对齐
            reg_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            reg_para.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
            reg_para.paragraph_format.space_after = Pt(0)  # 段后间距为0
            reg_para.paragraph_format.space_before = Pt(0)  # 段前间距为0
            reg_run = reg_para.add_run("市不动产登记中心：")
            reg_run.font.bold = True
            
            # 主要内容
            main_person = data["members"][0] if data["members"] else {"name": "", "id_card": ""}
            main_apt = data["apartments"][0] if data["apartments"] else {"building": "", "unit": "", "room": "", "area": ""}
            main_owner = main_apt["owners"][0] if main_apt.get("owners") else {"name": "", "id_card": ""}
            
            content_para = doc.add_paragraph()
            content_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY  # 两端对齐
            content_para.paragraph_format.first_line_indent = Pt(32)  # 首行缩进2字符（WPS中接近0.5英寸）
            content_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            content_para.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
            content_para.paragraph_format.space_after = Pt(0)  # 段后间距为0
            content_para.paragraph_format.space_before = Pt(0)  # 段前间距为0
            
            content_para.add_run(f"兹有我辖区{data['project']}项目拆迁户{main_person['name']}（身份证号{main_person['id_card']}），")
            content_para.add_run(f"安置于{data['community']}小区：{main_apt['building']}栋{main_apt['unit']}单元{main_apt['room']}室，")
            content_para.add_run(f"建筑面积{main_apt['area']}㎡")
            
            # 添加额外的公寓信息
            if len(data["apartments"]) > 1:
                for i in range(1, len(data["apartments"])):
                    apt = data["apartments"][i]
                    content_para.add_run(f"、{apt['building']}栋{apt['unit']}单元{apt['room']}室，建筑面积{apt['area']}㎡")
            
            content_para.add_run("。")
            
            # 添加产权调整说明
            adjust_para = doc.add_paragraph()
            adjust_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY  # 两端对齐
            adjust_para.paragraph_format.first_line_indent = Pt(32)  # 首行缩进2字符（WPS中接近0.5英寸）
            adjust_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            adjust_para.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
            adjust_para.paragraph_format.space_after = Pt(0)  # 段后间距为0
            adjust_para.paragraph_format.space_before = Pt(0)  # 段前间距为0
            adjust_para.add_run(f"因政策调整及根据分配协议，将《{data['community']}小区还原安置不动产登记明细表》中的产权人姓名、产权人身份证号更正如下：")
            
            # 添加每套房产的产权人信息，支持多个产权人
            for apt in data["apartments"]:
                apt_para = doc.add_paragraph()
                apt_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY  # 两端对齐
                apt_para.paragraph_format.first_line_indent = Pt(32)  # 首行缩进2字符（WPS中接近0.5英寸）
                apt_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                apt_para.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
                apt_para.paragraph_format.space_after = Pt(0)  # 段后间距为0
                apt_para.paragraph_format.space_before = Pt(0)  # 段前间距为0
                
                apt_para.add_run(f"{apt['building']}栋{apt['unit']}单元{apt['room']}室，建筑面积{apt['area']}㎡")
                
                # 添加所有产权人
                for i, owner in enumerate(apt["owners"]):
                    if i == 0:
                        apt_para.add_run(f"为{owner['name']}，身份证号为{owner['id_card']}")
                    else:
                        apt_para.add_run(f"；{owner['name']}，身份证号为{owner['id_card']}")
                
                apt_para.add_run("。")
            
            # 添加结尾
            end_para = doc.add_paragraph()
            end_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY  # 两端对齐
            end_para.paragraph_format.first_line_indent = Pt(32)  # 首行缩进2字符（WPS中接近0.5英寸）
            end_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            end_para.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
            end_para.paragraph_format.space_after = Pt(0)  # 段后间距为0
            end_para.paragraph_format.space_before = Pt(0)  # 段前间距为0
            end_para.add_run("特此说明。")
            
            # 添加空行
            empty_para2 = doc.add_paragraph()
            empty_para2.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            empty_para2.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
            empty_para2.paragraph_format.space_after = Pt(0)  # 段后间距为0
            empty_para2.paragraph_format.space_before = Pt(0)  # 段前间距为0
            
            # 添加落款
            sign_para = doc.add_paragraph()
            sign_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT  # 右对齐
            sign_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            sign_para.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
            sign_para.paragraph_format.space_after = Pt(0)  # 段后间距为0
            sign_para.paragraph_format.space_before = Pt(0)  # 段前间距为0
            sign_para.add_run(f"{data['community']}安置办")
            
            # 添加日期
            date_para = doc.add_paragraph()
            date_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT  # 右对齐
            date_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            date_para.paragraph_format.line_spacing = Pt(30)  # 固定行距30磅
            date_para.paragraph_format.space_after = Pt(0)  # 段后间距为0
            date_para.paragraph_format.space_before = Pt(0)  # 段前间距为0
            now = datetime.now()
            # 修改日期格式，去掉月份前导零
            formatted_date = f"{now.year}年{now.month}月{now.day}日"
            date_para.add_run(formatted_date)
            
            # 设置页面尺寸为A4纸和页面边距
            from docx.shared import Mm
            sections = doc.sections
            for section in sections:
                # 设置纸张大小为A4（210mm × 297mm）
                section.page_width = Mm(210)
                section.page_height = Mm(297)
                
                # 设置页面边距
                section.top_margin = Pt(72)     # 保持上下边距为1英寸
                section.bottom_margin = Pt(72)  # 保持上下边距为1英寸
                section.left_margin = Pt(90)    # 左边距改为3.18厘米
                section.right_margin = Pt(90)   # 右边距改为3.18厘米
            
            return doc
        except Exception as e:
            raise Exception(f"生成Word文档时出错: {str(e)}")
    
    def generate_report(self):
        try:
            # 收集数据
            data = self.collect_data()
            
            # 验证数据
            error = self.validate_data(data)
            if error:
                messagebox.showerror("错误", error)
                return
            
            self.status_var.set("正在生成情况说明...")
            self.root.update()
            
            # 生成Word文档
            doc = self.generate_word_document(data)
            
            # 设置Word文档保存目录 - 使用用户Documents目录
            save_dir = self.doc_dir
            
            # 获取第一个成员的姓名作为默认文件名
            first_member = data["members"][0]["name"] if data["members"] else "安置户"
            default_filename = f"{first_member}户安置房分配协议.docx"
            
            # 创建默认的数据文件名
            data_filename = f"{first_member}户安置房分配协议数据.dat"
            
            # 设置完整的文件路径
            save_path = os.path.join(save_dir, default_filename)
            data_path = os.path.join(self.config_dir, data_filename)  # 数据文件保存到CONFIG目录
            
            # 保存表单数据
            self.save_data_to_file(data_path)
            
            # 保存安置小区名称和拆迁项目名称到历史记录
            community_name = data.get("community", "")
            project_name = data.get("project", "")
            if community_name:
                self.add_to_community_history(community_name)
            if project_name:
                self.add_to_project_history(project_name)
            
            # 直接保存文档到默认位置
            doc.save(save_path)
            
            # 直接打开文档，不询问
            os.startfile(save_path)
            
            self.status_var.set(f"文档已保存并打开: {save_path}")
        
        except PermissionError:
            messagebox.showerror("文件被占用", "该户的 Word 文档正处于打开状态，请先关闭后再生成。")
            self.status_var.set("生成失败：文档被占用")
        except Exception as e:
            messagebox.showerror("错误", str(e))
            self.status_var.set("生成失败")
    
    def show_about(self):
        messagebox.showinfo("关于", "集体土地安置房分配协议生成器 V1.7\n\n本程序用于直接输入数据生成Word格式的分配协议文档。\n界面风格可在菜单「界面风格」中切换。")

    def _focus_down_cell(self, apt_idx, field_idx, is_id=False):
        """按下回车时导航到下一行的相同位置，像Excel一样的垂直导航"""
        # 如果当前公寓索引超出范围，返回
        if apt_idx >= len(self.apartment_frames):
            return
        
        current_apt = self.apartment_frames[apt_idx]
        
        # 如果是主要字段（building, unit, room, area）
        if isinstance(field_idx, str):
            # 检查下一个公寓是否存在
            if apt_idx + 1 < len(self.apartment_frames):
                next_apt = self.apartment_frames[apt_idx + 1]
                # 导航到下一个公寓的同名字段
                if field_idx in next_apt:
                    next_apt[field_idx].focus_set()
                else:
                    # 如果没有找到相同字段，尝试导航到第一个字段
                    next_apt["building_entry"].focus_set()
            else:
                # 没有下一个公寓，添加新公寓
                pass
        else:
            # 如果是所有者字段（owner_combo 或 id_entry）
            if is_id:  # 如果是身份证号字段
                # 检查当前公寓中是否有下一行
                if field_idx + 1 < len(current_apt["id_entries"]):
                    # 导航到当前公寓的下一行同列
                    current_apt["id_entries"][field_idx + 1].focus_set()
                elif apt_idx + 1 < len(self.apartment_frames):
                    # 导航到下一个公寓的第一行
                    next_apt = self.apartment_frames[apt_idx + 1]
                    if next_apt["id_entries"]:
                        next_apt["id_entries"][0].focus_set()
                    else:
                        next_apt["building_entry"].focus_set()
            else:  # 如果是产权人下拉框
                # 检查当前公寓中是否有下一行
                if field_idx + 1 < len(current_apt["owner_combos"]):
                    # 导航到当前公寓的下一行同列
                    current_apt["owner_combos"][field_idx + 1].focus_set()
                elif apt_idx + 1 < len(self.apartment_frames):
                    # 导航到下一个公寓的第一行
                    next_apt = self.apartment_frames[apt_idx + 1]
                    if next_apt["owner_combos"]:
                        next_apt["owner_combos"][0].focus_set()
                    else:
                        next_apt["building_entry"].focus_set()

    def _focus_next_row_name(self, current_row):
        """在姓名输入框之间垂直导航"""
        # 检查是否有下一行
        if current_row + 1 < len(self.member_entries):
            # 导航到下一行的姓名输入框
            self.member_entries[current_row + 1][0].focus_set()
        else:
            # 这是最后一行，可以考虑添加新行或转到其他区域
            # 例如，导航到项目信息区域或第一个公寓
            if self.apartment_frames:
                self.apartment_frames[0]["building_entry"].focus_set()

    def _focus_next_row_id(self, current_row):
        """在身份证号输入框之间垂直导航"""
        # 检查是否有下一行
        if current_row + 1 < len(self.member_entries):
            # 导航到下一行的身份证号输入框
            self.member_entries[current_row + 1][1].focus_set()
        else:
            # 这是最后一行，可以考虑添加新行或转到其他区域
            if self.apartment_frames:
                self.apartment_frames[0]["building_entry"].focus_set()

    def _configure_scroll_region(self, event=None):
        """配置画布滚动区域：内容增删导致所需高度变化时，自动向下扩展/缩回整个窗口"""
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        try:
            req_h = self.data_scroll_frame.winfo_reqheight()
        except tk.TclError:
            return
        if req_h != getattr(self, "_last_content_req_h", 0):
            self._last_content_req_h = req_h
            self._schedule_fit_height()
        else:
            self.root.after_idle(self._update_scrollbar_visibility)
            self.root.after_idle(self._sync_table_header_alignment)
    
    def _configure_canvas(self, event):
        """根据画布大小调整内部框架宽度"""
        canvas_width = event.width
        self.canvas.itemconfig(self.canvas_frame, width=canvas_width)
        self.root.after_idle(self._update_scrollbar_visibility)
        self.root.after_idle(self._sync_table_header_alignment)
    
    def _get_screen_work_area(self):
        """获取扣掉任务栏后的屏幕可用区域 (left, top, right, bottom)"""
        if sys.platform == "win32":
            try:
                import ctypes
                from ctypes import wintypes
                rect = wintypes.RECT()
                if ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0):
                    return rect.left, rect.top, rect.right, rect.bottom
            except Exception:
                pass
        return 0, 0, self.root.winfo_screenwidth(), self.root.winfo_screenheight() - 48
    
    def _schedule_fit_height(self):
        """防抖合并同一帧内的多次增删行，平滑调整一次窗口高度"""
        if getattr(self, "_fit_height_job", None) is not None:
            try:
                self.root.after_cancel(self._fit_height_job)
            except tk.TclError:
                pass
        self._fit_height_job = self.root.after_idle(self._fit_window_height)
    
    def _fit_window_height(self):
        """让整个程序窗口随增删成员/房源/共有人自动向下扩展或缩回；超屏幕高度时封顶兜底"""
        self._fit_height_job = None
        try:
            self.root.update_idletasks()
            # 最大化状态不强行改窗口尺寸
            if self.root.state() == "zoomed":
                self._update_scrollbar_visibility()
                return
            
            needed_h = (
                self.top_frame.winfo_reqheight() + 10
                + self.data_scroll_frame.winfo_reqheight() + 6
                + self.button_frame.winfo_reqheight() + 14
                + self.status_bar.winfo_reqheight() + 8
            )
            
            _, work_top, _, work_bottom = self._get_screen_work_area()
            # 计算标题栏+菜单栏+窗口边框占用的非客户区高度
            chrome_h = 56
            if sys.platform == "win32":
                try:
                    import ctypes
                    from ctypes import wintypes
                    hwnd = int(self.root.wm_frame(), 16)
                    wr = wintypes.RECT()
                    if ctypes.windll.user32.GetWindowRect(hwnd, ctypes.byref(wr)):
                        cur_outer_h = wr.bottom - wr.top
                        cur_client_h = self.root.winfo_height()
                        if cur_client_h > 100 and cur_outer_h >= cur_client_h:
                            chrome_h = cur_outer_h - cur_client_h
                except Exception:
                    pass
            
            max_client_h = max(600, (work_bottom - work_top) - chrome_h - 6)
            target_h = max(600, min(needed_h, max_client_h))
            
            # 保持当前窗口宽度和横向位置，仅自动扩展/缩回高度
            cur_w = self.root.winfo_width()
            if cur_w <= 1:
                cur_w = int(1054 * self.scale_factor)
            cur_h = self.root.winfo_height()
            cur_x = self.root.winfo_x()
            cur_y = self.root.winfo_y()
            
            # 如果向下扩展后底边超出任务栏，自动微微上移窗口以完整展示底部按钮
            new_y = cur_y
            if cur_y + target_h + chrome_h > work_bottom:
                new_y = max(work_top, work_bottom - target_h - chrome_h)
            
            if abs(target_h - cur_h) >= 2 or new_y != cur_y:
                self.root.geometry(f"{cur_w}x{target_h}+{cur_x}+{new_y}")
            
            self.root.after_idle(self._update_scrollbar_visibility)
            self.root.after_idle(self._sync_table_header_alignment)
        except tk.TclError:
            pass
    
    def _content_overflows(self):
        """内容高度是否超过可视区域"""
        try:
            return self.data_scroll_frame.winfo_reqheight() > self.canvas.winfo_height() + 2
        except tk.TclError:
            return False
    
    def _update_scrollbar_visibility(self):
        """仅当内容超出屏幕最大高度兜底时才显示悬浮滚动条，正常增行自动拉高窗口不出现滚动条"""
        try:
            overflow = self._content_overflows()
            shown = bool(self.scrollbar.winfo_ismapped())
            if overflow and not shown:
                self.scrollbar.place(relx=1.0, rely=0.0, relheight=1.0, anchor="ne")
                self.scrollbar.lift()
            elif not overflow and shown:
                self.scrollbar.place_forget()
                self.canvas.yview_moveto(0)
        except tk.TclError:
            pass
    
    def print_report(self):
        """直接保存并打印情况说明，不打开Word文档
        V1.7：数据收集、校验、保存全部在主线程完成；子线程只负责调用 Word 打印，
        所有界面更新通过 root.after 回到主线程，避免偶发卡死。"""
        # 主线程：收集与校验
        data = self.collect_data()
        error = self.validate_data(data)
        if error:
            messagebox.showerror("错误", error)
            return

        # 主线程：生成并保存文档与数据
        try:
            self.status_var.set("正在生成文档...")
            self.root.update_idletasks()
            doc = self.generate_word_document(data)
            first_member = data["members"][0]["name"] if data["members"] else "安置户"
            save_path = os.path.join(self.doc_dir, f"{first_member}户安置房分配协议.docx")
            data_path = os.path.join(self.config_dir, f"{first_member}户安置房分配协议数据.dat")
            doc.save(save_path)
            self.save_data_to_file(data_path)
            if data.get("community"):
                self.add_to_community_history(data["community"])
            if data.get("project"):
                self.add_to_project_history(data["project"])
        except PermissionError:
            messagebox.showerror("文件被占用", "该户的 Word 文档正处于打开状态，请先关闭后再打印。")
            self.status_var.set("打印失败：文档被占用")
            return
        except Exception as e:
            messagebox.showerror("错误", str(e))
            self.status_var.set("打印失败")
            return

        loading_dialog = LoadingDialog(self.root, title="打印中", message="正在发送到打印机，请稍候...")

        def finish(ok, msg):
            loading_dialog.stop()
            if ok:
                self.status_var.set(f"文档已保存并发送到打印机: {save_path}")
                messagebox.showinfo("打印", "文档已发送到默认打印机。")
            else:
                self.status_var.set("打印失败")
                messagebox.showerror("错误", msg)

        def print_task():
            word = None
            wdoc = None
            try:
                pythoncom.CoInitialize()
                word = win32com.client.Dispatch("Word.Application")
                word.Visible = False
                wdoc = word.Documents.Open(os.path.abspath(save_path))
                wdoc.PrintOut()
                wdoc.Close(SaveChanges=False)
                wdoc = None
                word.Quit()
                word = None
                self.root.after(0, lambda: finish(True, ""))
            except Exception as e:
                err = str(e)
                try:
                    if wdoc is not None:
                        wdoc.Close(SaveChanges=False)
                    if word is not None:
                        word.Quit()
                except Exception:
                    pass
                self.root.after(0, lambda: finish(False, err))
            finally:
                pythoncom.CoUninitialize()

        threading.Thread(target=print_task, daemon=True).start()

    def open_documents_folder(self):
        """打开安置房分配协议文档所在文件夹"""
        try:
            # 确保文件夹存在
            if not os.path.exists(self.doc_dir):
                os.makedirs(self.doc_dir)
                
            # 打开文件夹
            if sys.platform == 'win32':
                os.startfile(self.doc_dir)
            elif sys.platform == 'darwin':  # macOS
                subprocess.call(['open', self.doc_dir])
            else:  # Linux
                subprocess.call(['xdg-open', self.doc_dir])
                
            self.status_var.set(f"已打开文档文件夹: {self.doc_dir}")
        except Exception as e:
            messagebox.showerror("错误", f"无法打开文档文件夹: {str(e)}")
            self.status_var.set("打开文档文件夹失败")

    def open_recent_document(self):
        """打开最近的文档文件"""
        try:
            # 确保文档目录存在
            if not os.path.exists(self.doc_dir):
                os.makedirs(self.doc_dir)
                messagebox.showinfo("提示", "文档文件夹为空，没有可打开的文档。")
                return
                
            # 获取所有docx文件
            docx_files = [f for f in os.listdir(self.doc_dir) if f.endswith('.docx')]
            
            if not docx_files:
                messagebox.showinfo("提示", "文档文件夹中没有找到Word文档。")
                return
                
            # 按修改时间排序，获取最新的文档
            docx_files.sort(key=lambda x: os.path.getmtime(os.path.join(self.doc_dir, x)), reverse=True)
            
            # 选择最新的文档打开
            latest_doc = os.path.join(self.doc_dir, docx_files[0])
            
            # 打开文档
            if sys.platform == 'win32':
                os.startfile(latest_doc)
            elif sys.platform == 'darwin':  # macOS
                subprocess.call(['open', latest_doc])
            else:  # Linux
                subprocess.call(['xdg-open', latest_doc])
                
            self.status_var.set(f"已打开最新文档: {docx_files[0]}")
        except Exception as e:
            messagebox.showerror("错误", f"无法打开文档: {str(e)}")
            self.status_var.set("打开文档失败")
            
            # 如果打开文档失败，尝试打开文档文件夹
            try:
                self.open_documents_folder()
            except:
                pass

    def reset_id_validation(self, entry):
        """当身份证号码输入框内容改变时，重置验证状态"""
        entry_id = str(entry)
        if entry_id in self.id_error_shown:
            # 从已提示集合中移除，允许再次验证
            self.id_error_shown.remove(entry_id)
    
    def validate_id_card(self, id_var, entry):
        """验证身份证号码的有效性"""
        id_card = id_var.get().strip()
        
        # 如果字段为空，不验证
        if not id_card:
            return True
            
        # 获取输入框的唯一标识
        entry_id = str(entry)
        
        # 验证身份证号码
        result, message = self.check_id_card(id_card)
        
        # 如果验证失败，显示错误消息
        if not result:
            # 检查该输入框是否已经提示过错误
            if entry_id in self.id_error_shown:
                # 已经提示过，但是内容已经改变，所以需要重新验证
                # 从集合中移除，允许再次提示
                self.id_error_shown.remove(entry_id)
                
            # 如果不在已提示集合中，显示错误消息
            if entry_id not in self.id_error_shown:
                messagebox.showerror("身份证号码错误", message)
                self.id_error_shown.add(entry_id)  # 标记已经提示过错误
            return False
        else:
            # 验证通过，如果之前有错误，现在移除错误标记
            if entry_id in self.id_error_shown:
                self.id_error_shown.remove(entry_id)
            return True
    
    def check_id_card(self, id_card):
        """检查身份证号码的有效性，返回(是否有效, 错误信息)"""
        id_card = id_card.upper()  # 转换X为大写
        
        # 基本格式验证
        if len(id_card) == 18:
            # 18位身份证验证
            if not (id_card[:-1].isdigit() and (id_card[-1].isdigit() or id_card[-1] == 'X')):
                return False, "18位身份证前17位应为数字，最后一位应为数字或X"
                
            # 验证出生日期
            try:
                birth_year = int(id_card[6:10])
                birth_month = int(id_card[10:12])
                birth_day = int(id_card[12:14])
                
                # 简单的日期检查
                if birth_year < 1900 or birth_year > datetime.now().year:
                    return False, f"出生年份 {birth_year} 不合理"
                if birth_month < 1 or birth_month > 12:
                    return False, f"出生月份 {birth_month} 不合理"
                if birth_day < 1 or birth_day > 31:
                    return False, f"出生日期 {birth_day} 不合理"
                    
                # 检查2月份日期
                if birth_month == 2:
                    is_leap = (birth_year % 4 == 0 and birth_year % 100 != 0) or (birth_year % 400 == 0)
                    if (is_leap and birth_day > 29) or (not is_leap and birth_day > 28):
                        return False, f"{birth_year}年2月没有{birth_day}日"
                        
                # 检查小月
                if birth_month in [4, 6, 9, 11] and birth_day > 30:
                    return False, f"{birth_month}月没有{birth_day}日"
            except:
                return False, "出生日期格式不正确"
                
            # 验证校验码（第18位）
            factor = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
            parity = ['1', '0', 'X', '9', '8', '7', '6', '5', '4', '3', '2']
            
            sum = 0
            for i in range(17):
                sum += int(id_card[i]) * factor[i]
                
            if parity[sum % 11] != id_card[17]:
                return False, "身份证校验码不正确"
                
            return True, ""
            
        elif len(id_card) == 15:
            # 15位身份证验证 (旧版)
            if not id_card.isdigit():
                return False, "15位身份证应全为数字"
                
            # 验证出生日期
            try:
                birth_year = int('19' + id_card[6:8])  # 15位身份证出生年份为19XX年
                birth_month = int(id_card[8:10])
                birth_day = int(id_card[10:12])
                
                # 简单的日期检查
                if birth_month < 1 or birth_month > 12:
                    return False, f"出生月份 {birth_month} 不合理"
                if birth_day < 1 or birth_day > 31:
                    return False, f"出生日期 {birth_day} 不合理"
                    
                # 检查2月份日期
                if birth_month == 2:
                    is_leap = (birth_year % 4 == 0 and birth_year % 100 != 0) or (birth_year % 400 == 0)
                    if (is_leap and birth_day > 29) or (not is_leap and birth_day > 28):
                        return False, f"{birth_year}年2月没有{birth_day}日"
                        
                # 检查小月
                if birth_month in [4, 6, 9, 11] and birth_day > 30:
                    return False, f"{birth_month}月没有{birth_day}日"
            except:
                return False, "出生日期格式不正确"
                
            return True, ""
        else:
            return False, "身份证号码长度应为15位或18位"

    def convert_markdown_to_plain(self, markdown_text):
        """将Markdown文本转换为易读的纯文本格式"""
        # 替换标题
        lines = markdown_text.split('\n')
        plain_text = []
        
        for line in lines:
            # 处理标题行
            if line.startswith('# '):  # 一级标题
                plain_text.append("\n" + line[2:] + "\n" + "="*len(line[2:]))
            elif line.startswith('## '):  # 二级标题
                plain_text.append("\n" + line[3:] + "\n" + "-"*len(line[3:]))
            elif line.startswith('### '):  # 三级标题
                plain_text.append("\n" + line[4:])
            # 处理列表项
            elif line.strip().startswith('- '):
                plain_text.append("• " + line.strip()[2:])
            elif line.strip().startswith('* '):
                plain_text.append("• " + line.strip()[2:])
            # 处理有序列表
            elif re.match(r'^\d+\.\s', line.strip()):
                plain_text.append(line.strip())
            # 处理粗体文本
            elif '**' in line:
                # 将**text**替换为text
                processed_line = re.sub(r'\*\*(.*?)\*\*', r'\1', line)
                plain_text.append(processed_line)
            else:
                plain_text.append(line)
        
        # 合并处理后的行
        return '\n'.join(plain_text)
    
    def load_community_history(self):
        """加载安置小区名称历史记录"""
        try:
            history_file = os.path.join(self.config_dir, "community_history.json")
            if os.path.exists(history_file):
                with open(history_file, "r", encoding="utf-8") as f:
                    import json
                    self.community_history = json.load(f)
            else:
                self.community_history = []
        except Exception as e:
            print(f"加载安置小区历史记录失败: {e}")
            self.community_history = []
    
    def load_project_history(self):
        """加载拆迁项目名称历史记录"""
        try:
            history_file = os.path.join(self.config_dir, "project_history.json")
            if os.path.exists(history_file):
                with open(history_file, "r", encoding="utf-8") as f:
                    import json
                    self.project_history = json.load(f)
            else:
                self.project_history = []
        except Exception as e:
            print(f"加载拆迁项目历史记录失败: {e}")
            self.project_history = []
    
    def save_community_history(self):
        """保存安置小区名称历史记录"""
        try:
            history_file = os.path.join(self.config_dir, "community_history.json")
            with open(history_file, "w", encoding="utf-8") as f:
                import json
                json.dump(self.community_history, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"保存安置小区历史记录失败: {e}")
    
    def save_project_history(self):
        """保存拆迁项目名称历史记录"""
        try:
            history_file = os.path.join(self.config_dir, "project_history.json")
            with open(history_file, "w", encoding="utf-8") as f:
                import json
                json.dump(self.project_history, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"保存拆迁项目历史记录失败: {e}")
    
    def add_to_community_history(self, community_name):
        """永久记忆安置小区名称（点击生成或打印生效后写入，最新排最前，最多保留200条不挤丢）"""
        if community_name and community_name.strip():
            community_name = community_name.strip()
            if community_name in self.community_history:
                self.community_history.remove(community_name)
            self.community_history.append(community_name)
            if len(self.community_history) > 200:
                del self.community_history[:-200]
            self.save_community_history()
    
    def add_to_project_history(self, project_name):
        """永久记忆拆迁项目名称（点击生成或打印生效后写入，最新排最前，最多保留200条不挤丢）"""
        if project_name and project_name.strip():
            project_name = project_name.strip()
            if project_name in self.project_history:
                self.project_history.remove(project_name)
            self.project_history.append(project_name)
            if len(self.project_history) > 200:
                del self.project_history[:-200]
            self.save_project_history()
    
    def setup_autocomplete(self, entry_widget, history_provider, preset_data=None):
        """为输入框设置自动完成功能（支持动态读取最新记忆，最近用过的排最前，输入关键词可检索全部记忆）"""
        def get_all_data():
            raw = history_provider() if callable(history_provider) else history_provider
            # 最近使用过的排在最前面
            all_data = list(reversed(raw)) if raw else []
            if preset_data:
                for item in preset_data:
                    if item not in all_data:
                        all_data.append(item)
            return all_data
        
        def show_suggestions(matches=None):
            """显示建议列表"""
            if matches is None:
                matches = get_all_data()[:10]  # 空输入时优先展示最近使用的 10 条（最新在最顶）
            
            if matches:
                # 如果已经有自动完成列表框，先销毁
                if hasattr(entry_widget, 'autocomplete_frame'):
                    entry_widget.autocomplete_frame.destroy()
                if hasattr(entry_widget, 'autocomplete_listbox'):
                    entry_widget.autocomplete_listbox.destroy()
                
                # 创建自动完成列表框容器 - 使用root作为父容器
                root_widget = entry_widget.winfo_toplevel()
                
                # 创建外层框架用于边框和阴影效果
                entry_widget.autocomplete_frame = tk.Frame(
                    root_widget,
                    bg=theme_color("border", "#f0f0f0"),
                    relief="solid",
                    borderwidth=1
                )
                
                # 创建内层列表框
                entry_widget.autocomplete_listbox = tk.Listbox(
                    entry_widget.autocomplete_frame,
                    height=min(8, len(matches)),
                    font=("微软雅黑", 12),
                    selectmode=tk.SINGLE,
                    bg=theme_color("field", "white"),
                    fg=theme_color("text", "#333333"),
                    selectbackground=theme_color("select_bg", "#e3f2fd"),
                    selectforeground=theme_color("select_fg", "#1976d2"),
                    relief="flat",
                    borderwidth=0,
                    highlightthickness=0,
                    activestyle="none",
                    cursor="hand2"
                )
                
                # 将列表框放置在框架内
                entry_widget.autocomplete_listbox.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)
                
                # 添加匹配项
                for match in matches:
                    entry_widget.autocomplete_listbox.insert(tk.END, match)
                
                # 定位外层框架 - 使用绝对坐标定位到root窗口
                x = entry_widget.winfo_rootx() - root_widget.winfo_rootx()
                y = entry_widget.winfo_rooty() + entry_widget.winfo_height() - root_widget.winfo_rooty()
                width = entry_widget.winfo_width()
                height = min(8, len(matches)) * 25 + 4  # 每行约25像素高度，加上边距
                
                entry_widget.autocomplete_frame.place(x=x, y=y, width=width, height=height)
                
                # 确保框架可见
                entry_widget.autocomplete_frame.lift()
                
                # 绑定选择事件
                def on_select(event):
                    try:
                        selection = entry_widget.autocomplete_listbox.curselection()
                        if selection:
                            selected_text = entry_widget.autocomplete_listbox.get(selection[0])
                            entry_widget.delete(0, tk.END)
                            entry_widget.insert(0, selected_text)
                            hide_suggestions()
                            entry_widget.focus_set()  # 重新获得焦点
                    except:
                        pass  # 忽略可能的错误
                
                # 保存用户原始输入内容
                if not hasattr(entry_widget, 'original_text'):
                    entry_widget.original_text = entry_widget.get()
                
                # 鼠标悬停事件 - 实时显示内容（缓存当前悬停行，避免微小移动频繁重绘）
                hover_state = {"idx": -1}
                def on_motion(event):
                    try:
                        widget_height = entry_widget.autocomplete_listbox.winfo_height()
                        if 0 <= event.y <= widget_height:
                            index = entry_widget.autocomplete_listbox.nearest(event.y)
                            if index == hover_state["idx"]:
                                return
                            if 0 <= index < entry_widget.autocomplete_listbox.size():
                                hover_state["idx"] = index
                                entry_widget.autocomplete_listbox.selection_clear(0, tk.END)
                                entry_widget.autocomplete_listbox.selection_set(index)
                                entry_widget.autocomplete_listbox.activate(index)
                                
                                selected_text = entry_widget.autocomplete_listbox.get(index)
                                if entry_widget.get() != selected_text:
                                    entry_widget.delete(0, tk.END)
                                    entry_widget.insert(0, selected_text)
                    except:
                        pass
                
                # 鼠标离开事件 - 恢复原始内容
                def on_leave(event):
                    try:
                        # 恢复用户原始输入的内容
                        if hasattr(entry_widget, 'original_text'):
                            current_text = entry_widget.get()
                            if current_text != entry_widget.original_text:
                                entry_widget.delete(0, tk.END)
                                entry_widget.insert(0, entry_widget.original_text)
                        # 清除列表框选中状态
                        entry_widget.autocomplete_listbox.selection_clear(0, tk.END)
                    except:
                        pass
                
                # 修复事件绑定 - 改为单击选择
                entry_widget.autocomplete_listbox.bind('<Button-1>', on_select)  # 单击选择
                entry_widget.autocomplete_listbox.bind('<Return>', on_select)
                entry_widget.autocomplete_listbox.bind('<Motion>', on_motion)  # 鼠标悬停
                entry_widget.autocomplete_listbox.bind('<Leave>', on_leave)  # 鼠标离开
        
        def hide_suggestions():
            """隐藏建议列表"""
            if hasattr(entry_widget, 'autocomplete_frame'):
                entry_widget.autocomplete_frame.destroy()
                delattr(entry_widget, 'autocomplete_frame')
            if hasattr(entry_widget, 'autocomplete_listbox'):
                try:
                    entry_widget.autocomplete_listbox.destroy()
                except:
                    pass
                delattr(entry_widget, 'autocomplete_listbox')
        
        def on_focus_in(event):
            """获得焦点时显示历史记录"""
            # 总是显示建议，不管输入框是否为空
            current_text = entry_widget.get().strip()
            all_data = get_all_data()
            
            # 准备显示历史记录
            
            if current_text:
                # 如果有输入内容，进行匹配过滤
                current_lower = current_text.lower()
                
                # 智能匹配：优先完全匹配开头，然后包含匹配
                exact_matches = [item for item in all_data if item.lower().startswith(current_lower)]
                partial_matches = [item for item in all_data if current_lower in item.lower() and not item.lower().startswith(current_lower)]
                
                # 合并匹配结果，完全匹配在前
                matches = exact_matches + partial_matches
                show_suggestions(matches[:10] if matches else None)
            else:
                # 如果输入框为空，显示所有历史记录
                show_suggestions()
        
        def on_key_release(event):
            # 获取当前输入的文本
            current_text = entry_widget.get().strip()
            
            # 如果按了特殊键，不处理
            if event.keysym in ['Up', 'Down', 'Left', 'Right', 'Return', 'Tab', 'Escape']:
                if event.keysym == 'Escape':
                    hide_suggestions()
                return
            
            if not current_text:
                # 如果输入为空，显示所有历史记录
                show_suggestions()
                return
            
            # 获取所有数据进行匹配
            all_data = get_all_data()
            current_lower = current_text.lower()
            
            # 智能匹配：优先完全匹配开头，然后包含匹配
            exact_matches = [item for item in all_data if item.lower().startswith(current_lower)]
            partial_matches = [item for item in all_data if current_lower in item.lower() and not item.lower().startswith(current_lower)]
            
            # 合并匹配结果，完全匹配在前
            matches = exact_matches + partial_matches
            
            if matches:
                show_suggestions(matches[:10])  # 最多显示10个匹配项
            else:
                hide_suggestions()
        
        def on_focus_out(event):
            # 延迟隐藏，避免点击列表框时立即隐藏
            entry_widget.after(100, hide_suggestions)
        
        # 绑定事件
        entry_widget.bind('<FocusIn>', on_focus_in)
        entry_widget.bind('<KeyRelease>', on_key_release)
        entry_widget.bind('<FocusOut>', on_focus_out)

    def show_readme(self):
        """显示README文件内容"""
        readme_path = os.path.join(self.app_dir, "README.md")
        
        # 如果README文件不存在，创建默认内容
        if not os.path.exists(readme_path):
            with open(readme_path, "w", encoding="utf-8") as f:
                f.write("""# 情况说明生成器 V1.7

## 软件介绍
情况说明生成器是一款用于生成集体土地安置房分配协议的专业工具，专为房产安置业务设计。

## 主要功能
1. 家庭成员管理：添加、删除家庭成员及其身份证信息，第一位成员自动标记为户主
2. 身份证验证：自动校验身份证格式和有效性，避免录入错误
3. 项目信息录入：包含拆迁项目名称和安置小区名称
4. 安置房信息管理：支持多套房产信息的录入与管理
5. 产权人设置：每套房产可设置多个产权人
6. 文档生成：自动生成标准格式的Word文档
7. 直接打印：支持无需打开Word直接打印文档

## 操作技巧
1. 使用回车键在表单中快速导航，类似Excel的操作方式
2. 添加多个产权人时，可点击"+"按钮为同一套房产添加多个所有者
3. 身份证输入完成后，系统会自动验证，错误会有具体提示""")
        
        # 读取README文件内容
        try:
            with open(readme_path, "r", encoding="utf-8") as f:
                readme_content = f.read()
            
            # 将Markdown转换为易读的纯文本
            plain_content = self.convert_markdown_to_plain(readme_content)
            
            # 创建自定义对话框
            readme_dialog = tk.Toplevel(self.root)
            readme_dialog.title("情况说明生成器 - 使用说明")
            readme_dialog.geometry("700x500")
            readme_dialog.transient(self.root)
            readme_dialog.grab_set()
            
            # 创建文本区域
            text_frame = ttk.Frame(readme_dialog, padding=10)
            text_frame.pack(fill=tk.BOTH, expand=True)
            
            # 添加滚动条
            scrollbar = ttk.Scrollbar(text_frame)
            scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            
            # 创建文本控件
            text = tk.Text(text_frame, wrap=tk.WORD, yscrollcommand=scrollbar.set, font=(UI_FONT, 12))
            text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            scrollbar.config(command=text.yview)
            
            # 插入内容
            text.insert(tk.END, plain_content)
            text.config(state=tk.DISABLED)  # 设为只读
            
            # 添加关闭按钮
            btn_frame = ttk.Frame(readme_dialog, padding=10)
            btn_frame.pack(fill=tk.X)
            
            close_btn = ttk.Button(btn_frame, text="关闭", command=readme_dialog.destroy, width=15)
            close_btn.pack(side=tk.RIGHT)
            
        except Exception as e:
            messagebox.showerror("错误", f"无法读取README文件: {str(e)}")
    
    def on_global_click(self, event):
        """全局点击事件处理：O(1) 检查已知联想输入框，避免每次点击递归全窗口树"""
        clicked_widget = event.widget
        candidates = [w for w in (getattr(self, "project_entry", None), getattr(self, "community_entry", None)) if w is not None]
        for entry_widget in candidates:
            if not hasattr(entry_widget, "autocomplete_frame"):
                continue
            if clicked_widget in (
                entry_widget,
                getattr(entry_widget, "autocomplete_frame", None),
                getattr(entry_widget, "autocomplete_listbox", None),
            ):
                continue
            self.hide_autocomplete_for_widget(entry_widget)
    
    def hide_autocomplete_for_widget(self, entry_widget):
        """隐藏指定控件的自动完成列表框"""
        try:
            if hasattr(entry_widget, 'autocomplete_frame'):
                entry_widget.autocomplete_frame.destroy()
                delattr(entry_widget, 'autocomplete_frame')
            if hasattr(entry_widget, 'autocomplete_listbox'):
                entry_widget.autocomplete_listbox.destroy()
                delattr(entry_widget, 'autocomplete_listbox')
        except:
            pass

if __name__ == "__main__":
    try:
        # 如果是Windows系统，尝试隐藏控制台窗口
        if sys.platform == 'win32':
            import ctypes
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
    except:
        pass
        
    root = tk.Tk()
    app = SituationReportGenerator(root)
    root.mainloop()