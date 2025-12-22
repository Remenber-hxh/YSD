import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import json
import os
import re
from datetime import datetime
from pathlib import Path
from typing import List, Tuple, Dict, Any

# 核心库导入
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from PIL import Image, ImageTk
import traceback

# 自定义模块导入
from models import GoodsItem, DocumentTemplate, DocumentContext, ValidationError, TemplateRenderError, FileNotFoundError
from services import ConfigService, ValidationService, DocumentService, DataService


class GoodsAcceptanceSystem:
    """货物验收单生成系统"""

    def __init__(self, root):
        self.root = root
        self.root.title("货物验收单生成系统 v2.0")
        self.root.geometry("1000x800")

        # 初始化
        self.base_dir = Path(os.path.dirname(os.path.abspath(__file__)))
        self.config_path = self.base_dir / "config.json"
        
        # 初始化服务层
        self.config_service = ConfigService(self.config_path)
        self.config = self.config_service.config
        self.validation_service = ValidationService(self.config)
        self.document_service = DocumentService(self.base_dir, self.config)
        self.data_service = DataService(self.base_dir)
        
        self.current_template = None

        # 数据存储
        self.goods_data = []  # 货物清单数据
        self.photo_paths = []  # 图片路径
        self.field_widgets = {}  # 字段输入框

        # 创建界面
        self.setup_ui()

    def load_config(self):
        """加载配置文件"""
        config_file = self.base_dir / "config.json"
        if config_file.exists():
            with open(config_file, 'r', encoding='utf-8') as f:
                return json.load(f)
        return {"templates": []}

    def setup_ui(self):
        """构建用户界面"""
        # 创建canvas和垂直滚动条
        canvas = tk.Canvas(self.root)
        scrollbar_y = ttk.Scrollbar(self.root, orient="vertical", command=canvas.yview)
        
        # 主框架
        main_frame = ttk.Frame(canvas, padding="15")
        
        # 绑定滚动事件
        main_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(
                scrollregion=canvas.bbox("all")
            )
        )
        
        # 将main_frame添加到canvas
        canvas.create_window((0, 0), window=main_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar_y.set)
        
        # 布局canvas和滚动条
        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar_y.grid(row=0, column=1, sticky="ns")
        
        # 配置网格权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        # 标题
        title = ttk.Label(main_frame, text="货物验收单智能生成系统",
                          font=("微软雅黑", 16, "bold"), foreground="#2c3e50")
        title.grid(row=0, column=0, columnspan=3, pady=(0, 15))

        # ===== 第1步：模板选择 =====
        step1_frame = ttk.LabelFrame(main_frame, text=" 第1步：选择模板类型 ", padding="10")
        step1_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        ttk.Label(step1_frame, text="模板类型：").grid(row=0, column=0, sticky=tk.W, padx=(0, 10))

        self.template_combo = ttk.Combobox(step1_frame,
                                           values=[t['name'] for t in self.config['templates']],
                                           state="readonly", width=40)
        self.template_combo.grid(row=0, column=1, sticky=tk.W)
        self.template_combo.bind("<<ComboboxSelected>>", self.on_template_select)

        self.template_desc = ttk.Label(step1_frame, text="", foreground="gray", wraplength=700)
        self.template_desc.grid(row=1, column=0, columnspan=2, sticky=tk.W, pady=(5, 0))

        # ===== 第2步：基本信息填写 =====
        self.step2_frame = ttk.LabelFrame(main_frame, text=" 第2步：填写基本信息 ", padding="10")
        self.step2_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        # ===== 第3步：货物清单 =====
        self.step3_frame = ttk.LabelFrame(main_frame, text=" 第3步：货物清单 ", padding="10")
        self.step3_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        # 初始隐藏货物清单，根据模板类型动态显示
        self.step3_frame.grid_remove()

        # 清单表格
        self.setup_goods_table()

        # 清单操作按钮
        list_btn_frame = ttk.Frame(self.step3_frame)
        list_btn_frame.pack(fill=tk.X, pady=(5, 0))

        ttk.Button(list_btn_frame, text="➕ 添加一行",
                   command=self.add_goods_row).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(list_btn_frame, text="➖ 删除选中行",
                   command=self.delete_goods_row).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(list_btn_frame, text="📋 插入示例数据",
                   command=self.insert_example_data).pack(side=tk.LEFT)

        # ===== 第4步：验收照片 =====
        self.step4_frame = ttk.LabelFrame(main_frame, text=" 第4步：验收照片 ", padding="10")
        self.step4_frame.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        # 照片操作按钮
        photo_btn_frame = ttk.Frame(self.step4_frame)
        photo_btn_frame.pack(fill=tk.X, pady=(0, 5))

        # 照片预览区域（带滚动条）
        photo_scroll_frame = ttk.Frame(self.step4_frame)
        photo_scroll_frame.pack(fill=tk.BOTH, expand=True)

        # 创建canvas和滚动条
        self.photo_canvas = tk.Canvas(photo_scroll_frame)
        self.photo_scrollbar_y = ttk.Scrollbar(photo_scroll_frame, orient="vertical", command=self.photo_canvas.yview)
        self.photo_scrollbar_x = ttk.Scrollbar(photo_scroll_frame, orient="horizontal", command=self.photo_canvas.xview)

        # 创建内部frame
        self.photos_frame = ttk.Frame(self.photo_canvas)
        self.photos_frame.bind("<Configure>", lambda e: self.photo_canvas.configure(scrollregion=self.photo_canvas.bbox("all")))

        # 将内部frame添加到canvas
        self.photo_canvas.create_window((0, 0), window=self.photos_frame, anchor="nw")
        self.photo_canvas.configure(yscrollcommand=self.photo_scrollbar_y.set, xscrollcommand=self.photo_scrollbar_x.set)

        # 布局
        self.photo_canvas.grid(row=0, column=0, sticky="nsew")
        self.photo_scrollbar_y.grid(row=0, column=1, sticky="ns")
        self.photo_scrollbar_x.grid(row=1, column=0, sticky="ew")

        # 配置网格权重
        photo_scroll_frame.columnconfigure(0, weight=1)
        photo_scroll_frame.rowconfigure(0, weight=1)

        ttk.Button(photo_btn_frame, text="📷 添加照片",
                   command=self.add_photos).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(photo_btn_frame, text="🗑️ 清空照片",
                   command=self.clear_photos).pack(side=tk.LEFT)

        # 照片布局说明
        ttk.Label(photo_btn_frame, text="提示：单张居中 | 多张一行两个 | 表格中一行三个",
                  foreground="gray", font=("", 9)).pack(side=tk.LEFT, padx=(20, 0))

        # ===== 生成按钮 =====
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=5, column=0, columnspan=3, pady=(20, 10))

        self.generate_btn = ttk.Button(button_frame, text="🚀 生成验收单",
                                       command=self.generate_document,
                                       style="Accent.TButton", width=20)
        self.generate_btn.pack(side=tk.LEFT, padx=(0, 20))

        ttk.Button(button_frame, text="🔄 重置表单",
                   command=self.reset_form).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Button(button_frame, text="❓ 使用说明",
                   command=self.show_help).pack(side=tk.LEFT)

        # ===== 状态栏 =====
        self.status_var = tk.StringVar(value="就绪 - 请选择模板并填写信息")
        status_bar = ttk.Label(main_frame, textvariable=self.status_var,
                               relief=tk.SUNKEN, anchor=tk.W, padding=(5, 2))
        status_bar.grid(row=6, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(10, 0))

        # 配置main_frame的网格权重
        main_frame.columnconfigure(2, weight=1)
        main_frame.rowconfigure(4, weight=1)

    def setup_goods_table(self):
        """设置货物清单表格"""
        # 创建带滚动条的框架
        table_frame = ttk.Frame(self.step3_frame)
        table_frame.pack(fill=tk.BOTH, expand=True)

        # 表格
        self.goods_tree = ttk.Treeview(table_frame, show="headings", selectmode="browse")

        # 垂直滚动条
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.goods_tree.yview)
        self.goods_tree.configure(yscrollcommand=vsb.set)

        # 水平滚动条
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.goods_tree.xview)
        self.goods_tree.configure(xscrollcommand=hsb.set)

        # 布局
        self.goods_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        # 配置网格权重
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

    def on_template_select(self, event):
        """当选择模板时触发"""
        selected_name = self.template_combo.get()
        for tmpl in self.config['templates']:
            if tmpl['name'] == selected_name:
                self.current_template = tmpl
                self.template_desc.config(text=tmpl['description'])
                self.update_input_fields()
                
                # 检查模板是否需要表格
                if 'table_config' in tmpl:
                    # 需要表格，显示货物清单并更新表格
                    self.step3_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
                    self.update_goods_table_headers()
                else:
                    # 不需要表格，隐藏货物清单
                    self.step3_frame.grid_remove()
                break

    def update_input_fields(self):
        """更新基本信息输入字段"""
        # 清空现有字段
        for widget in self.step2_frame.winfo_children():
            widget.destroy()
        self.field_widgets.clear()

        if not self.current_template:
            return

        # 创建输入字段
        fields = self.current_template['fields']
        for i, (field_key, field_label) in enumerate(fields.items()):
            ttk.Label(self.step2_frame, text=f"{field_label}：").grid(
                row=i, column=0, sticky=tk.W, pady=5, padx=(0, 10))

            entry = ttk.Entry(self.step2_frame, width=40)
            entry.grid(row=i, column=1, sticky=tk.W, pady=5)

            self.field_widgets[field_key] = entry

            # 插入示例值
            if field_key == "project_name":
                entry.insert(0, "XX项目设备采购")
            elif field_key == "project_Address":
                entry.insert(0, "无锡市新吴区XX路XX号")
            elif field_key in ["Supplier", "Customer"]:
                entry.insert(0, "示例单位")

    def update_goods_table_headers(self):
        """更新货物表格的表头"""
        if not self.current_template:
            return

        # 检查模板是否需要表格
        if 'table_config' not in self.current_template:
            return

        # 清空现有数据
        for item in self.goods_tree.get_children():
            self.goods_tree.delete(item)

        # 设置新表头
        headers = self.current_template['table_config']['headers']
        self.goods_tree['columns'] = headers
        self.goods_tree['show'] = 'headings'

        # 设置列标题和宽度
        for header in headers:
            self.goods_tree.heading(header, text=header)
            # 根据表头长度调整宽度
            width = 80
            if '含税' in header or '单价' in header or '总价' in header:
                width = 100
            elif '规格' in header:
                width = 120
            elif '名称' in header:
                width = 150
            self.goods_tree.column(header, width=width, anchor='center')

        self.goods_data = []

    def add_goods_row(self):
        """添加货物清单行"""
        if not self.current_template:
            messagebox.showwarning("提示", "请先选择模板")
            return

        # 检查模板是否需要表格
        if 'table_config' not in self.current_template:
            return

        headers = self.current_template['table_config']['headers']
        row_count = len(self.goods_tree.get_children())

        # 创建默认值
        values = [str(row_count + 1)]  # 序号

        for i in range(1, len(headers)):
            if headers[i] == "签收数量":
                values.append("")  # 签收数量留空
            elif headers[i] == "含税单价（元）":
                values.append("0.00")
            elif headers[i] == "含税总价（元）":
                values.append("0.00")
            elif headers[i] == "数量":
                values.append("1")
            else:
                values.append("")

        self.goods_tree.insert('', 'end', values=values)

    def delete_goods_row(self):
        """删除选中的货物行"""
        selected_items = self.goods_tree.selection()
        if not selected_items:
            messagebox.showinfo("提示", "请先选择要删除的行")
            return

        for item in selected_items:
            self.goods_tree.delete(item)

        # 重新排序序号
        self.renumber_goods_rows()

    def renumber_goods_rows(self):
        """重新编号货物行"""
        items = self.goods_tree.get_children()
        for i, item in enumerate(items, 1):
            values = list(self.goods_tree.item(item)['values'])
            values[0] = str(i)  # 更新序号
            self.goods_tree.item(item, values=values)

    def insert_example_data(self):
        """插入示例数据"""
        if not self.current_template:
            return

        # 检查模板是否需要表格
        if 'table_config' not in self.current_template:
            return

        self.goods_data = []  # 清空现有数据

        if self.current_template['type'] == 'party_b':
            # 对乙模板示例数据（含数量）
            example_data = [
                ["1", "服务器", "DELL PowerEdge R740", "2", ""],
                ["2", "网络交换机", "华为 S6720-54C-EI-48S-AC", "1", ""],
                ["3", "监控摄像头", "海康威视 DS-2CD3T47WD-L", "8", ""]
            ]
        else:
            # 对甲模板示例数据（含价格）
            example_data = [
                ["1", "服务器", "DELL PowerEdge R740", "2", "45000.00", "90000.00", ""],
                ["2", "网络交换机", "华为 S6720-54C-EI-48S-AC", "1", "28000.00", "28000.00", ""]
            ]

        # 清空现有行
        for item in self.goods_tree.get_children():
            self.goods_tree.delete(item)

        # 插入示例数据
        for row in example_data:
            self.goods_tree.insert('', 'end', values=row)

    def add_photos(self):
        """添加照片"""
        filetypes = [
            ("图片文件", "*.png *.jpg *.jpeg *.bmp"),
            ("所有文件", "*.*")
        ]

        filenames = filedialog.askopenfilenames(
            title="选择验收照片",
            filetypes=filetypes
        )

        for filename in filenames:
            if filename not in self.photo_paths:
                self.photo_paths.append(filename)
                self.display_photo_thumbnail(filename)

        self.status_var.set(f"已添加 {len(filenames)} 张照片，总计 {len(self.photo_paths)} 张")

    def display_photo_thumbnail(self, image_path):
        """显示照片缩略图"""
        try:
            img = Image.open(image_path)
            img.thumbnail((100, 100))
            photo = ImageTk.PhotoImage(img)

            # 创建缩略图框架
            thumb_frame = ttk.Frame(self.photos_frame)
            thumb_frame.pack(side=tk.LEFT, padx=5, pady=5)

            # 显示图片
            label = ttk.Label(thumb_frame, image=photo)
            label.image = photo  # 保持引用
            label.pack()

            # 显示文件名
            filename = os.path.basename(image_path)
            if len(filename) > 15:
                filename = filename[:12] + "..."
            ttk.Label(thumb_frame, text=filename, font=("", 8)).pack()

        except Exception as e:
            print(f"加载缩略图失败: {e}")

    def clear_photos(self):
        """清空所有照片"""
        self.photo_paths.clear()
        for widget in self.photos_frame.winfo_children():
            widget.destroy()
        self.status_var.set("已清空所有照片")

    def reset_form(self):
        """重置表单"""
        self.goods_data = []
        self.photo_paths = []

        # 清空表格
        for item in self.goods_tree.get_children():
            self.goods_tree.delete(item)

        # 清空照片预览
        for widget in self.photos_frame.winfo_children():
            widget.destroy()

        # 清空输入字段
        for entry in self.field_widgets.values():
            entry.delete(0, tk.END)

        self.status_var.set("表单已重置")

    def show_help(self):
        """显示使用说明"""
        help_text = """
        【使用说明】

        1. 选择模板：
           • 对乙货物类：乙方为发包方（无锡璟邑科技）
           • 对甲货物类：甲方为发包方

        2. 填写基本信息：
           • 项目名称、项目地址、单位信息等

        3. 填写货物清单：
           • 签收数量列请留空
           • ≤3行时：表格会嵌入到正文中
           • ＞3行时：表格会放在文档末尾的附件一

        4. 添加验收照片：
           • 单张照片：居中均匀放大
           • 多张照片：一行两个排列
           • 表格中的照片：一行三个排列

        5. 生成文档：
           • 点击【生成验收单】按钮
           • 生成的文档保存在 output 文件夹中
        """

        messagebox.showinfo("使用说明", help_text)

    def generate_document(self):
        """生成验收单文档"""
        # 1. 验证模板选择
        if not self.current_template:
            messagebox.showerror("错误", "请先选择模板类型！")
            return

        # 2. 收集基本信息
        basic_info = {}
        missing_fields = []

        for field_key, entry in self.field_widgets.items():
            value = entry.get().strip()
            if not value:
                missing_fields.append(self.current_template['fields'][field_key])
            basic_info[field_key] = value

        if missing_fields:
            messagebox.showerror("错误", f"请填写以下必填信息：\n{', '.join(missing_fields)}")
            return

        # 3. 收集货物数据（仅当模板需要表格时）
        goods_items = []
        if 'table_config' in self.current_template:
            headers = self.current_template['table_config']['headers']
            goods_items = self.data_service.goods_items_from_treeview(self.goods_tree, headers)

            if not goods_items:
                if not messagebox.askokcancel("提示", "货物清单为空，确定要继续吗？"):
                    return

        # 4. 验证照片（可选，仅当有照片路径时验证）
        photo_paths = [Path(p) for p in self.photo_paths]

        # 5. 更新状态，开始生成
        self.status_var.set("正在生成文档，请稍候...")
        self.generate_btn.config(state="disabled")
        self.root.update()

        try:
            # 6. 创建模板对象
            template_obj = DocumentTemplate.from_config(self.current_template, self.base_dir)
            
            # 7. 创建文档上下文
            doc_context = DocumentContext(
                template=template_obj,
                goods_items=goods_items,
                photo_paths=photo_paths,
                basic_info=basic_info
            )
            
            # 8. 生成文档
            output_path = self.document_service.generate_document(doc_context)

            if output_path:
                self.status_var.set(f"生成成功！文件已保存到：{output_path}")

                # 询问是否打开文件
                if messagebox.askyesno("成功", f"✅ 验收单已生成！\n\n文件路径：{output_path}\n\n是否立即打开文件？"):
                    os.startfile(output_path)

        except TemplateRenderError as e:
            error_msg = f"生成文档失败：\n{str(e)}"
            messagebox.showerror("生成失败", error_msg)
            self.status_var.set("生成失败，请检查错误信息")
        except Exception as e:
            error_msg = f"生成过程中出现错误：\n{str(e)}\n\n详细错误：\n{traceback.format_exc()}"
            messagebox.showerror("生成失败", error_msg)
            self.status_var.set("生成失败，请检查错误信息")

        finally:
            self.generate_btn.config(state="normal")

    def create_document(self, context, goods_data):
        """创建Word文档"""
        # 1. 加载模板
        template_path = self.base_dir / self.current_template['file']
        if not template_path.exists():
            messagebox.showerror("错误", f"找不到模板文件：{template_path}")
            return None

        doc = DocxTemplate(str(template_path))

        # 2. 获取当前日期
        current_date = datetime.now()
        context['year'] = str(current_date.year)
        context['month'] = str(current_date.month).zfill(2)
        context['day'] = str(current_date.day).zfill(2)
        
        # 处理模板变量兼容性，将带下划线的变量名复制到带空格的键名中
        # 修复 jinja2 无法处理空格变量名的问题
        if 'Start_Date' in context:
            context['Start Date'] = context['Start_Date']
        if 'End_Date' in context:
            context['End Date'] = context['End_Date']

        # 3. 处理货物清单（仅当模板需要时）
        if 'table_config' in self.current_template:
            table_config = self.current_template['table_config']
            max_inline_rows = table_config['max_inline_rows']

            # 判断是否内嵌表格
            if len(goods_data) <= max_inline_rows:
                # 创建内嵌表格
                inline_table = self.create_inline_table(doc, goods_data, table_config)
                context['inline_table'] = inline_table
                context['show_attachment_table'] = False
            else:
                # 标记需要单独的附件表格
                context['inline_table'] = ""
                context['show_attachment_table'] = True
        else:
            # 模板不需要表格，跳过表格处理
            context['inline_table'] = ""
            context['show_attachment_table'] = False

        # 4. 渲染主文档
        doc.render(context)

        # 5. 如果有单独的附件表格且模板需要表格，添加附件一
        if 'table_config' in self.current_template and len(goods_data) > max_inline_rows:
            self.add_attachment_table(doc, goods_data, table_config, context.get('project_name', ''))

        # 6. 添加验收照片（附件二）
        if self.photo_paths:
            self.add_acceptance_photos(doc, self.photo_paths)

        # 7. 保存文档
        output_dir = self.base_dir / "output"
        output_dir.mkdir(exist_ok=True)

        # 获取安全的文件名
        safe_name = "验收单"
        # 尝试从context中获取项目名称或工程名称
        for key in ['project_name', 'E_name']:
            if key in context and context[key]:
                safe_name = re.sub(r'[^\w\s-]', '', context[key]).strip()
                break
        safe_name = safe_name[:50]  # 限制文件名长度

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"{safe_name}_{timestamp}.docx"
        output_path = output_dir / output_filename

        doc.save(output_path)
        return output_path

    def create_inline_table(self, doc, goods_data, table_config):
        """创建内嵌表格（用于替换正文中的占位符）"""
        # 这里我们返回一个HTML表格，docxtpl可以渲染
        headers = table_config['headers']

        # 创建HTML表格
        html = '<table border="1" cellspacing="0" cellpadding="4" style="border-collapse: collapse; width: 100%; font-size: 10pt;">'

        # 表头
        html += '<tr style="background-color: #f2f2f2;">'
        for header in headers:
            html += f'<th style="padding: 6px; text-align: center; font-weight: bold;">{header}</th>'
        html += '</tr>'

        # 数据行
        for row in goods_data:
            html += '<tr>'
            for i, cell in enumerate(row):
                # 签收数量列留空
                if headers[i] == "签收数量" and cell == "":
                    html += '<td style="padding: 4px; text-align: center;">&nbsp;</td>'
                else:
                    align = "center" if i in [0, 2] or "数量" in headers[i] or "单价" in headers[i] or "总价" in \
                                        headers[i] else "left"
                    html += f'<td style="padding: 4px; text-align: {align};">{cell}</td>'
            html += '</tr>'

        html += '</table>'
        return html

    def add_attachment_table(self, doc, goods_data, table_config, project_name):
        """在文档末尾添加附件表格"""
        # 添加分页符
        from docx.enum.section import WD_SECTION
        doc.add_page_break()

        # 添加附件一标题
        p = doc.add_paragraph()
        run = p.add_run("附件一：")
        run.bold = True
        run.font.size = Pt(14)

        # 添加说明文字
        if project_name:
            p = doc.add_paragraph()
            p.add_run(f"{project_name}采购清单如下：").font.size = Pt(12)

        # 创建表格
        headers = table_config['headers']
        table = doc.add_table(rows=1, cols=len(headers))
        table.style = 'Table Grid'

        # 设置表头
        hdr_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            hdr_cells[i].text = header
            hdr_cells[i].paragraphs[0].runs[0].font.bold = True
            hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 添加数据行
        for row_data in goods_data:
            row_cells = table.add_row().cells
            for i, cell_value in enumerate(row_data):
                cell = row_cells[i]
                cell.text = str(cell_value) if cell_value is not None else ""

                # 设置对齐方式
                paragraph = cell.paragraphs[0]
                if i == 0 or "数量" in headers[i] or "单价" in headers[i] or "总价" in headers[i]:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                else:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

                # 签收数量列留空
                if headers[i] == "签收数量" and cell_value == "":
                    cell.text = ""

    def add_acceptance_photos(self, doc, photo_paths):
        """添加验收照片，智能排版"""
        if not photo_paths:
            return

        # 添加分页符
        from docx.enum.section import WD_SECTION
        doc.add_page_break()

        # 添加附件二标题
        p = doc.add_paragraph()
        run = p.add_run("附件二：验收照片")
        run.bold = True
        run.font.size = Pt(14)

        num_photos = len(photo_paths)
        photo_rules = self.config.get('photo_rules', {})

        if num_photos == 1:
            # 单张照片：居中放大
            self.add_single_photo(doc, photo_paths[0], photo_rules.get('single_photo_width', 12.0))
        elif num_photos <= 6:
            # 少量照片：一行两个
            self.add_photos_in_grid(doc, photo_paths, 2, photo_rules.get('grid_photo_width', 7.0))
        else:
            # 大量照片：用表格排列，一行三个
            self.add_photos_in_table(doc, photo_paths, 3, photo_rules.get('table_photo_width', 4.5))

    def add_single_photo(self, doc, photo_path, width_cm):
        """添加单张居中照片"""
        try:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # 添加图片
            run = p.add_run()
            run.add_picture(photo_path, width=Cm(width_cm))

            # 添加图片说明
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            filename = os.path.basename(photo_path)
            p.add_run(f"验收照片：{filename}").font.size = Pt(10)
            p.paragraph_format.space_after = Pt(12)

        except Exception as e:
            print(f"添加单张照片失败: {e}")
            doc.add_paragraph(f"[图片加载失败: {os.path.basename(photo_path)}]")

    def add_photos_in_grid(self, doc, photo_paths, cols, width_cm):
        """网格形式添加照片"""
        photo_width = Cm(width_cm)

        for i in range(0, len(photo_paths), cols):
            # 创建一行
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

            for j in range(cols):
                idx = i + j
                if idx < len(photo_paths):
                    try:
                        run = p.add_run()
                        run.add_picture(photo_paths[idx], width=photo_width)

                        # 图片间添加空格
                        if j < cols - 1:
                            run.add_text(" " * 5)
                    except Exception as e:
                        print(f"添加网格照片失败 {photo_paths[idx]}: {e}")

            # 行间距
            doc.add_paragraph()

    def add_photos_in_table(self, doc, photo_paths, cols, width_cm):
        """用表格排列照片"""
        rows_needed = (len(photo_paths) + cols - 1) // cols
        table = doc.add_table(rows=rows_needed, cols=cols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = 'Table Grid'

        # 设置表格属性
        for row in table.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        # 填充照片
        photo_idx = 0
        photo_width = Cm(width_cm)

        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                if photo_idx < len(photo_paths):
                    p = cell.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

                    try:
                        run = p.add_run()
                        run.add_picture(photo_paths[photo_idx], width=photo_width)

                        # 添加图片编号
                        p = cell.add_paragraph()
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p.add_run(f"图{photo_idx + 1}").font.size = Pt(9)

                    except Exception as e:
                        print(f"添加表格照片失败: {e}")
                        p.add_run(f"[图片{photo_idx + 1}]")

                    photo_idx += 1


def main():
    """程序主入口"""
    root = tk.Tk()

    # 设置窗口图标（如果有）
    try:
        root.iconbitmap('icon.ico')
    except:
        pass

    # 创建应用实例
    app = GoodsAcceptanceSystem(root)

    # 运行主循环
    root.mainloop()


if __name__ == "__main__":
    # 检查必要的库
    try:
        from docxtpl import DocxTemplate
        from PIL import Image

        print("✅ 依赖库检查通过")
    except ImportError as e:
        print("❌ 缺少必要的库，请运行以下命令安装：")
        print("pip install docxtpl pillow python-docx")
        input("按Enter键退出...")
        exit(1)

    main()