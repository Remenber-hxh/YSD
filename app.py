import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import json
import os
import sys  # 新增导入
import re
import io
from datetime import datetime
from pathlib import Path
from typing import Dict, Any

# 设置标准输出编码为UTF-8，支持表情字符
if sys.platform.startswith('win'):
    # Windows环境下设置控制台编码
    # 只在stdout和stderr不为None时进行设置（解决打包后windowed模式下的AttributeError）
    if sys.stdout is not None and hasattr(sys.stdout, 'buffer'):
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    if sys.stderr is not None and hasattr(sys.stderr, 'buffer'):
        sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

# 核心库导入
from docxtpl import DocxTemplate
from docxtpl import DocxTemplate
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import traceback

# 安全打印函数，支持表情字符
def safe_print(*args, **kwargs):
    """安全打印函数，处理编码问题，支持表情字符"""
    try:
        print(*args, **kwargs)
    except UnicodeEncodeError:
        # 降级处理：替换所有非ASCII字符
        def replace_non_ascii(s):
            if isinstance(s, str):
                return ''.join(c if ord(c) < 128 else '?' for c in s)
            return s
        
        # 处理所有参数
        safe_args = [replace_non_ascii(arg) for arg in args]
        print(*safe_args, **kwargs)

# 自定义模块导入
from models import DocumentTemplate, DocumentContext, ValidationError, TemplateRenderError, FileNotFoundError
from services import ConfigService, ValidationService, DocumentService

# ============ 新增函数：资源路径获取 ============
def get_resource_path(relative_path):
    """获取资源的绝对路径。在开发环境和打包后均有效"""
    try:
        # PyInstaller创建临时文件夹后会存储路径在 _MEIPASS
        base_path = sys._MEIPASS
    except AttributeError:
        # 不在打包环境中，则使用当前文件的目录
        base_path = os.path.abspath(".")
    
    return os.path.join(base_path, relative_path)
# ==============================================

class GoodsAcceptanceSystem:
    """验收单质保金生成系统"""

    def __init__(self, root):
        self.root = root
        self.root.title("验收单，质保金选择生成脚本")
        self.root.geometry("500x600")
        
        # === 修改后的路径获取逻辑 ===
        # 获取配置文件的正确路径（兼容打包环境）
        config_path_str = get_resource_path("config.json")
        self.config_path = Path(config_path_str)
        self.base_dir = self.config_path.parent
        # ==========================
        
        # 初始化服务层
        self.config_service = ConfigService(self.config_path)
        self.config = self.config_service.config
        self.validation_service = ValidationService(self.config)
        self.document_service = DocumentService(self.base_dir, self.config)
        
        self.current_template = None
        self.field_widgets = {}
        
        self.setup_ui()
    
    # ... [后续代码保持不变] ...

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
        
        # 绑定鼠标滚轮事件
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        # 标题
        title = ttk.Label(main_frame, text="验收单，质保金生成脚本",
                          font=("微软雅黑", 16, "bold"), foreground="#2c3e50")
        title.grid(row=0, column=0, columnspan=2, pady=(0, 15))

        # ===== 第1步：模板选择 =====
        step1_frame = ttk.LabelFrame(main_frame, text=" 第1步：选择模板类型 ", padding="10")
        step1_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))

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
        self.step2_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))

        # ===== 生成按钮 =====
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=3, column=0, columnspan=2, pady=(20, 10))

        self.generate_btn = ttk.Button(button_frame, text="🚀 生成文件",
                                       command=self.generate_document,
                                       width=20)
        self.generate_btn.pack(side=tk.LEFT, padx=(0, 20))

        ttk.Button(button_frame, text="🔄 重置表单",
                   command=self.reset_form).pack(side=tk.LEFT, padx=(0, 10))

        # ===== 状态栏 =====
        self.status_var = tk.StringVar(value="就绪 - 请选择模板并填写信息")
        status_bar = ttk.Label(main_frame, textvariable=self.status_var,
                               relief=tk.SUNKEN, anchor=tk.W, padding=(5, 2))
        status_bar.grid(row=4, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(10, 0))

        # 配置main_frame的网格权重
        main_frame.columnconfigure(1, weight=1)

    def on_template_select(self, event):
        """当选择模板时触发"""
        selected_name = self.template_combo.get()
        for tmpl in self.config['templates']:
            if tmpl['name'] == selected_name:
                self.current_template = tmpl
                self.template_desc.config(text=tmpl['description'])
                self.update_input_fields()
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

            # 根据字段类型创建不同的输入控件
            if field_key in ["Services", "E_Services", "Remarks"]:
                # 创建多行文本框
                entry = scrolledtext.ScrolledText(self.step2_frame, width=40, height=6, wrap=tk.WORD)
                entry.grid(row=i, column=1, sticky=tk.W, pady=5)
            else:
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
            # 插入工程类值
            if field_key == "E_name":
                entry.insert(0, "XX服务名称")
            elif field_key == "E_Address":
                entry.insert(0, "无锡市新吴区XX路XX号")
            elif field_key in ["E_Customer", "E_Supplier"]:
                entry.insert(0, "示例单位")
            # elif field_key == "Number":
            #     entry.insert(0, "合同编号（如无需合同编号，可留空）")
            elif field_key == "Start_Date":
                entry.insert(0, "2024-01-01")
            elif field_key == "End_Date":
                entry.insert(0, "2024-01-31")
            elif field_key == "E_Services":
                # 多行文本框插入示例值
                entry.insert("1.0", "服务内容")
            # 维保类模板示例值
            elif field_key == "M_Name":
                entry.insert(0, "XX酒店XX维保（月份）")
            elif field_key == "Project_Address":
                entry.insert(0, "无锡市新吴区XX路XX号")
            elif field_key == "Party_B":
                entry.insert(0, "乙方单位名称")
            elif field_key == "M_worker":
                entry.insert(0, "乙方维保人员")
            elif field_key == "Service_Description":
                entry.insert(0, "（月份）服务说明")
            elif field_key == "Services":
                # 多行文本框插入示例值
                entry.insert("1.0", "分别XX月份，做了XX具体维保内容，根据维保报告进行梳理服务")
            
            # 插入质保金类值
            if field_key == "PartyA":
                entry.insert(0, "甲方单位")
            elif field_key == "PartyB":
                entry.insert(0, "乙方供应商单位")
            elif field_key == "Contract_Name":
                entry.insert(0, "xx项目")
            elif field_key == "Warranty_period":
                entry.insert(0, "一")
            elif field_key == "year":
                entry.insert(0, "2026年x月x日")
            elif field_key == "P":
                entry.insert(0, "5")
            elif field_key == "Remarks":
                entry.insert("1.0", "注：本合同x%质保金应为xxx元，截至目前已收款xxxx元，未收款为xxx款结元，收尾算金额为xxx元")
            
            # 为合同金额和质保金比例字段添加事件绑定，用于自动计算质保金金额
            if field_key in ["Amount", "P"]:
                entry.bind("<KeyRelease>", self.calculate_warranty_deposit)
            elif field_key == "W_deposit":
                # 质保金金额字段默认填充为0
                entry.insert(0, "0")

    def reset_form(self):
        """重置表单"""
        # 清空输入字段
        for widget in self.field_widgets.values():
            if isinstance(widget, (tk.Text, scrolledtext.ScrolledText)):
                widget.delete("1.0", tk.END)
            else:
                widget.delete(0, tk.END)

        self.status_var.set("表单已重置")
    
    def calculate_warranty_deposit(self, event=None):
        """自动计算质保金金额：W_deposit = Amount * P / 100"""
        try:
            # 获取合同金额和质保金比例字段
            amount_widget = self.field_widgets.get("Amount")
            p_widget = self.field_widgets.get("P")
            w_deposit_widget = self.field_widgets.get("W_deposit")
            
            if not all([amount_widget, p_widget, w_deposit_widget]):
                return
            
            # 获取输入值
            amount_str = amount_widget.get().strip()
            p_str = p_widget.get().strip()
            
            # 尝试将输入值转换为数字
            amount = float(amount_str) if amount_str else 0
            p = float(p_str) if p_str else 0
            
            # 计算质保金金额：合同金额 * 质保金比例（转换为小数）
            w_deposit = amount * p / 100
            
            # 将计算结果填入质保金金额字段，保留两位小数
            w_deposit_widget.delete(0, tk.END)
            w_deposit_widget.insert(0, f"{w_deposit:.2f}")
        except ValueError:
            # 如果输入值无法转换为数字，不进行计算
            pass
    def generate_document(self):
        """生成验收单文档"""
        # 1. 验证模板选择
        if not self.current_template:
            messagebox.showerror("错误", "请先选择模板类型！")
            return

        # 2. 收集基本信息
        basic_info = {}
        missing_fields = []

        for field_key, widget in self.field_widgets.items():
            # 区分不同类型的输入控件
            if isinstance(widget, (tk.Text, scrolledtext.ScrolledText)):
                value = widget.get("1.0", tk.END).strip()
            else:
                value = widget.get().strip()
            # 备注字段（Remarks）不是必填项，不填写也可以生成文件
            if not value and field_key != "Remarks":
                missing_fields.append(self.current_template['fields'][field_key])
            basic_info[field_key] = value

        if missing_fields:
            messagebox.showerror("错误", f"请填写以下必填信息：\n{', '.join(missing_fields)}")
            return

        # 3. 生成默认文件名
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        project_name = basic_info.get("project_name", "")
        if not project_name:
            project_name = basic_info.get("E_name", "")
        if project_name:
            safe_name = re.sub(r'[^\w\s-]', '', project_name).strip()
            safe_name = safe_name[:50]  # 限制文件名长度
        else:
            safe_name = "验收单"
        default_filename = f"{safe_name}_{timestamp}.docx"
        
        # 4. 弹出文件保存对话框
        filetypes = [("Word文档", "*.docx")]
        output_path_str = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=filetypes,
            initialfile=default_filename,
            title="选择文件保存位置"
        )
        
        if not output_path_str:
            # 用户取消选择
            self.status_var.set("生成已取消")
            return
        
        output_path = Path(output_path_str)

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
                basic_info=basic_info
            )
            
            # 8. 生成文档，传入自定义保存路径
            output_path = self.document_service.generate_document(doc_context, output_path)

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


def main():
    """程序主入口"""
    root = tk.Tk()

    # 设置窗口图标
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
        safe_print("✅ 依赖库检查通过")
    except ImportError as e:
        safe_print("❌ 缺少必要的库，请运行以下命令安装：")
        safe_print("pip install docxtpl python-docx")
        input("按Enter键退出...")
        exit(1)

    main()