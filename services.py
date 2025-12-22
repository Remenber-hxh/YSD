import json
import os
import re
import traceback
from pathlib import Path
from typing import List, Dict, Optional
from datetime import datetime

# 核心库导入
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from PIL import Image

# 自定义模型导入
from models import (
    GoodsItem, DocumentTemplate, DocumentContext, PhotoConfig, TableConfig,
    ValidationError, TemplateRenderError, FileNotFoundError
)


class ConfigService:
    """配置管理服务"""
    
    def __init__(self, config_path: Path):
        self.config_path = config_path
        self.config = self.load_config()
    
    def load_config(self) -> Dict:
        """加载配置文件"""
        if not self.config_path.exists():
            raise FileNotFoundError(f"配置文件不存在: {self.config_path}")
        
        with open(self.config_path, 'r', encoding='utf-8') as f:
            return json.load(f)
    
    def get_templates(self) -> List[Dict]:
        """获取所有模板配置"""
        return self.config.get("templates", [])
    
    def get_template_by_name(self, name: str) -> Optional[Dict]:
        """根据名称获取模板配置"""
        for template in self.get_templates():
            if template["name"] == name:
                return template
        return None
    
    def get_photo_config(self) -> PhotoConfig:
        """获取照片配置"""
        return PhotoConfig.from_config(self.config)
    
    def get_validation_rules(self) -> Dict:
        """获取验证规则"""
        return self.config.get("validation", {})


class ValidationService:
    """数据验证服务"""
    
    def __init__(self, config: Dict):
        self.config = config
        self.validation_rules = config.get("validation", {})
    
    def validate_basic_info(self, template: DocumentTemplate, basic_info: Dict[str, str]) -> Dict[str, List[str]]:
        """验证基本信息"""
        errors = {}
        required_fields = self.validation_rules.get("required_fields", [])
        
        # 获取模板特定的必填字段
        for field_key in template.fields.keys():
            # 检查是否为必填字段
            if field_key in required_fields:
                if not basic_info.get(field_key, "").strip():
                    if "required" not in errors:
                        errors["required"] = []
                    errors["required"].append(template.fields[field_key])
        
        return errors
    
    def validate_goods_data(self, goods_data: List[GoodsItem]) -> Dict[str, List[str]]:
        """验证货物清单数据"""
        errors = {}
        numeric_fields = self.validation_rules.get("numeric_fields", ["quantity", "unit_price"])
        
        for idx, item in enumerate(goods_data, 1):
            # 检查货物名称是否为空
            if not item.name.strip():
                if "name" not in errors:
                    errors["name"] = []
                errors["name"].append(f"第{idx}行：货物名称不能为空")
            
            # 检查数量是否为有效数字
            if item.quantity and "quantity" in numeric_fields:
                try:
                    float(item.quantity)
                except ValueError:
                    if "quantity" not in errors:
                        errors["quantity"] = []
                    errors["quantity"].append(f"第{idx}行：数量必须是有效数字")
            
            # 检查单价是否为有效数字
            if item.unit_price and "unit_price" in numeric_fields:
                try:
                    float(item.unit_price)
                except ValueError:
                    if "unit_price" not in errors:
                        errors["unit_price"] = []
                    errors["unit_price"].append(f"第{idx}行：单价必须是有效数字")
        
        return errors
    
    def validate_photos(self, photo_paths: List[Path]) -> Dict[str, List[str]]:
        """验证照片"""
        errors = {}
        
        for photo_path in photo_paths:
            if not photo_path.exists():
                if "path" not in errors:
                    errors["path"] = []
                errors["path"].append(f"照片不存在: {photo_path}")
            
            try:
                Image.open(photo_path)
            except Exception as e:
                if "format" not in errors:
                    errors["format"] = []
                errors["format"].append(f"照片格式错误: {photo_path} - {str(e)}")
        
        return errors
    
    def validate_all(self, context: DocumentContext) -> Dict[str, List[str]]:
        """验证所有数据"""
        all_errors = {}
        
        # 验证基本信息
        basic_errors = self.validate_basic_info(context.template, context.basic_info)
        if basic_errors:
            all_errors.update(basic_errors)
        
        # 验证货物数据（如果模板需要表格）
        if context.template.requires_table:
            goods_errors = self.validate_goods_data(context.goods_items)
            if goods_errors:
                all_errors.update(goods_errors)
        
        # 验证照片
        photo_errors = self.validate_photos(context.photo_paths)
        if photo_errors:
            all_errors.update(photo_errors)
        
        return all_errors


class DocumentService:
    """文档生成服务"""
    
    def __init__(self, base_dir: Path, config: Dict):
        self.base_dir = base_dir
        self.config = config
        self.photo_config = PhotoConfig.from_config(config)
    
    def generate_document(self, context: DocumentContext) -> Path:
        """生成验收单文档"""
        try:
            # 1. 加载模板
            print(f"[调试] 模板路径: {context.template.file}")
            if not context.template.file.exists():
                raise FileNotFoundError(f"模板文件不存在: {context.template.file}")
            
            doc = DocxTemplate(str(context.template.file))
            print(f"[调试] 模板加载成功")
            
            # 2. 构建上下文
            doc_context = self.build_document_context(context)
            print(f"[调试] 上下文构建完成")
            print(f"[调试] 完整上下文: {doc_context}")
            
            # 3. 渲染主文档
            doc.render(doc_context)
            print(f"[调试] 主文档渲染完成")
            
            # 4. 如果需要附件表格，添加附件一
            if context.template.requires_table and len(context.goods_items) > context.template.table_config.get("max_inline_rows", 3):
                self.add_attachment_table(doc, context)
                print(f"[调试] 附件表格添加完成")
            
            # 5. 添加验收照片（如果有）
            if context.photo_paths:
                self.add_acceptance_photos(doc, context)
                print(f"[调试] 验收照片添加完成")
            
            # 6. 保存文档
            output_path = self.save_document(doc, context)
            print(f"[调试] 文档保存成功，路径: {output_path}")
            return output_path
            
        except Exception as e:
            traceback.print_exc()
            raise TemplateRenderError(f"生成文档失败: {str(e)}")
    
    def build_document_context(self, context: DocumentContext) -> Dict:
        """构建文档生成上下文"""
        # 基础信息
        doc_context = context.basic_info.copy()
        
        # 添加当前日期
        current_date = datetime.now()
        doc_context['year'] = str(current_date.year)
        doc_context['month'] = str(current_date.month).zfill(2)
        doc_context['day'] = str(current_date.day).zfill(2)
        
        # 处理模板变量兼容性
        # 将带下划线的变量名复制到带空格的键名中
        for key in list(doc_context.keys()):
            if '_' in key:
                space_key = key.replace('_', ' ')
                doc_context[space_key] = doc_context[key]
        
        # 处理货物清单（如果模板需要表格）
        if context.template.requires_table:
            table_config = context.template.table_config
            max_inline_rows = table_config.get("max_inline_rows", 3)
            
            if len(context.goods_items) <= max_inline_rows:
                # 创建内嵌表格
                goods_table = self.create_inline_table(context)
                print(f"[调试] 生成的表格内容: {goods_table[:200]}...")  # 调试信息
                # 同时支持带空格和不带空格的占位符
                doc_context['goods_table'] = goods_table
                doc_context['goods table'] = goods_table
                doc_context['inline_table'] = goods_table
                doc_context['inline table'] = goods_table
                doc_context['show_attachment_table'] = False
            else:
                # 标记需要单独的附件表格
                doc_context['goods_table'] = ""
                doc_context['goods table'] = ""
                doc_context['inline_table'] = ""
                doc_context['inline table'] = ""
                print(f"[调试] 货物数量超过{max_inline_rows}行，需要生成附件表格")  # 调试信息
                doc_context['show_attachment_table'] = True
        else:
            # 模板不需要表格
            doc_context['goods_table'] = ""
            doc_context['goods table'] = ""
            doc_context['inline_table'] = ""
            doc_context['inline table'] = ""
            print(f"[调试] 模板不需要表格")  # 调试信息
            doc_context['show_attachment_table'] = False
        
        # 调试信息：显示上下文内容
        print(f"[调试] 上下文键: {list(doc_context.keys())}")
        
        return doc_context
    
    def create_inline_table(self, context: DocumentContext) -> str:
        """创建内嵌表格"""
        headers = context.template.table_config.get("headers", [])
        
        # 创建HTML表格
        html = '<table border="1" cellspacing="0" cellpadding="4" style="border-collapse: collapse; width: 100%; font-size: 10pt;">' + \
               '<tr style="background-color: #f2f2f2;">'
        
        # 表头
        for header in headers:
            html += f'<th style="padding: 6px; text-align: center; font-weight: bold;">{header}</th>'
        html += '</tr>'
        
        # 数据行
        for item in context.goods_items:
            html += '<tr>'
            
            for header in headers:
                # 根据表头获取对应的值
                if header == "序号":
                    value = item.seq
                elif header == "名称" or header == "货物名称":
                    value = item.name
                elif header == "规格" or header == "规格型号":
                    value = item.spec
                elif header == "单位":
                    value = item.unit
                elif header == "数量":
                    value = item.quantity
                elif "单价" in header:
                    value = item.unit_price
                elif "金额" in header or "总价" in header:
                    value = item.total_price
                elif "签收数量" in header:
                    value = item.signed_quantity
                elif "备注" in header:
                    value = item.remark
                else:
                    value = ""
                
                # 设置对齐方式
                align = "center"
                if header in ["名称", "货物名称", "规格", "规格型号", "备注"]:
                    align = "left"
                
                html += f'<td style="padding: 4px; text-align: {align};">{value}</td>'
            
            html += '</tr>'
        
        html += '</table>'
        return html
    
    def add_attachment_table(self, doc: DocxTemplate, context: DocumentContext):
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
        project_name = context.basic_info.get("project_name", context.basic_info.get("E_name", ""))
        if project_name:
            p = doc.add_paragraph()
            p.add_run(f"{project_name}采购清单如下：").font.size = Pt(12)
        
        # 创建表格
        headers = context.template.table_config.get("headers", [])
        table = doc.add_table(rows=1, cols=len(headers))
        table.style = 'Table Grid'
        
        # 设置表头
        hdr_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            hdr_cells[i].text = header
            hdr_cells[i].paragraphs[0].runs[0].font.bold = True
            hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # 添加数据行
        for item in context.goods_items:
            row_cells = table.add_row().cells
            
            for i, header in enumerate(headers):
                # 根据表头获取对应的值
                if header == "序号":
                    value = item.seq
                elif header == "名称" or header == "货物名称":
                    value = item.name
                elif header == "规格" or header == "规格型号":
                    value = item.spec
                elif header == "单位":
                    value = item.unit
                elif header == "数量":
                    value = item.quantity
                elif "单价" in header:
                    value = item.unit_price
                elif "金额" in header or "总价" in header:
                    value = item.total_price
                elif "签收数量" in header:
                    value = item.signed_quantity
                elif "备注" in header:
                    value = item.remark
                else:
                    value = ""
                
                # 设置单元格内容
                cell = row_cells[i]
                cell.text = str(value) if value is not None else ""
                
                # 设置对齐方式
                paragraph = cell.paragraphs[0]
                if header in ["序号", "数量", "单价", "金额", "总价", "签收数量", "单位"]:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                else:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    
    def add_acceptance_photos(self, doc: DocxTemplate, context: DocumentContext):
        """在文档末尾添加验收照片"""
        # 添加分页符
        from docx.enum.section import WD_SECTION
        doc.add_page_break()
        
        # 添加换行符
        doc.add_paragraph()
        
        # 添加附件二标题
        p = doc.add_paragraph()
        run = p.add_run("附件二：验收照片")
        run.bold = True
        run.font.size = Pt(14)
        
        num_photos = len(context.photo_paths)
        
        if num_photos == 1:
            # 单张照片：居中放大
            self.add_single_photo(doc, context.photo_paths[0])
        elif num_photos <= 6:
            # 少量照片：一行两个
            self.add_photos_in_grid(doc, context.photo_paths, 2)
        else:
            # 大量照片：用表格排列，一行三个
            self.add_photos_in_table(doc, context.photo_paths, 3)
    
    def add_single_photo(self, doc: DocxTemplate, photo_path: Path):
        """添加单张居中照片"""
        try:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # 添加图片
            run = p.add_run()
            run.add_picture(str(photo_path), width=Cm(self.photo_config.single_width))
            
        except Exception as e:
            print(f"添加单张照片失败: {photo_path} - {str(e)}")
    
    def add_photos_in_grid(self, doc: DocxTemplate, photo_paths: List[Path], cols: int):
        """网格形式添加照片"""
        photo_width = Cm(self.photo_config.grid_width)
        
        for i in range(0, len(photo_paths), cols):
            # 创建一行
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            for j in range(cols):
                idx = i + j
                if idx < len(photo_paths):
                    try:
                        run = p.add_run()
                        run.add_picture(str(photo_paths[idx]), width=photo_width)
                        
                        # 图片间添加空格
                        if j < cols - 1:
                            run.add_text(" " * 5)
                    except Exception as e:
                        print(f"添加网格照片失败 {photo_paths[idx]}: {str(e)}")
            
            # 行间距
            doc.add_paragraph()
    
    def add_photos_in_table(self, doc: DocxTemplate, photo_paths: List[Path], cols: int):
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
        photo_width = Cm(self.photo_config.table_width)
        
        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                if photo_idx < len(photo_paths):
                    p = cell.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    
                    try:
                        run = p.add_run()
                        run.add_picture(str(photo_paths[photo_idx]), width=photo_width)
                        
                    except Exception as e:
                        print(f"添加表格照片失败: {photo_paths[photo_idx]} - {str(e)}")
                    
                    photo_idx += 1
    
    def save_document(self, doc: DocxTemplate, context: DocumentContext) -> Path:
        """保存文档"""
        # 创建输出目录
        output_dir = self.base_dir / "output"
        output_dir.mkdir(exist_ok=True)
        
        # 生成文件名
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        # 尝试从上下文获取项目名称或工程名称
        project_name = context.basic_info.get("project_name", "")
        if not project_name:
            project_name = context.basic_info.get("E_name", "")
        
        # 安全的文件名
        if project_name:
            safe_name = re.sub(r'[^\w\s-]', '', project_name).strip()
            safe_name = safe_name[:50]  # 限制文件名长度
        else:
            safe_name = "验收单"
        
        output_filename = f"{safe_name}_{timestamp}.docx"
        output_path = output_dir / output_filename
        
        # 保存文档
        doc.save(str(output_path))
        return output_path


class DataService:
    """数据处理服务"""
    
    def __init__(self, base_dir: Path):
        self.base_dir = base_dir
    
    def goods_items_from_treeview(self, tree: any, headers: List[str]) -> List[GoodsItem]:
        """从Treeview获取货物清单项"""
        goods_items = []
        for item in tree.get_children():
            values = tree.item(item)["values"]
            goods_item = GoodsItem.from_treeview_row(values, headers)
            goods_items.append(goods_item)
        return goods_items
    
    def format_goods_data_for_display(self, goods_items: List[GoodsItem], headers: List[str]) -> List[List[str]]:
        """将货物数据格式化为Treeview显示格式"""
        display_data = []
        for item in goods_items:
            row = []
            for header in headers:
                if header == "序号":
                    row.append(item.seq)
                elif header == "名称" or header == "货物名称":
                    row.append(item.name)
                elif header == "规格" or header == "规格型号":
                    row.append(item.spec)
                elif header == "单位":
                    row.append(item.unit)
                elif header == "数量":
                    row.append(item.quantity)
                elif "单价" in header:
                    row.append(item.unit_price)
                elif "金额" in header or "总价" in header:
                    row.append(item.total_price)
                elif "签收数量" in header:
                    row.append(item.signed_quantity)
                elif "备注" in header:
                    row.append(item.remark)
                else:
                    row.append("")
            display_data.append(row)
        return display_data
