import json
import os
import re
import traceback
from pathlib import Path
from typing import List, Dict, Optional
from datetime import datetime

# 核心库导入
from docxtpl import DocxTemplate
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# 自定义模型导入
from models import (
    DocumentTemplate, DocumentContext,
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
    
    def validate_all(self, context: DocumentContext) -> Dict[str, List[str]]:
        """验证所有数据"""
        all_errors = {}
        
        # 验证基本信息
        basic_errors = self.validate_basic_info(context.template, context.basic_info)
        if basic_errors:
            all_errors.update(basic_errors)
        
        return all_errors


class DocumentService:
    """文档生成服务"""
    
    def __init__(self, base_dir: Path, config: Dict):
        self.base_dir = base_dir
        self.config = config
    
    def generate_document(self, context: DocumentContext, output_path: Optional[Path] = None) -> Path:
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
            
            # 4. 保存文档
            saved_path = self.save_document(doc, context, output_path)
            print(f"[调试] 文档保存成功，路径: {saved_path}")
            return saved_path
            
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
        
        # 调试信息：显示上下文内容
        print(f"[调试] 上下文键: {list(doc_context.keys())}")
        
        return doc_context
    
    def save_document(self, doc: DocxTemplate, context: DocumentContext, custom_path: Optional[Path] = None) -> Path:
        """保存文档"""
        if custom_path:
            # 使用自定义路径
            output_path = custom_path
        else:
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



