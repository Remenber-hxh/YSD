from dataclasses import dataclass
from typing import List, Dict, Optional
from pathlib import Path


# 自定义异常类
class ValidationError(Exception):
    """数据验证失败"""
    pass


class TemplateRenderError(Exception):
    """模板渲染失败"""
    pass


class FileNotFoundError(Exception):
    """文件未找到"""
    pass


@dataclass
class DocumentTemplate:
    """模板数据模型"""
    name: str
    file: Path
    description: str
    type: str
    fields: Dict[str, str]
    
    @classmethod
    def from_config(cls, config: dict, base_dir: Path):
        """从配置构建模板对象"""
        return cls(
            name=config["name"],
            file=base_dir / config["file"],
            description=config["description"],
            type=config["type"],
            fields=config["fields"]
        )


@dataclass
class DocumentContext:
    """文档生成上下文模型"""
    template: DocumentTemplate
    basic_info: Dict[str, str]
