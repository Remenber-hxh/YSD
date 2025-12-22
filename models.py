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
class GoodsItem:
    """货物清单项数据模型"""
    seq: str
    name: str
    spec: str
    quantity: str
    unit: str = ""
    unit_price: str = ""
    total_price: str = ""
    signed_quantity: str = ""
    remark: str = ""
    
    @classmethod
    def from_treeview_row(cls, values: List[str], headers: List[str]):
        """从Treeview行数据构建对象"""
        item_dict = {}
        for i, header in enumerate(headers):
            if i < len(values):
                value = values[i]
                # 根据表头映射到属性
                if header == "序号":
                    item_dict["seq"] = value
                elif header == "货物名称" or header == "名称":
                    item_dict["name"] = value
                elif header == "规格型号" or header == "规格":
                    item_dict["spec"] = value
                elif header == "单位":
                    item_dict["unit"] = value
                elif header == "数量":
                    item_dict["quantity"] = value
                elif "单价" in header:
                    item_dict["unit_price"] = value
                elif "金额" in header or "总价" in header:
                    item_dict["total_price"] = value
                elif "签收数量" in header:
                    item_dict["signed_quantity"] = value
                elif "备注" in header:
                    item_dict["remark"] = value
        return cls(**item_dict)


@dataclass
class DocumentTemplate:
    """模板数据模型"""
    name: str
    file: Path
    description: str
    type: str
    fields: Dict[str, str]
    table_config: Optional[Dict] = None
    requires_table: bool = True
    
    @classmethod
    def from_config(cls, config: dict, base_dir: Path):
        """从配置构建模板对象"""
        requires_table = "table_config" in config
        return cls(
            name=config["name"],
            file=base_dir / config["file"],
            description=config["description"],
            type=config["type"],
            fields=config["fields"],
            table_config=config.get("table_config"),
            requires_table=requires_table
        )


@dataclass
class DocumentContext:
    """文档生成上下文模型"""
    template: DocumentTemplate
    goods_items: List[GoodsItem]
    photo_paths: List[Path]
    basic_info: Dict[str, str]


@dataclass
class PhotoConfig:
    """照片配置模型"""
    single_width: float
    grid_cols: int
    grid_width: float
    table_cols: int
    table_width: float
    
    @classmethod
    def from_config(cls, config: dict):
        """从配置构建照片配置对象"""
        photo_rules = config.get("photo_rules", {})
        return cls(
            single_width=photo_rules.get("single_photo_width", 12.0),
            grid_cols=photo_rules.get("photos_per_row_grid", 2),
            grid_width=photo_rules.get("grid_photo_width", 7.0),
            table_cols=photo_rules.get("photos_per_row_table", 3),
            table_width=photo_rules.get("table_photo_width", 4.5)
        )


@dataclass
class TableConfig:
    """表格配置模型"""
    max_inline_rows: int
    headers: List[str]
    column_widths: List[float]
    
    @classmethod
    def from_config(cls, config: dict):
        """从配置构建表格配置对象"""
        table_config = config.get("table_config", {})
        return cls(
            max_inline_rows=table_config.get("max_inline_rows", 3),
            headers=table_config.get("headers", []),
            column_widths=table_config.get("column_widths", [])
        )
