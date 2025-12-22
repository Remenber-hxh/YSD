from docx import Document

# 打开模板文件
doc = Document('f:/BJD/templates/对乙货物类验收单模版.docx')

# 查看前20个段落
print("模板文件内容（前20个段落）：")
for i, para in enumerate(doc.paragraphs[:20]):
    text = para.text
    # 查找可能的占位符
    if "{{" in text or "}}" in text:
        print(f"段落{i}（含占位符）: {text}")
    else:
        print(f"段落{i}: {text}")

print("\n模板文件内容（前10个表格）：")
# 查看表格
for i, table in enumerate(doc.tables[:10]):
    print(f"表格{i}: 行数={len(table.rows)}, 列数={len(table.columns)}")
    # 查看表格内容
    for j, row in enumerate(table.rows):
        cells = [cell.text for cell in row.cells]
        print(f"  行{j}: {cells}")
