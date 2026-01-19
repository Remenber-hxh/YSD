## 1. 功能需求
为维保类验收单模板的"Services"（具体服务内容）字段创建一个更大的多行文本框，以便用户能够输入更多内容，提高用户体验。

## 2. 实现方案

### 2.1 修改app.py文件

1. **导入scrolledtext模块**：
   - 在文件开头添加`from tkinter import scrolledtext`导入，用于创建带滚动条的多行文本框

2. **修改update_input_fields方法**：
   - 在创建输入控件时，检查字段键是否为"Services"
   - 如果是，创建ScrolledText控件，设置合适的宽度和高度
   - 调整网格布局，确保多行文本框有足够的空间显示
   - 为多行文本框插入示例值

3. **修改generate_document方法**：
   - 处理不同类型的输入控件，区分Entry和ScrolledText
   - 对于ScrolledText控件，使用`get("1.0", tk.END).strip()`获取文本

4. **修改reset_form方法**：
   - 处理不同类型的输入控件，区分Entry和ScrolledText
   - 对于ScrolledText控件，使用`delete("1.0", tk.END)`清空文本

### 2.2 具体修改点

**app.py修改点**：

1. **添加导入**：
   ```python
   from tkinter import scrolledtext
   ```

2. **修改update_input_fields方法**：
   ```python
   # 创建输入字段
   fields = self.current_template['fields']
   for i, (field_key, field_label) in enumerate(fields.items()):
       ttk.Label(self.step2_frame, text=f"{field_label}：").grid(
           row=i, column=0, sticky=tk.W, pady=5, padx=(0, 10))

       if field_key == "Services":
           # 创建多行文本框
           entry = scrolledtext.ScrolledText(self.step2_frame, width=40, height=6, wrap=tk.WORD)
           entry.grid(row=i, column=1, sticky=tk.W, pady=5)
       else:
           entry = ttk.Entry(self.step2_frame, width=40)
           entry.grid(row=i, column=1, sticky=tk.W, pady=5)

       self.field_widgets[field_key] = entry

       # 插入示例值
       # ... 其他字段示例值 ...
       elif field_key == "Services":
           # 多行文本框插入示例值
           entry.insert("1.0", "分别XX月份，做了XX具体维保内容，根据维保报告进行梳理服务")
   ```

3. **修改generate_document方法**：
   ```python
   # 收集基本信息
   basic_info = {}
   missing_fields = []

   for field_key, widget in self.field_widgets.items():
       # 区分不同类型的输入控件
       if isinstance(widget, (tk.Text, scrolledtext.ScrolledText)):
           value = widget.get("1.0", tk.END).strip()
       else:
           value = widget.get().strip()
       if not value:
           missing_fields.append(self.current_template['fields'][field_key])
       basic_info[field_key] = value
   ```

4. **修改reset_form方法**：
   ```python
   def reset_form(self):
       """重置表单"""
       # 清空输入字段
       for widget in self.field_widgets.values():
           if isinstance(widget, (tk.Text, scrolledtext.ScrolledText)):
               widget.delete("1.0", tk.END)
           else:
               widget.delete(0, tk.END)

       self.status_var.set("表单已重置")
   ```

## 3. 预期效果

1. 选择"维保类验收单模板"后，"具体服务内容"字段将显示为一个带滚动条的多行文本框
2. 文本框高度约为6行，宽度与其他字段一致
3. 示例值将自动填充到多行文本框中
4. 用户可以在文本框中输入多行内容，方便详细描述维保服务
5. 滚动条将在内容超出文本框高度时自动显示
6. 表单重置功能可以正常清空多行文本框内容
7. 生成文档时能够正确获取多行文本框中的内容

## 4. 技术要点

- 使用tkinter.scrolledtext.ScrolledText创建带滚动条的多行文本框
- 区分不同类型的输入控件，使用不同的方法获取和清空文本
- 调整网格布局，确保多行文本框有足够的显示空间
- 确保示例值正确插入到多行文本框中

## 5. 注意事项

- 确保scrolledtext模块正确导入
- 确保所有相关方法都能处理不同类型的输入控件
- 确保多行文本框的尺寸设置合理，既不太小也不太大
- 确保文本框的wrap参数设置为WORD，以获得更好的换行效果