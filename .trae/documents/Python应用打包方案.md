# Python应用打包方案

## 推荐打包工具

对于Tkinter桌面应用，推荐使用 **PyInstaller** 进行打包，它支持Windows、macOS和Linux平台，使用简单且功能强大。

## 打包步骤

### 1. 安装PyInstaller

```bash
pip install pyinstaller
```

### 2. 准备打包资源

确保以下资源文件存在于项目根目录：
- `app.py` - 主程序文件
- `config.json` - 配置文件
- `templates/` 目录 - 包含所有Word模板文件

### 3. 执行打包命令

#### 基本打包命令

```bash
pyinstaller --onefile --windowed --name="货物验收单生成系统" app.py
```

#### 带图标和资源的完整命令

```bash
pyinstaller --onefile --windowed --name="货物验收单生成系统" --add-data="config.json;." --add-data="templates;templates" app.py
```

#### 命令参数说明

- `--onefile` - 生成单个可执行文件
- `--windowed` - 隐藏控制台窗口（GUI应用必备）
- `--name="货物验收单生成系统"` - 设置生成的可执行文件名称
- `--add-data="config.json;."` - 将config.json复制到打包后的根目录
- `--add-data="templates;templates"` - 将templates目录复制到打包后的templates目录

### 4. 检查生成的文件

打包完成后，可执行文件将位于 `dist/` 目录下：
- Windows: `dist/货物验收单生成系统.exe`
- macOS: `dist/货物验收单生成系统.app`
- Linux: `dist/货物验收单生成系统`

### 5. 测试应用

运行生成的可执行文件，确保：
- 应用能够正常启动
- 模板文件能够被正确加载
- 文档生成功能正常
- 所有功能与源代码运行效果一致

## 依赖处理

### 确保所有依赖已安装

```bash
pip install docxtpl python-docx pillow openpyxl
```

### 查看已安装的依赖

```bash
pip list
```

## 注意事项

1. **相对路径问题**：确保代码中使用的所有路径都是相对路径，或使用 `os.path` 动态获取路径
2. **资源文件**：确保所有资源文件都被正确添加到打包命令中
3. **权限问题**：在macOS和Linux上可能需要赋予可执行权限
4. **防病毒误报**：某些防病毒软件可能会误报PyInstaller生成的文件，请添加信任
5. **更新维护**：当代码或资源文件更新时，需要重新执行打包命令

## 高级配置

### 创建spec文件自定义打包

1. 生成spec文件：
   ```bash
   pyinstaller --name="货物验收单生成系统" --add-data="config.json;." --add-data="templates;templates" app.py --specpath=spec
   ```

2. 编辑spec文件，自定义打包配置

3. 使用spec文件打包：
   ```bash
   pyinstaller spec/货物验收单生成系统.spec
   ```

## 常见问题及解决方案

1. **找不到模板文件**：确保templates目录被正确添加到打包命令中
2. **缺少依赖库**：确保所有依赖已正确安装，或使用`--hidden-import`参数手动添加
3. **应用启动缓慢**：单个可执行文件启动较慢，可考虑使用`--onedir`参数生成目录模式

## 跨平台注意事项

- **Windows**：生成.exe文件，无需额外依赖
- **macOS**：生成.app文件，需要签名才能正常运行
- **Linux**：生成可执行文件，需要特定版本的glibc支持

## 最终交付物

打包完成后，您将获得：
- 单个可执行文件（或目录）
- 可直接分发给用户使用，无需安装Python环境
- 所有依赖和资源已打包在一起

## 测试建议

1. 在干净的环境中测试（无Python环境）
2. 测试所有功能模块
3. 测试不同模板类型的文档生成
4. 测试图片添加和表格生成功能

通过以上步骤，您可以将Python应用成功打包为可执行文件，方便分发给用户使用。