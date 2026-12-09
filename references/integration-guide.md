# 集成与调用说明

## 最小调用（给使用者）

三步：写配置 → 运行生成器 → 安装。

```bash
# 1. 复制对应应用的示例并按需修改
cp <skill目录>/assets/example-config.json ./config.json          # Excel
cp <skill目录>/assets/example-word.json ./config.json            # Word
cp <skill目录>/assets/example-powerpoint.json ./config.json      # PPT

# 2. 生成（输出到 ./my_office_addin）
python <skill目录>/scripts/build_addin.py ./config.json ./my_office_addin

# 3. 安装：关闭 Office 后双击 my_office_addin/install.bat
```

输出目录非空时加 `--force` 覆盖：
```bash
python <skill目录>/scripts/build_addin.py ./config.json ./my_office_addin --force
```

## 给 AI 调用者的提示词模板

```
用 office-ribbon-builder 帮我做一个 Word 插件：
产品标识 MyTools，选项卡「我的工具」，一个分组「常用」，
两个按钮：「文档信息」（弹提示文档名与段落数）、「插入时间戳」（在光标处插入当前时间）。
生成到 ./my_addin 目录。
```
（Excel 用 `office_app: excel`、PPT 用 `powerpoint`；三个应用的最小示例分别在 `assets/example-config.json`、`example-word.json`、`example-powerpoint.json`。）

AI 应据此外理出 config.json，运行生成器，并说明安装步骤。

## 产物结构

```
my_addin/
├── app/
│   ├── <Product>AddIn.py         # COM 加载项主程序（含内联动作）
│   ├── register_addin.py         # COM 注册/反注册
│   └── icons/
│       └── <icon>.bmp            # 按钮图标
├── runtime/                      # 空目录：放入内置 Python + pywin32
├── tools/                        # 空目录：可选工具
├── install.ps1                   # 安装（PowerShell）
├── install.bat                   # 安装入口（双击）
├── launch.vbs                    # 静默启动安装
├── uninstall.ps1                 # 卸载
├── config.snapshot.json          # 生成时的配置快照
└── README.md                     # 面向使用者的说明
```

## 安装前准备：runtime 环境

生成的 `runtime/` 是空目录。安装脚本需要其中的 `python.exe` 与 pywin32。两种做法：

1. **复用现有 Python**：把 Python 3.10+（64 位，已装 pywin32）复制/链接到 `runtime/`，保证 `runtime/python.exe` 存在。
2. **用精简环境**：从已验证可用的插件运行环境复制整个 `runtime/` 目录。

注册脚本会自动在 `runtime/Lib/site-packages/pywin32_system32/` 下查找 `pythoncom*.dll`；找不到会报错并写日志。

## 安装 / 卸载

**安装**
1. 关闭所有 Excel/Word/PowerPoint 窗口（DLL 被占用会导致注册失败）。
2. 双击 `install.bat`；或 `powershell -ExecutionPolicy Bypass -File install.ps1`。
3. 重新打开 Office，功能区出现配置的选项卡。

**卸载**
```
powershell -ExecutionPolicy Bypass -File uninstall.ps1
```
卸载会反注册 COM、清理用户 PATH 中的安装路径、删除安装目录。

## 隔离性说明

每个 `product` 独立拥有：

- CLSID（UUID5 确定性派生，不同 product 必不同）
- ProgID（默认 `<product>.OfficeAddIn`）
- 安装目录（`%LOCALAPPDATA%\<install_dir_name>`）
- 注册表 Addins 键（`HKCU\Software\Microsoft\Office\<App>\Addins\<ProgID>`）

因此不同用户、不同插件可以同时安装、互不覆盖。同一 `product` 重复生成 CLSID 相同，便于升级覆盖安装。

## 常见问题

**Q：安装窗口只显示一行错误？**
A：读 `%TEMP%/<product>_register_error.log`，里面有完整堆栈。

**Q：Office 里看不到选项卡？**
A：确认注册表 `HKCU\Software\Microsoft\Office\<App>\Addins\<ProgID>` 下 `LoadBehavior=3`（`<App>` = `Excel` / `Word` / `PowerPoint`）；确认已重启对应应用；确认图标存在（GetImage 失败会让按钮不显示但选项卡仍在）。

**Q：按钮点击没反应？**
A：看 `%APPDATA%/<install_dir_name>/addin.log`。动作里的异常会被捕获并记录。

**Q：能否同时装两个生成的插件？**
A：可以，只要 `product` 不同。CLSID/ProgID/目录完全隔离。

**Q：Word/PowerPoint 可用吗？**
A：完整可用。三者共用同一套生成骨架，会按 `office_app` 产出对应的 typelib、Addins 路径、应用便捷变量（`selection` / `presentation` / `slide` 等）与静默上下文。要求 Office 2010+（PPT 2007 无自定义 Ribbon）。动作里的业务对象模型（如 `doc.Paragraphs`、`presentation.Slides`）由使用者按自身业务编写，可参考 `assets/example-word.json` / `example-powerpoint.json`。

**Q：动作里能访问网络/读文件吗？**
A：内联代码禁用了 `open(`、exec/eval 等，避免不受控操作；如确需文件/网络，请改为把逻辑放到外部 EXE，由动作代码调用（后续版本可扩展 `action.mode` 支持外部命令）。
