# office-ribbon-builder

一个可复用的 Office 自定义功能区（Ribbon）加载项生成器。通过一份 JSON 配置，即可为 **Excel / Word / PowerPoint** 生成一套独立、可安装、与其他插件互不冲突的 COM 加载项项目。

你只需描述"哪个应用、什么选项卡、哪些按钮、点击后做什么"，其余的 Ribbon XML、COM 注册、图标加载、安装/卸载脚本全部自动生成。

---

## 功能特性

- **三应用完整支持**：Excel、Word、PowerPoint 共用一套骨架，按 `office_app` 自动产出对应的 typelib、Addins 注册表路径、静默上下文与应用专属便捷变量。
- **零硬编码、多插件隔离**：CLSID 由 `product` 经 UUID5 确定性派生；ProgID、安装目录、Addins 键彼此独立。不同用户、不同插件可同时安装，互不覆盖；同一 `product` 重复生成得到相同 CLSID，便于升级。
- **内联动作代码**：每个按钮绑定一段合法的 Python 代码，在 Office 进程内执行；生成器自带语法校验与危险调用拦截（`__import__` / `exec` / `eval` / `compile` / `open`）。
- **开箱即用的产物**：Ribbon 配置、COM 主程序、注册/反注册脚本、图标、PowerShell 安装/卸载脚本、配置快照与说明文档一次生成。
- **健壮的上下文注入**：动作执行时优先使用加载项启动时注入的 application 实例，避免多开 Office 时 `GetActiveObject` 取错进程。
- **应用专属便捷变量**：Excel=`workbook`；Word=`selection` / `active_doc`；PPT=`presentation` / `slide`，写动作代码更直接。
- **通用静默上下文**：`OfficeQuiet(app)` 按应用自动关闭屏幕刷新/事件/告警，批量操作时更流畅。

---

## 支持的 Office 应用

| `office_app` | 应用 | 文档对象 `doc` | 便捷变量 |
|--------------|------|----------------|----------|
| `excel` | Excel 2010+ | `ActiveWorkbook` | `workbook`、`sheet` |
| `word` | Word 2010+ | `ActiveDocument` | `selection`、`active_doc` |
| `powerpoint` | PowerPoint 2010+ | `ActivePresentation` | `presentation`、`slide` |

> PowerPoint 2007 无自定义 Ribbon，需 2010 及以上版本。

---

## 快速开始

### 1. 准备配置

从示例复制一份（按目标应用选择）：

```bash
cp assets/example-config.json          ./config.json   # Excel
cp assets/example-word.json            ./config.json   # Word
cp assets/example-powerpoint.json      ./config.json   # PPT
```

一个最小配置长这样：

```json
{
  "product": "MyTools",
  "office_app": "excel",
  "description": "我的办公工具箱",
  "tab": { "label": "我的工具" },
  "groups": [
    {
      "label": "常用",
      "buttons": [
        {
          "id": "BtnHello",
          "label": "打招呼",
          "action": {
            "mode": "inline_code",
            "inline_code": "if sheet is None:\n    info('提示', '请先打开工作表')\nelse:\n    info('我的工具', '当前工作表：%s' % sheet.Name)"
          }
        }
      ]
    }
  ]
}
```

### 2. 运行生成器

```bash
python scripts/build_addin.py ./config.json ./my_addin
```

输出目录非空时加 `--force` 覆盖。

### 3. 安装

1. 关闭所有 Office 窗口（DLL 被占用会导致注册失败）。
2. 把内置 Python + pywin32 放到生成目录的 `runtime/`，确保 `runtime/python.exe` 存在。
3. 双击 `my_addin/install.bat`。
4. 重新打开 Office，功能区出现配置的选项卡。

---

## 产物结构

```
my_addin/
├── app/
│   ├── <Product>AddIn.py         # COM 加载项主程序（含内联动作）
│   ├── register_addin.py         # COM 注册/反注册
│   └── icons/                    # 按钮图标（BMP）
├── runtime/                      # 放入内置 Python + pywin32
├── tools/                        # 可选工具
├── install.ps1                   # 安装脚本
├── install.bat                   # 双击安装入口
├── launch.vbs                    # 静默启动安装
├── uninstall.ps1                 # 卸载脚本
├── config.snapshot.json          # 生成时的配置快照
└── README.md
```

---

## 动作代码可用上下文

- `app`：当前 Office 应用 COM 对象（加载项启动时注入的实例）。
- `doc`：Excel=`ActiveWorkbook`，Word=`ActiveDocument`，PPT=`ActivePresentation`。
- `sheet`：Excel=`ActiveSheet`，其余为 `None`。
- `control`：Ribbon 按钮对象。
- 便捷变量：按 `office_app` 自动注入（见上表，可能为 `None`，使用前判空）。
- 辅助函数：`info(title, text)`、`error(title, text)`、`confirm(title, text)`、`log(msg)`、`OfficeQuiet(app)`（`ExcelQuiet` 为兼容别名）。
- 标准库可正常 `import`（如 `datetime`）。

**安全限制**：内联代码禁止 `__import__`、`exec(`、`eval(`、`compile(`、`open(`，生成器会校验拒绝。

---

## 配置校验

生成器在产出前会拒绝以下情况：

- 缺 `product` / `office_app` / `tab` / `groups`，或 `office_app` 不在三应用之内。
- `groups` 为空或超过 20，每组按钮为空或超过 30，按钮总数超过 100。
- group / button / `on_action` id 重复。
- `action.mode` 非 `inline_code`，`inline_code` 为空、语法错误或含禁用调用。
- `icon` 名非法、`icon_dir` 无效或缺少对应 BMP。
- `clsid` 格式非法、`size` 非 `large`/`normal`。
- 输出目录非空且未加 `--force`。

---

## 常见问题

**Q：看不到选项卡？**
确认注册表 `HKCU\Software\Microsoft\Office\<App>\Addins\<ProgID>` 下 `LoadBehavior=3`，重启应用；确认图标存在。

**Q：安装窗口只显示一行错误？**
读 `%TEMP%/<product>_register_error.log`，里面有完整堆栈。

**Q：按钮点击没反应？**
看 `%APPDATA%/<install_dir_name>/addin.log`，动作异常会被捕获记录。

**Q：能同时装多个生成的插件吗？**
可以，只要 `product` 不同，CLSID / ProgID / 目录完全隔离。

---

## 作为 WorkBuddy Skill 使用

本项目本身是一个 WorkBuddy Skill。克隆到用户级 skills 目录即可启用：

```bash
git clone https://github.com/greathu2582/office-ribbon-builder.git \
  "C:/Users/<用户名>/.workbuddy/skills/office-ribbon-builder"
```

之后在 WorkBuddy 中说"用 office-ribbon-builder 帮我做一个 Word 插件"即可自动生成。

---

## 许可证

MIT
