---
name: office-ribbon-builder
description: 生成独立的 Office COM 加载项项目：按用户配置创建自定义 Ribbon 选项卡/分组/按钮，每个按钮绑定一段内联 Python 代码作为点击动作，并产出可直接安装的源码与脚本。当用户要求"给 Excel/Word/PPT 添加自定义选项卡或按钮""做一个 Office 插件/加载项""把按钮功能封装成可复用插件"或需要批量生成互不冲突的 Office  Ribbon 插件时使用本 skill。
agent_created: true
---

# Office Ribbon Builder

## 用途

把"自定义 Office 选项卡/按钮"的能力封装为可复用生成器。调用方传入一份配置（Office 应用、选项卡名、分组、按钮及每按钮的内联 Python 动作），本 skill 产出一个**独立、可安装、与其他插件互不冲突**的 Office COM 加载项项目。

产物不是"在当前环境改一改"，而是一套全新的、以产品标识隔离的源码目录，可被不同用户分别安装到各自的 Office。

## 何时使用

- 用户要求在 Excel（或 Word/PowerPoint）里新增自定义选项卡、分组、按钮。
- 用户要求把一段按钮逻辑做成可分发/可安装的 Office 插件。
- 用户要求多个用户/多个插件各自独立、互不覆盖。
- 用户提到"自定义功能区""Ribbon""加载项""COM 插件""office 插件封装"。

## 核心工作流

按以下顺序执行，不要跳步：

1. **收集配置**：向用户确认产品标识（`product`）、Office 应用（`office_app`）、选项卡与按钮清单、每个按钮的点击动作代码。字段含义见 `references/config-spec.md`；可直接参考 `assets/example-config.json`（Excel）、`assets/example-word.json`、`assets/example-powerpoint.json`。
2. **写配置文件**：把用户意图整理成 JSON 配置，保存到工作区（如 `<工作目录>/config.json`）。动作代码必须写在 `groups[].buttons[].action.inline_code`，且为合法 Python。
3. **运行生成器**：
   ```bash
   python <skill目录>/scripts/build_addin.py <config.json> <输出目录> [--force]
   ```
   输出目录非空且未加 `--force` 会拒绝，避免误覆盖。
4. **核验产物**：确认输出目录含 `app/<Product>AddIn.py`、`app/register_addin.py`、`app/icons/`、`install.ps1`、`install.bat`、`uninstall.ps1`、`config.snapshot.json`、`README.md`。生成器已对生成的 Python 做 `ast.parse` 语法校验。
5. **汇报结果**：说明安装步骤（关闭 Office → 双击 `install.bat` → 重开 Office）、CLSID/ProgID、以及"与其他插件隔离"的结论。

## 输入参数（配置 JSON 顶层）

| 字段 | 类型 | 必填 | 默认 | 说明 |
|------|------|------|------|------|
| `product` | string | 是 | — | 产品标识，决定 CLSID/ProgID/安装目录；不同用户必须不同 |
| `office_app` | enum | 是 | — | `excel` / `word` / `powerpoint`（三者均完整支持，各自带对应的应用上下文与便捷变量） |
| `tab` | object | 是 | — | 含 `label`（选项卡显示名），可选 `id` |
| `groups` | array | 是 | — | 分组数组，每组含 `label` 与 `buttons` |
| `version` | string | 否 | `1.0.0` | 版本号 |
| `description` | string | 否 | 同 `tab.label` | 插件描述/弹窗标题 |
| `progid` | string | 否 | `<product>.OfficeAddIn` | 自定义 ProgID |
| `clsid` | string | 否 | 由 `product` 确定性派生 | 格式 `{8-4-4-4-12}` |
| `install_dir_name` | string | 否 | `<product>` | `%LOCALAPPDATA%` 下的安装子目录名 |
| `icon_dir` | string | 否 | — | 含 `<icon>.bmp` 的目录；按钮 `icon` 非 `default` 时必须提供 |

按钮对象字段（groups[].buttons[]）：`id`、`label`、`tag`、`icon`、`size`（`large`/`normal`）、`screentip`、`supertip`、`action`。

`action` 固定为：
```json
{ "mode": "inline_code", "inline_code": "合法的 Python 代码字符串" }
```

完整字段与示例见 `references/config-spec.md`。

## 内联动作代码的约定

动作代码在 Office 进程内执行，生成器把它包进每个按钮的 `on_action` 方法。可直接使用的变量/函数：

**通用变量**
- `app`：当前 Office 应用 COM 对象（取加载项启动时注入的实例，非重新查找）。
- `doc`：Excel=`ActiveWorkbook`，Word=`ActiveDocument`，PPT=`ActivePresentation`。
- `sheet`：Excel=`ActiveSheet`，Word/PPT=`None`。
- `control`：Ribbon 按钮对象；`info/error/confirm`：消息框；`log(msg)`：写日志到 `%APPDATA%/<install_dir_name>/addin.log`。
- `OfficeQuiet(app)`：上下文管理器，批量操作时关屏刷/事件/告警，三应用自动适配；`ExcelQuiet` 为兼容别名。
- 标准库可正常 `import`（如 `datetime`）；`win32com` 相关按需使用。

**按 `office_app` 自动注入的便捷变量**（可能为 `None`，使用前判空）
| 应用 | 便捷变量 | 说明 |
|------|----------|------|
| `excel` | `workbook` | 同 `doc`，当前工作簿 |
| `word` | `selection` | `app.Selection`，当前选区（可 `TypeText` 等） |
| `word` | `active_doc` | 同 `doc`，当前文档 |
| `powerpoint` | `presentation` | 同 `doc`，当前演示文稿 |
| `powerpoint` | `slide` | `app.ActiveWindow.View.Slide`，当前幻灯片 |

安全限制：内联代码**禁止** `__import__`、`exec(`、`eval(`、`compile(`、`open(`（生成器会校验拒绝）。这样避免插件在 Office 进程内做不受控的文件/代码操作。

动作代码必须处理"未打开文档/无当前对象"的情况，例如：
```python
# Excel
if sheet is None:
    info('提示', '请先打开工作表')
else:
    sheet.Range('A1').Value = 'Hello'

# Word：selection / active_doc 可能为 None
if selection is None:
    info('提示', '请先打开文档')
else:
    selection.TypeText('Hello')

# PPT：presentation / slide 可能为 None
if presentation is None:
    info('提示', '请先打开演示文稿')
else:
    info('页数', '共 %d 页' % presentation.Slides.Count)
```

## 默认行为

- 未给 `id`：按 `tab`/`group`/`button` 的序号自动生成合法 id（`Tab<Product>`、`Grp<Product><n>`、`Btn<Product><i><j>`）。
- 未给 `tag`：用按钮 id；未给 `icon`：用内置 `default`（1x1 BMP，可正常显示但无图案，建议用户自备）。
- 未给 `clsid`：用固定命名空间 + `product` 生成 UUID5，**同一 product 重复生成 CLSID 稳定**（便于升级覆盖），不同 product 必然不同。
- `size` 默认 `large`；`version` 默认 `1.0.0`；`description` 默认同选项卡名。

## 校验规则

生成器在产出前会拒绝以下情况（抛 `ConfigError`，退出码 2）：

- 根节点非对象；缺 `product` / `office_app` / `tab` / `groups`。
- `office_app` 非 `excel`/`word`/`powerpoint`。
- `groups` 为空或超过 20；每组按钮为空或超过 30；按钮总数超过 100。
- group id 或 button id 重复（button id 跨 group 也必须唯一）。
- `on_action` 重复。
- `action.mode` 非 `inline_code`，或 `inline_code` 为空、语法错误、含禁用调用。
- `icon` 名含非字母/数字/下划线；`icon_dir` 无效或缺少对应 BMP。
- `clsid` 格式非法；`size` 非 `large`/`normal`。
- 输出目录非空且未加 `--force`。

## 异常处理

- **配置错误**：生成器打印"生成失败：<原因>"并以退出码 2 结束；修正配置后重试。
- **生成期语法错误**：生成的 Python 会再次 `ast.parse`，若因模板/转义问题失败则中止，不会产生半成品。
- **安装期 COM 注册失败**：查看 `%TEMP%/<product>_register_error.log`（注册脚本把完整堆栈写入该文件）。常见原因：未用 64 位 Python、缺少 pythoncom DLL、Office 未关闭。
- **安装器报错只显示首行**：直接读上述日志文件获取完整堆栈。
- **加载项不显示**：确认 `HKCU\Software\Microsoft\Office\<App>\Addins\<ProgID>\LoadBehavior = 3`（`<App>` 为 `Excel` / `Word` / `PowerPoint`），并重启 Office。

## 可复用边界（重要）

- 本 skill 生成的是**通用加载项骨架**：Ribbon 结构、COM 注册、安装/卸载、图标、动作分发、消息与日志。
- **不包含**任何具体业务系统（不在模板里硬编码云文档、网络服务、特定 API）。用户的业务逻辑由其在 `inline_code` 中自行编写。
- **不在生成时打包 exe**：产物是源码目录 + PowerShell 脚本。使用者需自备 Python 运行环境放入 `runtime/`（模板已建空目录占位）。如需自解压安装包，另行处理。
- **应用范围**：Excel / Word / PowerPoint 三者均按同一套骨架完整生成——Ribbon XML、COM 注册、typelib、Addins 注册表路径、静默上下文、应用专属便捷变量均已按应用参数化并产出。Office 版本要求：Excel/Word 2010+、PowerPoint 2010+（2007 版 PPT 无自定义 Ribbon）。业务逻辑仍在 `inline_code` 中编写，使用者需熟悉对应应用的对象模型。
- **隔离保证**：每个 `product` 得到独立 CLSID/ProgID/安装目录/Addins 键；不同用户、不同插件可共存。生成器不会读写其他 product 的配置或注册表项。

## 资源清单

- `scripts/build_addin.py`：核心生成器（校验 + 生成 + 隔离）。
- `assets/template/addin.py.template`：COM 加载项主程序模板。
- `assets/template/register_addin.py.template`：COM 注册/反注册模板。
- `assets/example-config.json` / `example-word.json` / `example-powerpoint.json`：Excel / Word / PPT 三套可直接运行的最小示例配置。
- `references/config-spec.md`：配置字段完整规范与更多示例。
- `references/integration-guide.md`：最小调用说明、安装/卸载、常见问题。

详细字段说明与集成步骤在 `references/` 中按需读取。
