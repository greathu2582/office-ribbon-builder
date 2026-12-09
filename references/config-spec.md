# 配置规范（config.json）

生成器读取一份 JSON 配置，产出一个独立 Office 加载项项目。本文给出每个字段的精确含义、约束与示例。

## 顶层结构

```json
{
  "product": "MyTools",
  "office_app": "excel",
  "version": "1.0.0",
  "description": "我的办公工具箱",
  "tab": { "label": "我的工具" },
  "groups": [ ... ],
  "progid": "MyTools.OfficeAddIn",
  "clsid": null,
  "install_dir_name": "MyTools",
  "icon_dir": "C:/path/to/icons"
}
```

| 字段 | 类型 | 必填 | 默认 | 约束 |
|------|------|------|------|------|
| `product` | 非空字符串 | 是 | — | 建议用英文/数字，决定 CLSID/ProgID/安装目录 |
| `office_app` | 枚举 | 是 | — | `excel` \| `word` \| `powerpoint` |
| `version` | 字符串 | 否 | `1.0.0` | 任意版本文本 |
| `description` | 字符串 | 否 | `tab.label` | 同时作为插件描述与消息框标题 |
| `tab.label` | 非空字符串 | 是 | — | 选项卡显示文字（可中文） |
| `tab.id` | 字符串 | 否 | `Tab<Product>` | Ribbon id，字母/数字/下划线，字母开头 |
| `groups` | 数组 | 是 | — | 1~20 个 |
| `progid` | 字符串 | 否 | `<product>.OfficeAddIn` | 合法 ProgID（字母开头，含字母数字点下划线） |
| `clsid` | 字符串 | 否 | product 派生 | `{8-4-4-4-12}` 十六进制；一般不用填 |
| `install_dir_name` | 字符串 | 否 | `<product>` | `%LOCALAPPDATA%` 下目录名 |
| `icon_dir` | 目录路径 | 否 | — | 存在 `<icon>.bmp`；按钮 icon 非 `default` 时必填 |

## group 对象

```json
{ "label": "常用", "id": "GrpCommon", "buttons": [ ... ] }
```

- `label`：非空字符串，分组显示名。
- `id`：可选，默认 `Grp<Product><组序号>`；组间唯一。
- `buttons`：非空数组，1~30 个。

## button 对象

```json
{
  "id": "BtnHello",
  "label": "打招呼",
  "tag": "hello",
  "icon": "default",
  "size": "large",
  "screentip": "弹出问候",
  "supertip": "详细说明",
  "action": {
    "mode": "inline_code",
    "inline_code": "info('Hi', '你好')"
  }
}
```

| 字段 | 类型 | 默认 | 说明 |
|------|------|------|------|
| `id` | string | `Btn<Product><组><按钮>` | Ribbon 按钮 id，跨所有组唯一 |
| `label` | 非空 string | — | 按钮显示文字 |
| `tag` | string | 同 `id` | 用于图标映射；小写 |
| `icon` | string | `default` | 图标名，仅字母数字下划线；对应 `<icon_dir>/<icon>.bmp` |
| `size` | `large`\|`normal` | `large` | 按钮尺寸 |
| `screentip` | string | 空 | 悬停短提示 |
| `supertip` | string | 空 | 悬停长提示 |
| `action.mode` | `inline_code` | — | 当前唯一支持的动作模式 |
| `action.inline_code` | 非空 string | — | 合法 Python 代码，点击时执行 |

## 内联代码可用的上下文

生成器把 `inline_code` 原样缩进后放进：

```python
def <on_action>(self, control, app, doc, sheet):
    # 你的代码
```

- `app`：当前 Office 应用 COM 对象（加载项启动时注入的实例，非 `GetActiveObject` 重新查找）。
- `doc`：Excel=ActiveWorkbook，Word=ActiveDocument，PPT=ActivePresentation。
- `sheet`：Excel=ActiveSheet，其余=None。
- `control`：Ribbon 按钮 COM 对象。
- helper：`info(title, text)`、`error(title, text)`、`confirm(title, text)`、`log(msg)`、`OfficeQuiet(app)`（`ExcelQuiet` 为兼容别名，三应用均可用）。

按 `office_app` 自动注入的便捷变量（可能为 None，使用前判空）：

| 应用 | 变量 | 等价表达 |
|------|------|----------|
| `excel` | `workbook` | `doc` |
| `word` | `selection` | `app.Selection` |
| `word` | `active_doc` | `doc` |
| `powerpoint` | `presentation` | `doc` |
| `powerpoint` | `slide` | `app.ActiveWindow.View.Slide` |

禁用调用：`__import__`、`exec(`、`eval(`、`compile(`、`open(`。标准库 `import xxx`（如 `import datetime`）允许。

## 典型示例

### 例 1：只弹提示

```json
"inline_code": "info('我的工具', '按钮被点击了')"
```

### 例 2：写单元格（Excel）

```json
"inline_code": "if sheet is None:\n    error('错误', '请先打开工作表')\nelse:\n    sheet.Range('A1').Value = 'Hello'"
```

### 例 3：批量处理（关屏刷）

```json
"inline_code": "if sheet is None:\n    info('提示', '无工作表')\nelse:\n    with ExcelQuiet(app):\n        for r in range(1, 101):\n            sheet.Cells(r, 1).Value = r"
```

### 例 4：带确认

```json
"inline_code": "if confirm('确认', '确定清空 A 列吗？'):\n    if sheet is not None:\n        sheet.Range('A:A').ClearContents()\n        info('完成', '已清空')"
```

### 例 5：Word 在光标处插入文字

```json
"inline_code": "if selection is None:\n    info('提示', '请先打开文档')\nelse:\n    selection.TypeText('Hello from Word')"
```

### 例 6：PPT 在末尾新建一页

```json
"inline_code": "if presentation is None:\n    info('提示', '请先打开演示文稿')\nelse:\n    n = presentation.Slides.Count\n    presentation.Slides.Add(n + 1, 12)\n    info('完成', '已添加第 %d 页' % (n + 1))"
```

## 图标准备

- 按钮图标为 24x24 或 32x32 的 **BMP**（Windows Ribbon `getImage` 要求）。
- 把 BMP 放到 `icon_dir`，文件名与按钮 `icon` 字段一致，如 `icon="save"` 对应 `<icon_dir>/save.bmp`。
- 不提供图标时用 `icon="default"`，生成器会放一个最小占位 BMP（可显示但无图案）。
- 图标名只允许字母/数字/下划线，不允许点号或路径分隔符（防止路径穿越）。
