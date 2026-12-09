# -*- coding: utf-8 -*-
r"""office-ribbon-builder — 生成独立的 Office COM 加载项项目。

用法:
    python build_addin.py <config.json> <输出目录> [--force]

输入配置见 references/config-spec.md。生成器把用户配置转换为一套可直接
安装的插件源码（Ribbon XML + COM 类 + 内联动作 + 注册/安装脚本 + 图标）。

设计要点:
  * 无硬编码用户数据：CLSID/ProgID/安装目录均由 product 派生，互不冲突。
  * 确定性：同一配置重复生成得到相同 CLSID（uuid5），便于升级覆盖。
  * 隔离：不同 product 得到不同 CLSID/ProgID/APP_DIR。
"""
import argparse
import ast
import json
import os
import re
import shutil
import sys
import uuid

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(HERE)
TEMPLATE_DIR = os.path.join(SKILL_DIR, "assets", "template")

# 命名空间：保证同一 product 的 CLSID 稳定、不同 product 互不冲突
CLSID_NAMESPACE = uuid.UUID("6f9a3c2e-1b47-4d8a-9e6f-2c5d8a1b0f34")

APP_MAP = {
    "excel": {
        "app_progid": "Excel.Application",
        "typelib_guid": "{00020813-0000-0000-C000-000000000046}",
        "typelib_major": 1, "typelib_minor": 9,
        "addins_path": r"Software\Microsoft\Office\Excel\Addins",
        "sheet_expr": "app.ActiveSheet",
    },
    "word": {
        "app_progid": "Word.Application",
        "typelib_guid": "{00020905-0000-0000-C000-000000000046}",
        "typelib_major": 8, "typelib_minor": 7,
        "addins_path": r"Software\Microsoft\Office\Word\Addins",
        "sheet_expr": "None",
    },
    "powerpoint": {
        "app_progid": "PowerPoint.Application",
        "typelib_guid": "{000914E2-0000-0000-C000-000000000046}",
        "typelib_major": 2, "typelib_minor": 8,
        "addins_path": r"Software\Microsoft\Office\PowerPoint\Addins",
        "sheet_expr": "None",
    },
}

DEFAULT_ICON = "default"


class ConfigError(ValueError):
    """配置校验失败。"""


# ------------------------------------------------------------------ 校验
def _need_str(obj, key, where, allow_empty=False):
    v = obj.get(key)
    if not isinstance(v, str) or (not allow_empty and not v.strip()):
        raise ConfigError("%s.%s 必须是非空字符串" % (where, key))
    return v.strip()


def _safe_id(s, fallback):
    """把任意文本转成合法的 Ribbon id（字母/数字/下划线/点，字母开头）。"""
    t = re.sub(r"[^A-Za-z0-9_]", "", str(s))
    if not t or not (t[0].isalpha() or t[0] == "_"):
        t = fallback + t
    return t


def _safe_progid(s):
    t = re.sub(r"[^A-Za-z0-9_.]", "", str(s))
    t = t.strip(".")
    if not t or not re.match(r"^[A-Za-z]", t):
        raise ConfigError("product 无法生成合法 ProgID：%r" % s)
    return t


def _safe_dirname(s):
    t = re.sub(r"[^\w\u4e00-\u9fff-]", "", str(s))
    return t or "OfficeAddin"


def validate_config(cfg):
    """完整校验配置，返回规范化后的 dict。失败抛 ConfigError。"""
    if not isinstance(cfg, dict):
        raise ConfigError("配置根节点必须是 JSON 对象")

    product = _need_str(cfg, "product", "root")
    office_app = _need_str(cfg, "office_app", "root").lower()
    if office_app not in APP_MAP:
        raise ConfigError("office_app 必须是 excel/word/powerpoint 之一，收到：%s" % office_app)

    tab = cfg.get("tab")
    if not isinstance(tab, dict):
        raise ConfigError("tab 必须是对象")
    tab_label = _need_str(tab, "label", "tab")

    groups = cfg.get("groups")
    if not isinstance(groups, list) or not groups:
        raise ConfigError("groups 必须是非空数组")
    if len(groups) > 20:
        raise ConfigError("groups 最多 20 个")

    seen_btn = set()
    seen_group = set()
    norm_groups = []
    total_buttons = 0
    for gi, g in enumerate(groups):
        if not isinstance(g, dict):
            raise ConfigError("groups[%d] 必须是对象" % gi)
        glabel = _need_str(g, "label", "groups[%d]" % gi)
        gid = g.get("id") or _safe_id("Grp%s%d" % (product, gi), "Grp")
        gid = _safe_id(gid, "Grp%d" % gi)
        if gid in seen_group:
            raise ConfigError("group id 重复：%s" % gid)
        seen_group.add(gid)
        buttons = g.get("buttons")
        if not isinstance(buttons, list) or not buttons:
            raise ConfigError("groups[%d].buttons 必须是非空数组" % gi)
        if len(buttons) > 30:
            raise ConfigError("groups[%d].buttons 最多 30 个" % gi)
        nb = []
        for bi, b in enumerate(buttons):
            if not isinstance(b, dict):
                raise ConfigError("groups[%d].buttons[%d] 必须是对象" % (gi, bi))
            where = "groups[%d].buttons[%d]" % (gi, bi)
            label = _need_str(b, "label", where)
            bid = b.get("id") or _safe_id("Btn%s%d%d" % (product, gi, bi), "Btn")
            bid = _safe_id(bid, "Btn%d%d" % (gi, bi))
            if bid in seen_btn:
                raise ConfigError("button id 重复：%s（跨 group 也必须唯一）" % bid)
            seen_btn.add(bid)
            on_action = b.get("on_action") or ("On_" + bid)
            on_action = _safe_id(on_action, "OnAction")
            if on_action in (s["on_action"] for gg in norm_groups for s in gg["buttons"]):
                raise ConfigError("on_action 重复：%s" % on_action)

            tag = (b.get("tag") or bid).strip().lower()
            icon = (b.get("icon") or DEFAULT_ICON).strip()
            if not re.match(r"^[A-Za-z0-9_]+$", icon):
                raise ConfigError("%s.icon 只能含字母/数字/下划线：%r" % (where, icon))
            size = b.get("size", "large")
            if size not in ("large", "normal"):
                raise ConfigError("%s.size 必须是 large 或 normal" % where)
            screentip = b.get("screentip") or ""
            supertip = b.get("supertip") or ""

            action = b.get("action")
            if not isinstance(action, dict):
                raise ConfigError("%s.action 必须是对象" % where)
            mode = action.get("mode", "inline_code")
            if mode != "inline_code":
                raise ConfigError("%s.action.mode 目前只支持 inline_code" % where)
            code = action.get("inline_code")
            if not isinstance(code, str) or not code.strip():
                raise ConfigError("%s.action.inline_code 必须是非空 Python 代码" % where)
            try:
                ast.parse(code)
            except SyntaxError as e:
                raise ConfigError("%s.action.inline_code 语法错误：%s" % (where, e))
            # 禁止危险构造：内联代码在 Office 进程内运行，限制 import/exec 等
            forbidden = re.findall(r"\b(?:__import__|exec\s*\(|eval\s*\(|compile\s*\(|open\s*\()", code)
            if forbidden:
                raise ConfigError("%s.action.inline_code 含不允许的调用：%s" % (where, ", ".join(sorted(set(forbidden)))))

            nb.append({
                "id": bid, "label": label, "on_action": on_action, "tag": tag,
                "icon": icon, "size": size, "screentip": screentip,
                "supertip": supertip, "inline_code": code.strip("\n"),
            })
            total_buttons += 1
        norm_groups.append({"id": gid, "label": glabel, "buttons": nb})

    if total_buttons > 100:
        raise ConfigError("按钮总数最多 100 个")

    # 图标文件校验
    icon_dir = cfg.get("icon_dir")
    icon_files = {}
    if icon_dir:
        if not os.path.isdir(icon_dir):
            raise ConfigError("icon_dir 不是有效目录：%s" % icon_dir)
        for g in norm_groups:
            for b in g["buttons"]:
                if b["icon"] == DEFAULT_ICON:
                    continue
                p = os.path.join(icon_dir, b["icon"] + ".bmp")
                if not os.path.isfile(p):
                    raise ConfigError("找不到图标文件：%s" % p)
                icon_files[b["icon"]] = p

    version = str(cfg.get("version", "1.0.0")).strip()
    desc = cfg.get("description") or tab_label
    clsid_cfg = cfg.get("clsid")
    if clsid_cfg:
        if not re.match(r"^\{[0-9A-Fa-f-]{36}\}$", str(clsid_cfg)):
            raise ConfigError("clsid 格式应为 {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}")
        clsid = str(clsid_cfg).upper()
    else:
        clsid = "{" + str(uuid.uuid5(CLSID_NAMESPACE, product)).upper() + "}"
    progid = _safe_progid(cfg.get("progid") or (product + ".OfficeAddIn"))
    app_dir = _safe_dirname(cfg.get("install_dir_name") or product)
    class_name = _safe_id(re.sub(r"[^A-Za-z0-9]", "", product) + "AddIn", "OfficeAddIn")

    return {
        "product": product,
        "office_app": office_app,
        "tab": {"id": _safe_id(tab.get("id") or ("Tab" + product), "Tab"), "label": tab_label},
        "groups": norm_groups,
        "version": version,
        "description": desc,
        "clsid": clsid,
        "progid": progid,
        "app_dir": app_dir,
        "module": class_name,  # 文件名用类名，便于 register 引用
        "class_name": class_name,
        "icon_files": icon_files,
        "icon_dir": icon_dir,
        "total_buttons": total_buttons,
    }


# ------------------------------------------------------------------ 代码生成
def _esc_xml(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;").replace("'", "&apos;"))


def build_ribbon_xml(c):
    tab = c["tab"]
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="OnRibbonLoad">',
        '  <ribbon>', '    <tabs>',
        '      <tab id="%s" label="%s">' % (_esc_xml(tab["id"]), _esc_xml(tab["label"])),
    ]
    for g in c["groups"]:
        lines.append('        <group id="%s" label="%s">' % (_esc_xml(g["id"]), _esc_xml(g["label"])))
        for b in g["buttons"]:
            lines.append('          <button id="%s" label="%s" size="%s" tag="%s"'
                         % (_esc_xml(b["id"]), _esc_xml(b["label"]), b["size"], _esc_xml(b["tag"])))
            lines.append('                  getImage="GetImage" onAction="%s"' % _esc_xml(b["on_action"]))
            if b["screentip"]:
                lines.append('                  screentip="%s"' % _esc_xml(b["screentip"]))
            if b["supertip"]:
                lines.append('                  supertip="%s"' % _esc_xml(b["supertip"]))
            lines[-1] += "/>"
        lines.append('        </group>')
    lines += ['      </tab>', '    </tabs>', '  </ribbon>', '</customUI>']
    return "\n".join(lines)


def _indent_code(code, spaces=8):
    pad = " " * spaces
    return "\n".join(pad + ln if ln.strip() else "" for ln in code.split("\n"))


# 按应用注入到每个动作方法开头的便捷变量，使 inline_code 可直接引用。
# Excel: workbook；Word: selection / active_doc；PPT: presentation / slide。
APP_CONTEXT_EXTRA = {
    "excel": [
        "workbook = doc",
    ],
    "word": [
        "selection = getattr(app, 'Selection', None) if app is not None else None",
        "active_doc = doc",
    ],
    "powerpoint": [
        "presentation = doc",
        "slide = None",
        "try:",
        "    slide = app.ActiveWindow.View.Slide if app is not None else None",
        "except Exception:",
        "    pass",
    ],
}


def build_action_methods(c):
    """生成所有 on_action 方法，内联用户代码并注入应用专属便捷变量。"""
    extra_lines = APP_CONTEXT_EXTRA.get(c["office_app"], [])
    extra_block = ""
    if extra_lines:
        extra_block = (
            "        # 应用便捷变量（由生成器按 office_app 注入）\n"
            + "\n".join(("        " + ln) for ln in extra_lines)
            + "\n"
        )
    blocks = []
    for g in c["groups"]:
        for b in g["buttons"]:
            blocks.append(
                '    def %s(self, control, app, doc, sheet):\n'
                '        """按钮「%s」的动作（内联代码由配置生成）。"""\n'
                '        # 可用: app, doc, sheet(Excel 工作表/其余 None), control\n'
                '%s%s\n' % (
                    b["on_action"], b["label"], extra_block,
                    _indent_code(b["inline_code"], 8))
            )
    return "\n".join(blocks).rstrip() + "\n"


def build_image_map(c):
    pairs = []
    for g in c["groups"]:
        for b in g["buttons"]:
            pairs.append('        %r: %r,' % (b["tag"], b["icon"]))
            pairs.append('        %r: %r,' % (b["id"].lower(), b["icon"]))
    return "{\n" + "\n".join(pairs) + "\n    }"


def _render_template(name, mapping):
    path = os.path.join(TEMPLATE_DIR, name)
    with open(path, "r", encoding="utf-8") as f:
        text = f.read()
    for k, v in mapping.items():
        text = text.replace("@@%s@@" % k, str(v))
    left = re.findall(r"@@[A-Z_]+@@", text)
    if left:
        raise ConfigError("%s 存在未替换占位符：%s" % (name, ", ".join(sorted(set(left)))))
    return text


def build_install_ps1(c):
    return r'''# -*- coding: utf-8 -*-
<#
  @@DESC@@ — 加载项安装脚本（由 office-ribbon-builder 生成）
  用法: powershell -ExecutionPolicy Bypass -File install.ps1 [-Silent]
#>
param([switch]$Silent)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$AppName    = '@@DESC@@'
$Version    = '@@VERSION@@'
$ProgId     = '@@PROGID@@'
$InstallDir = Join-Path $env:LOCALAPPDATA '@@APP_DIR@@'
$Src        = $PSScriptRoot
$AppDir     = Join-Path $InstallDir 'app'
$PyExe      = Join-Path $InstallDir 'runtime\python.exe'

if (-not (Test-Path $PyExe)) { throw "找不到内置 Python: $PyExe" }
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
Copy-Item -Path (Join-Path $Src 'app\*') -Destination $AppDir -Recurse -Force
Copy-Item -Path (Join-Path $Src 'runtime\*') -Destination (Join-Path $InstallDir 'runtime') -Recurse -Force

# 把 runtime 目录加入用户 PATH（pythoncom 在 Office 进程内需要找到 python DLL）
$RuntimePath = Join-Path $InstallDir 'runtime'
$userPath = [Environment]::GetEnvironmentVariable('Path', 'User')
if ($userPath -notlike "*$RuntimePath*") {
    [Environment]::SetEnvironmentVariable('Path', ($userPath.TrimEnd(';') + ';' + $RuntimePath), 'User')
}

& $PyExe (Join-Path $AppDir 'register_addin.py')
if ($LASTEXITCODE -ne 0) { throw 'COM 注册失败，详见 %TEMP% 下的 *_register_error.log' }

if (-not $Silent) {
    Write-Host "已安装：$AppName v$Version"
    Write-Host "请关闭并重新打开 @@OFFICE_APP_CN@@，功能区即可看到「@@TAB_LABEL@@」选项卡。"
}
'''.replace("@@DESC@@", c["description"]).replace("@@VERSION@@", c["version"]) \
      .replace("@@PROGID@@", c["progid"]).replace("@@APP_DIR@@", c["app_dir"]) \
      .replace("@@OFFICE_APP_CN@@", {"excel": "Excel", "word": "Word", "powerpoint": "PowerPoint"}[c["office_app"]]) \
      .replace("@@TAB_LABEL@@", c["tab"]["label"])


def build_install_bat(c):
    return r'''@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
echo Installing @@DESC@@ ...
where powershell >nul 2>nul
if errorlevel 1 (
  echo PowerShell not found.
  pause
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1"
if errorlevel 1 (
  echo Install failed. See %%TEMP%%\*_register_error.log
  pause
  exit /b 1
)
echo Done. Reopen Office to load the ribbon.
pause
'''.replace("@@DESC@@", c["description"])


def build_launch_vbs():
    return 'CreateObject("WScript.Shell").Run "powershell -NoProfile -ExecutionPolicy Bypass -File ""install.ps1""", 0, True\n'


def build_readme(c):
    lines = [
        "# %s" % c["description"],
        "",
        "由 office-ribbon-builder 生成的独立 Office 加载项项目。",
        "",
        "- 产品标识：`%s`" % c["product"],
        "- Office 应用：`%s`" % c["office_app"],
        "- CLSID：`%s`" % c["clsid"],
        "- ProgID：`%s`" % c["progid"],
        "- 安装目录：`%%LOCALAPPDATA%%\\%s`" % c["app_dir"],
        "- 选项卡：`%s`（%d 个按钮）" % (c["tab"]["label"], c["total_buttons"]),
        "",
        "## 安装",
        "",
        "1. 关闭所有 Office 窗口。",
        "2. 双击 `install.bat`（或运行 `install.ps1`）。",
        "3. 重新打开 Office，功能区出现「%s」选项卡。" % c["tab"]["label"],
        "",
        "## 卸载",
        "",
        "运行 `uninstall.ps1`（管理员可清理 HKLM 残留）。",
        "",
        "## 目录说明",
        "",
        "- `app/%s.py`：COM 加载项主程序（含内联动作）" % c["module"],
        "- `app/register_addin.py`：COM 注册/反注册",
        "- `app/icons/`：按钮图标（BMP）",
        "- `config.snapshot.json`：生成时的配置快照（便于复现）",
        "",
        "## 与其他插件隔离",
        "",
        "本插件使用独立 CLSID/ProgID/安装目录，与其他 office-ribbon-builder",
        "生成的插件互不冲突，可同时安装。",
    ]
    return "\n".join(lines) + "\n"


# ------------------------------------------------------------------ 主流程
APP_CN = {"excel": "Excel", "word": "Word", "powerpoint": "PowerPoint"}


def generate(config_path, out_dir, force=False):
    with open(config_path, "r", encoding="utf-8-sig") as f:
        cfg = json.load(f)
    c = validate_config(cfg)
    app = APP_MAP[c["office_app"]]

    out = os.path.abspath(out_dir)
    app_out = os.path.join(out, "app")
    icons_out = os.path.join(app_out, "icons")
    if os.path.exists(out) and os.listdir(out) and not force:
        raise ConfigError("输出目录非空：%s（如需覆盖请加 --force）" % out)
    os.makedirs(icons_out, exist_ok=True)

    # 1) 主程序
    mapping = {
        "DESC": c["description"], "PRODUCT": c["product"], "OFFICE_APP": c["office_app"],
        "PROGID": c["progid"], "CLSID": c["clsid"], "APP_DIR": c["app_dir"],
        "APP_PROGID": repr(app["app_progid"]), "ADDINS_PATH": app["addins_path"],
        "TYPELIB_GUID": app["typelib_guid"], "TYPELIB_MAJOR": app["typelib_major"],
        "TYPELIB_MINOR": app["typelib_minor"], "RIBBON_XML": repr(build_ribbon_xml(c)),
        "IMAGE_MAP": build_image_map(c), "CLASS_NAME": c["class_name"],
        "PUBLIC_METHODS": ", ".join(
            ['"GetCustomUI"', '"OnRibbonLoad"', '"GetImage"']
            + ['"%s"' % b["on_action"] for g in c["groups"] for b in g["buttons"]]),
        "ACTION_METHODS": build_action_methods(c),
    }
    addin_src = _render_template("addin.py.template", mapping)
    ast.parse(addin_src)  # 生成即校验语法
    with open(os.path.join(app_out, c["module"] + ".py"), "w", encoding="utf-8") as f:
        f.write(addin_src)

    # 2) 注册脚本
    reg = _render_template("register_addin.py.template", {
        "DESC": c["description"], "PRODUCT": c["product"], "PROGID": c["progid"],
        "MODULE": c["module"], "CLASS_NAME": c["class_name"], "ADDINS_PATH": app["addins_path"],
    })
    ast.parse(reg)
    with open(os.path.join(app_out, "register_addin.py"), "w", encoding="utf-8") as f:
        f.write(reg)

    # 3) 图标
    used_icons = set()
    for g in c["groups"]:
        for b in g["buttons"]:
            used_icons.add(b["icon"])
    for name, src in c["icon_files"].items():
        shutil.copy2(src, os.path.join(icons_out, name + ".bmp"))
    # 默认图标：所有未显式提供文件的按钮放一个占位 BMP（1x1 透明）
    if DEFAULT_ICON in used_icons and not os.path.exists(os.path.join(icons_out, DEFAULT_ICON + ".bmp")):
        with open(os.path.join(icons_out, DEFAULT_ICON + ".bmp"), "wb") as f:
            f.write(_default_bmp())

    # 4) 安装/卸载脚本
    with open(os.path.join(out, "install.ps1"), "w", encoding="utf-8-sig") as f:
        f.write(build_install_ps1(c))
    with open(os.path.join(out, "install.bat"), "w", encoding="utf-8") as f:
        f.write(build_install_bat(c))
    with open(os.path.join(out, "launch.vbs"), "w", encoding="utf-8") as f:
        f.write(build_launch_vbs())
    uninstall = r'''param([switch]$Silent)
$ErrorActionPreference='Stop'
$InstallDir = Join-Path $env:LOCALAPPDATA '@@APP_DIR@@'
$PyExe = Join-Path $InstallDir 'runtime\python.exe'
if (Test-Path $PyExe) { & $PyExe (Join-Path $InstallDir 'app\register_addin.py') --unregister }
$userPath = [Environment]::GetEnvironmentVariable('Path','User')
if ($userPath) {
  $parts = $userPath -split ';' | Where-Object { $_ -and ($_ -notlike "*$InstallDir*") }
  [Environment]::SetEnvironmentVariable('Path', ($parts -join ';'), 'User')
}
Remove-Item -Recurse -Force $InstallDir -ErrorAction SilentlyContinue
if (-not $Silent) { Write-Host "Uninstalled." }
'''.replace("@@APP_DIR@@", c["app_dir"])
    with open(os.path.join(out, "uninstall.ps1"), "w", encoding="utf-8-sig") as f:
        f.write(uninstall)

    # 5) 配置快照 + 说明
    with open(os.path.join(out, "config.snapshot.json"), "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    with open(os.path.join(out, "README.md"), "w", encoding="utf-8") as f:
        f.write(build_readme(c))
    # runtime/ 与 tools/ 是空目录占位：实际安装时由使用者放入内置 Python 环境
    os.makedirs(os.path.join(out, "runtime"), exist_ok=True)
    os.makedirs(os.path.join(out, "tools"), exist_ok=True)

    return c, out


def _default_bmp():
    """最小 1x1 32bpp BMP，作为未指定图标时的占位。"""
    import struct
    # BITMAPFILEHEADER(14) + BITMAPINFOHEADER(40) + 1 pixel(4) = 58 bytes
    file_hdr = struct.pack("<2sIHHI", b"BM", 58, 0, 0, 54)
    info = struct.pack("<IiiHHIIiiII", 40, 1, 1, 1, 32, 0, 4, 0, 0, 0, 0)
    pixel = struct.pack("<I", 0x00000000)
    return file_hdr + info + pixel


def main():
    ap = argparse.ArgumentParser(description="生成独立 Office COM 加载项项目")
    ap.add_argument("config", help="配置 JSON 路径")
    ap.add_argument("out", help="输出目录")
    ap.add_argument("--force", action="store_true", help="覆盖非空输出目录")
    args = ap.parse_args()
    try:
        c, out = generate(args.config, args.out, args.force)
    except (ConfigError, OSError, json.JSONDecodeError) as e:
        print("生成失败：%s" % e, file=sys.stderr)
        sys.exit(2)
    print("已生成：%s" % out)
    print("  产品=%s  应用=%s  选项卡=%s" % (c["product"], c["office_app"], c["tab"]["label"]))
    print("  CLSID=%s" % c["clsid"])
    print("  ProgID=%s" % c["progid"])
    print("  按钮数=%d" % c["total_buttons"])


if __name__ == "__main__":
    main()
