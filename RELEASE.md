# 发布检查清单

## 免安装版（推荐分发方式，目标电脑无需 Python）
| 平台 | 文件 | 用法 |
|---|---|---|
| Windows 10/11 x64 | `PDF2Excel-版本-win64.zip`（约 80MB） | 解压 → 双击「PDF表格转Excel(无黑窗).vbs」 |
| 银河麒麟 V10 amd64 | `pdf2excel-版本-kylin-amd64.tar.gz`（约 95MB） | `tar -xzf` 解压 → `./install.sh` 建图标 → 开始菜单启动 |

内含：独立 Python 3.11 运行时 + PyQt5（Qt 5.15）+ 全部依赖 + 程序，拷贝整个文件夹即可在其他电脑运行，无需联网、无需管理员权限。
打不开时：Windows 用「诊断启动(打不开时用).bat」，麒麟用 `./pdf2excel.sh --diag`。

## 以下为 PyInstaller 打包方式（可选）


## 打包
| 平台 | 命令 | 产物 |
|---|---|---|
| Windows 10/11 x64 | 双击 `build_windows.bat`（网络慢：`build_windows.bat -Mirror`） | `dist\PDF2Excel-版本-win64-portable.zip`、（装了 Inno Setup 6 时）`dist\PDF2Excel-版本-setup.exe` |
| 银河麒麟 V10 amd64 | `bash build_kylin.sh --mirror` | `dist/pdf2excel_版本_amd64.deb`、`dist/pdf2excel-版本-kylin-amd64-portable.tar.gz` |

- 脚本会先跑 `tests/selftest.py`，自测不过不打包
- **麒麟包必须在麒麟上打**（PyInstaller 不能交叉编译）；glibc 越低兼容越广，建议在最老的 V10 版本上打
- 麒麟上 PySide6 装不上时自动改用系统 PyQt5，也可加 `--pyqt5` 强制
- 版本号在 `pdf2excel/__init__.py`

## 打包后人工验证（两个平台各做一遍）
- [ ] 双击启动，窗口标题显示版本号，中文无乱码
- [ ] 拖入单个 PDF、拖入文件夹，都能识别
- [ ] 中间页面预览正常显示，红框位置正确
- [ ] 编辑单元格、改表头行数、右键设置列类型、合并/拆分/删行删列
- [ ] 保存模板 → 关闭重开软件 → 选“自动匹配模板”能套用
- [ ] 导出当前、批量导出；打开 Excel 检查合并单元格、数字格式、校验报告
- [ ] 文件路径含中文、空格时正常
- [ ] 命令行：`pdf2excel-cli 文件夹 -o 输出 --auto-template`
- [ ] 扫描版 PDF：提示“未发现表格”，不报错
- [ ] （Windows）安装包安装、开始菜单启动、卸载
- [ ] （麒麟）`sudo dpkg -i` 安装、开始菜单出现图标、`sudo dpkg -r pdf2excel` 卸载

## 常见问题
- **麒麟启动报 `Could not load the Qt platform plugin "xcb"`**：`sudo apt install libxcb-cursor0 libxkbcommon-x11-0 libxcb-xinerama0`
- **麒麟上图标里的 🟢🟡 显示成方块**：安装 `fonts-noto-color-emoji`（不影响功能）
- **Windows 杀毒软件误报**：PyInstaller 程序常被误报，可用目录版（默认）并对 exe 做代码签名
- **Windows 首次启动慢**：目录版已比单文件版快；仍慢多为杀毒扫描
