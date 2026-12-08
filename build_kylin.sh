#!/bin/bash
# PDF 表格转 Excel —— 银河麒麟 V10 (amd64) 打包脚本
# 必须在麒麟 V10（或 glibc 不高于目标机的系统）上运行：bash build_kylin.sh [--mirror] [--skip-tests] [--pyqt5]
set -e
cd "$(dirname "$0")"
VER=$(sed -n 's/.*"\(.*\)".*/\1/p' pdf2excel/__init__.py)
MIRROR=""; SKIP=0; FORCE_PYQT5=0
for a in "$@"; do case $a in
  --mirror) MIRROR="-i https://pypi.tuna.tsinghua.edu.cn/simple";;
  --skip-tests) SKIP=1;; --pyqt5) FORCE_PYQT5=1;; esac; done
echo "==== PDF 表格转 Excel v$VER  银河麒麟打包 ===="

# 1. 环境检查
[ "$(uname -m)" = "x86_64" ] || { echo "当前架构 $(uname -m)，本脚本用于 amd64"; exit 1; }
GLIBC=$(ldd --version | head -1 | grep -oE '[0-9]+\.[0-9]+$')
echo "系统: $(cat /etc/kylin-release 2>/dev/null || grep PRETTY_NAME /etc/os-release | cut -d= -f2)  glibc $GLIBC"
python3 -c 'import sys; assert sys.version_info >= (3,8)' || { echo "需要 Python 3.8+"; exit 1; }

# 2. 系统依赖（Qt 的 xcb 运行库、中文字体、PyQt5 备选）
SYSPKG_APT="python3-venv python3-pip python3-dev binutils libxcb-cursor0 libxcb-xinerama0 libxcb-icccm4 libxcb-image0 libxcb-keysyms1 libxcb-randr0 libxcb-render-util0 libxcb-shape0 libxkbcommon-x11-0 libegl1 libgl1 fonts-wqy-microhei python3-pyqt5"
if command -v apt-get >/dev/null; then
  sudo apt-get update || true
  for p in $SYSPKG_APT; do sudo apt-get install -y "$p" >/dev/null 2>&1 || echo "  (跳过不可用的包 $p)"; done
elif command -v yum >/dev/null; then   # 麒麟服务器版
  sudo yum install -y python3-devel binutils xcb-util-cursor xcb-util-wm xcb-util-image xcb-util-keysyms xcb-util-renderutil libxkbcommon-x11 mesa-libEGL wqy-microhei-fonts python3-qt5 || true
fi

# 3. 虚拟环境（带系统包，便于 PySide6 装不上时使用系统 PyQt5）
[ -d .venv ] || python3 -m venv --system-site-packages .venv
. .venv/bin/activate
pip install --upgrade pip $MIRROR
pip install "pdfplumber>=0.11,<0.12" "openpyxl>=3.1,<3.2" "pyinstaller>=6.3,<6.12" $MIRROR
QT=""
if [ $FORCE_PYQT5 = 0 ] && pip install "PySide6>=6.5,<6.8" $MIRROR && python -c "import PySide6.QtWidgets"; then QT=PySide6
elif python -c "import PyQt5.QtWidgets" 2>/dev/null; then QT=PyQt5
else pip install "PyQt5>=5.15" $MIRROR && QT=PyQt5; fi
echo "Qt 绑定: $QT"

# 4. 自测
if [ $SKIP = 0 ]; then python tests/selftest.py || { echo "自测未通过，停止打包（--skip-tests 可跳过）"; exit 1; }; fi

# 5. PyInstaller
rm -rf build dist
EXCL=""; [ "$QT" = PyQt5 ] && EXCL="--exclude-module PySide6" || EXCL="--exclude-module PyQt5"
COMMON="--noconfirm --clean --collect-data pdfminer --collect-all pypdfium2 --hidden-import pdf2excel.templates $EXCL"
pyinstaller $COMMON --windowed --onedir --name pdf2excel --add-data "assets:assets" app.py
pyinstaller $COMMON --console --onefile --name pdf2excel-cli cli.py
cp dist/pdf2excel-cli dist/pdf2excel/
cp README.md dist/pdf2excel/使用说明.md

# 6. 生成 .deb 安装包（/opt/pdf2excel + 开始菜单图标 + 命令 pdf2excel / pdf2excel-cli）
PKG=build/deb; rm -rf $PKG
mkdir -p $PKG/DEBIAN $PKG/opt $PKG/usr/share/applications $PKG/usr/share/icons/hicolor/256x256/apps $PKG/usr/bin
cp -r dist/pdf2excel $PKG/opt/pdf2excel
cp assets/icon.png $PKG/usr/share/icons/hicolor/256x256/apps/pdf2excel.png
ln -s /opt/pdf2excel/pdf2excel $PKG/usr/bin/pdf2excel
ln -s /opt/pdf2excel/pdf2excel-cli $PKG/usr/bin/pdf2excel-cli
cat > $PKG/usr/share/applications/pdf2excel.desktop <<EOF
[Desktop Entry]
Type=Application
Name=PDF Table to Excel
Name[zh_CN]=PDF 表格转 Excel
Comment[zh_CN]=智能识别 PDF 表格并转换为 Excel
Exec=/opt/pdf2excel/pdf2excel %F
Icon=pdf2excel
Terminal=false
Categories=Office;
MimeType=application/pdf;
EOF
SIZE=$(du -sk $PKG | cut -f1)
cat > $PKG/DEBIAN/control <<EOF
Package: pdf2excel
Version: $VER
Section: office
Priority: optional
Architecture: amd64
Installed-Size: $SIZE
Depends: libc6 (>= $GLIBC)
Recommends: fonts-wqy-microhei, libxcb-cursor0, libxkbcommon-x11-0
Maintainer: pdf2excel
Description: PDF 表格转 Excel
 智能识别矢量 PDF 中的表格（复杂表头、跨页、竖排文字），一比一转换为 Excel，带完整性校验与转换模板。
EOF
cat > $PKG/DEBIAN/postinst <<'EOF'
#!/bin/sh
command -v update-desktop-database >/dev/null && update-desktop-database -q || true
command -v gtk-update-icon-cache >/dev/null && gtk-update-icon-cache -q /usr/share/icons/hicolor || true
exit 0
EOF
chmod 755 $PKG/DEBIAN/postinst
dpkg-deb --root-owner-group --build $PKG dist/pdf2excel_${VER}_amd64.deb 2>/dev/null || fakeroot dpkg-deb --build $PKG dist/pdf2excel_${VER}_amd64.deb
tar -czf dist/pdf2excel-$VER-kylin-amd64-portable.tar.gz -C dist pdf2excel
echo "完成："
echo "  安装包: dist/pdf2excel_${VER}_amd64.deb   （sudo dpkg -i 安装，或双击用麒麟软件商店安装）"
echo "  绿色版: dist/pdf2excel-$VER-kylin-amd64-portable.tar.gz"
echo "  打包时 glibc=$GLIBC，只能在 glibc ≥ $GLIBC 的系统上运行"
