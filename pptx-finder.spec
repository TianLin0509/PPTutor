# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

datas = [
    ('assets/logo.png', 'assets'),
    ('assets/app.ico', 'assets'),
    ('assets/ui-chevron-dark.svg', 'assets'),
    ('assets/ui-chevron-light.svg', 'assets'),
    ('assets/ui-chevron-up-dark.svg', 'assets'),
    ('assets/ui-chevron-up-light.svg', 'assets'),
    ('assets/ui-check.svg', 'assets'),
    ('assets/formula-katex.html', 'assets'),
    ('tools/formula_sidecar/licenses/KaTeX-MIT.txt', 'assets'),
    # 图片转可编辑文字的空白母版：注入背景图与文本框的底板（28 KB）
    ('assets/blank_16x9.pptx', 'assets'),
    # 团队素材内置精选（约 0.92 MiB）：逐文件精确列出，不用目录通配；完整团队库走内源组件，不进安装包
    ('assets/materials-core/team-materials-core.pptx', 'assets/materials-core'),
    ('assets/materials-core/index.json', 'assets/materials-core'),
    ('assets/materials-core/thumbs.zip', 'assets/materials-core'),
]
binaries = []
hiddenimports = ["pptx_finder.preview_selftest", "pptx_finder.imgtext_cli", "pptx_finder.imgtext", "pptx_finder.imgtext_ocr",
                 "pptx_finder.hub_cli", "pptx_finder.imgtext_assist",
                 "pptx_finder.imgtext_assist_render", "pptx_finder.hub_library.report"]
# OpenCC 繁简转换：必须打包它的 .ocd2/.json 词典 + opencc_clib .pyd，
# 否则 frozen 下 OpenCC("t2s") 找不到词典 → 繁简归一化静默失效（搜「软件」漏掉「軟件」）。
tmp_ret = collect_all('opencc')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
# pypdf（v1.0.0 PDF 内容搜索）：parse_pdf 内惰性 import pypdf，且 pypdf 用 importlib.metadata
# 读自身版本——必须带上 dist-info 元数据 + 全子模块，否则 frozen 下搜 PDF 静默失效/报错。
tmp_ret = collect_all('pypdf')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
# regex 为用户正则提供 Unicode 语义与超时；显式收集其 C 扩展，避免 frozen
# 环境退回成“源码测试能用、打包后 regex 模块缺失”。
tmp_ret = collect_all('regex')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('latex2mathml')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
a = Analysis(
    ['src\\pptx_finder\\__main__.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pptx', 'tkinter', 'matplotlib', 'pandas', 'IPython', 'pytest',
              'datasketch', 'numpy', 'scipy',
              'jieba.analyse', 'jieba.posseg', 'jieba.lac_small',
              'PySide6.QtQuick', 'PySide6.QtQml', 'PySide6.QtQuickWidgets', 'PySide6.QtQuick3D',
              'PySide6.QtWebEngineCore', 'PySide6.QtWebEngineWidgets', 'PySide6.QtWebChannel',
              'PySide6.QtMultimedia', 'PySide6.QtMultimediaWidgets',
              'PySide6.QtPdf', 'PySide6.QtPdfWidgets', 'PySide6.QtCharts', 'PySide6.QtDataVisualization',
              'PySide6.QtDesigner', 'PySide6.QtOpenGL', 'PySide6.QtOpenGLWidgets'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

# —— 体积优化：剔除搜索 app 用不到的 Qt 模块 DLL + 软件 OpenGL 兜底（QWidget 纯光栅渲染）。
# 只保留 Qt6Core/Gui/Widgets/Network(单实例)/Svg 等必需项；版本归组已改为内置轻量
# MinHash，datasketch/numpy/scipy 不再进入打包产物。
_DROP = (
    'opengl32sw', 'd3dcompiler',
    # report_insights only calls basic jieba.cut. Keyword-extraction corpora,
    # POS models and Paddle/LAC weights are unreachable and cost ~23 MiB.
    'jieba/lac_small/', 'jieba/analyse/', 'jieba/posseg/',
    # Qt's OpenSSL backend can discover these x64-named DLLs dynamically, so a
    # static PE import graph cannot prove them unused.  Removing them is safe
    # only while product QtNetwork use stays limited to local IPC
    # via QLocalSocket and QLocalServer.  Python HTTPS keeps the non-suffixed pair;
    # tests/test_package_spec.py locks this boundary.  Saves about 5.8 MiB.
    'libcrypto-3-x64.dll', 'libssl-3-x64.dll',
    'opencc/clib/lib', 'opencc/clib/include', 'opencc/clib/bin',
    'qt6quick', 'qt6qml', 'qml', 'qt6pdf', 'qt6webengine', 'qt6webchannel', 'qt6websockets',
    'qt63d', 'qt6quick3d', 'qt6multimedia', 'qt6charts', 'qt6datavisualization', 'qt6designer',
    'qt6opengl', 'qt6virtualkeyboard', 'qt6sensors', 'qt6bluetooth', 'qt6nfc', 'qt6positioning',
    'qt6serialport', 'qt6serialbus', 'qt6sql', 'qt6test', 'qt6help', 'qt6spatialaudio',
    'qt6texttospeech', 'qt6remoteobjects', 'qt6scxml', 'qt6statemachine', 'qt6labs',
    'pyside6/plugins/platforms/qdirect2d', 'pyside6/plugins/platforms/qoffscreen',
    'pyside6/plugins/platforms/qminimal',
    # —— MAX_PATH 减负（v1.5.2）。用户反馈解压失败：包内最深条目原本 112 字符，
    # 加上「解压目录 + 压缩包同名文件夹 + PPT-Doctor/」的层层嵌套，很容易越过
    # Windows 的 260 字符上限，而且失败往往只发生在最深的那几个文件上。下面两项
    # 恰好是最长的 6 条 + 第 7 条，删掉后最深条目 112 → 79。
    # isoschematron：lxml 的 Schematron 校验资源（9 个文件 176 KB）。本项目只经
    # python-pptx 用 lxml.etree 读写 OOXML，全库 grep 无任何引用。
    'lxml/isoschematron/',
    # qtvirtualkeyboardplugin：它 import 的 Qt6VirtualKeyboard.dll 早就在上面被
    # 剔除了（'qt6virtualkeyboard'），插件在任何已发布的包里都从未加载成功过——
    # 读 PE 导入表确认过。Windows 中文输入法走 qwindows 平台插件，与它无关。
    'plugins/platforminputcontexts/',
    'pyside6/plugins/imageformats/qwebp', 'pyside6/plugins/imageformats/qtiff',
    'pyside6/plugins/imageformats/qicns', 'pyside6/plugins/imageformats/qpdf',
    'pyside6/plugins/imageformats/qtga', 'pyside6/plugins/imageformats/qwbmp',
)

_KEEP_TRANSLATIONS = (
    'qtbase_zh_cn.qm',
    'qtbase_zh_tw.qm',
    'qt_zh_cn.qm',
    'qt_zh_tw.qm',
)


def _keep(entry):
    n = entry[0].replace('\\', '/').lower()
    if 'pyside6/translations/' in n:
        return n.rsplit('/', 1)[-1] in _KEEP_TRANSLATIONS
    return not any(d in n for d in _DROP)


a.binaries = [b for b in a.binaries if _keep(b)]
a.datas = [d for d in a.datas if _keep(d)]

# 产物名不带空格（v1.5.2）。用户反馈解压后跑不起来，根因是带空格的路径在所有
# "自己拼命令行"的地方都会裂：批处理、快捷方式目标、解压/安装工具的调用串，以及
# 同一批修掉的 `explorer /select,` 定位。展示名仍是「PPT Doctor」——那个写在
# assets/windows_version_info.txt 的 FileDescription 里，任务管理器和属性页照常显示。
# 与 src/pptx_finder/config.py 的 DIST_DIR_NAME / EXE_NAME 保持一致（tests/test_package_spec.py 锁死）。
exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='PPT-Doctor',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['assets\\app.ico'],
    version='assets\\windows_version_info.txt',
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='PPT-Doctor',
)

# Passive marker prevents Hub launching an old GUI with an unknown --hub flag.
# Bind to the exact binary so a stale/copied marker cannot bless an older exe.
import hashlib
import json
from pathlib import Path
from importlib.metadata import version
hub_exe = Path(coll.name) / 'PPT-Doctor.exe'
with hub_exe.open('rb') as hub_file:
    hub_hash = hashlib.file_digest(hub_file, 'sha256').hexdigest()
(hub_exe.parent / 'hub-api.json').write_text(json.dumps({
    'apiVersion': 1, 'doctorVersion': version('pptx-finder'),
    'executable': hub_exe.name, 'exeSha256': hub_hash,
    'capabilities': ['status', 'search', 'read', 'catalog', 'report', 'index',
                     'imgtext', 'imgtext-seed', 'imgtext-build', 'serve'],
}, ensure_ascii=False, indent=2), encoding='utf-8')
