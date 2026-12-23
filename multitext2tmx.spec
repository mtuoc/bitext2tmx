# -*- mode: python ; coding: utf-8 -*-
import sys
from PyInstaller.utils.hooks import (
    collect_data_files,
    collect_submodules,
    collect_all,
    copy_metadata,
)

block_cipher = None

# 1. Fitxers de dades propis + perfils de langdetect
datas = [
    ('segment.srx', '.'),
    # ('lid.176.bin', '.'),  # Descomenta si vols incloure el model FastText dins del paquet
]
datas += collect_data_files('langdetect')

# 2. Importacions ocultes bàsiques
hiddenimports = [
    'regex',
    'langdetect',
    'fasttext',
    'fasttext_pybind',
    'openpyxl',
    'odf',
    'odf.opendocument',
    'odf.table',
    'odf.text',
    'odf.teletype',
    'csv',
    'xml.etree.ElementTree',
    'xml.dom.minidom',
    'xml.sax.saxutils',
    'zipfile',
    'torch._C',
    'torch.nn',
    'torch.nn.functional',
]
hiddenimports += collect_submodules('langdetect')
hiddenimports += collect_submodules('openpyxl')
hiddenimports += collect_submodules('odf')

binaries = []

# 3. Incloure paquets de ML, detecció i exportació complets (codi, binaris i submòduls)
ml_packages = (
    'sentence_transformers',
    'transformers',
    'torch',
    'huggingface_hub',
    'tokenizers',
    'safetensors',
    'kernels',
    'scipy',
    'sklearn',
    'tqdm',
    'yaml',
    'jinja2',
    'fsspec',
    'filelock',
    'certifi',
    'fasttext',
    'openpyxl',
    'odf',
)

for pkg in ml_packages:
    try:
        pkg_datas, pkg_bins, pkg_hidden = collect_all(pkg)
        datas += pkg_datas
        binaries += pkg_bins
        hiddenimports += pkg_hidden
    except Exception:
        pass

# 4. Copiar TOTES les metadades (*.dist-info) per evitar errors de "dependency data"
meta_packages = (
    'torch',
    'transformers',
    'sentence-transformers',
    'huggingface-hub',
    'tokenizers',
    'safetensors',
    'kernels',
    'tqdm',
    'regex',
    'packaging',
    'filelock',
    'requests',
    'urllib3',
    'idna',
    'certifi',
    'charset-normalizer',
    'numpy',
    'scipy',
    'scikit-learn',
    'PyYAML',
    'Jinja2',
    'fsspec',
    'sympy',
    'networkx',
    'fasttext',
    'fasttext-wheel',
    'openpyxl',
    'odfpy',
)

for pkg in meta_packages:
    try:
        datas += copy_metadata(pkg, recursive=True)
    except Exception:
        try:
            datas += copy_metadata(pkg)
        except Exception:
            pass

a = Analysis(
    ['multitext2tmx.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
    # Clau: manté els .py reals de torch/transformers/sentence_transformers/kernels dins de _internal
    module_collection_mode={
        'torch': 'py',
        'transformers': 'py',
        'sentence_transformers': 'py',
        'kernels': 'py',
    },
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='MultiText2TMX',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='MultiText2TMX',
)

if sys.platform == 'darwin':
    app = BUNDLE(
        coll,
        name='MultiText2TMX.app',
        icon=None,
        bundle_identifier='net.sf.multitext2tmx.python',
    )
