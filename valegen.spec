# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec para ValeGen
# Gera um único .exe sem console com planilha e template embutidos

import os
block_cipher = None

# Arquivos de dados a embutir no executável
datas = [
    ('MODELO DE DANO AO PATRIMONIO VIVO.docx', '.'),
    ('REGIONAL PREÇOS VIVO.xlsx',              '.'),
]
# Adiciona imagem de splash se existir
if os.path.exists('matrix_face.png'):
    datas.append(('matrix_face.png', '.'))

a = Analysis(
    ['valegen.py'],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=[
        'openpyxl',
        'lxml',
        'lxml.etree',
        'docx',
        'docx.oxml',
        'PIL',
        'PIL.Image',
        'PIL.ImageTk',
        'PIL.ImageEnhance',
        'ctypes',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pygame', 'numpy', 'scipy', 'matplotlib'],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='ValeGen',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,          # SEM janela CMD
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
