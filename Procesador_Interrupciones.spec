# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['main_cargar_archivos.py'],
    pathex=[],
    binaries=[],
    datas=[('resources\\reloj.ico', 'resources'), ('copiar_tabla_filtrada.py', '.'), ('filtrar_dias.py', '.'), ('filtrar_total_mes.py', '.')],
    hiddenimports=['xlwings'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='Procesador_Interrupciones',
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
    icon=['resources\\reloj.ico'],
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='Procesador_Interrupciones',
)
