# -*- mode: python ; coding: utf-8 -*-

import os
from PyInstaller.utils.hooks import collect_dynamic_libs, collect_submodules

block_cipher = None

project_root = os.path.abspath('.')
liteparse_binaries = collect_dynamic_libs('liteparse')
liteparse_hiddenimports = collect_submodules('liteparse')

a = Analysis(
    ['backend/__main__.py'],
    pathex=[project_root],
    binaries=liteparse_binaries,
    datas=[
        ('../data/template_configs', 'data/template_configs'),
        ('excel_automation', 'excel_automation'),
        ('backend', 'backend'),
    ],
    hiddenimports=[
        'win32com',
        'win32com.client',
        'win32api',
        'pythoncom',
        'pywintypes',
        'dotenv',
        'excel_automation.config.settings',
        'backend.rpc_server',
        'backend.errors',
        'backend.com_worker',
        'backend.command_registry',
        'backend.excel_session',
        'backend.quantity_service',
        'backend.size_service',
        'backend.box_service',
        'backend.pdf_service',
        'backend.pdf_batch_service',
        'backend.pdf_style_check',
        'backend.session',
        'backend.session.core',
        'backend.session.workbook',
        'backend.session.sizes',
        'backend.session.quantity',
        'backend.session.box',
        'backend.session.pdf',
        'backend.session.config',
        'excel_automation.com.com_state',
        'excel_automation.com.excel_com_manager',
        'excel_automation.config.size_filter_config',
        'excel_automation.config.dialog_config_manager',
        'excel_automation.quantity.size_quantity_display_manager',
        'excel_automation.box.box_list_export_config',
        'excel_automation.box.box_list_export_manager',
        'excel_automation.box.box_column_scanner',
        'excel_automation.sizes.duplicate_size_detector',
        'excel_automation.po_color.po_update_manager',
        'excel_automation.po_color.color_code_update_manager',
        'excel_automation.quantity.carton_allocation_calculator',
        'excel_automation.sheet_utils',
        'excel_automation.template_layout',
        'excel_automation.pdf.pdf_po_parser',
        'excel_automation.pdf.pdf_text_extractor',
        'excel_automation.config.path_helper',
        'pdfplumber',
        'pdfminer',
        'pdfminer.high_level',
        'pdfminer.layout',
        'pdfminer.pdfpage',
        'pypdfium2',
        'pdf2image',
        'pytesseract',
        'liteparse',
        'PIL',
        'PIL.Image',
    ] + liteparse_hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'tkinter',
        '_tkinter',
        'tkinter.ttk',
        'tkinter.filedialog',
        'tkinter.messagebox',
        'ui',
        'torch', 'torchvision', 'torchaudio',
        'scipy', 'sklearn', 'scikit-learn',
        'numba', 'llvmlite',
        'pytest', 'py', 'pygments',
        'tensorboard', 'matplotlib',
        'jinja2', 'notebook', 'jupyter',
        'IPython', 'ipykernel',
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

a.datas = [entry for entry in a.datas if not entry[0].startswith(('tcl', 'tk', 'ui'))]

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='excel_backend',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='excel_backend',
)
