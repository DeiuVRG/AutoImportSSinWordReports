"""
Script pentru crearea executabilului cu PyInstaller
"""
import PyInstaller.__main__
import sys
from pathlib import Path

# Path-ul curent
current_dir = Path(__file__).parent

PyInstaller.__main__.run([
    str(current_dir / 'addpngtoword.py'),
    '--name=AutoImportSSinWordReports',
    '--onefile',
    '--windowed',
    '--icon=NONE',
    '--add-data=addpngtoword.py;.',
    '--hidden-import=customtkinter',
    '--hidden-import=tkinter',
    '--hidden-import=docx',
    '--hidden-import=PIL',
    '--collect-all=customtkinter',
    '--noconfirm',
])

print("\n" + "="*60)
print("✓ Executabilul a fost creat în folder-ul 'dist'")
print("="*60)
