# Auto Import Screenshots in Word Reports

Aplicație pentru inserarea automată a imaginilor în documente Word (.docx), organizate pe capitole și subcapitole.

## Funcționalități

- ✅ Detectează automat structura documentului Word (capitolul "Tests" și subcapitolele sale)
- ✅ Mapează subcapitolele la foldere locale cu același nume
- ✅ Scanează ierarhic folderele și colectează toate imaginile (PNG, JPG, BMP, GIF, TIF, WMF, EMF)
- ✅ Inserează imaginile la sfârșitul fiecărui subcapitol, păstrând structura de foldere
- ✅ Interfață grafică intuitivă (CustomTkinter)
- ✅ Suport pentru ordonare customizabilă (crescător/descrescător)

## Cerințe

```bash
pip install python-docx customtkinter pillow
```

## Utilizare

### Variantă 1: Executabil (Windows)

1. Descarcă `AutoImportSSinWordReports.exe` din [Releases](https://github.com/DeiuVRG/AutoImportSSinWordReports/releases)
2. Rulează executabilul
3. Urmează pașii din interfață

### Variantă 2: Script Python

```bash
python addpngtoword.py
```

## Pași de utilizare

### 1. Pregătirea documentului Word

- Creează în document capitolul `Tests` ca **Heading 1** (Titlu 1)
- Sub `Tests`, creează subcapitolele ca **Heading 2** (Titlu 2)
- Exemplu:
  ```
  3 Tests
    3.1 CAN_Interface_MT_1
    3.2 CAN_Interface_MT_2
    3.3 CAN_Interface_MT_3
  ```

### 2. Pregătirea folderelor

Creează o structură de foldere care să corespundă subcapitolelor:

```
Root_Folder/
├── CAN_Interface_MT_1/
│   ├── Device 1/
│   │   ├── -40/
│   │   │   ├── poza1.png
│   │   │   └── poza2.png
│   │   ├── 25/
│   │   └── 70/
│   └── Device 2/
├── CAN_Interface_MT_2/
└── CAN_Interface_MT_3/
```

**Important:** Numele folderelor trebuie să fie identice cu numele subcapitolelor din Word!

### 3. Flux în aplicație

1. **Importă .docx** → Selectează documentul Word
2. **Alege folder mare** → Selectează root-ul cu subfoldere
3. **Analizează & Mapează** → Aplicația detectează structura
4. **Previzualizează pozele** → Vezi câte imagini vor fi inserate
5. **Inserează imaginile** → Creează pagini noi cu imaginile organizate
6. **Exportă .docx nou** → Salvează rezultatul

## Configurare

În fișierul `addpngtoword.py`, poți modifica:

```python
# Ordonare inversă pe toate nivelurile (Device 2 înainte de Device 1; 70, 25, -40)
REVERSE_ORDER = True

# Pentru ordonare crescătoare naturală (Device 1, Device 2; -40, 25, 70)
REVERSE_ORDER = False
```

## Observații importante

- ⚠️ **OneDrive Files On-Demand**: Dacă pozele sunt placeholder-uri, click dreapta pe folder → "Always keep on this device"
- ✓ Inserarea se face la **sfârșitul fiecarui subcapitol**
- ✓ Ierarhia de foldere este reflectată 1:1 în document (un heading pe nivel)
- ✓ Documentul original **NU** este modificat - se creează un fișier nou

## Build Executabil

Pentru a crea executabilul din sursă:

```bash
# Instalează PyInstaller
pip install pyinstaller

# Rulează scriptul de build
python build_exe.py
```

Executabilul va fi creat în folderul `dist/`.

## Formate imagine suportate

- PNG
- JPG/JPEG
- BMP
- GIF
- TIF/TIFF
- WMF
- EMF

## Licență

MIT License

## Autor

VRG_Assistant & GitHub Copilot

## Link-uri utile

- [python-docx Documentation](https://python-docx.readthedocs.io/)
- [CustomTkinter Documentation](https://customtkinter.tomschimansky.com/)
