---
name: excel-vba-automation
description: Create professional Excel files (.xlsx/.xlsm) with VBA macros, buttons, formulas, styles, and full automation using Python (openpyxl + pywin32). Handles environment setup, error feedback loops, and all VBA pitfalls.
---

# Excel + VBA Automation Skill

Create professional Excel workbooks with or without VBA macros, fully automated from a single Python script. Covers the complete pipeline: structure (openpyxl) -> VBA injection (pywin32/COM) -> buttons -> .xlsm output.

## When to Activate

- User asks to create an Excel file (.xlsx or .xlsm)
- User wants Excel with macros, buttons, or automation
- User needs formulas, data validation, conditional formatting, charts
- User reports VBA compile/runtime errors in generated files
- User wants to automate Excel report generation

## Architecture: The Two-Phase Pipeline

### Phase 1: Structure with openpyxl (cross-platform)
- Creates .xlsx with all sheets, styles, formulas, data validation
- No macros possible at this stage

### Phase 2: VBA + Buttons with pywin32 COM (Windows only)
- Opens the .xlsx in Excel via COM automation
- Injects VBA code via VBProject.VBComponents.Add
- Creates clickable button shapes with OnAction macros
- Saves as .xlsm (FileFormat=52)
- Deletes temp .xlsx

```
[User Request] -> [Python Script]
                      |
                      v
              Phase 1: openpyxl
              (sheets, styles, formulas, validation)
                      |
                      v
              Save temp .xlsx
                      |
                      v
              Phase 2: win32com
              (VBA injection, buttons, shapes)
                      |
                      v
              SaveAs .xlsm (FileFormat=52)
                      |
                      v
              [Ready to use .xlsm]
```

## Environment Setup (MUST RUN FIRST)

Generate a setup checker script at the start of every Excel project:

```python
"""
setup_check.py - Verifica e instala dependencias para Excel automation
"""
import subprocess, sys, importlib

def check_install(package, import_name=None):
    name = import_name or package
    try:
        importlib.import_module(name)
        print(f"  OK: {package}")
        return True
    except ImportError:
        print(f"  INSTALANDO: {package}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", package])
        print(f"  OK: {package} instalado")
        return True

print("Verificando dependencias...")
check_install("openpyxl")
check_install("pywin32", "win32com")

print("\nVerificando acceso COM a Excel...")
try:
    import win32com.client
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Quit()
    print("  OK: Excel COM disponible")
except Exception as e:
    print(f"  ERROR: {e}")
    print("  Necesitas Microsoft Excel instalado en Windows")

print("\nIMPORTANTE - Configuracion manual en Excel:")
print("  Archivo > Opciones > Centro de confianza >")
print("  Configuracion del centro de confianza > Configuracion de macros >")
print("  Marcar: 'Confiar en el acceso al modelo de objetos de proyectos VBA'")
print("\nSin esta opcion, no se puede inyectar VBA via COM.")
```

## Phase 1: openpyxl Reference

### Core Imports

```python
from openpyxl import Workbook, load_workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, NamedStyle, Protection
)
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.drawing.image import Image  # requires Pillow
```

### Style Helpers Pattern

Always create reusable helper functions for styles:

```python
def F(color):
    return PatternFill("solid", fgColor=color)

def Ft(color="000000", size=10, bold=False, italic=False):
    return Font(name="Calibri", size=size, bold=bold, italic=italic, color=color)

def Al(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def Bd(style="thin", color="AAAAAA"):
    sd = Side(border_style=style, color=color)
    return Border(left=sd, right=sd, top=sd, bottom=sd)
```

### Key Patterns

```python
# --- Workbook creation ---
wb = Workbook()
ws = wb.active
ws.title = "MySheet"
ws.sheet_properties.tabColor = "2E75B6"

# --- Cell writing (1-indexed!) ---
ws.cell(row=1, column=1, value="Header")
ws["A1"] = "Header"

# --- Column width and row height ---
ws.column_dimensions["A"].width = 20
ws.row_dimensions[1].height = 30

# --- Merged cells (write to TOP-LEFT only) ---
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
ws.cell(row=1, column=1, value="Merged Title")

# --- Freeze panes ---
ws.freeze_panes = "A2"   # Freeze row 1

# --- Formulas ---
ws["C1"] = "=SUM(A1:B1)"
ws["D1"] = '=IF(A1="","",VLOOKUP(A1,Sheet2!$A:$B,2,0))'

# --- Number formats ---
cell.number_format = '"$"#,##0'       # Currency no decimals
cell.number_format = '#,##0.00'       # Thousands with decimals
cell.number_format = '0.00%'          # Percentage
cell.number_format = 'dd/mm/yyyy'     # Date
cell.number_format = '"$"#,##0.00'    # Currency with decimals

# --- Data Validation (dropdown) ---
dv = DataValidation(
    type="list",
    formula1="OtraHoja!$A$1:$A$50",
    allow_blank=True,
    showDropDown=False  # False = SHOW dropdown (counterintuitive!)
)
dv.sqref = "A2:A100"
dv.promptTitle = "Selecciona"
dv.prompt = "Elige de la lista"
dv.errorTitle = "Error"
dv.error = "Valor no valido"
ws.add_data_validation(dv)

# --- Conditional Formatting ---
from openpyxl.formatting.rule import CellIsRule
red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
ws.conditional_formatting.add("B2:B100",
    CellIsRule(operator="lessThan", formula=["0"], fill=red_fill))

# --- Charts ---
from openpyxl.chart import BarChart, Reference
chart = BarChart()
chart.title = "Ventas"
data = Reference(ws, min_col=2, min_row=1, max_row=10)
cats = Reference(ws, min_col=1, min_row=2, max_row=10)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
ws.add_chart(chart, "D2")

# --- Save ---
wb.save("output.xlsx")
```

### Critical Pitfalls (openpyxl)

| Pitfall | Solution |
|---------|----------|
| Styles are immutable | Create new objects: `cell.font = Font(bold=True)` |
| `showDropDown=False` shows dropdown | Excel XML quirk - False means "don't suppress" |
| Merged cell values | ALWAYS write to top-left cell only |
| `ClearContents` on merged cell | Use `.Value = ""` instead |
| Columns are 1-indexed | `cell(row=1, column=1)` = A1, NOT A0 |
| `enumerate(items, start)` | Verify start index matches target column |
| `data_only=True` returns stale values | Values from last Excel calculation, may be None |
| Images require Pillow | `pip install Pillow` |

## Phase 2: pywin32 COM Reference

### COM Connection Pattern

```python
import win32com.client
import os, time

excel = win32com.client.Dispatch("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False

try:
    wb = excel.Workbooks.Open(os.path.abspath("temp.xlsx"))

    # ... VBA injection, buttons, etc ...

    # Save as .xlsm
    if os.path.exists("output.xlsm"):
        os.remove("output.xlsm")
    wb.SaveAs(os.path.abspath("output.xlsm"), FileFormat=52)
    wb.Close(False)
finally:
    excel.Quit()
    time.sleep(1)  # Wait for Excel to release file handles
    # Clean up temp file
    if os.path.exists("temp.xlsx"):
        try:
            os.remove("temp.xlsx")
        except Exception:
            pass
```

### FileFormat Codes

| Code | Format | Extension |
|------|--------|-----------|
| 51 | xlOpenXMLWorkbook | .xlsx |
| 52 | xlOpenXMLWorkbookMacroEnabled | .xlsm |
| 56 | xlExcel8 | .xls |
| 6 | xlCSV | .csv |
| 44 | xlOpenXMLStrictWorkbook | .xlsx (strict) |

### VBA Injection

```python
# Read VBA from .bas file (skip Attribute line)
with open("Module.bas", "r", encoding="utf-8") as f:
    lines = f.readlines()
vba_code = "".join(l for l in lines if not l.startswith("Attribute VB_Name"))

# Add module to workbook
module = wb.VBProject.VBComponents.Add(1)  # 1 = standard module
module.Name = "MiModulo"
module.CodeModule.AddFromString(vba_code)
```

**If this fails with "programmatic access" error:**
```
Excel > Archivo > Opciones > Centro de confianza >
Configuracion del centro de confianza > Configuracion de macros >
Marcar: "Confiar en el acceso al modelo de objetos de proyectos VBA"
```

### Button/Shape Creation

```python
ws_com = wb.Sheets("MiHoja")

def create_button(col1, col2, row, text, macro_name, bg_color):
    """
    bg_color in BGR format: R + G*256 + B*65536
    """
    c1 = ws_com.Cells(row, col1)
    c2 = ws_com.Cells(row, col2)
    margin = 3
    left = c1.Left + margin
    top = c1.Top + margin
    width = (c2.Left + c2.Width - c1.Left) - margin * 2
    height = c1.Height - margin * 2

    shp = ws_com.Shapes.AddShape(5, left, top, width, height)  # 5 = RoundedRectangle
    shp.Fill.ForeColor.RGB = bg_color
    shp.Line.ForeColor.RGB = bg_color
    shp.Line.Weight = 0.5
    shp.TextFrame.Characters().Text = text
    shp.TextFrame.Characters().Font.Bold = True
    shp.TextFrame.Characters().Font.Size = 9
    shp.TextFrame.Characters().Font.Color = 16777215  # White (BGR)
    shp.TextFrame.HorizontalAlignment = -4108  # xlCenter
    shp.TextFrame.VerticalAlignment = -4108    # xlCenter
    shp.OnAction = macro_name
    return shp

# BGR color helper
def rgb_bgr(r, g, b):
    return r + g * 256 + b * 65536

# Usage
create_button(1, 2, 32, "GENERAR", "MiMacro", rgb_bgr(112, 173, 71))
```

### Shape Type Constants (msoAutoShapeType)

| Code | Shape |
|------|-------|
| 1 | msoShapeRectangle |
| 5 | msoShapeRoundedRectangle |
| 9 | msoShapeOval |
| 13 | msoShapeDiamond |

### Excel Constants (COM)

**Alignment:**

| Constant | Value |
|----------|-------|
| xlCenter | -4108 |
| xlLeft | -4131 |
| xlRight | -4152 |
| xlTop | -4160 |
| xlBottom | -4107 |
| xlJustify | -4130 |
| xlDistributed | -4117 |
| xlGeneral | 1 |

**Borders:**

| Constant | Value |
|----------|-------|
| xlEdgeLeft | 7 |
| xlEdgeTop | 8 |
| xlEdgeBottom | 9 |
| xlEdgeRight | 10 |
| xlInsideVertical | 11 |
| xlInsideHorizontal | 12 |
| xlContinuous | 1 |
| xlDash | -4115 |
| xlDot | -4118 |
| xlDouble | -4119 |
| xlNone | -4142 |
| xlHairline | 1 |
| xlThin | 2 |
| xlMedium | -4138 |
| xlThick | 4 |

**Direction:**

| Constant | Value |
|----------|-------|
| xlUp | -4162 |
| xlDown | -4121 |
| xlToLeft | -4159 |
| xlToRight | -4161 |

**Calculation:**

| Constant | Value |
|----------|-------|
| xlCalculationAutomatic | -4105 |
| xlCalculationManual | -4135 |

**Chart types:**

| Constant | Value |
|----------|-------|
| xlColumnClustered | 51 |
| xlColumnStacked | 52 |
| xlBarClustered | 57 |
| xlLine | 4 |
| xlPie | 5 |
| xlXYScatter | -4169 |
| xlArea | 1 |

**Sheet visibility:**

| Constant | Value |
|----------|-------|
| xlSheetVisible | -1 |
| xlSheetHidden | 0 |
| xlSheetVeryHidden | 2 |

## VBA Code Rules (CRITICAL)

### Mandatory Patterns

```vba
Option Explicit  ' ALWAYS at module top

' Constants with single spaces (no alignment padding)
Private Const MI_CONST As String = "valor"

Public Sub MiMacro()
    ' ALL Dim declarations at TOP of Sub - NEVER inside loops
    Dim ws As Worksheet
    Dim i As Long
    Dim valor As Variant
    Dim texto As String
    Dim total As Double

    On Error GoTo ManejadorError

    ' ... logic ...

    Exit Sub
ManejadorError:
    MsgBox "Error: " & Err.Description, vbCritical, "Error " & Err.Number
End Sub
```

### VBA Reserved Keywords (CANNOT be used as variable names)

**Operators (CRITICAL - cause "Error de sintaxis" on Dim line):**
`And`, `Eqv`, `Imp`, `Is`, `Like`, `Mod`, `Not`, `Or`, `Xor`, `AddressOf`, `TypeOf`

**Flow control:**
`Call`, `Case`, `Do`, `Each`, `Else`, `ElseIf`, `End`, `EndIf`, `Exit`, `For`,
`GoSub`, `GoTo`, `If`, `Loop`, `Next`, `Resume`, `Return`, `Select`, `Step`,
`Then`, `To`, `Until`, `Wend`, `While`, `With`

**Declarations:**
`As`, `ByRef`, `ByVal`, `Const`, `Declare`, `Dim`, `Enum`, `Function`, `Friend`,
`Get`, `Global`, `Let`, `Lib`, `New`, `Optional`, `ParamArray`, `Preserve`,
`Private`, `Property`, `PtrSafe`, `Public`, `Put`, `RaiseEvent`, `ReDim`, `Set`,
`Static`, `Sub`, `Type`, `WithEvents`

**Data types:**
`Boolean`, `Byte`, `Currency`, `Date`, `Decimal`, `Double`, `Integer`, `Long`,
`LongLong`, `LongPtr`, `Object`, `Single`, `String`, `Variant`

**Values/Objects:**
`Empty`, `Error`, `False`, `Me`, `Nothing`, `Null`, `True`

**Statements:**
`AppActivate`, `Beep`, `ChDir`, `ChDrive`, `Close`, `Debug`, `Erase`, `Event`,
`FileCopy`, `Implements`, `In`, `Input`, `Kill`, `Len`, `Line`, `Load`, `Lock`,
`LSet`, `Mid`, `MkDir`, `Name`, `On`, `Open`, `Option`, `Print`, `Randomize`,
`Rem`, `Reset`, `RmDir`, `RSet`, `SaveSetting`, `Seek`, `SendKeys`, `SetAttr`,
`Stop`, `Time`, `Unload`, `Unlock`, `Width`, `Write`

**Context keywords (reserved in certain contexts):**
`Access`, `Alias`, `Append`, `Base`, `Binary`, `Compare`, `Database`, `Explicit`,
`Output`, `Random`, `Read`, `Shared`, `Text`

**Built-in function names (AVOID as variable names):**
`Abs`, `Array`, `Asc`, `Chr`, `CInt`, `CLng`, `CDbl`, `CSng`, `CStr`, `CBool`,
`CDate`, `CCur`, `CDec`, `CVar`, `CVErr`, `Dir`, `DoEvents`, `Environ`, `EOF`,
`Err`, `Exp`, `FileLen`, `Fix`, `Format`, `Hex`, `Hour`, `IIf`, `InStr`,
`InStrRev`, `Int`, `IsArray`, `IsDate`, `IsEmpty`, `IsError`, `IsMissing`,
`IsNull`, `IsNumeric`, `IsObject`, `Join`, `LBound`, `LCase`, `Left`, `Log`,
`LTrim`, `Mid`, `Minute`, `Month`, `MsgBox`, `Now`, `Oct`, `Replace`, `RGB`,
`Right`, `Rnd`, `Round`, `RTrim`, `Second`, `Shell`, `Space`, `Split`, `Sqr`,
`Str`, `StrComp`, `StrReverse`, `Switch`, `Timer`, `Trim`, `TypeName`,
`UBound`, `UCase`, `Val`, `VarType`, `Weekday`, `Year`

**Excel object model names (AVOID in Excel VBA):**
`ActiveCell`, `ActiveSheet`, `ActiveWorkbook`, `Application`, `Cells`, `Columns`,
`Range`, `Rows`, `Selection`, `Sheets`, `ThisWorkbook`, `Workbooks`, `Worksheets`

### VBA AddFromString Pitfalls

| Issue | Cause | Fix |
|-------|-------|-----|
| "Error de sintaxis" on Dim line | Variable name is reserved keyword (e.g., `Imp`) | Rename: `impVal`, `importeVal` |
| "Error de sintaxis" on first Dim | Unicode chars in comments (em-dash, etc.) | ASCII only: use `---` not `---` |
| "Error de sintaxis" on aligned Dims | Multiple spaces may get corrupted via COM | Single space only: `Dim x As Long` |
| "Error de compilacion" unknown type | Python type in VBA (e.g., `Side`) | Remove non-VBA types |
| Error 13 "No coinciden los tipos" | `CDbl("")` on empty cell | Guard: `If IsNumeric(x) Then If CDbl(x) > 0 Then` |
| Error 1004 on merged cell | `.ClearContents` on merged range | Use `.Value = ""` instead |
| Clipboard "Copia manual" | `MSForms.DataObject` not available | Use `CreateObject("htmlfile")` method |

### VBA And/Or is NOT Short-Circuit

```vba
' WRONG - VBA evaluates BOTH sides, CDbl("") crashes
If IsNumeric(x) And CDbl(x) > 0 Then  ' ERROR if x = ""

' CORRECT - Nested If guards the CDbl call
If IsNumeric(x) Then
    If CDbl(x) > 0 Then
        ' safe to use CDbl(x) here
    End If
End If
```

### VBA Clipboard (Compatible Method)

```vba
' MSForms.DataObject fails on many Excel installations
' Use HTML clipboard instead:
Dim oHtml As Object
Set oHtml = CreateObject("htmlfile")
oHtml.parentWindow.clipboardData.setData "text", myText
Set oHtml = Nothing
```

### VBA GoTo Inside Loops

```vba
For i = 1 To 100
    If condicionSaltar Then GoTo SiguienteFila
    ' ... process ...
SiguienteFila:
Next i
```

## Complete Script Template

```python
"""
crear_excel.py - Template for Excel + VBA automation
Usage: python crear_excel.py
"""
import os, sys, time

CARPETA = os.path.dirname(os.path.abspath(__file__))
XLSX_TEMP = os.path.join(CARPETA, "_temp.xlsx")
XLSM_OUT = os.path.join(CARPETA, "MiArchivo.xlsm")
BAS_FILE = os.path.join(CARPETA, "MiModulo.bas")

def rgb_bgr(r, g, b):
    return r + g * 256 + b * 65536

# ═══════════════════════════════════════════════════════════
# PHASE 1: Generate structure with openpyxl
# ═══════════════════════════════════════════════════════════
def generar_xlsx():
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = openpyxl.Workbook()

    # --- Sheet 1 ---
    ws = wb.active
    ws.title = "Datos"
    # ... build structure ...

    wb.save(XLSX_TEMP)
    print(f"  OK: {XLSX_TEMP}")


# ═══════════════════════════════════════════════════════════
# PHASE 2: Add VBA and buttons via COM
# ═══════════════════════════════════════════════════════════
def agregar_vba_y_botones():
    import win32com.client

    # Read VBA code
    if not os.path.exists(BAS_FILE):
        raise FileNotFoundError(f"No encontrado: {BAS_FILE}")
    with open(BAS_FILE, "r", encoding="utf-8") as f:
        lines = f.readlines()
    vba_code = "".join(l for l in lines if not l.startswith("Attribute VB_Name"))

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(XLSX_TEMP)

        # Add VBA module
        try:
            mod = wb.VBProject.VBComponents.Add(1)
            mod.Name = "MiModulo"
            mod.CodeModule.AddFromString(vba_code)
            print("  VBA: OK")
        except Exception as e:
            msg = str(e)
            if "programmatic" in msg.lower() or "acceso" in msg.lower():
                raise Exception(
                    "\n  FALTA PERMISO EN EXCEL:\n"
                    "  Archivo > Opciones > Centro de confianza >\n"
                    "  Configuracion del centro de confianza > Configuracion de macros >\n"
                    "  Marcar: 'Confiar en el acceso al modelo de objetos de proyectos VBA'\n"
                )
            raise

        # Add buttons (example)
        # ws_com = wb.Sheets("MiHoja")
        # create_button(ws_com, 1, 2, 32, "Click Me", "MiMacro", rgb_bgr(46,114,194))

        # Save as .xlsm
        if os.path.exists(XLSM_OUT):
            os.remove(XLSM_OUT)
        wb.SaveAs(XLSM_OUT, FileFormat=52)
        wb.Close(False)
        print(f"  Guardado: {XLSM_OUT}")

    finally:
        excel.Quit()
        time.sleep(1)
        if os.path.exists(XLSX_TEMP):
            try:
                os.remove(XLSX_TEMP)
            except Exception:
                pass


# ═══════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════
if __name__ == "__main__":
    print("=" * 50)
    print("  GENERANDO EXCEL")
    print("=" * 50)
    try:
        generar_xlsx()
        agregar_vba_y_botones()
        print(f"\n  LISTO: {XLSM_OUT}")
        print("  Al abrir, haz clic en 'Habilitar contenido'\n")
    except Exception as e:
        print(f"\n  ERROR: {e}\n")
        sys.exit(1)
```

## Error Feedback Loop

When the user reports an error from the generated Excel:

### Step 1: Identify Error Type

| Error Message | Category | Where to Look |
|---------------|----------|---------------|
| "Error de compilacion: Error de sintaxis" | VBA syntax | Check variable names vs reserved keywords, check for Unicode in comments, check alignment spaces |
| "Error 13: No coinciden los tipos" | VBA runtime | Check CDbl/CInt on empty/text cells, add IsNumeric guards |
| "Error 1004" | VBA runtime | Check merged cells, check Range references, check sheet names |
| "Error al generar/copiar/limpiar" | VBA handled | Read the error description in the MsgBox |
| "[WinError 32] proceso no tiene acceso" | File lock | Close the .xlsm in Excel first, then regenerate |
| "programmatic access" | COM permission | Enable VBA trust center setting |
| Column headers shifted | openpyxl | Check `enumerate()` start index |
| Dropdown not showing | openpyxl | Verify `showDropDown=False` (counterintuitive) |
| Formulas show as text | openpyxl | Ensure formula starts with `=`, no leading space |

### Step 2: Fix Pattern

1. **Read the .bas file** to check VBA code
2. **Read the Python script** to check openpyxl structure
3. **Apply the fix** to the source files
4. **Regenerate** with `python crear_todo.py`
5. **Verify** - ask user to test specific functionality

### Step 3: Common Fixes

```python
# Fix: Variable name is VBA reserved keyword
# BAD:  Dim imp As Variant    (Imp is reserved)
# GOOD: Dim impVal As Variant

# Fix: Unicode in VBA comments
# BAD:  ' ── Section ──
# GOOD: ' --- Section ---

# Fix: Alignment spaces in Dim
# BAD:  Dim wsC        As Worksheet
# GOOD: Dim wsC As Worksheet

# Fix: Column offset in enumerate
# BAD:  for col,(h,w) in enumerate(zip(hdrs, wids), 9):  # H is col 8!
# GOOD: for col,(h,w) in enumerate(zip(hdrs, wids), 8):

# Fix: ClearContents on merged cell
# BAD:  ws.Range("B7").ClearContents   # Error 1004
# GOOD: ws.Range("B7").Value = ""

# Fix: File lock on regeneration
# Add time.sleep(1) in finally block before os.remove()
```

## Without VBA (.xlsx only)

If the user only needs an .xlsx without macros:

```python
# Skip Phase 2 entirely
# Just use openpyxl and save directly
wb.save("output.xlsx")
```

No pywin32 needed, works on any OS (Windows, Mac, Linux).

## Checklist Before Delivery

- [ ] `python setup_check.py` passes all checks
- [ ] All VBA variable names checked against reserved keywords list
- [ ] All VBA comments are ASCII-only (no Unicode decorators)
- [ ] All `Dim` declarations use single spaces
- [ ] All `Dim` declarations are at the TOP of each Sub/Function
- [ ] `IsNumeric()` guard before every `CDbl()`/`CInt()` call
- [ ] `enumerate()` start index matches target column number
- [ ] `.Value = ""` used instead of `.ClearContents` on merged cells
- [ ] `time.sleep(1)` in COM cleanup before temp file deletion
- [ ] Tested: Generate, Copy, Clear, Save all work without errors
- [ ] File opens with "Habilitar contenido" and runs correctly
