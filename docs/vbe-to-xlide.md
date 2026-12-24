# Moving from the VBE to XLIDE in VS Code

XLIDE lets you open, edit, analyze, test, and version-control VBA projects and Power Query M formulas inside Excel, Word, PowerPoint, Access, and VB6 (`.vbp`) files directly in Visual Studio Code without exporting first.

## Concept Mapping

| Classic VBE | XLIDE in VS Code |
|---|---|
| Project Explorer | **XLIDE Explorer** view in the Explorer sidebar (flat, module-type, or `@Folder` hierarchy) |
| Code Window | Native VS Code editor tabs (`xlide-vba://` virtual files saved straight back into the binary Office container) |
| Object Browser / IntelliSense | Context-aware member completion (`ThisWorkbook.Sheets(1).`), hover docs, Go to Definition, Find All References, and Rename |
| Debug -> Compile VBAProject | Live background static analysis (`Problems` panel) plus **XLIDE: Analyze Project** |
| Tools -> References | Project References view in the tree and automated cross-project symbol resolution |
| UserForm Designer | Built-in **XLIDE Form Designer** (`xlideFormDesigner` / `xlideVb6FormDesigner`) with visual canvas, properties pane, Tab Order modal, and `.form` markup view |
| Power Query Editor (Excel) | Built-in **XLIDE Power Query Editor** with live Excel COM preview, Applied Steps, Formula Bar, dependency graph, and M static analyzer |
| Import File... / Export File... | **Export All Modules to Folder** / **Import Modules from Folder** with visual side-by-side diff, `@Folder` sync, and class header preservation |
| F5 Run Sub / UserForm | `F5` **Run Macro at Cursor** and **XLIDE: Unit Tests** (`@xlide-test` runner) |
| Immediate / Watch / Stepping | For live Break-Mode COM debugging inside Office itself, see [xlide_vbide](https://github.com/WilliamSmithEdward/xlide_vbide) |

## Quick Workflow

1. Open a folder containing `.xlsm`, `.xlsb`, `.docm`, `.pptm`, `.accdb`, or `.vbp` files in VS Code.
2. Expand the **XLIDE** tree in the Explorer sidebar and click any module to edit it directly.
3. Save (`Ctrl+S`) to write changes safely back into the Office file (coordinated automatically with running Excel, Word, PowerPoint, or Access instances).
4. Use **XLIDE: Open Global Settings** or the XLIDE Activity Bar sidebar to configure Office coordination, formatting, diagnostics, and language preferences (24 languages supported).
