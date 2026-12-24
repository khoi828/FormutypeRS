<div align="center">
  <img src="assets/formutype_icon.png" alt="FormuType Logo" width="84" height="84" />
  <h1>FormuType</h1>
  <p><strong>A lightweight, MathType 7–compatible WYSIWYG mathematical equation editor for Windows with two-way MS Office integration, pure vector export, and an offline Python SymPy CAS engine.</strong></p>

  <p>
    <img src="https://img.shields.io/badge/version-7.4.0-0066B8?style=flat-square" alt="Version 7.4.0" />
    <img src="https://img.shields.io/badge/platform-Windows%2010%20%2F%2011-0078D6?style=flat-square" alt="Windows 10/11" />
    <img src="https://img.shields.io/badge/core-Rust%20%2B%20WebView2-DEA584?style=flat-square" alt="Rust + WebView2" />
    <img src="https://img.shields.io/badge/CAS-Python%20SymPy-3776AB?style=flat-square" alt="Python SymPy CAS" />
    <img src="https://img.shields.io/badge/binary-~1.7%20MB-107C41?style=flat-square" alt="1.7 MB Binary" />
  </p>
</div>

<p align="center">
  <img src="assets/screenshot_main.png" alt="FormuType 7.4.0 Main WYSIWYG Editor" width="100%" />
</p>

---

## Releases

Latest prebuilt Windows binaries are published on [GitHub Releases](https://github.com/khoi828/FormuTypeRS/releases):

- **v7.4.0 (Latest)**: 6-row MathType 7 UI with graphical SVG template palettes, two-way MS Word & PowerPoint COM/OLE round-trip editing, interactive ruler tab stops, true vector SVG & EPS export, offline SymPy CAS (algebra, calculus, matrices, 2D plots), and background auto-update notifications.

---

## Key Features

### Classic 6-Row MathType 7 Interface
- **10 Symbol Palettes & 10 Graphical SVG Template Palettes**: Every template cell renders crisp SVG diagrams with dotted placeholder slots (`□`) for fractions, radicals, sub/superscripts, integrals, summations, labeled arrows, matrices, accents, and equation systems.
- **Customizable 9-Tab Macro Bar**: Built-in tabs (*Algebra, Derivs, Statistics, Matrices, Sets, Trig, Geometry, Physics, Chem & Logic*) plus one-click **`+Tab`** saving for your own frequently used expressions.
- **Windows-Native Menu Bar**: Supports `Alt+Key` mnemonics (`Alt+F`, `Alt+E`, `Alt+V`, `Alt+O`, `Alt+S`, `Alt+Z`, `Alt+P`, `Alt+C`, `Alt+H`) and hover-switching across open menus.

### Two-Way MS Word & PowerPoint Integration
- **Direct Insert & In-Place Update (`→ Word` / `→ PPT`)**: Connects directly to active Microsoft Word and PowerPoint instances via Windows COM automation without requiring admin rights or COM DLL registration.
- **Inline Baseline Alignment**: Automatically sets Word `Font.Position` from equation descent metrics so inline fractions, roots, and subscripts align cleanly with surrounding text.
- **Round-Trip Editing (`← Edit Office`)**: Embeds lossless FormuType JSON AST metadata inside image `AlternativeText`. Select any FormuType equation in Word or PowerPoint and click **`← Edit Office`** (`Ctrl+Shift+O`) to load it back, edit it, and update it in place.
- **Right-Numbered Equations & Native MathML**: Insert centered equations with right-aligned numbering `(1)` in Word, or paste editable W3C Presentation MathML 3.0 directly into Word's native equation editor.

### Offline Python SymPy CAS & 2D Graphing

<p align="center">
  <img src="assets/screenshot_cas_palette.png" alt="FormuType CAS Solver and SVG Matrix Palette" width="100%" />
</p>

- **Symbolic Algebra & Calculus**: Solve single equations and multi-variable systems, simplify, factor, expand, approximate decimals (`≈`), differentiate (`d/dx`), integrate (both indefinite and definite `\int_a^b`), evaluate limits (`\lim`), and compute Taylor series.
- **Matrix Operations**: Determinant `det(A)`, inverse `A⁻¹`, transpose `Aᵀ`, Gauss-Jordan RREF, and eigenvalues `λ`.
- **Editable 2D Results & Live Plot Viewer**: CAS results are parsed back from LaTeX into genuine editable 2D AST boxes on the canvas. 2D function plots render inside a built-in preview dialog with one-click **Copy Graph**, **Insert in Word**, and **Save PNG**.

### Formatting, Interactive Ruler & Vector Export
- **Interactive Ruler**: Click the left tab selector to cycle tab types (`Left`, `Center`, `Right`, `Align at =`), click the ruler to place tab stops, drag to reposition, drag off or right-click to delete, and drag the blue wrap marker to adjust line wrapping.
- **Full Formatting Suite**: Multi-line alignment (`Left`, `Center`, `Right`, **`Align at =`**), `Inline Equation` mode, adjustable `Line Spacing`, augmented matrix partition lines (`[A | B]`), per-selection color & point size, **`Define Styles...`**, and **`Define Sizes...`**.
- **True Vector Export & File Compatibility**: Export genuine scalable **SVG** (`<path>` + `<text>`), **EPS** (PostScript vector for LaTeX/print), transparent **4x DPI PNG**, **AMS-LaTeX (`.tex`)**, **W3C MathML 3.0 (`.mml`)**, and native editable **`.fteq`** files. Pasting LaTeX code automatically converts it into editable 2D boxes.
- **Background Auto-Update Checker**: Silently checks for newer releases on startup and prompts the user when an update is available (configurable in `Preferences → Update Server Settings`).

---

## Keyboard Shortcuts (MathType 7 Compatible)

| Shortcut | Action | Shortcut | Action |
| :--- | :--- | :--- | :--- |
| `Ctrl+F` / `Ctrl+/` | Full / Slashed Fraction | `Ctrl++` | Style: Math (Auto) |
| `Ctrl+R` | Square Root (`√`) | `Ctrl+Shift+E` | Style: Text |
| `Ctrl+T`, `N` | Nth Root (`ⁿ√`) | `Ctrl+Shift+F` | Style: Function |
| `Ctrl+H` or `^` | Superscript | `Ctrl+Shift+V` | Style: Variable |
| `Ctrl+L` or `_` | Subscript | `Ctrl+Shift+G` | Style: Greek-Symbol |
| `Ctrl+J` | Subscript & Superscript | `Ctrl+Shift+B` | Style: Vector-Matrix |
| `Ctrl+9` / `Ctrl+(` | Parentheses `( )` | `Ctrl+Space` | Thin Space |
| `Ctrl+[` / `Ctrl+{` | Brackets `[ ]` / Braces `{ }` | `Ctrl+Shift+Space` | Em Quad Space |
| `Ctrl+|` | Absolute Value `\| \|` | `Ctrl+Tab` | Insert Ruler Tab Stop |
| `Ctrl+I` | Definite Integral `∫` | `Ctrl+Shift+W` | Insert / Update in MS Word |
| `Ctrl+E` | 2-Equation System `{` | `Ctrl+Shift+P` | Insert / Update in PowerPoint |
| `Ctrl+G`, `[key]` | Greek Chord (`a→α`, `D→Δ`, `p→π`) | `Ctrl+Shift+O` | Edit Selected Equation from Office |
| `Ctrl+K`, `[key]` | Symbol Chord (`i→∞`, `p→±`, `=→≠`) | `Ctrl+O` / `Ctrl+S` | Open / Save `.fteq` File |
| `Ctrl+T`, `[key]` | Template Chord (`s→∑`, `p→∏`, `m→Matrix`, `l→lim`, `b→Box`) | `Ctrl+Z` / `Ctrl+Y` | Undo / Redo |

---

## Getting Started

### Option 1: Run Portable Executable (Windows 10 / 11)
Run the prebuilt standalone binary directly (requires Microsoft Edge WebView2 Runtime, preinstalled on Windows 10/11):

```powershell
.\dist\app\formutype.exe
```

### Option 2: Build from Source
**Prerequisites:**
- [Rust toolchain](https://rustup.rs/) (`cargo` + `rustc`, edition 2021)
- *(Optional, for Offline CAS & 2D Plots)* Python 3.11+ with `sympy`, `numpy`, and `matplotlib`:

```powershell
pip install sympy numpy matplotlib
```

**Compile Release Binary:**
```powershell
cargo build --release
```

The optimized single-file binary is emitted to `target\release\formutype.exe` (all HTML/CSS/JS/Python assets are embedded at compile time).

---

## Project Structure

```text
formutype/
├── Cargo.toml                 # Rust dependencies & release LTO profile
├── build.rs                   # Windows executable icon & version metadata
├── src/
│   └── main.rs                # Native Rust + WebView2 host, IPC, Office COM bridge, auto-updater
├── python/
│   └── cas_worker.py          # Offline SymPy CAS engine & Matplotlib 2D plotter
├── ui/
│   ├── index.html             # Classic 6-row MathType 7 UI markup & menus
│   ├── styles.css             # Windows-classic chrome, popups, modals & status bar
│   ├── math_engine.js         # Box/Slot AST, layout, Canvas/SVG/EPS renderers, LaTeX parser & translators
│   ├── palettes.js            # 10 Symbol palettes, 10 SVG Template palettes & 9-Tab presets
│   └── app.js                 # Editor controller, interactive ruler, Office & CAS dialogs
└── assets/
    ├── formutype.ico          # Application icon
    ├── formutype_icon.png     # PNG logo
    ├── screenshot_main.png    # Main editor screenshot
    └── screenshot_cas_palette.png
```

---

## Auto-Update Manifest Format

FormuType checks for updates asynchronously on startup (or via `Help → Check for Updates...`). Point `Preferences → Update Server Settings...` to any GitHub Releases API endpoint or custom JSON URL returning:

```json
{
  "version": "7.5.0",
  "download_url": "https://github.com/your-org/formutype/releases/latest",
  "notes": "Release notes shown in the update confirmation dialog."
}
```

---

## Credits & Collaboration

- **Developer:** Cao Minh Khôi
- Special thanks to **Nguyễn Thị Minh Hòa** for collaborating on the software logo design.
