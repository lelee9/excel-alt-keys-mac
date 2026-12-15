<p align="center">
  <img src="./logo.jpg" alt="AltKeysLite for Mac Logo" width="220" style="border-radius: 36px;" />
</p>

<h1 align="center">AltKeysLite for Mac (<code>excel-alt-keys-mac</code>)</h1>

<p align="center">
  <b>Windows-style <code>Alt</code> (<code>Option ⌥</code>) ribbon shortcuts &amp; visual KeyTip badges for Microsoft Excel on macOS.</b>
</p>

<p align="center">
  <a href="https://github.com/lelee9/excel-alt-keys-mac/releases/latest/download/AltKeysLite_Mac_Universal.zip">
    <img src="https://img.shields.io/badge/Download-Universal_macOS_App_(v1.1.0)-2ea44f?style=for-the-badge&logo=apple&logoColor=white" alt="Download Universal macOS App" />
  </a>
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Platform-macOS_11.0%2B_(Apple_Silicon)_%7C_13.0%2B_(Intel)-000000?style=flat-square&logo=apple" alt="Platform" />
  <img src="https://img.shields.io/badge/Language-Swift_5-F05138?style=flat-square&logo=swift&logoColor=white" alt="Swift" />
  <img src="https://img.shields.io/badge/Privacy-100%25_Offline-brightgreen?style=flat-square" alt="100% Offline" />
  <img src="https://img.shields.io/badge/License-MIT-blue?style=flat-square" alt="MIT License" />
</p>

---

`AltKeysLite` is a lightweight, **100% offline**, single-file native macOS menu bar utility written in Swift. Press `Option (⌥)` in Microsoft Excel for Mac just like pressing `Alt` on Windows — floating KeyTip badges appear over the Excel ribbon and menus, letting you navigate and trigger commands at full keyboard speed across **any window size or monitor setup**.

<p align="center">
  <img src="./AltKeysLite_Live_Demo.gif" alt="AltKeysLite Live Demo on Mac Excel" width="100%" />
</p>

## What's New in `v1.1.0` — Responsive Window & Multi-Monitor Engine
- **Works at Every Window Size (Split-Screen, Compact, Normal, & Ultra-Wide)**: Dynamically inspects the active Excel window's live Accessibility tree — zero hardcoded pixel assumptions, so resizing windows, opening multiple side-by-side workbooks, changing display scaling, or using external / ultra-wide monitors works seamlessly.
- **Dual-Path Compact Ribbon Support Across All 9 Tabs**:
  - **Follow visible `Z*` KeyTips** when Excel collapses ribbon groups (`Alt + H + ZC + D1` -> `D`/`R`/`C`/`S`, `Alt + H + ZA + M1`, `Alt + H + ZE + S2`, `Alt + W + ZW + F`, `Alt + A + ZO + G1`, etc.), **OR**
  - **Use standard muscle-memory shortcuts** (`Alt + H + O + I`, `Alt + H + D + R`, `Alt + H + B + A`, `Alt + W + F + F`, `Alt + A + V1 + V`) and `AltKeysLite` automatically unwraps the collapsed group behind the scenes!
- **Ultra-Wide & Tiny Window Support**: Full direct support when `View -> Show` and `View -> Macros` expand on ultra-wide displays (`Alt + W + E` Focus Cell, `Alt + W + PM` View Macros, `Alt + W + VG` Gridlines), plus automatic overflow tab switching when windows shrink below `560px`.
- **Dynamic Table Row/Column Shortcuts (`Insert` / `Delete`)**: Live Accessibility-aligned badges for `I`/`D`, `R`, `C`, `S`, plus `T` (Table Rows) and `L` (Table Columns) appearing automatically whenever your cursor is inside an Excel Table.

## Feedback & Suggestions

Have a shortcut request, found a bug, or want to suggest an improvement? Feel free to open an [**Issue**](https://github.com/lelee9/excel-alt-keys-mac/issues) or start a [**Discussion**](https://github.com/lelee9/excel-alt-keys-mac/discussions)!

---

## Download

👉 **[Download Latest Universal macOS App (`AltKeysLite_Mac_Universal.zip`)](https://github.com/lelee9/excel-alt-keys-mac/releases/latest/download/AltKeysLite_Mac_Universal.zip)**

### System Requirements
| Requirement | Minimum Supported |
| :--- | :--- |
| **Apple Silicon Macs (`M1` / `M2` / `M3` / `M4` / `M5`)** | **macOS 11.0 (Big Sur)** and newer |
| **Intel Macs** | **macOS 13.0 (Ventura)** and newer |
| **Microsoft Excel for Mac** | Microsoft 365 / Office 2021+ (**English UI language**) |

---

## Quick Installation (Under 1 Minute)

### Step 1 — Unzip & Open
1. Download and double-click **`AltKeysLite_Mac_Universal.zip`** to extract the **`AltKeysLite_For_Mac`** folder.
2. **Right-click (or two-finger click) `First_Time_Open.command` -> click `Open`** (and click **`Open`** if macOS asks to confirm).
   - *Why?* Because this free open-source tool is not signed with a paid $99/year Apple Developer ID certificate, macOS Gatekeeper blocks downloaded apps on first launch unless the download quarantine attribute is cleared (`xattr -cr`). `First_Time_Open.command` clears that flag cleanly and opens `AltKeysLite.app`.
   - Once running, you will immediately see **`⌥`** in your top macOS Menu Bar (near Wi-Fi / Battery / Clock). No Terminal window needs to stay open.
   - *(Optional)* Afterwards, you can move **`AltKeysLite.app`** to your **`/Applications`** folder and add it to **System Settings -> General -> Login Items** if you want it to start automatically when you turn on your Mac.

### Step 2 — Enable Accessibility Permission (One-Time Setup)
1. On first launch, macOS will ask to grant Accessibility access (or click **`⌥`** in your top Menu Bar -> **`Open Accessibility Settings…`**).
2. In **System Settings -> Privacy & Security -> Accessibility**, toggle **ON** **`AltKeysLite`**.
   - *(Upgrading from `v1.0.0`? Toggle `AltKeysLite` OFF and back ON once in Accessibility.)*
   - *(If macOS also asks for **Input Monitoring**, toggle **ON** `AltKeysLite` under **Privacy & Security -> Input Monitoring** as well.)*
3. No restart needed — within 1 second, click **`⌥`** in your top Menu Bar and you will see: **`AltKeysLite — Active ✓`**.

---

## Supported Excel Ribbon Tabs

Tap **`Option (⌥)`** (or hold `Option` + the tab letter) inside Microsoft Excel:

- **`Alt + H`** — **Home** *(Paste Special, Font/Fill/Borders, Alignment, Merge & Center, Number Formatting, Conditional Formatting, Insert/Delete/Format Rows & Columns + Dynamic Table Rows/Cols, AutoSum, Clear, Sort & Filter, Find & Select + all compact `ZL/ZF/ZA/ZN/ZC/ZE` groups)*
- **`Alt + N`** — **Insert** *(PivotTable, Recommended PivotTables, Tables, Illustrations/Pictures/Shapes/Icons, Charts, Sparklines, Links, Comments/Notes, Text Box, Header & Footer, Equation/Symbol + all compact `ZB/ZI/ZT/ZS` groups)*
- **`Alt + JI`** — **Draw** *(Select, Draw Tools, Eraser, Add Pen/Highlighter/Pencil)*
- **`Alt + P`** — **Page Layout** *(Themes, Colors/Fonts, Margins, Orientation, Size, Print Area, Breaks, Background, Print Titles, Scale to Fit, Sheet Options + all compact `ZT/ZC/ZO` groups)*
- **`Alt + M`** — **Formulas** *(Insert Function, AutoSum, Recently Used, Financial, Logical, Text, Date & Time, Lookup & Reference, Math & Trig, More Functions, Name Manager/Define Name, Formula Auditing, Watch Window, Calculation Options + all compact `ZL/ZN/ZF` groups)*
- **`Alt + A`** — **Data** *(Get Data / Power Query, Refresh All, Sort & Filter, Text to Columns, Flash Fill, Remove Duplicates, Data Validation, Consolidate, What-If Analysis, Group / Ungroup / Subtotal + all compact `ZS/ZD/ZO` groups)*
- **`Alt + R`** — **Review** *(Check Spelling, Thesaurus, Workbook Statistics, Check Accessibility, Translate, Comments / Notes, Protect Sheet & Workbook, Hide Ink + all compact `ZP/ZA/ZC/Z2/ZH/ZR/ZI` groups)*
- **`Alt + W`** — **View** *(Normal / Page Break Preview / Page Layout, Custom Views, Show Gridlines/Headings/Formula Bar/Focus Cell, Zoom / 100% / Zoom to Selection, New Window, Arrange All, Freeze Panes, Split, Hide/Unhide, Dynamic Switch Windows, Macros — adapts automatically between compact `Z1/ZV/ZS/ZZ/ZW/ZM` and ultra-wide expanded ribbons)*
- **`Alt + U`** — **Automate** *(New Script, View Scripts, Flow Templates)*

Press **`Esc`** anytime (or click anywhere with the mouse) to dismiss KeyTip badges. To quit the app, click **`⌥`** in the top Menu Bar -> **`Quit AltKeysLite`**.

---

## Security, Privacy & Transparency (100% Offline)

Because macOS displays a standard warning for every Accessibility / keyboard shortcut utility (*"Apps with this access can monitor your keyboard..."*), `AltKeysLite` is designed to be **100% auditable in a single Swift file ([`AltKeysLite.swift`](./AltKeysLite.swift))**:

1. **100% Offline — Zero Network Code**: Imports only Apple's `Cocoa` and `ApplicationServices` frameworks. Contains **zero** networking, `URLSession`, HTTP/socket calls, analytics, or telemetry. It cannot connect to the internet.
2. **Zero Disk Logging**: Never writes, records, or saves keystrokes, clipboard contents, screenshots, or workbook data anywhere on disk.
3. **Inactive Outside Excel & PowerPoint**: The very first guard in the event callback checks `NSWorkspace.shared.frontmostApplication`. Whenever any other app (browser, banking, chat, Notes, Finder) is active, keyboard events are returned untouched immediately without reading which key was pressed.
4. **Official Public Apple APIs Only**: Built exclusively on Apple's public `NSStatusBar`, `CGEventTap`, and `AXUIElement` Accessibility APIs — it never modifies macOS system files or Microsoft Excel application files.

---

## Build From Source Yourself (Optional)

If you prefer to compile the app directly from the open-source Swift code on your own Mac (requires Xcode Command Line Tools: `xcode-select --install`):

```bash
swiftc -O AltKeysLite.swift -o AltKeysLite
./AltKeysLite
```

---

## License

Released under the [MIT License](./LICENSE).
