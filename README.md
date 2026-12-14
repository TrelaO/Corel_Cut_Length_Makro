# Cut length – macro for CorelDRAW 2021

[Wersja polska](README.pl.md)

A VBA macro for quoting plasma cutting jobs. It calculates the **total length of all lines** in a drawing and the **number of pierces** (separate contours).

The code (names, comments) and the on-screen messages are in Polish, because the macro is used by a Polish-speaking user. This README explains everything in English.

## Repository contents

| File | Description |
|---|---|
| `DlugoscLinii.bas` | The macro source (VBA module) to import into CorelDRAW |
| `README.md` | This guide (EN) |
| `README.pl.md` | Polish guide |
| `.gitattributes` | Keeps Windows line endings (CRLF) in the `.bas` file; importing may fail without them |

## What it measures

- curves, lines, rectangles, ellipses, polygons, etc. (no need to convert them to curves first),
- objects inside groups and PowerClips,
- number of pierces: every separate contour (e.g. a hole in the sheet) counts as one pierce,
- **text**: no need to convert it. The macro makes a temporary copy, converts it to curves, measures it and deletes it; the original text is left untouched.

**Duplicate lines** (identical lines lying on top of each other, e.g. after a DXF import or a double paste) are detected and **excluded** from the total. The macro reports how many it found and their length, so the drawing can be cleaned up.

**Skipped:** bitmaps, OLE objects and guidelines.

The result is shown in a message box in **mm, cm and m**, regardless of the document's units.

## Installation

### 1. Make sure VBA is installed
In CorelDRAW press **Alt+F11**. If the Visual Basic editor opens, go to step 2.

If nothing happens, VBA is not installed:
**Control Panel → Programs and Features → CorelDRAW Graphics Suite 2021 → Change/Modify → Modify**, then enable **Visual Basic for Applications** (usually under *Utilities*).

### 2. Import the macro
1. In CorelDRAW press **Alt+F11** to open the VBA editor.
2. In the *Project* pane on the left, select **GlobalMacros (GlobalMacros.gms)**.
3. Choose **File → Import File…** and select `DlugoscLinii.bas`.
4. A module named `DlugoscLinii` should appear under GlobalMacros → Modules.
5. Save (**Ctrl+S**) and close the editor.

### 3. Add a toolbar button (optional, recommended)
1. **Tools → Options → Customization → Commands**.
2. Select **Macros** from the drop-down list.
3. Find `GlobalMacros.DlugoscLinii.PoliczDlugoscLinii` and drag it onto any toolbar.
4. You can also assign a keyboard shortcut on the *Shortcut Keys* tab.

If CorelDRAW blocks macros, check the script security settings (Tools → Scripts) and set them to medium, or mark the project as trusted.

## Usage

1. Select the drawing you want to quote.
2. Click the toolbar button, or run `PoliczDlugoscLinii` from the Scripts docker (**Alt+Shift+F11**).
3. A message box shows the total cut length and the number of pierces.

If nothing is selected, the macro asks:
- **Yes** (*Tak*): measure the current page,
- **No** (*Nie*): measure the whole document (all pages),
- **Cancel** (*Anuluj*): do nothing.

## Test after installation

| Drawing | Expected result |
|---|---|
| Rectangle 100 × 50 mm | 300 mm, 1 pierce |
| Circle, diameter 100 mm | approx. 314.16 mm, 1 pierce |
| Rectangle 100 × 50 mm with a Ø20 mm circle inside | approx. 362.83 mm, 2 pierces |
| Rectangle 100 × 50 mm copied in place (Ctrl+C, Ctrl+V) | 300 mm, 1 pierce + a note about 1 duplicate line (300 mm) |
| Any text object (not converted to curves) | non-zero length + "Teksty policzone automatycznie: 1" |

## Settings

At the top of `DlugoscLinii.bas`, in the **USTAWIENIA** (settings) section:

| Constant | Default | Meaning |
|---|---|---|
| `POMIJAJ_DUPLIKATY` | `True` | `True`: duplicate lines are excluded. `False`: everything is counted as drawn |
| `DOKLADNOSC_DUPLIKATOW` | `1` | Precision used to compare lines, in decimal places of a mm: `1` = 0.1 mm, `2` = 0.01 mm |

Save the macro in the VBA editor (Ctrl+S) after changing them.

## Caveats

- **Shared edges are not treated as duplicates.** If two parts touch along an edge and each is a separate contour, the shared edge is counted twice. Only whole contours lying on top of each other are detected.
- **Text on a locked layer** may be skipped, because it cannot be duplicated. The macro reports how many text objects were skipped; unlock the layer or convert the text to curves (Ctrl+Q).
- The macro **does not change the drawing**. Temporary text copies are deleted immediately, document units are restored and the selection is restored. A single no-op "Dlugosc ciecia" step may appear in the undo history.

## Technical notes

- The source is deliberately **pure ASCII** (no Polish diacritics) to avoid encoding problems when importing into CorelDRAW.
- The `.bas` file must use **CRLF** line endings; `.gitattributes` enforces this.
- After changing the code, the simplest update path is to remove the old module in the VBA editor (right-click → *Remove*) and import the file again.

## Main procedures (for developers)

| Procedure | Purpose |
|---|---|
| `PoliczDlugoscLinii` | Entry point: picks the scope (selection / page / document), sets units to mm, shows the result |
| `DlugoscWielu` | Sums lengths of a `ShapeRange` |
| `DlugoscObiektu` | Handles one shape by type: recurses into groups and PowerClips, skips bitmaps/guidelines |
| `DlugoscTekstu` | Duplicates a text object, converts the copy to curves, measures it and deletes it |
| `DlugoscKrzywej` | Gets the shape's `Curve` (or `DisplayCurve` for non-curve shapes) and measures each `SubPath`; each non-duplicate subpath is one pierce |
| `JestDuplikatem` | Builds a fingerprint of a subpath (length, node count, node centroid, rounded) and checks it in a `Scripting.Dictionary` |
| `ZakonczPorzadki` | Cleanup: ends the undo command group, restores units and selection |
| `PokazWynik` | Builds and shows the result message box |
