# RibCaio03 – PowerPoint productivity add-in

RibCaio03 is a VSTO add-in for PowerPoint (.NET Framework 4.8). It adds three custom groups to the **Home** tab.

## Features

### Add-in Tools (`CustomGroup`, placed after Clipboard)
| Control | Callback | Behavior |
|---|---|---|
| Smart Paster | `OnSmartPasterClick` | Pastes clipboard text as plain text. If text is being edited, it replaces the selected text. Otherwise it adds a new 400×50 text box at (100,100). If the clipboard has no text, it runs the normal `Paste` command. |
| Wrap Text | `OnWrapClick` | Turns on `WordWrap` for the selected shapes that contain text. |
| Zero Text Margin | `OnZeroTextMarginClick` | Sets all four text margins to 0 for the selected shapes that contain text. |
| Built-in commands | – | Crop, Delete Table, Delete Columns/Rows, Insert Rows Above/Below, Insert Columns Left/Right. |

### Font (`grpThemeFontColors`)
Six buttons set the font color to a **theme** color: Accent 1–4, Background 1 (Light 1) and Text 1 (Dark 1).
- The color is applied through `ObjectThemeColor`, so the text keeps following the theme if the theme changes.
- It works on a text selection or a shape selection, including groups, table cells and child shapes.
- The button icons are 16×16 swatches generated from the active slide's theme. A 500 ms timer checks the theme and updates the icons when it changes.
- The buttons are disabled when no presentation or slide is available.
- Ctrl+Shift+1 and Ctrl+Shift+2 apply Background 1 and Text 1; Ctrl+Shift+3 through Ctrl+Shift+6 apply Accent 1 through Accent 4. Use the number row.

### Align Objects (`grpAlignObjects`)
| Button | Tag | Action | Minimum number of selected shapes |
|---|---|---|---|
| Align Up | `Top` | `msoAlignTops` | 2 |
| Align Bottom | `Bottom` | `msoAlignBottoms` | 2 |
| Align Left | `Left` | `msoAlignLefts` | 2 |
| Align Right | `Right` | `msoAlignRights` | 2 |
| Align Center | `Center` | `msoAlignCenters` | 2 |
| Align Middle | `Middle` | `msoAlignMiddles` | 2 |
| Dist Horiz | `Horizontal` | `msoDistributeHorizontally` | 3 |
| Dist Vertical | `Vertical` | `msoDistributeVertically` | 3 |

Shapes are aligned to each other, not to the slide (`RelativeTo = msoFalse`). If too few shapes are selected, an information message is shown.

The keyboard shortcuts shown in the screentips (including the table commands) are handled by `FontColorShortcuts` on PowerPoint's UI thread and only react while the PowerPoint window is in the foreground.

Wrap Text and Zero Text Margin also apply inside groups and tables. Smart Paster puts new text boxes centred on the slide, 80% of the slide width.

## Project layout
```
RibCaio03/
  ThisAddIn.cs                 Add-in entry point; CreateRibbonExtensibilityObject -> Ribbon1
  Ribbon1.cs                   All ribbon callbacks and logic
  Ribbon1.xml                  Ribbon definition (embedded resource "RibCaio03.Ribbon1.xml")
  Shortcuts/FontColorShortcuts.cs  Foreground-window helper (user32 GetForegroundWindow)
RibCaio03.Tests/               MSTest project (see TEST.md)
```

## Build & run
1. Open the solution in Visual Studio with the *Office/SharePoint development* workload installed.
2. Build the solution. PowerPoint 2013 or later is required (Office interop v15+).
3. Press F5 to start PowerPoint with the add-in loaded.

## Tests
`dotnet test RibCaio03.Tests\RibCaio03.Tests.csproj -c Release` – see [TEST.md](TEST.md).
# RibbonCaio
