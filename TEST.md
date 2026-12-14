# TEST.md – Test suite

## Running
```powershell
dotnet build RibCaio03.sln -c Release
dotnet test RibCaio03.Tests\RibCaio03.Tests.csproj -c Release --no-build
```
Current status: **99 tests, all passing**.

### `FixesTests`
- Each advertised shortcut maps to the correct alignment tag, and other key combinations return null.
- The keyboard hook installs and can be disposed more than once.
- `GetPasteBounds` centres the text box at 80% of the slide width and never returns negative values.

Requirements: Windows, .NET Framework 4.8, and Office installed (the add-in references the Office/PowerPoint primary interop assemblies). The tests **do not** start PowerPoint.

## Test classes

### `Ribbon1LogicTests`: internal state and helpers
- The constructor does not throw. `Ribbon1` has `[ComVisible(true)]`.
- The accent arrays have 6 entries each, in the expected order (ids and theme colors).
- `GetAccentEnabled` returns false and all `accentImages` are null until colors are read.
- `CreateAccentImage` returns a picture for several RGB values. `ReleaseAccentImage` accepts null and non-COM objects.
- `GetResourceText` ignores case and returns null for unknown resources.
- `FontColorShortcuts.IsForegroundWindow` returns false for handle 0 and handle -1.

### `RibbonXmlTests`: Ribbon XML structure
- The XML is embedded and well formed, uses the 2009/07 namespace, has `onLoad=Ribbon_Load`, and extends `TabHome`.
- It has the expected groups. Custom ids are unique.
- Every callback exists as a public method with one parameter and the correct return type.
- Font button tags are 0–5, unique, and in the same order as `accentButtonIds`. They use dynamic image and enabled callbacks.
- Align button tags match the supported actions and have screentips. Every custom button has a label.
- `GetCustomUI` returns the embedded XML.

### `RibbonContractTests`: detailed contract checks
- **Layout:** `CustomGroup` comes after `GroupClipboard` and contains the expected built-in `idMso` controls in order. All labels are hidden. The font group has 2 vertical columns of 3 buttons.
- **Per-button data rows:** For Smart Paster, Wrap and Zero Margin, checks the `onAction` and `imageMso`. For the font buttons, checks the tag, label and screentip. For the align buttons, checks the tag, imageMso, `onAction` and the shortcut in the screentip. Shortcuts must be unique.
- **Signatures:** Every control callback takes `IRibbonControl`. `Ribbon_Load` takes `IRibbonUI`. `Ribbon1` implements `IRibbonExtensibility`. `GetCustomUI` ignores the ribbon id (null, empty or unknown).
- **Private helpers:** `TryApplyAlignment`, `TryApplyAlignmentShortcut`, `ApplyAccentFontColor` and `TryApplyFontShortcut` exist and return `bool`. The timer and `accentRgb` are null before load. Image arrays are not shared between instances. `CreateAccentImage` returns a new object on each call and accepts out-of-range ints.
- **FontColorShortcuts:** The class can be constructed. `IsForegroundWindow` returns true for the real foreground handle (reports *Inconclusive* if there is no foreground window).

## What is NOT covered by automated tests (manual checklist)
These need a live PowerPoint (`Globals.ThisAddIn.Application`). Test them by pressing F5:

| # | Scenario | Expected |
|---|---|---|
| 1 | Select 2+ text boxes → Wrap Text | Word wrap is turned on |
| 2 | Select text boxes → Zero Text Margin | All margins are 0 |
| A new centred text box contains the text and is selected |
| 4 | Copy text, cursor inside a text box → Smart Paster | The selection is replaced with plain text |
| 5 | Copy an image → Smart Paster | Normal paste happens |
| 6 | Select text → Accent 1 | The text color is Accent 1 (theme-linked) |
| 7 | Select a group or table → Accent 2 | All text inside changes color |
| 8 | Change the theme (Design tab) | Swatch icons update within about 0.5 s |
| 9 | Close all presentations | Font buttons become disabled |
| 10 | Select 1 shape → Align Up | An info message is shown |
| 11 | Select 2 shapes → Align Left / Right / Center / Middle / Top / Bottom | Shapes align to each other |
| 12 | Select 2 shapes → Dist Horiz | An info message is shown (3 shapes needed) |
| 13 | Select 3 shapes → Dist Horiz / Vertical | Shapes are distributed evenly |
| 14 | Close PowerPoint | No errors. The timer is disposed. |

## Adding tests
- Pure or static logic: call private members through reflection (`BindingFlags.NonPublic`), as the existing tests do.
- New ribbon controls: add a `DataRow` to the matching test in `RibbonContractTests`. The generic callback-existence test in `RibbonXmlTests` covers them automatically.
- Test project config: SDK-style, `net48`, `LangVersion 7.3`, MSTest 3.4.3. It has a `COMReference` to `Microsoft.Office.Core` (embedded) so that `IRibbonControl` resolves.
