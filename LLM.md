# LLM.md – Context for AI assistants

## What this is
A VSTO PowerPoint add-in (C# 7.3, .NET Framework 4.8). It uses Ribbon XML (not the Ribbon Designer). Namespace: `RibCaio03`.

## Key files
- `RibCaio03/Ribbon1.xml`: the ribbon UI. It is an embedded resource whose name must stay `RibCaio03.Ribbon1.xml`.
- `RibCaio03/Ribbon1.cs`: `[ComVisible(true)] class Ribbon1 : IRibbonExtensibility`. All callbacks are here.
- `RibCaio03/ThisAddIn.cs`: returns `new Ribbon1()` from `CreateRibbonExtensibilityObject`. Its own `GetCustomUI` is unused leftover code.
- `RibCaio03/Shortcuts/FontColorShortcuts.cs`: contains only the static `IsForegroundWindow(int hwnd)`.
- `RibCaio03.Tests/`: an SDK-style MSTest project targeting net48. It references the add-in and the Office Core COM interop library (`EmbedInteropTypes=true`).

## Invariants (the tests check these)
1. Every `onAction`, `getImage`, `getEnabled` and `onLoad` value in the XML must match a **public instance** method on `Ribbon1` that takes exactly one parameter.
   - `onAction` must return `void`, `getImage` must return `object`, and `getEnabled` must return `bool`.
2. Font buttons: `tag` is an index from 0 to 5 into `accentButtonIds` and `accentThemeColors` (these must stay in the same order). `accentButtonIds[tag]` must equal the button `id`.
3. Align buttons: `tag` must be one of `Top`, `Bottom`, `Left`, `Right`, `Center`, `Middle`, `Horizontal` or `Vertical`. These are the values handled in the `switch` inside `TryApplyAlignment`.
4. Custom control ids must be unique. Every custom button needs a `label`. Align buttons need a `screentip` that includes a unique `(shortcut)`.
5. The arrays `accentButtonIds`, `accentThemeColors` and `accentImages` must all have length 6.

## Runtime notes
- `Ribbon_Load` starts a 500 ms WinForms `Timer` that calls `RefreshAccentImages` → `ReadAccentColors`. It reads the theme colors from the active slide's master.
- `COMException` errors are swallowed during refresh, because PowerPoint can be busy. The refresh retries on the next tick.
- Office RGB values are `0x00BBGGRR`. `CreateAccentImage` converts them to `System.Drawing.Color` and returns an `IPictureDisp` through an `AxHost` subclass.
- Release old images with `Marshal.ReleaseComObject` (`ReleaseAccentImage`).
- `AccentShutdown` stops the timer, releases the images and unhooks events.
- Font colors are set through `TextRange2.Font.Fill.ForeColor.ObjectThemeColor`, so the theme link is kept. Never assign a fixed RGB value.
- Shape traversal is recursive: groups → `GroupItems`, tables → each `Cell(r,c).Shape`, otherwise `TextFrame2.TextRange`.

## Shortcuts
- `FontColorShortcuts` installs a `WH_KEYBOARD` hook on the UI thread. Its mapping methods translate keys and modifiers to alignment tags, table commands, and font color indexes.
- `Ribbon_Load` connects the corresponding shortcut handlers. The hook is disposed in `AccentShutdown`.
- If you change a shortcut, update its mapping and the screentip in the XML.

## Known gaps / TODO
- Remove

## Guidelines for changes
- Keep C# 7.3 syntax. Do not use nullable reference types or newer C# features.
- When you add a ribbon button, add the XML entry, add a public callback with an `IRibbonControl` parameter, and add tests (see TEST.md).
- Tests that call PowerPoint (`Globals.ThisAddIn`) can't run without Office. Put that logic in pure helper methods so it can be tested.
- Run: `dotnet test RibCaio03.Tests\RibCaio03.Tests.csproj -c Release`.
