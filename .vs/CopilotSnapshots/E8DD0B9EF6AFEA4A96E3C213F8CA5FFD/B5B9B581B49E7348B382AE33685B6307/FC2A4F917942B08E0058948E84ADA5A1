using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using RibCaio03;
using RibCaio03.Shortcuts; // Add this if FontColorShortcuts is in this namespace

// TODO:  Follow these steps to enable the Ribbon (XML) item:

// 1: Copy the following code block into the ThisAddin, ThisWorkbook, or ThisDocument class.

//  protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
//  {
//      return new Ribbon1();
//  }

// 2. Create callback methods in the "Ribbon Callbacks" region of this class to handle user
//    actions, such as clicking a button. Note: if you have exported this Ribbon from the Ribbon designer,
//    move your code from the event handlers to the callback methods and modify the code to work with the
//    Ribbon extensibility (RibbonX) programming model.

// 3. Assign attributes to the control tags in the Ribbon XML file to identify the appropriate callback methods in your code.  

// For more information, see the Ribbon XML documentation in the Visual Studio Tools for Office Help.


namespace RibCaio03
{
    [ComVisible(true)]
    public class Ribbon1 : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI ribbon;
        private FontColorShortcuts fontColorShortcuts;

        public Ribbon1()
        {
        }

        #region IRibbonExtensibility Members

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("RibCaio03.Ribbon1.xml");
        }

        #endregion

        #region Ribbon Callbacks
        //Create callback methods here. For more information about adding callback methods, visit https://go.microsoft.com/fwlink/?LinkID=271226

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            this.ribbon = ribbonUI;

            if (accentTimer == null)
            {
                accentTimer = new Timer();
                accentTimer.Interval = 500;
                accentTimer.Tick += AccentTimer_Tick;
                Globals.ThisAddIn.Shutdown += AccentShutdown;

                RefreshAccentImages();
                accentTimer.Start();
            }

            if (fontColorShortcuts == null)
            {
                try
                {
                    fontColorShortcuts = new FontColorShortcuts();
                    fontColorShortcuts.AlignmentRequested = TryApplyAlignmentShortcut;
                    fontColorShortcuts.TableCommandRequested = TryApplyTableShortcut;
                    fontColorShortcuts.FontColorRequested = TryApplyFontShortcut;
                }
                catch (System.ComponentModel.Win32Exception exception)
                {
                    MessageBox.Show(
                        "Unable to enable font-color and alignment shortcuts.\r\n" +
                        exception.Message,
                        "Add-in Shortcuts",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                }
            }
        }
        public void OnWrapClick(Office.IRibbonControl control)
        {
            ApplyToSelectedTextShapes("Wrap Text", shape =>
                shape.TextFrame.WordWrap = Office.MsoTriState.msoTrue);
        }

        public void OnZeroTextMarginClick(Office.IRibbonControl control)
        {
            ApplyToSelectedTextShapes("Zero Text Margin", shape =>
            {
                shape.TextFrame.MarginBottom = 0;
                shape.TextFrame.MarginLeft = 0;
                shape.TextFrame.MarginRight = 0;
                shape.TextFrame.MarginTop = 0;
            });
        }

        private static void ApplyToSelectedTextShapes(string caption, Action<PowerPoint.Shape> action)
        {
            try
            {
                var application = Globals.ThisAddIn.Application;
                if (application.Presentations.Count == 0 || application.ActiveWindow == null)
                {
                    return;
                }

                var selection = application.ActiveWindow.Selection;
                PowerPoint.ShapeRange shapes;

                if (selection.Type == PowerPoint.PpSelectionType.ppSelectionShapes ||
                    selection.Type == PowerPoint.PpSelectionType.ppSelectionText)
                {
                    shapes = selection.HasChildShapeRange
                        ? selection.ChildShapeRange
                        : selection.ShapeRange;
                }
                else
                {
                    return;
                }

                foreach (PowerPoint.Shape shape in shapes)
                {
                    ForEachTextShape(shape, action);
                }
            }
            catch (COMException exception)
            {
                MessageBox.Show(
                    "Unable to update the selected objects.\r\n" + exception.Message,
                    caption,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private static void ForEachTextShape(PowerPoint.Shape shape, Action<PowerPoint.Shape> action)
        {
            if (shape.Type == Office.MsoShapeType.msoGroup)
            {
                for (int i = 1; i <= shape.GroupItems.Count; i++)
                {
                    ForEachTextShape(shape.GroupItems[i], action);
                }

                return;
            }

            if (shape.HasTable == Office.MsoTriState.msoTrue)
            {
                var table = shape.Table;

                for (int row = 1; row <= table.Rows.Count; row++)
                {
                    for (int column = 1; column <= table.Columns.Count; column++)
                    {
                        ForEachTextShape(table.Cell(row, column).Shape, action);
                    }
                }

                return;
            }

            if (shape.HasTextFrame == Office.MsoTriState.msoTrue &&
                shape.TextFrame.HasText == Office.MsoTriState.msoTrue)
            {
                action(shape);
            }
        }

        public void OnSmartPasterClick(Office.IRibbonControl control)
        {
            var pptApp = Globals.ThisAddIn.Application;

            try
            {
                string text = Clipboard.ContainsText() ? Clipboard.GetText() : null;

                if (!string.IsNullOrEmpty(text) &&
                    pptApp.Presentations.Count > 0 &&
                    pptApp.ActiveWindow != null)
                {
                    var window = pptApp.ActiveWindow;

                    if (window.Selection.Type == PowerPoint.PpSelectionType.ppSelectionText)
                    {
                        window.Selection.TextRange.Text = text;
                        return;
                    }

                    var slide = GetActiveSlide(window);
                    if (slide != null)
                    {
                        var setup = window.Presentation.PageSetup;
                        var bounds = GetPasteBounds(setup.SlideWidth, setup.SlideHeight);
                        var shape = slide.Shapes.AddTextbox(
                            Office.MsoTextOrientation.msoTextOrientationHorizontal,
                            bounds[0], bounds[1], bounds[2], bounds[3]);
                        shape.TextFrame.TextRange.Text = text;
                        shape.Select();
                        return;
                    }
                }

                // Fallback: regular paste
                pptApp.CommandBars.ExecuteMso("Paste");
            }
            catch (Exception exception) when (exception is COMException || exception is ExternalException)
            {
                MessageBox.Show(
                    "Unable to paste.\r\n" + exception.Message,
                    "Smart Paster",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private static PowerPoint.Slide GetActiveSlide(PowerPoint.DocumentWindow window)
        {
            try
            {
                return window.View.Slide as PowerPoint.Slide;
            }
            catch (COMException)
            {
                // Views such as Slide Sorter or Outline have no single active slide.
                return null;
            }
        }

        /// <summary>
        /// Returns { left, top, width, height } for a pasted text box: 80% of the
        /// slide width, centred horizontally and vertically.
        /// </summary>
        internal static float[] GetPasteBounds(float slideWidth, float slideHeight)
        {
            const float height = 50f;
            float width = Math.Max(slideWidth * 0.8f, 1f);
            float left = Math.Max((slideWidth - width) / 2f, 0f);
            float top = Math.Max((slideHeight - height) / 2f, 0f);
            return new[] { left, top, width, height };
        }

        private readonly string[] accentButtonIds =
        {
            "btnFontAccent1",
            "btnFontAccent2",
            "btnFontAccent3",
            "btnFontAccent4",
            "btnFontBackground1",
            "btnFontText1"
        };

        private readonly Office.MsoThemeColorIndex[] accentThemeColors =
        {
            Office.MsoThemeColorIndex.msoThemeColorAccent1,
            Office.MsoThemeColorIndex.msoThemeColorAccent2,
            Office.MsoThemeColorIndex.msoThemeColorAccent3,
            Office.MsoThemeColorIndex.msoThemeColorAccent4,
            Office.MsoThemeColorIndex.msoThemeColorLight1,
            Office.MsoThemeColorIndex.msoThemeColorDark1
        };

        private readonly object[] accentImages = new object[6];
        private int[] accentRgb;
        private Timer accentTimer;

        public object GetAccentImage(Office.IRibbonControl control)
        {
            return accentImages[int.Parse(control.Tag)];
        }

        public bool GetAccentEnabled(Office.IRibbonControl control)
        {
            return accentRgb != null;
        }

        public void OnAccentFontClick(Office.IRibbonControl control)
        {
            ApplyAccentFontColor(int.Parse(control.Tag));
        }

        private bool TryApplyFontShortcut(int colorIndex)
        {
            var application = Globals.ThisAddIn.Application;

            if (application.Presentations.Count == 0)
            {
                return false;
            }

            var window = application.ActiveWindow;

            // Ignore shortcuts when another window, such as a dialog
            // or slide show, is in the foreground.
            if (window == null ||
                !FontColorShortcuts.IsForegroundWindow(window.HWND))
            {
                return false;
            }

            return ApplyAccentFontColor(colorIndex);
        }

        private bool ApplyAccentFontColor(int colorIndex)
        {
            var window = Globals.ThisAddIn.Application.ActiveWindow;
            if (window == null)
            {
                return false;
            }

            var selection = window.Selection;
            var themeColor = accentThemeColors[colorIndex];

            if (selection.Type == PowerPoint.PpSelectionType.ppSelectionText)
            {
                ApplyThemeFontColor(selection.TextRange2, themeColor);
                return true;
            }

            if (selection.Type == PowerPoint.PpSelectionType.ppSelectionShapes)
            {
                var shapes = selection.HasChildShapeRange
                    ? selection.ChildShapeRange
                    : selection.ShapeRange;

                foreach (PowerPoint.Shape shape in shapes)
                {
                    ApplyThemeFontColorToShape(shape, themeColor);
                }

                return true;
            }

            return false;
        }

        private static void ApplyThemeFontColor(
            Office.TextRange2 textRange,
            Office.MsoThemeColorIndex themeColor)
        {
            var fill = textRange.Font.Fill;
            fill.Solid();

            // Preserve the theme association rather than assigning a fixed RGB value.
            fill.ForeColor.ObjectThemeColor = themeColor;
            fill.ForeColor.TintAndShade = 0;
        }

        private static void ApplyThemeFontColorToShape(
            PowerPoint.Shape shape,
            Office.MsoThemeColorIndex themeColor)
        {
            if (shape.Type == Office.MsoShapeType.msoGroup)
            {
                for (int i = 1; i <= shape.GroupItems.Count; i++)
                {
                    ApplyThemeFontColorToShape(shape.GroupItems[i], themeColor);
                }

                return;
            }

            if (shape.HasTable == Office.MsoTriState.msoTrue)
            {
                var table = shape.Table;

                for (int row = 1; row <= table.Rows.Count; row++)
                {
                    for (int column = 1; column <= table.Columns.Count; column++)
                    {
                        ApplyThemeFontColorToShape(
                            table.Cell(row, column).Shape, themeColor);
                    }
                }

                return;
            }

            if (shape.HasTextFrame == Office.MsoTriState.msoTrue &&
                shape.TextFrame2.HasText == Office.MsoTriState.msoTrue)
            {
                ApplyThemeFontColor(shape.TextFrame2.TextRange, themeColor);
            }
        }

        private void AccentTimer_Tick(object sender, EventArgs e)
        {
            RefreshAccentImages();
        }

        private int[] ReadAccentColors()
        {
            var application = Globals.ThisAddIn.Application;

            if (application.Presentations.Count == 0)
            {
                return null;
            }

            var window = application.ActiveWindow;
            if (window == null)
            {
                return null;
            }

            var slide = window.View.Slide as PowerPoint.Slide;
            if (slide == null)
            {
                return null;
            }

            var scheme = slide.Design.SlideMaster.Theme.ThemeColorScheme;
            var colors = new int[accentThemeColors.Length];

            for (int i = 0; i < colors.Length; i++)
            {
                colors[i] = scheme.Colors((Office.MsoThemeColorSchemeIndex)accentThemeColors[i]).RGB;
            }

            return colors;
        }

        private void RefreshAccentImages()
        {
            int[] colors;

            try
            {
                colors = ReadAccentColors();
            }
            catch (COMException)
            {
                // PowerPoint can temporarily reject calls while changing views
                // or displaying a modal dialog. Retry on the next timer tick.
                return;
            }

            if (colors == null && accentRgb == null)
            {
                return;
            }

            if (colors != null && accentRgb != null &&
                colors.SequenceEqual(accentRgb))
            {
                return;
            }

            accentRgb = colors;

            for (int i = 0; i < accentImages.Length; i++)
            {
                var previousImage = accentImages[i];

                accentImages[i] = colors == null
                    ? null
                    : CreateAccentImage(colors[i]);

                ribbon.InvalidateControl(accentButtonIds[i]);
                ReleaseAccentImage(previousImage);
            }
        }

        private static object CreateAccentImage(int officeRgb)
        {
            // Office RGB uses 0x00BBGGRR.
            var color = Color.FromArgb(
                officeRgb & 0xFF,
                (officeRgb >> 8) & 0xFF,
                (officeRgb >> 16) & 0xFF);

            using (var bitmap = new Bitmap(16, 16))
            {
                using (var graphics = Graphics.FromImage(bitmap))
                using (var border = new Pen(Color.FromArgb(
                    color.R / 2, color.G / 2, color.B / 2)))
                {
                    graphics.Clear(color);
                    graphics.DrawRectangle(border, 0, 0, 15, 15);
                }

                return RibbonPictureConverter.Convert(bitmap);
            }
        }

        private static void ReleaseAccentImage(object image)
        {
            if (image != null && Marshal.IsComObject(image))
            {
                Marshal.ReleaseComObject(image);
            }
        }

        private void AccentShutdown(object sender, EventArgs e)
        {

            if (accentTimer != null)
            {
                accentTimer.Stop();
                accentTimer.Tick -= AccentTimer_Tick;
                accentTimer.Dispose();
                accentTimer = null;
            }

            Globals.ThisAddIn.Shutdown -= AccentShutdown;

            if (fontColorShortcuts != null)
            {
                fontColorShortcuts.Dispose();
                fontColorShortcuts = null;
            }

            for (int i = 0; i < accentImages.Length; i++)
            {
                ReleaseAccentImage(accentImages[i]);
                accentImages[i] = null;
            }

            ribbon = null;
        }

        private sealed class RibbonPictureConverter : AxHost
        {
            private RibbonPictureConverter()
                : base(string.Empty)
            {
            }

            public static object Convert(Image image)
            {
                return GetIPictureDispFromPicture(image);
            }
        }

        #endregion

        #region Helpers

        private static string GetResourceText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            for (int i = 0; i < resourceNames.Length; ++i)
            {
                if (string.Compare(resourceName, resourceNames[i], StringComparison.OrdinalIgnoreCase) == 0)
                {
                    using (StreamReader resourceReader = new StreamReader(asm.GetManifestResourceStream(resourceNames[i])))
                    {
                        if (resourceReader != null)
                        {
                            return resourceReader.ReadToEnd();
                        }
                    }
                }
            }
            return null;
        }

        #endregion

        public void OnAlignmentClick(Office.IRibbonControl control)
        {
            try
            {
                if (!TryApplyAlignment(control.Tag))
                {
                    MessageBox.Show(
                        "Select at least two objects to align, or three objects " +
                        "to distribute.\r\n" +
                        "Press Esc first if you are editing text, then select " +
                        "the object borders.",
                        "Align Objects",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
            }
            catch (COMException exception)
            {
                MessageBox.Show(
                    "Unable to align or distribute the selected objects.\r\n" +
                    exception.Message,
                    "Align Objects",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private bool TryApplyAlignmentShortcut(string action)
        {
            var application = Globals.ThisAddIn.Application;

            if (application.Presentations.Count == 0)
            {
                return false;
            }

            var window = application.ActiveWindow;

            if (window == null ||
                !FontColorShortcuts.IsForegroundWindow(window.HWND))
            {
                return false;
            }

            return TryApplyAlignment(action);
        }

        private bool TryApplyTableShortcut(string command)
        {
            var application = Globals.ThisAddIn.Application;

            if (application.Presentations.Count == 0)
            {
                return false;
            }

            var window = application.ActiveWindow;
            if (window == null ||
                !FontColorShortcuts.IsForegroundWindow(window.HWND) ||
                !application.CommandBars.GetEnabledMso(command))
            {
                return false;
            }

            application.CommandBars.ExecuteMso(command);
            return true;
        }

        private bool TryApplyAlignment(string action)
        {
            var application = Globals.ThisAddIn.Application;

            if (application.Presentations.Count == 0)
            {
                return false;
            }

            var window = application.ActiveWindow;
            if (window == null)
            {
                return false;
            }

            var selection = window.Selection;

            if (selection.Type != PowerPoint.PpSelectionType.ppSelectionShapes)
            {
                return false;
            }

            var shapes = selection.HasChildShapeRange
                ? selection.ChildShapeRange
                : selection.ShapeRange;

            bool distributing = action == "Horizontal" || action == "Vertical";

            // Align relative to selected objects, not relative to the slide.
            if (shapes.Count < (distributing ? 3 : 2))
            {
                return false;
            }

            switch (action)
            {
                case "Top":
                    shapes.Align(
                        Office.MsoAlignCmd.msoAlignTops,
                        Office.MsoTriState.msoFalse);
                    break;

                case "Bottom":
                    shapes.Align(
                        Office.MsoAlignCmd.msoAlignBottoms,
                        Office.MsoTriState.msoFalse);
                    break;

                case "Left":
                    shapes.Align(
                        Office.MsoAlignCmd.msoAlignLefts,
                        Office.MsoTriState.msoFalse);
                    break;

                case "Right":
                    shapes.Align(
                        Office.MsoAlignCmd.msoAlignRights,
                        Office.MsoTriState.msoFalse);
                    break;

                case "Center":
                    shapes.Align(
                        Office.MsoAlignCmd.msoAlignCenters,
                        Office.MsoTriState.msoFalse);
                    break;

                case "Middle":
                    shapes.Align(
                        Office.MsoAlignCmd.msoAlignMiddles,
                        Office.MsoTriState.msoFalse);
                    break;

                case "Horizontal":
                    shapes.Distribute(
                        Office.MsoDistributeCmd.msoDistributeHorizontally,
                        Office.MsoTriState.msoFalse);
                    break;

                case "Vertical":
                    shapes.Distribute(
                        Office.MsoDistributeCmd.msoDistributeVertically,
                        Office.MsoTriState.msoFalse);
                    break;

                default:
                    return false;
            }

            return true;
        }
    }
}
