using System.Reflection;
using System.Windows.Forms;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using RibCaio03.Shortcuts;

namespace RibCaio03.Tests
{
    [TestClass]
    public class FixesTests
    {
        [DataTestMethod]
        [DataRow(Keys.Up, true, true, false, "Top")]
        [DataRow(Keys.Down, true, true, false, "Bottom")]
        [DataRow(Keys.Left, true, true, false, "Left")]
        [DataRow(Keys.Right, true, true, false, "Right")]
        [DataRow(Keys.Down, true, false, true, "Center")]
        [DataRow(Keys.Up, true, false, true, "Middle")]
        [DataRow(Keys.Right, false, true, true, "Horizontal")]
        [DataRow(Keys.Left, false, true, true, "Vertical")]
        public void GetAlignmentAction_MapsAdvertisedShortcuts(Keys key, bool ctrl, bool shift, bool alt, string expected)
        {
            Assert.AreEqual(expected, FontColorShortcuts.GetAlignmentAction(key, ctrl, shift, alt));
        }

        [DataTestMethod]
        [DataRow(Keys.Up, false, false, false)]
        [DataRow(Keys.Up, true, false, false)]
        [DataRow(Keys.Up, true, true, true)]
        [DataRow(Keys.A, true, true, false)]
        [DataRow(Keys.Left, true, false, true)]
        [DataRow(Keys.Up, false, true, true)]
        public void GetAlignmentAction_ReturnsNullForOtherCombinations(Keys key, bool ctrl, bool shift, bool alt)
        {
            Assert.IsNull(FontColorShortcuts.GetAlignmentAction(key, ctrl, shift, alt));
        }

        [DataTestMethod]
        [DataRow(Keys.Up, "TableInsertRowsAbove")]
        [DataRow(Keys.Down, "TableInsertRowsBelow")]
        [DataRow(Keys.Left, "TableInsertColumnsLeft")]
        [DataRow(Keys.Right, "TableInsertColumnsRight")]
        [DataRow(Keys.R, "TableDeleteRows")]
        [DataRow(Keys.C, "TableDeleteColumns")]
        public void GetTableCommand_MapsAdvertisedShortcuts(Keys key, string expected)
        {
            Assert.AreEqual(expected, FontColorShortcuts.GetTableCommand(key, true, true, true));
        }

        [DataTestMethod]
        [DataRow(Keys.Up, false, true, true)]
        [DataRow(Keys.Up, true, false, true)]
        [DataRow(Keys.Up, true, true, false)]
        [DataRow(Keys.R, false, false, false)]
        [DataRow(Keys.A, true, true, true)]
        public void GetTableCommand_ReturnsNullForOtherCombinations(Keys key, bool ctrl, bool shift, bool alt)
        {
            Assert.IsNull(FontColorShortcuts.GetTableCommand(key, ctrl, shift, alt));
        }

        [DataTestMethod]
        [DataRow(Keys.D1, 4)]
        [DataRow(Keys.D2, 5)]
        [DataRow(Keys.D3, 0)]
        [DataRow(Keys.D4, 1)]
        [DataRow(Keys.D5, 2)]
        [DataRow(Keys.D6, 3)]
        public void GetFontColorIndex_MapsNumberRowShortcuts(Keys key, int expected)
        {
            Assert.AreEqual(expected, FontColorShortcuts.GetFontColorIndex(key, true, true, false));
        }

        [DataTestMethod]
        [DataRow(Keys.D1, false, true, false)]
        [DataRow(Keys.D1, true, false, false)]
        [DataRow(Keys.D1, true, true, true)]
        [DataRow(Keys.D7, true, true, false)]
        [DataRow(Keys.NumPad1, true, true, false)]
        [DataRow(Keys.Up, true, true, false)]
        public void GetFontColorIndex_ReturnsNullForOtherCombinations(Keys key, bool ctrl, bool shift, bool alt)
        {
            Assert.IsNull(FontColorShortcuts.GetFontColorIndex(key, ctrl, shift, alt));
        }

        [TestMethod]
        public void Hook_InstallsAndDisposesCleanly()
        {
            var shortcuts = new FontColorShortcuts();
            Assert.IsTrue(shortcuts.IsHooked);
            shortcuts.Dispose();
            Assert.IsFalse(shortcuts.IsHooked);
            shortcuts.Dispose();
        }

        private static float[] Bounds(float w, float h) =>
            (float[])typeof(RibCaio03.Ribbon1)
                .GetMethod("GetPasteBounds", BindingFlags.NonPublic | BindingFlags.Static)
                .Invoke(null, new object[] { w, h });

        [DataTestMethod]
        [DataRow(960f, 540f)]
        [DataRow(720f, 540f)]
        public void GetPasteBounds_CentresWithinSlide(float w, float h)
        {
            var b = Bounds(w, h);
            Assert.AreEqual(w * 0.8f, b[2], 0.01);
            Assert.AreEqual(50f, b[3], 0.01);
            Assert.AreEqual(w, b[0] * 2 + b[2], 0.01);
            Assert.AreEqual(h, b[1] * 2 + b[3], 0.01);
        }

        [TestMethod]
        public void GetPasteBounds_NeverNegative()
        {
            var b = Bounds(0f, 10f);
            Assert.IsTrue(b[0] >= 0 && b[1] >= 0 && b[2] > 0);
        }
    }
}
