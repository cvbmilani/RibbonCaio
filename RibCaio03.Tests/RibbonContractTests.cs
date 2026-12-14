using System;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using RibCaio03.Shortcuts;

namespace RibCaio03.Tests
{
    /// <summary>
    /// Contract tests that verify the add-in surface (Ribbon XML, callback
    /// signatures, private helpers) without requiring a running PowerPoint.
    /// </summary>
    [TestClass]
    public class RibbonContractTests
    {
        private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/2009/07/customui";
        private static readonly Type RibbonType = typeof(RibCaio03.Ribbon1);
        private const BindingFlags PrivateInstance = BindingFlags.NonPublic | BindingFlags.Instance;
        private const BindingFlags PrivateStatic = BindingFlags.NonPublic | BindingFlags.Static;

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        private static XDocument LoadRibbon() =>
            XDocument.Parse(new RibCaio03.Ribbon1().GetCustomUI("Microsoft.PowerPoint.Presentation"));

        private static XElement Button(string id) =>
            LoadRibbon().Descendants(Ns + "button").Single(b => (string)b.Attribute("id") == id);

        // ---------- Ribbon XML layout ----------

        [TestMethod]
        public void CustomGroup_IsInsertedAfterClipboard()
        {
            var group = LoadRibbon().Descendants(Ns + "group").Single(g => (string)g.Attribute("id") == "CustomGroup");
            Assert.AreEqual("GroupClipboard", (string)group.Attribute("insertAfterMso"));
            Assert.AreEqual("Add-in Tools", (string)group.Attribute("label"));
        }

        [TestMethod]
        public void CustomGroup_ContainsExpectedBuiltInControls()
        {
            var group = LoadRibbon().Descendants(Ns + "group").Single(g => (string)g.Attribute("id") == "CustomGroup");
            var idMso = group.Elements().Select(e => (string)e.Attribute("idMso")).Where(i => i != null).ToList();

            CollectionAssert.AreEqual(new[]
            {
                "PictureCrop", "TableDelete", "TableDeleteColumns", "TableDeleteRows",
                "TableInsertRowsAbove", "TableInsertRowsBelow",
                "TableInsertColumnsLeft", "TableInsertColumnsRight"
            }, idMso);
        }

        [DataTestMethod]
        [DataRow("TableDeleteColumns", "Ctrl+Alt+Shift+C")]
        [DataRow("TableDeleteRows", "Ctrl+Alt+Shift+R")]
        [DataRow("TableInsertRowsAbove", "Ctrl+Alt+Shift+Up")]
        [DataRow("TableInsertRowsBelow", "Ctrl+Alt+Shift+Down")]
        [DataRow("TableInsertColumnsLeft", "Ctrl+Alt+Shift+Left")]
        [DataRow("TableInsertColumnsRight", "Ctrl+Alt+Shift+Right")]
        public void TableButtons_AdvertiseShortcuts(string command, string shortcut)
        {
            var button = LoadRibbon().Descendants(Ns + "button")
                .Single(b => (string)b.Attribute("idMso") == command);
            StringAssert.Contains((string)button.Attribute("screentip"), "(" + shortcut + ")");
        }

        [DataTestMethod]
        [DataRow("btnSmartPaster", "OnSmartPasterClick", "Paste")]
        [DataRow("btnWrap", "OnWrapClick", "CharacterSpacingGallery")]
        [DataRow("btnZeroTextMargin", "OnZeroTextMarginClick", "TableCellMarginsGallery")]
        public void CustomGroup_ButtonsAreWired(string id, string onAction, string imageMso)
        {
            var button = Button(id);
            Assert.AreEqual(onAction, (string)button.Attribute("onAction"));
            Assert.AreEqual(imageMso, (string)button.Attribute("imageMso"));
        }

        [TestMethod]
        public void AllControls_HideLabels()
        {
            foreach (var element in LoadRibbon().Descendants()
                .Where(e => e.Name == Ns + "button" || e.Name == Ns + "toggleButton"))
            {
                Assert.AreEqual("false", (string)element.Attribute("showLabel"),
                    (string)element.Attribute("id") ?? (string)element.Attribute("idMso"));
            }
        }

        [TestMethod]
        public void FontGroup_HasTwoVerticalColumnsOfThree()
        {
            var outer = LoadRibbon().Descendants(Ns + "box").Single(b => (string)b.Attribute("id") == "boxThemeFontColors");
            Assert.AreEqual("horizontal", (string)outer.Attribute("boxStyle"));

            var columns = outer.Elements(Ns + "box").ToList();
            Assert.AreEqual(2, columns.Count);
            foreach (var column in columns)
            {
                Assert.AreEqual("vertical", (string)column.Attribute("boxStyle"));
                Assert.AreEqual(3, column.Elements(Ns + "button").Count());
            }
        }

        [DataTestMethod]
        [DataRow("btnFontAccent1", "0", "Accent 1")]
        [DataRow("btnFontAccent2", "1", "Accent 2")]
        [DataRow("btnFontAccent3", "2", "Accent 3")]
        [DataRow("btnFontAccent4", "3", "Accent 4")]
        [DataRow("btnFontBackground1", "4", "Background 1")]
        [DataRow("btnFontText1", "5", "Text 1")]
        public void FontButtons_TagLabelAndScreentipAgree(string id, string tag, string label)
        {
            var button = Button(id);
            Assert.AreEqual(tag, (string)button.Attribute("tag"));
            Assert.AreEqual(label, (string)button.Attribute("label"));
            StringAssert.StartsWith((string)button.Attribute("screentip"), "Font Color: " + label);
        }

        [DataTestMethod]
        [DataRow("btnFontBackground1", "Ctrl+Shift+1")]
        [DataRow("btnFontText1", "Ctrl+Shift+2")]
        [DataRow("btnFontAccent1", "Ctrl+Shift+3")]
        [DataRow("btnFontAccent2", "Ctrl+Shift+4")]
        [DataRow("btnFontAccent3", "Ctrl+Shift+5")]
        [DataRow("btnFontAccent4", "Ctrl+Shift+6")]
        public void FontButtons_AdvertiseShortcuts(string id, string shortcut)
        {
            StringAssert.Contains((string)Button(id).Attribute("screentip"), "(" + shortcut + ")");
        }

        [DataTestMethod]
        [DataRow("btnAlignUp", "Top", "ObjectsAlignTop", "Ctrl+Shift+Up")]
        [DataRow("btnAlignBottom", "Bottom", "ObjectsAlignBottom", "Ctrl+Shift+Down")]
        [DataRow("btnAlignLeft", "Left", "ObjectsAlignLeft", "Ctrl+Shift+Left")]
        [DataRow("btnAlignRight", "Right", "ObjectsAlignRight", "Ctrl+Shift+Right")]
        [DataRow("btnAlignCenter", "Center", "ObjectsAlignCenterHorizontal", "Ctrl+Alt+Down")]
        [DataRow("btnAlignMiddle", "Middle", "ObjectsAlignMiddleVertical", "Ctrl+Alt+Up")]
        [DataRow("btnDistributeHorizontal", "Horizontal", "AlignDistributeHorizontally", "Alt+Shift+Right")]
        [DataRow("btnDistributeVertical", "Vertical", "AlignDistributeVertically", "Alt+Shift+Left")]
        public void AlignButtons_AreFullyConfigured(string id, string tag, string imageMso, string shortcut)
        {
            var button = Button(id);
            Assert.AreEqual(tag, (string)button.Attribute("tag"));
            Assert.AreEqual(imageMso, (string)button.Attribute("imageMso"));
            Assert.AreEqual("OnAlignmentClick", (string)button.Attribute("onAction"));
            StringAssert.Contains((string)button.Attribute("screentip"), "(" + shortcut + ")");
        }

        [TestMethod]
        public void AlignShortcuts_InScreentipsAreUnique()
        {
            var shortcuts = LoadRibbon().Descendants(Ns + "button")
                .Where(b => (string)b.Attribute("onAction") == "OnAlignmentClick")
                .Select(b => (string)b.Attribute("screentip"))
                .Select(s => s.Substring(s.IndexOf('(')))
                .ToList();

            Assert.AreEqual(shortcuts.Count, shortcuts.Distinct().Count());
        }

        // ---------- Callback signatures ----------

        [DataTestMethod]
        [DataRow("OnWrapClick")]
        [DataRow("OnZeroTextMarginClick")]
        [DataRow("OnSmartPasterClick")]
        [DataRow("OnAccentFontClick")]
        [DataRow("OnAlignmentClick")]
        [DataRow("GetAccentImage")]
        [DataRow("GetAccentEnabled")]
        public void ControlCallbacks_TakeIRibbonControl(string name)
        {
            var parameters = RibbonType.GetMethod(name).GetParameters();
            Assert.AreEqual(1, parameters.Length);
            Assert.AreEqual("IRibbonControl", parameters[0].ParameterType.Name);
        }

        [TestMethod]
        public void RibbonLoad_TakesIRibbonUI()
        {
            var parameters = RibbonType.GetMethod("Ribbon_Load").GetParameters();
            Assert.AreEqual(1, parameters.Length);
            Assert.AreEqual("IRibbonUI", parameters[0].ParameterType.Name);
        }

        [TestMethod]
        public void Ribbon1_ImplementsIRibbonExtensibility()
        {
            Assert.IsTrue(RibbonType.GetInterfaces().Any(i => i.Name == "IRibbonExtensibility"));
        }

        [DataTestMethod]
        [DataRow(null)]
        [DataRow("")]
        [DataRow("RibbonId.Unknown")]
        public void GetCustomUI_IgnoresRibbonId(string ribbonId)
        {
            var xml = new RibCaio03.Ribbon1().GetCustomUI(ribbonId);
            Assert.IsNotNull(xml);
            StringAssert.Contains(xml, "customUI");
        }

        // ---------- Private helpers / internal state ----------

        [DataTestMethod]
        [DataRow("TryApplyAlignment", typeof(string))]
        [DataRow("TryApplyAlignmentShortcut", typeof(string))]
        [DataRow("ApplyAccentFontColor", typeof(int))]
        [DataRow("TryApplyFontShortcut", typeof(int))]
        public void PrivateActionHelpers_ExistAndReturnBool(string name, Type parameterType)
        {
            var method = RibbonType.GetMethod(name, PrivateInstance, null, new[] { parameterType }, null);
            Assert.IsNotNull(method, name);
            Assert.AreEqual(typeof(bool), method.ReturnType);
        }

        [TestMethod]
        public void AccentTimer_IsNullBeforeRibbonLoad()
        {
            Assert.IsNull(RibbonType.GetField("accentTimer", PrivateInstance).GetValue(new RibCaio03.Ribbon1()));
        }

        [TestMethod]
        public void AccentRgb_IsNullBeforeRibbonLoad()
        {
            Assert.IsNull(RibbonType.GetField("accentRgb", PrivateInstance).GetValue(new RibCaio03.Ribbon1()));
        }

        [TestMethod]
        public void Instances_DoNotShareAccentImageArrays()
        {
            var field = RibbonType.GetField("accentImages", PrivateInstance);
            Assert.AreNotSame(field.GetValue(new RibCaio03.Ribbon1()), field.GetValue(new RibCaio03.Ribbon1()));
        }

        [TestMethod]
        public void CreateAccentImage_ReturnsDistinctObjectsPerCall()
        {
            var create = RibbonType.GetMethod("CreateAccentImage", PrivateStatic);
            var release = RibbonType.GetMethod("ReleaseAccentImage", PrivateStatic);

            var first = create.Invoke(null, new object[] { 0x123456 });
            var second = create.Invoke(null, new object[] { 0x123456 });
            try
            {
                Assert.AreNotSame(first, second);
            }
            finally
            {
                release.Invoke(null, new[] { first });
                release.Invoke(null, new[] { second });
            }
        }

        [DataTestMethod]
        [DataRow(int.MinValue)]
        [DataRow(-1)]
        [DataRow(int.MaxValue)]
        public void CreateAccentImage_ToleratesOutOfRangeValues(int value)
        {
            var image = RibbonType.GetMethod("CreateAccentImage", PrivateStatic).Invoke(null, new object[] { value });
            Assert.IsNotNull(image);
            RibbonType.GetMethod("ReleaseAccentImage", PrivateStatic).Invoke(null, new[] { image });
        }

        // ---------- FontColorShortcuts ----------

        [TestMethod]
        public void IsForegroundWindow_MatchesActualForegroundHandle()
        {
            var handle = GetForegroundWindow();
            if (handle == IntPtr.Zero)
            {
                Assert.Inconclusive("No foreground window in this session.");
            }

            Assert.IsTrue(FontColorShortcuts.IsForegroundWindow(handle.ToInt32()));
        }

        [TestMethod]
        public void FontColorShortcuts_CanBeConstructed()
        {
            Assert.IsNotNull(new FontColorShortcuts());
        }
    }
}
