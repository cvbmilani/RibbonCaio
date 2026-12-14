using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Xml.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace RibCaio03.Tests
{
    [TestClass]
    public class RibbonXmlTests
    {
        private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/2009/07/customui";
        private static readonly Assembly AddIn = typeof(RibCaio03.Ribbon1).Assembly;

        private static string ReadRibbonXml()
        {
            using (var stream = AddIn.GetManifestResourceStream("RibCaio03.Ribbon1.xml"))
            {
                Assert.IsNotNull(stream, "Ribbon1.xml must be an embedded resource.");
                using (var reader = new StreamReader(stream))
                {
                    return reader.ReadToEnd();
                }
            }
        }

        private static XDocument LoadRibbon() => XDocument.Parse(ReadRibbonXml());

        private static IEnumerable<XElement> CustomControls(XDocument doc) =>
            doc.Descendants().Where(e => e.Attribute("id") != null);

        [TestMethod]
        public void RibbonXml_IsEmbeddedAndWellFormed()
        {
            var doc = LoadRibbon();
            Assert.AreEqual(Ns + "customUI", doc.Root.Name);
        }

        [TestMethod]
        public void RibbonXml_OnLoadIsRibbon_Load()
        {
            Assert.AreEqual("Ribbon_Load", (string)LoadRibbon().Root.Attribute("onLoad"));
        }

        [TestMethod]
        public void RibbonXml_ExtendsHomeTab()
        {
            var tab = LoadRibbon().Descendants(Ns + "tab").Single();
            Assert.AreEqual("TabHome", (string)tab.Attribute("idMso"));
        }

        [TestMethod]
        public void RibbonXml_ContainsExpectedGroups()
        {
            var ids = LoadRibbon().Descendants(Ns + "group").Select(g => (string)g.Attribute("id")).ToList();
            CollectionAssert.AreEquivalent(
                new[] { "CustomGroup", "grpThemeFontColors", "grpAlignObjects" }, ids);
        }

        [TestMethod]
        public void RibbonXml_CustomIdsAreUnique()
        {
            var ids = CustomControls(LoadRibbon()).Select(e => (string)e.Attribute("id")).ToList();
            var duplicates = ids.GroupBy(i => i).Where(g => g.Count() > 1).Select(g => g.Key).ToList();
            Assert.AreEqual(0, duplicates.Count, "Duplicate ids: " + string.Join(", ", duplicates));
        }

        [TestMethod]
        public void RibbonXml_EveryCallbackExistsAsPublicMethod()
        {
            var callbackAttributes = new[] { "onAction", "getImage", "getEnabled", "onLoad" };
            var type = typeof(RibCaio03.Ribbon1);
            var missing = new List<string>();

            foreach (var element in LoadRibbon().Descendants())
            {
                foreach (var attrName in callbackAttributes)
                {
                    var name = (string)element.Attribute(attrName);
                    if (name == null) continue;

                    var method = type.GetMethod(name, BindingFlags.Public | BindingFlags.Instance);
                    if (method == null || method.GetParameters().Length != 1)
                    {
                        missing.Add(name);
                    }
                }
            }

            Assert.AreEqual(0, missing.Count, "Missing callbacks: " + string.Join(", ", missing.Distinct()));
        }

        [TestMethod]
        public void RibbonXml_GetImageCallbacksReturnObject()
        {
            Assert.AreEqual(typeof(object), typeof(RibCaio03.Ribbon1).GetMethod("GetAccentImage").ReturnType);
        }

        [TestMethod]
        public void RibbonXml_GetEnabledCallbacksReturnBool()
        {
            Assert.AreEqual(typeof(bool), typeof(RibCaio03.Ribbon1).GetMethod("GetAccentEnabled").ReturnType);
        }

        [TestMethod]
        public void RibbonXml_OnActionCallbacksReturnVoid()
        {
            var names = LoadRibbon().Descendants()
                .Select(e => (string)e.Attribute("onAction"))
                .Where(n => n != null).Distinct();

            foreach (var name in names)
            {
                Assert.AreEqual(typeof(void), typeof(RibCaio03.Ribbon1).GetMethod(name).ReturnType, name);
            }
        }

        [TestMethod]
        public void FontButtons_TagsAreZeroToFiveAndUnique()
        {
            var tags = LoadRibbon().Descendants(Ns + "button")
                .Where(b => (string)b.Attribute("onAction") == "OnAccentFontClick")
                .Select(b => int.Parse((string)b.Attribute("tag")))
                .OrderBy(t => t).ToArray();

            CollectionAssert.AreEqual(new[] { 0, 1, 2, 3, 4, 5 }, tags);
        }

        [TestMethod]
        public void FontButtons_TagMatchesAccentButtonIdsOrder()
        {
            var ids = (string[])typeof(RibCaio03.Ribbon1)
                .GetField("accentButtonIds", BindingFlags.NonPublic | BindingFlags.Instance)
                .GetValue(new RibCaio03.Ribbon1());

            foreach (var button in LoadRibbon().Descendants(Ns + "button")
                .Where(b => (string)b.Attribute("onAction") == "OnAccentFontClick"))
            {
                int tag = int.Parse((string)button.Attribute("tag"));
                Assert.AreEqual(ids[tag], (string)button.Attribute("id"));
            }
        }

        [TestMethod]
        public void FontButtons_UseDynamicImageAndEnabled()
        {
            foreach (var button in LoadRibbon().Descendants(Ns + "button")
                .Where(b => (string)b.Attribute("onAction") == "OnAccentFontClick"))
            {
                Assert.AreEqual("GetAccentImage", (string)button.Attribute("getImage"));
                Assert.AreEqual("GetAccentEnabled", (string)button.Attribute("getEnabled"));
            }
        }

        [TestMethod]
        public void AlignButtons_TagsAreSupportedActions()
        {
            var supported = new[] { "Top", "Bottom", "Left", "Right", "Center", "Middle", "Horizontal", "Vertical" };
            var tags = LoadRibbon().Descendants(Ns + "button")
                .Where(b => (string)b.Attribute("onAction") == "OnAlignmentClick")
                .Select(b => (string)b.Attribute("tag")).ToList();

            CollectionAssert.AreEquivalent(supported, tags);
        }

        [TestMethod]
        public void AlignButtons_HaveScreentips()
        {
            foreach (var button in LoadRibbon().Descendants(Ns + "button")
                .Where(b => (string)b.Attribute("onAction") == "OnAlignmentClick"))
            {
                Assert.IsFalse(string.IsNullOrWhiteSpace((string)button.Attribute("screentip")),
                    (string)button.Attribute("id"));
            }
        }

        [TestMethod]
        public void CustomButtons_HaveLabels()
        {
            foreach (var button in LoadRibbon().Descendants(Ns + "button").Where(b => b.Attribute("id") != null))
            {
                Assert.IsFalse(string.IsNullOrWhiteSpace((string)button.Attribute("label")),
                    (string)button.Attribute("id"));
            }
        }

        [TestMethod]
        public void GetCustomUI_ReturnsEmbeddedXml()
        {
            var ribbon = new RibCaio03.Ribbon1();
            Assert.AreEqual(ReadRibbonXml(), ribbon.GetCustomUI("Microsoft.PowerPoint.Presentation"));
        }
    }
}
