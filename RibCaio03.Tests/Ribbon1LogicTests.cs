using System;
using System.Linq;
using System.Reflection;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using RibCaio03.Shortcuts;

namespace RibCaio03.Tests
{       
    [TestClass]
    public class Ribbon1LogicTests
    {
        private const BindingFlags Private = BindingFlags.NonPublic | BindingFlags.Instance;
        private const BindingFlags PrivateStatic = BindingFlags.NonPublic | BindingFlags.Static;

        private static T GetField<T>(object instance, string name) =>
            (T)instance.GetType().GetField(name, Private).GetValue(instance);

        [TestMethod]
        public void Constructor_DoesNotThrow()
        {
            Assert.IsNotNull(new RibCaio03.Ribbon1());
        }

        [TestMethod]
        public void AccentArrays_HaveMatchingLengths()
        {
            var ribbon = new RibCaio03.Ribbon1();
            var ids = GetField<string[]>(ribbon, "accentButtonIds");
            var colors = GetField<Array>(ribbon, "accentThemeColors");
            var images = GetField<object[]>(ribbon, "accentImages");

            Assert.AreEqual(6, ids.Length);
            Assert.AreEqual(ids.Length, colors.Length);
            Assert.AreEqual(ids.Length, images.Length);
        }

        [TestMethod]
        public void AccentThemeColors_AreInExpectedOrder()
        {
            var colors = GetField<Array>(new RibCaio03.Ribbon1(), "accentThemeColors")
                .Cast<object>().Select(c => c.ToString()).ToArray();

            CollectionAssert.AreEqual(new[]
            {
                "msoThemeColorAccent1",
                "msoThemeColorAccent2",
                "msoThemeColorAccent3",
                "msoThemeColorAccent4",
                "msoThemeColorLight1",
                "msoThemeColorDark1"
            }, colors);
        }

        [TestMethod]
        public void AccentButtonIds_AreInExpectedOrder()
        {
            CollectionAssert.AreEqual(new[]
            {
                "btnFontAccent1", "btnFontAccent2", "btnFontAccent3",
                "btnFontAccent4", "btnFontBackground1", "btnFontText1"
            }, GetField<string[]>(new RibCaio03.Ribbon1(), "accentButtonIds"));
        }

        [TestMethod]
        public void GetAccentEnabled_IsFalseBeforeColorsAreRead()
        {
            Assert.IsFalse(new RibCaio03.Ribbon1().GetAccentEnabled(null));
        }

        [TestMethod]
        public void AccentImages_AreInitiallyNull()
        {
            Assert.IsTrue(GetField<object[]>(new RibCaio03.Ribbon1(), "accentImages").All(i => i == null));
        }

        [DataTestMethod]
        [DataRow(0x000000)]
        [DataRow(0xFFFFFF)]
        [DataRow(0x0000FF)]
        [DataRow(0x00FF00)]
        [DataRow(0xFF0000)]
        [DataRow(0x4472C4)]
        public void CreateAccentImage_ReturnsPicture(int officeRgb)
        {
            var method = typeof(RibCaio03.Ribbon1).GetMethod("CreateAccentImage", PrivateStatic);
            var image = method.Invoke(null, new object[] { officeRgb });

            Assert.IsNotNull(image);
            ReleaseImage(image);
        }

        [TestMethod]
        public void ReleaseAccentImage_AcceptsNullAndNonComObjects()
        {
            ReleaseImage(null);
            ReleaseImage(new object());
        }

        [TestMethod]
        public void GetResourceText_IsCaseInsensitive()
        {
            var method = typeof(RibCaio03.Ribbon1).GetMethod("GetResourceText", PrivateStatic);
            var lower = (string)method.Invoke(null, new object[] { "ribcaio03.ribbon1.xml" });
            Assert.IsNotNull(lower);
            StringAssert.Contains(lower, "customUI");
        }

        [TestMethod]
        public void GetResourceText_ReturnsNullForUnknownResource()
        {
            var method = typeof(RibCaio03.Ribbon1).GetMethod("GetResourceText", PrivateStatic);
            Assert.IsNull(method.Invoke(null, new object[] { "does.not.exist.xml" }));
        }

        [TestMethod]
        public void IsForegroundWindow_ZeroHandleIsNotForeground()
        {
            Assert.IsFalse(FontColorShortcuts.IsForegroundWindow(0));
        }

        [TestMethod]
        public void IsForegroundWindow_InvalidHandleIsNotForeground()
        {
            Assert.IsFalse(FontColorShortcuts.IsForegroundWindow(-1));
        }

        [TestMethod]
        public void Ribbon1_IsComVisible()
        {
            var attr = typeof(RibCaio03.Ribbon1).GetCustomAttribute<System.Runtime.InteropServices.ComVisibleAttribute>();
            Assert.IsNotNull(attr);
            Assert.IsTrue(attr.Value);
        }

        private static void ReleaseImage(object image)
        {
            typeof(RibCaio03.Ribbon1).GetMethod("ReleaseAccentImage", PrivateStatic)
                .Invoke(null, new[] { image });
        }
    }
}
