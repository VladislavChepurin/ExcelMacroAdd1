using ExcelMacroAdd.Services;
using ExcelMacroAdd.UserVariables;
using NUnit.Framework;
using System;
using System.IO;
using System.Xml.Linq;

namespace ExelMacroAdd.Tests
{
    [TestFixture]
    public class DataInXmlTest
    {
        private string testDirectory;
        private string settingsPath;
        private DataInXml data;

        [SetUp]
        public void SetUp()
        {
            testDirectory = Path.Combine(Path.GetTempPath(), "ExcelMacroAdd-DataInXml-" + Guid.NewGuid().ToString("N"));
            settingsPath = Path.Combine(testDirectory, "Config", "Settings.xml");
            data = new DataInXml(settingsPath);
        }

        [TearDown]
        public void TearDown()
        {
            if (File.Exists(settingsPath))
                File.SetAttributes(settingsPath, FileAttributes.Normal);
            if (Directory.Exists(testDirectory))
                Directory.Delete(testDirectory, true);
        }

        [Test]
        public void MissingFileReturnsEmptyWithoutCreatingDirectory()
        {
            var vendors = data.ReadFileXml();
            Assert.IsEmpty(vendors);
            Assert.IsNull(data.ReadElementXml("IEK", vendors));
            Assert.IsFalse(Directory.Exists(testDirectory));
        }

        [Test]
        public void MissingFileInExistingDirectoryIsNotCreatedOnRead()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(settingsPath));
            Assert.IsEmpty(data.ReadFileXml());
            Assert.IsFalse(File.Exists(settingsPath));
        }

        [Test]
        public void SaveCreatesAddsAndUpdatesOnlySelectedVendor()
        {
            Save("IEK", "25");
            var vendors = data.ReadFileXml();
            Assert.AreEqual(1, vendors.Length);
            Assert.AreEqual("IEK", vendors[0].VendorAttribute);
            Assert.AreEqual("description & value", vendors[0].Formula_1);
            Assert.AreEqual("quantity", vendors[0].Formula_2);
            Assert.AreEqual("price", vendors[0].Formula_3);
            Assert.AreEqual("today", vendors[0].Date);
            Assert.IsNull(data.ReadElementXml("DKC", vendors));

            Save("DKC", "30");
            Save("iek", "35");
            vendors = data.ReadFileXml();
            Assert.AreEqual(2, vendors.Length);
            Assert.AreEqual(35, data.ReadElementXml("IEK", vendors).Discount);
            Assert.AreEqual(30, data.ReadElementXml("dkc", vendors).Discount);
        }

        [TestCase("99999999999999999999")]
        [TestCase("100")]
        [TestCase("101")]
        [TestCase("2147483647")]
        [TestCase("abc")]
        [TestCase("12,5")]
        [TestCase("")]
        [TestCase("   ")]
        [TestCase(null)]
        public void InvalidDiscountDoesNotChangeAnySavedVendor(string discount)
        {
            Save("IEK", "25");
            Save("DKC", "30");
            var before = File.ReadAllBytes(settingsPath);
            Assert.Throws<ArgumentException>(() => Save("IEK", discount));
            CollectionAssert.AreEqual(before, File.ReadAllBytes(settingsPath));
            Assert.AreEqual(2, data.ReadFileXml().Length);
        }

        [TestCase("100")]
        [TestCase("101")]
        [TestCase("2147483648")]
        public void InvalidDiscountDoesNotCreateFile(string discount)
        {
            Assert.Throws<ArgumentException>(() => Save("IEK", discount));
            Assert.IsFalse(Directory.Exists(testDirectory));
        }

        [TestCase("0", 0)]
        [TestCase("99", 99)]
        [TestCase(" +25 ", 25)]
        public void ValidDiscountRoundTripsAsInteger(string value, int expected)
        {
            Save("IEK", value);
            Assert.AreEqual(expected, data.ReadFileXml()[0].Discount);
        }

        [Test]
        public void LockedFileReturnsEmptyAndPreservesSettings()
        {
            Save("IEK", "25");
            var before = File.ReadAllBytes(settingsPath);
            using (var locked = new FileStream(settingsPath, FileMode.Open, FileAccess.Read, FileShare.None))
            {
                Assert.IsEmpty(data.ReadFileXml());
            }
            CollectionAssert.AreEqual(before, File.ReadAllBytes(settingsPath));
            Assert.AreEqual(25, data.ReadFileXml()[0].Discount);
        }

        [Test]
        public void ReadOnlyValidFileCanBeRead()
        {
            Save("IEK", "25");
            File.SetAttributes(settingsPath, FileAttributes.ReadOnly);
            Assert.AreEqual(25, data.ReadFileXml()[0].Discount);
        }

        [Test]
        public void ReadOnlyBrokenFileReturnsEmptyWithoutThrowing()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(settingsPath));
            File.WriteAllText(settingsPath, "<broken>");
            File.SetAttributes(settingsPath, FileAttributes.ReadOnly);
            Assert.IsEmpty(data.ReadFileXml());
            Assert.AreEqual("<broken>", File.ReadAllText(settingsPath));
        }

        [Test]
        public void RecoveryCreatesEmptyDocumentAndAllowsSubsequentSave()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(settingsPath));
            File.WriteAllText(settingsPath, "<broken>" + new string('_', 10000));
            Assert.IsEmpty(data.ReadFileXml());
            var root = XDocument.Load(settingsPath).Root;
            Assert.AreEqual("MetaSettings", root.Name.LocalName);
            Assert.IsFalse(root.HasElements);
            StringAssert.DoesNotContain("_", File.ReadAllText(settingsPath));
            Save("IEK", "25");
            Assert.AreEqual(1, data.ReadFileXml().Length);
        }

        [Test]
        public void ExplicitRecoveryCreatesEmptyDocumentWithoutPlaceholders()
        {
            data.XmlFileCreate();
            Assert.IsEmpty(data.ReadFileXml());
            Assert.IsFalse(XDocument.Load(settingsPath).Root.HasElements);
        }

        [Test]
        public void ReadElementXmlHandlesNullInput()
        {
            Assert.IsNull(data.ReadElementXml("IEK", null));
            Assert.IsNull(data.ReadElementXml("IEK", Array.Empty<Vendor>()));
        }

        private void Save(string vendor, string discount)
        {
            data.WriteXml(vendor, "description & value", "quantity", "price", discount, "today");
        }
    }
}
