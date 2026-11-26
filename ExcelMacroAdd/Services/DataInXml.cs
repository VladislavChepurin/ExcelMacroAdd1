using ExcelMacroAdd.Services.Interfaces;
using ExcelMacroAdd.UserVariables;
using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using System.Xml.Serialization;

//Rewiew OK 22.04.2025
namespace ExcelMacroAdd.Services
{
    public class DataInXml : IDataInXml
    {
        private XmlSerializer CreateXmlSerializer()
        {
            var attrs = new XmlAttributes();
            var xRoot = new XmlRootAttribute { ElementName = "MetaSettings" };
            attrs.XmlRoot = xRoot;
            var xOver = new XmlAttributeOverrides();
            xOver.Add(typeof(Vendor[]), attrs);
            return new XmlSerializer(typeof(Vendor[]), xOver);
        }

        // Folders AppData content Settings.xml
        readonly string file;

        public DataInXml() : this(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Config/Settings.xml"))
        {
        }

        public DataInXml(string filePath)
        {
            file = Path.GetFullPath(filePath ?? throw new ArgumentNullException(nameof(filePath)));
        }
        /// <summary>
        /// Возвращает настройки вендора или null, если вендора нет в Settings.xml.
        /// </summary>
        public Vendor ReadElementXml(string vendor, Vendor[] dataXmlContinue)
        {
            return dataXmlContinue?.FirstOrDefault(p => IsSameVendor(p.VendorAttribute, vendor));
        }

        public Vendor[] ReadFileXml()
        {
            int maxAttempts = 2; // Максимальное количество попыток
            int attempt = 0;

            while (attempt < maxAttempts)
            {
                try
                {
                    using (FileStream fs = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.Read))
                    {                       
                        var serializer = CreateXmlSerializer();
                        var result = serializer.Deserialize(fs) as Vendor[];

                        // Проверяем результат десериализации
                        return result ?? Array.Empty<Vendor>();
                    }
                }

                catch (FileNotFoundException)
                {
                    return Array.Empty<Vendor>();
                }
                catch (DirectoryNotFoundException)
                {
                    return Array.Empty<Vendor>();
                }
                catch (InvalidOperationException ex)
                {
                    if (ex.InnerException is IOException || ex.InnerException is UnauthorizedAccessException)
                    {
                        Logger.LogException(ex, "Ошибка доступа при чтении XML");
                        return Array.Empty<Vendor>();
                    }

                    // Ошибка десериализации (некорректный формат)
                    Logger.LogException(ex, "Ошибка десериализации XML");
                    try
                    {
                        XmlFileCreate();
                    }
                    catch (IOException recoveryException)
                    {
                        Logger.LogException(recoveryException, "Не удалось восстановить XML");
                        return Array.Empty<Vendor>();
                    }
                    catch (UnauthorizedAccessException recoveryException)
                    {
                        Logger.LogException(recoveryException, "Нет доступа для восстановления XML");
                        return Array.Empty<Vendor>();
                    }
                    attempt++;
                }
                catch (IOException ex)
                {
                    // Ошибка доступа к файлу
                    Logger.LogException(ex, "Ошибка доступа к файлу");
                    return Array.Empty<Vendor>();
                }
                catch (Exception ex)
                {
                    // Все остальные исключения
                    Logger.LogException(ex, "Неизвестная ошибка");
                    return Array.Empty<Vendor>();
                }
            }

            return Array.Empty<Vendor>();
        }

        public void WriteXml(string vendor, params string[] data)
        {
            if (data == null || data.Length != 5)
            {
                throw new ArgumentException("Необходимо передать три формулы, скидку и дату.", nameof(data));
            }

            if (!int.TryParse(data[3], NumberStyles.Integer, CultureInfo.InvariantCulture, out int discount) || discount >= 100)
            {
                throw new ArgumentException("Скидка должна быть целым числом строго меньше 100.", nameof(data));
            }

            XDocument xdoc;
            try
            {
                xdoc = XDocument.Load(file);
            }
            catch (FileNotFoundException)
            {
                xdoc = new XDocument(new XElement("MetaSettings"));
            }
            catch (DirectoryNotFoundException)
            {
                xdoc = new XDocument(new XElement("MetaSettings"));
            }

            var root = xdoc.Element("MetaSettings")
                ?? throw new InvalidOperationException("В Settings.xml отсутствует корневой элемент MetaSettings.");
            var index = root.Elements("Vendor")
                .FirstOrDefault(p => IsSameVendor(p.Attribute("vendor")?.Value, vendor));
            if (index == null)
            {
                index = new XElement("Vendor", new XAttribute("vendor", vendor));
                root.Add(index);
            }

            index.SetElementValue("Formula_1", data[0]);
            index.SetElementValue("Formula_2", data[1]);
            index.SetElementValue("Formula_3", data[2]);
            index.SetElementValue("Discount", discount);
            index.SetElementValue("Date", data[4]);

            Directory.CreateDirectory(Path.GetDirectoryName(file));
            xdoc.Save(file);
        }

        public void XmlFileCreate()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(file));
            new XDocument(new XElement("MetaSettings")).Save(file);
        }

        private static bool IsSameVendor(string left, string right)
        {
            return string.Equals(left, right, StringComparison.OrdinalIgnoreCase);
        }
    }
}
