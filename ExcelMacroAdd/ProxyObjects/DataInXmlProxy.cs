using ExcelMacroAdd.Services;
using ExcelMacroAdd.Services.Interfaces;
using ExcelMacroAdd.UserVariables;
using System;
using System.Collections.Concurrent;

//Rewiew OK 22.04.2025
namespace ExcelMacroAdd.ProxyObjects
{    internal class DataInXmlProxy : IDataInXml
    {
        private readonly IDataInXml _dataInXml;
        private readonly ConcurrentDictionary<string, Vendor> _cache = new ConcurrentDictionary<string, Vendor>();
        private readonly object _vendorsLock = new object();
        private volatile Vendor[] vendors;

        public DataInXmlProxy(DataInXml dataInXml)
        {
            this._dataInXml = dataInXml;
        }

        public Vendor ReadElementXml(string vendor, Vendor[] dataXmlContinue)
        {
            if (vendor == null)
            {
                throw new ArgumentNullException(nameof(vendor));
            }

            string cacheKey = vendor.ToUpperInvariant();
            if (_cache.TryGetValue(cacheKey, out Vendor cachedVendor))
            {
                return cachedVendor;
            }

            // Отсутствующего вендора (null) не кэшируем: настройки могут появиться позже
            Vendor foundVendor = _dataInXml.ReadElementXml(vendor, ReadFileXml());
            if (foundVendor != null)
            {
                _cache.TryAdd(cacheKey, foundVendor);
            }

            return foundVendor;
        }

        public Vendor[] ReadFileXml()
        {
            var cachedVendors = vendors;
            if (cachedVendors != null)
            {
                return cachedVendors;
            }

            lock (_vendorsLock)
            {
                if (vendors == null)
                {
                    vendors = _dataInXml.ReadFileXml();
                }

                return vendors;
            }
        }

        public void WriteXml(string vendor, params string[] data)
        {
            InvalidateCache();
            //Проксируем вызов на прямую
            _dataInXml.WriteXml(vendor, data);
        }

        public void XmlFileCreate()
        {
            InvalidateCache();
            //Проксируем вызов на прямую
            _dataInXml.XmlFileCreate();
        }

        private void InvalidateCache()
        {
            _cache.Clear();

            lock (_vendorsLock)
            {
                vendors = null;
            }
        }
    }
}
