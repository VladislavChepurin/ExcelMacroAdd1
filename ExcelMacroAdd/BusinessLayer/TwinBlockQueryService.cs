using ExcelMacroAdd.BusinessLayer.Interfaces;
using ExcelMacroAdd.DataLayer.UnitOfWork;
using ExcelMacroAdd.BusinessLayer.Models;
using System;
using System.Data.Entity;
using System.Globalization;
using System.Linq;

namespace ExcelMacroAdd.BusinessLayer
{
    public sealed class TwinBlockQueryService : ITwinBlockService
    {
        private readonly IUnitOfWorkFactory unitOfWorkFactory;

        public TwinBlockQueryService(IUnitOfWorkFactory unitOfWorkFactory)
        {
            this.unitOfWorkFactory = unitOfWorkFactory ?? throw new ArgumentNullException(nameof(unitOfWorkFactory));
        }

        public string[] GetComboBox1Items()
        {
            using (var unitOfWork = unitOfWorkFactory.Create())
            {
                return unitOfWork.Context.TwinBlockSwitchs
                    .AsNoTracking()
                    .Select(p => p.Current)
                    .ToHashSet()
                    .ToArray();
            }
        }

        public (string, string, string, string, string) GetDataInTableDb(string current, bool isReverse)
        {
            using (var unitOfWork = unitOfWorkFactory.Create())
            {
                var data = unitOfWork.Context.TwinBlockSwitchs
                    .AsNoTracking()
                    .Where(s => s.Current == current && s.IsReverse == isReverse)
                    .Select(s => new
                    {
                        Article = s.Article,
                        DirectMountingHandle = s.DirectMountingHandle.Article,
                        DoorHandle = s.DoorHandle.Article,
                        AdditionalPole = s.AdditionalPole.Article,
                        PhaseBarrier = s.PhaseBarrier.Article
                    })
                    .FirstOrDefault();

                return (data?.Article, data?.DirectMountingHandle, data?.DoorHandle, data?.AdditionalPole, data?.PhaseBarrier);
            }
        }

        public StockOption[] GetStocks(string current, bool isReverse)
        {
            using (var unitOfWork = unitOfWorkFactory.Create())
            {
                var context = unitOfWork.Context;
                var group = context.TwinBlockSwitchs.AsNoTracking()
                    .Where(s => s.Current == current && s.IsReverse == isReverse)
                    .Select(s => s.StockGroup)
                    .FirstOrDefault();

                if (!group.HasValue) return Array.Empty<StockOption>();

                return context.Stocks.AsNoTracking()
                    .Where(s => s.Group == group && s.Length > 0 && s.Article != null && s.Article != "")
                    .OrderBy(s => s.Length)
                    .ThenBy(s => s.Article)
                    .Select(s => new { s.Article, s.Length })
                    .ToArray()
                    .Select(s => new StockOption
                    {
                        Article = s.Article,
                        Length = s.Length.Value.ToString(CultureInfo.InvariantCulture)
                    })
                    .ToArray();
            }
        }

        public (string NoContactArticle, string NcContactArticle, int? MaxAuxiliaryContacts)
            GetAuxiliaryContacts(string current, bool isReverse)
        {
            using (var unitOfWork = unitOfWorkFactory.Create())
            {
                var data = unitOfWork.Context.TwinBlockSwitchs
                    .AsNoTracking()
                    .Where(s => s.Current == current && s.IsReverse == isReverse)
                    .Select(s => new
                    {
                        NoContactArticle = s.NoContact.Article,
                        NcContactArticle = s.NcContact.Article,
                        s.MaxAuxiliaryContacts
                    })
                    .FirstOrDefault();

                return (data?.NoContactArticle, data?.NcContactArticle, data?.MaxAuxiliaryContacts);
            }
        }

        public byte[] GetBlobPictureDb(string current, bool isReverse)
        {
            using (var unitOfWork = unitOfWorkFactory.Create())
            {
                return unitOfWork.Context.TwinBlockSwitchs
                    .AsNoTracking()
                    .Where(s => s.Current == current && s.IsReverse == isReverse)
                    .Select(s => s.Picture)
                    .FirstOrDefault();
            }
        }
    }
}
