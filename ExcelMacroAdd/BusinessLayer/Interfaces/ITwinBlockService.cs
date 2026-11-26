namespace ExcelMacroAdd.BusinessLayer.Interfaces
{
    public interface ITwinBlockService
    {
        string[] GetComboBox1Items();

        (string, string, string, string, string) GetDataInTableDb(string current, bool isReverse);

        ExcelMacroAdd.BusinessLayer.Models.StockOption[] GetStocks(string current, bool isReverse);

        byte[] GetBlobPictureDb(string current, bool isReverse);

        (string NoContactArticle, string NcContactArticle, int? MaxAuxiliaryContacts)
            GetAuxiliaryContacts(string current, bool isReverse);
    }
}
