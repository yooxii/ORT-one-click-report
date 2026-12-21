using System.Collections.Generic;
using System.ComponentModel;

namespace ORT一键报告.Models
{
    /// <summary>成品庫存查詢的勾選項（廠別/倉別/庫別/物管員/倉管員/儲位）</summary>
    public sealed class StockFilterOption : INotifyPropertyChanged
    {
        private bool _isChecked;

        /// <summary>送進 SQL IN 條件的代碼</summary>
        public string Code { get; set; } = "";

        /// <summary>顯示名稱（只有代碼的選項可為空）</summary>
        public string Name { get; set; } = "";

        /// <summary>勾選狀態（畫面 CheckBox 雙向繫結）</summary>
        public bool IsChecked
        {
            get => _isChecked;
            set
            {
                if (_isChecked != value)
                {
                    _isChecked = value;
                    PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsChecked)));
                }
            }
        }

        public event PropertyChangedEventHandler PropertyChanged;

        /// <summary>清單上顯示的文字，對齊原程式的 "代碼 名稱"</summary>
        public string Display => string.IsNullOrWhiteSpace(Name)
            ? (Code ?? "")
            : (Code ?? "").PadRight(2) + " " + Name;
    }

    /// <summary>成品庫存查詢主畫面的下拉/勾選清單與月結年月預設</summary>
    public sealed class StockQueryOptions
    {
        public string NextCloseYm { get; set; } = "";

        public List<StockFilterOption> Facilities { get; } = new();

        public List<StockFilterOption> Warehouses { get; } = new();

        public List<StockFilterOption> Inventories { get; } = new();

        public List<StockFilterOption> Controllers { get; } = new();

        public List<StockFilterOption> Keepers { get; } = new();

        public List<StockFilterOption> Locations { get; } = new();

        /// <summary>選項查詢時的個別警告（某張參考表讀不到）</summary>
        public List<string> Warnings { get; } = new();
    }

    /// <summary>成品庫存主查詢（IVM51 即時 / IVM61 月結）的條件</summary>
    public sealed class StockBalanceFilter
    {
        public string PartNo { get; set; } = "";

        /// <summary>空 = 即時庫存 IVM51；6 位 YYYYMM = 月結庫存 IVM61</summary>
        public string StockYm { get; set; } = "";

        public bool Rfq { get; set; }

        public List<string> FacCodes { get; set; } = new();

        public List<string> WareCodes { get; set; } = new();

        public List<string> InvCodes { get; set; } = new();

        public List<string> Ctrls { get; set; } = new();

        public List<string> Keepers { get; set; } = new();

        public List<string> Locations { get; set; } = new();

        public int Limit { get; set; } = 1000;
    }
}
