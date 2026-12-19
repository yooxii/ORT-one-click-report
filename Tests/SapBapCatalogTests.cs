using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;
using ORT一键报告.Utils;
using System.Data;
using System.Linq;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// SAP和BAP程式統一介面的清單與資源測試：
    /// 確認 ORT e-Lab 已歸到 SAP 環境、小工令/準備領用歸到 BAP 環境，
    /// 以及樹狀選單與連線設定新增的本地化鍵都能解析出文字。
    /// </summary>
    [TestFixture]
    public class SapBapCatalogTests
    {
        [Test]
        public void 程式清單_每個環境都有條目且id不重複()
        {
            var all = SpProgramCatalog.All;
            Assert.That(all.Any(p => p.Zone == SpProgramZone.Sap), Is.True);
            Assert.That(all.Any(p => p.Zone == SpProgramZone.Bap), Is.True);
            Assert.That(all.Select(p => p.Id).Distinct().Count(), Is.EqualTo(all.Count));
            Assert.That(all.All(p => !string.IsNullOrWhiteSpace(p.NameKey) && !string.IsNullOrWhiteSpace(p.DescriptionKey)),
                Is.True);
        }

        [Test]
        public void ORT_eLab_放在SAP環境且為內嵌程式()
        {
            SpProgramInfo elab = SpProgramCatalog.All.Single(p => p.Id == SpProgramCatalog.OrtElabId);
            Assert.That(elab.Zone, Is.EqualTo(SpProgramZone.Sap));
            Assert.That(elab.Kind, Is.EqualTo(SpProgramKind.Internal));
            Assert.That(elab.NameKey, Is.EqualTo("SpPrograms_OrtElab_Name"));
        }

        [Test]
        public void 小工令與準備領用_放在BAP環境()
        {
            Assert.That(SpProgramCatalog.All.Single(p => p.Id == SpProgramCatalog.MoWorkOrderId).Zone,
                Is.EqualTo(SpProgramZone.Bap));
            Assert.That(SpProgramCatalog.All.Single(p => p.Id == SpProgramCatalog.PreIssueId).Zone,
                Is.EqualTo(SpProgramZone.Bap));
            Assert.That(SpProgramCatalog.All.Single(p => p.Id == SpProgramCatalog.InventoryId).Zone,
                Is.EqualTo(SpProgramZone.Sap));
            Assert.That(SpProgramCatalog.All.Single(p => p.Id == SpProgramCatalog.Sim44Id).Zone,
                Is.EqualTo(SpProgramZone.Sap));
            Assert.That(SpProgramCatalog.All.Single(p => p.Id == SpProgramCatalog.OqcId).Zone,
                Is.EqualTo(SpProgramZone.Sap));
        }

        [Test]
        public void 統一介面與小工令設定_本地化鍵都能解析()
        {
            string[] extra =
            [
                "SpPrograms_Group_Sap", "SpPrograms_Group_Bap",
                "SpPrograms_Group_SapDesc", "SpPrograms_Group_BapDesc",
                "SpPrograms_TreeTitle", "SpPrograms_PickHint",
                "Mes_Settings_ProductionDivision", "Mes_Settings_ProductionDivisionHint",
            ];
            string[] keys = SpProgramCatalog.All
                .SelectMany(p => new[] { p.NameKey, p.DescriptionKey })
                .Concat(extra)
                .ToArray();
            foreach (string key in keys)
            {
                string text = LanguageService.Get(key);
                Assert.That(text, Is.Not.Null.And.Not.Empty, key);
                Assert.That(text, Is.Not.EqualTo(key), key);
            }
        }

        [Test]
        public void 下載結果_可從DataTable與DataView取得來源表()
        {
            DataTable table = new();
            table.Columns.Add("PART_NO");
            table.Rows.Add("P1");
            Assert.That(GridExport.ToTable(table), Is.SameAs(table));
            Assert.That(GridExport.ToTable(table.DefaultView), Is.SameAs(table));
            Assert.That(GridExport.ToTable(null), Is.Null);
        }
    }
}
