using NUnit.Framework;
using ORT一键报告.Models;
using ORT一键报告.Services;
using System.Linq;

namespace ORT一键报告.Tests
{
    /// <summary>OQC 综合查询三层结果栏位（从旧程序 C_SII51 TFRMMASTER 还原）与报告状态同步跳过规则。</summary>
    [TestFixture]
    public class OqcQueryColumnsTests
    {
        [Test]
        public void 主档栏位_字段顺序与旧程序一致()
        {
            Assert.That(OqcQueryColumns.Master.Select(c => c.Field), Is.EqualTo(new[]
            {
                "PALLET_NO", "DELIVER_DATE", "LINE_NAME", "WARE_CODE", "PART_NO", "PART_VER", "STATUS",
                "DELIVER_QTY", "SAMPLE_QTY", "RESULT", "INSPECTOR", "INSPECT_DATE", "TRANS_YN", "REMARK",
            }));
            Assert.That(OqcQueryColumns.Master[0].Header, Is.EqualTo("棧板號"));
            Assert.That(OqcQueryColumns.Master[8].Header, Is.EqualTo("抽驗數量"));
            Assert.That(OqcQueryColumns.Master[12].Header, Is.EqualTo("是否入庫"));
        }

        [Test]
        public void 条码明细栏位_含条码1到条码6及重工栏()
        {
            Assert.That(OqcQueryColumns.Units.Count, Is.EqualTo(16));
            Assert.That(OqcQueryColumns.Units.Select(c => c.Field), Is.EqualTo(new[]
            {
                "PALLET_NO", "PART_NO", "MO_NO", "SEQ_NO", "BAR_CODE", "IS_INDEX",
                "BAR_CODE1", "BAR_CODE2", "BAR_CODE3", "BAR_CODE4", "BAR_CODE5",
                "RW_YN", "STATUS", "RC_NO", "BOX_NO", "RW_REMARK",
            }));
            Assert.That(OqcQueryColumns.Units.Single(c => c.Field == "BAR_CODE").Header, Is.EqualTo("條碼1"));
            Assert.That(OqcQueryColumns.Units.Single(c => c.Field == "BAR_CODE5").Header, Is.EqualTo("條碼6"));
            Assert.That(OqcQueryColumns.Units.Single(c => c.Field == "RW_REMARK").Header, Is.EqualTo("重工備注"));
        }

        [Test]
        public void 检验明细栏位_含外观内观尺寸功能不良与附件()
        {
            Assert.That(OqcQueryColumns.Defects.Count, Is.EqualTo(25));
            Assert.That(OqcQueryColumns.Defects.Select(c => c.Field).Distinct().Count(), Is.EqualTo(25));
            string Header(string field) => OqcQueryColumns.Defects.Single(c => c.Field == field).Header;
            Assert.That(Header("V_RESULT"), Is.EqualTo("外觀"));
            Assert.That(Header("IN_RESULT"), Is.EqualTo("內觀"));
            Assert.That(Header("SIZE_RESULT"), Is.EqualTo("尺寸"));
            Assert.That(Header("S_RESULT"), Is.EqualTo("H/P"));
            Assert.That(Header("SYS_RESULT"), Is.EqualTo("系統"));
            Assert.That(Header("F_RESULT"), Is.EqualTo("功能"));
            Assert.That(Header("V_DEF_CODE"), Is.EqualTo("不良代碼"));
            Assert.That(Header("V_ATTACH_FILE"), Is.EqualTo("不良圖片"));
            Assert.That(Header("BAR_CODE2"), Is.EqualTo("其他條碼1"));
        }
    }

    [TestFixture]
    public class ReportStatusSyncFilterTests
    {
        private static Plan Plan(string jobNo, string reportStatus) =>
            new Plan { Id = 1, JobNo = jobNo, ModelName = "FSL020-00AG", ReportStatus = reportStatus };

        [Test]
        public void Q开头的工作编号_一律跳过报告状态同步()
        {
            Assert.That(OrtReportStatusService.ShouldAutoUpdate(Plan("QRT2612001", ReportStatusKind.InProgress)), Is.False);
            Assert.That(OrtReportStatusService.ShouldAutoUpdate(Plan("  qrt2612001 ", "")), Is.False);
            Assert.That(OrtReportStatusService.ShouldAutoUpdate(Plan("Q260142", ReportStatusKind.Complete)), Is.False);
            Assert.That(OrtReportStatusService.ShouldAutoUpdate(Plan("RT260142", ReportStatusKind.Complete)), Is.True);
        }

        [Test]
        public void 报告状态无要求的_跳过同步_首尾空白也算无要求()
        {
            Assert.That(OrtReportStatusService.ShouldAutoUpdate(Plan("RT2612001", ReportStatusKind.NotRequired)), Is.False);
            Assert.That(OrtReportStatusService.ShouldAutoUpdate(Plan("RT2612001", " 无要求 ")), Is.False);
            Assert.That(ReportStatusKind.IsUserLocked(" 无要求 "), Is.True);
            Assert.That(OrtReportStatusService.ShouldAutoUpdate(Plan("RT2612001", "")), Is.True);
            Assert.That(OrtReportStatusService.ShouldAutoUpdate(Plan("RT2612001", ReportStatusKind.InProgress)), Is.True);
            Assert.That(OrtReportStatusService.ShouldAutoUpdate(null), Is.False);
        }

    }
}
