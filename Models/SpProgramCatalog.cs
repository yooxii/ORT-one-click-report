using System.Collections.Generic;

namespace ORT一键报告.Models
{
    /// <summary>SAP和BAP程式集里一个条目的类型</summary>
    public enum SpProgramKind
    {
        /// <summary>本程序自己的窗口/页面（例如回线工令登记、ORT e-Lab）</summary>
        Internal,

        /// <summary>外部的公司程式，直接启动它自己的 exe</summary>
        External,

        /// <summary>先占位、还没接入</summary>
        Placeholder,
    }

    /// <summary>条目所属的 SAP和BAP 环境（左树分组用）</summary>
    public enum SpProgramZone
    {
        /// <summary>SAP 环境（BSFC：actelap 那批程式，SIM44 / OQC / 库存 / ORT e-Lab）</summary>
        Sap,

        /// <summary>BAP 环境（BMRP2：acbelap 那批程式，小工令 / 成品領退料查詢 / 月排程）</summary>
        Bap,
    }

    /// <summary>
    /// SAP和BAP程式集里的一个条目：只描述「是什么」，具体怎么打开由界面层决定。
    /// 名称/说明用本地化键，路径有默认值、可在本机设置里覆盖（不同厂区目录不一样）。
    /// 以后属于 SAP / BAP 的程式统一登记到这里，界面会按 <see cref="Zone"/> 自动挂到左树上。
    /// </summary>
    public sealed class SpProgramInfo
    {
        /// <summary>稳定 id（也用作本机设置里路径覆盖的键、统一界面的树节点键）</summary>
        public string Id { get; set; }

        /// <summary>所属环境（SAP / BAP）</summary>
        public SpProgramZone Zone { get; set; }

        /// <summary>名称本地化键</summary>
        public string NameKey { get; set; }

        /// <summary>说明本地化键</summary>
        public string DescriptionKey { get; set; }

        /// <summary>条目类型</summary>
        public SpProgramKind Kind { get; set; }

        /// <summary>外部/原程式的默认完整路径（内部页面可为空或填原程式路径做参考）</summary>
        public string DefaultPath { get; set; }
    }

    /// <summary>
    /// SAP和BAP程式集清单。这里集中登记公司 SAP和BAP 的常用程式（SAP 环境与 BAP 环境），
    /// 统一界面左侧就是按这里自动生成的树状菜单。
    /// 以后新接入的程式加一条即可（内部页面填 Internal；外部程式填 exe 路径）。
    /// </summary>
    public static class SpProgramCatalog
    {
        /// <summary>各条目的稳定 id</summary>
        public const string Sim44Id = "sim44";
        public const string OqcId = "oqc";
        public const string InventoryId = "inventory";
        public const string MoWorkOrderId = "moworkorder";
        public const string PreIssueId = "preissue";
        public const string OrtElabId = "ortelab";

        /// <summary>全部条目（顺序即同一环境内的界面顺序）</summary>
        public static IReadOnlyList<SpProgramInfo> All { get; } =
        [
            new SpProgramInfo
            {
                Id = Sim44Id,
                Zone = SpProgramZone.Sap,
                NameKey = "SpPrograms_Sim44_Name",
                DescriptionKey = "SpPrograms_Sim44_Desc",
                Kind = SpProgramKind.Internal,
            },
            new SpProgramInfo
            {
                Id = OqcId,
                Zone = SpProgramZone.Sap,
                NameKey = "SpPrograms_Oqc_Name",
                DescriptionKey = "SpPrograms_Oqc_Desc",
                // 原生查询（SQL 还原自原程式），不再依赖 C_SII51 运行时；原程式仍可从页面里打开
                Kind = SpProgramKind.Internal,
                DefaultPath = @"C:\actelap\C_SII51.EXE",
            },
            new SpProgramInfo
            {
                Id = InventoryId,
                Zone = SpProgramZone.Sap,
                NameKey = "SpPrograms_Inventory_Name",
                DescriptionKey = "SpPrograms_Inventory_Desc",
                // 原生查询（还原自 C_IVI33）
                Kind = SpProgramKind.Internal,
                DefaultPath = @"C:\acbelap\C_IVI33.EXE",
            },
            new SpProgramInfo
            {
                Id = OrtElabId,
                Zone = SpProgramZone.Sap,
                NameKey = "SpPrograms_OrtElab_Name",
                DescriptionKey = "SpPrograms_OrtElab_Desc",
                // 原生页面（仿 C_SIM529 的 ORT e-Lab 管理系統）
                Kind = SpProgramKind.Internal,
                DefaultPath = @"C:\actelap\C_SIM529.EXE",
            },
            new SpProgramInfo
            {
                Id = MoWorkOrderId,
                Zone = SpProgramZone.Bap,
                NameKey = "SpPrograms_MoWorkOrder_Name",
                DescriptionKey = "SpPrograms_MoWorkOrder_Desc",
                // 原生查询（仿 C_IVI540_BL「小工令生產計劃查詢作業」）
                Kind = SpProgramKind.Internal,
                DefaultPath = @"C:\acbelap\C_IVI540_BL.EXE",
            },
            new SpProgramInfo
            {
                Id = PreIssueId,
                Zone = SpProgramZone.Bap,
                NameKey = "SpPrograms_PreIssue_Name",
                DescriptionKey = "SpPrograms_PreIssue_Desc",
                // 原生查询（原 C_IVR621_BL：IVM530_MP / IVM530_MP_MTL；不是材料領退的 IVM530）
                Kind = SpProgramKind.Internal,
                DefaultPath = @"C:\acbelap\C_IVR621_BL.EXE",
            },
        ];
    }
}
