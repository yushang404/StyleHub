using System;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace StyleHub.Models
{
    public enum StyleKind
    {
        Paragraph = 1,
        Character = 2,
        Linked = 3
    }

    public enum ConflictResolutionAction
    {
        Overwrite,
        Rename,
        Skip,
        Cancel
    }

    public class ConflictResolutionResult
    {
        public ConflictResolutionAction Action { get; set; }
        public string NewStyleName { get; set; }
        public bool ApplyToAll { get; set; }
    }

    /// <summary>
    /// 批量导入或同步时的冲突决策上下文，支持“对后续冲突应用相同操作”。
    /// </summary>
    public class BatchConflictContext
    {
        public bool HasStickyAction { get; private set; }
        public ConflictResolutionAction StickyAction { get; private set; }
        public bool IsBatchOperation { get; private set; }

        public BatchConflictContext(bool isBatchOperation)
        {
            IsBatchOperation = isBatchOperation;
        }

        public void RecordStickyAction(ConflictResolutionAction action)
        {
            if (action == ConflictResolutionAction.Overwrite ||
                action == ConflictResolutionAction.Skip ||
                action == ConflictResolutionAction.Rename)
            {
                HasStickyAction = true;
                StickyAction = action;
            }
        }
    }

    [DataContract]
    public class StyleFormatSummary
    {
        [DataMember] public string FontNameFarEast { get; set; }
        [DataMember] public string FontNameAscii { get; set; }
        [DataMember] public float FontSize { get; set; }
        [DataMember] public bool Bold { get; set; }
        [DataMember] public bool Italic { get; set; }
        [DataMember] public bool Underline { get; set; }
        [DataMember] public string ColorHex { get; set; }
        [DataMember] public string Alignment { get; set; }
        [DataMember] public float LineSpacing { get; set; }
        [DataMember] public int LineSpacingRule { get; set; }
        [DataMember] public float SpaceBefore { get; set; }
        [DataMember] public float SpaceAfter { get; set; }
        [DataMember] public float FirstLineIndent { get; set; }
        [DataMember] public float LeftIndent { get; set; }
        [DataMember] public float RightIndent { get; set; }
        [DataMember] public int OutlineLevel { get; set; }
        [DataMember] public string BasedOn { get; set; }
        [DataMember] public string NextParagraphStyle { get; set; }

        public bool IsEquivalentTo(StyleFormatSummary other)
        {
            if (other == null) return false;
            return string.Equals(FontNameFarEast ?? "", other.FontNameFarEast ?? "", StringComparison.OrdinalIgnoreCase)
                && string.Equals(FontNameAscii ?? "", other.FontNameAscii ?? "", StringComparison.OrdinalIgnoreCase)
                && Math.Abs(FontSize - other.FontSize) < 0.1f
                && Bold == other.Bold
                && Italic == other.Italic
                && Underline == other.Underline
                && string.Equals(ColorHex ?? "", other.ColorHex ?? "", StringComparison.OrdinalIgnoreCase)
                && string.Equals(Alignment ?? "", other.Alignment ?? "", StringComparison.OrdinalIgnoreCase)
                && LineSpacingRule == other.LineSpacingRule
                && Math.Abs(LineSpacing - other.LineSpacing) < 0.2f
                && Math.Abs(SpaceBefore - other.SpaceBefore) < 0.2f
                && Math.Abs(SpaceAfter - other.SpaceAfter) < 0.2f
                && Math.Abs(FirstLineIndent - other.FirstLineIndent) < 0.5f
                && Math.Abs(LeftIndent - other.LeftIndent) < 0.5f
                && Math.Abs(RightIndent - other.RightIndent) < 0.5f;
        }

        public string FormatLineSpacingText()
        {
            // WdLineSpacing: 0=Single, 1=1.5Lines, 2=Double, 3=AtLeast, 4=Exactly, 5=Multiple
            switch (LineSpacingRule)
            {
                case 0: return "单倍行距";
                case 1: return "1.5倍行距";
                case 2: return "2倍行距";
                case 3: return LineSpacing > 0 ? string.Format("行距最小值{0:0.#}pt", LineSpacing) : "";
                case 4: return LineSpacing > 0 ? string.Format("固定行距{0:0.#}pt", LineSpacing) : "";
                case 5:
                    if (LineSpacing > 0)
                    {
                        float mult = LineSpacing / 12.0f;
                        return string.Format("多倍行距{0:0.##}倍", mult);
                    }
                    return "";
                default:
                    return LineSpacing > 0 ? string.Format("行距{0:0.#}pt", LineSpacing) : "";
            }
        }

        public string ToReadableDescription()
        {
            var parts = new List<string>();
            if (!string.IsNullOrWhiteSpace(FontNameFarEast))
                parts.Add("中文:" + FontNameFarEast);
            if (!string.IsNullOrWhiteSpace(FontNameAscii) && FontNameAscii != FontNameFarEast)
                parts.Add("西文:" + FontNameAscii);
            if (FontSize > 0)
                parts.Add(string.Format("{0:0.#}pt", FontSize));
            if (Bold) parts.Add("加粗");
            if (Italic) parts.Add("斜体");
            if (Underline) parts.Add("下划线");
            if (!string.IsNullOrWhiteSpace(ColorHex) && ColorHex != "#000000")
                parts.Add("颜色:" + ColorHex);
            if (!string.IsNullOrWhiteSpace(Alignment))
                parts.Add(Alignment);

            string lsText = FormatLineSpacingText();
            if (!string.IsNullOrWhiteSpace(lsText))
                parts.Add(lsText);

            if (SpaceBefore > 0 || SpaceAfter > 0)
                parts.Add(string.Format("段前{0:0.#}pt/段后{1:0.#}pt", SpaceBefore, SpaceAfter));
            if (Math.Abs(FirstLineIndent) > 0.5f)
                parts.Add(string.Format("首行缩进{0:0.#}pt", FirstLineIndent));
            if (Math.Abs(LeftIndent) > 0.5f)
                parts.Add(string.Format("左缩进{0:0.#}pt", LeftIndent));
            if (Math.Abs(RightIndent) > 0.5f)
                parts.Add(string.Format("右缩进{0:0.#}pt", RightIndent));
            if (OutlineLevel >= 1 && OutlineLevel <= 9)
                parts.Add(string.Format("大纲{0}级", OutlineLevel));

            return string.Join(" · ", parts);
        }
    }

    [DataContract]
    public class StyleEntry
    {
        [DataMember] public string Id { get; set; }
        [DataMember] public string Name { get; set; }
        [DataMember] public StyleKind Kind { get; set; }
        [DataMember] public string Category { get; set; }
        [DataMember] public bool IsQuickStyle { get; set; }
        [DataMember] public string SourceDocument { get; set; }
        [DataMember] public string CollectedAt { get; set; }
        [DataMember] public StyleFormatSummary Format { get; set; }

        public string KindDisplayName
        {
            get
            {
                switch (Kind)
                {
                    case StyleKind.Paragraph: return "段落";
                    case StyleKind.Character: return "字符";
                    case StyleKind.Linked: return "链接";
                    default: return "未知";
                }
            }
        }
    }

    [DataContract]
    public class StyleLibrary
    {
        [DataMember] public string Id { get; set; }
        [DataMember] public string Name { get; set; }
        [DataMember] public string Description { get; set; }
        [DataMember] public string TemplateFileName { get; set; }
        [DataMember] public string CreatedAt { get; set; }
        [DataMember] public string UpdatedAt { get; set; }
        [DataMember] public List<StyleEntry> Styles { get; set; }

        public StyleLibrary()
        {
            Styles = new List<StyleEntry>();
        }

        public override string ToString()
        {
            return Name ?? "(未命名样式库)";
        }
    }

    [DataContract]
    public class LibraryIndexData
    {
        [DataMember] public int SchemaVersion { get; set; }
        [DataMember] public List<StyleLibrary> Libraries { get; set; }

        public LibraryIndexData()
        {
            SchemaVersion = 1;
            Libraries = new List<StyleLibrary>();
        }
    }

    [DataContract]
    public class UserSettings
    {
        [DataMember] public string ActiveLibraryId { get; set; }
        [DataMember] public bool ShowTaskPaneOnStartup { get; set; }
        [DataMember] public int TaskPaneWidth { get; set; }
        [DataMember] public string DefaultCategory { get; set; }

        public UserSettings()
        {
            ShowTaskPaneOnStartup = false;
            TaskPaneWidth = 370;
            DefaultCategory = "常用样式";
        }
    }

    public class DocumentStyleCandidate
    {
        public string Name { get; set; }
        public StyleKind Kind { get; set; }
        public bool BuiltIn { get; set; }
        public bool InUse { get; set; }
        public StyleFormatSummary Format { get; set; }
    }
}
