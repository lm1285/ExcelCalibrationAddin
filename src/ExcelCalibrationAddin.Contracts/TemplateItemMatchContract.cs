using System.Collections.Generic;
using System.Linq;

namespace ExcelCalibrationAddin.Contracts
{
    // Immutable version evidence; never contains live standard or measurement values.
    public sealed class TemplateItemMatchContract
    {
        public const int CurrentSchemaVersion = 2;

        public int SchemaVersion { get; set; } = 1;
        public string ItemKey { get; set; } = string.Empty;
        public List<string> TitlePath { get; set; } = new List<string>();
        public string StructureHash { get; set; } = string.Empty;
        public bool EvidenceComplete { get; set; }
        public string Diagnostic { get; set; } = string.Empty;
        public List<string> RequiredItemKeys { get; set; } = new List<string>();

        // Rebuilt from the current workbook for comparison with saved v1 evidence.
        public IReadOnlyList<string> LegacyStructureHashes { get; set; } = new List<string>();
        public bool ShouldSerializeLegacyStructureHashes() => false;

        public static TemplateItemMatchContract Clone(TemplateItemMatchContract source)
        {
            return source == null ? null : new TemplateItemMatchContract
            {
                SchemaVersion = source.SchemaVersion,
                ItemKey = source.ItemKey, StructureHash = source.StructureHash,
                TitlePath = source.TitlePath?.ToList() ?? new List<string>(),
                EvidenceComplete = source.EvidenceComplete, Diagnostic = source.Diagnostic,
                RequiredItemKeys = source.RequiredItemKeys?.ToList() ?? new List<string>()
            };
        }
    }
}
