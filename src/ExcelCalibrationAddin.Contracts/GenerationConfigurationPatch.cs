using System;
using System.Collections.Generic;

namespace ExcelCalibrationAddin.Contracts
{
    public sealed class GenerationConfigurationPatch
    {
        public string Version { get; set; } = Guid.NewGuid().ToString("N");
        public Dictionary<string, string> Values { get; set; } = new Dictionary<string, string>(StringComparer.Ordinal);

        public static GenerationConfigurationPatch Clone(GenerationConfigurationPatch source) => source == null ? null :
            new GenerationConfigurationPatch { Version = source.Version, Values = new Dictionary<string, string>(source.Values) };
    }
}
