using System.Collections.Generic;

namespace ExcelCalibrationAddin.Contracts
{
    public sealed class FormulaCapabilityReport
    {
        public string Location { get; set; }
        public string Formula { get; set; }
        public string Evidence { get; set; } = "待检查";
        public string Structure { get; set; } = "待检查";
        public string CurrentValue { get; set; } = "待读取";
        public string FeasibleDomain { get; set; } = "未声明求逆能力";
        public string CandidateValidation { get; set; } = "待本轮 Excel 试算";
        public List<string> Diagnostics { get; set; } = new List<string>();
    }
}
