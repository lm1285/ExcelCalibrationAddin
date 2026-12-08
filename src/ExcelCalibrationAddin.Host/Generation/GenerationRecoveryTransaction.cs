using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelCalibrationAddin.Host.Generation
{
    public sealed class GenerationRestoreAction
    {
        public string Location { get; set; }
        public Action Restore { get; set; }
    }

    public sealed class GenerationRecoveryException : InvalidOperationException
    {
        public IReadOnlyList<string> FailedLocations { get; }

        public GenerationRecoveryException(IReadOnlyList<string> failures)
            : base("生成失败，以下位置未能恢复。已阻断该工作簿后续生成，请核对并恢复原始数据后重新启动 Excel：" +
                   Environment.NewLine + string.Join(Environment.NewLine, failures))
        {
            FailedLocations = failures;
        }
    }

    public sealed class GenerationRecoveryTransaction : IDisposable
    {
        private readonly IReadOnlyList<GenerationRestoreAction> _actions;
        private readonly Action<GenerationRecoveryException> _onFailure;
        private bool _completed;

        public GenerationRecoveryTransaction(IEnumerable<GenerationRestoreAction> actions,
            Action<GenerationRecoveryException> onFailure = null)
        {
            _actions = (actions ?? Enumerable.Empty<GenerationRestoreAction>()).ToList();
            _onFailure = onFailure;
        }

        public void Commit() { _completed = true; }

        public void Dispose()
        {
            if (_completed) return;
            _completed = true;
            var failures = new List<string>();
            foreach (var action in _actions.Reverse())
            {
                try { action.Restore(); }
                catch (Exception exception) { failures.Add(action.Location + "：" + exception.Message); }
            }
            if (failures.Count == 0) return;
            var error = new GenerationRecoveryException(failures.AsReadOnly());
            _onFailure?.Invoke(error);
            throw error;
        }
    }
}
