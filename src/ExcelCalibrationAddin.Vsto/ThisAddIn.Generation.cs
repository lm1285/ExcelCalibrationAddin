using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading.Tasks;
using System.Threading;
using ExcelCalibrationAddin.Host.Generation;
using ExcelCalibrationAddin.Host.Vsto;
using ExcelCalibrationAddin.Host.ViewModels;

namespace ExcelCalibrationAddin.Vsto
{
    public partial class ThisAddIn
    {
        private const int GenerationRetryLimit = 100;
        private readonly Dictionary<string, string> _recoveryBlockedWorkbooks = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private int _generationInProgress;

        internal async Task GenerateRandomNumbersCurrentWorkbookAsync()
        {
            EnsureFacade();

            var workbook = this.Application?.ActiveWorkbook;
            if (workbook == null)
            {
                throw new InvalidOperationException("请先打开一个工作 Excel。");
            }
            EnsureManualRangesSaved(workbook.Name);
            var operationWorkbookKey = ResolveWorkbookKey(workbook);
            if (_recoveryBlockedWorkbooks.TryGetValue(operationWorkbookKey, out var recoveryFailure))
                throw new InvalidOperationException(recoveryFailure);
            if (Interlocked.Exchange(ref _generationInProgress, 1) == 1)
                throw new InvalidOperationException("当前生成尚未结束，请等待本次操作完成。");

            var totalWatch = Stopwatch.StartNew();
            WriteGenerationPerformanceLog($"start version={AddinVersion.Version} workbook={workbook.Name}");
            Trace.WriteLine($"[VSTO] GenerateRandom start. Version={AddinVersion.Version}, Workbook={workbook.Name}");

            _lastHighlightedRange = null;

            GenerationAuditSession audit = null;
            var transactionStarted = false;
            var committed = false;
            try
            {
                audit = new GenerationAuditSession(operationWorkbookKey, AddinVersion.Version);
                var generationOverride = Globals.Ribbons?.CalibrationRibbon?.GetSingleUseOverride();
                var workbookKey = ResolveWorkbookKey(workbook);
                // Revalidate current items and formula evidence before every operation.
                await MatchWorkbookIfAvailableAsync(workbook, force: true);
                EnsureManualRangesSaved(workbook.Name);

                if (!CanUseCachedGenerationState(workbookKey))
                {
                    throw new InvalidOperationException(
                        "当前工作簿未匹配到已启用的可生成模板。" + Environment.NewLine + _lastGenerationState?.MatchStatusDetail);
                }
                audit.SetTemplateFingerprint(_lastGenerationState.ExactFingerprint);

                this.Application.StatusBar = "校准助手：正在生成随机数...";
                System.Windows.Forms.Application.DoEvents();
                using (var performanceScope = new ExcelGenerationPerformanceScope(this.Application,
                    failure => _recoveryBlockedWorkbooks[operationWorkbookKey] = failure.Message))
                using (var transaction = new ExcelGenerationTransaction(workbook, _lastGenerationState.DraftRules,
                    failure => _recoveryBlockedWorkbooks[operationWorkbookKey] = failure.Message))
                {
                    transactionStarted = true;
                    TaskPaneState state = null;
                    for (var attempt = 1; attempt <= GenerationRetryLimit; attempt++)
                    {
                        try
                        {
                            state = TryGenerateFromCachedState(workbook, workbookKey, generationOverride);
                            if (state == null)
                            {
                                throw new InvalidOperationException("已匹配模板未包含可生成的规则。");
                            }

                            break;
                        }
                        catch (GenerationRetryException exception) when (attempt < GenerationRetryLimit)
                        {
                            audit.SetStatus("RetryRequired", exception.Message);
                            this.Application.StatusBar =
                                $"校准助手：误差结果为 0，正在自动重算（{attempt}/{GenerationRetryLimit}）...";
                            Trace.WriteLine(
                                $"[VSTO] Generation retry {attempt}/{GenerationRetryLimit}. {exception.Message}");
                            System.Windows.Forms.Application.DoEvents();
                        }
                    }

                    Globals.Ribbons?.CalibrationRibbon?.ClearSingleUseOverride();
                    transaction.Commit();
                    committed = true;
                    audit.SetStatus("Committed");
                    RememberGenerationState(workbookKey, state);
                    RefreshRandomRangeSummary(state.DraftRules, state.AppliedGenerationConfiguration);
                    ShowGenerationWarnings(state.GenerationWarningMessages);
                }

                this.Application.StatusBar = "校准助手：随机数生成完成";
                WriteGenerationPerformanceLog($"finished elapsed={totalWatch.ElapsedMilliseconds}ms");
                Trace.WriteLine($"[VSTO] GenerateRandom finished. Workbook={workbook.Name}, elapsed={totalWatch.ElapsedMilliseconds}ms");
            }
            catch (Exception exception)
            {
                if (exception is GenerationRecoveryException)
                    _recoveryBlockedWorkbooks[operationWorkbookKey] = exception.Message;
                try
                {
                    audit?.SetStatus(committed ? "CommittedWithPostProcessingFailure" :
                        exception is GenerationRecoveryException ? "RecoveryFailed" : transactionStarted ? "RolledBack" : "Rejected", exception.ToString());
                }
                catch (Exception auditFailure)
                {
                    throw new AggregateException("生成操作的最终审计状态无法保存，请核对工作簿和审计记录，勿自动重复生成。记录：" + audit?.RecordPath,
                        exception, auditFailure);
                }
                throw;
            }
            finally
            {
                audit?.Dispose();
                Volatile.Write(ref _generationInProgress, 0);
                WriteGenerationPerformanceLog($"exit elapsed={totalWatch.ElapsedMilliseconds}ms");
                Trace.WriteLine($"[VSTO] GenerateRandom exit elapsed={totalWatch.ElapsedMilliseconds}ms");
            }

        }

        private void ShowGenerationWarnings(IReadOnlyList<string> warnings)
        {
            var warningList = (warnings ?? new List<string>())
                .Where(item => !string.IsNullOrWhiteSpace(item))
                .Distinct(StringComparer.Ordinal)
                .ToList();
            if (warningList.Count == 0)
            {
                return;
            }

            var message = "生成过程中存在以下提示：" + Environment.NewLine + string.Join(Environment.NewLine, warningList);
            this.Application.StatusBar = "校准助手：生成完成，部分项目存在提示";
            System.Windows.Forms.MessageBox.Show(
                message,
                "校准助手",
                System.Windows.Forms.MessageBoxButtons.OK,
                System.Windows.Forms.MessageBoxIcon.Information);
        }

        private void EnsureManualRangesSaved(string workbookName)
        {
            if (_taskPaneControl?.HasUnsavedRangesForWorkbook(workbookName) == true)
                throw new InvalidOperationException("当前工作簿的人工捕捉区域有未保存的更改，请先保存模板，再生成随机数。");
        }
    }
}
