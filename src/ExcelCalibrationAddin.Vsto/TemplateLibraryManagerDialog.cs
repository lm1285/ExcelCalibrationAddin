using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Repositories;
using ExcelCalibrationAddin.Host.UseCases;
using ExcelCalibrationAddin.Host.ViewModels;

namespace ExcelCalibrationAddin.Vsto
{
    internal sealed class TemplateLibraryManagerDialog : Form
    {
        private const int StatusColumnIndex = 4;

        private readonly Func<IReadOnlyList<SavedTemplateInfo>> _loadTemplates;
        private readonly Func<string, TemplateLifecycleStatus, bool> _updateTemplateStatus;
        private readonly Func<string, bool> _deleteTemplate;
        private readonly Func<string, GenerationConfiguration> _loadTemplateGenerationConfiguration;
        private readonly Func<string, GenerationConfiguration, bool> _updateTemplateGenerationConfiguration;
        private readonly Func<string, bool> _exportDiagnostics;
        private readonly Func<GenerationConfiguration> _loadGlobalGenerationConfiguration;
        private readonly Func<SavedTemplateInfo, bool> _editTemplate;
        private readonly Func<SavedTemplateInfo, bool> _viewTemplate;
        private readonly Func<string, IReadOnlyList<SampleDataVersion>> _loadSampleVersions;
        private readonly Func<long, bool> _deleteSampleVersion;
        private readonly Func<IReadOnlyList<FormulaRuleDefinition>> _loadFormulaRules;
        private readonly Action<FormulaRuleDefinition> _saveFormulaRule;
        private readonly Func<string, string, bool> _exportTemplatePackage;
        private readonly Func<string, TemplateSaveResult> _importTemplatePackage;
        private readonly DataGridView _templateGrid = new DataGridView();
        private readonly TextBox _searchBox = new TextBox();
        private readonly Label _summaryLabel = new Label();
        private readonly Label _detailsLabel = new Label();
        private List<SavedTemplateInfo> _allTemplates = new List<SavedTemplateInfo>();

        private bool _loading;

        public TemplateLibraryManagerDialog(
            Func<IReadOnlyList<SavedTemplateInfo>> loadTemplates,
            Func<string, TemplateLifecycleStatus, bool> updateTemplateStatus,
            Func<string, bool> deleteTemplate,
            Func<string, GenerationConfiguration> loadTemplateGenerationConfiguration,
            Func<string, GenerationConfiguration, bool> updateTemplateGenerationConfiguration,
            Func<string, bool> exportDiagnostics,
            Func<GenerationConfiguration> loadGlobalGenerationConfiguration,
            Func<SavedTemplateInfo, bool> editTemplate,
            Func<SavedTemplateInfo, bool> viewTemplate,
            Func<string, IReadOnlyList<SampleDataVersion>> loadSampleVersions,
            Func<long, bool> deleteSampleVersion,
            Func<IReadOnlyList<FormulaRuleDefinition>> loadFormulaRules,
            Action<FormulaRuleDefinition> saveFormulaRule,
            Func<string, string, bool> exportTemplatePackage,
            Func<string, TemplateSaveResult> importTemplatePackage)
        {
            _loadTemplates = loadTemplates ?? throw new ArgumentNullException(nameof(loadTemplates));
            _updateTemplateStatus = updateTemplateStatus ?? throw new ArgumentNullException(nameof(updateTemplateStatus));
            _deleteTemplate = deleteTemplate ?? throw new ArgumentNullException(nameof(deleteTemplate));
            _loadTemplateGenerationConfiguration = loadTemplateGenerationConfiguration ?? throw new ArgumentNullException(nameof(loadTemplateGenerationConfiguration));
            _updateTemplateGenerationConfiguration = updateTemplateGenerationConfiguration ?? throw new ArgumentNullException(nameof(updateTemplateGenerationConfiguration));
            _exportDiagnostics = exportDiagnostics ?? throw new ArgumentNullException(nameof(exportDiagnostics));
            _loadGlobalGenerationConfiguration = loadGlobalGenerationConfiguration ?? throw new ArgumentNullException(nameof(loadGlobalGenerationConfiguration));
            _editTemplate = editTemplate ?? throw new ArgumentNullException(nameof(editTemplate));
            _viewTemplate = viewTemplate ?? editTemplate;
            _loadSampleVersions = loadSampleVersions ?? throw new ArgumentNullException(nameof(loadSampleVersions));
            _deleteSampleVersion = deleteSampleVersion ?? throw new ArgumentNullException(nameof(deleteSampleVersion));
            _loadFormulaRules = loadFormulaRules ?? throw new ArgumentNullException(nameof(loadFormulaRules));
            _saveFormulaRule = saveFormulaRule ?? throw new ArgumentNullException(nameof(saveFormulaRule));
            _exportTemplatePackage = exportTemplatePackage ?? throw new ArgumentNullException(nameof(exportTemplatePackage));
            _importTemplatePackage = importTemplatePackage ?? throw new ArgumentNullException(nameof(importTemplatePackage));

            InitializeLayout();
            LoadTemplates();
        }

        private void InitializeLayout()
        {
            Text = "模板库管理";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(1190, 480);
            Font = new Font("Microsoft YaHei UI", 9F);

            var searchLabel = new Label
            {
                Text = "筛选",
                Location = new Point(18, 18),
                AutoSize = true
            };
            _searchBox.Location = new Point(58, 14);
            _searchBox.Size = new Size(220, 24);
            _searchBox.TextChanged += (sender, args) => ApplyTemplateFilter();


            _summaryLabel.Location = new Point(290, 18);
            _summaryLabel.Size = new Size(880, 22);
            _summaryLabel.ForeColor = Color.DimGray;
            _summaryLabel.TextAlign = ContentAlignment.MiddleLeft;

            _detailsLabel.Location = new Point(18, 354);
            _detailsLabel.Size = new Size(1154, 42);
            _detailsLabel.ForeColor = Color.DimGray;
            _detailsLabel.AutoEllipsis = true;

            _templateGrid.Location = new Point(18, 48);
            _templateGrid.Size = new Size(1154, 298);
            _templateGrid.AllowUserToAddRows = false;
            _templateGrid.AllowUserToDeleteRows = false;
            _templateGrid.AllowUserToResizeRows = false;
            _templateGrid.AutoGenerateColumns = false;
            _templateGrid.BackgroundColor = Color.White;
            _templateGrid.BorderStyle = BorderStyle.FixedSingle;
            _templateGrid.MultiSelect = false;
            _templateGrid.ReadOnly = false;
            _templateGrid.RowHeadersVisible = false;
            _templateGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _templateGrid.EditMode = DataGridViewEditMode.EditOnEnter;
            _templateGrid.CurrentCellDirtyStateChanged += TemplateGrid_CurrentCellDirtyStateChanged;
            _templateGrid.CellValueChanged += TemplateGrid_CellValueChanged;
            _templateGrid.SelectionChanged += (sender, args) => UpdateSelectedTemplateDetails();

            _templateGrid.Columns.Add(CreateTextColumn("模板名称", 210, true));
            _templateGrid.Columns.Add(CreateTextColumn("\u6a21\u677f\u540d\u79f0", 155, true));
            _templateGrid.Columns.Add(CreateTextColumn("\u72ec\u7acb\u547d\u540d", 140, true));
            _templateGrid.Columns.Add(CreateTextColumn("\u6a21\u677f\u7f16\u7801", 115, true));
            _templateGrid.Columns.Add(CreateStatusColumn());
            _templateGrid.Columns.Add(CreateTextColumn("版本", 58, true));
            _templateGrid.Columns.Add(CreateTextColumn("规则数", 60, true));
            _templateGrid.Columns.Add(CreateTextColumn("更新时间", 140, true));
            _templateGrid.Columns.Add(CreateTextColumn("指纹", 120, true));

            _templateGrid.Columns[0].HeaderText = "\u6d4b\u91cf\u9886\u57df";

            var exportButton = new Button
            {
                Text = "导出诊断包",
                Location = new Point(18, 414),
                Size = new Size(132, 30)
            };
            exportButton.Click += ExportButton_Click;

            var deleteButton = new Button
            {
                Text = "废止",
                Location = new Point(160, 414),
                Size = new Size(84, 30)
            };
            deleteButton.Click += DeleteButton_Click;

            var editButton = new Button
            {
                Text = "编辑模板",
                Location = new Point(552, 414),
                Size = new Size(100, 30)
            };
            editButton.Click += EditButton_Click;

            var viewButton = new Button
            {
                Text = "查看模板",
                Location = new Point(444, 414),
                Size = new Size(100, 30)
            };
            viewButton.Click += ViewButton_Click;

            var sampleButton = new Button
            {
                Text = "样本数据",
                Location = new Point(660, 414),
                Size = new Size(100, 30)
            };
            sampleButton.Click += SampleButton_Click;

            var configButton = new Button
            {
                Text = "独立配置",
                Location = new Point(252, 414),
                Size = new Size(92, 30)
            };
            configButton.Click += ConfigureButton_Click;

            var resetConfigButton = new Button
            {
                Text = "使用全局",
                Location = new Point(352, 414),
                Size = new Size(84, 30)
            };
            resetConfigButton.Click += ResetConfigurationButton_Click;

            var formulaButton = new Button
            {
                Text = "公式规则",
                Location = new Point(768, 414),
                Size = new Size(100, 30)
            };
            formulaButton.Click += FormulaButton_Click;

            var exportPackageButton = new Button
            {
                Text = "导出模板包",
                Location = new Point(876, 414),
                Size = new Size(100, 30)
            };
            exportPackageButton.Click += ExportTemplatePackageButton_Click;

            var importPackageButton = new Button
            {
                Text = "导入模板包",
                Location = new Point(984, 414),
                Size = new Size(76, 30)
            };
            importPackageButton.Click += ImportTemplatePackageButton_Click;

            var closeButton = new Button
            {
                Text = "关闭",
                DialogResult = DialogResult.Cancel,
                Location = new Point(1068, 414),
                Size = new Size(84, 30)
            };

            Controls.Add(_templateGrid);
            Controls.Add(searchLabel);
            Controls.Add(_searchBox);
            Controls.Add(_summaryLabel);
            Controls.Add(_detailsLabel);
            Controls.Add(exportButton);
            Controls.Add(deleteButton);
            Controls.Add(viewButton);
            Controls.Add(editButton);
            Controls.Add(sampleButton);
            Controls.Add(configButton);
            Controls.Add(resetConfigButton);
            Controls.Add(formulaButton);
            Controls.Add(exportPackageButton);
            Controls.Add(importPackageButton);
            Controls.Add(closeButton);
            CancelButton = closeButton;
        }

        private void FormulaButton_Click(object sender, EventArgs e)
        {
            using (var dialog = new FormulaRuleCatalogDialog(_loadFormulaRules, _saveFormulaRule))
            {
                dialog.ShowDialog(this);
            }
        }

        private void ExportTemplatePackageButton_Click(object sender, EventArgs e)
        {
            var template = GetSelectedTemplate();
            if (template == null)
            {
                MessageBox.Show("请先选择一个模板。", "模板包", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (var dialog = new SaveFileDialog
            {
                Filter = "模板包 (*.json)|*.json|所有文件 (*.*)|*.*",
                FileName = $"template-package-{template.Version}-{DateTime.Now:yyyyMMddHHmmss}.json",
                AddExtension = true,
                DefaultExt = "json"
            })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    if (_exportTemplatePackage(template.ExactFingerprint, dialog.FileName))
                        MessageBox.Show("模板包已导出。", "模板包", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    else
                        MessageBox.Show("模板包导出失败。", "模板包", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"模板包导出失败：{ex.Message}", "模板包", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private void ImportTemplatePackageButton_Click(object sender, EventArgs e)
        {
            using (var dialog = new OpenFileDialog
            {
                Filter = "模板包 (*.json)|*.json|所有文件 (*.*)|*.*",
                Multiselect = false
            })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    var result = _importTemplatePackage(dialog.FileName);
                    MessageBox.Show(result?.Message ?? "模板包已导入。", "模板包", MessageBoxButtons.OK,
                        result?.SavedToLocal == true ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
                    if (result?.SavedToLocal == true) LoadTemplates();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"模板包导入失败：{ex.Message}", "模板包", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private static DataGridViewTextBoxColumn CreateTextColumn(string headerText, int width, bool readOnly)
        {
            return new DataGridViewTextBoxColumn
            {
                HeaderText = headerText,
                Width = width,
                ReadOnly = readOnly,
                SortMode = DataGridViewColumnSortMode.NotSortable
            };
        }

        private static DataGridViewComboBoxColumn CreateStatusColumn()
        {
            var column = new DataGridViewComboBoxColumn
            {
                HeaderText = "状态",
                Width = 90,
                FlatStyle = FlatStyle.Flat,
                SortMode = DataGridViewColumnSortMode.NotSortable
            };
            column.Items.Add(TranslateStatus(TemplateLifecycleStatus.Enabled));
            column.Items.Add(TranslateStatus(TemplateLifecycleStatus.Disabled));
            column.Items.Add(TranslateStatus(TemplateLifecycleStatus.Obsolete));
            return column;
        }

        private void LoadTemplates()
        {
            _loading = true;
            try
            {
                _allTemplates = (_loadTemplates() ?? new List<SavedTemplateInfo>()).ToList();
            }
            finally
            {
                _loading = false;
            }

            ApplyTemplateFilter();
        }

        private void ApplyTemplateFilter()
        {
            if (_loading)
            {
                return;
            }

            var search = (_searchBox.Text ?? string.Empty).Trim();
            var templates = _allTemplates
                .Where(item => string.IsNullOrWhiteSpace(search) || MatchesSearch(item, search))
                .OrderBy(item => item.DirectoryMetadata?.MeasurementDomain ?? string.Empty)
                .ThenBy(item => item.DirectoryMetadata?.TemplateName ?? item.TemplateName)
                .ThenBy(item => item.DirectoryMetadata?.VariantName ?? string.Empty)
                .ToList();

            _loading = true;
            try
            {
                _templateGrid.Rows.Clear();
                foreach (var template in templates
                    .OrderBy(item => item.DirectoryMetadata?.MeasurementDomain ?? string.Empty)
                    .ThenBy(item => item.DirectoryMetadata?.TemplateName ?? item.TemplateName)
                    .ThenBy(item => item.DirectoryMetadata?.VariantName ?? string.Empty))
                {
                    var metadata = template.DirectoryMetadata ?? new TemplateDirectoryMetadata();
                    var displayName = string.IsNullOrWhiteSpace(metadata.MeasurementDomain)
                        ? "\u672a\u5206\u7c7b"
                        : metadata.MeasurementDomain;

                    var rowIndex = _templateGrid.Rows.Add(
                        displayName,
                        string.IsNullOrWhiteSpace(metadata.TemplateName) ? template.TemplateName : metadata.TemplateName,
                        string.IsNullOrWhiteSpace(metadata.VariantName) ? "\u9ed8\u8ba4\u65b9\u6848" : metadata.VariantName,
                        metadata.TemplateCode ?? string.Empty,
                        TranslateStatus(template.Status),
                        template.Version > 0 ? $"v{template.Version}" : "本地",
                        template.RuleCount.ToString(),
                        ResolveUpdatedAt(template).ToLocalTime().ToString("yyyy-MM-dd HH:mm"),
                        ShortenFingerprint(template.ExactFingerprint));
                    _templateGrid.Rows[rowIndex].Tag = template;
                }

                _summaryLabel.Text = BuildSummary(_allTemplates, templates);
                UpdateSelectedTemplateDetails();
            }
            finally
            {
                _loading = false;
            }
        }

        private static bool MatchesSearch(SavedTemplateInfo template, string search)
        {
            var metadata = template?.DirectoryMetadata;
            return ContainsIgnoreCase(template?.TemplateName, search) ||
                ContainsIgnoreCase(metadata?.MeasurementDomain, search) ||
                ContainsIgnoreCase(metadata?.TemplateName, search) ||
                ContainsIgnoreCase(metadata?.VariantName, search) ||
                ContainsIgnoreCase(metadata?.TemplateCode, search) ||
                ContainsIgnoreCase(template?.TemplateId, search) ||
                ContainsIgnoreCase(template?.ExactFingerprint, search);
        }

        private static bool ContainsIgnoreCase(string value, string search)
        {
            return !string.IsNullOrWhiteSpace(value) &&
                value.IndexOf(search ?? string.Empty, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static DateTime ResolveUpdatedAt(SavedTemplateInfo template)
        {
            return template?.UpdatedAt ?? DateTime.MinValue;
        }

        private static string BuildSummary(IReadOnlyList<SavedTemplateInfo> all, IReadOnlyList<SavedTemplateInfo> visible)
        {
            var templates = all ?? new List<SavedTemplateInfo>();
            return $"显示 {visible?.Count ?? 0}/{templates.Count} 个模板。";
        }

        private void UpdateSelectedTemplateDetails()
        {
            var template = GetSelectedTemplate();
            if (template == null)
            {
                _detailsLabel.Text = "选择模板后可查看版本和指纹。";
                return;
            }

            var version = template.Version > 0 ? $"v{template.Version}" : "本地草稿";
            _detailsLabel.Text = $"{template.TemplateName} · {version} · 指纹 {ShortenFingerprint(template.ExactFingerprint)} · {TranslateStatus(template.Status)}";
        }

        private void TemplateGrid_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        {
            if (_templateGrid.IsCurrentCellDirty && _templateGrid.CurrentCell.ColumnIndex == StatusColumnIndex)
            {
                _templateGrid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            }
        }

        private void TemplateGrid_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (_loading || e.RowIndex < 0 || e.ColumnIndex != StatusColumnIndex)
            {
                return;
            }

            var row = _templateGrid.Rows[e.RowIndex];
            var template = row.Tag as SavedTemplateInfo;
            if (template == null)
            {
                return;
            }

            var statusText = Convert.ToString(row.Cells[StatusColumnIndex].Value);
            var status = ParseStatus(statusText);
            if (template.Status == status)
            {
                return;
            }

            if (_updateTemplateStatus(template.ExactFingerprint, status))
            {
                template.Status = status;
                row.Tag = template;
                return;
            }

            MessageBox.Show("模板状态更新失败。", "模板库管理", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            LoadTemplates();
        }

        private void ExportButton_Click(object sender, EventArgs e)
        {
            using (var dialog = new SaveFileDialog
            {
                Filter = "诊断包 (*.zip)|*.zip|所有文件 (*.*)|*.*",
                FileName = $"excel-calibration-diagnostics-{DateTime.Now:yyyyMMddHHmmss}.zip",
                AddExtension = true,
                DefaultExt = "zip"
            })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }

                try
                {
                    _exportDiagnostics(dialog.FileName);
                    MessageBox.Show("诊断包已导出。", "诊断包", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"诊断包导出失败：{ex.Message}", "诊断包", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private void DeleteButton_Click(object sender, EventArgs e)
        {
            var template = GetSelectedTemplate();
            if (template == null)
            {
                MessageBox.Show("请先选择一个模板。", "模板库管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var confirm = MessageBox.Show(
                $"确定废止模板“{template.TemplateName}”吗？废止版本会保留在本地历史记录中，不能重新启用。",
                "模板库管理",
                MessageBoxButtons.OKCancel,
                MessageBoxIcon.Question);
            if (confirm != DialogResult.OK)
            {
                return;
            }

            if (_deleteTemplate(template.ExactFingerprint))
            {
                LoadTemplates();
                return;
            }

            MessageBox.Show("模板不存在或已被删除。", "模板库管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
            LoadTemplates();
        }

        private void EditButton_Click(object sender, EventArgs e)
        {
            var template = GetSelectedTemplate();
            if (template == null)
            {
                MessageBox.Show("请先选择一个模板。", "模板库管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (!_editTemplate(template))
            {
                return;
            }
            DialogResult = DialogResult.OK;
            Close();
        }

        private void ViewButton_Click(object sender, EventArgs e)
        {
            var template = GetSelectedTemplate();
            if (template == null)
            {
                MessageBox.Show("请先选择一个模板。", "模板库管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // Viewing follows the recognition flow: the task pane is opened in
            // read-only mode and cannot accidentally create a new draft.
            _viewTemplate(template);
        }

        private void SampleButton_Click(object sender, EventArgs e)
        {
            var template = GetSelectedTemplate();
            if (template == null)
            {
                MessageBox.Show("请先选择一个模板。", "样本数据", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (var dialog = new SampleDataVersionDialog(
                _loadSampleVersions(template.ExactFingerprint),
                _deleteSampleVersion))
            {
                dialog.ShowDialog(this);
            }
        }

        private void ConfigureButton_Click(object sender, EventArgs e)
        {
            var template = GetSelectedTemplate();
            if (template == null)
            {
                MessageBox.Show("请先选择一个模板。", "模板库管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var globalConfiguration = _loadGlobalGenerationConfiguration();
            var savedConfiguration = _loadTemplateGenerationConfiguration(template.ExactFingerprint);
            var configuration = ExcelCalibrationAddin.Core.Services.GenerationConfigurationResolver.Resolve(globalConfiguration, savedConfiguration).Configuration;

            using (var dialog = new RandomGenerationConfigurationDialog(configuration))
            {
                if (dialog.ShowDialog() != DialogResult.OK)
                {
                    return;
                }

                var editedConfiguration = dialog.Configuration;
                var changed = ExcelCalibrationAddin.Core.Services.GenerationConfigurationResolver.Difference(configuration, editedConfiguration);
                editedConfiguration.OverriddenProperties = savedConfiguration != null && savedConfiguration.OverriddenProperties == null
                    ? null : (savedConfiguration?.OverriddenProperties ?? new List<string>()).Concat(changed.Values.Keys).Distinct().ToList();
                if (_updateTemplateGenerationConfiguration(template.ExactFingerprint, editedConfiguration))
                {
                    LoadTemplates();
                    return;
                }
            }

            MessageBox.Show("模板随机数配置保存失败。", "模板库管理", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private void ResetConfigurationButton_Click(object sender, EventArgs e)
        {
            var template = GetSelectedTemplate();
            if (template == null)
            {
                MessageBox.Show("请先选择一个模板。", "模板库管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (!template.HasGenerationConfigurationOverride)
            {
                MessageBox.Show("当前模板已使用全局随机数配置。", "模板库管理", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var confirm = MessageBox.Show(
                $"确定将模板“{template.TemplateName}”改为使用全局随机数配置吗？",
                "模板库管理",
                MessageBoxButtons.OKCancel,
                MessageBoxIcon.Question);
            if (confirm != DialogResult.OK)
            {
                return;
            }

            if (_updateTemplateGenerationConfiguration(template.ExactFingerprint, null))
            {
                LoadTemplates();
                return;
            }

            MessageBox.Show("模板随机数配置更新失败。", "模板库管理", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private SavedTemplateInfo GetSelectedTemplate()
        {
            if (_templateGrid.SelectedRows.Count == 0)
            {
                return null;
            }

            return _templateGrid.SelectedRows[0].Tag as SavedTemplateInfo;
        }

        private static TemplateLifecycleStatus ParseStatus(string status)
        {
            if (string.Equals(status, "废止", StringComparison.Ordinal))
            {
                return TemplateLifecycleStatus.Obsolete;
            }

            if (string.Equals(status, "停用", StringComparison.Ordinal))
            {
                return TemplateLifecycleStatus.Disabled;
            }

            return TemplateLifecycleStatus.Enabled;
        }

        private static string TranslateStatus(TemplateLifecycleStatus status)
        {
            switch (status)
            {
                case TemplateLifecycleStatus.Disabled:
                    return "停用";
                case TemplateLifecycleStatus.Obsolete:
                    return "废止";
                default:
                    return "启用";
            }
        }

        private static string ShortenFingerprint(string fingerprint)
        {
            if (string.IsNullOrWhiteSpace(fingerprint) || fingerprint.Length <= 16)
            {
                return fingerprint ?? string.Empty;
            }

            return fingerprint.Substring(0, 16);
        }
    }
}
