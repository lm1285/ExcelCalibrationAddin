using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Services;

namespace ExcelCalibrationAddin.Vsto
{
    internal sealed class FormulaRuleCatalogDialog : Form
    {
        private readonly Func<IReadOnlyList<FormulaRuleDefinition>> _loadRules;
        private readonly Action<FormulaRuleDefinition> _saveRule;
        private readonly DataGridView _grid = new DataGridView();

        public FormulaRuleCatalogDialog(Func<IReadOnlyList<FormulaRuleDefinition>> loadRules, Action<FormulaRuleDefinition> saveRule)
        {
            _loadRules = loadRules ?? throw new ArgumentNullException(nameof(loadRules));
            _saveRule = saveRule ?? throw new ArgumentNullException(nameof(saveRule));
            BuildLayout();
            LoadRules();
        }

        private void BuildLayout()
        {
            Text = "公式规则库";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(820, 430);
            Font = new Font("Microsoft YaHei UI", 9F);
            _grid.Location = new Point(16, 16);
            _grid.Size = new Size(788, 330);
            _grid.AllowUserToAddRows = false;
            _grid.AutoGenerateColumns = false;
            _grid.ReadOnly = true;
            _grid.RowHeadersVisible = false;
            _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            AddColumn("规则 ID", 170);
            AddColumn("名称", 170);
            AddColumn("类别", 130);
            AddColumn("状态", 90);
            AddColumn("版本", 60);
            AddColumn("案例数", 90);
            var add = Button("新建规则", 16, 365, 100);
            add.Click += (sender, args) => EditRule(null);
            var edit = Button("编辑规则", 124, 365, 100);
            edit.Click += (sender, args) => EditRule(SelectedRule());
            var close = Button("关闭", 704, 365, 100);
            close.DialogResult = DialogResult.Cancel;
            Controls.Add(_grid);
            Controls.Add(add);
            Controls.Add(edit);
            Controls.Add(close);
            CancelButton = close;
        }

        private void LoadRules()
        {
            _grid.Rows.Clear();
            foreach (var rule in _loadRules() ?? new List<FormulaRuleDefinition>())
            {
                var row = _grid.Rows[_grid.Rows.Add(rule.RuleId, rule.DisplayName, rule.CategoryKey, StatusText(rule.Status), rule.Version, rule.TestCases?.Count ?? 0)];
                row.Tag = rule;
            }
        }

        private void EditRule(FormulaRuleDefinition source)
        {
            using (var editor = new FormulaRuleEditorDialog(source))
            {
                if (editor.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    _saveRule(editor.Rule);
                    LoadRules();
                }
                catch (Exception exception)
                {
                    MessageBox.Show(this, exception.Message, "公式规则保存失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private FormulaRuleDefinition SelectedRule() => _grid.SelectedRows.Count == 0 ? null : _grid.SelectedRows[0].Tag as FormulaRuleDefinition;
        private void AddColumn(string name, int width) => _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = name, Width = width, ReadOnly = true });
        private static Button Button(string text, int x, int y, int width) => new Button { Text = text, Location = new Point(x, y), Size = new Size(width, 30) };
        private static string StatusText(FormulaRuleLifecycleStatus status) => status == FormulaRuleLifecycleStatus.InReview ? "待审核" : status == FormulaRuleLifecycleStatus.Approved ? "已批准" : status == FormulaRuleLifecycleStatus.Retired ? "已废止" : "草案";
    }

    internal sealed class FormulaRuleEditorDialog : Form
    {
        private readonly FormulaRuleDefinition _source;
        private readonly FormulaRuleCatalogService _service = new FormulaRuleCatalogService();
        private readonly TextBox _ruleId = new TextBox();
        private readonly TextBox _name = new TextBox();
        private readonly TextBox _category = new TextBox();
        private readonly TextBox _output = new TextBox();
        private readonly TextBox _description = new TextBox();
        private readonly ComboBox _status = new ComboBox();
        private readonly DataGridView _inputs = new DataGridView();
        private readonly DataGridView _tests = new DataGridView();
        private readonly ComboBox _operator = new ComboBox();
        private readonly ComboBox _left = new ComboBox();
        private readonly ComboBox _right = new ComboBox();
        private readonly Label _preview = new Label();

        public FormulaRuleDefinition Rule { get; private set; }

        public FormulaRuleEditorDialog(FormulaRuleDefinition source)
        {
            _source = source;
            BuildLayout();
            LoadRule(source ?? DefaultRule());
        }

        private void BuildLayout()
        {
            Text = "公式规则编辑器";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(1030, 710);
            Font = new Font("Microsoft YaHei UI", 9F);
            Label("规则 ID", 18, 18); TextBox(_ruleId, 90, 15, 230);
            Label("名称", 340, 18); TextBox(_name, 390, 15, 230);
            Label("类别", 640, 18); TextBox(_category, 690, 15, 300);
            Label("状态", 18, 52); _status.Location = new Point(90, 49); _status.Size = new Size(120, 26); _status.DropDownStyle = ComboBoxStyle.DropDownList; _status.Items.AddRange(new object[] { "草案", "待审核", "已批准", "已废止" }); Controls.Add(_status);
            Label("输出字段", 235, 52); TextBox(_output, 305, 49, 200);
            Label("说明", 18, 87); _description.Location = new Point(90, 84); _description.Size = new Size(900, 45); _description.Multiline = true; Controls.Add(_description);
            Label("输入字段（当前编辑器支持两个输入）", 18, 145); Grid(_inputs, 18, 170, 480, 130); _inputs.Columns.Add(Column("角色", 160)); _inputs.Columns.Add(Column("显示名称", 160)); _inputs.Columns.Add(Column("单位", 90)); _inputs.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "必填", Width = 60 });
            var addInput = Button("添加输入", 18, 305, 90); addInput.Click += (sender, args) => AddInput(); Controls.Add(addInput);
            var removeInput = Button("删除输入", 116, 305, 90); removeInput.Click += (sender, args) => Remove(_inputs); Controls.Add(removeInput);
            var refresh = Button("刷新表达式输入", 214, 305, 130); refresh.Click += (sender, args) => { Choices(); Tests(); }; Controls.Add(refresh);
            Label("表达式", 530, 145); Combo(_operator, 530, 170, 160, new[] { "输入", "加法", "减法", "乘法", "除法", "绝对值", "平均值", "最大值", "最小值" }); Combo(_left, 700, 170, 140, null); Combo(_right, 850, 170, 140, null);
            _operator.SelectedIndexChanged += (sender, args) => Preview(); _left.SelectedIndexChanged += (sender, args) => Preview(); _right.SelectedIndexChanged += (sender, args) => Preview();
            _preview.Location = new Point(530, 210); _preview.Size = new Size(460, 65); _preview.BorderStyle = BorderStyle.FixedSingle; _preview.BackColor = Color.White; _preview.Padding = new Padding(8); Controls.Add(_preview);
            Label("测试案例", 18, 345); Grid(_tests, 18, 370, 972, 220); _tests.Columns.Add(Column("名称", 130)); _tests.Columns.Add(Column("输入1", 120)); _tests.Columns.Add(Column("输入2", 120)); _tests.Columns.Add(Column("预期结果", 120)); _tests.Columns.Add(Column("容差", 100));
            var addTest = Button("添加案例", 18, 600, 90); addTest.Click += (sender, args) => _tests.Rows.Add("案例", "", "", "", "0.000001"); Controls.Add(addTest);
            var removeTest = Button("删除案例", 116, 600, 90); removeTest.Click += (sender, args) => Remove(_tests); Controls.Add(removeTest);
            Label("复杂 IF、VLOOKUP 等暂保存为模板公式证据，不在此处本地求值。", 250, 607);
            var save = Button("保存", 798, 665, 90); save.Click += Save; Controls.Add(save); var cancel = Button("取消", 900, 665, 90); cancel.DialogResult = DialogResult.Cancel; Controls.Add(cancel); AcceptButton = save; CancelButton = cancel;
        }

        private void LoadRule(FormulaRuleDefinition rule)
        {
            _ruleId.Text = rule.RuleId; _name.Text = rule.DisplayName; _category.Text = rule.CategoryKey; _output.Text = rule.OutputRole; _description.Text = rule.Description; _status.SelectedIndex = (int)rule.Status;
            foreach (var input in rule.Inputs ?? new List<FormulaRuleInput>()) _inputs.Rows.Add(input.Role, input.DisplayName, input.Unit, input.IsRequired);
            if (_inputs.Rows.Count == 0) { _inputs.Rows.Add("AverageMeasurement", "平均值", "", true); _inputs.Rows.Add("StandardValue", "标准值", "", true); }
            Choices(); LoadExpression(rule.Expression); Tests(rule.TestCases);
        }

        private void Save(object sender, EventArgs args)
        {
            try
            {
                var rule = BuildRule(); var validation = _service.Validate(rule);
                if (validation.Status != FormulaRuleCheckStatus.Valid) { MessageBox.Show(this, string.Join("\r\n", validation.Errors), "规则校验失败", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                var execution = _service.ExecuteTestCases(rule);
                if (execution.Status == FormulaRuleCheckStatus.Invalid) { MessageBox.Show(this, string.Join("\r\n", execution.Outcomes.Where(item => !item.Passed).Select(item => item.Name + "：" + item.Error)), "测试案例未通过", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                Rule = rule; DialogResult = DialogResult.OK; Close();
            }
            catch (Exception exception) { MessageBox.Show(this, exception.Message, "规则保存失败", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        private FormulaRuleDefinition BuildRule()
        {
            var inputs = _inputs.Rows.Cast<DataGridViewRow>().Where(row => !row.IsNewRow).Select(row => new FormulaRuleInput { Role = Convert.ToString(row.Cells[0].Value)?.Trim() ?? "", DisplayName = Convert.ToString(row.Cells[1].Value)?.Trim() ?? "", Unit = Convert.ToString(row.Cells[2].Value)?.Trim() ?? "", IsRequired = Convert.ToBoolean(row.Cells[3].Value ?? true) }).ToList();
            return new FormulaRuleDefinition { RuleId = _ruleId.Text.Trim(), Version = _source?.Version > 0 ? _source.Version + 1 : 1, DisplayName = _name.Text.Trim(), CategoryKey = _category.Text.Trim(), Status = (FormulaRuleLifecycleStatus)_status.SelectedIndex, OutputRole = _output.Text.Trim(), Description = _description.Text.Trim(), Inputs = inputs, Expression = Expression(), TestCases = ReadTests(inputs), SourceReference = _source?.SourceReference ?? "" };
        }

        private List<FormulaRuleTestCase> ReadTests(IReadOnlyList<FormulaRuleInput> inputs)
        {
            var result = new List<FormulaRuleTestCase>();
            foreach (DataGridViewRow row in _tests.Rows)
            {
                if (row.IsNewRow || IsBlankTestRow(row)) continue;
                var test = new FormulaRuleTestCase { Name = Convert.ToString(row.Cells[0].Value)?.Trim() ?? "" };
                for (var index = 0; index < Math.Min(2, inputs.Count); index++) { if (!double.TryParse(Convert.ToString(row.Cells[index + 1].Value), out var value)) throw new InvalidOperationException("测试案例输入必须是数字。"); test.Inputs[inputs[index].Role] = value; }
                if (!double.TryParse(Convert.ToString(row.Cells[3].Value), out var expectedResult)) throw new InvalidOperationException("测试案例预期结果必须是数字。");
                test.ExpectedResult = expectedResult;
                if (!double.TryParse(Convert.ToString(row.Cells[4].Value), out var absoluteTolerance)) absoluteTolerance = 0.000001;
                test.AbsoluteTolerance = absoluteTolerance;
                result.Add(test);
            }
            return result;
        }

        private static bool IsBlankTestRow(DataGridViewRow row)
        {
            return Enumerable.Range(0, 5).All(index => string.IsNullOrWhiteSpace(Convert.ToString(row.Cells[index].Value)));
        }

        private FormulaExpressionNode Expression()
        {
            var left = Input(Convert.ToString(_left.SelectedItem)); var operation = Convert.ToString(_operator.SelectedItem) ?? "";
            if (operation == "输入") return left;
            if (operation == "绝对值") return Node(FormulaExpressionNodeKind.UnaryOperator, "Abs", left);
            var right = Input(Convert.ToString(_right.SelectedItem)); var map = new Dictionary<string, string> { ["加法"] = "Add", ["减法"] = "Subtract", ["乘法"] = "Multiply", ["除法"] = "Divide", ["平均值"] = "Average", ["最大值"] = "Max", ["最小值"] = "Min" };
            return Node(operation == "平均值" || operation == "最大值" || operation == "最小值" ? FormulaExpressionNodeKind.Function : FormulaExpressionNodeKind.BinaryOperator, map[operation], left, right);
        }

        private void Preview() { _preview.Text = _service.BuildCanonicalStructure(Expression()); }
        private void Choices() { var roles = Roles(); var left = Convert.ToString(_left.SelectedItem); var right = Convert.ToString(_right.SelectedItem); _left.Items.Clear(); _right.Items.Clear(); _left.Items.AddRange(roles); _right.Items.AddRange(roles); _left.SelectedItem = roles.Contains(left) ? left : roles.FirstOrDefault(); _right.SelectedItem = roles.Contains(right) ? right : roles.Skip(1).FirstOrDefault() ?? roles.FirstOrDefault(); }
        private void Tests(IReadOnlyList<FormulaRuleTestCase> cases = null) { var old = cases ?? new List<FormulaRuleTestCase>(); _tests.Rows.Clear(); var roles = Roles(); foreach (var test in old) _tests.Rows.Add(test.Name, InputValue(test, roles.ElementAtOrDefault(0)), InputValue(test, roles.ElementAtOrDefault(1)), test.ExpectedResult, test.AbsoluteTolerance); if (_tests.Rows.Count == 0) _tests.Rows.Add("", "", "", "", ""); }
        private string[] Roles() => _inputs.Rows.Cast<DataGridViewRow>().Where(row => !row.IsNewRow).Select(row => Convert.ToString(row.Cells[0].Value)?.Trim()).Where(value => !string.IsNullOrWhiteSpace(value)).ToArray();
        private static string InputValue(FormulaRuleTestCase test, string role)
        {
            if (test?.Inputs == null || string.IsNullOrWhiteSpace(role)) return string.Empty;
            return test.Inputs.TryGetValue(role, out var value) ? value.ToString(CultureInfo.InvariantCulture) : string.Empty;
        }
        private void AddInput()
        {
            if (_inputs.Rows.Count >= 2)
            {
                MessageBox.Show(this, "当前编辑器的结构化表达式最多支持两个输入；复杂多输入规则请先保存为模板公式证据。", "输入字段", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            _inputs.Rows.Add("Input" + (_inputs.Rows.Count + 1), "输入", "", true);
            Choices();
        }
        private static void Remove(DataGridView grid) { if (grid.SelectedRows.Count > 0) grid.Rows.RemoveAt(grid.SelectedRows[0].Index); }
        private static FormulaExpressionNode Input(string role)
        {
            return new FormulaExpressionNode
            {
                Kind = FormulaExpressionNodeKind.Input,
                InputRole = role ?? string.Empty
            };
        }
        private static FormulaExpressionNode Node(FormulaExpressionNodeKind kind, string token, params FormulaExpressionNode[] args) => new FormulaExpressionNode { Kind = kind, Token = token ?? "", Arguments = args?.ToList() ?? new List<FormulaExpressionNode>() };
        private static void Configure(TextBox box, int x, int y, int width) { box.Location = new Point(x, y); box.Size = new Size(width, 26); }
        private void TextBox(TextBox box, int x, int y, int width) { Configure(box, x, y, width); Controls.Add(box); }
        private void Label(string text, int x, int y) { Controls.Add(new Label { Text = text, Location = new Point(x, y + 4), AutoSize = true }); }
        private void Combo(ComboBox box, int x, int y, int width, IEnumerable<string> values) { box.Location = new Point(x, y); box.Size = new Size(width, 26); box.DropDownStyle = ComboBoxStyle.DropDownList; if (values != null) box.Items.AddRange(values.ToArray()); Controls.Add(box); }
        private void Grid(DataGridView grid, int x, int y, int width, int height) { grid.Location = new Point(x, y); grid.Size = new Size(width, height); grid.AllowUserToAddRows = false; grid.AllowUserToDeleteRows = false; grid.AutoGenerateColumns = false; grid.RowHeadersVisible = false; grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect; grid.BackgroundColor = Color.White; Controls.Add(grid); }
        private static DataGridViewTextBoxColumn Column(string text, int width) => new DataGridViewTextBoxColumn { HeaderText = text, Width = width };
        private static Button Button(string text, int x, int y, int width) => new Button { Text = text, Location = new Point(x, y), Size = new Size(width, 30) };
        private static FormulaRuleDefinition DefaultRule() => new FormulaRuleDefinition { RuleId = "new-rule", DisplayName = "新公式规则", CategoryKey = "draft", OutputRole = "Error", Inputs = new List<FormulaRuleInput> { new FormulaRuleInput { Role = "AverageMeasurement", DisplayName = "平均值" }, new FormulaRuleInput { Role = "StandardValue", DisplayName = "标准值" } }, Expression = Node(FormulaExpressionNodeKind.BinaryOperator, "Subtract", Input("AverageMeasurement"), Input("StandardValue")) };
        private void LoadExpression(FormulaExpressionNode expression) { var token = expression?.Token ?? "Subtract"; _operator.SelectedIndex = new[] { "", "Add", "Subtract", "Multiply", "Divide", "Abs", "Average", "Max", "Min" }.ToList().FindIndex(item => string.Equals(item, token, StringComparison.OrdinalIgnoreCase)); if (expression?.Kind == FormulaExpressionNodeKind.Input) { _operator.SelectedIndex = 0; _left.SelectedItem = expression.InputRole; _right.SelectedItem = null; } else { if (_operator.SelectedIndex < 0) _operator.SelectedIndex = 2; _left.SelectedItem = expression?.Arguments?.ElementAtOrDefault(0)?.InputRole; _right.SelectedItem = expression?.Arguments?.ElementAtOrDefault(1)?.InputRole; } Preview(); }
    }
}
