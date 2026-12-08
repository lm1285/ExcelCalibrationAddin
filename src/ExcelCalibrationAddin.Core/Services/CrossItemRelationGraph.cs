using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelCalibrationAddin.Core.Services
{
    public enum CrossItemRelationKind
    {
        SameDirection,
        GreaterAbsoluteError,
        ErrorRatio,
        Difference
    }

    public sealed class CrossItemRelation
    {
        public string SourceItemId { get; set; } = string.Empty;
        public string TargetItemId { get; set; } = string.Empty;
        public CrossItemRelationKind Kind { get; set; }
        public double Coefficient { get; set; } = 1d;
        public double? MinimumDifference { get; set; }
        public double? MaximumDifference { get; set; }
        public bool Enabled { get; set; } = true;
        public string Unit { get; set; } = string.Empty;
    }

    public sealed class CrossItemRelationPlan
    {
        public IReadOnlyList<string> OrderedItemIds { get; internal set; } = new List<string>();
        public IReadOnlyList<string> Errors { get; internal set; } = new List<string>();
        public bool IsValid => Errors.Count == 0;
    }

    public static class CrossItemRelationGraph
    {
        public static CrossItemRelationPlan Build(IEnumerable<string> itemIds, IEnumerable<CrossItemRelation> relations)
        {
            var nodes = new HashSet<string>((itemIds ?? Enumerable.Empty<string>()).Where(IsKey), StringComparer.OrdinalIgnoreCase);
            var edges = (relations ?? Enumerable.Empty<CrossItemRelation>()).Where(item => item?.Enabled == true).ToList();
            var errors = new List<string>();
            foreach (var edge in edges)
            {
                if (!IsKey(edge.SourceItemId) || !IsKey(edge.TargetItemId)) { errors.Add("跨项关系缺少来源或目标项目。"); continue; }
                if (!nodes.Contains(edge.SourceItemId) || !nodes.Contains(edge.TargetItemId)) errors.Add($"跨项关系引用了不存在的项目：{edge.SourceItemId}->{edge.TargetItemId}。");
                if (string.Equals(edge.SourceItemId, edge.TargetItemId, StringComparison.OrdinalIgnoreCase)) errors.Add("跨项关系不能引用自身。");
                if (double.IsNaN(edge.Coefficient) || double.IsInfinity(edge.Coefficient) || edge.Coefficient < 0) errors.Add($"跨项关系系数无效：{edge.SourceItemId}->{edge.TargetItemId}。");
                if (edge.MinimumDifference.HasValue && edge.MaximumDifference.HasValue && edge.MinimumDifference > edge.MaximumDifference) errors.Add($"跨项关系差值范围无效：{edge.SourceItemId}->{edge.TargetItemId}。");
            }
            var adjacency = nodes.ToDictionary(node => node, _ => new List<string>(), StringComparer.OrdinalIgnoreCase);
            foreach (var edge in edges.Where(edge => IsKey(edge.SourceItemId) && IsKey(edge.TargetItemId) && nodes.Contains(edge.SourceItemId) && nodes.Contains(edge.TargetItemId))) adjacency[edge.SourceItemId].Add(edge.TargetItemId);
            var state = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var order = new List<string>();
            foreach (var node in nodes) Visit(node, adjacency, state, order, errors, new Stack<string>());
            order.Reverse();
            return new CrossItemRelationPlan { OrderedItemIds = order, Errors = errors.Distinct(StringComparer.OrdinalIgnoreCase).ToList() };
        }

        private static void Visit(string node, IDictionary<string, List<string>> adjacency, IDictionary<string, int> state, IList<string> order, IList<string> errors, Stack<string> path)
        {
            if (state.TryGetValue(node, out var current))
            {
                if (current == 1) errors.Add("跨项关系存在循环：" + string.Join("->", path.Reverse().Concat(new[] { node })) + "。");
                return;
            }
            state[node] = 1; path.Push(node);
            foreach (var child in adjacency[node]) Visit(child, adjacency, state, order, errors, path);
            path.Pop(); state[node] = 2; order.Add(node);
        }

        private static bool IsKey(string value) => !string.IsNullOrWhiteSpace(value);
    }
}
