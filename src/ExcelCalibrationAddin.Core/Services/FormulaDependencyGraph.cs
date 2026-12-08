using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelCalibrationAddin.Core.Services
{
    public sealed class FormulaDependencyNode
    {
        public string Key { get; set; } = string.Empty;
        public string Formula { get; set; } = string.Empty;
        public bool IsFormula { get; set; }
    }

    public sealed class FormulaDependencyGraphResult
    {
        public IReadOnlyList<FormulaDependencyNode> Nodes { get; internal set; } = new List<FormulaDependencyNode>();
        public IReadOnlyList<Tuple<string, string>> Edges { get; internal set; } = new List<Tuple<string, string>>();
        public IReadOnlyList<string> Errors { get; internal set; } = new List<string>();
        public bool IsComplete => Errors.Count == 0;
    }

    public static class FormulaDependencyGraph
    {
        public static FormulaDependencyGraphResult Resolve(
            IEnumerable<string> roots,
            Func<string, FormulaDependencyNode> read,
            Func<FormulaDependencyNode, IEnumerable<string>> references,
            int maxNodes = 2000,
            int maxDepth = 64)
        {
            if (read == null || references == null) throw new ArgumentNullException();
            var nodes = new Dictionary<string, FormulaDependencyNode>(StringComparer.OrdinalIgnoreCase);
            var edges = new List<Tuple<string, string>>();
            var errors = new List<string>();
            var active = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var root in roots ?? Enumerable.Empty<string>()) Walk(root, 0);
            return new FormulaDependencyGraphResult { Nodes = nodes.Values.ToList(), Edges = edges, Errors = errors.Distinct(StringComparer.OrdinalIgnoreCase).ToList() };

            void Walk(string key, int depth)
            {
                if (string.IsNullOrWhiteSpace(key)) { errors.Add("公式依赖存在空节点。"); return; }
                if (depth > maxDepth) { errors.Add("公式依赖深度超过限制：" + key); return; }
                if (active.Contains(key)) { errors.Add("公式依赖存在循环：" + key); return; }
                if (visited.Contains(key)) return;
                if (nodes.Count >= maxNodes) { errors.Add("公式依赖节点数量超过限制。"); return; }
                var node = read(key);
                if (node == null) { errors.Add("无法读取公式依赖节点：" + key); return; }
                node.Key = string.IsNullOrWhiteSpace(node.Key) ? key : node.Key;
                nodes[node.Key] = node; visited.Add(node.Key); active.Add(node.Key);
                foreach (var reference in references(node) ?? Enumerable.Empty<string>())
                {
                    if (string.IsNullOrWhiteSpace(reference)) { errors.Add("公式存在空引用：" + node.Key); continue; }
                    edges.Add(Tuple.Create(node.Key, reference)); Walk(reference, depth + 1);
                }
                active.Remove(node.Key);
            }
        }
    }
}
